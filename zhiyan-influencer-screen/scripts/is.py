"""达人筛选·合作评估：读达人名单（粉丝、近 30 天涨粉、平均播放、点赞、评论、报价、类目），
算互动率、CPM、CPE、播放粉丝比、粉丝匹配度，查四类异常（互动率低于 1%、涨粉暴涨但互动不涨、
报价高于同粉丝段中位数 50%、粉丝与播放严重不匹配），按权重打分排名，出《达人评分表.xlsx》和
《合作建议.docx》。另查数据质量（缺列、数字非数字、粉丝为 0、报价为 0、互动数大于播放）。
全部在本机算，不联网、不调模型，只读用户指定的那个文件。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import statistics
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

# 开发时用 PYTHONPATH 指到 ../_common，hk_route 的 ROOT 会落到 skills/ 上，find/list 读不到自己的
# routes.json；打包后 hk_route.py 会拷进本技能 scripts/，这里就不会触发。
if not (hk.ROOT / "references" / "routes.json").exists():
    hk.ROOT = Path(__file__).resolve().parent.parent

# ---------- 口径常量（报告和 Excel 里原样写出来，改这里就等于改口径） ----------

TH = {
    "inter_low": 0.01,     # 互动率低于 1% 算偏低
    "surge": 0.20,         # 近 30 天涨粉率 ≥ 20% 算暴涨
    "surge_bad": 0.50,     # ≥ 50% 升级成必须核实
    "surge_ratio": 0.60,   # 互动率低于名单中位数的 60% 算「互动没跟上」
    "price_ratio": 1.50,   # 报价 ≥ 同粉丝段中位数的 1.5 倍算虚高
    "vf_low": 0.05,        # 播放/粉丝 < 5% 算粉丝多播放少
    "vf_high": 3.00,       # 播放/粉丝 > 300% 算播放远高于粉丝
    "risk_bad": 6,         # 每条 ✘ 扣 6 分
    "risk_warn": 2,        # 每条 ⚠ 扣 2 分
    "risk_cap": 20,        # 风险扣分最多扣 20 分
}
RATING_A, RATING_B = 75.0, 60.0

WEIGHTS = [
    ("inter", "互动率", 30, "越高越好：本达人互动率 ÷ 名单最高互动率 × 100"),
    ("cpm", "CPM（千次播放成本）", 20, "越低越好：名单最低 CPM ÷ 本达人 CPM × 100"),
    ("cpe", "CPE（单次互动成本）", 20, "越低越好：名单最低 CPE ÷ 本达人 CPE × 100"),
    ("match", "粉丝匹配度", 15, "类目完全一致 100；包含或同义 75；受众画像里有目标词 55；否则 25"),
    ("growth", "涨粉健康度", 10, "-5%~15% 100；15%~30% 75；>30% 45；-15%~-5% 60；<-15% 30"),
    ("deals", "合作经验", 5, "≥3 次 100；2 次 85；1 次 70；0 次 50"),
]
WEIGHT = {k: w for k, _, w, _ in WEIGHTS}

ROLES = ["name", "platform", "fans", "growth", "views", "likes", "comments",
         "price", "category", "audience", "deals", "note"]
ROLE_NAME = {"name": "达人", "platform": "平台", "fans": "粉丝", "growth": "近30天涨粉",
             "views": "平均播放", "likes": "平均点赞", "comments": "平均评论", "price": "报价",
             "category": "内容类目", "audience": "受众画像", "deals": "合作次数", "note": "备注"}
NUM_ROLES = ("fans", "growth", "views", "likes", "comments", "price", "deals")
REQUIRED = ("name", "fans", "views", "likes", "comments", "price")
OPTIONAL = ("platform", "growth", "category", "audience", "deals", "note")

ALIASES = {
    "name": ["达人名称", "达人昵称", "博主名称", "博主昵称", "账号名称", "创作者名称", "达人", "博主",
             "创作者", "账号", "网红", "kol", "koc", "influencer", "name"],
    "platform": ["平台名称", "发布平台", "平台", "渠道", "platform"],
    "fans": ["粉丝数量", "粉丝数", "粉丝量", "粉丝", "关注数", "fans", "followers"],
    "growth": ["近30天涨粉", "近三十天涨粉", "近一个月涨粉", "30天涨粉", "月度涨粉", "涨粉数",
               "新增粉丝", "新增关注", "涨粉"],
    "views": ["平均播放量", "平均播放", "平均阅读量", "平均阅读", "平均浏览量", "播放量", "播放数",
              "阅读量", "浏览量", "曝光量", "播放", "阅读", "浏览", "views"],
    "likes": ["平均点赞数", "平均点赞", "点赞数", "点赞量", "赞数", "点赞", "赞", "likes"],
    "comments": ["平均评论数", "平均评论", "评论数", "评论量", "留言数", "评论", "留言", "comments"],
    "price": ["视频报价", "图文报价", "单条报价", "合作报价", "报价金额", "刊例价", "一口价", "报价",
              "价格", "单价", "price"],
    "category": ["内容类目", "内容领域", "内容分类", "内容方向", "类目", "领域", "赛道", "垂类",
                 "品类", "category"],
    "audience": ["受众画像", "粉丝画像", "粉丝人群", "人群画像", "用户画像", "粉丝特征", "受众",
                 "audience"],
    "deals": ["历史合作次数", "合作次数", "历史合作", "合作数", "合作过次数", "deals"],
    "note": ["备注信息", "备注", "说明", "notes", "remark"],
}
EXCLUDE = ("率", "占比", "比重", "同比", "环比", "涨幅", "跌幅", "预估", "预测", "目标", "预算")
ROLE_EXCLUDE = {
    "fans": ("画像", "受众", "人群", "特征", "成本", "单价"),
    "views": ("粉丝", "成本", "单价", "涨"),
    "likes": ("率", "成本", "单价"),
    "comments": ("率", "成本", "单价"),
    "price": ("率", "成本", "粉丝"),
    "growth": ("率",),
    "deals": ("率",),
}
ROLE_ORDER = ROLES

# 同义类目：字面不同但投放上是同一类，匹配度给 75
SYN = [
    {"美妆", "彩妆", "护肤", "个护", "美颜", "香氛", "美甲", "美容"},
    {"母婴", "育儿", "亲子", "宝宝", "孕产", "早教"},
    {"美食", "餐饮", "做饭", "探店", "烘焙", "厨房"},
    {"穿搭", "时尚", "服饰", "潮流", "配饰", "鞋包"},
    {"数码", "3c", "科技", "手机", "电脑", "家电"},
    {"家居", "家装", "装修", "好物", "收纳", "生活"},
    {"健身", "运动", "减脂", "瑜伽", "户外", "跑步"},
    {"教育", "知识", "学习", "职场", "技能", "读书"},
    {"宠物", "萌宠", "猫", "狗"},
    {"汽车", "出行", "车评", "自驾"},
]

GENERAL_QUESTIONS = [
    "近 30 天每条作品的播放、点赞、评论、收藏截图能不能给？是后台数据还是前台估算？",
    "平均播放是怎么算的：含不含投流、含不含转发带来的播放、算不算老作品？",
    "粉丝画像从哪来的（平台后台 / 第三方工具 / 自己估）？能不能给年龄段和城市分布截图？",
    "有没有投流、互赞群、任务平台？投流的话大概占多少播放？",
    "报价含税吗？含几条内容、含不含二次剪辑、二次授权、投流授权和肖像授权？",
    "档期怎么排？脚本和成片能不能各改几次？超时怎么算？",
    "数据不达标有没有返点、补发或者复投方案？按什么口径算达标？",
    "最近三个月合作过哪些品牌？有没有同类竞品排他？",
]

DISCLAIM = ("异常只做提示，不判断造假：所有「偏高」「偏低」「不匹配」都要拿后台截图、作品清单和成交价"
            "核实过再下结论。")


# ---------- 通用小工具 ----------

def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


def _numeric(s):
    s = str(s).strip()
    if s in ("—", "-", "", "无"):
        return True
    return bool(re.fullmatch(r"[-+]?[\d,]+(?:\.\d+)?%?|[-+]?\d+(?:\.\d+)?万", s))


def print_table(head, rows):
    widths = [max(dw(h), *(dw(r[i]) for r in rows)) if rows else dw(h) for i, h in enumerate(head)]
    right = [i > 0 and all(_numeric(r[i]) for r in rows) for i in range(len(head))] if rows else [False] * len(head)
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=right[i]) for i, v in enumerate(r)))


def fmt_int(x):
    return "—" if x is None else f"{x:,.0f}"


def fmt_wan(x):
    if x is None:
        return "—"
    return f"{x / 1e4:,.1f}万" if x >= 1e4 else f"{x:,.0f}"


def fmt_pct(x, nd=2):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def fmt_x(x, nd=2):
    return "—" if x is None else f"{x:.{nd}f}"


# ---------- 读表 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def unit_of(h):
    s = str(h or "")
    if "亿元" in s:
        return 1e8
    if "千" in s:
        return 1e3
    if "万元" in s:
        return 1e4
    if re.search(r"[（(]\s*万\s*[）)]", s) or "（万" in s or "(万" in s:
        return 1e4
    return 1


def detect_columns(headers):
    """按表头认列：先精确匹配，再按最长别名匹配；「粉丝画像」不会被「粉丝」抢走"""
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
            if any(t in h for t in ROLE_EXCLUDE.get(role, ())):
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
    best, best_score = None, -1
    for i, r in enumerate(rows[:12]):
        cols = detect_columns(r)
        if "fans" not in cols and "views" not in cols:
            continue
        score = (len(cols) + (3 if "fans" in cols else 0)
                 + (2 if "views" in cols else 0) + (1 if "name" in cols else 0))
        if score > best_score:
            best, best_score = (i, cols), score
    return best if best else (None, {})


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "").replace("$", "")
    s = s.replace("（", "(").replace("）", ")").replace("元", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "null", "None"):
        return None
    s = s.split("(")[0]
    neg = s.startswith("负")
    s = s.lstrip("负")
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*[万wW]", s)
    if m:
        return float(m.group(1)) * 1e4
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*%", s)
    if m:
        return float(m.group(1)) / 100
    if not re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s):
        return None
    x = float(s)
    return -x if neg else x


def read_rows(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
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
        names = [sheet] if sheet else list(wb.sheetnames)
        if sheet and sheet not in wb.sheetnames:
            raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(wb.sheetnames)}")
        best = None
        for name in names:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if len(rows) > 20000:
                rows = rows[:20000]
            if not rows:
                continue
            hr, cols = find_header(rows)
            if hr is None:
                continue
            score = len(cols) + (3 if "fans" in cols else 0) + (2 if "name" in cols else 0)
            if best is None or score > best[0]:
                best = (score, name, rows)
        if best is None:
            raise hk.UserError("没找到表头：第一行写列名（达人、粉丝、播放、点赞、评论、报价）")
        return best[2], best[1]
    finally:
        wb.close()


def parse_rows(rows, hrow, cols, units):
    people, skipped = [], []
    for idx in range(hrow + 1, len(rows)):
        r = rows[idx] or []
        if all(c is None or str(c).strip() == "" for c in r):
            continue
        rn = idx + 1
        nm = r[cols["name"]] if ("name" in cols and cols["name"] < len(r)) else None
        if re.search(r"^(合\s*计|总\s*计|小\s*计|平\s*均)", str(nm or "").strip()):
            continue
        p = {"row": rn}
        for role in ROLES:
            if role in cols and cols[role] < len(r):
                v = r[cols[role]]
                if role in NUM_ROLES:
                    n = to_num(v)
                    if n is not None:
                        p[role] = n * units.get(role, 1)
                else:
                    s = "" if v is None else str(v).strip()
                    if s:
                        p[role] = s
        if not p.get("name"):
            skipped.append((rn, "没写达人名"))
            continue
        if all(p.get(k) is None for k in ("fans", "views", "price")):
            skipped.append((rn, "粉丝、播放、报价都是空的"))
            continue
        people.append(p)
    return people, skipped


# ---------- 指标 ----------

def cnorm(s):
    s = str(s or "").strip().lower()
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return re.sub(r"[\s　/、,，·\-—_]+", "", s)


def same_group(a, b):
    return any(a in g and b in g for g in SYN)


def match_score(cat, audience, target):
    if not target:
        return None
    t = cnorm(target)
    a, au = cnorm(cat), cnorm(audience)
    if not a and not au:
        return None
    if a:
        if a == t:
            return 100
        if a in t or t in a or same_group(a, t):
            return 75
    if t in au:
        return 55
    return 25


def bucket(fans):
    if fans < 1e5:
        return "10万以下"
    if fans < 5e5:
        return "10–50万"
    if fans < 1e6:
        return "50–100万"
    return "100万以上"


BUCKETS = ["10万以下", "10–50万", "50–100万", "100万以上"]


def enrich(p):
    views, likes, comments = p.get("views"), p.get("likes"), p.get("comments")
    price, fans, growth = p.get("price"), p.get("fans"), p.get("growth")
    ia = None
    if likes is not None and comments is not None:
        ia = likes + comments
    p["inter_n"] = ia
    p["inter"] = (ia / views) if (ia is not None and views) else None
    p["cpm"] = (price / views * 1000) if (price and views) else None
    p["cpe"] = (price / ia) if (price and ia) else None
    p["vf"] = (views / fans) if (views and fans) else None
    base = (fans - growth) if (fans is not None and growth is not None) else None
    p["gr"] = (growth / base) if (growth is not None and base and base > 0) else None
    p["bucket"] = bucket(fans) if fans else None
    return p


def growth_score(rate):
    if rate is None:
        return None
    if rate < -0.15:
        return 30
    if rate < -0.05:
        return 60
    if rate <= 0.15:
        return 100
    if rate <= 0.30:
        return 75
    return 45


def deals_score(n):
    if n is None:
        return None
    if n >= 3:
        return 100
    if n == 2:
        return 85
    if n == 1:
        return 70
    return 50


def price_medians(people):
    """同粉丝段的报价中位数：{段: (中位数, 样本数)}；样本少于 2 个的段不参与比价"""
    g = {}
    for p in people:
        if p.get("price") and p.get("bucket"):
            g.setdefault(p["bucket"], []).append(p["price"])
    return {k: (statistics.median(v), len(v)) for k, v in g.items() if len(v) >= 2}


def find_risks(p, med_inter, med_price):
    out = []

    def add(kind, level, what, verify, ask):
        out.append({"kind": kind, "level": level, "what": what, "verify": verify, "ask": ask})

    if p.get("inter") is not None and p["inter"] < TH["inter_low"]:
        add("low_inter", "✘",
            f"互动率 {fmt_pct(p['inter'])}，低于 {TH['inter_low']:.0%}（点赞+评论 {fmt_int(p['inter_n'])} / 播放 {fmt_int(p['views'])}）",
            "要近 30 天每条作品的后台截图（播放、赞、评、藏），核对赞评来源；问有没有投流和互赞群",
            "近 30 天单条作品的播放、点赞、评论、收藏后台截图能不能给？有没有投流或互赞群？")

    if p.get("gr") is not None and p["gr"] >= TH["surge"] and med_inter:
        if p.get("inter") is not None and p["inter"] < med_inter * TH["surge_ratio"]:
            lv = "✘" if p["gr"] >= TH["surge_bad"] else "⚠"
            add("fan_surge", lv,
                f"近 30 天涨粉 {fmt_int(p['growth'])} 人，涨粉率 {fmt_pct(p['gr'], 1)}，"
                f"但互动率 {fmt_pct(p['inter'])} 只有名单中位数（{fmt_pct(med_inter)}）的 "
                f"{p['inter'] / med_inter:.0%}",
                "看粉丝增长曲线是不是一两天陡增；看新增粉丝来源（推荐 / 关注页 / 搜索）；抽查粉丝昵称和头像",
                "近 30 天粉丝增长曲线能不能截图？涨粉主要来自哪条作品？这些新粉的互动数据怎么样？")

    med = med_price.get(p["bucket"]) if p.get("bucket") else None
    if med and p.get("price") and p["price"] >= med[0] * TH["price_ratio"]:
        add("price_high", "⚠",
            f"报价 {fmt_int(p['price'])} 元，是同粉丝段（{p['bucket']}，{med[1]} 个样本）中位数 "
            f"{fmt_int(med[0])} 元的 {p['price'] / med[0]:.2f} 倍",
            "问报价含不含税、含不含二次授权和投流授权；要同粉丝段其他品牌的成交价或后台刊例",
            "这个报价含税吗？含几条、含不含二次剪辑、二次授权和投流授权？能按效果分成或者按 CPE 结算吗？")

    if p.get("vf") is not None and p["vf"] < TH["vf_low"]:
        add("mismatch_low", "✘",
            f"播放/粉丝 只有 {fmt_pct(p['vf'], 1)}，粉丝 {fmt_int(p['fans'])} 但平均播放 {fmt_int(p['views'])}",
            "要近 30 天作品列表的播放中位数；和同粉丝段达人对比；看评论内容、粉丝画像跟人设对不对得上",
            "平均播放是怎么算的（含不含投流、含不含老作品）？能不能给近 10 条作品的播放和评论？")
    elif p.get("vf") is not None and p["vf"] > TH["vf_high"]:
        add("mismatch_high", "⚠",
            f"播放/粉丝 高达 {fmt_pct(p['vf'], 1)}，播放 {fmt_int(p['views'])} 远高于粉丝 {fmt_int(p['fans'])}",
            "问清楚播放是不是主要来自推荐流量；看互动里有多少是路人；看粉丝增长和播放的对应关系",
            "播放主要是推荐流量带来的吗？这种情况下粉丝转化和复购大概多少？")
    return out


def assign_scores(people, target):
    for p in people:
        p["match"] = match_score(p.get("category"), p.get("audience"), target)
        p["s_growth"] = growth_score(p.get("gr"))
        p["s_deals"] = deals_score(p.get("deals"))

    mx_inter = max((p["inter"] for p in people if p.get("inter") is not None), default=None)
    pools = {k: [p[k] for p in people if p.get(k) is not None and p[k] > 0] for k in ("cpm", "cpe")}
    mn_cpm = min(pools["cpm"], default=None)
    mn_cpe = min(pools["cpe"], default=None)

    for p in people:
        s = {}
        if p.get("inter") is not None:
            s["inter"] = 100.0 * (p["inter"] / mx_inter) if mx_inter else 0.0
        if p.get("cpm") is not None and p["cpm"] > 0:
            s["cpm"] = 100.0 * (mn_cpm / p["cpm"])
        elif p.get("cpm") == 0:
            s["cpm"] = 100.0
        if p.get("cpe") is not None and p["cpe"] > 0:
            s["cpe"] = 100.0 * (mn_cpe / p["cpe"])
        if p.get("match") is not None:
            s["match"] = float(p["match"])
        if p.get("s_growth") is not None:
            s["growth"] = float(p["s_growth"])
        if p.get("s_deals") is not None:
            s["deals"] = float(p["s_deals"])
        p["S"] = s
        tw = sum(WEIGHT[k] for k in s)
        p["tw"] = tw
        p["base"] = (sum(WEIGHT[k] * v for k, v in s.items()) / tw) if tw else 0.0

    for p in people:
        ded = 0
        for r in p["flags"]:
            ded += TH["risk_bad"] if r["level"] == "✘" else TH["risk_warn"]
        p["ded"] = min(ded, TH["risk_cap"])
        p["total"] = max(0.0, round(p["base"] - p["ded"], 1))
        has_bad = any(r["level"] == "✘" for r in p["flags"])
        if p["tw"] < 50:
            p["rating"] = "—"
            p["advice"] = "数据不足，先补数"
        elif p["total"] >= RATING_A and not has_bad:
            p["rating"] = "A"
            p["advice"] = "优先谈"
        elif p["total"] >= RATING_B:
            p["rating"] = "B"
            p["advice"] = "先核实再谈" if has_bad else "备选，可压价"
        else:
            p["rating"] = "C"
            p["advice"] = "不建议"
    return people


def pick_budget(ranked, budget):
    if budget is None:
        return list(ranked), None
    chosen, left = [], budget
    for p in ranked:
        if p.get("rating") not in ("A", "B"):
            continue
        pr = p.get("price") or 0
        if pr <= 0:
            continue
        if pr <= left:
            chosen.append(p)
            left -= pr
    return chosen, left


def reason_of(p, med_inter, med_price):
    bits = []
    if p.get("inter") is not None:
        bits.append(f"互动率 {fmt_pct(p['inter'])}" + (f"（名单中位 {fmt_pct(med_inter)}）" if med_inter else ""))
    if p.get("cpm") is not None:
        bits.append(f"CPM {fmt_int(p['cpm'])} 元")
    if p.get("match") is not None:
        bits.append({100: "类目完全对得上", 75: "类目相近", 55: "受众画像沾边", 25: "类目对不上"}[p["match"]])
    if p.get("deals"):
        bits.append(f"合作过 {int(p['deals'])} 次")
    if len(p.get("S", {})) < len(WEIGHTS):
        bits.append(f"可用维度 {len(p.get('S', {}))}/{len(WEIGHTS)}")
    if p["flags"]:
        bits.append(f"⚠ {len(p['flags'])} 条要核实")
    return "，".join(bits)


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

    def table(self, head, rows, widths, size=9):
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


def write_docx(out, ctx):
    d = Doc()
    d.p("达人合作评估建议", 20, "黑体", True, center=True, after=2)
    d.p(f"{ctx['count']} 个达人　｜　目标类目：{ctx['category'] or '未指定'}　｜　"
        f"预算：{ctx['budget_txt']}　｜　数据来源：{ctx['source']}", 9.5,
        color=(110, 110, 110), center=True, after=10)

    d.h("一、结论概览")
    for t in ctx["overview"]:
        d.p(t, 11, after=3)

    d.h("二、推荐名单" + ("" if ctx["chosen"] else "（无）"))
    if ctx["chosen"]:
        d.p(f"预算内按总分从高到低装进 {len(ctx['chosen'])} 个，合计 {ctx['chosen_price']} 元。", 11, after=3)
        rows = [[str(i), p["name"], p.get("platform", "—"), fmt_wan(p.get("fans")),
                 fmt_int(p.get("price")), fmt_pct(p.get("inter")), fmt_int(p.get("cpm")),
                 p["rating"], p["why"]]
                for i, p in enumerate(ctx["chosen"], 1)]
        d.table(["序", "达人", "平台", "粉丝", "报价", "互动率", "CPM", "级", "入选理由"], rows,
                [0.9, 3.0, 1.5, 1.9, 1.7, 1.5, 1.5, 0.9, 3.3])
        d.hint("按总分从高到低往预算里装，装到装不下为止；这是「分数优先」的贪心选法，不是数学上的最优组合。")
    else:
        d.p("预算内没有能推荐的达人：要么报价都超预算，要么评分都在 C 级，要么数据不全评不了级。"
            "可以先放开预算，或者按下面「报价谈判建议」压价重算。", 11)

    d.h("三、报价谈判建议")
    rows = []
    for p in ctx["negotiate"]:
        med = ctx["med_price"].get(p.get("bucket"))
        target = p.get("target_price")
        room = p.get("room")
        rows.append([p["name"], fmt_int(p.get("price")),
                     fmt_int(med[0]) if med else "同段样本不足",
                     fmt_int(target), fmt_pct(room, 0) if room is not None else "—", p["talk"]])
    if rows:
        d.table(["达人", "报价", "同段中位数", "建议出价", "可让空间", "怎么谈"], rows,
                [3.1, 1.7, 2.1, 1.8, 1.6, 5.9])
        d.hint("建议出价 = min(报价, 同粉丝段中位数)，取整到百元；同段样本少于 2 个时不给中位数，"
               "只按报价让 15% 起步。可让空间为 0 说明报价已经不高，别再硬压，改谈权益（多一条、加投流授权）。")
    else:
        d.p("没有可谈判的对象。先补报价列再跑。")

    d.h("四、要核实的数据")
    if ctx["risk_groups"]:
        d.p("下面按风险类型分组，每条都写了怎么核实。核实完再签，别拿备注里的口播数当依据。", 11)
        for i, g in enumerate(ctx["risk_groups"], 1):
            names = "、".join(f"{x['name']}（{x['platform']}）" for x in g["items"])
            d.p(f"{i}. {g['title']}　共 {len(g['items'])} 个：{names}", 11, "黑体", True, before=6, after=2)
            for x in g["items"]:
                d.p("· " + x["what"])
                d.p("  要核实：" + x["verify"], 10.5)
    else:
        d.p("这次没触发任何异常规则：互动率都不低于 1%，涨粉和互动对得上，报价都在同粉丝段中位数的 1.5 倍以内，"
            "粉丝和播放也匹配。这不等于没问题，只是从这几个数上看不出来——后台截图还是值得要一次。", 11)

    d.h("五、合作前要问的问题")
    d.p("通用问题（每个达人都问一遍）：", 11, "黑体", True, before=2)
    for i, q in enumerate(ctx["questions"], 1):
        d.p(f"{i}. {q}", 11, after=2)
    if ctx["extra_questions"]:
        d.p("针对这次查出来的异常，再加问：", 11, "黑体", True, before=6)
        for i, q in enumerate(ctx["extra_questions"], len(ctx["questions"]) + 1):
            d.p(f"{i}. {q}", 11, after=2)

    d.h("六、口径和没算的")
    for t in ctx["notes"]:
        d.p("· " + t)
    d.p()
    d.hint(DISCLAIM)
    d.save(out)


# ---------- Excel ----------

def write_xlsx(out, people, raw, hrow, ctx):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    head_fill = PatternFill("solid", fgColor="DCE6F1")
    bad_font = Font(color="C00000")
    warn_font = Font(color="BF8F00")
    thin = Side(style="thin", color="D9D9D9")

    # 1) 评分排名
    ws = wb.active
    ws.title = "评分排名"
    cols = [
        ("排名", "rank", None, 6), ("达人", "name", None, 16), ("平台", "platform", None, 9),
        ("类目", "category", None, 10), ("粉丝", "fans", "#,##0", 12),
        ("近30天涨粉", "growth", "#,##0", 12), ("涨粉率", "gr", "0.0%", 9),
        ("平均播放", "views", "#,##0", 12), ("平均点赞", "likes", "#,##0", 11),
        ("平均评论", "comments", "#,##0", 10), ("报价", "price", "#,##0", 10),
        ("互动率", "inter", "0.00%", 9), ("CPM", "cpm", "#,##0.0", 9), ("CPE", "cpe", "0.00", 9),
        ("播放/粉丝", "vf", "0.0%", 10), ("粉丝段", "bucket", None, 11),
        ("匹配度", "match", "0", 8), ("互动率分", "s_inter", "0.0", 9), ("CPM分", "s_cpm", "0.0", 8),
        ("CPE分", "s_cpe", "0.0", 8), ("匹配分", "s_match", "0.0", 8),
        ("涨粉分", "s_growth", "0.0", 8), ("合作分", "s_deals", "0.0", 8),
        ("加权分", "base", "0.0", 8), ("风险扣分", "ded", "0.0", 9),
        ("总分", "total", "0.0", 8), ("评级", "rating", None, 6),
        ("风险标记", "flags", None, 32), ("建议", "advice", None, 14), ("备注", "note", None, 20),
    ]
    for j, (h, _, _, w) in enumerate(cols, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.row_dimensions[1].height = 30
    ws.freeze_panes = "C2"

    for r, p in enumerate(people, 2):
        for j, (h, k, fmt, _) in enumerate(cols, 1):
            if k == "rank":
                val = r - 1
            elif k == "s_inter":
                val = p["S"].get("inter")
            elif k == "s_cpm":
                val = p["S"].get("cpm")
            elif k == "s_cpe":
                val = p["S"].get("cpe")
            elif k == "s_match":
                val = p["S"].get("match")
            elif k == "s_growth":
                val = p["S"].get("growth")
            elif k == "s_deals":
                val = p["S"].get("deals")
            elif k == "flags":
                val = "；".join(f"{x['level']}{SHORT[x['kind']]}" for x in p["flags"]) or "—"
            else:
                val = p.get(k)
            if isinstance(val, float) and k not in ("gr", "inter", "vf"):
                val = round(val, 2) if k == "cpe" else round(val, 1)
            c = ws.cell(r, j, val)
            c.border = Border(bottom=thin)
            if fmt:
                c.number_format = fmt
            if k == "flags":
                c.alignment = Alignment(wrap_text=True, vertical="center")
                if any(x["level"] == "✘" for x in p["flags"]):
                    c.font = bad_font
                elif p["flags"]:
                    c.font = warn_font
            if k == "total":
                c.font = Font(bold=True)
            if k == "rating" and p["rating"] == "A":
                c.font = Font(bold=True, color="006100")
            if k == "name":
                c.font = Font(bold=True)

    # 2) 原始数据
    ws2 = wb.create_sheet("原始数据")
    for i, row in enumerate(raw, 1):
        if i - 1 == hrow:
            for j, v in enumerate(row, 1):
                c = ws2.cell(i, j, v)
                c.font = Font(bold=True)
                c.fill = head_fill
                c.alignment = Alignment(horizontal="center")
        else:
            for j, v in enumerate(row, 1):
                ws2.cell(i, j, v)
    maxcol = max((len(r) for r in raw), default=1)
    for j in range(1, maxcol + 1):
        w = max((dw(ws2.cell(i, j).value) for i in range(1, min(len(raw), 40) + 1)), default=8)
        ws2.column_dimensions[get_column_letter(j)].width = min(max(w + 2, 9), 40)
    ws2.freeze_panes = f"A{hrow + 2}"

    # 3) 风险清单
    ws3 = wb.create_sheet("风险清单")
    head3 = ["达人", "平台", "级别", "风险类型", "情况", "要核实什么", "怎么核实"]
    widths3 = [14, 9, 6, 14, 46, 34, 48]
    for j, (h, w) in enumerate(zip(head3, widths3), 1):
        c = ws3.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
        ws3.column_dimensions[get_column_letter(j)].width = w
    rr = 2
    for p in people:
        for x in p["flags"]:
            vals = [p["name"], p.get("platform", ""), x["level"], TYPE_NAME[x["kind"]], x["what"],
                    x["verify"], x["ask"]]
            for j, v in enumerate(vals, 1):
                c = ws3.cell(rr, j, v)
                c.alignment = Alignment(wrap_text=True, vertical="top")
                if j == 3:
                    c.font = bad_font if x["level"] == "✘" else warn_font
            rr += 1
    if rr == 2:
        ws3.cell(2, 1, "这次没触发任何异常规则")
    else:
        ws3.freeze_panes = "A2"

    # 4) 口径与阈值
    ws4 = wb.create_sheet("口径与阈值")
    ws4.column_dimensions["A"].width = 20
    ws4.column_dimensions["B"].width = 46
    ws4.column_dimensions["C"].width = 50
    row = 1

    def block(title, head, data):
        nonlocal row
        c = ws4.cell(row, 1, title)
        c.font = Font(bold=True, size=12)
        row += 1
        for j, h in enumerate(head, 1):
            c = ws4.cell(row, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
        row += 1
        for d in data:
            for j, v in enumerate(d, 1):
                c = ws4.cell(row, j, v)
                c.alignment = Alignment(wrap_text=True, vertical="top")
            row += 1
        row += 1

    block("一、指标怎么算", ["指标", "公式", "注意"], [
        ["互动率", "(平均点赞 + 平均评论) ÷ 平均播放", "不用收藏和转发，因为名单里一般没有；名单有就加到分子里"],
        ["CPM（千次播放成本）", "报价 ÷ 平均播放 × 1000", "单位是元；播放不含投流的话 CPM 会偏高"],
        ["CPE（单次互动成本）", "报价 ÷ (平均点赞 + 平均评论)", "互动只算赞和评；CPE 比 CPM 更贴近「有没有人理你」"],
        ["播放/粉丝", "平均播放 ÷ 粉丝数", "低于 5% 说明粉丝多但不推流；高于 300% 说明主要吃推荐流量"],
        ["涨粉率", "近 30 天涨粉 ÷ (粉丝数 − 近 30 天涨粉)", "分母用 30 天前的粉丝，避免拿现在的粉丝当基数"],
        ["粉丝匹配度", "类目和 --category 对比", "完全一致 100；包含或同义 75；受众画像里有目标词 55；否则 25"],
        ["总分", "各维度加权分 − 风险扣分", "缺数据的维度不计分，权重按剩余维度等比放大"],
    ])
    block("二、评分权重", ["维度", "权重", "打分方法"], [
        [n, f"{w} 分", how] for _, n, w, how in WEIGHTS
    ] + [["合计", f"{sum(w for _, _, w, _ in WEIGHTS)} 分", "分数是名单内的相对分，换一份名单分数会变"]])
    block("三、异常阈值", ["规则", "阈值", "级别"], [
        ["互动率偏低", f"互动率 < {TH['inter_low']:.0%}", "✘"],
        ["涨粉暴涨但互动不涨", f"涨粉率 ≥ {TH['surge']:.0%} 且互动率 < 名单中位数 × {TH['surge_ratio']:.0%}", f"⚠，涨粉率 ≥ {TH['surge_bad']:.0%} 时升 ✘"],
        ["报价虚高", f"报价 ≥ 同粉丝段中位数 × {TH['price_ratio']:.1f}（同段样本 < 2 个不比价）", "⚠"],
        ["粉丝多播放少", f"播放/粉丝 < {TH['vf_low']:.0%}", "✘"],
        ["播放远高于粉丝", f"播放/粉丝 > {TH['vf_high']:.0%}", "⚠"],
    ])
    block("四、评级和风险扣分", ["项", "规则", "说明"], [
        ["A 级", f"总分 ≥ {RATING_A:.0f} 且没有 ✘", "优先谈"],
        ["B 级", f"总分 {RATING_B:.0f}–{RATING_A:.0f}", "备选，可压价"],
        ["C 级", f"总分 < {RATING_B:.0f}", "不建议"],
        ["数据不足", "可用维度的权重合计 < 50 分", "评级显示「—」，不进推荐名单，先补齐粉丝、播放、报价"],
        ["风险扣分", f"每条 ✘ 扣 {TH['risk_bad']} 分，每条 ⚠ 扣 {TH['risk_warn']} 分，最多扣 {TH['risk_cap']} 分", "有 ✘ 的不能评 A 级"],
        ["粉丝段", "10万以下 / 10–50万 / 50–100万 / 100万以上", "同段比价才有意义"],
    ])
    block("五、样本", ["项", "值", "说明"], [
        ["读到的达人", ctx["count"], f"来源：{ctx['source']}"],
        ["目标类目", ctx["category"] or "未指定", "未指定时粉丝匹配度不计分"],
        ["预算", ctx["budget_txt"], "按总分从高到低往预算里装"],
    ])

    wb.save(str(out))


SHORT = {"low_inter": "互动率<1%", "fan_surge": "涨粉异常", "price_high": "报价偏高",
         "mismatch_low": "粉丝多播放少", "mismatch_high": "播放远高于粉丝"}
TYPE_NAME = {"low_inter": "互动率偏低", "fan_surge": "涨粉暴涨但互动不涨", "price_high": "报价明显偏高",
             "mismatch_low": "粉丝与播放严重不匹配", "mismatch_high": "播放远高于粉丝"}


# ---------- 命令 ----------

def load(a):
    f = hk.need_file(a.file)
    if f.suffix.lower() not in (".xlsx", ".xlsm", ".csv", ".xls"):
        raise hk.UserError("只认 .xlsx、.xlsm、.csv；老的 .xls 先用 Excel 另存为 .xlsx")
    rows, sheet = read_rows(f, getattr(a, "sheet", None))
    hrow, cols = find_header(rows)
    if hrow is None:
        raise hk.UserError("没找到表头：第一行写列名（达人、粉丝、平均播放、平均点赞、平均评论、报价）")
    headers = rows[hrow]
    units = {r: unit_of(headers[i]) for r, i in cols.items() if r in NUM_ROLES}
    people, skipped = parse_rows(rows, hrow, cols, units)
    for p in people:
        enrich(p)
    return f, rows, sheet, hrow, cols, headers, units, people, skipped


def cmd_screen(a):
    f, rows, sheet, hrow, cols, headers, units, people, skipped = load(a)
    if not people:
        raise hk.UserError("表里没读到有效的达人行：确认有「达人」和「粉丝」两列，一行一个达人")

    for p in people:
        p["flags"] = []
    med_inter = statistics.median([p["inter"] for p in people if p.get("inter") is not None]) \
        if any(p.get("inter") is not None for p in people) else None
    med_price = price_medians(people)
    for p in people:
        p["flags"] = find_risks(p, med_inter, med_price)
    assign_scores(people, a.category)
    ranked = sorted(people, key=lambda x: (-x["total"], x["name"]))
    for i, p in enumerate(ranked, 1):
        p["rank"] = i
        p["why"] = reason_of(p, med_inter, med_price)

    budget = a.budget
    if budget is not None and budget <= 0:
        raise hk.UserError("--budget 要写正数，比如 --budget 5000")
    chosen, left = pick_budget(ranked, budget)

    # 报价谈判
    for p in ranked:
        med = med_price.get(p.get("bucket"))
        price = p.get("price") or 0
        if not price:
            p["target_price"] = None
            p["room"] = None
            p["talk"] = "先要报价"
            continue
        target = min(price, med[0]) if med else price * 0.85
        target = round(target / 100) * 100 if target >= 1000 else round(target)
        p["target_price"] = target
        p["room"] = (price - target) / price if price else None
        talk = []
        if med and price >= med[0] * TH["price_ratio"]:
            talk.append(f"高出同段中位数 {price / med[0] - 1:.0%}，按 {fmt_int(med[0])} 元开价，要求给近 30 天后台数据")
        elif med and price > med[0]:
            talk.append("略高于同段中位数，按中位数谈，换多一条或加投流授权")
        elif med:
            talk.append("已经在中位数以内，别再硬压，改谈权益：多一条、加二次授权")
        else:
            talk.append("同段样本不足，按报价让 15% 起步，先试一条小额")
        if p.get("inter") is not None and p["inter"] < TH["inter_low"]:
            talk.append("互动率偏低，先按纯佣或效果分成试一条")
        if p.get("rating") == "C":
            talk.append("总分为 C 级，除非压到 7 折以内，否则不建议")
        p["talk"] = "；".join(talk)

    outdir = Path(a.out_dir).expanduser() if getattr(a, "out_dir", None) else Path.cwd()
    xlsx_out = hk.new_path(outdir / "达人评分表.xlsx")
    docx_out = hk.new_path(outdir / "合作建议.docx")

    # 风险分组
    groups = {}
    for p in ranked:
        for x in p["flags"]:
            groups.setdefault(x["kind"], []).append({
                "name": p["name"], "platform": p.get("platform", "—"),
                "what": x["what"], "verify": x["verify"], "level": x["level"], "ask": x["ask"]})
    order = ["low_inter", "fan_surge", "mismatch_low", "mismatch_high", "price_high"]
    risk_groups = [{"title": f"{TYPE_NAME[k]}（{'✘ 必须核实' if groups[k][0]['level'] == '✘' else '⚠ 留意'}）",
                    "items": groups[k]} for k in order if k in groups]
    extra = []
    for g in risk_groups:
        for it in g["items"]:
            if it["ask"] not in extra:
                extra.append(it["ask"])

    total_fans = sum(p.get("fans") or 0 for p in ranked)
    chosen_price = sum(p.get("price") or 0 for p in chosen)
    chosen_fans = sum(p.get("fans") or 0 for p in chosen)
    avg_inter = (statistics.median([p["inter"] for p in chosen if p.get("inter") is not None])
                 if any(p.get("inter") is not None for p in chosen) else None)

    overview = [
        f"读到 {len(ranked)} 个达人，合计粉丝 {fmt_wan(total_fans)}，"
        f"触发风险提示 {sum(len(p['flags']) for p in ranked)} 条（{sum(1 for p in ranked if p['flags'])} 个达人）。",
    ]
    if budget is not None:
        overview.append(
            f"预算 {fmt_int(budget)} 元：按总分从高到低装进 {len(chosen)} 个达人，"
            f"合计报价 {fmt_int(chosen_price)} 元，覆盖粉丝 {fmt_wan(chosen_fans)}，"
            f"还剩 {fmt_int(left)} 元。"
            + (f"入选达人互动率中位数 {fmt_pct(avg_inter)}。" if avg_inter is not None else ""))
    if ranked:
        top = [p for p in ranked if p["rating"] == "A"][:2] or ranked[:2]
        overview.append("最值得谈的是：" + "；".join(
            f"{p['name']}（总分 {p['total']}，{p['rating']} 级，{fmt_int(p.get('price'))} 元）" for p in top) + "。")
    bad = [p for p in ranked if any(x["level"] == "✘" for x in p["flags"])]
    if bad:
        overview.append("签之前必须先核实的：" + "、".join(p["name"] for p in bad[:4])
                        + (" 等" if len(bad) > 4 else "") + "。核实方法见第四部分。")

    notes = []
    missing = [ROLE_NAME[r] for r in REQUIRED if r not in cols]
    if missing:
        notes.append("缺列：" + "、".join(missing) + "，对应的指标没算（见「评分排名」里的「—」）。")
    opt_missing = [ROLE_NAME[r] for r in OPTIONAL if r not in cols]
    if opt_missing:
        notes.append("没有这些列，所以没算：" + "、".join(opt_missing) + "。")
    if not a.category:
        notes.append("没指定 --category，粉丝匹配度不计分，它的 15 分权重按比例分给其他维度；"
                     "指定后会按类目重新打分。")
    if skipped:
        notes.append(f"跳过了 {len(skipped)} 行（没写达人名，或粉丝、播放、报价全空）。")
    notes.append(f"互动率中位数（本次名单）{fmt_pct(med_inter)}；同粉丝段报价中位数："
                 + ("、".join(f"{k} {fmt_int(v[0])} 元（{v[1]} 个）"
                              for k, v in sorted(med_price.items(), key=lambda x: BUCKETS.index(x[0])))
                    if med_price else "样本都不足 2 个，没比价") + "。")
    notes.append("分数是相对分：名单里加人减人，分数和排名都会变；跨名单比分数没有意义。")
    notes.append("没算的：粉丝真实度、粉丝画像和产品的重合度、历史带货款、内容调性、舆情风险、税务和发票。"
                 "这些要人工看，不是表能算出来的。")

    ctx = {
        "count": len(ranked), "source": f"{f.name}" + (f"（sheet：{sheet}）" if sheet else ""),
        "category": a.category, "budget_txt": f"{fmt_int(budget)} 元" if budget is not None else "未设",
        "chosen": chosen, "chosen_price": fmt_int(chosen_price),
        "med_price": med_price, "negotiate": [p for p in ranked if p.get("price")],
        "risk_groups": risk_groups, "questions": GENERAL_QUESTIONS, "extra_questions": extra,
        "overview": overview, "notes": notes,
    }
    write_xlsx(xlsx_out, ranked, rows, hrow, ctx)
    write_docx(docx_out, ctx)

    # 控制台
    print(f"达人筛选·合作评估　{f.name}（表头第 {hrow + 1} 行，{len(ranked)} 个达人"
          + (f"，sheet：{sheet}" if sheet else "") + "）")
    print("认出的列：" + "　".join(f"{ROLE_NAME[r]}={headers[cols[r]]}" for r in ROLES if r in cols))
    if any(u > 1 for u in units.values()):
        print("按表头单位换算过：" + "、".join(f"{ROLE_NAME[r]}×{int(u)}" for r, u in units.items() if u > 1))
    print(f"目标类目：{a.category or '未指定'}　｜　预算：{ctx['budget_txt']}　｜　"
          f"互动率中位数：{fmt_pct(med_inter)}")
    print()

    head = ["#", "达人", "平台", "粉丝", "报价", "互动率", "CPM", "CPE", "总分", "级", "风险"]
    brow = [[str(p["rank"]), p["name"][:12], (p.get("platform") or "—")[:5], fmt_wan(p.get("fans")),
             fmt_int(p.get("price")), fmt_pct(p.get("inter")), fmt_int(p.get("cpm")), fmt_x(p.get("cpe")),
             fmt_x(p["total"], 1), p["rating"],
             "；".join(f"{x['level']}{SHORT[x['kind']]}" for x in p["flags"]) or "—"] for p in ranked]
    print_table(head, brow)
    print()

    if budget is not None:
        if chosen:
            print(f"预算内推荐（{fmt_int(budget)} 元，装了 {len(chosen)} 个，合计 {fmt_int(chosen_price)} 元，剩 {fmt_int(left)} 元）：")
            for p in chosen:
                print(f"  {p['rank']:>2}. {p['name']}　{fmt_int(p.get('price'))} 元　总分 {p['total']}　{p['rating']} 级　{p['why']}")
        else:
            print(f"预算 {fmt_int(budget)} 元内没有能推荐的达人：报价都超预算，或者评分是 C 级、数据不全。先把预算放开看看全排名。")
        print()

    if risk_groups:
        print(f"风险提示 {sum(len(g['items']) for g in risk_groups)} 条（只做提示，不判造假）：")
        for g in risk_groups:
            for it in g["items"]:
                print(f"  {it['level']} {it['name']}：{it['what']}")
        print()

    print(f"已存：{xlsx_out}")
    print(f"      {docx_out}")
    print("下一步：核实第四部分列的数据；要汇报 PPT → hopkit-report-ppt；名单截图识别 → hopkit-table-scan。")
    return 0


def cmd_check(a):
    f, rows, sheet, hrow, cols, headers, units, people, skipped = load(a)
    data_rows = [i for i in range(hrow + 1, len(rows))
                 if rows[i] and any(c is not None and str(c).strip() != "" for c in rows[i])]
    print(f"检查：{f.name}（sheet：{sheet}，表头第 {hrow + 1} 行，数据 {len(data_rows)} 行）")
    print("认出的列：" + ("　".join(f"{ROLE_NAME[r]}={headers[cols[r]]}" for r in ROLES if r in cols)
                          or "一列都没认出来"))
    for r, u in units.items():
        if u > 1:
            print(f"　{ROLE_NAME[r]}按表头单位×{int(u)} 换算")
    print()

    issues = []
    if hrow > 0:
        print(f"· 表头在第 {hrow + 1} 行，前面 {hrow} 行当作标题跳过了；两行表头合并成一行更稳。\n")

    fixes = {
        "name": "加一列「达人」或「博主」，一行一个达人；没名字的行没法核对，也不知道跟谁谈。",
        "fans": "加一列「粉丝」或「粉丝数」；粉丝数是分档比价和播放/粉丝比的基础。",
        "views": "加一列「平均播放」或「平均阅读」；没有播放就算不了互动率、CPM、CPE。",
        "likes": "加一列「平均点赞」；互动率 = (赞 + 评) ÷ 播放。",
        "comments": "加一列「平均评论」；只有赞没有评，互动率会偏低。",
        "price": "加一列「报价」或「合作报价」；没有报价算不了 CPM、CPE，也排不了预算。",
    }
    for role in REQUIRED:
        if role not in cols:
            issues.append(("✘", f"没认出{ROLE_NAME[role]}列", fixes[role]))

    opt_tip = {
        "platform": "没有平台列，报告里不区分平台。",
        "growth": "没有涨粉列，「涨粉暴涨但互动不涨」这条规则查不了。",
        "category": "没有类目列，粉丝匹配度没法算。",
        "audience": "没有受众画像列，类目对不上时没法按受众兜底匹配。",
        "deals": "没有合作次数列，合作经验那 5 分不计。",
        "note": "没有备注列，报告里不带备注。",
    }
    for role in OPTIONAL:
        if role not in cols:
            issues.append(("·", f"没有{ROLE_NAME[role]}列", opt_tip[role]))

    # 空值 / 非数字
    for role in ROLES:
        if role not in cols:
            continue
        i = cols[role]
        blank, nonnum = [], []
        for rn in data_rows:
            r = rows[rn]
            cell = r[i] if i < len(r) else None
            if cell is None or str(cell).strip() == "":
                blank.append(rn + 1)
            elif role in NUM_ROLES and to_num(cell) is None:
                nonnum.append((rn + 1, str(cell)[:12]))
        if blank and role in REQUIRED:
            issues.append(("⚠", f"{ROLE_NAME[role]}列有 {len(blank)} 个空格子（第 "
                                 f"{'、'.join(str(x) for x in blank[:5])}{' 等' if len(blank) > 5 else ''} 行）",
                           "补上原数；确实拿不到的先空着并在备注里写原因，这一行对应的指标会显示「—」，"
                           "不会被当成 0 拉低排名。"))
        if nonnum:
            issues.append(("✘", f"{ROLE_NAME[role]}列有 {len(nonnum)} 个不是数字（第 "
                                 f"{'、'.join(str(x[0]) for x in nonnum[:5])} 行，如「{nonnum[0][1]}」）",
                           "去掉「元」「万」「，」「赞」「次」这些字符，只留数字；"
                           "「1.2万」这种写法认得，「1.2W」也认得，别写成「一万二」。"))

    # 粉丝为 0 / 报价为 0 / 播放为 0
    def zeros(role, label, why):
        if role not in cols:
            return
        hit = [p["row"] for p in people if p.get(role) == 0]
        if hit:
            issues.append(("✘", f"有 {len(hit)} 个{label}是 0（第 {'、'.join(str(x) for x in hit[:5])} 行）",
                           why))

    zeros("fans", "粉丝", "粉丝是 0 的话，播放/粉丝、粉丝段比价都算不出来；"
                          "确认是真 0 还是没填。刚起号确实可能是 0，那就填真实数并在备注里写「新号」。")
    zeros("price", "报价", "报价是 0 会被当成免费，CPM=0 直接排到第一，排名就歪了；"
                            "没谈过的填一个预估区间中值，并在备注里写「预估」。")
    zeros("views", "平均播放", "播放是 0 没法算互动率和 CPM；确认是没数据还是没填，没数据就把这一行留空并备注。")

    # 互动数大于播放
    bad = [(p["row"], p["inter_n"], p["views"]) for p in people
           if p.get("inter_n") is not None and p.get("views") and p["inter_n"] > p["views"]]
    if bad:
        issues.append(("✘", f"有 {len(bad)} 个达人的「点赞 + 评论」大于播放（第 "
                             f"{'、'.join(str(x[0]) for x in bad[:5])} 行，如 {fmt_int(bad[0][1])} > {fmt_int(bad[0][2])}）",
                           "播放是累计播放、赞评是单条峰值，或者两列不是同一个口径（比如播放取近 30 天、赞评取近 10 条）。"
                           "统一成同一批作品、同一个时间窗再填，否则互动率会大于 100%，CPM 也会算反。"))

    # 点赞单独大于播放
    if "likes" in cols and "views" in cols:
        bl = [p["row"] for p in people if p.get("likes") is not None and p.get("views")
              and p["likes"] > p["views"] and p.get("inter_n") is not None and p["inter_n"] == p["likes"]]
        if bl:
            issues.append(("⚠", f"有 {len(bl)} 个达人点赞数大于播放（第 {'、'.join(str(x) for x in bl[:5])} 行）",
                           "同上，多半是两列口径不一致；核对是不是把总点赞和平均播放填在了一起。"))

    # 负数
    neg = [(p["row"], r) for p in people for r in NUM_ROLES
           if p.get(r) is not None and p[r] < 0 and r != "growth"]
    if neg:
        roles = sorted({ROLE_NAME[r] for _, r in neg})
        issues.append(("⚠", f"有 {len(neg)} 个负值（{'、'.join(roles)}，第 "
                             f"{'、'.join(str(x[0]) for x in neg[:5])} 行）",
                           "粉丝、播放、报价都不能为负；掉粉请写在「近30天涨粉」里用负数，其他列查一下是不是填错了。"))
    gneg = [p["row"] for p in people if p.get("growth") is not None and p["growth"] < 0]
    if gneg:
        issues.append(("·", f"有 {len(gneg)} 个近 30 天掉粉（第 {'、'.join(str(x) for x in gneg[:5])} 行）",
                       "掉粉是真实信号，保留负数；涨粉健康度会按 -5% 和 -15% 两条线扣分。"))

    # 重复达人
    seen, dups = {}, []
    for p in people:
        k = (p.get("name") or "").strip().lower()
        if k in seen:
            dups.append((seen[k], p["row"], p["name"]))
        else:
            seen[k] = p["row"]
    if dups:
        issues.append(("✘", f"{len(dups)} 个达人重复出现（" +
                       "、".join(f"第 {a} 行和第 {b} 行都是「{c}」" for a, b, c in dups[:4]) + "）",
                       "同一达人在不同平台、不同账号要分开命名（如「小鹿-抖音」「小鹿-小红书」）；"
                       "如果只是导了两遍，删掉重复的，否则排名里会出现两条一样的。"))

    # 涨粉大于粉丝
    weird = [p["row"] for p in people if p.get("growth") is not None and p.get("fans")
             and p["growth"] >= p["fans"]]
    if weird:
        issues.append(("⚠", f"有 {len(weird)} 个达人的近 30 天涨粉接近或超过总粉丝（第 "
                             f"{'、'.join(str(x) for x in weird[:5])} 行）",
                       "要么粉丝数是 30 天前的旧数，要么涨粉填成了别的窗口（比如近 90 天）；核对一下时间窗。"))

    # 缺行
    if skipped:
        issues.append(("⚠", f"有 {len(skipped)} 行没进分析（第 "
                             f"{'、'.join(str(x[0]) for x in skipped[:5])} 行：" +
                       "、".join(sorted({x[1] for x in skipped})) + "）",
                       "补上达人名和至少粉丝/播放/报价里的一个数，否则这一行参与不了排名。"))

    # 报价单位
    prices = [p["price"] for p in people if p.get("price")]
    if prices:
        med = statistics.median(prices)
        has_wan = any(units.get("price", 1) > 1 for _ in [0])
        if 0 < med < 50 and not has_wan:
            issues.append(("⚠", f"报价中位数只有 {med:.0f}，像是用「万元」记的",
                           "如果单位是万元，表头改成「报价（万元）」，技能会自动乘 10000；"
                           "不改的话 CPM、CPE 会小 10000 倍，预算也会算错。"))

    # 同段样本
    g = {}
    for p in people:
        if p.get("price") and p.get("bucket"):
            g.setdefault(p["bucket"], []).append(p["price"])
    thin = [k for k in BUCKETS if k in g and len(g[k]) < 2]
    if thin:
        issues.append(("·", "这些粉丝段样本少于 2 个，比价会跳过：" + "、".join(thin),
                       "同一粉丝段至少放 2 个达人才能算中位数；样本少的时候「报价虚高」这条查不出来，"
                       "补几个同段达人，或者手动拿刊例价对比。"))

    for lv, title, fix in issues:
        print(f"{lv} {title}")
        print(f"   怎么补：{fix}\n")
    cat_tip = " --category 美妆" if "category" in cols else ""
    if not issues:
        print(f"✔ 没查出明显问题，可以直接跑：screen {f.name}{cat_tip}")
    else:
        n_bad = sum(1 for x in issues if x[0] == "✘")
        if n_bad:
            print(f"共 {len(issues)} 条：✘ {n_bad} 条要先改，其余留意。改完再跑 check {f.name}。")
        else:
            print(f"共 {len(issues)} 条：没有必须先改的，可以直接跑：screen {f.name}{cat_tip}")
    return 0


SAMPLE = [
    # 达人, 平台, 粉丝, 近30天涨粉, 平均播放, 平均点赞, 平均评论, 报价, 类目, 受众画像, 合作次数, 备注
    ("林小满", "小红书", 182000, 6000, 68000, 4200, 380, 9800, "美妆", "18-30岁女性，一二线城市", 4, "老客户，出片快"),
    ("小鹿不睡觉", "抖音", 520000, 9000, 90000, 700, 80, 15000, "美妆", "18-25岁女性，学生党", 2, "报价含一条短视频"),
    ("阿蓝的梳妆台", "小红书", 96000, 3200, 41000, 2600, 240, 5200, "美妆", "25-35岁女性，宝妈居多", 6, "主打成分测评"),
    ("美妆阿May", "抖音", 100000, 26000, 52000, 780, 90, 6000, "美妆", "18-24岁女性", 0, "近一个月爆过一条"),
    ("成分党Vivi", "小红书", 310000, 8000, 120000, 9600, 720, 12000, "美妆", "25-40岁女性，成分党", 8, "报价可谈打包"),
    ("老周说护肤", "B站", 88000, 1500, 22000, 1400, 160, 3800, "护肤", "20-30岁男性为主", 3, "长视频，制作周期 2 周"),
    ("大表姐测评", "抖音", 1000000, 15000, 18000, 620, 40, 26000, "美妆", "全年龄女性", 1, "粉丝多但播放低"),
    ("甜妹日常", "小红书", 45000, 5500, 62000, 4300, 520, 3200, "美妆", "18-25岁女性", 2, "互动好，粉丝少"),
    ("素人南南", "小红书", 12000, 2600, 26000, 2100, 240, 1500, "美妆", "学生党，18-22岁", 0, "新号，报价低"),
    ("男闺蜜说彩妆", "抖音", 260000, 4000, 95000, 5100, 430, 12000, "彩妆", "18-28岁女性", 5, "口播为主"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "达人示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "达人名单"
    ws["A1"] = "示例达人名单（数字是编的，只用来试 screen / check）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["达人", "平台", "粉丝", "近30天涨粉", "平均播放", "平均点赞", "平均评论",
            "报价", "内容类目", "受众画像", "合作次数", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, row in enumerate(SAMPLE, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if h in ("粉丝", "近30天涨粉", "平均播放", "平均点赞", "平均评论", "报价") or j in (3, 4, 5, 6, 7, 8):
                c.number_format = "#,##0"
    for j, w in enumerate([16, 9, 11, 12, 12, 11, 11, 10, 11, 24, 10, 22], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    wb.save(str(out))
    print(f"已存：{out}")
    print("这份示例里故意留了 3 个异常（其余 7 个是正常达人的样子）：")
    print("  · 小鹿不睡觉：52 万粉丝，互动率 0.87%（(700+80)÷90000），低于 1% → ✘ 互动率偏低")
    print("  · 美妆阿May：10 万粉丝，近 30 天涨 2.6 万（涨粉率 35%），互动率只有 1.67% → ⚠ 涨粉暴涨但互动不涨")
    print("  · 大表姐测评：100 万粉丝，平均播放只有 1.8 万（播放/粉丝 1.8%）→ ✘ 粉丝与播放严重不匹配")
    print("\n接着跑：check 达人示例.xlsx　和　screen 达人示例.xlsx --budget 5000 --category 美妆")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读达人表、能写评分表")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写合作建议")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="is.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("screen", help="读达人名单，打分排名，出评分表 Excel 和合作建议 Word")
    c.add_argument("file")
    c.add_argument("--budget", type=float, help="预算（元），按总分从高到低往预算里装")
    c.add_argument("--category", help="目标类目，如 美妆；用来算粉丝匹配度")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c = s.add_parser("check", help="数据质量检查：缺列、非数字、粉丝为 0、报价为 0、互动数大于播放")
    c.add_argument("file")
    c.add_argument("--sheet")
    c = s.add_parser("sample", help="出一份 10 个达人的示例名单（故意留 3 个异常）")
    c.add_argument("--out")
    return hk.run(p, {"screen": cmd_screen, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
