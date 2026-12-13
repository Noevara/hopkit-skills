"""亚马逊评论分析：读评论导出（ASIN、星级、标题、正文、日期、变体、有用数、是否 verified），
算评分分布、平均分、好评率、差评率、verified 占比、按月趋势，按内置关键词规则归类九个主题并算
差评中的占比，对比变体，标出重复正文、单日集中、星级与正文不符；出评论分析、差评主题表、
异常评论清单三个 Excel。只做统计和归类，不生成评论、不建议刷评。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("这是你自己导出的评论数据在本机的统计和归类：只算表里有的评论，不抓平台数据、不判断真假；"
            "主题是按关键词命中归的类，一条评论可能同时命中好几个主题，比例会超过 100%。")

GOOD = (4, 5)
BAD = (1, 2)
CONC_MIN = 5          # 单日至少这么多条才看集中度
CONC_RATIO = Decimal("0.1")   # 并且要占到总评论数的 10% 以上
SNIPPET = 60
R4 = Decimal("0.0001")

# ---------- 主题关键词（中文 + 英文，英文统一小写匹配） ----------

THEMES = [
    ("质量/做工", (
        "质量", "做工", "材质", "用料", "手感", "廉价", "劣质", "粗糙", "掉漆", "开线", "断裂",
        "是坏的", "用坏了", "用两天就坏", "变形", "瑕疵", "次品", "起球", "脱线", "薄", "结实", "厚实",
        "quality", "cheap", "flimsy", "defective", "broke", "broken", "fell apart", "cracked",
        "durable", "sturdy", "material", "poorly made")),
    ("尺寸/版型", (
        "尺寸", "尺码", "大小", "偏大", "偏小", "太大", "太小", "版型", "合身", "不合身",
        "偏长", "偏短", "偏宽", "偏窄", "紧", "松",
        "size", "sizing", "fit", "fits", "fitted", "too big", "too small", "runs small",
        "runs large", "length", "width", "tight", "loose")),
    ("物流/配送", (
        "物流", "快递", "配送", "发货", "到货", "运输", "延误", "太慢", "没收到", "送错", "拒收",
        "shipping", "delivery", "delivered", "arrived", "late", "delayed", "courier",
        "tracking", "fast shipping", "shipped")),
    ("包装", (
        "包装", "盒子", "外包装", "压坏", "密封", "泡沫", "箱子", "破损", "漏",
        "packaging", "package", "box", "packing", "bubble wrap", "sealed", "damaged box")),
    ("客服/售后", (
        "客服", "售后", "退货", "退款", "换货", "回复", "态度", "沟通", "解决", "处理",
        "customer service", "support", "return", "refund", "exchange", "responded", "reply",
        "warranty", "service")),
    ("色差/外观", (
        "色差", "颜色", "外观", "好看", "颜值", "掉色", "褪色", "和图片", "实物", "光泽", "款式",
        "color", "colour", "appearance", "looks", "looks different", "picture", "photo",
        "shade", "fade", "pretty", "ugly")),
    ("功能/效果", (
        "功能", "效果", "好用", "不好用", "没用", "失灵", "故障", "电池", "续航", "充电", "噪音",
        "漏水", "卡顿", "异味", "function", "works", "worked", "doesn't work", "stopped working",
        "battery", "charge", "charging", "noisy", "leak", "leaking", "smell", "performance")),
    ("价格/性价比", (
        "价格", "价钱", "性价比", "贵", "便宜", "划算", "不值", "这个价",
        "price", "priced", "value", "expensive", "overpriced", "worth")),
    ("说明书", (
        "说明书", "说明", "安装", "组装", "图纸", "教程", "不会用", "看不懂", "少了螺丝",
        "manual", "instructions", "instruction", "assembly", "assemble", "guide",
        "directions", "unclear")),
]
THEME_NOTE = {
    "质量/做工": "提到最多的主题：好评多说明卖点在这里，把材质和工艺写进主图和 A+ 页；差评里提到的那几条按批次查",
    "尺寸/版型": "尺寸问题要找版师核数据：详情页补实测表（肩宽/胸围/衣长），标签写清偏大偏小",
    "物流/配送": "物流慢不是产品问题但会算到评分上：换承运商、缩短备货时间、详情页写清发货时效",
    "包装": "包装破损多用在路上：加厚外箱、易碎品加泡沫，同时在后台对破损单做补发",
    "客服/售后": "客服和退换货是口碑分水岭：把退货流程、响应时效写进详情页，差评逐条回复",
    "色差/外观": "色差靠实拍图和视频解决：补自然光实拍、加一条「实物颜色」说明，别用渲染图",
    "功能/效果": "功能问题是硬伤：先按型号/批次统计，确认是设计问题还是个体不良，再决定召回或换货",
    "价格/性价比": "性价比差的评价说明定价和感知价值不匹配：要么给赠品/组合装，要么重新讲清楚贵在哪",
    "说明书": "说明书看不懂会直接变成退货：补图文安装步骤、二维码视频教程，检查配件清单",
}

# ---------- 表头 ----------

REV_ALIASES = {
    "asin": ("ASIN", "asin", "商品ASIN", "商品编号", "子体ASIN", "SKU", "商品编码"),
    "star": ("星级", "评分", "星星", "星级评分", "分数", "打分", "rating", "stars", "star"),
    "title": ("标题", "评论标题", "标题/摘要", "评价标题", "title", "summary", "摘要"),
    "body": ("正文", "评论内容", "评论正文", "内容", "评价内容", "body", "review", "review text", "text"),
    "date": ("日期", "评论日期", "评价日期", "评论时间", "时间", "date", "review date"),
    "variant": ("变体", "规格", "颜色/尺寸", "颜色尺寸", "款式", "型号", "variant", "style", "color size"),
    "helpful": ("有用数", "有用", "有用票", "点赞数", "有帮助", "helpful", "helpful votes", "votes"),
    "verified": ("是否verified", "是否验证购买", "验证购买", "已验证购买", "verified", "verified purchase",
                 "是否已验证"),
}
REV_ORDER = ["asin", "star", "title", "body", "date", "variant", "helpful", "verified"]
REV_NAME = {"asin": "ASIN", "star": "星级", "title": "标题", "body": "正文", "date": "日期",
            "variant": "变体", "helpful": "有用数", "verified": "是否 verified"}

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)
CN_NUM = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "1": 1, "2": 2, "3": 3, "4": 4, "5": 5}

NEG_WORDS = ("太差", "很差", "差评", "质量差", "效果差", "服务差", "不好", "不行", "失望", "退货",
             "退款", "退掉", "坏了", "坏掉", "垃圾", "后悔", "不值", "上当", "骗", "劣质",
             "无法使用", "不能用", "瑕疵", "破损", "漏", "假",
             "terrible", "awful", "garbage", "disappointed", "disappointing", "refund", "return",
             "broken", "waste of money", "poor", "bad")
NEG_SAFE = ("差不多", "差异", "差价", "时差", "误差", "出差", "差别")   # 这些词里的「差」不是差评
POS_WORDS = ("很好", "喜欢", "满意", "推荐", "不错", "棒", "惊喜", "回购", "值得", "好用", "好看",
             "great", "love", "perfect", "excellent", "happy", "recommend", "good")


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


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


def score_rev(cols):
    if "star" not in cols:
        return -1
    if "body" not in cols and "title" not in cols:
        return -1
    return len(cols) * 2 + (4 if "date" in cols else 0) + (3 if "variant" in cols else 0)


def find_header(rows, aliases, order, score):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = score(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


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
    m = DATE_RE.search(str(v).strip())
    if not m:
        return None
    try:
        if m.group("y4"):
            return date(int(m.group("y4")), int(m.group("m4")), int(m.group("d4")))
        return date(int(m.group("y8")), int(m.group("m8")), int(m.group("d8")))
    except ValueError:
        return None


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, Decimal):
        return v
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip().replace(",", "").replace("，", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--"):
        return None
    mult = Decimal(1)
    for suf, m in (("万", Decimal(10000)), ("千", Decimal(1000)),
                   ("k", Decimal(1000)), ("K", Decimal(1000))):
        if s.endswith(suf):
            s, mult = s[:-len(suf)], m
            break
    s = s.rstrip("%+")
    try:
        return Decimal(s) * mult
    except InvalidOperation:
        return None


def parse_star(v):
    """1–5 星；认 5、5.0、五星、5 星、5 out of 5；0 和空、认不出的返回 None"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        x = int(round(float(v)))
        return x if 1 <= x <= 5 else None
    s = str(v).strip()
    m = re.search(r"([一二三四五])星", s)
    if m:
        return CN_NUM[m.group(1)]
    n = to_num(re.search(r"\d+(?:\.\d+)?", s).group(0)) if re.search(r"\d+(?:\.\d+)?", s) else None
    if n is None:
        return None
    x = int(n.to_integral_value(rounding=ROUND_HALF_UP))
    return x if 1 <= x <= 5 else None


def parse_verified(v):
    if v is None or isinstance(v, bool):
        return v if isinstance(v, bool) else None
    if isinstance(v, (int, float)):
        if v == 1:
            return True
        if v == 0:
            return False
        return None
    s = norm(v)
    if not s:
        return None
    if s in ("是", "y", "yes", "true", "1", "已验证", "验证购买", "已购买", "verified",
             "verifiedpurchase", "是（已验证购买）"):
        return True
    if s in ("否", "n", "no", "false", "0", "未验证", "没有", "不是"):
        return False
    if "verified" in s and ("not" in s or "un" in s):
        return False
    if "verified" in s or "验证" in s:
        return True
    return None


def q(x, nd=R4):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(nd, rounding=ROUND_HALF_UP)


def pct(x, nd=2):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def div(a, b):
    if a is None or b is None or b == 0:
        return None
    return Decimal(a) / Decimal(b)


def fmt_int(x):
    return "—" if x is None else f"{int(x):,}"


def text_of(s):
    return (str(s or "")).strip()


def snip(s, n=SNIPPET):
    s = re.sub(r"\s+", " ", text_of(s))
    return s if len(s) <= n else s[:n] + "…"


def has_neg(text):
    t = text.lower()
    for w in NEG_SAFE:
        t = t.replace(w, " ")
    if "差" in t:
        return True
    return any(w in t for w in NEG_WORDS if w != "差")


def has_pos(text):
    t = text.lower()
    return any(w in t for w in POS_WORDS)


def themes_of(text):
    t = text.lower()
    hits = []
    for name, words in THEMES:
        for w in words:
            if w in t:
                hits.append(name)
                break
    return hits


# ---------- 解析 ----------

def parse_reviews(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        title = text_of(g("title"))
        body = text_of(g("body"))
        if not title and not body and g("star") is None:
            continue
        if (title or body).startswith(("合计", "小计", "总计", "平均")):
            continue
        out.append({
            "row": i + 1,
            "asin": text_of(g("asin")),
            "star_raw": g("star"),
            "star": parse_star(g("star")),
            "title": title,
            "body": body,
            "date": parse_date(g("date")),
            "variant": text_of(g("variant")),
            "helpful": to_num(g("helpful")),
            "verified": parse_verified(g("verified")),
            "verified_raw": g("verified"),
        })
    return out


# ---------- 计算 ----------

def analyze(reviews, conc_min=CONC_MIN, conc_ratio=CONC_RATIO):
    rows = [dict(r) for r in reviews]
    problems = []

    def add(lv, who, row, what, fix):
        problems.append({"lv": lv, "who": who, "row": row, "what": what, "fix": fix})

    for r in rows:
        if r["star"] is None:
            add("✘", r["asin"] or "评论", r["row"],
                f"星级认不出：{r['star_raw'] if r['star_raw'] is not None else '（空）'}",
                "星级只能填 1–5 的整数（5、4.0、五星 也认）；星级是所有统计的地基，不能空着")
        if not r["body"] and not r["title"]:
            add("⚠", r["asin"] or "评论", r["row"], "标题和正文都空着",
                "只有星级的评论没法做主题分析；能补就补，补不了的知道它只贡献了分数")
        if r["date"] is None:
            add("⚠", r["asin"] or "评论", r["row"], "日期认不出",
                "改成 2026-11-05、2026/11/5、2026年11月5日、20261105 或 Excel 日期；按月趋势要用它")
        r["text"] = (r["title"] + " " + r["body"]).strip()
        r["themes"] = themes_of(r["text"])
        r["neg"] = has_neg(r["text"])
        r["pos"] = has_pos(r["text"])
        r["month"] = r["date"].strftime("%Y-%m") if r["date"] else None

    graded = [r for r in rows if r["star"] is not None]
    n = len(graded)
    if not graded:
        raise hk.UserError("一条有效星级都没有：先确认「星级」那一列是不是填的 1–5")

    dist = {s: 0 for s in range(1, 6)}
    for r in graded:
        dist[r["star"]] += 1
    total_star = sum(r["star"] for r in graded)
    avg_star = Decimal(total_star) / n
    good = sum(dist[s] for s in GOOD)
    bad = sum(dist[s] for s in BAD)
    mid = dist[3]

    ver_yes = [r for r in graded if r["verified"] is True]
    ver_no = [r for r in graded if r["verified"] is False]
    ver_unk = [r for r in graded if r["verified"] is None]
    ver_share = div(len(ver_yes), n)
    avg_yes = (Decimal(sum(r["star"] for r in ver_yes)) / len(ver_yes)) if ver_yes else None
    avg_no = (Decimal(sum(r["star"] for r in ver_no)) / len(ver_no)) if ver_no else None

    # 主题
    theme_rows = []
    bad_rows = [r for r in graded if r["star"] in BAD]
    for name, words in THEMES:
        hit = [r for r in graded if name in r["themes"]]
        hit_bad = [r for r in hit if r["star"] in BAD]
        hit_good = [r for r in hit if r["star"] in GOOD]
        theme_rows.append({
            "name": name, "all": len(hit), "bad": len(hit_bad), "good": len(hit_good),
            "share": div(len(hit), n), "bad_share": div(len(hit_bad), len(bad_rows)),
            "avg": (Decimal(sum(r["star"] for r in hit)) / len(hit)) if hit else None,
            "examples": hit_bad[:3], "words": words,
        })
    theme_rows.sort(key=lambda t: (-t["bad"], -t["all"], t["name"]))

    # 月份
    months = {}
    for r in graded:
        if not r["month"]:
            continue
        m = months.setdefault(r["month"], {"n": 0, "star": 0, "bad": 0, "good": 0,
                                           "ver": 0, "ver_n": 0})
        m["n"] += 1
        m["star"] += r["star"]
        m["bad"] += 1 if r["star"] in BAD else 0
        m["good"] += 1 if r["star"] in GOOD else 0
        if r["verified"] is not None:
            m["ver_n"] += 1
            m["ver"] += 1 if r["verified"] else 0
    month_rows = []
    for k in sorted(months):
        m = months[k]
        month_rows.append({"month": k, "n": m["n"], "avg": Decimal(m["star"]) / m["n"],
                           "good": m["good"], "bad": m["bad"],
                           "bad_share": div(m["bad"], m["n"]),
                           "ver": m["ver"], "ver_share": div(m["ver"], m["ver_n"])})

    # 变体
    has_variant = any(r["variant"] for r in graded)
    variants = {}
    for r in graded:
        k = r["variant"] or "（未填变体）"
        v = variants.setdefault(k, {"name": k, "n": 0, "star": 0, "bad": 0, "good": 0,
                                    "ctx": [], "ver": 0, "ver_n": 0, "helpful": Decimal(0)})
        v["n"] += 1
        v["star"] += r["star"]
        v["bad"] += 1 if r["star"] in BAD else 0
        v["good"] += 1 if r["star"] in GOOD else 0
        v["ctx"].append(r["text"])
        if r["verified"] is not None:
            v["ver_n"] += 1
            v["ver"] += 1 if r["verified"] else 0
        v["helpful"] += r["helpful"] or Decimal(0)
    variant_rows = []
    for v in variants.values():
        variant_rows.append({
            "name": v["name"], "n": v["n"], "share": div(v["n"], n),
            "avg": Decimal(v["star"]) / v["n"],
            "good_share": div(v["good"], v["n"]), "bad_share": div(v["bad"], v["n"]),
            "ver_share": div(v["ver"], v["ver_n"]), "helpful": div(v["helpful"], v["n"]),
        })
    variant_rows.sort(key=lambda v: (-v["n"], v["name"]))

    # 异常：重复正文
    seen = {}
    for r in graded:
        key = re.sub(r"[\s\W_]+", "", (r["body"] or r["title"]).lower())
        if len(key) < 12:
            continue
        seen.setdefault(key, []).append(r)
    dup_groups = [v for v in seen.values() if len(v) > 1]
    for group in dup_groups:
        rws = "、".join(str(x["row"]) for x in group)
        add("⚠", group[0]["asin"] or "评论", group[0]["row"],
            f"正文完全重复 {len(group)} 条（第 {rws} 行）",
            "同一段话出现多次，多半是复制粘贴或刷评；做主题统计前先确认是不是同一个人重复提交")

    # 异常：单日集中
    by_day = {}
    for r in graded:
        if r["date"]:
            by_day.setdefault(r["date"], []).append(r)
    limit = max(conc_min, int((Decimal(n) * conc_ratio).to_integral_value(rounding=ROUND_HALF_UP)))
    hot_days = []
    for d, rs in sorted(by_day.items()):
        if len(rs) >= limit:
            hot_days.append((d, rs))
            add("⚠", "日期", rs[0]["row"],
                f"{d} 一天有 {len(rs)} 条评论（占 {pct(div(len(rs), n))}，超过 {limit} 条的门槛）",
                "同一天涌进来这么多，可能是活动、补评或异常时段；看那天的星级是不是特别整齐")

    # 异常：星级与正文不符
    for r in graded:
        if r["star"] == 5 and r["neg"] and not r["pos"]:
            add("⚠", r["asin"] or "评论", r["row"],
                f"5 星，但正文是负面描述：{snip(r['text'], 40)}",
                "星级和文字打架：要么星级填错，要么是为了返现改的星；统计时按星级算，心里要知道这条不算好评")
        elif r["star"] in BAD and r["pos"] and not r["neg"]:
            add("·", r["asin"] or "评论", r["row"],
                f"{r['star']} 星，但正文没有负面描述：{snip(r['text'], 40)}",
                "可能是点错了星，也可能是「先好评后改星」；看一眼，别当典型差评用")

    order = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: (order[p["lv"]], p["row"] or 0))

    asins = sorted({r["asin"] for r in graded if r["asin"]})
    dated = sorted(r["date"] for r in graded if r["date"])
    best_v = max(variant_rows, key=lambda v: v["avg"]) if variant_rows else None
    worst_v = min(variant_rows, key=lambda v: v["avg"]) if variant_rows else None

    return {
        "rows": rows, "n": n, "dist": dist, "avg": avg_star,
        "good": good, "bad": bad, "mid": mid,
        "good_share": div(good, n), "bad_share": div(bad, n), "mid_share": div(mid, n),
        "ver_yes": len(ver_yes), "ver_no": len(ver_no), "ver_unk": len(ver_unk),
        "ver_share": ver_share, "avg_yes": avg_yes, "avg_no": avg_no,
        "themes": theme_rows, "months": month_rows, "variants": variant_rows,
        "has_variant": has_variant, "best_v": best_v, "worst_v": worst_v,
        "asins": asins, "first": dated[0] if dated else None,
        "last": dated[-1] if dated else None,
        "dup_groups": dup_groups, "hot_days": hot_days, "conc_limit": limit,
        "problems": problems,
        "helpful_sum": sum((r["helpful"] or Decimal(0)) for r in graded),
    }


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.%]+", str(v)))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def _styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    return {
        "head": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "thin": Side(style="thin", color="B0B0B0"),
        "center": Alignment(horizontal="center", vertical="center"),
    }


def build_analysis(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font
    from openpyxl.utils import get_column_letter

    st = _styles()
    head_fill, green, center = st["head"], st["green"], st["center"]

    def box(r, c):
        return f"{r}{c}"

    wb = Workbook()
    ws = wb.active
    ws.title = "总览"
    ws["A1"] = f"评论分析（{meta['title']}）"
    ws["A1"].font = Font(bold=True, size=13)
    ws.merge_cells("A1:C1")
    ws["A2"] = meta["note"]
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells("A2:C2")
    ws.row_dimensions[2].height = 32

    items = []

    def sec(t):
        items.append(("##", t, ""))

    def kv(k, v, n=""):
        items.append((k, v, n))

    sec("一、规模")
    kv("评论数", f"{res['n']} 条", "只算星级能认出来的")
    kv("ASIN", f"{len(res['asins'])} 个" + ("：" + "、".join(res["asins"][:6]) if res["asins"] else ""),
       "表里出现过的商品编号")
    kv("日期范围", f"{res['first']} ~ {res['last']}" if res["first"] else "—",
       f"覆盖 {len(res['months'])} 个月")
    kv("有用数合计", fmt_int(res["helpful_sum"]), "所有评论的「有用」票数相加")

    sec("二、评分")
    kv("平均分", f"{res['avg']:.2f}", "1–5 星的算术平均")
    kv("好评率（4–5 星）", pct(res["good_share"], 1), f"{res['good']} 条")
    kv("中评率（3 星）", pct(res["mid_share"], 1), f"{res['mid']} 条")
    kv("差评率（1–2 星）", pct(res["bad_share"], 1), f"{res['bad']} 条")
    dist_txt = "　".join(f"{s} 星 {res['dist'][s]} 条" for s in (5, 4, 3, 2, 1))
    kv("评分分布", dist_txt, "明细和占比见「评分分布」")

    sec("三、verified")
    kv("verified 占比", pct(res["ver_share"], 1), f"{res['ver_yes']} 条已验证购买")
    kv("未验证 / 未知", f"{res['ver_no']} 条 / {res['ver_unk']} 条",
       "未知是这一列空着：既不算已验证，也不算未验证，分母还是全部评论")
    kv("已验证平均分", f"{res['avg_yes']:.2f}" if res["avg_yes"] is not None else "—",
       f"未验证 {res['avg_no']:.2f}" if res["avg_no"] is not None else "没有未验证的评论可对比")

    sec("四、差评主题（按差评里提及次数排）")
    for t in res["themes"][:5]:
        kv(f"　{t['name']}", f"全部提及 {t['all']} 次　差评里 {t['bad']} 次（{pct(t['bad_share'], 1)}）",
           f"提及的评论平均 {t['avg']:.2f} 星" if t["avg"] is not None else "")

    sec("五、变体")
    if res["has_variant"]:
        kv("变体数", f"{len(res['variants'])} 个", "")
        kv("最好", f"{res['best_v']['name']}（{res['best_v']['avg']:.2f} 星）" if res["best_v"] else "—",
           f"{res['best_v']['n']} 条" if res["best_v"] else "")
        kv("最差", f"{res['worst_v']['name']}（{res['worst_v']['avg']:.2f} 星）" if res["worst_v"] else "—",
           f"差评率 {pct(res['worst_v']['bad_share'], 1)}" if res["worst_v"] else "")
    else:
        kv("变体", "表里没有变体列", "想按颜色/尺寸对比，把变体列补上再跑")

    sec("六、数据质量")
    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    kv("问题", f"✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条", "明细见《异常评论清单.xlsx》")
    kv("重复正文", f"{len(res['dup_groups'])} 组", "整段正文完全一样的")
    kv("单日集中", f"{len(res['hot_days'])} 天", f"一天 ≥ {res['conc_limit']} 条")
    kv("口径", DISCLAIM, "")

    r = 4
    for a, b, c in items:
        if a == "##":
            ws.cell(r, 1, b).font = Font(bold=True, size=11)
            ws.cell(r, 1).fill = green
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
            r += 1
            continue
        ws.cell(r, 1, a)
        ws.cell(r, 2, b)
        ws.cell(r, 3, c)
        ws.cell(r, 3).alignment = Alignment(wrap_text=True, vertical="top")
        r += 1
    for j, w in enumerate([24, 46, 58], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    # 评分分布
    ws2 = wb.create_sheet("评分分布")
    head = ["星级", "条数", "占比", "累计占比", "平均有用数", "verified 数", "一句话"]
    for j, h in enumerate(head, 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
    NOTE = {5: "最值钱的资产：找出这些评论里提到的点，标题和 A+ 页面照着写",
            4: "只差一点：看正文里还缺什么，改完能变 5 星",
            3: "最危险的一档：不痛不痒的评价会拖平均分，也会挡住购买",
            2: "差评：逐条看主题，能改的先改，改不了的回复解释",
            1: "差评：优先看有没有安全/功能问题，必要时主动联系退换"}
    cum = 0
    r = 2
    for s in (5, 4, 3, 2, 1):
        cnt = res["dist"][s]
        cum += cnt
        rs = [x for x in res["rows"] if x["star"] == s]
        helpful = sum((x["helpful"] or Decimal(0)) for x in rs)
        ver = sum(1 for x in rs if x["verified"] is True)
        ws2.cell(r, 1, f"{s} 星")
        ws2.cell(r, 2, cnt)
        ws2.cell(r, 3, float(div(cnt, res["n"])) if res["n"] else 0).number_format = "0.00%"
        ws2.cell(r, 4, float(div(cum, res["n"])) if res["n"] else 0).number_format = "0.00%"
        ws2.cell(r, 5, float(q(div(helpful, cnt))) if cnt else None).number_format = "0.00"
        ws2.cell(r, 6, ver)
        ws2.cell(r, 7, NOTE[s])
        r += 1
    r += 1
    ws2.cell(r, 1, "合计").font = Font(bold=True)
    ws2.cell(r, 2, res["n"]).font = Font(bold=True)
    ws2.cell(r, 3, 1.0).number_format = "0.00%"
    ws2.cell(r, 4, 1.0).number_format = "0.00%"
    ws2.cell(r, 6, res["ver_yes"])
    for j in range(1, 8):
        ws2.cell(r, j).fill = green
    for j, w in enumerate([9, 8, 9, 10, 12, 11, 56], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    # 主题词频
    ws3 = wb.create_sheet("主题词频")
    head3 = ["主题", "全部提及", "占全部评论", "差评里提及", "占差评", "好评里提及", "提及评论平均分", "建议动作"]
    for j, h in enumerate(head3, 1):
        c = ws3.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
    for i, t in enumerate(res["themes"], 2):
        ws3.cell(i, 1, t["name"])
        ws3.cell(i, 2, t["all"])
        ws3.cell(i, 3, float(t["share"]) if t["share"] is not None else None).number_format = "0.00%"
        ws3.cell(i, 4, t["bad"])
        ws3.cell(i, 5, float(t["bad_share"]) if t["bad_share"] is not None else None).number_format = "0.00%"
        ws3.cell(i, 6, t["good"])
        c = ws3.cell(i, 7, float(t["avg"]) if t["avg"] is not None else None)
        c.number_format = "0.00"
        ws3.cell(i, 8, THEME_NOTE.get(t["name"], ""))
        ws3.cell(i, 8).alignment = Alignment(wrap_text=True, vertical="top")
        if t["bad_share"] is not None and t["bad_share"] >= Decimal("0.3"):
            ws3.cell(i, 5).fill = st["red"]
        elif t["bad"]:
            ws3.cell(i, 5).fill = st["yellow"]
    ws3.cell(len(res["themes"]) + 3, 1, "说明：一条评论可能同时命中多个主题，所以各主题的占比加起来会超过 100%。")
    ws3.merge_cells(start_row=len(res["themes"]) + 3, start_column=1,
                    end_row=len(res["themes"]) + 3, end_column=8)
    for j, w in enumerate([14, 10, 12, 12, 10, 12, 15, 58], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    # 月度趋势
    ws4 = wb.create_sheet("月度趋势")
    head4 = ["月份", "评论数", "平均分", "好评数", "差评数", "差评率", "verified 数", "verified 占比"]
    for j, h in enumerate(head4, 1):
        c = ws4.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
    for i, m in enumerate(res["months"], 2):
        ws4.cell(i, 1, m["month"])
        ws4.cell(i, 2, m["n"])
        ws4.cell(i, 3, float(m["avg"])).number_format = "0.00"
        ws4.cell(i, 4, m["good"])
        ws4.cell(i, 5, m["bad"])
        ws4.cell(i, 6, float(m["bad_share"]) if m["bad_share"] is not None else None).number_format = "0.00%"
        ws4.cell(i, 7, m["ver"])
        ws4.cell(i, 8, float(m["ver_share"]) if m["ver_share"] is not None else None).number_format = "0.00%"
    if not res["months"]:
        ws4.cell(2, 1, "（没有能认出来的日期）")
    for j, w in enumerate([11, 9, 9, 9, 9, 10, 12, 14], 1):
        ws4.column_dimensions[get_column_letter(j)].width = w

    # 变体对比
    ws5 = wb.create_sheet("变体对比")
    head5 = ["变体", "评论数", "占比", "平均分", "好评率", "差评率", "verified 占比", "平均有用数"]
    for j, h in enumerate(head5, 1):
        c = ws5.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
    if not res["has_variant"]:
        ws5.cell(2, 1, "（表里没有变体列）")
    for i, v in enumerate(res["variants"] if res["has_variant"] else [], 2):
        ws5.cell(i, 1, v["name"])
        ws5.cell(i, 2, v["n"])
        ws5.cell(i, 3, float(v["share"]) if v["share"] is not None else None).number_format = "0.00%"
        ws5.cell(i, 4, float(v["avg"])).number_format = "0.00"
        ws5.cell(i, 5, float(v["good_share"]) if v["good_share"] is not None else None).number_format = "0.00%"
        ws5.cell(i, 6, float(v["bad_share"]) if v["bad_share"] is not None else None).number_format = "0.00%"
        ws5.cell(i, 7, float(v["ver_share"]) if v["ver_share"] is not None else None).number_format = "0.00%"
        ws5.cell(i, 8, float(v["helpful"]) if v["helpful"] is not None else None).number_format = "0.00"
    for j, w in enumerate([18, 9, 8, 9, 9, 9, 13, 13], 1):
        ws5.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    return True


def build_negative(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter

    st = _styles()
    head_fill, red, center = st["head"], st["red"], st["center"]
    wb = Workbook()
    ws = wb.active
    ws.title = "差评主题"
    ws["A1"] = f"差评主题（{meta['title']}）"
    ws["A1"].font = Font(bold=True, size=13)
    ws.merge_cells("A1:G1")
    ws["A2"] = (f"1–2 星共 {res['bad']} 条，占全部 {pct(res['bad_share'], 1)}。"
                "下表按「差评里提及多少条」排序；一条差评可能命中多个主题，占比加起来会超过 100%。"
                "主题是按关键词命中的，用来找方向，不能当成因果结论。")
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells("A2:G2")
    ws.row_dimensions[2].height = 32
    head = ["主题", "差评里提及", "占差评", "全部提及", "占全部", "典型差评（最多 3 条）", "建议动作"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
    r = 5
    for t in res["themes"]:
        ex = " ｜ ".join(f"{x['star']}星：{snip(x['body'] or x['title'], 34)}" for x in t["examples"])
        ws.cell(r, 1, t["name"])
        ws.cell(r, 2, t["bad"])
        ws.cell(r, 3, float(t["bad_share"]) if t["bad_share"] is not None else None).number_format = "0.00%"
        ws.cell(r, 4, t["all"])
        ws.cell(r, 5, float(t["share"]) if t["share"] is not None else None).number_format = "0.00%"
        ws.cell(r, 6, ex or "（差评里没提到这个主题）")
        ws.cell(r, 7, THEME_NOTE.get(t["name"], ""))
        for j in (6, 7):
            ws.cell(r, j).alignment = Alignment(wrap_text=True, vertical="top")
        if t["bad"]:
            ws.cell(r, 3).fill = red if (t["bad_share"] or 0) >= Decimal("0.3") else st["yellow"]
        r += 1
    for j, w in enumerate([14, 12, 9, 10, 9, 62, 52], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("差评明细")
    head2 = ["序号", "星级", "日期", "变体", "ASIN", "命中主题", "正文", "有用数", "verified"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
    bads = [x for x in res["rows"] if x["star"] in BAD]
    bads.sort(key=lambda x: (x["star"], -(float(x["helpful"] or 0))))
    for i, x in enumerate(bads, 2):
        ws2.cell(i, 1, i - 1)
        ws2.cell(i, 2, x["star"])
        ws2.cell(i, 3, x["date"].isoformat() if x["date"] else "")
        ws2.cell(i, 4, x["variant"])
        ws2.cell(i, 5, x["asin"])
        ws2.cell(i, 6, "、".join(x["themes"]) or "（没命中主题）")
        ws2.cell(i, 7, snip(x["body"] or x["title"], 120))
        ws2.cell(i, 8, float(x["helpful"]) if x["helpful"] is not None else None)
        ws2.cell(i, 9, "是" if x["verified"] else ("否" if x["verified"] is False else "未知"))
        ws2.cell(i, 7).alignment = Alignment(wrap_text=True, vertical="top")
    if not bads:
        ws2.cell(2, 1, "（没有 1–2 星的评论）")
    for j, w in enumerate([6, 7, 11, 14, 12, 20, 70, 8, 9], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))
    return True


def build_anomaly(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter

    st = _styles()
    head_fill, red, yellow = st["head"], st["red"], st["yellow"]
    wb = Workbook()
    ws = wb.active
    ws.title = "异常清单"
    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    ws["A1"] = f"异常评论清单（{meta['title']}）"
    ws["A1"].font = Font(bold=True, size=13)
    ws.merge_cells("A1:F1")
    ws["A2"] = (f"✘ 必须改 {len(bad)} 条　⚠ 留意 {len(warn)} 条　· 看一眼 {len(info)} 条；"
                f"重复正文 {len(res['dup_groups'])} 组、单日集中 {len(res['hot_days'])} 天。"
                "这里的「异常」是数据层面的提醒，不等于认定刷评。")
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells("A2:F2")
    ws.row_dimensions[2].height = 30
    head = ["级别", "行号", "对象", "问题", "原文摘录", "怎么处理"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = st["center"]
    by_row = {}
    for x in res["rows"]:
        by_row[x["row"]] = x
    r = 5
    for p in res["problems"]:
        x = by_row.get(p["row"])
        ws.cell(r, 1, p["lv"])
        ws.cell(r, 2, p["row"] or "")
        ws.cell(r, 3, p["who"])
        ws.cell(r, 4, p["what"])
        ws.cell(r, 5, snip(x["text"], 70) if x else "")
        ws.cell(r, 6, p["fix"])
        fill = red if p["lv"] == "✘" else (yellow if p["lv"] == "⚠" else None)
        for j in range(1, 7):
            c = ws.cell(r, j)
            c.alignment = Alignment(wrap_text=True, vertical="top")
            if fill:
                c.fill = fill
        r += 1
    if not res["problems"]:
        ws.cell(5, 1, "（没发现问题）")
    for j, w in enumerate([6, 7, 18, 46, 44, 52], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))
    return True


# ---------- 命令 ----------

def load_reviews(a):
    f = hk.need_file(a.reviews, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, None)
    pick = None
    if a.sheet:
        for name, rows in sheets:
            if name == a.sheet:
                pick = (name, rows)
                break
        if pick is None:
            raise hk.UserError(f"没有叫「{a.sheet}」的表；这个文件里有："
                               f"{'、'.join(n for n, _ in sheets)}")
    else:
        best = (-1, None)
        for name, rows in sheets:
            _, _, sc = find_header(rows, REV_ALIASES, REV_ORDER, score_rev)
            if sc > best[0]:
                best = (sc, (name, rows))
        if best[0] < 0:
            raise hk.UserError("没找到评论表：表头里至少要有一列「星级」和一列「正文」（或标题）")
        pick = best[1]
    name, rows = pick
    hrow, cols, sc = find_header(rows, REV_ALIASES, REV_ORDER, score_rev)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到表头：需要「星级」和「正文」两列，"
                           "表头放在前几行，别合并单元格")
    return f, name, rows, hrow, cols


def cmd_report(a):
    f, sheet, rows, hrow, cols = load_reviews(a)
    reviews = parse_reviews(rows, hrow, cols)
    if not reviews:
        raise hk.UserError(f"「{sheet}」里只有表头，没有评论；先跑 sample 看看表该怎么填")
    res = analyze(reviews)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    name = ", ".join(res["asins"][:3]) + (" 等" if len(res["asins"]) > 3 else "") if res["asins"] else "未写 ASIN"
    meta = {
        "title": name,
        "note": (f"数据来源：{f.name}（工作表「{sheet}」），{res['n']} 条评论，"
                 f"{res['first']} ~ {res['last']}；按月、按变体、按主题都是同一份导出数据的统计。"),
    }
    ana = hk.new_path(out_dir / "评论分析.xlsx")
    neg = hk.new_path(out_dir / "差评主题表.xlsx")
    anm = hk.new_path(out_dir / "异常评论清单.xlsx")
    build_analysis(ana, res, meta)
    build_negative(neg, res, meta)
    build_anomaly(anm, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(REV_NAME[r] for r in REV_ORDER if r in cols))
    print(f"评论 {res['n']} 条，{len(res['asins'])} 个 ASIN，"
          f"{res['first']} ~ {res['last']}（{len(res['months'])} 个月）")

    print("\n一、评分")
    print(f"  平均分 {res['avg']:.2f}　好评率 {pct(res['good_share'], 1)}（{res['good']} 条）"
          f"　中评 {pct(res['mid_share'], 1)}　差评率 {pct(res['bad_share'], 1)}（{res['bad']} 条）")
    tbl = [[f"{s} 星", res["dist"][s], pct(div(res["dist"][s], res["n"]), 1)] for s in (5, 4, 3, 2, 1)]
    print_table(["星级", "条数", "占比"], tbl)

    print("\n二、verified")
    print(f"  已验证 {res['ver_yes']} 条（{pct(res['ver_share'], 1)}）　未验证 {res['ver_no']} 条　"
          f"未知 {res['ver_unk']} 条")
    if res["avg_yes"] is not None and res["avg_no"] is not None:
        print(f"  已验证平均 {res['avg_yes']:.2f} 星，未验证平均 {res['avg_no']:.2f} 星")

    print("\n三、差评主题（差评里提及次数）")
    tbl = [[t["name"], t["all"], t["bad"], pct(t["bad_share"], 1),
            f"{t['avg']:.2f}" if t["avg"] is not None else "—"] for t in res["themes"]]
    print_table(["主题", "全部提及", "差评提及", "占差评", "平均分"], tbl)

    print("\n四、按月趋势")
    if res["months"]:
        tbl = [[m["month"], m["n"], f"{m['avg']:.2f}", m["bad"], pct(m["bad_share"], 1)]
               for m in res["months"]]
        print_table(["月份", "评论数", "平均分", "差评数", "差评率"], tbl)
    else:
        print("  没有能认出来的日期")

    print("\n五、变体对比")
    if res["has_variant"]:
        tbl = [[v["name"], v["n"], f"{v['avg']:.2f}", pct(v["good_share"], 1), pct(v["bad_share"], 1)]
               for v in res["variants"]]
        print_table(["变体", "评论数", "平均分", "好评率", "差评率"], tbl)
    else:
        print("  表里没有变体列")

    print(f"\n六、数据检查：✘ {len([p for p in res['problems'] if p['lv'] == '✘'])} 条，"
          f"⚠ {len([p for p in res['problems'] if p['lv'] == '⚠'])} 条，"
          f"· {len([p for p in res['problems'] if p['lv'] == '·'])} 条"
          f"（重复正文 {len(res['dup_groups'])} 组，单日集中 {len(res['hot_days'])} 天）")
    for p in res["problems"][:6]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where}　{p['what']}")
    if len(res["problems"]) > 6:
        print(f"  （还有 {len(res['problems']) - 6} 条，见「异常评论清单」）")

    print("\n已生成：")
    print(f"  {ana}\n    5 张表：总览、评分分布、主题词频、月度趋势、变体对比")
    print(f"  {neg}\n    2 张表：差评主题（带典型差评和建议动作）、差评明细")
    print(f"  {anm}\n    1 张表：异常清单（重复正文、单日集中、星级与正文不符、字段缺失）")
    print("\n只做统计和归类：不生成评论、不建议刷评；要改 Listing 或投广告，再看这几张表的方向。")
    print("改过数据重新跑一次，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    print("内置例子自检（亚马逊评论分析）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def R(row, star, body, d, variant="", helpful="0", verified=None, title="", asin="B0TEST0001"):
        return {"row": row, "asin": asin, "star_raw": star, "star": parse_star(star),
                "title": title, "body": body, "date": date.fromisoformat(d) if d else None,
                "variant": variant, "helpful": to_num(helpful),
                "verified": verified, "verified_raw": verified}

    rows = [
        R(2, 5, "质量很好，用着舒服", "2026-11-01", "黑色 M", "3", True),
        R(3, 4, "尺寸偏小，建议拍大一码", "2026-11-02", "黑色 L", "1", True),
        R(4, 3, "一般般，没有想象中好", "2026-11-03", "白色 M", "0", False),
        R(5, 2, "物流太慢，包装也压坏了", "2026-11-04", "白色 L", "5", True),
        R(6, 1, "质量差，已经退货了", "2026-11-04", "黑色 M", "8", False),
        R(7, 5, "质量差，退货", "2026-11-05", "黑色 M", "2", None),
    ]
    r = analyze(rows)

    print("\n例子 1：总览——平均分、好评率、差评率、分布")
    ok(r["n"] == 6, f"评论 {r['n']} 条（应 6）")
    ok(q(r["avg"], Decimal("0.01")) == Decimal("3.33"),
       f"平均分 =（5+4+3+2+1+5）÷6 = {r['avg']:.2f}（应 3.33）")
    ok(r["good"] == 3 and q(r["good_share"]) == Decimal("0.5000"),
       f"好评率 = 3 ÷ 6 = {pct(r['good_share'])}（应 50.00%）")
    ok(r["bad"] == 2 and q(r["bad_share"]) == Decimal("0.3333"),
       f"差评率 = 2 ÷ 6 = {pct(r['bad_share'])}（应 33.33%）")
    ok(r["dist"][5] == 2 and r["dist"][1] == 1,
       f"评分分布 5 星 {r['dist'][5]} 条、1 星 {r['dist'][1]} 条（应 2、1）")

    print("\n例子 2：verified 占比")
    ok(r["ver_yes"] == 3 and r["ver_no"] == 2 and r["ver_unk"] == 1,
       f"已验证 {r['ver_yes']}、未验证 {r['ver_no']}、未知 {r['ver_unk']}（应 3/2/1）")
    ok(q(r["ver_share"]) == Decimal("0.5000"), f"verified 占比 = 3 ÷ 6 = {pct(r['ver_share'])}（应 50.00%）")
    ok(q(r["avg_yes"], Decimal("0.01")) == Decimal("3.67")
       and q(r["avg_no"], Decimal("0.01")) == Decimal("2.00"),
       f"已验证平均 {r['avg_yes']:.2f}、未验证平均 {r['avg_no']:.2f}（应 3.67、2.00）")

    print("\n例子 3：主题归类（中英文关键词都认）")
    tmap = {t["name"]: t for t in r["themes"]}
    ok(tmap["质量/做工"]["all"] == 3 and tmap["质量/做工"]["bad"] == 1,
       f"「质量/做工」全部提及 {tmap['质量/做工']['all']} 次、差评里 {tmap['质量/做工']['bad']} 次（应 3、1）")
    ok(tmap["物流/配送"]["bad"] == 1 and tmap["包装"]["bad"] == 1,
       f"「物流/配送」差评 {tmap['物流/配送']['bad']}、「包装」差评 {tmap['包装']['bad']}（各应 1）")
    ok(q(tmap["质量/做工"]["bad_share"]) == Decimal("0.5000"),
       f"质量在差评里的占比 = 1 ÷ 2 = {pct(tmap['质量/做工']['bad_share'])}（应 50%）")
    ok(q(tmap["尺寸/版型"]["all"]) is not None and tmap["尺寸/版型"]["all"] == 1,
       "「尺寸偏小」归到尺寸/版型")
    ok(themes_of("The SIZE runs small and the quality is cheap") == ["质量/做工", "尺寸/版型"],
       "英文正文：跑小 + 质量差，同时命中两个主题")
    ok(themes_of("物流很快") == ["物流/配送"], "只命中物流")

    print("\n例子 4：差差评里的「差」不误伤")
    ok(not has_neg("和之前买的差不多"), "「差不多」不算负面")
    ok(not has_neg("和图片有一点差异"), "「差异」不算负面")
    ok(has_neg("质量太差"), "「质量太差」算负面")
    ok(has_neg("I want a refund now"), "英文 refund 算负面")

    print("\n例子 5：变体对比")
    vmap = {v["name"]: v for v in r["variants"]}
    ok(q(vmap["黑色 M"]["avg"], Decimal("0.01")) == Decimal("3.67")
       and q(vmap["黑色 M"]["bad_share"], Decimal("0.01")) == Decimal("0.33"),
       f"黑色 M {vmap['黑色 M']['n']} 条、平均 {vmap['黑色 M']['avg']:.2f}、"
       f"差评率 {pct(vmap['黑色 M']['bad_share'])}（应 3、3.67、33.33%）")
    ok(q(vmap["白色 L"]["avg"], Decimal("0.01")) == Decimal("2.00"),
       f"白色 L 平均 {vmap['白色 L']['avg']:.2f}（应 2.00）")

    print("\n例子 6：月度趋势")
    ok(len(r["months"]) == 1 and r["months"][0]["month"] == "2026-11"
       and r["months"][0]["n"] == 6, "只有 2026-11 一个月、6 条")

    print("\n例子 7：异常——星级与正文不符、重复正文、单日集中")
    ok(any(p["lv"] == "⚠" and "5 星" in p["what"] and "负面" in p["what"] for p in r["problems"]),
       "5 星但正文写「质量差，退货」→ ⚠ 星级与正文不符")
    dup = [R(10, 5, "这个杯子漏水，用了一次就漏", "2026-10-01", "黑色 M"),
           R(11, 5, "这个杯子漏水，用了一次就漏", "2026-10-02", "黑色 M")]
    r2 = analyze(rows + dup)
    ok(len(r2["dup_groups"]) == 1 and any("正文完全重复" in p["what"] for p in r2["problems"]),
       f"两条一模一样的正文 → 1 组重复（应 1 组）")
    hot = [R(20 + i, 5, f"很好用第 {i} 天", "2026-09-15") for i in range(6)]
    r3 = analyze(hot)
    ok(len(r3["hot_days"]) == 1 and r3["hot_days"][0][0] == date(2026, 9, 15),
       "同一天 6 条（门槛 5 条）→ 报单日集中")
    r4 = analyze(hot[:4])
    ok(not r4["hot_days"], "同一天 4 条 → 不到门槛，不报")

    print("\n例子 8：星级和 verified 的写法")
    ok(parse_star("5 星") == 5 and parse_star("五星") == 5 and parse_star("4.0") == 4,
       "「5 星」「五星」「4.0」都认")
    ok(parse_star("好评") is None, "「好评」认不出星级（返回 None，进异常清单）")
    ok(parse_verified("Verified Purchase") is True and parse_verified("否") is False
       and parse_verified(None) is None, "verified 的三种写法：是 / 否 / 空")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：平均分、好评率、差评率、评分分布、verified 占比和分组平均分、"
          "主题归类、差评主题占比、变体对比、月度趋势、重复正文、单日集中、星级正文不符都对。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    base = parse_date(a.today) or date.today()

    def d(n):
        return base + timedelta(days=int(n))

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "评论导出.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "评论导出.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "评论"
    ws["A1"] = "评论导出（示例，数字是编的；60 条评论、4 个变体，故意留了几处异常）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = ("有 2 条正文完全一样、同一天集中了 7 条、"
                "有 1 条 5 星却写「质量太差要退货」、有 1 条 1 星却写「非常满意，推荐购买」、"
                "有 5 条 verified 空着；差评集中在白色 L。")
    ws.merge_cells("A2:I2")
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")

    head = ["ASIN", "星级", "标题", "正文", "日期", "变体", "有用数", "是否 verified"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")

    # (天数偏移, 星级, 标题, 正文, 变体, 有用数, verified)
    data = [
        (-180, 5, '用了一个月才来评价', '做工扎实，边缘处理得很好，用了两周没有掉漆', '黑色 M', 12, True),
        (-177, 4, '整体不错', '颜色和图片基本一致，就是线头有点多', '黑色 L', 3, False),
        (-175, 5, '回购第二件', '尺寸刚好，版型很正，洗了三次没变形', '白色 M', 8, True),
        (-172, 2, '尺码偏小', '买的 L 号还是有点紧，建议拍大一码', '白色 L', 15, True),
        (-170, 5, '包装很用心', '包装很用心，里外两层盒子，没有压痕', '黑色 M', 6, True),
        (-168, 3, '一般般', '料子比想象中薄，价格也不算便宜', '白色 M', 1, False),
        (-165, 5, '物流很快', '物流很快，第二天就到了，客服回复也快', '黑色 L', 9, True),
        (-163, 1, '质量太差', '用了三天就开线了，已经退货', '白色 L', 22, True),
        (-160, 4, '还行', '功能都正常，就是说明书看不懂，装了半天', '黑色 M', 2, True),
        (-158, 2, '快递太慢', '快递太慢了，等了十天，包装也压坏了', '白色 L', 11, True),
        (-155, 5, '很满意', '材质比想象中厚实，性价比很高', '黑色 L', 7, True),
        (-152, 5, '好看', '实物颜色很好看，比图片还亮一点', '白色 M', 4, False),
        (-150, 1, '售后太差', '申请退款被拒，客服一直推脱，态度也不好', '白色 L', 18, True),
        (-148, 4, '尺寸合适', '尺码标准，按平时穿的拍就行', '黑色 M', 3, None),
        (-145, 3, '有点色差', '实物颜色偏暗，和图片有色差，其他还行', '白色 M', 5, True),
        (-142, 5, '质量不错', '质量不错，做工细致，没有异味', '黑色 L', 10, True),
        (-140, 2, '不值这个价', '不值这个价，做工对不起价格', '白色 L', 13, True),
        (-138, 5, '安装很简单', '说明书很详细，照着装十分钟搞定', '黑色 M', 6, True),
        (-135, 4, '续航可以', '电池续航不错，充一次能用两天', '黑色 L', 4, True),
        (-132, 1, '彻底失灵', '用了两周就失灵了，充不进电', '白色 L', 25, True),
        (-130, 5, '很喜欢', '颜色好看，做工也细致，推荐', '白色 M', 8, True),
        (-128, 3, '噪音有点大', '功能正常，就是噪音有点大，晚上用会吵', '黑色 M', 2, False),
        (-125, 5, '性价比高', '这个价格很划算，性价比高，会回购', '黑色 L', 11, True),
        (-122, 2, '少了配件', '少了螺丝，说明书也没写清楚，装不上', '白色 L', 9, True),
        (-120, 4, '颜色正', '颜色和详情页一致，没有明显色差', '白色 M', 3, False),
        (-118, 5, '第二次买', '第二次买了，质量稳定，物流也快', '黑色 M', 7, True),
        (-115, 5, '好评', '收到就用上了，效果不错，很满意', '黑色 L', 5, True),
        (-112, 1, '退货了', '包装破损，里面的东西也坏了，已经退货', '白色 L', 16, True),
        (-110, 4, '客服不错', '售后响应很快，换货流程也简单', '白色 M', 4, True),
        (-108, 3, '中规中矩', '大小合适，材质一般，没什么惊喜', '黑色 M', 1, None),
        (-105, 5, '厚实', '用料厚实，手感很好，没有廉价感', '黑色 L', 9, True),
        (-102, 2, '尺码不对', '尺码偏大，比平时穿的大一码，退换麻烦', '白色 L', 7, True),
        (-100, 5, '物流给力', '发货快，包装完整，到货没有磕碰', '白色 M', 6, True),
        (-95, 5, '推荐', '朋友推荐买的，质量确实好，值得', '黑色 L', 12, True),
        (-82, 5, '上午到的，下午用上', '上午收到的，下午就用上了，物流快', '黑色 M', 4, True),
        (-82, 5, '包装规整', '包装很规整，外面箱子也没有磕碰', '黑色 L', 2, True),
        (-82, 5, '颜色一致', '颜色和图片一致，很喜欢', '白色 M', 3, True),
        (-82, 4, '尺寸标准', '尺寸标准，做工也不错', '黑色 M', 1, True),
        (-82, 3, '一般', '一般，价格偏贵了一点', '白色 M', 0, True),
        (-82, 5, '客服耐心', '物流快，客服也耐心，问题当天就回了', '黑色 L', 2, True),
        (-82, 5, '可以', '质量可以，用了几天没什么问题', '白色 L', 1, True),
        (-80, 5, '细节到位', '细节做工到位，缝线整齐，没有线头', '白色 M', 8, None),
        (-78, 3, '说明书太简略', '说明书太简略，安装视频也找不到', '黑色 M', 3, False),
        (-75, 5, '效果不错', '用了一周，效果明显，续航也够', '黑色 L', 10, True),
        (-72, 2, '掉色', '洗了一次就掉色，把别的衣服也染了', '白色 L', 14, True),
        (-62, 5, '质量好', '质量很好，用了一个月没有质量问题', '黑色 L', 7, True),
        (-60, 1, '差评', '收到就是坏的，联系客服也没人管', '白色 L', 19, True),
        (-58, 4, '颜色可以', '颜色比想象中好看，就是包装有点简陋', '白色 M', 3, False),
        (-52, 5, '复购', '复购第三次，质量一直稳定', '黑色 L', 13, True),
        (-50, 2, '包装太差', '外包装压坏了，盒子都瘪了，东西有划痕', '白色 L', 8, True),
        (-45, 5, '好用', '功能好用，操作简单，说明书也清楚', '白色 M', 6, True),
        (-42, 4, '尺寸标准', '尺寸标准，合身，颜色也正', '黑色 M', 2, False),
        (-38, 5, '非常满意', '做工精细，材质手感好，物流也快', '黑色 L', 9, True),
        (-35, 5, '质量差，退货', '质量太差要退货，和描述完全不符', '白色 L', 21, True),
        (-30, 5, '值得买', '性价比高，效果好，推荐给同事了', '白色 M', 7, None),
        (-25, 2, '尺寸偏大', '尺码偏大，版型也松，穿着不合身', '白色 L', 6, True),
        (-20, 1, '非常满意的购物', '非常满意，推荐购买，质量很好', '白色 L', 4, True),
        (-18, 1, '太失望了', '用了两天就坏了，售后还要自己出运费', '白色 L', 17, True),
        (-80, 5, '给个好评', '东西不错，物流快，包装完好，值得购买', '黑色 M', 5, True),
        (-78, 5, '给个好评', '东西不错，物流快，包装完好，值得购买', '黑色 M', 1, None),
    ]
    for i, (off, star, title, body, variant, helpful, ver) in enumerate(data, 5):
        vals = ["B0EXAMPLE1", star, title, body, d(off), variant, helpful,
                "是" if ver is True else ("否" if ver is False else "")]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j == 5:
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([13, 7, 18, 52, 12, 11, 8, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A5"

    wb.save(str(out))
    print(f"已存：{out}（60 条评论、4 个变体：黑色 M / 黑色 L / 白色 M / 白色 L）")
    print(f"问题样例：有 2 条正文完全一样（「东西不错，物流快，包装完好，值得购买」）、"
          f"{d(-82)} 一天集中了 7 条、"
          f"有 1 条 5 星却写「质量太差要退货」、有 1 条 1 星却写「非常满意，推荐购买」，"
          f"另有 5 条 verified 空着。")
    print("差评集中在白色 L：尺码偏大、掉色、包装破损、售后不理人。")
    print("\n接着跑：report 评论导出.xlsx")
    print("　　　　check（内置例子自检）")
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
    try:
        hits = themes_of("质量差，物流慢，包装破损，要退货")
        print(f"关键词规则能用：一句话命中 {len(hits)} 个主题（{'、'.join(hits)}）")
    except Exception:  # noqa: BLE001
        ok = False
        print("关键词规则跑不起来")
    print("只用 openpyxl 和标准库（Decimal 算比例），不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ra.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("report", help="出评论分析、差评主题表、异常评论清单三个 Excel")
    c.add_argument("reviews", help="评论导出（xlsx/csv：ASIN、星级、标题、正文、日期、变体、有用数、是否 verified）")
    c.add_argument("--sheet", help="评论在 Excel 的第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="内置小例子自检：平均分、好评率、差评率、主题归类、变体、异常")
    c.add_argument("--today", help="自检用的基准日（默认固定值，方便核对）")

    c = s.add_parser("sample", help="造示例：60 条评论、4 个变体（含重复、集中、星级不符）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="示例日期按哪天往前排（默认今天）")
    return hk.run(p, {"report": cmd_report, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
