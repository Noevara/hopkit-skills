"""账号起号诊断：读内容数据（发布日期、发布时间、标题、内容类型、曝光、点赞、收藏、评论、分享、涨粉）
和账号目标（平台、账号定位、目标人群、目标粉丝数、期限天数、当前粉丝数），逐条算互动率和涨粉率，
算平均互动率、赞藏比、爆款率、发布频率、内容类型对比、星期/时段表现、最长断更，对比目标算差距；
出账号诊断、起号排期、问题清单三个 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from datetime import date, datetime, time, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("账号诊断只按你导出的内容数据算：曝光、互动、涨粉以平台后台为准，"
            "爆款率、达标判断都是同一份数据内部的相对值，不能拿去和别的账号横比。")

BURST_MULT = Decimal("3")      # 互动率超过均值多少倍算爆款
RECENT_DAYS = 30              # 近多少天算「现在的速度」
GAP_ALERT = 7                 # 断更多少天要在诊断里点出来
RAT = Decimal("0.0001")

WEEK = ["星期一", "星期二", "星期三", "星期四", "星期五", "星期六", "星期日"]
TIME_BINS = [("凌晨", 0, 6), ("上午", 6, 12), ("下午", 12, 18), ("晚上", 18, 24)]

# ---------- 表头 ----------

POST_ALIASES = {
    "date": ("发布日期", "发布日", "日期", "发布年月日", "笔记日期", "上传日期"),
    "ptime": ("发布时间", "时间", "发布时刻", "发布时段", "时段", "钟点", "小时"),
    "title": ("标题", "题目", "作品标题", "内容标题", "笔记标题", "作品名"),
    "kind": ("内容类型", "类型", "内容形式", "形式", "体裁", "作品类型", "笔记类型"),
    "imp": ("曝光", "曝光量", "曝光数", "展现", "展现量", "播放量", "观看量", "浏览量", "阅读量"),
    "like": ("点赞", "点赞数", "赞", "获赞", "喜欢", "喜欢数"),
    "fav": ("收藏", "收藏数", "收藏量", "收藏人数", "收藏次数"),
    "cmt": ("评论", "评论数", "留言", "留言数", "评论量"),
    "shr": ("分享", "分享数", "转发", "转发数", "分享量"),
    "fans": ("涨粉", "涨粉数", "涨粉量", "新增粉丝", "粉丝增长", "新增关注", "净增粉丝", "关注数"),
    "note": ("备注", "说明", "备注说明"),
}
POST_ORDER = ["date", "ptime", "title", "kind", "imp", "like", "fav", "cmt", "shr", "fans", "note"]
POST_NAME = {"date": "发布日期", "ptime": "发布时间", "title": "标题", "kind": "内容类型",
             "imp": "曝光", "like": "点赞", "fav": "收藏", "cmt": "评论", "shr": "分享",
             "fans": "涨粉", "note": "备注"}
METRICS = ("imp", "like", "fav", "cmt", "shr", "fans")

ACC_ALIASES = {
    "platform": ("平台", "渠道", "阵地"),
    "position": ("账号定位", "定位", "内容方向", "赛道", "账号方向"),
    "audience": ("目标人群", "人群", "受众", "目标受众", "目标用户"),
    "target": ("目标粉丝数", "目标粉丝", "目标数", "粉丝目标", "目标"),
    "days": ("期限天数", "期限", "天数", "周期", "计划天数", "达成天数"),
    "current": ("当前粉丝数", "当前粉丝", "现有粉丝", "粉丝数", "当前粉丝量"),
    "note": ("备注", "说明"),
}
ACC_ORDER = ["platform", "position", "audience", "target", "days", "current", "note"]
ACC_NAME = {"platform": "平台", "position": "账号定位", "audience": "目标人群",
            "target": "目标粉丝数", "days": "期限天数", "current": "当前粉丝数", "note": "备注"}

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
HOUR_RE = re.compile(r"(?<!\d)(\d{1,2})\s*[:：]\s*(\d{2})(?!\d)")
CN_HOUR_RE = re.compile(r"(?<!\d)(\d{1,2})\s*[点时](半|(\d{1,2})分)?")
EXCEL_EPOCH = date(1899, 12, 30)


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


def score_post(cols):
    if "imp" not in cols:
        return -1
    if "date" not in cols and "ptime" not in cols:
        return -1
    n = len(cols)
    return n * 2 + (4 if "title" in cols else 0) + (4 if "kind" in cols else 0) \
        + (2 if any(k in cols for k in ("like", "fav", "cmt", "shr")) else 0)


def score_acc(cols):
    if "target" not in cols and "current" not in cols:
        return -1
    return len(cols) + (3 if "target" in cols else 0) + (3 if "current" in cols else 0)


def find_header(rows, aliases, order, score):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = score(cols)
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


# ---------- 日期、时间、数字 ----------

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


def parse_when(v):
    """返回 (日期, 小时)：一列里可能只给日期、只给时刻，也可能给完整的日期时间"""
    if v is None or isinstance(v, bool):
        return None, None
    if isinstance(v, datetime):
        return v.date(), v.hour
    if isinstance(v, date):
        return v, None
    if isinstance(v, time):
        return None, v.hour
    s = str(v).strip()
    d = parse_date(s)
    hour = None
    m = HOUR_RE.search(s)
    if m and 0 <= int(m.group(1)) <= 24:
        hour = int(m.group(1)) % 24
    elif m is None:
        m = CN_HOUR_RE.search(s)
        if m and 0 <= int(m.group(1)) <= 24:
            hour = int(m.group(1)) % 24
    return d, hour


def to_num(v):
    """认 1,234 / 1.2万 / 3k / 12.5w / 带空格和百分号的写法"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, Decimal):
        return v
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip().replace(",", "").replace("，", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "空"):
        return None
    mult = Decimal(1)
    for suf, m in (("万", Decimal(10000)), ("w", Decimal(10000)), ("W", Decimal(10000)),
                   ("千", Decimal(1000)), ("k", Decimal(1000)), ("K", Decimal(1000))):
        if s.endswith(suf):
            s = s[:-len(suf)]
            mult = m
            break
    s = s.rstrip("%+")
    try:
        return Decimal(s) * mult
    except InvalidOperation:
        return None


def q(x, nd=RAT):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(nd, rounding=ROUND_HALF_UP)


def pct(x, nd=2):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def div(a, b):
    if a is None or b is None or b == 0:
        return None
    return Decimal(a) / Decimal(b)


def fmt_int(x):
    if x is None:
        return "—"
    return f"{int(x):,}"


def bin_of(hour):
    if hour is None:
        return None
    for name, lo, hi in TIME_BINS:
        if lo <= hour < hi:
            return name
    return None


# ---------- 解析 ----------

def parse_posts(rows, hrow, cols):
    posts = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        title = str(g("title") or "").strip()
        if title.startswith(("合计", "小计", "总计", "平均")):
            continue
        rec = {"row": i + 1, "title": title,
               "kind": str(g("kind") or "").strip(),
               "note": str(g("note") or "").strip(),
               "raw": {}}
        d, h = parse_when(g("date"))
        d2, h2 = parse_when(g("ptime"))
        rec["date"] = d or d2
        # Excel 的日期格是当天 0 点，没有真时刻；有「发布时间」列时以它为准
        rec["hour"] = h2 if h2 is not None else h
        rec["raw"]["date"] = g("date") if g("date") is not None else g("ptime")
        for m in METRICS:
            val = to_num(g(m))
            rec[m] = val
            if val is None and g(m) is not None and str(g(m)).strip():
                rec["raw"][m] = g(m)
        posts.append(rec)
    return posts


def parse_account(rows):
    """账户表：一行一条（表头 平台/目标粉丝数/期限天数…），或者「一项一格、右边紧挨着值」"""
    acc = {}
    # 先认「一项一格」的写法：连续几行都是一项一格、左边那格是字段名
    pairs = []
    for i, r in enumerate(rows[:30]):
        cells = list(r or [])
        filled = [v for v in cells if str(v if v is not None else "").strip()]
        if len(filled) != 2:
            continue
        j = next(k for k, v in enumerate(cells) if str(v if v is not None else "").strip())
        if norm(cells[j]) in sum(ACC_ALIASES.values(), ()):
            pairs.append((cells[j], cells[j + 1]))
    if len(pairs) >= 2:
        for name, raw in pairs:
            k = norm(name)
            for role, al in ACC_ALIASES.items():
                if k in al and role not in acc:
                    if role in ("target", "days", "current"):
                        x = to_num(raw)
                        if x is not None:
                            acc[role] = x
                    elif str(raw or "").strip():
                        acc[role] = str(raw).strip()
        return acc

    hrow, cols, _ = find_header(rows, ACC_ALIASES, ACC_ORDER, score_acc)
    if hrow is not None:
        for i in range(hrow + 1, len(rows)):
            row = rows[i] or []
            if not any(str(v if v is not None else "").strip() for v in row):
                continue
            for role, j in cols.items():
                if role in acc:
                    continue
                v = row[j] if j < len(row) else None
                if role in ("target", "days", "current"):
                    x = to_num(v)
                    if x is not None:
                        acc[role] = x
                elif str(v or "").strip():
                    acc[role] = str(v).strip()
            break
    return acc


# ---------- 计算 ----------

def analyze(posts, account, base, burst_mult=BURST_MULT, recent_days=RECENT_DAYS):
    rows = [dict(p) for p in posts]
    problems = []

    def add(lv, who, row, what, fix):
        problems.append({"lv": lv, "who": who, "row": row, "what": what, "fix": fix})

    # 逐条算
    for p in rows:
        inter = sum((p.get(m) or Decimal(0)) for m in ("like", "fav", "cmt", "shr"))
        p["inter"] = q(inter, Decimal("1"))
        p["rate"] = div(p["inter"], p["imp"]) if p.get("imp") and p["imp"] > 0 else None
        p["fan_rate"] = div(p.get("fans"), p["imp"]) if p.get("imp") and p["imp"] > 0 else None
        p["weekday"] = p["date"].weekday() if p.get("date") else None
        p["bin"] = bin_of(p.get("hour"))
        p["valid"] = bool(p.get("imp") and p["imp"] > 0 and p["rate"] is not None
                          and p["inter"] <= p["imp"])
        p["burst"] = False

    # 校验
    prev = None
    for p in rows:
        who = p["title"] or "内容"
        if p.get("date") is None:
            add("✘", who, p["row"],
                f"日期认不出：{(p.get('raw') or {}).get('date') or '（空）'}",
                "改成 2026-11-05、2026/11/5、2026年11月5日、20261105 或 Excel 日期；"
                "日期用来排序、算发布频率和断更，不能空着")
        elif p["date"] > base:
            add("⚠", who, p["row"], f"发布日期 {p['date']} 在基准日 {base} 之后",
                "要么日期填错了，要么这份数据还没到这天；先核对，别把未发布的内容算进表现")
        if p.get("imp") is None:
            add("✘", who, p["row"],
                f"曝光认不出：{(p.get('raw') or {}).get('imp') or '（空）'}",
                "只写数字（1200、1.2万 也认），别写「约一千」「1.2k 左右」")
        elif p["imp"] < 0:
            add("✘", who, p["row"], f"曝光是 {p['imp']}，不能是负数", "曝光是累计数，填正数")
        elif p["imp"] == 0:
            add("⚠", who, p["row"], "曝光为 0，互动率和涨粉率算 N/A，不计入统计",
                "要么是刚发还没数据，要么是漏填；等有数据了再导一次")
        if p["inter"] > (p.get("imp") or 0) and p.get("imp"):
            add("✘", who, p["row"],
                f"互动数是 {p['inter']}，比曝光 {p['imp']} 还多，这行不计入统计",
                "一般是导数据时串列或把累计数当成了单条数；核对点赞/收藏/评论/分享四列再导")
        if not p["kind"]:
            add("✘", who, p["row"], "内容类型为空",
                "填上图文/视频/口播/合集：类型对比、类型排期都要用它，空着的行只能单列")
        elif p["kind"] not in ("图文", "视频", "口播", "合集", "直播", "短剧"):
            add("·", who, p["row"], f"类型「{p['kind']}」不在这几种常见类型里，按原样统计",
                "常见写法是 图文、视频、口播、合集；写法不统一，类型对比就会碎成很多小块")
        if p.get("fans") is not None and p["fans"] < 0:
            add("·", who, p["row"], f"这条掉粉 {abs(int(p['fans']))}",
                "掉粉单独统计，不算错；连着掉粉要看是不是选题跑偏或者断更太久")
        if p.get("date") is not None and prev is not None and p["date"] < prev:
            add("⚠", who, p["row"],
                f"日期倒挂：这行是 {p['date']}，上一行是 {prev}，表没按日期排",
                "按发布日期从早到晚排一下再跑；不排也能算，但逐条明细看着乱，倒挂多半是导出时串了行")
        if p.get("date") is not None:
            prev = p["date"]

    seen = {}
    for p in rows:
        seen.setdefault(norm(p["title"]), []).append(p)
    for k, ps in seen.items():
        if k and len(ps) > 1:
            rws = "、".join(str(x["row"]) for x in ps)
            add("⚠", ps[0]["title"], ps[0]["row"],
                f"标题重复 {len(ps)} 次（第 {rws} 行）",
                "同一条内容导了两次，还是真的重发了？重发的删掉一条，重复的留着会把频率和均值算高")

    if any(p.get("like") is None for p in rows) and any(p.get("fav") is None for p in rows):
        add("·", "读表", None, "有点赞/收藏/评论/分享列没认出来，按 0 算",
            "互动率 =（点赞+收藏+评论+分享）÷ 曝光；缺一列，互动率会偏低")

    valid = [p for p in rows if p["valid"]]
    # 均值与爆款
    mean_rate = (sum((p["rate"] for p in valid), Decimal(0)) / len(valid)) if valid else None
    burst_line = mean_rate * burst_mult if mean_rate is not None else None
    for p in valid:
        if burst_line is not None and p["rate"] > burst_line:
            p["burst"] = True
    bursts = [p for p in valid if p["burst"]]

    imp_sum = sum((p["imp"] for p in valid), Decimal(0))
    inter_sum = sum((p["inter"] for p in valid), Decimal(0))
    like_sum = sum((p["like"] or Decimal(0)) for p in valid)
    fav_sum = sum((p["fav"] or Decimal(0)) for p in valid)
    cmt_sum = sum((p["cmt"] or Decimal(0)) for p in valid)
    shr_sum = sum((p["shr"] or Decimal(0)) for p in valid)
    fans_all = [p["fans"] for p in rows if p.get("fans") is not None]
    fans_sum = sum(fans_all, Decimal(0))
    drops = [p for p in rows if p.get("fans") is not None and p["fans"] < 0]
    drop_sum = sum((p["fans"] for p in drops), Decimal(0))

    dated = sorted(p["date"] for p in rows if p.get("date"))
    span = (dated[-1] - dated[0]).days + 1 if dated else 0
    weekly = (Decimal(len(dated)) / (Decimal(span) / 7)) if span > 0 else None

    # 最长断更
    uniq = sorted(set(dated))
    gap, gap_at = 0, None
    for a, b in zip(uniq, uniq[1:]):
        g = (b - a).days - 1
        if g > gap:
            gap, gap_at = g, a
    since_last = (base - uniq[-1]).days if uniq else None

    # 类型
    types = {}
    for p in rows:
        k = p["kind"] or "（未填类型）"
        t = types.setdefault(k, {"kind": k, "count": 0, "imp": Decimal(0), "inter": Decimal(0),
                                 "fans": Decimal(0), "rates": [], "burst": 0, "title": ""})
        t["count"] += 1
        if p["valid"]:
            t["imp"] += p["imp"]
            t["inter"] += p["inter"]
            t["rates"].append(p["rate"])
            t["burst"] += 1 if p["burst"] else 0
        t["fans"] += p.get("fans") or Decimal(0)
    type_rows = []
    for t in types.values():
        type_rows.append({
            "kind": t["kind"], "count": t["count"],
            "share": div(t["count"], len(rows)),
            "imp": t["imp"], "inter": t["inter"],
            "rate": (sum(t["rates"], Decimal(0)) / len(t["rates"])) if t["rates"] else None,
            "avg_imp": (t["imp"] / len(t["rates"])) if t["rates"] else None,
            "fans": t["fans"], "burst": t["burst"],
        })
    type_rows.sort(key=lambda r: (-r["count"], r["kind"]))

    # 星期 / 时段
    def group(keylen, reader):
        out = {}
        for p in valid:
            k = reader(p)
            if k is None:
                continue
            g = out.setdefault(k, {"count": 0, "rates": [], "imp": Decimal(0)})
            g["count"] += 1
            g["rates"].append(p["rate"])
            g["imp"] += p["imp"]
        return {k: {"count": v["count"],
                    "rate": sum(v["rates"], Decimal(0)) / len(v["rates"]),
                    "avg_imp": v["imp"] / len(v["rates"])} for k, v in out.items()}

    by_wd = group(7, lambda p: p["weekday"])
    by_bin = group(4, lambda p: p["bin"])
    matrix = {}
    for p in valid:
        if p["weekday"] is None or p["bin"] is None:
            continue
        matrix.setdefault(p["weekday"], {}).setdefault(p["bin"], []).append(p["rate"])

    best_wd = max(by_wd.items(), key=lambda kv: (kv[1]["rate"], -kv[0]))[0] if by_wd else None
    best_bin = (max(by_bin.items(), key=lambda kv: (kv[1]["rate"],
                                                    -[b[0] for b in TIME_BINS].index(kv[0])))[0]
                if by_bin else None)
    has_time = any(p["bin"] is not None for p in rows)

    # 目标差距
    goal = None
    tgt, cur, days = (account or {}).get("target"), (account or {}).get("current"), \
                     (account or {}).get("days")
    recent_from = base - timedelta(days=recent_days - 1)
    recent = [p for p in valid if p.get("date") and recent_from <= p["date"] <= base]
    recent_fans = sum((p.get("fans") or Decimal(0)) for p in recent)
    actual_daily = recent_fans / Decimal(recent_days) if recent else Decimal(0)
    if tgt is not None and cur is not None:
        need = tgt - cur
        if need <= 0:
            status, need_daily = "已达成", Decimal(0)
        elif not days or days <= 0:
            status, need_daily = "没写期限", None
        else:
            need_daily = need / days
            ratio = actual_daily / need_daily if need_daily else None
            if actual_daily >= need_daily:
                status = "能达成"
            elif ratio is not None and ratio >= Decimal("0.6"):
                status = "有差距"
            else:
                status = "差距大"
        eta = (int((need / actual_daily).to_integral_value(rounding="ROUND_CEILING"))
               if need > 0 and actual_daily > 0 else None)
        goal = {"target": tgt, "current": cur, "days": days, "need": need,
                "need_daily": need_daily, "actual_daily": actual_daily,
                "recent_fans": recent_fans, "recent_n": len(recent),
                "status": status, "eta": eta}

    order = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda x: (order[x["lv"]], x["row"] or 0))

    return {
        "rows": rows, "valid": valid, "problems": problems,
        "count": len(rows), "valid_n": len(valid),
        "mean_rate": mean_rate, "burst_line": burst_line, "bursts": bursts,
        "burst_rate": div(len(bursts), len(valid)) if valid else None,
        "imp": imp_sum, "inter": inter_sum, "like": like_sum, "fav": fav_sum,
        "cmt": cmt_sum, "shr": shr_sum,
        "overall_rate": div(inter_sum, imp_sum),
        "like_fav": div(like_sum, fav_sum),
        "avg_imp": (imp_sum / len(valid)) if valid else None,
        "fans": fans_sum, "drops": drops, "drop_sum": drop_sum,
        "span": span, "first": dated[0] if dated else None,
        "last": dated[-1] if dated else None, "weekly": weekly,
        "gap": gap, "gap_at": gap_at, "since_last": since_last,
        "types": type_rows, "by_wd": by_wd, "by_bin": by_bin, "matrix": matrix,
        "best_wd": best_wd, "best_bin": best_bin, "has_time": has_time,
        "goal": goal, "account": account or {},
    }


def make_plan(res, base, days=30):
    """30 天起号排期：频率按周均条数，星期按表现最好的几天，类型按互动率排名加权轮转"""
    freq = res["weekly"]
    nweek = int(round(float(freq))) if freq else 5
    nweek = max(3, min(14, nweek)) if freq else 5

    wd = res["by_wd"]
    have = sorted([w for w in wd if wd[w]["count"] > 0], key=lambda w: (-wd[w]["rate"], w))
    chosen = have[:nweek]
    for w in (1, 3, 5, 6, 0, 2, 4):
        if len(chosen) >= nweek:
            break
        if w not in chosen:
            chosen.append(w)
    chosen = sorted(set(chosen))[:nweek]

    types = [t for t in res["types"] if t["count"] > 0 and t["kind"] != "（未填类型）"]
    types.sort(key=lambda t: (-(t["rate"] or Decimal(0)), -t["count"], t["kind"]))
    if not types:
        types = [{"kind": "图文", "rate": None, "avg_imp": None, "count": 0}]
    k = len(types)
    weights = {t["kind"]: max(1, k - i) for i, t in enumerate(types)}
    seq = []
    left = dict(weights)
    while any(v > 0 for v in left.values()):
        for t in types:
            if left[t["kind"]] > 0:
                seq.append(t["kind"])
                left[t["kind"]] -= 1

    TOPIC = {
        "图文": ["对比测评", "清单合集", "避坑经验", "过程记录", "问答答疑"],
        "视频": ["开箱实测", "教程步骤", "日常记录", "前后对比", "复盘拆解"],
        "口播": ["观点输出", "经验复盘", "问题解答", "行业观察"],
        "合集": ["系列合集", "话题合集", "清单合集"],
    }
    REP_HOUR = {"凌晨": 23, "上午": 9, "下午": 15, "晚上": 20}

    # 每个星期的建议时段：该星期表现最好的时段；没有就退到全局最好的时段
    wd_bin = {}
    for w, d in res["matrix"].items():
        order = {name: i for i, (name, _, _) in enumerate(TIME_BINS)}
        wd_bin[w] = max(d.items(), key=lambda kv: (sum(kv[1], Decimal(0)) / len(kv[1]),
                                                   -order[kv[0]]))[0]
    best_bin = res["best_bin"] or "晚上"

    best_title = {}
    for p in res["valid"]:
        if p["kind"] and (p["kind"] not in best_title
                          or p["rate"] > best_title[p["kind"]]["rate"]):
            best_title[p["kind"]] = p

    plan, idx, slot = [], 0, 0
    for i in range(1, days + 1):
        d = base + timedelta(days=i)
        w = d.weekday()
        row = {"day": i, "date": d, "weekday": WEEK[w], "publish": w in chosen,
               "bin": "", "hour": None, "kind": "", "topic": "", "ref": "",
               "imp_target": None, "inter_target": None, "note": ""}
        if w in chosen:
            kind = seq[slot % len(seq)]
            slot += 1
            b = wd_bin.get(w) or best_bin
            row["kind"] = kind
            row["bin"] = b
            row["hour"] = REP_HOUR.get(b, 20)
            topics = TOPIC.get(kind) or ["同类型延续", "对比", "答疑"]
            row["topic"] = topics[idx % len(topics)]
            idx += 1
            t = next((x for x in types if x["kind"] == kind), None)
            ref = best_title.get(kind)
            if ref:
                row["ref"] = ref["title"] + ("（这条是爆款）" if ref["burst"] else "")
            base_imp = (t["avg_imp"] if t and t["avg_imp"] else res["avg_imp"])
            if base_imp:
                row["imp_target"] = int(round(float(base_imp) / 100.0)) * 100
            rate = (t["rate"] if t and t["rate"] is not None else res["mean_rate"])
            if rate is not None and row["imp_target"]:
                row["inter_target"] = int(round(float(row["imp_target"] * rate)))
            row["note"] = f"类型权重 {weights.get(kind, 1)}"
        else:
            row["note"] = "休息日（不是这周选的发布日）"
        plan.append(row)
    return {"rows": plan, "nweek": nweek, "weekdays": [WEEK[w] for w in chosen],
            "seq": seq, "weights": weights, "types": [t["kind"] for t in types]}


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

def build_diag(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    def head_row(ws, r, head):
        for j, h in enumerate(head, 1):
            c = ws.cell(r, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = center
            c.border = box

    wb = Workbook()
    ws = wb.active
    ws.title = "总览"
    ws["A1"] = f"账号诊断（{meta['title']}）"
    ws["A1"].font = Font(bold=True, size=13)
    ws.merge_cells("A1:C1")
    ws["A2"] = meta["note"]
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells("A2:C2")
    ws.row_dimensions[2].height = 30

    items = []

    def sec(t):
        items.append(("##", t, ""))

    def kv(k, v, n=""):
        items.append((k, v, n))

    sec("一、内容量与节奏")
    kv("内容条数", f"{res['count']} 条（有效 {res['valid_n']} 条）", "曝光大于 0 且互动数不超过曝光的才计入统计")
    kv("覆盖区间", f"{res['first']} ~ {res['last']}" if res["first"] else "—", f"共 {res['span']} 天")
    kv("发布频率", f"{res['weekly']:.2f} 条/周" if res["weekly"] is not None else "—",
       f"周均 = 条数 ÷（覆盖天数 ÷ 7），覆盖 {res['span']} 天算 {res['span'] / 7:.2f} 周")
    kv("最长断更", f"{res['gap']} 天" if res["gap"] else "没有断更",
       f"从 {res['gap_at']} 之后开始断的" if res["gap_at"] and res["gap"] else "相邻两条之间没有空档超过 1 天")
    kv("距上一条", f"{res['since_last']} 天" if res["since_last"] is not None else "—",
       "离基准日多久没发了；超过一周就要警惕")

    sec("二、互动表现")
    kv("曝光合计", fmt_int(res["imp"]), "只算有效条目")
    kv("互动合计", fmt_int(res["inter"]), "点赞 + 收藏 + 评论 + 分享")
    kv("点赞 / 收藏 / 评论 / 分享", f"{fmt_int(res['like'])} / {fmt_int(res['fav'])} / "
       f"{fmt_int(res['cmt'])} / {fmt_int(res['shr'])}", "")
    kv("平均互动率", pct(res["mean_rate"]), "逐条互动率的算术平均；爆款门槛按它算")
    kv("整体互动率", pct(res["overall_rate"]), "总互动 ÷ 总曝光；大号发了小爆款会把它抬起来，和上一行一起看")
    kv("赞藏比", f"{res['like_fav']:.2f}" if res["like_fav"] is not None else "—",
       "总点赞 ÷ 总收藏；越低说明内容越「值得存」，越高说明越好点赞、留不住")
    kv("平均曝光", fmt_int(res["avg_imp"]), "每条内容的平均曝光")
    kv("爆款", f"{len(res['bursts'])} 条，爆款率 {pct(res['burst_rate'])}",
       f"互动率超过平均 {int(BURST_MULT)} 倍（> {pct(res['burst_line'])}）算爆款")

    sec("三、内容类型")
    for t in res["types"]:
        kv(f"　{t['kind']}", f"{t['count']} 条（{pct(t['share'], 1)}）　平均互动率 {pct(t['rate'])}",
           f"平均曝光 {fmt_int(t['avg_imp'])}　爆款 {t['burst']} 条")

    sec("四、发布时间")
    if res["has_time"]:
        bw = res["by_wd"].get(res["best_wd"]) if res["best_wd"] is not None else None
        kv("最佳星期", f"{WEEK[res['best_wd']]}（{pct(bw['rate'])}）" if bw else "—",
           f"{bw['count']} 条，平均曝光 {fmt_int(bw['avg_imp'])}" if bw else "")
        bb = res["by_bin"].get(res["best_bin"]) if res["best_bin"] else None
        kv("最佳时段", f"{res['best_bin']}（{pct(bb['rate'])}）" if bb else "—",
           f"{bb['count']} 条" if bb else "")
        top = sorted(res["by_wd"].items(), key=lambda kv2: -kv2[1]["rate"])[:3]
        kv("星期前三", "、".join(f"{WEEK[w]} {pct(v['rate'])}" for w, v in top), "按平均互动率排")
        top = sorted(res["by_bin"].items(), key=lambda kv2: -kv2[1]["rate"])[:3]
        kv("时段前三", "、".join(f"{b} {pct(v['rate'])}" for b, v in top), "按平均互动率排")
    else:
        kv("最佳星期", "—", "表里没有发布时间列，只按日期统计；想按时段看，把发布时间补上再跑")
        top = sorted(res["by_wd"].items(), key=lambda kv2: -kv2[1]["rate"])[:3]
        if top:
            kv("星期前三", "、".join(f"{WEEK[w]} {pct(v['rate'])}" for w, v in top), "按平均互动率排")
        kv("时段", "—", "没有发布时间列，算不了时段")

    sec("五、粉丝增长与目标")
    kv("涨粉合计（净）", fmt_int(res["fans"]), "所有条目的涨粉相加，掉粉按负数扣")
    kv("掉粉", f"{len(res['drops'])} 条，合计 {fmt_int(res['drop_sum'])}",
       "单条涨粉为负的都算掉粉，单独列在问题清单里")
    if res["goal"]:
        g = res["goal"]
        kv("账号", meta.get("acc_line") or "—", "")
        kv("当前 / 目标粉丝", f"{fmt_int(g['current'])} → {fmt_int(g['target'])}",
           f"还要净增 {fmt_int(g['need'])} 粉")
        kv("需要日均涨粉", f"{g['need_daily']:.2f} 粉/天" if g["need_daily"] is not None else "—",
           f"净增 ÷ 期限 {fmt_int(g['days'])} 天" if g["days"] else "没写期限天数")
        kv("近 30 天实际日均", f"{g['actual_daily']:.2f} 粉/天",
           f"近 30 天 {g['recent_n']} 条内容合计涨粉 {fmt_int(g['recent_fans'])}，按 30 个自然日摊")
        kv("判断", g["status"],
           "60% 以上算「有差距」，不到 60% 算「差距大」"
           if g["status"] in ("有差距", "差距大") else "实际日均已经追平或超过需要值")
        kv("按当前速度", f"还要 {g['eta']} 天" if g["eta"] else "—", "当前速度 × 需要净增 = 预计天数")
    else:
        kv("目标差距", "没算", "要算这项，给一张账号表（目标粉丝数、当前粉丝数、期限天数），"
           "或者加 --target 10000 --current 3200 --days 90")

    sec("六、数据质量")
    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    kv("问题", f"✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条", "明细见《问题清单.xlsx》")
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
        for j in range(1, 4):
            ws.cell(r, j).border = box
        r += 1
    for j, w in enumerate([26, 40, 62], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    # 逐条
    ws2 = wb.create_sheet("逐条")
    head = ["序号", "发布日期", "星期", "时段", "标题", "内容类型", "曝光", "点赞", "收藏",
            "评论", "分享", "互动数", "互动率", "涨粉", "涨粉率", "是否爆款", "备注"]
    ws2.append([f"逐条表现（共 {res['count']} 条，标黄的是爆款，标红的是不计入统计的行）"])
    ws2["A1"].font = Font(bold=True, size=12)
    ws2.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(head))
    head_row(ws2, 3, head)
    for i, p in enumerate(res["rows"], 1):
        note = p["note"]
        if not p["valid"]:
            why = "曝光为 0" if not p.get("imp") else ("互动数超过曝光" if p["inter"] > (p.get("imp") or 0)
                                                   else "数据不全")
            note = f"{why}，不计入统计" + ("；" + note if note else "")
        ws2.append([i, p["date"].isoformat() if p.get("date") else "",
                    WEEK[p["weekday"]] if p["weekday"] is not None else "",
                    p["bin"] or "", p["title"], p["kind"],
                    float(p["imp"]) if p.get("imp") is not None else None,
                    float(p["like"]) if p.get("like") is not None else None,
                    float(p["fav"]) if p.get("fav") is not None else None,
                    float(p["cmt"]) if p.get("cmt") is not None else None,
                    float(p["shr"]) if p.get("shr") is not None else None,
                    float(p["inter"]) if p["inter"] is not None else None,
                    float(q(p["rate"], Decimal("0.000001")))
                    if (p["rate"] is not None and p["valid"]) else "N/A",
                    float(p["fans"]) if p.get("fans") is not None else None,
                    float(q(p["fan_rate"], Decimal("0.000001")))
                    if (p["fan_rate"] is not None and p["valid"]) else "N/A",
                    "爆款" if p["burst"] else "", note])
        rr = 3 + i
        for j in range(1, len(head) + 1):
            ws2.cell(rr, j).border = box
        ws2.cell(rr, 13).number_format = "0.00%"
        ws2.cell(rr, 15).number_format = "0.00%"
        for j in (7, 8, 9, 10, 11, 12, 14):
            ws2.cell(rr, j).number_format = "#,##0"
        if not p["valid"]:
            for j in range(1, len(head) + 1):
                ws2.cell(rr, j).fill = red
        elif p["burst"]:
            for j in range(1, len(head) + 1):
                ws2.cell(rr, j).fill = yellow
    for j, w in enumerate([6, 11, 8, 7, 40, 9, 10, 8, 8, 8, 8, 9, 9, 8, 9, 9, 26], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "E4"

    # 类型对比
    ws3 = wb.create_sheet("类型对比")
    head3 = ["内容类型", "条数", "占比", "曝光合计", "互动合计", "平均互动率",
             "平均曝光", "涨粉合计", "爆款数", "怎么调"]
    ws3.append(["内容类型对比（按条数排；互动率高的类型值得加量）"])
    ws3["A1"].font = Font(bold=True, size=12)
    ws3.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(head3))
    head_row(ws3, 3, head3)
    for i, t in enumerate(res["types"], 1):
        tip = "条数太少，先多发几条再看" if t["count"] < 3 else (
            "互动率最高，值得加量" if t["rate"] is not None and res["mean_rate"] is not None
            and t["rate"] >= res["mean_rate"] else "低于均值，换选题或换形式再试")
        ws3.append([t["kind"], t["count"], float(t["share"]) if t["share"] is not None else None,
                    float(t["imp"]), float(t["inter"]),
                    float(t["rate"]) if t["rate"] is not None else None,
                    float(t["avg_imp"]) if t["avg_imp"] is not None else None,
                    float(t["fans"]), t["burst"], tip])
        rr = 3 + i
        ws3.cell(rr, 3).number_format = "0.00%"
        ws3.cell(rr, 6).number_format = "0.00%"
        ws3.cell(rr, 4).number_format = "#,##0"
        ws3.cell(rr, 5).number_format = "#,##0"
        ws3.cell(rr, 7).number_format = "#,##0"
        ws3.cell(rr, 8).number_format = "#,##0"
        for j in range(1, len(head3) + 1):
            ws3.cell(rr, j).border = box
    tot = 3 + len(res["types"]) + 1
    ws3.cell(tot, 1, "合计").font = Font(bold=True)
    ws3.cell(tot, 2, res["count"])
    ws3.cell(tot, 4, float(res["imp"])).number_format = "#,##0"
    ws3.cell(tot, 5, float(res["inter"])).number_format = "#,##0"
    ws3.cell(tot, 6, float(res["mean_rate"]) if res["mean_rate"] is not None else None).number_format = "0.00%"
    ws3.cell(tot, 8, float(res["fans"])).number_format = "#,##0"
    ws3.cell(tot, 9, len(res["bursts"]))
    for j in range(1, len(head3) + 1):
        ws3.cell(tot, j).font = Font(bold=True)
        ws3.cell(tot, j).fill = green
        ws3.cell(tot, j).border = box
    for j, w in enumerate([14, 8, 9, 12, 12, 12, 12, 12, 9, 30], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    # 时段对比
    ws4 = wb.create_sheet("时段对比")
    ws4.append(["按星期 / 按时段看表现（平均互动率高的就是你的黄金时间）"])
    ws4["A1"].font = Font(bold=True, size=12)
    ws4.merge_cells("A1:E1")
    r = 3
    ws4.cell(r, 1, "一、按星期").font = Font(bold=True)
    r += 1
    head4 = ["星期", "条数", "平均互动率", "平均曝光", "备注"]
    head_row(ws4, r, head4)
    for w in range(7):
        r += 1
        d = res["by_wd"].get(w)
        ws4.cell(r, 1, WEEK[w])
        ws4.cell(r, 2, d["count"] if d else 0)
        if d:
            ws4.cell(r, 3, float(d["rate"])).number_format = "0.00%"
            ws4.cell(r, 4, float(d["avg_imp"])).number_format = "#,##0"
        else:
            ws4.cell(r, 3, "—")
            ws4.cell(r, 4, "—")
        ws4.cell(r, 5, "最佳" if w == res["best_wd"] else "")
        for j in range(1, 6):
            ws4.cell(r, j).border = box
    r += 2
    ws4.cell(r, 1, "二、按时段").font = Font(bold=True)
    r += 1
    head_row(ws4, r, head4)
    for name, lo, hi in TIME_BINS:
        r += 1
        d = res["by_bin"].get(name)
        ws4.cell(r, 1, f"{name}（{lo:02d}–{hi:02d} 点）")
        ws4.cell(r, 2, d["count"] if d else 0)
        if d:
            ws4.cell(r, 3, float(d["rate"])).number_format = "0.00%"
            ws4.cell(r, 4, float(d["avg_imp"])).number_format = "#,##0"
        else:
            ws4.cell(r, 3, "—")
            ws4.cell(r, 4, "—")
        ws4.cell(r, 5, "最佳" if name == res["best_bin"] else "")
        for j in range(1, 6):
            ws4.cell(r, j).border = box
    if res["matrix"]:
        r += 2
        ws4.cell(r, 1, "三、星期 × 时段（平均互动率，— 表示这个时间没发过）").font = Font(bold=True)
        r += 1
        ws4.cell(r, 1, "星期")
        for j, (name, _, _) in enumerate(TIME_BINS, 2):
            ws4.cell(r, j, name).font = Font(bold=True)
            ws4.cell(r, j).fill = head_fill
        ws4.cell(r, 1).font = Font(bold=True)
        ws4.cell(r, 1).fill = head_fill
        for w in range(7):
            r += 1
            ws4.cell(r, 1, WEEK[w])
            for j, (name, _, _) in enumerate(TIME_BINS, 2):
                vals = res["matrix"].get(w, {}).get(name)
                if vals:
                    ws4.cell(r, j, float(sum(vals, Decimal(0)) / len(vals))).number_format = "0.00%"
                else:
                    ws4.cell(r, j, "—")
                ws4.cell(r, j).border = box
            ws4.cell(r, 1).border = box
    for j, w in enumerate([18, 9, 14, 14, 30], 1):
        ws4.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    return True


def build_plan(out, res, plan, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "30天排期"
    ws["A1"] = f"30 天起号排期（{meta['title']}）"
    ws["A1"].font = Font(bold=True, size=13)
    ws.merge_cells("A1:K1")
    ws["A2"] = (f"每周 {plan['nweek']} 条，发布日：{'、'.join(plan['weekdays'])}；"
                f"类型按互动率排名加权（{'、'.join(f'{k} {v}' for k, v in plan['weights'].items())}）。"
                "日期从基准日的第二天开始算。")
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells("A2:K2")
    ws.row_dimensions[2].height = 30
    head = ["第几天", "日期", "星期", "是否发布", "时段", "内容类型", "选题方向",
            "参考标题（同类型最好的一条）", "曝光目标", "互动目标", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    for i, row in enumerate(plan["rows"], 5):
        vals = [row["day"], row["date"].isoformat(), row["weekday"],
                "发" if row["publish"] else "—",
                f"{row['bin']} {row['hour']:02d}:00" if row["bin"] else "—",
                row["kind"] or "—", row["topic"] or "—", row["ref"] or "—",
                row["imp_target"], row["inter_target"], row["note"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            c.border = box
            if j in (9, 10):
                c.number_format = "#,##0"
        if row["publish"]:
            for j in range(1, len(head) + 1):
                ws.cell(i, j).fill = green
    for j, w in enumerate([8, 12, 8, 9, 12, 11, 13, 42, 11, 11, 26], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A5"

    ws2 = wb.create_sheet("排期说明")
    lines = [
        ("这份排期怎么来的", ""),
        ("每周条数", f"{plan['nweek']} 条，按历史周均 "
         + (f"{res['weekly']:.2f}" if res["weekly"] is not None else "（没有可用的日期）")
         + " 四舍五入，限制在 3–14 条之间"),
        ("发布日", "、".join(plan["weekdays"]) + "：按各星期的平均互动率从高到低取，"
         "数据不够时用 周二/周四/周六/周日的常规节奏补"),
        ("时段", "每个发布日用它自己表现最好的时段；没有数据就用全局最好的时段"),
        ("类型顺序", "、".join(plan["types"]) + "：按平均互动率排名，权重 "
         + "、".join(f"{k} {v}" for k, v in plan["weights"].items()) + "，按权重轮着排"),
        ("曝光目标", "取该类型的历史平均曝光，四舍五入到百位"),
        ("互动目标", "曝光目标 × 该类型的平均互动率"),
        ("参考标题", "同类型里互动率最高的那条，拿来当选题手感，不是让你照抄"),
        ("", ""),
        ("要注意的", ""),
        ("排期不是保证", "排期只是把「什么时候发、发什么类型」固定下来，内容本身不行，发得再准也没用"),
        ("别一次改太多", "频率、类型、时段三件事一次只调一件，不然下个月看不出是哪一项起了作用"),
        ("断更比发得少更伤", f"这份数据里最长断了 {res['gap']} 天；起号期宁可少发，也别停"),
        ("数据回填", "按排期发完之后，把新的数据导出来再跑一次 report，对比「类型对比」和「时段对比」"),
        ("", ""),
        ("口径", DISCLAIM),
    ]
    for i, (a, b) in enumerate(lines, 1):
        ws2.cell(i, 1, a).font = Font(bold=True if b == "" else False)
        ws2.cell(i, 2, b).alignment = Alignment(wrap_text=True, vertical="top")
        if b == "" and a:
            ws2.cell(i, 1).fill = green
        ws2.merge_cells(start_row=i, start_column=2, end_row=i, end_column=6)
    for j, w in enumerate([16, 100], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))
    return True


def build_problems(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "问题清单"
    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    ws["A1"] = f"问题清单（{meta['title']}）"
    ws["A1"].font = Font(bold=True, size=13)
    ws.merge_cells("A1:E1")
    ws["A2"] = f"✘ 必须改 {len(bad)} 条　⚠ 留意 {len(warn)} 条　· 看一眼 {len(info)} 条；数据来源：{meta['note']}"
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells("A2:E2")
    head = ["级别", "行号", "对象", "问题", "怎么改"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    for i, p in enumerate(res["problems"], 5):
        ws.cell(i, 1, p["lv"])
        ws.cell(i, 2, p["row"] or "")
        ws.cell(i, 3, p["who"])
        ws.cell(i, 4, p["what"])
        ws.cell(i, 5, p["fix"])
        fill = red if p["lv"] == "✘" else (yellow if p["lv"] == "⚠" else None)
        for j in range(1, 6):
            c = ws.cell(i, j)
            c.border = box
            c.alignment = Alignment(vertical="top", wrap_text=True)
            if fill:
                c.fill = fill
    if not res["problems"]:
        ws.cell(5, 1, "（没发现问题）")
    for j, w in enumerate([6, 7, 24, 46, 56], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))
    return True


# ---------- 命令 ----------

def load_posts(a):
    f = hk.need_file(a.posts, ".xlsx", ".xlsm", ".csv")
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
            _, _, sc = find_header(rows, POST_ALIASES, POST_ORDER, score_post)
            if sc > best[0]:
                best = (sc, (name, rows))
        if best[0] < 0:
            raise hk.UserError("没找到内容表：表头里至少要有一列「曝光」（或播放量/展现量）"
                               "和一列「发布日期」")
        pick = best[1]
    name, rows = pick
    hrow, cols, sc = find_header(rows, POST_ALIASES, POST_ORDER, score_post)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到表头：需要「发布日期」和「曝光」两列，"
                           "表头放在前几行，别合并单元格")
    return f, name, rows, hrow, cols


def load_account(a):
    acc = {}
    if getattr(a, "account", None):
        f2 = hk.need_file(a.account, ".xlsx", ".xlsm", ".csv")
        for _n, rows in open_book(f2, None):
            got = parse_account(rows)
            if got:
                acc.update({k: v for k, v in got.items() if k not in acc})
    for k, v in (("target", getattr(a, "target", None)), ("days", getattr(a, "days", None)),
                 ("current", getattr(a, "current", None))):
        if v is not None:
            x = to_num(v)
            if x is not None:
                acc[k] = x
    return acc


def cmd_report(a):
    base = parse_date(a.today) or date.today()
    f, sheet, rows, hrow, cols = load_posts(a)
    posts = parse_posts(rows, hrow, cols)
    if not posts:
        raise hk.UserError(f"「{sheet}」里只有表头，没有内容；先跑 sample 看看表该怎么填")
    acc = load_account(a)
    res = analyze(posts, acc, base)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    name = acc.get("position") or acc.get("platform") or ""
    title = f"{acc.get('platform', '')} {name}".strip() or "未写账号信息"
    meta = {
        "title": title,
        "note": f"数据来源：{f.name}（工作表「{sheet}」）；按 {base.isoformat()} 为基准日，"
                f"爆款门槛 = 平均互动率 × {int(BURST_MULT)}。曝光、互动、涨粉以平台后台为准。",
        "acc_line": "　".join(x for x in [
            acc.get("platform", ""), acc.get("position", ""),
            f"目标人群：{acc['audience']}" if acc.get("audience") else ""] if x),
    }
    diag = hk.new_path(out_dir / "账号诊断.xlsx")
    plan_x = hk.new_path(out_dir / "起号排期.xlsx")
    prob_x = hk.new_path(out_dir / "问题清单.xlsx")
    build_diag(diag, res, meta)
    plan = make_plan(res, base)
    build_plan(plan_x, res, plan, meta)
    build_problems(prob_x, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(POST_NAME[r] for r in POST_ORDER if r in cols))
    print(f"内容 {res['count']} 条，其中 {res['valid_n']} 条计入统计"
          f"（{res['count'] - res['valid_n']} 条数据不全或互动数超过曝光）")

    print("\n一、内容量与节奏")
    if res["weekly"] is not None:
        print(f"  覆盖 {res['span']} 天（{res['first']} ~ {res['last']}）"
              f"　发布频率 {res['weekly']:.2f} 条/周")
    else:
        print("  没有可用的日期，算不了频率")
    tail = (f"距上一条 {res['since_last']} 天" if res["since_last"] is not None
            else "没有可用的日期")
    if res["gap"]:
        print(f"  最长断更 {res['gap']} 天（{res['gap_at']} 之后）　{tail}")
    else:
        print(f"  没有断更　{tail}")

    print("\n二、互动表现")
    print(f"  曝光 {fmt_int(res['imp'])}　互动 {fmt_int(res['inter'])}"
          f"（赞 {fmt_int(res['like'])} / 藏 {fmt_int(res['fav'])} / 评 {fmt_int(res['cmt'])}"
          f" / 转 {fmt_int(res['shr'])}）")
    print(f"  平均互动率 {pct(res['mean_rate'])}　整体互动率 {pct(res['overall_rate'])}"
          f"　赞藏比 {res['like_fav']:.2f}" if res["like_fav"] is not None else
          f"  平均互动率 {pct(res['mean_rate'])}")
    print(f"  爆款 {len(res['bursts'])} 条，爆款率 {pct(res['burst_rate'])}"
          f"（门槛：互动率 > {pct(res['burst_line'])}）")

    print("\n三、内容类型对比")
    tbl = [[t["kind"], t["count"], pct(t["share"], 1), pct(t["rate"]),
            fmt_int(t["avg_imp"]), fmt_int(t["fans"]), t["burst"]] for t in res["types"]]
    print_table(["类型", "条数", "占比", "平均互动率", "平均曝光", "涨粉合计", "爆款"], tbl)

    print("\n四、发布时间")
    if res["best_wd"] is not None:
        if res["has_time"]:
            print(f"  最佳星期 {WEEK[res['best_wd']]}　最佳时段 {res['best_bin'] or '—'}")
        else:
            print(f"  最佳星期 {WEEK[res['best_wd']]}　"
                  f"最佳时段 —（表里没有发布时间列，算不了时段）")
    else:
        print("  没有可用的日期")

    print("\n五、粉丝增长与目标")
    print(f"  涨粉合计 {fmt_int(res['fans'])}　掉粉 {len(res['drops'])} 条合计 {fmt_int(res['drop_sum'])}")
    g = res["goal"]
    if g:
        print(f"  当前 {fmt_int(g['current'])} → 目标 {fmt_int(g['target'])}，"
              f"还要净增 {fmt_int(g['need'])} 粉")
        print(f"  需要日均 {g['need_daily']:.2f} 粉/天" if g["need_daily"] is not None
              else "  没写期限天数，算不了日均")
        print(f"  近 30 天实际 {g['actual_daily']:.2f} 粉/天（{g['recent_n']} 条内容合计 "
              f"{fmt_int(g['recent_fans'])} 粉）→ {g['status']}"
              + (f"，按这个速度还要 {g['eta']} 天" if g["eta"] else ""))
    else:
        print("  没给账号目标（平台/目标粉丝数/当前粉丝数/期限天数），这项跳过")

    print(f"\n六、数据检查：✘ {len([p for p in res['problems'] if p['lv'] == '✘'])} 条，"
          f"⚠ {len([p for p in res['problems'] if p['lv'] == '⚠'])} 条，"
          f"· {len([p for p in res['problems'] if p['lv'] == '·'])} 条")
    for p in res["problems"][:6]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where}　{p['what']}")
    if len(res["problems"]) > 6:
        print(f"  （还有 {len(res['problems']) - 6} 条，见「问题清单」）")

    print("\n七、30 天排期")
    print(f"  每周 {plan['nweek']} 条，发布日：{'、'.join(plan['weekdays'])}；"
          f"主推类型：{plan['types'][0]}（权重 {plan['weights'].get(plan['types'][0], 1)}）")
    n_pub = sum(1 for r in plan["rows"] if r["publish"])
    print(f"  30 天共排 {n_pub} 条")

    print("\n已生成：")
    print(f"  {diag}\n    4 张表：总览（六大块指标）、逐条、类型对比、时段对比")
    print(f"  {plan_x}\n    2 张表：30天排期、排期说明")
    print(f"  {prob_x}\n    1 张表：问题清单（✘/⚠/·，每条写清行号、问题、怎么改）")
    print("\n改过数据重新跑一次，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    print("内置例子自检（账号起号诊断）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def P(d, h, title, kind, imp, like, fav, cmt, shr, fans, row=0):
        return {"row": row, "date": date.fromisoformat(d) if d else None, "hour": h,
                "title": title, "kind": kind, "note": "",
                "imp": to_num(imp), "like": to_num(like), "fav": to_num(fav),
                "cmt": to_num(cmt), "shr": to_num(shr), "fans": to_num(fans), "raw": {}}

    base = date(2026, 11, 30)
    posts = [
        P("2026-11-26", 20, "图文一条", "图文", "2000", "6", "3", "1", "0", "5", 2),
        P("2026-11-27", 9, "视频一条", "视频", "1000", "12", "5", "2", "1", "-2", 3),
        P("2026-11-28", 21, "口播一条", "口播", "1000", "18", "8", "3", "1", "10", 4),
        P("2026-11-29", 21, "爆款一条", "图文", "1000", "120", "50", "20", "10", "40", 5),
        P("2026-11-30", 12, "曝光为零", "视频", "0", "0", "0", "0", "0", "3", 6),
    ]
    acc = {"target": Decimal(1300), "current": Decimal(1000), "days": Decimal(30)}
    r = analyze(posts, acc, base)

    print("\n例子 1：4 条有效 + 1 条曝光为 0，互动率 1% / 2% / 3% / 20%")
    ok(r["valid_n"] == 4, f"计入统计 {r['valid_n']} 条（曝光为 0 的不算，应 4）")
    ok(q(r["mean_rate"], Decimal("0.000001")) == Decimal("0.063750"),
       f"平均互动率 =（0.5%+2%+3%+20%）÷4 = {pct(r['mean_rate'], 3)}（应 6.375%）")
    ok(q(r["burst_line"], Decimal("0.000001")) == Decimal("0.191250"),
       f"爆款门槛 = 6.375% × 3 = {pct(r['burst_line'], 3)}（应 19.125%）")
    ok(len(r["bursts"]) == 1 and r["bursts"][0]["title"] == "爆款一条",
       f"爆款 {len(r['bursts'])} 条，是「爆款一条」（20% > 19.125%）")
    ok(q(r["burst_rate"]) == Decimal("0.25"), f"爆款率 = 1 ÷ 4 = {pct(q(r['burst_rate']))}（应 25.00%）")
    ok(q(r["like_fav"]) == Decimal("2.3636"),
       f"赞藏比 = 156 ÷ 66 = {r['like_fav']:.4f}（应 2.3636）")
    ok(q(r["overall_rate"], Decimal("0.000001")) == Decimal("0.052000"),
       f"整体互动率 = 260 ÷ 5000 = {pct(r['overall_rate'], 3)}（应 5.200%，和逐条均值 6.375% 不同）")

    print("\n例子 2：发布频率和断更")
    ok(q(r["weekly"], Decimal("0.01")) == Decimal("7.00"),
       f"5 天发 4 条（11-26~11-30 覆盖 5 天）→ 周均 {r['weekly']:.2f} 条（应 7.00）")
    r2 = analyze([P("2026-11-01", 20, "a", "图文", "1000", "10", "0", "0", "0", "1", 2),
                  P("2026-11-02", 20, "b", "图文", "1000", "10", "0", "0", "0", "1", 3),
                  P("2026-11-15", 20, "c", "图文", "1000", "10", "0", "0", "0", "1", 4)], None, base)
    ok(r2["gap"] == 12, f"11-02 到 11-15 中间空了 {r2['gap']} 天（应 12）")

    print("\n例子 3：类型对比和最佳时段")
    tmap = {t["kind"]: t for t in r["types"]}
    ok(q(tmap["图文"]["rate"], Decimal("0.000001")) == Decimal("0.102500"),
       f"图文平均互动率 =（0.5%+20%）÷2 = {pct(tmap['图文']['rate'], 3)}（应 10.25%）")
    ok(r["best_wd"] == 6, f"最佳星期是 {WEEK[r['best_wd']]}（20% 那条在星期日，应 星期日）")
    ok(r["best_bin"] == "晚上", f"最佳时段是 {r['best_bin']}（三条 20:00 之后，应 晚上）")

    print("\n例子 4：目标差距三档")
    g = r["goal"]
    ok(q(g["need_daily"]) == Decimal("10") and g["status"] == "差距大",
       f"目标 1300、当前 1000、30 天 → 需要 {g['need_daily']:.0f} 粉/天，"
       f"实际 {g['actual_daily']:.2f} 粉/天 → {g['status']}（应 差距大）")
    g2 = analyze(posts, {"target": Decimal(1030), "current": Decimal(1000),
                         "days": Decimal(30)}, base)["goal"]
    ok(g2["status"] == "能达成", f"目标只差 30 粉（1 粉/天）→ {g2['status']}（应 能达成）")
    g3 = analyze(posts, {"target": Decimal(1075), "current": Decimal(1000),
                         "days": Decimal(30)}, base)["goal"]
    ok(g3["status"] == "有差距",
       f"目标差 75 粉（2.5 粉/天，实际 1.77）→ {g3['status']}（应 有差距）")

    print("\n例子 5：掉粉单独统计")
    ok(len(r["drops"]) == 1 and q(r["drop_sum"]) == Decimal("-2"),
       f"掉粉 {len(r['drops'])} 条，合计 {r['drop_sum']}（应 1 条、-2）")
    ok(any("掉粉" in p["what"] for p in r["problems"]), "掉粉在问题清单里单列一条")

    print("\n例子 6：各类异常")
    bad = [P("2026-11-20", 20, "重复标题", "图文", "300", "520", "260", "80", "40", "5", 2),
           P("2026-11-21", 20, "重复标题", "", "1000", "10", "0", "0", "0", "1", 4),
           P("2026-11-19", 20, "倒挂", "图文", "1000", "10", "0", "0", "0", "1", 5)]
    r6 = analyze(bad, None, base)
    ok(any(p["lv"] == "✘" and "互动数" in p["what"] for p in r6["problems"]),
       "互动数 900 > 曝光 300 → ✘ 并不计入统计")
    ok(r6["valid_n"] == 2, f"被排除后只剩 {r6['valid_n']} 条有效（应 2）")
    ok(any(p["lv"] == "⚠" and "标题重复" in p["what"] for p in r6["problems"]), "重复标题 → ⚠")
    ok(any(p["lv"] == "✘" and "内容类型为空" in p["what"] for p in r6["problems"]), "内容类型为空 → ✘")
    ok(any("倒挂" in p["what"] for p in r6["problems"]), "第 11-19 排序在 11-21 之后 → 报日期倒挂")

    print("\n例子 7：数字写法（1.2万 / 3k / 带逗号）")
    ok(to_num("1.2万") == Decimal("12000") and to_num("3k") == Decimal("3000")
       and to_num("12,345") == Decimal("12345"), "1.2万 = 12000、3k = 3000、12,345 = 12345")
    r7 = analyze([P("2026-11-20", 20, "万", "图文", "1.2万", "300", "100", "50", "50", "2", 2)],
                 None, base)
    ok(q(r7["rows"][0]["rate"], Decimal("0.000001")) == Decimal("0.041667"),
       f"互动率 = 500 ÷ 12000 = {pct(r7['rows'][0]['rate'], 3)}（应 4.167%）")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：互动率、爆款门槛与爆款率、赞藏比、整体互动率、周均、断更、"
          "类型均值、最佳星期/时段、目标三档、掉粉、异常排除、数字写法都对。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    base = parse_date(a.today) or date.today()

    def d(n):
        return base + timedelta(days=int(n))

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "内容数据.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "内容数据.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "内容数据"
    ws["A1"] = "内容数据（示例，数字是编的；共 40 条、3 种类型，故意留了几处问题）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = ("第 12 行互动数比曝光大、第 18 行曝光为 0、第 27 行标题和第 3 行重复、"
                "第 35/36 行日期倒挂、第 39 行类型为空、第 34 行曝光写成「1.2万」、"
                "另有 2 条掉粉；-29 天到 -17 天之间断了 12 天。")
    ws.merge_cells("A2:K2")
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")

    head = ["发布日期", "发布时间", "标题", "内容类型", "曝光", "点赞", "收藏", "评论", "分享", "涨粉"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")

    rows = [
        (-70, "20:30", "3 个月从小白到接单：我的自学路线全公开", "图文", 3200, 120, 45, 12, 6, 8),
        (-69, "21:00", "开箱｜300 块的空气炸锅到底值不值", "视频", 8600, 210, 60, 18, 9, 15),
        (-68, "19:40", "避坑｜第一次买烤箱踩的 5 个坑", "图文", 2600, 96, 38, 9, 4, 6),
        (-67, "12:10", "说句实话：新手别一上来就买设备", "口播", 1500, 88, 22, 15, 5, 9),
        (-66, "20:50", "5 分钟学会打奶泡（新手版）", "视频", 12000, 300, 95, 26, 12, 22),
        (-65, "08:30", "打工人早餐 10 分钟搞定（附清单）", "图文", 1800, 62, 20, 6, 3, 4),
        (-63, "21:20", "记录我的一天：6 点起床都做了什么", "视频", 15600, 380, 120, 30, 15, 30),
        (-62, "07:50", "租房改造前后对比，花了 800 块", "图文", 4200, 180, 70, 14, 8, 12),
        (-60, "20:10", "做号 3 个月，我最后悔的 3 件事", "口播", 2100, 140, 35, 20, 8, 14),
        (-59, "22:00", "实测：9.9 和 99 的收纳盒差在哪", "视频", 9800, 250, 70, 22, 10, 18),
        (-58, "18:30", "新手做手冲咖啡，器具只买这 3 件", "图文", 1400, 55, 18, 5, 2, 3),
        (-56, "21:10", "（导数据串列了）这条互动数是假的", "视频", 300, 520, 260, 80, 40, 25),
        (-55, "12:40", "周末去了一趟郊区，路线和花费都在这", "图文", 5600, 210, 90, 20, 9, 16),
        (-54, "20:00", "为什么你的内容没人看（3 个原因）", "口播", 1800, 120, 30, 18, 7, 11),
        (-52, "21:30", "跟着我收拾厨房，30 分钟搞定", "视频", 11000, 280, 85, 24, 11, 20),
        (-51, "09:10", "100 块以内的通勤包，实测 6 款", "图文", 2400, 88, 30, 8, 4, 6),
        (-49, "20:20", "第一次拍 vlog，剪了 6 个小时", "视频", 6700, 190, 55, 15, 7, 12),
        (-48, "13:00", "这条曝光还没回来", "图文", 0, 0, 0, 0, 0, 0),
        (-47, "21:00", "别急着辞职做自媒体", "口播", 2600, 160, 40, 22, 9, 16),
        (-45, "20:40", "这 3 个 App 让我每天省 1 小时", "视频", 13500, 340, 100, 28, 13, 26),
        (-44, "19:20", "厨房收纳我踩过的坑，别再买了", "图文", 3800, 150, 55, 12, 6, 10),
        (-42, "21:15", "周末露营装备清单，全部摊开给你看", "视频", 7600, 200, 60, 16, 8, 14),
        (-41, "10:30", "面试被问到这个问题，我这样答", "图文", 900, 40, 12, 4, 2, 2),
        (-40, "20:00", "普通人做副业，先想清楚这 3 个问题", "口播", 1700, 105, 28, 16, 6, 9),
        (-38, "21:00", "用一个公式算出你的通勤成本", "视频", 10500, 270, 80, 22, 10, 18),
        (-37, "18:45", "一年读 50 本书，我的选书方法", "图文", 2200, 85, 28, 7, 3, -3),
        (-35, "20:30", "避坑｜第一次买烤箱踩的 5 个坑", "视频", 8900, 230, 65, 19, 9, 15),
        (-33, "21:40", "护肤品空瓶记：这 4 瓶会回购", "图文", 3100, 130, 48, 11, 5, -5),
        (-31, "12:00", "涨粉慢不一定是内容差", "口播", 1200, 75, 18, 11, 4, 3),
        (-29, "20:50", "我把书桌重装了一遍，花了 400", "视频", 14200, 350, 105, 30, 14, 170),
        (-17, "21:00", "租房党怎么选床垫（含预算表）", "图文", 5200, 200, 85, 18, 9, 120),
        (-15, "20:30", "试了 7 天早睡，身体有什么变化", "视频", 11800, 290, 90, 25, 12, 130),
        (-13, "19:50", "第一次做吐司，失败 3 次后的配方", "图文", 500, 55, 30, 12, 8, 20),
        (-11, "21:10", "教你 3 招把旧衣服穿出新感觉", "视频", "1.2万", 320, 95, 27, 13, 140),
        (-7, "20:00", "我为什么停更了两周", "口播", 2400, 150, 38, 21, 8, 110),
        (-9, "09:30", "副业接单第 1 个月，收入和我预想的不一样", "图文", 4100, 160, 60, 14, 7, 150),
        (-5, "21:30", "一个人吃饭，15 分钟做三道菜", "视频", 9600, 240, 70, 20, 9, 160),
        (-3, "20:15", "地铁通勤 40 分钟，我这样利用", "图文", 3500, 140, 52, 12, 6, 120),
        (-2, "12:20", "聊聊我理解的「起号」", "", 1900, 115, 30, 17, 6, 130),
        (-1, "21:00", "拆解一条 10 万赞的视频是怎么剪的", "视频", 13000, 330, 100, 26, 12, 150),
    ]
    for i, (off, hm, title, kind, imp, like, fav, cmt, shr, fans) in enumerate(rows, 5):
        vals = [d(off), hm, title, kind, imp, like, fav, cmt, shr, fans]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j == 1:
                c.number_format = "yyyy-mm-dd"
            if j >= 5:
                c.number_format = "#,##0"
    for j, w in enumerate([12, 10, 46, 10, 10, 8, 8, 8, 8, 8], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A5"

    wb.save(str(out))

    acc = Path(out).with_name("账号目标.xlsx")
    acc = hk.new_path(acc)
    wb2 = Workbook()
    w3 = wb2.active
    w3.title = "账号目标"
    w3["A1"] = "账号目标（示例，数字是编的）"
    w3["A1"].font = Font(bold=True, size=12)
    kv = [("平台", "小红书"),
          ("账号定位", "职场 + 生活方式分享"),
          ("目标人群", "25–35 岁一二线城市上班族"),
          ("目标粉丝数", 7500),
          ("期限天数", 90),
          ("当前粉丝数", 3000)]
    for i, (k, v) in enumerate(kv, 3):
        w3.cell(i, 1, k).font = Font(bold=True)
        w3.cell(i, 1).fill = head_fill
        c = w3.cell(i, 2, v)
        if isinstance(v, int):
            c.number_format = "#,##0"
    for j, w in enumerate([14, 30], 1):
        w3.column_dimensions[get_column_letter(j)].width = w
    wb2.save(str(acc))

    print(f"已存：{out}（40 条内容，3 种类型）")
    print(f"已存：{acc}（平台、定位、目标人群、目标粉丝 7500、期限 90 天、当前 3000）")
    print("问题样例（按第几条数）：第 12 条互动数超过曝光、第 18 条曝光为 0、第 27 条标题重复、"
          "第 35/36 条日期倒挂、第 39 条类型为空、2 条掉粉（-3、-5）、-29 到 -17 之间空了 11 天。")
    print("核对：38 条计入统计，曝光合计 224,500，互动合计 10,027，平均互动率 6.06%，"
          "整体互动率 4.47%，赞藏比 3.18。")
    print("目标：还要净增 4,500 粉 ÷ 90 天 = 50 粉/天，近 30 天 1,400 粉 ÷ 30 = 46.67 粉/天 → 有差距"
          "（按当前速度要 97 天）。")
    print("\n接着跑：report 内容数据.xlsx --account 账号目标.xlsx")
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
    print("只用 openpyxl 和标准库（Decimal 算比例），不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="qihao.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("report", help="出账号诊断、起号排期、问题清单三个 Excel")
    c.add_argument("posts", help="内容数据（xlsx/csv：发布日期、标题、内容类型、曝光、点赞、收藏、评论、分享、涨粉）")
    c.add_argument("--account", help="账号目标表（平台、账号定位、目标人群、目标粉丝数、期限天数、当前粉丝数）")
    c.add_argument("--sheet", help="内容在 Excel 的第几张表")
    c.add_argument("--target", help="直接指定目标粉丝数")
    c.add_argument("--current", help="直接指定当前粉丝数")
    c.add_argument("--days", help="直接指定期限天数")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="基准日（默认今天），算断更、近 30 天、排期都用它")

    c = s.add_parser("check", help="内置小例子自检：互动率、爆款率、赞藏比、周均、断更、目标判断")
    c.add_argument("--today", help="自检用的基准日（默认固定值，方便核对）")

    c = s.add_parser("sample", help="造示例：内容数据（40 条、3 种类型）+ 账号目标")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="示例日期按哪天往前排（默认今天）")
    return hk.run(p, {"report": cmd_report, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
