"""彩票历史数据统计：读历史开奖表（期号、日期、红球 1–6 或前区 1–5、蓝球或后区 1–2），自动判断
双色球还是大乐透，算每个号码的出现次数、频率、当前遗漏、历史最大遗漏，和值分布、奇偶比、大小比、
三区分布、连号，按月对比购彩预算和实际支出；查号码越界、同一期重复号码、球数不对、期号重复、
日期倒挂。出号码统计、走势统计、预算对比三份 Excel。
只做历史统计，不预测下一期、不推荐号码、不承诺中奖。全部本机算，不联网、不调模型。
"""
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

DISCLAIM = ("只对已开奖的历史数据做统计：每期开奖是独立随机事件，历史频率和遗漏不能预测下一期，"
            "本报表不推荐号码、不承诺中奖。仅供统计和娱乐，理性购彩。")
WARN_LINE = "仅供统计和娱乐，理性购彩。"

GAMES = {
    "ssl": {"name": "双色球", "red_n": 6, "red_max": 33, "blue_n": 1, "blue_max": 16,
            "red": "红球", "blue": "蓝球", "small_max": 16,
            "zones": ((1, 11), (12, 22), (23, 33)),
            "bins": ((21, 40), (41, 60), (61, 80), (81, 100), (101, 120), (121, 140),
                     (141, 160), (161, 183))},
    "dlt": {"name": "大乐透", "red_n": 5, "red_max": 35, "blue_n": 2, "blue_max": 12,
            "red": "前区", "blue": "后区", "small_max": 17,
            "zones": ((1, 12), (13, 24), (25, 35)),
            "bins": ((15, 34), (35, 54), (55, 74), (75, 94), (95, 114), (115, 134),
                     (135, 154), (155, 165))},
}

CENT = Decimal("0.01")
DATE_RE = re.compile(r"(?P<y4>\d{4})[-/.年](?P<m4>\d{1,2})[-/.月](?P<d4>\d{1,2})|(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})")
EXCEL_EPOCH = date(1899, 12, 30)

# ---------- 表头 ----------

RED_RE = re.compile(r"^(红球|红)(\d{1,2})$")
FRONT_RE = re.compile(r"^(前区|前|红球|红)(\d{1,2})$")
BLUE_RE = re.compile(r"^(蓝球|蓝|篮球)$")
BACK_RE = re.compile(r"^(后区|后)(\d{1,2})$")
ISSUE_WORDS = ("期号", "期次", "开奖期号", "期数", "期", "issue", "期号数")
DATE_WORDS = ("日期", "开奖日期", "开奖时间", "开奖日", "时间", "date")

BUD_ALIASES = {
    "month": ("月份", "月", "月度", "期间", "月份期间"),
    "budget": ("购彩预算", "预算", "预算金额", "月度预算", "计划支出"),
    "actual": ("实际支出", "实际", "实际花费", "支出", "实际购彩", "花费"),
    "note": ("备注", "说明"),
}
BUD_ORDER = ["month", "budget", "actual", "note"]


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_draw_columns(headers):
    """返回 (game, cols, hrow 用的列映射)：认红球1–6/蓝球，或前区1–5/后区1–2"""
    hs = [norm(h) for h in headers]
    cols = {"issue": None, "date": None, "red": {}, "blue": {}}
    game = None
    for i, h in enumerate(hs):
        if not h:
            continue
        m = FRONT_RE.match(h)
        if m and m.group(1) in ("前区", "前"):
            game = "dlt"
            n = int(m.group(2))
            if 1 <= n <= 5:
                cols["red"][n] = i
            continue
        m = RED_RE.match(h)
        if m:
            if game is None:
                game = "ssl"
            n = int(m.group(2))
            if game == "ssl" and 1 <= n <= 6:
                cols["red"][n] = i
            continue
        m = BLUE_RE.match(h)
        if m:
            if game is None:
                game = "ssl"
            cols["blue"][1] = i
            continue
        m = BACK_RE.match(h)
        if m:
            game = "dlt"
            n = int(m.group(2))
            if 1 <= n <= 2:
                cols["blue"][n] = i
            continue
        if cols["issue"] is None and h in ISSUE_WORDS:
            cols["issue"] = i
        elif cols["date"] is None and h in DATE_WORDS:
            cols["date"] = i
    if game == "ssl" and len(cols["red"]) > 6:
        cols["red"] = {k: v for k, v in list(cols["red"].items())[:6]}
    return game, cols


def score_draws(res):
    game, cols = res
    if game == "ssl" and len(cols["red"]) >= 4:
        return len(cols["red"]) + (2 if cols["blue"] else 0) + (2 if cols["issue"] is not None else 0)
    if game == "dlt" and len(cols["red"]) >= 3:
        return len(cols["red"]) + (2 if cols["blue"] else 0) + (2 if cols["issue"] is not None else 0)
    return -1


def find_draw_header(rows):
    best = (-1, None, None, None)
    for i, r in enumerate(rows[:20]):
        res = detect_draw_columns(r)
        sc = score_draws(res)
        if sc > best[0]:
            best = (sc, i, res[0], res[1])
    return best[1], best[2], best[3], best[0]


def score_bud(cols):
    if "month" not in cols:
        return -1
    if "budget" not in cols and "actual" not in cols:
        return -1
    return len(cols) + 2


def find_bud_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        hs = [norm(h) for h in r]
        cols, used = {}, set()
        for role in BUD_ORDER:
            for j, h in enumerate(hs):
                if j in used or not h:
                    continue
                if h in BUD_ALIASES[role]:
                    cols[role] = j
                    used.add(j)
                    break
        sc = score_bud(cols)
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


# ---------- 数字、日期 ----------

def to_int(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, int):
        return v
    if isinstance(v, float):
        return int(round(v)) if abs(v - round(v)) < 1e-9 else None
    s = str(v).strip().replace("　", "")
    if not s:
        return None
    s = re.sub(r"[^\d.\-]", "", s)
    if not s or s in ("-", "."):
        return None
    try:
        x = float(s)
    except ValueError:
        return None
    return int(round(x)) if abs(x - round(x)) < 1e-9 else None


def to_dec(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, Decimal):
        return v
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip()
    for ch in ("￥", "¥", "元", "RMB", "rmb", ",", "，", " ", " ", "　"):
        s = s.replace(ch, "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--"):
        return None
    try:
        return Decimal(s)
    except InvalidOperation:
        return None


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(CENT, rounding=ROUND_HALF_UP)


def money(x):
    return "—" if x is None else f"{x:,.2f}"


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


def parse_month(v):
    """月份：2026-01、2026年1月、202601、日期、Excel 日期 → "2026-01" """
    if isinstance(v, (datetime, date)):
        return f"{v.year:04d}-{v.month:02d}"
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        x = int(v)
        if 190001 <= x <= 210012:
            return f"{x // 100:04d}-{x % 100:02d}"
    s = str(v or "").strip()
    m = re.search(r"(\d{4})\s*[-/.年]\s*(\d{1,2})", s)
    if m:
        mo = int(m.group(2))
        if 1 <= mo <= 12:
            return f"{int(m.group(1)):04d}-{mo:02d}"
    m = re.fullmatch(r"(\d{4})(\d{2})", s)
    if m and 1 <= int(m.group(2)) <= 12:
        return f"{m.group(1)}-{m.group(2)}"
    d = parse_date(s)
    if d:
        return f"{d.year:04d}-{d.month:02d}"
    return s


def cell(row, cols, role, default=None):
    i = cols.get(role) if cols else None
    if i is None or i >= len(row):
        return default
    v = row[i]
    return default if v is None else v


# ---------- 解析 ----------

def parse_draws(rows, hrow, cols, game):
    g = GAMES[game]
    out = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(str(x).strip() for x in r if x is not None):
            continue
        issue = str(cell(r, cols, "issue", "") or "").strip()
        d = parse_date(cell(r, cols, "date"))
        reds = []
        red_bad = []
        for k in range(1, g["red_n"] + 1):
            if k in cols["red"]:
                j = cols["red"][k]
                v = r[j] if j < len(r) else None
                n = to_int(v)
                if n is None:
                    red_bad.append(k)
                else:
                    reds.append(n)
            else:
                red_bad.append(k)
        blues = []
        blue_bad = []
        for k in range(1, g["blue_n"] + 1):
            if k in cols["blue"]:
                j = cols["blue"][k]
                v = r[j] if j < len(r) else None
                n = to_int(v)
                if n is None:
                    blue_bad.append(k)
                else:
                    blues.append(n)
            else:
                blue_bad.append(k)
        if not issue and not reds and not blues:
            continue
        out.append({"row": i + 1, "issue": issue, "date": d, "reds": reds, "blues": blues,
                    "red_bad": red_bad, "blue_bad": blue_bad})
    return out


def parse_budget(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        mon = str(cell(r, cols, "month", "") or "").strip()
        if not mon or not any(str(x).strip() for x in r if x is not None):
            continue
        out.append({"row": i + 1, "month": parse_month(mon),
                    "budget": to_dec(cell(r, cols, "budget")),
                    "actual": to_dec(cell(r, cols, "actual")),
                    "note": str(cell(r, cols, "note", "") or "").strip()})
    return out


# ---------- 计算 ----------

def zone_of(n, zones):
    for k, (a, b) in enumerate(zones):
        if a <= n <= b:
            return k
    return len(zones) - 1


def bin_label(s, bins):
    for a, b in bins:
        if a <= s <= b:
            return f"{a}–{b}"
    return f"{s}"


def count_links(nums):
    """连号：相邻差 1 的对数，以及明细（01-02、05-06-07 这样按连续段写）"""
    ns = sorted(nums)
    pairs, segs, cur = 0, [], [ns[0]] if ns else []
    for a, b in zip(ns, ns[1:]):
        if b - a == 1:
            pairs += 1
            cur.append(b)
        else:
            if len(cur) > 1:
                segs.append(cur)
            cur = [b]
    if len(cur) > 1:
        segs.append(cur)
    detail = "、".join("-".join(f"{x:02d}" for x in seg) for seg in segs)
    return pairs, detail


def compute(draws, game, problems):
    g = GAMES[game]
    n = len(draws)

    def stat(nums_list, maxn):
        cnt = {k: 0 for k in range(1, maxn + 1)}
        pos = {k: [] for k in range(1, maxn + 1)}
        for i, nums in enumerate(nums_list):
            for x in nums:
                if x in cnt:
                    cnt[x] += 1
                    pos[x].append(i)
        rows = []
        for k in range(1, maxn + 1):
            idx = pos[k]
            if idx:
                mx, prev = 0, -1
                for i in idx:
                    gap = i - prev - 1
                    mx = max(mx, gap)
                    prev = i
                cur = n - 1 - prev
            else:
                mx, cur = n, n
            rows.append({"num": k, "count": cnt[k], "freq": (cnt[k] / n * 100) if n else 0.0,
                         "cur": cur, "max": mx, "last": (draws[idx[-1]]["issue"] if idx else "")})
        # 冷热：按出现次数排名，前 20% 热、后 20% 冷，其余温
        order = sorted(rows, key=lambda r: (-r["count"], r["num"]))
        hot_n = max(1, round(len(order) * 0.2))
        for r in rows:
            r["heat"] = "温"
        for r in order[:hot_n]:
            r["heat"] = "热"
        for r in order[-hot_n:]:
            if r["heat"] != "热":
                r["heat"] = "冷"
        return rows

    reds_list = [d["reds"] for d in draws]
    blues_list = [d["blues"] for d in draws]
    red_stats = stat(reds_list, g["red_max"])
    blue_stats = stat(blues_list, g["blue_max"])

    per = []
    sums, odd_ev, big_sm, zon, links = [], {}, {}, {}, []
    for d in draws:
        nums = d["reds"]
        s = sum(nums)
        odd = sum(1 for x in nums if x % 2)
        small = sum(1 for x in nums if x <= g["small_max"])
        zc = [0] * len(g["zones"])
        for x in nums:
            zc[zone_of(x, g["zones"])] += 1
        pairs, detail = count_links(nums)
        zl = ":".join(str(x) for x in zc)
        oe = f"{odd}:{len(nums) - odd}"
        bs = f"{small}:{len(nums) - small}"
        sums.append(s)
        odd_ev[oe] = odd_ev.get(oe, 0) + 1
        big_sm[bs] = big_sm.get(bs, 0) + 1
        zon[zl] = zon.get(zl, 0) + 1
        if pairs:
            links.append(pairs)
        per.append({"issue": d["issue"], "date": d["date"], "reds": nums, "blues": d["blues"],
                    "sum": s, "span": (max(nums) - min(nums)) if nums else 0, "oe": oe, "bs": bs,
                    "zone": zl, "pairs": pairs, "detail": detail,
                    "blue": " ".join(f"{x:02d}" for x in d["blues"])})
    bin_cnt = {}
    for s in sums:
        b = bin_label(s, g["bins"])
        bin_cnt[b] = bin_cnt.get(b, 0) + 1

    def dist(d, keys):
        return [(k, d.get(k, 0)) for k in keys]

    oe_keys = sorted(odd_ev, key=lambda k: (-odd_ev[k], k))
    bs_keys = sorted(big_sm, key=lambda k: (-big_sm[k], k))
    zone_keys = sorted(zon, key=lambda k: (-zon[k], k))
    return {"n": n, "red_stats": red_stats, "blue_stats": blue_stats, "per": per,
            "sums": sums, "sum_avg": (sum(sums) / len(sums)) if sums else 0,
            "sum_min": min(sums) if sums else 0, "sum_max": max(sums) if sums else 0,
            "bins": [(f"{a}–{b}", bin_cnt.get(f"{a}–{b}", 0)) for a, b in g["bins"]],
            "oe": dist(odd_ev, oe_keys), "bs": dist(big_sm, bs_keys), "zone": dist(zon, zone_keys),
            "link_draws": len(links), "link_pairs": sum(links) if links else 0,
            "max_link": max(links) if links else 0}


def validate(draws, game, problems):
    """逐期校验，返回有效期（其余进问题清单）"""
    g = GAMES[game]
    seen = {}
    valid = []
    prev_date = None
    for d in draws:
        bad = False
        where = f"第 {d['row']} 行" + (f"（第 {d['issue']} 期）" if d["issue"] else "")
        if not d["issue"]:
            problems.append({"lv": "⚠", "where": where, "what": "没写期号", "fix": "补上期号，方便对照"})
        if d["issue"] and d["issue"] in seen:
            problems.append({"lv": "✘", "where": where, "what": f"期号 {d['issue']} 重复（第 {seen[d['issue']]} 行写过）",
                             "fix": "删掉重复的一行；同一期开两个号是不可能的"})
            bad = True
        elif d["issue"]:
            seen[d["issue"]] = d["row"]
        if d["red_bad"] or d["blue_bad"]:
            what = []
            if d["red_bad"]:
                what.append(f"{g['red']} {len(d['reds'])} 个（应有 {g['red_n']} 个，第 "
                            + "、".join(str(x) for x in d["red_bad"]) + " 个是空的或不是数字）")
            if d["blue_bad"]:
                what.append(f"{g['blue']} {len(d['blues'])} 个（应有 {g['blue_n']} 个）")
            problems.append({"lv": "✘", "where": where, "what": "球数不对：" + "；".join(what),
                             "fix": f"补齐 {g['red']} {g['red_n']} 个、{g['blue']} {g['blue_n']} 个"})
            bad = True
        over = [x for x in d["reds"] if not (1 <= x <= g["red_max"])]
        if over:
            problems.append({"lv": "✘", "where": where,
                             "what": f"{g['red']}号码越界：" + "、".join(str(x) for x in over)
                                     + f"（应在 1–{g['red_max']}）",
                             "fix": "核对是不是抄错了，改了再统计"})
            bad = True
        over = [x for x in d["blues"] if not (1 <= x <= g["blue_max"])]
        if over:
            problems.append({"lv": "✘", "where": where,
                             "what": f"{g['blue']}号码越界：" + "、".join(str(x) for x in over)
                                     + f"（应在 1–{g['blue_max']}）",
                             "fix": "核对是不是抄错了，改了再统计"})
            bad = True
        dup = sorted({x for x in d["reds"] if d["reds"].count(x) > 1})
        if dup:
            problems.append({"lv": "✘", "where": where,
                             "what": "同一期号码重复：" + "、".join(f"{x:02d}" for x in dup),
                             "fix": "一期里号码不会重复，核对后改掉"})
            bad = True
        dupb = sorted({x for x in d["blues"] if d["blues"].count(x) > 1})
        if dupb:
            problems.append({"lv": "✘", "where": where,
                             "what": g["blue"] + "重复：" + "、".join(f"{x:02d}" for x in dupb),
                             "fix": "后区两个号码不能相同"})
            bad = True
        if d["date"] and prev_date and d["date"] < prev_date:
            problems.append({"lv": "⚠", "where": where,
                             "what": f"日期倒挂：{d['date']} 比上一期 {prev_date} 还早",
                             "fix": "按行序统计，日期对不上就核对期号和日期"})
        if d["date"]:
            prev_date = d["date"]
        if not bad:
            valid.append(d)
        else:
            d["bad"] = True
    return valid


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+", str(v)))))
                       for i, v in enumerate(r)))


def build_summary(res, game, n_all, budget_rows, problems, game_name):
    g = GAMES[game]
    print(f"{game_name}：{g['red']} {g['red_n']} 个（1–{g['red_max']}）、{g['blue']} {g['blue_n']} 个"
          f"（1–{g['blue_max']}）；共 {n_all} 期，有效 {res['n']} 期用来统计")
    print("\n一、号码")
    red = res["red_stats"]
    top = sorted(red, key=lambda r: (-r["count"], r["num"]))[:5]
    low = sorted(red, key=lambda r: (r["count"], r["num"]))[:5]
    print(f"  {g['red']}出现最多：" + "、".join(f"{r['num']:02d}（{r['count']} 次）" for r in top))
    print(f"  {g['red']}出现最少：" + "、".join(f"{r['num']:02d}（{r['count']} 次）" for r in low))
    cur = sorted(red, key=lambda r: (-r["cur"], r["num"]))[:3]
    print(f"  {g['red']}当前遗漏最长：" + "、".join(f"{r['num']:02d}（{r['cur']} 期）" for r in cur))
    mxs = sorted(red, key=lambda r: (-r["max"], r["num"]))[:3]
    print(f"  {g['red']}历史最大遗漏：" + "、".join(f"{r['num']:02d}（{r['max']} 期）" for r in mxs))
    blue = res["blue_stats"]
    btop = sorted(blue, key=lambda r: (-r["count"], r["num"]))[:3]
    print(f"  {g['blue']}出现最多：" + "、".join(f"{r['num']:02d}（{r['count']} 次）" for r in btop))

    print("\n二、走势")
    print(f"  和值：平均 {res['sum_avg']:.1f}，最低 {res['sum_min']}，最高 {res['sum_max']}")
    bs = [[b, c, f"{c / res['n'] * 100:.1f}%" if res["n"] else "0.0%"] for b, c in res["bins"] if c]
    if bs:
        print_table(["和值区间", "期数", "占比"], bs)
    print("  奇偶比：" + "、".join(f"{k} {v} 期" for k, v in res["oe"][:4]))
    print("  大小比：" + "、".join(f"{k} {v} 期" for k, v in res["bs"][:4]))
    print("  三区比：" + "、".join(f"{k} {v} 期" for k, v in res["zone"][:4]))
    print(f"  连号：{res['link_draws']} 期有连号，共 {res['link_pairs']} 对，单期最多 {res['max_link']} 对")

    if budget_rows:
        print("\n三、购彩预算")
        rows = [[b["month"], money(b["budget"]), money(b["actual"]),
                 money(b["diff"]) if b["diff"] is not None else "—",
                 (f"{b['pct']:.1f}%" if b["pct"] is not None else "—"), b["state"]] for b in budget_rows]
        print_table(["月份", "预算", "实际", "差额", "使用率", "状态"], rows)
        over = [b for b in budget_rows if b["state"] == "超预算"]
        print(f"  合计：预算 {money(sum((b['budget'] or Decimal('0')) for b in budget_rows))}　"
              f"实际 {money(sum((b['actual'] or Decimal('0')) for b in budget_rows))}　"
              + (f"有 {len(over)} 个月超预算：" + "、".join(b["month"] for b in over) if over else "没有超预算"))
    else:
        print("\n三、购彩预算：没给预算表，跳过")

    bad = [p for p in problems if p["lv"] == "✘"]
    warn = [p for p in problems if p["lv"] == "⚠"]
    print(f"\n四、数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条")
    for p in problems[:8]:
        print(f"  {p['lv']} {p['where']}：{p['what']}")
    if len(problems) > 8:
        print(f"  （还有 {len(problems) - 8} 条，见「问题清单」）")
    if not problems:
        print("  没发现问题。")
    print(f"\n{WARN_LINE}")


# ---------- Excel ----------

def _head(ws, head, row=1, fill=None, center=None, box=None):
    from openpyxl.styles import Font
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        if fill:
            c.fill = fill
        if center:
            c.alignment = center
        if box:
            c.border = box


def build_numbers_xlsx(out, res, meta, game_name, problems):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    g = GAMES[meta["game"]]
    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    orange = PatternFill("solid", fgColor="FCE4D6")
    blue_fill = PatternFill("solid", fgColor="DDEBF7")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()

    def num_sheet(title, stats, label, maxn, fill_hot):
        ws = wb.create_sheet(title) if wb.sheetnames != ["Sheet"] else wb.active
        ws.title = title
        ws["A1"] = f"{label}统计（{game_name}，{res['n']} 期）"
        ws["A1"].font = Font(bold=True, size=12)
        ws["A2"] = ("频率 = 出现次数 ÷ 有效期数；当前遗漏 = 从最后一期往前数多少期没出；"
                    "历史最大遗漏 = 统计区间内相邻两次出现之间的最大间隔（含第一次出现之前）")
        ws["A2"].font = Font(size=9, color="555555")
        head = ["号码", "出现次数", "频率", "当前遗漏", "历史最大遗漏", "最后出现期号", "冷热"]
        _head(ws, head, 3, head_fill, center, box)
        r = 4
        for s in stats:
            ws.append([f"{s['num']:02d}", s["count"], s["freq"] / 100, s["cur"], s["max"],
                       s["last"], s["heat"]])
            for j in range(1, 8):
                ws.cell(r, j).border = box
            ws.cell(r, 3).number_format = "0.0%"
            if s["heat"] == "热":
                ws.cell(r, 7).fill = orange
            elif s["heat"] == "冷":
                ws.cell(r, 7).fill = blue_fill
            if s["cur"] >= max(8, res["n"] // 5):
                ws.cell(r, 4).fill = yellow
            r += 1
        for j, w in enumerate([8, 10, 9, 10, 14, 14, 7], 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = "A4"
        return ws

    num_sheet(f"{g['red']}统计", res["red_stats"], g["red"], g["red_max"], True)
    num_sheet(f"{g['blue']}统计", res["blue_stats"], g["blue"], g["blue_max"], False)

    ws = wb.create_sheet("分区统计")
    ws["A1"] = f"{g['red']}分区（{'、'.join(f'{a}–{b}' for a, b in g['zones'])}）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["区间", "号码个数", "出现次数合计", "占比", "号码"]
    _head(ws, head, 3, head_fill, center, box)
    total = sum(s["count"] for s in res["red_stats"])
    r = 4
    for k, (a, b) in enumerate(g["zones"]):
        nums = [s for s in res["red_stats"] if a <= s["num"] <= b]
        cnt = sum(s["count"] for s in nums)
        ws.append([f"{a}–{b}", len(nums), cnt, (cnt / total) if total else 0,
                   "、".join(f"{s['num']:02d}" for s in nums)])
        for j in range(1, 6):
            ws.cell(r, j).border = box
        ws.cell(r, 4).number_format = "0.0%"
        r += 1
    ws.append([])
    ws.append(["三区比分布（小:中:大）", "期数", "占比"])
    r2 = ws.max_row
    for j in range(1, 4):
        ws.cell(r2, j).font = Font(bold=True)
        ws.cell(r2, j).fill = head_fill
        ws.cell(r2, j).border = box
    for key, cnt in res["zone"]:
        r2 += 1
        ws.append([key, cnt, (cnt / res["n"]) if res["n"] else 0])
        ws.cell(r2, 3).number_format = "0.0%"
        for j in range(1, 4):
            ws.cell(r2, j).border = box
    for j, w in enumerate([22, 14, 16, 9, 44], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws = wb.create_sheet("问题清单")
    ws["A1"] = "问题清单：✘ 必须改（该期不计入统计）　⚠ 建议核对"
    ws["A1"].font = Font(bold=True, size=12)
    _head(ws, ["级别", "位置", "问题", "怎么改"], 3, head_fill, center, box)
    r = 4
    for p in problems:
        ws.append([p["lv"], p["where"], p["what"], p["fix"]])
        for j in range(1, 5):
            ws.cell(r, j).border = box
        if p["lv"] == "✘":
            for j in range(1, 5):
                ws.cell(r, j).fill = red
        else:
            for j in range(1, 5):
                ws.cell(r, j).fill = yellow
        r += 1
    if not problems:
        ws.append(["·", "全部", "没发现问题", ""])
    for j, w in enumerate([6, 26, 56, 34], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))


def build_trend_xlsx(out, res, game_name, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    g = GAMES[meta["game"]]
    head_fill = PatternFill("solid", fgColor="DCE6F1")
    green = PatternFill("solid", fgColor="E2EFDA")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "每期走势"
    ws["A1"] = f"每期走势（{game_name}，{res['n']} 期）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["期号", "日期", g["red"], g["blue"], "和值", "跨度", "奇偶比", "大小比",
            "三区比", "连号对数", "连号"]
    _head(ws, head, 3, head_fill, center, box)
    r = 4
    for p in res["per"]:
        ws.append([p["issue"], p["date"].isoformat() if p["date"] else "",
                   " ".join(f"{x:02d}" for x in p["reds"]), p["blue"], p["sum"], p["span"],
                   p["oe"], p["bs"], p["zone"], p["pairs"], p["detail"]])
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = box
        if p["pairs"]:
            ws.cell(r, 10).fill = yellow
        r += 1
    for j, w in enumerate([12, 11, 24, 9, 7, 7, 8, 8, 9, 9, 18], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    def dist_sheet(title, head1, rows, note):
        ws2 = wb.create_sheet(title)
        ws2["A1"] = note
        ws2["A1"].font = Font(bold=True, size=12)
        _head(ws2, head1, 3, head_fill, center, box)
        r2 = 4
        for row in rows:
            ws2.append(row)
            for j in range(1, len(head1) + 1):
                ws2.cell(r2, j).border = box
            ws2.cell(r2, len(head1)).number_format = "0.0%"
            r2 += 1
        ws2.column_dimensions["A"].width = 22
        for j in range(2, len(head1) + 1):
            ws2.column_dimensions[get_column_letter(j)].width = 12
        return ws2

    dist_sheet("和值分布", ["和值区间", "期数", "占比"],
               [[b, c, (c / res["n"]) if res["n"] else 0] for b, c in res["bins"]],
               f"{g['red']}和值分布（区间含两端）")
    dist_sheet("奇偶比", ["奇:偶", "期数", "占比"],
               [[k, v, (v / res["n"]) if res["n"] else 0] for k, v in res["oe"]], "奇偶比分布")
    dist_sheet("大小比", ["小:大", "期数", "占比"],
               [[k, v, (v / res["n"]) if res["n"] else 0] for k, v in res["bs"]],
               f"大小比分布（{g['red']} 1–{g['small_max']} 算小，{g['small_max'] + 1}–{g['red_max']} 算大）")
    dist_sheet("三区比", ["小:中:大", "期数", "占比"],
               [[k, v, (v / res["n"]) if res["n"] else 0] for k, v in res["zone"]],
               "三区比分布（" + "、".join(f"{a}–{b}" for a, b in g["zones"]) + "）")

    ws3 = wb.create_sheet("连号")
    ws3["A1"] = f"连号：{res['link_draws']} 期有连号，共 {res['link_pairs']} 对，单期最多 {res['max_link']} 对"
    ws3["A1"].font = Font(bold=True, size=12)
    _head(ws3, ["期号", "连号对数", "连号明细"], 3, head_fill, center, box)
    r = 4
    for p in res["per"]:
        if p["pairs"]:
            ws3.append([p["issue"], p["pairs"], p["detail"]])
            for j in range(1, 4):
                ws3.cell(r, j).border = box
            r += 1
    for j, w in enumerate([14, 10, 30], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))


def build_budget_xlsx(out, rows, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "预算对比"
    ws["A1"] = f"购彩预算对比（{meta['title']}）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = "差额 = 预算 − 实际；超预算的月份整行标红。" + WARN_LINE
    ws["A2"].font = Font(size=9, color="555555")
    head = ["月份", "购彩预算", "实际支出", "差额", "使用率", "状态", "备注"]
    _head(ws, head, 3, head_fill, center, box)
    r = 4
    for b in rows:
        ws.append([b["month"], float(b["budget"]) if b["budget"] is not None else None,
                   float(b["actual"]) if b["actual"] is not None else None,
                   float(b["diff"]) if b["diff"] is not None else None,
                   float(b["pct"]) / 100 if b["pct"] is not None else None, b["state"], b["note"]])
        for j in range(1, 8):
            ws.cell(r, j).border = box
        for j in (2, 3, 4):
            ws.cell(r, j).number_format = "#,##0.00"
        ws.cell(r, 5).number_format = "0.0%"
        if b["state"] == "超预算":
            for j in range(1, 8):
                ws.cell(r, j).fill = red
                ws.cell(r, j).font = Font(color="9C0006", bold=True)
        elif b["state"] == "剩余":
            for j in range(1, 8):
                ws.cell(r, j).fill = green
        r += 1
    tb = sum((b["budget"] or Decimal("0")) for b in rows)
    ta = sum((b["actual"] or Decimal("0")) for b in rows)
    ws.append(["合计", float(tb), float(ta), float(tb - ta),
               float(ta / tb) if tb > 0 else None, "超预算" if ta > tb else "剩余",
               "超预算就停一停，历史上没有哪种玩法能靠加倍投注赢回来"])
    for j in range(1, 8):
        ws.cell(r, j).font = Font(bold=True)
        ws.cell(r, j).fill = PatternFill("solid", fgColor="F2F2F2")
        ws.cell(r, j).border = box
    for j in (2, 3, 4):
        ws.cell(r, j).number_format = "#,##0.00"
    ws.cell(r, 5).number_format = "0.0%"
    for j, w in enumerate([10, 12, 12, 12, 9, 10, 40], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "说明"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "1. 这份表只比预算表和实际支出，和上面的号码统计没有关系。",
        "2. 实际支出以你自己的支付记录为准，表里填多少算多少。",
        "3. 超预算的月份整行标红：下个月把预算降回去，别用「翻倍追号」这类办法。",
        "4. 彩票每期开奖是独立随机事件，历史数据不能预测下一期，也没有稳赚的方法。",
        "5. 仅供统计和娱乐，理性购彩；觉得控制不住，就别再记这本账了。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 88
    wb.save(str(out))


def budget_compare(rows):
    for b in rows:
        if b["budget"] is None:
            b.update(diff=None, pct=None, state="未设预算")
            continue
        act = b["actual"] or Decimal("0")
        b["diff"] = q(b["budget"] - act)
        b["pct"] = q(act / b["budget"] * 100) if b["budget"] > 0 else None
        b["state"] = "超预算" if act > b["budget"] else "剩余"
    return rows


# ---------- 命令 ----------

def load_main(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, None)
    pick = None
    if a.sheet:
        for name, rows in sheets:
            if name == a.sheet:
                pick = (name, rows)
                break
        if pick is None:
            raise hk.UserError(f"没有叫「{a.sheet}」的表；这个文件里有：{'、'.join(n for n, _ in sheets)}")
        hrow, game, cols, _ = find_draw_header(pick[1])
    else:
        best = (-1, None, None, None, None)
        for name, rows in sheets:
            hrow, game, cols, sc = find_draw_header(rows)
            if sc > best[0]:
                best = (sc, (name, rows), hrow, game, cols)
        if best[0] < 0:
            raise hk.UserError("没找到开奖表：表头里要有「红球1–红球6」+「蓝球」，"
                               "或者「前区1–前区5」+「后区1、后区2」")
        pick, hrow, game, cols = best[1], best[2], best[3], best[4]
    if hrow is None or game is None:
        raise hk.UserError("开奖表里没找到球号和蓝球/后区列：表头放在前几行，别合并单元格")
    return f, pick[0], pick[1], hrow, game, cols, sheets


def cmd_analyze(a):
    f, sheet, rows, hrow, game, cols, sheets = load_main(a)
    g = GAMES[game]
    missing = [k for k in range(1, g["red_n"] + 1) if k not in cols["red"]]
    if missing:
        raise hk.UserError(f"只认出 {g['red']} {len(cols['red'])} 个（第 "
                           + "、".join(str(x) for x in missing) + " 个找不到）；"
                           f"{g['name']}要有 {g['red']}{g['red_n']} 个、{g['blue']}{g['blue_n']} 个")
    draws = parse_draws(rows, hrow, cols, game)
    if not draws:
        raise hk.UserError(f"「{sheet}」里只有表头没有开奖记录；先跑 sample 看看表该怎么填")
    problems = []
    valid = validate(draws, game, problems)
    if not valid:
        raise hk.UserError("没有一期是有效数据：先按「问题清单」把表改对再统计")
    res = compute(valid, game, problems)

    brow = []
    got = None
    if a.budget:
        f2 = hk.need_file(a.budget, ".xlsx", ".xlsm", ".csv")
        for name, rows2 in open_book(f2, None):
            hrow2, cols2, sc = find_bud_header(rows2)
            if sc > 0:
                got = (name, rows2, hrow2, cols2)
                break
        if not got:
            raise hk.UserError("预算表里没找到表头：要有「月份」和「购彩预算」或「实际支出」")
        brow = budget_compare(parse_budget(got[1], got[2], got[3]))
        for b in brow:
            if b["state"] == "超预算":
                problems.append({"lv": "⚠", "where": f"{b['month']}",
                                 "what": f"购彩实际支出 {money(b['actual'])} 超出预算 {money(b['budget'])} "
                                         f"{money(-b['diff'])}",
                                 "fix": "下个月把预算降回去；别用翻倍追号，理性购彩"})
    else:
        for name, rows2 in sheets:
            hrow2, cols2, sc = find_bud_header(rows2)
            if sc > 0:
                brow = budget_compare(parse_budget(rows2, hrow2, cols2))
                break

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    p1 = hk.new_path(out_dir / "号码统计.xlsx")
    p2 = hk.new_path(out_dir / "走势统计.xlsx")
    title = a.title or f.name
    meta = {"title": title, "game": game, "note": f"数据来源：{f.name}（工作表「{sheet}」）"}
    build_numbers_xlsx(p1, res, meta, g["name"], problems)
    build_trend_xlsx(p2, res, g["name"], meta)
    p3 = None
    if brow:
        p3 = hk.new_path(out_dir / "预算对比.xlsx")
        build_budget_xlsx(p3, brow, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）→ {g['name']}（{g['red']} {g['red_n']} 个 + "
          f"{g['blue']} {g['blue_n']} 个）")
    build_summary(res, game, len(draws), brow, problems, g["name"])
    print("\n已生成：")
    print(f"  {p1}　（{g['red']}统计、{g['blue']}统计、分区统计、问题清单）")
    print(f"  {p2}　（每期走势、和值分布、奇偶比、大小比、三区比、连号）")
    if p3:
        print(f"  {p3}　（预算对比、说明）")
    print(f"\n{WARN_LINE}")
    return 0


def cmd_check(a):
    """内置小例子自检：号码统计、遗漏、和值、奇偶、大小、三区、连号、校验"""
    print("内置例子自检（彩票历史数据统计）")

    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def D(issue, d, reds, blues, row=0):
        return {"row": row or 1, "issue": issue, "date": date.fromisoformat(d),
                "reds": list(reds), "blues": list(blues), "red_bad": [], "blue_bad": []}

    draws = [D("2026001", "2026-01-01", [1, 2, 3, 4, 5, 6], [7]),
             D("2026002", "2026-01-04", [1, 2, 3, 4, 5, 8], [9]),
             D("2026003", "2026-01-07", [11, 12, 13, 14, 15, 16], [7])]
    problems = []
    valid = validate(draws, "ssl", problems)
    res = compute(valid, "ssl", problems)
    print("\n例子 1：3 期；红球 01 02 03 04 05 06 / 01 02 03 04 05 08 / 11 12 13 14 15 16；蓝球 07 09 07")
    r = {x["num"]: x for x in res["red_stats"]}
    ok(r[1]["count"] == 2 and r[1]["cur"] == 1 and r[1]["max"] == 0,
       f"红球 01 出现 {r[1]['count']} 次、当前遗漏 {r[1]['cur']} 期、历史最大遗漏 {r[1]['max']} 期（应 2/1/0）")
    ok(r[11]["count"] == 1 and r[11]["cur"] == 0,
       f"红球 11 出现 {r[11]['count']} 次、当前遗漏 {r[11]['cur']} 期（最后一期出过）")
    ok(r[17]["count"] == 0 and r[17]["cur"] == 3 and r[17]["max"] == 3,
       f"红球 17 没出过：当前遗漏 {r[17]['cur']} 期、历史最大遗漏 {r[17]['max']} 期")
    b = {x["num"]: x for x in res["blue_stats"]}
    ok(b[7]["count"] == 2 and b[7]["cur"] == 0, f"蓝球 07 出现 {b[7]['count']} 次、当前遗漏 {b[7]['cur']} 期")

    print("\n例子 2：和值 21 / 23 / 81，落在 21–40 两期、81–100 一期")
    ok(res["sums"] == [21, 23, 81], f"和值 {res['sums']}（应 [21, 23, 81]）")
    bins = dict(res["bins"])
    ok(bins.get("21–40") == 2 and bins.get("81–100") == 1,
       f"和值分档 21–40 两期、81–100 一期（实际 {bins.get('21–40')}/{bins.get('81–100')}）")

    print("\n例子 3：奇偶 3:3、大小 6:0、三区 6:0:0、连号 5 对")
    p0 = res["per"][0]
    ok(p0["oe"] == "3:3", f"01–06 奇偶比 {p0['oe']}（应 3:3）")
    ok(p0["bs"] == "6:0", f"01–06 大小比 {p0['bs']}（1–16 算小，应 6:0）")
    ok(p0["zone"] == "6:0:0", f"01–06 三区比 {p0['zone']}（1–11 算一区，应 6:0:0）")
    ok(p0["pairs"] == 5 and p0["detail"] == "01-02-03-04-05-06",
       f"01–06 连号 {p0['pairs']} 对，明细 {p0['detail']}（应 5 对）")
    ok(res["link_draws"] == 3 and res["link_pairs"] == 14 and res["max_link"] == 5,
       f"3 期都有连号：5 + 4 + 5 = {res['link_pairs']} 对，单期最多 {res['max_link']} 对（应 14 / 5）")

    print("\n例子 4：校验重复号码、越界、球数不对、期号重复、日期倒挂")
    bad = [D("2026004", "2026-01-10", [1, 1, 2, 3, 4, 5], [7], 4),
           D("2026005", "2026-01-13", [1, 2, 3, 4, 5, 34], [7], 5),
           D("2026006", "2026-01-16", [1, 2, 3, 4, 5], [7], 6),
           D("2026004", "2026-01-20", [7, 8, 9, 10, 11, 12], [3], 7)]
    bad[2]["red_bad"] = [6]
    bad[3]["date"] = date(2026, 1, 2)
    problems = []
    valid = validate(bad, "ssl", problems)
    txt = " ".join(p["what"] for p in problems)
    ok(any("号码重复" in p["what"] for p in problems), "同一期重复号码 01 → 报 ✘")
    ok(any("越界" in p["what"] for p in problems), "红球 34 越界（1–33）→ 报 ✘")
    ok(any("球数不对" in p["what"] for p in problems), "只填 5 个红球 → 报 ✘")
    ok(any("重复" in p["what"] and "期号" in p["what"] for p in problems), "期号重复 → 报 ✘")
    ok(any("日期倒挂" in p["what"] for p in problems), "日期比上一期早 → 报 ⚠")
    ok(len(valid) == 0, f"这 4 行都不计入统计（有效 {len(valid)} 期，应 0）")

    print("\n例子 5：大乐透口径（前区 1–35、后区 1–12、大小分界 17、三区 1–12/13–24/25–35）")
    dl = [D("2026001", "2026-01-01", [1, 2, 3, 4, 5], [1, 2]),
          D("2026002", "2026-01-04", [13, 20, 28, 30, 35], [11, 12])]
    problems = []
    valid = validate(dl, "dlt", problems)
    res = compute(valid, "dlt", problems)
    p0 = res["per"][0]
    ok(GAMES["dlt"]["red_n"] == 5 and GAMES["dlt"]["blue_n"] == 2, "大乐透是 5 + 2")
    ok(p0["sum"] == 15 and p0["zone"] == "5:0:0", f"前区 1–5 和值 {p0['sum']}、三区比 {p0['zone']}（应 15 / 5:0:0）")
    ok(res["per"][1]["bs"] == "1:4", f"13 20 28 30 35 大小比 {res['per'][1]['bs']}（17 以下算小，应 1:4）")
    ok(not problems, "两期大乐透数据都合法")

    print("\n例子 6：表头识别")
    h = ["期号", "日期", "红球1", "红球2", "红球3", "红球4", "红球5", "红球6", "蓝球"]
    game, cols = detect_draw_columns(h)
    ok(game == "ssl" and len(cols["red"]) == 6 and cols["blue"].get(1) == 8,
       "红球1–6 + 蓝球 → 双色球")
    h = ["期号", "开奖日期", "前区1", "前区2", "前区3", "前区4", "前区5", "后区1", "后区2"]
    game, cols = detect_draw_columns(h)
    ok(game == "dlt" and len(cols["red"]) == 5 and len(cols["blue"]) == 2,
       "前区1–5 + 后区1、2 → 大乐透")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：出现次数、遗漏、和值分档、奇偶、大小、三区、连号、五种校验口径都对。")
    return 0


def cmd_sample(a):
    import random
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out).expanduser() if a.out else Path.cwd()
    if out_dir.suffix.lower() in (".xlsx", ".xlsm"):
        out_dir = out_dir.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    head_fill = PatternFill("solid", fgColor="DCE6F1")
    center = Alignment(horizontal="center")

    rnd = random.Random(20261207)
    start = date(2026, 1, 1)
    rows = []
    for i in range(50):
        reds = sorted(rnd.sample(range(1, 34), 6))
        blue = rnd.randint(1, 16)
        rows.append([f"2026{i + 1:03d}", start + timedelta(days=3 * i), reds, blue])
    # 故意留 5 处问题
    rows[11][2] = [1, 1] + rows[11][2][2:]                            # 第 12 期：号码重复
    rows[22][2] = sorted(rows[22][2][:5] + [34])                       # 第 23 期：34 越界
    rows[30][2] = rows[30][2][:5]                                      # 第 31 期：少一个红球
    rows[39][0] = rows[38][0]                                          # 第 40 期：期号重复
    rows[44][1] = start + timedelta(days=3 * 40)                        # 第 45 期：日期倒挂

    p1 = hk.new_path(out_dir / "开奖记录.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "开奖记录"
    ws["A1"] = "双色球历史开奖（示例，50 期，号码是编的，只用来试表）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = ("故意留了 5 处问题：第 12 期红球重复、第 23 期出现 34（双色球最大 33）、"
                "第 31 期只填了 5 个红球、第 40 期期号和第 39 期一样、第 45 期日期比第 44 期早。")
    ws["A2"].font = Font(size=9, color="555555")
    head = ["期号", "日期", "红球1", "红球2", "红球3", "红球4", "红球5", "红球6", "蓝球"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
    for i, (issue, d, reds, blue) in enumerate(rows, 5):
        r = [issue, d] + list(reds) + [""] * (6 - len(reds)) + [blue]
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 2:
                c.number_format = "yyyy-mm-dd"
            elif j <= 8:
                c.number_format = "00"
    for j, w in enumerate([11, 12] + [8] * 6 + [8], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(p1))

    p2 = hk.new_path(out_dir / "购彩预算.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "购彩预算"
    ws["A1"] = "购彩预算（示例，每月 200，实际有高有低）"
    ws["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["月份", "购彩预算", "实际支出", "备注"], 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
    for i, (m, bud, act, note) in enumerate(
            [("2026-01", 200, 240, "过年买了一注大的"), ("2026-02", 200, 180, ""),
             ("2026-03", 200, 200, "正好用满"), ("2026-04", 200, 260, "连买三注"), ("2026-05", 200, 160, "")], 4):
        ws.cell(i, 1, m)
        for j, v in enumerate([bud, act], 2):
            ws.cell(i, j, v).number_format = "#,##0.00"
        ws.cell(i, 4, note)
    for j, w in enumerate([10, 12, 12, 24], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(p2))

    print(f"已存：{p1}（50 期双色球，故意留了 5 处问题）")
    print(f"      {p2}（5 个月预算，1 月和 4 月超预算）")
    print("跑完 analyze 应该看到：有效 46 期、4 条 ✘（重复号码、34 越界、红球少一个、期号重复）、"
          "1 条数据 ⚠（日期倒挂），加上 1 月和 4 月两条超预算 ⚠")
    print(f"\n接着跑：analyze {p1.name} --budget {p2.name}")
    print("　　　　check（内置例子自检）")
    print(f"\n{WARN_LINE}")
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
        import random
        a, b = random.Random(1).sample(range(1, 34), 6), random.Random(1).sample(range(1, 34), 6)
        print(f"随机数：种子固定时两次结果一致（{a == b}）")
    except Exception:  # noqa: BLE001
        print("随机数接口用不了（不影响 analyze，只影响 sample）")
    print("只用 openpyxl 和标准库，不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型；不做预测、不推荐号码。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="cp.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("analyze", help="统计号码频率和遗漏、和值奇偶大小三区连号、预算对比，出三份 Excel")
    c.add_argument("file", help="历史开奖文件（xlsx/csv）")
    c.add_argument("--budget", help="购彩预算表（月份、购彩预算、实际支出）")
    c.add_argument("--sheet", help="开奖记录在第几张表")
    c.add_argument("--title", help="报表抬头（默认用文件名）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    s.add_parser("check", help="内置小例子自检：次数、遗漏、和值分档、奇偶大小三区连号、校验口径")
    c = s.add_parser("sample", help="造示例：开奖记录.xlsx（50 期双色球，含 5 处异常）+ 购彩预算.xlsx")
    c.add_argument("--out", help="存到哪个目录（默认当前目录）")
    return hk.run(p, {"analyze": cmd_analyze, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
