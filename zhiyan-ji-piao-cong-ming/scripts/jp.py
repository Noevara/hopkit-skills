"""机票选购对比：读航班报价（航线、航班号、起飞时间、到达时间、中转次数、中转时长分钟、
票价、税费、行李额kg、退改规则、是否红眼），算总价、总耗时、每小时成本，按总价排名 40% +
总耗时排名 30% + 行李分 15% + 退改分 15% 打综合分，推荐前 3，按航线汇总；
查到达早于起飞、中转时长为负、票价为负或空白、行李额缺失、同一航班号重复、红眼未标、
中转超过 2 次。出对比表、推荐清单、汇总三份 Excel。全部在本机算，不联网、不调模型。"""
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

DISCLAIM = ("机票对比只按报价表里的数算：总耗时按起飞、到达时间相减，只有时刻的默认按当天算、"
            "到达早于起飞就按跨天加 24 小时；票价和退改政策会变，下单前以航司和购票平台的最新口径为准。")

W_PRICE = Decimal("0.40")      # 总价排名权重
W_TIME = Decimal("0.30")       # 总耗时排名权重
W_BAG = Decimal("0.15")        # 行李分权重
W_REFUND = Decimal("0.15")     # 退改分权重

RED_EYE_FROM = 21 * 60       # 21:00 以后起飞算红眼
RED_EYE_TO = 6 * 60          # 06:00 之前起飞算红眼
MAX_STOPS = 2                  # 中转超过几次要提醒


def is_red_eye(mm):
    return mm >= RED_EYE_FROM or mm < RED_EYE_TO

# ---------- 表头 ----------

ALIASES = {
    "route": ("航线", "航程", "线路", "航线名称", "行程", "航线区间"),
    "flight": ("航班号", "航班", "班次", "航班编号", "航班代码"),
    "dep": ("起飞时间", "起飞", "出发时间", "离港时间", "出发", "起降时间"),
    "arr": ("到达时间", "到达", "抵达时间", "到达时刻", "降落时间", "抵达"),
    "stops": ("中转次数", "中转", "经停次数", "经停", "转机次数", "中转段数"),
    "stop_min": ("中转时长分钟", "中转时长", "经停时长", "转机时长", "中转等待", "中转分钟"),
    "fare": ("票价", "机票价", "机票价格", "裸票价", "票价元", "票价人民币", "价格"),
    "tax": ("税费", "税", "机建燃油", "机建费", "燃油费", "税费元", "税金"),
    "bag": ("行李额kg", "行李额", "免费行李", "托运行李", "行李公斤", "行李额公斤", "行李"),
    "refund": ("退改规则", "退改", "退改签", "退改政策", "退票改签", "退改条件"),
    "red": ("是否红眼", "红眼", "红眼航班", "夜间航班", "夜航", "是否红眼航班"),
}
ORDER = ["route", "flight", "dep", "arr", "stops", "stop_min", "fare", "tax",
         "bag", "refund", "red"]
COL_NAME = {"route": "航线", "flight": "航班号", "dep": "起飞时间", "arr": "到达时间",
            "stops": "中转次数", "stop_min": "中转时长分钟", "fare": "票价", "tax": "税费",
            "bag": "行李额kg", "refund": "退改规则", "red": "是否红眼"}

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
TIME_RE = re.compile(r"(?<!\d)(?P<h>\d{1,2})\s*[:：]\s*(?P<mi>\d{2})(?:\s*[:：]\s*(?P<s>\d{2}))?(?!\d)")
EXCEL_EPOCH = date(1899, 12, 30)

YES = ("是", "红眼", "红眼航班", "y", "yes", "true", "1", "√", "对", "夜航")
NO = ("否", "不是", "非红眼", "白天", "n", "no", "false", "0", "×")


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


def score_cols(cols):
    if "dep" not in cols or "arr" not in cols or ("fare" not in cols and "flight" not in cols):
        return -1
    return (len(cols) + (2 if "fare" in cols else 0) + (2 if "flight" in cols else 0)
            + (2 if "bag" in cols else 0))


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, ALIASES, ORDER)
        sc = score_cols(cols)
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


def parse_dt2(v):
    """返回 (日期或 None, 当日分钟数)；认不出返回 None。"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return (v.date(), v.hour * 60 + v.minute)
    if isinstance(v, time):
        return (None, v.hour * 60 + v.minute)
    if isinstance(v, date):
        return None
    if isinstance(v, (int, float)):
        x = float(v)
        if 0 <= x < 1:
            return (None, int(round(x * 1440)) % 1440)
        if 20000 <= x <= 80000:
            dt = EXCEL_EPOCH + timedelta(days=x)
            return (dt.date(), dt.hour * 60 + dt.minute)
        return None
    s = str(v).strip()
    if not s:
        return None
    d = parse_date(s)
    m = TIME_RE.search(s)
    if not m:
        return None
    try:
        hh, mi = int(m.group("h")), int(m.group("mi"))
    except ValueError:
        return None
    if hh > 24 or mi > 59:
        return None
    mm = (hh * 60 + mi) % 1440
    return (d, mm)


def parse_money(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip().replace(",", "").replace("，", "").replace("元", "")
    s = re.sub(r"[^\d.\-]", "", s)
    if not s or s in ("-", ".", "-."):
        return None
    try:
        return Decimal(s)
    except InvalidOperation:
        return None


def parse_count(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, int):
        return v
    if isinstance(v, float):
        return int(v) if float(v).is_integer() else None
    s = str(v).strip()
    if not s:
        return None
    if s in ("直飞", "无", "不经停", "直达", "不中转", "无中转"):
        return 0
    m = re.search(r"-?\d+", s)
    return int(m.group()) if m else None


def parse_yes_no(v):
    if v is None:
        return None
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return bool(int(v)) if float(v).is_integer() else None
    t = norm(v)
    if not t:
        return None
    if t in NO:
        return False
    if t in YES:
        return True
    return None


def parse_refund(v):
    """退改规则：不退不改 0、可改 1、可退（可退可改）2。认不出返回 (None, 原文)。"""
    t = norm(v)
    raw = str(v or "").strip()
    if not t:
        return None, raw
    no_back = ("不退不改", "不可退不改", "不退不换", "不得退改", "不可退改", "不退", "不可退")
    if any(k in t for k in ("不退不改", "不退不换", "不得退改", "不可退改", "不可退不改")):
        return 0, raw
    can_back = ("可退", "能退", "退票")
    can_change = ("可改", "能改", "改签", "免费改")
    has_back = any(k in t for k in can_back)
    has_change = any(k in t for k in can_change)
    if has_back and has_change:
        return 2, raw
    if has_back:
        return 2, raw
    if has_change:
        return 1, raw
    if any(k in t for k in no_back):
        return 0, raw
    return None, raw


def bag_score(bag):
    """0/20/23/30kg 对应 0/1/2/3 档。"""
    if bag is None or bag < 0:
        return 0
    if bag >= 30:
        return 3
    if bag >= 23:
        return 2
    if bag >= 20:
        return 1
    return 0


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(Decimal("0.01"),
                                                                      rounding=ROUND_HALF_UP)


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def fmt_d(d):
    return "" if d is None else d.isoformat()


def fmt_min(m):
    if m is None:
        return "—"
    if m < 60:
        return f"{m} 分钟"
    return f"{m // 60} 小时 {m % 60} 分"


def fmt_clock(dep):
    if dep is None:
        return ""
    d, mm = dep
    s = f"{mm // 60:02d}:{mm % 60:02d}"
    return f"{d.isoformat()} {s}" if d else s


def duration(dep, arr):
    """返回 (总分钟, 是否跨天)。只有时刻的，到达早于起飞就按跨天加 24 小时。"""
    dd, dm = dep
    ad, am = arr
    if dd is not None and ad is not None:
        diff = (ad - dd).days * 1440 + (am - dm)
        return diff, (ad > dd or (ad == dd and am < dm))
    diff = am - dm
    cross = diff < 0
    if cross:
        diff += 1440
    return diff, cross


# ---------- 解析 ----------

def parse_rows(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        flight = str(g("flight") or "").strip()
        route = str(g("route") or "").strip()
        if (flight or route).startswith(("合计", "小计", "总计", "平均")):
            continue
        if not flight and not route and g("dep") is None:
            continue
        rec = {
            "row": i + 1,
            "route": route,
            "flight": flight,
            "dep": parse_dt2(g("dep")),
            "arr": parse_dt2(g("arr")),
            "stops": parse_count(g("stops")),
            "stop_min": parse_count(g("stop_min")),
            "fare": parse_money(g("fare")),
            "tax": parse_money(g("tax")),
            "bag": parse_money(g("bag")),
            "refund": parse_refund(g("refund")),
            "red": parse_yes_no(g("red")),
            "raw_dep": str(g("dep") or "").strip(),
            "raw_arr": str(g("arr") or "").strip(),
            "raw_fare": str(g("fare") or "").strip(),
            "raw_bag": str(g("bag") or "").strip(),
            "raw_refund": str(g("refund") or "").strip(),
            "raw_red": str(g("red") or "").strip(),
        }
        out.append(rec)
    return out


# ---------- 计算 ----------

def analyze(rows):
    recs = []
    problems = []

    def add(lv, who, row, what, fix):
        problems.append({"lv": lv, "who": who or "航班", "row": row, "what": what, "fix": fix})

    for r in rows:
        e = dict(r)
        e["status"] = set()
        e["dur"] = None
        e["cross"] = False
        e["total"] = None
        e["per_hour"] = None
        e["score"] = None
        e["price_rank"] = None
        e["time_rank"] = None
        e["score_rank"] = None
        e["notes"] = []

        refund_score, refund_raw = e["refund"]
        e["refund_score"] = refund_score
        e["bag_score"] = bag_score(e["bag"])
        stop_min_missing = e["stop_min"] is None

        if not e["route"]:
            e["notes"].append("缺航线")
        if not e["flight"]:
            e["notes"].append("缺航班号")

        # 起飞 / 到达
        if e["dep"] is None:
            add("✘", e["flight"], e["row"],
                f"起飞时间认不出或为空：{e['raw_dep'] or '（空）'}",
                "写 08:00 或 2026-12-20 08:00；只有时刻的按当天算")
        if e["arr"] is None:
            add("✘", e["flight"], e["row"],
                f"到达时间认不出或为空：{e['raw_arr'] or '（空）'}",
                "写 10:30 或 2026-12-20 10:30；跨天的只有时刻也行，会按跨天加 24 小时")
        if e["dep"] is not None and e["arr"] is not None:
            dur, cross = duration(e["dep"], e["arr"])
            e["cross"] = cross
            if dur < 0:
                add("✘", e["flight"], e["row"],
                    f"到达 {fmt_clock(e['arr'])} 早于起飞 {fmt_clock(e['dep'])}，两边都写了日期，"
                    "按跨天也说不通",
                    "核对到达日期是不是写错了；只有时刻、确实跨零点的，把日期去掉")
            elif dur == 0:
                add("✘", e["flight"], e["row"], "总耗时算出来是 0 分钟",
                    "核对起飞、到达是不是写成同一个时间")
            else:
                e["dur"] = dur

        # 中转
        if e["stops"] is not None and e["stops"] < 0:
            add("✘", e["flight"], e["row"], f"中转次数是 {e['stops']}，不能为负",
                "填 0 或正整数；直飞写 0 或「直飞」")
            e["stops"] = 0
        if e["stop_min"] is not None and e["stop_min"] < 0:
            add("✘", e["flight"], e["row"], f"中转时长是 {e['stop_min']} 分钟，不能为负",
                "填 0 或正整数；直飞写 0")
            e["stop_min"] = None
        if e["stops"] is not None and e["stops"] > MAX_STOPS:
            add("⚠", e["flight"], e["row"], f"中转 {e['stops']} 次，超过 {MAX_STOPS} 次",
                "中转越多越容易误机、丢行李，时间也长；尽量换直飞或只转一次")
        if e["stops"] is not None and e["stops"] > 0 and stop_min_missing:
            add("·", e["flight"], e["row"], f"中转 {e['stops']} 次，但没写中转时长",
                "补上中转等待分钟数，总耗时和转机是否够时间才看得出来")
        if (e["stops"] == 0) and e["stop_min"] and e["stop_min"] > 0:
            add("·", e["flight"], e["row"], f"中转次数写 0，却又写了 {e['stop_min']} 分钟中转时长",
                "直飞就把中转时长写 0；经停的中转次数至少写 1")

        # 票价、税费
        if e["fare"] is None:
            add("✘", e["flight"], e["row"],
                f"票价为空或认不出：{e['raw_fare'] or '（空）'}",
                "填机票本身的票价（不含税费），只能写数字")
        elif e["fare"] < 0:
            add("✘", e["flight"], e["row"], f"票价是 {e['fare']}，不能为负",
                "填正数；退改手续费别混进票价")
        if e["tax"] is None:
            if e["fare"] is not None:
                add("·", e["flight"], e["row"], "税费没填，按 0 算",
                    "补上机建 + 燃油，总价才准")
        elif e["tax"] < 0:
            add("⚠", e["flight"], e["row"], f"税费是 {e['tax']}，按 0 算",
                "税费不会是负数，核对一下")
            e["tax"] = Decimal("0")

        if e["fare"] is not None and e["fare"] >= 0:
            e["total"] = q(e["fare"] + (e["tax"] or Decimal("0")))
            if e["dur"]:
                e["per_hour"] = q(e["total"] * Decimal(60) / Decimal(e["dur"]))

        # 行李
        if e["bag"] is None:
            add("⚠", e["flight"], e["row"],
                f"行李额为空或认不出：{e['raw_bag'] or '（空）'}",
                "填免费托运行李公斤数，没有就填 0；行李分按 0/20/23/30kg 分档")
        elif e["bag"] < 0:
            add("⚠", e["flight"], e["row"], f"行李额是 {e['bag']}，按 0 算",
                "填 0 或正整数")
            e["bag"] = Decimal("0")
            e["bag_score"] = 0

        # 退改
        if refund_score is None:
            add("⚠", e["flight"], e["row"],
                f"退改规则认不出：{refund_raw or '（空）'}",
                "写成 可退可改 / 可改 / 不退不改 三种之一，退改分才排得出来")

        # 红眼
        if e["dep"] is not None:
            mm = e["dep"][1]
            night = is_red_eye(mm)
            if night and e["red"] is False:
                add("⚠", e["flight"], e["row"],
                    f"起飞 {fmt_clock(e['dep'])} 属红眼时段（21:00 后或 06:00 前），"
                    "但「是否红眼」标了否",
                    "改成「是」；红眼航班落地后补觉，接驳和酒店要提前安排")
                e["red"] = True
            elif night and e["red"] is None:
                add("⚠", e["flight"], e["row"],
                    f"起飞 {fmt_clock(e['dep'])} 属红眼时段，但「是否红眼」没标",
                    "填「是」或「否」；21:00 后、06:00 前起飞按红眼算")
                e["red"] = True
            elif (not night) and e["red"] is True:
                add("·", e["flight"], e["row"],
                    f"标了红眼，但起飞 {fmt_clock(e['dep'])} 不在 21:00 后、06:00 前",
                    "核对一下标注；红眼按起飞时间判，不看落地时间")

        recs.append(e)

    # 同一航班号重复
    seen = {}
    for e in recs:
        key = norm(e["flight"])
        if not key:
            continue
        if key in seen:
            first = seen[key]
            e["status"].add("重复航班")
            add("⚠", e["flight"], e["row"],
                f"航班号与第 {first['row']} 行重复（{e['flight']}）",
                "同一航班号可能就是同一趟航班；不同日期/不同舱位的在备注写清楚，别让推荐算两遍")
        else:
            seen[key] = e

    # 排名与综合分（有 ✘ 硬伤的不进排名）
    bad_rows = {p["row"] for p in problems if p["lv"] == "✘"}
    valid = [e for e in recs if e["total"] is not None and e["dur"] and e["dur"] > 0
             and e["row"] not in bad_rows]
    n = len(valid)
    for e in valid:
        e["price_rank"] = 1 + sum(1 for x in valid if x["total"] < e["total"])
        e["time_rank"] = 1 + sum(1 for x in valid if x["dur"] < e["dur"])
    if n:
        for e in valid:
            sp = Decimal(n - e["price_rank"] + 1) / Decimal(n)
            st = Decimal(n - e["time_rank"] + 1) / Decimal(n)
            sb = Decimal(e["bag_score"]) / Decimal(3)
            sr = Decimal(e["refund_score"] or 0) / Decimal(2)
            e["score"] = q(Decimal(100) * (W_PRICE * sp + W_TIME * st + W_BAG * sb + W_REFUND * sr))
        scored = [e for e in valid if e["score"] is not None]
        for e in scored:
            e["score_rank"] = 1 + sum(1 for x in scored if x["score"] > e["score"])
        recs_sorted = sorted(scored, key=lambda x: x["score_rank"])
        for i, e in enumerate(recs_sorted, 1):
            if e["score_rank"] <= 3:
                e["status"].add("推荐")

    # 没进排名的，写清原因
    for e in recs:
        if e["total"] is None:
            e["status"].add("缺票价")
        elif not e["dur"]:
            e["status"].add("缺耗时")
        elif e["row"] in bad_rows:
            e["status"].add("有硬伤")
        if not e["status"]:
            e["status"].add("正常")

    # 按航线汇总
    by_route = {}
    for e in recs:
        k = e["route"] or "未填航线"
        s = by_route.setdefault(k, {"n": 0, "direct": 0, "transfer": 0, "red": 0,
                                    "prices": [], "durs": [], "best": None})
        s["n"] += 1
        if e["stops"]:
            s["transfer"] += 1
        else:
            s["direct"] += 1
        if e["red"]:
            s["red"] += 1
        if e["total"] is not None:
            s["prices"].append((e["total"], e))
        if e["dur"]:
            s["durs"].append((e["dur"], e))
        if e["score"] is not None and (s["best"] is None or e["score"] > s["best"]["score"]):
            s["best"] = e

    order = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: (order[p["lv"]], p["row"] or 0))

    recs.sort(key=lambda e: (e["score_rank"] is None, e["score_rank"] or 999, e["row"]))

    totals = {
        "n": len(recs),
        "ok": len(valid),
        "no_price": sum(1 for e in recs if e["total"] is None),
        "transfer": sum(1 for e in recs if e["stops"]),
        "direct": sum(1 for e in recs if not e["stops"]),
        "red": sum(1 for e in recs if e["red"]),
        "dup": sum(1 for e in recs if "重复航班" in e["status"]),
        "min_price": min((e["total"] for e in valid), default=None),
        "min_dur": min((e["dur"] for e in valid), default=None),
        "avg_price": (sum((e["total"] for e in valid), Decimal("0")) / Decimal(len(valid)))
        if valid else None,
        "lvs": {lv: sum(1 for p in problems if p["lv"] == lv) for lv in ("✘", "⚠", "·")},
    }
    return {"rows": recs, "problems": problems, "by_route": by_route, "totals": totals}


def reason_of(e, n):
    parts = []
    if e["price_rank"] == 1:
        parts.append(f"总价最低（{money(e['total'])} 元）")
    else:
        parts.append(f"总价 {money(e['total'])} 元，第 {e['price_rank']} 低")
    if e["time_rank"] == 1:
        parts.append(f"总耗时最短（{fmt_min(e['dur'])}）")
    else:
        parts.append(f"总耗时 {fmt_min(e['dur'])}，第 {e['time_rank']} 短")
    parts.append(f"行李 {e['bag'] if e['bag'] is not None else '未填'}kg（{e['bag_score']}/3 档）")
    parts.append(f"退改「{e['refund'][1] or '未填'}」（{e['refund_score'] or 0}/2 分）")
    if e["stops"]:
        parts.append(f"中转 {e['stops']} 次")
    else:
        parts.append("直飞")
    if e["red"]:
        parts.append("红眼航班")
    return "；".join(parts) + "。"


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


# ---------- Excel ----------

def _head(ws, row, head, fill, border, center, bold=True):
    from openpyxl.styles import Font
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=bold)
        c.fill = fill
        c.alignment = center
        c.border = border


def _styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    return {
        "head_fill": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "blue": PatternFill("solid", fgColor="DDEBF7"),
        "box": Border(left=Side(style="thin", color="B0B0B0"), right=Side(style="thin", color="B0B0B0"),
                      top=Side(style="thin", color="B0B0B0"), bottom=Side(style="thin", color="B0B0B0")),
        "center": Alignment(horizontal="center", vertical="center"),
        "wrap": Alignment(vertical="top", wrap_text=True),
        "Font": Font,
    }


def build_compare(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    S = _styles()
    Font = S["Font"]

    head = ["序号", "航线", "航班号", "起飞", "到达", "跨天", "中转次数", "中转时长（分钟）",
            "票价", "税费", "总价", "总耗时（分钟）", "总耗时", "每小时成本", "行李额kg",
            "行李分", "退改规则", "退改分", "综合分", "总价排名", "耗时排名", "综合排名",
            "状态", "备注"]
    wb = Workbook()
    ws = wb.active
    ws.title = "对比表"
    ws.append([f"航班对比（{res['totals']['n']} 条报点，{res['totals']['ok']} 条能排名；"
               "综合分 = 总价排名 40% + 总耗时排名 30% + 行李分 15% + 退改分 15%）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _head(ws, 3, head, S["head_fill"], S["box"], S["center"])
    r0 = 4
    for i, e in enumerate(res["rows"], 1):
        ws.append([
            i, e["route"], e["flight"], fmt_clock(e["dep"]), fmt_clock(e["arr"]),
            "跨天" if e["cross"] else "",
            "" if e["stops"] is None else e["stops"],
            "" if e["stop_min"] is None else e["stop_min"],
            float(e["fare"]) if e["fare"] is not None else None,
            float(e["tax"]) if e["tax"] is not None else None,
            float(e["total"]) if e["total"] is not None else None,
            e["dur"], fmt_min(e["dur"]),
            float(e["per_hour"]) if e["per_hour"] is not None else None,
            float(e["bag"]) if e["bag"] is not None else None,
            e["bag_score"], e["refund"][1], e["refund_score"],
            float(e["score"]) if e["score"] is not None else None,
            e["price_rank"], e["time_rank"], e["score_rank"],
            "、".join(sorted(e["status"])), "；".join(e["notes"]),
        ])
        r = r0 + i - 1
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = S["box"]
        for j in (9, 10, 11, 14):
            ws.cell(r, j).number_format = "#,##0.00"
        ws.cell(r, 20).number_format = "0"
        ws.cell(r, 21).number_format = "0"
        ws.cell(r, 22).number_format = "0"
        ws.cell(r, 19).number_format = "0.00"
        if "✘" in _lv_of(e, res) or e["total"] is None or not e["dur"]:
            fill = S["red"]
        elif "推荐" in e["status"]:
            fill = S["green"]
        elif "重复航班" in e["status"]:
            fill = S["yellow"]
        else:
            fill = None
        if fill:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = fill
    tot = r0 + len(res["rows"])
    ws.cell(tot, 1, "合计").font = Font(bold=True)
    ws.cell(tot, 2, f"{res['totals']['n']} 条").font = Font(bold=True)
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).font = Font(bold=True)
        ws.cell(tot, j).fill = S["green"]
        ws.cell(tot, j).border = S["box"]
    for j, w in enumerate([6, 14, 10, 16, 16, 6, 9, 13, 10, 9, 11, 13, 13, 12, 10,
                           8, 12, 8, 9, 9, 9, 9, 14, 26], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "D4"

    ws2 = wb.create_sheet("口径说明")
    ws2["A1"] = "这份对比怎么算的"
    ws2["A1"].font = Font(bold=True, size=12)
    notes = [
        ("总价", "票价 + 税费；票价不含税费，只能写数字"),
        ("总耗时", "到达 − 起飞，按分钟算；两边都只有时刻、到达早于起飞时按跨天加 24 小时"),
        ("每小时成本", "总价 × 60 ÷ 总耗时（分钟）= 总价 ÷ 总耗时（小时）；没有距离数据，不算每公里成本"),
        ("行李分", "0kg=0、20kg=1、23kg=2、30kg=3 档，按免费托运行李公斤数就近向下取档"),
        ("退改分", "不退不改=0、可改=1、可退（可退可改）=2"),
        ("总价排名", "按总价从低到高排，1 = 最便宜；并列同名次"),
        ("耗时排名", "按总耗时从短到长排，1 = 最短；并列同名次"),
        ("综合分", "100 ×（总价排名得分 40% + 总耗时排名得分 30% + 行李分 15% + 退改分 15%）；"
                   "排名得分 =（总条数 − 名次 + 1）÷ 总条数，越高越好"),
        ("推荐", "综合分前 3，分数相同看总价低的；只有总价和总耗时都算得出来、"
                 "且没有 ✘ 硬伤的航班才进排名"),
        ("红眼", "21:00 以后、06:00 以前起飞按红眼算，和「是否红眼」列对不上会标出来"),
        ("口径", "序号按综合分从高到低排；异常清单里的行号是原表里的行号，不是这个序号"),
        ("提醒", "价格和退改政策会变，下单前以航司和购票平台的最新口径为准；行李额以票面规则为准"),
    ]
    for i, (k, v) in enumerate(notes, 3):
        ws2.cell(i, 1, k).font = Font(bold=True)
        ws2.cell(i, 2, v)
        ws2.cell(i, 1).border = S["box"]
        ws2.cell(i, 2).border = S["box"]
        ws2.cell(i, 2).alignment = S["wrap"]
    ws2.column_dimensions["A"].width = 14
    ws2.column_dimensions["B"].width = 82
    wb.save(str(out))
    return len(res["rows"])


def _lv_of(e, res):
    rows = [p for p in res["problems"] if p["row"] == e["row"]]
    return {p["lv"] for p in rows}


def build_recommend(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    S = _styles()
    Font = S["Font"]

    wb = Workbook()
    ws = wb.active
    ws.title = "推荐前 3"
    head = ["名次", "航班号", "航线", "起飞", "到达", "总价", "总耗时", "行李额kg",
            "退改规则", "综合分", "推荐理由"]
    ws.append([f"推荐前 3（共 {res['totals']['ok']} 条可比航班）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _head(ws, 3, head, S["head_fill"], S["box"], S["center"])

    top = [e for e in res["rows"] if e["score_rank"] and e["score_rank"] <= 3]
    for i, e in enumerate(top, 4):
        ws.append([e["score_rank"], e["flight"], e["route"], fmt_clock(e["dep"]),
                   fmt_clock(e["arr"]), float(e["total"]), fmt_min(e["dur"]),
                   float(e["bag"]) if e["bag"] is not None else None,
                   e["refund"][1], float(e["score"]), reason_of(e, res["totals"]["ok"])])
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = S["box"]
            ws.cell(i, j).alignment = S["wrap"]
        ws.cell(i, 6).number_format = "#,##0.00"
        ws.cell(i, 10).number_format = "0.00"
        ws.cell(i, 1).fill = S["green"]
        ws.cell(i, 1).font = Font(bold=True)
    if not top:
        ws.cell(4, 1, "没有能排名的航班：先看「异常清单」里 ✘ 的几条。")
        ws.cell(4, 1).font = Font(bold=True)
    for j, w in enumerate([6, 10, 14, 16, 16, 11, 13, 10, 12, 9, 70], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("下一名")
    head2 = ["名次", "航班号", "航线", "总价", "总耗时", "综合分"]
    ws2.append(head2)
    _head(ws2, 1, head2, S["head_fill"], S["box"], S["center"])
    rest = [e for e in res["rows"] if e["score_rank"] and e["score_rank"] > 3][:5]
    for i, e in enumerate(rest, 2):
        ws2.append([e["score_rank"], e["flight"], e["route"], float(e["total"]),
                    fmt_min(e["dur"]), float(e["score"])])
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = S["box"]
        ws2.cell(i, 4).number_format = "#,##0.00"
        ws2.cell(i, 6).number_format = "0.00"
    for j, w in enumerate([6, 10, 14, 12, 14, 9], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))
    return len(top)


def build_summary(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    S = _styles()
    Font = S["Font"]
    t = res["totals"]

    wb = Workbook()
    ws = wb.active
    ws.title = "总览"
    ws.append(["项目", "数值", "说明"])
    _head(ws, 1, ["项目", "数值", "说明"], S["head_fill"], S["box"], S["center"])
    overview = [
        ("报价条数", t["n"], "表里的航班报价行数"),
        ("能排名", t["ok"], "总价、总耗时都算得出来的条数"),
        ("缺票价", t["no_price"], "票价为负或空，没进排名"),
        ("直飞", t["direct"], "中转次数 = 0"),
        ("需中转", t["transfer"], "中转次数 ≥ 1"),
        ("红眼", t["red"], "凌晨 06:00 前起飞（含标注为是）"),
        ("重复航班号", t["dup"], "同一航班号出现多次"),
        ("最低总价", float(t["min_price"]) if t["min_price"] is not None else None,
         "可比航班里的最低总价（元）"),
        ("平均总价", float(q(t["avg_price"])) if t["avg_price"] is not None else None,
         "可比航班的平均总价（元）"),
        ("最短总耗时（分钟）", t["min_dur"], "可比航班里的最短总耗时"),
        ("问题 ✘", t["lvs"]["✘"], "必须改：算不出总价或耗时"),
        ("问题 ⚠", t["lvs"]["⚠"], "留意：行李、退改、重复、红眼标注"),
        ("问题 ·", t["lvs"]["·"], "看一眼：不影响合计"),
    ]
    for i, (k, v, note) in enumerate(overview, 2):
        ws.cell(i, 1, k).border = S["box"]
        c = ws.cell(i, 2, v)
        c.border = S["box"]
        if isinstance(v, float):
            c.number_format = "#,##0.00"
        ws.cell(i, 3, note).border = S["box"]
        ws.cell(i, 1).font = Font(bold=(k == "报价条数"))
    for j, w in enumerate([20, 14, 44], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("按航线")
    head = ["航线", "航班数", "直飞", "需中转", "红眼", "最低总价", "最低总价航班",
            "最短耗时", "最短耗时航班", "推荐航班", "最高综合分"]
    ws2.append(head)
    _head(ws2, 1, head, S["head_fill"], S["box"], S["center"])
    items = sorted(res["by_route"].items(), key=lambda kv: (-kv[1]["n"], kv[0]))
    for i, (k, v) in enumerate(items, 2):
        lo = min(v["prices"], key=lambda x: x[0]) if v["prices"] else None
        sh = min(v["durs"], key=lambda x: x[0]) if v["durs"] else None
        row = [k, v["n"], v["direct"], v["transfer"], v["red"],
               float(lo[0]) if lo else None, lo[1]["flight"] if lo else "—",
               fmt_min(sh[0]) if sh else "—", sh[1]["flight"] if sh else "—",
               v["best"]["flight"] if v["best"] else "—",
               float(v["best"]["score"]) if v["best"] else None]
        for j, val in enumerate(row, 1):
            c = ws2.cell(i, j, val)
            c.border = S["box"]
            if j == 6:
                c.number_format = "#,##0.00"
            if j == 11:
                c.number_format = "0.00"
    tr = len(items) + 2
    ws2.cell(tr, 1, "合计").font = Font(bold=True)
    ws2.cell(tr, 2, t["n"]).font = Font(bold=True)
    ws2.cell(tr, 3, t["direct"]).font = Font(bold=True)
    ws2.cell(tr, 4, t["transfer"]).font = Font(bold=True)
    ws2.cell(tr, 5, t["red"]).font = Font(bold=True)
    for j in range(1, len(head) + 1):
        ws2.cell(tr, j).fill = S["green"]
        ws2.cell(tr, j).border = S["box"]
    for j, w in enumerate([18, 9, 8, 9, 8, 12, 14, 14, 14, 12, 11], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))
    return len(items)


def build_issues(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    S = _styles()
    Font = S["Font"]

    wb = Workbook()
    ws = wb.active
    ws.title = "异常清单"
    head = ["级别", "行号", "对象", "问题", "怎么改"]
    ws.append(head)
    _head(ws, 1, head, S["head_fill"], S["box"], S["center"])
    for i, p in enumerate(res["problems"], 2):
        ws.append([p["lv"], p["row"] or "", p["who"], p["what"], p["fix"]])
        fill = S["red"] if p["lv"] == "✘" else (S["yellow"] if p["lv"] == "⚠" else None)
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = S["box"]
            ws.cell(i, j).alignment = S["wrap"]
            if fill:
                ws.cell(i, j).fill = fill
    if not res["problems"]:
        ws.cell(2, 1, "没查出问题。")
    for j, w in enumerate([6, 7, 14, 46, 56], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("统计")
    ws2.append(["级别", "条数", "说明"])
    _head(ws2, 1, ["级别", "条数", "说明"], S["head_fill"], S["box"], S["center"])
    lv_desc = {"✘": "必须改：总价或总耗时算不出来", "⚠": "留意：要补数或核实",
               "·": "看一眼：不影响合计"}
    for i, lv in enumerate(("✘", "⚠", "·"), 2):
        ws2.cell(i, 1, lv).border = S["box"]
        ws2.cell(i, 2, res["totals"]["lvs"][lv]).border = S["box"]
        ws2.cell(i, 3, lv_desc[lv]).border = S["box"]
    ws2.cell(5, 1, "合计").font = Font(bold=True)
    ws2.cell(5, 2, len(res["problems"])).font = Font(bold=True)
    ws2.column_dimensions["A"].width = 8
    ws2.column_dimensions["B"].width = 8
    ws2.column_dimensions["C"].width = 44
    wb.save(str(out))
    return len(res["problems"])


def build_console(res):
    t = res["totals"]
    print(f"报价 {t['n']} 条，能排名 {t['ok']} 条；直飞 {t['direct']}、需中转 {t['transfer']}、"
          f"红眼 {t['red']}、重复航班号 {t['dup']}")
    if t["min_price"] is not None:
        print(f"最低总价 {money(t['min_price'])} 元；平均总价 {money(q(t['avg_price']))} 元；"
              f"最短总耗时 {fmt_min(t['min_dur'])}")

    top = [e for e in res["rows"] if e["score_rank"] and e["score_rank"] <= 3]
    print("\n一、推荐前 3")
    rows = []
    for e in top:
        rows.append([e["score_rank"], e["flight"], e["route"], money(e["total"]),
                     fmt_min(e["dur"]), f"{e['score']:.2f}"])
    if rows:
        print_table(["名次", "航班号", "航线", "总价", "总耗时", "综合分"], rows)
    else:
        print("  没有能排名的航班，先看下面的问题。")

    print("\n二、按航线")
    rows = []
    for k, v in sorted(res["by_route"].items(), key=lambda kv: (-kv[1]["n"], kv[0]))[:8]:
        lo = min(v["prices"], key=lambda x: x[0]) if v["prices"] else None
        rows.append([k, v["n"], money(lo[0]) if lo else "—",
                     lo[1]["flight"] if lo else "—",
                     v["best"]["flight"] if v["best"] else "—"])
    if rows:
        print_table(["航线", "航班数", "最低总价", "最低总价航班", "推荐航班"], rows)

    print(f"\n三、数据检查：✘ {t['lvs']['✘']} 条，⚠ {t['lvs']['⚠']} 条，· {t['lvs']['·']} 条")
    for p in res["problems"][:8]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where}　{p['what']}")
    if len(res["problems"]) > 8:
        print(f"  （还有 {len(res['problems']) - 8} 条，见「异常清单」）")
    if not res["problems"]:
        print("  没发现问题。")


# ---------- 命令 ----------

def load_book(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, a.sheet)
    if a.sheet:
        name, rows = sheets[0]
    else:
        best = (-1, None)
        for nm, rows in sheets:
            _, _, sc = find_header(rows)
            if sc > best[0]:
                best = (sc, (nm, rows))
        if best[0] < 0:
            raise hk.UserError("没找到航班报价表：表头里要有「起飞时间」「到达时间」，"
                               "再加「票价」或「航班号」")
        name, rows = best[1]
    hrow, cols, sc = find_header(rows)
    if hrow is None or sc < 0:
        raise hk.UserError(f"「{name}」里没找到航班表头：需要「起飞时间」「到达时间」和"
                           "「票价」或「航班号」；表头放在前几行，别合并单元格")
    return f, name, rows, hrow, cols


def cmd_compare(a):
    f, sheet, rows, hrow, cols = load_book(a)
    recs = parse_rows(rows, hrow, cols)
    if not recs:
        raise hk.UserError(f"「{sheet}」里只有表头，没有航班报价；先跑 sample 看看表该怎么填")
    res = analyze(recs)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "对比表.xlsx")
    x2 = hk.new_path(out_dir / "推荐清单.xlsx")
    x3 = hk.new_path(out_dir / "汇总.xlsx")
    meta = {"note": (f"数据来源：{f.name}（工作表「{sheet}」）；"
                     "价格和退改政策会变，下单前以航司和购票平台的最新口径为准。")}
    build_compare(x1, res, meta)
    build_recommend(x2, res, meta)
    build_summary(x3, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(COL_NAME[r] for r in ORDER if r in cols))
    build_console(res)
    print("\n已生成：")
    print(f"  {x1}")
    print("    对比表（逐航班指标、综合分、排名）+ 口径说明")
    print(f"  {x2}")
    print("    推荐前 3 + 下一名备选")
    print(f"  {x3}")
    print("    总览 + 按航线")
    print("\n改过报价表之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    """不带文件：内置小例子自检；带文件：给这张报价表做体检，并出异常清单"""
    if not a.file:
        return self_check()
    f, sheet, rows, hrow, cols = load_book(a)
    recs = parse_rows(rows, hrow, cols)
    if not recs:
        raise hk.UserError(f"「{sheet}」里只有表头，没有航班报价；先跑 sample 看看表该怎么填")
    res = analyze(recs)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x = hk.new_path(out_dir / "异常清单.xlsx")
    meta = {"note": f"数据来源：{f.name}（工作表「{sheet}」）。"}
    build_issues(x, res, meta)

    t = res["totals"]
    print(f"体检：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(COL_NAME[r] for r in ORDER if r in cols))
    print(f"报价 {t['n']} 条，能排名 {t['ok']} 条；问题 ✘ {t['lvs']['✘']}、"
          f"⚠ {t['lvs']['⚠']}、· {t['lvs']['·']}")
    if not res["problems"]:
        print("\n没查出问题。")
    else:
        print()
        for p in res["problems"]:
            where = f"第 {p['row']} 行" if p["row"] else "汇总"
            print(f"{p['lv']} {where}　{p['what']}")
            print(f"    怎么改：{p['fix']}")
        need = [p for p in res["problems"] if p["lv"] == "✘"]
        if need:
            print(f"\n先改 {len(need)} 条 ✘ 的，改完重跑 compare 出表。")
        else:
            print("\n没有 ✘ 的硬伤；⚠ 的按原始报价再核一遍。")
    print(f"\n已生成：{x}（异常清单 + 统计）")
    return 0


def self_check():
    """内置小例子自检：总价、总耗时、每小时成本、分档、排名、综合分、跨天、重复算得对不对"""
    print("内置例子自检（机票选购对比）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def R(row, flight, dep, arr, fare, tax=50, bag=23, refund="可退可改", stops=0,
          stop_min=0, route="北京→上海", red=False):
        return {"row": row, "route": route, "flight": flight,
                "dep": dep, "arr": arr, "stops": stops, "stop_min": stop_min,
                "fare": None if fare is None else Decimal(str(fare)),
                "tax": Decimal(str(tax)),
                "bag": None if bag is None else Decimal(str(bag)),
                "refund": parse_refund(refund), "red": red,
                "raw_dep": "", "raw_arr": "", "raw_fare": "", "raw_bag": "",
                "raw_refund": refund, "raw_red": ""}

    def T(hh, mm, d=None):
        return (d, hh * 60 + mm)

    print("\n例子 1：三个航班，总价、排名、综合分")
    rows = [
        R(4, "F1", T(8, 0), T(10, 0), 500, tax=50, bag=23, refund="可退可改"),
        R(5, "F2", T(8, 30), T(10, 20), 600, tax=50, bag=30, refund="可改"),
        R(6, "F3", T(9, 0), T(11, 30), 450, tax=50, bag=20, refund="不退不改"),
    ]
    res = analyze(rows)
    by = {e["flight"]: e for e in res["rows"]}
    ok(by["F1"]["total"] == Decimal("550.00"),
       f"F1 总价 = 500 + 50 = {by['F1']['total']}（应 550.00）")
    ok(by["F1"]["dur"] == 120, f"F1 总耗时 = 10:00 − 08:00 = {by['F1']['dur']} 分钟（应 120）")
    ok(by["F1"]["per_hour"] == Decimal("275.00"),
       f"F1 每小时成本 = 550 ÷ 2 小时 = {by['F1']['per_hour']}（应 275.00）")
    ok(by["F2"]["price_rank"] == 3, f"F2 总价最高、排名 {by['F2']['price_rank']}（应 3）")
    ok(by["F3"]["price_rank"] == 1 and by["F3"]["time_rank"] == 3,
       f"F3 最便宜（第 {by['F3']['price_rank']}）但最慢（第 {by['F3']['time_rank']}）")
    ok(by["F1"]["bag_score"] == 2 and by["F2"]["bag_score"] == 3
       and by["F3"]["bag_score"] == 1, "行李分 23kg→2、30kg→3、20kg→1")
    ok(by["F1"]["refund_score"] == 2 and by["F2"]["refund_score"] == 1
       and by["F3"]["refund_score"] == 0, "退改分 可退可改→2、可改→1、不退不改→0")
    ok(by["F1"]["score"] == Decimal("71.67"),
       f"F1 综合分 = 40%×2/3 + 30%×2/3 + 15%×2/3 + 15%×1 = {by['F1']['score']}（应 71.67）")
    ok(by["F2"]["score"] == Decimal("65.83"),
       f"F2 综合分 = {by['F2']['score']}（应 65.83）")
    ok(by["F3"]["score"] == Decimal("55.00"),
       f"F3 综合分 = {by['F3']['score']}（应 55.00）")
    ok([e["flight"] for e in res["rows"]][:3] == ["F1", "F2", "F3"],
       "综合分排序 F1 > F2 > F3，推荐前 3 就是这三条")
    ok(by["F1"]["score_rank"] == 1, f"F1 综合排名 {by['F1']['score_rank']}（应 1）")

    print("\n例子 2：跨天自动加 24 小时")
    r2 = analyze([R(4, "N1", T(22, 0), T(1, 30), 400, tax=50)])
    e = r2["rows"][0]
    ok(e["dur"] == 210, f"22:00 → 01:30 = {e['dur']} 分钟（应 210）")
    ok(e["cross"] is True, "跨天标记为真")

    print("\n例子 3：到达早于起飞、两边都写了日期")
    d1, d2 = date(2026, 12, 20), date(2026, 12, 19)
    r3 = analyze([R(4, "X1", (d1, 8 * 60), (d2, 6 * 60 + 30), 600)])
    ok(any(p["lv"] == "✘" and "早于起飞" in p["what"] for p in r3["problems"]),
       "到达 12-19 06:30 早于起飞 12-20 08:00 → 报 ✘")
    ok(r3["rows"][0]["dur"] is None and r3["rows"][0]["score"] is None,
       "这条不算耗时、不进排名")

    print("\n例子 4：票价为负、票价空白、中转时长为负")
    r4 = analyze([
        R(4, "E1", T(8, 0), T(10, 0), -100),
        R(5, "E2", T(8, 0), T(10, 0), None),
        R(6, "E3", T(8, 0), T(10, 0), 500, stops=1, stop_min=-20),
    ])
    ok(any(p["lv"] == "✘" and "不能为负" in p["what"] and p["row"] == 4 for p in r4["problems"]),
       "票价 −100 → ✘（第 4 行）")
    ok(any(p["lv"] == "✘" and "票价为空" in p["what"] and p["row"] == 5 for p in r4["problems"]),
       "票价空 → ✘（第 5 行）")
    ok(any(p["lv"] == "✘" and "中转时长是 -20" in p["what"] and p["row"] == 6 for p in r4["problems"]),
       "中转时长 −20 → ✘（第 6 行）")

    print("\n例子 5：行李额缺失、同一航班号重复、红眼未标、中转超过 2 次")
    r5 = analyze([
        R(4, "D1", T(8, 0), T(10, 0), 500, bag=None),
        R(5, "D1", T(9, 0), T(11, 0), 520),
        R(6, "D2", T(5, 20), T(7, 30), 500, red=False),
        R(7, "D3", T(8, 0), T(10, 0), 500, stops=3, stop_min=40),
    ])
    ok(any(p["lv"] == "⚠" and "行李额为空" in p["what"] for p in r5["problems"]),
       "行李额空 → ⚠")
    ok(any(p["lv"] == "⚠" and "重复" in p["what"] and p["row"] == 5 for p in r5["problems"]),
       "同一航班号第二条 → ⚠（第 5 行）")
    ok(any(p["lv"] == "⚠" and "红眼" in p["what"] and p["row"] == 6 for p in r5["problems"]),
       "05:20 起飞但标否 → ⚠ 红眼未标（第 6 行）")
    ok(any(p["lv"] == "⚠" and "中转 3 次" in p["what"] for p in r5["problems"]),
       "中转 3 次 → ⚠ 提示")

    print("\n例子 6：按航线汇总")
    r6 = analyze([
        R(4, "A1", T(8, 0), T(10, 0), 500, route="北京→上海"),
        R(5, "A2", T(9, 0), T(11, 0), 400, route="北京→上海", stops=1, stop_min=60),
        R(6, "B1", T(8, 0), T(10, 30), 900, route="北京→成都"),
    ])
    sh = r6["by_route"]["北京→上海"]
    ok(sh["n"] == 2 and sh["direct"] == 1 and sh["transfer"] == 1,
       f"北京→上海：2 条、直飞 {sh['direct']}、中转 {sh['transfer']}")
    ok(min(p[0] for p in sh["prices"]) == Decimal("450.00"),
       "北京→上海最低总价 450.00（A2 400+50，A1 500+50）")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：总价、总耗时、每小时成本、行李分、退改分、排名、综合分、跨天、"
          "到达早于起飞、票价异常、重复航班、红眼、中转次数都对。")
    return 0


SAMPLE_ROWS = [
    # (航线, 航班号, 起飞, 到达, 中转次数, 中转时长, 票价, 税费, 行李, 退改, 红眼)
    ("北京→上海", "CA1501", "08:00", "10:10", 0, 0, 620, 50, 23, "可退可改", "否"),
    ("北京→上海", "MU5101", "07:30", "09:55", 0, 0, 580, 50, 20, "可改", "否"),
    ("北京→上海", "HU7605", "21:30", "23:55", 0, 0, 460, 50, 20, "不退不改", "是"),
    ("北京→上海", "CZ3902", "06:20", "08:40", 1, 75, 520, 50, 23, "可改", "否"),
    ("上海→广州", "MU5301", "09:00", "11:35", 0, 0, 700, 60, 23, "可退可改", "否"),
    ("上海→广州", "CZ3584", "12:00", "14:40", 0, 0, 650, 60, 20, "可改", "否"),
    ("上海→广州", "HO1231", "07:10", "09:55", 1, 60, 560, 60, 20, "不退不改", "否"),
    ("上海→广州", "9C8815", "23:40", "02:15", 0, 0, 380, 60, 0, "不退不改", "是"),
    ("北京→成都", "CA4101", "08:00", "11:10", 0, 0, 900, 70, 30, "可退可改", "否"),
    ("北京→成都", "3U8882", "10:00", "13:20", 1, 55, 820, 70, 23, "可改", "否"),
    ("北京→成都", "MU5431", "06:30", "09:45", 0, 0, 950, 70, 30, "可退可改", "否"),
    ("北京→成都", "CA4101", "08:00", "11:10", 0, 0, 900, 70, 30, "可退可改", "否"),
    ("成都→广州", "CZ3401", "09:00", "11:20", 2, 45, 760, 60, 23, "可改", "否"),
    ("成都→广州", "3U8732", "14:00", "16:25", 3, 30, 700, 60, 20, "可改", "否"),
    ("成都→广州", "MU2451", "01:20", "03:50", 0, 0, 480, 60, 20, "不退不改", "否"),
    ("成都→广州", "ZH9001", "2026-12-20 08:00", "2026-12-19 06:30", 0, 0, 600, 60, 23, "可改", "否"),
    ("成都→广州", "ZH9002", "09:00", "11:00", 1, -20, 600, 60, 23, "可改", "否"),
    ("成都→广州", "ZH9003", "10:00", "12:00", 0, 0, -100, 0, 23, "可改", "否"),
    ("成都→广州", "ZH9004", "11:00", "13:00", 0, 0, None, 60, None, "可改", "否"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "航班报价.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "航班报价.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "航班报价"
    ws["A1"] = "航班报价（示例，票价、时刻都是编的，只用来试 compare / check）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["航线", "航班号", "起飞时间", "到达时间", "中转次数", "中转时长分钟",
            "票价", "税费", "行李额kg", "退改规则", "是否红眼"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE_ROWS, 4):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([14, 10, 18, 18, 9, 12, 10, 9, 10, 12, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "19 条报价，4 条航线（北京→上海、上海→广州、北京→成都、成都→广州）。",
        "到达早于起飞 1 条：ZH9001 起飞 12-20 08:00、到达 12-19 06:30（两边都写了日期）。",
        "中转时长为负 1 条：ZH9002 中转 −20 分钟。",
        "票价为负 1 条：ZH9003 −100 元。票价空白 1 条：ZH9004（行李额也空着）。",
        "同一航班号重复 1 条：CA4101 出现两次。",
        "红眼未标 1 条：MU2451 01:20 起飞却标「否」；9C8815 23:40 起飞标「是」，02:15 落地跨天。",
        "中转超过 2 次 1 条：3U8732 中转 3 次；9C8815 23:40 起飞、02:15 落地，跨天。",
        "跑 compare 航班报价.xlsx 看对比表和推荐；跑 check 航班报价.xlsx 只看问题、出异常清单。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 78

    wb.save(str(out))
    print(f"已存：{out}（航班报价 {len(SAMPLE_ROWS)} 条 + 说明）")
    print("故意留的：到达早于起飞 1 条、中转时长为负 1 条、票价为负 1 条、票价空白 1 条、"
          "行李额缺失 1 条、重复航班号 1 条、红眼未标 1 条、中转超 2 次 1 条。")
    print("\n接着跑：compare 航班报价.xlsx　（出对比表、推荐清单、汇总）")
    print("　　　　check 航班报价.xlsx　　（只看问题，出异常清单）")
    print("　　　　check　　　　　　　　（内置例子自检）")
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
    print("只用 openpyxl 和标准库，不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    if ok:
        print("结论：可以用。")
        return 0
    print("结论：缺依赖，先按上面的命令装。")
    return 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="jp.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("compare", help="出对比表、推荐清单、汇总三份 Excel")
    c.add_argument("file", help="航班报价表（xlsx/csv）")
    c.add_argument("--sheet", help="报价表在 Excel 的第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件=内置自检；带文件=给这张报价表做体检，出异常清单")
    c.add_argument("file", nargs="?", help="要体检的报价表（不写就跑内置自检）")
    c.add_argument("--sheet", help="报价表在 Excel 的第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造示例：19 条航班报价，含各种问题行")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"compare": cmd_compare, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
