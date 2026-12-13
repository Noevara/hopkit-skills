"""旅行行程与预算：读行程明细（天、开始/结束时间、地点、活动、交通方式、路程分钟、费用、备注）、
预算表（类别、预算金额）和行前清单（物品/事项、类别、是否已备），按天排序，校验上一项结束加路程
是否晚于下一项开始、当天排得是否太满、空档是否超过 2 小时，按类别汇总费用和预算对比，检查证件、
保险、紧急联系人是否齐备。出行程表、预算汇总、行前清单三份 Excel。全部在本机算，不联网、不调模型。
"""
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

DISCLAIM = ("行程表只排你给的内容：不订票、不查景点开放时间、不算实时路况；"
            "时间衔接按表里的路程分钟估算，实际出行留足余量，以景区/车站/机场的实际安排为准。")

AVAIL_HOURS = 8        # 每天可用游玩时间，默认 8 小时
GAP_HOURS = 2          # 两个项目之间空档超过多少小时要提醒
CENT = Decimal("0.01")
CATS = ("交通", "住宿", "餐饮", "门票", "购物", "其他")

# ---------- 表头 ----------

ITIN_ALIASES = {
    "day": ("天", "第几天", "第天", "天数", "天次", "行程日", "日期", "d", "day"),
    "start": ("开始时间", "开始", "起始时间", "起", "出发时间", "开始时刻", "几点开始"),
    "end": ("结束时间", "结束", "终止时间", "止", "到", "结束时刻", "几点结束"),
    "place": ("地点", "位置", "景点", "地名", "地址", "场所", "目的地"),
    "act": ("活动", "事项", "安排", "内容", "活动内容", "行程", "游玩内容", "项目"),
    "traffic": ("交通方式", "交通", "交通工具", "出行方式", "方式", "交通工具类型"),
    "travel": ("路程分钟", "路上时间", "车程", "车程分钟", "交通分钟", "路程", "耗时", "耗时分钟", "交通耗时"),
    "cost": ("费用", "金额", "花费", "支出", "费用元", "金额元"),
    "cat": ("类别", "费用类别", "费用类型", "费用分类", "分类", "支出类别"),
    "note": ("备注", "说明", "注意事项", "备注说明"),
}
ITIN_ORDER = ["day", "start", "end", "place", "act", "traffic", "travel", "cost", "cat", "note"]
ITIN_NAME = {"day": "天", "start": "开始时间", "end": "结束时间", "place": "地点", "act": "活动",
             "traffic": "交通方式", "travel": "路程分钟", "cost": "费用", "cat": "类别", "note": "备注"}

BUD_ALIASES = {
    "cat": ("类别", "费用类别", "费用类型", "支出类别", "项目", "科目", "分类"),
    "amount": ("预算金额", "预算", "预算数", "计划金额", "限额", "预定额"),
    "note": ("备注", "说明"),
}
BUD_ORDER = ["cat", "amount", "note"]

CHK_ALIASES = {
    "item": ("物品", "事项", "物品事项", "名称", "清单", "项目", "要带的东西"),
    "cat": ("类别", "分类", "种类", "类型"),
    "ready": ("是否已备", "已备", "是否备好", "备好", "状态", "是否带好", "已带"),
    "note": ("备注", "说明"),
}
CHK_ORDER = ["item", "cat", "ready", "note"]

DATE_RE = re.compile(r"(?P<y4>\d{4})[-/.年](?P<m4>\d{1,2})[-/.月](?P<d4>\d{1,2})|(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})")
EXCEL_EPOCH = date(1899, 12, 30)

CAT_WORDS = {
    "住宿": ("酒店", "宾馆", "民宿", "住宿", "客栈", "旅馆", "房费", "青旅", "度假村"),
    "门票": ("门票", "景区", "景点", "博物馆", "公园", "长城", "故宫", "陵", "寺", "塔",
             "展览", "演出", "缆车", "索道", "乐园", "园"),
    "餐饮": ("餐", "饭", "食", "咖啡", "茶", "小吃", "涮", "烧烤", "夜市", "早点", "面馆", "火锅"),
    "购物": ("购物", "特产", "商场", "买", "纪念品", "超市", "免税", "集市", "手信"),
}
YES = {"是", "已备", "有", "✓", "√", "对", "y", "yes", "true", "1", "1.0", "已", "带好", "已带",
       "已完成", "已办", "已买", "已预约", "ok"}
INS_WORDS = ("保险", "意外险", "旅行险", "医疗险", "保单")
NO = {"否", "未备", "无", "×", "x", "n", "no", "false", "0", "未", "没", "未带", "未办",
      "未完成", "待办", "没买", "未预约", "缺"}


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


def score_itin(cols):
    if "start" not in cols and "end" not in cols:
        return -1
    if "act" not in cols and "place" not in cols:
        return -1
    return (len(cols) + (3 if "start" in cols and "end" in cols else 0)
            + (2 if "day" in cols else 0) + (2 if "act" in cols else 0) + (2 if "cost" in cols else 0))


def find_header(rows, aliases, order, scorer):
    best = (-1, None, {})
    for i, r in enumerate(rows[:20]):
        cols = detect_columns(r, aliases, order)
        sc = scorer(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


def score_bud(cols):
    if "cat" not in cols or "amount" not in cols:
        return -1
    return len(cols) + 2


def score_chk(cols):
    if "item" not in cols:
        return -1
    return len(cols) + (2 if "ready" in cols else 0) + (2 if "cat" in cols else 0)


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


# ---------- 时间、数字 ----------

def parse_time(v):
    """09:00 / 9:00 / 0900 / 9点 / 9点半 / 上午9:00 / 下午3:30 / Excel 时间 → 当天第几分钟"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.hour * 60 + v.minute
    if isinstance(v, time):
        return v.hour * 60 + v.minute
    if isinstance(v, (int, float)):
        x = float(v)
        if 0 <= x < 1:
            return int(round(x * 1440)) % 1440
        if 1 <= x <= 24:
            return int(round(x * 60))
        i = int(x)
        if 100 <= i <= 2400 and i % 100 < 60 and i // 100 <= 24:
            return (i // 100) * 60 + i % 100
        return None
    s = str(v).strip().replace("　", " ")
    if not s:
        return None
    s = s.replace("：", ":").replace("点", ":").replace("时", ":").replace("分", "").replace("半", ":30")
    s = re.sub(r"^(\d{1,2}):\s*:30$", r"\1:30", s)
    pm = any(k in s for k in ("下午", "晚上", "傍晚", "夜"))
    night = "凌晨" in s
    s = re.sub(r"(上午|早上|早晨|中午|下午|晚上|傍晚|夜里|夜|凌晨)", "", s).strip()
    if re.fullmatch(r"\d{3,4}", s):
        i = int(s)
        if i % 100 < 60 and i // 100 <= 24:
            h, mi = i // 100, i % 100
            if h == 24 and mi == 0:
                return 1440
            if h <= 23:
                return h * 60 + mi
    m = re.fullmatch(r"(\d{1,2})(?::(\d{1,2}))?", s)
    if not m:
        return None
    h = int(m.group(1))
    mi = int(m.group(2)) if m.group(2) else 0
    if pm and h < 12:
        h += 12
    if night and h == 12:
        h = 0
    if h == 24 and mi == 0:
        return 1440
    if h > 23 or mi > 59:
        return None
    return h * 60 + mi


def parse_minutes(v):
    """路程分钟：数字，或 40分钟 / 1小时 / 1.5小时 / 1小时20分"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return int(round(float(v)))
    s = str(v).strip().replace("　", "")
    if not s:
        return None
    s = s.replace("分钟", "分").replace("min", "分").replace("小时", "时").replace("钟头", "时")
    h = re.search(r"(\d+(?:\.\d+)?)\s*时", s)
    m = re.search(r"(\d+)\s*分", s)
    if h or m:
        total = (Decimal(h.group(1)) * 60 if h else Decimal(0)) + (Decimal(m.group(1)) if m else 0)
        return int(round(float(total)))
    try:
        return int(round(float(s)))
    except ValueError:
        return None


def parse_day(v):
    if v is None or isinstance(v, bool):
        return None, ""
    if isinstance(v, datetime):
        return None, v.strftime("%m-%d")
    if isinstance(v, date):
        return None, v.strftime("%m-%d")
    if isinstance(v, (int, float)):
        if float(v).is_integer() and 1 <= int(v) <= 60:
            return int(v), f"第 {int(v)} 天"
        return None, str(v)
    s = str(v).strip().replace("　", " ")
    if not s:
        return None, ""
    m = re.fullmatch(r"(?:第\s*|[Dd]\s*)?(\d{1,2})\s*(?:天|日|[Dd]|day)?", s, re.I)
    if m and int(m.group(1)) <= 60:
        return int(m.group(1)), f"第 {int(m.group(1))} 天"
    d = parse_date(s)
    if d:
        return None, d.strftime("%m-%d")
    return None, s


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
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    try:
        x = Decimal(s)
    except InvalidOperation:
        return None
    return -x if neg else x


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(CENT, rounding=ROUND_HALF_UP)


def dsum(xs):
    return q(sum(xs, Decimal("0")))


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def hm(m):
    return f"{m // 60}:{m % 60:02d}"


def hm_text(m):
    m = int(m)
    sign = "-" if m < 0 else ""
    h, mi = divmod(abs(m), 60)
    if h and mi:
        return f"{sign}{h} 小时 {mi} 分"
    if h:
        return f"{sign}{h} 小时"
    return f"{sign}{mi} 分钟"


def label(it):
    s = " ".join(x for x in (it["place"], it["act"]) if x)
    return s or "（没写内容）"


def cell(row, cols, role, default=None):
    i = cols.get(role)
    if i is None or i >= len(row):
        return default
    v = row[i]
    return default if v is None else v


# ---------- 解析 ----------

def parse_items(rows, hrow, cols):
    items = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(str(x).strip() for x in r if x is not None):
            continue
        day_num, day_label = parse_day(cell(r, cols, "day"))
        start = parse_time(cell(r, cols, "start"))
        end = parse_time(cell(r, cols, "end"))
        place = str(cell(r, cols, "place", "") or "").strip()
        act = str(cell(r, cols, "act", "") or "").strip()
        traffic = str(cell(r, cols, "traffic", "") or "").strip()
        travel = parse_minutes(cell(r, cols, "travel"))
        cost = to_dec(cell(r, cols, "cost"))
        cat_raw = str(cell(r, cols, "cat", "") or "").strip()
        note = str(cell(r, cols, "note", "") or "").strip()
        if not (day_label or start is not None or end is not None or place or act
                or travel is not None or cost is not None):
            continue
        items.append({"row": i + 1, "idx": len(items), "day_num": day_num, "day_label": day_label,
                      "start": start, "end": end, "place": place, "act": act, "traffic": traffic,
                      "travel": travel, "cost": cost, "cat_raw": cat_raw, "note": note})
    return items


def guess_cat(it):
    """没写类别时按词判断：住宿 > 门票 > 餐饮 > 购物 > 交通 > 其他"""
    text = f"{it['act']} {it['place']}"
    for cat in ("住宿", "门票", "餐饮", "购物"):
        if any(w in text for w in CAT_WORDS[cat]):
            return cat
    if any(w in text for w in ("机场", "车站", "火车站", "高铁站", "值机", "候车", "登机", "码头", "服务区")):
        return "交通"
    walk = ("步行", "徒步", "骑车", "单车", "自行车")
    if it["traffic"] and it["traffic"] not in walk and (it["travel"] or 0) >= 20:
        return "交通"
    return "其他"


def parse_budget(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        cat = str(cell(r, cols, "cat", "") or "").strip()
        amt = to_dec(cell(r, cols, "amount"))
        if not cat and amt is None:
            continue
        out.append({"row": i + 1, "cat": cat or "未写类别", "amount": amt})
    return out


def parse_ready(v):
    if v is None:
        return None
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return bool(int(v)) if float(v) in (0.0, 1.0) else None
    s = norm(v)
    if s in YES:
        return True
    if s in NO:
        return False
    if any(k in s for k in ("已", "done", "完成")) and not any(k in s for k in ("未", "没", "待")):
        return True
    if any(k in s for k in ("未", "没", "待", "不")):
        return False
    return None


def parse_checklist(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        item = str(cell(r, cols, "item", "") or "").strip()
        if not item:
            continue
        out.append({"row": i + 1, "item": item,
                    "cat": str(cell(r, cols, "cat", "") or "").strip() or "其他",
                    "ready": parse_ready(cell(r, cols, "ready")),
                    "ready_raw": str(cell(r, cols, "ready", "") or "").strip(),
                    "note": str(cell(r, cols, "note", "") or "").strip()})
    return out


# ---------- 计算 ----------

def analyze(items, avail=AVAIL_HOURS * 60, gap_limit=GAP_HOURS * 60,
            budget=None, checklist=None, abroad=False, budget_given=False):
    problems = []

    def P(lv, where, what, fix, row=0):
        problems.append({"lv": lv, "where": where, "what": what, "fix": fix, "row": row})

    for it in items:
        it["cat"] = it["cat_raw"] if it["cat_raw"] in CATS else (guess_cat(it) if not it["cat_raw"] else "其他")
        it["cat_src"] = "给定" if it["cat_raw"] in CATS else ("推断" if not it["cat_raw"] else "认不出")
        if it["start"] is None or it["end"] is None:
            it["dur"] = None
            P("✘", f"第 {it['row']} 行「{label(it)}」",
              "开始时间或结束时间认不出，这一天排不了", "时间写成 09:00 或 9:00 这样的格式", it["row"])
        else:
            it["dur"] = span(it["start"], it["end"])
            if it["end"] < it["start"]:
                P("·", f"第 {it['row']} 行「{label(it)}」",
                  f"{hm(it['start'])} 到 {hm(it['end'])} 跨零点，按次日算 {hm_text(it['dur'])}", "跨零点想清楚是不是排错了", it["row"])
        if not it["act"]:
            P("⚠", f"第 {it['row']} 行", "没写活动，只有一个地点", "补上具体做什么，方便估计时长", it["row"])
        if it["cost"] is not None and it["cost"] < 0:
            P("✘", f"第 {it['row']} 行「{label(it)}」",
              f"费用是负数 {money(it['cost'])}，不计入合计", "费用一律写正数", it["row"])
        if it["cat_src"] == "认不出":
            P("⚠", f"第 {it['row']} 行「{label(it)}」",
              f"费用类别「{it['cat_raw']}」不在 交通/住宿/餐饮/门票/购物/其他 里，按其他算",
              "类别改成这六类之一", it["row"])

    # 归天
    days = []
    seen = {}
    order = 0
    for it in items:
        key = it["day_num"] if it["day_num"] is not None else (f"L{it['day_label']}" if it["day_label"] else "无")
        if key not in seen:
            seen[key] = len(days)
            days.append({"key": key, "label": it["day_label"] or "未写天", "day_num": it["day_num"],
                         "items": [], "first": order})
        days[seen[key]]["items"].append(it)
        order += 1
    days.sort(key=lambda d: (d["day_num"] is None, d["day_num"] if d["day_num"] is not None else 0, d["first"]))

    for d in days:
        d["items"].sort(key=lambda x: (x["start"] is None, x["start"] if x["start"] is not None else 0, x["idx"]))
        for k, it in enumerate(d["items"], 1):
            it["seq"] = k
            it["day"] = d["label"]
        chain = [it for it in d["items"] if it["start"] is not None and it["end"] is not None]
        d["activity"] = sum((it["dur"] or 0 for it in chain), 0)
        d["travel"] = 0
        d["max_gap"] = None
        d["gaps"] = 0
        for it in d["items"]:
            it["to_next"] = None
            it["margin"] = None
            it["link"] = ""
        for k in range(len(chain) - 1):
            a, b = chain[k], chain[k + 1]
            same = bool(a["place"]) and bool(b["place"]) and norm(a["place"]) == norm(b["place"])
            if same:
                tr = 0
            else:
                tr = b["travel"] if b["travel"] is not None else a["travel"]
                if tr is None:
                    tr = 0
                    if a["place"] and b["place"]:
                        P("·", f"{d['label']}「{label(a)}」→「{label(b)}」",
                          "换了地点但没填路程分钟，按 0 分钟算", "查一下这段路要多久，填进路程分钟", b["row"])
            d["travel"] += tr
            a["to_next"] = tr
            need = a["end"] + tr
            margin = b["start"] - need
            a["margin"] = margin
            if margin < 0:
                a["link"] = f"冲突 {hm_text(-margin)}"
                b["link"] = "上一项冲突"
                P("✘", f"{d['label']}「{label(a)}」→「{label(b)}」",
                  f"{hm(a['end'])} 结束" + (f"，到下一项要 {hm_text(tr)}路程" if tr else "（同地点，不算路程）")
                  + f"，晚于下一项 {hm(b['start'])} 开始，差 {hm_text(-margin)}",
                  "把后一项往后挪，或者前一项提前结束，或者换更快的交通", b["row"])
            elif margin > gap_limit:
                d["gaps"] += 1
                a["link"] = f"空档 {hm_text(margin)}"
                P("⚠", f"{d['label']}「{label(a)}」→「{label(b)}」",
                  f"{hm(need)} 到 {hm(b['start'])} 空档 {hm_text(margin)}，超过 {hm_text(gap_limit)}",
                  "太闲了：加个附近的项目，或者晚点出发、回酒店休息", b["row"])
            if d["max_gap"] is None or margin > d["max_gap"]:
                d["max_gap"] = margin
        d["busy"] = d["activity"] + d["travel"]
        d["over"] = d["busy"] - avail
        d["span"] = (chain[-1]["end"] - chain[0]["start"]) if chain else 0
        if d["span"] < 0:
            d["span"] += 1440
        if d["busy"] > avail:
            P("⚠", d["label"],
              f"排了 {hm_text(d['busy'])}（活动 {hm_text(d['activity'])} + 路程 {hm_text(d['travel'])}），"
              f"超过可用时间 {hm_text(avail)}，多出 {hm_text(d['over'])}",
              "删一个项目，或者把一项换成更近的，或者把整天放宽", 0)

    # 费用
    actual = {c: Decimal("0") for c in CATS}
    for it in items:
        if it["cost"] is not None and it["cost"] > 0:
            actual[it["cat"]] = actual[it["cat"]] + it["cost"]
    cats = list(CATS)
    bmap = {}
    if budget:
        for b in budget:
            if b["cat"] not in cats:
                cats.append(b["cat"])
                actual.setdefault(b["cat"], Decimal("0"))
            bmap[b["cat"]] = (bmap.get(b["cat"], Decimal("0"))) + (b["amount"] or Decimal("0"))
    brows = []
    for c in cats:
        bud = bmap.get(c) if budget_given else None
        act = actual.get(c, Decimal("0"))
        if bud is None:
            brows.append({"cat": c, "budget": None, "actual": act, "diff": None, "pct": None, "state": "未设预算"})
            continue
        diff = q(bud - act)
        pct = (act / bud * 100) if bud > 0 else (Decimal("100") if act > 0 else Decimal("0"))
        if act > bud:
            state = "超预算"
            P("✘", f"预算「{c}」", f"实际 {money(act)} 超出预算 {money(bud)} {money(-diff)}（用了 {pct:.1f}%）",
              "这项省着点，或者把这笔挪到别的类别里并在预算表里改数", 0)
        elif bud == 0:
            state = "未设预算"
        else:
            state = "剩余"
        brows.append({"cat": c, "budget": bud, "actual": act, "diff": diff,
                      "pct": q(pct) if pct is not None else None, "state": state})
    tb = dsum([b["budget"] for b in brows if b["budget"] is not None])
    ta = dsum([b["actual"] for b in brows])
    total = {"budget": tb if budget_given else None, "actual": ta,
             "diff": q(tb - ta) if budget_given else None,
             "pct": q(ta / tb * 100) if (budget_given and tb > 0) else None}
    if budget_given and tb > 0 and ta > tb:
        P("✘", "预算合计", f"总花费 {money(ta)} 超出总预算 {money(tb)} {money(ta - tb)}", "整体压缩或追加预算", 0)
    elif budget_given and tb > 0:
        total["state"] = "剩余"
    else:
        total["state"] = "未设预算"

    by_day = []
    for d in days:
        row = {"day": d["label"], "cats": {}}
        for it in d["items"]:
            if it["cost"] is not None and it["cost"] > 0:
                row["cats"][it["cat"]] = row["cats"].get(it["cat"], Decimal("0")) + it["cost"]
        row["total"] = dsum(row["cats"].values())
        by_day.append(row)

    # 行前清单
    chk = {"rows": checklist or [], "ready": 0, "total": 0, "rate": None, "must": []}
    cl = checklist or []
    if cl:
        chk["total"] = len(cl)
        chk["ready"] = sum(1 for x in cl if x["ready"] is True)
        chk["rate"] = q(Decimal(chk["ready"]) * 100 / Decimal(chk["total"])) if chk["total"] else None
        ids = [x for x in cl if x["ready"] is True and any(k in x["item"] for k in
                                                           ("身份证", "护照", "签证", "港澳", "台胞", "通行证", "驾照", "身份"))]
        ids_all = [x for x in cl if any(k in x["item"] for k in
                                        ("身份证", "护照", "签证", "港澳", "台胞", "通行证", "驾照", "身份"))]
        chk["must"].append(("证件", bool(ids), "已有备好的身份类证件：" + "、".join(x["item"] for x in ids)
                            if ids else ("清单里有证件类但都还没备：" + "、".join(x["item"] for x in ids_all)
                                         if ids_all else "清单里没有身份证/护照/签证这类证件")))
        if not ids:
            P("✘", "行前清单", "证件：没有备好的身份证/护照/签证", "证件是出行的第一道关，先确认带哪本证件", 0)
        ins = [x for x in cl if x["cat"] == "保险" or any(k in x["item"] for k in INS_WORDS)]
        ins_ok = [x for x in ins if x["ready"] is True]
        chk["must"].append(("保险", bool(ins_ok), "已备：" + "、".join(x["item"] for x in ins_ok) if ins_ok
                            else ("有保险但还没买：" + "、".join(x["item"] for x in ins) if ins else "清单里没有保险这一项")))
        if not ins_ok:
            P("✘", "行前清单", "保险：没有已备好的保险" + ("（写了但没买）" if ins else ""),
              "短期意外险/旅行险提前一天买，把保单号存到手机里", 0)
        em = [x for x in cl if "紧急联系" in x["item"]]
        em_ok = [x for x in em if x["ready"] is True]
        chk["must"].append(("紧急联系人", bool(em_ok), "已备：" + "、".join(x["item"] for x in em_ok) if em_ok
                            else ("写了但还没填：" + "、".join(x["item"] for x in em) if em else "清单里没有紧急联系人")))
        if not em_ok:
            P("✘", "行前清单", "紧急联系人：没写或没填", "写上家人或同伴的电话，纸质和手机各存一份", 0)
        if abroad:
            for need in ("护照", "签证"):
                got = [x for x in cl if need in x["item"] and x["ready"] is True]
                chk["must"].append((need, bool(got), "已备" if got else f"清单里没有已备的{need}"))
                if not got:
                    P("✘", "行前清单", f"出国还要{need}，清单里没有已备的{need}", f"确认{need}有效期和入境要求", 0)
        for x in cl:
            if x["ready"] is False and x["cat"] in ("证件", "药品"):
                P("⚠", f"行前清单「{x['item']}」", f"{x['cat']}类还没备", "出门前补齐", x["row"])
    else:
        chk["must"] = [("证件", False, "没有行前清单"), ("保险", False, "没有行前清单"),
                       ("紧急联系人", False, "没有行前清单")]
        P("⚠", "行前清单", "没给行前清单，证件、保险、紧急联系人无从检查",
          "按 sample 造出的行前清单填一份，或者用 --checklist 指定", 0)

    order_lv = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: (order_lv.get(p["lv"], 3), p["row"]))
    return {"days": days, "items": items, "problems": problems, "budget": brows, "total": total,
            "by_day": by_day, "checklist": chk, "avail": avail, "gap_limit": gap_limit,
            "cats": cats}


def span(s, e):
    d = e - s
    return d + 1440 if d < 0 else d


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


def build_summary(res):
    print(f"行程 {len(res['days'])} 天、{len(res['items'])} 个项目；每天可用 {hm_text(res['avail'])}，"
          f"空档超过 {hm_text(res['gap_limit'])} 提醒")
    print("\n一、按天")
    rows = []
    for d in res["days"]:
        rows.append([d["label"], len(d["items"]), hm(d["items"][0]["start"]) if d["items"][0]["start"] is not None else "—",
                     hm_text(d["activity"]), hm_text(d["travel"]), hm_text(d["busy"]),
                     ("超出 " + hm_text(d["over"])) if d["over"] > 0 else "余 " + hm_text(-d["over"]),
                     f"{d['gaps']} 处" if d["gaps"] else "—"])
    print_table(["天", "项数", "开始", "活动", "路程", "合计占用", "对可用时间", "超 2h 空档"], rows)

    print("\n二、钱")
    print(f"  合计 {money(res['total']['actual'])}"
          + (f"　预算 {money(res['total']['budget'])}　"
             + (f"超 {money(-res['total']['diff'])}" if res["total"]["diff"] < 0
                else f"还剩 {money(res['total']['diff'])}") if res["total"]["budget"] else "（没给预算表）"))
    brow = [[b["cat"], money(b["budget"]), money(b["actual"]), money(b["diff"]) if b["diff"] is not None else "—",
             (f"{b['pct']:.1f}%" if b["pct"] is not None else "—"), b["state"]] for b in res["budget"]]
    print_table(["类别", "预算", "实际", "差额", "使用率", "状态"], brow)

    print("\n三、行前清单")
    c = res["checklist"]
    if c["total"]:
        print(f"  {c['ready']}/{c['total']} 已备，已备率 {c['rate']:.1f}%")
    else:
        print("  没有清单")
    for name, ok, why in c["must"]:
        print(f"  {'✔' if ok else '✘'} {name}：{why}")

    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    print(f"\n四、检查：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    for p in res["problems"][:10]:
        print(f"  {p['lv']} {p['where']}：{p['what']}")
    if len(res["problems"]) > 10:
        print(f"  （还有 {len(res['problems']) - 10} 条，见「问题清单」）")
    if not res["problems"]:
        print("  没发现问题。")


# ---------- Excel ----------

def _head(ws, head, row=1, fill=None, center=None, box=None, font=None):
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


def build_itinerary_xlsx(out, res, meta):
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

    wb = Workbook()
    ws = wb.active
    ws.title = "行程明细"
    ws["A1"] = f"行程明细（{meta['title']}，共 {len(res['days'])} 天 {len(res['items'])} 项）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = meta["note"]
    ws["A2"].font = Font(size=9, color="555555")
    head = ["天", "序号", "开始", "结束", "时长", "地点", "活动", "交通方式", "去下项路程",
            "与上项衔接", "状态", "费用", "费用类别", "备注"]
    _head(ws, head, 3, head_fill, center, box)
    r = 4
    for d in res["days"]:
        for it in d["items"]:
            start = hm(it["start"]) if it["start"] is not None else "—"
            end = hm(it["end"]) if it["end"] is not None else "—"
            dur = hm_text(it["dur"]) if it["dur"] is not None else "—"
            travel = hm_text(it["to_next"]) if it["to_next"] else ""
            if it["margin"] is not None:
                link = ("差 " + hm_text(-it["margin"])) if it["margin"] < 0 else (
                    ("空 " + hm_text(it["margin"])) if it["margin"] > res["gap_limit"] else f"余 {hm_text(it['margin'])}")
            else:
                link = ""
            status = ""
            if it["start"] is None or it["end"] is None:
                status = "时间认不出"
            elif it["margin"] is not None and it["margin"] < 0:
                status = "冲突"
            elif it["end"] < it["start"]:
                status = "跨零点"
            note = it["note"]
            if it["cat_src"] == "推断":
                note = (note + "；" if note else "") + "类别按活动推断"
            ws.append([d["label"], it["seq"], start, end, dur, it["place"], it["act"], it["traffic"],
                       travel, link, status, float(it["cost"]) if it["cost"] is not None else None,
                       it["cat"], note])
            for j in range(1, len(head) + 1):
                ws.cell(r, j).border = box
            ws.cell(r, 12).number_format = "#,##0.00"
            if it["margin"] is not None and it["margin"] < 0:
                for j in range(1, len(head) + 1):
                    ws.cell(r, j).fill = red
            elif it["start"] is None or it["end"] is None:
                for j in range(1, len(head) + 1):
                    ws.cell(r, j).fill = yellow
            r += 1
    for j, w in enumerate([9, 6, 8, 8, 11, 18, 26, 11, 10, 12, 11, 11, 10, 22], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("每日汇总")
    ws2["A1"] = "每日汇总：合计占用 = 活动时长 + 行程内路程，和每天可用时间比"
    ws2["A1"].font = Font(bold=True, size=12)
    h2 = ["天", "项数", "首项开始", "末项结束", "活动时长", "路程时长", "合计占用", "可用时间",
          "余量", "最大空档", "超 2h 空档", "当日费用", "状态"]
    _head(ws2, h2, 3, head_fill, center, box)
    r = 4
    for d in res["days"]:
        first = next((x["start"] for x in d["items"] if x["start"] is not None), None)
        last = next((x["end"] for x in reversed(d["items"]) if x["end"] is not None), None)
        cost = next((x["total"] for x in res["by_day"] if x["day"] == d["label"]), Decimal("0"))
        state = "太满" if d["over"] > 0 else ("空档多" if d["gaps"] else "合适")
        ws2.append([d["label"], len(d["items"]), hm(first) if first is not None else "—",
                    hm(last) if last is not None else "—", hm_text(d["activity"]), hm_text(d["travel"]),
                    hm_text(d["busy"]), hm_text(res["avail"]),
                    ("-" + hm_text(d["over"])) if d["over"] > 0 else hm_text(-d["over"]),
                    hm_text(d["max_gap"]) if d["max_gap"] is not None else "—",
                    d["gaps"], float(cost), state])
        for j in range(1, len(h2) + 1):
            ws2.cell(r, j).border = box
        ws2.cell(r, 12).number_format = "#,##0.00"
        if d["over"] > 0:
            for j in range(1, len(h2) + 1):
                ws2.cell(r, j).fill = yellow
        r += 1
    for j, w in enumerate([9, 6, 10, 10, 11, 11, 11, 10, 10, 11, 11, 12, 9], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("问题清单")
    ws3["A1"] = "问题清单：✘ 必须改　⚠ 建议改　· 看一眼"
    ws3["A1"].font = Font(bold=True, size=12)
    h3 = ["级别", "位置", "问题", "怎么改"]
    _head(ws3, h3, 3, head_fill, center, box)
    r = 4
    for p in res["problems"]:
        ws3.append([p["lv"], p["where"], p["what"], p["fix"]])
        for j in range(1, 5):
            ws3.cell(r, j).border = box
        if p["lv"] == "✘":
            for j in range(1, 5):
                ws3.cell(r, j).fill = red
        elif p["lv"] == "⚠":
            for j in range(1, 5):
                ws3.cell(r, j).fill = yellow
        r += 1
    if not res["problems"]:
        ws3.append(["·", "全部", "没发现问题", ""])
    for j, w in enumerate([6, 34, 62, 40], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    ws3.freeze_panes = "A4"
    wb.save(str(out))


def build_budget_xlsx(out, res, meta):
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
    ws.title = "预算汇总"
    ws["A1"] = f"预算汇总（{meta['title']}）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = meta["note"]
    ws["A2"].font = Font(size=9, color="555555")
    head = ["类别", "预算金额", "实际花费", "差额（预算−实际）", "使用率", "状态"]
    _head(ws, head, 3, head_fill, center, box)
    r = 4
    for b in res["budget"]:
        ws.append([b["cat"], float(b["budget"]) if b["budget"] is not None else None,
                   float(b["actual"]), float(b["diff"]) if b["diff"] is not None else None,
                   float(b["pct"]) / 100 if b["pct"] is not None else None, b["state"]])
        for j in range(1, 7):
            ws.cell(r, j).border = box
        for j in (2, 3, 4):
            ws.cell(r, j).number_format = "#,##0.00"
        ws.cell(r, 5).number_format = "0.0%"
        if b["state"] == "超预算":
            for j in range(1, 7):
                ws.cell(r, j).fill = red
                ws.cell(r, j).font = Font(color="9C0006", bold=True)
        elif b["state"] == "剩余":
            for j in range(1, 7):
                ws.cell(r, j).fill = green
        r += 1
    t = res["total"]
    ws.append(["合计", float(t["budget"]) if t["budget"] is not None else None, float(t["actual"]),
               float(t["diff"]) if t["diff"] is not None else None,
               float(t["pct"]) / 100 if t["pct"] is not None else None, t.get("state", "")])
    for j in range(1, 7):
        c = ws.cell(r, j)
        c.font = Font(bold=True, color="9C0006" if (t["diff"] is not None and t["diff"] < 0) else "000000")
        c.fill = PatternFill("solid", fgColor="F2F2F2")
        c.border = box
    for j in (2, 3, 4):
        ws.cell(r, j).number_format = "#,##0.00"
    ws.cell(r, 5).number_format = "0.0%"
    for j, w in enumerate([12, 14, 14, 18, 10, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("按天费用")
    ws2["A1"] = "按天 × 类别的费用（交叉表）"
    ws2["A1"].font = Font(bold=True, size=12)
    cats = [c for c in res["cats"] if any(c in d["cats"] for d in res["by_day"])] or list(res["cats"])
    h2 = ["天"] + cats + ["合计"]
    _head(ws2, h2, 3, head_fill, center, box)
    r = 4
    for d in res["by_day"]:
        ws2.append([d["day"]] + [float(d["cats"].get(c, Decimal("0"))) for c in cats] + [float(d["total"])])
        for j in range(1, len(h2) + 1):
            ws2.cell(r, j).border = box
            if j > 1:
                ws2.cell(r, j).number_format = "#,##0.00"
        r += 1
    ws2.append(["合计"] + [float(sum((d["cats"].get(c, Decimal("0")) for d in res["by_day"]), Decimal("0")))
                          for c in cats] + [float(res["total"]["actual"])])
    for j in range(1, len(h2) + 1):
        ws2.cell(r, j).font = Font(bold=True)
        ws2.cell(r, j).fill = green
        ws2.cell(r, j).border = box
        if j > 1:
            ws2.cell(r, j).number_format = "#,##0.00"
    for j, w in enumerate([12] + [11] * len(cats) + [12], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))


def build_checklist_xlsx(out, res, meta):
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

    wb = Workbook()
    ws = wb.active
    ws.title = "行前清单"
    ws["A1"] = f"行前清单（{meta['title']}）"
    ws["A1"].font = Font(bold=True, size=12)
    c = res["checklist"]
    ws["A2"] = (f"已备 {c['ready']}/{c['total']}，已备率 {c['rate']:.1f}%" if c["total"]
                else "没有提供行前清单，下面是建议清单，按需要勾")
    _head(ws, ["序号", "物品 / 事项", "类别", "是否已备", "备注"], 3, head_fill, center, box)
    r = 4
    rows = c["rows"]
    if not rows:
        rows = [{"item": x, "cat": y, "ready": None, "note": "建议补上", "row": 0} for x, y in
                [("身份证", "证件"), ("保险单（旅行意外险）", "保险"), ("紧急联系人电话", "其他"),
                 ("手机充电器/充电宝", "电子"), ("常用药", "药品"), ("现金和银行卡", "其他")]]
    for i, x in enumerate(rows, 1):
        ready = "已备" if x["ready"] is True else ("未备" if x["ready"] is False else "未填")
        ws.append([i, x["item"], x["cat"], ready, x.get("note", "")])
        for j in range(1, 6):
            ws.cell(r, j).border = box
        if x["ready"] is True:
            ws.cell(r, 4).fill = green
        elif x["ready"] is False:
            ws.cell(r, 4).fill = yellow if x["cat"] not in ("证件", "药品") else red
        r += 1
    for j, w in enumerate([6, 30, 10, 10, 30], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("检查结果")
    ws2["A1"] = "必须项检查：证件、保险、紧急联系人"
    ws2["A1"].font = Font(bold=True, size=12)
    _head(ws2, ["必须项", "结果", "说明"], 3, head_fill, center, box)
    r = 4
    for name, ok, why in c["must"]:
        ws2.append([name, "✔ 有" if ok else "✘ 缺", why])
        for j in range(1, 4):
            ws2.cell(r, j).border = box
        if not ok:
            for j in range(1, 4):
                ws2.cell(r, j).fill = red
        r += 1
    ws2.append([])
    ws2.append(["已备率", f"{c['rate']:.1f}%" if c["rate"] is not None else "—",
                f"{c['ready']} / {c['total']} 项已备" if c["total"] else "没有清单"])
    for j, w in enumerate([14, 10, 60], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))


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
        hrow, cols, _ = find_header(pick[1], ITIN_ALIASES, ITIN_ORDER, score_itin)
    else:
        best = (-1, None, -1, {})
        for name, rows in sheets:
            hrow, cols, sc = find_header(rows, ITIN_ALIASES, ITIN_ORDER, score_itin)
            if sc > best[0]:
                best = (sc, (name, rows), hrow, cols)
        if best[0] < 0:
            raise hk.UserError("没找到行程表：表头里至少要有「开始时间」「结束时间」和「活动」或「地点」")
        pick, hrow, cols = best[1], best[2], best[3]
    if hrow is None:
        raise hk.UserError("行程表里没找到表头：需要「开始时间」「结束时间」和「活动」或「地点」，"
                           "表头放在前几行，别合并单元格")
    return f, pick[0], pick[1], hrow, cols, sheets


def load_side(a, sheets, kind, main_sheet):
    """预算 / 清单：优先单独文件，其次同一个 Excel 里别的表"""
    path = a.budget if kind == "budget" else a.checklist
    aliases, order = (BUD_ALIASES, BUD_ORDER) if kind == "budget" else (CHK_ALIASES, CHK_ORDER)
    scorer = score_bud if kind == "budget" else score_chk
    cand = []
    if path:
        f2 = hk.need_file(path, ".xlsx", ".xlsm", ".csv")
        cand.extend((f2.name, n, r) for n, r in open_book(f2, None))
    else:
        cand.extend((a.file, n, r) for n, r in sheets if n != main_sheet)
    best = (-1, None, None, None, {})
    for fname, name, rows in cand:
        hrow, cols, sc = find_header(rows, aliases, order, scorer)
        if sc > best[0]:
            best = (sc, fname, name, rows, cols)
    if best[0] < 0:
        return None
    _, fname, name, rows, cols = best
    hrow = find_header(rows, aliases, order, scorer)[0]
    return {"file": fname, "sheet": name, "rows": rows, "hrow": hrow, "cols": cols}


def cmd_plan(a):
    avail = int(round(float(a.available_hours) * 60))
    gap = int(round(float(a.gap_hours) * 60))
    if avail <= 0:
        raise hk.UserError("--available-hours 要大于 0")
    f, sheet, rows, hrow, cols, sheets = load_main(a)
    items = parse_items(rows, hrow, cols)
    if not items:
        raise hk.UserError(f"「{sheet}」里只有表头没有行程；先跑 sample 看看表该怎么填")

    budget_raw = None
    budget_given = False
    bmeta = ""
    got = load_side(a, sheets, "budget", sheet)
    if got:
        budget_raw = [b for b in parse_budget(got["rows"], got["hrow"], got["cols"]) if b["amount"] is not None]
        budget_given = bool(budget_raw)
        if budget_given:
            bmeta = got["file"] if got["file"] == a.budget else f"{got['file']}「{got['sheet']}」"
    checklist = None
    cmeta = ""
    got2 = load_side(a, sheets, "check", sheet)
    if got2:
        checklist = parse_checklist(got2["rows"], got2["hrow"], got2["cols"])
        if checklist:
            cmeta = got2["file"] if got2["file"] == a.checklist else f"{got2['file']}「{got2['sheet']}」"

    res = analyze(items, avail, gap, budget_raw, checklist, a.abroad, budget_given)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    p1 = hk.new_path(out_dir / "行程表.xlsx")
    p2 = hk.new_path(out_dir / "预算汇总.xlsx")
    p3 = hk.new_path(out_dir / "行前清单.xlsx")
    title = a.title or f.name
    src = f"数据来源：{f.name}（工作表「{sheet}」）"
    if bmeta:
        src += f"；预算来自 {bmeta}"
    if cmeta:
        src += f"；行前清单来自 {cmeta}"
    note = (src + "；每项之间按「下一项」的路程分钟衔接，同地点不算路程。"
            f"每天可用 {hm_text(avail)}，空档超过 {hm_text(gap)} 提醒。{DISCLAIM}")
    meta = {"title": title, "note": note}
    build_itinerary_xlsx(p1, res, meta)
    build_budget_xlsx(p2, res, meta)
    build_checklist_xlsx(p3, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ITIN_NAME[r] for r in ITIN_ORDER if r in cols))
    build_summary(res)
    print("\n已生成：")
    print(f"  {p1}　（行程明细、每日汇总、问题清单）")
    print(f"  {p2}　（预算汇总、按天费用）")
    print(f"  {p3}　（行前清单、检查结果）")
    return 0


def cmd_check(a):
    """内置小例子自检：衔接、冲突、跨零点、太满、空档、超预算、行前清单"""
    print("内置例子自检（旅行行程与预算）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def I(day, s, e, place="", act="", traffic="", travel=None, cost=None, cat="", label=None):
        return {"row": 0, "idx": 0, "day_num": day, "day_label": label or f"第 {day} 天",
                "start": parse_time(s), "end": parse_time(e), "place": place, "act": act,
                "traffic": traffic, "travel": travel, "cost": to_dec(cost), "cat_raw": cat, "note": ""}

    print("\n例子 1：同地点不算路程、换地点按路程分钟")
    r = analyze([I(1, "09:00", "10:00", "酒店", "早餐", "步行", 999),
                 I(1, "10:05", "11:00", "酒店", "收拾行李", "步行", 15),
                 I(1, "11:15", "12:00", "故宫", "参观", "打车", 15)])
    d = r["days"][0]
    ok(d["travel"] == 15, f"同地点 0 分钟（第一行写的 999 不算）+ 换地点 15 分钟 = {d['travel']}（应 15）")
    ok(not any(p["lv"] == "✘" for p in r["problems"]), "一天三项目衔接都对，没有 ✘")
    r = analyze([I(1, "09:00", "10:00", "酒店", "早餐", "步行", 20),
                 I(1, "10:20", "11:00", "故宫", "参观", "打车", None)])
    ok(r["days"][0]["travel"] == 20, "下一项没填路程时，用上一项填的 20 分钟")

    print("\n例子 2：14:00 结束、换地点 40 分钟路程、下一项 14:20 开始 → 冲突 20 分钟")
    r = analyze([I(1, "12:30", "14:00", "老北京炸酱面馆", "午餐", "打车", 40),
                 I(1, "14:20", "16:00", "国家博物馆", "参观", "打车", None)])
    bad = [p for p in r["problems"] if p["lv"] == "✘"]
    ok(any("晚于下一项 14:20 开始" in p["what"] and "20 分" in p["what"] for p in bad),
       "14:00 + 40 分钟 = 14:40 晚于 14:20，差 20 分钟 → 报 ✘")

    print("\n例子 3：结束早于开始按跨零点")
    it = I(1, "23:00", "01:00", "火车上", "卧铺")
    r = analyze([it])
    ok(it["dur"] == 120, f"23:00 到 01:00 = {it['dur']} 分钟（应 120）")

    print("\n例子 4：一天排 10 小时，超过可用 8 小时 → 太满")
    items = [I(1, f"{9 + 2 * i:02d}:00", f"{11 + 2 * i:02d}:00", f"景点{i}", f"参观{i}", "步行", 0)
             for i in range(5)]
    r = analyze(items, 8 * 60, 2 * 60)
    d = r["days"][0]
    ok(d["busy"] == 600 and d["over"] == 120,
       f"活动 10 小时、路程 0，合计占用 {d['busy']} 分钟，超 {d['over']} 分钟（应 600 / 120）")
    ok(any("超过可用" in p["what"] for p in r["problems"]), "标了「太满」")

    print("\n例子 5：空档 3 小时 30 分 > 2 小时")
    r = analyze([I(1, "09:00", "12:00", "博物馆", "参观", "步行", 0),
                 I(1, "15:30", "17:00", "夜市", "逛", "步行", 0)])
    ok(any(p["lv"] == "⚠" and "空档 3 小时 30 分" in p["what"] for p in r["problems"]),
       "12:00 到 15:30 空档 3 小时 30 分 → 报 ⚠")

    print("\n例子 6：预算 3000，实际 48 + 553 + 2700 = 3301 → 超 301（110.0%）")
    r = analyze([I(1, "09:00", "10:00", "故宫", "参观", "地铁", 0, "48", "门票"),
                 I(1, "12:00", "13:00", "餐馆", "午餐", "步行", 0, "553", "餐饮"),
                 I(2, "09:00", "10:00", "商场", "购物", "地铁", 0, "2700", "购物")],
                budget=[{"cat": "门票", "amount": to_dec("100")}, {"cat": "餐饮", "amount": to_dec("600")},
                        {"cat": "购物", "amount": to_dec("2300")}], budget_given=True)
    t = r["total"]
    ok(t["actual"] == Decimal("3301.00") and t["budget"] == Decimal("3000.00") and t["diff"] == Decimal("-301.00"),
       f"实际 {money(t['actual'])}、预算 {money(t['budget'])}、差额 {money(t['diff'])}（应 3301.00 / 3000.00 / -301.00）")
    ok(any("超出预算" in p["what"] and "400.00" in p["what"] for p in r["problems"]),
       "购物 2700 超预算 2300 400.00 → 报 ✘")

    print("\n例子 7：行前清单缺保险和紧急联系人，已备率 2/3 = 66.7%")
    cl = [{"row": 1, "item": "身份证", "cat": "证件", "ready": True, "note": ""},
          {"row": 2, "item": "雨伞", "cat": "其他", "ready": True, "note": ""},
          {"row": 3, "item": "洗漱包", "cat": "其他", "ready": False, "note": ""}]
    r = analyze([I(1, "09:00", "10:00", "故宫", "参观")], checklist=cl)
    c = r["checklist"]
    ok(c["ready"] == 2 and c["total"] == 3 and c["rate"] == Decimal("66.67"),
       f"已备 {c['ready']}/{c['total']}，已备率 {c['rate']}%（应 66.67）")
    ok(any(p["lv"] == "✘" and "保险" in p["what"] for p in r["problems"]), "缺保险 → 报 ✘")
    ok(any(p["lv"] == "✘" and "紧急联系" in p["what"] for p in r["problems"]), "缺紧急联系人 → 报 ✘")

    print("\n例子 8：时间和数字的写法")
    ok(all(parse_time(x) == 9 * 60 + 30 for x in ("09:30", "9:30", "0930", "9点30", "上午9:30", 0.3958333)),
       "09:30 / 9:30 / 0930 / 9点30 / 上午9:30 / Excel 时间 都能认成 09:30")
    ok(parse_time("下午3:30") == 15 * 60 + 30, "下午3:30 = 15:30")
    ok(parse_minutes("1 小时 20 分") == 80 and parse_minutes("45分钟") == 45 and parse_minutes(40) == 40,
       "1 小时 20 分 = 80、45分钟 = 45、40 = 40")
    ok(parse_day("第 3 天") == (3, "第 3 天") and parse_day("D2")[0] == 2 and parse_day("2026-12-08")[0] is None,
       "第 3 天 = 3、D2 = 2、日期写成 2026-12-08 也能排")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：衔接、冲突、跨零点、太满、空档、超预算、行前清单、时间写法都对。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out).expanduser() if a.out else Path.cwd()
    if out_dir.suffix.lower() in (".xlsx", ".xlsm"):
        out_dir = out_dir.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    head_fill = PatternFill("solid", fgColor="DCE6F1")
    center = Alignment(horizontal="center")

    p1 = hk.new_path(out_dir / "行程.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "行程"
    ws["A1"] = "行程明细（示例，5 天 20 项，时间、地点、费用都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = ("故意留了三处问题：第 2 天排了 9 小时 20 分（太满）、第 3 天 14:00 结束加 40 分钟路程"
                "赶 14:20（冲突）、第 5 天上午空档 4 小时；购物超预算。住宿已预付，没算进费用。")
    ws["A2"].font = Font(size=9, color="555555")
    head = ["天", "开始时间", "结束时间", "地点", "活动", "交通方式", "路程分钟", "费用", "类别", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
    rows = [
        ("第 1 天", "08:30", "09:40", "天安门广场", "看升旗、逛广场", "地铁", 25, 0, "门票", ""),
        ("第 1 天", "10:10", "12:00", "故宫博物院", "参观中轴线", "步行", 10, 60, "门票", "提前预约"),
        ("第 1 天", "13:30", "15:00", "景山公园", "登万春亭看全景", "步行", 15, 2, "门票", ""),
        ("第 1 天", "16:00", "17:30", "南锣鼓巷", "逛胡同、吃小吃", "打车", 20, 35, "餐饮", ""),
        ("第 2 天", "07:00", "07:40", "酒店餐厅", "早餐", "步行", 0, 30, "餐饮", ""),
        ("第 2 天", "09:45", "12:30", "八达岭长城", "登城、缆车", "大巴", 120, 40, "门票", "大巴 7:40 发车"),
        ("第 2 天", "12:45", "13:30", "长城脚下农家院", "午餐", "步行", 15, 80, "餐饮", ""),
        ("第 2 天", "14:20", "16:30", "明十三陵定陵", "参观地宫", "打车", 45, 60, "门票", ""),
        ("第 3 天", "09:00", "10:30", "颐和园", "游昆明湖", "地铁", 30, 30, "门票", ""),
        ("第 3 天", "10:40", "12:00", "圆明园遗址", "看大水法", "步行", 10, 10, "门票", ""),
        ("第 3 天", "12:30", "14:00", "老北京炸酱面馆", "午餐、休整", "打车", 10, 45, "餐饮", ""),
        ("第 3 天", "14:20", "16:00", "国家博物馆", "看古代中国", "打车", 40, 0, "门票", "14:40 才能到，会迟到"),
        ("第 4 天", "08:30", "09:30", "酒店", "退房、寄存行李", "步行", 0, 0, "", ""),
        ("第 4 天", "09:45", "11:30", "王府井大街", "买特产", "地铁", 15, 380, "", ""),
        ("第 4 天", "12:00", "13:00", "东来顺", "涮羊肉", "步行", 20, 120, "餐饮", ""),
        ("第 4 天", "13:30", "15:00", "前门大街", "逛老字号", "步行", 25, 150, "购物", ""),
        ("第 4 天", "15:30", "16:30", "北京南站", "候车、进站", "地铁", 30, 553, "", "G 字头回程"),
        ("第 5 天", "08:00", "08:30", "酒店餐厅", "早餐", "步行", 0, 30, "餐饮", ""),
        ("第 5 天", "09:00", "10:00", "酒店大堂", "退房", "步行", 10, 0, "其他", ""),
        ("第 5 天", "14:30", "15:30", "首都机场 T3", "值机、安检", "打车", 30, 880, "", "15:50 航班"),
    ]
    for i, r in enumerate(rows, 5):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j in (7, 8) and isinstance(v, (int, float)):
                c.number_format = "#,##0"
    for j, w in enumerate([9, 11, 11, 20, 24, 10, 10, 10, 9, 24], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(p1))

    p2 = hk.new_path(out_dir / "预算.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "预算"
    ws["A1"] = "预算（示例）：类别 + 预算金额"
    ws["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["类别", "预算金额"], 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
    for i, (cat, amt) in enumerate([("交通", 1500), ("住宿", 2000), ("餐饮", 600),
                                    ("门票", 300), ("购物", 400), ("其他", 200)], 4):
        ws.cell(i, 1, cat)
        c = ws.cell(i, 2, amt)
        c.number_format = "#,##0.00"
    ws.cell(10, 1, "合计 5,000 元；住宿已预付，实际花费里没有住宿，所以住宿那一行是 0。")
    for j, w in enumerate([12, 14], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(p2))

    p3 = hk.new_path(out_dir / "出行清单.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "行前清单"
    ws["A1"] = "行前清单（示例）：故意把紧急联系人留成未备"
    ws["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["物品/事项", "类别", "是否已备", "备注"], 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
    items = [("身份证", "证件", "已备", ""), ("电子身份证、驾照", "证件", "已备", "手机里有电子版"),
             ("旅行意外险保单", "保险", "已备", "保单号存手机"), ("酒店预订单", "其他", "已备", ""),
             ("常用药（感冒药、创可贴）", "药品", "已备", ""), ("充电宝和数据线", "电子", "已备", ""),
             ("现金 500 元", "其他", "已备", ""), ("雨伞", "其他", "未备", ""),
             ("外套（早晚温差大）", "衣物", "未备", ""), ("紧急联系人电话", "其他", "未备", "要写在纸上"),
             ("洗漱用品", "其他", "未备", "酒店有，自己看着带"), ("学生证（景区半价）", "证件", "未备", "")]
    for i, r in enumerate(items, 4):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([26, 10, 10, 24], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(p3))

    print(f"已存：{p1}（行程，5 天 20 项）")
    print(f"      {p2}（预算，6 个类别合计 5,000）")
    print(f"      {p3}（行前清单，12 项，已备 7 项）")
    print("跑完 plan 应该看到：第 2 天太满（9 小时 20 分 > 8 小时）、第 3 天 14:00+40 分钟晚于 14:20（差 20 分钟）、"
          "第 5 天空档 4 小时、购物 530 超预算 400、紧急联系人未备。")
    print(f"\n接着跑：plan {p1.name} --budget {p2.name} --checklist {p3.name}")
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
        if parse_time("09:00") != 540 or parse_time("下午3:30") != 930:
            ok = False
            print("时间解析不对，检查脚本是不是被改过")
        else:
            print("时间解析：09:00 → 09:00，下午3:30 → 15:30，正常")
    except Exception:  # noqa: BLE001
        ok = False
        print("时间解析用不了")
    print("只用 openpyxl 和标准库（decimal 做金额），不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传行程，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="lx.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("plan", help="排版行程、校验衔接和预算，出行程表、预算汇总、行前清单三份 Excel")
    c.add_argument("file", help="行程明细文件（xlsx/csv）")
    c.add_argument("--sheet", help="行程在第几张表（不给就自己找像行程表的那张）")
    c.add_argument("--budget", help="预算表文件（类别、预算金额）")
    c.add_argument("--checklist", help="行前清单文件（物品/事项、类别、是否已备）")
    c.add_argument("--available-hours", default=AVAIL_HOURS,
                   help="每天可用游玩时间，默认 8 小时，可写 7.5")
    c.add_argument("--gap-hours", default=GAP_HOURS, help="空档超过几小时提醒，默认 2")
    c.add_argument("--abroad", action="store_true", help="出国行：证件里额外要求护照和签证")
    c.add_argument("--title", help="报表抬头（默认用文件名）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="内置小例子自检：衔接、冲突、跨零点、太满、空档、超预算、清单")
    c = s.add_parser("sample", help="造示例：行程.xlsx（5 天 20 项）+ 预算.xlsx + 出行清单.xlsx")
    c.add_argument("--out", help="存到哪个目录（默认当前目录）")
    return hk.run(p, {"plan": cmd_plan, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
