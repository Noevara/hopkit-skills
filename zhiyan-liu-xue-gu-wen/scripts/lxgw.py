"""留学选校与申请时间线：读选校清单（学校、国家、专业、排名、学费、生活费、语言要求、GPA 要求、
申请截止、文书要求、是否需面试）和学生条件（GPA、语言成绩、预算、目标国家），逐校判「稳 / 冲 /
保底不建议」，算年总费用和超出预算金额，按截止日排申请时间线（文书初稿提前 60 天、推荐信 30 天、
递交 14 天、面试 7 天），标同一周超过 3 所学校截止的冲突；查截止日已过、学费或生活费为负、
学校重名、语言/GPA 要求缺失、国家与目标国家不符。
出选校表、申请时间线、汇总三份 Excel。全部在本机算，不联网、不调模型。"""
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

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("选校结果只按清单里填的分数和费用算：GPA、语言分、预算要和学校口径同档才能直接比；"
            "招生政策、学费、截止日期每年会变，递交前以学校官网和招生办的最新口径为准。")

DEFAULT_TODAY = date(2026, 12, 7)
LEAD = [("文书初稿", 60), ("推荐信", 30), ("递交", 14)]   # 截止日前多少天要完成的节点
DEFAULT_INTERVIEW_DAYS = 7                                  # 面试节点：截止日前几天
CONFLICT_PER_WEEK = 3                                       # 同一周超过几所截止算冲突

TIER_STEADY = "稳"
TIER_REACH = "冲"
TIER_NO = "保底不建议"
TIERS = (TIER_STEADY, TIER_REACH, TIER_NO)

# ---------- 表头 ----------

SCHOOL_ALIASES = {
    "school": ("学校", "院校", "学校名称", "院校名称", "大学", "校名", "申请学校", "目标院校"),
    "country": ("国家", "国别", "地区", "国家地区", "留学国家", "国家/地区"),
    "major": ("专业", "申请专业", "专业方向", "项目", "项目名称"),
    "rank": ("排名", "院校排名", "学校排名", "qs排名", "世界排名", "专业排名"),
    "tuition": ("学费万元/年", "学费", "学费万元", "年学费", "学费万", "学费（万元/年）"),
    "living": ("生活费万元/年", "生活费", "生活费万元", "年生活费", "住宿生活费", "生活费（万元/年）"),
    "lang": ("语言要求分", "语言要求", "语言分", "雅思要求", "语言成绩要求", "语言门槛"),
    "gpa": ("gpa要求", "gpa", "绩点要求", "均分要求", "gpa门槛"),
    "deadline": ("申请截止", "截止日期", "截止日", "ddl", "申请截止日", "截止", "申请截止日期"),
    "essay": ("文书要求", "文书", "申请文书", "文书材料", "材料要求"),
    "interview": ("是否需面试", "面试", "需不需要面试", "是否面试", "面试要求"),
}
SCHOOL_ORDER = ["school", "country", "major", "rank", "tuition", "living", "lang",
                "gpa", "deadline", "essay", "interview"]
COL_NAME = {"school": "学校", "country": "国家", "major": "专业", "rank": "排名",
            "tuition": "学费万元/年", "living": "生活费万元/年", "lang": "语言要求分",
            "gpa": "GPA要求", "deadline": "申请截止", "essay": "文书要求",
            "interview": "是否需面试"}

STU_ALIASES = {
    "gpa": ("gpa", "绩点", "学生gpa", "平均绩点", "均分", "本科gpa"),
    "lang": ("语言成绩", "语言分", "雅思", "托福", "语言成绩分", "英语成绩", "语言"),
    "budget": ("预算万元/年", "预算", "年预算", "预算万元", "总预算", "家庭预算", "预算（万元/年）"),
    "target": ("目标国家", "意向国家", "目标地区", "想去国家", "目标国别"),
}
STU_ORDER = ["gpa", "lang", "budget", "target"]

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)

YES = ("是", "需要", "需", "要", "y", "yes", "true", "1", "√", "对", "有")
NO = ("否", "不需要", "不用", "无", "n", "no", "false", "0", "×", "没有")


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


def detect_exact(headers, aliases, order):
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
    return found


def score_cols(cols):
    if "school" not in cols:
        return -1
    return (len(cols) + (3 if "deadline" in cols else 0) + (2 if "tuition" in cols else 0)
            + (2 if "country" in cols else 0))


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, SCHOOL_ALIASES, SCHOOL_ORDER)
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


# ---------- 数字、日期 ----------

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


def parse_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "")
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    return float(m.group()) if m else None


def parse_money(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip().replace(",", "").replace("，", "").replace("万", "").replace("元", "")
    s = re.sub(r"[^\d.\-]", "", s)
    if not s or s in ("-", ".", "-."):
        return None
    try:
        return Decimal(s)
    except InvalidOperation:
        return None


def parse_int(v):
    n = parse_num(v)
    if n is None or not float(n).is_integer():
        return None
    return int(n)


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


def q(x, p="0.01"):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(Decimal(p),
                                                                      rounding=ROUND_HALF_UP)


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def fmt_d(d):
    return "" if d is None else d.isoformat()


def fmt_num(x):
    if x is None:
        return "—"
    if isinstance(x, Decimal):
        return f"{q(x)}"
    return f"{x:g}"


# ---------- 解析 ----------

def parse_schools(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        school = str(g("school") or "").strip()
        if school.startswith(("合计", "小计", "总计", "平均")):
            continue
        if not school and not g("country") and not g("deadline"):
            continue
        rec = {
            "row": i + 1,
            "school": school,
            "country": str(g("country") or "").strip(),
            "major": str(g("major") or "").strip(),
            "rank": parse_int(g("rank")),
            "tuition": parse_money(g("tuition")),
            "living": parse_money(g("living")),
            "lang": parse_num(g("lang")),
            "gpa": parse_num(g("gpa")),
            "deadline": parse_date(g("deadline")),
            "essay": str(g("essay") or "").strip(),
            "interview": parse_yes_no(g("interview")),
            "raw_deadline": str(g("deadline") or "").strip(),
            "raw_tuition": str(g("tuition") or "").strip(),
            "raw_living": str(g("living") or "").strip(),
        }
        out.append(rec)
    return out


def parse_student(rows):
    """两种写法都认：表头 + 一行值；或者一格标签、右边一格值。"""
    for i, r in enumerate(rows[:15]):
        cols = detect_exact(r, STU_ALIASES, STU_ORDER)
        if len(cols) >= 2 and "budget" in cols:
            for j in range(i + 1, min(i + 6, len(rows))):
                vals, any_ok = {}, False
                for role, ci in cols.items():
                    v = rows[j][ci] if ci < len(rows[j]) else None
                    if v is not None and str(v).strip():
                        vals[role] = v
                        any_ok = True
                if any_ok:
                    return vals
    vals = {}
    for i, r in enumerate(rows):
        for j, cell in enumerate(r):
            k = norm(cell)
            if not k:
                continue
            role = next((x for x in STU_ORDER if k in STU_ALIASES[x]), None)
            if role is None or role in vals:
                continue
            v = None
            for jj in range(j + 1, len(r)):
                if r[jj] is not None and str(r[jj]).strip():
                    v = r[jj]
                    break
            if v is None and i + 1 < len(rows) and j < len(rows[i + 1]):
                v = rows[i + 1][j]
            if v is not None and str(v).strip():
                vals[role] = v
    return vals


def build_stu(vals, fname, sheet):
    gpa = parse_num(vals.get("gpa"))
    lang = parse_num(vals.get("lang"))
    budget = parse_money(vals.get("budget"))
    target = str(vals.get("target") or "").strip()
    miss = []
    if gpa is None:
        miss.append("GPA")
    if lang is None:
        miss.append("语言成绩")
    if budget is None:
        miss.append("预算")
    if miss:
        raise hk.UserError(f"学生条件（{fname} 工作表「{sheet}」）里缺 {'、'.join(miss)}："
                           "表头写「GPA、语言成绩、预算万元/年、目标国家」，下面一行填数")
    return {"gpa": gpa, "lang": lang, "budget": budget, "target": target,
            "src": f"{fname}（工作表「{sheet}」）"}


# ---------- 计算 ----------

def analyze(rows, stu, today, interview_days):
    recs = []
    problems = []

    def add(lv, who, row, what, fix):
        problems.append({"lv": lv, "who": who or "学校", "row": row, "what": what, "fix": fix})

    for r in rows:
        e = dict(r)
        e["status"] = set()
        e["total"] = None
        e["over_budget"] = None
        e["gpa_ok"] = None
        e["lang_ok"] = None
        e["budget_ok"] = None
        e["gaps"] = []
        e["tier"] = None
        e["days_left"] = None
        e["conflict"] = False

        if not e["school"]:
            add("✘", "", e["row"], "缺学校名称", "补上学校名；重名和判定都靠它")

        # 费用
        if e["tuition"] is None:
            add("✘", e["school"], e["row"],
                f"学费为空或认不出：{e['raw_tuition'] or '（空）'}",
                "填每年学费，单位万元；免学费写 0")
        elif e["tuition"] < 0:
            add("✘", e["school"], e["row"], f"学费是 {e['tuition']}，不能为负",
                "填正数或 0；退费和奖学金别写成负学费")
        if e["living"] is None:
            add("✘", e["school"], e["row"],
                f"生活费为空或认不出：{e['raw_living'] or '（空）'}",
                "填每年生活费（含住宿），单位万元")
        elif e["living"] < 0:
            add("✘", e["school"], e["row"], f"生活费是 {e['living']}，不能为负",
                "填正数或 0")

        if e["tuition"] is not None and e["living"] is not None \
                and e["tuition"] >= 0 and e["living"] >= 0:
            e["total"] = q(e["tuition"] + e["living"])
            e["over_budget"] = q(max(Decimal("0"), e["total"] - stu["budget"]))
            e["budget_ok"] = e["total"] <= stu["budget"]
            if not e["budget_ok"]:
                e["gaps"].append("预算")

        # 条件
        if e["gpa"] is None:
            add("⚠", e["school"], e["row"], "缺 GPA 要求，按不设门槛算",
                "补上学校要求的最低 GPA；没有就写 0")
            e["gpa_ok"] = True
        else:
            e["gpa_ok"] = stu["gpa"] >= e["gpa"]
            if not e["gpa_ok"]:
                e["gaps"].append("GPA")
        if e["lang"] is None:
            add("⚠", e["school"], e["row"], "缺语言要求分，按不设门槛算",
                "补上语言分数线（雅思/托福要和学生的分同一种）")
            e["lang_ok"] = True
        else:
            e["lang_ok"] = stu["lang"] >= e["lang"]
            if not e["lang_ok"]:
                e["gaps"].append("语言")

        n_gap = len(e["gaps"])
        if e["budget_ok"] is None:
            e["tier"] = None
        elif n_gap == 0:
            e["tier"] = TIER_STEADY
        elif n_gap == 1:
            e["tier"] = TIER_REACH
        else:
            e["tier"] = TIER_NO

        # 截止日
        if e["deadline"] is None:
            add("✘", e["school"], e["row"],
                f"申请截止日为空或认不出：{e['raw_deadline'] or '（空）'}",
                "写 2027-01-15、2027/1/15、2027年1月15日 或 Excel 日期")
        else:
            e["days_left"] = (e["deadline"] - today).days
            if e["days_left"] < 0:
                add("✘", e["school"], e["row"],
                    f"申请截止 {e['deadline'].isoformat()} 已过（基准日 {today.isoformat()}，"
                    f"过了 {-e['days_left']} 天）",
                    "改成本轮还没截止的日期，或者把这所学校标成下一轮；--today 可改基准日")
            elif e["days_left"] <= 14:
                add("⚠", e["school"], e["row"],
                    f"离截止只剩 {e['days_left']} 天（{e['deadline'].isoformat()}）",
                    "递交节点已经压线，材料齐没齐先确认；来不及就换下一轮")

        # 国家
        if stu["target"] and e["country"] and norm(e["country"]) != norm(stu["target"]) \
                and stu["target"] not in e["country"] and e["country"] not in stu["target"]:
            add("·", e["school"], e["row"],
                f"国家是「{e['country']}」，和目标国家「{stu['target']}」不一致",
                "确认是不是也在考虑这个国家；不一致不影响算分，但签证、语言考试不一样")

        if e["interview"] is None:
            add("·", e["school"], e["row"], "是否需面试没填，按不需要算",
                "填 是 / 否；要面试的学校时间线里会多一个面试节点")
            e["interview"] = False
        if not e["essay"]:
            add("·", e["school"], e["row"], "文书要求没填",
                "写清 PS/ESSAY 篇数、要不要推荐信；倒排文书初稿要用到")
        if e["rank"] is None:
            add("·", e["school"], e["row"], "排名没填", "填 QS 或专业排名；只影响看，不影响判定")

        recs.append(e)

    # 学校重名
    seen = {}
    for e in recs:
        key = norm(e["school"])
        if not key:
            continue
        if key in seen:
            first = seen[key]
            e["status"].add("重名")
            add("⚠", e["school"], e["row"],
                f"与第 {first['row']} 行学校重名（{e['school']}）",
                "同一学校不同专业是正常的，在专业列写清；同一个项目录两遍就删掉一条，"
                "否则时间线和按校统计会重复算")
        else:
            seen[key] = e

    # 同一周截止超过 N 所 → 冲突
    weeks = {}
    for e in recs:
        if e["deadline"] is None:
            continue
        key = e["deadline"].isocalendar()[:2]
        weeks.setdefault(key, []).append(e)
    for (wy, wk), es in weeks.items():
        if len(es) > CONFLICT_PER_WEEK:
            for e in es:
                e["conflict"] = True
            e["status"].add("时间冲突")
            add("⚠", es[-1]["school"], es[-1]["row"],
                f"{wy} 年第 {wk} 周有 {len(es)} 所学校截止（超过 {CONFLICT_PER_WEEK} 所）",
                "同一周要交的材料提前两周备齐；时间实在排不开，挑两所错开一轮申请")

    if not any(e["conflict"] for e in recs):
        for e in recs:
            e["status"].discard("时间冲突")

    for e in recs:
        if not e["status"]:
            e["status"].add("正常")

    # 时间线
    nodes = list(LEAD) + [("面试", interview_days), ("申请截止", 0)]
    timeline = []
    for e in recs:
        if e["deadline"] is None:
            continue
        for name, lead in nodes:
            if name == "面试" and not e["interview"]:
                continue
            d = e["deadline"] - timedelta(days=lead)
            timeline.append({
                "date": d, "school": e["school"], "country": e["country"],
                "node": name, "lead": lead, "deadline": e["deadline"],
                "tier": e["tier"], "conflict": e["conflict"],
                "state": "已过" if d < today else ("今天" if d == today else "待办"),
                "row": e["row"],
            })
    timeline.sort(key=lambda x: (x["date"], x["school"], -x["lead"]))

    # 汇总
    valid = [e for e in recs if e["tier"] is not None]
    by_country = {}
    for e in recs:
        k = e["country"] or "未填国家"
        s = by_country.setdefault(k, {"n": 0, **{t: 0 for t in TIERS}, "totals": [], "over": 0})
        s["n"] += 1
        if e["tier"]:
            s[e["tier"]] += 1
        if e["total"] is not None:
            s["totals"].append(e["total"])
        if e["over_budget"] and e["over_budget"] > 0:
            s["over"] += 1
    by_tier = {}
    for t in TIERS:
        es = [e for e in recs if e["tier"] == t]
        by_tier[t] = {
            "n": len(es),
            "schools": [e["school"] for e in es if e["school"]],
            "avg_total": (sum((e["total"] for e in es if e["total"] is not None), Decimal("0"))
                          / Decimal(len([e for e in es if e["total"] is not None])))
            if any(e["total"] is not None for e in es) else None,
            "avg_over": (sum((e["over_budget"] for e in es if e["over_budget"] is not None), Decimal("0"))
                         / Decimal(len([e for e in es if e["over_budget"] is not None])))
            if any(e["over_budget"] is not None for e in es) else None,
        }

    dl = [e["deadline"] for e in recs if e["deadline"] is not None]
    totals = {
        "n": len(recs),
        "tier_n": {t: sum(1 for e in recs if e["tier"] == t) for t in TIERS},
        "past": sum(1 for e in recs if e["deadline"] is not None and e["days_left"] < 0),
        "conflict_school": sum(1 for e in recs if e["conflict"]),
        "conflict_week": sum(1 for v in weeks.values() if len(v) > CONFLICT_PER_WEEK),
        "earliest": min(dl) if dl else None,
        "latest": max(dl) if dl else None,
        "min_total": min((e["total"] for e in valid if e["total"] is not None), default=None),
        "max_total": max((e["total"] for e in valid if e["total"] is not None), default=None),
        "nodes": len(timeline),
        "lvs": {lv: sum(1 for p in problems if p["lv"] == lv) for lv in ("✘", "⚠", "·")},
    }

    order = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: (order[p["lv"]], p["row"] or 0))

    rank = {TIER_STEADY: 0, TIER_REACH: 1, TIER_NO: 2}
    recs.sort(key=lambda e: (rank.get(e["tier"], 9), e["deadline"] or date(2100, 1, 1), e["row"]))

    return {"rows": recs, "problems": problems, "timeline": timeline,
            "by_country": by_country, "by_tier": by_tier, "totals": totals}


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


def build_choice(out, res, stu, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    S = _styles()
    Font = S["Font"]

    head = ["序号", "学校", "国家", "专业", "排名", "GPA要求", "学生GPA", "GPA达标",
            "语言要求分", "学生语言", "语言达标", "学费（万元/年）", "生活费（万元/年）",
            "年总费用", "预算（万元/年）", "预算够", "超出预算", "差几项", "档位",
            "申请截止", "距截止（天）", "文书要求", "是否需面试", "时间冲突", "状态"]
    wb = Workbook()
    ws = wb.active
    ws.title = "选校表"
    t = res["totals"]
    ws.append([f"选校判定（{t['n']} 所；稳 {t['tier_n'][TIER_STEADY]}、冲 {t['tier_n'][TIER_REACH]}、"
               f"保底不建议 {t['tier_n'][TIER_NO]}；学生 GPA {stu['gpa']:g}、"
               f"语言 {stu['lang']:g}、预算 {money(stu['budget'])} 万元/年）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _head(ws, 3, head, S["head_fill"], S["box"], S["center"])
    r0 = 4
    for i, e in enumerate(res["rows"], 1):
        ws.append([
            i, e["school"], e["country"], e["major"], e["rank"],
            e["gpa"], stu["gpa"], "是" if e["gpa_ok"] else ("否" if e["gpa_ok"] is False else ""),
            e["lang"], stu["lang"], "是" if e["lang_ok"] else ("否" if e["lang_ok"] is False else ""),
            float(e["tuition"]) if e["tuition"] is not None else None,
            float(e["living"]) if e["living"] is not None else None,
            float(e["total"]) if e["total"] is not None else None,
            float(stu["budget"]),
            "是" if e["budget_ok"] else ("否" if e["budget_ok"] is False else ""),
            float(e["over_budget"]) if e["over_budget"] is not None else None,
            len(e["gaps"]) if e["tier"] else None, e["tier"] or "—",
            fmt_d(e["deadline"]), e["days_left"],
            e["essay"], "是" if e["interview"] else "否",
            "是" if e["conflict"] else "",
            "、".join(sorted(e["status"])),
        ])
        r = r0 + i - 1
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = S["box"]
        for j in (12, 13, 14, 15, 17):
            ws.cell(r, j).number_format = "#,##0.00"
        if "✘" in _lv_of(e, res):
            fill = S["red"]
        elif e["conflict"]:
            fill = S["yellow"]
        elif e["tier"] == TIER_STEADY:
            fill = S["green"]
        else:
            fill = None
        if fill:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = fill
        c = ws.cell(r, 19)
        if e["tier"] == TIER_STEADY:
            c.font = Font(bold=True, color="006100")
        elif e["tier"] == TIER_REACH:
            c.font = Font(bold=True, color="9C6500")
        elif e["tier"] == TIER_NO:
            c.font = Font(bold=True, color="9C0006")
    tot = r0 + len(res["rows"])
    ws.cell(tot, 1, "合计").font = Font(bold=True)
    ws.cell(tot, 2, f"{t['n']} 所").font = Font(bold=True)
    ws.cell(tot, 18, f"稳 {t['tier_n'][TIER_STEADY]} / 冲 {t['tier_n'][TIER_REACH]} / "
                     f"保底不建议 {t['tier_n'][TIER_NO]}").font = Font(bold=True)
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).fill = S["green"]
        ws.cell(tot, j).border = S["box"]
    for j, w in enumerate([6, 20, 9, 16, 7, 9, 9, 8, 11, 9, 8, 14, 15, 10, 14, 8, 10,
                           7, 12, 11, 11, 22, 10, 9, 14], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("口径说明")
    ws2["A1"] = "这份选校表怎么算的"
    ws2["A1"].font = Font(bold=True, size=12)
    notes = [
        ("年总费用", "学费 + 生活费，单位万元/年；只算这两项，机票、保险、签证另算"),
        ("超出预算", "年总费用 − 预算，不够就是 0；预算够 = 年总费用 ≤ 预算"),
        ("GPA 达标", "学生 GPA ≥ 学校要求；要求缺失按不设门槛算，并标 ⚠"),
        ("语言达标", "学生语言分 ≥ 学校要求分；两边必须是同一套分数（都雅思或都托福）"),
        ("差几项", "GPA、语言、预算三项里不达标的个数"),
        ("档位", "差 0 项 = 稳；差 1 项 = 冲；差 2 项及以上 = 保底不建议"),
        ("距截止", "申请截止 − 基准日（默认 2026-12-07，--today 可改）；负数 = 已经截止"),
        ("时间冲突", f"同一 ISO 周有超过 {CONFLICT_PER_WEEK} 所学校截止，这一周的材料挤在一起"),
        ("文书要求", "只抄表里写的；PS、ESSAY 篇数和推荐信以学校官网为准"),
        ("口径", "序号按档位、截止日排序；异常清单里的行号是原表里的行号，不是这个序号"),
        ("提醒", "招生政策、学费、截止日每年会变，递交前以学校官网和招生办的最新口径为准"),
    ]
    for i, (k, v) in enumerate(notes, 3):
        ws2.cell(i, 1, k).font = Font(bold=True)
        ws2.cell(i, 2, v)
        ws2.cell(i, 1).border = S["box"]
        ws2.cell(i, 2).border = S["box"]
        ws2.cell(i, 2).alignment = S["wrap"]
    ws2.column_dimensions["A"].width = 14
    ws2.column_dimensions["B"].width = 80
    wb.save(str(out))
    return len(res["rows"])


def _lv_of(e, res):
    return {p["lv"] for p in res["problems"] if p["row"] == e["row"]}


def build_timeline(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    S = _styles()
    Font = S["Font"]
    tl = res["timeline"]

    head = ["序号", "日期", "星期", "学校", "国家", "节点", "提前（天）", "申请截止",
            "档位", "截止周冲突", "状态", "要做什么"]
    task = {
        "文书初稿": "PS / ESSAY 出第一版，先定结构和素材，别急着润色",
        "推荐信": "和推荐人确认，把简历、成绩单、申请方向发过去",
        "递交": "材料上传、推荐信提交、申请费缴纳，留一天处理系统问题",
        "面试": "确认面试形式和时间，准备项目、职业规划两段自我介绍",
        "申请截止": "学校截止日；以学校官网时间为准，注意时区",
    }
    wb = Workbook()
    ws = wb.active
    ws.title = "申请时间线"
    t = res["totals"]
    ws.append([f"申请时间线（{t['nodes']} 个节点；冲突周 {t['conflict_week']} 个，"
               f"涉及 {t['conflict_school']} 所学校）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _head(ws, 3, head, S["head_fill"], S["box"], S["center"])
    r0 = 4
    for i, n in enumerate(tl, 1):
        ws.append([
            i, n["date"].isoformat(), "一二三四五六日"[n["date"].weekday()],
            n["school"], n["country"], n["node"], n["lead"],
            n["deadline"].isoformat(), n["tier"] or "—",
            "是" if n["conflict"] else "", n["state"],
            task.get(n["node"], ""),
        ])
        r = r0 + i - 1
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = S["box"]
        if n["state"] == "已过":
            fill = S["red"]
        elif n["conflict"]:
            fill = S["yellow"]
        elif n["node"] == "申请截止":
            fill = S["blue"]
        else:
            fill = None
        if fill:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = fill
    for j, w in enumerate([6, 11, 6, 20, 9, 10, 10, 11, 12, 9, 8, 44], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "D4"

    ws2 = wb.create_sheet("节点说明")
    ws2["A1"] = "时间线怎么倒推的"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        ("文书初稿", f"申请截止前 {LEAD[0][1]} 天：留出改稿时间，先定结构再润色"),
        ("推荐信", f"申请截止前 {LEAD[1][1]} 天：推荐人需要时间，越早开口越好"),
        ("递交", f"申请截止前 {LEAD[2][1]} 天：不要压截止日，系统拥堵、材料打不开都来不及"),
        ("面试", "申请截止前若干天（--interview-days，默认 7）；只有「是否需面试」= 是的学校才有"),
        ("申请截止", "学校官网的截止日；时区按学校所在地算"),
        ("截止周冲突", f"这所学校的截止日落在同一 ISO 周超过 {CONFLICT_PER_WEEK} 所截止的那一周，标黄"),
        ("已过", "节点日期早于基准日（--today，默认 2026-12-07），标红；已经赶不上的先处理"),
    ]
    for i, (k, v) in enumerate(lines, 3):
        ws2.cell(i, 1, k).font = Font(bold=True)
        ws2.cell(i, 2, v)
        ws2.cell(i, 1).border = S["box"]
        ws2.cell(i, 2).border = S["box"]
        ws2.cell(i, 2).alignment = S["wrap"]
    ws2.column_dimensions["A"].width = 12
    ws2.column_dimensions["B"].width = 80
    wb.save(str(out))
    return len(tl)


def build_summary(out, res, stu, meta):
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
        ("选校数量", t["n"], "表里的学校行数"),
        ("稳", t["tier_n"][TIER_STEADY], "GPA、语言、预算三项全达标"),
        ("冲", t["tier_n"][TIER_REACH], "差一项：还有机会，补分或补钱"),
        ("保底不建议", t["tier_n"][TIER_NO], "差两项及以上：先别花精力"),
        ("学生 GPA", stu["gpa"], "来自学生条件表"),
        ("学生语言分", stu["lang"], "来自学生条件表（和学校要求同一套分）"),
        ("预算（万元/年）", float(stu["budget"]), "来自学生条件表"),
        ("目标国家", stu["target"] or "未填", "来自学生条件表"),
        ("已过截止", t["past"], "申请截止早于基准日"),
        ("时间冲突周", t["conflict_week"], f"同一周超过 {CONFLICT_PER_WEEK} 所学校截止"),
        ("涉及学校", t["conflict_school"], "被算进冲突周的学校"),
        ("最早截止", t["earliest"].isoformat() if t["earliest"] else "—", "所有学校里的最早截止日"),
        ("最晚截止", t["latest"].isoformat() if t["latest"] else "—", "所有学校里的最晚截止日"),
        ("最低年总费用", float(t["min_total"]) if t["min_total"] is not None else None, "万元/年"),
        ("最高年总费用", float(t["max_total"]) if t["max_total"] is not None else None, "万元/年"),
        ("时间线节点", t["nodes"], "逐校逐节点展开后的行数"),
        ("问题 ✘", t["lvs"]["✘"], "必须改：截止已过、费用为负或缺失"),
        ("问题 ⚠", t["lvs"]["⚠"], "留意：要求缺失、重名、冲突、压线"),
        ("问题 ·", t["lvs"]["·"], "看一眼：国家不符、面试和文书没填"),
    ]
    for i, (k, v, note) in enumerate(overview, 2):
        ws.cell(i, 1, k).border = S["box"]
        c = ws.cell(i, 2, v)
        c.border = S["box"]
        if isinstance(v, float):
            c.number_format = "#,##0.00"
        ws.cell(i, 3, note).border = S["box"]
        ws.cell(i, 1).font = Font(bold=(k in ("选校数量", "稳", "冲", "保底不建议")))
    for j, w in enumerate([20, 12, 44], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("按国家")
    head = ["国家", "学校数", "稳", "冲", "保底不建议", "平均年总费用", "最低", "最高", "超预算学校"]
    ws2.append(head)
    _head(ws2, 1, head, S["head_fill"], S["box"], S["center"])
    items = sorted(res["by_country"].items(), key=lambda kv: (-kv[1]["n"], kv[0]))
    for i, (k, v) in enumerate(items, 2):
        tot = v["totals"]
        row = [k, v["n"], v[TIER_STEADY], v[TIER_REACH], v[TIER_NO],
               float(q(sum(tot, Decimal("0")) / Decimal(len(tot)))) if tot else None,
               float(min(tot)) if tot else None, float(max(tot)) if tot else None, v["over"]]
        for j, val in enumerate(row, 1):
            c = ws2.cell(i, j, val)
            c.border = S["box"]
            if j in (6, 7, 8):
                c.number_format = "#,##0.00"
    tr = len(items) + 2
    ws2.cell(tr, 1, "合计").font = Font(bold=True)
    ws2.cell(tr, 2, t["n"]).font = Font(bold=True)
    ws2.cell(tr, 3, t["tier_n"][TIER_STEADY]).font = Font(bold=True)
    ws2.cell(tr, 4, t["tier_n"][TIER_REACH]).font = Font(bold=True)
    ws2.cell(tr, 5, t["tier_n"][TIER_NO]).font = Font(bold=True)
    for j in range(1, len(head) + 1):
        ws2.cell(tr, j).fill = S["green"]
        ws2.cell(tr, j).border = S["box"]
    for j, w in enumerate([14, 9, 8, 8, 12, 14, 11, 11, 12], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("按档位")
    head3 = ["档位", "学校数", "平均年总费用", "平均超出预算", "学校"]
    ws3.append(head3)
    _head(ws3, 1, head3, S["head_fill"], S["box"], S["center"])
    for i, tier in enumerate(TIERS, 2):
        v = res["by_tier"][tier]
        ws3.cell(i, 1, tier).border = S["box"]
        ws3.cell(i, 2, v["n"]).border = S["box"]
        c = ws3.cell(i, 3, float(q(v["avg_total"])) if v["avg_total"] is not None else None)
        c.border = S["box"]
        c.number_format = "#,##0.00"
        c = ws3.cell(i, 4, float(q(v["avg_over"])) if v["avg_over"] is not None else None)
        c.border = S["box"]
        c.number_format = "#,##0.00"
        c = ws3.cell(i, 5, "、".join(v["schools"]) or "—")
        c.border = S["box"]
        c.alignment = S["wrap"]
        fill = S["green"] if tier == TIER_STEADY else (S["yellow"] if tier == TIER_REACH else S["red"])
        ws3.cell(i, 1).fill = fill
    ws3.column_dimensions["A"].width = 14
    ws3.column_dimensions["B"].width = 9
    ws3.column_dimensions["C"].width = 15
    ws3.column_dimensions["D"].width = 15
    ws3.column_dimensions["E"].width = 76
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
    for j, w in enumerate([6, 7, 14, 48, 58], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("统计")
    ws2.append(["级别", "条数", "说明"])
    _head(ws2, 1, ["级别", "条数", "说明"], S["head_fill"], S["box"], S["center"])
    lv_desc = {"✘": "必须改：截止已过、费用缺失或为负",
               "⚠": "留意：要求缺失、重名、同周冲突、压线",
               "·": "看一眼：国家不符、面试和文书没填"}
    for i, lv in enumerate(("✘", "⚠", "·"), 2):
        ws2.cell(i, 1, lv).border = S["box"]
        ws2.cell(i, 2, res["totals"]["lvs"][lv]).border = S["box"]
        ws2.cell(i, 3, lv_desc[lv]).border = S["box"]
    ws2.cell(5, 1, "合计").font = Font(bold=True)
    ws2.cell(5, 2, len(res["problems"])).font = Font(bold=True)
    ws2.column_dimensions["A"].width = 8
    ws2.column_dimensions["B"].width = 8
    ws2.column_dimensions["C"].width = 48
    wb.save(str(out))
    return len(res["problems"])


def build_console(res, stu):
    t = res["totals"]
    print(f"选校 {t['n']} 所；稳 {t['tier_n'][TIER_STEADY]}、冲 {t['tier_n'][TIER_REACH]}、"
          f"保底不建议 {t['tier_n'][TIER_NO]}；已过截止 {t['past']} 所，"
          f"同周冲突 {t['conflict_week']} 周（{t['conflict_school']} 所）")
    if t["earliest"] and t["latest"]:
        print(f"截止日 {t['earliest'].isoformat()} ~ {t['latest'].isoformat()}；"
              f"年总费用 {money(t['min_total'])} ~ {money(t['max_total'])} 万元/年"
              f"（预算 {money(stu['budget'])}）")

    print("\n一、按档位")
    rows = []
    for tier in TIERS:
        v = res["by_tier"][tier]
        rows.append([tier, v["n"],
                     "、".join(v["schools"][:6]) + ("…" if len(v["schools"]) > 6 else "")
                     if v["schools"] else "—"])
    print_table(["档位", "所数", "学校"], rows)

    print("\n二、接下来的申请节点（前 10 条）")
    rows = []
    up = [n for n in res["timeline"] if n["state"] != "已过"] or res["timeline"]
    for n in up[:10]:
        rows.append([n["date"].isoformat(), n["school"], n["node"], n["state"],
                     "冲突" if n["conflict"] else ""])
    if rows:
        print_table(["日期", "学校", "节点", "状态", "截止周"], rows)
    else:
        print("  没有能排出来的节点：先补申请截止日。")

    print(f"\n三、数据检查：✘ {t['lvs']['✘']} 条，⚠ {t['lvs']['⚠']} 条，· {t['lvs']['·']} 条")
    for p in res["problems"][:8]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where}　{p['what']}")
    if len(res["problems"]) > 8:
        print(f"  （还有 {len(res['problems']) - len(res['problems'][:8])} 条，见「异常清单」）")
    if not res["problems"]:
        print("  没发现问题。")


# ---------- 命令 ----------

def load_schools(a):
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
            raise hk.UserError("没找到选校清单：表头里要有「学校」，最好再有「申请截止」「学费」")
        name, rows = best[1]
    hrow, cols, sc = find_header(rows)
    if hrow is None or sc < 0:
        raise hk.UserError(f"「{name}」里没找到选校表头：至少要有「学校」一列；"
                           "表头放在前几行，别合并单元格")
    return f, name, rows, hrow, cols


def load_student(a, school_f):
    if a.student:
        f = hk.need_file(a.student, ".xlsx", ".xlsm", ".csv")
        sheets = open_book(f, a.student_sheet)
        best = None
        for name, rows in sheets:
            vals = parse_student(rows)
            if best is None or len(vals) > len(best[1]):
                best = (name, vals)
        if best is None or len(best[1]) < 3:
            raise hk.UserError("学生条件表里没认出 GPA / 语言成绩 / 预算：表头写"
                               "「GPA、语言成绩、预算万元/年、目标国家」，下面一行填数")
        return build_stu(best[1], f.name, best[0])

    for name, rows in open_book(school_f, None):
        if a.sheet and norm(name) == norm(a.sheet):
            continue
        vals = parse_student(rows)
        if len(vals) >= 3:
            return build_stu(vals, school_f.name, name)

    sib = school_f.parent / "学生条件.xlsx"
    if sib.is_file():
        for name, rows in open_book(sib, None):
            vals = parse_student(rows)
            if len(vals) >= 3:
                print(f"（没指定 --student，用了同目录的 {sib.name} 工作表「{name}」）")
                return build_stu(vals, sib.name, name)

    raise hk.UserError("没找到学生条件：用 --student 学生条件.xlsx 指定，"
                       "或者把「学生条件」表放进同一个 Excel")


def opts(a):
    today = parse_date(a.today)
    if today is None:
        raise hk.UserError(f"--today 要写日期（比如 2026-12-07 或 2026/12/7）：{a.today}")
    try:
        days = int(a.interview_days)
    except (TypeError, ValueError):
        raise hk.UserError(f"--interview-days 要写整数天数（比如 7）：{a.interview_days}")
    if days < 0:
        raise hk.UserError("--interview-days 不能为负")
    return today, days


def cmd_plan(a):
    today, interview_days = opts(a)
    f, sheet, rows, hrow, cols = load_schools(a)
    schools = parse_schools(rows, hrow, cols)
    if not schools:
        raise hk.UserError(f"「{sheet}」里只有表头，没有学校；先跑 sample 看看表该怎么填")
    stu = load_student(a, f)
    res = analyze(schools, stu, today, interview_days)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "选校表.xlsx")
    x2 = hk.new_path(out_dir / "申请时间线.xlsx")
    x3 = hk.new_path(out_dir / "汇总.xlsx")
    meta = {"note": (f"数据来源：{f.name}（工作表「{sheet}」）+ {stu['src']}；"
                     f"基准日 {today.isoformat()}；招生政策、学费、截止日以学校官网为准。")}
    build_choice(x1, res, stu, meta)
    build_timeline(x2, res, meta)
    build_summary(x3, res, stu, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(COL_NAME[r] for r in SCHOOL_ORDER if r in cols))
    print(f"学生条件：{stu['src']}；GPA {stu['gpa']:g}、语言 {stu['lang']:g}、"
          f"预算 {money(stu['budget'])} 万元/年、目标国家 {stu['target'] or '未填'}")
    build_console(res, stu)
    print("\n已生成：")
    print(f"  {x1}")
    print("    选校表（逐校判定、费用、差距）+ 口径说明")
    print(f"  {x2}")
    print("    申请时间线（按日期排序，标已过和同周冲突）+ 节点说明")
    print(f"  {x3}")
    print("    总览 + 按国家 + 按档位")
    print("\n改过清单之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    """不带文件：内置小例子自检；带文件：给这张选校表做体检，并出异常清单"""
    if not a.file:
        return self_check()
    today, interview_days = opts(a)
    f, sheet, rows, hrow, cols = load_schools(a)
    schools = parse_schools(rows, hrow, cols)
    if not schools:
        raise hk.UserError(f"「{sheet}」里只有表头，没有学校；先跑 sample 看看表该怎么填")
    stu = load_student(a, f)
    res = analyze(schools, stu, today, interview_days)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x = hk.new_path(out_dir / "异常清单.xlsx")
    meta = {"note": f"数据来源：{f.name}（工作表「{sheet}」）；基准日 {today.isoformat()}。"}
    build_issues(x, res, meta)

    t = res["totals"]
    print(f"体检：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(COL_NAME[r] for r in SCHOOL_ORDER if r in cols))
    print(f"选校 {t['n']} 所；稳 {t['tier_n'][TIER_STEADY]}、冲 {t['tier_n'][TIER_REACH]}、"
          f"保底不建议 {t['tier_n'][TIER_NO]}；问题 ✘ {t['lvs']['✘']}、"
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
            print(f"\n先改 {len(need)} 条 ✘ 的，改完重跑 plan 出表。")
        else:
            print("\n没有 ✘ 的硬伤；⚠ 的按学校官网再核一遍。")
    print(f"\n已生成：{x}（异常清单 + 统计）")
    return 0


def self_check():
    """内置小例子自检：判定、年总费用、超出预算、差距、时间线、冲突算得对不对"""
    print("内置例子自检（留学选校与申请时间线）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    D = date(2026, 12, 7)
    stu = {"gpa": 3.6, "lang": 6.5, "budget": Decimal("45"), "target": "英国",
           "src": "内置"}

    def S(row, school, tuition, living, gpa, lang, deadline, country="英国",
          essay="1 篇 PS", interview=False, rank=10, major="计算机"):
        return {"row": row, "school": school, "country": country, "major": major,
                "rank": rank, "tuition": Decimal(str(tuition)),
                "living": Decimal(str(living)), "lang": lang, "gpa": gpa,
                "deadline": deadline, "essay": essay, "interview": interview,
                "raw_deadline": "", "raw_tuition": "", "raw_living": ""}

    print("\n例子 1：稳 / 冲 / 保底不建议 三档")
    rows = [
        S(4, "A 校", 20, 12, 3.5, 6.5, date(2027, 1, 10)),   # 32 万，全达标 → 稳
        S(5, "B 校", 24, 14, 3.8, 6.5, date(2027, 2, 10)),   # 38 万，GPA 不够 → 冲
        S(6, "C 校", 30, 15, 3.5, 7.0, date(2027, 3, 10)),   # 45 万，语言不够 → 冲
        S(7, "D 校", 34, 13, 3.8, 7.0, date(2027, 3, 20)),   # 47 万，语言 + GPA + 预算 → 保底
    ]
    res = analyze(rows, stu, D, 7)
    by = {e["school"]: e for e in res["rows"]}
    ok(by["A 校"]["tier"] == TIER_STEADY, f"A 校 全达标 → {by['A 校']['tier']}（应 稳）")
    ok(by["B 校"]["tier"] == TIER_REACH, f"B 校 差 GPA → {by['B 校']['tier']}（应 冲）")
    ok(by["C 校"]["tier"] == TIER_REACH, f"C 校 差语言 → {by['C 校']['tier']}（应 冲）")
    ok(by["D 校"]["tier"] == TIER_NO, f"D 校 差两项以上 → {by['D 校']['tier']}（应 保底不建议）")
    ok(by["A 校"]["total"] == Decimal("32.00"),
       f"A 校 年总费用 = 20 + 12 = {by['A 校']['total']}（应 32.00）")
    ok(by["D 校"]["total"] == Decimal("47.00"),
       f"D 校 年总费用 = 34 + 13 = {by['D 校']['total']}（应 47.00）")
    ok(by["D 校"]["over_budget"] == Decimal("2.00"),
       f"D 校 超出预算 = 47 − 45 = {by['D 校']['over_budget']}（应 2.00）")
    ok(by["A 校"]["over_budget"] == Decimal("0.00"), "A 校 没超预算，超出 0.00")
    ok(res["totals"]["tier_n"][TIER_STEADY] == 1 and res["totals"]["tier_n"][TIER_REACH] == 2
       and res["totals"]["tier_n"][TIER_NO] == 1, "档位计数 稳 1 / 冲 2 / 保底 1")

    print("\n例子 2：截止日已过、条件缺失")
    r2 = analyze([
        S(4, "P 校", 20, 12, 3.0, 6.0, date(2026, 11, 30)),   # 已过
        S(5, "Q 校", 20, 12, None, 6.0, date(2027, 5, 1)),    # GPA 要求缺
        S(6, "R 校", 20, 12, 3.0, None, date(2027, 5, 2)),    # 语言要求缺
    ], stu, D, 7)
    ok(any(p["lv"] == "✘" and "已过" in p["what"] and p["row"] == 4 for p in r2["problems"]),
       "2026-11-30 截止 → ✘ 已过（第 4 行）")
    ok(any(p["lv"] == "⚠" and "缺 GPA 要求" in p["what"] for p in r2["problems"]),
       "GPA 要求空 → ⚠ 按不设门槛算")
    ok(any(p["lv"] == "⚠" and "缺语言要求分" in p["what"] for p in r2["problems"]),
       "语言要求空 → ⚠ 按不设门槛算")
    ok({e["school"]: e["tier"] for e in r2["rows"]}["Q 校"] == TIER_STEADY,
       "Q 校 GPA 要求缺失按不设门槛 → 稳")

    print("\n例子 3：学费为负、学校重名")
    r3 = analyze([
        S(4, "T 校", -20, 12, 3.0, 6.0, date(2027, 5, 1)),
        S(5, "U 校", 20, 12, 3.0, 6.0, date(2027, 5, 2)),
        S(6, "U 校", 22, 12, 3.0, 6.0, date(2027, 5, 3)),
    ], stu, D, 7)
    ok(any(p["lv"] == "✘" and "学费是 -20" in p["what"] for p in r3["problems"]),
       "学费 −20 → ✘")
    ok(any(p["lv"] == "⚠" and "重名" in p["what"] and p["row"] == 6 for p in r3["problems"]),
       "同校名第二条 → ⚠（第 6 行）")

    print("\n例子 4：同一周超过 3 所截止")
    r4 = analyze([
        S(4, "W1", 20, 12, 3.0, 6.0, date(2027, 1, 11)),
        S(5, "W2", 20, 12, 3.0, 6.0, date(2027, 1, 12)),
        S(6, "W3", 20, 12, 3.0, 6.0, date(2027, 1, 13)),
        S(7, "W4", 20, 12, 3.0, 6.0, date(2027, 1, 14)),
        S(8, "V1", 20, 12, 3.0, 6.0, date(2027, 2, 10)),
    ], stu, D, 7)
    oks = {e["school"]: e["conflict"] for e in r4["rows"]}
    ok(all(oks[k] for k in ("W1", "W2", "W3", "W4")) and not oks["V1"],
       "同一周 4 所 → 都标冲突；另一周的单所不标")
    ok(r4["totals"]["conflict_week"] == 1 and r4["totals"]["conflict_school"] == 4,
       f"冲突周 {r4['totals']['conflict_week']} 个、涉及 {r4['totals']['conflict_school']} 所")
    r4b = analyze([
        S(4, "W1", 20, 12, 3.0, 6.0, date(2027, 1, 11)),
        S(5, "W2", 20, 12, 3.0, 6.0, date(2027, 1, 12)),
        S(6, "W3", 20, 12, 3.0, 6.0, date(2027, 1, 13)),
    ], stu, D, 7)
    ok(r4b["totals"]["conflict_week"] == 0, "刚好 3 所不算冲突（要超过 3 所）")

    print("\n例子 5：时间线倒推节点")
    r5 = analyze([S(4, "L 校", 20, 12, 3.0, 6.0, date(2027, 3, 1), interview=True)], stu, D, 7)
    got = {(n["node"], n["date"].isoformat()) for n in r5["timeline"]}
    ok(("文书初稿", "2026-12-31") in got, "截止 2027-03-01 → 文书初稿 2026-12-31（提前 60 天）")
    ok(("推荐信", "2027-01-30") in got, "推荐信 2027-01-30（提前 30 天）")
    ok(("递交", "2027-02-15") in got, "递交 2027-02-15（提前 14 天）")
    ok(("面试", "2027-02-22") in got, "面试 2027-02-22（提前 7 天）")
    ok(("申请截止", "2027-03-01") in got, "截止日 2027-03-01 本身也进时间线")
    r5b = analyze([S(4, "L 校", 20, 12, 3.0, 6.0, date(2027, 3, 1), interview=False)], stu, D, 7)
    ok(not any(n["node"] == "面试" for n in r5b["timeline"]), "不需面试的学校没有面试节点")

    print("\n例子 6：国家与目标国家不符")
    r6 = analyze([S(4, "M 校", 20, 12, 3.0, 6.0, date(2027, 3, 1), country="美国")], stu, D, 7)
    ok(any(p["lv"] == "·" and "目标国家" in p["what"] for p in r6["problems"]),
       "国家 美国 vs 目标 英国 → · 提示")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：三档判定、年总费用、超出预算、条件缺失、学费为负、重名、"
          "同周冲突、时间线倒推、国家不符都对。")
    return 0


SAMPLE_ROWS = [
    # (学校, 国家, 专业, 排名, 学费, 生活费, 语言要求, GPA要求, 截止, 文书, 面试)
    ("帝国理工学院", "英国", "计算机", 8, 32, 18, 7.0, 3.8, "2027-01-15", "2 篇 PS + 简历", "是"),
    ("伦敦大学学院", "英国", "数据科学", 9, 28, 18, 6.5, 3.5, "2027-01-12", "1 篇 PS", "否"),
    ("爱丁堡大学", "英国", "人工智能", 27, 26, 15, 6.5, 3.4, "2027-01-14", "1 篇 PS + 推荐信", "否"),
    ("曼彻斯特大学", "英国", "计算机", 34, 24, 14, 6.5, 3.3, "2027-01-13", "1 篇 PS", "否"),
    ("布里斯托大学", "英国", "数据科学", 55, 22, 13, 6.5, 3.2, "2027-02-28", "1 篇 PS", "否"),
    ("格拉斯哥大学", "英国", "软件工程", 76, 20, 12, 6.0, 3.0, "2027-03-31", "1 篇 PS", "否"),
    ("卡内基梅隆大学", "美国", "计算机", 1, 40, 22, 7.5, 3.8, "2026-12-10", "3 篇 ESSAY + 简历", "是"),
    ("纽约大学", "美国", "数据科学", 38, 38, 25, 7.0, 3.6, "2027-01-05", "2 篇 ESSAY", "否"),
    ("南加州大学", "美国", "计算机", 62, 36, 20, 6.5, 3.5, "2026-12-15", "2 篇 ESSAY", "否"),
    ("多伦多大学", "加拿大", "计算机", 21, 18, 12, 6.5, 3.5, "2027-01-15", "1 篇 PS", "否"),
    ("英属哥伦比亚大学", "加拿大", "数据科学", 34, 20, 14, 6.5, 3.3, "2027-01-31", "1 篇 PS", "否"),
    ("墨尔本大学", "澳大利亚", "计算机", 14, 22, 15, 6.5, 3.0, "2027-02-15", "1 篇 PS", "否"),
    ("悉尼大学", "澳大利亚", "数据科学", 19, 24, 16, 6.5, 3.0, "2027-01-20", "1 篇 PS", "否"),
    ("香港大学", "香港", "计算机", 26, 16, 10, 6.5, 3.5, "2027-01-08", "1 篇 PS", "是"),
    ("香港中文大学", "香港", "数据科学", 38, 15, 9.5, 6.5, 3.3, "2027-01-08", "1 篇 PS", "否"),
    ("新加坡国立大学", "新加坡", "计算机", 8, 18, 11, 6.5, 3.7, "2026-11-30", "1 篇 PS", "是"),
    ("布里斯托大学", "英国", "计算机", 55, 23, 13, 6.5, 3.2, "2027-02-28", "1 篇 PS", "否"),
    ("谢菲尔德大学", "英国", "数据分析", 105, -20, 12, 6.5, 3.0, "2027-03-15", "1 篇 PS", "否"),
    ("利兹大学", "英国", "计算机", 93, 20, 12, None, 3.0, "2027-03-20", "1 篇 PS", "否"),
    ("诺丁汉大学", "英国", "计算机", 108, 19, 11, 6.5, None, "2027-03-25", "1 篇 PS", "否"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd()
    if out.suffix.lower() == ".xlsx":
        out = out.parent
    out.mkdir(parents=True, exist_ok=True)
    f1 = hk.new_path(out / "选校清单.xlsx")
    f2 = hk.new_path(out / "学生条件.xlsx")

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "选校"
    ws["A1"] = "选校清单（示例，学校、费用、截止日都是编的，只用来试 plan / check）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["学校", "国家", "专业", "排名", "学费万元/年", "生活费万元/年", "语言要求分",
            "GPA要求", "申请截止", "文书要求", "是否需面试"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE_ROWS, 4):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([20, 10, 14, 8, 14, 15, 12, 10, 13, 20, 11], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        f"20 所，6 个国家和地区；学生条件在另一个文件「学生条件.xlsx」里。",
        "截止已过 1 所：新加坡国立大学 2026-11-30（基准日 2026-12-07）。",
        "同周冲突：2027-01-12 ~ 01-15 有 5 所截止（超过 3 所），会标「时间冲突」。",
        "学费为负 1 所：谢菲尔德大学 −20 万元。",
        "学校重名 1 所：布里斯托大学出现两次（不同专业）。",
        "要求缺失：利兹大学没填语言要求、诺丁汉大学没填 GPA 要求，按不设门槛算并标 ⚠。",
        "国家与目标国家不符：美国和加拿大、澳大利亚、香港、新加坡的学校都会给 · 提示。",
        "跑 plan 选校清单.xlsx --student 学生条件.xlsx 出三份表；check 同参数只看问题。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 82
    wb.save(str(f1))

    wb2 = Workbook()
    w = wb2.active
    w.title = "学生条件"
    w["A1"] = "学生条件（示例）"
    w["A1"].font = Font(bold=True, size=12)
    sh = ["GPA", "语言成绩", "预算万元/年", "目标国家"]
    for j, h in enumerate(sh, 1):
        c = w.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for j, v in enumerate([3.6, 6.5, 45, "英国"], 1):
        w.cell(4, j, v)
    w["A6"] = "语言成绩和学校「语言要求分」要用同一套分数：这里填的是雅思 6.5。"
    for j, wd in enumerate([10, 12, 14, 12], 1):
        w.column_dimensions[get_column_letter(j)].width = wd
    wb2.save(str(f2))

    print(f"已存：{f1}（选校 {len(SAMPLE_ROWS)} 所 + 说明）")
    print(f"已存：{f2}（学生条件：GPA 3.6、雅思 6.5、预算 45 万、目标国家 英国）")
    print("故意留的：截止已过 1 所、同周 5 所挤在一起、学费为负 1 所、重名 1 所、"
          "语言/GPA 要求各缺 1 所。")
    print("\n接着跑：plan 选校清单.xlsx --student 学生条件.xlsx")
    print("　　　　check 选校清单.xlsx --student 学生条件.xlsx　（只看问题，出异常清单）")
    print("　　　　check　　　　　　　　　　　　　　　　　　　（内置例子自检）")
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
    p = argparse.ArgumentParser(prog="lxgw.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("plan", help="出选校表、申请时间线、汇总三份 Excel")
    c.add_argument("file", help="选校清单（xlsx/csv）")
    c.add_argument("--student", help="学生条件表（不写就找同一个 Excel 里的「学生条件」表）")
    c.add_argument("--sheet", help="选校清单在 Excel 的第几张表")
    c.add_argument("--student-sheet", help="学生条件在 Excel 的第几张表")
    c.add_argument("--today", default=DEFAULT_TODAY.isoformat(),
                   help=f"算截止日用的基准日，默认 {DEFAULT_TODAY.isoformat()}")
    c.add_argument("--interview-days", default=str(DEFAULT_INTERVIEW_DAYS),
                   help="面试节点提前几天，默认 7")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件=内置自检；带文件=给这张选校表做体检，出异常清单")
    c.add_argument("file", nargs="?", help="要体检的选校清单（不写就跑内置自检）")
    c.add_argument("--student", help="学生条件表")
    c.add_argument("--sheet", help="选校清单在 Excel 的第几张表")
    c.add_argument("--student-sheet", help="学生条件在 Excel 的第几张表")
    c.add_argument("--today", default=DEFAULT_TODAY.isoformat(), help="算截止日用的基准日")
    c.add_argument("--interview-days", default=str(DEFAULT_INTERVIEW_DAYS), help="面试节点提前几天")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造示例：20 所选校清单 + 学生条件，含各种问题行")
    c.add_argument("--out", help="存到哪个目录（或文件名）")
    return hk.run(p, {"plan": cmd_plan, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
