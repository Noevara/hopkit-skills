"""职业教育课程标准核对：读专业信息（专业名称、学制、总学时、周学时、学期数）和课程清单
（课程名称、类别 公共基础/专业核心/专业拓展/实习实训、学时、学分、考核方式、开课学期、先修课），
按学时折算学分并和清单比对，核对总学时、各类课程占比、理论与实践比例、周学时上限、
先修课必须在前面的学期，查学时学分为负、类别不认识、考核方式为空、课程重名、学期超出学制；
出学时分配表.xlsx、课程标准清单.xlsx、核对表.xlsx。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("课程标准核对只按两份表算：学分按总学时折算，占比按课程学时合计算，实践学时按实习实训 100%、"
            "专业核心折算估算。合不合专业教学标准、够不够学时总量，最终以教育行政部门的备案要求为准。")

HOURS_PER_CREDIT = Decimal("18")
CREDIT_TOL = Decimal("0.5")
MIN_PUBLIC = Decimal("0.25")
MIN_PRACTICE = Decimal("0.4")
CORE_PRACTICE = Decimal("0.3")   # 专业核心课里按多少折算实践学时
WEEKS = Decimal("20")            # 每学期教学周

CATS = ("公共基础", "专业核心", "专业拓展", "实习实训")
CAT_UNKNOWN = "未归类"

# ---------- 表头 ----------

COURSE_ALIASES = {
    "name": ("课程名称", "课程", "课程名", "科目", "课程中文名"),
    "cat": ("类别", "课程类别", "课程性质", "分类", "属性", "课程属性", "课程模块", "模块"),
    "hours": ("学时", "学时数", "总学时", "教学学时", "计划学时", "课时", "课时数"),
    "credits": ("学分", "学分数", "学分值"),
    "exam": ("考核方式", "考核", "考核形式", "考试方式", "评价方式", "考核方法"),
    "term": ("开课学期", "学期", "开课时间", "开设学期", "安排学期", "开课学年学期"),
    "prereq": ("先修课", "先修课程", "前导课程", "先修", "先修科目", "前序课程"),
    "prac": ("实践学时", "实验学时", "实训学时", "实践课时", "上机学时"),
}
C_ORDER = ["name", "cat", "hours", "credits", "exam", "term", "prereq", "prac"]
C_NAME = {"name": "课程名称", "cat": "类别", "hours": "学时", "credits": "学分", "exam": "考核方式",
          "term": "开课学期", "prereq": "先修课", "prac": "实践学时"}

PROFILE_ALIASES = {
    "major": ("专业名称", "专业", "专业名", "专业方向"),
    "years": ("学制", "学制年", "修业年限", "基本学制", "学制年限"),
    "total": ("总学时", "总学时数", "学时合计", "计划总学时", "教学总学时", "总课时"),
    "weekly": ("周学时", "周学时上限", "平均周学时", "每周学时"),
    "terms": ("学期数", "学期总数", "教学学期数", "总学期数", "学期个数"),
}
P_ORDER = ["major", "years", "total", "weekly", "terms"]
P_NAME = {"major": "专业名称", "years": "学制年", "total": "总学时", "weekly": "周学时", "terms": "学期数"}

CAT_ALIASES = {
    "公共基础": ("公共基础", "公共基础课", "公共基础课程", "公共课", "通识课", "通识教育", "公共必修"),
    "专业核心": ("专业核心", "专业核心课", "专业核心课程", "核心课", "专业必修", "专业基础课"),
    "专业拓展": ("专业拓展", "专业拓展课", "拓展课", "专业方向课", "方向课"),
    "实习实训": ("实习实训", "实习", "实训", "集中实践", "顶岗实习", "实践环节"),
}
CAT_FIX = "改成 公共基础 / 专业核心 / 专业拓展 / 实习实训 之一（选修课一般归入专业拓展）"

EXAM_OK = ("考试", "考查", "笔试", "机考", "作品", "答辩", "技能考核", "过程考核")

CN_NUM = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}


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


def score_course(cols):
    if "name" not in cols or "hours" not in cols:
        return -1
    return (len(cols) + (2 if "cat" in cols else 0) + (2 if "credits" in cols else 0)
            + (2 if "term" in cols else 0))


def find_course_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, COURSE_ALIASES, C_ORDER)
        sc = score_course(cols)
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


# ---------- 数字、学期 ----------

def dec(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip().replace(",", "").replace("，", "")
    if not s:
        return None
    m = re.search(r"[-+]?\d+(?:\.\d+)?", s)
    if not m:
        return None
    try:
        return Decimal(m.group())
    except InvalidOperation:
        return None


def parse_term(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, int):
        return v
    if isinstance(v, float):
        return int(v) if float(v).is_integer() else None
    s = str(v).strip()
    if not s:
        return None
    m = re.search(r"第\s*(\d+)\s*学期", s) or re.search(r"(\d+)\s*学期", s)
    if m:
        return int(m.group(1))
    if re.fullmatch(r"\d+(\.0)?", s):
        return int(float(s))
    for ch in s:
        if ch in CN_NUM:
            return CN_NUM[ch]
    return None


def split_names(s):
    t = str(s or "").strip()
    if not t:
        return []
    t = re.sub(r"[、，,；;/／|]+", "、", t)
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    out = []
    for p in t.split("、"):
        p = re.sub(r"\s+", "", p)
        if p and p not in out:
            out.append(p)
    return out


def map_cat(v):
    t = norm(v)
    if not t:
        return None
    for canon in CATS:
        if t in CAT_ALIASES[canon]:
            return canon
    for canon in CATS:
        if any(a in t for a in CAT_ALIASES[canon]):
            return canon
    return None


def q(x, n="0.01"):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(Decimal(n), rounding=ROUND_HALF_UP)


def g(x):
    """去掉末尾多余的 0，写进报表好看一点。"""
    if x is None:
        return "—"
    d = q(x, "0.01")
    if d == d.to_integral_value():
        return f"{int(d)}"
    return f"{d.normalize():f}"


def pct(x):
    return "—" if x is None else f"{x * 100:.1f}%"


# ---------- 解析 ----------

def match_profile_key(s):
    t = norm(s)
    if not t:
        return None
    best = None
    for role in P_ORDER:
        for a in PROFILE_ALIASES[role]:
            if t == a:
                return role
            if a in t and (best is None or len(a) > best[1]):
                best = (role, len(a))
    return best[0] if best else None


def parse_profile(sheets):
    """专业信息：既认「专业名称 | 学制年 | …」表头 + 一行值，也认「总学时：2700」一格一项。"""
    prof = {}
    for name, rows in sheets:
        done = False
        for i, r in enumerate(rows[:10]):
            hits = {}
            for j, c in enumerate(r):
                k = match_profile_key(c)
                if k and k not in hits:
                    hits[k] = j
            if len(hits) < 2:
                continue
            for r2 in rows[i + 1:]:
                if not any(str(x or "").strip() for x in r2):
                    continue
                for k, j in hits.items():
                    if k in prof or j >= len(r2):
                        continue
                    v = r2[j]
                    if v is not None and str(v).strip():
                        prof[k] = v
                break
            done = True
            break
        if done:
            continue
        for r in rows:
            for j, c in enumerate(r):
                s = str(c or "").strip()
                if not s:
                    continue
                if "：" in s or ":" in s:
                    a, b = re.split(r"[：:]", s, maxsplit=1)
                    k = match_profile_key(a)
                    if k and b.strip() and k not in prof:
                        prof[k] = b.strip()
                        continue
                k = match_profile_key(s)
                if not k or k in prof:
                    continue
                for v in r[j + 1:j + 4]:
                    if v is not None and str(v).strip():
                        prof[k] = v
                        break
    return prof


def parse_courses(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def get(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        name = str(get("name") or "").strip()
        if name.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        if not name:
            continue
        out.append({
            "row": i + 1,
            "name": name,
            "cat_raw": str(get("cat") or "").strip(),
            "cat": map_cat(get("cat")),
            "hours": dec(get("hours")),
            "raw_hours": "" if get("hours") is None else str(get("hours")).strip(),
            "credits": dec(get("credits")),
            "raw_credits": "" if get("credits") is None else str(get("credits")).strip(),
            "exam": str(get("exam") or "").strip(),
            "term": parse_term(get("term")),
            "raw_term": "" if get("term") is None else str(get("term")).strip(),
            "prereq": split_names(get("prereq")),
            "prac": dec(get("prac")),
        })
    return out


# ---------- 计算 ----------

def analyze(prof, courses, opt):
    hpc = opt["hours_per_credit"]
    tol = opt["credit_tol"]
    problems = []
    checks = []

    def ck(item, result, value, note):
        checks.append({"item": item, "result": result, "value": value, "note": note})

    def prob(lv, who, what, fix):
        problems.append({"lv": lv, "who": who, "what": what, "fix": fix})

    # ---- 逐门课 ----
    for c in courses:
        c["status"] = set()
        c["calc_credit"] = None
        c["credit_diff"] = None
        c["hours_orig"] = c["hours"]
        c["credits_orig"] = c["credits"]
        if c["hours"] is None:
            c["status"].add("学时认不出")
            prob("✘", c["name"], f"第 {c['row']} 行学时认不出：{c['raw_hours'] or '（空）'}",
                 "填数字，比如 64；一学期按 20 周排，64 学时 ≈ 每周 3.2 学时")
            c["hours"] = Decimal("0")
        elif c["hours"] < 0:
            c["status"].add("学时为负")
            prob("✘", c["name"], f"第 {c['row']} 行学时是 {g(c['hours'])}，不能为负", "改成实际学时；没排就写 0")
            c["hours"] = Decimal("0")
        if c["credits"] is None:
            c["status"].add("学分空着")
            prob("⚠", c["name"], f"第 {c['row']} 行没写学分",
                 f"按 {g(hpc)} 学时 1 学分折算，应该是 {g(q(c['hours'] / hpc))} 学分")
        elif c["credits"] < 0:
            c["status"].add("学分为负")
            prob("✘", c["name"], f"第 {c['row']} 行学分是 {g(c['credits'])}，不能为负", "改成实际学分，按学时折算")
            c["credits"] = Decimal("0")
        if c["hours"]:
            c["calc_credit"] = q(c["hours"] / hpc)
            if c["credits"] is not None:
                c["credit_diff"] = q(c["credits"] - c["calc_credit"])
            if c["credits_orig"] is not None:
                c["credit_diff_show"] = q(c["credits_orig"] - c["calc_credit"])
        if c["cat"] is None:
            c["status"].add("类别不认识")
            prob("⚠", c["name"], f"第 {c['row']} 行类别「{c['cat_raw'] or '（空）'}」不在四类里", CAT_FIX)
        if not c["exam"]:
            c["status"].add("考核方式空着")
            prob("⚠", c["name"], f"第 {c['row']} 行没写考核方式", "填 考试 或 考查；实习实训写 考查 + 过程考核")
        elif not any(k in norm(c["exam"]) for k in EXAM_OK):
            c["status"].add("考核方式认不出")
            prob("·", c["name"], f"第 {c['row']} 行考核方式「{c['exam']}」不是常见写法",
                 "常见写法：考试、考查、笔试、机考、作品、答辩、过程考核")
        if c["term"] is None:
            c["status"].add("学期认不出")
            prob("✘", c["name"], f"第 {c['row']} 行开课学期认不出：{c['raw_term'] or '（空）'}",
                 "填第几学期，比如 3；跨学期开的课拆成几行")
        # 实践学时
        if c["prac"] is not None and c["prac"] >= 0:
            c["prac_use"] = min(c["prac"], c["hours"])
        elif c["cat"] == "实习实训":
            c["prac_use"] = c["hours"]
        elif c["cat"] == "专业核心":
            c["prac_use"] = q(c["hours"] * opt["core_practice"])
        else:
            c["prac_use"] = Decimal("0")

    # ---- 总学时、占比 ----
    sum_hours = sum((c["hours"] for c in courses), Decimal("0"))
    sum_credits = sum((c["credits"] for c in courses if c["credits"] is not None), Decimal("0"))
    by_cat = {}
    for cat in CATS + (CAT_UNKNOWN,):
        items = [c for c in courses if (c["cat"] or CAT_UNKNOWN) == cat]
        if not items and cat == CAT_UNKNOWN:
            continue
        h = sum((c["hours"] for c in items), Decimal("0"))
        cr = sum((c["credits"] for c in items if c["credits"] is not None), Decimal("0"))
        by_cat[cat] = {"n": len(items), "hours": h, "credits": cr,
                       "share": (h / sum_hours) if sum_hours else None}

    prac_hours = sum((c["prac_use"] for c in courses), Decimal("0"))
    theo_hours = sum_hours - prac_hours
    prac_share = (prac_hours / sum_hours) if sum_hours else None
    pub_share = by_cat.get("公共基础", {}).get("share")

    # ---- 学期 ----
    terms = opt["terms"] or (max((c["term"] or 0) for c in courses) if courses else 0)
    max_t = max([terms or 0] + [(c["term"] or 0) for c in courses])
    by_term = {}
    for t in range(1, (max_t or 0) + 1):
        items = [c for c in courses if c["term"] == t]
        h = sum((c["hours"] for c in items), Decimal("0"))
        cr = sum((c["credits"] for c in items if c["credits"] is not None), Decimal("0"))
        by_term[t] = {"n": len(items), "hours": h, "credits": cr,
                      "weekly": q(h / opt["weeks"]) if h else Decimal("0"),
                      "share": (h / sum_hours) if sum_hours else None}

    total_declared = opt["total"]
    diff = (total_declared - sum_hours) if total_declared is not None else None

    # ---- 核对项 ----
    if total_declared is None:
        ck("总学时", "·", f"课程 {g(sum_hours)} 学时", "专业信息里没写总学时，按课程学时的合计算")
    elif diff != 0:
        sign = "+" if diff > 0 else ""
        ck("总学时", "✘", f"表里 {g(total_declared)}，课程合计 {g(sum_hours)}，差 {sign}{g(diff)}",
           "两边必须对上：要么课少排了，要么总学时写错了；改完再跑一遍")
    else:
        ck("总学时", "✔", f"{g(sum_hours)} 学时", "课程学时合计和总学时一致")

    if pub_share is None:
        ck("公共基础占比", "⚠", "—", "一门公共基础课都没排？核对类别是不是写成了别的")
    elif pub_share < opt["min_public"]:
        ck("公共基础占比", "✘", f"{pct(pub_share)}（下限 {pct(opt['min_public'])}）",
           f"公共基础 {g(by_cat['公共基础']['hours'])} 学时 ÷ 合计 {g(sum_hours)}；"
           f"按 {pct(opt['min_public'])} 至少要有 {g(q(sum_hours * opt['min_public']))} 学时")
    else:
        ck("公共基础占比", "✔", pct(pub_share), f"下限 {pct(opt['min_public'])}")

    if prac_share is None:
        ck("实践比例", "⚠", "—", "没有能算的学时")
    elif prac_share < opt["min_practice"]:
        ck("实践比例", "⚠", f"{pct(prac_share)}（下限 {pct(opt['min_practice'])}）",
           f"实践 {g(prac_hours)} 学时：实习实训按 100%、专业核心按 "
           f"{pct(opt['core_practice'])} 折算估算；要提到 {g(q(sum_hours * opt['min_practice']))} 学时以上")
    else:
        ck("实践比例", "✔", pct(prac_share),
           f"实践 {g(prac_hours)} ÷ 合计 {g(sum_hours)}；实习实训按 100%、专业核心按 "
           f"{pct(opt['core_practice'])} 折算")

    limit = None
    if terms and total_declared is not None and total_declared > 0:
        limit = q(total_declared / Decimal(terms) / opt["weeks"])
    weekly = opt["weekly"]
    if limit is None:
        ck("周学时", "·", "—", "学期数或总学时缺失，算不出上限")
    elif weekly is None:
        ck("周学时", "·", f"上限 {g(limit)}", "专业信息里没写周学时，按课程排的情况看学期分配")
    elif weekly > limit:
        ck("周学时", "⚠", f"表里 {g(weekly)}，上限 {g(limit)}",
           f"{g(total_declared)} 学时 ÷ {terms} 学期 ÷ {g(opt['weeks'])} 周 = {g(limit)} 周学时；"
           "周学时写高了要么总学时少排了，要么学期数不对")
    else:
        ck("周学时", "✔", f"{g(weekly)} ≤ {g(limit)}", "总学时 ÷ 学期数 ÷ 20 周 的上限")

    bad_credit = [c for c in courses
                  if c["credits"] is not None and c["credit_diff"] is not None
                  and "学分为负" not in c["status"]
                  and abs(c["credit_diff"]) > tol]
    has_credit = [c for c in courses if c["credits_orig"] is not None]
    if not has_credit:
        ck("学分", "⚠", "清单里一门都没写学分",
           f"按 {g(hpc)} 学时 1 学分，全部课程应折 "
           f"{g(q(sum_hours / hpc))} 学分；建议把学分列补上")
    elif bad_credit:
        ck("学分", "⚠", f"{len(bad_credit)} 门不符（相差超过 {g(tol)} 学分）",
           f"按 {g(hpc)} 学时 1 学分折算；举例：" +
           "；".join(f"{c['name']} 表里 {g(c['credits'])}、应 {g(c['calc_credit'])}" for c in bad_credit[:3]))
    else:
        ck("学分", "✔", f"{len(has_credit)} 门都在 ±{g(tol)} 内", f"按 {g(hpc)} 学时 1 学分折算")
    if sum_hours and abs(sum_credits - q(sum_hours / hpc)) > tol:
        checks.append({"item": "学分合计", "result": "·",
                       "value": f"表里 {g(sum_credits)}，按学时折 {g(q(sum_hours / hpc))}",
                       "note": "两边的差来自各门课的取整，差得多的看看是哪几门"})

    # ---- 先修课 ----
    by_name = {}
    for c in courses:
        by_name.setdefault(norm(c["name"]), []).append(c)
    miss, disorder = [], []
    for c in courses:
        for p in c["prereq"]:
            hit = by_name.get(norm(p))
            if not hit:
                miss.append((c, p))
                c["status"].add("先修课不存在")
                prob("✘", c["name"], f"第 {c['row']} 行先修课「{p}」在课程清单里找不到",
                     "先修课必须是本清单里的一门课；拼写对不上、或者先修课被删了，都要改")
                continue
            terms_p = [x["term"] for x in hit if x["term"] is not None]
            if not terms_p or c["term"] is None:
                continue
            early = min(terms_p)
            if early >= c["term"]:
                disorder.append((c, p, early))
                c["status"].add("先修课倒序")
                prob("✘", c["name"],
                     f"第 {c['row']} 行「{c['name']}」在第 {c['term']} 学期，先修课「{p}」排在第 {early} 学期",
                     "先修课必须排在更早的学期；同一学期开的两门不能互为先修，要么调学期，要么去掉先修")
    if miss:
        ck("先修课存在", "✘", f"{len(miss)} 门找不到",
           "；".join(f"{c['name']} → {p}" for c, p in miss[:3]))
    else:
        ck("先修课存在", "✔", "全部能找到", "先修课必须是清单里的课")
    if disorder:
        ck("先修课学期", "✘", f"{len(disorder)} 门排在先修课之前或同一学期",
           "；".join(f"{c['name']}（第 {c['term']} 学期）→ {p}（第 {t} 学期）"
                    for c, p, t in disorder[:3]))
    else:
        ck("先修课学期", "✔", "全部在更早学期", "先修课必须排在更早的学期")

    # ---- 类别、考核、重名、学期 ----
    unknown = [c for c in courses if c["cat"] is None]
    if unknown:
        ck("课程类别", "⚠", f"{len(unknown)} 门不在四类里",
           "；".join(f"{c['name']}（{c['cat_raw'] or '空'}）" for c in unknown[:3]))
    else:
        ck("课程类别", "✔", "全部归类", "公共基础 / 专业核心 / 专业拓展 / 实习实训")

    no_exam = [c for c in courses if not c["exam"]]
    if no_exam:
        ck("考核方式", "⚠", f"{len(no_exam)} 门空着", "；".join(c["name"] for c in no_exam[:3]))
    else:
        ck("考核方式", "✔", "全部填了", "考试 / 考查")

    dup = {k: v for k, v in by_name.items() if len(v) > 1 and k}
    for k, items in dup.items():
        for c in items:
            c["status"].add("课程重名")
        prob("⚠", items[0]["name"],
             f"「{items[0]['name']}」有 {len(items)} 门（第 " + "、".join(str(x["row"]) for x in items) + " 行）",
             "同一门课分学期开就拆成「体育（一）」「体育（二）」；确实重了删掉一门")
    if dup:
        ck("课程重名", "⚠", f"{len(dup)} 组",
           "；".join(f"{items[0]['name']} × {len(items)}" for items in list(dup.values())[:3]))
    else:
        ck("课程重名", "✔", "没有重复", "一门课一行")

    over = [c for c in courses if c["term"] is not None and terms and c["term"] > terms]
    if over:
        ck("开课学期", "✘", f"{len(over)} 门超出学制",
           f"学制 {terms} 学期；" + "；".join(f"{c['name']} 排在第 {c['term']} 学期" for c in over[:3]))
    else:
        ck("开课学期", "✔", f"都在 {terms} 学期内" if terms else "—", "不能超出学期数")
    for c in over:
        c["status"].add("学期超出学制")
        prob("✘", c["name"], f"第 {c['row']} 行「{c['name']}」排在第 {c['term']} 学期，学制只有 {terms} 学期",
             "改成学制内的学期；确实是加开的，先把专业信息的学期数改对")

    neg = [c for c in courses if "学时为负" in c["status"] or "学分为负" in c["status"]]
    if neg:
        ck("学时学分", "✘", f"{len(neg)} 门有负数", "；".join(c["name"] for c in neg[:3]))
    else:
        ck("学时学分", "✔", "没有负数", "学时、学分都是正数")

    for c in courses:
        if not c["status"]:
            c["status"].add("正常")

    order = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: (order[p["lv"]], p["who"]))

    return {
        "courses": courses, "prof": prof, "checks": checks, "problems": problems,
        "sum_hours": sum_hours, "sum_credits": sum_credits, "by_cat": by_cat,
        "by_term": by_term, "prac_hours": prac_hours, "theo_hours": theo_hours,
        "prac_share": prac_share, "pub_share": pub_share, "limit": limit,
        "total_declared": total_declared, "diff": diff, "terms": terms,
        "bad_credit": bad_credit, "miss": miss, "disorder": disorder,
        "dup": dup, "over": over, "unknown": unknown, "no_exam": no_exam,
        "counts": {k: sum(1 for p in problems if p["lv"] == k) for k in ("✘", "⚠", "·")},
        "n_course": len(courses),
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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+", str(v)))))
                       for i, v in enumerate(r)))


def print_summary(res):
    prof = res["prof"]
    print(f"课程 {res['n_course']} 门，学时合计 {g(res['sum_hours'])}，学分合计 {g(res['sum_credits'])}")
    print("\n一、按类别")
    rows = []
    for cat, v in res["by_cat"].items():
        rows.append([cat, v["n"], g(v["hours"]), pct(v["share"]), g(v["credits"])])
    rows.append(["合计", res["n_course"], g(res["sum_hours"]), "100.0%", g(res["sum_credits"])])
    print_table(["类别", "门数", "学时", "占比", "学分"], rows)

    print("\n二、按学期")
    rows = []
    for t, v in res["by_term"].items():
        rows.append([f"第 {t} 学期", v["n"], g(v["hours"]), g(v["weekly"]), g(v["credits"])])
    if rows:
        print_table(["学期", "门数", "学时", "周学时（20 周）", "学分"], rows)

    print("\n三、理论与实践（估算）")
    print(f"  实践 {g(res['prac_hours'])} 学时（{pct(res['prac_share'])}）　"
          f"理论 {g(res['theo_hours'])} 学时（{pct(1 - res['prac_share']) if res['prac_share'] is not None else '—'}）")

    ok = [c for c in res["checks"] if c["result"] == "✔"]
    bad = [c for c in res["checks"] if c["result"] == "✘"]
    warn = [c for c in res["checks"] if c["result"] == "⚠"]
    print(f"\n四、核对结果：✔ {len(ok)} 项，✘ {len(bad)} 项，⚠ {len(warn)} 项")
    for c in res["checks"]:
        if c["result"] in ("✘", "⚠"):
            print(f"  {c['result']} {c['item']}：{c['value']}")
            print(f"     {c['note']}")

    if res["problems"]:
        print(f"\n五、逐门课的问题：✘ {res['counts']['✘']} 条，⚠ {res['counts']['⚠']} 条，"
              f"· {res['counts']['·']} 条")
        for p in res["problems"][:10]:
            print(f"  {p['lv']} {p['who']}　{p['what']}")
        if len(res["problems"]) > 10:
            print(f"  （还有 {len(res['problems']) - 10} 条，见「核对表」）")
    else:
        print("\n五、逐门课没发现问题。")


# ---------- Excel ----------

def _frames():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    return {
        "head": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "box": Border(left=Side(style="thin", color="B0B0B0"),
                      right=Side(style="thin", color="B0B0B0"),
                      top=Side(style="thin", color="B0B0B0"),
                      bottom=Side(style="thin", color="B0B0B0")),
        "center": Alignment(horizontal="center", vertical="center"),
        "wrap": Alignment(vertical="top", wrap_text=True),
        "Font": Font,
    }


def _head(ws, row, head, fr):
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = fr["Font"](bold=True)
        c.fill = fr["head"]
        c.alignment = fr["center"]
        c.border = fr["box"]


def build_hours(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter

    fr = _frames()
    wb = Workbook()
    ws = wb.active
    ws.title = "按类别"
    head = ["课程类别", "门数", "学时", "学时占比", "学分", "学分占比"]
    ws.append([f"学时分配表 · {meta['major']}（课程 {res['n_course']} 门，学时合计 "
               f"{g(res['sum_hours'])}，学分合计 {g(res['sum_credits'])}）"])
    ws["A1"].font = fr["Font"](bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _head(ws, 3, head, fr)
    r = 4
    for cat, v in res["by_cat"].items():
        ws.append([cat, v["n"], float(v["hours"]), float(v["share"]) if v["share"] is not None else 0,
                   float(v["credits"]),
                   float(v["credits"] / res["sum_credits"]) if res["sum_credits"] else 0])
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = fr["box"]
        ws.cell(r, 4).number_format = "0.0%"
        ws.cell(r, 6).number_format = "0.0%"
        r += 1
    ws.append(["合计", res["n_course"], float(res["sum_hours"]), 1.0, float(res["sum_credits"]), 1.0])
    for j in range(1, len(head) + 1):
        ws.cell(r, j).font = fr["Font"](bold=True)
        ws.cell(r, j).fill = fr["green"]
        ws.cell(r, j).border = fr["box"]
    ws.cell(r, 4).number_format = "0.0%"
    ws.cell(r, 6).number_format = "0.0%"
    for j, w in enumerate([16, 8, 10, 12, 10, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("按学期")
    head2 = ["学期", "门数", "学时", "周学时（按 20 周估）", "学分", "学时占比", "说明"]
    ws2.append(head2)
    _head(ws2, 1, head2, fr)
    for i, (t, v) in enumerate(res["by_term"].items(), 2):
        note = ""
        if res["terms"] and t > res["terms"]:
            note = f"超出学制（只有 {res['terms']} 学期）"
        elif res["limit"] is not None and v["weekly"] > res["limit"]:
            note = f"高于平均周学时 {g(res['limit'])}，学期排得偏满"
        ws2.append([f"第 {t} 学期", v["n"], float(v["hours"]), float(v["weekly"]),
                    float(v["credits"]), float(v["share"]) if v["share"] is not None else 0, note])
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = fr["box"]
        ws2.cell(i, 6).number_format = "0.0%"
        if note:
            for j in range(1, len(head2) + 1):
                ws2.cell(i, j).fill = fr["yellow"]
    tr = len(res["by_term"]) + 2
    ws2.cell(tr, 1, "合计").font = fr["Font"](bold=True)
    ws2.cell(tr, 2, res["n_course"]).font = fr["Font"](bold=True)
    ws2.cell(tr, 3, float(res["sum_hours"])).font = fr["Font"](bold=True)
    ws2.cell(tr, 5, float(res["sum_credits"])).font = fr["Font"](bold=True)
    for j in range(1, len(head2) + 1):
        ws2.cell(tr, j).border = fr["box"]
        ws2.cell(tr, j).fill = fr["green"]
    for j, w in enumerate([12, 8, 10, 16, 10, 12, 30], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("理论与实践")
    head3 = ["项目", "学时", "占比", "怎么算的"]
    ws3.append(head3)
    _head(ws3, 1, head3, fr)
    rows3 = [
        ("理论学时", res["theo_hours"], (1 - res["prac_share"]) if res["prac_share"] is not None else None,
         "总学时 − 实践学时"),
        ("实践学时", res["prac_hours"], res["prac_share"],
         f"实习实训按 100%、专业核心按 {pct(Decimal(str(meta['core_practice'])))} 折算估算；"
         "清单里有「实践学时」列的按那一列算"),
        ("合计", res["sum_hours"], Decimal("1"), ""),
    ]
    for i, (k, v, s, note) in enumerate(rows3, 2):
        ws3.append([k, float(v), float(s) if s is not None else None, note])
        for j in range(1, 5):
            ws3.cell(i, j).border = fr["box"]
            ws3.cell(i, j).alignment = fr["wrap"]
        ws3.cell(i, 3).number_format = "0.0%"
    for j, w in enumerate([12, 10, 10, 66], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    return out


def build_list(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter

    fr = _frames()
    wb = Workbook()
    ws = wb.active
    ws.title = "课程清单"
    head = ["序号", "课程名称", "类别", "学时", "学分（清单）", "学分（按学时）", "差",
            "实践学时（估）", "理论学时", "考核方式", "开课学期", "先修课", "状态"]
    ws.append([f"课程标准清单 · {meta['major']}（{g(meta['hours_per_credit'])} 学时 1 学分）"])
    ws["A1"].font = fr["Font"](bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _head(ws, 3, head, fr)
    for i, c in enumerate(res["courses"], 1):
        ws.append([i, c["name"], c["cat"] or c["cat_raw"] or "未归类",
                   float(c["hours_orig"]) if c["hours_orig"] is not None else None,
                   float(c["credits_orig"]) if c["credits_orig"] is not None else None,
                   float(c["calc_credit"]) if c["calc_credit"] is not None else None,
                   float(c.get("credit_diff_show", c["credit_diff"]))
                   if c.get("credit_diff_show", c["credit_diff"]) is not None else None,
                   float(c["prac_use"]), float(c["hours"] - c["prac_use"]),
                   c["exam"], c["term"], "、".join(c["prereq"]),
                   "、".join(sorted(c["status"]))])
        r = i + 3
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = fr["box"]
        bad = any(x in c["status"] for x in ("学时认不出", "学时为负", "学分为负", "学期认不出",
                                             "先修课不存在", "先修课倒序", "学期超出学制"))
        if bad:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = fr["red"]
        elif c["status"] != {"正常"}:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = fr["yellow"]
    for j, w in enumerate([6, 24, 12, 8, 12, 14, 8, 14, 10, 10, 9, 22, 22], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("统计")
    head2 = ["项目", "数值", "说明"]
    ws2.append(head2)
    _head(ws2, 1, head2, fr)
    rows2 = [
        ("课程门数", res["n_course"], "一行一门"),
        ("学时合计", float(res["sum_hours"]), "各门课学时相加"),
        ("学分合计", float(res["sum_credits"]), "清单里写的学分相加"),
        ("按学时折算的学分", float(q(res["sum_hours"] / meta["hours_per_credit"])),
         f"学时合计 ÷ {g(meta['hours_per_credit'])}"),
        ("学分不符的课", len(res["bad_credit"]), f"和折算值相差超过 {g(meta['credit_tol'])} 学分"),
        ("分类不止四类的", len(res["unknown"]), "公共基础 / 专业核心 / 专业拓展 / 实习实训"),
        ("没写考核方式的", len(res["no_exam"]), ""),
        ("重名的课", sum(len(v) for v in res["dup"].values()), f"{len(res['dup'])} 组"),
        ("先修课找不到的", len(res["miss"]), ""),
        ("先修课排在后面或同学期的", len(res["disorder"]), ""),
        ("学期超出学制的", len(res["over"]), f"学制 {res['terms']} 学期"),
    ]
    for i, (k, v, note) in enumerate(rows2, 2):
        ws2.cell(i, 1, k).border = fr["box"]
        ws2.cell(i, 2, v).border = fr["box"]
        ws2.cell(i, 3, note).border = fr["box"]
    for j, w in enumerate([26, 12, 40], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    return out


def build_audit(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter

    fr = _frames()
    wb = Workbook()
    ws = wb.active
    ws.title = "核对表"
    head = ["序号", "检查项", "结果", "数值", "依据 / 怎么改"]
    ws.append([f"课程标准核对表 · {meta['major']}"])
    ws["A1"].font = fr["Font"](bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _head(ws, 3, head, fr)
    for i, c in enumerate(res["checks"], 1):
        ws.append([i, c["item"], c["result"], c["value"], c["note"]])
        r = i + 3
        fill = fr["red"] if c["result"] == "✘" else (fr["yellow"] if c["result"] == "⚠" else None)
        for j in range(1, len(head) + 1):
            cell = ws.cell(r, j)
            cell.border = fr["box"]
            cell.alignment = fr["wrap"]
            if fill:
                cell.fill = fill
    for j, w in enumerate([6, 16, 6, 40, 70], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("问题清单")
    head2 = ["级别", "课程", "问题", "怎么改"]
    ws2.append(head2)
    _head(ws2, 1, head2, fr)
    for i, p in enumerate(res["problems"], 2):
        ws2.append([p["lv"], p["who"], p["what"], p["fix"]])
        fill = fr["red"] if p["lv"] == "✘" else (fr["yellow"] if p["lv"] == "⚠" else None)
        for j in range(1, 5):
            c = ws2.cell(i, j)
            c.border = fr["box"]
            c.alignment = fr["wrap"]
            if fill:
                c.fill = fill
    for j, w in enumerate([6, 24, 56, 56], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("专业信息")
    head3 = ["项目", "数值"]
    ws3.append(head3)
    _head(ws3, 1, head3, fr)
    prof = res["prof"]
    rows3 = [
        ("专业名称", prof.get("major") or "（没填）"),
        ("学制（年）", g(prof.get("years")) if isinstance(prof.get("years"), Decimal)
         else (str(prof.get("years")) if prof.get("years") is not None else "（没填）")),
        ("学期数", res["terms"] or "（没填）"),
        ("总学时（表里）", g(res["total_declared"]) if res["total_declared"] is not None else "（没填）"),
        ("总学时（课程合计）", g(res["sum_hours"])),
        ("周学时（表里）", g(prof.get("weekly")) if isinstance(prof.get("weekly"), Decimal)
         else (str(prof.get("weekly")) if prof.get("weekly") is not None else "（没填）")),
        ("周学时（上限）", g(res["limit"]) if res["limit"] is not None else "—"),
    ]
    for i, (k, v) in enumerate(rows3, 2):
        ws3.cell(i, 1, k).border = fr["box"]
        ws3.cell(i, 2, v).border = fr["box"]
    for j, w in enumerate([20, 32], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    return out


# ---------- 命令 ----------

def load_inputs(a):
    pf = hk.need_file(a.profile, ".xlsx", ".xlsm", ".csv")
    cf = hk.need_file(a.courses, ".xlsx", ".xlsm", ".csv")
    psheets = open_book(pf)
    raw = parse_profile(psheets)
    if not raw:
        raise hk.UserError(f"{pf.name} 里没找到专业信息：要有 专业名称 / 学制 / 总学时 / 周学时 / 学期数 "
                           "中的至少两项，可以是一行表头一行值，也可以是「总学时：2700」这种一格一项")

    sheets = open_book(cf, a.sheet)
    if a.sheet:
        name, rows = sheets[0]
    else:
        best = (-1, None)
        for nm, rows in sheets:
            _, _, sc = find_course_header(rows)
            if sc > best[0]:
                best = (sc, (nm, rows))
        if best[0] < 0:
            raise hk.UserError("没找到课程清单：表头里要有「课程名称」「学时」两列")
        name, rows = best[1]
    hrow, cols, sc = find_course_header(rows)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到课程表头：需要「课程名称」「学时」，"
                           "表头放在前几行，别合并单元格")
    courses = parse_courses(rows, hrow, cols)
    if not courses:
        raise hk.UserError(f"「{name}」里只有表头，没有课程；先跑 sample 看看表该怎么填")

    years = dec(raw.get("years"))
    if years is None:                     # 「三年制」这种也认
        for ch in str(raw.get("years") or ""):
            if ch in CN_NUM:
                years = Decimal(CN_NUM[ch])
                break
    terms = dec(raw.get("terms"))
    if terms is None:
        terms = int(years * 2) if years else None
    opts = {
        "hours_per_credit": dec(raw.get("hours_per_credit")) or Decimal(str(a.hours_per_credit)),
        "credit_tol": Decimal(str(a.credit_tol)),
        "min_public": Decimal(str(a.min_public)),
        "min_practice": Decimal(str(a.min_practice)),
        "core_practice": Decimal(str(a.core_practice)),
        "weeks": Decimal(str(a.weeks)),
        "terms": int(terms) if terms else None,
        "total": dec(raw.get("total")),
        "weekly": dec(raw.get("weekly")),
    }
    prof = {
        "major": str(raw.get("major") or Path(cf).stem).strip(),
        "years": years,
        "total": opts["total"],
        "weekly": opts["weekly"],
        "terms": opts["terms"],
    }
    return pf, cf, name, cols, courses, prof, opts


def _numbers(a):
    def num(name, v, lo, hi):
        try:
            x = Decimal(str(v))
        except (InvalidOperation, ValueError):
            raise hk.UserError(f"{name} 要写数字：{v}")
        if not (Decimal(str(lo)) <= x <= Decimal(str(hi))):
            raise hk.UserError(f"{name} 要在 {lo}～{hi} 之间：{v}")
        return x

    return {
        "hours_per_credit": num("--hours-per-credit", a.hours_per_credit, 1, 100),
        "credit_tol": num("--credit-tol", a.credit_tol, 0, 10),
        "min_public": num("--min-public", a.min_public, 0, 1),
        "min_practice": num("--min-practice", a.min_practice, 0, 1),
        "core_practice": num("--core-practice", a.core_practice, 0, 1),
        "weeks": num("--weeks", a.weeks, 1, 60),
    }


def run_plan(a):
    nums = _numbers(a)
    a.hours_per_credit = nums["hours_per_credit"]
    pf, cf, sheet, cols, courses, prof, opts = load_inputs(a)
    for k, v in nums.items():
        opts[k] = v if k != "hours_per_credit" else opts["hours_per_credit"]
    res = analyze(prof, courses, opts)
    return res, pf, cf, sheet, cols, opts


def cmd_plan(a):
    res, pf, cf, sheet, cols, opts = run_plan(a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls1 = hk.new_path(out_dir / "学时分配表.xlsx")
    xls2 = hk.new_path(out_dir / "课程标准清单.xlsx")
    xls3 = hk.new_path(out_dir / "核对表.xlsx")
    meta = {
        "major": res["prof"]["major"],
        "hours_per_credit": opts["hours_per_credit"],
        "credit_tol": opts["credit_tol"],
        "core_practice": opts["core_practice"],
        "note": (f"数据来源：{pf.name} + {cf.name}（工作表「{sheet}」）；"
                 f"{g(opts['hours_per_credit'])} 学时 1 学分、学分容差 {g(opts['credit_tol'])}、"
                 f"公共基础下限 {pct(opts['min_public'])}、实践下限 {pct(opts['min_practice'])}、"
                 f"每学期 {g(opts['weeks'])} 周。"),
    }
    build_hours(xls1, res, meta)
    build_list(xls2, res, meta)
    build_audit(xls3, res, meta)

    print(f"读专业信息：{pf.name}（{res['prof']['major']}；"
          f"学制 {g(res['prof']['years']) if res['prof']['years'] is not None else '—'} 年；"
          f"{res['terms'] or '—'} 学期；总学时 "
          f"{g(res['prof']['total']) if res['prof']['total'] is not None else '—'}；周学时 "
          f"{g(res['prof']['weekly']) if res['prof']['weekly'] is not None else '—'}）")
    print(f"读课程清单：{cf.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(C_NAME[r] for r in C_ORDER if r in cols))
    print_summary(res)
    print("\n已生成：")
    print(f"  {xls1}")
    print("    按类别 + 按学期 + 理论与实践")
    print(f"  {xls2}")
    print("    课程清单（逐门课的学分差额、实践学时）+ 统计")
    print(f"  {xls3}")
    print("    核对表（每项检查的结果和依据）+ 问题清单 + 专业信息")
    print("\n改过表之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    """不带文件：内置小例子自检；带文件：只检查不出文件"""
    if not a.profile:
        return selftest()
    if not a.courses:
        raise hk.UserError("给了专业信息还要给课程清单：check 专业信息.xlsx 课程清单.xlsx")
    res, pf, cf, sheet, cols, opts = run_plan(a)
    print(f"检查：{pf.name} + {cf.name}（工作表「{sheet}」，{res['n_course']} 门课）——只检查，不写文件")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(C_NAME[r] for r in C_ORDER if r in cols))
    print_summary(res)
    print("\n要出三个 Excel 跑：plan " + pf.name + " " + cf.name)
    if a.strict and res["counts"]["✘"]:
        return 1
    return 0


def selftest():
    print("内置例子自检（课程标准核对）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def C(row, name, cat, hours, credits, exam="考试", term=1, prereq="", prac=None):
        return {"row": row, "name": name, "cat_raw": cat, "cat": map_cat(cat),
                "hours": Decimal(str(hours)) if hours is not None else None,
                "raw_hours": "" if hours is None else str(hours),
                "credits": Decimal(str(credits)) if credits is not None else None,
                "raw_credits": "" if credits is None else str(credits),
                "exam": exam, "term": term, "raw_term": str(term),
                "prereq": split_names(prereq),
                "prac": Decimal(str(prac)) if prac is not None else None}

    OPT = {"hours_per_credit": Decimal("18"), "credit_tol": Decimal("0.5"),
           "min_public": Decimal("0.25"), "min_practice": Decimal("0.4"),
           "core_practice": Decimal("0.3"), "weeks": Decimal("20"),
           "terms": 3, "total": Decimal("400"), "weekly": Decimal("6")}

    print("\n例子 1：总学时 400 = 64 + 96 + 240")
    courses = [
        C(2, "思想道德与法治", "公共基础", 64, 4, term=1),
        C(3, "程序设计基础", "专业核心", 96, 5, term=2, prereq="思想道德与法治"),
        C(4, "顶岗实习", "实习实训", 240, 13, exam="考查", term=3),
    ]
    r = analyze(dict(), courses, OPT)
    ok(r["sum_hours"] == Decimal("400"), f"学时合计 {g(r['sum_hours'])}（应 400）")
    ok(r["diff"] == 0, f"总学时差 {r['diff']}（应 0）")
    ok(r["sum_credits"] == Decimal("22"), f"学分合计 {g(r['sum_credits'])}（应 22）")

    print("\n例子 2：公共基础 64 ÷ 400 = 16%，低于 25%")
    ok(abs(float(r["pub_share"]) - 0.16) < 1e-9, f"公共基础占比 {pct(r['pub_share'])}（应 16.0%）")
    item = [c for c in r["checks"] if c["item"] == "公共基础占比"][0]
    ok(item["result"] == "✘", "低于下限 → 报 ✘")

    print("\n例子 3：实践 = 240 + 96×30% = 268.8，占 67.2%")
    ok(r["prac_hours"] == Decimal("268.8"), f"实践学时 {g(r['prac_hours'])}（应 268.8）")
    ok(abs(float(r["prac_share"]) - 0.672) < 1e-9, f"实践占比 {pct(r['prac_share'])}（应 67.2%）")
    item = [c for c in r["checks"] if c["item"] == "实践比例"][0]
    ok(item["result"] == "✔", "高于 40% → ✔")

    print("\n例子 4：周学时上限 400 ÷ 3 学期 ÷ 20 周 = 6.67")
    ok(r["limit"] == Decimal("6.67"), f"上限 {g(r['limit'])}（应 6.67）")
    item = [c for c in r["checks"] if c["item"] == "周学时"][0]
    ok(item["result"] == "✔" and "6" in item["value"], "表里 6 ≤ 6.67 → ✔")
    r2 = analyze(dict(), courses, dict(OPT, weekly=Decimal("8")))
    ok([c for c in r2["checks"] if c["item"] == "周学时"][0]["result"] == "⚠", "表里 8 > 6.67 → ⚠")

    print("\n例子 5：学分按 18 学时折算")
    r3 = analyze(dict(), [C(2, "高等数学", "公共基础", 128, Decimal("9"), term=1)], dict(
        OPT, terms=1, total=Decimal("128")))
    c = r3["courses"][0]
    ok(c["calc_credit"] == Decimal("7.11"), f"128 ÷ 18 = {g(c['calc_credit'])}（应 7.11）")
    ok(abs(c["credit_diff"]) == Decimal("1.89"), f"和清单 9 学分差 {g(abs(c['credit_diff']))}（应 1.89）")
    ok([x for x in r3["checks"] if x["item"] == "学分"][0]["result"] == "⚠", "超过 0.5 学分 → ⚠")
    r4 = analyze(dict(), [C(2, "高等数学", "公共基础", 128, Decimal("7"), term=1)], dict(
        OPT, terms=1, total=Decimal("128")))
    ok([x for x in r4["checks"] if x["item"] == "学分"][0]["result"] == "✔", "7 学分离 7.11 只差 0.11 → ✔")

    print("\n例子 6：先修课必须存在、必须在更早学期")
    courses = [
        C(2, "程序设计基础", "专业核心", 96, 5, term=1),
        C(3, "软件测试", "专业核心", 64, 4, term=2, prereq="程序设计基础"),
        C(4, "职业素养", "专业拓展", 32, 2, term=3, prereq="项目管理"),
        C(5, "项目管理", "专业拓展", 32, 2, term=4),
        C(6, "综合实训", "实习实训", 240, 13, exam="考查", term=3, prereq="数据仓库技术"),
    ]
    r5 = analyze(dict(), courses, dict(OPT, terms=4, total=Decimal("464")))
    ok(len(r5["miss"]) == 1 and r5["miss"][0][1] == "数据仓库技术",
       f"先修课找不到 1 门（实际 {len(r5['miss'])}）")
    ok(len(r5["disorder"]) == 1 and r5["disorder"][0][0]["name"] == "职业素养",
       f"先修课排在后面 1 门（实际 {len(r5['disorder'])}）")
    ok(any(c["item"] == "先修课存在" and c["result"] == "✘" for c in r5["checks"]), "先修课找不到 → ✘")
    ok(any(c["item"] == "先修课学期" and c["result"] == "✘" for c in r5["checks"]), "先修课倒序 → ✘")

    print("\n例子 7：类别不认识、考核方式为空、课程重名、学期超出学制、学分为负")
    courses = [
        C(2, "体育", "公共基础", 36, 2, term=1),
        C(3, "体育", "公共基础", 36, 2, term=2),
        C(4, "项目管理", "专业选修", 32, 2, exam="", term=3),
        C(5, "毕业设计", "实习实训", 240, 13, exam="考查", term=7),
        C(6, "创新创业实践", "专业拓展", 32, -1, exam="考查", term=3),
    ]
    r6 = analyze(dict(), courses, dict(OPT, terms=6, total=Decimal("376")))
    ok(len(r6["unknown"]) == 1 and r6["unknown"][0]["name"] == "项目管理", "类别「专业选修」→ 不在四类")
    ok(len(r6["no_exam"]) == 1, "考核方式空着 1 门")
    ok(len(r6["dup"]) == 1 and len(r6["dup"]["体育"]) == 2, "体育重名 1 组 2 门")
    ok(len(r6["over"]) == 1 and r6["over"][0]["term"] == 7, "第 7 学期超出 6 学期学制")
    ok(any("学分为负" in c["status"] for c in r6["courses"]), "学分 −1 → 报学分为负")

    print("\n例子 8：阈值可以改")
    courses = [C(2, "思想道德与法治", "公共基础", 64, 4, term=1),
               C(3, "顶岗实习", "实习实训", 240, 13, exam="考查", term=2)]
    r7 = analyze(dict(), courses, dict(OPT, terms=2, total=Decimal("304"), min_public=Decimal("0.2")))
    ok([c for c in r7["checks"] if c["item"] == "公共基础占比"][0]["result"] == "✔",
       "64 ÷ 304 = 21.1%，--min-public 0.2 时达标")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：总学时、分类占比、实践比例、周学时上限、学分折算、先修课存在和学期、"
          "类别枚举、考核方式、重名、学制、负数都对。")
    return 0


COURSES = [
    # (课程名称, 类别, 学时, 学分, 考核方式, 学期, 先修课, 实践学时)
    ("思想道德与法治", "公共基础", 48, 3, "考试", 1, "", None),
    ("毛泽东思想和中国特色社会主义理论体系概论", "公共基础", 32, 2, "考试", 2, "", None),
    ("形势与政策", "公共基础", 16, 1, "考查", 1, "", None),
    ("体育", "公共基础", 72, 4, "考查", 2, "", None),
    ("体育", "公共基础", 36, 2, "考查", 4, "", None),
    ("大学英语", "公共基础", 128, 6, "考试", 1, "", None),
    ("高等数学", "公共基础", 96, 5, "考试", 1, "", None),
    ("信息技术基础", "公共基础", 64, 4, "考查", 1, "", None),
    ("大学生心理健康教育", "公共基础", 32, 2, "考查", 1, "", None),
    ("劳动教育", "公共基础", 16, 1, "考查", 3, "", None),
    ("军事理论", "公共基础", 36, 2, "考查", 1, "", None),
    ("程序设计基础", "专业核心", 128, 7, "考试", 1, "", None),
    ("数据库应用", "专业核心", 96, 5, "考试", 2, "程序设计基础", None),
    ("网络技术基础", "专业核心", 96, 5, "考试", 2, "程序设计基础", None),
    ("Web 应用开发", "专业核心", 128, 7, "考试", 3, "数据库应用", None),
    ("移动应用开发", "专业核心", 96, 5, "考查", 3, "程序设计基础", None),
    ("软件测试", "专业核心", 64, 3, "考查", 4, "Web 应用开发", None),
    ("信息安全技术", "专业核心", 64, 4, "考查", 4, "网络技术基础", None),
    ("人工智能导论", "专业拓展", 48, 3, "考查", 5, "程序设计基础", None),
    ("大数据技术", "专业拓展", 48, 3, "考查", 5, "数据仓库技术", None),
    ("项目管理", "专业选修", 32, 2, "考查", 5, "", None),
    ("职业素养", "专业拓展", 32, 2, "考查", 4, "项目管理", None),
    ("认识实习", "实习实训", 60, 3, "", 2, "", None),
    ("综合实训", "实习实训", 240, 13, "考查", 5, "Web 应用开发", None),
    ("顶岗实习", "实习实训", 720, 40, "考查", 6, "", None),
    ("毕业设计", "实习实训", 240, 13, "考查", 7, "综合实训", None),
    ("创新创业实践", "专业拓展", 32, -1, "考查", 3, "", None),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd()
    if out.suffix.lower() == ".xlsx":
        out = out.parent
    out.mkdir(parents=True, exist_ok=True)

    head_fill = PatternFill("solid", fgColor="DCE6F1")

    p = hk.new_path(out / "专业信息.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "专业信息"
    ws["A1"] = "专业信息（示例：计算机应用技术，三年制）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["专业名称", "学制年", "总学时", "周学时", "学期数"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for j, v in enumerate(["计算机应用技术", 3, 2800, 24, 6], 1):
        ws.cell(4, j, v)
    for j, w in enumerate([20, 10, 10, 10, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这里故意留的问题"
    ws2["A1"].font = Font(bold=True, size=12)
    for i, t in enumerate([
        "总学时写 2800，课程清单实际排了 2700 → 差 100，核对表报 ✘。",
        "周学时写 24，上限 = 2800 ÷ 6 学期 ÷ 20 周 = 23.33 → 超了 0.67，报 ⚠。",
        "一格一项也能认：把「总学时：2800」写在 A 列、值写在 B 列也行。",
    ], 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 86
    wb.save(str(p))

    c2 = hk.new_path(out / "课程清单.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "课程清单"
    ws["A1"] = "课程清单（示例，课程、学时、学分都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["课程名称", "类别", "学时", "学分", "考核方式", "开课学期", "先修课", "实践学时"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(COURSES, 4):
        for j, v in enumerate(r, 1):
            if v is None:
                continue
            ws.cell(i, j, v)
    for j, w in enumerate([40, 12, 8, 8, 10, 10, 22, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        f"{len(COURSES)} 门课，学时合计 2700，学分合计 147（创新创业实践的 −1 学分按 0 计）。",
        "总学时对不上：专业信息写 2800，课程排了 2700。",
        "公共基础占比不足：576 ÷ 2700 = 21.3%，低于 25%。",
        "周学时超限：表里 24 > 2800 ÷ 6 ÷ 20 = 23.33。",
        "学分不符：大学英语 128 学时写 6 学分（应 7.11）、软件测试 64 学时写 3 学分（应 3.56）。",
        "先修课倒序：职业素养在第 4 学期，先修课项目管理在第 5 学期。",
        "先修课不存在：大数据技术写「数据仓库技术」，清单里没有这门课。",
        "类别不认识：项目管理写「专业选修」，不在四类里。",
        "考核方式为空：认识实习没写考核方式。",
        "课程重名：体育出现了两次（第 2、第 4 学期）。",
        "学期超出学制：毕业设计排在第 7 学期，学制只有 6 学期。",
        "学分为负：创新创业实践 −1 学分。",
        "跑 plan 专业信息.xlsx 课程清单.xlsx 看核对表。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
        ws2.cell(i, 1).alignment = Alignment(wrap_text=True, vertical="top")
    ws2.column_dimensions["A"].width = 86
    wb.save(str(c2))

    print(f"已存：{p}")
    print(f"已存：{c2}（{len(COURSES)} 门课 + 说明）")
    print("故意留的：总学时差 100、公共基础 21.3%、周学时超限、2 门学分不符、先修课倒序 1 门、"
          "先修课不存在 1 门、类别不认识 1 门、考核方式空 1 门、重名 1 组、学期超学制 1 门、学分负 1 门。")
    print("\n接着跑：plan 专业信息.xlsx 课程清单.xlsx")
    print("　　　　check 专业信息.xlsx 课程清单.xlsx　（只看检查结果，不写文件）")
    print("　　　　check　（内置例子自检）")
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
        if _D("64") / _D("18") < _D("3.5") or _D("64") / _D("18") > _D("3.6"):
            ok = False
            print("Decimal 算得不对，Python 环境有问题")
    except Exception:  # noqa: BLE001
        ok = False
        print("标准库 decimal 用不了")
    print("只用 openpyxl 和标准库，不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="zj.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def add_common(c):
        c.add_argument("--sheet", help="课程清单在 Excel 的第几张表")
        c.add_argument("--hours-per-credit", default=str(HOURS_PER_CREDIT), help="多少学时算 1 学分，默认 18")
        c.add_argument("--credit-tol", default=str(CREDIT_TOL), help="学分差多少以内算对，默认 0.5")
        c.add_argument("--min-public", default=str(MIN_PUBLIC), help="公共基础占多少起步，默认 0.25")
        c.add_argument("--min-practice", default=str(MIN_PRACTICE), help="实践学时占多少起步，默认 0.4")
        c.add_argument("--core-practice", default=str(CORE_PRACTICE),
                       help="专业核心课里按多少折算实践学时，默认 0.3")
        c.add_argument("--weeks", default=str(WEEKS), help="每学期教学周，默认 20")

    c = s.add_parser("plan", help="主命令：核对课程标准，出学时分配表、课程标准清单、核对表")
    c.add_argument("profile", help="专业信息 Excel（专业名称、学制、总学时、周学时、学期数）")
    c.add_argument("courses", help="课程清单 Excel（一行一门课）")
    add_common(c)
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带参数：内置例子自检；带两个文件：只检查不出文件")
    c.add_argument("profile", nargs="?", help="专业信息 Excel（不写就跑内置自检）")
    c.add_argument("courses", nargs="?", help="课程清单 Excel")
    add_common(c)
    c.add_argument("--strict", action="store_true", help="有 ✘ 时退出码 1")

    c = s.add_parser("sample", help="造示例：专业信息.xlsx + 课程清单.xlsx（27 门课，带问题）")
    c.add_argument("--out", help="存到哪个目录")
    return hk.run(p, {"plan": cmd_plan, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
