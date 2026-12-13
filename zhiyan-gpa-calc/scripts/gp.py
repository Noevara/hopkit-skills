"""绩点计算：读成绩表（学号、姓名、班级、课程、学分、成绩 百分制/等级制、课程性质、是否重修、学期），
按标准 4.0、改进 4.0、北大 4.0、五分制算学分加权平均分和 GPA、必修 GPA，按班和全体排名（同分并列），
标挂科和重修；出绩点排名 Excel 和个人成绩单 Excel。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import random
import re
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("绩点按表里的成绩和学分、按所选算法算；各校折算口径不同（等级制换算、重修取分、哪些课不计入），"
            "保研、评奖、出国以教务处和目标院校的口径为准。")

# ---------- 算法 ----------


def gp_std4(x):
    """标准 4.0：90–100=4，80–89=3，70–79=2，60–69=1，60 以下 0"""
    if x >= 90:
        return 4.0
    if x >= 80:
        return 3.0
    if x >= 70:
        return 2.0
    if x >= 60:
        return 1.0
    return 0.0


def gp_imp4(x):
    """改进 4.0：85–100=4，75–84=3，60–74=2，60 以下 0"""
    if x >= 85:
        return 4.0
    if x >= 75:
        return 3.0
    if x >= 60:
        return 2.0
    return 0.0


def gp_pku4(x):
    """北大 4.0：GPA = 4 − 3 ×（100 − x）² ÷ 1600，60 分以下 0"""
    if x < 60:
        return 0.0
    return 4 - 3 * (100 - x) ** 2 / 1600


def gp_five(x):
    """五分制：（x − 50）÷ 10，60 分以下 0，最高 5"""
    if x < 60:
        return 0.0
    return min((x - 50) / 10, 5.0)


ALGOS = {
    "std4": ("标准4.0", gp_std4, "90–100=4.0，80–89=3.0，70–79=2.0，60–69=1.0，60 以下 0"),
    "imp4": ("改进4.0", gp_imp4, "85–100=4.0，75–84=3.0，60–74=2.0，60 以下 0"),
    "pku4": ("北大4.0", gp_pku4, "x≥60 时 4 − 3×(100−x)²÷1600，60 以下 0（100 分 4.0，90 分 3.81，60 分 1.0）"),
    "five": ("五分制", gp_five, "x≥60 时 (x−50)÷10，60 以下 0（100 分 5.0，85 分 3.5，60 分 1.0）"),
}
ALGO_KEYS = list(ALGOS)

DEFAULT_GRADES = {"优": 95, "良": 85, "中": 75, "及格": 65, "不及格": 50,
                  "A": 95, "B": 85, "C": 75, "D": 65, "E": 50, "F": 50}
GRADE_SYN = {"优秀": "优", "良好": "良", "中等": "中"}
PASSFAIL_PASS = ("合格", "通过", "pass", "p")
PASSFAIL_FAIL = ("不合格", "不通过", "fail", "np")
ZERO_WORDS = ("缺考", "旷考", "作弊", "违纪", "取消资格", "零分")
SKIP_WORDS = ("免修", "免考", "缓考", "待定", "未录入", "未考", "在修", "-", "—", "/")

PASS_LINE = 60
RETAKE_POLICY = {"max": "取最高分", "first": "取首次成绩", "last": "取最近一次", "all": "每次都计入"}

ALIASES = {
    "sid": ("学号", "学生编号", "学籍号", "考号", "学生学号", "工号", "编号"),
    "name": ("姓名", "学生姓名", "名字", "学生"),
    "cls": ("班级", "行政班", "班级名称", "专业班级", "所在班级", "班"),
    "course": ("课程", "课程名称", "课程名", "科目", "科目名称", "课名"),
    "credit": ("学分", "课程学分"),
    "score": ("成绩", "总评", "总评成绩", "最终成绩", "期末总评", "分数", "得分", "总成绩", "期末成绩"),
    "type": ("课程性质", "课程类别", "课程类型", "修读类别", "课程属性", "性质", "类别"),
    "retake": ("是否重修", "重修", "重修标记", "考试性质", "修读方式", "重修重考", "考试类型"),
    "term": ("学期", "学年学期", "开课学期", "修读学期", "学年"),
    "note": ("备注", "说明"),
}
ROLE_ORDER = ["sid", "name", "cls", "type", "course", "credit", "score", "retake", "term", "note"]
ROLE_NAME = {"sid": "学号", "name": "姓名", "cls": "班级", "course": "课程", "credit": "学分", "score": "成绩",
             "type": "课程性质", "retake": "是否重修", "term": "学期", "note": "备注"}

# ---------- 表头 ----------


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers):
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
            if i in used or not h:
                continue
            hit = [a for a in ALIASES[role] if len(a) > 1 and a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def score_cols(cols):
    return len(cols) + sum(4 for r in ("sid", "name", "course", "credit", "score") if r in cols)


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r)
        sc = score_cols(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        import csv
        import io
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
                out.append((name, rows[:50000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


# ---------- 取值 ----------


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace(" ", "").replace("　", "")
    s = s.replace("分", "")
    if re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s):
        return float(s)
    return None


def cell_str(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def parse_grade_map(text):
    m = dict(DEFAULT_GRADES)
    if not text:
        return m
    for part in re.split(r"[,，;；\s]+", text.strip()):
        if not part:
            continue
        k, sep, v = part.partition("=")
        if not sep:
            raise hk.UserError(f"--grade-map 写法不对：{part}；要写成 优=95,良=85,中=75,及格=65,不及格=50")
        x = to_num(v)
        if x is None or not 0 <= x <= 100:
            raise hk.UserError(f"--grade-map 里「{k}」对应的分数要是 0–100 的数：{v}")
        m[k.strip()] = x
    return m


def parse_score(v, gmap):
    """返回 (百分制分数或 None, 种类, 说明)。种类：num 百分制、grade 等级制、zero 缺考按 0、skip 不计入、pf 二级制、bad 认不出"""
    if v is None or (isinstance(v, str) and not v.strip()):
        return None, "skip", "成绩空着"
    x = to_num(v)
    if x is not None:
        return x, "num", ""
    s = str(v).strip().replace(" ", "").replace("　", "")
    key = GRADE_SYN.get(s, s)
    for k in (key, key.upper(), s):
        if k in gmap:
            return float(gmap[k]), "grade", f"{s}→{gmap[k]:g}"
    low = s.lower()
    if low in PASSFAIL_FAIL:
        return None, "pf", f"二级制「{s}」不计入绩点（算挂科）"
    if low in PASSFAIL_PASS:
        return None, "pf", f"二级制「{s}」不计入绩点"
    if any(w in s for w in ZERO_WORDS):
        return 0.0, "zero", f"{s}按 0 分算"
    if any(w == s or (len(w) > 1 and w in s) for w in SKIP_WORDS):
        return None, "skip", f"{s}，不计入"
    return None, "bad", f"成绩「{s}」认不出"


def is_retake(v):
    s = cell_str(v).lower()
    if not s:
        return False
    if "重修" in s or "补考" in s or "重考" in s:
        return True
    return s in ("是", "y", "yes", "1", "√", "✓", "true", "t")


def is_required(t):
    t = str(t or "")
    return "必修" in t and "选" not in t.replace("必修", "")


# ---------- 读表 ----------


def parse_rows(rows, hrow, cols, gmap):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(cell_str(v) for v in row):
            continue
        sid = cell_str(g("sid"))
        if sid.startswith(("合计", "小计", "总计", "平均")):
            continue
        rec = {"row": i + 1, "sid": sid, "name": cell_str(g("name")), "cls": cell_str(g("cls")),
               "course": cell_str(g("course")), "type": cell_str(g("type")),
               "term": cell_str(g("term")), "note": cell_str(g("note")),
               "retake_raw": cell_str(g("retake")), "score_raw": cell_str(g("score"))}
        rec["retake"] = is_retake(g("retake"))
        rec["credit_raw"] = cell_str(g("credit"))
        rec["credit"] = to_num(g("credit"))
        rec["x"], rec["kind"], rec["why"] = parse_score(g("score"), gmap)
        rec["pf_fail"] = rec["kind"] == "pf" and rec["score_raw"].lower() in PASSFAIL_FAIL
        if rec["kind"] in ("num", "grade") and not 0 <= rec["x"] <= 100:
            rec["kind"], rec["why"], rec["x"] = "range", f"成绩 {rec['score_raw']} 超出 0–100，不计入", None
        out.append(rec)
    return out


def load(a, need_rows=True):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f, getattr(a, "sheet", None))
    best = None
    for name, rows in sheets:
        hrow, cols = find_header(rows)
        if hrow is None:
            continue
        sc = score_cols(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    if best is None:
        raise hk.UserError("没认出成绩表：表头至少要有 学号（或姓名）、课程、学分、成绩，表头放在前几行，别合并单元格")
    _, sheet, rows, hrow, cols = best
    for role in ("course", "credit", "score"):
        if role not in cols:
            raise hk.UserError(f"没认出「{ROLE_NAME[role]}」列：表头写成 {'/'.join(ALIASES[role][:3])}")
    if "sid" not in cols and "name" not in cols:
        raise hk.UserError("学号和姓名一列都没认出：至少要有一列区分学生")
    gmap = parse_grade_map(getattr(a, "grade_map", None))
    recs = parse_rows(rows, hrow, cols, gmap)
    if need_rows and not recs:
        raise hk.UserError("表头认出来了，但一行成绩也没读到")
    for r in recs:
        if not r["sid"]:
            r["sid"] = r["name"]  # 没有学号列时按姓名区分
    return f, sheet, cols, recs, gmap


# ---------- 计算 ----------


def term_key(r):
    m = re.findall(r"\d+", r["term"])
    return (tuple(int(x) for x in m) if m else (), r["row"])


def pick_attempts(attempts, policy):
    """同一学生同一门课多次成绩，按规则挑哪几次计入。返回计入的记录列表。"""
    usable = [r for r in attempts if r["x"] is not None]
    if not usable:
        return []
    if policy == "all":
        return usable
    ordered = sorted(usable, key=term_key)
    if policy == "first":
        return [ordered[0]]
    if policy == "last":
        return [ordered[-1]]
    return [max(ordered, key=lambda r: (r["x"], term_key(r)))]


def wavg(pairs):
    tot = sum(c for c, _ in pairs)
    if tot <= 0:
        return None
    return sum(c * v for c, v in pairs) / tot


def summarize(recs, policy="max", algo="std4", exclude_types=()):
    """按学生汇总。返回 (students 列表, 课程明细列表)。"""
    by_stu = {}
    for r in recs:
        by_stu.setdefault(r["sid"], []).append(r)
    students, detail = [], []
    for sid, rows in by_stu.items():
        names = [r["name"] for r in rows if r["name"]]
        clss = [r["cls"] for r in rows if r["cls"]]
        stu = {"sid": sid, "name": names[0] if names else "", "cls": clss[0] if clss else "",
               "rows": [], "fail_now": [], "fail_ever": [], "retakes": []}
        by_course = {}
        for r in rows:
            by_course.setdefault(r["course"], []).append(r)
        counted = []
        for course, att in by_course.items():
            chosen = pick_attempts(att, policy)
            chosen_ids = {id(r) for r in chosen}
            excl = any(w and w in (att[0]["type"] or "") for w in exclude_types)
            multi = len(att) > 1 or any(r["retake"] for r in att)
            if multi:
                stu["retakes"].append(course)
            ever_fail = any((r["x"] is not None and r["x"] < PASS_LINE) or r["pf_fail"] for r in att)
            best = max([r["x"] for r in att if r["x"] is not None], default=None)
            now_fail = (best is None and any(r["pf_fail"] for r in att)
                        and not any(r["kind"] == "pf" and not r["pf_fail"] for r in att)) \
                or (best is not None and best < PASS_LINE)
            if ever_fail:
                stu["fail_ever"].append(course)
            if now_fail:
                stu["fail_now"].append(course)
            for r in sorted(att, key=term_key):
                use = id(r) in chosen_ids and not excl and r["credit"] is not None and r["credit"] > 0
                why = r["why"]
                if r["x"] is not None and id(r) not in chosen_ids:
                    why = (why + "；" if why else "") + f"重修规则「{RETAKE_POLICY[policy]}」没选这一次"
                if excl and r["x"] is not None:
                    why = (why + "；" if why else "") + f"课程性质「{r['type']}」按设置不计入"
                if r["x"] is not None and (r["credit"] is None or r["credit"] <= 0):
                    why = (why + "；" if why else "") + "学分认不出或不是正数，不计入"
                d = dict(r)
                d["use"] = use
                d["why2"] = why
                d["gps"] = {k: (ALGOS[k][1](r["x"]) if r["x"] is not None else None) for k in ALGO_KEYS}
                d["fail"] = (r["x"] is not None and r["x"] < PASS_LINE) or r["pf_fail"]
                d["multi"] = multi
                stu["rows"].append(d)
                detail.append(d)
                if use:
                    counted.append(d)
        stu["credits"] = sum(d["credit"] for d in counted)
        stu["avg"] = wavg([(d["credit"], d["x"]) for d in counted])
        stu["gpa"] = {k: wavg([(d["credit"], d["gps"][k]) for d in counted]) for k in ALGO_KEYS}
        req = [d for d in counted if is_required(d["type"])]
        stu["req_credits"] = sum(d["credit"] for d in req)
        stu["req_avg"] = wavg([(d["credit"], d["x"]) for d in req])
        stu["req_gpa"] = wavg([(d["credit"], d["gps"][algo]) for d in req])
        stu["fail_credits"] = sum(next((r["credit"] or 0 for r in stu["rows"] if r["course"] == c), 0)
                                  for c in stu["fail_now"])
        students.append(stu)
    return students, detail


def rank_values(vals, digits):
    """竞赛排名：同分并列，下一名跳号（3.5、3.5、3.2 → 1、1、3）。None 不排名。"""
    rv = [None if v is None else round(v, digits) for v in vals]
    out = []
    for v in rv:
        if v is None:
            out.append(None)
        else:
            out.append(1 + sum(1 for w in rv if w is not None and w > v))
    return out


def rank_key(stu, by, algo):
    if by == "score":
        return stu["avg"]
    if by == "req":
        return stu["req_gpa"]
    return stu["gpa"][algo]


def apply_rank(students, by, algo, digits):
    vals = [rank_key(s, by, algo) for s in students]
    for s, rk in zip(students, rank_values(vals, digits)):
        s["rank_all"] = rk
    for c in dict.fromkeys(s["cls"] for s in students):
        grp = [s for s in students if s["cls"] == c]
        for s, rk in zip(grp, rank_values([rank_key(x, by, algo) for x in grp], digits)):
            s["rank_cls"] = rk
            s["cls_n"] = len(grp)
    students.sort(key=lambda s: (s["cls"], s["rank_cls"] if s["rank_cls"] is not None else 10 ** 9, s["sid"]))


# ---------- 检查 ----------


def validate(recs):
    prob = []

    def add(lv, r, what, fix):
        prob.append((lv, f"{r['sid'] or '—'} {r['name']}".strip(), r["row"], what, fix))

    for r in recs:
        if not r["sid"]:
            add("✘", r, "学号和姓名都空着", "补上学号；没有学号就至少写姓名")
        if not r["course"]:
            add("✘", r, "课程名空着", "补上课程名，不然重修合并不了")
        if r["credit"] is None:
            add("✘", r, f"学分「{r['credit_raw']}」认不出", "学分写成数字，如 3 或 1.5")
        elif r["credit"] <= 0:
            add("⚠", r, f"学分是 {r['credit_raw']}", "0 学分的课不计入绩点；确实是 0 学分可以不改")
        if r["kind"] == "bad":
            add("✘", r, r["why"], "写成百分制数字，或 优/良/中/及格/不及格；"
                "学校有别的等级写法用 --grade-map 加上，如 --grade-map 良+=88")
        elif r["kind"] == "range":
            add("✘", r, r["why"], "按成绩单改正；不是百分制的先换算成百分制")
        elif r["kind"] == "zero":
            add("·", r, r["why"], "缺考、作弊按 0 分计入；学校另有规定就改成实际成绩")
        elif r["kind"] == "pf" and r["pf_fail"]:
            add("·", r, r["why"], "二级制课程默认不计入绩点；学校要算就用 --grade-map 合格=75,不合格=50")
        elif r["kind"] == "skip":
            add("·", r, r["why"], "这门不计入绩点；缓考考完后补上成绩再跑")
    pf = [r for r in recs if r["kind"] == "pf" and not r["pf_fail"]]
    if pf:
        cs = "、".join(dict.fromkeys(r["course"] for r in pf))
        prob.append(("·", f"{len(pf)} 行", pf[0]["row"], f"二级制成绩（合格/通过）不计入绩点：{cs}",
                     "学校要把二级制算进绩点就用 --grade-map 合格=75"))
    names = {}
    for r in recs:
        if r["sid"] and r["name"]:
            names.setdefault(r["sid"], set()).add(r["name"])
    for sid, ns in names.items():
        if len(ns) > 1:
            r = next(x for x in recs if x["sid"] == sid)
            add("⚠", r, f"同一学号对应了几个姓名：{'、'.join(sorted(ns))}", "核对学号是不是抄错了，一个学号只对应一个人")
    credits = {}
    for r in recs:
        if r["course"] and r["credit"] is not None:
            credits.setdefault(r["course"], {}).setdefault(r["credit"], r)
    for c, m in credits.items():
        if len(m) > 1:
            r = list(m.values())[-1]
            add("⚠", r, f"课程「{c}」出现了不同学分：{'、'.join(f'{k:g}' for k in m)}",
                "同名课程学分应该一致；确实是不同的课就把课程名区分开")
    seen = {}
    for r in recs:
        if r["sid"] and r["course"]:
            seen.setdefault((r["sid"], r["course"]), []).append(r)
    for (sid, c), rs in seen.items():
        if len(rs) > 1 and not any(x["retake"] for x in rs[1:]):
            add("⚠", rs[-1], f"同一学生「{c}」有 {len(rs)} 条成绩，但没标重修",
                "是重修就在「是否重修」填 是；是重复录入就删掉一行（现在按重修规则处理）")
    return prob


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,.]+", str(v)) is not None))
                       for i, v in enumerate(r)))


def f2(v, n=2):
    return "—" if v is None else f"{v:.{n}f}"


# ---------- Excel ----------


def _styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="BFBFBF")
    return {
        "head": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "grey": PatternFill("solid", fgColor="EDEDED"),
        "bold": Font(bold=True),
        "title": Font(bold=True, size=14),
        "center": Alignment(horizontal="center", vertical="center"),
        "wrap": Alignment(wrap_text=True, vertical="top"),
        "border": Border(left=thin, right=thin, top=thin, bottom=thin),
    }


def _sheet(ws, head, rows, widths, st, fmts=None, start=1):
    from openpyxl.utils import get_column_letter
    fmts = fmts or {}
    for j, h in enumerate(head, 1):
        c = ws.cell(start, j, h)
        c.font = st["bold"]
        c.fill = st["head"]
        c.alignment = st["center"]
    for i, r in enumerate(rows, start + 1):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j - 1 in fmts and isinstance(v, (int, float)):
                c.number_format = fmts[j - 1]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(start + 1, 3)


def write_rank_xlsx(out, students, detail, opts, meta):
    from openpyxl import Workbook
    st = _styles()
    algo, dg = opts["algo"], opts["digits"]
    wb = Workbook()
    ws = wb.active
    ws.title = "排名表"
    head = ["班级", "学号", "姓名", "计入学分", "加权平均分"] + [ALGOS[k][0] for k in ALGO_KEYS] + \
        ["必修学分", "必修加权分", f"必修GPA（{ALGOS[algo][0]}）", "挂科门数", "挂科学分", "曾挂科门数",
         "重修门数", "班排名", "班人数", "全体排名"]
    rows = []
    for s in students:
        rows.append([s["cls"], s["sid"], s["name"], s["credits"],
                     None if s["avg"] is None else round(s["avg"], 2)]
                    + [None if s["gpa"][k] is None else round(s["gpa"][k], dg) for k in ALGO_KEYS]
                    + [s["req_credits"], None if s["req_avg"] is None else round(s["req_avg"], 2),
                       None if s["req_gpa"] is None else round(s["req_gpa"], dg),
                       len(s["fail_now"]), s["fail_credits"], len(s["fail_ever"]), len(s["retakes"]),
                       s["rank_cls"], s["cls_n"], s["rank_all"]])
    gfmt = "0." + "0" * dg
    fm = {4: "0.00", 10: "0.00", 11: gfmt}
    fm.update({5 + i: gfmt for i in range(len(ALGO_KEYS))})
    _sheet(ws, head, rows, [12, 12, 9, 9, 10, 9, 9, 9, 9, 9, 10, 14, 8, 8, 9, 8, 7, 7, 8], st, fm)
    for i, s in enumerate(students, 2):
        if s["fail_now"]:
            for j in (13, 14):
                ws.cell(i, j).fill = st["red"]
        if s["rank_cls"] is not None and sum(1 for x in students if x["cls"] == s["cls"]
                                             and x["rank_cls"] == s["rank_cls"]) > 1:
            ws.cell(i, 17).fill = st["yellow"]
    n = len(rows) + 3
    for k, line in enumerate(meta):
        ws.cell(n + k, 1, line)

    ws2 = wb.create_sheet("课程明细")
    head2 = ["班级", "学号", "姓名", "学期", "课程", "课程性质", "学分", "原始成绩", "折算百分制"] + \
        [ALGOS[k][0] for k in ALGO_KEYS] + ["是否重修", "是否计入", "挂科", "说明"]
    rows2 = []
    order = {s["sid"]: i for i, s in enumerate(students)}
    det = sorted(detail, key=lambda d: (order.get(d["sid"], 0), d["course"], term_key(d)))
    for d in det:
        rows2.append([d["cls"], d["sid"], d["name"], d["term"], d["course"], d["type"],
                      d["credit"] if d["credit"] is not None else d["credit_raw"], d["score_raw"], d["x"]]
                     + [None if d["gps"][k] is None else round(d["gps"][k], 4) for k in ALGO_KEYS]
                     + ["是" if d["retake"] else "", "计入" if d["use"] else "不计入",
                        "挂科" if d["fail"] else "", d["why2"]])
    _sheet(ws2, head2, rows2, [12, 12, 9, 12, 16, 9, 6, 9, 9, 8, 8, 8, 8, 8, 8, 6, 40], st,
           {9: "0.0###", 10: "0.0###", 11: "0.0###", 12: "0.0###"})
    for i, d in enumerate(det, 2):
        if d["fail"]:
            ws2.cell(i, 8).fill = st["red"]
            ws2.cell(i, 16).fill = st["red"]
        if not d["use"]:
            ws2.cell(i, 15).fill = st["grey"]

    ws3 = wb.create_sheet("挂科与重修")
    head3 = ["班级", "学号", "姓名", "课程", "课程性质", "学分", "各次成绩（按学期）", "计入成绩", "现状"]
    rows3 = []
    for s in students:
        for c in dict.fromkeys(s["fail_ever"] + s["retakes"]):
            att = sorted([d for d in s["rows"] if d["course"] == c], key=term_key)
            used = [d for d in att if d["use"]]
            state = "仍未通过" if c in s["fail_now"] else ("重修已通过" if c in s["fail_ever"] else "重修（刷分）")
            rows3.append([s["cls"], s["sid"], s["name"], c, att[0]["type"], att[0]["credit"],
                          "、".join(f"{d['term'] + ' ' if d['term'] else ''}{d['score_raw']}" for d in att),
                          "、".join(f"{d['x']:g}" for d in used) or "—", state])
    _sheet(ws3, head3, rows3, [12, 12, 9, 16, 9, 6, 36, 10, 12], st)
    for i, r in enumerate(rows3, 2):
        if r[-1] == "仍未通过":
            ws3.cell(i, 9).fill = st["red"]

    ws4 = wb.create_sheet("算法说明")
    lines = [("算法", "规则")] + [(ALGOS[k][0], ALGOS[k][2]) for k in ALGO_KEYS] + [
        ("加权平均分", "Σ(学分 × 百分制成绩) ÷ Σ学分"),
        ("GPA", "Σ(学分 × 单科绩点) ÷ Σ学分"),
        ("必修 GPA", f"只算课程性质含「必修」的课，按 {ALGOS[algo][0]}"),
        ("等级制换算", "、".join(f"{k}={v:g}" for k, v in opts["gmap"].items())),
        ("二级制", "合格/通过、不合格/不通过默认不计入绩点（不合格算挂科）；要计入用 --grade-map 合格=75"),
        ("缺考、作弊", "按 0 分计入；免修、缓考、空成绩不计入"),
        ("重修", f"同一学生同一门课多条成绩：{RETAKE_POLICY[opts['policy']]}（--retake 可改 max/first/last/all）"),
        ("挂科", "计入的最高成绩低于 60 算挂科；任何一次低于 60 算曾挂科"),
        ("排名", f"按 {opts['rank_label']} 从高到低，四舍五入到显示位数后相同的并列，下一名跳号"),
        ("不计入的课程性质", "、".join(opts["exclude"]) or "无"),
        ("说明", DISCLAIM),
    ]
    for i, (k, v) in enumerate(lines, 1):
        ws4.cell(i, 1, k).font = st["bold"]
        ws4.cell(i, 2, v).alignment = st["wrap"]
    ws4.column_dimensions["A"].width = 16
    ws4.column_dimensions["B"].width = 90
    wb.save(str(out))


def write_transcript_xlsx(out, students, opts):
    from openpyxl import Workbook
    from openpyxl.worksheet.pagebreak import Break
    st = _styles()
    algo, dg = opts["algo"], opts["digits"]
    wb = Workbook()
    ws = wb.active
    ws.title = "个人成绩单"
    widths = [14, 18, 10, 8, 10, 10, 10, 16]
    from openpyxl.utils import get_column_letter
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    r = 1
    for s in students:
        ws.cell(r, 1, f"成绩单　{s['name']}（{s['sid']}）　{s['cls']}").font = st["title"]
        r += 1
        head = ["学期", "课程", "课程性质", "学分", "成绩", "百分制", ALGOS[algo][0], "说明"]
        for j, h in enumerate(head, 1):
            c = ws.cell(r, j, h)
            c.font = st["bold"]
            c.fill = st["head"]
            c.border = st["border"]
        r += 1
        for d in sorted(s["rows"], key=lambda d: (term_key(d), d["course"])):
            vals = [d["term"], d["course"], d["type"], d["credit"], d["score_raw"], d["x"],
                    None if d["gps"][algo] is None else round(d["gps"][algo], 4),
                    ("挂科" if d["fail"] else "") + ("" if d["use"] else ("；" if d["fail"] else "") + "不计入")]
            for j, v in enumerate(vals, 1):
                c = ws.cell(r, j, v)
                c.border = st["border"]
                if d["fail"] and j == 5:
                    c.fill = st["red"]
            r += 1
        lines = [f"计入学分 {s['credits']:g}　加权平均分 {f2(s['avg'])}　"
                 + "　".join(f"{ALGOS[k][0]} {f2(s['gpa'][k], dg)}" for k in ALGO_KEYS),
                 f"必修学分 {s['req_credits']:g}　必修加权分 {f2(s['req_avg'])}　必修 GPA（{ALGOS[algo][0]}）"
                 f"{f2(s['req_gpa'], dg)}　班排名 {s['rank_cls'] or '—'}/{s['cls_n']}　全体排名 {s['rank_all'] or '—'}",
                 f"挂科 {len(s['fail_now'])} 门" + (f"（{'、'.join(s['fail_now'])}）" if s["fail_now"] else "")
                 + f"　重修 {len(s['retakes'])} 门" + (f"（{'、'.join(s['retakes'])}）" if s["retakes"] else "")]
        for line in lines:
            ws.cell(r, 1, line).font = st["bold"]
            r += 1
        ws.cell(r, 1, f"重修规则：{RETAKE_POLICY[opts['policy']]}；排名依据：{opts['rank_label']}。{DISCLAIM}")
        r += 1
        ws.row_breaks.append(Break(id=r))
        r += 1
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToHeight = 0
    wb.save(str(out))


# ---------- 命令 ----------


def options(a):
    algo = a.algo
    by = a.rank_by
    label = {"score": "加权平均分", "req": f"必修 GPA（{ALGOS[algo][0]}）"}.get(by, f"GPA（{ALGOS[algo][0]}）")
    exclude = [x for x in re.split(r"[,，、\s]+", a.exclude_type or "") if x]
    return {"algo": algo, "by": by, "policy": a.retake, "digits": a.digits, "rank_label": label, "exclude": exclude}


def cmd_calc(a):
    f, sheet, cols, recs, gmap = load(a)
    opts = options(a)
    opts["gmap"] = gmap
    students, detail = summarize(recs, opts["policy"], opts["algo"], opts["exclude"])
    apply_rank(students, opts["by"], opts["algo"], opts["digits"] if opts["by"] != "score" else 2)
    prob = validate(recs)
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "绩点排名.xlsx")
    x2 = hk.new_path(out_dir / "个人成绩单.xlsx")
    meta = [f"数据来源：{f.name}（工作表「{sheet}」），{len(recs)} 行成绩、{len(students)} 名学生",
            f"主算法 {ALGOS[opts['algo']][0]}，排名依据 {opts['rank_label']}，重修 {RETAKE_POLICY[opts['policy']]}",
            DISCLAIM]
    write_rank_xlsx(x1, students, detail, opts, meta)
    write_transcript_xlsx(x2, students, opts)

    print(f"读表：{f.name}（工作表「{sheet}」）　{len(recs)} 行成绩，{len(students)} 名学生，"
          f"{len({s['cls'] for s in students})} 个班")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    print(f"主算法 {ALGOS[opts['algo']][0]}　排名依据 {opts['rank_label']}　重修 {RETAKE_POLICY[opts['policy']]}"
          + (f"　不计入：{'、'.join(opts['exclude'])}" if opts["exclude"] else ""))
    print()
    dg = opts["digits"]
    for c in dict.fromkeys(s["cls"] for s in students):
        grp = [s for s in students if s["cls"] == c]
        print(f"【{c or '未填班级'}】{len(grp)} 人（前 10 名）")
        rows = [[s["rank_cls"] or "—", s["sid"], s["name"], f"{s['credits']:g}", f2(s["avg"])]
                + [f2(s["gpa"][k], dg) for k in ALGO_KEYS] + [f2(s["req_gpa"], dg), len(s["fail_now"])]
                for s in grp[:10]]
        print_table(["名次", "学号", "姓名", "学分", "加权分"] + [ALGOS[k][0] for k in ALGO_KEYS]
                    + ["必修GPA", "挂科"], rows)
        ties = {}
        for s in grp:
            ties.setdefault(s["rank_cls"], []).append(s["name"])
        tl = [f"第 {k} 名：{'、'.join(v)}" for k, v in ties.items() if k is not None and len(v) > 1]
        if tl:
            print("  并列：" + "；".join(tl))
        print()
    fails = [(s, c) for s in students for c in s["fail_now"]]
    print(f"挂科未通过 {len(fails)} 门次" + ("：" + "、".join(f"{s['name']}·{c}" for s, c in fails[:12])
                                          + ("…" if len(fails) > 12 else "") if fails else ""))
    rt = [(s, c) for s in students for c in s["retakes"]]
    if rt:
        print(f"有重修记录 {len(rt)} 门次：" + "、".join(f"{s['name']}·{c}" for s, c in rt[:12]))
    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条" + ("（跑 check 成绩表 看怎么改）" if bad or warn else ""))
    print("\n已生成：")
    print(f"  {x1}")
    print("    4 张表：排名表（各算法 GPA、必修 GPA、班排名、全体排名）、课程明细、挂科与重修、算法说明")
    print(f"  {x2}")
    print("    每人一页：各门课成绩、绩点、汇总和排名，可直接打印")
    print("\n" + DISCLAIM)
    return 0


def selftest():
    """内置小例子，手算结果和脚本结果对一遍"""
    gmap = dict(DEFAULT_GRADES)
    ok, n = True, 0

    def eq(what, got, want, tol=0.0005):
        nonlocal ok, n
        n += 1
        good = (got == want) if not isinstance(want, float) else (got is not None and abs(got - want) <= tol)
        print(f"  {'✔' if good else '✘'} {what}：{got if not isinstance(got, float) else round(got, 4)}"
              f"（应为 {want}）")
        ok = ok and good

    def rec(sid, course, credit, score, typ="必修", retake=False, term="2025-2026-1", row=0):
        x, kind, why = parse_score(score, gmap)
        return {"row": row, "sid": sid, "name": sid, "cls": "测试班", "course": course, "type": typ,
                "term": term, "note": "", "retake_raw": "是" if retake else "", "score_raw": str(score),
                "retake": retake, "credit_raw": str(credit), "credit": float(credit), "x": x, "kind": kind,
                "why": why, "pf_fail": False}

    print("例 1：A 3 学分 95 分、B 2 学分 82 分、C 1 学分 55 分")
    rs = [rec("甲", "A", 3, 95), rec("甲", "B", 2, 82), rec("甲", "C", 1, 55, typ="选修")]
    s = summarize(rs)[0][0]
    eq("加权平均分 (285+164+55)/6", s["avg"], 84.0)
    eq("标准 4.0 (12+6+0)/6", s["gpa"]["std4"], 3.0)
    eq("北大 4.0 A=4−3·25/1600", gp_pku4(95), 3.953125, 1e-9)
    eq("北大 4.0 B=4−3·324/1600", gp_pku4(82), 3.3925, 1e-9)
    eq("北大 4.0 (11.859+6.785+0)/6", s["gpa"]["pku4"], 3.107)
    eq("改进 4.0 (12+6+0)/6", s["gpa"]["imp4"], 3.0)
    eq("五分制 (13.5+6.4+0)/6", s["gpa"]["five"], 19.9 / 6)
    eq("必修 GPA 只算 A、B：(12+6)/5", s["req_gpa"], 3.6)
    eq("挂科门数（C 55 分）", len(s["fail_now"]), 1)

    print("例 2：等级制 优/良/中/及格/不及格 → 95/85/75/65/50")
    for g, want_x, want_gp in (("优", 95.0, 4.0), ("良", 85.0, 3.0), ("中", 75.0, 2.0),
                               ("及格", 65.0, 1.0), ("不及格", 50.0, 0.0), ("优秀", 95.0, 4.0)):
        x = parse_score(g, gmap)[0]
        eq(f"{g} → {want_x:g} 分 → 标准 4.0", (x, gp_std4(x)), (want_x, want_gp))
    gm2 = parse_grade_map("优=98,及格=60")
    eq("--grade-map 优=98 后 优 → 98", parse_score("优", gm2)[0], 98.0)

    print("例 3：重修，同一门 4 学分第一次 55、重修 72")
    rs = [rec("乙", "高数", 4, 55, term="2024-2025-1", row=1),
          rec("乙", "高数", 4, 72, retake=True, term="2024-2025-2", row=2),
          rec("乙", "英语", 2, 90, row=3)]
    for pol, want in (("max", (72 * 4 + 180) / 6), ("first", (55 * 4 + 180) / 6),
                      ("last", (72 * 4 + 180) / 6), ("all", (55 * 4 + 72 * 4 + 180) / 10)):
        s = summarize(rs, pol)[0][0]
        eq(f"重修规则 {pol} 加权平均分", s["avg"], want)
    s = summarize(rs, "max")[0][0]
    eq("取最高后现在没挂科、曾挂科 1 门", (len(s["fail_now"]), len(s["fail_ever"])), (0, 1))

    print("例 4：北大 4.0 和五分制的边界")
    eq("北大 100 分", gp_pku4(100), 4.0)
    eq("北大 60 分", gp_pku4(60), 1.0)
    eq("北大 59 分", gp_pku4(59), 0.0)
    eq("五分制 85 分", gp_five(85), 3.5)
    eq("标准 4.0 89.5 分（不四舍五入）", gp_std4(89.5), 3.0)

    print("例 5：排名同分并列、下一名跳号")
    eq("3.2、3.5、3.5、3.0", rank_values([3.2, 3.5, 3.5, 3.0], 3), [3, 1, 1, 4])
    eq("3.1234 和 3.1231 保留 3 位后并列", rank_values([3.1234, 3.1231, 2.0], 3), [1, 1, 3])
    print(f"\n{n} 项，{'全部通过' if ok else '有不通过的，算法有问题'}。")
    return ok


def cmd_check(a):
    ok = selftest()
    if not a.file:
        print("\n要查自己的成绩表：check 成绩表.xlsx")
        return 0 if ok else 1
    f, sheet, cols, recs, gmap = load(a, need_rows=False)
    prob = validate(recs)
    print(f"\n成绩表检查：{f.name}（工作表「{sheet}」）　{len(recs)} 行")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    for role in ("type", "retake", "cls"):
        if role not in cols:
            print(f"  ⚠ 没有「{ROLE_NAME[role]}」列：" + {"type": "必修 GPA 算不出", "retake": "重修只能按同一门课出现几次来认",
                                                     "cls": "只能出全体排名，没有班排名"}[role])
    for lv, head in (("✘", "必须改：不改绩点会算错"), ("⚠", "留意：可能录错"), ("·", "说明：这些按规则处理了")):
        items = [p for p in prob if p[0] == lv]
        print(f"\n{lv} {head}（{len(items)}）")
        for i, (_, who, rn, what, fix) in enumerate(items[:40], 1):
            print(f"  {i}. {who}（第 {rn} 行）　{what}")
            print(f"     怎么改：{fix}")
        if len(items) > 40:
            print(f"  ……还有 {len(items) - 40} 条")
    nb = sum(1 for p in prob if p[0] == "✘")
    print("\n" + ("先把 ✘ 改掉，再跑 calc。" if nb else "✘ 没有；可以跑 calc 出绩点和排名。"))
    return 0 if ok else 1


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    rnd = random.Random(15)
    courses = [("高等数学", 5, "必修"), ("大学英语", 3, "必修"), ("程序设计基础", 4, "必修"),
               ("线性代数", 3, "必修"), ("大学物理", 4, "必修"), ("体育", 1, "必修"),
               ("形势与政策", 1, "必修"), ("音乐鉴赏", 2, "公选")]
    first = "王李张刘陈杨赵黄周吴徐孙胡朱高林"
    given = ["子涵", "雨轩", "浩然", "欣怡", "梓萱", "宇航", "思远", "佳琪", "博文", "诗涵", "俊杰", "一诺",
             "明哲", "可馨", "嘉怡", "天佑"]
    rows = []
    for k in range(16):
        cls = "计科2401" if k < 8 else "计科2402"
        sid = f"2024{(1 if k < 8 else 2):02d}{k % 8 + 1:02d}"
        name = first[k] + given[k]
        base = rnd.gauss(80, 6)
        for c, cr, typ in courses:
            term = "2024-2025-1" if c in ("高等数学", "大学英语", "体育", "形势与政策") else "2024-2025-2"
            if c == "体育":
                score = rnd.choice(["优", "良", "良", "中", "优秀", "及格"])
            elif c == "形势与政策":
                score = "合格"
            else:
                score = int(max(45, min(99, round(base + rnd.gauss(0, 8)))))
            rows.append([sid, name, cls, term, c, typ, cr, score, "否", ""])
    nm = {r[0]: r[1] for r in rows}
    # 并列：让两名同学成绩完全一样
    for x, y in zip([r for r in rows if r[0] == "20240103"], [r for r in rows if r[0] == "20240104"]):
        y[7] = x[7]
    # 挂科 + 重修、缺考、缓考
    for r in rows:
        if r[0] == "20240105" and r[4] == "高等数学":
            r[7] = 52
        if r[0] == "20240206" and r[4] == "线性代数":
            r[7] = 48
        if r[0] == "20240202" and r[4] == "大学物理":
            r[7] = "缺考"
        if r[0] == "20240207" and r[4] == "音乐鉴赏":
            r[7] = "缓考"
    rows.append(["20240105", nm["20240105"], "计科2401", "2025-2026-1", "高等数学", "必修", 5, 74, "是", "重修"])
    rows.append(["20240206", nm["20240206"], "计科2402", "2025-2026-1", "线性代数", "必修", 3, 58, "是", "重修仍未过"])
    rows.append(["20240208", nm["20240208"], "计科2402", "2025-2026-1", "大学英语", "必修", 3, 91, "是", "刷分重修"])
    # 故意留的 6 处问题
    probs = []
    for r in rows:
        if r[0] == "20240106" and r[4] == "线性代数":
            r[6] = "三"
            probs.append(f"1. 20240106 {nm['20240106']}「线性代数」学分写成「三」，认不出")
        if r[0] == "20240107" and r[4] == "程序设计基础":
            r[7] = 105
            probs.append(f"2. 20240107 {nm['20240107']}「程序设计基础」成绩 105，超出 0–100")
        if r[0] == "20240201" and r[4] == "体育":
            r[7] = "良+"
            probs.append(f"3. 20240201 {nm['20240201']}「体育」成绩写成「良+」，认不出（可用 --grade-map 良+=88）")
        if r[0] == "20240203" and r[4] == "音乐鉴赏":
            r[1] = nm["20240203"][0] + "小" + nm["20240203"][2:]
            probs.append(f"4. 20240203 同一学号出现「{nm['20240203']}」和「{r[1]}」两个姓名")
        if r[0] == "20240204" and r[4] == "大学物理":
            r[6] = 3.5
            probs.append(f"5. 「大学物理」在 20240204 {nm['20240204']}这行写成 3.5 学分，其他人是 4")
    dup = next(r for r in rows if r[0] == "20240205" and r[4] == "大学英语")
    rows.append(list(dup))
    probs.append(f"6. 20240205 {nm['20240205']}「大学英语」录了两遍，没标重修")

    if a.out and Path(a.out).suffix.lower() == ".xlsx":
        out = hk.new_path(Path(a.out).expanduser())
    else:
        out = hk.new_path((Path(a.out).expanduser() if a.out else Path.cwd()) / "成绩表.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "成绩"
    head = ["学号", "姓名", "班级", "学期", "课程", "课程性质", "学分", "成绩", "是否重修", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
    for i, r in enumerate(rows, 2):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([11, 9, 11, 13, 14, 9, 6, 7, 9, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C2"
    wb.save(str(out))
    print(f"已存：{out}（{len(rows)} 行成绩，2 个班 16 名学生，8 门课）")
    print("里面有：体育是等级制（优/良/中/及格），形势与政策是二级制（合格），音乐鉴赏是公选课；"
          f"{nm['20240105']}高数 52 分、重修 74；{nm['20240206']}线代 48、重修 58 仍未过；"
          f"{nm['20240208']}英语刷分重修；{nm['20240103']}和{nm['20240104']}成绩一模一样，用来看并列排名；"
          f"{nm['20240202']}大学物理缺考，{nm['20240207']}音乐鉴赏缓考。")
    print("故意留了 6 处问题，用来试 check 能不能找出来：")
    for p in probs:
        print("  " + p)
    print(f"\n接着跑：check {out.name}　和　calc {out.name}")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读成绩表、能写绩点排名和成绩单 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("算法：" + "、".join(v[0] for v in ALGOS.values()) + "；都是内置公式，不需要别的包。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="gp.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("calc", help="算加权平均分、各算法 GPA、必修 GPA 和排名，出绩点排名和个人成绩单")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里哪一张表")
    c.add_argument("--algo", choices=ALGO_KEYS, default="std4",
                   help="主算法：std4 标准4.0（默认）、imp4 改进4.0、pku4 北大4.0、five 五分制")
    c.add_argument("--rank-by", choices=["gpa", "score", "req"], default="gpa",
                   help="排名依据：gpa 主算法 GPA（默认）、score 加权平均分、req 必修 GPA")
    c.add_argument("--retake", choices=list(RETAKE_POLICY), default="max",
                   help="重修怎么取分：max 最高（默认）、first 首次、last 最近一次、all 都计入")
    c.add_argument("--grade-map", help="等级制换算，如 优=95,良=85,中=75,及格=65,不及格=50（只写要改的）")
    c.add_argument("--exclude-type", help="哪些课程性质不计入，如 公选,任选")
    c.add_argument("--digits", type=int, default=3, help="GPA 保留几位小数（默认 3，排名按这个位数比并列）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="自检算法（内置手算例子）；带上成绩表时再查数据问题")
    c.add_argument("file", nargs="?")
    c.add_argument("--sheet")
    c.add_argument("--grade-map")
    c = s.add_parser("sample", help="造一份 2 个班 16 人的示例成绩表，故意留 6 处问题")
    c.add_argument("--out", help="存到哪个目录或文件")
    return hk.run(p, {"calc": cmd_calc, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
