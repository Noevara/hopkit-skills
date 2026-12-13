"""培训矩阵：读岗位-技能要求表（岗位、技能、要求等级 1–4）和人员技能评估表（姓名、部门、岗位、
技能、当前等级 0–4，长表或宽表都认），算每人相对本岗的达标度和缺口分，按部门/岗位/技能三个维度
汇总缺口，按「缺口人数×缺口等级」排培训优先级，按季度生成年度培训计划草案；
出矩阵 Excel（人员×技能热力图、缺口清单、培训计划、部门汇总）。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import difflib
import io
import math
import re
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

REQ_MIN, REQ_MAX = 1, 4          # 要求等级
EVAL_MIN, EVAL_MAX = 0, 4        # 评估等级：0 = 完全不会，可以写
CLASS_SIZE = 15                  # 一个班最多多少人，算课时用
HOURS_PER_LEVEL = 4              # 每差一级按 4 课时估

REQ_ALIASES = {
    "post": ("岗位", "职位", "岗位名称", "职位名称", "职务", "岗位类别", "岗位序列", "工种"),
    "skill": ("技能", "技能项", "技能名称", "能力项", "能力", "技能要求", "能力要求", "素质项"),
    "req": ("要求等级", "要求级别", "等级要求", "目标等级", "应达等级", "标准等级", "岗位要求", "要求"),
}
REQ_ORDER = ["post", "skill", "req"]
REQ_NAME = {"post": "岗位", "skill": "技能", "req": "要求等级"}

EVAL_ALIASES = {
    "name": ("姓名", "员工姓名", "人员", "员工", "名字", "被评估人", "评估对象", "填表人"),
    "dept": ("部门", "所属部门", "部门名称", "所在部门", "一级部门", "车间"),
    "post": ("岗位", "职位", "岗位名称", "职位名称", "职务", "工种"),
    "skill": ("技能", "技能项", "技能名称", "能力项", "能力", "能力名称", "考核项"),
    "cur": ("当前等级", "现有等级", "实际等级", "评估等级", "掌握等级", "掌握程度", "当前级别",
            "现等级", "等级", "评分", "水平"),
}
EVAL_ORDER = ["name", "dept", "post", "skill", "cur"]
EVAL_NAME = {"name": "姓名", "dept": "部门", "post": "岗位", "skill": "技能", "cur": "当前等级"}
NEG_CUR = ("要求", "目标", "标准", "应达", "岗位", "上限")

EXCLUDE = ("合计", "小计", "总计", "备注", "说明", "序号", "编号")

CN_NUM = {"零": 0, "〇": 0, "一": 1, "二": 2, "三": 3, "四": 4}


# ---------- 基础 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def clean(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).replace("　", " ").strip()


def to_level(v):
    """把 3、3级、L3、三级、3.0 认成整数；认不出返回 None"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return int(v) if float(v).is_integer() else None
    s = clean(v)
    if not s:
        return None
    m = re.fullmatch(r"[Ll]?\s*([0-9])\s*(?:级|档|星)?", s)
    if m:
        return int(m.group(1))
    m = re.fullmatch(r"([零〇一二三四])\s*(?:级|档|星)?", s)
    if m:
        return CN_NUM[m.group(1)]
    try:
        f = float(s)
        return int(f) if f.is_integer() else None
    except ValueError:
        return None


def read_all(f, sheet=None):
    """把 Excel 全部工作表读成 {表名: 行}，CSV 当成一张表"""
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return {"CSV": [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)]}
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        names = list(wb.sheetnames)
        if sheet:
            if sheet not in names:
                raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(names)}")
            names = [sheet]
        out = {}
        for n in names:
            rows = [list(r) for r in wb[n].iter_rows(values_only=True)]
            out[n] = rows[:20000]
        return out
    finally:
        wb.close()


def detect_columns(headers, aliases, order, neg=None):
    """先精确匹配，再按最长别名做包含匹配，避免「要求等级」被「等级」抢走"""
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
            if i in used or not h or any(t in h for t in EXCLUDE):
                continue
            if neg and role in neg and any(t in h for t in neg[role]):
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


def probe(rows):
    """在前 15 行里找最像表头的一行，分别给要求表、长评估表、宽评估表打分"""
    best = {"req": (-1, None, {}, []), "eval": (-1, None, {}, []), "wide": (-1, None, {}, [])}
    for i, row in enumerate(rows[:15]):
        rc = detect_columns(row, REQ_ALIASES, REQ_ORDER)
        rs = (3 if "req" in rc else 0) + (1 if "post" in rc else 0) + (1 if "skill" in rc else 0)
        ec = detect_columns(row, EVAL_ALIASES, EVAL_ORDER, NEG_CUR)
        es = ((3 if "name" in ec else 0) + (2 if "cur" in ec else 0)
              + (1 if "skill" in ec else 0) + (0.5 if "dept" in ec else 0))
        wskills = []
        if "name" in ec and "skill" not in ec:
            used = set(ec.values())
            for j, h in enumerate(row):
                if j in used:
                    continue
                nh = norm(h)
                if nh and not any(t in nh for t in EXCLUDE):
                    wskills.append(j)
        ws_ = ((3 if "name" in ec else 0) + 0.5 * min(len(wskills), 6)
               + (0.5 if "dept" in ec else 0)) if len(wskills) >= 2 else -1
        for k, s, c, extra in (("req", rs, rc, []), ("eval", es, ec, []), ("wide", ws_, ec, wskills)):
            if s > best[k][0]:
                best[k] = (s, i, c, extra)
    return best


def pick_req(books, sheet=None):
    best = None
    for n, rows in books.items():
        if sheet and n != sheet:
            continue
        b = probe(rows)
        s, hrow, cols, _ = b["req"]
        if hrow is None or not all(k in cols for k in ("post", "skill", "req")):
            continue
        if best is None or s > best[0]:
            best = (s, n, hrow, cols, rows)
    if best is None:
        raise hk.UserError("没认出岗位-技能要求表：表头要有「岗位、技能、要求等级」三列，"
                           "表头放在前 15 行内，别合并单元格")
    return best[1], best[2], best[3], best[4]


def pick_eval(books, sheet=None, exclude=None):
    best = None
    for n, rows in books.items():
        if sheet and n != sheet:
            continue
        if exclude and n == exclude:
            continue
        b = probe(rows)
        for k in ("eval", "wide"):
            s, hrow, cols, wskills = b[k]
            if hrow is None or "name" not in cols:
                continue
            if k == "eval" and not ("cur" in cols and "skill" in cols):
                continue
            if k == "wide" and len(wskills) < 2:
                continue
            if best is None or s > best[0]:
                best = (s, n, k, hrow, cols, wskills, rows)
    if best is None:
        raise hk.UserError("没认出人员技能评估表：表头要有「姓名、技能、当前等级」（长表），"
                           "或者「姓名 + 一列一个技能」（宽表）")
    return best[1], best[2], best[3], best[4], best[5], best[6]


# ---------- 读表 ----------

def parse_reqs(rows, hrow, cols):
    reqs, order, errs = {}, [], []

    def add(lv, who, rn, what, fix):
        errs.append((lv, who, rn, what, fix))

    def g(row, r):
        j = cols.get(r)
        return row[j] if j is not None and j < len(row) else None

    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if not any(clean(v) for v in row):
            continue
        post, skill, raw = clean(g(row, "post")), clean(g(row, "skill")), g(row, "req")
        if post in ("合计", "小计", "总计") or skill in ("合计", "小计", "总计"):
            continue
        rn = i + 1
        if not post:
            add("⚠", f"技能「{skill or '空'}」", rn, f"第 {rn} 行没填岗位",
                "每一行都要写岗位；同一个岗位的多门技能分行写，岗位列别合并单元格")
            continue
        if not skill:
            add("⚠", post, rn, f"第 {rn} 行没填技能", "补上技能名称；这一行不参与计算")
            continue
        if clean(raw) == "":
            add("✘", f"{post}·{skill}", rn, f"第 {rn} 行没填要求等级",
                "要求等级只能填 1–4（1 入门、2 独立操作、3 熟练带人、4 专家）")
            continue
        lv = to_level(raw)
        if lv is None:
            add("✘", f"{post}·{skill}", rn, f"要求等级认不出：{clean(raw)}",
                "写成 1、2、3、4；也可以写「3 级」「三级」")
            continue
        if lv < REQ_MIN or lv > REQ_MAX:
            add("✘", f"{post}·{skill}", rn, f"要求等级 {lv} 越界（只能 1–4）",
                "改成 1–4；要求和评估都用同一套四档标准")
            continue
        if skill in reqs.get(post, {}):
            if reqs[post][skill] != lv:
                add("✘", f"{post}·{skill}", rn,
                    f"要求表里重复出现，等级还不一样（{reqs[post][skill]} 和 {lv}，第 {rn} 行）",
                    "同一个岗位同一门技能只留一行；确有两个标准的，把技能名写成两项（如「焊接工艺-手工焊」）")
            else:
                add("·", f"{post}·{skill}", rn, f"要求表里重复出现，等级一样（第 {rn} 行）", "删掉重复行即可")
            continue
        reqs.setdefault(post, {})[skill] = lv
        if skill not in order:
            order.append(skill)
    return reqs, order, errs


def new_person(name, post):
    return {"name": name, "post": post, "dept": "", "depts": set(), "levels": {},
            "rows": {}, "row_first": None, "bad_skills": set()}


def parse_eval_long(rows, hrow, cols, canon, errs):
    people = {}

    def add(lv, who, rn, what, fix):
        errs.append((lv, who, rn, what, fix))

    def g(row, r):
        j = cols.get(r)
        return row[j] if j is not None and j < len(row) else None

    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if not any(clean(v) for v in row):
            continue
        rn = i + 1
        name = clean(g(row, "name"))
        post = clean(g(row, "post"))
        dept = clean(g(row, "dept"))
        skill_raw = clean(g(row, "skill"))
        if name in ("合计", "小计", "总计") or name.startswith("合计"):
            continue
        if not name and not skill_raw:
            continue
        if not name:
            add("✘", "（没写姓名）", rn, "这一行没有姓名", "每行都要写姓名；没有姓名的行会被跳过")
            continue
        if not skill_raw:
            add("✘", name, rn, "这一行没有技能名", "补上技能；一门技能一行")
            continue
        key = (name, post)
        p = people.setdefault(key, new_person(name, post))
        if p["row_first"] is None:
            p["row_first"] = rn
        if dept:
            p["depts"].add(dept)
            p["dept"] = p["dept"] or dept
        skill = canon.get(norm(skill_raw), skill_raw)
        raw = g(row, "cur")
        if clean(raw) == "":
            add("✘", name, rn, f"技能「{skill}」没填当前等级",
                "填 0–4：0 完全不会、1 入门、2 独立操作、3 熟练、4 专家；没评估的别留空，删掉这一行")
            cur = None
        else:
            cur = to_level(raw)
            if cur is None:
                add("✘", name, rn, f"技能「{skill}」的当前等级认不出：{clean(raw)}",
                    "写成 0、1、2、3、4；「熟练」「一般」这种描述改成数字")
                p["bad_skills"].add(skill)
            elif cur < EVAL_MIN or cur > EVAL_MAX:
                add("✘", name, rn, f"技能「{skill}」的当前等级 {cur} 越界（评估只能 0–4）",
                    "改成 0–4；5 及以上没有定义，别自己加档")
                p["bad_skills"].add(skill)
                cur = None
        if skill in p["levels"]:
            old = p["levels"][skill]
            if old != cur:
                add("✘", name, rn, f"技能「{skill}」重复评估，等级还不一样"
                    f"（第 {p['rows'][skill]} 行是 {old}，这里 {cur}）",
                    "一人一门技能只留一行；取最高等级或最新评估，删掉另一行")
            else:
                add("·", name, rn, f"技能「{skill}」重复评估，等级一样（第 {p['rows'][skill]} 行）",
                    "删掉重复行即可")
            continue
        p["levels"][skill] = cur
        p["rows"][skill] = rn
    return people


def parse_eval_wide(rows, hrow, cols, wskills, canon, errs):
    people = {}

    def add(lv, who, rn, what, fix):
        errs.append((lv, who, rn, what, fix))

    head = rows[hrow] or []
    skill_cols = []
    unknown = []
    for j in wskills:
        raw = clean(head[j]) if j < len(head) else ""
        c = canon.get(norm(raw))
        if c is None:
            unknown.append(raw)
            continue
        skill_cols.append((j, c))
    for raw in unknown:
        add("⚠", "宽表", hrow + 1, f"这一列没对上任何岗位要求的技能：{raw}",
            "检查技能名写法和要求表是否一字不差；对不上的列会被忽略")
    if not skill_cols:
        raise hk.UserError("宽表里一列技能都没对上要求表的技能名：先确认表头就是技能名，"
                           "或者改用长表（姓名、技能、当前等级）")

    def g(row, r):
        j = cols.get(r)
        return row[j] if j is not None and j < len(row) else None

    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if not any(clean(v) for v in row):
            continue
        rn = i + 1
        name = clean(g(row, "name"))
        if name in ("合计", "小计", "总计") or name.startswith("合计"):
            continue
        if not name:
            add("✘", "（没写姓名）", rn, "这一行没有姓名", "每行一个姓名；没有姓名的行会被跳过")
            continue
        post = clean(g(row, "post"))
        dept = clean(g(row, "dept"))
        key = (name, post)
        p = people.setdefault(key, new_person(name, post))
        if p["row_first"] is None:
            p["row_first"] = rn
        if dept:
            p["depts"].add(dept)
            p["dept"] = p["dept"] or dept
        for j, skill in skill_cols:
            raw = row[j] if j < len(row) else None
            if clean(raw) == "":
                continue
            cur = to_level(raw)
            if cur is None:
                add("✘", name, rn, f"技能「{skill}」的等级认不出：{clean(raw)}",
                    "写成 0–4；不会的写 0，没评估的留空")
                p["bad_skills"].add(skill)
                continue
            if cur < EVAL_MIN or cur > EVAL_MAX:
                add("✘", name, rn, f"技能「{skill}」的等级 {cur} 越界（评估只能 0–4）",
                    "改成 0–4；5 及以上没有定义")
                p["bad_skills"].add(skill)
                continue
            p["levels"][skill] = cur
            p["rows"][skill] = rn
    return people


# ---------- 算 ----------

def enrich(ps, reqs):
    for p in ps:
        rq = reqs.get(p["post"])
        p["req_n"] = p["met_n"] = None
        p["rate"] = p["gap_points"] = None
        p["gaps"] = []
        p["unassessed"] = []
        if not rq:
            continue
        met, gaps, unassessed, points = 0, [], [], 0
        for skill, need in rq.items():
            cur = p["levels"].get(skill)
            if cur is None and skill not in p["bad_skills"]:
                unassessed.append(skill)
            if cur is not None and cur >= need:
                met += 1
                continue
            cur_eff = 0 if cur is None else cur
            g = need - cur_eff
            pts = g * need
            points += pts
            gaps.append({"skill": skill, "req": need, "cur": cur, "gap": g, "points": pts})
        p["req_n"] = len(rq)
        p["met_n"] = met
        p["rate"] = met / len(rq) if rq else None
        p["gaps"] = gaps
        p["unassessed"] = unassessed
        p["gap_points"] = points
    return ps


def aggregate(ps):
    """by_dept / by_post / by_skill 三个维度"""
    dept, post, skill = {}, {}, {}
    for p in ps:
        if p["req_n"] is None:
            continue
        d = p["dept"] or "（没填部门）"
        dd = dept.setdefault(d, {"people": 0, "req": 0, "met": 0, "gap_people": 0,
                                 "gap_n": 0, "points": 0, "skills": {}})
        dd["people"] += 1
        dd["req"] += p["req_n"]
        dd["met"] += p["met_n"] or 0
        dd["points"] += p["gap_points"] or 0
        if p["gaps"]:
            dd["gap_people"] += 1
        for g in p["gaps"]:
            dd["gap_n"] += 1
            dd["skills"][g["skill"]] = dd["skills"].get(g["skill"], 0) + 1

        pp = post.setdefault(p["post"], {"people": 0, "req": 0, "met": 0, "points": 0,
                                         "gap_n": 0, "skills": {}})
        pp["people"] += 1
        pp["req"] += p["req_n"]
        pp["met"] += p["met_n"] or 0
        pp["points"] += p["gap_points"] or 0
        pp["gap_n"] += len(p["gaps"])

        for g in p["gaps"]:
            ss = skill.setdefault(g["skill"], {"posts": set(), "required": 0, "met": 0,
                                               "gap_people": [], "posts_gap": {}})
            ss["posts"].add(p["post"])
            ss["posts_gap"][p["post"]] = ss["posts_gap"].get(p["post"], 0) + 1
            ss["gap_people"].append({"name": p["name"], "dept": p["dept"], "post": p["post"],
                                     "req": g["req"], "cur": g["cur"], "gap": g["gap"],
                                     "points": g["points"]})
    # 技能覆盖率：把要求的都数上（不只是有缺口的）
    for p in ps:
        if p["req_n"] is None:
            continue
        for s, need in p.get("req_map", {}).items():
            ss = skill.setdefault(s, {"posts": set(), "required": 0, "met": 0,
                                      "gap_people": [], "posts_gap": {}})
            ss["posts"].add(p["post"])
            ss["required"] += 1
            cur = p["levels"].get(s)
            if cur is not None and cur >= need:
                ss["met"] += 1
    for s, v in skill.items():
        v["gap_n"] = len(v["gap_people"])
        v["avg_gap"] = (sum(x["gap"] for x in v["gap_people"]) / v["gap_n"]) if v["gap_n"] else 0.0
        v["points"] = sum(x["points"] for x in v["gap_people"])
        v["priority"] = v["gap_n"] * v["avg_gap"]
        v["rate"] = (v["met"] / v["required"]) if v["required"] else None
        lv = [x["req"] for x in v["gap_people"]]
        v["req_lo"], v["req_hi"] = (min(lv), max(lv)) if lv else (None, None)
    return dept, post, skill


def assign_quarters(courses):
    total = sum(c["priority"] for c in courses) or 1.0
    cum = 0.0
    for c in courses:
        mid = cum + c["priority"] / 2
        cum += c["priority"]
        c["quarter"] = 1 + sum(1 for k in (1, 2, 3) if mid >= total * k / 4)
    if courses:
        courses[0]["quarter"] = 1


def build_courses(skill_agg):
    courses = []
    for s, v in skill_agg.items():
        if not v["gap_people"]:
            continue
        posts = sorted(v["posts_gap"].items(), key=lambda x: (-x[1], x[0]))
        names = sorted(v["gap_people"], key=lambda x: (-x["gap"], x["dept"] or "～", x["name"]))
        classes = max(1, math.ceil(len(names) / CLASS_SIZE))
        hours = HOURS_PER_LEVEL * v["avg_gap"] * classes
        courses.append({
            "skill": s, "gap_n": len(names), "avg_gap": v["avg_gap"], "points": v["points"],
            "priority": v["priority"], "req_lo": v["req_lo"], "req_hi": v["req_hi"],
            "posts": [f"{k}({n})" for k, n in posts], "names": [x["name"] for x in names],
            "classes": classes, "hours": round(hours, 1), "quarter": None,
            "lead": posts[0][0] if posts else "",
            "avg_cur": (sum((x["cur"] or 0) for x in names) / len(names)),
        })
    courses.sort(key=lambda c: (-c["priority"], -c["gap_n"], c["skill"]))
    assign_quarters(courses)
    return courses


# ---------- 数据检查 ----------

def validate(ps, reqs, req_errs, parse_errs):
    out = list(req_errs) + list(parse_errs)

    def add(lv, who, rn, what, fix):
        out.append((lv, who, rn, what, fix))

    names = {}
    for p in ps:
        names.setdefault(p["name"], []).append(p)

    all_posts_of_skill = {}
    for post, rq in reqs.items():
        for s in rq:
            all_posts_of_skill.setdefault(s, set()).add(post)

    for p in ps:
        rn = p["row_first"] or ""
        if not p["post"]:
            add("✘", p["name"], rn, "没填岗位", "补上岗位：达标度要按本岗的要求技能算，没有岗位算不了")
        elif p["post"] not in reqs:
            add("✘", p["name"], rn, f"岗位「{p['post']}」在要求表里没有",
                "在要求表里给这个岗位补上技能和要求等级；或者核对岗位写法是不是和要求表一致"
                "（「数控操作工」和「数控工」会被当成两个岗位）")
        if not p["dept"]:
            add("⚠", p["name"], rn, "没填部门", "补上部门：部门汇总是按这一列归堆的")
        elif len(p["depts"]) > 1:
            add("⚠", p["name"], rn, f"同一个岗位下出现多个部门：{'、'.join(sorted(p['depts']))}",
                "一个人只属于一个部门；调过部门的，按现在所在部门统一")
        if len(names.get(p["name"], [])) > 1:
            others = [q for q in names[p["name"]] if q is not p]
            add("✘", p["name"], rn,
                f"重名：同名出现在不同岗位（{'、'.join(q['post'] or '岗位空' for q in others)}）",
                "同名同姓的两个人要区分开：姓名后面加部门或工号（如「张伟-二车间」），"
                "不然矩阵、缺口清单和对外的培训名单都会混在一起")
        rq = reqs.get(p["post"])
        if not rq:
            continue
        extra = [s for s in p["levels"] if s not in rq]
        for s in extra:
            hint = ""
            close = difflib.get_close_matches(s, list(rq), n=1, cutoff=0.6)
            if close:
                hint = f"；本岗有个相近的技能「{close[0]}」，是不是写法不一致？"
            elif all_posts_of_skill.get(s):
                posts = "、".join(sorted(all_posts_of_skill[s]))
                hint = f"；这门技能是「{posts}」岗位的要求，确认岗位是不是填错了"
            add("⚠", p["name"], p["rows"].get(s, rn),
                f"技能「{s}」不在「{p['post']}」的要求里，不参与达标度",
                "三种可能：技能名写法和要求表不一致、岗位填错、这人多学了一门。前两种要改数据；"
                "第三种留着不影响计算" + hint)
        if p["unassessed"]:
            shown = "、".join(p["unassessed"][:6])
            more = f" 等 {len(p['unassessed'])} 门" if len(p["unassessed"]) > 6 else ""
            add("⚠", p["name"], rn,
                f"岗位要求的技能没有评估记录：{shown}{more}（按 0 分算，达标度会偏低）",
                "给这些技能补上评估行；确实还没评的，评完再跑，别让没评估的人背缺口")
    # 要求表里的岗位没有评估记录
    seen_posts = {p["post"] for p in ps}
    for post in reqs:
        if post not in seen_posts:
            add("·", post, "", f"要求表里有「{post}」岗位，但评估表里没有这个岗位的人",
                "确认这个岗位是空编还是岗位名写法不一致")
    order_map = {"✘": 0, "⚠": 1, "·": 2}
    out.sort(key=lambda p: (order_map.get(p[0], 9), p[2] if isinstance(p[2], int) else 10 ** 9))
    return out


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,.]+%?", str(v)) is not None))
                        for i, v in enumerate(r)))


def pct(x):
    return "—" if x is None else f"{x * 100:.1f}%"


def num(x, n=1):
    if x is None:
        return "—"
    return f"{x:.{n}f}".rstrip("0").rstrip(".") if x != int(x) else str(int(x))


# ---------- Excel ----------

def write_xlsx(out, ctx):
    from openpyxl import Workbook
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="C6EFCE")
    grey = PatternFill("solid", fgColor="EDEDED")
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    wb = Workbook()

    ps, reqs, order = ctx["people"], ctx["reqs"], ctx["order"]
    dept, post_agg, skill_agg = ctx["dept"], ctx["post"], ctx["skill"]
    courses = ctx["courses"]
    errs = ctx["errors"]

    # 一、总览
    ws = wb.active
    ws.title = "总览"
    ws["A1"] = "培训矩阵（岗位技能要求 × 人员掌握度）"
    ws["A1"].font = Font(bold=True, size=14)
    calc = [p for p in ps if p["req_n"] is not None]
    req_sum = sum(p["req_n"] for p in calc)
    met_sum = sum(p["met_n"] or 0 for p in calc)
    gap_people = [p for p in calc if p["gaps"]]
    gap_n = sum(len(p["gaps"]) for p in calc)
    pts = sum(p["gap_points"] or 0 for p in calc)
    total_h = sum(c["hours"] for c in courses)
    qn = {q: sum(1 for c in courses if c["quarter"] == q) for q in (1, 2, 3, 4)}
    bad = sum(1 for e in errs if e[0] == "✘")
    warn = sum(1 for e in errs if e[0] == "⚠")
    lines = [
        f"数据来源：{ctx['src']}；岗位 {len(reqs)} 个、技能 {len(order)} 项、人员 {len(ps)} 人"
        f"（能按本岗要求算达标度的 {len(calc)} 人）",
        f"整体达标：要求技能条目 {req_sum} 条，已达标 {met_sum} 条（{pct(met_sum / req_sum if req_sum else None)}），"
        f"有缺口 {req_sum - met_sum} 条",
        f"缺口人数 {len(gap_people)} 人，缺口分合计 {pts}（缺口分 = Σ（要求等级 − 当前等级）× 要求等级）",
        f"培训计划：课程 {len(courses)} 门，建议课时合计 {num(total_h)} 课时，"
        f"季度分布 Q1 {qn[1]} / Q2 {qn[2]} / Q3 {qn[3]} / Q4 {qn[4]}",
        f"数据检查：✘ {bad} 条、⚠ {warn} 条（明细见 check 输出）",
        "口径：要求等级和评估等级都是 1–4（0 = 完全不会，只用于评估）；没评估的技能按 0 算并标出来；"
        "课时按每差一级 4 课时估，每班最多 15 人。",
    ]
    for i, t in enumerate(lines, 3):
        ws.cell(i, 1, t)
    ws.column_dimensions["A"].width = 120

    # 二、矩阵
    ws = wb.create_sheet("矩阵")
    ws["A1"] = "人员 × 技能热力图（数字是该人当前等级；红字加粗 = 低于本岗要求，空 = 没评估）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = "颜色：0 灰、1 红、2 黄、3 浅绿、4 深绿（条件格式按格子里的数字上色）"
    ws["A2"].font = Font(color="808080", size=9)
    head = ["序号", "姓名", "部门", "岗位"] + list(order) + ["达标率", "缺口分"]
    hr = 4
    for j, h in enumerate(head, 1):
        c = ws.cell(hr, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
        c.border = border
    ws.freeze_panes = ws.cell(hr + 1, 5)
    ws.column_dimensions["A"].width = 5
    for j, w in zip((2, 3, 4), (10, 12, 14)):
        ws.column_dimensions[get_column_letter(j)].width = w
    for j in range(5, 5 + len(order)):
        ws.column_dimensions[get_column_letter(j)].width = 8
    ws.column_dimensions[get_column_letter(5 + len(order))].width = 9
    ws.column_dimensions[get_column_letter(6 + len(order))].width = 8

    people_sorted = sorted(ps, key=lambda p: (p["dept"] or "～", p["post"] or "～", p["name"]))
    for i, p in enumerate(people_sorted):
        r = hr + 1 + i
        ws.cell(r, 1, i + 1)
        ws.cell(r, 2, p["name"])
        ws.cell(r, 3, p["dept"])
        ws.cell(r, 4, p["post"])
        rq = reqs.get(p["post"]) or {}
        for j, s in enumerate(order):
            c = ws.cell(r, 5 + j)
            v = p["levels"].get(s)
            c.value = v
            c.alignment = Alignment(horizontal="center")
            c.border = border
            need = rq.get(s)
            if need is not None and (v is None or v < need):
                c.font = Font(bold=True, color="9C0006")
        c = ws.cell(r, 5 + len(order), pct(p["rate"]))
        c.alignment = Alignment(horizontal="center")
        c2 = ws.cell(r, 6 + len(order), p["gap_points"])
        c2.alignment = Alignment(horizontal="center")
        if p["req_n"] is None:
            c.value = "无要求表"
            c.font = Font(color="9C0006")
    last = hr + len(people_sorted)
    if people_sorted:
        rng = f"E{hr + 1}:{get_column_letter(4 + len(order))}{last}"
        for lv, color in ((0, "D9D9D9"), (1, "F8CBAD"), (2, "FFE699"), (3, "C6E0B4"), (4, "A9D08E")):
            ws.conditional_formatting.add(
                rng, CellIsRule(operator="equal", formula=[str(lv)],
                                fill=PatternFill("solid", fgColor=color)))

    # 三、岗位要求
    ws = wb.create_sheet("岗位要求")
    head = ["岗位"] + list(order) + ["要求技能数"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
        c.border = border
    ws.freeze_panes = "B2"
    ws.column_dimensions["A"].width = 16
    for j in range(2, 2 + len(order)):
        ws.column_dimensions[get_column_letter(j)].width = 8
    ws.column_dimensions[get_column_letter(2 + len(order))].width = 11
    for i, (po, rq) in enumerate(sorted(reqs.items())):
        r = i + 2
        ws.cell(r, 1, po)
        for j, s in enumerate(order):
            c = ws.cell(r, 2 + j)
            c.value = rq.get(s)
            c.alignment = Alignment(horizontal="center")
            c.border = border
        ws.cell(r, 2 + len(order), len(rq)).alignment = Alignment(horizontal="center")
    if reqs:
        rng = f"B2:{get_column_letter(1 + len(order))}{1 + len(reqs)}"
        for lv, color in ((1, "F8CBAD"), (2, "FFE699"), (3, "C6E0B4"), (4, "A9D08E")):
            ws.conditional_formatting.add(
                rng, CellIsRule(operator="equal", formula=[str(lv)],
                                fill=PatternFill("solid", fgColor=color)))

    # 四、人员达标
    ws = wb.create_sheet("人员达标")
    head = ["序号", "姓名", "部门", "岗位", "要求技能数", "已达标", "达标率",
            "缺口技能数", "缺口等级合计", "缺口分", "未评估", "提示"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = "C2"
    for j, w in enumerate([5, 10, 12, 14, 10, 8, 8, 10, 11, 8, 8, 34], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    rows = sorted(calc, key=lambda p: ((p["rate"] if p["rate"] is not None else 2), -(p["gap_points"] or 0), p["name"]))
    for i, p in enumerate(rows, 2):
        notes = []
        if p["gaps"]:
            notes.append("缺口：" + "、".join(f"{g['skill']}(差{g['gap']})" for g in p["gaps"][:4]))
        if p["unassessed"]:
            notes.append("未评估：" + "、".join(p["unassessed"][:4]))
        if p["rate"] is not None and p["rate"] < 1:
            notes.append("优先安排" if p["gap_points"] and p["gap_points"] >= 6 else "")
        vals = [i - 1, p["name"], p["dept"], p["post"], p["req_n"], p["met_n"], pct(p["rate"]),
                len(p["gaps"]), sum(g["gap"] for g in p["gaps"]), p["gap_points"],
                len(p["unassessed"]), "；".join(x for x in notes if x)]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j in (1, 5, 6, 8, 9, 10, 11):
                c.alignment = Alignment(horizontal="center")
        if p["rate"] is not None and p["rate"] < 0.6:
            ws.cell(i, 7).fill = red
        elif p["rate"] is not None and p["rate"] < 1:
            ws.cell(i, 7).fill = yellow
        elif p["rate"] is not None:
            ws.cell(i, 7).fill = green

    # 五、缺口清单
    ws = wb.create_sheet("缺口清单")
    head = ["序号", "姓名", "部门", "岗位", "技能", "要求等级", "当前等级", "缺口等级", "缺口分", "来源行"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = "C2"
    for j, w in enumerate([5, 10, 12, 14, 14, 9, 9, 9, 8, 7], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    gaps = []
    for p in calc:
        for g in p["gaps"]:
            gaps.append((p, g))
    gaps.sort(key=lambda x: (-x[1]["gap"], -x[1]["points"], x[0]["dept"] or "～", x[0]["name"]))
    for i, (p, g) in enumerate(gaps, 2):
        vals = [i - 1, p["name"], p["dept"], p["post"], g["skill"], g["req"],
                g["cur"] if g["cur"] is not None else "未评估", g["gap"], g["points"],
                p["rows"].get(g["skill"], "")]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j >= 6:
                c.alignment = Alignment(horizontal="center")
        if g["gap"] >= 2:
            for j in (7, 8):
                ws.cell(i, j).fill = red
        elif g["gap"] == 1:
            for j in (7, 8):
                ws.cell(i, j).fill = yellow
    if not gaps:
        ws.cell(2, 1, "·")
        ws.cell(2, 5, "没有缺口")

    # 六、部门汇总
    ws = wb.create_sheet("部门汇总")
    head = ["部门", "人数", "要求条目", "已达标条目", "达标率", "缺口条目", "缺口分",
            "有缺口人数", "主要缺口技能（缺口人数）"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = "B2"
    for j, w in enumerate([14, 7, 9, 10, 8, 9, 8, 10, 48], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    for i, (name, v) in enumerate(sorted(dept.items(), key=lambda x: (-x[1]["points"], x[0])), 2):
        tops = sorted(v["skills"].items(), key=lambda x: (-x[1], x[0]))[:3]
        vals = [name, v["people"], v["req"], v["met"], pct(v["met"] / v["req"] if v["req"] else None),
                v["gap_n"], v["points"], v["gap_people"],
                "、".join(f"{s}({n})" for s, n in tops)]
        for j, val in enumerate(vals, 1):
            c = ws.cell(i, j, val)
            if j in (2, 3, 4, 6, 7, 8):
                c.alignment = Alignment(horizontal="center")
        if v["req"] and v["met"] / v["req"] < 0.6:
            ws.cell(i, 5).fill = red
        elif v["req"] and v["met"] / v["req"] < 1:
            ws.cell(i, 5).fill = yellow

    # 七、岗位汇总
    ws = wb.create_sheet("岗位汇总")
    head = ["岗位", "人数", "要求技能数", "要求条目", "已达标条目", "达标率", "缺口条目",
            "缺口分", "主要缺口技能（缺口人数）"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = "B2"
    for j, w in enumerate([16, 7, 10, 9, 10, 8, 9, 8, 46], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    for i, (name, v) in enumerate(sorted(post_agg.items(), key=lambda x: (-x[1]["points"], x[0])), 2):
        tops = sorted(v["skills"].items(), key=lambda x: (-x[1], x[0]))[:3]
        vals = [name, v["people"], len(reqs.get(name, {})), v["req"], v["met"],
                pct(v["met"] / v["req"] if v["req"] else None), v["gap_n"], v["points"],
                "、".join(f"{s}({n})" for s, n in tops)]
        for j, val in enumerate(vals, 1):
            c = ws.cell(i, j, val)
            if j in (2, 3, 4, 5, 7, 8):
                c.alignment = Alignment(horizontal="center")

    # 八、技能汇总
    ws = wb.create_sheet("技能汇总")
    head = ["优先级", "技能", "覆盖岗位", "要求人数", "达标人数", "达标率", "缺口人数",
            "平均缺口等级", "缺口分", "优先级分", "主要缺口岗位（人数）"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = "C2"
    for j, w in enumerate([7, 14, 20, 9, 9, 8, 9, 11, 8, 9, 40], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    sk = sorted(skill_agg.items(), key=lambda x: (-x[1]["priority"], -x[1]["gap_n"], x[0]))
    for i, (s, v) in enumerate(sk, 2):
        tops = sorted(v["posts_gap"].items(), key=lambda x: (-x[1], x[0]))[:3]
        vals = [i - 1, s, "、".join(sorted(v["posts"])), v["required"], v["met"],
                pct(v["rate"]), v["gap_n"], round(v["avg_gap"], 2), v["points"],
                round(v["priority"], 2), "、".join(f"{p}({n})" for p, n in tops)]
        for j, val in enumerate(vals, 1):
            c = ws.cell(i, j, val)
            if j in (1, 4, 5, 6, 7, 8, 9, 10):
                c.alignment = Alignment(horizontal="center")
            if j in (8, 10):
                c.number_format = "0.00"
        if v["priority"] >= 5:
            for j in (1, 10):
                ws.cell(i, j).fill = red
        elif v["priority"] >= 2:
            for j in (1, 10):
                ws.cell(i, j).fill = yellow

    # 九、培训计划
    ws = wb.create_sheet("培训计划")
    ws["A1"] = "年度培训计划草案（按缺口的优先级排，分到四个季度；课时是估算，可按公司实际调整）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["优先级", "季度", "技能（课程）", "主要缺口岗位", "缺口人数", "要求等级",
            "平均当前等级", "平均缺口等级", "优先级分", "建议课时", "建议对象"]
    hr = 3
    for j, h in enumerate(head, 1):
        c = ws.cell(hr, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hr + 1, 4)
    for j, w in enumerate([7, 6, 18, 22, 9, 10, 12, 12, 9, 9, 42], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    for i, c_ in enumerate(courses, hr + 1):
        rng_txt = (c_["req_lo"] if c_["req_lo"] == c_["req_hi"]
                   else f"{c_['req_lo']}–{c_['req_hi']}")
        names = "、".join(c_["names"][:6]) + (f" 等 {len(c_['names'])} 人" if len(c_["names"]) > 6 else "")
        vals = [i - hr, f"Q{c_['quarter']}", c_["skill"], "、".join(c_["posts"][:3]),
                c_["gap_n"], rng_txt, round(c_["avg_cur"], 2), round(c_["avg_gap"], 2),
                round(c_["priority"], 2), c_["hours"], names]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j in (1, 2, 5, 6, 7, 8, 9, 10):
                c.alignment = Alignment(horizontal="center")
            if j in (7, 8, 9):
                c.number_format = "0.00"
            elif j == 10:
                c.number_format = "0.0"
            if j == 11:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        if c_["quarter"] == 1:
            ws.cell(i, 2).fill = red
        elif c_["quarter"] == 2:
            ws.cell(i, 2).fill = yellow
    if not courses:
        ws.cell(hr + 1, 1, "·")
        ws.cell(hr + 1, 3, "没有缺口，不需要排培训")

    wb.save(str(out))


# ---------- 读入 ----------

def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    ev = None
    if getattr(a, "eval", None):
        ev = hk.need_file(a.eval, ".xlsx", ".xlsm", ".csv", ".xls")
        req_book = read_all(f, getattr(a, "sheet_req", None))
        ev_book = read_all(ev, getattr(a, "sheet_eval", None))
        rn, rh, rc, rrows = pick_req(req_book)
        en, ek, eh, ec, ew, erows = pick_eval(ev_book)
        src = f"{f.name}（要求表·{rn}） + {ev.name}（评估表·{en}）"
    else:
        book = read_all(f)
        rn, rh, rc, rrows = pick_req(book, getattr(a, "sheet_req", None))
        en, ek, eh, ec, ew, erows = pick_eval(book, getattr(a, "sheet_eval", None), exclude=rn)
        src = f"{f.name}（要求表·{rn}、评估表·{en}）"
    if getattr(a, "eval", None) is None and rn == en and f.suffix.lower() != ".csv":
        raise hk.UserError("要求表和评估表认成了同一张表：分别传两个文件，或者用 "
                           "--sheet-req / --sheet-eval 指定表名")

    reqs, order, req_errs = parse_reqs(rrows, rh, rc)
    if not reqs:
        raise hk.UserError("岗位-技能要求表里一行数据都没读到：表头下面要有 岗位、技能、要求等级")
    canon = {}
    for post, rq in reqs.items():
        for s in rq:
            canon.setdefault(norm(s), s)
    errs = []
    if ek == "wide":
        people = parse_eval_wide(erows, eh, ec, ew, canon, errs)
    else:
        people = parse_eval_long(erows, eh, ec, canon, errs)
    if not people:
        raise hk.UserError("人员技能评估表里一个人都没读到：检查表头下面是不是从第一行就开始空着")
    ps = list(people.values())
    for p in ps:
        p["req_map"] = reqs.get(p["post"], {})
    enrich(ps, reqs)
    errs = validate(ps, reqs, req_errs, errs)
    dept, post_agg, skill_agg = aggregate(ps)
    courses = build_courses(skill_agg)
    return {"people": ps, "reqs": reqs, "order": order, "dept": dept, "post": post_agg,
            "skill": skill_agg, "courses": courses, "errors": errs, "src": src,
            "req_errs": req_errs, "file": f, "sheets": (rn, en)}


# ---------- 命令 ----------

def cmd_plan(a):
    ctx = load(a)
    ps, reqs, order = ctx["people"], ctx["reqs"], ctx["order"]
    calc = [p for p in ps if p["req_n"] is not None]
    req_sum = sum(p["req_n"] for p in calc)
    met_sum = sum(p["met_n"] or 0 for p in calc)
    gap_people = [p for p in calc if p["gaps"]]
    pts = sum(p["gap_points"] or 0 for p in calc)
    courses = ctx["courses"]
    bad = [e for e in ctx["errors"] if e[0] == "✘"]

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out = hk.new_path(out_dir / "培训矩阵.xlsx")
    write_xlsx(out, ctx)

    rn, en = ctx["sheets"]
    print(f"读表：{ctx['file'].name}　要求表「{rn}」、评估表「{en}」")
    print(f"岗位 {len(reqs)} 个、技能 {len(order)} 项、人员 {len(ps)} 人"
          f"（能按本岗要求算达标度的 {len(calc)} 人）")

    print(f"\n一、整体达标：要求条目 {req_sum}，已达标 {met_sum}（{pct(met_sum / req_sum if req_sum else None)}），"
          f"缺口条目 {req_sum - met_sum}，缺口分合计 {pts}")
    top = sorted(calc, key=lambda p: ((p["rate"] if p["rate"] is not None else 2),
                                      -(p["gap_points"] or 0)))[:8]
    if top:
        print_table(["姓名", "部门", "岗位", "要求", "达标", "达标率", "缺口分"],
                    [[p["name"], p["dept"] or "—", p["post"], p["req_n"], p["met_n"],
                      pct(p["rate"]), p["gap_points"]] for p in top])

    print(f"\n二、部门缺口（有缺口 {len(gap_people)} 人）")
    rows = []
    for name, v in sorted(ctx["dept"].items(), key=lambda x: (-x[1]["points"], x[0]))[:8]:
        tops = sorted(v["skills"].items(), key=lambda x: (-x[1], x[0]))[:3]
        rows.append([name, v["people"], v["req"], v["met"], pct(v["met"] / v["req"] if v["req"] else None),
                     v["points"], "、".join(f"{s}({n})" for s, n in tops)])
    if rows:
        print_table(["部门", "人数", "要求", "达标", "达标率", "缺口分", "主要缺口技能"], rows)

    print(f"\n三、培训优先级（缺口人数 × 平均缺口等级，前 8 门）")
    rows = [[i, c["skill"], "、".join(c["posts"][:2]), c["gap_n"], num(c["avg_gap"], 2),
             num(c["priority"], 2), f"Q{c['quarter']}", num(c["hours"])]
            for i, c in enumerate(courses[:8], 1)]
    if rows:
        print_table(["#", "技能（课程）", "主要缺口岗位", "缺口人数", "平均缺口", "优先级分", "季度", "课时"], rows)
    else:
        print("  没有缺口，不用排培训。")

    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {sum(1 for e in ctx['errors'] if e[0] == '⚠')} 条"
          + ("（先跑 check，看每条怎么改）" if bad else ""))

    print("\n已生成：")
    print(f"  {out}")
    print("    9 张表：总览、矩阵（人员×技能热力图，条件格式着色，红字 = 低于要求）、岗位要求、"
          "人员达标、缺口清单、部门汇总、岗位汇总、技能汇总、培训计划（按季度）")
    print("口径：没评估的技能按 0 分算并在矩阵和人员达标里标出来；课时按每差一级 4 课时、每班 15 人估算，"
          "实际以课程设计和讲师安排为准。")
    return 0


def cmd_check(a):
    ctx = load(a)
    errs = ctx["errors"]
    bad = [e for e in errs if e[0] == "✘"]
    warn = [e for e in errs if e[0] == "⚠"]
    info = [e for e in errs if e[0] == "·"]
    rn, en = ctx["sheets"]
    print(f"培训数据检查：{ctx['file'].name}　要求表「{rn}」、评估表「{en}」")
    print(f"岗位 {len(ctx['reqs'])} 个、技能 {len(ctx['order'])} 项、人员 {len(ctx['people'])} 人")
    print()

    def dump(items, tag, head):
        if not items:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items)}）")
        for i, (lv, who, row, what, fix) in enumerate(items, 1):
            loc = f"（第 {row} 行）" if isinstance(row, int) else ""
            print(f"  {i}. {who}{loc}　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：等级越界、岗位没有要求表、重名、数据认不出")
    print()
    dump(warn, "⚠", "留意：技能名对不上、缺部门、没评估")
    print()
    dump(info, "·", "看情况：提醒一下，不算错")

    print(f"\n合计：{len(ctx['people'])} 人，✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉再跑 plan：岗位对不上要求表、等级越界，算出来的达标度和缺口都会偏。")
    else:
        print("✘ 没有；可以跑 plan 出矩阵、缺口清单和培训计划。")
    return 0


def sample_path(base, name):
    p = Path(base).expanduser()
    if p.suffix.lower() in (".xlsx", ".xls", ".csv"):
        p = p.parent
    return hk.new_path(p / name)


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    base = a.out or Path.cwd()
    req_out = sample_path(base, "岗位技能要求.xlsx")
    ev_out = sample_path(base, "人员技能评估.xlsx")

    reqs = [
        ("数控操作工", "数控编程", 3), ("数控操作工", "设备点检", 2),
        ("数控操作工", "质量检验", 2), ("数控操作工", "安全操作", 3),
        ("焊工", "焊接工艺", 3), ("焊工", "设备点检", 2),
        ("焊工", "质量检验", 2), ("焊工", "安全操作", 3),
        ("班组长", "生产管理", 3), ("班组长", "质量检验", 2),
        ("班组长", "安全操作", 3), ("班组长", "设备点检", 2),
    ]
    people = [
        ("张建国", "生产部", "数控操作工", [("数控编程", 3), ("设备点检", 2), ("质量检验", 1), ("安全操作", 3)]),
        ("李伟", "生产部", "数控操作工", [("数控编程", 2), ("设备点检", 1), ("质量检验", 2), ("安全操作", 2)]),
        ("王芳", "生产部", "焊工", [("焊接工艺", 4), ("设备点检", 2), ("质量检验", 2), ("安全操作", 3)]),
        ("刘洋", "生产部", "焊工", [("焊接工艺", 2), ("设备点检", 1), ("质量检验", 1), ("安全操作", 2)]),
        ("陈静", "质检部", "班组长", [("生产管理", 3), ("质量检验", 3), ("安全操作", 2)]),
        ("赵强", "质检部", "班组长", [("生产管理", 4), ("质量检验", 4), ("安全操作", 4), ("设备点检", 3)]),
        ("孙丽", "生产部", "数控操作工", [("数控编程", 3), ("设备点检", 2), ("质量检验", 3), ("安全操作", 3),
                                          ("焊接工艺", 2)]),
        ("周敏", "", "焊工", [("焊接工艺", 3), ("设备点检", 2), ("质量检验", 2), ("安全操作", 3)]),
        ("张建国", "仓储部", "仓储主管", [("仓储管理", 3), ("叉车操作", 2)]),
        ("吴磊", "生产部", "数控操作工", [("数控编程", 5), ("设备点检", 2), ("质量检验", 2), ("安全操作", 3)]),
        ("郑洁", "生产部", "焊工", [("焊接工艺", 3), ("设备点检", 2), ("质量检验", 1)]),
    ]

    wb = Workbook()
    ws = wb.active
    ws.title = "岗位技能要求"
    ws["A1"] = "示例岗位-技能要求表（岗位、技能、要求等级 1–4；示例数据，只用来试 check / plan）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["岗位", "技能", "要求等级"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(reqs, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j == 3:
                c.alignment = Alignment(horizontal="center")
    for j, w in enumerate([16, 16, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    wb.save(str(req_out))

    wb = Workbook()
    ws = wb.active
    ws.title = "人员技能评估"
    ws["A1"] = "示例人员技能评估表（姓名、部门、岗位、技能、当前等级 0–4；故意留了 5 处问题）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["姓名", "部门", "岗位", "技能", "当前等级"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    r = 3
    for name, dept, post, skills in people:
        for s, lv in skills:
            for j, v in enumerate([name, dept, post, s, lv], 1):
                c = ws.cell(r, j, v)
                if j == 5:
                    c.alignment = Alignment(horizontal="center")
            r += 1
    for j, w in enumerate([10, 12, 14, 14, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"
    wb.save(str(ev_out))

    print(f"已存：{req_out}")
    print(f"已存：{ev_out}")
    print(f"要求表 {len(reqs)} 行（3 个岗位、6 门技能）；评估表 {sum(len(x[3]) for x in people)} 行、{len(people)} 人。")
    print("故意留了 5 处问题，用来试 check 能不能找出来：")
    print("  1. 吴磊：数控编程写 5，等级越界（评估只能 0–4）")
    print("  2. 张建国（仓储部·仓储主管）：岗位在要求表里没有")
    print("  3. 孙丽：焊工才需要的「焊接工艺」写在数控操作工名下，技能名对不上")
    print("  4. 张建国出现两次（生产部数控操作工、仓储部仓储主管），重名")
    print("  5. 周敏：没填部门")
    print("\n其他是正常数据：有人全达标（王芳、赵强），有人缺口 2–3 级（李伟、刘洋），"
          "陈静缺「设备点检」评估（按 0 算）。")
    print("\n接着跑：check 岗位技能要求.xlsx 人员技能评估.xlsx")
    print("        plan 岗位技能要求.xlsx 人员技能评估.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读要求表和评估表、能写矩阵 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("热力图的条件格式、启发式认列都是标准库 + openpyxl，不需要联网。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="tm.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    for name, helptxt in (("plan", "出矩阵 Excel（热力图）、缺口清单、部门汇总和按季度的培训计划"),
                          ("check", "查数据：等级越界、岗位没有要求表、技能名对不上、重名、缺部门")):
        c = s.add_parser(name, help=helptxt)
        c.add_argument("file", help="岗位-技能要求表；两张表在同一个 Excel 里时只传这一个")
        c.add_argument("eval", nargs="?", help="人员技能评估表（单独一个文件时）")
        c.add_argument("--sheet-req", help="要求表叫什么（不指定就自动找）")
        c.add_argument("--sheet-eval", help="评估表叫什么（不指定就自动找）")
        if name == "plan":
            c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("sample", help="造示例：岗位技能要求.xlsx 和人员技能评估.xlsx，故意留 5 处问题")
    c.add_argument("--out", help="存到哪个目录（默认当前目录）")
    return hk.run(p, {"plan": cmd_plan, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
