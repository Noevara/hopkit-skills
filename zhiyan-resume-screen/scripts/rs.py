"""简历初筛·条件筛选·打分排序：读简历汇总表（姓名、手机、邮箱、学历、毕业院校、专业、工作年限、
当前职位、技能关键词、期望薪资、到岗时间）和筛选条件表（最低学历、最少年限、必备技能、薪资上限、
到岗天数上限、加分项权重），逐条判硬条件（命中/未命中/缺数据），算匹配分排序，查重复投递和明显
异常，出筛选结果 Excel、面试名单 Excel 和筛选说明 Markdown。不调模型、不猜简历内容。"""
from __future__ import annotations

import argparse
import math
import re
import sys
import unicodedata
from datetime import date
from pathlib import Path

import hk_route as hk

DISCLAIM = ("筛选只按表里的字段和设定的条件算，不看简历正文，也不判断经历真假；条件怎么设、门槛定多高，"
            "要按岗位和用人部门的口径来，结果只是初筛，进面试前还要人工看简历。")

# ---------- 列名 ----------

RESUME_ALIAS = {
    "name": ("姓名", "候选人", "应聘者", "名字"),
    "phone": ("手机", "手机号", "手机号码", "电话", "联系电话", "联系方式"),
    "email": ("邮箱", "电子邮箱", "电子邮件", "email", "邮箱地址"),
    "edu": ("学历", "最高学历", "学历层次", "最高学位"),
    "school": ("毕业院校", "学校", "院校", "毕业学校"),
    "major": ("专业", "所学专业", "专业名称"),
    "years": ("工作年限", "年限", "工作经验", "工作年数", "从业年限"),
    "title": ("当前职位", "职位", "当前岗位", "现职位", "目前职位", "岗位"),
    "skills": ("技能关键词", "技能", "关键词", "技能标签", "掌握技能", "技能特长"),
    "salary": ("期望薪资", "期望工资", "薪资期望", "期望月薪", "期望待遇"),
    "arrive": ("到岗时间", "到岗", "可到岗时间", "到岗日期", "入职时间"),
    "age": ("年龄",),
    "apply": ("投递日期", "投递时间", "提交时间", "简历日期"),
}
ROLE_ORDER = ["name", "phone", "email", "edu", "school", "major", "years", "title",
              "skills", "salary", "arrive", "age", "apply"]
ROLE_NAME = {
    "name": "姓名", "phone": "手机", "email": "邮箱", "edu": "学历", "school": "毕业院校",
    "major": "专业", "years": "工作年限", "title": "当前职位", "skills": "技能关键词",
    "salary": "期望薪资", "arrive": "到岗时间", "age": "年龄", "apply": "投递时间",
}

PARAM_ALIAS = {"k": ("条件", "项目", "筛选条件", "要求", "条件项", "筛选项", "参数"),
               "v": ("值", "要求值", "标准", "条件值", "取值", "设定值")}
BONUS_ALIAS = {"kw": ("关键词", "加分项", "加分关键词", "加分词"),
               "w": ("权重", "分值", "加分", "分数")}

PARAM_KEYS = {
    "edu": ("最低学历", "学历要求", "学历下限", "最低学历要求"),
    "years": ("最少年限", "最低工作年限", "年限要求", "最低年限", "工作年限要求"),
    "must": ("必备技能关键词", "必备技能", "必需技能", "技能要求", "必备关键词", "硬性技能"),
    "salary": ("薪资上限", "期望薪资上限", "最高薪资", "薪资预算", "预算上限", "薪酬上限"),
    "arrive": ("到岗天数上限", "最迟到岗", "到岗期限", "到岗天数"),
    "bonus": ("加分项", "加分关键词", "加分"),
    "title": ("招聘岗位", "目标岗位"),
}

EXCLUDE = ("合计", "小计", "总计", "备注", "说明", "序号", "编号")

EDU_ORDER = [("博士", 5, "博士"), ("硕士", 4, "硕士"), ("研究生", 4, "硕士"), ("mba", 4, "硕士"),
             ("本科", 3, "本科"), ("学士", 3, "本科"), ("大专", 2, "大专"), ("专科", 2, "大专"),
             ("高职", 2, "大专"), ("中专", 1, "中专"), ("高中", 1, "高中"), ("职高", 1, "高中"),
             ("技校", 1, "中专"), ("初中", 0, "初中及以下")]
EDU_RANK = {"博士": 5, "硕士": 4, "本科": 3, "大专": 2, "中专": 1, "高中": 1, "初中及以下": 0, "不限": 0}

CN_NUM = {"零": 0, "一": 1, "两": 2, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7,
          "八": 8, "九": 9, "十": 10, "半": 0.5}

WEIGHT = {"edu": 15, "years": 15, "skills": 20, "salary": 10, "arrive": 10}
BONUS_CAP = 30


# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers, alias):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    order = list(alias)
    for role in order:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in alias[role]:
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
            hit = [a for a in alias[role] if a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def find_header(rows, alias):
    best = (-1, None, {})
    for i, r in enumerate(rows[:12]):
        cols = detect_columns(r, alias)
        if len(cols) > best[0]:
            best = (len(cols), i, cols)
    return best[1], best[2]


# ---------- 数字和日期 ----------

def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "")
    s = s.replace("（", "(").replace("）", ")").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定", "面议", "不限"):
        return None
    s = s.replace("元", "").replace("年", "").replace("岁", "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    if re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s):
        return -float(s) if neg else float(s)
    m = re.fullmatch(r"([零一两二三四五六七八九十半]+)(?:年|个?月|岁)?", s)
    if m:
        t = m.group(1)
        if t == "十":
            return 10.0
        if t.startswith("十"):
            return 10.0 + CN_NUM.get(t[1:], 0)
        if len(t) == 2 and t[0] == "二" and t[1] == "十":
            return 20.0
        if len(t) == 2 and t[1] == "十":
            return CN_NUM.get(t[0], 0) * 10.0
        return float(CN_NUM.get(t, 0))
    m = re.search(r"(\d+(?:\.\d+)?)", s)
    return float(m.group(1)) if m else None


def parse_years(v):
    """"3 年"、"3-5 年"（取下限）、"5 年以上"、"八年" 都认"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v) if v >= 0 else None
    s = str(v).strip().replace("　", "")
    if not s or s in ("无", "应届", "应届生", "0", "-", "—"):
        return 0.0 if s in ("应届", "应届生", "0") else None
    nums = [to_num(x) for x in re.findall(r"\d+(?:\.\d+)?", s)]
    nums = [x for x in nums if x is not None]
    if nums:
        return min(nums)
    return to_num(s)


def parse_salary(v):
    """返回 (低, 高, 原文, 是否区间颠倒)；面议返回 (None, None, 原文, False)"""
    text = "" if v is None else str(v).strip()
    if v is None or isinstance(v, bool) or not text:
        return None, None, text, False
    if isinstance(v, (int, float)):
        return float(v), float(v), text, False
    if any(k in text for k in ("面议", "待定", "不限", "都可以")):
        return None, None, text, False
    toks = re.findall(r"(\d+(?:\.\d+)?)\s*(万|w|W|k|K|千)?", text)
    unit_default = next((u for _, u in toks if u), "")
    vals = []
    for num, u in toks:
        u = u or unit_default
        x = float(num) * {"万": 1e4, "w": 1e4, "W": 1e4, "k": 1e3, "K": 1e3, "千": 1e3}.get(u, 1.0)
        vals.append(x)
    vals = [x for x in vals if x > 0]
    if not vals:
        return None, None, text, False
    rev = len(vals) >= 2 and vals[0] > vals[-1]
    return min(vals), max(vals), text, rev


def parse_arrive(v, today):
    """到岗时间 → 多少天；随时 0，一周内 7，一个月 30，2026-01-05 这种按到那天算"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return int(v)
    s = str(v).strip().replace("　", "")
    if not s:
        return None
    if any(k in s for k in ("随时", "立即", "马上", "即刻", "现在")):
        return 0
    if any(k in s for k in ("面议", "待定", "另议", "再定")):
        return None
    m = re.search(r"(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})", s)
    if m:
        try:
            d = date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
        return max((d - today).days, 0)
    n = re.search(r"(\d+(?:\.\d+)?)", s)
    x = float(n.group(1)) if n else None
    if x is None:
        cn = re.search(r"([一两二三四五六七八九十半])", s)
        if cn:
            x = float(CN_NUM.get(cn.group(1), 0))
    if x is None:
        return None
    if "周" in s or "星期" in s:
        return int(round(x * 7))
    if "月" in s:
        return int(round(x * 30))
    if "年" in s:
        return int(round(x * 365))
    return int(round(x))


def parse_edu(v):
    if v is None or isinstance(v, bool):
        return None, ""
    s = str(v).strip().replace("　", "")
    if not s:
        return None, ""
    low = s.lower()
    if "不限" in s:
        return 0, "不限"
    for kw, rank, name in EDU_ORDER:
        if kw in low:
            return rank, name
    return None, s


def parse_config_value(raw, kind):
    if raw is None:
        return None
    if isinstance(raw, (int, float)) and not isinstance(raw, bool):
        return float(raw)
    s = str(raw).strip()
    if kind == "edu":
        return s
    m = re.search(r"\d+(?:\.\d+)?", s.replace(",", "").replace("，", ""))
    if m:
        x = float(m.group(0))
        if "万" in s:
            x *= 1e4
        elif "k" in s.lower() or "千" in s:
            x *= 1e3
        return x
    return None


def split_words(s):
    if s is None:
        return []
    if isinstance(s, (list, tuple)):
        return [str(x).strip() for x in s if str(x).strip()]
    return [x for x in re.split(r"[、，,;；/|｜\s]+", str(s).strip()) if x]


def parse_bonus_text(s):
    out = []
    for part in re.split(r"[、，,;；|\n]+", str(s or "")):
        part = part.strip()
        if not part:
            continue
        m = re.match(r"(.+?)\s*[=:：]\s*(\d+(?:\.\d+)?)\s*分?$", part)
        if m:
            out.append((m.group(1).strip(), float(m.group(2))))
        else:
            m = re.match(r"(.+?)[（(]?\s*(\d+(?:\.\d+)?)\s*分?[）)]?$", part)
            if m:
                out.append((m.group(1).strip(), float(m.group(2))))
            else:
                out.append((part, 1.0))
    return out


# ---------- 读表 ----------

def read_book(f):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        import csv
        import io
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
        out = []
        for name in wb.sheetnames:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            out.append((name, rows[:20000]))
        return out
    finally:
        wb.close()


def pick_resume(tables, sheet=None):
    best = None
    for name, rows in tables:
        if sheet and name != sheet:
            continue
        if not rows:
            continue
        hrow, cols = find_header(rows, RESUME_ALIAS)
        if hrow is None or "name" not in cols:
            continue
        score = len(cols) + 3
        if best is None or score > best[0]:
            best = (score, name, rows, hrow, cols)
    return None if best is None else best[1:]


def pick_param(tables):
    best = None
    for name, rows in tables:
        if not rows:
            continue
        hrow, cols = find_header(rows, PARAM_ALIAS)
        if hrow is None or "k" not in cols or "v" not in cols:
            continue
        hits = sum(1 for i in range(hrow + 1, len(rows))
                   if rows[i] and cols["k"] < len(rows[i]) and match_key(rows[i][cols["k"]]))
        if hits >= 1 and (best is None or hits > best[0]):
            best = (hits, name, rows, hrow, cols)
    return None if best is None else best[1:]


def pick_bonus(tables):
    best = None
    for name, rows in tables:
        if not rows:
            continue
        hrow, cols = find_header(rows, BONUS_ALIAS)
        if hrow is None or "kw" not in cols or "w" not in cols:
            continue
        n = len([r for r in rows[hrow + 1:] if r and any(v is not None for v in r)])
        if n and (best is None or n > best[0]):
            best = (n, name, rows, hrow, cols)
    return None if best is None else best[1:]


def match_key(raw):
    k = norm(raw)
    if not k:
        return None
    for role in ("edu", "years", "must", "salary", "arrive", "bonus", "title"):
        for a in PARAM_KEYS[role]:
            if k == a:
                return role
    for role in ("edu", "years", "must", "salary", "arrive", "bonus", "title"):
        for a in PARAM_KEYS[role]:
            if a in k:
                return role
    return None


def load_config(tables):
    cfg = {"edu": None, "edu_rank": None, "min_years": None, "must": [], "salary_max": None,
           "arrive_max": None, "bonus": [], "title": "", "src": ""}
    p = pick_param(tables)
    b = pick_bonus(tables)
    if p is None and b is None:
        raise hk.UserError("没认出筛选条件表：需要一张「条件 + 值」两列的表（最低学历、最少年限、"
                           "必备技能关键词、薪资上限、到岗天数上限），或者一张「关键词 + 权重」的加分项表")
    if p is not None:
        name, rows, hrow, cols = p
        cfg["src"] = f"筛选条件表「{name}」"
        for i in range(hrow + 1, len(rows)):
            row = rows[i] or []
            if cols["k"] >= len(row):
                continue
            role = match_key(row[cols["k"]])
            raw = row[cols["v"]] if cols["v"] < len(row) else None
            if role is None or raw is None or not str(raw).strip():
                continue
            if role == "edu":
                cfg["edu"] = str(raw).strip()
                cfg["edu_rank"] = parse_edu(raw)[0]
                if cfg["edu_rank"] is None:
                    raise hk.UserError(f"条件表里的最低学历「{raw}」认不出：写 本科 / 大专 / 硕士 / 博士，"
                                       "或者写「不限」")
            elif role == "years":
                cfg["min_years"] = parse_config_value(raw, "num")
            elif role == "salary":
                cfg["salary_max"] = parse_config_value(raw, "salary")
            elif role == "arrive":
                cfg["arrive_max"] = parse_config_value(raw, "num")
                if cfg["arrive_max"] is not None:
                    cfg["arrive_max"] = int(cfg["arrive_max"])
            elif role == "must":
                cfg["must"] = split_words(raw)
            elif role == "bonus":
                cfg["bonus"] += parse_bonus_text(raw)
            elif role == "title":
                cfg["title"] = str(raw).strip()
    if b is not None:
        name, rows, hrow, cols = b
        cfg["src"] = (cfg["src"] + "＋" if cfg["src"] else "") + f"加分项表「{name}」"
        for i in range(hrow + 1, len(rows)):
            row = rows[i] or []
            if cols["kw"] >= len(row):
                continue
            kw = str(row[cols["kw"]] or "").strip()
            if not kw:
                continue
            w = to_num(row[cols["w"]]) if cols["w"] < len(row) else None
            cfg["bonus"].append((kw, 1.0 if w is None else w))
    seen, uniq = set(), []
    for kw, w in cfg["bonus"]:
        if norm(kw) in seen:
            continue
        seen.add(norm(kw))
        uniq.append((kw, w))
    cfg["bonus"] = uniq
    hard = [x for x in (cfg["edu"], cfg["min_years"], cfg["must"], cfg["salary_max"],
                        cfg["arrive_max"]) if x not in (None, [], 0.0)]
    if not hard:
        raise hk.UserError("条件表里一条硬条件都没认出来：至少要写最低学历、最少年限、必备技能关键词、"
                           "薪资上限、到岗天数上限中的一条")
    return cfg


# ---------- 简历 ----------

def read_candidates(rows, hrow, cols, today):
    cands = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        name = str(g("name") or "").strip()
        if name in ("合计", "小计", "总计") or name.startswith("合计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        phone_raw = str(g("phone") or "").strip()
        email_raw = str(g("email") or "").strip()
        c = {
            "row": i + 1, "name": name, "phone_raw": phone_raw, "email_raw": email_raw,
            "school": str(g("school") or "").strip(), "major": str(g("major") or "").strip(),
            "title": str(g("title") or "").strip(), "skills": str(g("skills") or "").strip(),
            "salary_raw": g("salary"), "arrive_raw": g("arrive"), "age_raw": g("age"),
            "edu_raw": g("edu"), "years_raw": g("years"), "apply_raw": g("apply"),
        }
        c["phone"] = re.sub(r"[\s\-()（）]", "", phone_raw).replace("+86", "")
        c["email"] = email_raw.lower()
        c["edu_rank"], c["edu_name"] = parse_edu(g("edu"))
        c["years"] = parse_years(g("years"))
        c["sal_low"], c["sal_high"], c["sal_text"], c["sal_rev"] = parse_salary(g("salary"))
        c["arrive"] = parse_arrive(g("arrive"), today)
        c["age"] = to_num(g("age"))
        cands.append(c)
    return cands


def text_of(c):
    return " ".join(x for x in (c["skills"], c["title"], c["major"], c["school"], c["edu_name"])
                    if x).lower()


def skill_text(c):
    s = c["skills"]
    if s:
        return s.lower()
    return " ".join(x for x in (c["title"], c["major"]) if x).lower()


# ---------- 判 ----------

def age_year_msg(c):
    sa = c["age"] - c["years"]
    if sa < 0:
        return f"工作年限 {c['years']:g} 年比年龄 {c['age']:g} 岁还大，两个数至少有一个填错"
    return (f"工作年限 {c['years']:g} 年，年龄 {c['age']:g} 岁：等于 {sa:g} 岁就上班了，"
            "两个数至少有一个填错")


def evaluate(c, cfg):
    sc, gaps, fails, abn = {}, [], [], []
    if c["sal_rev"]:
        abn.append(f"期望薪资区间上下颠倒（{c['sal_text']}），按低到高取")
    if not c["name"]:
        abn.append("没写姓名")
    if c["phone_raw"] and not re.fullmatch(r"1[3-9]\d{9}", c["phone"]):
        abn.append(f"手机号格式不对（{c['phone_raw']}）")
    if c["email_raw"] and not re.fullmatch(r"[^@\s]+@[^@\s]+\.[A-Za-z]{2,}", c["email_raw"]):
        abn.append(f"邮箱格式不对（{c['email_raw']}）")
    if c["age"] is not None and c["years"] is not None and c["years"] > c["age"] - 16:
        abn.append(age_year_msg(c))
    if c["years"] is not None and c["years"] < 0:
        abn.append(f"工作年限是负数（{c['years']:g}）")
        c["years"] = None

    # 学历
    if cfg["edu_rank"] is None or cfg["edu_rank"] == 0:
        sc["edu"] = WEIGHT["edu"]
        c["edu_v"] = "没设学历条件"
    elif c["edu_rank"] is None:
        sc["edu"] = 7.0
        gaps.append("学历")
        c["edu_v"] = "缺数据"
    elif c["edu_rank"] >= cfg["edu_rank"]:
        sc["edu"] = WEIGHT["edu"]
        c["edu_v"] = "达标"
    else:
        sc["edu"] = 0.0
        fails.append(f"学历 {c['edu_name']} 低于要求 {cfg['edu']}")
        c["edu_v"] = "未达标"

    # 年限
    if cfg["min_years"] is None:
        sc["years"] = WEIGHT["years"]
        c["years_v"] = "没设年限条件"
    elif c["years"] is None:
        sc["years"] = 7.0
        gaps.append("工作年限")
        c["years_v"] = "缺数据"
    elif c["years"] >= cfg["min_years"]:
        sc["years"] = WEIGHT["years"]
        c["years_v"] = "达标"
    else:
        d = math.ceil(cfg["min_years"] - c["years"])
        sc["years"] = max(0.0, WEIGHT["years"] - 5 * d)
        fails.append(f"工作年限 {c['years']:g} 年，不到 {cfg['min_years']:g} 年")
        c["years_v"] = f"差 {d} 年"

    # 必备技能
    src = skill_text(c)
    hits = [k for k in cfg["must"] if k.lower() in src]
    miss = [k for k in cfg["must"] if k.lower() not in src]
    c["hits"], c["miss"] = hits, miss
    if not cfg["must"]:
        sc["skills"] = WEIGHT["skills"]
        c["skills_v"] = "没设技能条件"
    elif not c["skills"]:
        sc["skills"] = 0.0
        gaps.append("技能关键词")
        c["skills_v"] = "缺数据"
    else:
        sc["skills"] = round(WEIGHT["skills"] * len(hits) / len(cfg["must"]), 1)
        if miss:
            fails.append("缺必备技能：" + "、".join(miss))
        c["skills_v"] = f"命中 {len(hits)}/{len(cfg['must'])}"

    # 薪资
    if cfg["salary_max"] is None:
        sc["salary"] = WEIGHT["salary"]
        c["salary_v"] = "没设薪资条件"
    elif c["sal_high"] is None:
        sc["salary"] = 5.0
        gaps.append("期望薪资")
        c["salary_v"] = "缺数据"
    elif c["sal_high"] <= cfg["salary_max"]:
        sc["salary"] = WEIGHT["salary"]
        c["salary_v"] = "在上限内"
    else:
        over = (c["sal_high"] / cfg["salary_max"] - 1) * 100
        sc["salary"] = max(0.0, WEIGHT["salary"] - 2 * math.ceil(over / 5 - 1e-9))
        fails.append(f"期望薪资 {c['sal_high']:g} 超上限 {cfg['salary_max']:g}（高 {over:.0f}%）")
        c["salary_v"] = f"超 {over:.0f}%"

    # 到岗
    if cfg["arrive_max"] is None:
        sc["arrive"] = WEIGHT["arrive"]
        c["arrive_v"] = "没设到岗条件"
    elif c["arrive"] is None:
        sc["arrive"] = 5.0
        gaps.append("到岗时间")
        c["arrive_v"] = "缺数据"
    elif c["arrive"] <= cfg["arrive_max"]:
        sc["arrive"] = WEIGHT["arrive"]
        c["arrive_v"] = "在期限内"
    else:
        over = c["arrive"] - cfg["arrive_max"]
        sc["arrive"] = max(0.0, WEIGHT["arrive"] - 2 * math.ceil(over / 7 - 1e-9))
        fails.append(f"到岗要 {c['arrive']} 天，超过 {cfg['arrive_max']} 天上限")
        c["arrive_v"] = f"超 {over} 天"

    # 加分项
    full = text_of(c)
    flat = full.replace(" ", "")
    bh = [(k, w) for k, w in cfg["bonus"] if norm(k) and (norm(k) in full or norm(k) in flat)]
    seen, bh2 = set(), []
    for k, w in bh:
        if k in seen:
            continue
        seen.add(k)
        bh2.append((k, w))
    c["bhits"] = bh2
    bonus = min(BONUS_CAP, sum(w for _, w in bh2))
    total = sum(sc.values()) + bonus
    c["score"] = round(min(total, 100.0), 1)
    c["bonus"] = round(bonus, 1)
    c["sc"] = sc
    c["gaps"], c["fails"], c["abn"] = gaps, fails, abn
    if abn:
        c["verdict"] = "不通过"
    elif fails:
        c["verdict"] = "不通过"
    elif gaps:
        c["verdict"] = "待定"
    else:
        c["verdict"] = "通过"
    return c


def mark_dups(cands):
    groups = {}
    for c in cands:
        key = ("p", c["phone"]) if re.fullmatch(r"1[3-9]\d{9}", c["phone"] or "") else None
        if key is None and c["email"]:
            key = ("e", c["email"])
        if key:
            groups.setdefault(key, []).append(c)
    dups = []
    for key, g in groups.items():
        if len(g) < 2:
            continue

        def newest(x):
            if x["apply_raw"] is not None:
                n = to_num(str(x["apply_raw"]).replace("-", "").replace("/", "")[:8])
                if n is not None:
                    return (n, x["row"])
            return (0, x["row"])

        g = sorted(g, key=newest)
        keep = g[-1]
        keep["keep"] = True
        for x in g[:-1]:
            x["dup_of"] = keep["row"]
    for c in cands:
        if c.get("dup_of"):
            c["abn"] = list(c["abn"]) + [f"同一人重复投递：第 {c['dup_of']} 行更新（同一手机号或邮箱），"
                                         "保留最新的那条"]
            c["verdict"] = "不通过"
            dups.append(c)
    return dups


def issues(cands):
    out = []

    def add(lv, c, what, fix):
        out.append((lv, c["name"] or "（没写姓名）", c["row"], what, fix))

    for c in cands:
        if not c["name"]:
            add("✘", c, "姓名空着", "每行都要有姓名；没有姓名的行在读表时会被当成空行跳过")
        if not c["phone_raw"]:
            add("⚠", c, "没填手机号", "补上 11 位手机号：面试通知和重复投递都靠它认人")
        elif not re.fullmatch(r"1[3-9]\d{9}", c["phone"]):
            add("✘", c, f"手机号格式不对：{c['phone_raw']}",
                "写成 11 位手机号（1 开头，第二位 3–9），去掉空格、横杠和 +86；座机不行")
        if not c["email_raw"]:
            add("⚠", c, "没填邮箱", "补上邮箱：面试通知和重复投递都靠它")
        elif not re.fullmatch(r"[^@\s]+@[^@\s]+\.[A-Za-z]{2,}", c["email_raw"]):
            add("⚠", c, f"邮箱格式看着不对：{c['email_raw']}",
                "核对有没有漏 @ 或域名后缀；不影响筛选，但发通知会退信")
        if c["edu_rank"] is None:
            if str(c["edu_raw"] or "").strip():
                add("✘", c, f"学历认不出：{c['edu_raw']}",
                    "写 博士 / 硕士 / 本科 / 大专 / 中专 / 高中；专升本、统招本科写「本科」，"
                    "研究生写「硕士」")
            else:
                add("⚠", c, "学历空着", "补上最高学历：硬条件里的最低学历要用它判")
        if c["years"] is None:
            add("⚠", c, "工作年限空着或认不出：" +
                (str(c["years_raw"]).strip() if c["years_raw"] is not None else "（空）"),
                "写数字（3）或「3 年」「3-5 年」（区间按下限算）；应届生写 0")
        if c["sal_rev"]:
            add("✘", c, f"期望薪资区间上下颠倒：{c['sal_text']}",
                "改成「低-高」，比如 15000-20000；现在是高在前，已按低到高取")
        elif c["sal_high"] is None:
            add("⚠", c, "期望薪资空着或认不出：" + (c["sal_text"] or "（空）"),
                "写 15000 或 15k 或 1.5 万；面议的写「面议」，会按缺数据处理")
        if c["arrive"] is None:
            add("⚠", c, "到岗时间空着或认不出：" +
                (str(c["arrive_raw"]).strip() if c["arrive_raw"] is not None else "（空）"),
                "写「随时」「一周内」「30 天」「一个月」，或者具体日期 2026-01-05")
        if c["age"] is not None and c["years"] is not None and c["years"] > c["age"] - 16:
            add("✘", c, age_year_msg(c),
                "两个数至少有一个填错：按身份证或简历核对年龄，按社保记录核对工作年限")
        if c.get("dup_of"):
            add("✘", c, f"重复投递：和第 {c['dup_of']} 行是同一个手机号或邮箱，本行不是最新",
                f"以第 {c['dup_of']} 行为准；重复投递的这行不进入筛选，避免同一人占两个名额")
        if not c["skills"]:
            add("⚠", c, "技能关键词空着", "把简历里的技能写进这一列（用、或逗号隔开）：必备技能和加分项都靠它")
    order = {"✘": 0, "⚠": 1, "·": 2}
    out.sort(key=lambda p: (order[p[0]], p[2]))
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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d.,]+%?", str(v))
                                                 is not None))
                       for i, v in enumerate(r)))


def money(x):
    return "—" if x is None else f"{x:,.0f}"


def sal_txt(c):
    if c["sal_high"] is None:
        return c["sal_text"] or "—"
    if c["sal_low"] is not None and c["sal_low"] != c["sal_high"]:
        return f"{c['sal_low']:,.0f}-{c['sal_high']:,.0f}"
    return f"{c['sal_high']:,.0f}"


def arrive_txt(c):
    if c["arrive"] is None:
        return "—"
    return "随时" if c["arrive"] == 0 else f"{c['arrive']} 天"


# ---------- Excel ----------

def sheet_head(ws, head, widths, row=1):
    from openpyxl.styles import Alignment, Font, PatternFill
    fill = PatternFill("solid", fgColor="DCE6F1")
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    from openpyxl.utils import get_column_letter
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def write_result(out, cands, cfg, prob, today, src, dup_n):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="C6EFCE")
    grey = PatternFill("solid", fgColor="EDEDED")
    wb = Workbook()

    passed = sorted([c for c in cands if c["verdict"] == "通过"], key=lambda x: -x["score"])
    pending = sorted([c for c in cands if c["verdict"] == "待定"], key=lambda x: -x["score"])
    failed = sorted([c for c in cands if c["verdict"] == "不通过"], key=lambda x: -x["score"])

    def fill_list(ws, rows, tag):
        ws["A1"] = f"{tag}（{len(rows)} 人）：{cfg['title'] or '招聘岗位没填'}　｜　条件：{cond_line(cfg)}"
        ws["A1"].font = Font(bold=True, size=12)
        head = ["排名", "姓名", "匹配分", "学历", "毕业院校", "专业", "工作年限", "当前职位",
                "期望薪资", "到岗", "命中必备技能", "加分项", "缺数据 / 未命中", "备注"]
        sheet_head(ws, head, [6, 10, 8, 8, 20, 12, 9, 16, 12, 9, 20, 26, 30, 30], 3)
        ws.freeze_panes = "C4"
        for r, c in enumerate(rows, 4):
            note = []
            if c.get("dup_of"):
                note.append(f"重复投递，以第 {c['dup_of']} 行为准")
            if c["abn"]:
                note.append("异常：" + "；".join(c["abn"]))
            if c["fails"]:
                note.append("；".join(c["fails"]))
            vals = [r - 3, c["name"], c["score"], c["edu_name"], c["school"], c["major"],
                    c["years"], c["title"], sal_txt(c), arrive_txt(c),
                    "、".join(c["hits"]) or "—",
                    "、".join(f"{k}+{w:g}" for k, w in c["bhits"]) or "—",
                    "、".join(c["gaps"] + ([f"缺 {x}" for x in c["miss"]])) or "—",
                    "；".join(note)]
            for j, v in enumerate(vals, 1):
                cell = ws.cell(r, j, v)
                if j == 3:
                    cell.number_format = "0.0"
                elif j == 7:
                    cell.number_format = "0.#"
                if j >= 13:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")
            if tag.startswith("通过"):
                ws.cell(r, 3).fill = green
            elif tag.startswith("待定"):
                ws.cell(r, 3).fill = yellow

    ws = wb.active
    ws.title = "通过"
    fill_list(ws, passed, "通过")
    ws2 = wb.create_sheet("待定")
    fill_list(ws2, pending, "待定")
    ws3 = wb.create_sheet("不通过")
    fill_list(ws3, failed, "不通过")

    # 打分明细
    ws4 = wb.create_sheet("打分明细")
    ws4["A1"] = "打分明细：学历 15 + 年限 15 + 必备技能 20 + 薪资 10 + 到岗 10 + 加分项（封顶 30），总分封顶 100"
    ws4["A1"].font = Font(bold=True, size=11)
    head = ["序号", "姓名", "判定", "总分", "学历分", "年限分", "技能分", "薪资分", "到岗分",
            "加成分", "学历", "学历判定", "年限", "年限判定", "技能命中", "技能判定",
            "期望薪资", "薪资判定", "到岗", "到岗判定", "加分命中", "缺数据"]
    sheet_head(ws4, head, [5, 10, 8, 7, 7, 7, 7, 7, 7, 7, 8, 10, 7, 10, 10, 12, 12, 10,
                           8, 10, 30, 22], 3)
    ws4.freeze_panes = "C4"
    order = {"通过": 0, "待定": 1, "不通过": 2}
    for r, c in enumerate(sorted(cands, key=lambda x: (order[x["verdict"]], -x["score"])), 4):
        vals = [r - 3, c["name"], c["verdict"], c["score"],
                c["sc"]["edu"], c["sc"]["years"], c["sc"]["skills"], c["sc"]["salary"],
                c["sc"]["arrive"], c["bonus"],
                c["edu_name"], c["edu_v"], c["years"], c["years_v"],
                f"{len(c['hits'])}/{len(cfg['must'])}" if cfg["must"] else "—", c["skills_v"],
                sal_txt(c), c["salary_v"], arrive_txt(c), c["arrive_v"],
                "、".join(f"{k}+{w:g}" for k, w in c["bhits"]) or "—",
                "、".join(c["gaps"]) or "—"]
        for j, v in enumerate(vals, 1):
            cell = ws4.cell(r, j, v)
            if j == 4:
                cell.number_format = "0.0"
            elif 5 <= j <= 10:
                cell.number_format = "0.0"
            elif j == 13:
                cell.number_format = "0.#"
            if j == 3:
                cell.fill = green if v == "通过" else (yellow if v == "待定" else red)

    # 未通过原因
    ws5 = wb.create_sheet("未通过原因")
    head = ["序号", "姓名", "匹配分", "原因分类", "具体原因", "怎么处理"]
    sheet_head(ws5, head, [5, 10, 8, 14, 52, 52])
    ws5.freeze_panes = "C2"
    r = 2
    for c in failed:
        reasons = []
        for a in c["abn"]:
            reasons.append(("数据异常", a))
        for f in c["fails"]:
            reasons.append(("硬条件未命中", f))
        if not reasons:
            reasons.append(("其他", "条件都过了但被判不通过，请复核"))
        for kind, what in reasons:
            fix = {
                "数据异常": "先核对原简历把字段改对，改完重新跑；异常没排除前不进面试",
                "硬条件未命中": "确实不符合就放弃；条件定得偏严的话，先和用人部门确认再放宽重跑",
                "其他": "人工复核这一行",
            }[kind]
            if kind == "数据异常" and "重复投递" in what:
                fix = f"以最新那条为准，这条不用再通知；同一人只占一个名额"
            vals = [r - 1, c["name"], c["score"], kind, what, fix]
            for j, v in enumerate(vals, 1):
                cell = ws5.cell(r, j, v)
                if j == 3:
                    cell.number_format = "0.0"
                if j >= 5:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")
            ws5.cell(r, 4).fill = grey if kind == "数据异常" else red
            r += 1
    if r == 2:
        ws5.cell(2, 2, "没有不通过的")
    wb.save(str(out))


def write_interview(out, passed, cfg, today, src):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    wb = Workbook()
    ws = wb.active
    ws.title = "面试名单"
    ws["A1"] = f"面试名单：{cfg['title'] or '招聘岗位'}（{len(passed)} 人，按匹配分排序）"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = (f"筛选日期 {today.isoformat()}　｜　来源：{src}　｜　"
                f"匹配分 = 硬条件得分 + 加分项，满分 100；名单只含硬条件全部命中的人")
    ws["A2"].font = Font(size=9, color="808080")
    head = ["排名", "姓名", "手机", "邮箱", "匹配分", "学历", "毕业院校", "专业", "工作年限",
            "当前职位", "期望薪资", "到岗", "命中必备技能", "加分项", "建议安排"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True, size=10)
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    from openpyxl.utils import get_column_letter
    for j, w in enumerate([6, 10, 13, 26, 8, 8, 20, 12, 9, 16, 12, 9, 22, 26, 18], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C5"
    for r, c in enumerate(passed, 5):
        plan = "第一轮：本周内约" if r <= 7 else "第一轮：下批安排"
        vals = [r - 4, c["name"], c["phone"] or "—", c["email"] or "—", c["score"],
                c["edu_name"], c["school"], c["major"], c["years"], c["title"],
                sal_txt(c), arrive_txt(c), "、".join(c["hits"]) or "—",
                "、".join(f"{k}+{w:g}" for k, w in c["bhits"]) or "—", plan]
        for j, v in enumerate(vals, 1):
            cell = ws.cell(r, j, v)
            if j == 5:
                cell.number_format = "0.0"
            elif j == 9:
                cell.number_format = "0.#"
            if j == 1:
                cell.alignment = Alignment(horizontal="center")
    r = 5 + len(passed) + 1
    ws.cell(r, 2, f"合计 {len(passed)} 人；匹配分和命中技能来自筛选表，面试前请人工核对简历。").font = \
        Font(size=9, color="808080")
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    wb.save(str(out))


def cond_line(cfg):
    parts = []
    if cfg["edu"]:
        parts.append(f"学历 ≥ {cfg['edu']}")
    if cfg["min_years"] is not None:
        parts.append(f"年限 ≥ {cfg['min_years']:g} 年")
    if cfg["must"]:
        parts.append("必备 " + "、".join(cfg["must"]))
    if cfg["salary_max"] is not None:
        parts.append(f"薪资 ≤ {cfg['salary_max']:,.0f}")
    if cfg["arrive_max"] is not None:
        parts.append(f"到岗 ≤ {cfg['arrive_max']} 天")
    return "；".join(parts) or "没设硬条件"


# ---------- Markdown ----------

def write_md(out, cands, cfg, prob, today, src, dup_n, mapping):
    passed = [c for c in cands if c["verdict"] == "通过"]
    pending = [c for c in cands if c["verdict"] == "待定"]
    failed = [c for c in cands if c["verdict"] == "不通过"]
    hard = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    L = []
    L.append("# 简历初筛说明")
    L.append("")
    L.append(f"- 筛选日期：{today.isoformat()}")
    L.append(f"- 数据来源：{src}")
    L.append(f"- 岗位：{cfg['title'] or '（条件表里没写招聘岗位）'}")
    L.append(f"- 条件来源：{cfg['src']}")
    L.append(f"- 简历 {len(cands)} 份：通过 {len(passed)}、待定 {len(pending)}、不通过 {len(failed)}"
             f"（其中重复投递 {dup_n} 份）")
    L.append("")
    L.append("## 一、硬条件（逐条判命中 / 未命中 / 缺数据）")
    L.append("")
    L.append("| 条件 | 要求 | 怎么判 |")
    L.append("|---|---|---|")
    L.append(f"| 最低学历 | {cfg['edu'] or '没设'} | 博士 5 > 硕士 4 > 本科 3 > 大专 2 > 中专 1 > 高中 1；"
             f"高于等于要求算命中，低于算未命中，空着算缺数据 |")
    L.append(f"| 最少年限 | {'%g 年' % cfg['min_years'] if cfg['min_years'] is not None else '没设'} "
             f"| 表里的工作年限 ≥ 要求算命中；写「3-5 年」的取下限 3；应届写 0 |")
    L.append(f"| 必备技能 | {'、'.join(cfg['must']) or '没设'} | 在「技能关键词」里找（这一列空着时退到"
             f"「当前职位」「专业」里找），不区分大小写；少一个就算未命中 |")
    L.append(f"| 薪资上限 | {money(cfg['salary_max']) if cfg['salary_max'] is not None else '没设'} "
             f"| 期望薪资的**上限** ≤ 要求算命中；区间上下颠倒的按低到高取并标异常 |")
    L.append(f"| 到岗天数 | {cfg['arrive_max'] if cfg['arrive_max'] is not None else '没设'} 天 "
             f"| 「随时」0 天、「一周内」7 天、「一个月」30 天、具体日期按到那天算 |")
    L.append("")
    L.append("## 二、匹配分怎么算（满分 100）")
    L.append("")
    L.append("| 维度 | 满分 | 怎么给分 |")
    L.append("|---|---|---|")
    L.append("| 学历 | 15 | 达标 15；缺数据 7；不达标 0 |")
    L.append("| 工作年限 | 15 | 达标 15；缺数据 7；每差 1 年扣 5（最多扣到 0） |")
    L.append(f"| 必备技能 | 20 | 命中数 ÷ 必备总数 × 20；技能列空着 0（算缺数据） |")
    L.append("| 期望薪资 | 10 | 在上限内 10；缺数据 5；每超 5% 扣 2（最多扣到 0） |")
    L.append("| 到岗 | 10 | 在期限内 10；缺数据 5；每超 7 天扣 2（最多扣到 0） |")
    L.append(f"| 加分项 | 封顶 30 | 命中关键词就加它的权重；在技能、当前职位、专业、院校、学历里找 |")
    L.append("")
    L.append("总分 = 五项硬条件得分 + 加分项，封顶 100，保留一位小数。")
    L.append("")
    L.append("## 三、怎么判通过 / 待定 / 不通过")
    L.append("")
    L.append("- **不通过**：任何一条硬条件明确不满足，或者数据异常（手机号格式错、薪资区间颠倒、"
             "年限超过年龄减 16、重复投递的非最新那条）。")
    L.append("- **待定**：硬条件没有一条明确不满足，但至少有一项缺数据（学历、年限、技能、薪资、"
             "到岗有时间没填），判不了。补上数据重新跑就能定。")
    L.append("- **通过**：所有硬条件都明确命中、没有数据异常。")
    L.append("")
    L.append("## 四、加分项")
    L.append("")
    if cfg["bonus"]:
        L.append("| 关键词 | 权重 | 命中人数 |")
        L.append("|---|---|---|")
        for k, w in cfg["bonus"]:
            n = sum(1 for c in cands if any(x == k for x, _ in c["bhits"]))
            L.append(f"| {k} | {w:g} | {n} |")
    else:
        L.append("条件表里没设加分项。")
    L.append("")
    L.append(f"加分项合计封顶 {BONUS_CAP} 分；同一个关键词只算一次。")
    L.append("")
    L.append("## 五、查出来的数据问题")
    L.append("")
    if hard or warn:
        L.append("| 级别 | 姓名 | 行 | 问题 | 怎么改 |")
        L.append("|---|---|---|---|---|")
        for lv, nm, rn, what, fix in prob:
            L.append(f"| {lv} | {nm} | {rn} | {what} | {fix} |")
    else:
        L.append("没查出问题。")
    L.append("")
    L.append("## 六、复核建议")
    L.append("")
    acts = []
    if hard:
        acts.append(f"先改 {len(hard)} 条 ✘：手机号、薪资区间、年龄和年限对不上、重复投递，"
                    "改完重新跑一遍。")
    if pending:
        acts.append(f"{len(pending)} 人待定（缺数据）：补上学历 / 年限 / 薪资 / 到岗时间其中缺的那项，"
                    "重新跑就能定。")
    if passed:
        acts.append(f"{len(passed)} 人进名单：按匹配分从高到低约面试，前几位优先。")
    if failed:
        acts.append(f"{len(failed)} 人不通过：原因写在「未通过原因」页，"
                    "拿不准的抽 3–5 份人工看一下，确认筛选规则没跑偏。")
    acts.append("规则偏严（通过太少）就先放宽薪资或到岗天数；偏松就加必备技能或提高年限，"
                "同一天两份结果对比着看。")
    for i, t in enumerate(acts, 1):
        L.append(f"{i}. {t}")
    L.append("")
    L.append("## 七、口径和没做的")
    L.append("")
    for t in [
        "只按表里的字段判，不读简历正文、不调模型、不猜内容；字段空着就是「缺数据」，不替人补。",
        "学历档位：博士 5、硕士 4、本科 3、大专 2、中专 1、高中 1、初中及以下 0；"
        "「研究生」按硕士算，「专升本」「统招本科」按本科算。",
        "工作年限：「3-5 年」取下限 3；「5 年以上」取 5；应届生写 0。",
        "期望薪资：写区间取上限去比薪资上限；「面议」按缺数据处理。",
        "重复投递：手机号或邮箱相同算同一人；有「投递时间」列按时间保留最新，没有就按表里靠下的行更新。",
        "异常只标不改：手机号、邮箱、薪资区间、年限和年龄对不上，标出来让人去核对原简历。",
    ]:
        L.append(f"- {t}")
    L.append("")
    L.append(f"> {DISCLAIM}")
    out.write_text("\n".join(L) + "\n", encoding="utf-8")


# ---------- 命令 ----------

EMPTY_CFG = {"edu": None, "edu_rank": None, "min_years": None, "must": [], "salary_max": None,
             "arrive_max": None, "bonus": [], "title": "", "src": ""}


def load(a, need_cfg=True):
    paths = list(a.files or [])
    if not paths:
        raise hk.UserError("给文件：screen 简历汇总.xlsx（条件表可以放在同一个工作簿里），"
                           "或者 screen 简历汇总.xlsx 筛选条件.xlsx")
    files = [hk.need_file(p, ".xlsx", ".xlsm", ".csv", ".xls") for p in paths]
    tables = []
    for f in files:
        for name, rows in read_book(f):
            tables.append((f"{f.name}·{name}" if len(files) > 1 else name, rows))
    try:
        cfg = load_config(tables)
    except hk.UserError:
        if need_cfg:
            raise
        cfg = dict(EMPTY_CFG)
        cfg["src"] = "没找到条件表（只查数据，不判条件）"
    got = pick_resume(tables, a.sheet)
    if got is None:
        raise hk.UserError("没认出简历汇总表：需要「姓名」列（表头放在前几行，别合并单元格），"
                           "其余列按「手机、邮箱、学历、毕业院校、专业、工作年限、当前职位、"
                           "技能关键词、期望薪资、到岗时间」认")
    name, rows, hrow, cols = got
    mapping = {}
    if getattr(a, "map", None):
        head = rows[hrow] or []
        hs = [norm(h) for h in head]
        for pair in str(a.map).split(","):
            pair = pair.strip()
            if not pair or "=" not in pair:
                continue
            role, colname = pair.split("=", 1)
            role, colname = role.strip(), norm(colname)
            role = {v: k for k, v in ROLE_NAME.items()}.get(role, role)
            if role not in RESUME_ALIAS:
                raise hk.UserError(f"--map 里的「{role}」认不出：可用 "
                                   f"{'、'.join(ROLE_NAME[x] for x in ROLE_ORDER)}")
            if colname not in hs:
                raise hk.UserError(f"--map 里写的列「{colname}」不在表头里；表头有："
                                   f"{'、'.join(str(x) for x in head if x)}")
            cols[role] = hs.index(colname)
            mapping[role] = str(head[hs.index(colname)])
    today = date.today()
    if getattr(a, "today", None):
        m = re.fullmatch(r"(\d{4})-(\d{1,2})-(\d{1,2})", str(a.today).strip())
        if not m:
            raise hk.UserError("--today 要写成 2026-06-30 这样")
        today = date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    cands = read_candidates(rows, hrow, cols, today)
    if not cands:
        raise hk.UserError("表头认出来了，但一份简历也没读到：检查是不是从表头下面就开始空着")
    return files, name, cols, cfg, cands, today, mapping


def finalize(cands, cfg):
    for c in cands:
        evaluate(c, cfg)
    dup = mark_dups(cands)
    prob = issues(cands)
    return dup, prob


def cmd_screen(a):
    files, name, cols, cfg, cands, today, mapping = load(a)
    dup, prob = finalize(cands, cfg)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "筛选结果.xlsx")
    iv = hk.new_path(out_dir / "面试名单.xlsx")
    md = hk.new_path(out_dir / "筛选说明.md")
    disp = name.rsplit("·", 1)[-1]
    src = "＋".join(f.name for f in files) + f"（工作表「{disp}」）"

    passed = sorted([c for c in cands if c["verdict"] == "通过"], key=lambda x: -x["score"])
    pending = sorted([c for c in cands if c["verdict"] == "待定"], key=lambda x: -x["score"])
    failed = sorted([c for c in cands if c["verdict"] == "不通过"], key=lambda x: -x["score"])

    write_result(xls, cands, cfg, prob, today, src, len(dup))
    write_interview(iv, passed, cfg, today, src)
    write_md(md, cands, cfg, prob, today, src, len(dup), mapping)

    print(f"读表：{src}　{len(cands)} 份简历"
          f"（{len({(c['phone'] or c['email'] or c['row']) for c in cands})} 个人）")
    print(f"岗位：{cfg['title'] or '（没写）'}　条件来源：{cfg['src']}")
    print("认列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    print(f"条件：{cond_line(cfg)}")
    if cfg["bonus"]:
        print("加分项：" + "、".join(f"{k}+{w:g}" for k, w in cfg["bonus"]))
    print(f"\n结果：通过 {len(passed)}、待定 {len(pending)}、不通过 {len(failed)}"
          f"（重复投递 {len(dup)} 份）")

    if passed:
        print("\n一、进面试名单（按匹配分）")
        print_table(["排名", "姓名", "匹配分", "学历", "年限", "期望薪资", "到岗", "命中技能"],
                    [[i, c["name"], f"{c['score']:.1f}", c["edu_name"],
                      f"{c['years']:g}" if c["years"] is not None else "—",
                      sal_txt(c), arrive_txt(c), "、".join(c["hits"]) or "—"]
                     for i, c in enumerate(passed, 1)])
    if pending:
        print("\n二、待定（缺数据，补上就能判）")
        for c in pending:
            print(f"  · {c['name']}：缺 {'、'.join(c['gaps'])}（第 {c['row']} 行）")

    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    print(f"\n三、数据问题：✘ {len(bad)} 条、⚠ {len(warn)} 条")
    for lv, nm, rn, what, fix in prob[:6]:
        print(f"  {lv} {nm}（第 {rn} 行）：{what}")
    if dup:
        print("\n重复投递：")
        for c in dup:
            print(f"  · {c['name']}（第 {c['row']} 行）和第 {c['dup_of']} 行同一手机号或邮箱，"
                  f"保留第 {c['dup_of']} 行")

    print("\n已生成：")
    print(f"  {xls}")
    print("    5 张表：通过、待定、不通过、打分明细（每个维度多少分）、未通过原因")
    print(f"  {iv}")
    print("    面试名单：姓名、手机、邮箱、匹配分、命中技能，可直接发 HR")
    print(f"  {md}")
    print("    筛选说明：条件、算法、判定规则、加分项命中情况、数据问题和复核建议")
    if bad:
        print("\n有 ✘ 数据问题：先跑 check 看怎么改，改完重新跑，判定才准。")
    return 0


def cmd_check(a):
    files, name, cols, cfg, cands, today, mapping = load(a, need_cfg=False)
    dup, prob = finalize(cands, cfg)
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]

    print(f"简历数据检查：{'＋'.join(f.name for f in files)}（工作表「{name}」）　{len(cands)} 份简历")
    print("认列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    missing = [ROLE_NAME[r] for r in ("phone", "email", "edu", "years", "skills", "salary", "arrive")
               if r not in cols]
    if missing:
        print("  ⚠ 没有这些列：" + "、".join(missing) + "（对应的条件只能判缺数据）")
    print(f"条件：{cond_line(cfg)}")
    print()

    def dump(items_, tag, head):
        if not items_:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items_)}）")
        for i, (lv, nm, rn, what, fix) in enumerate(items_, 1):
            print(f"  {i}. {nm}（第 {rn} 行）　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话判定会错，或者同一人占两个名额")
    print()
    dump(warn, "⚠", "留意：缺数据，会进「待定」")
    print(f"\n合计：{len(bad)} 条 ✘，{len(warn)} 条 ⚠；重复投递 {len(dup)} 份")
    if bad:
        print("先把 ✘ 改掉再跑 screen；异常没排除的人不要直接约面试。")
    else:
        print("✘ 没有；可以跑 screen 出筛选结果、面试名单和筛选说明。")
    return 0


# ---------- 示例 ----------

SAMPLE = [
    # 姓名, 手机, 邮箱, 学历, 院校, 专业, 年限, 当前职位, 技能, 期望薪资, 到岗, 年龄, 投递
    ("王海", "13800001001", "wanghai@example.com", "本科", "郑州大学", "市场营销", "6 年",
     "高级销售主管", "Python、SQL、数据分析、客户开发", "15000", "", 31, "2026-11-28"),
    ("李婉", "13800001002", "liwan@example.com", "硕士", "中山大学（985）", "计算机应用", "2 年",
     "后端工程师", "Python、SQL", "25000", "45 天", 26, "2026-11-29"),
    ("孙敏", "13800001003", "sunmin@example.com", "本科", "浙江大学（985）（211）", "统计学", "7 年",
     "数据分析经理", "Python、SQL、数据分析、数据可视化、A/B 测试", "20000", "20 天", 34, "2026-11-27"),
    ("赵一鸣", "13800001004", "zhaoym@example.com", "大专", "深圳职业技术学院", "软件技术", "4 年",
     "前端工程师", "Python、SQL、数据分析", "17000", "随时", 27, "2026-11-30"),
    ("周杰", "13800001005", "zhoujie@example.com", "本科", "武汉理工大学", "计算机科学", "3-5 年",
     "数据传输工程师", "Python、SQL", "19000", "一周内", 30, "2026-11-26"),
    ("吴倩", "13800001006", "wuqian@example.com", "硕士", "复旦大学（985）", "应用统计", "4 年",
     "数据分析师", "Python、SQL、数据分析、数据可视化", "22000", "30 天", 30, "2026-11-25"),
    ("郑凯", "13800001007", "zhengkai@example.com", "本科", "南京大学（985）", "软件工程", "5 年",
     "数据工程师", "Python、SQL、数据分析", "16000", "15 天", 28, "2026-11-30"),
    ("冯蕾", "13800001008", "fenglei@example.com", "硕士", "上海财经大学（211）", "经济统计", "6 年",
     "商业分析师", "SQL、数据分析、Excel", "18000", "30 天", 33, "2026-11-24"),
    ("何俊", "13800001009", "hejun@example.com", "本科", "南昌大学（211）", "信息管理", "30 年",
     "数据架构师", "Python、SQL、数据分析、数据可视化", "20000", "30 天", 25, "2026-11-29"),
    ("许静", "13800001010", "xujing@example.com", "本科", "北京邮电大学（211）", "通信工程", "4 年",
     "数据运营", "SQL、数据分析", "14000", "一个月", 32, "2026-11-23"),
    ("陈思远", "13800001011", "chensy@example.com", "本科", "华中科技大学（985）", "统计学", "5 年",
     "数据分析师", "Python、SQL、数据分析、数据可视化", "18000", "30 天", 29, "2026-11-20"),
    ("陈思远", "13800001011", "chensy@example.com", "本科", "华中科技大学（985）", "统计学", "5 年",
     "数据分析师", "Python、SQL、数据分析、数据可视化", "19000", "10 天", 29, "2026-12-01"),
]

SAMPLE_COND = [
    ("招聘岗位", "数据分析师"),
    ("最低学历", "本科"),
    ("最少年限", "3"),
    ("必备技能关键词", "Python、SQL、数据分析"),
    ("薪资上限", "20000"),
    ("到岗天数上限", "30"),
]
SAMPLE_BONUS = [("985", 5), ("211", 4), ("硕士", 8), ("数据可视化", 6), ("A/B 测试", 4), ("英语流利", 3)]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out = Path(a.out).expanduser() if a.out else Path.cwd() / "简历汇总.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "简历汇总.xlsx"
    out = hk.new_path(out)
    wb = Workbook()
    fill = PatternFill("solid", fgColor="DCE6F1")
    ws = wb.active
    ws.title = "简历汇总"
    ws["A1"] = "简历汇总表（示例，人名、手机、薪资都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["姓名", "手机", "邮箱", "学历", "毕业院校", "专业", "工作年限", "当前职位",
            "技能关键词", "期望薪资", "到岗时间", "年龄", "投递时间"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = fill
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(SAMPLE, 3):
        for j, v in enumerate(row, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([10, 13, 24, 8, 20, 12, 9, 16, 34, 12, 10, 7, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"

    ws2 = wb.create_sheet("筛选条件")
    ws2["A1"] = "筛选条件（改这里，然后重跑 screen）"
    ws2["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["条件", "值"], 1):
        c = ws2.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = fill
    for i, (k, v) in enumerate(SAMPLE_COND, 3):
        ws2.cell(i, 1, k)
        ws2.cell(i, 2, v)
    ws2.column_dimensions["A"].width = 18
    ws2.column_dimensions["B"].width = 30

    ws3 = wb.create_sheet("加分项")
    ws3["A1"] = "加分项关键词和权重（命中就加分，合计封顶 30）"
    ws3["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["关键词", "权重"], 1):
        c = ws3.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = fill
    for i, (k, w) in enumerate(SAMPLE_BONUS, 3):
        ws3.cell(i, 1, k)
        ws3.cell(i, 2, w)
    ws3.column_dimensions["A"].width = 18
    ws3.column_dimensions["B"].width = 10
    wb.save(str(out))

    print(f"已存：{out}")
    print(f"三张表：简历汇总 {len(SAMPLE)} 行（11 人，陈思远投了两次）、筛选条件 6 条、加分项 {len(SAMPLE_BONUS)} 条。")
    print("故意留了几处问题，用来试 check 能不能找出来：")
    print("  1. 陈思远投了两次（第 11、12 行同一个手机号），按投递时间保留最新的第 12 行")
    print("  2. 何俊：工作年限 30 年，年龄 25 岁，两个数对不上")
    print("  3. 王海：硬条件都过，但到岗时间空着，会被判「待定」")
    print("  4. 李婉：硕士但只有 2 年经验、缺数据分析、期望 25000、到岗 45 天，四条硬条件都没过")
    print("  5. 冯蕾、许静：缺必备技能 Python")
    print("\n干净、可以直接手算核对的是孙敏（89 分）、郑凯（75 分）、陈思远最新那条（81 分）。")
    print("接着跑：check 简历汇总.xlsx　和　screen 简历汇总.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读简历表、能写筛选结果和面试名单 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("筛选说明是 Markdown（纯文本），只用标准库，不需要额外装包。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    # 开发时 hk_route.py 在 _common 里，打包后在 scripts/ 里；按本技能目录找 routes.json
    local = Path(__file__).resolve().parent.parent / "references" / "routes.json"
    if local.exists():
        hk.ROOT = local.parent.parent
    p = argparse.ArgumentParser(prog="rs.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    for name, helptext in (("screen", "出筛选结果 Excel、面试名单 Excel 和筛选说明 Markdown"),
                           ("check", "查简历数据：手机、邮箱、学历、年限、薪资、重复投递、异常")):
        c = s.add_parser(name, help=helptext)
        c.add_argument("files", nargs="*", help="简历汇总表，条件表可以在同一个工作簿里")
        c.add_argument("--sheet", help="简历在第几张工作表")
        c.add_argument("--map", help="列名对不上时手工指定，如 学历=最高学历,姓名=候选人")
        c.add_argument("--today", help="按哪天算（到岗日期用），默认今天")
        c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("sample", help="造一份 12 行示例简历表（11 人，含重复投递和异常）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"screen": cmd_screen, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
