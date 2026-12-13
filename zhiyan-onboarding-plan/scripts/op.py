"""新员工入职计划：读入职名单（姓名、岗位、部门、入职日期、导师）和岗位配置（可选：必办事项、
培训课程、考核项），为每人排报到当天清单（材料、账号、工位、设备、门禁）、第一周按天安排、
30/60/90 天目标与考核项、带教导师和检查点日期；出计划 Excel、报到清单 Word 和 .ics 提醒。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import hashlib
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

DISCLAIM = ("入职计划是排期参考：报到日、检查点和 30/60/90 天按日历天从入职日期往后推，"
            "试用期长度、考核标准和转正流程以劳动合同、员工手册和公司制度为准；"
            "涉及试用期解除的，先看劳动合同法和当地规定。")

HEAD_FILL = "DCE6F1"
WARN_FILL = "FFF2CC"
NOTE_FILL = "F2F2F2"

WEEK = ("周一", "周二", "周三", "周四", "周五", "周六", "周日")
NODES = ("报到当天", "第一周", "30天", "60天", "90天")
STAGES = ("30天", "60天", "90天")
CP_DAYS = (("首周检查", 7), ("30 天检查", 30), ("60 天检查", 60), ("90 天检查", 90))

ROSTER_ALIASES = {
    "name": ("姓名", "员工姓名", "名字", "新员工", "人员"),
    "empno": ("工号", "员工编号", "员工号", "职工号", "人员编号"),
    "dept": ("部门", "所属部门", "部门名称", "所在部门", "一级部门"),
    "job": ("岗位", "职位", "职务", "岗位名称", "职位名称"),
    "hire": ("入职日期", "入职时间", "入职日", "报到日期", "到岗日期", "入职"),
    "mentor": ("导师", "带教导师", "带教人", "师傅", "指导人", "导师姓名"),
    "seat": ("工位", "工位号", "座位", "座位号"),
    "phone": ("手机", "手机号", "联系电话", "电话"),
    "note": ("备注", "说明", "特殊情况"),
}
ROSTER_ORDER = ["name", "empno", "dept", "job", "hire", "mentor", "seat", "phone", "note"]
ROSTER_CN = {"name": "姓名", "empno": "工号", "dept": "部门", "job": "岗位", "hire": "入职日期",
             "mentor": "导师", "seat": "工位", "phone": "手机", "note": "备注"}

CONF_ALIASES = {
    "job": ("岗位", "职位", "岗位名称", "职务"),
    "kind": ("类型", "类别", "分类", "事项类型"),
    "item": ("事项", "内容", "事项内容", "要求", "项目"),
    "node": ("节点", "阶段", "时间节点", "适用阶段", "时间"),
    "must": ("必办事项", "必办", "报到事项", "入职事项", "注意事项"),
    "course": ("培训课程", "课程", "培训", "培训内容", "学习课程"),
    "kpi": ("考核项", "考核", "考核标准", "考核内容", "评估项"),
}
CONF_ORDER = ["job", "kind", "item", "node", "must", "course", "kpi"]
CONF_CN = {"job": "岗位", "kind": "类型", "item": "事项", "node": "节点",
           "must": "必办事项", "course": "培训课程", "kpi": "考核项"}

CHECKLIST = [
    ("材料", "身份证原件及正反面复印件", "HR"),
    ("材料", "学历、学位证书原件及复印件", "HR"),
    ("材料", "上一家单位的离职证明（或解除劳动合同证明）", "本人"),
    ("材料", "一寸免冠照片 2 张（办工牌、建档案用）", "本人"),
    ("材料", "本人银行卡（工资卡，复印件写上开户行）", "本人"),
    ("材料", "入职体检报告（按岗位和公司要求）", "本人"),
    ("账号", "企业邮箱（开通后改初始密码）", "IT"),
    ("账号", "OA / 企业微信 / 钉钉（加入部门和项目群）", "IT"),
    ("账号", "考勤账号（打卡方式、补卡和请假规则）", "HR"),
    ("账号", "VPN 与内网权限", "IT"),
    ("账号", "岗位业务系统（按岗位授权，只给需要的权限）", "IT"),
    ("工位", "工位号与座位图（部门内的位置）", "行政"),
    ("工位", "桌椅、显示器、文件柜（坏了当天报修）", "行政"),
    ("工位", "工牌、名片、办公用品", "行政"),
    ("设备", "笔记本电脑（领用登记、贴资产标签）", "IT"),
    ("设备", "显示器、键鼠、耳机（按岗位配）", "IT"),
    ("设备", "岗位专用工具和劳保用品（按岗位）", "部门"),
    ("门禁", "门禁卡（办公区；机房、车间按需单独授权）", "行政"),
    ("门禁", "楼宇门禁、车闸、食堂卡（按需）", "行政"),
]

WEEK_PLAN = [
    ("报到与手续", ["到 HR 报到：交材料、签劳动合同和保密协议",
                    "领工牌和办公用品，工位、设备、账号当场确认能用",
                    "认识导师、直属主管和同组同事，记住找人找谁"]),
    ("公司与制度", ["公司介绍、发展历程、组织架构和业务板块",
                    "员工手册：考勤与假期、薪酬发放、报销、行为规范",
                    "信息安全与保密、办公礼仪、内网怎么用"]),
    ("部门与岗位", ["部门职责、业务流程和上下游协作关系",
                    "岗位说明书、工作标准和常用表单",
                    "常用系统上手操作（导师带着做一遍）"]),
    ("安全与实操", ["安全 / 质量 / 环保意识培训（按行业和岗位要求）",
                    "跟着导师完成一次实际操作或跟单",
                    "翻岗位手册和历史资料，列出问题清单"]),
    ("小结与目标", ["本人用 10 分钟讲本周学到什么（导师、主管听）",
                    "导师一对一反馈：哪些要补、怎么补",
                    "一起定 30 天目标和考核项，写进这份计划"]),
]

STAGE_PLAN = {
    "30天": {
        "goal": ["熟悉部门职责、流程和协作对象，说得出自己在链条上的位置",
                 "完成岗位必修培训，考核通过",
                 "在导师指导下完成常规任务，重要决定先问"],
        "kpi": ["培训考核成绩 ≥ 80 分（或公司规定的合格线）",
                "岗位流程问答 10 题（主管或导师出题）",
                "导师评价：出勤、态度、学习速度"],
    },
    "60天": {
        "goal": ["独立承担日常工作任务，按标准交付",
                 "参与至少 1 个项目或专项，承担明确的一块",
                 "能识别常见异常，按流程上报而不是自己扛"],
        "kpi": ["独立完成任务清单（数量和质量由主管定）",
                "异常处理案例 1 个：经过、判断、结果",
                "导师评价 + 同组同事的协作反馈"],
    },
    "90天": {
        "goal": ["达到岗位独立工作要求，能对自己的产出负责",
                 "完成试用期总结：做了什么、学到什么、下阶段计划",
                 "通过转正评审"],
        "kpi": ["试用期考核表：业务 60 / 能力 20 / 态度 20（按公司表样）",
                "转正答辩（主管、导师、HR 参加）",
                "90 天目标逐条对照，写清完成情况"],
    },
}

KINDS = [
    ("bad_date", "✘", "入职日期认不出"),
    ("blank_name", "✘", "姓名为空"),
    ("blank_job", "✘", "岗位为空"),
    ("dup_hard", "✘", "同名同部门，疑似重复录入"),
    ("weekend", "⚠", "入职日期在周末"),
    ("no_config", "⚠", "岗位没有配置"),
    ("no_mentor", "⚠", "导师为空"),
    ("dup_soft", "⚠", "重名（不同部门）"),
    ("no_dept", "⚠", "部门为空"),
]

EXCEL_EPOCH = datetime(1899, 12, 30)
SERIAL_MIN, SERIAL_MAX = 20000, 80000
FW = str.maketrans("０１２３４５６７８９．／－：　", "0123456789./-: ")
EXCLUDE = ("合计", "小计", "总计", "汇总")


# ---------- 通用小工具 ----------

def sval(v):
    if v is None:
        return ""
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


def norm(s):
    t = str(s or "").replace("\n", "").replace("\r", "")
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    return re.sub(r"[\s　]", "", t).lower().replace("*", "")


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = str(s)
    k = max(0, n - dw(s))
    return (" " * k + s) if right else (s + " " * k)


def print_table(head, rows):
    widths = [max(dw(h), *(dw(r[i]) if i < len(r) else 0 for r in rows)) if rows else dw(h)
              for i, h in enumerate(head)]
    print("  ".join(pad(h, w) for h, w in zip(head, widths)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(r[i] if i < len(r) else "", w) for i, w in enumerate(widths)))


def clip(s, n):
    s = str(s or "")
    return s if dw(s) <= n else s[:max(1, n - 1)] + "…"


def wd_cn(d):
    return WEEK[d.weekday()]


def is_rest(d):
    return d.weekday() >= 5


def next_workday(d):
    while is_rest(d):
        d += timedelta(days=1)
    return d


def add_workdays(d, n):
    """从 d 起往后数 n 个工作日（d 当天算第 1 个；落在周末的顺延）"""
    cur, got = d, 0
    while True:
        if not is_rest(cur):
            got += 1
            if got >= n:
                return cur
        cur += timedelta(days=1)


def parse_date(v):
    if v is None:
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        f = float(v)
        if SERIAL_MIN <= f <= SERIAL_MAX:
            return (EXCEL_EPOCH + timedelta(days=f)).date()
        if 19000101 <= int(f) <= 20991231:
            s = str(int(f))
            try:
                return date(int(s[:4]), int(s[4:6]), int(s[6:]))
            except ValueError:
                return None
        return None
    s = str(v).strip().translate(FW).strip()
    if not s:
        return None
    s = s.split("T")[0].split(" ")[0]
    m = re.fullmatch(r"(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?", s)
    if not m:
        m = re.fullmatch(r"(\d{4})(\d{2})(\d{2})", s)
        if m:
            try:
                return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            except ValueError:
                return None
        return None
    try:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


# ---------- 读表 ----------

def load_book(f):
    if f.suffix.lower() == ".csv":
        import csv
        import io
        raw = f.read_bytes()
        text = None
        for enc in ("utf-8-sig", "gb18030", "utf-8"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                pass
        if text is None:
            text = raw.decode("utf-8", "replace")
        return {"（CSV）": [list(r) for r in csv.reader(io.StringIO(text))]}

    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。只支持 .xlsx、.xlsm、.csv")
    out = {nm: [list(r) for r in wb[nm].iter_rows(values_only=True)] for nm in wb.sheetnames}
    wb.close()
    return out


def match_headers(cells, aliases, order):
    found, used = {}, set()
    for j, raw in enumerate(cells):
        h = norm(raw)
        if not h:
            continue
        best, best_score, best_len = None, 0, 0
        for field in order:
            for a in aliases[field]:
                a = norm(a)
                if not a:
                    continue
                if h == a:
                    score = 3
                elif len(a) >= 2 and h.startswith(a):
                    score = 2
                elif len(a) >= 2 and a in h:
                    score = 1
                else:
                    continue
                if (score, len(a)) > (best_score, best_len):
                    best, best_score, best_len = field, score, len(a)
        if best and best not in found and j not in used:
            found[best] = j
            used.add(j)
    return found


def detect_roster(rows):
    best = None
    for i, r in enumerate(rows[:15]):
        cols = match_headers(r, ROSTER_ALIASES, ROSTER_ORDER)
        if "name" not in cols or "hire" not in cols:
            continue
        score = len(cols) * 2 + (3 if "job" in cols else 0) + (2 if "dept" in cols else 0) \
            + (2 if "mentor" in cols else 0)
        if best is None or score > best[0]:
            best = (score, i, cols)
    return (best[1], best[2]) if best else None


def detect_config(rows):
    """两种写法：宽表（岗位 | 必办事项 | 培训课程 | 考核项）
    和长表（岗位 | 类型 | 事项 [| 节点]）。返回 (格式, 表头行, 列)"""
    best = None
    for i, r in enumerate(rows[:15]):
        cols = match_headers(r, CONF_ALIASES, CONF_ORDER)
        if "job" not in cols:
            continue
        if {"must", "course", "kpi"} & set(cols):
            fmt, score = "wide", 10 + len({"must", "course", "kpi"} & set(cols))
        elif "kind" in cols and "item" in cols:
            fmt, score = "long", 8
        else:
            continue
        if "node" in cols:
            score += 2
        if best is None or score > best[0]:
            best = (score, fmt, i, cols)
    return (best[1], best[2], best[3]) if best else None


def cell(r, j):
    return r[j] if j is not None and j < len(r) else None


def find_in_book(book, detector, skip=(), only=None):
    """在一本书的几张表里挑最像的那张：认出的列越多越像，列数一样取靠前的"""
    best = None
    for nm, rows in book.items():
        if nm in skip or (only and nm != only):
            continue
        hit = detector(rows)
        if hit is None:
            continue
        score = len(hit[-1])
        if best is None or score > best[0]:
            best = (score, nm, rows, hit)
    return (best[1], best[2], best[3]) if best else (None, None, None)


# ---------- 岗位配置 ----------

def split_items(v):
    s = str(v or "").strip()
    if not s:
        return []
    parts = re.split(r"[\n\r；;｜|]+", s)
    out = []
    for p in parts:
        p = re.sub(r"^\s*[0-9０-９]{1,2}\s*[.、)）:：]\s*", "", p.strip())
        p = p.strip(" ·•-—\t　")
        if p:
            out.append(p)
    return out


def parse_node(text, default):
    t = str(text or "").strip()
    if not t:
        return default
    if re.search(r"报到|当天|第\s*0?1\s*天|day\s*1(?!\d)", t, re.I):
        return "报到当天"
    if re.search(r"第一周|首周|第\s*1\s*周|一周|7\s*天|第\s*[2-5]\s*天|day\s*[2-5](?!\d)", t, re.I):
        return "第一周"
    m = re.search(r"(30|60|90)", t)
    if m:
        return m.group(1) + "天"
    return default


def take_prefix(item, default):
    """「报到当天：领工牌」这种写法，把节点前缀拆出来"""
    m = re.fullmatch(r"\s*([^：:]{2,8})[：:]\s*(.+)", item)
    if m:
        node = parse_node(m.group(1), None)
        if node:
            return node, m.group(2).strip()
    return None, item


def parse_config(rows, hrow, cols, fmt):
    conf = {}
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(sval(c) for c in r):
            continue
        job = sval(cell(r, cols.get("job")))
        if not job or any(t in job for t in EXCLUDE):
            continue
        e = conf.setdefault(norm(job), {"job": job, "must": [], "course": [], "kpi": []})
        if fmt == "wide":
            for key, default in (("must", "报到当天"), ("course", "第一周"), ("kpi", "30天")):
                for item in split_items(cell(r, cols.get(key))):
                    node, text = take_prefix(item, default)
                    e[key].append((node or default, text))
        else:
            kind = sval(cell(r, cols.get("kind")))
            node = sval(cell(r, cols.get("node")))
            text = sval(cell(r, cols.get("item")))
            if not text:
                continue
            if re.search(r"必办|报到|事项|办理", kind):
                key, default = "must", "报到当天"
            elif re.search(r"培训|课程|学习", kind):
                key, default = "course", "第一周"
            elif re.search(r"考核|评估|评价", kind):
                key, default = "kpi", "30天"
            else:
                continue
            node, text = take_prefix(text, default)
            e[key].append((parse_node(node, default) or default, text))
    return conf


def load_config(path, book, skip):
    if path:
        f = hk.need_file(path, ".xlsx", ".xlsm", ".csv")
        b = load_book(f)
        nm, rows, hit = find_in_book(b, detect_config)
        if not hit:
            raise hk.UserError(f"{f.name} 里没认出岗位配置表头：第一行要写「岗位」和"
                               f"「必办事项」「培训课程」「考核项」（或「岗位」「类型」「事项」）。")
        fmt, hrow, cols = hit
        # 单独的文件，工作表名不当成「名单文件里的配置表」跳过
        return parse_config(rows, hrow, cols, fmt), f"{f.name}（工作表「{nm}」）", ""
    nm, rows, hit = find_in_book(book, detect_config, skip)
    if not hit:
        return {}, "", ""
    fmt, hrow, cols = hit
    return parse_config(rows, hrow, cols, fmt), f"名单文件的工作表「{nm}」", nm


# ---------- 名单 ----------

def parse_roster(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(sval(c) for c in r):
            continue
        if any(t in sval(cell(r, cols.get(k))) for t in EXCLUDE
               for k in ("name", "job", "dept") if k in cols):
            continue
        raw_hire = cell(r, cols.get("hire"))
        rec = {
            "row": i + 1,
            "name": sval(cell(r, cols.get("name"))),
            "empno": sval(cell(r, cols.get("empno"))),
            "dept": sval(cell(r, cols.get("dept"))),
            "job": sval(cell(r, cols.get("job"))),
            "hire": parse_date(raw_hire),
            "hire_raw": raw_hire,
            "mentor": sval(cell(r, cols.get("mentor"))),
            "seat": sval(cell(r, cols.get("seat"))),
            "phone": sval(cell(r, cols.get("phone"))),
            "note": sval(cell(r, cols.get("note"))),
        }
        out.append(rec)
    return out


def audit(recs, conf):
    issues = []

    def add(kind, row, name, text, fix):
        issues.append({"kind": kind, "row": row, "name": name, "text": text, "fix": fix})

    for r in recs:
        if not r["name"]:
            add("blank_name", r["row"], "（空）", "姓名这一格是空的，这一行归不到人",
                "填上姓名；整行空着的可以删掉")
        if not r["job"]:
            add("blank_job", r["row"], r["name"], "岗位空着，没法对上岗位配置",
                "填岗位（和岗位配置表里的写法一致）；没有配置也能出通用计划，但必办事项会缺")
        if r["hire"] is None:
            add("bad_date", r["row"], r["name"],
                f"入职日期写的是「{clip(sval(r['hire_raw']) or '（空）', 14)}」，认不出",
                "改成 2026-12-14 这样带年份的写法；只写「12月14日」没有年份，认不出")
        elif is_rest(r["hire"]):
            add("weekend", r["row"], r["name"],
                f"入职日期 {r['hire']:%Y-%m-%d} 是{wd_cn(r['hire'])}",
                f"报到日已按下一个工作日顺延到 {next_workday(r['hire']):%Y-%m-%d}；"
                f"周末一般不办入职，确认一下是不是写错了，或者和 HR 约好谁接待")
        if not r["dept"]:
            add("no_dept", r["row"], r["name"], "部门空着",
                "补部门：报到时的接待人、工位、门禁和部门内的检查点都按部门分")
        if not r["mentor"]:
            add("no_mentor", r["row"], r["name"], "导师空着",
                "定一位同组、入职满半年以上的带教导师，写进名单；"
                "空着的话 7/30/60/90 天检查点没人跟进")
        if r["job"] and conf and norm(r["job"]) not in conf:
            add("no_config", r["row"], r["name"], f"岗位「{r['job']}」在岗位配置里没有",
                "在配置表补一行（必办事项、培训课程、考核项），或者确认岗位名写法是否和配置表一致；"
                "不补也能出通用计划，但岗位专属事项会缺")

    groups = {}
    for r in recs:
        if r["name"]:
            groups.setdefault(norm(r["name"]), []).append(r)
    for nk, rs in groups.items():
        if len(rs) < 2:
            continue
        depts = {norm(x["dept"]) for x in rs}
        rows = "、".join(str(x["row"]) for x in rs)
        if len(depts) == 1:
            add("dup_hard", None, rs[0]["name"],
                f"同名同部门出现了 {len(rs)} 次（第 {rows} 行）",
                "如果是重复录入，删掉多余的行；如果是两位同名的新同事，加一列工号区分，计划里会分成两页")
        else:
            add("dup_soft", None, rs[0]["name"],
                f"同名 {len(rs)} 人，分在不同部门（第 {rows} 行）",
                "计划里按工号/部门分开出页，不会混；口头沟通时用「部门+姓名」叫，免得认错人")
    return issues


def issue_count(issues):
    lv = dict((k, l) for k, l, _ in KINDS)
    return (sum(1 for i in issues if lv.get(i["kind"]) == "✘"),
            sum(1 for i in issues if lv.get(i["kind"]) == "⚠"))


def kind_label(kind):
    return dict((k, s) for k, _, s in KINDS).get(kind, kind)


def print_issues(issues, limit=8):
    for key, lv, label in KINDS:
        items = [i for i in issues if i["kind"] == key]
        if not items:
            continue
        print(f"\n{lv} {label}（{len(items)} 条）")
        for it in items[:limit]:
            where = f"第 {it['row']} 行｜" if it["row"] else ""
            print(f"  · {where}{it['name']}：{it['text']}")
            print(f"      → {it['fix']}")
        if len(items) > limit:
            print(f"  …另有 {len(items) - limit} 条，改完重跑一遍")


# ---------- 排计划 ----------

def courses_by_day(courses, n=5):
    """培训课程摊到第一周的第 2–5 个工作日"""
    days = {}
    if not courses:
        return days
    fixed = [(node, text) for node, text in courses if node in ("报到当天",)]
    rest = [text for node, text in courses if node not in ("报到当天",)]
    for _, text in fixed:
        days.setdefault(1, []).append(text)
    for i, text in enumerate(rest):
        days.setdefault(2 + i % (n - 1), []).append(text)
    return days


def kpis_by_stage(kpis):
    out = {s: [] for s in STAGES}
    for node, text in kpis:
        out[node if node in STAGES else "30天"].append(text)
    return out


def build_plan(rec, conf):
    hire = rec["hire"]
    report = next_workday(hire)
    role = conf.get(norm(rec["job"])) if rec["job"] else None
    must = role["must"] if role else []
    course = role["course"] if role else []
    kpi = role["kpi"] if role else []

    checklist = [{"cat": c, "item": t, "who": w, "done": ""} for c, t, w in CHECKLIST]
    for _, text in must:
        checklist.append({"cat": "岗位必办", "item": text, "who": "部门", "done": ""})

    cbd = courses_by_day(course)
    bd = kpis_by_stage(kpi)
    days = []
    for i, (title, items) in enumerate(WEEK_PLAN, 1):
        extra = cbd.get(i, [])
        days.append({"n": i, "date": add_workdays(report, i), "title": title,
                     "items": list(extra) + list(items)})

    stages = []
    for s in STAGES:
        d = hire + timedelta(days=int(s[:-1]))
        stages.append({"stage": s, "date": d, "goal": STAGE_PLAN[s]["goal"],
                       "kpi": STAGE_PLAN[s]["kpi"] + bd[s],
                       "own": bool(bd[s])})

    points = [{"label": lab, "date": hire + timedelta(days=n)} for lab, n in CP_DAYS]
    notes = []
    if is_rest(hire):
        notes.append(f"入职日期 {hire:%m-%d} 是{wd_cn(hire)}，报到日顺延到 {report:%m-%d}（{wd_cn(report)}）")
    wk_cp = [p for p in points if is_rest(p["date"])]
    if wk_cp:
        notes.append("检查点落在周末：" + "、".join(f"{p['label']} {p['date']:%m-%d}（{wd_cn(p['date'])}）"
                                               for p in wk_cp) + "，实际约到前后工作日")
    if rec["job"] and not role:
        notes.append("岗位没有配置，用通用计划；岗位必办事项、培训课程、考核项要部门自己补")
    if not rec["mentor"]:
        notes.append("导师未定，报到前必须指定一人，否则 7/30/60/90 天检查点没人跟")
    return {
        "rec": rec, "hire": hire, "report": report, "mentor": rec["mentor"] or "待指定",
        "checklist": checklist, "week": days, "stages": stages, "points": points,
        "notes": notes, "has_role": bool(role),
    }


def load_all(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    book = load_book(f)
    sheet = getattr(a, "sheet", None)
    if sheet and sheet not in book:
        raise hk.UserError(f"{f.name} 里没有「{sheet}」这张表；现有：" + "、".join(book))
    cfg_path = getattr(a, "config", None)
    conf, conf_src, conf_sheet = load_config(cfg_path, book, skip=())
    skip = {conf_sheet} if conf_sheet else set()
    nm, rows, hit = find_in_book(book, detect_roster, skip=skip, only=sheet)
    if not hit:
        raise hk.UserError(f"{f.name} 里没认出名单表头：第一行至少要写「姓名」和「入职日期」，"
                           f"建议再带上「岗位」「部门」「导师」；没有名单可以先跑 sample 造一份。")
    hrow, cols = hit
    recs = parse_roster(rows, hrow, cols)
    if not recs:
        raise hk.UserError(f"{f.name} 表头在第 {hrow + 1} 行，下面一条数据都没有；没有名单先跑 sample。")
    return f, nm, hrow, cols, recs, conf, conf_src


# ---------- Excel ----------

def sheet_name(base, used):
    name = re.sub(r"[\[\]:*?/\\]", "", str(base or "未命名")).strip() or "未命名"
    name = name[:28]
    cand, i = name, 2
    while cand in used:
        suffix = f"_{i}"
        cand = name[:28 - len(suffix)] + suffix
        i += 1
    used.add(cand)
    return cand


def sheet_head(ws, head, widths, row=1):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.row_dimensions[row].height = 26


def sheet_title(ws, text, span=8):
    from openpyxl.styles import Font
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=14)
    if span > 1:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
    ws.row_dimensions[1].height = 26


def write_plan_xlsx(out, plans, conf_src, src, today):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B4B4B4")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    wb = Workbook()
    used = set()

    # --- 总表 ---
    ws = wb.active
    ws.title = "总表"
    used.add("总表")
    sheet_title(ws, f"新员工入职计划·总表（共 {len(plans)} 人）", 15)
    ws["A2"] = (f"名单：{src}　岗位配置：{conf_src or '没有（用通用计划）'}　生成日：{today:%Y-%m-%d}")
    ws["A2"].font = Font(size=10, color="555555")
    head = ["序号", "姓名", "工号", "部门", "岗位", "入职日期", "星期", "报到日", "导师", "工位",
            "首周检查", "30 天检查", "60 天检查", "90 天检查", "备注"]
    sheet_head(ws, head, [6, 10, 9, 12, 16, 12, 7, 12, 10, 13, 12, 12, 12, 12, 40], row=4)
    r = 5
    for i, p in enumerate(plans, 1):
        rec = p["rec"]
        vals = [i, rec["name"], rec["empno"], rec["dept"], rec["job"], p["hire"], wd_cn(p["hire"]),
                p["report"], p["mentor"], rec["seat"],
                p["points"][0]["date"], p["points"][1]["date"], p["points"][2]["date"],
                p["points"][3]["date"], "；".join(p["notes"]) or rec["note"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j in (6, 8, 11, 12, 13, 14):
                c.number_format = "yyyy-mm-dd"
                c.alignment = Alignment(horizontal="center")
            if j in (7,):
                c.alignment = Alignment(horizontal="center")
        if is_rest(p["hire"]):
            ws.cell(r, 6).fill = PatternFill("solid", fgColor=WARN_FILL)
        if not p["has_role"]:
            ws.cell(r, 5).fill = PatternFill("solid", fgColor=WARN_FILL)
        r += 1
    ws.freeze_panes = "C5"

    # --- 按部门 ---
    ws = wb.create_sheet("按部门")
    sheet_title(ws, "按部门汇总", 8)
    head = ["部门", "人数", "人员", "岗位", "入职日期", "报到日", "导师", "最近的检查点"]
    sheet_head(ws, head, [14, 7, 24, 26, 22, 12, 14, 14], row=3)
    depts = {}
    for p in plans:
        depts.setdefault(p["rec"]["dept"] or "（部门未填）", []).append(p)
    r = 4
    for dept, ps in sorted(depts.items(), key=lambda kv: (-len(kv[1]), kv[0])):
        ps_sorted = sorted(ps, key=lambda p: (p["report"], p["rec"]["name"]))
        hires = [p["hire"] for p in ps_sorted]
        cp = min((p["points"][0]["date"], p["rec"]["name"]) for p in ps_sorted)
        vals = [dept, len(ps_sorted),
                "、".join(p["rec"]["name"] for p in ps_sorted),
                "、".join(dict.fromkeys(p["rec"]["job"] for p in ps_sorted if p["rec"]["job"])),
                f"{min(hires):%Y-%m-%d} ~ {max(hires):%Y-%m-%d}" if len(set(hires)) > 1 else f"{hires[0]:%Y-%m-%d}",
                min(p["report"] for p in ps_sorted),
                "、".join(dict.fromkeys(p["mentor"] for p in ps_sorted)),
                f"{cp[0]:%Y-%m-%d}（{cp[1]}）"]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            c.alignment = Alignment(vertical="top", wrap_text=True)
            if j in (5, 6):
                c.number_format = "yyyy-mm-dd" if j == 6 else "@"
        r += 1
    ws.freeze_panes = "A4"

    # --- 每人一页 ---
    for p in plans:
        rec = p["rec"]
        base = f"{rec['dept']}-{rec['name']}" if any(x["rec"]["name"] == rec["name"] for x in plans
                                                    if x is not p) else rec["name"]
        ws = wb.create_sheet(sheet_name(base, used))
        sheet_title(ws, f"入职计划·{rec['name']}", 5)
        ws["A2"] = (f"部门：{rec['dept'] or '—'}　岗位：{rec['job'] or '—'}　工号：{rec['empno'] or '—'}　"
                    f"入职：{p['hire']:%Y-%m-%d}（{wd_cn(p['hire'])}）　报到：{p['report']:%Y-%m-%d}　"
                    f"导师：{p['mentor']}　工位：{rec['seat'] or '待定'}")
        ws["A2"].font = Font(size=10, color="333333")
        ws.merge_cells("A2:E2")
        r = 4
        for label, rows in (("一、报到当天清单", p["checklist"]),
                            ("二、第一周安排（按天）", p["week"]),
                            ("三、30/60/90 天目标与考核", p["stages"]),
                            ("四、检查点（导师和主管一起看）", p["points"])):
            ws.cell(r, 1, label).font = Font(bold=True, size=12)
            r += 1
            if label.startswith("一"):
                head = ["类别", "事项", "经办", "完成（打√）"]
                sheet_head(ws, head, [10, 62, 8, 12], row=r)
                r += 1
                for it in rows:
                    for j, v in enumerate([it["cat"], it["item"], it["who"], ""], 1):
                        c = ws.cell(r, j, v)
                        c.border = border
                        c.alignment = Alignment(vertical="center", wrap_text=True)
                    r += 1
            elif label.startswith("二"):
                head = ["日期", "星期", "安排"]
                sheet_head(ws, head, [12, 8, 74], row=r)
                r += 1
                for d in rows:
                    vals = [d["date"], wd_cn(d["date"]),
                            f"第 {d['n']} 天·{d['title']}：" + "；".join(d["items"])]
                    for j, v in enumerate(vals, 1):
                        c = ws.cell(r, j, v)
                        c.border = border
                        c.alignment = Alignment(vertical="top", wrap_text=True)
                        if j == 1:
                            c.number_format = "yyyy-mm-dd"
                            c.alignment = Alignment(horizontal="center", vertical="top")
                    ws.row_dimensions[r].height = 46
                    r += 1
            elif label.startswith("三"):
                head = ["阶段", "检查点日期", "目标", "考核项"]
                sheet_head(ws, head, [8, 13, 40, 36], row=r)
                r += 1
                for s in rows:
                    extra = "（岗位考核项）" if s["own"] else ""
                    vals = [s["stage"], s["date"], "；".join(s["goal"]),
                            "；".join(s["kpi"]) + extra]
                    for j, v in enumerate(vals, 1):
                        c = ws.cell(r, j, v)
                        c.border = border
                        c.alignment = Alignment(vertical="top", wrap_text=True)
                        if j == 2:
                            c.number_format = "yyyy-mm-dd"
                            c.alignment = Alignment(horizontal="center", vertical="top")
                    ws.row_dimensions[r].height = 58
                    r += 1
            else:
                head = ["检查点", "日期", "星期", "谁跟进", "看什么"]
                sheet_head(ws, head, [12, 12, 7, 16, 60], row=r)
                r += 1
                look = {
                    "首周检查": "材料交齐、账号设备能用、第一周安排有没有落下、本人有没有问题要提",
                    "30 天检查": "培训考核、岗位流程掌握、30 天目标逐条对照",
                    "60 天检查": "独立任务交付情况、有没有踩过的坑、目标要不要调整",
                    "90 天检查": "试用期总结和转正评审，或提前发现的解除风险",
                }
                for it in rows:
                    vals = [it["label"], it["date"], wd_cn(it["date"]), "导师 + 直属主管", look[it["label"]]]
                    for j, v in enumerate(vals, 1):
                        c = ws.cell(r, j, v)
                        c.border = border
                        c.alignment = Alignment(vertical="top", wrap_text=True)
                        if j == 2:
                            c.number_format = "yyyy-mm-dd"
                            c.alignment = Alignment(horizontal="center", vertical="top")
                    r += 1
            r += 1
        if p["notes"]:
            ws.cell(r, 1, "备注：" + "；".join(p["notes"])).font = Font(size=10, color="B45309")
        ws.column_dimensions["A"].width = 14
        ws.freeze_panes = "A4"

    wb.save(str(out))


# ---------- Word ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(1.8)
        sec.left_margin = sec.right_margin = Cm(2.0)

    def run(self, p, text, size=10, font="宋体", bold=False, color=None):
        from docx.oxml.ns import qn
        from docx.shared import Pt, RGBColor
        r = p.add_run("" if text is None else str(text))
        r.font.name = "Times New Roman"
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        r.font.size = Pt(size)
        r.bold = bold
        if color:
            r.font.color.rgb = RGBColor(*color)
        return r

    def p(self, text="", size=10, font="宋体", bold=False, center=False, before=0, after=2, color=None):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt
        q = self.d.add_paragraph()
        f = q.paragraph_format
        f.line_spacing = 1.3
        f.space_before, f.space_after = Pt(before), Pt(after)
        if center:
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            self.run(q, text, size, font, bold, color)
        return q

    def h(self, text, size=11.5):
        q = self.p(text, size, "黑体", True, before=8, after=3)
        q.paragraph_format.keep_with_next = True
        return q

    def table(self, head, rows, widths, size=9, row_h=None):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Cm
        allr = ([head] if head else []) + rows
        t = self.d.add_table(rows=len(allr), cols=len(widths))
        t.style = "Table Grid"
        t.autofit = False
        for i, r in enumerate(allr):
            hd = bool(head) and i == 0
            if row_h:
                t.rows[i].height = Cm(row_h)
            for j, v in enumerate(r):
                c = t.cell(i, j)
                c.width = Cm(widths[j])
                c.paragraphs[0].text = ""
                if hd:
                    c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                self.run(c.paragraphs[0], v, size, "黑体" if hd else "宋体", hd)
        for j, w in enumerate(widths):
            t.columns[j].width = Cm(w)
        self.p(after=2)
        return t

    def save(self, out):
        self.d.save(str(out))


def checklist_docx(out, plans, src, today):
    from docx.enum.text import WD_BREAK
    d = Doc()
    for i, p in enumerate(plans):
        rec = p["rec"]
        d.p("新员工报到清单", 18, "黑体", True, center=True, after=2)
        d.p(f"{rec['name']}　{rec['dept'] or '部门—'}　{rec['job'] or '岗位—'}　"
            f"入职 {p['hire']:%Y-%m-%d}（{wd_cn(p['hire'])}）　报到 {p['report']:%Y-%m-%d}", 9.5,
            color=(110, 110, 110), center=True, after=6)

        d.h("基本信息")
        d.table(None, [
            ["姓名", rec["name"], "工号", rec["empno"] or "—"],
            ["部门", rec["dept"] or "—", "岗位", rec["job"] or "—"],
            ["入职日期", f"{p['hire']:%Y-%m-%d}（{wd_cn(p['hire'])}）", "报到日期", f"{p['report']:%Y-%m-%d}（{wd_cn(p['report'])}）"],
            ["带教导师", p["mentor"], "工位", rec["seat"] or "待定"],
            ["联系电话", rec["phone"] or "—", "直属主管", "（填）"],
        ], [2.4, 5.2, 2.4, 5.2], size=9)

        d.h("一、报到当天清单（办完一项打 √）")
        d.table(["类别", "事项", "经办", "完成"],
                [[it["cat"], it["item"], it["who"], "□"] for it in p["checklist"]],
                [1.8, 10.4, 1.8, 1.4], size=9)
        d.p("原件当场核验后退回本人，复印件留档；账号和设备当天开通不了的要写到「备注」里，第二天跟进。",
            8.5, color=(90, 90, 90))

        d.h("二、第一周安排")
        d.table(["日期", "星期", "安排"],
                [[f"{w['date']:%m-%d}", wd_cn(w["date"]),
                  f"第 {w['n']} 天·{w['title']}：" + "；".join(w["items"])] for w in p["week"]],
                [1.6, 1.4, 12.4], size=8.5)

        d.h("三、30/60/90 天目标与考核")
        d.table(["阶段", "检查点", "目标", "考核项"],
                [[s["stage"], f"{s['date']:%Y-%m-%d}",
                  "；".join(s["goal"]),
                  "；".join(s["kpi"])] for s in p["stages"]],
                [1.4, 2.0, 6.4, 5.6], size=8.5)
        d.p("30/60/90 天按日历天从入职日期算：30 天 = 入职日 + 30 天，60/90 天同理；"
            "落在周末的检查点，实际约到前后工作日。", 8.5, color=(90, 90, 90))

        d.h("四、检查点")
        d.table(["检查点", "日期", "星期", "谁跟进"],
                [[it["label"], f"{it['date']:%Y-%m-%d}", wd_cn(it["date"]), "导师 + 直属主管"]
                 for it in p["points"]],
                [2.6, 3.2, 1.8, 7.8], size=9)

        if p["notes"]:
            d.p("备注：" + "；".join(p["notes"]), 9, color=(180, 80, 20))

        d.p(after=4)
        d.p("新员工签字：____________　　导师签字：____________　　HR 签字：____________　　"
            "日期：____年__月__日", 9.5, before=6)
        d.p(f"（本页由 {rec['name']} 于 {p['report']:%Y-%m-%d} 报到时逐项确认，签字后交 HR 存档）",
            8, color=(120, 120, 120))
        if i < len(plans) - 1:
            d.d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
    d.p(f"名单：{src}　生成日：{today:%Y-%m-%d}　共 {len(plans)} 人（一人一页，可直接打印）",
        8, color=(130, 130, 130), center=True, before=6)
    d.save(str(out))


# ---------- 日历 ----------

def ics_esc(s):
    return (str(s).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,")
            .replace("\r\n", "\\n").replace("\n", "\\n"))


def ics_fold(line):
    """按 75 字节折行（UTF-8 一个汉字 3 字节），续行以一个空格开头"""
    if len(line.encode("utf-8")) <= 75:
        return line
    out, cur, n = [], "", 0
    for ch in line:
        bl = len(ch.encode("utf-8"))
        if n + bl > 73:
            out.append(cur)
            cur, n = "", 0
        cur += ch
        n += bl
    out.append(cur)
    return "\r\n ".join(out)


def ics_uid(*parts):
    raw = "|".join(str(x) for x in parts)
    return hashlib.md5(raw.encode("utf-8")).hexdigest()[:24] + "@hopkit"


def build_events(plans):
    ev = []
    for p in plans:
        rec = p["rec"]
        who = f"{rec['name']}（{rec['dept'] or '部门—'}·{rec['job'] or '岗位—'}）"
        ev.append({
            "kind": "入职报到", "rec": rec, "date": p["report"],
            "summary": f"入职报到：{who}",
            "desc": (f"入职日期 {p['hire']:%Y-%m-%d}，报到日 {p['report']:%Y-%m-%d}。"
                     f"导师 {p['mentor']}，工位 {rec['seat'] or '待定'}。"
                     f"当天交材料、开账号、领设备、办门禁；清单见报到清单 Word。"),
        })
        for it in p["points"]:
            ev.append({
                "kind": it["label"], "rec": rec, "date": it["date"],
                "summary": f"{it['label']}：{who}",
                "desc": (f"{it['label']}，入职第 {(it['date'] - p['hire']).days} 天。"
                         f"导师 {p['mentor']} 和直属主管一起看："
                         + {"首周检查": "材料、账号、设备是否齐，第一周安排有没有落下",
                            "30 天检查": "培训考核、岗位流程掌握、30 天目标对照",
                            "60 天检查": "独立任务交付、异常处理案例",
                            "90 天检查": "试用期总结和转正评审"}[it["label"]]),
            })
    ev.sort(key=lambda x: (x["date"], x["kind"], x["rec"]["name"]))
    return ev


def write_ics(out, events):
    stamp = datetime.now().strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Hopkit//新员工入职计划//CN",
             "CALSCALE:GREGORIAN", "METHOD:PUBLISH", "X-WR-CALNAME:入职计划提醒"]
    for ev in events:
        d = ev["date"]
        lines += [
            "BEGIN:VEVENT",
            f"UID:{ics_uid('onboarding', ev['kind'], ev['rec'].get('name'), ev['rec'].get('empno'), d)}",
            f"DTSTAMP:{stamp}",
            f"DTSTART;VALUE=DATE:{d:%Y%m%d}",
            f"DTEND;VALUE=DATE:{d + timedelta(days=1):%Y%m%d}",
            f"SUMMARY:{ics_esc(ev['summary'])}",
            f"DESCRIPTION:{ics_esc(ev['desc'])}",
            f"CATEGORIES:{ics_esc(ev['kind'])}",
            "TRANSP:TRANSPARENT",
            "BEGIN:VALARM",
            "ACTION:DISPLAY",
            "TRIGGER:PT9H",
            f"DESCRIPTION:{ics_esc(ev['summary'])}",
            "END:VALARM",
            "END:VEVENT",
        ]
    lines.append("END:VCALENDAR")
    out.write_bytes(("\r\n".join(ics_fold(x) for x in lines) + "\r\n").encode("utf-8"))


# ---------- 命令 ----------

def build_plans(a):
    f, nm, hrow, cols, recs, conf, conf_src = load_all(a)
    today = parse_date(getattr(a, "today", None)) or date.today()
    plans, skipped = [], []
    for rec in recs:
        if rec["hire"] is None:
            skipped.append(rec)
            continue
        plans.append(build_plan(rec, conf))
    plans.sort(key=lambda p: (p["report"], p["rec"]["dept"], p["rec"]["name"]))
    return f, nm, hrow, cols, recs, conf, conf_src, plans, skipped, today


def cmd_check(a):
    f, nm, hrow, cols, recs, conf, conf_src, plans, skipped, today = build_plans(a)
    print(f"检查：{f.name}（工作表「{nm}」，表头第 {hrow + 1} 行，数据 {len(recs)} 行）")
    print("认出：" + "、".join(ROSTER_CN[k] for k in ROSTER_ORDER if k in cols))
    print(f"岗位配置：{conf_src or '没找到（所有人按通用计划排）'}"
          + (f"，{len(conf)} 个岗位：{'、'.join(e['job'] for e in conf.values())}" if conf else ""))
    issues = audit(recs, conf)
    if not issues:
        print("\n没发现问题：日期都认得出、不在周末，岗位都有配置，导师都定了，也没有重名。")
    else:
        print_issues(issues)
    nbad, nwarn = issue_count(issues)
    print(f"\n汇总：{len(recs)} 人，能排计划 {len(plans)} 人"
          + (f"，日期认不出跳过 {len(skipped)} 人" if skipped else "")
          + f"；✘ {nbad} 条，⚠ {nwarn} 条")
    if skipped:
        print("跳过的：" + "、".join(f"{r['name'] or '（空）'}（第 {r['row']} 行）" for r in skipped))
    if nbad:
        print("先改 ✘ 的，再跑一遍 check；改完再 plan，出来的日期和检查点才准。")
    elif issues:
        print("只有提醒项，可以出计划；导师和岗位配置最好报到前补齐。")
    return 0


def cmd_plan(a):
    f, nm, hrow, cols, recs, conf, conf_src, plans, skipped, today = build_plans(a)
    if not plans:
        raise hk.UserError("没有一个人的入职日期能认出来，排不了计划。先跑 check 看哪一列写错了。")
    print(f"读名单：{f.name}（工作表「{nm}」）　{len(recs)} 人，能排 {len(plans)} 人"
          + (f"，跳过 {len(skipped)} 人（日期认不出）" if skipped else ""))
    print(f"岗位配置：{conf_src or '没有（所有人用通用计划）'}")
    print("\n每人一行：")
    rows = []
    for p in plans:
        rec = p["rec"]
        rows.append([rec["name"], rec["dept"] or "—", clip(rec["job"] or "—", 14),
                     f"{p['hire']:%m-%d}({wd_cn(p['hire'])})", p["mentor"],
                     f"{p['points'][0]['date']:%m-%d}",
                     f"{p['points'][1]['date']:%m-%d}",
                     f"{p['points'][2]['date']:%m-%d}",
                     f"{p['points'][3]['date']:%m-%d}",
                     "有" if p["has_role"] else "通用"])
    print_table(["姓名", "部门", "岗位", "入职", "导师", "D+7", "D+30", "D+60", "D+90", "配置"], rows)

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx = hk.new_path(outdir / "入职计划.xlsx")
    docx_f = hk.new_path(outdir / "报到清单.docx")
    ics = hk.new_path(outdir / "入职提醒.ics")
    src = f"{f.name}（工作表「{nm}」）"
    write_plan_xlsx(xlsx, plans, conf_src, src, today)
    checklist_docx(docx_f, plans, src, today)
    events = build_events(plans)
    write_ics(ics, events)

    n_event = len(events)
    n_item = sum(len(p["checklist"]) for p in plans)
    print(f"\n已生成（{len(plans)} 人）：")
    print(f"  {xlsx}")
    print(f"    {len(plans) + 2} 张表：总表（一人一行）、按部门、每人一页（报到清单 / 第一周 / 30-60-90 / 检查点）")
    print(f"  {docx_f}（每人一页，可打印签字；共 {n_item} 条报到事项）")
    print(f"  {ics}（{n_event} 条提醒：报到日 + D+7/30/60/90 检查点）")
    if skipped:
        print("\n没排的：" + "、".join(f"{r['name'] or '（空）'}（第 {r['row']} 行，日期认不出）" for r in skipped))
    bad = [p for p in plans if p["notes"]]
    if bad:
        print("\n要留意的：")
        for p in bad[:6]:
            print(f"  · {p['rec']['name']}：" + "；".join(p["notes"]))
        if len(bad) > 6:
            print(f"  …另有 {len(bad) - 6} 人，见总表「备注」列")
    print("\n下一步：报到清单发给 HR 和导师，入职提醒导入手机或 Outlook；30/60/90 天目标按部门实际改，"
          "别照抄模板。")
    print("\n" + DISCLAIM)
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()

    rows = [
        ["陈晓", "H2401", "研发部", "后端工程师", date(2026, 12, 14), "王磊", "A区-3F-021", "13800000001", ""],
        ["李娜", "H2402", "市场部", "市场专员", date(2026, 12, 14), "赵敏", "A区-2F-108", "13800000002", ""],
        ["张伟", "H2403", "生产部", "设备技术员", date(2026, 12, 12), "刘强", "B区-1F-车间", "13800000003", ""],
        ["张伟", "H2404", "质量部", "质检员", date(2026, 12, 15), "", "B区-2F-质检", "13800000004", "和张伟重名，别叫错"],
        ["吴昊", "H2405", "财务部", "会计", "12月20日", "周敏", "A区-4F-012", "13800000005", ""],
        ["郑凯", "H2406", "研发部", "测试工程师", date(2026, 12, 16), "王磊", "A区-3F-024", "13800000006", ""],
        ["孙婷", "H2407", "行政部", "行政专员", date(2026, 12, 21), "", "A区-1F-行政", "13800000007", ""],
        ["何静", "H2408", "法务部", "法务专员", date(2026, 12, 14), "徐峰", "A区-5F-003", "13800000008", "岗位配置里还没加"],
    ]
    head = ["姓名", "工号", "部门", "岗位", "入职日期", "导师", "工位", "手机", "备注"]
    wb = Workbook()
    ws = wb.active
    ws.title = "入职名单"
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center")
    for i, r in enumerate(rows, 2):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 5 and isinstance(v, date):
                c.number_format = "yyyy-mm-dd"
                c.alignment = Alignment(horizontal="center")
    for j, w in enumerate([10, 10, 12, 16, 14, 10, 16, 14, 28], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"

    # 另一张表放岗位配置，plan 不带 --config 也能自动找到
    ws2 = wb.create_sheet("岗位配置")
    head2 = ["岗位", "必办事项", "培训课程", "考核项"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center")
    conf = [
        ["后端工程师",
         "报到当天：领开发机并装好环境和代码仓库权限；签保密协议和代码规范承诺书；加进研发值班群",
         "Git 与代码评审规范；公司安全开发规范；后端服务架构导读；线上故障响应流程",
         "30天：通过代码评审规范测验；60天：独立交付一个需求并上线；90天：通过试用期技术评审"],
        ["市场专员",
         "报到当天：领宣传物料模板和企业微信对外账号权限；签品牌使用规范",
         "品牌与视觉规范；活动执行流程；渠道与预算管理；客户线索录入规则",
         "30天：独立完成一次小型活动执行；60天：负责一条渠道的月度数据；90天：转正述职"],
        ["设备技术员",
         "报到当天：领劳保用品（工鞋、安全帽），做安全三级教育；办车间门禁和机台操作授权",
         "设备点检标准；安全操作规程；故障处理流程；备件领用规则",
         "30天：安全考试合格并跟机 10 台次；60天：独立完成日常点检；90天：能处理常见故障"],
        ["质检员",
         "报到当天：领量具并登记编号；学检验规程；办车间门禁",
         "抽样标准；检验规程与记录填写；不合格品处理流程；量具使用与保养",
         "30天：检验规程考试合格；60天：独立完成一个班次的检验；90天：漏检率达标"],
        ["测试工程师",
         "报到当天：领测试机；开测试环境和缺陷系统账号",
         "测试用例设计；缺陷管理规范；自动化测试入门；发布流程",
         "30天：独立写出一份测试用例；60天：负责一个模块的回归测试；90天：转正评审"],
        ["行政专员",
         "报到当天：领办公用品和钥匙；办门禁和车辆权限；学前台接待流程",
         "行政制度与流程；采购与报销；固定资产管理；会务与接待",
         "30天：独立完成一次会务；60天：负责一块行政事务；90天：转正述职"],
    ]
    for i, r in enumerate(conf, 2):
        for j, v in enumerate(r, 1):
            c = ws2.cell(i, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=True)
        ws2.row_dimensions[i].height = 62
    for j, w in enumerate([14, 52, 40, 46], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    xlsx = hk.new_path(outdir / "入职名单.xlsx")
    wb.save(str(xlsx))
    print(f"已存：{xlsx}")
    print("  工作表「入职名单」：8 人，6 个岗位有配置；「岗位配置」：宽表格式（岗位 / 必办事项 / 培训课程 / 考核项）")
    print("这份示例故意留了几处问题，用来试 check 能不能找出来：")
    print("  · 张伟（生产部）入职日期 2026-12-12 是周六（报到日会顺延到周一）")
    print("  · 张伟（质量部）导师空着")
    print("  · 两个张伟在不同部门（重名，计划里会分成两页）")
    print("  · 吴昊的入职日期写成「12月20日」，没有年份，认不出")
    print("  · 何静是法务专员，岗位配置里没有这个岗位（用通用计划）")
    print("  · 孙婷导师也空着")
    print("\n接着跑：check 入职名单.xlsx　→　plan 入职名单.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            print(f"openpyxl {openpyxl.__version__}：能读名单、能写计划表")
        except Exception:  # noqa: BLE001
            ok = False
            print(f"openpyxl {openpyxl.__version__}：能 import，但写不了文件")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        try:
            from docx import Document
            Document()
            ver = getattr(docx, "__version__", "?")
            print(f"python-docx {ver}：能写报到清单 Word")
        except Exception:  # noqa: BLE001
            ok = False
            print("python-docx 能 import，但写不了 docx")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    try:
        import importlib
        m = importlib.import_module("hk_route")
        mod = Path(getattr(m, "__file__", ""))
        print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
        for fn in ("UserError", "new_path", "need_file", "run"):
            if not hasattr(m, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    try:
        s = ics_fold("SUMMARY:" + "测" * 40)
        long_lines = [x for ln in s.split("\r\n") for x in [ln]]
        wide = max(len(x.encode("utf-8")) for x in long_lines)
        print(f"日历折行：一行最长 {wide} 字节（≤75 就行）")
    except Exception as e:  # noqa: BLE001
        ok = False
        print(f"日历折行有问题：{e}")
    print("这个技能在本机运行：不联网、不用 Key、不上传名单，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺东西，先按上面的提示处理。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="op.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("check", help="检查名单：日期、周末、岗位配置、导师、重名")
    c.add_argument("file")
    c.add_argument("--config", help="岗位配置表（可选；名单文件里另有一张配置表也能自动找到）")
    c.add_argument("--sheet")
    c.add_argument("--today", help="基准日，写 2026-12-01（默认今天）")

    c = s.add_parser("plan", help="出入职计划 Excel、报到清单 Word 和 .ics 提醒")
    c.add_argument("file")
    c.add_argument("--config", help="岗位配置表（可选）")
    c.add_argument("--sheet")
    c.add_argument("--today")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造一份示例名单和岗位配置，故意留几处问题")
    c.add_argument("--out-dir")

    return hk.run(p, {"check": cmd_check, "plan": cmd_plan, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
