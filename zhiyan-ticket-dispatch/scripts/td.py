"""工单分诊派单：读工单表（工单号、提交时间、类别、标题、描述、客户、客户等级、SLA 小时）和人员表
（姓名、技能类别、在办数、班次），按内置关键词表认类别，算优先级和 SLA 届满时间，按技能匹配 +
在办数负载 + 在岗情况派单，出派单 Excel、分诊统计 Excel 和 SLA 超时提醒日历。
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

DISCLAIM = ("派单只按表里的类别、客户等级、SLA 和人员在办数算：在办数是表里的快照，实际派单前再看一眼"
            "谁请假、谁临时出差；类别和优先级是分诊建议，最终派单以值班主管确认为准。")

CATS = ["网络", "账号", "硬件", "软件", "财务", "人事", "其他"]

# 内置关键词表：按标题 + 描述里命中的关键词个数认类别
KEYWORDS = {
    "网络": ["断网", "网络", "上网", "无法上网", "连不上网", "网速", "vpn", "路由器", "交换机", "dns",
             "ip地址", "wifi", "无线网络", "丢包", "防火墙", "内网"],
    "账号": ["登录", "登陆", "密码", "账号", "帐号", "帐户", "账户", "用户名", "权限", "验证码",
             "锁定", "重置", "认证", "sso", "工号"],
    "硬件": ["电脑", "主机", "显示器", "键盘", "鼠标", "打印机", "硬盘", "内存", "主板", "开机",
             "蓝屏", "黑屏", "死机", "电源", "屏幕", "usb", "网卡", "硬件"],
    "软件": ["软件", "程序", "客户端", "安装", "升级", "更新", "闪退", "报错", "系统", "崩溃",
             "驱动", "浏览器", "office", "excel", "word", "卡顿"],
    "财务": ["报销", "发票", "付款", "对账", "结算", "预算", "费用", "凭证", "开票", "税率",
             "请款", "回款", "差旅", "借款", "财务"],
    "人事": ["招聘", "入职", "离职", "考勤", "请假", "调休", "绩效", "社保", "公积金", "劳动合同",
             "转正", "薪酬", "工资", "培训", "人事", "hr"],
    "其他": ["咨询", "建议", "申请", "需求", "反馈", "其他", "其它", "流程", "手册", "帮助"],
}

# 命中这些词就是加急：优先级矩阵在这上面再抬一档
URGENT = ["宕机", "无法登录", "数据丢失", "停机", "紧急", "投诉"]

LEVELS = ("A", "B", "C")
LEVEL_WORD = {"A": "A（重要客户）", "B": "B（普通客户）", "C": "C（一般客户）"}

# 客户等级 × 是否加急 → 优先级
PRIO_MATRIX = {("A", True): "P1", ("B", True): "P1", ("C", True): "P2",
               ("A", False): "P2", ("B", False): "P3", ("C", False): "P3"}
PRIO_ORDER = {"P1": 1, "P2": 2, "P3": 3}

REMIND_BEFORE = 1.0   # SLA 前 1 小时提醒
SOON_HOURS = 1.0      # 剩不到 1 小时算「即将超时」

CAT_ALIAS = {
    "网络": ("网络", "网络故障", "网络问题", "网路", "网络类", "断网"),
    "账号": ("账号", "帐号", "账户", "帐户", "账号问题", "账号权限", "登录"),
    "硬件": ("硬件", "硬件故障", "设备", "设备故障", "硬件类"),
    "软件": ("软件", "软件故障", "系统", "应用", "程序", "软件类"),
    "财务": ("财务", "账务", "帐务", "财务报销", "财务类"),
    "人事": ("人事", "人力", "hr", "人事类"),
    "其他": ("其他", "其它", "其他问题", "其它问题", "一般"),
}

SHIFT_ALIAS = {
    "白": ("白", "白班", "日班", "早班", "常白班"),
    "夜": ("夜", "夜班", "晚班", "中班", "夜勤"),
    "休": ("休", "休息", "休假", "休班", "调休", "放假", "off"),
}

ALIASES = {
    "no": ("工单号", "工单编号", "工单id", "工单号码", "单号", "编号", "流水号"),
    "submit": ("提交时间", "提交日期", "提交", "创建时间", "创建日期", "报修时间", "受理时间",
               "开单时间", "发起时间", "时间"),
    "cat": ("类别", "工单类别", "分类", "类型", "问题类别", "问题分类", "一级分类"),
    "title": ("标题", "主题", "工单标题", "问题标题", "摘要"),
    "desc": ("描述", "内容", "问题描述", "详细描述", "详情", "说明", "问题"),
    "cust": ("客户", "客户名称", "客户简称", "客户名", "单位", "报障单位", "公司"),
    "level": ("客户等级", "等级", "客户级别", "客户分级", "vip等级", "客户分层"),
    "sla": ("sla小时", "sla", "sla时效", "时效", "响应时限", "处理时限", "承诺时长",
            "sla时长", "sla(h)"),
}

STAFF_ALIASES = {
    "name": ("姓名", "人员", "工程师", "处理人", "坐席", "成员", "员工", "负责人"),
    "skills": ("技能类别", "技能", "擅长类别", "可处理类别", "能处理的类别", "技能标签", "支持类别"),
    "wip": ("在办数", "在办", "在办工单", "在办工单数", "当前工单数", "负载", "手头工单数", "处理中"),
    "shift": ("班次", "值班", "排班", "当前班次", "上班班次", "在岗状态"),
}

ROLE_ORDER = ["no", "submit", "cat", "title", "desc", "cust", "level", "sla"]
ROLE_NAME = {"no": "工单号", "submit": "提交时间", "cat": "类别", "title": "标题", "desc": "描述",
             "cust": "客户", "level": "客户等级", "sla": "SLA 小时"}
STAFF_ORDER = ["name", "skills", "wip", "shift"]
STAFF_NAME = {"name": "姓名", "skills": "技能类别", "wip": "在办数", "shift": "班次"}

DT_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
TIME_RE = re.compile(r"(?<!\d)(?P<h>\d{1,2})\s*[:：时点]\s*(?P<mi>\d{1,2})(?:\s*[:：分]\s*(?P<s>\d{1,2}))?")
EXCEL_EPOCH = datetime(1899, 12, 30)


# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s\u00a0]+", "", s)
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


def score_ticket(cols):
    return (len(cols) + (6 if "no" in cols else 0) + (4 if "title" in cols or "desc" in cols else 0)
            + (3 if "submit" in cols else 0))


def score_staff(cols):
    return len(cols) + (6 if "name" in cols else 0) + (6 if "skills" in cols else 0)


def find_header(rows, kind="ticket"):
    al, od = (ALIASES, ROLE_ORDER) if kind == "ticket" else (STAFF_ALIASES, STAFF_ORDER)
    sc_fn = score_ticket if kind == "ticket" else score_staff
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, al, od)
        sc = sc_fn(cols)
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
                out.append((name, rows[:20000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


# ---------- 时间和数字 ----------

def parse_dt(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.replace(tzinfo=None)
    if isinstance(v, date):
        return datetime(v.year, v.month, v.day)
    if isinstance(v, (int, float)):
        x = float(v)
        if 20000 <= x <= 80000:
            t = EXCEL_EPOCH + timedelta(days=x)
            return t.replace(microsecond=0)
        s = str(int(x))
    else:
        s = str(v).strip()
    if not s:
        return None
    m = DT_RE.search(s)
    if not m:
        return None
    try:
        if m.group("y4"):
            d = date(int(m.group("y4")), int(m.group("m4")), int(m.group("d4")))
        else:
            d = date(int(m.group("y8")), int(m.group("m8")), int(m.group("d8")))
    except ValueError:
        return None
    hh = mi = ss = 0
    tm = TIME_RE.search(s[m.end():])
    if tm:
        hh, mi = int(tm.group("h")), int(tm.group("mi"))
        ss = int(tm.group("s") or 0)
        if hh > 23 or mi > 59 or ss > 59:
            hh = mi = ss = 0
    return datetime(d.year, d.month, d.day, hh, mi, ss)


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("小时", "").replace("h", "")
    s = s.replace("（", "(").replace("）", ")").replace("%", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?", s)
    if not m:
        return None
    x = float(m.group(1)) * {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


def fmt_dt(t):
    return "" if t is None else t.strftime("%Y-%m-%d %H:%M")


def hrs(x):
    return "—" if x is None else f"{x:.1f}"


def norm_cat(v):
    t = norm(v)
    if not t:
        return ""
    for c in CATS:
        if t == c or t in CAT_ALIAS[c]:
            return c
    return ""


def norm_shift(v):
    t = norm(v)
    if not t:
        return ""
    for k, al in SHIFT_ALIAS.items():
        if t == k or t in al:
            return k
    return "?"


def split_skills(v):
    raw = [p.strip() for p in re.split(r"[;；,，、/|]+", str(v or "")) if p.strip()]
    out = []
    for p in raw:
        c = norm_cat(p)
        out.append(c or p)
    return list(dict.fromkeys(out))


# ---------- 解析 ----------

def parse_tickets(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        no = str(g("no") if g("no") is not None else "").strip()
        if no in ("合计", "小计", "总计") or no.startswith("合计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        rec = {"row": i + 1, "bad": []}
        rec["no"] = no
        rec["cat_raw"] = str(g("cat") if g("cat") is not None else "").strip()
        rec["title"] = str(g("title") if g("title") is not None else "").strip()
        rec["desc"] = str(g("desc") if g("desc") is not None else "").strip()
        rec["cust"] = str(g("cust") if g("cust") is not None else "").strip()

        sv = g("submit")
        rec["submit"] = parse_dt(sv)
        sraw = str(sv if sv is not None else "").strip()
        if sraw and rec["submit"] is None:
            rec["bad"].append(("submit", sraw))

        lv_raw = str(g("level") if g("level") is not None else "").strip()
        rec["level_raw"] = lv_raw
        rec["level"] = norm(lv_raw).upper().replace("级", "").strip() if lv_raw else ""
        if rec["level"] not in LEVELS:
            rec["level_raw_bad"] = lv_raw
            rec["level"] = "B" if lv_raw else ""
        else:
            rec["level_raw_bad"] = ""

        sv2 = g("sla")
        rec["sla"] = to_num(sv2)
        s2raw = str(sv2 if sv2 is not None else "").strip()
        if s2raw and rec["sla"] is None:
            rec["bad"].append(("sla", s2raw))
        rec["sla_raw"] = s2raw
        out.append(rec)
    return out


def parse_staff(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        name = str(g("name") if g("name") is not None else "").strip()
        if not name or name in ("合计", "小计", "总计"):
            continue
        rec = {"row": i + 1, "name": name}
        rec["skills"] = split_skills(g("skills"))
        w = to_num(g("wip"))
        rec["wip"] = 0 if w is None else max(int(w), 0)
        rec["wip_raw"] = str(g("wip") if g("wip") is not None else "").strip()
        sh_raw = str(g("shift") if g("shift") is not None else "").strip()
        rec["shift_raw"] = sh_raw
        rec["shift"] = norm_shift(sh_raw)
        out.append(rec)
    return out


# ---------- 分诊、优先级 ----------

def keyword_cat(t):
    text = (t["title"] + " " + t["desc"]).lower()
    scored, hits = {}, {}
    for i, c in enumerate(CATS):
        h = [k for k in KEYWORDS[c] if k in text]
        if h:
            scored[c] = (len(h), sum(len(k) for k in h), -i)
            hits[c] = h
    if not scored:
        return "", ""
    best = max(scored, key=lambda x: scored[x])
    return best, hits[best]


def triage_all(recs):
    """先按表里填的 / 关键词判，再拿已判出来的类别给同客户的单兜底"""
    stage = []
    for t in recs:
        given = norm_cat(t["cat_raw"])
        if given:
            stage.append((given, "表里填的", []))
            continue
        cat, hits = keyword_cat(t)
        stage.append((cat, "关键词" if cat else "", hits))

    cnt, last = {}, {}
    for idx, (t, (cat, _, _)) in enumerate(zip(recs, stage)):
        if not cat or not t["cust"]:
            continue
        cnt.setdefault(t["cust"], {})
        cnt[t["cust"]][cat] = cnt[t["cust"]].get(cat, 0) + 1
        last[(t["cust"], cat)] = idx
    hist = {}
    for cust, d in cnt.items():
        hist[cust] = [c for c, _ in sorted(d.items(), key=lambda x: (-x[1], -last[(cust, x[0])]))]

    out = []
    for t, (cat, src, hits) in zip(recs, stage):
        if cat:
            out.append((cat, src, hits))
        elif t["cust"] and hist.get(t["cust"]):
            out.append((hist[t["cust"]][0], "客户历史", []))
        else:
            out.append(("待人工分诊", "待人工分诊", []))
    return out


def priority(level, urgent):
    key = (level if level in LEVELS else "B", bool(urgent))
    return PRIO_MATRIX[key]


def due_state(due, now):
    if due is None:
        return "无SLA", None
    left = (due - now).total_seconds() / 3600.0
    if left < 0:
        return "已过期", left
    if left <= SOON_HOURS:
        return "即将超时", left
    return "正常", left


def enrich(rec, tri, now):
    t = dict(rec)
    text = (t["title"] + " " + t["desc"]).lower()
    cat, src, hits = tri
    t["cat"] = cat
    t["cat_src"] = src
    t["cat_hits"] = hits
    t["urgent_kw"] = [k for k in URGENT if k in text]
    t["urgent"] = bool(t["urgent_kw"])
    t["level_bad"] = t["level_raw_bad"] if rec.get("level_raw_bad") else ""
    t["prio"] = priority(t["level"] or "B", t["urgent"])
    if t["submit"] is not None and t["sla"] is not None and t["sla"] > 0:
        t["due"] = t["submit"] + timedelta(hours=t["sla"])
    else:
        t["due"] = None
    t["state"], t["left"] = due_state(t["due"], now)
    t["assignee"] = ""
    t["reason"] = ""
    return t


# ---------- 派单 ----------

def assign(tickets, staff):
    load = {s["name"]: s["wip"] for s in staff}
    gave = {s["name"]: 0 for s in staff}
    idx = {s["name"]: i for i, s in enumerate(staff)}

    order = sorted(tickets, key=lambda t: (
        0 if t["cat"] != "待人工分诊" else 1,
        PRIO_ORDER.get(t["prio"], 9),
        t["due"] or datetime(2100, 1, 1),
        t["no"],
    ))

    for t in order:
        if t["cat"] == "待人工分诊":
            t["assignee"] = "待人工分诊"
            t["reason"] = "类别没认出来：先人工定类别（网络/账号/硬件/软件/财务/人事/其他），再按类别派"
            continue
        if not staff:
            t["assignee"] = "待人工指派"
            t["reason"] = "没读到人员表：加一张人员表（姓名、技能类别、在办数、班次），或用 --staff 指定"
            continue
        have = [s for s in staff if t["cat"] in s["skills"]]
        on = [s for s in have if s["shift"] != "休"]
        if not on:
            if have:
                names = "、".join(s["name"] for s in have)
                t["assignee"] = "待人工指派"
                t["reason"] = f"{t['cat']}类：会这个类别的 {len(have)} 人（{names}）都在休班，等人到岗再派"
            else:
                t["assignee"] = "待人工指派"
                t["reason"] = f"{t['cat']}类：人员表里没有会这个类别的人，要么外借要么转其他组"
            continue
        pick = min(on, key=lambda s: (load[s["name"]], idx[s["name"]]))
        t["assignee"] = pick["name"]
        t["shift"] = pick["shift"]
        load[pick["name"]] += 1
        gave[pick["name"]] += 1
        note = f"在办 {load[pick['name']] - 1} 单最少"
        if len(on) == 1:
            note = f"会这个类别的在岗只有他一人（在办 {load[pick['name']] - 1} 单）"
        if pick["shift"] == "?":
            note += f"，班次「{pick['shift_raw'] or '空'}」认不出，派之前确认在不在岗"
        elif pick["shift"] == "夜":
            note += "，夜班，白天别再加单"
        t["reason"] = f"{t['cat']}类 {len(on)} 人可派（在岗）；{pick['name']} {note}"
    return load, gave


# ---------- 检查 ----------

def validate(tickets, staff, cols, staff_cols, now):
    prob = []

    def add(lv, no, row, what, fix):
        prob.append((lv, no, row, what, fix))

    seen = {}
    for t in tickets:
        if t["no"]:
            seen.setdefault(t["no"], []).append(t)

    for t in tickets:
        for role, raw in t["bad"]:
            if role == "submit":
                add("✘", t["no"], t["row"], f"「提交时间」认不出：{raw}",
                    "改成 2026-12-04 09:30 这样（或 Excel 日期时间格式、2026年12月4日 9点30）；"
                    "不填提交时间就算不出 SLA 届满，别写「昨天下午」「上午」")
            else:
                add("✘", t["no"], t["row"], f"SLA 小时认不出：{raw}",
                    "SLA 只能填正数小时，比如 4、8、24；写了「4小时」也认，但「半天」「次日」认不出")
        if not t["no"]:
            add("✘", "（没写工单号）", t["row"], "缺工单号",
                "每一行都要有工单号：回查、派单、去重都靠它")
        elif len(seen.get(t["no"], [])) > 1:
            rows = "、".join(str(x["row"]) for x in seen[t["no"]])
            add("✘", t["no"], t["row"], f"工单号「{t['no']}」重复（第 {rows} 行）",
                "一单一行：同一张单重复录入的删掉一行；确实拆成两张的加 -1、-2 后缀")
        if t["sla"] is not None and t["sla"] <= 0:
            add("✘", t["no"], t["row"], f"SLA 是 {t['sla']:g} 小时，不是正数",
                "SLA 要大于 0：填这张单承诺几小时内响应或解决，0 和负数算不出届满时间")
        if t["submit"] is None and not any(b[0] == "submit" for b in t["bad"]):
            add("✘", t["no"], t["row"], "缺提交时间",
                "补上提交时间（含几点几分）：SLA 届满 = 提交时间 + SLA 小时，缺了算不出来")
        if t["level_raw_bad"]:
            add("✘", t["no"], t["row"], f"客户等级写的是「{t['level_raw_bad']}」，认不出",
                "客户等级只能写 A、B、C；认不出的先按 B 算优先级，改过来再跑一次才准")
        elif not t["level"]:
            add("⚠", t["no"], t["row"], "缺客户等级",
                "补 A、B、C：等级决定同样问题排成 P1 还是 P3")
        if not t["cust"]:
            add("⚠", t["no"], t["row"], "缺客户",
                "补上客户名称：按客户看历史类别、算客户工单量都要用")
        if not t["title"] and not t["desc"]:
            add("✘", t["no"], t["row"], "标题和描述都是空的",
                "至少写一句问题现象：分诊全靠标题和描述里的关键词")
        if t["cat"] == "待人工分诊":
            add("⚠", t["no"], t["row"], "类别没认出来（关键词没命中、客户也没有历史工单）",
                "手动补类别，或把问题现象写具体一点（比如「连不上网」「密码忘了」）")
        elif t["cat_src"] == "客户历史":
            add("·", t["no"], t["row"], f"关键词没命中，按客户「{t['cust']}」的历史多数类判成 {t['cat']}",
                "看一眼对不对；不对就手动填类别")
        if t["state"] == "已过期":
            add("⚠", t["no"], t["row"], f"SLA 已经超了 {-t['left']:.1f} 小时",
                "这类要当天处理并跟客户说明；统计里会单独算超时率")
    if not staff:
        add("✘", "（人员表）", 0, "没读到人员表",
            "派单要有人员：同一个 Excel 里加一张表（姓名、技能类别、在办数、班次），或用 --staff 指定文件")
    sn = {}
    for s in staff:
        sn.setdefault(s["name"], []).append(s)
    for s in staff:
        if not s["skills"]:
            add("✘", "（人员）" + s["name"], s["row"], "技能类别是空的",
                "写上这个人能处理的类别，多个用分号隔开，比如「网络;硬件」；空的这个人永远派不到单")
        else:
            unknown = [k for k in s["skills"] if k not in CATS]
            if unknown:
                add("⚠", "（人员）" + s["name"], s["row"],
                    "技能里有认不出的类别：" + "、".join(unknown),
                    "技能类别只能写 网络、账号、硬件、软件、财务、人事、其他；"
                    "写法不对的人，系统认为他不会这一类")
        if s["shift"] == "?":
            add("✘", "（人员）" + s["name"], s["row"],
                f"班次写的是「{s['shift_raw'] or '空'}」，认不出",
                "班次只能写 白、夜、休（白班/夜班/休息也认）；认不出的按在岗算，容易派错人")
        elif not s["shift"]:
            add("⚠", "（人员）" + s["name"], s["row"], "缺班次",
                "补 白、夜、休；不填的按在岗算")
        if s["wip_raw"] and not re.fullmatch(r"\d+(\.\d+)?", s["wip_raw"].replace(",", "")):
            add("⚠", "（人员）" + s["name"], s["row"], f"在办数写的是「{s['wip_raw']}」",
                "在办数填数字，比如 3；填不出来的按 0 算")
        if len(sn.get(s["name"], [])) > 1:
            add("⚠", "（人员）" + s["name"], s["row"], "人员表里这个名字出现了不止一次",
                "一个人一行：同名同姓的加部门或工号区分，不然负载会算成两个人")

    order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (order[p[0]], p[2]))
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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,.]+", str(v))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def write_xlsx(out, stat_out, tickets, staff, load, gave, now, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    grey = PatternFill("solid", fgColor="EDEDED")

    wb = Workbook()
    ws = wb.active
    ws.title = "明细"
    ws["A1"] = f"工单派单表（基准时间 {now.strftime('%Y-%m-%d %H:%M')}）"
    ws["A1"].font = Font(bold=True, size=13)

    n = len(tickets)
    p1 = sum(1 for t in tickets if t["prio"] == "P1")
    p2 = sum(1 for t in tickets if t["prio"] == "P2")
    p3 = sum(1 for t in tickets if t["prio"] == "P3")
    over = sum(1 for t in tickets if t["state"] == "已过期")
    soon = sum(1 for t in tickets if t["state"] == "即将超时")
    wait = sum(1 for t in tickets if t["assignee"] in ("待人工指派", "待人工分诊"))
    wait_cat = sum(1 for t in tickets if t["cat"] == "待人工分诊")
    lines = [
        f"共 {n} 张工单：P1 {p1}、P2 {p2}、P3 {p3}；已过期 {over}、即将超时 {soon}；"
        f"待人工处理 {wait}（其中类别待分诊 {wait_cat}）",
        f"人员 {len(staff)} 人，其中休班 {sum(1 for s in staff if s['shift'] == '休')} 人；"
        f"本批派出 {sum(gave.values())} 张，派后最忙的是 "
        + (max(staff, key=lambda s: load[s['name']])["name"] if staff else "—")
        + f"（{max(load.values()) if load else 0} 单）",
    ]
    if meta:
        lines += list(meta)
    for i, txt in enumerate(lines, 2):
        ws.cell(i, 1, txt)
    hrow = 2 + len(lines) + 1
    head = ["序号", "工单号", "提交时间", "客户", "等级", "工单类别", "分诊类别", "分诊依据",
            "优先级", "加急词", "SLA(小时)", "SLA 届满", "剩余(小时)", "超时状态",
            "指派给", "标题", "分配理由"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 4)
    for j, w in enumerate([5, 12, 17, 14, 6, 10, 10, 10, 7, 14, 10, 17, 10, 10, 12, 26, 44], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    rows = sorted(tickets, key=lambda t: (
        PRIO_ORDER.get(t["prio"], 9),
        0 if t["state"] == "已过期" else 1,
        t["due"] or datetime(2100, 1, 1), t["no"]))
    for r, t in enumerate(rows, hrow + 1):
        lvl = (f"{t['level_raw_bad']}（按 B 算）" if t["level_raw_bad"]
               else (t["level_raw"] or "（没填，按 B 算）"))
        vals = [r - hrow, t["no"], t["submit"], t["cust"], lvl,
                t["cat_raw"] or "", t["cat"], t["cat_src"], t["prio"], "、".join(t["urgent_kw"]),
                t["sla"], t["due"], t["left"] if t["left"] is not None else None, t["state"],
                t["assignee"], t["title"], t["reason"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (3, 12):
                c.number_format = "yyyy-mm-dd hh:mm"
            elif j in (13, 11):
                c.number_format = "0.0"
            if j in (1, 5, 6, 7, 8, 9, 10, 11, 13, 14, 15):
                c.alignment = Alignment(horizontal="center")
            if j == 17:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        if t["state"] == "已过期":
            for j in (12, 13, 14):
                ws.cell(r, j).fill = red
        elif t["state"] == "即将超时":
            for j in (12, 13, 14):
                ws.cell(r, j).fill = yellow
        if t["prio"] == "P1":
            ws.cell(r, 9).fill = red
            ws.cell(r, 9).font = Font(bold=True)
        elif t["prio"] == "P2":
            ws.cell(r, 9).fill = yellow
        if t["assignee"] in ("待人工指派", "待人工分诊"):
            for j in (15, 17):
                ws.cell(r, j).fill = green
        if t["cat_src"] == "客户历史":
            ws.cell(r, 8).fill = grey

    # 派单建议：按人分组
    sh = wb.create_sheet("派单建议")
    head2 = ["人员", "班次", "技能类别", "原在办", "本次派出", "派后负载", "P1", "P2", "P3",
             "手上有超时", "派给他的工单（优先级 工单号 类别 届满）"]
    for j, h in enumerate(head2, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "B2"
    for j, w in enumerate([12, 7, 20, 9, 10, 10, 6, 6, 6, 11, 70], 1):
        sh.column_dimensions[get_column_letter(j)].width = w

    mine = {}
    for t in tickets:
        mine.setdefault(t["assignee"], []).append(t)
    r = 2
    for s in sorted(staff, key=lambda s: (-load[s["name"]], s["name"])):
        ts = mine.get(s["name"], [])
        ts.sort(key=lambda t: (PRIO_ORDER.get(t["prio"], 9), t["due"] or datetime(2100, 1, 1)))
        brief = "；".join(f"{t['prio']} {t['no']} {t['cat']} {fmt_dt(t['due']) or '无SLA'}" for t in ts)
        shift_txt = s["shift"] if s["shift"] in ("白", "夜", "休") else (s["shift_raw"] or "—")
        vals = [s["name"], shift_txt, "、".join(s["skills"]) or "（没填）", s["wip"],
                gave[s["name"]], load[s["name"]],
                sum(1 for t in ts if t["prio"] == "P1"), sum(1 for t in ts if t["prio"] == "P2"),
                sum(1 for t in ts if t["prio"] == "P3"),
                sum(1 for t in ts if t["state"] == "已过期"), brief or "—"]
        for j, v in enumerate(vals, 1):
            c = sh.cell(r, j, v)
            if j in (1, 2, 4, 5, 6, 7, 8, 9, 10):
                c.alignment = Alignment(horizontal="center")
            if j == 11:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        if load[s["name"]] >= 6:
            sh.cell(r, 6).fill = yellow
        if s["shift"] == "休":
            for j in range(1, 12):
                sh.cell(r, j).fill = grey
        r += 1
    for key, label in (("待人工指派", "待人工指派（技能不匹配或都在休班）"),
                       ("待人工分诊", "待人工分诊（先定类别）")):
        ts = mine.get(key, [])
        if not ts:
            continue
        ts.sort(key=lambda t: (PRIO_ORDER.get(t["prio"], 9), t["due"] or datetime(2100, 1, 1)))
        brief = "；".join(f"{t['prio']} {t['no']} {t['cat']} {fmt_dt(t['due']) or '无SLA'}" for t in ts)
        vals = [label, "", "", "", len(ts), len(ts),
                sum(1 for t in ts if t["prio"] == "P1"), sum(1 for t in ts if t["prio"] == "P2"),
                sum(1 for t in ts if t["prio"] == "P3"),
                sum(1 for t in ts if t["state"] == "已过期"), brief]
        for j, v in enumerate(vals, 1):
            c = sh.cell(r, j, v)
            c.fill = green
            if j == 11:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        r += 1

    # 超时标记
    sh = wb.create_sheet("超时标记")
    head3 = ["状态", "工单号", "客户", "等级", "优先级", "分诊类别", "SLA 届满", "剩余(小时)",
             "超时(小时)", "指派给", "标题", "建议动作"]
    for j, h in enumerate(head3, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "C2"
    for j, w in enumerate([10, 12, 14, 6, 7, 10, 17, 10, 10, 12, 26, 40], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    hot = [t for t in tickets if t["state"] in ("已过期", "即将超时")]
    hot.sort(key=lambda t: (0 if t["state"] == "已过期" else 1, t["due"] or datetime(2100, 1, 1)))
    for r, t in enumerate(hot, 2):
        if t["state"] == "已过期":
            act = f"已超 {-t['left']:.1f} 小时：今天先回复客户，处理完在表里补关闭时间"
        else:
            act = f"还剩 {t['left'] * 60:.0f} 分钟：先处理这张，处理不了就升级给主管"
        vals = [t["state"], t["no"], t["cust"], t["level_raw"] or t["level"], t["prio"], t["cat"],
                t["due"], t["left"], (-t["left"]) if t["state"] == "已过期" else None,
                t["assignee"], t["title"], act]
        for j, v in enumerate(vals, 1):
            c = sh.cell(r, j, v)
            if j == 7:
                c.number_format = "yyyy-mm-dd hh:mm"
            elif j in (8, 9):
                c.number_format = "0.0"
            if j in (1, 2, 4, 5, 6, 8, 9, 10):
                c.alignment = Alignment(horizontal="center")
            if j == 12:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        ws_fill = red if t["state"] == "已过期" else yellow
        for j in (1, 7, 8, 12):
            sh.cell(r, j).fill = ws_fill
    if not hot:
        sh.cell(2, 1, "—")
        sh.cell(2, 2, "没有超时或临近超时的工单")

    wb.save(str(out))

    # 分诊统计
    wb2 = Workbook()
    s1 = wb2.active
    s1.title = "按类别"
    head4 = ["分诊类别", "工单数", "占比", "P1", "P2", "P3", "已过期", "即将超时",
             "平均SLA(小时)", "表里填的", "关键词分诊", "客户历史", "待人工分诊"]
    for j, h in enumerate(head4, 1):
        c = s1.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    s1.freeze_panes = "B2"
    for j, w in enumerate([14, 9, 8, 6, 6, 6, 8, 9, 12, 11, 11, 10, 11], 1):
        s1.column_dimensions[get_column_letter(j)].width = w
    cats = CATS + (["待人工分诊"] if wait_cat else [])
    r = 2
    for c_ in cats:
        ts = [t for t in tickets if t["cat"] == c_]
        slas = [t["sla"] for t in ts if t["sla"] is not None and t["sla"] > 0]
        vals = [c_, len(ts), (len(ts) / n) if n else 0,
                sum(1 for t in ts if t["prio"] == "P1"), sum(1 for t in ts if t["prio"] == "P2"),
                sum(1 for t in ts if t["prio"] == "P3"),
                sum(1 for t in ts if t["state"] == "已过期"), sum(1 for t in ts if t["state"] == "即将超时"),
                (sum(slas) / len(slas)) if slas else None,
                sum(1 for t in ts if t["cat_src"] == "表里填的"),
                sum(1 for t in ts if t["cat_src"] == "关键词"),
                sum(1 for t in ts if t["cat_src"] == "客户历史"),
                sum(1 for t in ts if t["cat_src"] == "待人工分诊")]
        for j, v in enumerate(vals, 1):
            c = s1.cell(r, j, v)
            if j == 3:
                c.number_format = "0.0%"
            elif j == 9:
                c.number_format = "0.0"
            elif j > 1:
                c.alignment = Alignment(horizontal="center")
        r += 1
    tot_sla = [t["sla"] for t in tickets if t["sla"] is not None and t["sla"] > 0]
    vals = ["合计", n, 1 if n else 0, p1, p2, p3, over, soon,
            (sum(tot_sla) / len(tot_sla)) if tot_sla else None,
            sum(1 for t in tickets if t["cat_src"] == "表里填的"),
            sum(1 for t in tickets if t["cat_src"] == "关键词"),
            sum(1 for t in tickets if t["cat_src"] == "客户历史"), wait_cat]
    for j, v in enumerate(vals, 1):
        c = s1.cell(r, j, v)
        c.font = Font(bold=True)
        if j == 3:
            c.number_format = "0.0%"
        elif j == 9:
            c.number_format = "0.0"

    s2 = wb2.create_sheet("按人员")
    head5 = ["姓名", "班次", "技能类别", "原在办", "本次派出", "派后负载", "P1", "P2", "P3",
             "手上有超时", "派给他的工单"]
    for j, h in enumerate(head5, 1):
        c = s2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    s2.freeze_panes = "B2"
    for j, w in enumerate([12, 7, 20, 9, 10, 10, 6, 6, 6, 11, 60], 1):
        s2.column_dimensions[get_column_letter(j)].width = w
    r = 2
    for s in sorted(staff, key=lambda s: (-load[s["name"]], s["name"])):
        ts = mine.get(s["name"], [])
        ts.sort(key=lambda t: (PRIO_ORDER.get(t["prio"], 9), t["due"] or datetime(2100, 1, 1)))
        shift_txt = s["shift"] if s["shift"] in ("白", "夜", "休") else (s["shift_raw"] or "—")
        vals = [s["name"], shift_txt, "、".join(s["skills"]) or "（没填）", s["wip"],
                gave[s["name"]], load[s["name"]],
                sum(1 for t in ts if t["prio"] == "P1"), sum(1 for t in ts if t["prio"] == "P2"),
                sum(1 for t in ts if t["prio"] == "P3"),
                sum(1 for t in ts if t["state"] == "已过期"),
                "、".join(t["no"] for t in ts) or "—"]
        for j, v in enumerate(vals, 1):
            c = s2.cell(r, j, v)
            if j != 11:
                c.alignment = Alignment(horizontal="center")
            if j == 11:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        if s["shift"] == "休":
            for j in range(1, 12):
                s2.cell(r, j).fill = grey
        r += 1
    for key, label in (("待人工指派", "待人工指派"), ("待人工分诊", "待人工分诊")):
        ts = mine.get(key, [])
        if not ts:
            continue
        vals = [label, "", "", "", len(ts), len(ts),
                sum(1 for t in ts if t["prio"] == "P1"), sum(1 for t in ts if t["prio"] == "P2"),
                sum(1 for t in ts if t["prio"] == "P3"),
                sum(1 for t in ts if t["state"] == "已过期"), "、".join(t["no"] for t in ts)]
        for j, v in enumerate(vals, 1):
            c = s2.cell(r, j, v)
            c.fill = green
        r += 1

    s3 = wb2.create_sheet("按优先级")
    head6 = ["优先级", "判定规则", "工单数", "占比", "已过期", "即将超时", "平均剩余(小时)",
             "涉及客户", "主要类别"]
    for j, h in enumerate(head6, 1):
        c = s3.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    s3.freeze_panes = "B2"
    for j, w in enumerate([9, 40, 9, 8, 9, 10, 14, 10, 18], 1):
        s3.column_dimensions[get_column_letter(j)].width = w
    rule = {"P1": "A/B 级客户 + 加急词（宕机、无法登录、数据丢失、停机、紧急、投诉）",
            "P2": "A 级客户但没加急，或 C 级客户 + 加急词",
            "P3": "B/C 级客户且没有加急词"}
    r = 2
    for p in ("P1", "P2", "P3"):
        ts = [t for t in tickets if t["prio"] == p]
        lefts = [t["left"] for t in ts if t["left"] is not None]
        cc = {}
        for t in ts:
            cc[t["cat"]] = cc.get(t["cat"], 0) + 1
        top = "、".join(f"{k}{v}" for k, v in sorted(cc.items(), key=lambda x: (-x[1], x[0]))) or "—"
        vals = [p, rule[p], len(ts), (len(ts) / n) if n else 0,
                sum(1 for t in ts if t["state"] == "已过期"),
                sum(1 for t in ts if t["state"] == "即将超时"),
                (sum(lefts) / len(lefts)) if lefts else None,
                len({t["cust"] for t in ts if t["cust"]}), top]
        for j, v in enumerate(vals, 1):
            c = s3.cell(r, j, v)
            if j == 4:
                c.number_format = "0.0%"
            elif j == 7:
                c.number_format = "0.0"
            elif j > 1 and j != 2:
                c.alignment = Alignment(horizontal="center")
            if j == 2:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        if p == "P1":
            s3.cell(r, 1).fill = red
        elif p == "P2":
            s3.cell(r, 1).fill = yellow
        r += 1
    s3.cell(r + 1, 1, "优先级 = 客户等级 × 是否加急；加急词只看标题和描述，命中一个就算加急。")

    wb2.save(str(stat_out))
    return {"n": n, "p1": p1, "p2": p2, "p3": p3, "over": over, "soon": soon,
            "wait": wait, "wait_cat": wait_cat}


# ---------- 日历 ----------

def ics_esc(s):
    return (str(s).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,")
            .replace("\r\n", "\\n").replace("\n", "\\n"))


def ics_fold(line):
    if len(line.encode("utf-8")) <= 75:
        return line
    out, cur, n = [], "", 0
    for ch in line:
        bl = len(ch.encode("utf-8"))
        if n + bl > 73:
            out.append(cur)
            cur, n = "", 1
        cur += ch
        n += bl
    out.append(cur)
    return "\r\n ".join(out)


def ics_uid(kind, no, when, k=0):
    raw = f"{kind}|{no}|{when.strftime('%Y%m%dT%H%M%S')}|{k}"
    return hashlib.md5(raw.encode("utf-8")).hexdigest()[:24] + "@hopkit"


def build_events(tickets, now):
    ev = []
    for t in tickets:
        if t["due"] is None or t["due"] < now:
            continue
        base = (f"客户 {t['cust'] or '—'}｜等级 {t['level_raw'] or t['level'] or '—'}｜{t['cat']}｜"
                f"{t['prio']}｜SLA {t['sla']:g} 小时｜处理人 {t['assignee']}｜{t['title']}")
        early = t["due"] - timedelta(hours=REMIND_BEFORE)
        late = early < now
        if late:
            early = now
            left_min = int((t["due"] - now).total_seconds() // 60)
            summary = f"SLA 快到了：{t['no']} 还剩 {left_min} 分钟（{t['prio']}）"
            kind = "SLA 临近"
        else:
            summary = f"SLA 前 1 小时：{t['no']} {t['title'][:24]}（{t['prio']}）"
            kind = "SLA 前 1 小时"
        ev.append({"kind": kind, "no": t["no"], "when": early,
                   "summary": summary, "desc": base + f"｜届满 {fmt_dt(t['due'])}"})
        ev.append({"kind": "SLA 届满", "no": t["no"], "when": t["due"],
                   "summary": f"SLA 届满：{t['no']} {t['title'][:24]}（{t['prio']}）",
                   "desc": base + f"｜届满 {fmt_dt(t['due'])}"})
    ev.sort(key=lambda x: (x["when"], x["no"], 0 if x["kind"] != "SLA 届满" else 1))
    out, seen = [], {}
    for e in ev:
        k = seen.get((e["kind"], e["no"], e["when"]), 0)
        seen[(e["kind"], e["no"], e["when"])] = k + 1
        e["k"] = k
        out.append(e)
    return out


def write_ics(out, events):
    stamp = datetime.now().strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Hopkit//工单派单 SLA 提醒//CN",
             "CALSCALE:GREGORIAN", "METHOD:PUBLISH", "X-WR-CALNAME:工单 SLA 提醒"]
    for ev in events:
        w = ev["when"].replace(second=0)
        end = w + timedelta(minutes=30)
        uid = ics_uid(ev["kind"], ev["no"], w, ev.get("k", 0))
        lines += [
            "BEGIN:VEVENT",
            f"UID:{uid}",
            f"DTSTAMP:{stamp}",
            f"DTSTART:{w.strftime('%Y%m%dT%H%M%S')}",
            f"DTEND:{end.strftime('%Y%m%dT%H%M%S')}",
            f"SUMMARY:{ics_esc(ev['summary'])}",
            f"DESCRIPTION:{ics_esc(ev['desc'])}",
            f"CATEGORIES:{ics_esc(ev['kind'])}",
            "TRANSP:TRANSPARENT",
            "BEGIN:VALARM",
            "ACTION:DISPLAY",
            "TRIGGER:PT0M",
            f"DESCRIPTION:{ics_esc(ev['summary'])}",
            "END:VALARM",
            "END:VEVENT",
        ]
    lines.append("END:VCALENDAR")
    out.write_bytes(("\r\n".join(ics_fold(x) for x in lines) + "\r\n").encode("utf-8"))


# ---------- 读取 ----------

def base_now(a):
    if getattr(a, "now", None):
        t = parse_dt(a.now)
        if t is None:
            raise hk.UserError("--now 要写成 2026-12-04 09:00 这样")
        return t
    return datetime.now().replace(second=0, microsecond=0)


def pick_sheet(sheets, kind, skip=None):
    best = None
    for name, rows in sheets:
        if skip is not None and name == skip:
            continue
        hrow, cols = find_header(rows, kind)
        if hrow is None:
            continue
        sc = score_ticket(cols) if kind == "ticket" else score_staff(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f)
    only = getattr(a, "sheet", None)
    if only:
        names = [n for n, _ in sheets]
        if only not in names:
            raise hk.UserError(f"没有叫「{only}」的表；这个文件里有：{'、'.join(names)}")
        tickets_sheets = [(n, r) for n, r in sheets if n == only]
    else:
        tickets_sheets = sheets
    best = pick_sheet(tickets_sheets, "ticket")
    if best is None:
        raise hk.UserError("没认出工单表：表头至少要有 工单号，再加 提交时间、标题或描述、SLA 小时")
    _, sheet, rows, hrow, cols = best
    if "no" not in cols:
        raise hk.UserError("没认出「工单号」列：表头写上 工单号 / 单号 / 编号")
    if "submit" not in cols:
        raise hk.UserError("没认出「提交时间」列：SLA 届满 = 提交时间 + SLA 小时，这列必须有")
    if "sla" not in cols:
        raise hk.UserError("没认出「SLA 小时」列：表头写成 SLA 小时 / SLA / 时效")
    recs = parse_tickets(rows, hrow, cols)
    if not recs:
        raise hk.UserError("表头认出来了，但一张工单也没读到：检查是不是从表头下面就开始空着")

    staff, staff_src = [], ""
    if getattr(a, "staff", None):
        sf = hk.need_file(a.staff, ".xlsx", ".xlsm", ".csv", ".xls")
        ss = pick_sheet(open_book(sf), "staff")
        if ss is None:
            raise hk.UserError("--staff 这个文件里没认出人员表：表头要有 姓名 和 技能类别")
        _, sname, srows, shrow, scols = ss
        staff = parse_staff(srows, shrow, scols)
        staff_src = f"{sf.name} · {sname}"
        staff_cols = scols
    else:
        ss = pick_sheet(sheets, "staff", skip=sheet)
        if ss is not None:
            _, sname, srows, shrow, scols = ss
            staff = parse_staff(srows, shrow, scols)
            staff_src = f"{f.name} · {sname}"
            staff_cols = scols
        else:
            staff_cols = {}

    now = base_now(a)
    tris = triage_all(recs)
    tickets = [enrich(r, tri, now) for r, tri in zip(recs, tris)]
    load_, gave = assign(tickets, staff)
    prob = validate(tickets, staff, cols, staff_cols, now)
    return f, sheet, cols, tickets, staff, load_, gave, prob, now, staff_src


def cmd_dispatch(a):
    f, sheet, cols, tickets, staff, load_, gave, prob, now, staff_src = load(a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "派单表.xlsx")
    stat_xls = hk.new_path(out_dir / "分诊统计.xlsx")
    ics = hk.new_path(out_dir / "超时提醒.ics")

    meta = [f"数据来源：{f.name}（工单表「{sheet}」；人员表"
            + (f"「{staff_src.split('·')[-1].strip()}」" if staff_src else "没读到")
            + f"）；按 {now.strftime('%Y-%m-%d %H:%M')} 算，表改过之后要重新跑。"]
    st = write_xlsx(xls, stat_xls, tickets, staff, load_, gave, now, meta)
    events = build_events(tickets, now)
    write_ics(ics, events)

    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    cat_stat = {}
    for t in tickets:
        cat_stat[t["cat"]] = cat_stat.get(t["cat"], 0) + 1

    print(f"读表：{f.name}（工单表「{sheet}」）　{len(tickets)} 张工单"
          + (f"　人员表 {staff_src}" if staff_src else "　没读到人员表"))
    print(f"基准时间 {now.strftime('%Y-%m-%d %H:%M')}")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))

    print(f"\n一、分诊（{len(tickets)} 张）")
    rows = [[c, cat_stat.get(c, 0)] for c in CATS + (["待人工分诊"] if cat_stat.get("待人工分诊") else [])
            if cat_stat.get(c)]
    print_table(["类别", "张数"], rows)
    src = {}
    for t in tickets:
        src[t["cat_src"]] = src.get(t["cat_src"], 0) + 1
    print("  依据：" + "、".join(f"{k} {v}" for k, v in src.items()))

    print(f"\n二、优先级（P1 {st['p1']}、P2 {st['p2']}、P3 {st['p3']}）"
          f"　超时：已过期 {st['over']}、即将超时 {st['soon']}")
    top = sorted([t for t in tickets if t["prio"] == "P1" or t["state"] in ("已过期", "即将超时")],
                 key=lambda t: (PRIO_ORDER.get(t["prio"], 9), t["due"] or datetime(2100, 1, 1)))
    if top:
        rows = [[t["prio"], t["no"], t["cat"], t["cust"][:10], fmt_dt(t["due"]),
                 hrs(t["left"]), t["state"], t["assignee"]] for t in top[:10]]
        print_table(["优先级", "工单号", "类别", "客户", "SLA 届满", "剩余", "状态", "指派给"], rows)
        if len(top) > 10:
            print(f"  （还有 {len(top) - 10} 张，见「超时标记」）")
    else:
        print("  没有 P1，也没有超时的。")

    print(f"\n三、派单（{sum(gave.values())} 张已派，{st['wait']} 张待人工）")
    for s in sorted(staff, key=lambda s: (-load_[s["name"]], s["name"])):
        ts = [t for t in tickets if t["assignee"] == s["name"]]
        if not ts and s["shift"] == "休":
            continue
        mark = "（休班）" if s["shift"] == "休" else ""
        print(f"  {s['name']}{mark}：原在办 {s['wip']}，本批 {gave[s['name']]}，派后 {load_[s['name']]}"
              f"　P1 {sum(1 for t in ts if t['prio'] == 'P1')}"
              f"、P2 {sum(1 for t in ts if t['prio'] == 'P2')}"
              f"、P3 {sum(1 for t in ts if t['prio'] == 'P3')}")
    for key in ("待人工指派", "待人工分诊"):
        ts = [t for t in tickets if t["assignee"] == key]
        for t in ts:
            print(f"  {key}：{t['no']}　{t['reason']}")

    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条" + ("（先跑 check 看怎么改）" if bad else ""))
    print("\n已生成：")
    print(f"  {xls}")
    print("    3 张表：明细（分诊类别、依据、优先级、SLA 届满、指派和理由）、"
          "派单建议（按人分组，含派后负载）、超时标记")
    print(f"  {stat_xls}")
    print("    3 张表：按类别、按人员、按优先级")
    print(f"  {ics}")
    print(f"    {len(events)} 条日历：每张单 SLA 前 1 小时、届满各一条")
    print("\n派单只按表里的在办数排，实际派之前看一眼谁请假；SLA 改过之后重新跑一次。")
    return 0


def cmd_check(a):
    f, sheet, cols, tickets, staff, load_, gave, prob, now, staff_src = load(a)
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    info = [p for p in prob if p[0] == "·"]

    print(f"工单数据检查：{f.name}（工单表「{sheet}」）　{len(tickets)} 张工单　"
          f"人员 {len(staff)} 人　基准时间 {now.strftime('%Y-%m-%d %H:%M')}")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    for role in ("no", "submit", "sla"):
        if role not in cols:
            print(f"  ✘ 缺列：{ROLE_NAME[role]}")
    if not staff_src:
        print("  ✘ 没读到人员表（姓名、技能类别、在办数、班次）：派单做不了")
    print()

    def dump(items_, tag, head):
        if not items_:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items_)}）")
        for i, (lv, no, rn, what, fix) in enumerate(items_, 1):
            where = f"（第 {rn} 行）" if rn else ""
            print(f"  {i}. {no}{where}　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话分类、优先级和派单都会算歪")
    print()
    dump(warn, "⚠", "留意：能算，但结果可能不是你想要的")
    print()
    dump(info, "·", "看情况：自动判断的，扫一眼对不对")

    print(f"\n合计：{len(tickets)} 张工单、{len(staff)} 人，✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 dispatch；不然分诊和派单结果不可信。")
    else:
        print("✘ 没有；可以跑 dispatch 出派单表、分诊统计和提醒日历。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    now = base_now(a)

    def h(n):
        return (now + timedelta(hours=float(n))).replace(microsecond=0)

    # 工单号, 提交时间(相对小时), 类别, 标题, 描述, 客户, 等级, SLA 小时
    rows = [
        ("TK-1001", h(-26), "", "三层办公室无法上网", "今早开始连不上网，wifi 也搜不到，网页打不开，网速很慢", "华东物流", "A", 4),
        ("TK-1002", h(-10), "", "OA 系统登录不了", "输入密码后提示账号被锁定，无法登录，全组都进不去", "华东物流", "A", 8),
        ("TK-1003", h(-3), "", "打印机不出纸", "财务部打印机卡纸，换了纸还是不动，开机灯一直闪", "大华贸易", "B", 12),
        ("TK-1004", h(-50), "网络", "VPN 连不上", "在家办公连不上公司 VPN，一直提示超时", "中远建材", "B", 6),
        ("TK-1005", h(-20), "", "报销单一直显示待审核", "上个月的发票报销还没到账，请款流程卡住了", "大华贸易", "B", 24),
        ("TK-1006", h(-2), "", "电脑蓝屏重启", "一开机就蓝屏，重启三次都不行，硬盘灯不亮", "中远建材", "A", 6),
        ("TK-1007", h(-30), "", "申请开通邮箱", "新同事入职需要开通邮箱和系统账号权限", "华东物流", "C", 48),
        ("TK-1007", h(-30), "", "申请开通邮箱（重复录入）", "新同事入职需要开通邮箱和系统账号权限", "华东物流", "C", 48),
        ("TK-1008", h(-70), "", "考勤机黑屏打卡记录没了", "考勤机黑屏，打卡数据丢失，人事要的月度统计出不来", "中远建材", "A", 12),
        ("TK-1009", h(-1), "", "公司门户网站打不开", "全公司都打不开，好像是 DNS 出了问题，防火墙也报错", "新亚化工", "A", 4),
        ("TK-1010", h(-6), "", "招聘系统简历导出乱码", "导出的简历是乱码，换浏览器也一样，软件版本太旧", "新亚化工", "C", 72),
        ("TK-1011", h(-5), "", "工资条查询不出来", "人事系统里查工资条一直转圈，同事也这样", "大华贸易", "C", -4),
        ("TK-1012", h(-12), "", "公积金基数调整", "想确认下今年的公积金缴存基数什么时候调整", "中远建材", "C", 96),
        ("TK-1013", "昨天下午", "", "鼠标失灵", "无线鼠标不动了，换了电池也没用", "大华贸易", "C", 24),
        ("TK-1014", h(-8), "", "门禁卡刷不开", "新的门禁卡刷不开 3 楼的门", "新亚化工", "B", 8),
        ("TK-1015", h(-4), "", "想反馈一下食堂饭菜", "最近食堂菜品偏咸，希望改进，附上建议", "大华贸易", "VIP", 72),
        ("TK-1016", h(-15), "", "机房交换机告警", "机房交换机端口闪红灯，内网丢包严重，网络很慢", "新亚化工", "A", 6),
        ("TK-1017", h(-9), "", "离职交接账号权限回收", "同事离职了，账号和系统权限需要回收", "华东物流", "B", 24),
        ("TK-1018", h(-0.5), "", "整个财务部断网", "财务部全部断网，无法上网，紧急，影响月结", "大华贸易", "A", 1),
        ("TK-1019", h(-100), "", "ERP 服务器宕机", "ERP 系统宕机，业务全部停机，客户投诉", "中远建材", "A", 2),
        ("TK-1020", h(-40), "", "显示器闪屏", "显示器时不时闪一下，换了线也这样", "华东物流", "C", 48),
        ("TK-1021", h(-6), "", "希望能多给点培训", "想参加下个月的产品培训，问一下报名流程", "大华贸易", "C", 72),
        ("TK-1022", h(-3), "", "进不了办公楼", "刷不了卡，早上进不去", "恒顺食品", "C", 24),
    ]

    staff = [
        ("张磊", "网络;硬件", 3, "白"),
        ("李静", "账号;软件", 5, "白"),
        ("王强", "网络;账号", 1, "白"),
        ("赵敏", "软件;财务", 7, "夜"),
        ("陈晨", "财务;人事", 2, "白"),
        ("刘洋", "硬件;网络", 4, "休"),
        ("孙悦", "人事;软件", 0, "白"),
        ("周涛", "", 3, "白"),
        ("吴迪", "网络;账号", 2, "轮休"),
    ]

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "工单派单.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "工单派单.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "工单"
    ws["A1"] = "示例工单表（工单号、客户、时间都是编的，只用来试 check / dispatch）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["工单号", "提交时间", "类别", "标题", "描述", "客户", "客户等级", "SLA 小时"]
    for j, hh in enumerate(head, 1):
        c = ws.cell(2, j, hh)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(rows, 3):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 2 and not isinstance(v, str):
                c.number_format = "yyyy-mm-dd hh:mm"
    for j, w in enumerate([12, 17, 9, 24, 44, 12, 10, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"

    ws2 = wb.create_sheet("人员")
    for j, hh in enumerate(["姓名", "技能类别", "在办数", "班次"], 1):
        c = ws2.cell(1, j, hh)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(staff, 2):
        for j, v in enumerate(r, 1):
            ws2.cell(i, j, v)
    for j, w in enumerate([10, 20, 10, 8], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))

    print(f"已存：{out}（两张表：工单、人员）")
    print(f"这份示例有 {len(rows)} 行工单、{len(staff)} 个人，故意留了 6 处问题，用来试 check 能不能找出来：")
    print("  1. TK-1013：提交时间写成「昨天下午」，认不出")
    print("  2. TK-1011：SLA 填 -4，不是正数")
    print("  3. TK-1015：客户等级写「VIP」，认不出（按 B 算优先级）")
    print("  4. TK-1007 出现两次（工单号重复，第二条描述里写了「重复录入」）")
    print("  5. 人员周涛：技能类别空着，永远不会被派单")
    print("  6. 人员吴迪：班次写「轮休」，认不出（按在岗算）")
    print("  另：TK-1022 关键词没命中、恒顺食品也没有历史工单，会标「待人工分诊」；")
    print("      TK-1015 分到「其他」，而人员表里没人会「其他」，会标「待人工指派」。")
    print("\n接着跑：check 工单派单.xlsx　和　dispatch 工单派单.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读工单表、能写派单表和分诊统计")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("日历 .ics 是手写的，只用标准库，不需要额外装包；本技能不需要 Word。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="td.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("dispatch", help="分诊、算优先级、派单，出派单表、分诊统计和 SLA 提醒")
    c.add_argument("file")
    c.add_argument("--staff", help="单独的人员表文件（姓名、技能类别、在办数、班次）")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--now", help="按哪个时间算（默认现在），试数据时用，写 2026-12-04 09:00")
    c = s.add_parser("check", help="查工单表：工单号重复、SLA、时间、等级、人员技能、班次")
    c.add_argument("file")
    c.add_argument("--staff", help="单独的人员表文件")
    c.add_argument("--sheet")
    c.add_argument("--now", help="按哪个时间算（默认现在）")
    c = s.add_parser("sample", help="造一份 23 行工单 + 9 人的示例表，故意留 6 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--now", help="示例数据按哪个时间往前推（默认现在）")
    return hk.run(p, {"dispatch": cmd_dispatch, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
