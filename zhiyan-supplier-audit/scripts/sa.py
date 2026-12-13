"""供应商现场审核：读审核评分表（条款编号、条款、类别、满分、得分、证据、不符合描述），
算条款和类别得分率、总分与等级，把不符合项按严重程度分级，跟踪整改期限和关闭状态，
出审核报告 Word、评分 Excel 和整改台账 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

DISCLAIM = ("审核结论只按评分表和整改计划里的记录算：分数、等级、严重程度和逾期天数都以表为准，"
            "现场事实和整改是否真正关闭要审核员复核；涉及暂停供货、索赔、解除合作的，"
            "先走公司的供应商管理制度和合同约定。")

DEFAULT_GRADES = "A=90,B=80,C=70"
DUE_SOON = 7          # 整改期限前多少天算「即将到期」

ALIASES = {
    "no": ("条款编号", "条款号", "条款编码", "检查项编号", "编号", "项次", "序号"),
    "clause": ("条款", "条款内容", "检查项", "检查内容", "审核项", "审核内容", "检查条款",
               "检查要求", "要求", "项目"),
    "category": ("类别", "分类", "条款类别", "审核类别", "模块", "审核模块", "要素", "章节", "方面"),
    "maxscore": ("满分", "标准分", "标准分值", "分值", "应得分", "标准得分", "单项分值"),
    "score": ("得分", "实得分", "实际得分", "评得分", "实际分", "评分"),
    "evidence": ("证据", "审核发现", "现场证据", "证据记录", "观察记录", "取证", "事实"),
    "nc": ("不符合描述", "不符合项", "不符合", "问题描述", "问题点", "缺陷描述",
           "不符合事实", "不符合说明", "问题"),
    "severity": ("严重程度", "不符合等级", "严重性", "级别", "等级", "判定"),
}

PLAN_ALIASES = {
    "pno": ("条款编号", "条款号", "编号", "序号"),
    "pnc": ("不符合项", "不符合描述", "问题", "问题描述", "不符合", "整改项", "缺陷"),
    "action": ("整改措施", "纠正措施", "整改方案", "处理措施", "措施", "纠正"),
    "owner": ("责任人", "负责人", "整改责任人", "责任部门", "担当", "部门"),
    "due": ("整改期限", "完成期限", "期限", "截止日期", "计划完成日期", "要求完成日期", "完成日期"),
    "status": ("整改状态", "关闭状态", "状态", "完成情况", "是否关闭", "进展情况"),
}

ROLE_ORDER = ["no", "clause", "category", "maxscore", "score", "evidence", "nc", "severity"]
PLAN_ORDER = ["pno", "pnc", "action", "owner", "due", "status"]

ROLE_NAME = {
    "no": "条款编号", "clause": "条款", "category": "类别", "maxscore": "满分",
    "score": "得分", "evidence": "证据", "nc": "不符合描述", "severity": "严重程度",
}

PLAN_NAME = {"pno": "条款编号", "pnc": "不符合项", "action": "整改措施",
             "owner": "责任人", "due": "期限", "status": "状态"}

# 常见的审核类别：表里怎么写都能归到这几类；归不进去的按原文统计，check 会提醒
CATEGORIES = {
    "质量": ("质量", "品质", "产品质量", "质量控制", "质量保证", "质量体系", "qa", "qc", "检验"),
    "交付": ("交付", "交期", "供货", "供应链", "物流", "准时交付", "交付能力", "订单履行"),
    "技术": ("技术", "研发", "工艺", "技术能力", "工程能力", "工程", "设计"),
    "生产": ("生产", "制造", "产能", "设备", "现场", "5s", "车间", "环境", "工装"),
    "体系": ("体系", "管理", "体系管理", "质量管理体系", "文件", "制度", "组织", "人力资源", "培训"),
    "成本": ("成本", "价格", "商务", "报价", "成本控制", "采购"),
    "服务": ("服务", "售后", "响应", "客户服务", "客诉"),
    "安全环保": ("安全", "环保", "ehs", "安全环保", "职业健康", "消防", "环境管理"),
}

SEVERE_WORDS = ("严重", "重大", "系统性", "缺失", "缺记录", "未建立", "无记录", "未记录",
                "无证", "未检验", "未校准", "未按", "未执行", "未落实", "造假", "虚假", "篡改",
                "混料", "污染", "召回", "违法", "违规", "不合格品流入", "安全事故", "失效",
                "超期", "过期", "堵塞")
OBSERVE_WORDS = ("建议", "观察", "改进", "优化", "可完善", "待完善", "轻微", "不规范",
                 "不完整", "标识不清", "口头", "个别", "偶尔")

CLOSED_WORDS = ("已关闭", "关闭", "已完成", "完成", "已整改", "整改完成", "已验证", "验证通过",
                "结案", "是", "y", "yes", "closed")
OPEN_WORDS = ("未关闭", "未完成", "进行中", "整改中", "待整改", "计划中", "未整改", "否",
              "n", "no", "open", "跟进中")

TOTAL_WORDS = ("合计", "小计", "总计", "总分", "总得分", "合计得分", "总计得分")
GRADE_WORDS = {
    0: "体系运行有效，具备持续稳定供货能力，可维持现有合作并适当扩大份额。",
    1: "基本符合要求，但仍有需要改进的环节：建议 30 天内完成整改并提交佐证，整改期间正常合作、加严来料检验。",
    2: "存在明显薄弱环节：建议限期 60 天整改并安排复审，整改期间控制新单量、加严来料和成品检验。",
    3: "不符合要求：建议暂停新订单并限期整改，复审通过前不安排批量供货。",
}
GRADE_COLOR = {0: (30, 123, 52), 1: (31, 95, 168), 2: (178, 106, 0), 3: (180, 35, 24)}


# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers, aliases=None, order=None):
    """先按别名优先级精确匹配，再按最长别名做包含匹配，避免「得分率」抢走「得分」"""
    aliases = aliases or ALIASES
    order = order or ROLE_ORDER
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in order:
        for a in aliases[role]:
            hit = False
            for i, h in enumerate(hs):
                if i in used or not h:
                    continue
                if h == norm(a):
                    found[role] = i
                    used.add(i)
                    hit = True
                    break
            if hit:
                break
    cand = []
    for ri, role in enumerate(order):
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if role == "score" and ("率" in h or "%" in h):
                continue
            if role == "maxscore" and ("率" in h or "%" in h):
                continue
            hit = [a for a in aliases[role] if norm(a) and norm(a) in h]
            if hit:
                cand.append((-max(len(norm(a)) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def find_header(rows, aliases, order, kind):
    best = (-1e9, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        if kind == "score":
            if not ({"clause", "score", "maxscore"} <= set(cols)):
                continue
            sc = (3 if "clause" in cols else 0) + (3 if "score" in cols else 0) \
                + (2 if "maxscore" in cols else 0) + (2 if "category" in cols else 0) \
                + (1 if "no" in cols else 0) + (1 if "nc" in cols else 0)
        else:
            if not ("pnc" in cols and ("action" in cols or "due" in cols)):
                continue
            sc = (3 if "pnc" in cols else 0) + (3 if "action" in cols else 0) \
                + (2 if "due" in cols else 0) + (1 if "owner" in cols else 0) \
                + (1 if "status" in cols else 0)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def read_sheets(f):
    suffix = f.suffix.lower()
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
            if len(rows) > 5000:
                rows = rows[:5000]
            out.append((name, rows))
        return out
    finally:
        wb.close()


# ---------- 日期和数字 ----------

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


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
    s = str(v).strip().replace("　", " ")
    if not s:
        return None
    m = DATE_RE.search(s)
    if not m:
        return None
    try:
        if m.group("y4"):
            return date(int(m.group("y4")), int(m.group("m4")), int(m.group("d4")))
        if m.group("y8"):
            return date(int(m.group("y8")), int(m.group("m8")), int(m.group("d8")))
    except ValueError:
        return None
    return None


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "")
    s = s.replace("（", "(").replace("）", ")").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    s = s.replace("分", "").replace("％", "%")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*%?", s)
    if not m:
        return None
    x = float(m.group(1))
    return -x if neg else x


def fmt_d(d):
    return "" if d is None else d.isoformat()


def num(x):
    if x is None:
        return ""
    return f"{x:g}" if isinstance(x, float) else str(x)


def pct(x):
    return "—" if x is None else f"{x * 100:.1f}%"


# ---------- 规则 ----------

def canon_cat(s):
    raw = str(s or "").strip()
    key = re.sub(r"[\s　]+", "", raw).lower()
    if not key:
        return "", False
    for canon, aliases in CATEGORIES.items():
        if key == canon.lower() or key in [a.lower() for a in aliases]:
            return canon, True
    for canon, aliases in CATEGORIES.items():
        for a in aliases:
            if len(a) >= 2 and a.lower() in key:
                return canon, True
    return raw, False


def severity_of(text, explicit=None):
    raw = str(explicit or "").strip()
    if raw:
        k = re.sub(r"[\s　]+", "", raw)
        if any(w in k for w in ("严重", "重大", "关键", "主要", "红线")):
            return "严重", True
        if any(w in k for w in ("观察", "轻微", "建议", "提示", "改进")):
            return "观察", True
        if any(w in k for w in ("一般", "次要", "普通")):
            return "一般", True
    t = str(text or "")
    if any(w in t for w in SEVERE_WORDS):
        return "严重", bool(raw)
    if any(w in t for w in OBSERVE_WORDS):
        return "观察", bool(raw)
    return "一般", bool(raw)


def status_of(v):
    raw = str(v or "").strip()
    if not raw:
        return "未关闭", False
    k = re.sub(r"[\s　]+", "", raw).lower()
    if k in CLOSED_WORDS:
        return "已关闭", True
    if k in OPEN_WORDS:
        return "未关闭", True
    if any(w in k for w in ("未", "进行", "整改中", "待", "计划", "跟进", "部分")):
        return "未关闭", True
    if any(w in k for w in ("已关闭", "已完成", "已整改", "完成", "关闭", "结案", "通过")):
        return "已关闭", True
    return "未关闭", False


def parse_grades(s):
    """A=90,B=80,C=70 → [(A,90),(B,80),(C,70),(D,0)]"""
    pairs = []
    for part in re.split(r"[,，;；]", str(s or "")):
        part = part.strip()
        if not part:
            continue
        m = re.fullmatch(r"([^=＝]+)[=＝]\s*(-?\d+(?:\.\d+)?)", part)
        if not m:
            raise hk.UserError(f"--grades 写法不对：{part}；照 A=90,B=80,C=70 这样写")
        pairs.append((m.group(1).strip(), float(m.group(2))))
    if len(pairs) not in (3, 4):
        raise hk.UserError("--grades 要给 3 档或 4 档，例如 A=90,B=80,C=70（第四档默认 D<70）")
    pairs.sort(key=lambda x: -x[1])
    for i in range(1, len(pairs)):
        if pairs[i][1] >= pairs[i - 1][1]:
            raise hk.UserError("--grades 里各档的分数不能相同")
    if len(pairs) == 3:
        used = {p[0] for p in pairs}
        last = next((x for x in "DCBA" if x not in used), "D")
        pairs.append((last, 0.0))
    return pairs


def grade_of(rate, grades):
    """rate 是百分比（85.0）"""
    for i, (label, th) in enumerate(grades):
        if rate >= th:
            return label, i
    return grades[-1][0], len(grades) - 1


# ---------- 解析 ----------

def scan_meta(rows, hrow):
    meta = {}
    lines = []
    for r in rows[:hrow]:
        cells = [str(v).strip() for v in r if str(v or "").strip()]
        if cells:
            lines.append(" ".join(cells))
    text = " ".join(lines)
    pats = {
        "supplier": r"供应商(?:名称)?\s*[:：]\s*([^\s　|｜]+)",
        "auditor": r"审核(?:人|员)\s*[:：]\s*([^\s　|｜]+)",
        "adate": r"审核日期\s*[:：]\s*(\d{4}\s*[-/.年]\s*\d{1,2}\s*[-/.月]\s*\d{1,2}\s*日?)",
    }
    for k, p in pats.items():
        m = re.search(p, text)
        if m:
            meta[k] = m.group(1).strip()
    return meta


def parse_score_rows(rows, hrow, cols, pcols):
    out, total = [], None
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role, cols_=cols):
            j = cols_.get(role)
            return row[j] if j is not None and j < len(row) else None

        texts = [str(v if v is not None else "").strip() for v in row]
        if not any(texts):
            continue
        no = str(g("no") or "").strip()
        clause = str(g("clause") or "").strip()
        key = re.sub(r"[\s　]+", "", clause or no)
        if key in TOTAL_WORDS or key.startswith("合计"):
            total = {"row": i + 1, "clause": clause or no,
                     "score": to_num(g("score")), "max": to_num(g("maxscore")),
                     "raw_score": g("score"), "raw_max": g("maxscore")}
            continue
        if not clause and not no and to_num(g("score")) is None and to_num(g("maxscore")) is None:
            continue
        rec = {"row": i + 1, "no": no, "clause": clause,
               "cat_raw": str(g("category") or "").strip(),
               "max": to_num(g("maxscore")), "score": to_num(g("score")),
               "evidence": str(g("evidence") or "").strip(),
               "nc": str(g("nc") or "").strip(),
               "sev_raw": str(g("severity") or "").strip(), "bad": []}
        for role, field in (("maxscore", "max"), ("score", "score")):
            raw = g(role)
            if str(raw if raw is not None else "").strip() and rec[field] is None:
                rec["bad"].append((field, str(raw).strip()))
        if rec["max"] is None and str(g("maxscore") or "").strip() == "":
            rec["bad"].append(("max", "空"))
        if rec["score"] is None and str(g("score") or "").strip() == "":
            rec["bad"].append(("score", "空"))
        cat, known = canon_cat(rec["cat_raw"])
        rec["cat"], rec["cat_known"] = cat, known
        rec["sev"], rec["sev_explicit"] = severity_of(rec["nc"], rec["sev_raw"])
        # 同一张表里带的整改列
        rec["action"] = str(g("action", pcols) or "").strip()
        rec["owner"] = str(g("owner", pcols) or "").strip()
        rec["due_raw"] = g("due", pcols)
        rec["due"] = parse_date(rec["due_raw"])
        rec["status_raw"] = g("status", pcols)
        rec["status"], rec["status_known"] = status_of(rec["status_raw"])
        rec["plan_row"] = i + 1 if rec["action"] or rec["due"] or rec["owner"] else None
        out.append(rec)
    return out, total


def parse_plan_rows(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        text = str(g("pnc") or "").strip()
        action = str(g("action") or "").strip()
        owner = str(g("owner") or "").strip()
        due_raw = g("due")
        status_raw = g("status")
        if not text and not action and not owner and not str(due_raw or "").strip():
            continue
        out.append({"row": i + 1, "no": str(g("pno") or "").strip(), "nc": text,
                    "action": action, "owner": owner, "due_raw": due_raw,
                    "due": parse_date(due_raw), "due_bad": bool(str(due_raw or "").strip())
                    and parse_date(due_raw) is None,
                    "status_raw": status_raw, "status": status_of(status_raw)[0],
                    "status_known": status_of(status_raw)[1]})
    return out


def norm_text(s):
    return re.sub(r"[\s　，。、；：,.;:（）()\-—/／|｜]+", "", str(s or "")).lower()


def match_plans(clauses, plans):
    for p in plans:
        p["_used"] = False
    for c in clauses:
        if not c["nc"]:
            continue
        hit = None
        cn = norm_text(c["nc"])
        for p in plans:
            if p["_used"] or not p["nc"]:
                continue
            if p["no"] and c["no"] and norm(p["no"]) == norm(c["no"]):
                hit = p
                break
        if hit is None:
            for p in plans:
                if p["_used"] or not p["nc"]:
                    continue
                if norm_text(p["nc"]) == cn:
                    hit = p
                    break
        if hit is None:
            for p in plans:
                if p["_used"] or not p["nc"]:
                    continue
                pn = norm_text(p["nc"])
                if len(pn) >= 6 and cn and (pn in cn or cn in pn):
                    hit = p
                    break
        if hit is None:
            continue
        hit["_used"] = True
        c["plan_row"] = hit["row"]
        for k in ("action", "owner", "due", "due_raw", "status", "status_raw", "status_known"):
            if k in ("due",) and hit.get("due") is None:
                continue
            if hit.get(k) not in (None, ""):
                c[k] = hit[k]


def enrich(c, today):
    c["rate"] = (c["score"] / c["max"]) if (c["score"] is not None and c["max"]) else None
    c["deduct"] = (c["max"] - c["score"]) if (c["score"] is not None and c["max"] is not None) else None
    c["is_nc"] = bool(c["nc"])
    c["closed"] = c["status"] == "已关闭"
    c["overdue"] = (c["due"] is not None and not c["closed"] and c["due"] < today)
    c["over_days"] = (today - c["due"]).days if c["overdue"] else None
    c["soon_days"] = ((c["due"] - today).days if (c["due"] is not None and not c["closed"]
                                                   and not c["overdue"]) else None)
    if not (c["action"] or c["owner"] or c["due"]):
        c["rect"] = "未安排整改"
    elif c["closed"]:
        c["rect"] = "已关闭"
    else:
        c["rect"] = "未关闭"
    if c["overdue"]:
        c["track"] = f"逾期 {c['over_days']} 天"
    elif c["soon_days"] is not None and c["soon_days"] <= DUE_SOON:
        c["track"] = f"{c['soon_days']} 天内到期"
    elif c["rect"] == "未关闭" and c["due"] is None:
        c["track"] = "没定期限"
    else:
        c["track"] = ""
    return c


def aggregate(clauses, grades):
    total_score = sum(c["score"] or 0 for c in clauses)
    total_max = sum(c["max"] or 0 for c in clauses)
    rate = (total_score / total_max * 100) if total_max else 0.0
    label, idx = grade_of(rate, grades)
    cats = {}
    for c in clauses:
        k = c["cat"] or "（没写类别）"
        d = cats.setdefault(k, {"cat": k, "n": 0, "max": 0.0, "score": 0.0, "known": c["cat_known"],
                                "nc": 0, "sev": {"严重": 0, "一般": 0, "观察": 0}})
        d["n"] += 1
        d["max"] += c["max"] or 0
        d["score"] += c["score"] or 0
        if c["is_nc"]:
            d["nc"] += 1
            d["sev"][c["sev"]] += 1
    for d in cats.values():
        d["rate"] = (d["score"] / d["max"]) if d["max"] else None
        d["grade"] = grade_of((d["rate"] or 0) * 100, grades)[0] if d["rate"] is not None else "—"
    order = sorted(cats.values(), key=lambda x: (x["rate"] if x["rate"] is not None else 9, x["cat"]))
    for i, d in enumerate(order, 1):
        d["rank"] = i
    return {"score": total_score, "max": total_max, "rate": rate, "grade": label,
            "grade_idx": idx, "cats": order, "n": len(clauses),
            "nc": sum(1 for c in clauses if c["is_nc"]),
            "sev": {k: sum(1 for c in clauses if c["is_nc"] and c["sev"] == k)
                    for k in ("严重", "一般", "观察")},
            "closed": sum(1 for c in clauses if c["is_nc"] and c["rect"] == "已关闭"),
            "overdue": sum(1 for c in clauses if c["is_nc"] and c["overdue"]),
            "open": sum(1 for c in clauses if c["is_nc"] and c["rect"] == "未关闭"),
            "noplan": sum(1 for c in clauses if c["is_nc"] and c["rect"] == "未安排整改")}


def validate(clauses, total, plans, agg):
    prob = []

    def add(lv, c, what, fix):
        label = c["no"] or c["clause"] or "（没写条款）"
        prob.append((lv, label, c["row"], what, fix))

    seen_no = {}
    for c in clauses:
        if c["no"]:
            seen_no.setdefault(norm(c["no"]), []).append(c)

    for c in clauses:
        for field, raw in c["bad"]:
            label = "满分" if field == "max" else "得分（总分）"
            if raw == "空":
                add("✘", c, f"{label}空着", "每条都要有满分和得分；没有得分的先按 0 填，别留空，"
                                            "不然总分和得分率都算不出来")
            else:
                add("✘", c, f"「{label}」不是数字：{raw}", "只填数字，不要写「分」「/10」；没有的填 0")
        if not c["clause"]:
            add("✘", c, "条款空着", "补上条款内容；条款是合并单元格的，每一行都要写全")
        if c["max"] is not None and c["max"] <= 0:
            add("✘", c, f"满分是 {num(c['max'])}，不是正数", "满分必须大于 0；不参与评分的条款删掉或改成观察项")
        if c["max"] is not None and c["score"] is not None and c["score"] > c["max"]:
            add("✘", c, f"得分 {num(c['score'])} 超过满分 {num(c['max'])}",
                "得分不能高于满分：核对是不是满分写小了、或者把加分项写进了得分；改对再算总分")
        if c["score"] is not None and c["score"] < 0:
            add("✘", c, f"得分是负数：{num(c['score'])}", "得分最低是 0；扣分写进不符合描述，不要写成负分")
        if c["no"] and len(seen_no.get(norm(c["no"]), [])) > 1:
            rows = "、".join(str(x["row"]) for x in seen_no[norm(c["no"])])
            add("✘", c, f"条款编号「{c['no']}」重复（第 {rows} 行）",
                "一条条款一个编号：重复的合并成一条，或者把后一条改成新编号；重复会让类别得分重复计算")
        if not c["cat_raw"]:
            add("⚠", c, "类别空着", "补上类别（如 质量、交付、技术、生产、体系、成本、服务、安全环保），"
                                   "类别得分率才有意义")
        elif not c["cat_known"]:
            add("⚠", c, f"类别「{c['cat_raw']}」认不出，按原文单独统计",
                "常见类别是 质量、交付、技术、生产、体系、成本、服务、安全环保；"
                "确实要自定义就保留，check 只是提醒，不影响总分")
        if not c["is_nc"] and c["deduct"] and c["deduct"] > 0:
            add("⚠", c, f"扣了 {num(c['deduct'])} 分，但没写不符合描述",
                "扣分要写清不符合的事实，整改台账才能排整改；确实不扣分的把得分补满")
        if c["is_nc"] and c["score"] is not None and c["max"] is not None and c["score"] >= c["max"]:
            add("⚠", c, "有不符合描述，却得了满分", "确认是「观察项、不扣分」还是得分写错了；不扣分的在描述里注明")
        if c["sev_raw"] and not c["sev_explicit"]:
            add("⚠", c, f"严重程度「{c['sev_raw']}」认不出", "只能写 严重 / 一般 / 观察；"
                                                             "留空就按描述里的关键词判断")

    if total is not None:
        if total["score"] is None:
            add("✘", {"no": "", "clause": total["clause"], "row": total["row"]},
                "合计行的总分为空", "合计行要写总分；不想写就删掉这一行，脚本会自己加总")
        elif agg["max"] and abs(total["score"] - agg["score"]) > 0.01:
            add("⚠", {"no": "", "clause": total["clause"], "row": total["row"]},
                f"表里总分 {num(total['score'])}，按条款加总是 {num(agg['score'])}",
                "两个数对不上：多半是漏了条款、得分写错或合计行没跟着改；以逐条重算为准")
        if total["max"] is not None and agg["max"] and abs(total["max"] - agg["max"]) > 0.01:
            add("⚠", {"no": "", "clause": total["clause"], "row": total["row"]},
                f"表里满分合计 {num(total['max'])}，按条款加总是 {num(agg['max'])}",
                "核对是不是漏了条款，或者满分列被合计过两次")

    for p in plans:
        if not p["_used"]:
            add("⚠", {"no": p["no"], "clause": p["nc"] or "（没写不符合项）", "row": p["row"]},
                "整改计划里的这一项，在评分表里找不到对应的不符合描述",
                "把不符合项的描述抄成和评分表一致，或者在计划里补上条款编号")
        if not str(p["due_raw"] or "").strip():
            add("⚠", {"no": p["no"], "clause": p["nc"], "row": p["row"]},
                "整改计划没写期限", "补上期限（2026-12-31 这样），才能算逾期和即将到期")
        if p["due_bad"]:
            add("⚠", {"no": p["no"], "clause": p["nc"], "row": p["row"]},
                f"整改期限认不出：{p['due_raw']}", "改成 2026-12-31 这样；Excel 日期格式也认")
        if not p["owner"]:
            add("⚠", {"no": p["no"], "clause": p["nc"], "row": p["row"]},
                "整改计划没写责任人", "补上责任人，逾期时才知道找谁")
        if p["status_raw"] not in (None, "") and not p["status_known"]:
            add("⚠", {"no": p["no"], "clause": p["nc"], "row": p["row"]},
                f"整改状态「{p['status_raw']}」认不出，按未关闭算",
                "写 已关闭 / 未关闭 / 进行中；关闭的要能拿出整改证据")

    if plans or any(c["rect"] != "未安排整改" for c in clauses):
        for c in clauses:
            if c["is_nc"] and c["rect"] == "未安排整改":
                add("⚠", c, "不符合项没有整改计划", "补一行整改计划：措施、责任人、期限；"
                                                "或者确认这项现场已整改、不需要跟踪")
    order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (order[p[0]], p[2]))
    return prob


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".xls")
    sheets = read_sheets(f)
    want = getattr(a, "sheet", None)
    best = None
    for name, rows in sheets:
        if want and name != want:
            continue
        hrow, cols = find_header(rows, ALIASES, ROLE_ORDER, "score")
        if hrow is None:
            continue
        sc = len(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    if best is None:
        names = "、".join(n for n, _ in sheets)
        if want:
            raise hk.UserError(f"工作表「{want}」里没认出评分表表头：要有 条款、满分、得分 三列；"
                               f"这个文件里有：{names}")
        raise hk.UserError("没认出评分表：表头里要有 条款、满分、得分（最好还有 条款编号、类别）；"
                           f"这个文件里的工作表：{names}")
    _, sheet, rows, hrow, cols = best
    head = rows[hrow] or []
    pcols = detect_columns(head, PLAN_ALIASES, PLAN_ORDER)
    clauses, total = parse_score_rows(rows, hrow, cols, pcols)

    plans, plan_src = [], ""
    if getattr(a, "plan", None):
        pf = hk.need_file(a.plan, ".xlsx", ".xlsm", ".xls")
        got = False
        for name, prow in read_sheets(pf):
            ph, pc = find_header(prow, PLAN_ALIASES, PLAN_ORDER, "plan")
            if ph is not None:
                plans = parse_plan_rows(prow, ph, pc)
                plan_src = f"{pf.name} · {name}"
                got = True
                break
        if not got:
            raise hk.UserError("整改计划里没认出表头：要有 不符合项，以及 整改措施 / 期限 里的至少一列")
    else:
        for name, prow in sheets:
            if name == sheet:
                continue
            ph, pc = find_header(prow, PLAN_ALIASES, PLAN_ORDER, "plan")
            if ph is not None:
                plans = parse_plan_rows(prow, ph, pc)
                plan_src = f"{f.name} · {name}"
                break

    meta = scan_meta(rows, hrow)
    if getattr(a, "supplier", None):
        meta["supplier"] = a.supplier
    if getattr(a, "auditor", None):
        meta["auditor"] = a.auditor
    today = date.today()
    if getattr(a, "date", None):
        d = parse_date(a.date)
        if d is None:
            raise hk.UserError("--date 要写成 2026-12-05 这样")
        today = d
    elif meta.get("adate") and parse_date(meta["adate"]):
        today = parse_date(meta["adate"])
    if not clauses:
        raise hk.UserError("表头认出来了，但一条条款也没读到：检查是不是从表头下面就开始空着")
    grades = parse_grades(getattr(a, "grades", None) or DEFAULT_GRADES)
    match_plans(clauses, plans)
    clauses = [enrich(c, today) for c in clauses]
    agg = aggregate(clauses, grades)
    prob = validate(clauses, total, plans, agg)
    return {"file": f, "sheet": sheet, "cols": cols, "pcols": pcols, "clauses": clauses,
            "total": total, "plans": plans, "plan_src": plan_src, "meta": meta,
            "today": today, "grades": grades, "agg": agg, "prob": prob}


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,.]+%?", str(v))))
                       for i, v in enumerate(r)))


def grade_summary(agg):
    return (f"总分 {num(agg['score'])} / {num(agg['max'])}　得分率 {agg['rate']:.1f}%　"
            f"等级 {agg['grade']}")


# ---------- Excel ----------

def audit_xlsx(out, data):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    c = data["clauses"]
    agg, total, grades = data["agg"], data["total"], data["grades"]
    today = data["today"]
    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    grey = PatternFill("solid", fgColor="EDEDED")
    wb = Workbook()

    # 一、条款明细
    ws = wb.active
    ws.title = "条款明细"
    ws["A1"] = f"供应商现场审核评分表（{data['meta'].get('supplier') or '供应商未填'}，基准日 {today.isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        grade_summary(agg),
        f"条款 {agg['n']} 条，类别 {len(agg['cats'])} 个；不符合 {agg['nc']} 项"
        f"（严重 {agg['sev']['严重']}、一般 {agg['sev']['一般']}、观察 {agg['sev']['观察']}）",
        f"整改：已关闭 {agg['closed']}、未关闭 {agg['open']}、逾期 {agg['overdue']}、"
        f"未安排 {agg['noplan']}",
    ]
    if total and total.get("score") is not None:
        lines.append(f"表里合计行：总分 {num(total['score'])}、满分 {num(total.get('max'))}"
                     f"（逐条重算 {num(agg['score'])} / {num(agg['max'])}）")
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["序号", "条款编号", "条款", "类别", "类别原文", "满分", "得分", "得分率", "扣分",
            "证据", "不符合描述", "严重程度", "整改措施", "责任人", "期限", "状态", "跟踪"]
    for j, h in enumerate(head, 1):
        cell = ws.cell(hrow, j, h)
        cell.font = Font(bold=True)
        cell.fill = head_fill
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 3)
    for j, w in enumerate([5, 9, 34, 9, 11, 6, 6, 8, 6, 26, 40, 8, 30, 9, 11, 9, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    for r, x in enumerate(c, hrow + 1):
        vals = [r - hrow, x["no"], x["clause"], x["cat"], x["cat_raw"], x["max"], x["score"],
                x["rate"], x["deduct"], x["evidence"], x["nc"], x["sev"] if x["is_nc"] else "",
                x["action"], x["owner"], x["due"], x["rect"], x["track"]]
        for j, v in enumerate(vals, 1):
            cell = ws.cell(r, j, v)
            if j == 8 and x["rate"] is not None:
                cell.number_format = "0.0%"
            elif j in (6, 7, 9) and isinstance(v, (int, float)):
                cell.number_format = "0.0"
            elif j == 15 and x["due"] is not None:
                cell.number_format = "yyyy-mm-dd"
            if j in (1, 4, 6, 7, 8, 9, 12, 16):
                cell.alignment = Alignment(horizontal="center")
            if j in (3, 10, 11, 13, 17):
                cell.alignment = Alignment(wrap_text=True, vertical="top")
        if x["score"] is not None and x["max"] is not None and x["score"] < x["max"]:
            ws.cell(r, 7).fill = yellow
        if x["is_nc"]:
            if x["sev"] == "严重":
                ws.cell(r, 12).fill = red
            elif x["sev"] == "观察":
                ws.cell(r, 12).fill = grey
        if x["overdue"]:
            for j in (15, 16, 17):
                ws.cell(r, j).fill = red
        elif x["closed"] and x["is_nc"]:
            for j in (16, 17):
                ws.cell(r, j).fill = green

    # 二、类别汇总
    ws2 = wb.create_sheet("类别汇总")
    head = ["排名", "类别", "条款数", "满分", "得分", "得分率", "等级", "不符合",
            "严重", "一般", "观察", "评价"]
    for j, h in enumerate(head, 1):
        cell = ws2.cell(1, j, h)
        cell.font = Font(bold=True)
        cell.fill = head_fill
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    ws2.freeze_panes = "C2"
    for j, w in enumerate([6, 12, 8, 8, 8, 9, 6, 8, 6, 6, 6, 30], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    for r, d in enumerate(agg["cats"], 2):
        rate = d["rate"] or 0
        if rate >= 0.9:
            tip = "保持，作为标杆条款"
        elif rate >= 0.8:
            tip = "基本符合，整改不符合项"
        elif rate >= 0.7:
            tip = "需要改进，安排专项检查"
        else:
            tip = "薄弱，优先整改并复审"
        vals = [d["rank"], d["cat"], d["n"], d["max"], d["score"], d["rate"], d["grade"],
                d["nc"], d["sev"]["严重"], d["sev"]["一般"], d["sev"]["观察"], tip]
        for j, v in enumerate(vals, 1):
            cell = ws2.cell(r, j, v)
            if j == 6:
                cell.number_format = "0.0%"
            elif j in (4, 5):
                cell.number_format = "0.0"
            if j in (1, 3, 7, 8, 9, 10, 11):
                cell.alignment = Alignment(horizontal="center")
        if rate < 0.7:
            for j in (2, 6, 7):
                ws2.cell(r, j).fill = red
        elif rate < 0.8:
            for j in (2, 6, 7):
                ws2.cell(r, j).fill = yellow
    last = 2 + len(agg["cats"])
    ws2.cell(last, 2, "合计").font = Font(bold=True)
    ws2.cell(last, 3, agg["n"])
    ws2.cell(last, 4, agg["max"]).number_format = "0.0"
    ws2.cell(last, 5, agg["score"]).number_format = "0.0"
    ws2.cell(last, 6, agg["rate"] / 100).number_format = "0.0%"
    ws2.cell(last, 8, agg["nc"])
    for k, j in (("严重", 9), ("一般", 10), ("观察", 11)):
        ws2.cell(last, j, agg["sev"][k])
    for j in range(2, 12):
        ws2.cell(last, j).font = Font(bold=True)
        ws2.cell(last, j).fill = head_fill

    # 三、等级
    ws3 = wb.create_sheet("等级")
    ws3["A1"] = "等级判定"
    ws3["A1"].font = Font(bold=True, size=13)
    ws3["A2"] = "分数下限按总分得分率算；阈值可以用 --grades 改，例如 --grades A=95,B=85,C=75"
    ws3["A2"].alignment = Alignment(wrap_text=True)
    ws3.merge_cells("A2:E2")
    head = ["等级", "得分率下限", "含义", "本次结果", "说明"]
    for j, h in enumerate(head, 1):
        cell = ws3.cell(4, j, h)
        cell.font = Font(bold=True)
        cell.fill = head_fill
        cell.alignment = Alignment(horizontal="center")
    for j, w in enumerate([10, 14, 12, 16, 46], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    for r, (label, th) in enumerate(grades, 5):
        ws3.cell(r, 1, label).alignment = Alignment(horizontal="center")
        ws3.cell(r, 2, f"≥ {num(th)}%")
        ws3.cell(r, 3, GRADE_WORDS.get(r - 5, "")[:12])
        if label == agg["grade"]:
            ws3.cell(r, 4, "◀ 本次")
            ws3.cell(r, 4).font = Font(bold=True, color="C00000")
        ws3.cell(r, 5, GRADE_WORDS.get(r - 5, "")).alignment = Alignment(wrap_text=True)
    r = 5 + len(grades) + 1
    ws3.cell(r, 1, "本次结果").font = Font(bold=True)
    ws3.cell(r, 2, grade_summary(agg))
    ws3.cell(r, 2).font = Font(bold=True, size=12)
    r += 2
    ws3.cell(r, 1, "主要失分条款").font = Font(bold=True, size=12)
    r += 1
    head = ["排名", "条款编号", "条款", "类别", "扣分", "得分率", "不符合描述"]
    for j, h in enumerate(head, 1):
        cell = ws3.cell(r, j, h)
        cell.font = Font(bold=True)
        cell.fill = head_fill
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    for j, w in enumerate([6, 10, 36, 10, 7, 9, 52], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    loss = sorted([x for x in c if x["deduct"] and x["deduct"] > 0], key=lambda x: -x["deduct"])[:8]
    for k, x in enumerate(loss, r + 1):
        vals = [k - r, x["no"], x["clause"], x["cat"], x["deduct"], x["rate"], x["nc"]]
        for j, v in enumerate(vals, 1):
            cell = ws3.cell(k, j, v)
            if j == 6:
                cell.number_format = "0.0%"
            if j in (1, 2, 4, 5):
                cell.alignment = Alignment(horizontal="center")
            if j in (3, 7):
                cell.alignment = Alignment(wrap_text=True, vertical="top")
    wb.save(str(out))


def rect_xlsx(out, data):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    c = [x for x in data["clauses"] if x["is_nc"]]
    agg = data["agg"]
    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    wb = Workbook()
    ws = wb.active
    ws.title = "整改台账"
    ws["A1"] = f"整改台账（{data['meta'].get('supplier') or '供应商未填'}，基准日 {data['today'].isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"不符合项 {len(c)} 项：严重 {agg['sev']['严重']}、一般 {agg['sev']['一般']}、观察 {agg['sev']['观察']}",
        f"整改：已关闭 {agg['closed']}、未关闭 {agg['open']}、逾期 {agg['overdue']}、"
        f"未安排 {agg['noplan']}",
        "逾期和快到期按基准日算；关闭状态以表里的状态为准，关闭的要留整改证据。",
    ]
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["序号", "严重程度", "条款编号", "条款", "不符合描述", "证据", "整改措施", "责任人",
            "期限", "剩余天数", "状态", "是否逾期", "备注"]
    for j, h in enumerate(head, 1):
        cell = ws.cell(hrow, j, h)
        cell.font = Font(bold=True)
        cell.fill = head_fill
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 3)
    for j, w in enumerate([5, 8, 10, 30, 46, 24, 40, 9, 11, 8, 9, 13, 20], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    sev_order = {"严重": 0, "一般": 1, "观察": 2}
    rows = sorted(c, key=lambda x: (sev_order.get(x["sev"], 9), x["rect"] == "已关闭",
                                    x["due"] or date(2099, 1, 1)))
    for r, x in enumerate(rows, hrow + 1):
        note = []
        if x["rect"] == "未安排整改":
            note.append("补整改计划")
        if x["rect"] == "未关闭" and x["due"] is None:
            note.append("没定期限")
        if x["status_raw"] not in (None, "") and not x["status_known"]:
            note.append(f"状态原文：{x['status_raw']}")
        if x["due"] is None:
            left = ""
        elif x["closed"]:
            left = "—"
        else:
            left = (x["due"] - data["today"]).days
        vals = [r - hrow, x["sev"], x["no"], x["clause"], x["nc"], x["evidence"], x["action"],
                x["owner"], x["due"], left, x["rect"], x["track"], "；".join(note)]
        for j, v in enumerate(vals, 1):
            cell = ws.cell(r, j, v)
            if j == 9 and x["due"] is not None:
                cell.number_format = "yyyy-mm-dd"
            if j in (1, 2, 3, 9, 10, 11, 12):
                cell.alignment = Alignment(horizontal="center")
            if j in (4, 5, 6, 7, 13):
                cell.alignment = Alignment(wrap_text=True, vertical="top")
        if x["sev"] == "严重":
            ws.cell(r, 2).fill = red
        if x["closed"]:
            for j in (11, 12):
                ws.cell(r, j).fill = green
        elif x["overdue"]:
            for j in (9, 10, 12):
                ws.cell(r, j).fill = red
        elif x["soon_days"] is not None and x["soon_days"] <= DUE_SOON:
            for j in (9, 12):
                ws.cell(r, j).fill = yellow

    # 按责任人
    ws2 = wb.create_sheet("按责任人")
    head = ["责任人", "项数", "严重", "已关闭", "未关闭", "逾期", "最近期限"]
    for j, h in enumerate(head, 1):
        cell = ws2.cell(1, j, h)
        cell.font = Font(bold=True)
        cell.fill = head_fill
        cell.alignment = Alignment(horizontal="center")
    for j, w in enumerate([14, 7, 7, 8, 8, 7, 12], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    owners = {}
    for x in c:
        k = x["owner"] or "（未指定）"
        d = owners.setdefault(k, {"n": 0, "sev": 0, "closed": 0, "open": 0, "over": 0, "due": None})
        d["n"] += 1
        d["sev"] += 1 if x["sev"] == "严重" else 0
        d["closed"] += 1 if x["closed"] else 0
        d["open"] += 0 if x["closed"] else 1
        d["over"] += 1 if x["overdue"] else 0
        if x["due"] and (d["due"] is None or x["due"] < d["due"]):
            d["due"] = x["due"]
    for r, (name, d) in enumerate(sorted(owners.items(), key=lambda kv: (-kv[1]["over"], -kv[1]["n"])), 2):
        vals = [name, d["n"], d["sev"], d["closed"], d["open"], d["over"], d["due"]]
        for j, v in enumerate(vals, 1):
            cell = ws2.cell(r, j, v)
            if j == 7 and d["due"] is not None:
                cell.number_format = "yyyy-mm-dd"
            if j > 1:
                cell.alignment = Alignment(horizontal="center")
        if d["over"]:
            ws2.cell(r, 6).fill = red
    wb.save(str(out))


# ---------- Word ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.2)
        sec.left_margin = sec.right_margin = Cm(2.2)

    def run(self, p, text, size=11, font="宋体", bold=False, color=None):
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

    def p(self, text="", size=11, font="宋体", bold=False, center=False, before=0, after=2, color=None):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt
        q = self.d.add_paragraph()
        f = q.paragraph_format
        f.line_spacing = 1.38
        f.space_before, f.space_after = Pt(before), Pt(after)
        if center:
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            self.run(q, text, size, font, bold, color)
        return q

    def hint(self, text):
        return self.p(text, 9, color=(120, 120, 120))

    def h(self, text, size=13):
        q = self.p(text, size, "黑体", True, before=10, after=4)
        q.paragraph_format.keep_with_next = True
        return q

    def table(self, head, rows, widths, size=9):
        from docx.shared import Cm
        allr = ([head] if head else []) + rows
        t = self.d.add_table(rows=len(allr), cols=len(widths))
        t.style = "Table Grid"
        t.autofit = False
        for i, r in enumerate(allr):
            hd = bool(head) and i == 0
            for j, v in enumerate(r):
                c = t.cell(i, j)
                c.width = Cm(widths[j])
                c.paragraphs[0].text = ""
                self.run(c.paragraphs[0], v, size, "黑体" if hd else "宋体", hd)
        for j, w in enumerate(widths):
            t.columns[j].width = Cm(w)
        self.p(after=4)
        return t

    def save(self, out):
        self.d.save(str(out))


def report_docx(out, data):
    d = Doc()
    c = data["clauses"]
    agg, grades, today = data["agg"], data["grades"], data["today"]
    meta = data["meta"]
    supplier = meta.get("supplier") or "（供应商未填）"
    auditor = meta.get("auditor") or "（审核人未填）"
    gcolor = GRADE_COLOR.get(agg["grade_idx"], (60, 60, 60))
    ncs = [x for x in c if x["is_nc"]]
    sev_order = {"严重": 0, "一般": 1, "观察": 2}
    ncs.sort(key=lambda x: (sev_order.get(x["sev"], 9), x["row"]))
    weak = [x for x in agg["cats"] if (x["rate"] or 0) < 0.8][:3]

    # 封面
    d.p("供应商现场审核报告", 26, "黑体", True, center=True, before=70, after=8)
    d.p(supplier, 17, "黑体", center=True, after=6)
    d.p(f"审核日期：{today.isoformat()}　　审核人：{auditor}", 11, center=True, after=24)
    d.p(grade_summary(agg), 15, "黑体", True, center=True, color=gcolor, after=6)
    d.p(f"不符合项 {agg['nc']} 项（严重 {agg['sev']['严重']}、一般 {agg['sev']['一般']}、"
        f"观察 {agg['sev']['观察']}）", 11, center=True, after=30)
    d.p("本报告由评分表自动生成：分数、等级、严重程度和逾期天数都按表里的记录算，"
        "现场事实以审核员的原始记录和照片为准。", 9, center=True, color=(120, 120, 120))
    d.d.add_page_break()

    # 一、概况
    d.h("一、审核概况")
    d.p(f"· 供应商：{supplier}")
    d.p(f"· 审核日期：{today.isoformat()}　　审核人：{auditor}")
    d.p(f"· 数据来源：{data['file'].name}（工作表「{data['sheet']}」）"
        + (f"；整改计划：{data['plan_src']}" if data["plan_src"] else "；评分表里没有单独的整改计划"))
    d.p(f"· 条款 {agg['n']} 条，类别 {len(agg['cats'])} 个；满分 {num(agg['max'])}，"
        f"得分 {num(agg['score'])}，得分率 {agg['rate']:.1f}%，等级 {agg['grade']}。")
    d.p(f"· 不符合项 {agg['nc']} 项：严重 {agg['sev']['严重']}、一般 {agg['sev']['一般']}、"
        f"观察 {agg['sev']['观察']}。")
    d.p(f"· 整改：已关闭 {agg['closed']}、未关闭 {agg['open']}、逾期 {agg['overdue']}、"
        f"未安排整改 {agg['noplan']}。")
    if data["total"] and data["total"].get("score") is not None:
        d.p(f"· 表里合计行总分 {num(data['total']['score'])}，逐条加总 {num(agg['score'])}；"
            + ("两者一致。" if abs(data["total"]["score"] - agg["score"]) < 0.01
               else "两者不一致，报告以逐条加总为准。"))
    d.p(GRADE_WORDS.get(agg["grade_idx"], ""), 11, "黑体", True, before=4, after=4,
        color=gcolor)

    # 二、评分明细
    d.h("二、评分明细")
    rows = []
    for x in c:
        rows.append([x["no"] or "—", x["clause"], x["cat"] or "—", num(x["max"]),
                     num(x["score"]), pct(x["rate"]), x["nc"] or ""])
    d.table(["编号", "条款", "类别", "满分", "得分", "得分率", "不符合描述"], rows,
            [1.3, 5.8, 2.0, 1.2, 1.2, 1.5, 3.6], size=8.5)
    d.hint("得分率 = 得分 ÷ 满分；空着的不符合描述表示这一条没发现不符合项。"
           "证据和整改字段在评分 Excel 的「条款明细」页。")

    # 三、类别得分
    d.h("三、类别得分")
    rows = [[x["rank"], x["cat"], x["n"], num(x["max"]), num(x["score"]), pct(x["rate"]),
             x["grade"], f"{x['sev']['严重']}/{x['sev']['一般']}/{x['sev']['观察']}"]
            for x in agg["cats"]]
    d.table(["排名", "类别", "条款数", "满分", "得分", "得分率", "等级", "严重/一般/观察"], rows,
            [1.2, 3.6, 1.5, 1.5, 1.5, 1.8, 1.3, 4.2], size=9)
    if weak:
        names = "、".join(f"{x['cat']}（{pct(x['rate'])}）" for x in weak)
        d.p(f"得分率低于 80% 的类别：{names}。这些是这次审核的主要薄弱环节，整改和复审优先安排。", 10.5)
    else:
        d.p("各类别得分率都在 80% 以上，没有明显短板。", 10.5)

    # 四、不符合项
    d.h("四、不符合项")
    if ncs:
        rows = []
        for i, x in enumerate(ncs, 1):
            rows.append([i, x["sev"], x["no"] or "—", x["nc"],
                         x["action"] or "（未安排）", x["owner"] or "—",
                         fmt_d(x["due"]) or "—", x["rect"]])
        d.table(["#", "程度", "编号", "不符合描述", "整改措施", "责任人", "期限", "状态"], rows,
                [0.8, 1.2, 1.3, 5.0, 3.0, 1.4, 1.6, 1.5], size=8.5)
    else:
        d.p("这次审核没有记录不符合项。")
    if any(x["track"] for x in ncs):
        d.p("需要盯的整改：", 10.5, "黑体", True, before=4)
        for x in ncs:
            if x["track"]:
                d.p(f"· {x['no'] or '—'}　{x['track']}：{(x['nc'] or '')[:40]}", 9.5)

    # 五、整改跟踪
    d.h("五、整改跟踪")
    closed_rate = (agg["closed"] / agg["nc"] * 100) if agg["nc"] else 0
    d.p(f"关闭率 {closed_rate:.0f}%（{agg['closed']}/{agg['nc']}）；逾期 {agg['overdue']} 项；"
        f"未安排整改 {agg['noplan']} 项。")
    overdue = [x for x in ncs if x["overdue"]]
    if overdue:
        d.p("已逾期（按基准日）：", 10.5, "黑体", True, before=4)
        for x in overdue:
            d.p(f"· {x['no'] or '—'}　逾期 {x['over_days']} 天，责任人 {x['owner'] or '未指定'}："
                f"{x['nc'][:50]}", 9.5)
    soon = [x for x in ncs if x["soon_days"] is not None and x["soon_days"] <= DUE_SOON]
    if soon:
        d.p(f"{DUE_SOON} 天内到期的：" + "；".join(
            f"{x['no'] or '—'}（{x['soon_days']} 天）" for x in soon), 9.5, before=3)
    noplan = [x for x in ncs if x["rect"] == "未安排整改"]
    if noplan:
        d.p("没有整改计划的：" + "、".join(x["no"] or "—" for x in noplan)
            + "；补上措施、责任人和期限。", 9.5)

    # 六、结论与建议
    d.h("六、结论与建议")
    d.p(f"本次审核总分 {num(agg['score'])}（满分 {num(agg['max'])}，得分率 {agg['rate']:.1f}%），"
        f"等级 {agg['grade']}。{GRADE_WORDS.get(agg['grade_idx'], '')}", 11, after=4)
    acts = []
    if agg["sev"]["严重"]:
        acts.append(f"先处理 {agg['sev']['严重']} 项严重不符合：立即隔离或停线，24 小时内给出临时措施，"
                    "7 天内提交纠正措施和证据。")
    if weak:
        acts.append("薄弱类别优先整改：" + "、".join(x["cat"] for x in weak)
                    + "，每类指定一名负责人，整改后安排专项复审。")
    if overdue:
        acts.append(f"{len(overdue)} 项整改已逾期：让责任人当天说明原因，重新定可执行的期限，"
                    "逾期未关闭的按供应商管理制度升级处理。")
    if noplan:
        acts.append(f"{len(noplan)} 项不符合还没有整改计划：补措施、责任人、期限，进整改台账跟踪。")
    if agg["noplan"] == 0 and agg["overdue"] == 0 and agg["sev"]["严重"] == 0:
        acts.append("不符合项都已安排整改且没有逾期：按期限复核关闭证据，下一周期做一次常规复审。")
    acts.append("整改关闭要有证据：照片、记录、检验报告或现场复核签字，只有口头说改完的不算关闭。")
    for i, t in enumerate(acts, 1):
        d.p(f"{i}. {t}", 11, after=3)

    # 七、口径
    d.h("七、口径和没算的")
    for t in [
        f"统计基准日 {today.isoformat()}；逾期 = 期限早于基准日且状态不是已关闭。",
        "条款得分率 = 得分 ÷ 满分；总分 = 各条款得分之和；总分得分率 = 总分 ÷ 满分合计。",
        "等级按总分得分率判：" + "、".join(f"{lab} ≥ {num(th)}%" for lab, th in grades)
        + "；阈值可以用 --grades 改。",
        "严重程度：表里填了「严重程度」就按表里的；没填的按不符合描述里的关键词判断"
        "（缺失、未按、混料、污染、召回、安全、超期等算严重；建议、观察、标识不清等算观察；其余算一般）。",
        "整改关闭状态以表里的状态为准：已关闭/完成/已整改算关闭；进行中、待整改、未关闭算未关闭；"
        "状态空着按未关闭算。",
        "整改期限前 7 天算「即将到期」；没有期限的单独列出来，不按逾期算。",
        "不算的：整改有效性验证、供应商分级和订单分配、索赔金额、复审费用；这些要结合现场复核和合同约定。",
    ]:
        d.p("· " + t)
    d.p()
    d.hint(DISCLAIM)
    d.save(out)


# ---------- 命令 ----------

def cmd_audit(a):
    data = load(a)
    agg = data["agg"]
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "评分表.xlsx")
    rect = hk.new_path(out_dir / "整改台账.xlsx")
    doc = hk.new_path(out_dir / "审核报告.docx")

    audit_xlsx(xls, data)
    rect_xlsx(rect, data)
    report_docx(doc, data)

    c = data["clauses"]
    print(f"读表：{data['file'].name}（工作表「{data['sheet']}」）　{c[0]['row']} 行起　"
          f"{len(c)} 条条款 / {len(agg['cats'])} 个类别")
    print("供应商：" + (data["meta"].get("supplier") or "（没写，用 --supplier 指定）")
          + "　审核日期：" + data["today"].isoformat()
          + "　审核人：" + (data["meta"].get("auditor") or "（没写）"))
    emb = {k: v for k, v in data["pcols"].items() if k in ("action", "owner", "due", "status")}
    print("认出 " + str(len(data["cols"])) + " 列：" + "、".join(
        ROLE_NAME[r] for r in ROLE_ORDER if r in data["cols"])
        + ("；评分表里带的整改列：" + "、".join(PLAN_NAME[r] for r in ("action", "owner", "due", "status")
                                       if r in emb) if emb else "")
        + (f"；另读整改计划：{data['plan_src']}" if data["plan_src"] else ""))
    print("\n" + grade_summary(agg))

    print("\n一、类别得分（从低到高）")
    print_table(["类别", "条款", "满分", "得分", "得分率", "等级", "不符合"],
                [[x["cat"], x["n"], num(x["max"]), num(x["score"]), pct(x["rate"]),
                  x["grade"], x["nc"]] for x in agg["cats"]])

    ncs = sorted([x for x in c if x["is_nc"]],
                 key=lambda x: ({"严重": 0, "一般": 1, "观察": 2}.get(x["sev"], 9), x["row"]))
    print(f"\n二、不符合项（严重 {agg['sev']['严重']}、一般 {agg['sev']['一般']}、"
          f"观察 {agg['sev']['观察']}）")
    if ncs:
        print_table(["程度", "编号", "不符合描述", "责任人", "期限", "状态", "跟踪"],
                    [[x["sev"], x["no"] or "—", (x["nc"][:34] + ("…" if len(x["nc"]) > 34 else "")),
                      x["owner"] or "—", fmt_d(x["due"]) or "—", x["rect"], x["track"]]
                     for x in ncs])
    else:
        print("  没有记录不符合项。")

    print(f"\n三、整改：已关闭 {agg['closed']}、未关闭 {agg['open']}、逾期 {agg['overdue']}、"
          f"未安排 {agg['noplan']}")
    for x in ncs:
        if x["overdue"] or (x["soon_days"] is not None and x["soon_days"] <= DUE_SOON):
            print(f"  · {x['no'] or '—'}　{x['track']}　{x['owner'] or '责任人未指定'}：{x['nc'][:40]}")

    bad = [p for p in data["prob"] if p[0] == "✘"]
    warn = [p for p in data["prob"] if p[0] == "⚠"]
    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条"
          + ("（先跑 check 看怎么改）" if bad else ""))

    print("\n已生成：")
    print(f"  {xls}")
    print("    3 张表：条款明细（含证据和整改字段）、类别汇总（得分率、等级、不符合数）、"
          "等级（档位、本次结果、主要失分条款）")
    print(f"  {rect}")
    print("    2 张表：整改台账（期限、剩余天数、关闭状态、逾期）、按责任人")
    print(f"  {doc}")
    print("    封面加七个部分：概况、评分明细、类别得分、不符合项、整改跟踪、结论、口径")
    return 0


def cmd_check(a):
    data = load(a)
    bad = [p for p in data["prob"] if p[0] == "✘"]
    warn = [p for p in data["prob"] if p[0] == "⚠"]
    info = [p for p in data["prob"] if p[0] == "·"]
    agg = data["agg"]
    print(f"供应商审核表检查：{data['file'].name}（工作表「{data['sheet']}」）　"
          f"{agg['n']} 条条款　基准日 {data['today'].isoformat()}")
    print("认出 " + str(len(data["cols"])) + " 列：" + "、".join(
        ROLE_NAME[r] for r in ROLE_ORDER if r in data["cols"]))
    if "category" not in data["cols"]:
        print("  ⚠ 没有「类别」列：类别得分率做不了，只能算总分")
    if "no" not in data["cols"]:
        print("  ⚠ 没有「条款编号」列：查不了条款重复，建议补上")
    print(f"总分 {num(agg['score'])} / {num(agg['max'])}，得分率 {agg['rate']:.1f}%，等级 {agg['grade']}")
    print()

    def dump(items_, tag, head):
        if not items_:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items_)}）")
        for i, (lv, nm, rn, what, fix) in enumerate(items_, 1):
            print(f"  {i}. {nm}（第 {rn} 行）　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话总分、等级和整改台账都不可信")
    print()
    dump(warn, "⚠", "留意：数据缺口和口径提醒")
    print()
    dump(info, "·", "看情况：提醒一下，不算错")

    print(f"\n合计：{agg['n']} 条条款，✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 audit；不然总分、等级和整改台账都不可信。")
    else:
        print("✘ 没有；可以跑 audit 出报告、评分 Excel 和整改台账。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = date.today()
    if getattr(a, "date", None):
        d = parse_date(a.date)
        if d is None:
            raise hk.UserError("--date 要写成 2026-12-05 这样")
        today = d

    rows = [
        ("Q-01", "原料入库检验按标准执行，检验记录完整", "质量", 5, 5, "抽查 6 个批次，检验记录齐全", "", ""),
        ("Q-02", "过程检验频次符合控制计划", "质量", 5, 4, "抽查 3 条线，1 条线频次少了 1 次",
         "过程检验频次少于控制计划要求，1 条线少做 1 次", ""),
        ("Q-03", "原料和半成品状态标识清楚，防止混料", "质量", 10, 9,
         "现场 2 桶原料未标识状态", "现场发现 2 桶原料未标识状态，存在混料风险", "严重"),
        ("Q-04", "首件检验由检验员确认并记录", "质量", 5, 3,
         "首件记录由操作工代签", "首件检验记录由操作工代签，检验员未确认", "一般"),
        ("Q-05", "不合格品隔离、标识和处置符合规定", "质量", 5, 5, "不合格品区隔离清楚", "", ""),
        ("D-01", "按订单交期交付，延迟提前通知", "交付", 10, 9, "上月 2 次延迟",
         "上月有 2 次延迟交付，最长延迟 3 天，未提前通知客户", ""),
        ("D-02", "产能满足当前订单和峰值需求", "交付", 5, 5, "产能利用率 78%", "", ""),
        ("D-03", "成品库先进先出，标识清楚", "交付", 5, 4, "部分批次未按日期发运",
         "成品库先进先出标识不清，部分批次未按日期发运", "观察"),
        ("T-01", "关键工序作业指导书现行有效", "技术", 10, 8, "现场版本不一致",
         "关键工序作业指导书版本与现场使用不一致", ""),
        ("T-02", "设备参数按计划点检并记录", "技术", 5, 4, "10 月有 4 天空白",
         "设备参数点检表 10 月有 4 天空白", ""),
        ("T-03", "新品导入有评审和验证记录", "技术", 5, 5, "抽查 2 个新品，资料齐全", "", ""),
        ("S-01", "质量体系文件受控，现场只用有效版本", "体系", 5, 4, "现场有 3 份作废文件",
         "现场发现 3 份作废文件仍在使用", ""),
        ("S-02", "内审按计划执行，发现项闭环", "体系", 5, 4, "2 项内审发现未闭环",
         "内审计划未按期执行，2 项内审发现未闭环", ""),
        ("S-03", "来料检验记录完整，结论明确", "体系", 10, 8, "2 个批次缺检验结论",
         "来料检验记录缺失 2 个批次的检验结论", ""),
        ("E-01", "消防设施完好，通道畅通", "安全环保", 5, 5, "灭火器在有效期内", "", ""),
        ("E-02", "消防通道和作业通道不被占用", "安全环保", 5, 3, "通道有物料堆放",
         "消防通道有物料堆放，影响紧急疏散", ""),
    ]
    total = sum(r[3] for r in rows)
    got = sum(r[4] for r in rows)

    wb = Workbook()
    ws = wb.active
    ws.title = "评分表"
    ws["A1"] = "供应商现场审核评分表（示例，分数和供应商都是编的）"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = f"供应商名称：华东精工机械有限公司　审核日期：{today.isoformat()}　审核人：刘工"
    ws["A2"].font = Font(size=10, color="666666")
    head = ["条款编号", "条款", "类别", "满分", "得分", "证据", "不符合描述", "严重程度"]
    for j, h in enumerate(head, 1):
        cell = ws.cell(4, j, h)
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="DCE6F1")
        cell.alignment = Alignment(horizontal="center")
    for i, r in enumerate(rows, 5):
        for j, v in enumerate(r, 1):
            cell = ws.cell(i, j, v)
            if j in (4, 5):
                cell.number_format = "0"
            if j in (2, 6, 7):
                cell.alignment = Alignment(wrap_text=True, vertical="top")
            if j in (1, 3, 4, 5, 8):
                cell.alignment = Alignment(horizontal="center")
    ws.cell(5 + len(rows), 1, "合计")
    ws.cell(5 + len(rows), 3, "16 条")
    ws.cell(5 + len(rows), 4, total)
    ws.cell(5 + len(rows), 5, got)
    for j in (1, 3, 4, 5):
        ws.cell(5 + len(rows), j).font = Font(bold=True)
    ws.freeze_panes = "C5"
    for j, w in enumerate([10, 42, 10, 6, 6, 34, 46, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("整改计划")
    head = ["不符合项", "整改措施", "责任人", "期限", "状态"]
    for j, h in enumerate(head, 1):
        cell = ws2.cell(1, j, h)
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="DCE6F1")
        cell.alignment = Alignment(horizontal="center")
    plans = [
        ("现场发现 2 桶原料未标识状态，存在混料风险", "立即隔离并重新标识，修订状态标识作业指导书", "王强", today + timedelta(days=10), "进行中"),
        ("上月有 2 次延迟交付，最长延迟 3 天，未提前通知客户", "与客户确认交付窗口，增加常用规格安全库存", "李敏", today + timedelta(days=20), "未关闭"),
        ("现场发现 3 份作废文件仍在使用", "回收作废文件，补做文件发放和回收记录", "张华", today - timedelta(days=3), "未关闭"),
        ("来料检验记录缺失 2 个批次的检验结论", "补齐检验结论，修订来料检验规程", "陈立", today + timedelta(days=30), "已关闭"),
        ("过程检验频次少于控制计划要求，1 条线少做 1 次", "按控制计划补做检验，班组长每班核对一次", "郑洁", today + timedelta(days=5), "进行中"),
        ("设备参数点检表 10 月有 4 天空白", "补齐点检记录，设备主管每周抽查一次", "孙磊", today + timedelta(days=7), "进行中"),
        ("消防通道有物料堆放，影响紧急疏散", "清理通道，增加每日巡查并纳入 5S 检查", "赵刚", today - timedelta(days=10), "已关闭"),
        ("内审计划未按期执行，2 项内审发现未闭环", "重排内审计划，30 天内完成并关闭发现项", "周敏", today + timedelta(days=15), "进行中"),
    ]
    for i, r in enumerate(plans, 2):
        for j, v in enumerate(r, 1):
            cell = ws2.cell(i, j, v)
            if j == 4:
                cell.number_format = "yyyy-mm-dd"
            if j in (3, 4, 5):
                cell.alignment = Alignment(horizontal="center")
            if j in (1, 2):
                cell.alignment = Alignment(wrap_text=True, vertical="top")
    for j, w in enumerate([46, 42, 9, 12, 9], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    out = Path(a.out).expanduser() if getattr(a, "out", None) else Path.cwd() / "供应商审核评分表.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "供应商审核评分表.xlsx"
    out = hk.new_path(out)
    wb.save(str(out))

    print(f"已存：{out}")
    print(f"评分表 {len(rows)} 条条款、{len({r[2] for r in rows})} 个类别，满分 {total}、得分 {got}、"
          f"得分率 {got / total * 100:.1f}%；另有整改计划 {len(plans)} 行。")
    print("故意留了几处情况，用来试 check 和 audit：")
    print("  1. Q-03 原料未标识状态：描述里带「混料」，自动判严重")
    print("  2. Q-04 首件代签：表里「严重程度」写了「一般」，按表里的算")
    print("  3. D-03 先进先出标识不清：表里写了「观察」，按表里的算")
    print("  4. 张华的作废文件整改：期限已过、状态未关闭，台账里会标逾期 3 天")
    print("  5. 首件检验、先进先出标识、作业指导书三项没有整改计划，台账里标「未安排整改」")
    print(f"\n合计行写的是 {total} / {got}，和逐条加总一致；等级按 {got / total * 100:.1f}% 判。")
    print("\n接着跑：check 供应商审核评分表.xlsx　和　audit 供应商审核评分表.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读评分表、能写评分 Excel 和整改台账")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写审核报告 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="sa.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("audit", help="出审核报告 Word、评分 Excel 和整改台账 Excel")
    c.add_argument("file")
    c.add_argument("--plan", help="整改计划单独一个文件时指定")
    c.add_argument("--sheet", help="Excel 里第几张表是评分表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--supplier", help="供应商名称（表里没写时用）")
    c.add_argument("--auditor", help="审核人")
    c.add_argument("--date", "--today", dest="date", help="审核基准日（默认今天），算逾期用")
    c.add_argument("--grades", help="等级阈值，默认 A=90,B=80,C=70（第四档 D<70）")
    c = s.add_parser("check", help="查评分表：得分超满分、条款重复、总分为空、类别认不出")
    c.add_argument("file")
    c.add_argument("--plan", help="整改计划单独一个文件时指定")
    c.add_argument("--sheet")
    c.add_argument("--supplier")
    c.add_argument("--auditor")
    c.add_argument("--date", "--today", dest="date")
    c.add_argument("--grades")
    c = s.add_parser("sample", help="造一份 16 条条款的示例评分表和整改计划")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--date", "--today", dest="date", help="按哪天造示例（默认今天）")
    return hk.run(p, {"audit": cmd_audit, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
