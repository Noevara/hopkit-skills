"""驾考刷题计划与错题本：读题库记录（科目、章节、题型、题目数、已做题数、正确数、错题数、
最近练习日期）和考试计划（科目、考试日期、每日可用分钟），算正确率、完成率、剩余题量，
挑出正确率低于 80% 的薄弱章节（前 5），按考试日期倒排每日题量并与每日可用分钟比对，
给错题排 1/3/7/15 天的间隔重复复习节点。
查正确数超过已做、已做超过题目数、科目认不出、日期为空或早于今天、章节重复、题目数为 0。
出正确率表、薄弱清单、排期表三份 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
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

DISCLAIM = ("刷题计划只按题库记录和考试计划算：正确率、剩余题量来自表里的数，"
            "考试日期以交管平台预约结果为准，每天能挤出多少分钟以本人实际为准。")

SUBJECTS = ("科目一", "科目二", "科目三", "科目四")
SUBJECT_ALIASES = {
    "科目一": ("科目一", "科一", "科目 1", "科目1", "一", "1"),
    "科目二": ("科目二", "科二", "科目 2", "科目2", "二", "2"),
    "科目三": ("科目三", "科三", "科目 3", "科目3", "三", "3"),
    "科目四": ("科目四", "科四", "科目 4", "科目4", "四", "4"),
}
QTYPES = ("单选", "多选", "判断")
QTYPE_ALIASES = {
    "单选": ("单选", "单选题", "单项选择", "单"),
    "多选": ("多选", "多选题", "多项选择", "多", "不定项"),
    "判断": ("判断", "判断题", "是非", "对错", "判"),
}
PER_MIN = Decimal("1.2")      # 每题按 1.2 分钟折算
REVIEW_DAYS = (1, 3, 7, 15)   # 错题间隔重复节点：练习后第 1/3/7/15 天
WEAK_BELOW = Decimal("0.80")  # 正确率低于 80% 算薄弱
WEAK_TOP = 5

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)

# ---------- 表头 ----------

BANK_ALIASES = {
    "subject": ("科目", "考试科目", "科别", "科目名称"),
    "chapter": ("章节", "知识章节", "章节名称", "模块", "考点", "知识点", "分类"),
    "qtype": ("题型", "题目类型", "题目形式", "类型"),
    "total": ("题目数", "总题数", "题量", "总题量", "题目总数"),
    "done": ("已做题数", "已做", "已刷题数", "已刷", "已做题目数", "练习数"),
    "right": ("正确数", "答对数", "做对数", "正确题数", "对的"),
    "wrong": ("错题数", "错题", "答错数", "做错数", "错误数"),
    "last": ("最近练习日期", "最近练习", "练习日期", "最后练习日期", "最近一次练习", "日期"),
}
BANK_ORDER = ["subject", "chapter", "qtype", "total", "done", "right", "wrong", "last"]
BANK_NAME = {"subject": "科目", "chapter": "章节", "qtype": "题型", "total": "题目数",
             "done": "已做题数", "right": "正确数", "wrong": "错题数", "last": "最近练习日期"}
BANK_NEED = ("subject", "chapter", "total", "done", "right")

PLAN_ALIASES = {
    "subject": ("科目", "考试科目", "科别", "科目名称"),
    "exam": ("考试日期", "考试时间", "约考日期", "预约日期", "日期"),
    "minutes": ("每日可用分钟", "每日可用", "每天可用分钟", "可用分钟", "每天分钟", "每日分钟"),
}
PLAN_ORDER = ["subject", "exam", "minutes"]
PLAN_NAME = {"subject": "科目", "exam": "考试日期", "minutes": "每日可用分钟"}


# ---------- 读表 ----------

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


def score_bank(cols):
    if not all(k in cols for k in BANK_NEED):
        return -1
    return len(cols) + (1 if "qtype" in cols else 0) + (1 if "wrong" in cols else 0)


def score_plan(cols):
    if "subject" not in cols or "exam" not in cols:
        return -1
    return len(cols) + (1 if "minutes" in cols else 0)


def find_header(rows, aliases, order, scorer):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = scorer(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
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


# ---------- 日期、数字 ----------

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
    """整数或小数都认；空返回 None，认不出返回 False。"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, int):
        return Decimal(v)
    if isinstance(v, float):
        return Decimal(str(v))
    s = str(v).replace(",", "").replace("，", "").strip()
    if not s:
        return None
    if s.endswith(("题", "道", "个", "分钟", "分", "%")):
        s = s[:-1] if not s.endswith("分钟") else s[:-2]
    s = s.strip()
    if not re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s):
        return False
    return Decimal(s)


def parse_int(v):
    x = parse_num(v)
    if x is None or x is False:
        return x
    if x != x.to_integral_value():
        return False
    return int(x)


def parse_subject(v):
    t = norm(v)
    if not t:
        return None
    for k, al in SUBJECT_ALIASES.items():
        if t in [norm(a) for a in al]:
            return k
    for k, al in SUBJECT_ALIASES.items():
        if t in (norm(k), norm(k.replace("科目", "")), norm(k.replace("科目", "科"))):
            return k
    return None


def parse_qtype(v):
    t = norm(v)
    if not t:
        return None
    for k, al in QTYPE_ALIASES.items():
        if t in [norm(a) for a in al]:
            return k
    return None


def q(x, n="0.0001"):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(Decimal(n), rounding=ROUND_HALF_UP)


def pct(x):
    return "—" if x is None else f"{float(x) * 100:.1f}%"


def fmt_d(d):
    return "" if d is None else d.isoformat()


# ---------- 解析 ----------

def parse_bank(rows, hrow, cols, today):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        s0 = str(g("subject") or "").strip()
        if s0.startswith(("合计", "小计", "总计", "说明", "备注")):
            continue
        rec = {
            "row": i + 1,
            "subject": parse_subject(s0),
            "subject_raw": s0,
            "chapter": str(g("chapter") or "").strip(),
            "qtype": parse_qtype(g("qtype")),
            "qtype_raw": str(g("qtype") or "").strip(),
            "total": parse_int(g("total")),
            "total_raw": str(g("total") if g("total") is not None else "").strip(),
            "done": parse_int(g("done")),
            "done_raw": str(g("done") if g("done") is not None else "").strip(),
            "right": parse_int(g("right")),
            "right_raw": str(g("right") if g("right") is not None else "").strip(),
            "wrong": parse_int(g("wrong")),
            "wrong_raw": str(g("wrong") if g("wrong") is not None else "").strip(),
            "last": parse_date(g("last")),
            "last_raw": str(g("last") if g("last") is not None else "").strip(),
        }
        rec["last_future"] = rec["last"] is not None and rec["last"] > today
        out.append(rec)
    return out


def parse_plan(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        s0 = str(g("subject") or "").strip()
        if s0.startswith(("合计", "小计", "总计", "说明", "备注")):
            continue
        out.append({
            "row": i + 1,
            "subject": parse_subject(s0),
            "subject_raw": s0,
            "exam": parse_date(g("exam")),
            "exam_raw": str(g("exam") if g("exam") is not None else "").strip(),
            "minutes": parse_int(g("minutes")),
            "minutes_raw": str(g("minutes") if g("minutes") is not None else "").strip(),
        })
    return out


# ---------- 计算 ----------

def analyze(recs, today, weak_below=WEAK_BELOW):
    problems = []

    def add(lv, who, row, what, fix):
        problems.append({"lv": lv, "who": who or "题库", "row": row, "what": what, "fix": fix})

    for e in recs:
        label = f"{e['subject'] or e['subject_raw'] or '（空）'} {e['chapter'] or '（空章节）'}".strip()

        if e["subject"] is None:
            add("✘", label, e["row"],
                f"科目认不出：{e['subject_raw'] or '（空）'}",
                "只能填 科目一 / 科目二 / 科目三 / 科目四（科一、1 这种也认）；"
                "认不出的行不计入科目汇总和排期")

        for k, nm in (("total", "题目数"), ("done", "已做题数"), ("right", "正确数"), ("wrong", "错题数")):
            if e[k] is False:
                add("✘", label, e["row"], f"{nm}认不出：{e[k + '_raw'] or '（空）'}",
                    f"{nm}要写整数，不带单位；空着按 0 算")
                e[k] = None
            if e[k] is not None and e[k] < 0:
                add("✘", label, e["row"], f"{nm}是负数：{e[k]}", f"{nm}不能为负，改成正数")
                e[k] = 0

        total = e["total"] or 0
        done = e["done"] or 0
        right = e["right"] or 0
        wrong = e["wrong"] or 0

        if total == 0:
            add("⚠", label, e["row"], "题目数是 0（或空着）",
                "填这一章一共有多少题；题目数为 0 时完成率、剩余题量都没法算")
        if done > total:
            add("✘", label, e["row"], f"已做题数 {done} 超过题目数 {total}",
                "核对题目数是不是少写了，或者已做题数重复累计了；"
                "这两列对不上，完成率和剩余题量都会歪")
        if e["right"] is not None and done >= 0 and right > done:
            add("✘", label, e["row"], f"正确数 {right} 超过已做题数 {done}",
                "正确数不可能比做过的题还多：核对是不是把正确数写成了累计答对、"
                "或者已做题数只填了这次练习的量")
        if (e["right"] is not None and e["wrong"] is not None and done >= right
                and total >= done and (done - right) != wrong):
            add("⚠", label, e["row"],
                f"错题数 {wrong} 和「已做 {done} − 正确 {right} = {done - right}」对不上",
                "错题数按已做减正确核对一遍；错题本靠这一列排复习节点，对不上会漏复习")
        if done == 0 and total > 0:
            add("·", label, e["row"], "这一章还没开始做",
                "先按题型过一遍，做完回来填已做、正确、错题，才能排进薄弱清单")

        if not e["chapter"]:
            add("⚠", label, e["row"], "缺章节", "补上章节名：薄弱章节和错题复习都按章节归堆")

        if e["qtype"] is None:
            add("·", label, e["row"], f"题型认不出：{e['qtype_raw'] or '（空）'}",
                "填 单选 / 多选 / 判断；认不出的按「未分题型」汇总")

        if e["last"] is None:
            add("⚠", label, e["row"],
                f"最近练习日期为空或认不出：{e['last_raw'] or '（空）'}",
                "写 2026-12-05、2026/12/5、2026年12月5日、20261205 或 Excel 日期；"
                "错题的 1/3/7/15 天复习节点从这一天往后排")
        elif e["last"] > today:
            add("⚠", label, e["row"],
                f"最近练习日期 {fmt_d(e['last'])} 晚于今天（{fmt_d(today)}）",
                "练习日期不可能在未来：核对是不是写错了年份或月份")

        e["total_n"] = max(total, 0)
        e["done_n"] = max(done, 0)
        e["right_n"] = max(right, 0)
        e["wrong_n"] = max(wrong, 0)
        e["left"] = max(e["total_n"] - e["done_n"], 0)
        e["rate"] = q(Decimal(e["right_n"]) / Decimal(e["done_n"])) if e["done_n"] else None
        e["finish"] = q(Decimal(e["done_n"]) / Decimal(e["total_n"])) if e["total_n"] else None

    # 章节重复：同一科目、同一章节、同一题型出现多行
    seen = {}
    for e in recs:
        key = (e["subject"], norm(e["chapter"]) if e["chapter"] else "", e["qtype"])
        if key in seen and seen[key] is not None:
            first = seen[key]
            add("⚠", f"{e['subject'] or e['subject_raw']} {e['chapter']}",
                e["row"],
                f"与第 {first['row']} 行章节重复：{e['chapter']}／{e['qtype'] or '未分题型'}",
                "同一章节同一题型只留一行，把题目数、已做、正确、错题合并起来；"
                "分开写会把这一章算两遍，正确率和完成率都会偏低")
        else:
            seen[key] = e

    # 按科目汇总（只算认得出的科目）
    by_subject = {}
    for e in recs:
        if e["subject"] is None:
            continue
        s = by_subject.setdefault(e["subject"], {
            "total": 0, "done": 0, "right": 0, "wrong": 0, "left": 0, "chapters": set()})
        s["total"] += e["total_n"]
        s["done"] += e["done_n"]
        s["right"] += e["right_n"]
        s["wrong"] += e["wrong_n"]
        s["left"] += e["left"]
        if e["chapter"]:
            s["chapters"].add(norm(e["chapter"]))
    for s in by_subject.values():
        s["rate"] = q(Decimal(s["right"]) / Decimal(s["done"])) if s["done"] else None
        s["finish"] = q(Decimal(s["done"]) / Decimal(s["total"])) if s["total"] else None

    # 按科目 + 章节汇总
    by_chapter = {}
    for e in recs:
        if e["subject"] is None or not e["chapter"]:
            continue
        key = (e["subject"], e["chapter"])
        s = by_chapter.setdefault(key, {
            "total": 0, "done": 0, "right": 0, "wrong": 0, "left": 0, "rows": []})
        s["total"] += e["total_n"]
        s["done"] += e["done_n"]
        s["right"] += e["right_n"]
        s["wrong"] += e["wrong_n"]
        s["left"] += e["left"]
        s["rows"].append(e["row"])
    for s in by_chapter.values():
        s["rate"] = q(Decimal(s["right"]) / Decimal(s["done"])) if s["done"] else None
        s["finish"] = q(Decimal(s["done"]) / Decimal(s["total"])) if s["total"] else None

    # 薄弱章节：正确率 < 80%，按正确率从低到高，前 5
    weak = [(k, v) for k, v in by_chapter.items()
            if v["rate"] is not None and v["rate"] < Decimal(str(weak_below))]
    weak.sort(key=lambda kv: (kv[1]["rate"], -kv[1]["done"], kv[0][0], kv[0][1]))
    weak = weak[:WEAK_TOP]

    # 错题复习节点：最近练习日期 + 1/3/7/15 天
    reviews = []
    for e in recs:
        if e["wrong_n"] <= 0:
            continue
        if e["last"] is None:
            continue
        nodes = []
        for d in REVIEW_DAYS:
            when = e["last"] + timedelta(days=d)
            if when < today:
                st = "已过，尽快补"
            elif when == today:
                st = "今天复习"
            else:
                st = "待复习"
            nodes.append({"day": d, "date": when, "status": st, "n": e["wrong_n"]})
        reviews.append({"row": e["row"], "subject": e["subject"] or e["subject_raw"],
                        "chapter": e["chapter"] or "（空章节）", "wrong": e["wrong_n"],
                        "last": e["last"], "nodes": nodes})

    order = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: (order[p["lv"]], p["row"] or 0))

    return {
        "rows": recs, "by_subject": by_subject, "by_chapter": by_chapter,
        "weak": weak, "reviews": reviews, "problems": problems,
    }


def status_of(need, avail):
    if need <= avail:
        return "能完成"
    if need <= avail * Decimal("1.2"):
        return "偏紧"
    return "来不及"


def build_schedule(plans, by_subject, today, per_min=PER_MIN):
    """按考试日期倒排每日题量；返回 (排期列表, 每日计划, 附加问题)。"""
    probs = []
    sched, daily = [], []
    seen = {}
    for p in plans:
        who = p["subject"] or p["subject_raw"] or "（空）"
        if p["subject"] is None:
            probs.append({"lv": "✘", "who": who, "row": p["row"],
                          "what": f"考试计划里的科目认不出：{p['subject_raw'] or '（空）'}",
                          "fix": "只能填 科目一 / 科目二 / 科目三 / 科目四"})
            continue
        if p["subject"] in seen:
            probs.append({"lv": "⚠", "who": who, "row": p["row"],
                          "what": f"{p['subject']} 在考试计划里出现了两次",
                          "fix": "一个科目只留一行；重复的计划会让每日题量算两遍"})
            continue
        seen[p["subject"]] = p
        if p["exam"] is None:
            probs.append({"lv": "✘", "who": who, "row": p["row"],
                          "what": f"考试日期为空或认不出：{p['exam_raw'] or '（空）'}",
                          "fix": "写 2026-12-22、2026/12/22、2026年12月22日 或 Excel 日期；"
                                 "没有考试日期就排不了每日题量"})
            continue
        if p["minutes"] is None or p["minutes"] is False:
            probs.append({"lv": "✘", "who": who, "row": p["row"],
                          "what": f"每日可用分钟为空或认不出：{p['minutes_raw'] or '（空）'}",
                          "fix": "写整数分钟，比如 60、90；不知道自己能挤多少，先按 60 估"})
            continue
        if p["minutes"] <= 0:
            probs.append({"lv": "✘", "who": who, "row": p["row"],
                          "what": f"每日可用分钟是 {p['minutes']}，没法排期",
                          "fix": "至少要留几分钟；真的一天都挤不出时间，先别约考"})
            continue
        days = (p["exam"] - today).days
        if days < 0:
            probs.append({"lv": "⚠", "who": who, "row": p["row"],
                          "what": f"考试日期 {fmt_d(p['exam'])} 早于今天（{fmt_d(today)}）",
                          "fix": "已经考过或日期写错了：考过就把这一行删掉或改成下一场的日期，"
                                 "写错了就改过来再排期"})
            continue
        if p["subject"] not in by_subject:
            probs.append({"lv": "⚠", "who": who, "row": p["row"],
                          "what": f"考试计划里的 {p['subject']} 在题库记录里没有对应行",
                          "fix": "题库记录里补上这个科目的章节，或者把计划里的科目改对"})
            continue

        rem = by_subject[p["subject"]]["left"]
        eff = max(days, 1)
        if rem <= 0:
            sched.append({"subject": p["subject"], "exam": p["exam"], "days": days,
                          "left": 0, "daily": 0, "need": Decimal("0"),
                          "avail": p["minutes"], "spare": Decimal(p["minutes"]),
                          "status": "已完成", "row": p["row"]})
            continue

        daily_q = -(-rem // eff)
        need = q(Decimal(daily_q) * per_min, "0.1")
        avail = Decimal(p["minutes"])
        sched.append({"subject": p["subject"], "exam": p["exam"], "days": days,
                      "left": rem, "daily": daily_q, "need": need, "avail": avail,
                      "spare": q(avail - need, "0.1"),
                      "status": status_of(need, avail), "row": p["row"]})

        base, extra = divmod(rem, eff)
        acc, quota_days = 0, 0
        for i in range(1, eff + 1):
            n = base + (1 if i <= extra else 0)
            if n <= 0:
                break
            acc += n
            quota_days += 1
            when = today + timedelta(days=i)
            daily.append({"date": when, "subject": p["subject"], "days_left": (p["exam"] - when).days,
                          "n": n, "acc": acc, "left": rem - acc,
                          "need": q(Decimal(n) * per_min, "0.1"),
                          "avail": avail, "exam": p["exam"]})
            if quota_days >= 200:
                break

    order = {"✘": 0, "⚠": 1, "·": 2}
    probs.sort(key=lambda x: (order[x["lv"]], x["row"] or 0))
    return sched, daily, probs


# ---------- 打印 ----------

def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = str(s)
    gap = max(n - dw(s), 0)
    return " " * gap + s if right else s + " " * gap


def print_table(head, rows):
    widths = [dw(h) for h in head]
    for r in rows:
        for i, v in enumerate(r):
            widths[i] = max(widths[i], dw(v))
    print("  " + "  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  " + "  ".join("-" * widths[i] for i in range(len(head))))
    for r in rows:
        print("  " + "  ".join(
            pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"[-\d.,%—]+", str(v)))))
            for i, v in enumerate(r)))


# ---------- Excel ----------

def _style(ws, row, head, head_fill, box, center, bold=True):
    from openpyxl.styles import Font
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=bold)
        c.fill = head_fill
        c.alignment = center
        c.border = box


def build_rates(out, res, meta):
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
    ws.title = "按科目"
    head = ["科目", "题目数", "已做题数", "正确数", "错题数", "正确率", "完成率",
            "剩余题量", "章节数"]
    _style(ws, 1, head, head_fill, box, center)
    subj_order = [s for s in SUBJECTS if s in res["by_subject"]]
    for i, s in enumerate(subj_order, 2):
        v = res["by_subject"][s]
        row = [s, v["total"], v["done"], v["right"], v["wrong"],
               None if v["rate"] is None else float(v["rate"]),
               None if v["finish"] is None else float(v["finish"]),
               v["left"], len(v["chapters"])]
        for j, val in enumerate(row, 1):
            c = ws.cell(i, j, val)
            c.border = box
            if j == 6 or j == 7:
                if val is not None:
                    c.number_format = "0.0%"
        r = i
        if v["rate"] is not None and v["rate"] < meta["weak_below"]:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = yellow
    tr = len(subj_order) + 2
    tot = [sum(res["by_subject"][s][k] for s in subj_order) for k in ("total", "done", "right", "wrong")]
    ws.cell(tr, 1, "合计").font = Font(bold=True)
    for j, val in enumerate(tot, 2):
        ws.cell(tr, j, val).font = Font(bold=True)
    if tot[1]:
        c = ws.cell(tr, 6, float(q(Decimal(tot[2]) / Decimal(tot[1]))))
        c.number_format = "0.0%"
        c.font = Font(bold=True)
    if tot[0]:
        c = ws.cell(tr, 7, float(q(Decimal(tot[1]) / Decimal(tot[0]))))
        c.number_format = "0.0%"
        c.font = Font(bold=True)
    ws.cell(tr, 8, sum(res["by_subject"][s]["left"] for s in subj_order)).font = Font(bold=True)
    for j in range(1, len(head) + 1):
        ws.cell(tr, j).fill = green
        ws.cell(tr, j).border = box
    for j, w in enumerate([10, 10, 11, 10, 10, 10, 10, 10, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("按章节")
    head2 = ["科目", "章节", "题目数", "已做题数", "正确数", "错题数", "正确率", "完成率",
             "剩余题量", "是否薄弱"]
    ws2.append([f"正确率低于 {pct(meta['weak_below'])} 的章节标黄，薄弱清单按正确率从低到高取前 {WEAK_TOP}"])
    ws2["A1"].font = Font(bold=True, size=11)
    _style(ws2, 2, head2, head_fill, box, center)
    items = sorted(res["by_chapter"].items(),
                   key=lambda kv: (SUBJECTS.index(kv[0][0]),
                                   kv[1]["rate"] if kv[1]["rate"] is not None else Decimal("9"),
                                   kv[0][1]))
    for i, ((s, ch), v) in enumerate(items, 3):
        rate = None if v["rate"] is None else float(v["rate"])
        weak = v["rate"] is not None and v["rate"] < meta["weak_below"]
        row = [s, ch, v["total"], v["done"], v["right"], v["wrong"], rate,
               None if v["finish"] is None else float(v["finish"]), v["left"],
               "薄弱" if weak else ""]
        for j, val in enumerate(row, 1):
            c = ws2.cell(i, j, val)
            c.border = box
            if j in (7, 8) and val is not None:
                c.number_format = "0.0%"
        if weak:
            for j in range(1, len(head2) + 1):
                ws2.cell(i, j).fill = yellow
    for j, w in enumerate([9, 26, 9, 10, 9, 9, 9, 9, 9, 9], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("明细")
    head3 = ["行号", "科目", "章节", "题型", "题目数", "已做题数", "正确数", "错题数",
             "正确率", "完成率", "剩余题量", "最近练习日期"]
    _style(ws3, 1, head3, head_fill, box, center)
    for i, e in enumerate(res["rows"], 2):
        row = [e["row"], e["subject"] or e["subject_raw"], e["chapter"], e["qtype"] or "未分题型",
               e["total_n"], e["done_n"], e["right_n"], e["wrong_n"],
               None if e["rate"] is None else float(e["rate"]),
               None if e["finish"] is None else float(e["finish"]),
               e["left"], fmt_d(e["last"])]
        for j, val in enumerate(row, 1):
            c = ws3.cell(i, j, val)
            c.border = box
            if j in (9, 10) and val is not None:
                c.number_format = "0.0%"
        if e["subject"] is None or (e["total_n"] and e["done_n"] > e["total_n"]):
            for j in range(1, len(head3) + 1):
                ws3.cell(i, j).fill = red
    for j, w in enumerate([6, 9, 26, 9, 9, 10, 9, 9, 9, 9, 9, 14], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    ws4 = wb.create_sheet("口径说明")
    ws4["A1"] = "正确率表的算法"
    ws4["A1"].font = Font(bold=True, size=12)
    notes = [
        ("正确率", "正确数 ÷ 已做题数；已做 0 的章算不出，显示为空"),
        ("完成率", "已做题数 ÷ 题目数；题目数 0 的章算不出，显示为空"),
        ("剩余题量", "题目数 − 已做题数；已做超过题目的按 0 算"),
        ("科目汇总", "把该科目所有章节的题目数、已做、正确、错题分别加总，再算正确率和完成率；"
                     "不是各章正确率的平均"),
        ("章节汇总", "同一科目同一章节的多个题型合并成一行再算"),
        ("薄弱判定", f"正确率低于 {pct(WEAK_BELOW)} 算薄弱，薄弱清单按正确率从低到高取前 5"),
        ("数据来源", meta["note"]),
    ]
    for i, (k, v) in enumerate(notes, 3):
        ws4.cell(i, 1, k).font = Font(bold=True)
        ws4.cell(i, 2, v)
        ws4.cell(i, 1).border = box
        ws4.cell(i, 2).border = box
        ws4.cell(i, 2).alignment = Alignment(vertical="top", wrap_text=True)
    ws4.column_dimensions["A"].width = 12
    ws4.column_dimensions["B"].width = 82

    ws5 = wb.create_sheet("数据检查")
    head5 = ["级别", "行号", "对象", "问题", "怎么改"]
    _style(ws5, 1, head5, head_fill, box, center)
    for i, p in enumerate(res["problems"], 2):
        row = [p["lv"], p["row"] or "", p["who"], p["what"], p["fix"]]
        for j, val in enumerate(row, 1):
            c = ws5.cell(i, j, val)
            c.border = box
            c.alignment = Alignment(vertical="top", wrap_text=True)
            if p["lv"] == "✘":
                c.fill = red
            elif p["lv"] == "⚠":
                c.fill = yellow
    if not res["problems"]:
        ws5.cell(2, 1, "没发现问题。")
    for j, w in enumerate([6, 7, 18, 48, 56], 1):
        ws5.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    return len(res["rows"])


def build_weak(out, res, meta):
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
    ws.title = "薄弱章节"
    head = ["排名", "科目", "章节", "正确率", "已做题数", "错题数", "剩余题量", "怎么练"]
    ws.append([f"正确率低于 {pct(meta['weak_below'])} 的章节，按正确率从低到高取前 {WEAK_TOP}"])
    ws["A1"].font = Font(bold=True, size=11)
    _style(ws, 2, head, head_fill, box, center)
    for i, ((s, ch), v) in enumerate(res["weak"], 3):
        if v["rate"] < Decimal("0.5"):
            tip = "先看解析，把这章错题整章过一遍，再限时重做"
        elif v["rate"] < Decimal("0.65"):
            tip = "按题型分块练，错题当天回看一遍"
        else:
            tip = "限时整套练，错的贴错题本，考前再刷一遍"
        row = [i - 2, s, ch, float(v["rate"]), v["done"], v["wrong"], v["left"], tip]
        for j, val in enumerate(row, 1):
            c = ws.cell(i, j, val)
            c.border = box
            if j == 4:
                c.number_format = "0.0%"
        fill = red if v["rate"] < Decimal("0.5") else yellow
        for j in range(1, len(head) + 1):
            ws.cell(i, j).fill = fill
    if not res["weak"]:
        ws.cell(3, 1, f"没有低于 {pct(meta['weak_below'])} 的章节：按错题复习节点走就行。")
    for j, w in enumerate([6, 9, 28, 9, 10, 9, 9, 46], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("错题复习")
    head2 = ["行号", "科目", "章节", "错题数", "最近练习",
             "第1天", "第3天", "第7天", "第15天", "最紧的节点"]
    ws2.append(["错题按间隔重复排 4 次复习：练习后第 1、3、7、15 天各过一遍，每次重做这一章的错题"])
    ws2["A1"].font = Font(bold=True, size=11)
    _style(ws2, 2, head2, head_fill, box, center)
    for i, r in enumerate(res["reviews"], 3):
        cells = []
        nexts = None
        for nd in r["nodes"]:
            cells.append(f"{fmt_d(nd['date'])}（{nd['status']}）")
            if nexts is None and nd["status"] in ("今天复习", "待复习"):
                nexts = nd
        row = [r["row"], r["subject"], r["chapter"], r["wrong"], fmt_d(r["last"])] + cells + [
            "—" if nexts is None else f"{fmt_d(nexts['date'])} 第 {nexts['day']} 天"]
        for j, val in enumerate(row, 1):
            c = ws2.cell(i, j, val)
            c.border = box
        for k, nd in enumerate(r["nodes"]):
            if nd["status"] == "今天复习":
                ws2.cell(i, 6 + k).fill = green
            elif nd["status"] == "已过，尽快补":
                ws2.cell(i, 6 + k).fill = yellow
    if not res["reviews"]:
        ws2.cell(3, 1, "没有错题：练习全对，或者错题数没填。")
    for j, w in enumerate([6, 9, 24, 9, 12, 22, 22, 22, 23, 20], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("说明")
    ws3["A1"] = "错题本怎么用"
    ws3["A1"].font = Font(bold=True, size=12)
    lines = [
        ("第1天", "练习当天或第二天，把错的题连解析看一遍，标记错因（没记住 / 看错题 / 不会）"),
        ("第3天", "遮住答案重做一遍，还错的挑出来单独标"),
        ("第7天", "整章限时做，正确率达到 80% 以上才算过"),
        ("第15天", "考前再过一遍，只做还错的题"),
        ("操作", "每轮复习完，把「最近练习日期」改成复习那天，节点会重新往后排"),
        ("口径", f"复习题数按错题数排，每题按 {PER_MIN} 分钟估；练完一章再回来改表"),
        ("提示", "错题数是复习排期的唯一依据：每次练习完就更新，别攒着"),
    ]
    for i, (k, v) in enumerate(lines, 3):
        ws3.cell(i, 1, k).font = Font(bold=True)
        ws3.cell(i, 2, v)
        ws3.cell(i, 1).border = box
        ws3.cell(i, 2).border = box
        ws3.cell(i, 2).alignment = Alignment(vertical="top", wrap_text=True)
    ws3.column_dimensions["A"].width = 10
    ws3.column_dimensions["B"].width = 82

    wb.save(str(out))
    return len(res["weak"])


def build_plan(out, sched, daily, meta):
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
    ws.title = "排期"
    head = ["科目", "考试日期", "剩余天数", "剩余题量", "每日题量", "每题分钟",
            "每日所需分钟", "每日可用分钟", "富余分钟", "判定", "说明"]
    ws.append([f"基准日 {fmt_d(meta['today'])}；每日题量 = 剩余题量 ÷ 剩余天数（向上取整），"
               f"每题按 {meta['per_min']} 分钟折算"])
    ws["A1"].font = Font(bold=True, size=11)
    _style(ws, 2, head, head_fill, box, center)
    for i, s in enumerate(sched, 3):
        if s["status"] == "已完成":
            note = "这个科目的题已经刷完，考前只过错题"
        elif s["status"] == "来不及":
            note = "按现在的节奏刷不完：减少其他科目、加时间，或者考虑改约考试日期"
        elif s["status"] == "偏紧":
            note = "基本压线：别断档，断两天就赶不上；碎片时间听题、通勤刷题"
        else:
            note = "时间够：按每日题量走，做完还有余量过错题"
        if s["days"] == 0:
            note = "考试就在今天：" + note
        row = [s["subject"], fmt_d(s["exam"]), s["days"], s["left"], s["daily"],
               float(meta["per_min"]), float(s["need"]), float(s["avail"]),
               float(s["spare"]), s["status"], note]
        for j, val in enumerate(row, 1):
            c = ws.cell(i, j, val)
            c.border = box
        fill = red if s["status"] == "来不及" else (yellow if s["status"] == "偏紧" else green)
        if s["status"] != "已完成":
            for j in range(1, len(head) + 1):
                ws.cell(i, j).fill = fill
    if not sched:
        ws.cell(3, 1, "没有能排期的科目：先检查考试计划里的科目和考试日期。")
    for j, w in enumerate([9, 12, 9, 9, 9, 9, 12, 12, 10, 9, 52], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("每日计划")
    head2 = ["日期", "科目", "距考试天数", "当日题量", "累计题量", "当日剩余", "当日所需分钟", "每日可用分钟"]
    _style(ws2, 1, head2, head_fill, box, center)
    for i, d in enumerate(daily, 2):
        row = [fmt_d(d["date"]), d["subject"], d["days_left"], d["n"], d["acc"],
               d["left"], float(d["need"]), float(d["avail"])]
        for j, val in enumerate(row, 1):
            c = ws2.cell(i, j, val)
            c.border = box
        if d["days_left"] <= 3:
            for j in range(1, len(head2) + 1):
                ws2.cell(i, j).fill = yellow
    if not daily:
        ws2.cell(2, 1, "没有排期：剩余题量为 0，或者考试计划里没有能排的科目。")
    for j, w in enumerate([12, 9, 12, 10, 10, 10, 13, 13], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("口径说明")
    ws3["A1"] = "排期怎么算的"
    ws3["A1"].font = Font(bold=True, size=12)
    notes = [
        ("剩余天数", f"考试日期 − 基准日（{fmt_d(meta['today'])}，--today 可改）；考试当天按 1 天算"),
        ("剩余题量", "该科目所有章节的「题目数 − 已做题数」加总，已做超过题目的按 0 算"),
        ("每日题量", "剩余题量 ÷ 剩余天数，向上取整；题量除不尽时前面几天各多 1 题"),
        ("所需分钟", f"每日题量 × {meta['per_min']} 分钟（--per-question-min 可改）"),
        ("判定", "所需分钟 ≤ 可用分钟 = 能完成；多出 20% 以内 = 偏紧；再多 = 来不及"),
        ("每日可用分钟", "本人能稳定挤出来的时间：通勤、午休、睡前分开算，加起来填；宁少勿多"),
        ("口径", "每天题量按平均分，实际练的时候按章节整块练更好：一章一章过，错题当天回看"),
    ]
    for i, (k, v) in enumerate(notes, 3):
        ws3.cell(i, 1, k).font = Font(bold=True)
        ws3.cell(i, 2, v)
        ws3.cell(i, 1).border = box
        ws3.cell(i, 2).border = box
        ws3.cell(i, 2).alignment = Alignment(vertical="top", wrap_text=True)
    ws3.column_dimensions["A"].width = 14
    ws3.column_dimensions["B"].width = 82

    wb.save(str(out))
    return len(sched)


# ---------- 命令 ----------

def today_of(a):
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError(f"--today 要写日期（比如 2026-12-07）：{a.today}")
        return d
    return date.today()


def load_bank(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, a.sheet)
    if a.sheet:
        name, rows = sheets[0]
        hrow, cols, sc = find_header(rows, BANK_ALIASES, BANK_ORDER, score_bank)
        if hrow is None:
            raise hk.UserError(f"「{name}」里没找到题库表头：需要「科目」「章节」「题目数」"
                               "「已做题数」「正确数」；表头放在前几行，别合并单元格")
        return f, name, rows, hrow, cols
    best = (-1, None, None, None)
    for nm, rows in sheets:
        hrow, cols, sc = find_header(rows, BANK_ALIASES, BANK_ORDER, score_bank)
        if sc > best[0]:
            best = (sc, nm, rows, (hrow, cols))
    if best[0] < 0:
        raise hk.UserError("没找到题库记录表：工作表里要有「科目」「章节」「题目数」"
                           "「已做题数」「正确数」这几列")
    return f, best[1], best[2], best[3][0], best[3][1]


def load_plan(a, bank_file):
    p = getattr(a, "plan", None)
    if not p:
        guess = bank_file.parent / "考试计划.xlsx"
        if not guess.is_file():
            raise hk.UserError("要考试计划表：加 --plan 考试计划.xlsx（列：科目、考试日期、每日可用分钟）；"
                               "先跑 sample 造一份示例看看")
        p = guess
    f = hk.need_file(p, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, getattr(a, "plan_sheet", None))
    if getattr(a, "plan_sheet", None):
        name, rows = sheets[0]
        hrow, cols, sc = find_header(rows, PLAN_ALIASES, PLAN_ORDER, score_plan)
        if hrow is None:
            raise hk.UserError(f"「{name}」里没找到考试计划表头：需要「科目」「考试日期」「每日可用分钟」")
        return f, name, rows, hrow, cols
    best = (-1, None, None, None)
    for nm, rows in sheets:
        hrow, cols, sc = find_header(rows, PLAN_ALIASES, PLAN_ORDER, score_plan)
        if sc > best[0]:
            best = (sc, nm, rows, (hrow, cols))
    if best[0] < 0:
        raise hk.UserError("没找到考试计划表：工作表里要有「科目」「考试日期」「每日可用分钟」这几列")
    return f, best[1], best[2], best[3][0], best[3][1]


def _num_arg(v, default, flag):
    x = default if v is None else parse_num(v)
    if x is None or x is False or Decimal(x) <= 0:
        raise hk.UserError(f"{flag} 要写正数：{v}")
    return Decimal(x)


def _ratio_arg(v, default, flag):
    """百分比阈值：写 80 或 0.8 都当 80%。"""
    x = _num_arg(v, default, flag)
    return x / 100 if x > 1 else x


def run_all(a, quiet_note=False):
    today = today_of(a)
    per_min = _num_arg(getattr(a, "per_question_min", None), PER_MIN, "--per-question-min")
    if per_min > 20:
        raise hk.UserError(f"--per-question-min 一般 1 到 3 分钟，写 {per_min} 太离谱了")
    weak_below = _ratio_arg(getattr(a, "weak_below", None), WEAK_BELOW, "--weak-below")
    if weak_below >= 1:
        raise hk.UserError("--weak-below 要小于 100%（比如 80 或 0.8）")

    bank_f, bank_sheet, bank_rows, bank_hrow, bank_cols = load_bank(a)
    recs = parse_bank(bank_rows, bank_hrow, bank_cols, today)
    if not recs:
        raise hk.UserError(f"「{bank_sheet}」里只有表头，没有题目记录；先跑 sample 看看表该怎么填")
    res = analyze(recs, today, weak_below)

    plan_f, plan_sheet, plan_rows, plan_hrow, plan_cols = load_plan(a, bank_f)
    plans = parse_plan(plan_rows, plan_hrow, plan_cols)
    if not plans:
        raise hk.UserError(f"「{plan_sheet}」里只有表头，没有考试计划；先跑 sample 看看表该怎么填")
    sched, daily, plan_probs = build_schedule(plans, res["by_subject"], today, per_min)

    all_probs = sorted(res["problems"] + plan_probs,
                       key=lambda p: ({"✘": 0, "⚠": 1, "·": 2}[p["lv"]], p["row"] or 0))
    res["problems"] = all_probs

    out_dir = Path(a.out_dir).expanduser() if getattr(a, "out_dir", None) else Path.cwd()
    xls1 = hk.new_path(out_dir / "正确率表.xlsx")
    xls2 = hk.new_path(out_dir / "薄弱清单.xlsx")
    xls3 = hk.new_path(out_dir / "排期表.xlsx")
    meta = {
        "today": today, "per_min": per_min, "weak_below": weak_below,
        "note": (f"数据来源：{bank_f.name}（工作表「{bank_sheet}」）+ {plan_f.name}"
                 f"（工作表「{plan_sheet}」）；基准日 {fmt_d(today)}"),
    }
    build_rates(xls1, res, meta)
    build_weak(xls2, res, meta)
    build_plan(xls3, sched, daily, meta)

    print(f"读表：{bank_f.name}（工作表「{bank_sheet}」），认出 {len(bank_cols)} 列："
          + "、".join(BANK_NAME[r] for r in BANK_ORDER if r in bank_cols))
    print(f"读表：{plan_f.name}（工作表「{plan_sheet}」），认出 {len(plan_cols)} 列："
          + "、".join(PLAN_NAME[r] for r in PLAN_ORDER if r in plan_cols))
    print(f"\n一、总览（基准日 {fmt_d(today)}）")
    rows = []
    for s in SUBJECTS:
        v = res["by_subject"].get(s)
        if not v:
            continue
        rows.append([s, v["total"], v["done"], v["right"], v["wrong"],
                     pct(v["rate"]), pct(v["finish"]), v["left"]])
    if rows:
        print_table(["科目", "题目数", "已做", "正确", "错题", "正确率", "完成率", "剩余"], rows)
    else:
        print("  没有认得出科目的行。")

    print(f"\n二、薄弱章节（正确率 < {pct(weak_below)}，前 {WEAK_TOP}）")
    rows = []
    for i, ((s, ch), v) in enumerate(res["weak"], 1):
        rows.append([i, s, ch, pct(v["rate"]), v["done"], v["wrong"], v["left"]])
    if rows:
        print_table(["#", "科目", "章节", "正确率", "已做", "错题", "剩余"], rows)
    else:
        print("  没有低于阈值的章节。")

    print("\n三、考试排期")
    rows = []
    for s in sched:
        rows.append([s["subject"], fmt_d(s["exam"]), f"{s['days']} 天", s["left"], s["daily"],
                     f"{float(s['need']):g} 分钟", f"{float(s['avail']):g} 分钟", s["status"]])
    if rows:
        print_table(["科目", "考试日期", "剩余", "剩余题量", "每日题量", "所需", "可用", "判定"], rows)
    else:
        print("  没有能排期的科目。")

    print("\n四、错题复习节点（练习后第 1/3/7/15 天）")
    rows = []
    for r in res["reviews"][:8]:
        nxt = next((n for n in r["nodes"] if n["status"] in ("今天复习", "待复习")), None)
        rows.append([r["subject"], r["chapter"], r["wrong"], fmt_d(r["last"]),
                     "—" if nxt is None else f"{fmt_d(nxt['date'])}（第 {nxt['day']} 天）"])
    if rows:
        print_table(["科目", "章节", "错题数", "最近练习", "下一个复习日"], rows)
        if len(res["reviews"]) > 8:
            print(f"  （还有 {len(res['reviews']) - 8} 条，见「薄弱清单」）")
    else:
        print("  没有错题，或者最近练习日期没填。")

    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    print(f"\n五、数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    for p in res["problems"][:10]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where}　{p['what']}")
    if len(res["problems"]) > 10:
        print(f"  （还有 {len(res['problems']) - 10} 条，见「正确率表.xlsx」的「数据检查」）")
    if not res["problems"]:
        print("  没发现问题。")

    print("\n已生成：")
    print(f"  {xls1}")
    print("    按科目 + 按章节 + 明细 + 口径说明")
    print(f"  {xls2}")
    print("    薄弱章节（前 5）+ 错题复习节点（1/3/7/15 天）+ 说明")
    print(f"  {xls3}")
    print("    排期（每日题量、所需分钟、能完成/偏紧/来不及）+ 每日计划 + 口径说明")
    if not quiet_note:
        print("\n改过表之后重新跑，同名文件不覆盖，会自动加 _2。"
              "考试日期以交管平台预约为准，能挤多少分钟按自己实际填。")
    return 0


def cmd_report(a):
    return run_all(a)


def cmd_check(a):
    if not getattr(a, "file", None):
        return builtin_check()
    print("体检模式：读表、算数、出三份表，并把发现的问题列出来\n")
    rc = run_all(a, quiet_note=True)
    if rc == 0:
        print("\n体检完成：上面「五、数据检查」里 ✘ 是必须改的，改完重跑一次。")
    return rc


def _chk(fails, cond, msg):
    print(("  ✔ " if cond else "  ✘ ") + msg)
    if not cond:
        fails.append(msg)


def builtin_check():
    """内置例子自检：算得对不对，不依赖任何文件"""
    print("内置例子自检（驾考刷题计划与错题本）")
    fails = []
    today = date(2026, 12, 7)

    def R(row, subject, chapter, qtype="单选", total=0, done=0, right=0, wrong=0,
          last="2026-12-03"):
        lr = parse_date(last) if last else None
        return {"row": row, "subject": parse_subject(subject), "subject_raw": subject,
                "chapter": chapter, "qtype": parse_qtype(qtype), "qtype_raw": qtype,
                "total": parse_int(total), "total_raw": str(total),
                "done": parse_int(done), "done_raw": str(done),
                "right": parse_int(right), "right_raw": str(right),
                "wrong": parse_int(wrong), "wrong_raw": str(wrong),
                "last": lr, "last_raw": last or ""}

    def P(row, subject, exam, minutes):
        return {"row": row, "subject": parse_subject(subject), "subject_raw": subject,
                "exam": parse_date(exam), "exam_raw": exam,
                "minutes": parse_int(minutes), "minutes_raw": str(minutes)}

    def has(probs, lv, kw):
        return any(p["lv"] == lv and kw in p["what"] for p in probs)

    print("\n例子 1：正确率、完成率、剩余题量（按科目 / 按章节合并后再算）")
    recs = [
        R(4, "科目一", "交通信号", "单选", 400, 300, 210, 90, "2026-12-03"),
        R(5, "科目一", "交通信号", "多选", 100, 100, 60, 40, "2026-12-03"),
        R(6, "科目一", "道路交通安全法律法规", "单选", 500, 500, 450, 50, "2026-12-01"),
        R(7, "科目四", "安全文明驾驶常识", "多选", 400, 100, 73, 27, "2026-12-05"),
    ]
    r = analyze(recs, today)
    s1 = r["by_subject"]["科目一"]
    _chk(fails, s1["total"] == 1000 and s1["done"] == 900 and s1["right"] == 720,
         f"科目一 题目 1000、已做 900、正确 720（实际 {s1['total']}/{s1['done']}/{s1['right']}）")
    _chk(fails, pct(s1["rate"]) == "80.0%", f"科目一正确率 = 720 ÷ 900 = {pct(s1['rate'])}（应 80.0%）")
    _chk(fails, pct(s1["finish"]) == "90.0%", f"科目一完成率 = 900 ÷ 1000 = {pct(s1['finish'])}（应 90.0%）")
    _chk(fails, s1["left"] == 100, f"科目一剩余题量 = 1000 − 900 = {s1['left']}（应 100）")
    s4 = r["by_subject"]["科目四"]
    _chk(fails, pct(s4["rate"]) == "73.0%", f"科目四正确率 = 73 ÷ 100 = {pct(s4['rate'])}（应 73.0%）")
    _chk(fails, pct(s4["finish"]) == "25.0%", f"科目四完成率 = 100 ÷ 400 = {pct(s4['finish'])}（应 25.0%）")
    ch = r["by_chapter"][("科目一", "交通信号")]
    _chk(fails, ch["total"] == 500 and ch["done"] == 400 and pct(ch["rate"]) == "67.5%",
         f"交通信号合并两行：400 + 100 题，正确率 270 ÷ 400 = {pct(ch['rate'])}（应 67.5%）")
    _chk(fails, ch["left"] == 100, f"交通信号剩余 = 500 − 400 = {ch['left']}（应 100）")

    print("\n例子 2：薄弱章节（正确率 < 80%，从低到高取前 5）")
    _chk(fails, [k[1] for k, _ in r["weak"]] == ["交通信号", "安全文明驾驶常识"],
         f"两章低于 80%：交通信号 67.5%、安全文明 73.0%，顺序按正确率从低到高（实际 "
         f"{'、'.join(k[1] for k, _ in r['weak'])}）")
    _chk(fails, all(pct(v["rate"]) != "90.0%" for _, v in r["weak"]),
         "法律法规 90.0% 不算薄弱")
    many = [R(4 + i, "科目一", f"章节{i}", "单选", 100, 100, 10 * (i + 1), 100 - 10 * (i + 1))
            for i in range(7)]
    r2 = analyze(many, today)
    _chk(fails, len(r2["weak"]) == 5,
         f"7 章低于 80% 只取前 5（实际 {len(r2['weak'])}）")
    _chk(fails, [pct(v["rate"]) for _, v in r2["weak"]] == ["10.0%", "20.0%", "30.0%", "40.0%", "50.0%"],
         f"取正确率最低的 5 章：{'、'.join(pct(v['rate']) for _, v in r2['weak'])}")
    _chk(fails, all(pct(v["rate"]) not in ("60.0%", "80.0%") for _, v in r2["weak"]),
         "60.0% 和 80.0% 不进前 5（80.0% 本身不低于阈值）")

    print("\n例子 3：考试排期（剩余题量 ÷ 剩余天数，每题 1.2 分钟）")
    sched, daily, p3 = build_schedule(
        [P(10, "科目一", "2026-12-22", 90), P(11, "科目四", "2026-12-29", 15),
         P(12, "科目二", "2026-12-09", 60)],
        dict(r["by_subject"], **{"科目二": {"total": 400, "done": 0, "right": 0,
                                           "wrong": 0, "left": 400, "chapters": {"倒车入库"},
                                           "rate": None, "finish": None}}),
        today)
    _chk(fails, not p3, f"三行计划都没问题（实际 {[x['what'] for x in p3]}）")
    k1 = next(s for s in sched if s["subject"] == "科目一")
    _chk(fails, k1["days"] == 15, f"科目一距考试 15 天（实际 {k1['days']}）")
    _chk(fails, k1["daily"] == 7, f"每日题量 = 100 ÷ 15 向上取整 = {k1['daily']}（应 7）")
    _chk(fails, str(k1["need"]) == "8.4", f"所需分钟 = 7 × 1.2 = {k1['need']}（应 8.4）")
    _chk(fails, k1["status"] == "能完成", f"8.4 ≤ 90 → {k1['status']}（应 能完成）")
    _chk(fails, str(k1["spare"]) == "81.6", f"富余 = 90 − 8.4 = {k1['spare']}（应 81.6）")
    k4 = next(s for s in sched if s["subject"] == "科目四")
    _chk(fails, k4["daily"] == 14, f"科目四每日题量 = 300 ÷ 22 向上取整 = {k4['daily']}（应 14）")
    _chk(fails, str(k4["need"]) == "16.8", f"科目四所需 16.8 分钟，可用 15（实际 {k4['need']}）")
    _chk(fails, k4["status"] == "偏紧", f"16.8 ≤ 15 × 1.2 = 18 → {k4['status']}（应 偏紧）")
    k2 = next(s for s in sched if s["subject"] == "科目二")
    _chk(fails, k2["daily"] == 200 and k2["status"] == "来不及",
         f"科目二 400 题 2 天 → 每天 {k2['daily']} 题、240 分钟 > 60 → {k2['status']}（应 来不及）")
    d1 = [d for d in daily if d["subject"] == "科目一"]
    _chk(fails, sum(d["n"] for d in d1) == 100 and len(d1) == 15,
         f"科目一 15 天排满 100 题（实际 {len(d1)} 天、{sum(d['n'] for d in d1)} 题）")
    _chk(fails, d1[0]["n"] == 7 and d1[-1]["n"] == 6,
         f"除不尽时前面几天多 1 题：第一天 {d1[0]['n']} 题、最后一天 {d1[-1]['n']} 题（应 7 / 6）")
    _chk(fails, d1[0]["date"] == date(2026, 12, 8) and d1[-1]["date"] == date(2026, 12, 22),
         f"排期从明天 2026-12-08 排到考试当天 2026-12-22（实际 {fmt_d(d1[0]['date'])}～{fmt_d(d1[-1]['date'])}）")

    print("\n例子 4：错题复习节点（最近练习后第 1/3/7/15 天）")
    rev = r["reviews"][0]
    _chk(fails, [fmt_d(n["date"]) for n in rev["nodes"]] ==
         ["2026-12-04", "2026-12-06", "2026-12-10", "2026-12-18"],
         f"12-03 练习 → {'、'.join(fmt_d(n['date']) for n in rev['nodes'])}")
    _chk(fails, [n["status"] for n in rev["nodes"]] ==
         ["已过，尽快补", "已过，尽快补", "待复习", "待复习"],
         f"基准日 12-07：第 1、3 天已过，第 7、15 天待复习（实际 "
         f"{'、'.join(n['status'] for n in rev['nodes'])}）")
    _chk(fails, all(n["n"] == 90 for n in rev["nodes"]), "每个节点复习 90 道错题（错题数）")
    _chk(fails, any(n["status"] == "今天复习" for n in
                    analyze([R(4, "科目一", "交通信号", "单选", 100, 100, 90, 10, "2026-12-06")],
                            today)["reviews"][0]["nodes"]),
         "12-06 练习、基准日 12-07 → 第 1 天节点是今天")

    print("\n例子 5：数据校验")
    r5 = analyze([
        R(4, "科目一", "交通信号", "单选", 100, 50, 55, 0, "2026-12-03"),
        R(5, "科目三", "道路驾驶技能", "单选", 120, 150, 140, 10, "2026-12-03"),
        R(6, "科目五", "综合复习", "单选", 100, 50, 45, 5, "2026-12-03"),
        R(7, "科目二", "倒车入库", "判断", 0, 0, 0, 0, ""),
        R(8, "科目一", "交通信号", "单选", 100, 50, 45, 5, "2026-12-03"),
    ], today)
    p5 = r5["problems"]
    _chk(fails, has(p5, "✘", "正确数 55 超过已做题数 50"), "正确数 > 已做数 → ✘")
    _chk(fails, has(p5, "✘", "已做题数 150 超过题目数 120"), "已做数 > 题目数 → ✘")
    _chk(fails, has(p5, "✘", "科目认不出：科目五"), "科目不认识 → ✘")
    _chk(fails, has(p5, "⚠", "题目数是 0"), "题目数为 0 → ⚠")
    _chk(fails, has(p5, "⚠", "最近练习日期为空"), "练习日期为空 → ⚠")
    _chk(fails, has(p5, "⚠", "章节重复"), "同科目同章节同题型出现两次 → ⚠")
    _chk(fails, all(p["row"] != 7 for p in p5 if "章节重复" in p["what"]),
         "章节重复只标在后出现的那一行")
    _chk(fails, r5["rows"][1]["left"] == 0, "已做超过题目时剩余题量按 0 算")
    _chk(fails, pct(r5["rows"][2]["rate"]) == "90.0%",
         f"科目认不出的行照常算正确率（科目五 45 ÷ 50 = {pct(r5['rows'][2]['rate'])}）")
    _chk(fails, "科目五" not in r5["by_subject"], "科目五不进按科目汇总")

    sched5, _, p6 = build_schedule(
        [P(10, "科目一", "", 90), P(11, "科目三", "2026-12-01", 90), P(12, "科目五", "2026-12-20", 60)],
        r5["by_subject"], today)
    _chk(fails, has(p6, "✘", "考试日期为空"), "考试日期为空 → ✘")
    _chk(fails, has(p6, "⚠", "早于今天"), "考试日期早于今天 → ⚠，不排期")
    _chk(fails, has(p6, "✘", "科目认不出"), "计划里的科目认不出 → ✘")
    _chk(fails, sched5 == [], "有问题的计划都不排期（实际排了 "
         f"{[s['subject'] for s in sched5]}）")

    print("\n例子 6：日期、科目、题型的写法")
    _chk(fails, parse_date("2026/12/5") == date(2026, 12, 5), "2026/12/5 认得出")
    _chk(fails, parse_date("2026年12月5日") == date(2026, 12, 5), "2026年12月5日 认得出")
    _chk(fails, parse_date("20261205") == date(2026, 12, 5), "20261205 认得出")
    _chk(fails, parse_date((date(2026, 12, 7) - EXCEL_EPOCH).days) == date(2026, 12, 7),
         "Excel 日期序列 认得出")
    _chk(fails, parse_subject("科一") == "科目一" and parse_subject("4") == "科目四",
         "科一、4 都认成科目一、科目四")
    _chk(fails, parse_qtype("判断题") == "判断" and parse_qtype("多项选择") == "多选",
         "判断题、多项选择 认得出")
    _chk(fails, parse_int("1,200") == 1200 and parse_int("90 分钟") == 90,
         "1,200、90 分钟 这种写法也认")
    _chk(fails, parse_int("很多") is False, "认不出的数字返回认不出，不乱猜")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：正确率、完成率、剩余题量、薄弱前 5、每日题量与判定、"
          "除不尽时多排 1 题、复习节点、各项校验、日期科目题型写法都对。")
    return 0


SAMPLE_ROWS = [
    # (科目, 章节, 题型, 题目数, 已做, 正确, 错题, 距今天数)
    ("科目一", "道路交通安全法律法规", "单选", 700, 700, 630, 70, -6),
    ("科目一", "交通信号", "单选", 350, 280, 196, 84, -4),
    ("科目一", "交通信号", "多选", 60, 40, 26, 14, -4),
    ("科目一", "安全行车常识", "判断", 240, 240, 204, 36, -5),
    ("科目一", "机动车驾驶证申领和使用", "单选", 180, 90, 54, 36, -3),
    ("科目一", "交通信号", "多选", 60, 50, 55, 0, -4),
    ("科目四", "安全文明驾驶常识", "多选", 400, 160, 112, 48, -2),
    ("科目四", "恶劣气象和复杂道路", "判断", 180, 180, 162, 18, -1),
    ("科目四", "紧急情况处置", "单选", 150, 60, 39, 21, -1),
    ("科目二", "倒车入库", "判断", 0, 0, 0, 0, None),
    ("科目五", "综合复习", "单选", 100, 50, 45, 5, -2),
    ("科目三", "道路驾驶技能", "单选", 120, 150, 140, 10, -3),
    ("科目一", "交通信号", "多选", 60, 50, 55, 0, -4),
]

SAMPLE_PLAN = [
    ("科目一", 15, 90),
    ("科目四", 22, 40),
    ("科目二", 2, 60),
    ("科目三", -2, 25),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = today_of(a)
    base_dir = Path(a.out).expanduser() if a.out else Path.cwd()
    if base_dir.suffix.lower() == ".xlsx":
        base_dir = base_dir.parent
    f1 = hk.new_path(base_dir / "题库记录.xlsx")
    f2 = hk.new_path(base_dir / "考试计划.xlsx")

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "题库记录"
    ws["A1"] = "题库记录（示例，数字都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["科目", "章节", "题型", "题目数", "已做题数", "正确数", "错题数", "最近练习日期"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE_ROWS, 4):
        subj, ch, typ, total, done, right, wrong, off = r
        last = "" if off is None else today + timedelta(days=off)
        for j, v in enumerate([subj, ch, typ, total, done, right, wrong, last], 1):
            c = ws.cell(i, j, v)
            if j == 8 and last != "":
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([9, 26, 9, 9, 10, 9, 9, 14], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "科目一、科目四、科目三正常；科目二只有一行占位；还有一行科目写成「科目五」。",
        "第 6 行（交通信号 多选）：正确数 55 超过已做题数 50。",
        "第 12 行（科目三）：已做题数 150 超过题目数 120。",
        "第 10 行（科目二 倒车入库）：题目数为 0，最近练习日期空着。",
        "第 11 行：科目写成「科目五」，认不出来。",
        "第 13 行：和第 6 行科目、章节、题型都一样，章节重复。",
        "跑 report 题库记录.xlsx --plan 考试计划.xlsx 看三份表；check 是不带文件的自检。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 78
    wb.save(str(f1))

    wb2 = Workbook()
    p = wb2.active
    p.title = "考试计划"
    p["A1"] = "考试计划（示例）"
    p["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["科目", "考试日期", "每日可用分钟"], 1):
        c = p.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, (subj, off, mins) in enumerate(SAMPLE_PLAN, 4):
        c = p.cell(i, 1, subj)
        c2 = p.cell(i, 2, today + timedelta(days=off))
        c2.number_format = "yyyy-mm-dd"
        p.cell(i, 3, mins)
    for j, w in enumerate([9, 14, 14], 1):
        p.column_dimensions[get_column_letter(j)].width = w
    p.freeze_panes = "A4"

    p2 = wb2.create_sheet("说明")
    p2["A1"] = "这份示例的考试安排"
    p2["A1"].font = Font(bold=True, size=12)
    for i, t in enumerate([
        f"科目一：{fmt_d(today + timedelta(days=15))} 考试，每天 90 分钟。",
        f"科目四：{fmt_d(today + timedelta(days=22))} 考试，每天 40 分钟。",
        f"科目二：{fmt_d(today + timedelta(days=2))} 考试，每天 60 分钟（题库里没题，判「已完成」）。",
        f"科目三：{fmt_d(today + timedelta(days=-2))} 考试，日期早于今天，会被标出来不排期。",
        "考试日期按交管平台实际预约结果填。",
    ], 3):
        p2.cell(i, 1, t)
    p2.column_dimensions["A"].width = 66
    wb2.save(str(f2))

    print(f"已存：{f1}（题库记录 13 行 + 说明）")
    print(f"已存：{f2}（考试计划 4 行 + 说明）")
    print("故意留的：正确数超已做 1 处、已做超题目 1 处、题目数为 0 1 行、科目认不出 1 行、"
          "章节重复 1 行、练习日期空 1 行、考试日期早于今天 1 行。")
    print("\n接着跑：report 题库记录.xlsx --plan 考试计划.xlsx")
    print("　　　　check（不带文件，内置例子自检）")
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
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="jiakao.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("report", help="出正确率表、薄弱清单、排期表三份 Excel")
    c.add_argument("file", help="题库记录（xlsx/csv）")
    c.add_argument("--plan", help="考试计划表（xlsx/csv），不给就找同目录的 考试计划.xlsx")
    c.add_argument("--sheet", help="题库记录在 Excel 的第几张表")
    c.add_argument("--plan-sheet", help="考试计划在 Excel 的第几张表")
    c.add_argument("--today", help="基准日（默认今天），试数据、复算时用")
    c.add_argument("--per-question-min", default=str(PER_MIN),
                   help=f"每题折算多少分钟，默认 {PER_MIN}")
    c.add_argument("--weak-below", default="80",
                   help="正确率低于多少算薄弱，默认 80（也可以写 0.8）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件=内置例子自检；带文件=体检并出表")
    c.add_argument("file", nargs="?", help="题库记录（不给就跑内置例子）")
    c.add_argument("--plan", help="考试计划表")
    c.add_argument("--sheet")
    c.add_argument("--plan-sheet")
    c.add_argument("--today")
    c.add_argument("--per-question-min", default=str(PER_MIN))
    c.add_argument("--weak-below", default="80")
    c.add_argument("--out-dir")

    c = s.add_parser("sample", help="造示例：题库记录.xlsx + 考试计划.xlsx（含故意留的问题）")
    c.add_argument("--out", help="存到哪个文件或哪个目录")
    c.add_argument("--today", help="示例日期按哪天排（默认今天）")
    return hk.run(p, {"report": cmd_report, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
