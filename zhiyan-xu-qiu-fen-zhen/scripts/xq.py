"""需求分诊与排期：读需求清单（编号、来源、标题、提出人、提出日、类型、影响用户数、价值分、
工作量人天、依赖编号、状态），算优先级分 = 价值分 ÷ 工作量，按价值线、工作量线分四象限，
查重复需求、标题为空、价值分越界、工作量为负、状态不认识、依赖编号不存在、依赖成环、
超期未处理、影响用户数为负；按来源、类型、状态汇总，按优先级出排期建议。
出需求分诊表、四象限、排期建议三份 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import difflib
import io
import re
import sys
import unicodedata
from collections import Counter
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("分诊只按表里的价值和工时算：优先级分 = 价值分 ÷ 工作量，象限按价值线、工作量线划分。"
            "真实成本、上线窗口、对客户的承诺，表里没有，要人来定。")

SOURCES = ("客户", "内部", "客服", "销售", "监控")
KINDS = ("需求", "缺陷", "优化")
STATUSES = ("待评估", "已排期", "开发中", "已完成", "已关闭")
TODO = ("待评估", "已排期")          # 还没排上、还在等的状态，用来算超期
OPEN_ST = ("待评估", "已排期", "开发中")

EFFORT_MIN = Decimal("0.5")           # 工作量 0 或空时按 0.5 人天计
VALUE_LINE = Decimal("4")             # 价值分 ≥ 4 算高价值（1–5 分制）
EFFORT_LINE = Decimal("5")            # 工作量 > 5 人天算高工作量
STALE_DAYS = 90

QUAD_ORDER = ("先做", "规划", "顺手做", "不做", "待补")
QUAD_MEAN = {
    "先做": "价值高、工作量低——马上排，先吃掉",
    "规划": "价值高、工作量大——进规划，拆小步分期做",
    "顺手做": "价值低、工作量低——有空顺手带上，别单独立项",
    "不做": "价值低、工作量大——不做，写清理由关掉",
    "待补": "价值分或工作量缺失/不合法——先补数据再分诊",
}

# ---------- 表头 ----------

REQ_ALIASES = {
    "no": ("编号", "需求编号", "需求id", "id", "单号", "工单号", "需求单号", "序号"),
    "source": ("来源", "渠道", "需求来源", "提出渠道", "来源渠道", "需求渠道", "来源系统"),
    "title": ("标题", "需求标题", "需求名称", "标题摘要", "需求内容", "需求描述", "内容", "描述", "事项"),
    "requester": ("提出人", "提交人", "申请人", "需求人", "提出者", "记录人", "提出部门", "联系人"),
    "date": ("提出日", "提出日期", "提交日期", "登记日期", "创建日期", "创建时间", "日期"),
    "kind": ("类型", "需求类型", "类别", "分类", "工单类型"),
    "users": ("影响用户数", "影响用户", "用户数", "影响人数", "影响面", "影响客户数", "影响客户"),
    "value": ("价值分", "价值评分", "业务价值", "价值", "价值等级", "评分"),
    "effort": ("工作量人天", "工作量", "人天", "预估工时", "工时", "预估人天", "开发人天", "人力"),
    "dep": ("依赖编号", "依赖", "前置编号", "前置需求", "依赖需求", "依赖项", "前置"),
    "status": ("状态", "需求状态", "处理状态", "当前状态", "进展", "进度"),
}
REQ_ORDER = ["no", "title", "source", "kind", "status", "requester", "date",
             "users", "value", "effort", "dep"]
REQ_NAME = {"no": "编号", "title": "标题", "source": "来源", "kind": "类型", "status": "状态",
            "requester": "提出人", "date": "提出日", "users": "影响用户数", "value": "价值分",
            "effort": "工作量人天", "dep": "依赖编号"}

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
NUM_RE = re.compile(r"[-+]?\d+(?:\.\d+)?")
EXCEL_EPOCH = date(1899, 12, 30)


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s　]+", "", s)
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


def score_req(cols):
    if "title" not in cols and "no" not in cols:
        return -1
    return (len(cols) + (3 if "title" in cols else 0) + (2 if "value" in cols else 0)
            + (2 if "effort" in cols else 0) + (1 if "status" in cols else 0))


def find_req_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, REQ_ALIASES, REQ_ORDER)
        sc = score_req(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


def load_book(f, sheet=None):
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
    s = str(v).strip()
    m = DATE_RE.search(s)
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
        return Decimal(str(v))
    s = str(v).strip().replace(",", "").replace("，", "")
    if not s:
        return None
    m = NUM_RE.search(s)
    if not m:
        return None
    try:
        return Decimal(m.group(0))
    except InvalidOperation:
        return None


def dec(v, name):
    try:
        return Decimal(str(v).strip())
    except (InvalidOperation, ValueError):
        raise hk.UserError(f"{name} 要写数字（比如 4 或 4.5）：{v}")


def g(x, nd=2):
    """数字显示：去掉没用的 0"""
    if x is None:
        return ""
    q = Decimal(x).quantize(Decimal("1." + "0" * nd), rounding=ROUND_HALF_UP)
    s = f"{q:.{nd}f}".rstrip("0").rstrip(".")
    if (not s or s == "0") and Decimal(x) != 0:      # 0.0001 这种别显示成 0
        return f"{float(Decimal(x)):g}"
    return s or "0"


def fmt_d(d):
    return "" if d is None else d.isoformat()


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


# ---------- 读表 ----------

def parse_reqs(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]

        def raw(role):
            j = cols.get(role)
            if j is None or j >= len(r):
                return None
            v = r[j]
            if isinstance(v, str):
                v = v.strip()
            return v

        vals = {k: raw(k) for k in REQ_ORDER}
        if all(v in (None, "") for v in vals.values()):
            continue
        out.append({
            "row": i + 1,
            "no": str(vals["no"]) if vals["no"] not in (None, "") else "",
            "title": str(vals["title"]) if vals["title"] not in (None, "") else "",
            "source": str(vals["source"]) if vals["source"] not in (None, "") else "",
            "kind": str(vals["kind"]) if vals["kind"] not in (None, "") else "",
            "status": str(vals["status"]) if vals["status"] not in (None, "") else "",
            "requester": str(vals["requester"]) if vals["requester"] not in (None, "") else "",
            "date": parse_date(vals["date"]),
            "date_raw": "" if vals["date"] is None else str(vals["date"]),
            "users": parse_num(vals["users"]),
            "value": parse_num(vals["value"]),
            "effort": parse_num(vals["effort"]),
            "dep": str(vals["dep"]) if vals["dep"] not in (None, "") else "",
            "score": None, "quad": "待补", "days": None, "stale": False, "issues": [],
        })
    return out


def norm_title(s):
    s = str(s or "").lower()
    s = re.sub(r"[\s　]+", "", s)
    s = re.sub(r"[()（）\[\]【】{}「」『』<>《》,，.。;；:：!！?？/、\\|_\-—~·\"'“”‘’*#]+", "", s)
    return s


# ---------- 算 ----------

def analyze(reqs, base, value_line, effort_line, stale_days, top):
    problems = []

    def add(lv, no, row, what, fix):
        problems.append({"lv": lv, "no": no, "row": row, "what": what, "fix": fix})

    byid, duped = {}, set()
    for r in reqs:
        if not r["no"]:
            add("⚠", "", r["row"], "编号空着", "补一个唯一编号，别的需求要靠它写依赖")
            continue
        if r["no"] in byid:
            add("⚠", r["no"], r["row"], f"编号和第 {byid[r['no']]['row']} 行重复", "编号要唯一，改成新号")
            duped.add(r["no"])
            continue
        byid[r["no"]] = r

    # 依赖是否存在
    for r in reqs:
        if r["dep"] and r["dep"] not in byid:
            add("✘", r["no"], r["row"], f"依赖的编号「{r['dep']}」在表里找不到", "改成正确的编号，或把这条依赖去掉")
            r["issues"].append("依赖不存在")

    # 依赖成环：自引用、两两互引、更长的环
    cycles = {}
    for r in reqs:
        start = r["no"]
        if not start or start not in byid:
            continue
        path, seen = [start], {start}
        cur = r["dep"]
        while cur:
            if cur == start:
                nodes = frozenset(path)
                if nodes not in cycles:
                    cycles[nodes] = {"no": start, "row": r["row"], "nodes": list(path),
                                     "path": " → ".join(path + [start])}
                break
            if cur not in byid or cur in seen:
                break
            path.append(cur)
            seen.add(cur)
            cur = byid[cur]["dep"]
    for c in cycles.values():
        add("✘", c["no"], c["row"], f"依赖成环：{c['path']}",
            "打断其中一条依赖，让其中一个先能独立交付")
        for n in c["nodes"]:
            if n in byid and "依赖成环" not in byid[n]["issues"]:
                byid[n]["issues"].append("依赖成环")

    # 逐条体检 + 打分
    for r in reqs:
        v, e = r["value"], r["effort"]
        if r["title"] == "":
            add("✘", r["no"], r["row"], "标题空着", "写一句人话：谁、要什么、解决什么问题")
        if r["status"] == "":
            add("✘", r["no"], r["row"], "状态空着", f"填 {'/'.join(STATUSES)} 之一")
            r["issues"].append("状态空")
        elif r["status"] not in STATUSES:
            add("✘", r["no"], r["row"], f"状态「{r['status']}」不认识",
                f"只认 {'/'.join(STATUSES)}，改成其中一个")
            r["issues"].append("状态不认识")
        if r["source"] and r["source"] not in SOURCES:
            add("⚠", r["no"], r["row"], f"来源「{r['source']}」不认识",
                f"只认 {'/'.join(SOURCES)}，拿不准就归到「内部」")
            r["issues"].append("来源不认识")
        if r["kind"] and r["kind"] not in KINDS:
            add("⚠", r["no"], r["row"], f"类型「{r['kind']}」不认识",
                f"只认 {'/'.join(KINDS)}")
            r["issues"].append("类型不认识")
        if r["date"] is None:
            add("⚠", r["no"], r["row"],
                "提出日空着或认不出" + (f"（原值「{r['date_raw']}」）" if r["date_raw"] else ""),
                "写成 2026-12-05 这种格式，超期要靠它算")
        elif r["date"] > base:
            add("⚠", r["no"], r["row"], f"提出日 {fmt_d(r['date'])} 在今天之后", "核对是不是写错了年份")
        if r["users"] is not None and r["users"] < 0:
            add("⚠", r["no"], r["row"], f"影响用户数 {g(r['users'])} 是负数", "改成 0 或实际人数")
            r["issues"].append("用户数为负")

        if v is None:
            add("⚠", r["no"], r["row"], "价值分空着", "按 1–5 打分：能拉新/止损最高，锦上添花最低")
            r["issues"].append("缺价值分")
        elif v < 1 or v > 5:
            add("✘", r["no"], r["row"], f"价值分 {g(v)} 不在 1–5 之间", "超过 5 的按 5 记，或改成 1–5 的分")
            r["issues"].append("价值分越界")

        if e is None:
            add("⚠", r["no"], r["row"], "工作量空着，按 0.5 人天计",
                "补上预估人天；0.5 会把优先级分抬得很高，排期前先确认")
            r["issues"].append("缺工作量")
        elif e < 0:
            add("✘", r["no"], r["row"], f"工作量 {g(e)} 人天是负数", "改成实际预估人天，没估就留空")
            r["issues"].append("工作量为负")
        elif e == 0:
            add("⚠", r["no"], r["row"], "工作量写的是 0，按 0.5 人天计",
                "改掉 0：要么是漏填，要么是根本不用做")
            r["issues"].append("工作量为 0")

        # 未处理天数
        if r["date"] is not None and r["status"] in TODO:
            days = (base - r["date"]).days
            r["days"] = days
            if days > stale_days:
                r["stale"] = True
                add("⚠", r["no"], r["row"],
                    f"挂了 {days} 天还没动（状态 {r['status']}），超过 {stale_days} 天",
                    "要么这周排进去，要么关掉并写清不做的理由")
                r["issues"].append("超期未处理")
        elif r["date"] is not None and r["status"] in ("开发中", "已完成", "已关闭"):
            r["days"] = (base - r["date"]).days

        # 优先级分
        if v is not None and 1 <= v <= 5 and (e is None or e >= 0):
            e_use = e if (e is not None and e > 0) else EFFORT_MIN
            r["score"] = (v / e_use).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            hi_v = v >= value_line
            hi_e = e_use > effort_line
            if hi_v and not hi_e:
                r["quad"] = "先做"
            elif hi_v and hi_e:
                r["quad"] = "规划"
            elif not hi_v and not hi_e:
                r["quad"] = "顺手做"
            else:
                r["quad"] = "不做"

    # 重复需求：标题去空格去标点后相同 = 完全重复；相似度够高 = 高度相似
    cand = [r for r in reqs if norm_title(r["title"])]
    for r in cand:
        r["_nt"] = norm_title(r["title"])
    first = {}
    flagged = set()
    for r in cand:
        t = r["_nt"]
        if t in first:
            f0 = first[t]
            add("⚠", r["no"], r["row"],
                f"和「{f0['no'] or '第 %d 行' % f0['row']}」标题一模一样：{r['title'][:24]}",
                "合并成一条，或者把差异写进标题/描述里")
            r["issues"].append("重复需求")
            flagged.add(r["row"])
        else:
            first[t] = r
    uniq = [r for r in cand if r["row"] not in flagged]
    if len(uniq) <= 800:
        pairs = []
        for i in range(len(uniq)):
            for j in range(i + 1, len(uniq)):
                a, b = uniq[i]["_nt"], uniq[j]["_nt"]
                if a == b:
                    continue
                la, lb = len(a), len(b)
                if min(la, lb) / max(la, lb) < 0.7:
                    continue
                sm = difflib.SequenceMatcher(None, a, b)
                if sm.quick_ratio() < 0.8:
                    continue
                ratio = sm.ratio()
                hit = ratio >= 0.8 and min(la, lb) >= 6
                if not hit and min(la, lb) >= 6 and (a in b or b in a) and ratio >= 0.75:
                    hit = True
                if hit:
                    pairs.append((i, j, ratio))
        for i, j, ratio in pairs[:40]:
            a, b = uniq[i], uniq[j]
            add("⚠", b["no"], b["row"],
                f"和「{a['no'] or '第 %d 行' % a['row']}」高度相似（{ratio * 100:.0f}%）："
                f"{a['title'][:18]} / {b['title'][:18]}",
                "确认是不是同一件事；是就合并，不是就把区别写清楚")
            b["issues"].append(f"疑似重复 {ratio * 100:.0f}%")
        if len(pairs) > 40:
            add("·", "", 0, f"另有 {len(pairs) - 40} 对标题疑似重复没列出来", "把标题收一收再跑")

    for r in reqs:
        if r["title"] == "" and "标题空" not in r["issues"]:
            r["issues"].append("标题空")

    # 汇总
    def bucket(getter, keys):
        b = {}
        for k in keys:
            b[k] = []
        for r in reqs:
            v = getter(r) or "（空）"
            b.setdefault(v, []).append(r)
        return [(k, b[k]) for k in list(keys) + sorted(k for k in b if k not in keys) if b.get(k)]

    def stat(group):
        n = len(group)
        vals = [r["value"] for r in group if r["value"] is not None and 1 <= r["value"] <= 5]
        effs = [r["effort"] for r in group if r["effort"] is not None and r["effort"] > 0]
        scs = [r["score"] for r in group if r["score"] is not None]
        users = sum((r["users"] for r in group if r["users"] is not None), Decimal("0"))
        return {
            "n": n,
            "avg_value": (sum(vals) / len(vals)).quantize(Decimal("0.01")) if vals else None,
            "avg_effort": (sum(effs) / len(effs)).quantize(Decimal("0.01")) if effs else None,
            "avg_score": (sum(scs) / len(scs)).quantize(Decimal("0.01")) if scs else None,
            "open": sum(1 for r in group if r["status"] in OPEN_ST),
            "stale": sum(1 for r in group if r["stale"]),
            "users": users,
        }

    by_source = [(k, stat(v)) for k, v in bucket(lambda r: r["source"], SOURCES)]
    by_kind = [(k, stat(v)) for k, v in bucket(lambda r: r["kind"], KINDS)]
    by_status = [(k, stat(v)) for k, v in bucket(lambda r: r["status"], STATUSES)]

    quad = {k: [] for k in QUAD_ORDER}
    for r in reqs:
        quad[r["quad"]].append(r)

    ranked = sorted([r for r in reqs if r["score"] is not None],
                    key=lambda r: (r["status"] in ("已完成", "已关闭"),
                                   -r["score"], -(r["users"] or 0),
                                   fmt_d(r["date"]) or "9999", r["no"]))
    ranking = ranked[:max(top, 0)]

    counts = Counter(p["lv"] for p in problems)
    return {
        "rows": reqs,
        "problems": problems,
        "counts": {"✘": counts.get("✘", 0), "⚠": counts.get("⚠", 0), "·": counts.get("·", 0)},
        "by_source": by_source, "by_kind": by_kind, "by_status": by_status,
        "quad": quad, "ranking": ranking, "ranked": ranked,
        "total_effort": sum((r["effort"] if (r["effort"] is not None and r["effort"] > 0) else EFFORT_MIN)
                            for r in ranking),
        "base": base, "vline": value_line, "eline": effort_line, "stale_days": stale_days,
    }


# ---------- Excel ----------

def styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B0B0B0")
    return {
        "head": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "blue": PatternFill("solid", fgColor="DDEBF7"),
        "gray": PatternFill("solid", fgColor="F2F2F2"),
        "box": Border(left=thin, right=thin, top=thin, bottom=thin),
        "center": Alignment(horizontal="center", vertical="center"),
        "wrap": Alignment(vertical="top", wrap_text=True),
        "bold": Font(bold=True),
        "title": Font(bold=True, size=12),
    }


def head_row(ws, r, head, st):
    for j, h in enumerate(head, 1):
        c = ws.cell(r, j, h)
        c.font = st["bold"]
        c.fill = st["head"]
        c.alignment = st["center"]
        c.border = st["box"]


def widths(ws, ws_widths):
    from openpyxl.utils import get_column_letter
    for j, w in enumerate(ws_widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def build_triage(out, res, meta):
    from openpyxl import Workbook

    st = styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "分诊明细"
    ws["A1"] = (f"需求分诊明细（共 {len(res['rows'])} 条；优先级分 = 价值分 ÷ 工作量，"
                f"工作量 0 或空按 {g(EFFORT_MIN)} 人天计）")
    ws["A1"].font = st["title"]
    ws["A2"] = meta["note"]
    ws["A2"].alignment = st["wrap"]
    ws.merge_cells("A2:Q2")

    head = ["序号", "编号", "标题", "来源", "类型", "状态", "提出人", "提出日",
            "影响用户数", "价值分", "工作量（人天）", "优先级分", "象限",
            "依赖编号", "未处理天数", "备注"]
    head_row(ws, 3, head, st)
    qfill = {"先做": st["green"], "规划": st["blue"], "顺手做": st["gray"], "不做": st["yellow"]}
    for i, r in enumerate(res["rows"], 1):
        row = i + 3
        vals = [i, r["no"], r["title"], r["source"], r["kind"], r["status"], r["requester"],
                fmt_d(r["date"]), float(r["users"]) if r["users"] is not None else "",
                float(r["value"]) if r["value"] is not None else "",
                float(r["effort"]) if r["effort"] is not None else "",
                float(r["score"]) if r["score"] is not None else "",
                r["quad"], r["dep"], r["days"] if r["days"] is not None else "",
                "；".join(r["issues"])]
        for j, v in enumerate(vals, 1):
            c = ws.cell(row, j, v)
            c.border = st["box"]
            c.alignment = st["center"] if j in (1, 4, 5, 6, 8, 9, 10, 11, 12, 13, 14, 15) else st["wrap"]
        if r["quad"] in qfill:
            ws.cell(row, 13).fill = qfill[r["quad"]]
        if r["issues"]:
            ws.cell(row, 16).fill = st["red"] if any(
                k in " ".join(r["issues"]) for k in
                ("越界", "为负", "不认识", "标题空", "状态空", "依赖不存在", "依赖成环")) else st["yellow"]
        if r["stale"]:
            for j in range(1, len(head) + 1):
                if not ws.cell(row, j).fill.fgColor.rgb or ws.cell(row, j).fill.fgColor.rgb == "00000000":
                    ws.cell(row, j).fill = st["yellow"]
    widths(ws, [6, 12, 34, 8, 8, 9, 9, 12, 10, 8, 12, 9, 9, 12, 11, 30])
    ws.freeze_panes = "A4"

    # 汇总
    ws2 = wb.create_sheet("汇总")
    ws2["A1"] = "按来源、类型、状态汇总"
    ws2["A1"].font = st["title"]
    h2 = ["分组", "项", "条数", "占比", "平均价值分", "平均工作量", "平均优先级分",
          "未完成", "超期", "影响用户数合计"]
    r0 = 3
    total = len(res["rows"])
    for title, data, tag in (("按来源", res["by_source"], "来源"),
                             ("按类型", res["by_kind"], "类型"),
                             ("按状态", res["by_status"], "状态")):
        ws2.cell(r0, 1, title).font = st["bold"]
        r0 += 1
        head_row(ws2, r0, h2, st)
        r0 += 1
        for k, s in data:
            vals = [tag, k, s["n"], f"{s['n'] / total * 100:.1f}%" if total else "",
                    float(s["avg_value"]) if s["avg_value"] is not None else "",
                    float(s["avg_effort"]) if s["avg_effort"] is not None else "",
                    float(s["avg_score"]) if s["avg_score"] is not None else "",
                    s["open"], s["stale"], float(s["users"])]
            for j, v in enumerate(vals, 1):
                c = ws2.cell(r0, j, v)
                c.border = st["box"]
                c.alignment = st["center"] if j != 2 else st["wrap"]
            if s["stale"]:
                ws2.cell(r0, 9).fill = st["yellow"]
            r0 += 1
        r0 += 1
    widths(ws2, [9, 14, 7, 8, 11, 11, 12, 8, 7, 14])

    # 问题清单
    ws3 = wb.create_sheet("问题清单")
    ws3["A1"] = (f"问题清单（✘ {res['counts']['✘']} 条必须改、⚠ {res['counts']['⚠']} 条留意、"
                 f"· {res['counts']['·']} 条看一眼）")
    ws3["A1"].font = st["title"]
    head_row(ws3, 2, ["序号", "级别", "编号", "行号", "问题", "怎么改"], st)
    order = {"✘": 0, "⚠": 1, "·": 2}
    probs = sorted(enumerate(res["problems"]), key=lambda x: (order.get(x[1]["lv"], 9), x[0]))
    for i, (_, p) in enumerate(probs, 1):
        row = i + 2
        for j, v in enumerate([i, p["lv"], p["no"], p["row"] or "", p["what"], p["fix"]], 1):
            c = ws3.cell(row, j, v)
            c.border = st["box"]
            c.alignment = st["center"] if j in (1, 2, 4) else st["wrap"]
        ws3.cell(row, 2).fill = st["red"] if p["lv"] == "✘" else (
            st["yellow"] if p["lv"] == "⚠" else st["gray"])
    widths(ws3, [6, 6, 12, 6, 56, 40])
    ws3.freeze_panes = "A3"
    if not res["problems"]:
        ws3.cell(3, 1, "没查出问题：表填得挺规整")
    wb.save(str(out))


def build_quadrant(out, res, meta):
    from openpyxl import Workbook

    st = styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "四象限"
    ws["A1"] = (f"价值 × 工作量四象限（价值线 {g(res['vline'])} 分、工作量线 {g(res['eline'])} 人天；"
                f"共 {len(res['rows'])} 条）")
    ws["A1"].font = st["title"]
    ws["A2"] = ("先做 = 价值高、工作量低；规划 = 价值高、工作量大；"
                "顺手做 = 价值低、工作量低；不做 = 价值低、工作量大。")
    ws["A2"].alignment = st["wrap"]
    ws.merge_cells("A2:F2")

    q = res["quad"]
    r0 = 4
    ws.cell(r0, 1, "价值 ＼ 工作量").font = st["bold"]
    head_row(ws, r0, ["价值 ＼ 工作量",
                      f"低工作量（≤ {g(res['eline'])} 人天）",
                      f"高工作量（> {g(res['eline'])} 人天）"], st)
    r0 += 1
    left = [("高价值（≥ %s 分）" % g(res["vline"]), "先做", "规划"),
            ("低价值（< %s 分）" % g(res["vline"]), "顺手做", "不做")]
    for label, q1, q2 in left:
        ws.cell(r0, 1, label).font = st["bold"]
        ws.cell(r0, 1).border = st["box"]
        for j, name in ((2, q1), (3, q2)):
            c = ws.cell(r0, j, f"{name}（{len(q[name])} 条）")
            c.font = st["bold"]
            c.fill = {"先做": st["green"], "规划": st["blue"],
                      "顺手做": st["gray"], "不做": st["yellow"]}[name]
            c.alignment = st["center"]
            c.border = st["box"]
        r0 += 1
    r0 += 1
    ws.cell(r0, 1, f"待补（{len(q['待补'])} 条）：价值分或工作量缺失、不合法，先补数据再分诊").font = st["bold"]
    r0 += 2

    head = ["序号", "编号", "标题", "价值分", "工作量（人天）", "优先级分", "状态"]
    for name in QUAD_ORDER:
        items = sorted(q[name], key=lambda r: (-(r["score"] or 0), r["no"]))
        ws.cell(r0, 1, f"【{name}】{QUAD_MEAN[name]}——{len(items)} 条").font = st["bold"]
        r0 += 1
        head_row(ws, r0, head, st)
        r0 += 1
        if not items:
            ws.cell(r0, 1, "（没有）").alignment = st["wrap"]
            r0 += 2
            continue
        for i, r in enumerate(items, 1):
            for j, v in enumerate([i, r["no"], r["title"],
                                   float(r["value"]) if r["value"] is not None else "",
                                   float(r["effort"]) if r["effort"] is not None else "",
                                   float(r["score"]) if r["score"] is not None else "",
                                   r["status"]], 1):
                c = ws.cell(r0, j, v)
                c.border = st["box"]
                c.alignment = st["center"] if j != 3 else st["wrap"]
            r0 += 1
        r0 += 1
    widths(ws, [24, 12, 40, 9, 13, 10, 10])
    wb.save(str(out))


def build_ranking(out, res, meta):
    from openpyxl import Workbook

    st = styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "排期建议"
    ws["A1"] = (f"排期建议（按优先级分从高到低取前 {len(res['ranking'])} 个；"
                f"优先级分 = 价值分 ÷ 工作量）")
    ws["A1"].font = st["title"]
    ws["A2"] = meta["note"]
    ws["A2"].alignment = st["wrap"]
    ws.merge_cells("A2:N2")

    head = ["排位", "编号", "标题", "来源", "类型", "状态", "价值分", "工作量（人天）",
            "优先级分", "象限", "影响用户数", "累计工作量（人天）", "备注"]
    head_row(ws, 3, head, st)
    cum = Decimal("0")
    for i, r in enumerate(res["ranking"], 1):
        row = i + 3
        one = r["effort"] if (r["effort"] is not None and r["effort"] > 0) else EFFORT_MIN
        cum += one
        note = []
        if r["status"] in ("已完成", "已关闭"):
            note.append("已经做完/关了，排期时跳过")
        if r["stale"]:
            note.append("超期未处理")
        if r["dep"] and r["dep"] != r["no"]:
            note.append(f"等 {r['dep']} 先做")
        if "工作量为 0" in " ".join(r["issues"]):
            note.append("工作量按 0.5 计，先确认")
        if "缺工作量" in " ".join(r["issues"]):
            note.append("工作量空着，按 0.5 计")
        vals = [i, r["no"], r["title"], r["source"], r["kind"], r["status"],
                float(r["value"]), float(r["effort"]) if r["effort"] is not None else "",
                float(r["score"]), r["quad"], float(r["users"]) if r["users"] is not None else "",
                float(cum), "；".join(note)]
        for j, v in enumerate(vals, 1):
            c = ws.cell(row, j, v)
            c.border = st["box"]
            c.alignment = st["center"] if j != 3 and j != 13 else st["wrap"]
        if r["status"] in ("已完成", "已关闭"):
            for j in range(1, len(head) + 1):
                ws.cell(row, j).fill = st["gray"]
    widths(ws, [6, 12, 34, 8, 8, 9, 8, 12, 9, 9, 10, 14, 30])
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "怎么用这张表"
    ws2["A1"].font = st["title"]
    lines = [
        f"1. 优先级分 = 价值分 ÷ 工作量（人天），越大越该先做；工作量 0 或空按 {g(EFFORT_MIN)} 计，"
        "这类会被抬得很高，排期前先确认工时。",
        f"2. 四象限按价值线 {g(res['vline'])} 分、工作量线 {g(res['eline'])} 人天切："
        "先做优先、规划拆小、顺手做顺带、不做就关掉。",
        f"3. 前 {len(res['ranking'])} 个合计 {g(res['total_effort'])} 人天，对着团队产能看能不能装下。",
        "4. 状态已经是「已完成」「已关闭」的，留着是为了对账，排期时跳过。",
        "5. 有依赖的先把前置做完；依赖成环的先打断一条。",
        "6. 表里只有价值和工时两把尺子：客户承诺、合规要求、上线窗口，按实际情况人工调整。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t).alignment = st["wrap"]
        ws2.merge_cells(start_row=i, start_column=1, end_row=i, end_column=8)
    widths(ws2, [16, 10, 10, 10, 10, 10, 10, 10])
    wb.save(str(out))


# ---------- 命令 ----------

def load_reqs(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = load_book(f, a.sheet)
    if a.sheet:
        name, rows = sheets[0]
    else:
        best = (-1, None)
        for nm, rows in sheets:
            _, _, sc = find_req_header(rows)
            if sc > best[0]:
                best = (sc, (nm, rows))
        if best[0] < 0:
            raise hk.UserError("没找到需求清单：表头里至少要有「标题」或「编号」一列")
        name, rows = best[1]
    hrow, cols, sc = find_req_header(rows)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到需求表头：需要「标题」，最好还有「价值分」「工作量」，"
                           "表头放在前几行，别合并单元格")
    return f, name, rows, hrow, cols


def run_all(a):
    vline = dec(a.value_line, "--value-line")
    eline = dec(a.effort_line, "--effort-line")
    if vline < 1 or vline > 5:
        raise hk.UserError("--value-line 要在 1–5 之间（价值分是 1–5 分制）")
    if eline <= 0:
        raise hk.UserError("--effort-line 要大于 0")
    if a.stale_days <= 0:
        raise hk.UserError("--stale-days 要大于 0")
    base = parse_date(a.today) or date.today()
    f, sheet, rows, hrow, cols = load_reqs(a)
    reqs = parse_reqs(rows, hrow, cols)
    if not reqs:
        raise hk.UserError(f"「{sheet}」里只有表头，没有需求记录；先跑 sample 看看表该怎么填")
    top = getattr(a, "top", 20)
    res = analyze(reqs, base, vline, eline, a.stale_days, top)
    return f, sheet, cols, res


def summary(res, f, sheet, cols):
    total = len(res["rows"])
    q = res["quad"]
    ranked = len(res["ranked"])
    print(f"读表：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(REQ_NAME[r] for r in REQ_ORDER if r in cols))
    print(f"\n一、总量：需求 {total} 条，能算优先级分的 {ranked} 条，"
          f"待补数据 {len(q['待补'])} 条；基准日 {fmt_d(res['base'])}")
    print(f"二、四象限：" + "、".join(f"{k} {len(q[k])}" for k in QUAD_ORDER))
    print(f"三、问题：✘ {res['counts']['✘']} 条必须改、⚠ {res['counts']['⚠']} 条留意、"
          f"· {res['counts']['·']} 条看一眼")
    by = {k: v for k, v in res["by_status"]}
    line = "、".join(f"{k} {v['n']}" for k, v in by.items())
    print(f"四、按状态：{line}")


def cmd_triage(a):
    f, sheet, cols, res = run_all(a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "需求分诊表.xlsx")
    x2 = hk.new_path(out_dir / "四象限.xlsx")
    x3 = hk.new_path(out_dir / "排期建议.xlsx")
    meta = {"note": (f"数据来源：{f.name}（工作表「{sheet}」）；基准日 {fmt_d(res['base'])}；"
                     f"价值线 {g(res['vline'])} 分、工作量线 {g(res['eline'])} 人天、"
                     f"超期 {res['stale_days']} 天。")}
    build_triage(x1, res, meta)
    build_quadrant(x2, res, meta)
    build_ranking(x3, res, meta)

    summary(res, f, sheet, cols)
    if res["ranking"]:
        print(f"\n五、排期建议（共 {len(res['ranking'])} 个，合计 {g(res['total_effort'])} 人天，"
              f"下面列出前 {min(5, len(res['ranking']))} 个）：")
        rows = [[str(i), r["no"], r["title"][:22], g(r["value"]), g(r["effort"]),
                 g(r["score"]), r["quad"]]
                for i, r in enumerate(res["ranking"][:5], 1)]
        print_table(["#", "编号", "标题", "价值", "工作量", "优先级", "象限"], rows)
    if res["problems"]:
        print("\n六、先处理这几条：")
        order = {"✘": 0, "⚠": 1, "·": 2}
        for p in sorted(res["problems"], key=lambda p: order.get(p["lv"], 9))[:6]:
            where = f"第{p['row']}行 " if p["row"] else ""
            who = f"{p['no']} " if p["no"] else ""
            print(f"  {p['lv']} {where}{who}{p['what']}")
    print("\n已生成：")
    print(f"  {x1}")
    print("    分诊明细 + 按来源/类型/状态汇总 + 问题清单")
    print(f"  {x2}")
    print("    四象限（先做 / 规划 / 顺手做 / 不做 / 待补）")
    print(f"  {x3}")
    print(f"    排期建议（前 {len(res['ranking'])} 个，带累计工作量）")
    print("\n改过需求清单之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    """不带文件：内置小例子自检；带文件：只体检不写文件"""
    if not a.file:
        return selftest()
    f, sheet, cols, res = run_all(a)
    summary(res, f, sheet, cols)
    if res["problems"]:
        print("\n问题逐条：")
        order = {"✘": 0, "⚠": 1, "·": 2}
        for p in sorted(res["problems"], key=lambda p: (order.get(p["lv"], 9), p["row"])):
            where = f"第{p['row']}行 " if p["row"] else ""
            who = f"{p['no']} " if p["no"] else ""
            print(f"  {p['lv']} {where}{who}{p['what']}　→ {p['fix']}")
    else:
        print("\n没查出问题：表填得挺规整，直接跑 triage 出表。")
    print(f"\n要出三个 Excel 跑：triage {f.name}")
    if a.strict and res["counts"]["✘"]:
        return 1
    return 0


# ---------- 自检 ----------

def R(row, no, title, value=None, effort=None, source="客户", kind="需求",
      status="待评估", users=Decimal("100"), day=None, dep="", requester="张三"):
    return {"row": row, "no": no, "title": title, "source": source, "kind": kind,
            "status": status, "requester": requester, "date": day,
            "date_raw": fmt_d(day), "users": users,
            "value": value, "effort": effort, "dep": dep,
            "score": None, "quad": "待补", "days": None, "stale": False, "issues": []}


def selftest():
    """内置小例子：算得对不对，不依赖任何文件"""
    print("内置例子自检（需求分诊与排期）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    D = date(2026, 12, 7)
    VL, EL = Decimal("4"), Decimal("5")

    def A(rows, base=D, top=20, stale=90):
        return analyze(rows, base, VL, EL, stale, top)

    print("\n例子 1：优先级分 = 价值分 ÷ 工作量，四象限按 4 分 / 5 人天切")
    res = A([
        R(4, "R1", "导出报表", Decimal("5"), Decimal("2")),
        R(5, "R2", "移动端改版", Decimal("4"), Decimal("8")),
        R(6, "R3", "界面文案微调", Decimal("2"), Decimal("4")),
        R(7, "R4", "数据仓库重建", Decimal("2"), Decimal("10")),
    ])
    ok(res["rows"][0]["score"] == Decimal("2.50"), f"5 ÷ 2 = {g(res['rows'][0]['score'])}（应 2.5）")
    ok(res["rows"][1]["score"] == Decimal("0.50"), f"4 ÷ 8 = {g(res['rows'][1]['score'])}（应 0.5）")
    ok(res["rows"][2]["score"] == Decimal("0.50"), f"2 ÷ 4 = {g(res['rows'][2]['score'])}（应 0.5）")
    ok(res["rows"][3]["score"] == Decimal("0.20"), f"2 ÷ 10 = {g(res['rows'][3]['score'])}（应 0.2）")
    ok([r["quad"] for r in res["rows"]] == ["先做", "规划", "顺手做", "不做"],
       "象限 = 先做 / 规划 / 顺手做 / 不做")
    ok([r["no"] for r in res["ranking"]] == ["R1", "R2", "R3", "R4"],
       "排期顺序按优先级分从高到低：R1 R2 R3 R4")
    ok(res["total_effort"] == Decimal("24"), f"前 4 个合计 2+8+4+10 = {g(res['total_effort'])} 人天（应 24）")

    print("\n例子 2：工作量 0 或空，按 0.5 人天计并标 ⚠")
    res2 = A([R(4, "R5", "改个错别字", Decimal("3"), Decimal("0")),
              R(5, "R6", "没写工时", Decimal("2"), None)])
    ok(res2["rows"][0]["score"] == Decimal("6.00"), f"3 ÷ 0.5 = {g(res2['rows'][0]['score'])}（应 6）")
    ok(res2["rows"][1]["score"] == Decimal("4.00"), f"2 ÷ 0.5 = {g(res2['rows'][1]['score'])}（应 4）")
    ok(all(any("按 0.5" in p["what"] or "按 0.5" in p["fix"] for p in res2["problems"])
           for r in res2["rows"]), "两条都提示了「按 0.5 人天计」")
    ok(res2["rows"][0]["quad"] == "顺手做" and res2["rows"][1]["quad"] == "顺手做",
       "价值 3、工作量按 0.5 → 都在「顺手做」")

    print("\n例子 3：重复需求（去空格后相同 + 高度相似）")
    res3 = A([
        R(4, "R7", "导出 Excel 报表", Decimal("4"), Decimal("2")),
        R(5, "R8", "导出Excel报表", Decimal("3"), Decimal("2")),
        R(6, "R9", "移动端登录页 UI 改版", Decimal("4"), Decimal("7")),
        R(7, "R10", "移动端登录页界面改版", Decimal("2"), Decimal("6")),
    ])
    ok(any("一模一样" in p["what"] and p["no"] == "R8" for p in res3["problems"]),
       "「导出Excel报表」和「导出 Excel 报表」→ 报完全重复（R8）")
    ok(any("高度相似" in p["what"] and p["no"] == "R10" for p in res3["problems"]),
       "「UI 改版」和「界面改版」→ 报高度相似（R10）")

    print("\n例子 4：依赖成环（两两互引 + 自引用）")
    res4 = A([
        R(4, "A", "看板改版", Decimal("4"), Decimal("3"), dep="B"),
        R(5, "B", "口径统一", Decimal("3"), Decimal("2"), dep="A"),
        R(6, "C", "自己依赖自己", Decimal("3"), Decimal("1"), dep="C"),
    ])
    cyc = [p for p in res4["problems"] if "依赖成环" in p["what"]]
    ok(len(cyc) == 2, f"查出 {len(cyc)} 个环（应 2：A↔B、C→C）")
    ok(any("A → B → A" in p["what"] for p in cyc), "两两互引报成 A → B → A")
    ok(any("C → C" in p["what"] for p in cyc), "自引用报成 C → C")

    print("\n例子 5：依赖编号不存在")
    res5 = A([R(4, "D", "等一个不存在的需求", Decimal("3"), Decimal("2"), dep="ZZZ")])
    ok(any(p["lv"] == "✘" and "找不到" in p["what"] for p in res5["problems"]),
       "依赖 ZZZ → 报 ✘ 找不到")

    print("\n例子 6：超期未处理（默认 90 天）")
    old = D - timedelta(days=128)
    res6 = A([R(4, "E", "挂了很久的待评估", Decimal("3"), Decimal("2"), day=old),
              R(5, "F", "同样久但已经做完", Decimal("3"), Decimal("2"), day=old, status="已完成")])
    ok(res6["rows"][0]["stale"] is True and res6["rows"][0]["days"] == 128,
       f"8-1 提出、12-7 算 → 128 天（实际 {res6['rows'][0]['days']} 天）")
    ok(any("128 天" in p["what"] and p["no"] == "E" for p in res6["problems"]), "E 报超期")
    ok(not any(p["no"] == "F" for p in res6["problems"]), "已完成的 F 不算超期")
    res6b = A([R(4, "E", "挂了很久的待评估", Decimal("3"), Decimal("2"), day=old)], stale=200)
    ok(not res6b["rows"][0]["stale"], "--stale-days 200 时，128 天不算超期")

    print("\n例子 7：价值分越界 / 工作量为负 / 状态不认识 / 影响用户数为负")
    res7 = A([R(4, "G", "价值分写了 7", Decimal("7"), Decimal("2")),
              R(5, "H", "工时写了负数", Decimal("3"), Decimal("-1")),
              R(6, "I", "状态写了处理中", Decimal("3"), Decimal("2"), status="处理中"),
              R(7, "J", "用户数是负的", Decimal("3"), Decimal("2"), users=Decimal("-50"))])
    ok(any(p["lv"] == "✘" and "价值分 7" in p["what"] for p in res7["problems"]), "价值分 7 → ✘")
    ok(any(p["lv"] == "✘" and "负数" in p["what"] and p["no"] == "H" for p in res7["problems"]),
       "工作量 -1 → ✘")
    ok(any(p["lv"] == "✘" and "不认识" in p["what"] and p["no"] == "I" for p in res7["problems"]),
       "状态「处理中」→ ✘ 不认识")
    ok(any(p["lv"] == "⚠" and "负数" in p["what"] and p["no"] == "J" for p in res7["problems"]),
       "影响用户数 -50 → ⚠")
    ok(res7["rows"][0]["quad"] == "待补" and res7["rows"][1]["quad"] == "待补",
       "价值分越界、工作量为负的两条进「待补」，不进四象限")

    print("\n例子 8：标题空着")
    res8 = A([R(4, "K", "", Decimal("3"), Decimal("2"))])
    ok(any(p["lv"] == "✘" and "标题空着" in p["what"] for p in res8["problems"]), "空标题 → ✘")

    print("\n例子 9：按来源 / 类型 / 状态汇总")
    res9 = A([
        R(4, "M", "a", Decimal("4"), Decimal("2"), source="客户", kind="需求", status="待评估"),
        R(5, "N", "b", Decimal("4"), Decimal("2"), source="客户", kind="缺陷", status="已完成"),
        R(6, "O", "c", Decimal("3"), Decimal("2"), source="内部", kind="需求", status="开发中"),
    ])
    bs = dict(res9["by_source"])
    ok(bs["客户"]["n"] == 2 and bs["内部"]["n"] == 1, "按来源：客户 2、内部 1")
    ok(bs["客户"]["avg_value"] == Decimal("4.00"), "客户平均价值分 = 4")
    bk = dict(res9["by_kind"])
    ok(bk["需求"]["n"] == 2 and bk["缺陷"]["n"] == 1, "按类型：需求 2、缺陷 1")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：优先级分、四象限、0 工时、重复需求、依赖成环、依赖不存在、"
          "超期天数、价值分越界、工作量为负、状态不认识、空标题、汇总都对。")
    return 0


# ---------- 示例 ----------

SAMPLE_ROWS = [
    # (编号, 来源, 标题, 提出人, 天数偏移, 类型, 影响用户数, 价值分, 工作量, 依赖编号, 状态)
    ("R-001", "客户", "导出 Excel 报表", "张伟", -12, "需求", 1200, 5, 2, "", "开发中"),
    ("R-002", "内部", "批量导入客户资料", "李娜", -30, "需求", 300, 4, 3, "R-001", "已排期"),
    ("R-003", "客服", "登录页验证码看不清", "王强", -3, "缺陷", 800, 3, 0.5, "", "待评估"),
    ("R-004", "销售", "移动端报价单", "赵敏", -60, "需求", 500, 4, 8, "", "待评估"),
    ("R-005", "监控", "首页加载超过 5 秒", "系统", -5, "缺陷", 3000, 5, 3, "", "开发中"),
    ("R-006", "客户", "导出Excel报表", "陈静", -8, "需求", 100, 3, 1, "", "待评估"),
    ("R-007", "客服", "会员积分显示错误", "王强", -15, "缺陷", 600, 4, 2, "", "已完成"),
    ("R-008", "内部", "", "李娜", -2, "需求", 0, 3, 1, "", "待评估"),
    ("R-009", "销售", "合同模板自动生成", "赵敏", -20, "需求", 200, 7, 2, "", "待评估"),
    ("R-010", "内部", "数据看板改版", "刘洋", -25, "需求", 400, 5, 6, "R-011", "已排期"),
    ("R-011", "内部", "数据看板指标口径统一", "刘洋", -25, "需求", 200, 4, 3, "R-010", "待评估"),
    ("R-012", "客服", "消息推送重复", "王强", -7, "缺陷", 150, 4, 1, "R-012", "待评估"),
    ("R-013", "客户", "报表导出加水印", "张伟", -200, "需求", 50, 4, 2, "", "待评估"),
    ("R-014", "监控", "库存预警推送", "系统", -1, "优化", 100, 3, -2, "", "待评估"),
    ("R-015", "内部", "权限配置页面改版", "李娜", -40, "需求", 80, 3, 0, "", "待评估"),
    ("R-016", "销售", "客户拜访记录", "赵敏", -33, "需求", 150, 2, 4, "", "处理中"),
    ("R-017", "客户", "发票信息自动带入", "陈静", -18, "需求", 700, 4, 2, "R-999", "已排期"),
    ("R-018", "客服", "退款审批超时提醒", "王强", -22, "优化", 260, 3, 3, "", "已完成"),
    ("R-019", "内部", "移动端登录页 UI 改版", "刘洋", -50, "需求", 900, 4, 7, "", "待评估"),
    ("R-020", "客户", "移动端登录页界面改版", "张伟", -50, "需求", 120, 2, 6, "", "待评估"),
    ("R-021", "监控", "接口错误率告警", "系统", -4, "缺陷", 10, 5, 1, "", "已关闭"),
    ("R-022", "销售", "报价单可导出 PDF", "陈静", -70, "需求", 300, 4, 3, "", "待评估"),
    ("R-023", "客服", "工单附件上传失败", "王强", -11, "缺陷", 220, 5, 2, "", "开发中"),
    ("R-024", "内部", "员工离职流程线上化", "刘洋", -120, "需求", 60, 2, 5, "", "待评估"),
    ("R-025", "客户", "合同到期提醒", "张伟", -9, "优化", -50, 3, 3, "", "待评估"),
    ("R-026", "销售", "客户标签批量打标", "赵敏", -45, "需求", 240, 3, 2, "", "已排期"),
    ("R-027", "内部", "报表订阅邮件", "李娜", -35, "优化", 70, 3, 1, "", "待评估"),
    ("R-028", "客户", "订单导出包含物流单号", "陈静", -6, "需求", 400, 4, 1, "", "待评估"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    today = parse_date(a.today) or date.today()
    out = Path(a.out).expanduser() if a.out else Path.cwd() / "需求清单.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "需求清单.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "需求清单"
    ws["A1"] = "需求清单（示例，编号、标题、人都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["编号", "来源", "标题", "提出人", "提出日", "类型", "影响用户数",
            "价值分", "工作量人天", "依赖编号", "状态"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE_ROWS, 4):
        no, src, title, who, off, kind, users, val, eff, dep, status = r
        d = today + timedelta(days=off)
        for j, v in enumerate([no, src, title, who, d, kind, users, val, eff, dep, status], 1):
            c = ws.cell(i, j, v)
            if j == 5:
                c.number_format = "yyyy-mm-dd"
    from openpyxl.utils import get_column_letter
    for j, w in enumerate([10, 8, 30, 9, 12, 8, 11, 8, 11, 11, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "28 条需求，七天到两百天各有，来源、类型、状态都铺开。",
        "完全重复 1 对：R-001「导出 Excel 报表」和 R-006「导出Excel报表」（去掉空格后一样）。",
        "高度相似 1 对：R-019「移动端登录页 UI 改版」和 R-020「移动端登录页界面改版」。",
        "标题空着 1 条：R-008。",
        "价值分越界 1 条：R-009 写了 7 分（只认 1–5）。",
        "工作量为负 1 条：R-014（-2 人天）。工作量为 0 1 条：R-015。",
        "状态不认识 1 条：R-016 写了「处理中」。",
        "依赖不存在 1 条：R-017 依赖 R-999。依赖成环 2 处：R-010 ↔ R-011、R-012 自己依赖自己。",
        "超期未处理 2 条：R-013（200 天）、R-024（120 天），都超过默认 90 天。",
        "影响用户数为负 1 条：R-025（-50）。",
        "跑 triage 需求清单.xlsx 看三张表；跑 check 需求清单.xlsx 只体检不出文件。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 88

    wb.save(str(out))
    print(f"已存：{out}（需求清单 28 条 + 说明）")
    print("故意留的：重复 2 对、空标题 1、价值分越界 1、工作量为负 1、工作量为 0 1、"
          "状态不认识 1、依赖不存在 1、依赖成环 2、超期 2、用户数为负 1。")
    print("\n接着跑：triage 需求清单.xlsx")
    print("　　　　check 需求清单.xlsx　（只体检，不写文件）")
    print("　　　　check　（内置例子自检）")
    return 0


# ---------- 环境 ----------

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
        if not (_hk.ROOT / "references" / "routes.json").is_file():
            print("注意：没找到本技能的 references/routes.json，find / list 会跑不了")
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
    p = argparse.ArgumentParser(prog="xq.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("triage", help="出需求分诊表、四象限、排期建议三份 Excel")
    c.add_argument("file", help="需求清单（xlsx/csv）")
    c.add_argument("--sheet", help="需求清单在 Excel 的第几张表")
    c.add_argument("--top", type=int, default=20, help="排期建议取前几个，默认 20")
    c.add_argument("--stale-days", type=int, default=STALE_DAYS,
                   help="超过多少天没处理要提醒，默认 90")
    c.add_argument("--value-line", default=str(VALUE_LINE),
                   help="价值分多少以上算高价值，默认 4（1–5 分制）")
    c.add_argument("--effort-line", default=str(EFFORT_LINE),
                   help="工作量超过多少人天算高工作量，默认 5")
    c.add_argument("--today", help="按哪天算超期（默认今天）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件：内置例子自检；带文件：只体检不出文件")
    c.add_argument("file", nargs="?", help="需求清单（不写就跑内置自检）")
    c.add_argument("--sheet", help="需求清单在 Excel 的第几张表")
    c.add_argument("--top", type=int, default=20, help="排期建议取前几个，默认 20")
    c.add_argument("--stale-days", type=int, default=STALE_DAYS, help="超过多少天没处理要提醒，默认 90")
    c.add_argument("--value-line", default=str(VALUE_LINE), help="价值线，默认 4")
    c.add_argument("--effort-line", default=str(EFFORT_LINE), help="工作量线，默认 5 人天")
    c.add_argument("--today", help="按哪天算超期（默认今天）")
    c.add_argument("--strict", action="store_true", help="有 ✘ 时退出码 1")

    c = s.add_parser("sample", help="造示例 需求清单.xlsx（故意留了 10 类问题）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="示例日期按哪天往前排（默认今天）")
    return hk.run(p, {"triage": cmd_triage, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
