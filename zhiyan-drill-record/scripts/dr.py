"""应急演练记录：读演练记录（演练编号、类型、计划日期、实际日期、组织部门、负责人、应参与人数、
实参与人数、时长分钟、发现问题数、已整改数、整改期限、下次演练计划日），算参与率、是否按时、
整改率、超期未整改、同类型演练间隔；按类型和部门汇总；生成年度演练计划；
查实参与大于应参与、已整改大于问题数、日期倒挂、下次演练日缺失、编号重复。
出演练记录表、整改跟踪、年度演练计划三个 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("应急演练记录只按表里填的日期和人数算：演练频次要求、整改时限以本单位的应急预案和行业规定为准，"
            "演练是否合规由主管部门认定。")

INTERVAL_DAYS = 180
RATE_LINE = 90      # 参与率低于这个值在明细里标黄

TYPES = ["消防", "疏散", "防汛", "危化品泄漏", "停电", "网络安全", "其他"]
TYPE_ALIAS = [
    ("消防", ("消防", "火灾", "火警", "灭火", "初期火灾")),
    ("疏散", ("疏散", "逃生", "撤离", "避险")),
    ("防汛", ("防汛", "防洪", "台风", "暴雨", "汛期", "极端天气")),
    ("危化品泄漏", ("危化", "化学品", "泄漏", "泄露", "中毒", "气体泄漏")),
    ("停电", ("停电", "断电", "供电中断", "限电", "双回路")),
    ("网络安全", ("网络", "信息安全", "网络攻击", "勒索", "数据泄露", "黑客")),
    ("其他", ("其他", "其它", "综合", "地震", "触电", "高处坠落", "机械伤害", "有限空间")),
]

# ---------- 表头 ----------

ALIASES = {
    "code": ("演练编号", "编号", "演练号", "演练单号", "序号编号"),
    "type": ("类型", "演练类型", "科目", "演练科目", "演练类别", "类别"),
    "plan": ("计划日期", "计划日", "计划演练日期", "演练计划日期", "计划时间"),
    "act": ("实际日期", "实际演练日期", "演练日期", "实际日", "完成日期", "实际时间"),
    "dept": ("组织部门", "部门", "组织单位", "主办部门", "承办部门"),
    "leader": ("负责人", "演练负责人", "组织人", "总指挥", "指挥"),
    "should": ("应参与人数", "应参与", "应到人数", "应到", "应参加人数"),
    "actual": ("实参与人数", "实参与", "实到人数", "实到", "参加人数", "实际参与人数"),
    "minutes": ("时长分钟", "时长", "演练时长", "时长（分钟）", "时长(分钟)", "演练时长分钟"),
    "issues": ("发现问题数", "发现问题", "问题数", "隐患数", "发现问题数量"),
    "fixed": ("已整改数", "已整改", "整改完成数", "整改完成", "已完成整改"),
    "due": ("整改期限", "整改截止日", "整改完成期限", "整改完成日期", "整改期限日期"),
    "next": ("下次演练计划日", "下次演练", "下次计划日", "下次演练日期", "下次演练时间"),
    "note": ("备注", "说明", "备注说明"),
}
ORDER = ["code", "type", "plan", "act", "dept", "leader", "should", "actual",
         "minutes", "issues", "fixed", "due", "next", "note"]
NAMES = {"code": "演练编号", "type": "类型", "plan": "计划日期", "act": "实际日期",
         "dept": "组织部门", "leader": "负责人", "should": "应参与人数", "actual": "实参与人数",
         "minutes": "时长分钟", "issues": "发现问题数", "fixed": "已整改数",
         "due": "整改期限", "next": "下次演练计划日", "note": "备注"}

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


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


def score_cols(cols):
    if "type" not in cols and "code" not in cols:
        return -1
    if "act" not in cols and "plan" not in cols:
        return -1
    return (len(cols) + (3 if "act" in cols else 0) + (2 if "type" in cols else 0)
            + (2 if "should" in cols else 0) + (2 if "issues" in cols else 0))


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, ALIASES, ORDER)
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


# ---------- 日期、数字、枚举 ----------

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


def to_int(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, int):
        return v
    if isinstance(v, float):
        return int(v) if float(v).is_integer() else None
    s = str(v).strip().replace(",", "").replace("，", "")
    s = re.sub(r"[人分钟台次个%％]", "", s)
    if not s or s in ("-", "—", "/", "无", "N/A"):
        return None
    m = re.search(r"-?\d+(?:\.0+)?", s)
    return int(float(m.group())) if m else None


def type_of(v):
    t = re.sub(r"[\s（）()【】\[\]_\-—/·、]+", "", str(v or ""))
    if not t:
        return "?", ""
    if t in TYPES:
        return t, t
    for name, keys in TYPE_ALIAS:
        for k in keys:
            if k in t:
                return name, name
    return "其他", str(v).strip()


def pct(a, b):
    if b in (None, 0) or a is None:
        return None
    return round(a * 100.0 / b, 1)


# ---------- 解析 ----------

def parse_records(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        code = str(g("code") or "").strip()
        raw_type = str(g("type") or "").strip()
        if code.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        t, t_raw = type_of(raw_type)
        rec = {
            "row": i + 1,
            "code": code or f"第{i + 1}行",
            "type_raw": raw_type,
            "type": t,
            "type_odd": (t == "其他" and t_raw not in ("其他", "其它", "")),
            "dept": str(g("dept") or "").strip() or "未填部门",
            "leader": str(g("leader") or "").strip(),
            "should": to_int(g("should")),
            "actual": to_int(g("actual")),
            "minutes": to_int(g("minutes")),
            "issues": to_int(g("issues")),
            "fixed": to_int(g("fixed")),
            "note": str(g("note") or "").strip(),
        }
        rec["plan"] = parse_date(g("plan"))
        rec["act"] = parse_date(g("act"))
        rec["due"] = parse_date(g("due"))
        rec["next"] = parse_date(g("next"))
        out.append(rec)
    return out


# ---------- 计算 ----------

def analyze(records, today, interval=INTERVAL_DAYS):
    rows = [dict(r) for r in records]
    problems = []

    def add(lv, who, row, what, fix):
        problems.append({"lv": lv, "who": who, "row": row, "what": what, "fix": fix})

    codes = {}
    for r in rows:
        who = r["code"]
        if r["type"] == "?":
            add("⚠", who, r["row"], "缺演练类型",
                "类型只能写：消防、疏散、防汛、危化品泄漏、停电、网络安全、其他")
        elif r["type_odd"]:
            add("⚠", who, r["row"], f"类型「{r['type_raw']}」不在 7 类里，已按「其他」统计",
                "要分类统计的话改成：消防、疏散、防汛、危化品泄漏、停电、网络安全、其他；"
                "确实是地震、触电之类的，写「其他」再在备注里注明")
        if r["plan"] is None and r["act"] is None:
            add("✘", who, r["row"], "计划日期和实际日期都没填",
                "至少填一个：计划日期用来算逾期，实际日期用来算间隔和按时率")
        if r["act"] is not None and r["plan"] is not None and r["act"] < r["plan"]:
            add("·", who, r["row"],
                f"实际日期 {r['act']} 早于计划日期 {r['plan']}（提前 {(r['plan'] - r['act']).days} 天演练）",
                "提前演练算按时，不用改；只是提醒一下计划日期是不是写错了")
        if r["should"] is None:
            add("⚠", who, r["row"], "缺应参与人数",
                "补上应参与人数：没有分母就算不出参与率，也看不出谁没来")
        if r["actual"] is None and r["act"] is not None:
            add("⚠", who, r["row"], "已演练但缺实参与人数",
                "补上实到人数：参与率是演练评估的硬指标，签到表上有")
        if r["should"] is not None and r["actual"] is not None and r["actual"] > r["should"]:
            add("✘", who, r["row"],
                f"实参与 {r['actual']} 人大于应参与 {r['should']} 人",
                "两个数必有一个填错：核签到表，外来观摩的人不算实参与，应该单列")
        if r["actual"] is not None and r["should"] is not None and r["actual"] > 0 and r["should"] == 0:
            add("✘", who, r["row"], "应参与人数是 0",
                "应参与人数不能是 0：按演练方案里该到的岗位人数填")
        if r["issues"] is not None and r["issues"] < 0:
            add("✘", who, r["row"], f"发现问题数是 {r['issues']}",
                "问题数不能是负数")
        if r["fixed"] is not None and r["issues"] is not None and r["fixed"] > r["issues"]:
            add("✘", who, r["row"],
                f"已整改 {r['fixed']} 项大于发现问题 {r['issues']} 项",
                "多出来的整改项要么是上期遗留的（记到上期去），要么问题数少记了")
        if r["issues"] is not None and r["issues"] > 0 and r["due"] is None:
            add("⚠", who, r["row"], "有问题要整改但没填整改期限",
                "补上整改期限：没有期限就判断不了超期未整改")
        if r["due"] is not None and r["act"] is not None and r["due"] < r["act"]:
            add("✘", who, r["row"],
                f"整改期限 {r['due']} 早于实际演练日期 {r['act']}",
                "日期倒挂：整改期限一定在演练之后，核对是不是把年份或月份填错了")
        if r["next"] is None:
            add("⚠", who, r["row"], "没填下次演练计划日",
                "补上下次演练计划日：年度计划表按它排；先填不上就按上次实际日期往后 180 天给建议")
        elif r["act"] is not None and r["next"] <= r["act"]:
            add("✘", who, r["row"],
                f"下次演练计划日 {r['next']} 不晚于这次实际演练日期 {r['act']}",
                "下次演练一定在这次之后，核对是不是填了上一次的日期")
        codes.setdefault(r["code"], []).append(r)

    for k, rs in codes.items():
        if len(rs) > 1:
            rws = "、".join(str(x["row"]) for x in rs)
            add("⚠", rs[0]["code"], rs[0]["row"],
                f"演练编号「{k}」出现 {len(rs)} 次（第 {rws} 行）",
                "一次演练一个编号：重号会让整改跟踪和年度计划重复计数")

    # 参与率、按时、整改
    for r in rows:
        r["rate"] = pct(r["actual"], r["should"])
        r["fix_rate"] = pct(r["fixed"], r["issues"])
        if r["act"] is not None:
            if r["plan"] is not None and r["act"] > r["plan"]:
                r["ontime"] = "延期"
                r["delay"] = (r["act"] - r["plan"]).days
            else:
                r["ontime"] = "按时"
                r["delay"] = 0
        elif r["plan"] is not None and r["plan"] < today:
            r["ontime"] = "逾期"
            r["delay"] = (today - r["plan"]).days
        else:
            r["ontime"] = "待演练"
            r["delay"] = None
        r["over_fix"] = bool(r["due"] is not None and r["due"] < today
                             and (r["fixed"] is None or r["issues"] is None
                                  or r["fixed"] < r["issues"]))
        if r["over_fix"]:
            left = (r["issues"] or 0) - (r["fixed"] or 0)
            why = "没填整改数" if r["fixed"] is None else f"还差 {left} 项"
            add("✘", r["code"], r["row"],
                f"整改期限 {r['due']} 已过（超 {(today - r['due']).days} 天），{why}",
                "整改期限到了还没改完：要么催整改，要么走延期审批并在备注里写明原因和新的期限")

    # 同类型间隔
    gaps = []
    for t in TYPES:
        ts = sorted([r for r in rows if r["type"] == t and r["act"] is not None],
                    key=lambda r: r["act"])
        for a, b in zip(ts, ts[1:]):
            g = (b["act"] - a["act"]).days
            b["gap"], b["gap_from"] = g, a
            gaps.append({"type": t, "days": g, "a": a, "b": b})
            if g > interval:
                add("⚠", b["code"], b["row"],
                    f"同类型（{t}）距上次演练 {g} 天，超过 {interval} 天",
                    f"上一次是 {a['act']}（{a['code']}）：应急演练一般要求每年至少一次，"
                    f"间隔太长要补；--interval-days 可以改这个天数")

    order = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: (order[p["lv"]], p["row"] or 0))

    # 汇总
    def agg(rs):
        done = [r for r in rs if r["act"] is not None]
        sh = sum(r["should"] for r in done if r["should"] is not None)
        ac = sum(r["actual"] for r in done if r["actual"] is not None)
        iss = sum(r["issues"] for r in done if r["issues"] is not None)
        fx = sum(r["fixed"] for r in done if r["fixed"] is not None)
        return {
            "n": len(rs), "done": len(done),
            "late": sum(1 for r in rs if r["ontime"] == "逾期"),
            "delay": sum(1 for r in rs if r["ontime"] == "延期"),
            "ontime": sum(1 for r in rs if r["ontime"] == "按时"),
            "should": sh, "actual": ac, "rate": pct(ac, sh),
            "issues": iss, "fixed": fx, "fix_rate": pct(fx, iss),
            "over": sum(1 for r in rs if r["over_fix"]),
            "mins": sum(r["minutes"] for r in rs if r["minutes"] is not None),
        }

    by_type = {t: agg([r for r in rows if r["type"] == t]) for t in TYPES}
    by_type = {k: v for k, v in by_type.items() if v["n"]}
    by_dept = {}
    for r in rows:
        by_dept.setdefault(r["dept"], []).append(r)
    by_dept = {k: agg(v) for k, v in by_dept.items()}

    tot = agg(rows)

    # 年度计划
    plan = []
    for t in TYPES:
        rs = [r for r in rows if r["type"] == t]
        if not rs:
            continue
        with_next = [r for r in rs if r["next"] is not None]
        last_act = max((r["act"] for r in rs if r["act"] is not None), default=None)
        if with_next:
            nxt = sorted(with_next, key=lambda r: r["next"])[-1]
            plan.append({"type": t, "date": nxt["next"], "src": "记录里的下次演练计划日",
                         "dept": nxt["dept"], "leader": nxt["leader"],
                         "last": last_act, "by": nxt["code"]})
        elif last_act is not None:
            base = last_act + timedelta(days=interval)
            plan.append({"type": t, "date": base, "src": f"上次实际 {last_act} + {interval} 天（建议）",
                         "dept": rs[-1]["dept"], "leader": rs[-1]["leader"],
                         "last": last_act, "by": rs[-1]["code"]})
        else:
            plan.append({"type": t, "date": None, "src": "没有可依据的日期（建议）",
                         "dept": rs[-1]["dept"], "leader": rs[-1]["leader"],
                         "last": None, "by": rs[-1]["code"]})
    plan.sort(key=lambda p: (p["date"] or date(2100, 1, 1), p["type"]))
    for p in plan:
        p["late"] = bool(p["date"] is not None and p["date"] < today)

    return {"rows": rows, "problems": problems, "by_type": by_type, "by_dept": by_dept,
            "total": tot, "gaps": gaps, "plan": plan, "today": today, "interval": interval}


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+%?", str(v)))))
                       for i, v in enumerate(r)))


def fmt_d(d):
    return "" if d is None else d.isoformat()


def fmt_p(x):
    return "—" if x is None else f"{x:.1f}%"


# ---------- Excel ----------

def _style(ws, row, n, fill=None):
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    fill = fill or PatternFill("solid", fgColor="DCE6F1")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    for j in range(1, n + 1):
        c = ws.cell(row, j)
        c.font = Font(bold=True)
        c.fill = fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = box


def build_records(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill, Side, Border
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)

    wb = Workbook()
    ws = wb.active
    ws.title = "明细"
    head = ["序号", "演练编号", "类型", "计划日期", "实际日期", "组织部门", "负责人",
            "应参与", "实参与", "参与率", "时长（分钟）", "发现问题", "已整改", "整改率",
            "整改期限", "整改状态", "下次演练计划日", "备注"]
    ws.append([f"应急演练记录明细（基准日 {meta['today']}，{len(res['rows'])} 次）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _style(ws, 3, len(head), head_fill)

    def sort_key(r):
        return (r["act"] or r["plan"] or date(1900, 1, 1), r["row"])

    r0 = 4
    for i, r in enumerate(sorted(res["rows"], key=sort_key), 1):
        if r["act"] is None:
            st = "逾期未演练" if r["ontime"] == "逾期" else "待演练"
        elif r["over_fix"]:
            st = "超期未整改"
        elif r["issues"] is not None and r["fixed"] is not None and r["fixed"] >= r["issues"]:
            st = "已整改"
        elif r["issues"]:
            st = "整改中"
        else:
            st = "无问题"
        ws.append([i, r["code"], r["type"] if r["type"] != "?" else (r["type_raw"] or "未填"),
                   fmt_d(r["plan"]), fmt_d(r["act"]), r["dept"], r["leader"],
                   r["should"], r["actual"], fmt_p(r["rate"]), r["minutes"],
                   r["issues"], r["fixed"], fmt_p(r["fix_rate"]), fmt_d(r["due"]), st,
                   fmt_d(r["next"]), r["note"]])
        row = r0 + i - 1
        for j in range(1, len(head) + 1):
            ws.cell(row, j).border = box
        fill = None
        if r["ontime"] == "逾期":
            fill = red
        elif r["over_fix"]:
            fill = red
        elif r["ontime"] == "延期":
            fill = yellow
        elif r["rate"] is not None and r["rate"] < meta.get("rate_line", 90):
            fill = yellow
        if fill:
            for j in range(1, len(head) + 1):
                ws.cell(row, j).fill = fill
    tot = r0 + len(res["rows"])
    t = res["total"]
    ws.cell(tot, 1, "合计").font = Font(bold=True)
    ws.cell(tot, 3, f"{t['n']} 次（已演练 {t['done']}）").font = Font(bold=True)
    ws.cell(tot, 8, t["should"]).font = Font(bold=True)
    ws.cell(tot, 9, t["actual"]).font = Font(bold=True)
    ws.cell(tot, 10, fmt_p(t["rate"])).font = Font(bold=True)
    ws.cell(tot, 11, t["mins"]).font = Font(bold=True)
    ws.cell(tot, 12, t["issues"]).font = Font(bold=True)
    ws.cell(tot, 13, t["fixed"]).font = Font(bold=True)
    ws.cell(tot, 14, fmt_p(t["fix_rate"])).font = Font(bold=True)
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).fill = green
        ws.cell(tot, j).border = box
    for j, w in enumerate([5, 13, 12, 12, 12, 14, 10, 8, 8, 9, 11, 9, 8, 9, 12, 12, 14, 20], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    def summary_sheet(sheet_name, title, key_name, data):
        ws2 = wb.create_sheet(sheet_name)
        head2 = [key_name, "次数", "已演练", "按时", "延期", "逾期", "应参与", "实参与",
                 "参与率", "发现问题", "已整改", "整改率", "超期未整改"]
        ws2.append(head2)
        _style(ws2, 1, len(head2), head_fill)
        items = sorted(data.items(), key=lambda kv: (-kv[1]["n"], kv[0]))
        for i, (k, v) in enumerate(items, 2):
            ws2.append([k if k != "?" else "未填", v["n"], v["done"], v["ontime"], v["delay"],
                        v["late"], v["should"], v["actual"], fmt_p(v["rate"]), v["issues"],
                        v["fixed"], fmt_p(v["fix_rate"]), v["over"]])
        rl = len(items) + 1
        tt = res["total"]
        ws2.append(["合计", tt["n"], tt["done"], tt["ontime"], tt["delay"], tt["late"],
                    tt["should"], tt["actual"], fmt_p(tt["rate"]), tt["issues"], tt["fixed"],
                    fmt_p(tt["fix_rate"]), tt["over"]])
        for rr in range(1, rl + 2):
            for j in range(1, len(head2) + 1):
                ws2.cell(rr, j).border = box
                if rr == rl + 1:
                    ws2.cell(rr, j).font = Font(bold=True)
                    ws2.cell(rr, j).fill = green
        ws2.cell(rl + 3, 1, title)
        ws2.merge_cells(start_row=rl + 3, start_column=1, end_row=rl + 3, end_column=13)
        for j, w in enumerate([16, 7, 8, 7, 7, 7, 9, 9, 9, 9, 8, 9, 11], 1):
            ws2.column_dimensions[get_column_letter(j)].width = w

    summary_sheet("按类型", "参与率 = 实参与合计 ÷ 应参与合计；整改率 = 已整改合计 ÷ 发现问题合计；"
                            "「按时」是实际不晚于计划，「延期」是晚于计划，「逾期」是计划已过还没演练。",
                  "类型", res["by_type"])
    summary_sheet("按部门", "按组织部门汇总：哪个部门演练次数少、参与率低、问题整改慢，一眼看出。",
                  "组织部门", res["by_dept"])

    # 异常清单
    ws5 = wb.create_sheet("异常清单")
    head5 = ["级别", "行号", "演练编号", "问题", "怎么改"]
    ws5.append(head5)
    _style(ws5, 1, len(head5), head_fill)
    for i, p in enumerate(res["problems"], 2):
        ws5.append([p["lv"], p["row"] or "", p["who"], p["what"], p["fix"]])
        f = red if p["lv"] == "✘" else yellow
        for j in range(1, len(head5) + 1):
            ws5.cell(i, j).border = box
            ws5.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
            ws5.cell(i, j).fill = f
    if not res["problems"]:
        ws5.cell(2, 1, "没发现问题。")
        ws5.merge_cells(start_row=2, start_column=1, end_row=2, end_column=5)
        ws5.cell(2, 1).fill = green
    for j, w in enumerate([6, 7, 15, 50, 56], 1):
        ws5.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    return len(res["rows"])


def build_fix(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)

    wb = Workbook()
    ws = wb.active
    ws.title = "整改明细"
    head = ["序号", "演练编号", "类型", "实际日期", "组织部门", "负责人", "发现问题",
            "已整改", "未整改", "整改率", "整改期限", "剩余天数", "状态", "备注"]
    ws.append([f"应急演练整改跟踪（基准日 {meta['today']}）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _style(ws, 3, len(head), head_fill)

    rows = [r for r in res["rows"] if (r["issues"] or 0) > 0 or r["over_fix"]]
    rows.sort(key=lambda r: (r["due"] or date(2100, 1, 1), r["row"]))
    r0 = 4
    for i, r in enumerate(rows, 1):
        left = None if (r["issues"] is None or r["fixed"] is None) else r["issues"] - r["fixed"]
        dleft = (r["due"] - res["today"]).days if r["due"] else None
        if r["issues"] and r["fixed"] is not None and r["fixed"] >= r["issues"]:
            st = "已整改完"
        elif r["over_fix"]:
            st = "超期未整改"
        elif r["due"] is None:
            st = "缺整改期限"
        else:
            st = "整改中"
        ws.append([i, r["code"], r["type"], fmt_d(r["act"]), r["dept"], r["leader"],
                   r["issues"], r["fixed"], left, fmt_p(r["fix_rate"]), fmt_d(r["due"]),
                   dleft, st, r["note"]])
        row = r0 + i - 1
        for j in range(1, len(head) + 1):
            ws.cell(row, j).border = box
        if st == "超期未整改":
            for j in range(1, len(head) + 1):
                ws.cell(row, j).fill = red
        elif st == "已整改完":
            for j in range(1, len(head) + 1):
                ws.cell(row, j).fill = green
    if not rows:
        ws.cell(4, 1, "没有需要整改的问题。")
        ws.merge_cells(start_row=4, start_column=1, end_row=4, end_column=len(head))
    for j, w in enumerate([5, 13, 12, 12, 14, 10, 9, 8, 8, 9, 12, 9, 13, 22], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("超期未整改")
    head2 = ["演练编号", "类型", "实际日期", "组织部门", "负责人", "整改期限", "超期天数",
             "发现问题", "已整改", "还差", "怎么处理"]
    ws2.append(head2)
    _style(ws2, 1, len(head2), head_fill)
    over = [r for r in rows if r["over_fix"]]
    for i, r in enumerate(over, 2):
        left = (r["issues"] or 0) - (r["fixed"] or 0)
        ws2.append([r["code"], r["type"], fmt_d(r["act"]), r["dept"], r["leader"],
                    fmt_d(r["due"]), (res["today"] - r["due"]).days, r["issues"],
                    r["fixed"], left,
                    "催整改并留证据；确实完不成的走延期审批，写明原因和新期限"])
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = box
            ws2.cell(i, j).fill = red
            ws2.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
    if not over:
        ws2.cell(2, 1, f"没有超期未整改的（基准日 {meta['today']}）。")
        ws2.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(head2))
        ws2.cell(2, 1).fill = green
    for j, w in enumerate([13, 12, 12, 14, 10, 12, 9, 9, 8, 7, 40], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    return len(over)


def build_plan(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)

    wb = Workbook()
    ws = wb.active
    ws.title = "年度计划"
    head = ["序号", "类型", "计划日期", "星期", "组织部门", "负责人", "日期依据",
            "上次演练", "提醒", "备注"]
    ws.append([f"年度应急演练计划（按类型排，基准日 {meta['today']}）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append(["计划日期优先取记录里填的「下次演练计划日」；没填的按上次实际演练日期 + "
               f"{meta['interval']} 天给建议值，可以再按本单位预案调整。"])
    ws.append(head)
    _style(ws, 3, len(head), head_fill)
    wd = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]
    for i, p in enumerate(res["plan"], 1):
        flag = ""
        if p["date"] is None:
            flag = "补日期"
        elif p["late"]:
            flag = f"已过期 {(res['today'] - p['date']).days} 天，尽快安排"
        ws.append([i, p["type"], fmt_d(p["date"]), wd[p["date"].weekday()] if p["date"] else "",
                   p["dept"], p["leader"], p["src"], fmt_d(p["last"]), flag, ""])
        row = 3 + i
        for j in range(1, len(head) + 1):
            ws.cell(row, j).border = box
        if p["date"] is None or p["late"]:
            for j in range(1, len(head) + 1):
                ws.cell(row, j).fill = red if p["late"] else yellow
    for j, w in enumerate([5, 14, 12, 6, 14, 10, 30, 12, 26, 18], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("按月分布")
    head2 = ["月份", "计划场次", "涉及类型"]
    ws2.append(head2)
    _style(ws2, 1, len(head2), head_fill)
    bym = {}
    for p in res["plan"]:
        if p["date"] is None:
            continue
        bym.setdefault(p["date"].strftime("%Y-%m"), []).append(p["type"])
    for i, m in enumerate(sorted(bym), 2):
        ws2.append([m, len(bym[m]), "、".join(bym[m])])
    for r in range(1, len(bym) + 2):
        for j in range(1, len(head2) + 1):
            ws2.cell(r, j).border = box
    if not bym:
        ws2.cell(2, 1, "没有可排的计划日期")
    for j, w in enumerate([12, 11, 40], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("说明")
    lines = [
        ("年度演练计划怎么用", True),
        (f"计划日期优先取记录里填的「下次演练计划日」；没填的按该类型上次实际演练日期 + "
         f"{meta['interval']} 天给建议值（--interval-days 可改）。", False),
        ("一个类型一行：同一类型有多条记录的，取其中最晚的下次演练计划日；一条都没填的，"
         "按该类型上次实际演练日期 + 180 天给建议。", False),
        ("标红的是计划日期已经过了还没演练，标黄的是缺计划日期——这两种都要先补上再排进日历。", False),
        ("演练频次要求以本单位的应急预案和行业规定为准；这里只按 180 天给个通用建议，不是硬标准。", False),
        ("做好一场就在记录表里加一行、填上实际日期，下次跑的时候计划自然往后滚。", False),
    ]
    for i, (t, bold) in enumerate(lines, 1):
        c = ws3.cell(i, 1, t)
        if bold:
            c.font = Font(bold=True, size=13)
        ws3.merge_cells(start_row=i, start_column=1, end_row=i, end_column=8)
    ws3.column_dimensions["A"].width = 100

    wb.save(str(out))
    return len(res["plan"])


def build_summary(res, meta):
    t = res["total"]
    print(f"\n演练 {t['n']} 次：已演练 {t['done']}（按时 {t['ontime']}、延期 {t['delay']}）、"
          f"逾期未演练 {t['late']}、待演练 {t['n'] - t['done'] - t['late']}")
    print(f"\n一、总体")
    print(f"  应参与 {t['should']} 人次　实参与 {t['actual']} 人次　参与率 {fmt_p(t['rate'])}")
    print(f"  发现问题 {t['issues']} 项　已整改 {t['fixed']} 项　整改率 {fmt_p(t['fix_rate'])}"
          f"　超期未整改 {t['over']} 次")
    print(f"  按时率（已演练里实际不晚于计划的比例）："
          f"{fmt_p(pct(t['ontime'], t['done']) if t['done'] else None)}")
    late_gaps = [g for g in res["gaps"] if g["days"] > meta["interval"]]
    if res["gaps"]:
        print(f"  同类型相邻两次间隔：共 {len(res['gaps'])} 组，最长 "
              f"{max(g['days'] for g in res['gaps'])} 天，超过 {meta['interval']} 天的 {len(late_gaps)} 组")

    print(f"\n二、按类型")
    rows = []
    for k, v in sorted(res["by_type"].items(), key=lambda kv: (-kv[1]["n"], kv[0])):
        rows.append([k, v["n"], v["done"], v["late"], v["should"], v["actual"],
                     fmt_p(v["rate"]), v["issues"], v["fixed"], fmt_p(v["fix_rate"]), v["over"]])
    if rows:
        print_table(["类型", "次数", "已演练", "逾期", "应参与", "实参与", "参与率",
                     "问题", "已整改", "整改率", "超期未整改"], rows)

    print(f"\n三、数据检查：✘ {sum(1 for p in res['problems'] if p['lv'] == '✘')} 条，"
          f"⚠ {sum(1 for p in res['problems'] if p['lv'] == '⚠')} 条，"
          f"· {sum(1 for p in res['problems'] if p['lv'] == '·')} 条")
    for p in res["problems"][:8]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where}　{p['what']}")
    if len(res["problems"]) > 8:
        print(f"  （还有 {len(res['problems']) - 8} 条，见「演练记录表.xlsx」的异常清单）")
    if not res["problems"]:
        print("  没发现问题。")


# ---------- 命令 ----------

def load_records(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, None)
    pick = None
    if a.sheet:
        for name, rows in sheets:
            if name == a.sheet:
                pick = (name, rows)
                break
        if pick is None:
            raise hk.UserError(f"没有叫「{a.sheet}」的表；这个文件里有：{'、'.join(n for n, _ in sheets)}")
    else:
        best = (-1, None)
        for name, rows in sheets:
            _, _, sc = find_header(rows)
            if sc > best[0]:
                best = (sc, (name, rows))
        if best[0] < 0:
            raise hk.UserError("没找到演练记录表：表头里要有「类型」，还要有「实际日期」或「计划日期」")
        pick = best[1]
    name, rows = pick
    hrow, cols, sc = find_header(rows)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到表头：需要「类型」和「实际日期 / 计划日期」两列，"
                           "表头放在前几行，别合并单元格")
    return f, name, rows, hrow, cols


def cmd_report(a):
    today = parse_date(a.today) or date.today()
    interval = int(a.interval_days)
    if interval <= 0:
        raise hk.UserError("--interval-days 要大于 0（默认 180 天）")
    f, sheet, rows, hrow, cols = load_records(a)
    recs = parse_records(rows, hrow, cols)
    if not recs:
        raise hk.UserError(f"「{sheet}」里只有表头，没有演练记录；先跑 sample 看看表该怎么填")
    res = analyze(recs, today, interval)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    rec_x = hk.new_path(out_dir / "演练记录表.xlsx")
    fix_x = hk.new_path(out_dir / "整改跟踪.xlsx")
    plan_x = hk.new_path(out_dir / "年度演练计划.xlsx")
    meta = {"today": today.isoformat(), "interval": interval, "rate_line": RATE_LINE,
            "note": f"数据来源：{f.name}（工作表「{sheet}」）；按 {today.isoformat()} 算，"
                    f"同类型间隔超过 {interval} 天会提醒。演练频次、整改时限以本单位预案和行业规定为准。"}
    build_records(rec_x, res, meta)
    n_over = build_fix(fix_x, res, meta)
    build_plan(plan_x, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(NAMES[r] for r in ORDER if r in cols))
    build_summary(res, meta)
    print("\n已生成：")
    print(f"  {rec_x}")
    print("    4 张表：明细（参与率、是否按时、整改率、整改状态）、按类型、按部门、异常清单")
    print(f"  {fix_x}")
    print(f"    2 张表：整改明细、超期未整改（{n_over} 次）")
    print(f"  {plan_x}")
    print("    2 张表：年度计划（每类型一行，缺计划日的按上次实际日 + "
          f"{interval} 天建议）、按月分布")
    print("\n改过记录再跑一次，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    print("内置例子自检（应急演练记录）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def R(code, typ, plan=None, act=None, should=None, actual=None, issues=None, fixed=None,
          due=None, nxt=None, dept="安全部", minutes=60):
        return {"row": 0, "code": code, "type_raw": typ, "type": type_of(typ)[0],
                "type_odd": False, "dept": dept, "leader": "张三",
                "should": should, "actual": actual, "minutes": minutes,
                "issues": issues, "fixed": fixed, "note": "",
                "plan": date.fromisoformat(plan) if plan else None,
                "act": date.fromisoformat(act) if act else None,
                "due": date.fromisoformat(due) if due else None,
                "next": date.fromisoformat(nxt) if nxt else None}

    today = date(2026, 12, 6)
    base = [
        R("YJ-001", "消防", "2026-11-10", "2026-11-09", 50, 48, 5, 3, "2026-12-20", "2027-05-10"),
    ]
    r = analyze(base, today, 180)
    x = r["rows"][0]
    print("\n例子 1：参与率和整改率（应 50 实 48，问题 5 已整改 3）")
    ok(x["rate"] == 96.0, f"参与率 = 48 ÷ 50 = {fmt_p(x['rate'])}（应 96.0%）")
    ok(x["fix_rate"] == 60.0, f"整改率 = 3 ÷ 5 = {fmt_p(x['fix_rate'])}（应 60.0%）")
    ok(x["ontime"] == "按时", "实际 11-09 早于计划 11-10 → 按时（提前演练也算按时）")
    ok(x["over_fix"] is False, "整改期限 12-20 还没到 → 不算超期未整改")

    print("\n例子 2：延期、逾期、待演练")
    r2 = analyze([
        R("YJ-002", "疏散", "2026-11-01", "2026-11-15", 30, 30, 0, 0, nxt="2027-05-01"),
        R("YJ-003", "防汛", "2026-11-20", None, 40, None, None, None),
        R("YJ-004", "停电", "2026-12-20", None, 20, None, None, None),
    ], today, 180)
    by = {e["code"]: e for e in r2["rows"]}
    ok(by["YJ-002"]["ontime"] == "延期" and by["YJ-002"]["delay"] == 14,
       "计划 11-01 实际 11-15 → 延期 14 天")
    ok(by["YJ-003"]["ontime"] == "逾期" and by["YJ-003"]["delay"] == 16,
       "计划 11-20 已过还没演练 → 逾期 16 天（12-06 − 11-20）")
    ok(by["YJ-004"]["ontime"] == "待演练", "计划 12-20 还没到 → 待演练，不算逾期")

    print("\n例子 3：超期未整改")
    r3 = analyze([R("YJ-005", "消防", "2026-10-01", "2026-10-05", 30, 29, 4, 1, "2026-11-30",
                    "2027-04-05")], today, 180)
    ok(r3["rows"][0]["over_fix"] is True, "整改期限 11-30 已过，4 项只改完 1 项 → 超期未整改")
    ok(any(p["lv"] == "✘" and "已过" in p["what"] for p in r3["problems"]),
       "超期未整改报 ✘，并写出超期天数和还差几项")
    r3b = analyze([R("YJ-006", "消防", "2026-10-01", "2026-10-05", 30, 29, 4, 4, "2026-11-30",
                     "2027-04-05")], today, 180)
    ok(r3b["rows"][0]["over_fix"] is False, "4 项全部整改完 → 期限过了也不报超期")

    print("\n例子 4：同类型间隔（默认 180 天，可参数）")
    r4 = analyze([
        R("YJ-007", "消防", "2026-05-01", "2026-05-01", 30, 30, 0, 0, nxt="2026-11-20"),
        R("YJ-008", "消防", "2026-11-20", "2026-11-20", 30, 28, 2, 2, "2026-12-31", "2027-05-20"),
    ], today, 180)
    ok(any("距上次演练 203 天" in p["what"] for p in r4["problems"]),
       "05-01 到 11-20 相隔 203 天，超过 180 天 → 提醒")
    r4b = analyze([
        R("YJ-007", "消防", "2026-05-01", "2026-05-01", 30, 30, 0, 0, nxt="2026-11-20"),
        R("YJ-008", "消防", "2026-11-20", "2026-11-20", 30, 28, 2, 2, "2026-12-31", "2027-05-20"),
    ], today, 300)
    ok(not any("距上次演练" in p["what"] for p in r4b["problems"]),
       "--interval-days 300 时同样两条不再提醒（天数可配）")

    print("\n例子 5：校验项")
    r5 = analyze([
        R("YJ-009", "消防", "2026-11-01", "2026-11-02", 20, 25, 2, 1, "2026-12-20", "2027-05-01"),
        R("YJ-010", "疏散", "2026-11-01", "2026-11-02", 20, 18, 3, 5, "2026-12-20", "2027-05-01"),
        R("YJ-011", "防汛", "2026-11-01", "2026-11-02", 20, 18, 2, 1, "2026-10-20", "2027-05-01"),
        R("YJ-012", "消防", "2026-11-01", "2026-11-02", 20, 18, 0, 0, nxt=None),
        R("YJ-009", "停电", "2026-11-01", "2026-11-02", 20, 18, 0, 0, nxt="2027-05-01"),
    ], today, 180)
    ws = [p["what"] for p in r5["problems"]]
    ok(any("大于应参与" in w for w in ws), "实参与 25 > 应参与 20 → 报 ✘")
    ok(any("已整改 5 项大于发现问题 3 项" in w for w in ws), "已整改 5 > 问题 3 → 报 ✘")
    ok(any("早于实际演练日期" in w for w in ws), "整改期限 10-20 早于实际 11-02 → 日期倒挂 ✘")
    ok(any("没填下次演练计划日" in w for w in ws), "下次演练计划日缺失 → 报 ⚠")
    ok(any("出现 2 次" in w for w in ws), "演练编号 YJ-009 重复 → 报 ⚠")

    print("\n例子 6：年度计划（缺计划日按上次实际 + 180 天建议）")
    r6 = analyze([
        R("YJ-020", "消防", "2026-06-01", "2026-06-01", 30, 30, 0, 0, nxt="2026-12-01"),
        R("YJ-021", "疏散", "2026-06-10", "2026-06-10", 30, 28, 1, 1, nxt=None),
    ], today, 180)
    p = {x["type"]: x for x in r6["plan"]}
    ok(p["消防"]["date"] == date(2026, 12, 1), "消防取记录里的下次演练计划日 2026-12-01")
    ok(p["疏散"]["date"] == date(2026, 12, 7),
       f"疏散缺计划日 → 上次实际 2026-06-10 + 180 天 = {p['疏散']['date']}（应 2026-12-07）")

    print("\n例子 7：类型别名")
    ok(type_of("火灾应急演练")[0] == "消防", "「火灾应急演练」→ 消防")
    ok(type_of("危化品泄露")[0] == "危化品泄漏", "「危化品泄露」（常见错字）→ 危化品泄漏")
    ok(type_of("触电事故")[0] == "其他", "「触电事故」→ 其他")
    ok(type_of("")[0] == "?", "类型空着 → 认不出")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：参与率、整改率、按时/延期/逾期、超期未整改、同类型间隔、"
          "五个校验项、年度计划建议日期、类型别名都对。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = parse_date(a.today) or date.today()

    def d(n):
        return today + timedelta(days=int(n))

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "演练记录.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "演练记录.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "演练记录"
    ws["A1"] = "应急演练记录（示例，人数和日期是编的，日期按今天往前/往后排）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["演练编号", "类型", "计划日期", "实际日期", "组织部门", "负责人", "应参与人数",
            "实参与人数", "时长分钟", "发现问题数", "已整改数", "整改期限", "下次演练计划日", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)

    rows = [
        # 消防 6 次
        ("YJ-XF-01", "消防", d(-300), d(-300), "安全部", "王建国", 60, 58, 90, 4, 4, d(-270), d(-120), "灭火器实操 + 疏散"),
        ("YJ-XF-02", "消防", d(-240), d(-242), "安全部", "王建国", 60, 55, 90, 3, 3, d(-210), d(-60), "提前 2 天演练"),
        ("YJ-XF-03", "消防", d(-180), d(-180), "一车间", "李红", 40, 40, 75, 3, 5, d(-150), d(0), "已整改多于问题数（故意）"),
        ("YJ-XF-04", "消防", d(-120), d(-118), "二车间", "赵刚", 45, 41, 60, 2, 2, d(-90), d(60), ""),
        ("YJ-XF-05", "消防", d(-70), d(-70), "仓储部", "陈静", 30, 30, 60, 3, 2, d(-30), d(110), "整改期限已过，3 项只改完 2 项（超期未整改，故意）"),
        ("YJ-XF-06", "消防", d(-20), d(-20), "安全部", "王建国", 65, 62, 120, 6, 3, d(40), d(160), "联合演练，整改中"),
        # 疏散 4 次
        ("YJ-SS-01", "疏散", d(-300), d(-300), "行政部", "刘敏", 200, 195, 45, 2, 2, d(-270), d(-120), "全楼疏散"),
        ("YJ-SS-02", "疏散", d(-240), d(-238), "行政部", "刘敏", 200, 188, 40, 3, 3, d(-210), d(-60), ""),
        ("YJ-SS-03", "疏散", d(-190), d(-190), "生产部", "孙磊", 120, 110, 35, 4, 3, d(10), d(0), "生产区疏散"),
        ("YJ-SS-04", "疏散", d(-120), d(-120), "行政部", "刘敏", 210, 205, 40, 2, 2, d(-90), d(60), ""),
        # 防汛 4 次
        ("YJ-FX-01", "防汛", d(-260), d(-260), "设备部", "周涛", 50, 48, 60, 3, 3, d(-230), d(-80), "汛前演练"),
        ("YJ-FX-02", "防汛", d(-200), d(-200), "设备部", "周涛", 50, 45, 60, 4, 4, d(-220), d(-20), "整改期限早于实际日期（日期倒挂，故意）"),
        ("YJ-FX-03", "防汛", d(-140), d(-140), "物业", "吴芳", 35, 35, 50, 2, 2, d(-110), d(40), "地下车库防倒灌"),
        ("YJ-FX-04", "防汛", d(-70), d(-70), "设备部", "周涛", 50, 47, 55, 3, 2, d(30), d(110), ""),
        # 危化品泄漏 3 次
        ("YJ-WH-01", "危化品泄漏", d(-400), d(-400), "危化组", "郑伟", 25, 24, 60, 4, 4, d(-370), d(-40), "溶剂库；距下次演练 250 天（间隔提醒）"),
        ("YJ-WH-02", "危化品泄漏", d(-150), d(-150), "危化组", "郑伟", 25, 23, 60, 3, 3, d(-120), d(30), "含应急堵漏"),
        ("YJ-WH-03", "危化品泄漏", d(-80), d(-80), "危化组", "郑伟", 25, 25, 65, 2, 1, d(20), None, "下次演练计划日空着（故意）"),
        # 停电 3 次
        ("YJ-TD-01", "停电", d(-210), d(-210), "设备部", "周涛", 20, 20, 30, 2, 2, d(-180), d(-30), "双回路切换"),
        ("YJ-TD-02", "停电", d(-140), d(-140), "设备部", "周涛", 20, 26, 30, 1, 1, d(-110), d(40), "实参与大于应参与（故意）"),
        ("YJ-TD-03", "停电", d(-60), d(-58), "设备部", "何勇", 20, 20, 35, 2, 2, d(-30), d(120), "发电机启动"),
        # 网络安全 4 次（最后一条和 YJ-WL-02 撞号，且计划已过还没演练）
        ("YJ-WL-01", "网络安全", d(-200), d(-200), "信息部", "马超", 15, 14, 90, 3, 3, d(-170), d(-20), "勒索病毒桌面推演"),
        ("YJ-WL-02", "网络安全", d(-120), d(-120), "信息部", "马超", 15, 15, 120, 2, 2, d(-90), d(60), "断网隔离演练"),
        ("YJ-WL-03", "网络安全", d(-50), d(-50), "信息部", "马超", 15, 13, 90, 4, 1, d(10), d(130), "整改中"),
        ("YJ-WL-02", "网络安全", d(-15), None, "信息部", "马超", 15, None, None, None, None, None, d(180), "计划已过还没演练（逾期）+ 编号与上面重复（故意）"),
    ]
    for i, r in enumerate(rows, 4):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if isinstance(v, date):
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([13, 12, 12, 12, 12, 9, 10, 10, 9, 10, 9, 12, 14, 34], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("怎么填")
    tips = [
        ("应急演练记录怎么填", True),
        ("一次演练一行，列名照「演练记录」那张表；列的顺序随便，脚本按列名认。", False),
        ("类型只能写：消防、疏散、防汛、危化品泄漏、停电、网络安全、其他。写「火灾」「泄露」「网络攻击」也认。", False),
        ("计划日期和实际日期都填：计划日期用来算逾期和按时率，实际日期用来算同类型间隔。还没演练的，实际日期空着。", False),
        ("应参与人数填方案里该到的岗位人数，实参与人数按签到表填；外来观摩的不算实参与。", False),
        ("发现问题数、已整改数：一次演练发现几个问题、改完了几个，整改率就是这两个数的比。", False),
        ("整改期限要在实际演练日期之后；日期倒着填会被报出来。", False),
        ("下次演练计划日：填上年度计划里排的日期；暂时没排的可以先空着，脚本按上次实际日期 + 180 天给建议。", False),
        ("编号重复、实参与大于应参与、已整改多于问题数都会被报出来，先自查一遍再交。", False),
    ]
    for i, (t, bold) in enumerate(tips, 1):
        c = ws2.cell(i, 1, t)
        if bold:
            c.font = Font(bold=True, size=13)
        ws2.merge_cells(start_row=i, start_column=1, end_row=i, end_column=8)
    ws2.column_dimensions["A"].width = 110

    ws3 = wb.create_sheet("故意埋的问题")
    problems = [
        ("问题", "哪一条", "怎么留的"),
        ("已整改多于问题数", "YJ-XF-03", "发现 3 项、已整改写 5 项"),
        ("实参与大于应参与", "YJ-TD-02", "应参与 20、实参与 26"),
        ("日期倒挂", "YJ-FX-02", "整改期限早于实际演练日期"),
        ("下次演练日缺失", "YJ-WH-03", "下次演练计划日空着，年度计划按上次实际 + 180 天建议"),
        ("编号重复", "YJ-WL-02（两行）", "照抄一行改日期，编号没改"),
        ("逾期未演练", "YJ-WL-02 第二行", "计划日期已过、实际日期空着"),
        ("超期未整改", "YJ-XF-05", "整改期限已过，发现 3 项只改完 2 项"),
    ]
    for i, r in enumerate(problems, 1):
        for j, v in enumerate(r, 1):
            c = ws3.cell(i, j, v)
            if i == 1:
                c.font = Font(bold=True)
                c.fill = head_fill
    for j, w in enumerate([22, 26, 46], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    print(f"已存：{out}（三张表：演练记录 {len(rows)} 条、怎么填、故意埋的问题）")
    print("覆盖 6 种类型：消防 6、疏散 4、防汛 4、危化品泄漏 3、停电 3、网络安全 4")
    print("故意埋的 7 处问题：")
    print("  1. YJ-XF-03 发现 3 项、已整改写 5 项（已整改多于问题数）")
    print("  2. YJ-TD-02 应参与 20、实参与 26（实参与大于应参与）")
    print("  3. YJ-FX-02 整改期限早于实际演练日期（日期倒挂）")
    print("  4. YJ-WH-03 没填下次演练计划日")
    print("  5. YJ-WL-02 出现两次（编号重复）")
    print("  6. YJ-WL-02 第二行计划已过、实际空着（逾期未演练）")
    print("  7. YJ-XF-05 整改期限已过，3 项只改完 2 项（超期未整改）")
    print("\n接着跑：report 演练记录.xlsx，再跑 check（内置例子自检）。")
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
    print("只用 openpyxl 和标准库（datetime 算日期），不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="dr.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("report", help="出演练记录表、整改跟踪、年度演练计划三个 Excel")
    c.add_argument("file", help="演练记录文件（xlsx/csv）")
    c.add_argument("--sheet", help="记录在 Excel 的第几张表")
    c.add_argument("--interval-days", type=int, default=INTERVAL_DAYS,
                   help="同类型两次演练间隔超过多少天提醒，默认 180")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算逾期和超期（默认今天）")

    c = s.add_parser("check", help="内置小例子自检：参与率、整改率、按时、间隔、校验项、年度计划")
    c.add_argument("--today", help="保留参数（自检固定用 2026-12-06）")

    c = s.add_parser("sample", help="造示例记录（30 条，覆盖 6 种类型，含故意埋的问题）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="示例日期按哪天排（默认今天）")
    return hk.run(p, {"report": cmd_report, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
