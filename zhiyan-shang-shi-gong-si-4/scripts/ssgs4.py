"""上市公司内控缺陷自查：读控制点表（循环 采购/销售/资金/存货/固定资产/费用/税务、控制点、
执行状态 有效/失效/未执行、发现日、缺陷描述、缺陷等级 重大/重要/一般、整改责任人、整改期限），
按循环汇总控制点数、执行率（有效 ÷ 总数）、缺陷数和等级分布，算整改逾期（整改期限早于基准日
且状态不是有效，即未关闭）；查循环不在枚举、执行状态不认识、等级不认识、控制点重复、
整改期限早于发现日、责任人空缺、等级有但描述空。
出内控自查表、缺陷清单、汇总三份 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("内控缺陷自查只按控制点表里的记录算，对照的是上市公司内控评价的常用口径；"
            "缺陷定级、整改是否到位、能不能认定有效，以监管规则、审计委员会和年审会计师的意见为准，"
            "这里不是审计意见，也不能代替内控评价报告。")

LOOPS = [
    {"key": "采购", "alias": ("采购", "采购与付款", "采购付款", "采购循环", "供应商")},
    {"key": "销售", "alias": ("销售", "销售与收款", "销售收款", "销售循环", "收款")},
    {"key": "资金", "alias": ("资金", "资金管理", "货币资金", "现金", "银行", "出纳")},
    {"key": "存货", "alias": ("存货", "库存", "仓储", "盘点", "在制品")},
    {"key": "固定资产", "alias": ("固定资产", "固定资产管理", "资产管理", "设备", "在建工程", "折旧")},
    {"key": "费用", "alias": ("费用", "费用报销", "报销", "期间费用", "管理费用", "销售费用")},
    {"key": "税务", "alias": ("税务", "税务管理", "纳税", "税收", "发票")},
]
LOOP_KEYS = [x["key"] for x in LOOPS]

STATUS_MAP = {
    "有效": ("有效", "执行有效", "运行有效", "已执行", "在运行", "正常", "执行到位"),
    "失效": ("失效", "执行失效", "控制失效", "无效", "失效运行", "未有效执行", "形同虚设"),
    "未执行": ("未执行", "未运行", "未开展", "没执行", "未实施", "尚未执行", "待执行"),
}
STATUS_ORDER = ("有效", "失效", "未执行")

LEVEL_MAP = {
    "重大": ("重大", "重大缺陷", "重大错报", "重大风险"),
    "重要": ("重要", "重要缺陷", "重要风险"),
    "一般": ("一般", "一般缺陷", "轻微", "普通", "较小"),
}
LEVEL_ORDER = ("重大", "重要", "一般")

# ---------- 表头 ----------

CTL_ALIASES = {
    "loop": ("循环", "业务循环", "流程", "业务循环类别", "循环类别", "模块", "环节"),
    "point": ("控制点", "控制点名称", "控制活动", "关键控制点", "控制措施", "控制项", "控制环节"),
    "status": ("执行状态", "状态", "执行情况", "运行状态", "控制状态", "执行有效性", "有效性"),
    "found": ("发现日", "发现日期", "缺陷发现日", "识别日期", "检查日期", "测试日期"),
    "desc": ("缺陷描述", "缺陷", "问题描述", "缺陷情况", "问题", "缺陷说明"),
    "level": ("缺陷等级", "等级", "缺陷级别", "重要性", "严重程度", "缺陷程度"),
    "owner": ("整改责任人", "责任人", "整改负责人", "责任人姓名", "整改人", "负责部门"),
    "deadline": ("整改期限", "期限", "整改完成期限", "整改截止日", "计划完成", "整改完成时间",
                 "截止日期"),
}
CTL_ORDER = ["loop", "point", "status", "found", "desc", "level", "owner", "deadline"]
CTL_LABEL = {"loop": "循环", "point": "控制点", "status": "执行状态", "found": "发现日",
             "desc": "缺陷描述", "level": "缺陷等级", "owner": "整改责任人", "deadline": "整改期限"}

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|^(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})$")
EXCEL_EPOCH = date(1899, 12, 30)

BLANK_WORDS = ("", "无", "暂无", "没有", "-", "—", "/", "待补", "未提供")


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def norm_text(s):
    return re.sub(r"[、，,。;；\-—_/【】\[\]（）()]+", "", norm(s))


def detect_columns(headers, aliases, order):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in order:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in [norm(a) for a in aliases[role]]:
                found[role] = i
                used.add(i)
                break
    for role in order:
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if any(norm(a) and norm(a) in h for a in aliases[role]):
                found[role] = i
                used.add(i)
                break
    return found


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, CTL_ALIASES, CTL_ORDER)
        if "point" not in cols:
            continue
        sc = len(cols) + (3 if "loop" in cols else 0) + (2 if "status" in cols else 0)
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


def match_loop(text):
    t = norm_text(text)
    if not t:
        return None
    best = (0, None)
    for i, b in enumerate(LOOPS):
        for a in b["alias"]:
            na = norm_text(a)
            if na and na in t and len(na) > best[0]:
                best = (len(na), i)
    return best[1]


def match_status(v):
    s = norm(v)
    for k in STATUS_ORDER:
        if s in [norm(x) for x in STATUS_MAP[k]]:
            return k
    return None


def match_level(v):
    s = norm(v)
    for k in LEVEL_ORDER:
        if s in [norm(x) for x in LEVEL_MAP[k]]:
            return k
    return None


def is_blank(v):
    return str(v or "").strip() in BLANK_WORDS


# ---------- 读表 ----------

def load_controls(f, sheet=None):
    books = open_book(f, sheet)
    for name, rows in books:
        hi, cols, sc = find_header(rows)
        if hi is not None:
            break
    else:
        raise hk.UserError("没找到控制点表：表头里要有「控制点」列，循环、执行状态、缺陷等级各一列")

    controls = []
    for i, r in enumerate(rows[hi + 1:], hi + 2):
        def cell(role):
            j = cols.get(role)
            if j is None or j >= len(r):
                return None
            return r[j]
        point = cell("point")
        text = str(point).strip() if point is not None else ""
        if not text and all(cell(x) is None or str(cell(x)).strip() == "" for x in CTL_ORDER
                            if x != "point"):
            continue
        loop_raw = cell("loop")
        status_raw = cell("status")
        found_raw = cell("found")
        desc = cell("desc")
        level_raw = cell("level")
        owner = cell("owner")
        dl = cell("deadline")
        controls.append({
            "row": i,
            "loop": match_loop(loop_raw),
            "loop_raw": "" if loop_raw is None else str(loop_raw).strip(),
            "point": text,
            "point_raw": point,
            "status": match_status(status_raw),
            "status_raw": "" if status_raw is None else str(status_raw).strip(),
            "found": parse_date(found_raw),
            "found_raw": "" if found_raw is None else str(found_raw).strip(),
            "desc": "" if desc is None else str(desc).strip(),
            "level": match_level(level_raw),
            "level_raw": "" if level_raw is None else str(level_raw).strip(),
            "owner": "" if owner is None else str(owner).strip(),
            "deadline": parse_date(dl),
            "deadline_raw": "" if dl is None else str(dl).strip(),
        })
    if not controls:
        raise hk.UserError(f"「{name}」里只有表头，没有控制点；先跑 sample 看看表该怎么填")
    return f, name, controls, cols


# ---------- 计算 ----------

def pct(x):
    if x is None:
        return "—"
    return f"{x.quantize(Decimal('0.1'), rounding=ROUND_HALF_UP)}%"


def div(a, b):
    if not b:
        return Decimal(0)
    return Decimal(a) / Decimal(b) * 100


def analyze(controls, today):
    issues = []
    rows = []
    seen = {}
    loop_stats = {k: {"n": 0, "有效": 0, "失效": 0, "未执行": 0, "状态不认识": 0,
                      "defects": 0, "重大": 0, "重要": 0, "一般": 0, "等级不认识": 0,
                      "overdue": 0} for k in LOOP_KEYS}
    unknown_loop = 0
    dup = 0
    bad_status = 0
    bad_level = 0
    no_owner = 0
    overdue_n = 0

    def add(lv, r, kind, what, fix):
        issues.append({"lv": lv, "row": r["row"] if r else None,
                       "who": (f"{r['loop_raw'] or '未填循环'} / {r['point']}" if r else "汇总"),
                       "kind": kind, "what": what, "fix": fix})

    for r in controls:
        flags = []
        is_dup = False
        defect = bool(r["desc"]) or bool(r["level_raw"])
        overdue = False

        if not r["loop_raw"]:
            add("✘", r, "循环缺失", "循环没填", "填 采购 / 销售 / 资金 / 存货 / 固定资产 / 费用 / 税务")
        elif r["loop"] is None:
            unknown_loop += 1
            add("✘", r, "循环不认识", f"循环写的是「{r['loop_raw']}」",
                "只能写 采购 / 销售 / 资金 / 存货 / 固定资产 / 费用 / 税务；"
                "写「业务循环」也没用，按实际流程归到一个枚举里")

        if not r["point"]:
            add("✘", r, "控制点为空", "这一行没写控制点", "补控制点名称；空白行直接删掉")

        if not r["status_raw"]:
            add("✘", r, "状态缺失", "执行状态没填", "填 有效 / 失效 / 未执行 三选一")
        elif r["status"] is None:
            bad_status += 1
            add("✘", r, "状态不认识", f"执行状态写的是「{r['status_raw']}」",
                "改成 有效 / 失效 / 未执行；「部分有效」「基本有效」这种要拆开或统一口径")

        if r["level_raw"] and r["level"] is None:
            bad_level += 1
            add("✘", r, "等级不认识", f"缺陷等级写的是「{r['level_raw']}」",
                "改成 重大 / 重要 / 一般；「较大」不是标准等级，按影响金额和可能性重新定级")
        if r["level_raw"] and not r["desc"]:
            add("✘", r, "等级有描述空", f"缺陷等级写了「{r['level_raw']}」，但缺陷描述是空的",
                "把缺陷是什么、影响哪些科目、涉及金额写清楚，光有等级没法整改和复核")
        if r["desc"] and not r["level_raw"]:
            add("⚠", r, "缺陷未定级", "写了缺陷描述，但缺陷等级没填",
                "按影响金额、涉及科目和发生可能性定级（重大 / 重要 / 一般）")

        if r["found_raw"] and not r["found"]:
            add("✘", r, "日期认不出", f"发现日写的是「{r['found_raw']}」，认不出日期",
                "写成 2026-12-31、2026/12/31、2026年12月31日 或 20261231")
        if r["deadline_raw"] and not r["deadline"]:
            add("✘", r, "日期认不出", f"整改期限写的是「{r['deadline_raw']}」，认不出日期",
                "写成 2026-12-31、2026/12/31、2026年12月31日 或 20261231")

        if r["found"] and r["deadline"] and r["deadline"] < r["found"]:
            add("✘", r, "期限早于发现日", f"整改期限 {r['deadline'].isoformat()} 早于发现日 "
                                        f"{r['found'].isoformat()}",
                "整改期限要晚于发现日；发现日填错的改成实际发现那天")

        if defect and not r["found"]:
            add("⚠", r, "发现日缺失", "有缺陷但发现日没填", "补缺陷发现日，整改期和披露都按它算")
        if defect and not r["deadline_raw"]:
            add("⚠", r, "整改期限缺失", "有缺陷但整改期限没填", "补整改完成期限，逾期才催得动")
        if defect and is_blank(r["owner"]):
            no_owner += 1
            add("⚠", r, "责任人空", "有缺陷但整改责任人没填", "指定整改责任人，写姓名或岗位")

        if (r["status"] and r["status"] != "有效" and r["deadline"] and r["deadline"] < today):
            overdue = True
            overdue_n += 1
            days = (today - r["deadline"]).days
            flags.append(f"逾期 {days} 天")
            add("✘", r, "整改逾期", f"整改期限 {r['deadline'].isoformat()} 已过 {days} 天，"
                                    f"执行状态还是{r['status']}（未关闭）",
                "先出整改计划并定完成日；重大缺陷整改完要重新做穿行测试，别只改台账")

        if r["loop"] is not None and r["point"]:
            key = (r["loop"], norm_text(r["point"]))
            if key in seen:
                is_dup = True
                dup += 1
                add("✘", r, "控制点重复", f"「{r['point']}」在{LOOPS[r['loop']]['key']}循环第 "
                                          f"{seen[key]} 行也有",
                    "同一控制点只留一行；多个子控制点按「申请-审批-复核」拆开写，别复制粘贴")
            else:
                seen[key] = r["row"]

        if r["loop"] is not None and not is_dup:
            d = loop_stats[LOOPS[r["loop"]]["key"]]
            d["n"] += 1
            if r["status"] in STATUS_ORDER:
                d[r["status"]] += 1
            else:
                d["状态不认识"] += 1
            if defect:
                d["defects"] += 1
                if r["level"] in LEVEL_ORDER:
                    d[r["level"]] += 1
                elif r["level_raw"]:
                    d["等级不认识"] += 1
            if overdue:
                d["overdue"] += 1

        if is_dup:
            judge = "重复"
        elif r["loop_raw"] and r["loop"] is None:
            judge = "循环不认识"
        elif not r["point"]:
            judge = "控制点为空"
        elif r["status"] is None:
            judge = "状态不认识" if r["status_raw"] else "状态未填"
        elif defect:
            judge = "缺陷"
        else:
            judge = "正常"
        rows.append({"r": r, "dup": is_dup, "defect": defect, "overdue": overdue,
                     "judgment": judge, "flags": flags,
                     "status_label": r["status"] or ("状态未填" if not r["status_raw"] else "状态不认识")})

    total_controls = sum(d["n"] for d in loop_stats.values())
    eff = sum(d["有效"] for d in loop_stats.values())
    defects = sum(1 for x in rows if x["defect"] and not x["dup"])
    levels = {k: 0 for k in LEVEL_ORDER}
    levels["等级不认识"] = 0
    for x in rows:
        if not x["defect"] or x["dup"]:
            continue
        if x["r"]["level"] in LEVEL_ORDER:
            levels[x["r"]["level"]] += 1
        elif x["r"]["level_raw"]:
            levels["等级不认识"] += 1

    stats = {
        "rows": len(controls),
        "controls": total_controls,
        "eff": eff,
        "exec_rate": div(eff, total_controls),
        "status": {k: sum(d[k] for d in loop_stats.values()) for k in STATUS_ORDER}
                  | {"状态不认识": sum(d["状态不认识"] for d in loop_stats.values())},
        "defects": defects,
        "levels": levels,
        "overdue": overdue_n,
        "no_owner": no_owner,
        "dup": dup,
        "unknown_loop": unknown_loop,
        "bad_status": bad_status,
        "bad_level": bad_level,
        "issues": len(issues),
        "loop_stats": loop_stats,
        "excluded": len(controls) - total_controls,
    }
    return rows, issues, stats


# ---------- 输出 ----------

def _fill(x):
    from openpyxl.styles import PatternFill
    return PatternFill("solid", fgColor=x)


def _title(ws, text):
    from openpyxl.styles import Font
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=12)


def _head(ws, row, n, widths=None):
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter
    for j in range(1, n + 1):
        c = ws.cell(row, j)
        c.font = Font(bold=True)
        c.fill = _fill("DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w


LW = {"✘": "F8CBAD", "⚠": "FFF2CC", "·": "F2F2F2"}
STATUS_FILL = {"有效": "E2EFDA", "失效": "F8CBAD", "未执行": "FFF2CC"}
JUDGE_FILL = {"正常": "E2EFDA", "缺陷": "FFF2CC", "重复": "F2F2F2",
              "循环不认识": "F8CBAD", "控制点为空": "F8CBAD",
              "状态不认识": "F8CBAD", "状态未填": "F8CBAD"}
LEVEL_FILL = {"重大": "F8CBAD", "重要": "FFF2CC", "一般": "E2EFDA", "等级不认识": "F2F2F2"}


def build_detail(path, rows, stats, meta):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "控制点明细"
    head = ["序号", "源表行", "循环", "控制点", "执行状态", "发现日", "缺陷描述", "缺陷等级",
            "整改责任人", "整改期限", "逾期天数", "判定", "风险标记"]
    _title(ws, "上市公司内控控制点自查表")
    ws.append([])
    ws.append(head)
    _head(ws, 3, len(head), [6, 8, 10, 30, 12, 12, 40, 10, 14, 12, 9, 12, 16])
    today = meta["today"]
    for k, rw in enumerate(rows, 1):
        r = rw["r"]
        days = (today - r["deadline"]).days if rw["overdue"] else None
        ws.append([k, r["row"],
                   LOOPS[r["loop"]]["key"] if r["loop"] is not None else (r["loop_raw"] or "—"),
                   r["point"] or "（空）", rw["status_label"],
                   r["found"].isoformat() if r["found"] else (r["found_raw"] or "—"),
                   r["desc"] or "—",
                   r["level"] if r["level"] else (r["level_raw"] or "—"),
                   r["owner"] or "—",
                   r["deadline"].isoformat() if r["deadline"] else (r["deadline_raw"] or "—"),
                   days if days is not None else "—",
                   rw["judgment"],
                   "；".join(rw["flags"]) or "—"])
        if days is not None:
            ws.cell(ws.max_row, 11).number_format = "0"
        ws.cell(ws.max_row, 5).fill = _fill(STATUS_FILL.get(r["status"] or "", "FFFFFF"))
        ws.cell(ws.max_row, 12).fill = _fill(JUDGE_FILL.get(rw["judgment"], "FFFFFF"))
        if r["level"] or (r["level_raw"] and not r["level"]):
            ws.cell(ws.max_row, 8).fill = _fill(
                LEVEL_FILL.get(r["level"] or "等级不认识", "FFFFFF"))
        if rw["overdue"]:
            ws.cell(ws.max_row, 11).fill = _fill("F8CBAD")
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("按循环汇总")
    head2 = ["循环", "控制点数", "有效", "失效", "未执行", "状态不认识", "执行率",
             "缺陷数", "重大", "重要", "一般", "等级不认识", "整改逾期"]
    _title(ws2, f"按循环汇总（执行率 = 有效 ÷ 控制点数，整体 {pct(stats['exec_rate'])}）")
    ws2.append([])
    ws2.append(head2)
    _head(ws2, 3, len(head2), [10, 11, 8, 8, 8, 11, 9, 9, 7, 7, 7, 11, 9])
    for key in LOOP_KEYS:
        d = stats["loop_stats"][key]
        ws2.append([key, d["n"], d["有效"], d["失效"], d["未执行"], d["状态不认识"],
                    pct(div(d["有效"], d["n"])), d["defects"], d["重大"], d["重要"], d["一般"],
                    d["等级不认识"], d["overdue"]])
    ws2.append(["合计", stats["controls"], stats["status"]["有效"], stats["status"]["失效"],
                stats["status"]["未执行"], stats["status"]["状态不认识"], pct(stats["exec_rate"]),
                stats["defects"], stats["levels"]["重大"], stats["levels"]["重要"],
                stats["levels"]["一般"], stats["levels"]["等级不认识"], stats["overdue"]])
    from openpyxl.styles import Font
    for j in range(1, len(head2) + 1):
        ws2.cell(ws2.max_row, j).font = Font(bold=True)
        ws2.cell(ws2.max_row, j).fill = _fill("F2F2F2")
    ws2.freeze_panes = "A4"

    ws3 = wb.create_sheet("口径说明")
    _title(ws3, "怎么算的")
    lines = [
        f"读的是：{meta['file']}「{meta['sheet']}」，共 {stats['rows']} 行控制点。",
        f"计入汇总的控制点 {stats['controls']} 条；重复控制点 {stats['dup']} 条、循环不认识 "
        f"{stats['unknown_loop']} 条不计入（共 {stats['excluded']} 条单列在明细和问题清单里）。",
        "执行率 = 该循环执行状态为「有效」的控制点数 ÷ 该循环控制点数；状态不认识的计入分母、不算有效。",
        "缺陷 = 缺陷描述非空，或缺陷等级非空；只有等级没有描述的也计一笔，同时报「等级有描述空」。",
        "整改逾期 = 整改期限早于基准日（" + meta["today"].isoformat() + "），且执行状态不是「有效」。"
        "「有效」视为已整改到位、已关闭，所以不按逾期算；失效、未执行都算未关闭。",
        "重大 / 重要 / 一般按缺陷等级列的取值统计；写「较大」「严重」这种不在枚举里的，单列成「等级不认识」。",
        DISCLAIM,
    ]
    for i, t in enumerate(lines, 3):
        ws3.cell(i, 1, t)
    ws3.column_dimensions["A"].width = 100
    wb.save(str(path))


def _advice(rw):
    r = rw["r"]
    lv = r["level"]
    if lv == "重大":
        s = "先做临时控制、报审计委员会，限期整改并重新穿行测试"
    elif lv == "重要":
        s = "限期整改，补测试底稿，整改后复测"
    elif lv == "一般":
        s = "纳入整改台账，随下次内控评价复核"
    else:
        s = "先按影响金额和发生可能性定级，再排整改"
    if rw["overdue"]:
        s = "已逾期，先出整改计划。 " + s
    if is_blank(r["owner"]):
        s += "；先定责任人"
    return s


def build_defects(path, rows, issues, stats, meta):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "缺陷明细"
    head = ["序号", "源表行", "循环", "控制点", "缺陷描述", "缺陷等级", "发现日", "整改期限",
            "逾期天数", "整改责任人", "优先级", "整改建议"]
    _title(ws, f"缺陷清单（{stats['defects']} 条：重大 {stats['levels']['重大']}、"
               f"重要 {stats['levels']['重要']}、一般 {stats['levels']['一般']}"
               + (f"、等级不认识 {stats['levels']['等级不认识']}" if stats["levels"]["等级不认识"] else "")
               + "）")
    ws.append([])
    ws.append(head)
    _head(ws, 3, len(head), [6, 8, 10, 28, 40, 10, 12, 12, 9, 14, 9, 40])
    pri = {"重大": "P1", "重要": "P2", "一般": "P3"}
    order = {"重大": 0, "重要": 1, "一般": 2, "": 3}
    lst = [x for x in rows if x["defect"] and not x["dup"]]
    lst.sort(key=lambda x: (order.get(x["r"]["level"], 4),
                            x["r"]["deadline"] or date.max,
                            x["r"]["row"]))
    for k, rw in enumerate(lst, 1):
        r = rw["r"]
        days = (meta["today"] - r["deadline"]).days if rw["overdue"] else None
        ws.append([k, r["row"],
                   LOOPS[r["loop"]]["key"] if r["loop"] is not None else (r["loop_raw"] or "—"),
                   r["point"], r["desc"] or "（没写描述）",
                   r["level"] if r["level"] else (r["level_raw"] or "未定级"),
                   r["found"].isoformat() if r["found"] else "—",
                   r["deadline"].isoformat() if r["deadline"] else "—",
                   days if days is not None else "—",
                   r["owner"] or "—", pri.get(r["level"], "待定级"), _advice(rw)])
        if days is not None:
            ws.cell(ws.max_row, 9).number_format = "0"
            ws.cell(ws.max_row, 9).fill = _fill("F8CBAD")
        ws.cell(ws.max_row, 6).fill = _fill(LEVEL_FILL.get(r["level"] or "等级不认识", "FFFFFF"))
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("问题清单")
    head2 = ["级别", "源表行", "对象", "问题", "怎么改"]
    _title(ws2, "问题清单（✘ 必须改、⚠ 留意、· 看一眼）")
    ws2.append([])
    ws2.append(head2)
    _head(ws2, 3, len(head2), [8, 9, 24, 66, 64])
    order2 = {"✘": 0, "⚠": 1, "·": 2}
    for p in sorted(issues, key=lambda x: (order2.get(x["lv"], 9), x["row"] or 0)):
        ws2.append([p["lv"], p["row"] or "汇总", p["who"], p["what"], p["fix"]])
        ws2.cell(ws2.max_row, 1).fill = _fill(LW.get(p["lv"], "FFFFFF"))
    if not issues:
        ws2.append(["·", "—", "—", "没有发现问题", "循环、状态、等级、期限都对得上，按自查表留档"])
    ws2.freeze_panes = "A4"

    ws3 = wb.create_sheet("统计")
    _title(ws3, "按问题类型统计")
    ws3.append([])
    ws3.append(["问题类型", "数量"])
    _head(ws3, 3, 2, [24, 10])
    kinds = {}
    for p in issues:
        kinds[p["kind"]] = kinds.get(p["kind"], 0) + 1
    for k, v in sorted(kinds.items(), key=lambda x: (-x[1], x[0])):
        ws3.append([k, v])
    ws3.append(["合计", len(issues)])
    wb.save(str(path))


def build_summary(path, issues, stats, meta):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "汇总"
    _title(ws, "上市公司内控缺陷自查汇总")
    ws.append([])
    ws.append(["项目", "数值", "说明"])
    _head(ws, 3, 3, [24, 18, 62])
    lv = stats["levels"]
    rows_out = [
        ("读取文件", meta["file"], f"工作表「{meta['sheet']}」"),
        ("基准日", meta["today"].isoformat(), "整改逾期按这天算，--today 可改"),
        ("控制点行数", stats["rows"], "含重复、循环不认识的"),
        ("计入汇总控制点", stats["controls"], f"重复 {stats['dup']} 条、循环不认识 "
                                          f"{stats['unknown_loop']} 条不计入"),
        ("有效", stats["status"]["有效"], ""),
        ("失效", stats["status"]["失效"], ""),
        ("未执行", stats["status"]["未执行"], ""),
        ("状态不认识", stats["status"]["状态不认识"], ""),
        ("执行率", pct(stats["exec_rate"]), "有效 ÷ 计入汇总的控制点"),
        ("缺陷数", stats["defects"], "有描述或有等级"),
        ("重大缺陷", lv["重大"], "P1"),
        ("重要缺陷", lv["重要"], "P2"),
        ("一般缺陷", lv["一般"], "P3"),
        ("等级不认识", lv["等级不认识"], "等级不在 重大/重要/一般 里"),
        ("整改逾期", stats["overdue"], "期限早于基准日且状态不是有效"),
        ("责任人空", stats["no_owner"], "有缺陷但没写整改责任人"),
        ("重复控制点", stats["dup"], "循环 + 控制点相同"),
        ("问题合计", stats["issues"], "✘ 必须先改"),
    ]
    for x in rows_out:
        ws.append(list(x))
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("按循环")
    head2 = ["循环", "控制点", "有效", "失效", "未执行", "状态不认识", "执行率",
             "缺陷数", "重大", "重要", "一般", "整改逾期"]
    ws2.append(head2)
    _head(ws2, 1, len(head2), [10, 9, 8, 8, 8, 11, 9, 9, 7, 7, 7, 9])
    for key in LOOP_KEYS:
        d = stats["loop_stats"][key]
        ws2.append([key, d["n"], d["有效"], d["失效"], d["未执行"], d["状态不认识"],
                    pct(div(d["有效"], d["n"])), d["defects"], d["重大"], d["重要"], d["一般"],
                    d["overdue"]])
    ws2.append(["合计", stats["controls"], stats["status"]["有效"], stats["status"]["失效"],
                stats["status"]["未执行"], stats["status"]["状态不认识"], pct(stats["exec_rate"]),
                stats["defects"], lv["重大"], lv["重要"], lv["一般"], stats["overdue"]])

    ws3 = wb.create_sheet("按等级")
    ws3.append(["缺陷等级", "数量", "占缺陷比", "优先级"])
    _head(ws3, 1, 4, [12, 10, 12, 10])
    for k in LEVEL_ORDER:
        ws3.append([k, lv[k], pct(div(lv[k], stats["defects"])) if stats["defects"] else "—",
                    {"重大": "P1", "重要": "P2", "一般": "P3"}[k]])
    if lv["等级不认识"]:
        ws3.append(["等级不认识", lv["等级不认识"],
                    pct(div(lv["等级不认识"], stats["defects"])), "待定级"])
    ws3.append(["合计", stats["defects"], "100.0%", ""])

    ws4 = wb.create_sheet("结论")
    _title(ws4, "结论")
    lines = [
        f"计入汇总的控制点 {stats['controls']} 条，执行率 {pct(stats['exec_rate'])}"
        f"（有效 {stats['status']['有效']}、失效 {stats['status']['失效']}、"
        f"未执行 {stats['status']['未执行']}）。",
        f"缺陷 {stats['defects']} 条：重大 {lv['重大']}、重要 {lv['重要']}、一般 {lv['一般']}"
        + (f"、等级不认识 {lv['等级不认识']}" if lv["等级不认识"] else "") + "。",
    ]
    if lv["重大"]:
        lines.append(f"重大缺陷 {lv['重大']} 条要先处理：定临时控制、报审计委员会、限期整改，"
                     "整改后再做穿行测试。")
    if stats["overdue"]:
        lines.append(f"整改逾期 {stats['overdue']} 条：按缺陷清单的源表行号逐条催，逾期项在内控评价里"
                     "要说明原因和补救措施。")
    if stats["no_owner"]:
        lines.append(f"责任人空 {stats['no_owner']} 条：没人认领的缺陷整改不动，先把人定下来。")
    if stats["issues"] == 0:
        lines.append("没有发现问题：循环、状态、等级、期限都对得上。")
    lines.append("本表只做内部自查和与年审会计师沟通用，不构成审计意见，也不代替内控评价报告。")
    for i, t in enumerate(lines, 3):
        ws4.cell(i, 1, t)
    ws4.column_dimensions["A"].width = 110
    wb.save(str(path))


def print_result(rows, issues, stats, meta):
    print(f"体检：{meta['file']}「{meta['sheet']}」{stats['rows']} 行控制点")
    print(f"计入汇总 {stats['controls']} 条（"
          + "、".join(f"{k} {stats['loop_stats'][k]['n']}" for k in LOOP_KEYS)
          + f"）；重复 {stats['dup']} 条、循环不认识 {stats['unknown_loop']} 条不计入")
    print(f"执行率：{stats['eff']} / {stats['controls']} = {pct(stats['exec_rate'])}"
          f"（有效 {stats['status']['有效']}、失效 {stats['status']['失效']}、"
          f"未执行 {stats['status']['未执行']}、状态不认识 {stats['status']['状态不认识']}）")
    lv = stats["levels"]
    print(f"缺陷：{stats['defects']} 条（重大 {lv['重大']}、重要 {lv['重要']}、一般 {lv['一般']}"
          + (f"、等级不认识 {lv['等级不认识']}" if lv["等级不认识"] else "") + "）")
    print(f"整改逾期 {stats['overdue']} 条　责任人空 {stats['no_owner']} 条　"
          f"重复控制点 {stats['dup']} 条　等级不认识 {stats['bad_level']} 条　"
          f"状态不认识 {stats['bad_status']} 条")
    if not issues:
        print("\n没有发现问题：循环、状态、等级、期限都对得上。")
        return
    lv_name = {"✘": "必须改", "⚠": "留意", "·": "看一眼"}
    print(f"\n问题 {len(issues)} 条：")
    for x in ("✘", "⚠", "·"):
        lst = [p for p in issues if p["lv"] == x]
        if not lst:
            continue
        print(f"\n{x} {lv_name[x]}（{len(lst)} 条）")
        for p in lst:
            where = f"源表第 {p['row']} 行" if p["row"] else "汇总"
            print(f"  · {where} {p['who']}：{p['what']}")
            print(f"    怎么改：{p['fix']}")


# ---------- 命令 ----------

def parse_today(s):
    if not s:
        return date.today()
    d = parse_date(s)
    if not d:
        raise hk.UserError(f"--today 要写日期（比如 2026-12-31）：{s}")
    return d


def cmd_check(a):
    if not a.file:
        return selftest()
    today = parse_today(a.today)
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    f, name, controls, cols = load_controls(f, a.sheet)
    rows, issues, stats = analyze(controls, today)
    meta = {"file": f.name, "sheet": name, "today": today}

    print_result(rows, issues, stats, meta)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "内控自查表.xlsx")
    x2 = hk.new_path(out_dir / "缺陷清单.xlsx")
    x3 = hk.new_path(out_dir / "汇总.xlsx")
    build_detail(x1, rows, stats, meta)
    build_defects(x2, rows, issues, stats, meta)
    build_summary(x3, issues, stats, meta)

    print("\n已生成：")
    print(f"  {x1}")
    print("    控制点明细（判定、风险标记、逾期天数）+ 按循环汇总 + 口径说明")
    print(f"  {x2}")
    print("    缺陷明细（等级、优先级、整改建议）+ 问题清单（✘ / ⚠ / ·）+ 统计")
    print(f"  {x3}")
    print("    汇总（执行率、缺陷分布、整改逾期）+ 按循环 + 按等级 + 结论")
    print("\n" + DISCLAIM)
    return 0


# ---------- 自检 ----------

def selftest():
    print("内置例子自检（上市公司内控缺陷自查）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def C(row, loop, point, status, found=None, desc="", level="", owner="张三",
          deadline=None, found_raw=None, deadline_raw=None, status_raw=None, level_raw=None):
        return {"row": row,
                "loop": match_loop(loop), "loop_raw": loop or "",
                "point": point or "", "point_raw": point,
                "status": match_status(status if status_raw is None else status_raw),
                "status_raw": (status if status_raw is None else status_raw) or "",
                "found": parse_date(found) if found is not None else None,
                "found_raw": (found if found_raw is None else found_raw) or "",
                "desc": desc or "",
                "level": match_level(level if level_raw is None else level_raw),
                "level_raw": (level if level_raw is None else level_raw) or "",
                "owner": owner or "",
                "deadline": parse_date(deadline) if deadline is not None else None,
                "deadline_raw": (deadline if deadline_raw is None else deadline_raw) or ""}

    today = date(2026, 12, 31)

    print("\n例子 1：循环、状态、等级比对")
    ok(match_loop("采购与付款") == 0, "「采购与付款」认到「采购」")
    ok(match_loop("货币资金") == 2, "「货币资金」认到「资金」")
    ok(match_loop("销售费用") == 5, "「销售费用」按最长关键词认到「费用」")
    ok(match_loop("固定资产管理") == 4, "「固定资产管理」认到「固定资产」")
    ok(match_loop("人力资源") is None, "「人力资源」不在枚举 → 认不出")
    ok(match_status("执行失效") == "失效" and match_status("未运行") == "未执行",
       "「执行失效」「未运行」都认")
    ok(match_status("部分有效") is None, "「部分有效」认不出")
    ok(match_level("重大缺陷") == "重大" and match_level("轻微") == "一般", "等级别名认")
    ok(match_level("较大") is None, "「较大」不是标准等级 → 认不出")

    print("\n例子 2：3 条控制点，2 有效，执行率 66.7%")
    base = [
        C(5, "采购", "供应商准入", "有效"),
        C(6, "采购", "订单复核", "失效", found="2026-11-01", desc="3 笔订单无合同",
          level="重大", owner="刘敏", deadline="2026-12-26"),
        C(7, "资金", "印鉴分管", "有效"),
    ]
    rows2, iss2, st2 = analyze(base, today)
    ok(st2["controls"] == 3 and st2["eff"] == 2 and pct(st2["exec_rate"]) == "66.7%",
       f"执行率 = 2 ÷ 3 = {pct(st2['exec_rate'])}（应 66.7%）")
    ok(st2["defects"] == 1 and st2["levels"]["重大"] == 1, "缺陷 1 条、重大 1 条")
    ok(st2["overdue"] == 1, "整改期限 12-26 早于 12-31、状态失效 → 逾期 1 条")
    ok(st2["loop_stats"]["采购"]["n"] == 2 and pct(div(2 - 1, 2)) == "50.0%",
       "采购循环 2 条、有效 1 条 → 执行率 50.0%")
    ok(len(iss2) == 1 and iss2[0]["kind"] == "整改逾期",
       f"只报 1 条「整改逾期」，其他字段都规整（实际 {len(iss2)} 条）")

    print("\n例子 3：有效不按逾期算，失效但期限未到也不算")
    e3 = [
        C(5, "采购", "A", "有效", found="2026-01-01", desc="已整改", level="一般",
          deadline="2026-06-01"),
        C(6, "销售", "B", "失效", found="2026-12-01", desc="未整改", level="重要",
          deadline="2027-03-01"),
    ]
    _, iss3, st3 = analyze(e3, today)
    ok(st3["overdue"] == 0, f"有效 + 期限已过 → 不逾期；失效 + 期限未到 → 不逾期（逾期 {st3['overdue']}）")
    ok(not any(p["kind"] == "整改逾期" for p in iss3), "不报「整改逾期」")

    print("\n例子 4：重复控制点去重、循环不认识单列")
    dup = [
        C(5, "采购", "供应商准入", "有效"),
        C(6, "采购", "供应商准入", "失效", found="2026-12-01", desc="重复那行", level="一般",
          deadline="2027-01-31"),
        C(7, "人力资源", "薪酬审批", "有效"),
    ]
    _, iss4, st4 = analyze(dup, today)
    kinds4 = [p["kind"] for p in iss4]
    ok("控制点重复" in kinds4, "同一循环同一控制点写两行 → 报「控制点重复」")
    ok("循环不认识" in kinds4, "「人力资源」→ 报「循环不认识」")
    ok(st4["controls"] == 1, f"只有采购 1 条计入汇总（实际 {st4['controls']}）")
    ok(st4["dup"] == 1 and st4["unknown_loop"] == 1, "重复 1、循环不认识 1")

    print("\n例子 5：期限早于发现日、等级有描述空")
    bad = [
        C(5, "销售", "退货审批", "失效", found="2026-12-05", desc="退货没审批",
          level="一般", deadline="2026-11-20"),
        C(6, "费用", "发票查验", "未执行", found="2026-11-01", desc="", level="一般",
          deadline="2027-01-31"),
    ]
    _, iss5, _ = analyze(bad, today)
    kinds5 = [p["kind"] for p in iss5]
    ok("期限早于发现日" in kinds5, "期限 11-20 早于发现日 12-05 → 报「期限早于发现日」")
    ok(any(p["kind"] == "等级有描述空" and p["row"] == 6 for p in iss5),
       "等级「一般」但描述空 → 报「等级有描述空」")
    ok(any(p["kind"] == "整改逾期" and p["row"] == 5 for p in iss5), "期限 11-20 已过 → 报「整改逾期」")

    print("\n例子 6：状态不认识、等级不认识、责任人空、期限缺失、未定级")
    odd = [
        C(5, "存货", "盘点差异处理", "部分有效", found="2026-12-01", deadline="2027-01-31"),
        C(6, "资金", "现金盘点", "失效", found="2026-12-01", desc="现金账实差 2000",
          level="较大", owner="", deadline=""),
        C(7, "税务", "申报复核", "失效", found="2026-12-01", desc="少申报附加税", level=""),
    ]
    _, iss6, st6 = analyze(odd, today)
    kinds6 = [p["kind"] for p in iss6]
    ok("状态不认识" in kinds6, "「部分有效」→ 报「状态不认识」")
    ok("等级不认识" in kinds6, "「较大」→ 报「等级不认识」")
    ok("责任人空" in kinds6, "有缺陷但责任人空 → 报「责任人空」")
    ok("整改期限缺失" in kinds6, "有缺陷但期限空 → 报「整改期限缺失」")
    ok("缺陷未定级" in kinds6, "有描述没等级 → 报「缺陷未定级」")
    ok(st6["bad_status"] == 1 and st6["bad_level"] == 1, "状态不认识 1、等级不认识 1")
    ok(st6["defects"] == 2, f"缺陷 2 条（现金盘点、税务申报）（实际 {st6['defects']}）")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：执行率、缺陷等级、逾期判定、重复去重、期限倒挂、状态和等级认得出错都对。")
    return 0


# ---------- sample ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = parse_today(a.today)

    def d(n):
        return today + timedelta(days=int(n))

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "控制点.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "控制点.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "控制点"
    ws["A1"] = "内控控制点与缺陷（示例，控制点和描述是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = ("22 行、7 个循环，故意留了：循环不认识 1、状态不认识 1、等级不认识 1、"
                "重复控制点 1、期限早于发现日 1、责任人空 1、等级有描述空 1、整改期限缺失 1、整改逾期 5。")
    ws.merge_cells("A2:I2")
    head = ["循环", "控制点", "执行状态", "发现日", "缺陷描述", "缺陷等级", "整改责任人", "整改期限"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    rows = [
        ("采购", "供应商准入审批", "有效", None, "", "", "刘敏", None),
        ("采购", "采购订单与合同复核", "失效", d(-50), "3 笔订单无采购合同", "重大", "刘敏", d(-10)),
        ("采购", "验收单与入库单匹配", "有效", None, "", "", "刘敏", None),
        ("销售", "客户信用评估", "有效", None, "", "", "王强", None),
        ("销售", "销售合同评审", "未执行", d(-30), "新客户未做信用评估", "重要", "王强", d(20)),
        ("销售", "收入确认单据复核", "有效", None, "", "", "王强", None),
        ("资金", "银行账户与印鉴分管", "失效", d(-20), "印鉴与网银 U 盾同一人保管", "重大", "陈静", d(-3)),
        ("资金", "大额付款双人复核", "有效", None, "", "", "陈静", None),
        ("资金", "银行余额调节表", "有效", None, "", "", "陈静", None),
        ("存货", "月度盘点", "有效", None, "", "", "赵磊", None),
        ("存货", "呆滞存货计提", "未执行", d(-25), "未计提存货跌价准备", "一般", "赵磊", d(15)),
        ("固定资产", "固定资产盘点", "有效", None, "", "", "孙丽", None),
        ("固定资产", "在建工程转固", "失效", d(-40), "已使用未转固", "重要", "", d(30)),
        ("费用", "费用报销审批", "有效", None, "", "", "周涛", None),
        ("费用", "发票查验", "未执行", d(-60), "", "一般", "周涛", d(-15)),
        ("税务", "纳税申报复核", "有效", None, "", "", "吴敏", None),
        ("税务", "进项税抵扣台账", "失效", d(-35), "抵扣凭证未勾选确认", "重要", "吴敏", d(-5)),
        ("人力资源", "薪酬审批", "有效", None, "", "", "郑凯", None),
        ("采购", "供应商准入审批", "有效", None, "", "", "刘敏", None),
        ("销售", "销售退回审批", "失效", d(-5), "退货未走审批", "一般", "王强", d(-20)),
        ("存货", "盘点差异处理", "部分有效", d(-12), "", "", "赵磊", d(10)),
        ("资金", "现金盘点", "失效", d(-18), "现金账实差 2,000 元", "较大", "孙丽", None),
    ]
    for i, r in enumerate(rows, 5):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j in (4, 8) and v is not None:
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([10, 26, 12, 12, 38, 10, 14, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A5"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "22 行：采购 4、销售 4、资金 4、存货 3、固定资产 2、费用 2、税务 2、人力资源 1。",
        "计入汇总的控制点 20 条（重复的供应商准入不算，人力资源循环不认识也不算）。",
        "有效 10、失效 6、未执行 3、状态不认识 1 → 执行率 10/20 = 50.0%。",
        "缺陷 9 条：重大 2（订单无合同、印鉴同一人保管）、重要 3（信用评估、在建工程未转固、抵扣凭证未勾选）、"
        "一般 3（呆滞计提、发票查验、退货审批）、等级不认识 1（现金盘点写「较大」）。",
        "整改逾期 5 条：采购订单、印鉴分管、发票查验、进项抵扣、销售退回。",
        "重复控制点 1 条：供应商准入审批在第 5、23 行各一次。",
        "期限早于发现日 1 条：销售退回，发现 5 天前、期限却在 20 天前。",
        "责任人空 1 条：在建工程转固。等级有描述空 1 条：发票查验。整改期限缺失 1 条：现金盘点。",
        "状态不认识 1 条：盘点差异处理写「部分有效」。循环不认识 1 条：人力资源。",
        "跑 check 控制点.xlsx 看缺陷清单；改完重跑一遍看执行率和逾期有没有降下来。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 96
    wb.save(str(out))
    print(f"已存：{out}（控制点 22 行 + 说明）")
    print("故意留的：循环不认识 1、状态不认识 1、等级不认识 1、重复 1、期限早于发现日 1、"
          "责任人空 1、等级有描述空 1、期限缺失 1、整改逾期 5。")
    print("\n接着跑：check 控制点.xlsx")
    print("　　　　check（内置例子自检）")
    return 0


# ---------- doctor ----------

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
    p = argparse.ArgumentParser(prog="ssgs4.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("check", help="不带文件＝内置例子自检；带文件＝体检并出三份 Excel")
    c.add_argument("file", nargs="?", help="控制点表（不写就跑内置自检）")
    c.add_argument("--sheet", help="控制点在 Excel 的第几张表")
    c.add_argument("--today", help="按哪天算整改逾期（默认今天）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造示例：控制点表（故意留了 9 处问题）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="示例日期按哪天排（默认今天）")
    return hk.run(p, {"check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
