"""上市前财税规范自查：读规范事项（事项、状态、负责人、计划完成、证据材料、备注），
对照内置 12 项清单（收入确认、成本核算、存货、固定资产、往来、资金占用、关联交易、税务、
社保公积金、票据、内控、独立性）算覆盖率和缺失项，算完成率（已完成 ÷ 适用项）、逾期项
（计划完成早于基准日且没完成）、证据缺失（已完成但证据材料空）；查状态不认识、事项不在库、
负责人空、计划日期缺失、重复事项、已完成无证据。
出规范自查表、缺口清单、汇总三份 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("规范自查只按表里的事项和状态算，对照的是上市前常见的财税规范事项；"
            "每项做到什么程度、证据够不够，以监管规则、保荐机构和会计师的意见为准，"
            "这里不是审计意见，也不是保荐意见，不能代替中介机构的核查。")

MIN_COVERAGE = Decimal("80")       # 覆盖率门槛，% ，--min-coverage 可改

# ---------- 内置清单 ----------

BUILTIN = [
    {"key": "收入确认",
     "alias": ("收入确认", "收入真实性", "收入截止", "收入政策", "营业收入", "收入"),
     "tips": "收入确认政策与准则一致，截止性测试，退换货、返利和经销模式处理",
     "materials": "收入确认政策文件、合同台账、截止性测试底稿、验收单"},
    {"key": "成本核算",
     "alias": ("成本核算", "成本归集", "成本结转", "成本计算", "成本分摊", "成本"),
     "tips": "成本归集与结转口径，成本倒轧，在产品与完工产品划分",
     "materials": "成本核算办法、成本倒轧表、工时和产量记录"},
    {"key": "存货",
     "alias": ("存货", "库存", "仓储", "在制品", "跌价准备", "盘点"),
     "tips": "盘点制度与执行，呆滞和跌价准备，账实相符",
     "materials": "存货盘点表、跌价准备测算、出入库单"},
    {"key": "固定资产",
     "alias": ("固定资产", "在建工程", "设备台账", "折旧"),
     "tips": "台账与实物一致，折旧政策，在建工程及时转固",
     "materials": "固定资产台账、盘点表、折旧计算表、转固凭证"},
    {"key": "往来",
     "alias": ("往来", "应收应付", "应收账款", "应付账款", "其他应收", "其他应付", "账龄"),
     "tips": "应收应付账龄，坏账准备，其他应收应付清理",
     "materials": "账龄表、对账单、坏账计提表"},
    {"key": "资金占用",
     "alias": ("资金占用", "资金拆借", "占用资金", "大股东借款", "资金往来"),
     "tips": "控股股东和关联方资金占用、拆借清理，资金管理制度",
     "materials": "资金占用专项说明、银行流水、清理凭证"},
    {"key": "关联交易",
     "alias": ("关联交易", "关联方", "关联关系"),
     "tips": "关联方识别完整，定价公允，决策程序和信息披露",
     "materials": "关联方清单、定价依据、董事会和股东会决议"},
    {"key": "税务",
     "alias": ("税务", "纳税", "税收", "完税", "税负"),
     "tips": "申报与缴纳真实完整，税收优惠有依据，历史遗留问题清理",
     "materials": "完税证明、纳税申报表、优惠备案资料"},
    {"key": "社保公积金",
     "alias": ("社保公积金", "社保", "公积金", "社会保险", "五险一金"),
     "tips": "全员足额缴纳，劳务派遣和外包用工合规",
     "materials": "社保缴纳明细、公积金缴存证明、劳动合同"},
    {"key": "票据",
     "alias": ("票据", "发票", "收据", "承兑"),
     "tips": "票据领用与背书，发票开具与取得，承兑和贴现风险",
     "materials": "票据台账、发票清单、银行回单"},
    {"key": "内控",
     "alias": ("内控", "内部控制", "控制制度", "控制流程"),
     "tips": "内控制度建设与执行，授权审批，不相容岗位分离",
     "materials": "内控手册、穿行测试底稿、审批单"},
    {"key": "独立性",
     "alias": ("独立性", "同业竞争", "资产完整", "人员独立", "机构独立", "财务独立"),
     "tips": "资产完整，人员、财务、机构、业务独立，同业竞争清理",
     "materials": "独立性声明、资产权属证明、同业竞争说明"},
]
BUILTIN_KEYS = [b["key"] for b in BUILTIN]

# ---------- 表头 ----------

ITEM_ALIASES = {
    "item": ("事项", "规范事项", "自查事项", "工作事项", "规范内容", "事项名称", "项目", "自查项"),
    "status": ("状态", "完成状态", "完成情况", "进度", "规范状态", "现阶段", "进展"),
    "owner": ("负责人", "责任人", "牵头人", "负责人员", "责任部门", "负责部门", "经办人"),
    "plan": ("计划完成", "计划完成日期", "计划完成时间", "计划日期", "完成时限", "计划节点",
             "截止日期", "计划完成日"),
    "evidence": ("证据材料", "证据", "佐证材料", "支持文件", "底稿", "材料", "证明文件", "附件"),
    "note": ("备注", "说明", "备注说明", "情况说明"),
}
ITEM_ORDER = ["item", "status", "owner", "plan", "evidence", "note"]
ITEM_LABEL = {"item": "事项", "status": "状态", "owner": "负责人", "plan": "计划完成",
              "evidence": "证据材料", "note": "备注"}

STATUS_MAP = {
    "已完成": ("已完成", "完成", "已规范", "已整改", "已落实", "已达标", "已规范完成", "done", "ok"),
    "进行中": ("进行中", "推进中", "处理中", "整改中", "实施中", "在办", "开展中", "部分完成", "在做"),
    "未开始": ("未开始", "未启动", "待开始", "待启动", "未开展", "还没开始", "未动", "待办"),
    "不适用": ("不适用", "无需", "不需要", "无此项", "不涉及", "n/a", "na", "无"),
}
STATUS_ORDER = ("已完成", "进行中", "未开始", "不适用")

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


def norm_item(s):
    s = norm(s)
    return re.sub(r"[、，,。;；\-—_/【】\[\]（）()]+", "", s)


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
        cols = detect_columns(r, ITEM_ALIASES, ITEM_ORDER)
        if "item" not in cols:
            continue
        sc = len(cols) + (3 if "status" in cols else 0) + (2 if "owner" in cols else 0)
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


def parse_status(v):
    if v is None:
        return None
    s = norm(v)
    if not s:
        return None
    for k in STATUS_ORDER:
        if s in [norm(x) for x in STATUS_MAP[k]]:
            return k
    return None


def match_builtin(text):
    """返回内置项的序号；按最长命中算，长别名优先，避免「关联方资金占用」只认到关联方。"""
    t = norm_item(text)
    if not t:
        return None
    best = (0, None)
    for i, b in enumerate(BUILTIN):
        for a in b["alias"]:
            na = norm_item(a)
            if na and na in t and len(na) > best[0]:
                best = (len(na), i)
    return best[1]


def is_blank(v):
    s = str(v or "").strip()
    return s in BLANK_WORDS


# ---------- 读表 ----------

def load_items(f, sheet=None):
    books = open_book(f, sheet)
    for name, rows in books:
        hi, cols, sc = find_header(rows)
        if hi is not None:
            break
    else:
        raise hk.UserError("没找到规范事项表：表头里要有「事项」列，状态、负责人、计划完成各一列")
    if sc <= 0:
        raise hk.UserError("「%s」里没找到规范事项表头：至少要有「事项」，"
                           "再带上状态、负责人、计划完成、证据材料" % books[0][0])

    items = []
    for i, r in enumerate(rows[hi + 1:], hi + 2):
        def cell(role):
            j = cols.get(role)
            if j is None or j >= len(r):
                return None
            return r[j]
        item = cell("item")
        text = str(item).strip() if item is not None else ""
        if not text and all(cell(x) is None or str(cell(x)).strip() == "" for x in ITEM_ORDER[1:]):
            continue
        status_raw = cell("status")
        plan_raw = cell("plan")
        ev = cell("evidence")
        ow = cell("owner")
        nt = cell("note")
        items.append({
            "row": i,
            "item": text,
            "raw_item": item,
            "builtin": match_builtin(text),
            "status": parse_status(status_raw),
            "status_raw": "" if status_raw is None else str(status_raw).strip(),
            "owner": "" if ow is None else str(ow).strip(),
            "plan": parse_date(plan_raw),
            "plan_raw": "" if plan_raw is None else str(plan_raw).strip(),
            "evidence": "" if ev is None else str(ev).strip(),
            "note": "" if nt is None else str(nt).strip(),
        })
    if not items:
        raise hk.UserError(f"「{name}」里只有表头，没有规范事项；先跑 sample 看看表该怎么填")
    return f, name, items, cols


# ---------- 计算 ----------

def pct(x):
    if x is None:
        return "—"
    return f"{x.quantize(Decimal('0.1'), rounding=ROUND_HALF_UP)}%"


def div(a, b):
    if not b:
        return Decimal(0)
    return Decimal(a) / Decimal(b) * 100


def analyze(items, today, min_cov):
    issues = []
    rows = []

    def add(lv, r, kind, what, fix):
        issues.append({"lv": lv, "row": r["row"] if r else None,
                       "who": (r["item"] or f"第 {r['row']} 行") if r else "内置清单",
                       "kind": kind, "what": what, "fix": fix})

    covered = set()
    seen_text = {}
    seen_builtin = {}
    unknown_items = 0

    for r in items:
        flags = []
        base = r["status"] or ("状态未填" if not r["status_raw"] else "状态不认识")

        if not r["item"]:
            add("✘", r, "事项为空", "这一行没写事项名称", "补上事项名称；空白行请直接删掉")
        elif r["builtin"] is None:
            unknown_items += 1
            add("⚠", r, "事项不在库", f"事项「{r['item']}」不在内置 12 项清单里",
                "如果属于 12 项之一，按标准名称改写（收入确认、成本核算、存货、固定资产、往来、"
                "资金占用、关联交易、税务、社保公积金、票据、内控、独立性）；确实是新增事项就保留，"
                "在备注写明依据")

        if r["status"] is None:
            if not r["status_raw"]:
                add("✘", r, "状态缺失", "状态没填", "填 已完成 / 进行中 / 未开始 / 不适用 四选一")
            else:
                add("✘", r, "状态不认识", f"状态写的是「{r['status_raw']}」",
                    "改成 已完成 / 进行中 / 未开始 / 不适用；别写「差不多了」「基本完成」这种")
        elif r["status"] == "不适用":
            pass
        else:
            if is_blank(r["owner"]):
                add("⚠", r, "负责人空", "负责人没填", "填牵头人姓名或部门，逾期和缺口才知道找谁")
            if not r["plan"]:
                if r["plan_raw"]:
                    add("✘", r, "日期认不出", f"计划完成写的是「{r['plan_raw']}」，认不出日期",
                        "写成 2026-12-31、2026/12/31、2026年12月31日 或 20261231")
                else:
                    add("⚠", r, "计划日期缺失", "计划完成没填", "补计划完成日期；还没定的先按季度末填")
            if r["status"] in ("进行中", "未开始") and r["plan"] and r["plan"] < today:
                days = (today - r["plan"]).days
                flags.append(f"逾期 {days} 天")
                add("✘", r, "逾期", f"计划 {r['plan'].isoformat()} 完成，到基准日已过 {days} 天，"
                                    f"状态还是{r['status']}",
                    "要么把完成时间往后调并说明原因，要么马上补做；上市申报前逾期项会被重点问")
            if r["status"] == "已完成" and is_blank(r["evidence"]):
                flags.append("证据缺失")
                add("✘", r, "证据缺失", "已完成但证据材料空着",
                    "补证据材料：制度文件、底稿、台账、凭证、决议，写清文件名和存放位置")

        if r["item"]:
            key = norm_item(r["item"])
            if key in seen_text:
                add("✘", r, "重复事项", f"事项「{r['item']}」和第 {seen_text[key]} 行重复",
                    "同一事项只留一行；不同期间的写进备注，别拆成两行")
            else:
                seen_text[key] = r["row"]

        if r["builtin"] is not None:
            covered.add(r["builtin"])
            first = seen_builtin.get(r["builtin"])
            if first is None:
                seen_builtin[r["builtin"]] = r
            elif norm_item(r["item"]) != norm_item(first["item"]):
                add("⚠", r, "同一规范项多行",
                    f"「{BUILTIN[r['builtin']]['key']}」在第 {first['row']} 行也写了（{first['item']}）",
                    "同一规范项合并成一行；要拆细就按「收入确认-政策」「收入确认-截止性」写，"
                    "并在备注写清各自范围")

        rows.append({"r": r, "judgment": base, "flags": flags})

    missing = [i for i in range(len(BUILTIN)) if i not in covered]
    cov = div(len(covered), len(BUILTIN))
    if cov < min_cov:
        add("✘", None, "覆盖率不足",
            f"覆盖率 {pct(cov)}（{len(covered)}/{len(BUILTIN)}），低于门槛 {pct(min_cov)}；"
            f"缺：{'、'.join(BUILTIN[i]['key'] for i in missing)}",
            "按缺失项逐项补进表里再跑一遍；确实没有的写「不适用」并说明理由，别留空")

    applicable = [r for r in items if r["status"] != "不适用"]
    done = [r for r in items if r["status"] == "已完成"]
    status_count = {k: sum(1 for r in items if r["status"] == k) for k in STATUS_ORDER}
    status_count["状态未填"] = sum(1 for r in items if r["status"] is None and not r["status_raw"])
    status_count["状态不认识"] = sum(1 for r in items if r["status"] is None and r["status_raw"])

    stats = {
        "total": len(items),
        "unique": len(seen_text),
        "applicable": len(applicable),
        "done": len(done),
        "completion": div(len(done), len(applicable)),
        "covered": len(covered),
        "coverage": cov,
        "missing": missing,
        "status": status_count,
        "overdue": sum(1 for p in issues if p["kind"] == "逾期"),
        "no_evidence": sum(1 for p in issues if p["kind"] == "证据缺失"),
        "no_owner": sum(1 for p in issues if p["kind"] == "负责人空"),
        "no_plan": sum(1 for p in issues if p["kind"] == "计划日期缺失"),
        "unknown_item": unknown_items,
        "dup": sum(1 for p in issues if p["kind"] == "重复事项"),
        "issues": len(issues),
    }
    return rows, issues, stats


def by_owner(items):
    g = {}
    for r in items:
        who = r["owner"] if not is_blank(r["owner"]) else "（未填）"
        d = g.setdefault(who, {"n": 0, "done": 0, "overdue": 0, "na": 0})
        d["n"] += 1
        if r["status"] == "已完成":
            d["done"] += 1
        if r["status"] == "不适用":
            d["na"] += 1
        if r.get("_overdue"):
            d["overdue"] += 1
    return g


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
JUDGE_FILL = {"已完成": "E2EFDA", "进行中": "DDEBF7", "未开始": "FFF2CC",
              "不适用": "F2F2F2", "状态不认识": "F8CBAD", "状态未填": "F8CBAD"}


def build_check(path, rows, items, stats, meta):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "事项明细"
    head = ["序号", "源表行", "事项", "对应规范项", "状态", "负责人", "计划完成", "逾期天数",
            "证据材料", "判定", "风险标记", "备注"]
    _title(ws, "上市前财税规范自查表")
    ws.append([])
    ws.append(head)
    _head(ws, 3, len(head), [6, 8, 30, 14, 12, 10, 12, 9, 46, 12, 18, 30])
    today = meta["today"]
    for k, rw in enumerate(rows, 1):
        r = rw["r"]
        days = (today - r["plan"]).days if (r["plan"] and r["plan"] < today
                                            and r["status"] in ("进行中", "未开始")) else None
        bi = BUILTIN[r["builtin"]]["key"] if r["builtin"] is not None else "不在库"
        ws.append([k, r["row"], r["item"] or "（空）", bi, rw["judgment"],
                   r["owner"] or "—",
                   r["plan"].isoformat() if r["plan"] else (r["plan_raw"] or "—"),
                   days if days is not None else "—",
                   r["evidence"] or "—", rw["judgment"], "；".join(rw["flags"]) or "—",
                   r["note"] or ""])
        if days is not None:
            ws.cell(ws.max_row, 8).number_format = "0"
        ws.cell(ws.max_row, 10).fill = _fill(JUDGE_FILL.get(rw["judgment"], "FFFFFF"))
        if rw["flags"]:
            ws.cell(ws.max_row, 11).fill = _fill("F8CBAD" if "逾期" in rw["flags"] or "证据缺失" in rw["flags"]
                                                 else "FFF2CC")
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("内置清单")
    head2 = ["序号", "规范项", "自查要点", "是否覆盖", "对应事项", "当前状态"]
    _title(ws2, f"内置 12 项清单（覆盖率 {pct(stats['coverage'])}）")
    ws2.append([])
    ws2.append(head2)
    _head(ws2, 3, len(head2), [6, 14, 58, 10, 34, 14])
    for i, b in enumerate(BUILTIN, 1):
        hit = [rw["r"] for rw in rows if rw["r"]["builtin"] == i - 1]
        ws2.append([i, b["key"], b["tips"], "已覆盖" if hit else "缺失",
                    "；".join(f"源表第 {h['row']} 行 {h['item']}" for h in hit) or "—",
                    "、".join(sorted({h["status"] or "状态不认识" for h in hit})) if hit else "—"])
        if not hit:
            ws2.cell(ws2.max_row, 4).fill = _fill("F8CBAD")
    ws2.freeze_panes = "A4"

    ws3 = wb.create_sheet("口径说明")
    _title(ws3, "怎么算的")
    lines = [
        f"读的是：{meta['file']}「{meta['sheet']}」，共 {stats['total']} 行事项（去重后 {stats['unique']} 条）。",
        "覆盖率 = 内置 12 项里被表里事项对上的项数 ÷ 12；任一行对上就算覆盖，「不适用」也算已答复。",
        "完成率 = 已完成 ÷ 适用项；适用项 = 总行数 − 状态为「不适用」的行。"
        "按行算，重复行也计入；重复本身在问题清单里单独报。",
        f"逾期 = 状态是「进行中」或「未开始」，且计划完成早于基准日（{meta['today'].isoformat()}）；"
        "已完成的行不按逾期算（表里没有实际完成日）。",
        "证据缺失 = 状态「已完成」但证据材料空着（空、无、暂无、待补都算空）。",
        "事项比对按名称里的关键词认：写「社保公积金缴纳」也认到「社保公积金」；"
        "写「关联方资金占用」按最长关键词认到「资金占用」。",
        "同一事项写两行算重复；同一个规范项拆成两行不同写法的，提醒合并或写清拆分范围。",
        DISCLAIM,
    ]
    for i, t in enumerate(lines, 3):
        ws3.cell(i, 1, t)
    ws3.column_dimensions["A"].width = 100
    wb.save(str(path))


def build_gap(path, rows, issues, stats):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "缺失项"
    head = ["序号", "缺失规范项", "自查要点", "常见证据材料", "建议动作"]
    _title(ws, f"覆盖缺口（{len(stats['missing'])} 项没写）")
    ws.append([])
    ws.append(head)
    _head(ws, 3, len(head), [6, 16, 58, 48, 40])
    for k, i in enumerate(stats["missing"], 1):
        b = BUILTIN[i]
        ws.append([k, b["key"], b["tips"], b["materials"],
                   "补进规范事项表：状态、负责人、计划完成、证据材料四列都要填；"
                   "确实不适用的写「不适用」并说明理由"])
    if not stats["missing"]:
        ws.append(["·", "—", "12 项全覆盖", "—", "按缺口清单里的问题逐条复核即可"])
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("问题清单")
    head2 = ["级别", "源表行", "对象", "问题", "怎么改"]
    _title(ws2, "问题清单（✘ 必须改、⚠ 留意、· 看一眼）")
    ws2.append([])
    ws2.append(head2)
    _head(ws2, 3, len(head2), [8, 9, 26, 66, 64])
    order = {"✘": 0, "⚠": 1, "·": 2}
    for p in sorted(issues, key=lambda x: (order.get(x["lv"], 9), x["row"] or 0)):
        ws2.append([p["lv"], p["row"] or "汇总", p["who"], p["what"], p["fix"]])
        ws2.cell(ws2.max_row, 1).fill = _fill(LW.get(p["lv"], "FFFFFF"))
    if not issues:
        ws2.append(["·", "—", "—", "没有发现问题", "覆盖率、完成率、逾期和证据都对得上，按自查表留档"])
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
    _title(ws, "上市前财税规范自查汇总")
    ws.append([])
    ws.append(["项目", "数值", "说明"])
    _head(ws, 3, 3, [24, 18, 62])
    bi = {b["key"]: i for i, b in enumerate(BUILTIN)}
    miss = "、".join(BUILTIN[i]["key"] for i in stats["missing"]) or "无"
    rows = [
        ("读取文件", meta["file"], f"工作表「{meta['sheet']}」"),
        ("基准日", meta["today"].isoformat(), "逾期按这天算，--today 可改"),
        ("事项行数", stats["total"], "含不适用"),
        ("去重后事项", stats["unique"], "按事项名称去重"),
        ("内置清单项数", len(BUILTIN), "、" .join(BUILTIN_KEYS)),
        ("已覆盖", stats["covered"], f"覆盖率 {pct(stats['coverage'])}，门槛 {pct(meta['min_cov'])}"),
        ("缺失项", len(stats["missing"]), miss),
        ("适用项", stats["applicable"], "总行数 − 不适用"),
        ("已完成", stats["done"], f"完成率 {pct(stats['completion'])}"),
        ("进行中", stats["status"]["进行中"], ""),
        ("未开始", stats["status"]["未开始"], ""),
        ("不适用", stats["status"]["不适用"], ""),
        ("状态未填", stats["status"]["状态未填"], ""),
        ("状态不认识", stats["status"]["状态不认识"], ""),
        ("逾期项", stats["overdue"], "进行中 / 未开始且计划完成早于基准日"),
        ("证据缺失", stats["no_evidence"], "已完成但证据材料空"),
        ("负责人空", stats["no_owner"], "不适用行不查"),
        ("计划日期缺失", stats["no_plan"], "不适用行不查"),
        ("事项不在库", stats["unknown_item"], "不在内置 12 项里"),
        ("重复事项", stats["dup"], "同一事项写了多行"),
        ("问题合计", stats["issues"], "✘ 必须先改"),
    ]
    for x in rows:
        ws.append(list(x))
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("结论")
    _title(ws2, "结论")
    lines = []
    if stats["coverage"] < meta["min_cov"]:
        lines.append(f"覆盖率 {pct(stats['coverage'])} 低于门槛 {pct(meta['min_cov'])}，"
                     f"还缺 {len(stats['missing'])} 项：{miss}。先把这些项补进表里。")
    else:
        lines.append(f"覆盖率 {pct(stats['coverage'])}，达到门槛 {pct(meta['min_cov'])}；"
                     + ("12 项全写完。" if not stats["missing"] else f"仍缺：{miss}。"))
    lines.append(f"完成率 {pct(stats['completion'])}（已完成 {stats['done']} ÷ 适用 {stats['applicable']}）。"
                 "申报前建议至少把 12 项的「已完成」和证据材料都补齐。")
    if stats["overdue"]:
        lines.append(f"逾期 {stats['overdue']} 项：按问题清单里的行号先催，逾期项在申报时会逐项被问。")
    if stats["no_evidence"]:
        lines.append(f"证据缺失 {stats['no_evidence']} 项：制度、台账、底稿、凭证要能对应到具体文件名。")
    if stats["issues"] == 0:
        lines.append("没有发现问题：覆盖率、完成率、逾期和证据都对得上。")
    lines.append("本表只做内部自查和与中介机构沟通用，不构成审计或保荐意见。")
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 110

    ws3 = wb.create_sheet("按状态")
    ws3.append(["状态", "数量", "占比"])
    _head(ws3, 1, 3, [16, 10, 10])
    for k in STATUS_ORDER:
        n = stats["status"][k]
        ws3.append([k, n, pct(div(n, stats["total"])) if stats["total"] else "—"])
    for k in ("状态未填", "状态不认识"):
        n = stats["status"][k]
        if n:
            ws3.append([k, n, pct(div(n, stats["total"]))])
    ws3.append(["合计", stats["total"], "100.0%"])

    ws4 = wb.create_sheet("按负责人")
    ws4.append(["负责人", "事项数", "已完成", "不适用", "逾期"])
    _head(ws4, 1, 5, [16, 10, 10, 10, 10])
    for who, d in sorted(meta["owners"].items(), key=lambda x: (-x[1]["n"], x[0])):
        ws4.append([who, d["n"], d["done"], d["na"], d["overdue"]])
    wb.save(str(path))


def print_result(rows, issues, stats, meta):
    print(f"体检：{meta['file']}「{meta['sheet']}」{stats['total']} 行事项，去重后 {stats['unique']} 条")
    print(f"覆盖率：{stats['covered']} / {len(BUILTIN)} = {pct(stats['coverage'])}"
          f"（门槛 {pct(meta['min_cov'])}）→ "
          + ("达标" if stats["coverage"] >= meta["min_cov"] else
             "不足，缺：" + "、".join(BUILTIN[i]["key"] for i in stats["missing"])))
    print(f"完成率：{stats['done']} / {stats['applicable']} = {pct(stats['completion'])}"
          f"（不适用 {stats['status']['不适用']} 行）")
    print(f"逾期 {stats['overdue']} 项　证据缺失 {stats['no_evidence']} 项　"
          f"负责人空 {stats['no_owner']} 项　计划日期缺失 {stats['no_plan']} 项　"
          f"事项不在库 {stats['unknown_item']} 项　重复事项 {stats['dup']} 项")
    if not issues:
        print("\n没有发现问题：覆盖率、完成率、逾期和证据都对得上。")
        return
    lv_name = {"✘": "必须改", "⚠": "留意", "·": "看一眼"}
    print(f"\n问题 {len(issues)} 条：")
    for lv in ("✘", "⚠", "·"):
        lst = [p for p in issues if p["lv"] == lv]
        if not lst:
            continue
        print(f"\n{lv} {lv_name[lv]}（{len(lst)} 条）")
        for p in lst:
            where = f"第 {p['row']} 行" if p["row"] else "汇总"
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


def parse_min_cov(s):
    try:
        x = Decimal(str(s))
    except (InvalidOperation, ValueError):
        raise hk.UserError(f"--min-coverage 要写数字（比如 80 或 0.8）：{s}")
    if x <= 1:
        x = x * 100
    if not (0 <= x <= 100):
        raise hk.UserError(f"--min-coverage 要在 0–100 之间：{s}")
    return x


def cmd_check(a):
    if not a.file:
        return selftest()
    today = parse_today(a.today)
    min_cov = parse_min_cov(a.min_coverage)
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    f, name, items, cols = load_items(f, a.sheet)
    rows, issues, stats = analyze(items, today, min_cov)

    # 给按负责人汇总补上逾期标记
    bad_rows = {p["row"] for p in issues if p["kind"] == "逾期"}
    for r in items:
        r["_overdue"] = r["row"] in bad_rows
    owners = by_owner(items)
    meta = {"file": f.name, "sheet": name, "today": today, "min_cov": min_cov, "owners": owners}

    print_result(rows, issues, stats, meta)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "规范自查表.xlsx")
    x2 = hk.new_path(out_dir / "缺口清单.xlsx")
    x3 = hk.new_path(out_dir / "汇总.xlsx")
    build_check(x1, rows, items, stats, meta)
    build_gap(x2, rows, issues, stats)
    build_summary(x3, issues, stats, meta)

    print("\n已生成：")
    print(f"  {x1}")
    print("    事项明细（对应规范项、判定、逾期天数、风险标记）+ 内置清单（12 项覆盖情况）+ 口径说明")
    print(f"  {x2}")
    print("    缺失项（缺什么、要哪些材料、怎么补）+ 问题清单（✘ / ⚠ / ·）+ 统计")
    print(f"  {x3}")
    print("    汇总（覆盖率、完成率、逾期、证据）+ 结论 + 按状态 + 按负责人")
    print("\n" + DISCLAIM)
    return 0


# ---------- 自检 ----------

def selftest():
    print("内置例子自检（上市前财税规范自查）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def R(row, item, status, owner="张三", plan="2026-12-31", evidence="制度文件",
          plan_raw=None, status_raw=None, note=""):
        p = parse_date(plan) if plan is not None else None
        return {"row": row, "item": item, "raw_item": item, "builtin": match_builtin(item),
                "status": parse_status(status if status_raw is None else status_raw),
                "status_raw": (status if status_raw is None else status_raw) or "",
                "owner": owner or "", "plan": p,
                "plan_raw": (plan if plan_raw is None else plan_raw) or "",
                "evidence": evidence or "", "note": note}

    today = date(2026, 12, 31)

    print("\n例子 1：事项比对")
    ok(match_builtin("社保公积金缴纳") == 8, "「社保公积金缴纳」认到「社保公积金」")
    ok(match_builtin("固定资产管理") == 3, "「固定资产管理」认到「固定资产」")
    ok(match_builtin("应收账款账龄分析") == 4, "「应收账款账龄分析」认到「往来」")
    ok(match_builtin("关联方资金占用清理") == 5, "「关联方资金占用清理」按最长关键词认到「资金占用」")
    ok(match_builtin("环保合规") is None, "「环保合规」不在库 → 认不出")

    print("\n例子 2：10 项覆盖 12 项里的 10 项，5 完成 / 10 适用")
    items = [R(5 + i, name, "已完成" if i < 5 else ("进行中" if i < 8 else "未开始"))
             for i, name in enumerate(BUILTIN_KEYS[:10])]
    rows, issues, st = analyze(items, today, Decimal("80"))
    ok(st["covered"] == 10 and abs(st["coverage"] - Decimal("83.3333")) < Decimal("0.01"),
       f"覆盖率 = 10 ÷ 12 = {pct(st['coverage'])}（应 83.3%）")
    ok(st["applicable"] == 10 and st["done"] == 5 and pct(st["completion"]) == "50.0%",
       f"完成率 = 5 ÷ 10 = {pct(st['completion'])}（应 50.0%）")
    ok(not any(p["kind"] == "覆盖率不足" for p in issues),
       "覆盖率 83.3% ≥ 门槛 80% → 不报「覆盖率不足」")
    ok(not issues, f"10 行都规整 → 没有问题（实际 {len(issues)} 条）")

    print("\n例子 3：不适用不算适用项")
    items3 = items[:]
    items3[9]["status"] = "不适用"        # 票据 不适用
    _, issues3, st3 = analyze(items3, today, Decimal("80"))
    ok(st3["applicable"] == 9 and st3["done"] == 5, f"适用项 = 10 − 1 = {st3['applicable']}")
    ok(pct(st3["completion"]) == "55.6%", f"完成率 = 5 ÷ 9 = {pct(st3['completion'])}（应 55.6%）")
    ok(not any(p["kind"] in ("负责人空", "计划日期缺失") for p in issues3),
       "不适用行不查负责人和计划日期")

    print("\n例子 4：缺口、逾期、证据缺失、负责人空、计划缺失")
    bad = [
        R(5, "收入确认", "已完成", evidence=""),
        R(6, "成本核算", "进行中", plan="2026-12-26"),
        R(7, "存货", "未开始", owner="", plan="2026-12-15"),
        R(8, "固定资产", "未开始", plan=""),
        R(9, "往来", "已完成", plan="2026-11-01"),
    ]
    _, iss4, st4 = analyze(bad, today, Decimal("80"))
    kinds4 = [p["kind"] for p in iss4]
    ok("覆盖率不足" in kinds4, "只写 5 项 → 报「覆盖率不足」（缺 7 项）")
    ok(any(p["kind"] == "证据缺失" and p["row"] == 5 for p in iss4), "已完成但证据空 → 报「证据缺失」")
    ok(any(p["kind"] == "逾期" and p["row"] == 6 for p in iss4), "计划 12-26 早于 12-31 且进行中 → 报「逾期」5 天")
    ok(any(p["kind"] == "逾期" and "16 天" in p["what"] for p in iss4), "计划 12-15 → 逾期 16 天")
    ok(any(p["kind"] == "负责人空" and p["row"] == 7 for p in iss4), "负责人空 → 报「负责人空」")
    ok(any(p["kind"] == "计划日期缺失" and p["row"] == 8 for p in iss4), "计划空 → 报「计划日期缺失」")
    ok(not any(p["kind"] == "逾期" and p["row"] == 9 for p in iss4),
       "已完成、计划 11-01（早于今天）→ 不按逾期算，因为表里没有实际完成日")
    ok(st4["overdue"] == 2, f"逾期合计 = {st4['overdue']}（应 2）")

    print("\n例子 5：状态不认识、状态缺失、重复事项、事项不在库、日期认不出")
    odd = [
        R(5, "税务", "基本完成", status_raw="基本完成"),
        R(6, "内部审计", "进行中"),
        R(7, "税务", "进行中"),
        R(8, "票据", None, status_raw=""),
        R(9, "内控", "进行中", plan="下个月", plan_raw="下个月"),
    ]
    _, iss5, st5 = analyze(odd, today, Decimal("80"))
    kinds5 = [p["kind"] for p in iss5]
    ok("状态不认识" in kinds5, "「基本完成」→ 报「状态不认识」")
    ok("状态缺失" in kinds5, "状态空 → 报「状态缺失」")
    ok(any(p["kind"] == "重复事项" and p["row"] == 7 for p in iss5), "「税务」写两行 → 第 7 行报「重复事项」")
    ok(any(p["kind"] == "事项不在库" and p["row"] == 6 for p in iss5), "「内部审计」→ 报「事项不在库」")
    ok(any(p["kind"] == "日期认不出" and p["row"] == 9 for p in iss5), "计划写「下个月」→ 报「日期认不出」")
    ok(st5["total"] == 5 and st5["unique"] == 4, f"5 行、去重后 4 条（实际 {st5['total']}/{st5['unique']}）")

    print("\n例子 6：门槛可调")
    six = [R(5 + i, name, "进行中") for i, name in enumerate(BUILTIN_KEYS[:9])]
    _, i8, st8 = analyze(six, today, Decimal("80"))
    _, i7, st7 = analyze(six, today, Decimal("70"))
    ok(any(p["kind"] == "覆盖率不足" for p in i8), "覆盖 9/12 = 75% < 80% → 报不足")
    ok(not any(p["kind"] == "覆盖率不足" for p in i7), "门槛降到 70% → 75% 算达标")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：覆盖率、完成率、不适用剔除、逾期、证据缺失、重复、不在库、日期认得出错都对。")
    return 0


# ---------- sample ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = parse_today(a.today)

    def d(n):
        return today + timedelta(days=int(n))

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "规范事项.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "规范事项.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "规范事项"
    ws["A1"] = "上市前财税规范事项（示例，事项和状态是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = ("13 行覆盖 9 个规范项，故意留了：缺 3 项（存货、内控、独立性）、"
                "重复事项、同一项两行、状态不认识、事项不在库、负责人空、计划缺失、逾期、已完成无证据。")
    ws.merge_cells("A2:G2")
    head = ["事项", "状态", "负责人", "计划完成", "证据材料", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    rows = [
        ("收入确认与截止性", "已完成", "张敏", d(-40), "收入确认政策、截止性测试底稿", "按新收入准则改过"),
        ("收入确认补充", "进行中", "张敏", d(5), "补充合同抽查表", "经销商模式单独看"),
        ("成本核算", "已完成", "李强", d(-35), "", "倒轧表还没归档"),
        ("成本核算", "进行中", "李强", d(10), "成本复核表", "和上一行重了"),
        ("固定资产", "已完成", "赵磊", d(-20), "固定资产台账、盘点表", ""),
        ("往来", "未开始", "陈静", d(-5), "", "账龄表还没出"),
        ("资金占用", "已完成", "", d(-15), "资金占用专项说明", "负责人没填"),
        ("关联交易", "已完成", "周涛", d(-25), "关联方清单、定价说明", ""),
        ("税务", "已完成", "吴敏", d(-30), "完税证明、纳税申报表", ""),
        ("社保公积金", "未开始", "郑凯", "", "", "计划完成没填"),
        ("票据", "不适用", "孙丽", d(-10), "无纸质票据的情况说明", "全部电子发票"),
        ("环保合规", "已完成", "何涛", d(-8), "环评批复", "不在内置 12 项里"),
        ("信息系统", "差不多完成", "李强", d(15), "系统清单", "状态写得不规范"),
    ]
    for i, r in enumerate(rows, 5):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 4 and v is not None and v != "":
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([24, 10, 10, 12, 34, 24], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A5"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "13 行，对应内置 12 项里的 9 项：缺存货、内控、独立性 → 覆盖率 9/12 = 75.0%，低于门槛 80%。",
        "已完成 7 行、进行中 2 行、未开始 2 行、不适用 1 行、状态不认识 1 行；适用项 12，完成率 7/12 = 58.3%。",
        "重复事项 1 条：成本核算写了两行（第 7、8 行）。",
        "同一规范项两行 1 条：收入确认在第 5、6 行，写法不同（只提醒合并，不算重复）。",
        "状态不认识 1 条：第 17 行「差不多完成」。",
        "事项不在库 2 条：环保合规（第 16 行）、信息系统（第 17 行）。",
        "负责人空 1 条：第 11 行资金占用。计划日期缺失 1 条：第 14 行社保公积金。",
        "逾期 1 条：第 10 行往来，计划完成早于今天 5 天，还是未开始。",
        "已完成无证据 1 条：第 7 行成本核算，证据材料空着。",
        "跑 check 规范事项.xlsx 看问题清单；改完重跑一遍看覆盖率有没有上去。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 88
    wb.save(str(out))
    print(f"已存：{out}（规范事项 13 行 + 说明）")
    print("故意留的：缺 3 项、重复事项 1、同一项两行 1、状态不认识 1、事项不在库 2、"
          "负责人空 1、计划缺失 1、逾期 1、已完成无证据 1。")
    print("\n接着跑：check 规范事项.xlsx")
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
    p = argparse.ArgumentParser(prog="ssqc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("check", help="不带文件＝内置例子自检；带文件＝体检并出三份 Excel")
    c.add_argument("file", nargs="?", help="规范事项表（不写就跑内置自检）")
    c.add_argument("--sheet", help="规范事项在 Excel 的第几张表")
    c.add_argument("--today", help="按哪天算逾期（默认今天）")
    c.add_argument("--min-coverage", default=str(MIN_COVERAGE),
                   help="覆盖率门槛，默认 80（写 0.8 也认）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造示例：规范事项表（故意留了 9 处问题）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="示例日期按哪天排（默认今天）")
    return hk.run(p, {"check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
