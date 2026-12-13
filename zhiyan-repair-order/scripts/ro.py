"""售后维修工单：读工单（工单号、客户、产品型号、序列号、故障描述、报修时间、派工时间、到场时间、
完工时间、维修人、备件费、人工费、状态、回访评分），算响应时长（报修→到场）、维修时长（到场→完工）、
总时长（报修→完工）和费用合计，按 SLA（默认响应 24 小时、完工 72 小时，可参数）判达成，同一序列号
30 天内再次报修算返修；按维修人汇总单量、平均时长、SLA 达成率、平均评分、返修率，按产品型号汇总
故障数；查时间倒挂、未完工超 SLA、已完工缺回访、工单号重复。出维修工单台账.xlsx、
维修人与产品汇总.xlsx、异常与返修清单.xlsx。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

hk.ROOT = Path(__file__).resolve().parent.parent  # 开发态和打包后都指到技能目录

DISCLAIM = ("维修台账只按表里的时间和金额算：SLA 目标用本技能默认值（响应 24 小时、完工 72 小时）或你给的参数，"
            "备件费、人工费以结算单为准；返修按同一序列号 30 天内再次报修判断，和厂家保修条款不是一回事。")

RESP_SLA_H = 24.0     # 报修→到场，小时
FIX_SLA_H = 72.0      # 报修→完工，小时
REWORK_DAYS = 30      # 同一序列号多少天内再次报修算返修

CENT = Decimal("0.01")
HEAD_FILL = "DCE6F1"
BAD_FILL = "FFC7CE"
WARN_FILL = "FFEB9C"
OK_FILL = "E2EFDA"
GREY_FILL = "F2F2F2"

FW = str.maketrans("０１２３４５６７８９．／－：　，", "0123456789./-: ,")
EXCEL_EPOCH = datetime(1899, 12, 30)
SERIAL_MIN, SERIAL_MAX = 20000, 90000

# ---------- 表头 ----------

ORDER = ["no", "cust", "model", "sn", "fault", "rpt", "disp", "arr", "fin",
         "tech", "parts", "labor", "status", "score", "note"]
CN = {"no": "工单号", "cust": "客户", "model": "产品型号", "sn": "序列号", "fault": "故障描述",
      "rpt": "报修时间", "disp": "派工时间", "arr": "到场时间", "fin": "完工时间",
      "tech": "维修人", "parts": "备件费", "labor": "人工费", "status": "状态",
      "score": "回访评分", "note": "备注"}
ALIASES = {
    "no": ("工单号", "工单编号", "维修单号", "服务单号", "受理单号", "报修单号", "服务工单号", "工单"),
    "cust": ("客户", "客户名称", "客户名", "报修单位", "客户单位", "顾客", "用户"),
    "model": ("产品型号", "型号", "机型", "产品", "设备型号", "产品名称", "机型型号"),
    "sn": ("序列号", "sn", "机身号", "设备序列号", "序列号sn", "条码", "设备编号", "sn号", "产品序列号"),
    "fault": ("故障描述", "故障现象", "故障", "问题描述", "报修内容", "故障内容", "现象", "故障原因"),
    "rpt": ("报修时间", "报修", "受理时间", "接单时间", "来电时间", "报修日期", "报修时刻", "报修日"),
    "disp": ("派工时间", "派工", "派单时间", "分派时间", "派工日期", "派单"),
    "arr": ("到场时间", "上门时间", "到达时间", "签到时间", "响应时间", "到场", "上门"),
    "fin": ("完工时间", "完成时间", "修复时间", "结束时间", "闭环时间", "完工日期", "完工"),
    "tech": ("维修人", "维修人员", "维修师傅", "服务工程师", "工程师", "技师", "处理人", "维修员", "维修工"),
    "parts": ("备件费", "配件费", "材料费", "备件金额", "零件费", "备件费用"),
    "labor": ("人工费", "工时费", "人工成本", "人工费用", "服务费", "人工"),
    "status": ("状态", "工单状态", "维修状态", "处理状态", "进度"),
    "score": ("回访评分", "满意度评分", "评分", "满意度", "回访分数", "客户评分", "回访得分"),
    "note": ("备注", "说明", "备注说明", "其他"),
}

ST_DONE = ("完工", "已完工", "完成", "已完成", "结案", "已结案", "已修复", "修复完成", "已关闭",
           "已验收", "closed", "done", "已解决", "维修完成")
ST_WORK = ("维修中", "处理中", "在修", "上门中", "跟进中", "修中", "返修中", "挂起", "暂停", "待配件",
           "等配件", "working")
ST_ASSIGN = ("已派工", "已派单", "待上门", "已接单", "已安排", "派工中", "待安装", "已预约")
ST_PENDING = ("待派工", "未派工", "待安排", "新单", "待处理", "待受理", "已受理", "未受理", "待分派")
ST_CANCEL = ("取消", "已取消", "作废", "退单", "客户取消", "cancelled", "cancel")

ST_CN = {"done": "已完工", "work": "维修中", "assign": "已派工", "pending": "待派工",
         "cancel": "已取消", "": "未识别"}



# ---------- 小工具 ----------

def sval(v):
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d %H:%M")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


def norm(s):
    t = str(s or "").replace("\n", "").replace("\r", "")
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    return re.sub(r"[\s　]+", "", t).lower().replace("*", "").replace("＊", "")


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(0, n - dw(s))
    return (" " * k + s) if right else (s + " " * k)


def print_table(head, rows):
    rows = [[("" if v is None else v) for v in r] for r in rows]
    widths = [max([dw(h)] + [dw(r[i]) if i < len(r) else 0 for r in rows]) for i, h in enumerate(head)]
    print("  ".join(pad(h, w) for h, w in zip(head, widths)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(r[i] if i < len(r) else "", w) for i, w in enumerate(widths)))


def num(x, nd=2):
    if x is None:
        return ""
    v = round(float(x), nd)
    if v == int(v):
        return str(int(v))
    return f"{v:.{nd}f}".rstrip("0").rstrip(".")


def fmt_pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def money(x):
    if x is None:
        return ""
    v = Decimal(str(x)).quantize(CENT, rounding=ROUND_HALF_UP)
    if v == v.to_integral_value():
        return f"{int(v):,}.00"
    return f"{v:,.2f}"


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(CENT, rounding=ROUND_HALF_UP)


def dur_cn(hours):
    """小时数说成人话：25 分钟 / 3.5 小时 / 2 天 4 小时。"""
    if hours is None:
        return "—"
    h = float(hours)
    if abs(h) < 1:
        return f"{num(h * 60, 0)} 分钟"
    if abs(h) < 48:
        return f"{num(h, 1)} 小时"
    d = int(h // 24)
    rest = h - d * 24
    return f"{d} 天 {num(rest, 1)} 小时" if rest else f"{d} 天"


# ---------- 日期、金额、评分、状态 ----------

def parse_dt(v):
    """返回 (datetime 或 None, 认不认得出)。空着算“没填”，不算认不出。"""
    if v is None or (isinstance(v, str) and not v.strip()):
        return None, True
    if isinstance(v, datetime):
        return v, True
    if isinstance(v, date):
        return datetime(v.year, v.month, v.day), True
    if isinstance(v, bool):
        return None, False
    if isinstance(v, (int, float)):
        f = float(v)
        if SERIAL_MIN <= f <= SERIAL_MAX:
            return EXCEL_EPOCH + timedelta(days=f), True
        x = int(f)
        if 190001010000 <= x <= 209912312359:
            s = str(x)
            try:
                return datetime(int(s[:4]), int(s[4:6]), int(s[6:8]), int(s[8:10]), int(s[10:12])), True
            except (ValueError, IndexError):
                return None, False
        if 19000101 <= x <= 20991231:
            try:
                return datetime(x // 10000, x // 100 % 100, x % 100), True
            except ValueError:
                return None, False
        return None, False
    s = str(v).strip().translate(FW)
    s = s.replace("年", "-").replace("月", "-").replace("日", " ").replace("点", ":")
    s = s.replace("时", ":").replace("分", "").replace("秒", "").replace("T", " ").strip()
    s = re.sub(r"\s+", " ", s)
    tm = re.fullmatch(r"(\d{1,2}):(\d{2})(?::(\d{2}))?", s)
    if tm:
        return None, False           # 只写时间没有日期，工单里没法对
    m = re.fullmatch(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?: (\d{1,2}):(\d{2})(?::(\d{2}))?)?", s)
    if m:
        g = m.groups()
    else:
        m2 = re.fullmatch(r"(\d{4})(\d{2})(\d{2})(?:[ T]?(\d{1,2}):?(\d{2}))?", s)
        if not m2:
            return None, False
        g = m2.groups() + (None,)
    try:
        return datetime(int(g[0]), int(g[1]), int(g[2]), int(g[3] or 0), int(g[4] or 0),
                        int(g[5] or 0)), True
    except ValueError:
        return None, False


def parse_money(v):
    """返回 (Decimal 或 None, 认不认得出)。"""
    if v is None:
        return None, True
    if isinstance(v, bool):
        return None, False
    if isinstance(v, Decimal):
        return v, True
    if isinstance(v, (int, float)):
        return Decimal(str(v)), True
    s = str(v).strip().translate(FW)
    if not s or s in ("-", "—", "/", "无", "N/A", "n/a", "NA", "--"):
        return None, True
    for ch in ("￥", "¥", "元", "RMB", "rmb", ",", "，"):
        s = s.replace(ch, "")
    s = s.replace(" ", "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    try:
        x = Decimal(s)
    except InvalidOperation:
        return None, False
    return (-x if neg else x), True


def parse_score(v):
    """回访评分 1–5 分。返回 (int 或 None, 认不认得出)。"""
    if v is None:
        return None, True
    if isinstance(v, bool):
        return None, False
    if isinstance(v, (int, float)):
        return int(round(v)), 1 <= float(v) <= 5
    s = str(v).strip().translate(FW).replace("分", "").replace("星", "").replace(" ", "")
    if not s:
        return None, True
    try:
        x = float(s)
    except ValueError:
        return None, False
    return int(round(x)), 1 <= x <= 5


def parse_status(v):
    """返回 (done/work/assign/pending/cancel/"" , 认不认得出)。"""
    s = norm(v)
    if not s:
        return "", True
    for kind, keys in (("cancel", ST_CANCEL), ("done", ST_DONE), ("work", ST_WORK),
                       ("assign", ST_ASSIGN), ("pending", ST_PENDING)):
        if s in keys:
            return kind, True
    if "取消" in s or "作废" in s or "退单" in s:
        return "cancel", True
    if "未完工" in s or "未完成" in s or "待修" in s:
        return "work", True
    for kind, keys in (("done", ST_DONE), ("work", ST_WORK), ("assign", ST_ASSIGN),
                       ("pending", ST_PENDING)):
        for k in keys:
            if len(k) >= 2 and k in s:
                return kind, True
    return "", False


# ---------- 读文件 ----------

def read_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        rows = [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)]
        return [("CSV", rows[:20000])]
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


def score_header(cols):
    if "rpt" not in cols:
        return -1
    return (len(cols) + (3 if "no" in cols else 0) + (2 if "sn" in cols else 0)
            + (2 if "tech" in cols else 0) + (2 if "fin" in cols else 0))


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, ALIASES, ORDER)
        sc = score_header(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


def cell(r, j):
    return r[j] if (j is not None and j < len(r)) else None


def load_tickets(path, sheet=None):
    f = hk.need_file(path, ".xlsx", ".xlsm", ".csv")
    sheets = read_book(f, None)
    pick = None
    if sheet:
        pick = next((s for s in sheets if s[0] == sheet), None)
        if pick is None:
            raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有："
                               f"{'、'.join(n for n, _ in sheets)}")
    else:
        best = (-1, None)
        for name, rows in sheets:
            _, _, sc = find_header(rows)
            if sc > best[0]:
                best = (sc, (name, rows))
        if best[0] < 0:
            raise hk.UserError("没找到工单表：表头里至少要有「报修时间」，"
                               "再加「工单号」「序列号」「维修人」「完工时间」这些列")
        pick = best[1]
    name, rows = pick
    hrow, cols, sc = find_header(rows)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到工单表头：需要「报修时间」列，"
                           "表头放前几行，别合并单元格")
    recs = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        first = str(cell(row, cols.get("no")) or cell(row, cols.get("cust")) or "").strip()
        if first.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        rec = {"row": i + 1}
        rec["no"] = str(cell(row, cols.get("no")) or "").strip()
        rec["cust"] = str(cell(row, cols.get("cust")) or "").strip()
        rec["model"] = str(cell(row, cols.get("model")) or "").strip()
        rec["sn"] = str(cell(row, cols.get("sn")) or "").strip()
        rec["fault"] = str(cell(row, cols.get("fault")) or "").strip()
        rec["tech"] = str(cell(row, cols.get("tech")) or "").strip()
        rec["note"] = str(cell(row, cols.get("note")) or "").strip()
        rec["status_raw"] = sval(cell(row, cols.get("status")))
        rec["score_raw"] = cell(row, cols.get("score"))
        for role in ("rpt", "disp", "arr", "fin"):
            v, ok = parse_dt(cell(row, cols.get(role)))
            rec[role], rec[role + "_ok"] = v, ok
            rec[role + "_raw"] = sval(cell(row, cols.get(role)))
        for role in ("parts", "labor"):
            v, ok = parse_money(cell(row, cols.get(role)))
            rec[role], rec[role + "_ok"] = (q(v) if v is not None else None), ok
            rec[role + "_raw"] = sval(cell(row, cols.get(role)))
        v, ok = parse_score(cell(row, cols.get("score")))
        rec["score"], rec["score_ok"] = v, ok
        kind, ok = parse_status(cell(row, cols.get("status")))
        rec["status"], rec["status_ok"] = kind, ok
        recs.append(rec)
    return f, name, cols, recs


# ---------- 计算 ----------

def hours(a, b):
    if a is None or b is None:
        return None
    return round((b - a).total_seconds() / 3600.0, 2)


def analyze(recs, resp_sla=RESP_SLA_H, fix_sla=FIX_SLA_H, rework_days=REWORK_DAYS, now=None,
            cols=None):
    now = now or datetime.now()
    cols = cols or {}
    rows = [dict(r) for r in recs]
    probs = []

    def add(lv, row, no, what, fix):
        probs.append({"lv": lv, "row": row, "no": no, "what": what, "fix": fix})

    # 1) 单条校验 + 时长
    for r in rows:
        w, no = r["row"], r["no"] or "（无工单号）"
        if not r["no"]:
            add("⚠", w, no, "工单号空着", "补上工单号，返修、对账都要靠它")
        for role in ("rpt", "disp", "arr", "fin"):
            if not r[role + "_ok"]:
                add("✘", w, no, f"{CN[role]}认不出：「{r[role + '_raw']}」",
                    "写成 2026-11-02 09:00 或 2026-11-02；只写 09:00 没有日期认不出")
        if not r["rpt"] and r["rpt_ok"]:
            add("✘", w, no, "报修时间没填", "报修时间是算响应时长和 SLA 的起点，必须填")

        r["resp_h"] = hours(r["rpt"], r["arr"])
        r["fix_h"] = hours(r["arr"], r["fin"])
        r["total_h"] = hours(r["rpt"], r["fin"])

        if r["rpt"] and r["disp"] and r["disp"] < r["rpt"]:
            add("✘", w, no, "派工时间早于报修时间（时间倒挂）", "核对两个时间，派工不会发生在报修之前")
        if r["disp"] and r["arr"] and r["arr"] < r["disp"]:
            add("✘", w, no, "到场时间早于派工时间（时间倒挂）", "核对两个时间，先派工后上门")
        if r["arr"] and r["fin"] and r["fin"] < r["arr"]:
            add("✘", w, no, "完工时间早于到场时间（时间倒挂）", "核对两个时间；时长先不算，改对再跑")
            r["fix_h"] = None
            r["total_h"] = None
        if r["rpt"] and r["fin"] and r["fin"] < r["rpt"]:
            r["total_h"] = None
        if r["resp_h"] is not None and r["resp_h"] < 0:
            r["resp_h"] = None

        # 状态和完工时间对不对得上
        kind = r["status"]
        if not r["status_ok"]:
            inferred = "已完工" if r["fin"] else "未完工"
            add("⚠", w, no, f"状态「{r['status_raw']}」认不出，按有没有完工时间当成{inferred}",
                "状态统一写：已完工 / 维修中 / 已派工 / 待派工 / 已取消")
        elif kind == "done" and not r["fin"]:
            add("✘", w, no, "状态是已完工，但完工时间空着", "补完工时间，不然时长和完工 SLA 都算不了")
        elif kind in ("work", "assign", "pending") and r["fin"]:
            add("⚠", w, no, f"填了完工时间，状态还是「{ST_CN[kind]}」", "完工了就把状态改成已完工")

        r["done"] = bool(r["fin"]) or kind == "done"
        r["cancel"] = kind == "cancel"
        if r["cancel"]:
            r["done"] = bool(r["fin"])

        # 费用
        for role in ("parts", "labor"):
            if not r[role + "_ok"]:
                add("✘", w, no, f"{CN[role]}认不出：「{r[role + '_raw']}」", "金额写数字，单位元，别带文字")
            elif r[role] is not None and r[role] < 0:
                add("✘", w, no, f"{CN[role]}是负数（{money(r[role])}）", "费用要写正数；退款、减免请写备注")
        r["cost"] = q((r["parts"] or Decimal("0")) + (r["labor"] or Decimal("0")))

        # 评分
        if not r["score_ok"]:
            raw = sval(r["score_raw"])
            try:
                float(raw.replace("分", "").replace("星", "").strip())
                what = f"回访评分「{raw}」不在 1–5 分"
            except ValueError:
                what = f"回访评分「{raw}」认不出"
            add("✘", w, no, what, "回访评分只填 1、2、3、4、5 五个数字")
        elif r["score"] is None and r["done"]:
            add("⚠", w, no, "已完工但没填回访评分", "完工后 3 天内回访，评分填上，满意度才有得算")
        if not r["sn"]:
            add("⚠", w, no, "序列号空着", "返修要靠序列号串起来，补上机身号或 SN")
        if not r["tech"]:
            add("⚠", w, no, "维修人空着", "按维修人汇总会漏掉这条")

        # 未完工超时
        if not r["done"] and not r["cancel"] and r["rpt"]:
            el = hours(r["rpt"], now)
            if el is not None and el >= 0:
                if r["arr"] is None and el > resp_sla:
                    add("✘", w, no, f"报修 {num(el, 0)} 小时还没到场，超过响应时限 {num(resp_sla, 0)} 小时",
                        "马上联系客户约时间，或者改派；这一步拖不得")
                if el > fix_sla:
                    add("✘", w, no, f"报修 {num(el, 0)} 小时还没完工，超过完工时限 {num(fix_sla, 0)} 小时",
                        "催进度；确实修不了要升级处理，别一直挂着")

        # SLA
        r["resp_ok"] = None if r["resp_h"] is None else (r["resp_h"] <= resp_sla)
        r["fix_ok"] = None if r["total_h"] is None else (r["total_h"] <= fix_sla)
        r["sla_ok"] = (r["resp_ok"] and r["fix_ok"]
                       if (r["resp_ok"] is not None and r["fix_ok"] is not None) else None)

    # 2) 工单号重复
    seen = {}
    for r in rows:
        if r["no"]:
            seen.setdefault(norm(r["no"]), []).append(r)
    for _k, g in seen.items():
        if len(g) > 1:
            add("✘", g[0]["row"], g[0]["no"],
                f"工单号重复：第 {'、'.join(str(x['row']) for x in g)} 行都是 {g[0]['no']}",
                "一个工单只留一行；如果是同一客户另一次报修，换一个新工单号")

    # 3) 返修
    groups = {}
    for r in rows:
        if r["sn"]:
            groups.setdefault(norm(r["sn"]), []).append(r)
    for _sn, g in groups.items():
        g.sort(key=lambda x: (x["rpt"] or datetime(1900, 1, 1), x["row"]))
        for i, cur in enumerate(g):
            cur["rework"] = False
            cur["prev_no"] = ""
            cur["gap_days"] = None
            if cur["rpt"] is None:
                continue
            prevs = [x for x in g[:i] if x["fin"] is not None and x["fin"] <= cur["rpt"]]
            if prevs:
                p = max(prevs, key=lambda x: x["fin"])
                gap = (cur["rpt"] - p["fin"]).total_seconds() / 86400.0
                if gap <= rework_days:
                    cur["rework"] = True
                    cur["prev_no"] = p["no"]
                    cur["prev_fin"] = p["fin"]
                    cur["gap_days"] = round(gap, 1)
            else:
                opens = [x for x in g[:i] if x["fin"] is None and not x.get("cancel")]
                if opens:
                    add("⚠", cur["row"], cur["no"] or "（无工单号）",
                        f"同一序列号 {cur['sn']} 上一单 {opens[-1]['no']} 还没完工，又报修了",
                        "确认是不是同一台机器的同一个故障；是的话并成一单，别重复派工")

    # 4) 汇总
    stat = overall(rows)
    by_tech = group_rows(rows, "tech", "维修人")
    by_model = group_rows(rows, "model", "产品型号")
    probs.sort(key=lambda p: (p["row"] or 0, p["lv"] != "✘", p["what"]))
    rew = [r for r in rows if r.get("rework")]
    rew.sort(key=lambda x: (x["rpt"] or datetime(1900, 1, 1)))
    return {"rows": rows, "problems": probs, "overall": stat, "by_tech": by_tech,
            "by_model": by_model, "rework": rew, "resp_sla": resp_sla, "fix_sla": fix_sla,
            "rework_days": rework_days, "now": now, "cols": cols}


def rate(a, b):
    return (a / b) if b else None


def overall(rows):
    live = [r for r in rows if not r.get("cancel")]
    done = [r for r in live if r["done"]]
    resp = [r["resp_h"] for r in live if r["resp_h"] is not None]
    fix = [r["fix_h"] for r in live if r["fix_h"] is not None and r["done"]]
    total = [r["total_h"] for r in live if r["total_h"] is not None and r["done"]]
    resp_j = [r for r in live if r["resp_ok"] is not None]
    fix_j = [r for r in live if r["fix_ok"] is not None and r["done"]]
    both = [r for r in live if r["sla_ok"] is not None and r["done"]]
    scores = [r["score"] for r in live if r["score"] is not None and r["score_ok"]]
    parts = sum((r["parts"] or Decimal("0")) for r in live)
    labor = sum((r["labor"] or Decimal("0")) for r in live)
    return {
        "n": len(rows), "live": len(live), "done": len(done), "open": len(live) - len(done),
        "cancel": len(rows) - len(live),
        "avg_resp": sum(resp) / len(resp) if resp else None,
        "avg_fix": sum(fix) / len(fix) if fix else None,
        "avg_total": sum(total) / len(total) if total else None,
        "resp_rate": rate(sum(1 for r in resp_j if r["resp_ok"]), len(resp_j)),
        "fix_rate": rate(sum(1 for r in fix_j if r["fix_ok"]), len(fix_j)),
        "sla_rate": rate(sum(1 for r in both if r["sla_ok"]), len(both)),
        "resp_over": sum(1 for r in resp_j if not r["resp_ok"]),
        "fix_over": sum(1 for r in fix_j if not r["fix_ok"]),
        "avg_score": sum(scores) / len(scores) if scores else None,
        "n_score": len(scores),
        "parts": q(parts), "labor": q(labor), "cost": q(parts + labor),
        "rework": sum(1 for r in live if r.get("rework")),
        "rework_rate": rate(sum(1 for r in live if r.get("rework")), len(live)),
    }


def group_rows(rows, key, name):
    live = [r for r in rows if not r.get("cancel")]
    groups = {}
    for r in live:
        k = r[key] or f"（未填{name}）"
        groups.setdefault(k, []).append(r)
    out = []
    for k, g in groups.items():
        done = [r for r in g if r["done"]]
        resp = [r["resp_h"] for r in g if r["resp_h"] is not None]
        fix = [r["fix_h"] for r in g if r["fix_h"] is not None and r["done"]]
        total = [r["total_h"] for r in g if r["total_h"] is not None and r["done"]]
        rj = [r for r in g if r["resp_ok"] is not None]
        fj = [r for r in g if r["fix_ok"] is not None and r["done"]]
        bj = [r for r in g if r["sla_ok"] is not None and r["done"]]
        sc = [r["score"] for r in g if r["score"] is not None and r["score_ok"]]
        out.append({
            "name": k, "n": len(g), "done": len(done), "open": len(g) - len(done),
            "avg_resp": sum(resp) / len(resp) if resp else None,
            "avg_fix": sum(fix) / len(fix) if fix else None,
            "avg_total": sum(total) / len(total) if total else None,
            "resp_rate": rate(sum(1 for r in rj if r["resp_ok"]), len(rj)),
            "fix_rate": rate(sum(1 for r in fj if r["fix_ok"]), len(fj)),
            "sla_rate": rate(sum(1 for r in bj if r["sla_ok"]), len(bj)),
            "resp_over": sum(1 for r in rj if not r["resp_ok"]),
            "fix_over": sum(1 for r in fj if not r["fix_ok"]),
            "avg_score": sum(sc) / len(sc) if sc else None,
            "n_score": len(sc),
            "rework": sum(1 for r in g if r.get("rework")),
            "rework_rate": rate(sum(1 for r in g if r.get("rework")), len(g)),
            "parts": q(sum((r["parts"] or Decimal("0")) for r in g)),
            "labor": q(sum((r["labor"] or Decimal("0")) for r in g)),
            "cost": q(sum((r["cost"] or Decimal("0")) for r in g)),
        })
    out.sort(key=lambda x: (-x["n"], x["name"]))
    return out


# ---------- Excel ----------

def _styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B0B0B0")
    return {
        "fill": PatternFill, "font": Font, "align": Alignment,
        "head": PatternFill("solid", fgColor=HEAD_FILL),
        "bad": PatternFill("solid", fgColor=BAD_FILL),
        "warn": PatternFill("solid", fgColor=WARN_FILL),
        "ok": PatternFill("solid", fgColor=OK_FILL),
        "grey": PatternFill("solid", fgColor=GREY_FILL),
        "box": Border(left=thin, right=thin, top=thin, bottom=thin),
        "center": Alignment(horizontal="center", vertical="center"),
        "top": Alignment(vertical="top", wrap_text=True),
    }


def sheet_head(ws, head, widths, st, row=1):
    from openpyxl.utils import get_column_letter
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = st["font"](bold=True)
        c.fill = st["head"]
        c.alignment = st["center"]
        c.border = st["box"]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def title(ws, text, span=8, size=14):
    from openpyxl.styles import Font
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=size)
    if span > 1:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)


def note(ws, row, text, span=8):
    ws.cell(row, 1, text)
    if span > 1:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)


def sla_txt(v, kind):
    if v is None:
        return "—"
    if v:
        return "达成"
    return "响应超时" if kind == "resp" else "超时"


def ledger_xlsx(out, res, meta):
    from openpyxl import Workbook
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "明细"
    head = ["序号", "工单号", "客户", "产品型号", "序列号", "故障描述", "报修时间", "派工时间",
            "到场时间", "完工时间", "维修人", "响应(h)", "维修(h)", "总时长(h)", "响应SLA",
            "完工SLA", "状态", "备件费", "人工费", "费用合计", "回访评分", "返修", "备注"]
    widths = [6, 13, 14, 10, 12, 22, 17, 17, 17, 17, 9, 9, 9, 10, 9, 9, 9, 10, 10, 11, 9, 16, 18]
    title(ws, f"售后维修工单台账（{len(res['rows'])} 单，响应 SLA {num(res['resp_sla'], 0)} 小时 / "
              f"完工 SLA {num(res['fix_sla'], 0)} 小时，返修口径 {res['rework_days']} 天）",
          span=len(head), size=12)
    note(ws, 2, meta["note"], span=len(head))
    sheet_head(ws, head, widths, st, row=3)
    r0 = 4
    for i, e in enumerate(res["rows"]):
        r = r0 + i
        vals = [i + 1, e["no"], e["cust"], e["model"], e["sn"], e["fault"],
                sval(e["rpt"]), sval(e["disp"]), sval(e["arr"]), sval(e["fin"]), e["tech"],
                e["resp_h"], e["fix_h"], e["total_h"],
                sla_txt(e["resp_ok"], "resp"), sla_txt(e["fix_ok"], "fix"),
                ST_CN.get(e["status"], "未识别") if e["status_ok"] else (e["status_raw"] or "（空）"),
                float(e["parts"]) if e["parts"] is not None else None,
                float(e["labor"]) if e["labor"] is not None else None,
                float(e["cost"]) if e["cost"] is not None else None,
                e["score"], ("是：" + e["prev_no"]) if e.get("rework") else "",
                e["note"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = st["box"]
            if j == 6:
                c.alignment = st["top"]
        for j in (12, 13, 14):
            ws.cell(r, j).number_format = "0.00"
        for j in (18, 19, 20):
            ws.cell(r, j).number_format = "#,##0.00"
        ws.cell(r, 1).alignment = st["center"]
        bad = (e["resp_ok"] is False) or (e["fix_ok"] is False)
        if bad:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = st["bad"]
        elif not e["done"] and not e.get("cancel"):
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = st["warn"]
        elif e.get("rework"):
            ws.cell(r, 22).fill = st["grey"]
    tot = r0 + len(res["rows"])
    o = res["overall"]
    ws.cell(tot, 1, "合计").font = st["font"](bold=True)
    ws.cell(tot, 2, f"{o['n']} 单").font = st["font"](bold=True)
    ws.cell(tot, 6, f"已完工 {o['done']}，未完工 {o['open']}，取消 {o['cancel']}").font = st["font"](bold=True)
    for j, v in ((12, o["avg_resp"]), (13, o["avg_fix"]), (14, o["avg_total"])):
        c = ws.cell(tot, j, round(v, 2) if v is not None else None)
        c.number_format = "0.00"
    ws.cell(tot, 15, f"{fmt_pct(o['resp_rate'])}").font = st["font"](bold=True)
    ws.cell(tot, 16, f"{fmt_pct(o['fix_rate'])}").font = st["font"](bold=True)
    ws.cell(tot, 18, float(o["parts"])).number_format = "#,##0.00"
    ws.cell(tot, 19, float(o["labor"])).number_format = "#,##0.00"
    ws.cell(tot, 20, float(o["cost"])).number_format = "#,##0.00"
    ws.cell(tot, 21, round(o["avg_score"], 1) if o["avg_score"] is not None else None)
    ws.cell(tot, 22, f"{o['rework']} 单返修")
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).font = st["font"](bold=True)
        ws.cell(tot, j).fill = st["ok"]
        ws.cell(tot, j).border = st["box"]
    ws.freeze_panes = "C4"
    note(ws, tot + 2, "红色：响应或完工超 SLA；黄色：还没完工（按填表时的时点算）。"
                      "「响应(h)」= 报修→到场，「维修(h)」= 到场→完工，「总时长(h)」= 报修→完工，"
                      "完工 SLA 按总时长判。合计行里三个时长列是平均值，不是求和。", span=len(head))
    wb.save(str(out))
    return len(res["rows"])


def summary_xlsx(out, res, meta):
    from openpyxl import Workbook
    st = _styles()
    wb = Workbook()
    o = res["overall"]
    ws = wb.active
    ws.title = "总览"
    title(ws, "维修工单汇总（按维修人 / 按产品型号）", span=3, size=14)
    ws.append([])
    rows = [
        ("工单总数", o["n"], "含取消单"),
        ("已完工", o["done"], "有完工时间的单"),
        ("未完工", o["open"], "维修中、已派工、待派工"),
        ("已取消", o["cancel"], "不计入时长和达成率"),
        ("平均响应时长（小时）", round(o["avg_resp"], 2) if o["avg_resp"] is not None else None,
         "报修→到场，只算填了到场时间的"),
        ("平均维修时长（小时）", round(o["avg_fix"], 2) if o["avg_fix"] is not None else None,
         "到场→完工，只算已完工的"),
        ("平均总时长（小时）", round(o["avg_total"], 2) if o["avg_total"] is not None else None,
         "报修→完工，只算已完工的"),
        ("响应 SLA 达成率", fmt_pct(o["resp_rate"]),
         f"到位时长 ≤ {num(res['resp_sla'], 0)} 小时的单 ÷ 能判定的单"),
        ("完工 SLA 达成率", fmt_pct(o["fix_rate"]),
         f"总时长 ≤ {num(res['fix_sla'], 0)} 小时的单 ÷ 已完工单"),
        ("综合 SLA 达成率", fmt_pct(o["sla_rate"]), "两项都达成的单 ÷ 已完工单"),
        ("超响应 SLA", o["resp_over"], "响应时长超过时限的单"),
        ("超完工 SLA", o["fix_over"], "总时长超过时限的单"),
        ("平均回访评分", round(o["avg_score"], 2) if o["avg_score"] is not None else None,
         f"有评分的 {o['n_score']} 单"),
        ("备件费合计", money(o["parts"]), "按表里的备件费求和"),
        ("人工费合计", money(o["labor"]), "按表里的人工费求和"),
        ("费用合计", money(o["cost"]), "备件费 + 人工费"),
        ("返修单", o["rework"], f"同一序列号 {res['rework_days']} 天内再次报修"),
        ("返修率", fmt_pct(o["rework_rate"]), "返修单 ÷ 有效工单"),
    ]
    ws.cell(3, 1, "指标").font = st["font"](bold=True)
    ws.cell(3, 2, "数值").font = st["font"](bold=True)
    ws.cell(3, 3, "口径").font = st["font"](bold=True)
    for j in range(1, 4):
        ws.cell(3, j).fill = st["head"]
        ws.cell(3, j).border = st["box"]
        ws.cell(3, j).alignment = st["center"]
    for i, (k, v, why) in enumerate(rows, 4):
        ws.cell(i, 1, k)
        ws.cell(i, 2, v)
        ws.cell(i, 3, why)
        for j in range(1, 4):
            ws.cell(i, j).border = st["box"]
        if k in ("费用合计", "返修率", "综合 SLA 达成率"):
            ws.cell(i, 1).font = st["font"](bold=True)
            ws.cell(i, 2).font = st["font"](bold=True)
            ws.cell(i, 2).fill = st["ok"]
    for j, w in enumerate([22, 16, 52], 1):
        ws.column_dimensions[chr(64 + j)].width = w

    head = ["对象", "单量", "已完工", "未完工", "平均响应(h)", "平均维修(h)",
            "平均总时长(h)", "响应达成率", "完工达成率", "综合达成率", "超响应", "超完工",
            "平均评分", "返修单", "返修率", "备件费", "人工费", "费用合计"]
    widths = [14, 7, 8, 8, 11, 11, 12, 11, 11, 11, 8, 8, 9, 8, 9, 12, 12, 12]

    def fill(ws, items, name_head):
        title(ws, f"按{name_head}汇总", span=len(head), size=12)
        hd = list(head)
        hd[0] = name_head
        sheet_head(ws, hd, widths, st, row=3)
        for i, e in enumerate(items, 4):
            vals = [e["name"], e["n"], e["done"], e["open"],
                    round(e["avg_resp"], 2) if e["avg_resp"] is not None else None,
                    round(e["avg_fix"], 2) if e["avg_fix"] is not None else None,
                    round(e["avg_total"], 2) if e["avg_total"] is not None else None,
                    fmt_pct(e["resp_rate"]), fmt_pct(e["fix_rate"]), fmt_pct(e["sla_rate"]),
                    e["resp_over"], e["fix_over"],
                    round(e["avg_score"], 2) if e["avg_score"] is not None else None,
                    e["rework"], fmt_pct(e["rework_rate"]),
                    float(e["parts"]), float(e["labor"]), float(e["cost"])]
            for j, v in enumerate(vals, 1):
                c = ws.cell(i, j, v)
                c.border = st["box"]
                if j == 1:
                    c.alignment = st["center"]
            for j in (16, 17, 18):
                ws.cell(i, j).number_format = "#,##0.00"
            for j in (5, 6, 7, 13):
                ws.cell(i, j).number_format = "0.00"
            if e["sla_rate"] is not None and e["sla_rate"] < 0.8:
                ws.cell(i, 10).fill = st["warn"]
            if e["rework_rate"] is not None and e["rework_rate"] >= 0.3:
                ws.cell(i, 15).fill = st["warn"]
        rl = 4 + len(items)
        ws.cell(rl, 1, "合计").font = st["font"](bold=True)
        ws.cell(rl, 2, sum(e["n"] for e in items))
        ws.cell(rl, 3, sum(e["done"] for e in items))
        ws.cell(rl, 4, sum(e["open"] for e in items))
        ws.cell(rl, 11, sum(e["resp_over"] for e in items))
        ws.cell(rl, 12, sum(e["fix_over"] for e in items))
        ws.cell(rl, 14, sum(e["rework"] for e in items))
        ws.cell(rl, 16, float(q(sum(e["parts"] for e in items))))
        ws.cell(rl, 17, float(q(sum(e["labor"] for e in items))))
        ws.cell(rl, 18, float(q(sum(e["cost"] for e in items))))
        for j in (16, 17, 18):
            ws.cell(rl, j).number_format = "#,##0.00"
        for j in range(1, len(head) + 1):
            ws.cell(rl, j).font = st["font"](bold=True)
            ws.cell(rl, j).fill = st["ok"]
            ws.cell(rl, j).border = st["box"]
        ws.freeze_panes = "B4"

    ws2 = wb.create_sheet("按维修人")
    fill(ws2, res["by_tech"], "维修人")
    ws3 = wb.create_sheet("按产品型号")
    fill(ws3, res["by_model"], "产品型号")
    wb.save(str(out))


def issue_xlsx(out, res, meta):
    from openpyxl import Workbook
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "异常清单"
    head = ["级别", "行号", "工单号", "问题", "怎么改"]
    title(ws, f"异常清单（✘ {sum(1 for p in res['problems'] if p['lv'] == '✘')} 条，"
              f"⚠ {sum(1 for p in res['problems'] if p['lv'] == '⚠')} 条）", span=5, size=12)
    sheet_head(ws, head, [6, 8, 14, 54, 48], st, row=3)
    for i, p in enumerate(res["problems"], 4):
        ws.append([p["lv"], p["row"], p["no"], p["what"], p["fix"]])
        fill = st["bad"] if p["lv"] == "✘" else (st["warn"] if p["lv"] == "⚠" else None)
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = st["box"]
            ws.cell(i, j).alignment = st["top"]
            if fill:
                ws.cell(i, j).fill = fill
    if not res["problems"]:
        ws.cell(4, 1, "没发现问题：时间都认得出、顺序对、完工都有回访、工单号不重复。")
        ws.merge_cells(start_row=4, start_column=1, end_row=4, end_column=5)
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("返修清单")
    head2 = ["工单号", "客户", "产品型号", "序列号", "报修时间", "原单号", "原单完工时间",
             "间隔天数", "维修人", "故障描述", "费用合计", "回访评分"]
    title(ws2, f"返修清单（同一序列号 {res['rework_days']} 天内再次报修，共 {len(res['rework'])} 单）",
          span=len(head2), size=12)
    sheet_head(ws2, head2, [13, 14, 10, 12, 17, 13, 17, 10, 9, 24, 11, 9], st, row=3)
    for i, e in enumerate(res["rework"], 4):
        ws2.append([e["no"], e["cust"], e["model"], e["sn"], sval(e["rpt"]), e["prev_no"],
                    sval(e.get("prev_fin")), e["gap_days"], e["tech"], e["fault"],
                    float(e["cost"]), e["score"]])
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = st["box"]
        ws2.cell(i, 11).number_format = "#,##0.00"
        if e["gap_days"] is not None and e["gap_days"] <= 7:
            for j in range(1, len(head2) + 1):
                ws2.cell(i, j).fill = st["bad"]
    if not res["rework"]:
        ws2.cell(4, 1, "没有返修单。")
        ws2.merge_cells(start_row=4, start_column=1, end_row=4, end_column=len(head2))
    else:
        note(ws2, 4 + len(res["rework"]) + 1,
             "红色：距上一单完工不到 7 天就返修，优先查是不是没修到根上。"
             "返修率高的型号和维修人，要回头看备件和工艺。", span=len(head2))
    ws2.freeze_panes = "A4"
    wb.save(str(out))


# ---------- 控制台摘要 ----------

def build_summary(res, meta):
    o = res["overall"]
    print(f"共 {o['n']} 单：已完工 {o['done']}，未完工 {o['open']}，取消 {o['cancel']}")
    print("\n一、时长与 SLA（响应 ≤ {0} 小时，完工 ≤ {1} 小时）".format(
        num(res["resp_sla"], 0), num(res["fix_sla"], 0)))
    print(f"  平均响应 {dur_cn(o['avg_resp'])}　平均维修 {dur_cn(o['avg_fix'])}　"
          f"平均总时长 {dur_cn(o['avg_total'])}")
    print(f"  响应达成率 {fmt_pct(o['resp_rate'])}（超 {o['resp_over']} 单）　"
          f"完工达成率 {fmt_pct(o['fix_rate'])}（超 {o['fix_over']} 单）　"
          f"综合 {fmt_pct(o['sla_rate'])}")
    print(f"\n二、费用：备件费 {money(o['parts'])}　人工费 {money(o['labor'])}　"
          f"合计 {money(o['cost'])}")
    print(f"\n三、回访与返修：平均评分 {num(o['avg_score'], 2) if o['avg_score'] is not None else '—'}"
          f"（{o['n_score']} 单有评分）　返修 {o['rework']} 单（{fmt_pct(o['rework_rate'])}，"
          f"口径：同一序列号 {res['rework_days']} 天内再次报修）")

    print("\n四、按维修人")
    rows = [[e["name"], e["n"], e["done"], dur_cn(e["avg_resp"]), dur_cn(e["avg_fix"]),
             fmt_pct(e["resp_rate"]), fmt_pct(e["fix_rate"]), fmt_pct(e["sla_rate"]),
             num(e["avg_score"], 2) if e["avg_score"] is not None else "—",
             f"{e['rework']}（{fmt_pct(e['rework_rate'])}）", money(e["cost"])]
            for e in res["by_tech"]]
    print_table(["维修人", "单量", "完工", "平均响应", "平均维修", "响应达成", "完工达成", "综合",
                 "评分", "返修", "费用"], rows)

    print("\n五、按产品型号")
    rows = [[e["name"], e["n"], e["rework"], fmt_pct(e["rework_rate"]), e["resp_over"],
             e["fix_over"], num(e["avg_score"], 2) if e["avg_score"] is not None else "—",
             money(e["cost"])] for e in res["by_model"]]
    print_table(["产品型号", "故障数", "返修", "返修率", "超响应", "超完工", "评分", "费用"], rows)

    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    print(f"\n六、数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条")
    for p in res["problems"][:8]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where}　{p['no']}　{p['what']}")
    if len(res["problems"]) > 8:
        print(f"  （还有 {len(res['problems']) - 8} 条，见「异常清单」）")
    if not res["problems"]:
        print("  没发现问题。")


# ---------- 命令 ----------

def cmd_report(a):
    resp_sla, fix_sla = float(a.resp_sla), float(a.fix_sla)
    if resp_sla <= 0 or fix_sla <= 0:
        raise hk.UserError("--resp-sla 和 --fix-sla 要大于 0（单位小时）")
    if a.rework_days < 0:
        raise hk.UserError("--rework-days 不能是负数")
    now = datetime.now()
    if a.now:
        now, ok = parse_dt(a.now)
        if not ok or now is None:
            raise hk.UserError(f"--now 认不出「{a.now}」：写成 2026-12-06 18:00")
    f, sheet, cols, recs = load_tickets(a.file, a.sheet)
    if not recs:
        raise hk.UserError(f"「{sheet}」里只有表头，没有工单；先跑 sample 看看表该怎么填")
    if "rpt" not in cols:
        raise hk.UserError("表里没有「报修时间」列，算不了响应和 SLA")
    res = analyze(recs, resp_sla, fix_sla, a.rework_days, now, cols)

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(outdir / "维修工单台账.xlsx")
    x2 = hk.new_path(outdir / "维修人与产品汇总.xlsx")
    x3 = hk.new_path(outdir / "异常与返修清单.xlsx")
    meta = {
        "note": (f"数据来源：{f.name}（工作表「{sheet}」）；按 {now:%Y-%m-%d %H:%M} 的时点算未完工超时。"
                 f"响应 SLA {num(resp_sla, 0)} 小时、完工 SLA {num(fix_sla, 0)} 小时，"
                 f"返修口径 {a.rework_days} 天。"),
    }
    ledger_xlsx(x1, res, meta)
    summary_xlsx(x2, res, meta)
    issue_xlsx(x3, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）　{len(recs)} 单")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(CN[r] for r in ORDER if r in cols))
    missing = [CN[r] for r in ("no", "sn", "tech", "fin", "arr", "status", "score") if r not in cols]
    if missing:
        print("提示：表里没有" + "、".join(missing) + "列，相关的统计会缺一块")
    build_summary(res, meta)
    print("\n已生成：")
    print(f"  {x1}")
    print("    维修工单台账：逐单时长、SLA 判定、费用、返修标记（超 SLA 标红，未完工标黄）")
    print(f"  {x2}")
    print("    维修人与产品汇总：总览、按维修人、按产品型号")
    print(f"  {x3}")
    print(f"    异常与返修清单：异常 {len(res['problems'])} 条、返修 {len(res['rework'])} 单")
    print("\n改过表之后重新跑一次，同名文件不覆盖，会自动加 _2。")
    return 0


def mkrec(row, no, cust, model, sn, fault, rpt, disp, arr, fin, tech, parts, labor, status, score):
    """自检用：走和读表一样的解析函数，构造一条工单记录。"""
    r = {"row": row, "no": no, "cust": cust, "model": model, "sn": sn, "fault": fault,
         "tech": tech, "note": "", "status_raw": status, "score_raw": score}
    for role, v in (("rpt", rpt), ("disp", disp), ("arr", arr), ("fin", fin)):
        x, ok = parse_dt(v)
        r[role], r[role + "_ok"], r[role + "_raw"] = x, ok, sval(v)
    for role, v in (("parts", parts), ("labor", labor)):
        x, ok = parse_money(v)
        r[role], r[role + "_ok"], r[role + "_raw"] = (q(x) if x is not None else None), ok, sval(v)
    x, ok = parse_score(score)
    r["score"], r["score_ok"] = x, ok
    kind, ok = parse_status(status)
    r["status"], r["status_ok"] = kind, ok
    return r


def cmd_check(a):
    """给了文件就查这份表；没给文件就跑内置小例子，算得对不对。"""
    if a.file:
        return check_file(a)
    print("内置例子自检（售后维修工单）")

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        return cond

    now = datetime(2026, 12, 6, 12, 0)
    base = [
        mkrec(2, "RO-1001", "华南电子", "HX-500", "SN1001", "开机无显示",
              "2026-11-02 09:00", "2026-11-02 09:30", "2026-11-02 11:00", "2026-11-02 15:00",
              "张伟", 120, 80, "已完工", 5),
        mkrec(3, "RO-1002", "恒信商贸", "HX-700", "SN2001", "不制热",
              "2026-11-03 10:00", "2026-11-03 10:30", "2026-11-04 10:00", "2026-11-05 10:00",
              "李强", 300, 200, "已完工", 4),
        mkrec(4, "RO-1003", "新元机械", "RX-200", "SN3001", "制冷不足",
              "2026-11-05 08:00", "2026-11-05 08:20", "2026-11-07 08:00", "2026-11-08 16:00",
              "王磊", 0, 100, "已完工", 3),
        mkrec(5, "RO-1004", "华南电子", "HX-500", "SN1001", "主板再次故障",
              "2026-11-15 08:00", "2026-11-15 08:15", "2026-11-15 09:00", "2026-11-15 11:00",
              "张伟", 60, 40, "已完工", 2),
        mkrec(6, "RO-1005", "华宇物流", "ZX-100", "SN4001", "电机异响",
              "2026-11-20 14:00", "2026-11-20 14:10", "2026-11-20 15:00", None,
              "赵敏", 500, 0, "维修中", None),
    ]
    fails = []
    r1 = analyze(base, 24, 72, 30, now)

    print("\n例子 1：5 单、4 单完工，响应 24 小时 / 完工 72 小时")
    t = {x["no"]: x for x in r1["rows"]}
    for msg, cond in [
        ("RO-1001 响应 2.00 小时（09:00→11:00）", t["RO-1001"]["resp_h"] == 2.0),
        ("RO-1001 维修 4.00 小时（11:00→15:00）", t["RO-1001"]["fix_h"] == 4.0),
        ("RO-1001 总时长 6.00 小时（09:00→15:00）", t["RO-1001"]["total_h"] == 6.0),
        ("RO-1002 响应正好 24 小时，算达成（边界含等于）", t["RO-1002"]["resp_ok"] is True),
        ("RO-1002 总时长 48 小时，完工达成", t["RO-1002"]["fix_ok"] is True),
        ("RO-1003 响应 48 小时，超响应 SLA", t["RO-1003"]["resp_ok"] is False),
        ("RO-1003 总时长 80 小时，超完工 SLA", t["RO-1003"]["fix_ok"] is False),
    ]:
        fails += [] if ok(cond, msg) else [msg]
    ok(r1["overall"]["n"] == 5 and r1["overall"]["done"] == 4 and r1["overall"]["open"] == 1,
       "单量 5、已完工 4、未完工 1")
    ok(r1["overall"]["resp_rate"] == 0.8,
       f"响应达成率 4/5 = {fmt_pct(r1['overall']['resp_rate'])}（RO-1005 已到场但没完工，也参与响应判定）")
    ok(r1["overall"]["sla_rate"] == 0.75, f"综合达成率 3/4 = {fmt_pct(r1['overall']['sla_rate'])}")
    ok(r1["overall"]["parts"] == Decimal("980.00") and r1["overall"]["labor"] == Decimal("420.00")
       and r1["overall"]["cost"] == Decimal("1400.00"),
       f"费用：备件 980.00 + 人工 420.00 = {money(r1['overall']['cost'])}（应 1,400.00）")
    ok(r1["overall"]["avg_score"] == 3.5, "平均评分 =（5+4+3+2）/4 = 3.50")
    ok(t["RO-1005"]["resp_h"] == 1.0 and t["RO-1005"]["total_h"] is None,
       "未完工的单只算响应时长，总时长留空")

    print("\n例子 2：同一序列号 30 天内再次报修算返修")
    ok(t["RO-1004"]["rework"] is True and t["RO-1004"]["prev_no"] == "RO-1001",
       f"RO-1004 是 RO-1001 的返修（距完工 {t['RO-1004']['gap_days']} 天）")
    ok(t["RO-1001"]["rework"] is False, "RO-1001 是这台机器的第一单，不算返修")
    ok(r1["overall"]["rework"] == 1 and r1["overall"]["rework_rate"] == 0.2,
       f"返修率 1/5 = {fmt_pct(r1['overall']['rework_rate'])}")
    zhang = next(e for e in r1["by_tech"] if e["name"] == "张伟")
    ok(zhang["n"] == 2 and zhang["rework"] == 1 and zhang["rework_rate"] == 0.5,
       "张伟：2 单、1 单返修、返修率 50%")
    def two(sn, r2):
        return {x["no"]: x for x in analyze([
            mkrec(2, "R1", "甲", "HX-500", sn, "故障", "2026-10-01 09:00", None,
                  "2026-10-01 10:00", "2026-10-01 12:00", "张伟", 0, 0, "已完工", 5),
            mkrec(3, "R2", "甲", "HX-500", sn, "又坏", r2, None,
                  "2026-10-31 10:00", "2026-10-31 12:00", "张伟", 0, 0, "已完工", 5),
        ], 24, 72, 30, now)["rows"]}["R2"]

    edge = two("SN9001", "2026-10-31 12:00")
    ok(edge["gap_days"] == 30.0 and edge["rework"] is True,
       "距上次完工正好 30 天 → 算返修（口径：完工到本次报修 ≤ 30 天）")
    over = two("SN9003", "2026-11-01 09:00")
    ok(over["rework"] is False, "距上次完工 30.9 天 → 不算返修")
    far2 = analyze([
        mkrec(2, "R1", "甲", "HX-500", "SN9002", "故障", "2026-10-01 09:00", None,
              "2026-10-01 10:00", "2026-10-01 12:00", "张伟", 0, 0, "已完工", 5),
        mkrec(3, "R2", "甲", "HX-500", "SN9002", "又坏", "2026-10-20 09:00", None,
              "2026-10-20 10:00", "2026-10-20 12:00", "张伟", 0, 0, "已完工", 5),
    ], 24, 72, 30, now)
    ok({x["no"]: x for x in far2["rows"]}["R2"]["rework"] is True,
       "隔 19 天再次报修 → 算返修")

    print("\n例子 3：时间倒挂")
    r3 = analyze([
        mkrec(2, "RO-2001", "甲", "HX-500", "S1", "故障", "2026-11-02 09:00", "2026-11-02 10:00",
              "2026-11-02 11:00", "2026-11-02 10:00", "张伟", 0, 100, "已完工", 4),
        mkrec(3, "RO-2002", "甲", "HX-500", "S2", "故障", "2026-11-02 09:00", "2026-11-02 11:00",
              "2026-11-02 10:00", "2026-11-02 12:00", "张伟", 0, 100, "已完工", 4),
    ], 24, 72, 30, now)
    msgs = [p["what"] for p in r3["problems"]]
    ok(any("完工时间早于到场时间" in m for m in msgs), "完工早于到场 → 报时间倒挂")
    ok(any("到场时间早于派工时间" in m for m in msgs), "到场早于派工 → 报时间倒挂")
    ok({x["no"]: x for x in r3["rows"]}["RO-2001"]["total_h"] is None,
       "倒挂的那单总时长不算，免得把平均值带歪")

    print("\n例子 4：未完工超 SLA、已完工缺回访、工单号重复")
    r4 = analyze([
        mkrec(2, "RO-3001", "甲", "HX-500", "S3", "故障", "2026-11-20 09:00", None, None, None,
              "张伟", 0, 0, "待派工", None),
        mkrec(3, "RO-3001", "甲", "HX-500", "S4", "故障", "2026-11-25 09:00", None,
              "2026-11-25 10:00", "2026-11-25 12:00", "李强", 0, 100, "已完工", None),
        mkrec(4, "RO-3003", "甲", "HX-500", "S5", "故障", "2026-11-25 09:00", None,
              "2026-11-25 10:00", "2026-11-25 12:00", "李强", 0, 100, "已完工", 6),
        mkrec(5, "RO-3004", "甲", "HX-500", "S6", "故障", "2026-11-25 09:00", None,
              "2026-11-25 10:00", "2026-11-25 12:00", "李强", -50, 100, "已完工", 4),
    ], 24, 72, 30, now)
    msgs = [p["what"] for p in r4["problems"]]
    ok(any("还没到场" in m for m in msgs), "报修 382 小时还没到场 → 报响应超时")
    ok(any("还没完工" in m for m in msgs), "超过 72 小时没完工 → 报完工超时")
    ok(any("没填回访评分" in m for m in msgs), "已完工没填回访评分 → 报提醒")
    ok(any("工单号重复" in m for m in msgs), "两行同一个工单号 → 报重复")
    ok(any("不在 1–5 分" in m for m in msgs), "评分 6 分 → 报超出范围")
    ok(any("是负数" in m for m in msgs), "备件费 −50 → 报负数")

    print("\n例子 5：状态认不出、已取消不算统计")
    r5 = analyze([
        mkrec(2, "RO-4001", "甲", "HX-500", "S7", "故障", "2026-11-25 09:00", None,
              "2026-11-25 10:00", "2026-11-25 12:00", "张伟", 0, 100, "转厂家", 4),
        mkrec(3, "RO-4002", "甲", "HX-500", "S8", "故障", "2026-11-26 09:00", None, None, None,
              "张伟", 0, 0, "客户取消", None),
    ], 24, 72, 30, now)
    ok(any("认不出，按有没有完工时间" in p["what"] for p in r5["problems"]),
       "状态写「转厂家」→ 提醒认不出，按有没有完工时间判断")
    ok(r5["rows"][0]["done"] is True, "有完工时间 → 当成已完工参与统计")
    ok(r5["overall"]["n"] == 2 and r5["overall"]["cancel"] == 1,
       "取消单单独计数，不计入时长和达成率")

    print("\n例子 6：SLA 可参数（响应 8 小时 / 完工 24 小时）")
    r6 = analyze([
        mkrec(2, "RO-5001", "甲", "HX-500", "S9", "故障", "2026-11-25 09:00", None,
              "2026-11-25 12:00", "2026-11-26 09:00", "张伟", 0, 100, "已完工", 4),
    ], 8, 24, 30, now)
    t6 = r6["rows"][0]
    ok(t6["resp_h"] == 3.0 and t6["resp_ok"] is True, "响应 3 小时，8 小时目标下达标")
    ok(t6["total_h"] == 24.0 and t6["fix_ok"] is True, "总时长正好 24 小时，24 小时目标下达标")
    r6b = analyze([
        mkrec(2, "RO-5001", "甲", "HX-500", "S9", "故障", "2026-11-25 09:00", None,
              "2026-11-25 12:00", "2026-11-26 09:00", "张伟", 0, 100, "已完工", 4),
    ], 2, 12, 30, now)
    ok(r6b["rows"][0]["resp_ok"] is False and r6b["rows"][0]["fix_ok"] is False,
       "同一单在 2 小时 / 12 小时目标下超时（参数生效）")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：响应/维修/总时长、SLA 边界、费用、返修口径、时间倒挂、未完工超时、"
          "缺回访、重号、评分、负数、取消单、参数都对。")
    return 0


def check_file(a):
    resp_sla, fix_sla = float(a.resp_sla), float(a.fix_sla)
    now = datetime.now()
    if a.now:
        now, ok = parse_dt(a.now)
        if not ok or now is None:
            raise hk.UserError(f"--now 认不出「{a.now}」：写成 2026-12-06 18:00")
    f, sheet, cols, recs = load_tickets(a.file, a.sheet)
    res = analyze(recs, resp_sla, fix_sla, a.rework_days, now, cols)
    print(f"检查：{f.name}（工作表「{sheet}」，{len(recs)} 单，按 {now:%Y-%m-%d %H:%M} 判未完工超时）")
    print("认出：" + "、".join(CN[r] for r in ORDER if r in cols))
    for p in res["problems"]:
        print(f"  {p['lv']} 第 {p['row']} 行｜{p['no']}｜{p['what']}　→ {p['fix']}")
    if not res["problems"]:
        print("  没发现问题：时间都认得出、顺序对、完工都有回访、工单号不重复。")
    nbad = sum(1 for p in res["problems"] if p["lv"] == "✘")
    nwarn = sum(1 for p in res["problems"] if p["lv"] == "⚠")
    print(f"\n汇总：{len(recs)} 单；✘ {nbad} 条，⚠ {nwarn} 条")
    if nbad:
        print("先改 ✘（时间认不出、倒挂、完工缺时间、重号、评分和金额不对），改完再 report，统计才准。")
    elif res["problems"]:
        print("只有提醒项，可以接着 report。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = datetime.now()
    if a.today:
        today, ok = parse_dt(a.today)
        if not ok or today is None:
            raise hk.UserError(f"--today 认不出「{a.today}」：写成 2026-12-06")
    day0 = datetime(today.year, today.month, today.day)

    def D(n, hm):
        h, m = hm.split(":")
        return day0 + timedelta(days=n - 50, hours=int(h), minutes=int(m))

    rows = [
        ("RO-2601", "华南电子", "HX-500", "SN1001", "开机无显示", D(1, "09:00"), D(1, "09:30"), D(1, "11:00"), D(1, "15:00"), "张伟", 120, 80, "已完工", 5),
        ("RO-2602", "新元机械", "RX-200", "SN3001", "制冷不足", D(4, "08:00"), D(4, "08:20"), D(4, "09:00"), D(4, "13:00"), "张伟", 0, 100, "已完工", 5),
        ("RO-2603", "华南电子", "HX-500", "SN1001", "主板故障，上次同机返修", D(15, "08:00"), D(15, "08:15"), D(15, "09:00"), D(15, "11:00"), "张伟", 60, 40, "已完工", 3),
        ("RO-2604", "华宇物流", "ZX-100", "SN4001", "电机异响", D(8, "14:00"), D(8, "14:20"), D(8, "15:00"), D(8, "17:30"), "张伟", 200, 120, "已完工", 4),
        ("RO-2605", "恒信商贸", "HX-700", "SN2001", "温控失灵", D(12, "10:00"), D(12, "10:30"), D(13, "10:00"), D(13, "16:00"), "张伟", 300, 150, "已完工", 4),
        ("RO-2606", "华南电子", "RX-300", "SN5001", "面板按键失灵", D(20, "09:00"), D(20, "09:10"), D(20, "10:00"), D(20, "12:00"), "张伟", 0, 80, "已完工", 5),
        ("RO-2607", "新元机械", "HX-500", "SN1002", "电源故障", D(26, "13:00"), D(26, "13:30"), D(26, "15:00"), D(26, "18:00"), "张伟", 150, 100, "已完工", 4),
        ("RO-2608", "华宇物流", "ZX-100", "SN4002", "保养后异响", D(36, "09:00"), D(36, "09:20"), D(36, "10:00"), None, "张伟", 0, 0, "维修中", None),
        ("RO-2609", "恒信商贸", "HX-700", "SN2002", "不制热", D(2, "10:00"), D(2, "10:15"), D(2, "11:00"), D(2, "16:00"), "李强", 250, 150, "已完工", 4),
        ("RO-2610", "华南电子", "RX-200", "SN3002", "漏水", D(5, "09:00"), D(5, "09:30"), D(6, "09:00"), D(6, "12:00"), "李强", 80, 60, "已完工", 4),
        ("RO-2611", "新元机械", "HX-500", "SN1003", "屏幕闪烁", D(9, "11:00"), D(9, "11:20"), D(9, "12:00"), D(9, "14:00"), "李强", 0, 90, "已完工", 5),
        ("RO-2612", "华宇物流", "RX-300", "SN5002", "压缩机不启动", D(13, "15:00"), D(13, "15:30"), D(14, "18:00"), D(17, "09:00"), "李强", 800, 300, "已完工", 2),
        ("RO-2613", "恒信商贸", "ZX-100", "SN4003", "显示屏黑屏", D(18, "08:00"), D(18, "08:10"), D(18, "09:00"), D(18, "11:30"), "李强", 100, 60, "已完工", 3),
        ("RO-2614", "华南电子", "HX-700", "SN2002", "再次漏水，上次同机返修", D(22, "08:00"), D(22, "08:20"), D(22, "09:00"), D(22, "12:00"), "李强", 50, 60, "已完工", 3),
        ("RO-2615", "新元机械", "RX-200", "SN3003", "噪音大", D(28, "10:00"), D(28, "10:15"), D(28, "11:00"), D(28, "15:00"), "李强", 0, 100, "已完工", 4),
        ("RO-2616", "华宇物流", "HX-500", "SN1004", "风扇不转", D(31, "09:00"), D(31, "09:30"), D(31, "10:00"), D(31, "12:00"), "李强", 60, 60, "已完工", None),
        ("RO-2617", "华南电子", "ZX-100", "SN4004", "电池不充电", D(3, "09:00"), D(3, "09:20"), D(3, "10:00"), D(3, "13:00"), "王磊", 0, 100, "已完工", 5),
        ("RO-2618", "恒信商贸", "RX-200", "SN3004", "制冷慢", D(7, "14:00"), D(7, "14:10"), D(7, "15:00"), D(7, "17:00"), "王磊", 100, 80, "已完工", 4),
        ("RO-2619", "新元机械", "HX-500", "SN1005", "按键无反应", D(11, "10:00"), D(11, "10:15"), D(11, "11:00"), D(11, "12:30"), "王磊", 0, 80, "已完工", 5),
        ("RO-2620", "华宇物流", "RX-300", "SN5003", "开机跳闸", D(16, "09:00"), D(16, "09:20"), D(17, "09:00"), D(18, "09:00"), "王磊", 400, 200, "已完工", 3),
        ("RO-2621", "华南电子", "HX-700", "SN2003", "温控不准", D(21, "09:00"), D(21, "09:10"), D(21, "10:00"), D(21, "11:00"), "王磊", 0, 60, "已完工", 5),
        ("RO-2622", "恒信商贸", "ZX-100", "SN4004", "电池再次不充电，同机返修", D(24, "09:00"), D(24, "09:20"), D(24, "10:00"), D(24, "12:00"), "王磊", 50, 60, "已完工", 4),
        ("RO-2623", "新元机械", "RX-200", "SN3005", "风机异响", D(27, "08:00"), D(27, "08:15"), D(27, "09:00"), D(27, "11:00"), "王磊", 80, 60, "已完工", 4),
        ("RO-2624", "华宇物流", "HX-500", "SN1006", "屏幕不亮", D(33, "10:00"), D(33, "10:30"), D(33, "11:00"), D(33, "15:00"), "王磊", 100, 80, "已完工", 6),
        ("RO-2625", "华南电子", "RX-300", "SN5004", "不制冷", D(1, "14:00"), D(1, "14:20"), D(1, "15:00"), D(1, "18:00"), "赵敏", 200, 120, "已完工", 4),
        ("RO-2626", "恒信商贸", "HX-500", "SN1007", "电源指示灯不亮", D(6, "09:00"), D(6, "09:15"), D(6, "10:00"), D(6, "12:00"), "赵敏", 0, 80, "已完工", 5),
        ("RO-2627", "新元机械", "ZX-100", "SN4005", "充电口松动", D(10, "13:00"), D(10, "13:10"), D(10, "14:00"), D(10, "15:30"), "赵敏", 40, 60, "已完工", 4),
        ("RO-2628", "华宇物流", "RX-200", "SN3004", "排水不畅，上次同机返修", D(14, "09:00"), D(14, "09:20"), D(14, "10:00"), D(14, "12:00"), "赵敏", 0, 80, "已完工", 5),
        ("RO-2629", "华南电子", "HX-700", "SN2004", "温度显示异常", D(19, "10:00"), D(19, "10:20"), D(19, "11:00"), D(19, "13:00"), "赵敏", 0, 90, "已完工", 4),
        ("RO-2630", "恒信商贸", "RX-300", "SN5005", "压缩机异响", D(23, "09:00"), D(23, "09:10"), D(23, "10:00"), D(23, "12:00"), "赵敏", 300, 150, "已完工", 3),
        ("RO-2631", "新元机械", "HX-500", "SN1008", "死机", D(30, "09:00"), D(30, "09:30"), None, None, "赵敏", 0, 0, "待派工", None),
        ("RO-2632", "华宇物流", "ZX-100", "SN4006", "完工时间填错，早于到场", D(35, "09:00"), D(35, "09:10"), D(35, "11:00"), D(35, "10:00"), "赵敏", 0, 60, "已完工", 4),
        ("RO-2633", "华南电子", "HX-700", "SN2005", "制热慢", D(2, "09:00"), D(2, "09:20"), D(2, "10:00"), D(2, "16:00"), "陈涛", 150, 120, "已完工", 4),
        ("RO-2634", "恒信商贸", "RX-200", "SN3007", "漏水", D(5, "14:00"), D(5, "14:15"), D(5, "15:00"), D(5, "17:00"), "陈涛", 60, 80, "已完工", 4),
        ("RO-2635", "新元机械", "ZX-100", "SN4007", "屏幕碎裂", D(9, "15:00"), D(9, "15:20"), D(10, "09:00"), D(10, "12:00"), "陈涛", 350, 100, "已完工", 4),
        ("RO-2636", "华宇物流", "HX-500", "SN1009", "按键失灵，转厂家处理", D(13, "08:00"), D(13, "08:10"), D(13, "09:00"), D(13, "11:00"), "陈涛", 0, 60, "转厂家", 5),
        ("RO-2637", "华南电子", "RX-200", "SN3007", "再次漏水，同机返修", D(18, "09:00"), D(18, "09:20"), D(18, "10:00"), D(18, "12:00"), "陈涛", 50, 60, "已完工", 3),
        ("RO-2638", "恒信商贸", "HX-700", "SN2006", "温度失控", D(22, "13:00"), D(22, "13:15"), D(22, "14:00"), D(22, "16:00"), "陈涛", 0, 90, "已完工", 4),
        ("RO-2617", "新元机械", "RX-200", "SN3008", "同一工单号重复录入", D(25, "09:00"), D(25, "09:10"), D(25, "10:00"), D(25, "12:00"), "陈涛", 0, 80, "已完工", 4),
        ("RO-2640", "华宇物流", "ZX-100", None, "缺序列号，备件费写成负数", D(29, "10:00"), D(29, "10:20"), D(29, "11:00"), D(29, "13:00"), "陈涛", -50, 80, "已完工", 4),
    ]
    head = ["工单号", "客户", "产品型号", "序列号", "故障描述", "报修时间", "派工时间",
            "到场时间", "完工时间", "维修人", "备件费", "人工费", "状态", "回访评分"]
    wb = Workbook()
    ws = wb.active
    ws.title = "维修工单"
    ws["A1"] = "售后维修工单（示例，数字是编的；40 单、5 名维修人、5 个产品型号）"
    ws["A1"].font = Font(bold=True, size=12)
    head_fill = PatternFill("solid", fgColor=HEAD_FILL)
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(rows, 4):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j in (6, 7, 8, 9) and isinstance(v, datetime):
                c.number_format = "yyyy-mm-dd hh:mm"
            if j in (11, 12):
                c.number_format = "#,##0.00"
    for j, w in enumerate([12, 12, 10, 11, 26, 17, 17, 17, 17, 8, 9, 9, 9, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "B4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了几处问题，用来试 check 和 report 能不能看出来："
    ws2["A1"].font = Font(bold=True, size=12)
    tips = [
        "· RO-2601 → RO-2603、RO-2609 → RO-2614、RO-2617 → RO-2622、RO-2618 → RO-2628、RO-2634 → RO-2637：同一序列号 30 天内再次报修，算返修",
        "· RO-2608（维修中）、RO-2631（待派工）：报修很久还没完工，超过 72 小时完工 SLA",
        "· RO-2616：已完工没填回访评分",
        "· RO-2624：回访评分 6 分，超出 1–5",
        "· RO-2632：完工时间早于到场时间，时间倒挂",
        "· RO-2636：状态写「转厂家」，认不出，按有没有完工时间判断",
        "· RO-2617 和倒数第二行：同一个工单号出现两次",
        "· RO-2640：序列号空着、备件费是负数",
        "",
        "手算核对：RO-2601 报修 09:00、到场 11:00、完工 15:00 → 响应 2 小时、维修 4 小时、总时长 6 小时；",
        "备件 120 + 人工 80 = 200 元。RO-2605 响应正好 24 小时，算达成；RO-2612 总时长 90 小时，超完工 SLA。",
    ]
    for i, t in enumerate(tips, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 120

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "维修工单.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "维修工单.xlsx"
    out = hk.new_path(out)
    wb.save(str(out))
    print(f"已存：{out}（40 单、5 名维修人、5 个产品型号；工作表：维修工单、说明）")
    print("这份示例留着几处问题：返修 5 单、1 单超完工 SLA、2 单报修很久还没完工、1 单缺回访、1 单评分超范围、")
    print("1 单时间倒挂、1 单状态认不出、1 个重复工单号、1 单缺序列号且费用为负。")
    print("\n接着跑：report 维修工单.xlsx　→　check 维修工单.xlsx（check 不带文件是内置自检）")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            can = "能读工单、能写台账和清单"
        except Exception:  # noqa: BLE001
            can, ok = "能 import，但写不了文件", False
        print(f"openpyxl {openpyxl.__version__}：{can}")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import hk_route as m
        mod = Path(getattr(m, "__file__", ""))
        print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
        for fn in ("UserError", "new_path", "need_file", "run"):
            if not hasattr(m, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
        print(f"技能目录识别：{m.ROOT.name}")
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
    from datetime import datetime as _dt
    print(f"本机时间：{_dt.now():%Y-%m-%d %H:%M}（未完工超 SLA 按这个时点算，可用 --now 指定）")
    print("只用 openpyxl 和标准库（decimal 做金额），不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ro.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("report", help="算时长、SLA、费用、返修，出台账、汇总和异常清单三个 Excel")
    c.add_argument("file", help="维修工单文件（xlsx/csv）")
    c.add_argument("--sheet", help="工单在哪张工作表")
    c.add_argument("--resp-sla", type=float, default=RESP_SLA_H,
                   help=f"响应 SLA 小时数（报修→到场），默认 {num(RESP_SLA_H, 0)}")
    c.add_argument("--fix-sla", type=float, default=FIX_SLA_H,
                   help=f"完工 SLA 小时数（报修→完工），默认 {num(FIX_SLA_H, 0)}")
    c.add_argument("--rework-days", type=int, default=REWORK_DAYS,
                   help=f"同一序列号多少天内再次报修算返修，默认 {REWORK_DAYS}")
    c.add_argument("--now", help="按哪个时点判未完工超时（默认现在），试数据时用")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="查工单表：时间倒挂、缺回访、重号、评分金额不对；不带文件跑内置自检")
    c.add_argument("file", nargs="?", help="维修工单文件；不给就跑内置小例子")
    c.add_argument("--sheet", help="工单在哪张工作表")
    c.add_argument("--resp-sla", type=float, default=RESP_SLA_H, help="响应 SLA 小时数")
    c.add_argument("--fix-sla", type=float, default=FIX_SLA_H, help="完工 SLA 小时数")
    c.add_argument("--rework-days", type=int, default=REWORK_DAYS, help="返修天数口径")
    c.add_argument("--now", help="按哪个时点判未完工超时")

    c = s.add_parser("sample", help="造示例：40 单、5 名维修人，故意留几处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="示例日期按哪天往前排（默认今天）")
    return hk.run(p, {"report": cmd_report, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
