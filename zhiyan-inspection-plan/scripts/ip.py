"""质量检验计划：读检验要求表（产品/物料、检验项目、检验水平、AQL、批量）和检验结果表
（批次号、批量、检验数、不合格数），按 GB/T 2828.1 一般检验水平 II 查样本量字码和一次
抽样正常检验的 Ac/Re（AQL 0.65/1.0/1.5/2.5/4.0），出检验计划、抽样记录表、判定结果和
趋势。全部在本机算，不联网、不调模型。"""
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

DISCLAIM = ("查表按 GB/T 2828.1 一般检验水平 II、一次抽样正常检验的常用 AQL 摘录，只内置 "
            "0.65/1.0/1.5/2.5/4.0 五列；加严、放宽和特殊检验水平的方案要查标准原表。"
            "判定只按不合格数 ≥ Re，具体以检验规程、客户要求和合同为准。")

HEAD_FILL = "DCE6F1"
WARN_FILL = "FFF2CC"
BAD_FILL = "FCE4E4"
OK_FILL = "E2EFDA"
GREY_FILL = "F2F2F2"

# GB/T 2828.1 表 1：一般检验水平 II 的样本量字码
RANGES = [
    (2, 8, "A"), (9, 15, "B"), (16, 25, "C"), (26, 50, "D"), (51, 90, "E"),
    (91, 150, "F"), (151, 280, "G"), (281, 500, "H"), (501, 1200, "J"),
    (1201, 3200, "K"), (3201, 10000, "L"), (10001, 35000, "M"),
    (35001, 150000, "N"), (150001, 500000, "P"), (500001, None, "Q"),
]

# 字码顺序：GB/T 2828.1 不用 I、O
LETTERS = ["A", "B", "C", "D", "E", "F", "G", "H", "J", "K", "L", "M", "N", "P", "Q", "R"]
N_OF = {"A": 2, "B": 3, "C": 5, "D": 8, "E": 13, "F": 20, "G": 32, "H": 50, "J": 80,
        "K": 125, "L": 200, "M": 315, "N": 500, "P": 800, "Q": 1250, "R": 2000}

AQLS = [0.65, 1.0, 1.5, 2.5, 4.0]

# Table 2-A 一次抽样正常检验的接收数 Ac；None = 箭头（↓），按同列下一行执行
AC = {
    "A": [None, None, None, None, None],
    "B": [None, None, None, None, None],
    "C": [None, None, None, None, None],
    "D": [None, None, None, None, 0],
    "E": [None, None, None, 0, 1],
    "F": [None, None, 0, 1, 2],
    "G": [None, 0, 1, 2, 3],
    "H": [0, 1, 2, 3, 5],
    "J": [1, 2, 3, 5, 7],
    "K": [2, 3, 5, 7, 10],
    "L": [3, 5, 7, 10, 14],
    "M": [5, 7, 10, 14, 21],
    "N": [7, 10, 14, 21, 30],
    "P": [10, 14, 21, 30, 44],
    "Q": [14, 21, 30, 44, 68],
    "R": [21, 30, 44, 68, 105],
}

LEVEL_OK = {"ii", "2", "一般ii", "一般检验水平ii", "一般水平ii", "水平ii",
            "levelii", "il2", "一般检验水平2"}

FIELD_ORDER = ["batch", "date", "product", "item", "level", "aql", "lot", "sample_n",
               "ac", "re", "inspected", "defects", "verdict", "note"]

FIELD_CN = {"batch": "批次号", "date": "检验日期", "product": "产品/物料", "item": "检验项目",
            "level": "检验水平", "aql": "AQL", "lot": "批量", "sample_n": "样本量",
            "ac": "Ac", "re": "Re", "inspected": "检验数", "defects": "不合格数",
            "verdict": "判定", "note": "备注"}

ALIASES = {
    "batch": ("批次号", "批号", "批次", "送检单号", "检验单号", "报检单号", "检验批号"),
    "date": ("检验日期", "送检日期", "检验时间", "报检日期", "日期", "检验日"),
    "product": ("产品/物料", "产品名称", "产品", "物料名称", "物料", "品名", "品名规格",
                "材料名称", "零件名称", "产品物料"),
    "item": ("检验项目", "检测项目", "检查项目", "检验项", "检验内容", "项目", "检验特性"),
    "level": ("检验水平", "检查水平", "一般检验水平", "水平", "il"),
    "aql": ("aql", "aql值", "接收质量限", "接收质量界限", "合格质量水平", "可接受质量水平",
            "允收质量水平"),
    "lot": ("批量", "交验批量", "送检批量", "批量数", "批数量", "送检数量", "交验数量",
            "送检数", "提交批量"),
    "sample_n": ("样本量", "样本量n", "样本数", "抽样数", "抽样数量", "样本大小", "n"),
    "ac": ("ac", "接收数", "合格判定数", "允收数", "ac值", "接收数ac"),
    "re": ("re", "拒收数", "不合格判定数", "拒收数re", "re值"),
    "inspected": ("检验数", "实际检验数", "检验数量", "抽检数", "实测数", "检验样本数",
                  "实际检验数量"),
    "defects": ("不合格数", "不合格品数", "不良数", "缺陷数", "不合格件数", "不良品数",
                "不合格数量", "不合格品数d"),
    "verdict": ("判定", "判定结果", "检验结论", "结论", "批判定", "判定结论"),
    "note": ("备注", "说明", "备注说明", "情况说明"),
}

EXCLUDE = ("合计", "小计", "总计", "汇总")
FW = str.maketrans("０１２３４５６７８９．，％／－", "0123456789.,%/-")
EXCEL_EPOCH = datetime(1899, 12, 30)
SERIAL_MIN, SERIAL_MAX = 20000, 80000


class PlanError(Exception):
    """查不了表：AQL、批量、检验水平有问题"""


# ---------- 小工具 ----------

def sval(v):
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


def norm(h):
    s = str(h or "").replace("　", " ").replace("Ⅱ", "II").replace("Ⅰ", "I").replace("Ⅲ", "III")
    s = s.strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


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


def num(x, nd=2):
    if x is None:
        return "—"
    v = round(float(x), nd)
    if v == int(v):
        return str(int(v))
    return f"{v:.{nd}f}".rstrip("0").rstrip(".")


def fmt_aql(x):
    if x is None:
        return "—"
    return {0.65: "0.65", 1.0: "1.0", 1.5: "1.5", 2.5: "2.5", 4.0: "4.0"}.get(round(float(x), 2),
                                                                          f"{float(x):g}")


def fmt_pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def clip(s, n):
    s = str(s or "")
    return s if dw(s) <= n else s[:max(1, n - 1)] + "…"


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
        return None
    try:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def to_num(v):
    """返回 (数值, 是否认得出)。空着算认得出（值为 None）。"""
    if v is None:
        return None, True
    if isinstance(v, bool):
        return None, False
    if isinstance(v, (int, float)):
        return float(v), True
    s = str(v).strip().translate(FW).replace(",", "")
    if not s:
        return None, True
    s = re.sub(r"(件|个|只|pcs|PCS|台|套)$", "", s).strip()
    try:
        return float(s), True
    except ValueError:
        return None, False


def to_aql(v):
    if v is None:
        return None, True
    if isinstance(v, bool):
        return None, False
    if isinstance(v, (int, float)):
        return float(v), True
    s = str(v).strip().translate(FW).upper().replace("AQL", "")
    s = s.replace("值", "").replace("%", "").replace("％", "").strip()
    if not s:
        return None, True
    try:
        return float(s), True
    except ValueError:
        return None, False


def aql_index(x):
    if x is None:
        return None
    for i, a in enumerate(AQLS):
        if abs(a - float(x)) < 1e-9:
            return i
    return None


def range_of(lot):
    for lo, hi, letter in RANGES:
        if lot >= lo and (hi is None or lot <= hi):
            return lo, hi, letter
    return None


def fmt_range(lo, hi):
    if hi is None:
        return f"≥{lo}"
    return f"{lo}–{hi}"


# ---------- 查表 ----------

def plan_of(lot, aql, level=""):
    """查样本量字码和 Ac/Re。返回 dict；查不了表抛 PlanError。"""
    lv = norm(level)
    if lv and lv not in LEVEL_OK:
        raise PlanError(f"检验水平「{sval(level)}」不在内置范围：只内置一般检验水平 II")
    ai = aql_index(aql)
    if aql is None:
        raise PlanError("AQL 没填")
    if ai is None:
        raise PlanError(f"AQL {fmt_aql(aql)} 不在内置表里（只有 0.65、1.0、1.5、2.5、4.0）")
    if lot is None:
        raise PlanError("批量没填")
    if lot <= 0:
        raise PlanError(f"批量 {num(lot)} 应大于 0")
    if lot < 2:
        return {"orig": "—", "letter": "—", "n": int(lot), "ac": 0, "re": 1,
                "range": "—", "note": "批量小于 2，按全检"}
    lo, hi, orig = range_of(lot)
    i = LETTERS.index(orig)
    while i < len(LETTERS) and AC[LETTERS[i]][ai] is None:
        i += 1
    if i >= len(LETTERS):
        raise PlanError(f"AQL {fmt_aql(aql)} 在批量 {num(lot)} 这一档查不到方案")
    letter = LETTERS[i]
    ac = AC[letter][ai]
    re_ = ac + 1
    n = N_OF[letter]
    note = []
    if letter != orig:
        note.append(f"字码 {orig} 按箭头下移到 {letter}")
    if n >= lot:
        n = int(lot)
        note.append("批量不足查表样本量，按全检")
    return {"orig": orig, "letter": letter, "n": n, "ac": ac, "re": re_,
            "range": fmt_range(lo, hi), "note": "；".join(note)}


# ---------- 读表 ----------

def read_book(f, sheet=None):
    if f.suffix.lower() == ".csv":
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
        return [list(r) for r in csv.reader(io.StringIO(text))], f.name

    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。只支持 .xlsx、.xlsm、.csv")
    names = wb.sheetnames
    if sheet:
        if sheet not in names:
            raise hk.UserError(f"{f.name} 里没有「{sheet}」这个工作表；现有：" + "、".join(names))
        names = [sheet]
    best = None
    for nm in names:
        rows = [list(r) for r in wb[nm].iter_rows(values_only=True)]
        hit = detect_header(rows)
        if hit and (best is None or len(hit[1]) > len(best[2])):
            best = (nm, rows, hit[1], hit[0])
    if best is None:
        wb.close()
        raise hk.UserError(no_header_msg(f.name))
    wb.close()
    return best[1], best[0]


def match_headers(cells):
    found, used = {}, set()
    for j, raw in enumerate(cells):
        h = norm(raw)
        if not h:
            continue
        best, best_score, best_len = None, 0, 0
        for field in FIELD_ORDER:
            for a in ALIASES[field]:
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


def detect_header(rows):
    best = None
    for i, r in enumerate(rows[:20]):
        cols = match_headers(r)
        if len(cols) < 3:
            continue
        if not ({"product", "item", "batch"} & set(cols)):
            continue
        if "lot" not in cols and "aql" not in cols:
            continue
        score = len(cols) * 2 + (2 if "aql" in cols else 0) + (2 if "lot" in cols else 0)
        if best is None or score > best[0]:
            best = (score, i, cols)
    return (best[1], best[2]) if best else None


def no_header_msg(name):
    return (f"{name} 里没认出表头。表头至少要写「产品/物料」「批量」，再加上「检验项目」「AQL」"
            f"「检验水平」；检验结果表再加「批次号」「检验数」「不合格数」。"
            f"没有示例表可以先跑 sample 造一份。")


def cell(r, j):
    return r[j] if j is not None and j < len(r) else None


def table_kind(cols):
    if "inspected" in cols or "defects" in cols or "batch" in cols:
        return "result"
    return "req"


def parse_rows(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(sval(c) for c in r):
            continue
        if any(t in sval(cell(r, cols[k])) for t in EXCLUDE
               for k in ("product", "item", "batch") if k in cols):
            continue
        aql, aql_ok = to_aql(cell(r, cols.get("aql")))
        lot, lot_ok = to_num(cell(r, cols.get("lot")))
        rec = {
            "row": i + 1,
            "batch": sval(cell(r, cols.get("batch"))),
            "date": parse_date(cell(r, cols.get("date"))),
            "date_raw": cell(r, cols.get("date")),
            "product": sval(cell(r, cols.get("product"))),
            "item": sval(cell(r, cols.get("item"))),
            "level": sval(cell(r, cols.get("level"))),
            "aql_raw": cell(r, cols.get("aql")),
            "aql": aql, "aql_ok": aql_ok,
            "lot_raw": cell(r, cols.get("lot")),
            "lot": lot, "lot_ok": lot_ok,
            "sample_n": to_num(cell(r, cols.get("sample_n")))[0],
            "ac": to_num(cell(r, cols.get("ac")))[0],
            "re": to_num(cell(r, cols.get("re")))[0],
            "inspected": to_num(cell(r, cols.get("inspected")))[0],
            "defects": to_num(cell(r, cols.get("defects")))[0],
            "verdict": sval(cell(r, cols.get("verdict"))),
            "note": sval(cell(r, cols.get("note"))),
        }
        if not rec["product"]:
            rec["product"] = "（未填产品）"
        out.append(rec)
    return out


def load_file(path, sheet=None):
    f = hk.need_file(path, ".xlsx", ".xlsm", ".csv", ".xls")
    rows, sh = read_book(f, sheet)
    hit = detect_header(rows)
    if hit is None:
        raise hk.UserError(no_header_msg(f.name))
    hrow, cols = hit
    recs = parse_rows(rows, hrow, cols)
    if not recs:
        raise hk.UserError("表头认出来了，但一行数据也没读到：检查是不是从表头下面就开始空着")
    return f, sh, cols, recs, table_kind(cols)


def load_table(a):
    return load_file(a.file, getattr(a, "sheet", None))


# ---------- 判定 ----------

def verdict_of(defects, re_):
    if defects is None or re_ is None:
        return "待判定"
    return "不合格" if defects >= re_ else "合格"


def norm_verdict(v):
    s = norm(v)
    if not s:
        return ""
    if "不合格" in s or "拒收" in s or "不通过" in s:
        return "不合格"
    if "合格" in s or "接收" in s or "通过" in s:
        return "合格"
    return ""


def judge_rec(r):
    """算一条检验结果：查表、判定、和表里填的样本量/判定对一遍"""
    p = None
    err = ""
    try:
        p = plan_of(r["lot"], r["aql"], r["level"])
    except PlanError as e:
        err = str(e)
    r["plan"] = p
    r["err"] = err
    if p is None:
        r["verdict_calc"] = "无法判定"
        r["rate"] = None
        return r
    r["re"] = p["re"]
    r["ac"] = p["ac"]
    r["n"] = p["n"]
    r["letter"] = p["letter"]
    r["verdict_calc"] = verdict_of(r["defects"], p["re"])
    ok = r["inspected"] is not None and r["inspected"] > 0 and r["defects"] is not None
    r["rate"] = (r["defects"] / r["inspected"]) if ok else None
    return r


def stats_of(recs):
    judged = [r for r in recs if r["verdict_calc"] in ("合格", "不合格")]
    ok = [r for r in judged if r["verdict_calc"] == "合格"]
    bad = [r for r in judged if r["verdict_calc"] == "不合格"]
    insp = sum(r["inspected"] for r in judged if r["inspected"] is not None)
    defs = sum(r["defects"] for r in judged if r["defects"] is not None)
    ok_insp = sum(r["inspected"] for r in ok if r["inspected"] is not None)
    ok_defs = sum(r["defects"] for r in ok if r["defects"] is not None)
    return {
        "judged": len(judged), "ok": len(ok), "bad": len(bad),
        "pass_rate": (len(ok) / len(judged)) if judged else None,
        "inspected": insp, "defects": defs,
        "rate_all": (defs / insp) if insp else None,
        "ok_inspected": ok_insp, "ok_defects": ok_defs,
        "rate_ok": (ok_defs / ok_insp) if ok_insp else None,
    }


# ---------- 抽样方案转移 ----------

def adjust(recs):
    """按产品+检验项目，依批次顺序套 GB/T 2828.1 转移规则。
    返回 (带 state 的记录, 每个产品的调整说明, 结尾建议)"""
    groups = {}
    for r in recs:
        groups.setdefault((r["product"], r["item"]), []).append(r)
    trans = []
    finals = []
    for key, rs in groups.items():
        state = "正常"
        hist = []
        tight_rej = 0
        notes = []
        for r in rs:
            r["state"] = state
            v = r["verdict_calc"]
            if v not in ("合格", "不合格"):
                r["advice"] = "数据不全，先补检验数/不合格数"
                continue
            hist.append(v)
            if v == "不合格" and state == "加严":
                tight_rej += 1
            if state == "正常":
                last5 = hist[-5:]
                if len(last5) >= 2 and sum(1 for x in last5 if x == "不合格") >= 2:
                    trans.append((key, r, "正常", "加严", f"连续 5 批里 2 批不合格（{r['batch'] or '本批'}）"))
                    state = "加严"
                    tight_rej = 1 if v == "不合格" else 0
                elif len(hist) >= 10 and all(x == "合格" for x in hist[-10:]):
                    trans.append((key, r, "正常", "放宽", "连续 10 批合格（还需生产稳定、负责部门同意）"))
                    state = "放宽"
            elif state == "加严":
                if tight_rej >= 5:
                    trans.append((key, r, "加严", "暂停", f"加严后累计 {tight_rej} 批不合格，暂停检验"))
                    state = "暂停"
                elif len(hist) >= 5 and all(x == "合格" for x in hist[-5:]):
                    trans.append((key, r, "加严", "正常", "连续 5 批合格"))
                    state = "正常"
                    tight_rej = 0
            elif state == "放宽":
                if v == "不合格":
                    trans.append((key, r, "放宽", "正常", "放宽检验出现 1 批不合格"))
                    state = "正常"
            elif state == "暂停":
                notes.append("已暂停：要查清原因、整改后经负责部门同意才恢复检验")
        last = rs[-1]
        finals.append({"key": key, "state": state,
                       "advice": advice_of(state, last)})
    return trans, finals


def advice_of(state, last):
    if state == "加严":
        return "下一批按加严检验（查加严表，样本量和 Ac/Re 会变）"
    if state == "放宽":
        return "下一批按放宽检验（查放宽表，样本量会减）"
    if state == "暂停":
        return "暂停检验，整改并经负责部门同意后恢复"
    return "下一批按正常检验"


# ---------- Excel ----------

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
    ws.row_dimensions[row].height = 28


def title(ws, text, span=8, size=14):
    from openpyxl.styles import Font
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=size)
    if span > 1:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
    ws.row_dimensions[1].height = 26


def note_row(ws, row, text, span=12):
    from openpyxl.styles import Font
    ws.cell(row, 1, text).font = Font(size=10, color="555555")
    if span > 1:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)


def plan_xlsx(out, src, sheet, entries, rec_rows, lots_given):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    thin = Side(style="thin", color="B4B4B4")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    wb = Workbook()

    # --- 检验计划 ---
    ws = wb.active
    ws.title = "检验计划"
    title(ws, "检验计划（GB/T 2828.1 一般检验水平 II，一次抽样正常检验）", 12)
    note_row(ws, 2, f"来源：{src.name}（工作表「{sheet}」）　{len(entries)} 个检验项目　"
                    "不合格数 ≥ Re 判不合格，< Re 判合格", 12)
    head = ["序号", "产品/物料", "检验项目", "检验水平", "AQL", "批量范围", "字码",
            "样本量", "Ac", "Re", "判定规则", "备注"]
    sheet_head(ws, head, [6, 18, 16, 10, 7, 14, 7, 8, 6, 6, 18, 34], row=4)
    r = 5
    for i, e in enumerate(entries, 1):
        vals = [i, e["product"], e["item"], e["level"] or "II", fmt_aql(e["aql"]),
                e["range"], e["letter"], e["n"], e["ac"], e["re"],
                f"不合格数 ≥ {e['re']} 判不合格" if e["re"] is not None else "查不了表",
                e["err"] or e["note"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            c.alignment = Alignment(horizontal="center" if j not in (2, 3, 11, 12) else "left",
                                    vertical="center", wrap_text=j in (11, 12))
        if e["err"]:
            for j in range(1, 13):
                ws.cell(r, j).fill = PatternFill("solid", fgColor=WARN_FILL)
        elif e["note"]:
            ws.cell(r, 12).fill = PatternFill("solid", fgColor=GREY_FILL)
        r += 1
    ws.freeze_panes = "C5"

    # --- 抽样记录 ---
    ws = wb.create_sheet("抽样记录")
    title(ws, "抽样记录表（一批一行）", 12)
    note_row(ws, 2, "检验数、不合格数由检验员填；不合格数 ≥ Re 判不合格。"
                    + ("本表按送检批次生成。" if lots_given else "本表按检验项目各留一行，可复印后手填。"), 12)
    head = ["批次号", "检验日期", "产品/物料", "检验项目", "批量", "AQL", "字码",
            "样本量", "Ac", "Re", "检验数", "不合格数", "判定", "备注"]
    sheet_head(ws, head, [16, 12, 18, 16, 9, 7, 7, 8, 6, 6, 9, 10, 9, 22], row=4)
    r = 5
    for d in rec_rows:
        vals = [d.get("batch", ""), d.get("date"), d.get("product", ""), d.get("item", ""),
                d.get("lot"), fmt_aql(d.get("aql")), d.get("letter", ""), d.get("n"),
                d.get("ac"), d.get("re"), d.get("inspected"), d.get("defects"),
                d.get("verdict", ""), d.get("note", "")]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            c.alignment = Alignment(horizontal="left" if j in (3, 4, 14) else "center",
                                    vertical="center")
            if j == 2 and isinstance(v, date):
                c.number_format = "yyyy-mm-dd"
        if d.get("err"):
            for j in range(1, 15):
                ws.cell(r, j).fill = PatternFill("solid", fgColor=WARN_FILL)
            ws.cell(r, 14, d["err"])
        r += 1
    if not rec_rows:
        ws.cell(5, 1, "（没有送检批次）")
    ws.freeze_panes = "C5"

    # --- 查表依据 ---
    ws = wb.create_sheet("查表依据")
    title(ws, "查表依据（GB/T 2828.1 摘录）", 8)
    note_row(ws, 2, "只摘录一般检验水平 II、一次抽样正常检验、AQL 0.65/1.0/1.5/2.5/4.0；"
                    "加严、放宽和特殊检验水平请查标准原表。", 8)
    ws.cell(4, 1, "一、样本量字码表（一般检验水平 II）").font = Font(bold=True)
    sheet_head(ws, ["批量范围", "字码", "样本量"], [16, 8, 10], row=5)
    r = 6
    for lo, hi, letter in RANGES:
        ws.cell(r, 1, fmt_range(lo, hi)).border = border
        ws.cell(r, 2, letter).border = border
        ws.cell(r, 3, N_OF[letter]).border = border
        r += 1
    r += 1
    ws.cell(r, 1, "二、一次抽样正常检验 Ac/Re（Ac = 接收数，Re = 拒收数）").font = Font(bold=True)
    r += 1
    head = ["字码", "样本量"] + [f"AQL {fmt_aql(a)}" for a in AQLS]
    sheet_head(ws, head, [8, 10] + [12] * len(AQLS), row=r)
    r += 1
    for letter in LETTERS:
        ws.cell(r, 1, letter).border = border
        ws.cell(r, 2, N_OF[letter]).border = border
        for j, a in enumerate(AQLS, 3):
            ac = AC[letter][aql_index(a)]
            c = ws.cell(r, j, "↓" if ac is None else f"{ac}/{ac + 1}")
            c.border = border
            c.alignment = Alignment(horizontal="center")
            if ac is None:
                c.font = Font(color="999999")
        r += 1
    r += 1
    ws.cell(r, 1, "↓＝按同列下一行（样本量更大）的方案执行。批量小于查表样本量时按全检。")
    ws.cell(r + 1, 1, "例：批量 1000、AQL 2.5、水平 II → 字码 J、样本量 80、Ac 5 / Re 6。")
    for rr in (r, r + 1):
        ws.cell(rr, 1).font = Font(size=10, color="555555")

    wb.save(str(out))


def judge_xlsx(out, src, sheet, recs, stat, trans, finals, base):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    thin = Side(style="thin", color="B4B4B4")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    wb = Workbook()

    # --- 判定明细 ---
    ws = wb.active
    ws.title = "判定明细"
    title(ws, "检验判定明细（不合格数 ≥ Re 判不合格）", 14)
    note_row(ws, 2, f"来源：{src.name}（工作表「{sheet}」）　{len(recs)} 批　"
                    f"按 {base.isoformat()} 出表", 14)
    head = ["批次号", "检验日期", "产品/物料", "检验项目", "批量", "AQL", "字码", "样本量",
            "Ac", "Re", "检验数", "不合格数", "不合格品率", "判定", "抽样状态", "备注"]
    sheet_head(ws, head, [16, 12, 18, 15, 9, 7, 7, 8, 6, 6, 9, 10, 11, 9, 10, 26], row=4)
    r = 5
    for d in recs:
        vals = [d["batch"], d["date"], d["product"], d["item"], d["lot"], fmt_aql(d["aql"]),
                d.get("letter", ""), d.get("n"), d.get("ac"), d.get("re"),
                d["inspected"], d["defects"], fmt_pct(d["rate"]), d["verdict_calc"],
                d.get("state", ""), d["err"] or d["note"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            c.alignment = Alignment(horizontal="left" if j in (3, 4, 16) else "center",
                                    vertical="center", wrap_text=j == 16)
            if j == 2 and isinstance(v, date):
                c.number_format = "yyyy-mm-dd"
        if d["verdict_calc"] == "不合格":
            for j in range(1, 17):
                ws.cell(r, j).fill = PatternFill("solid", fgColor=BAD_FILL)
        elif d["verdict_calc"] == "合格":
            ws.cell(r, 14).fill = PatternFill("solid", fgColor=OK_FILL)
        elif d["err"]:
            for j in range(1, 17):
                ws.cell(r, j).fill = PatternFill("solid", fgColor=WARN_FILL)
        r += 1
    ws.freeze_panes = "C5"

    # --- 产品汇总 ---
    ws = wb.create_sheet("产品汇总")
    title(ws, "按产品/检验项目汇总", 11)
    ws["A2"] = (f"批合格率 {fmt_pct(stat['pass_rate'])}（合格 {stat['ok']} / 判定 {stat['judged']}）　"
                f"过程平均（合格批）{fmt_pct(stat['rate_ok'], 2)}　全部批不合格品率 {fmt_pct(stat['rate_all'], 2)}")
    ws["A2"].font = Font(size=10, color="555555")
    head = ["产品/物料", "检验项目", "批数", "合格", "不合格", "批合格率",
            "检验数", "不合格数", "过程平均（合格批）", "当前状态", "下一批建议"]
    sheet_head(ws, head, [18, 16, 7, 7, 8, 10, 9, 10, 15, 10, 34], row=4)
    groups = {}
    for d in recs:
        groups.setdefault((d["product"], d["item"]), []).append(d)
    fm = {(f["key"][0], f["key"][1]): f for f in finals}
    r = 5
    for key, rs in groups.items():
        s = stats_of(rs)
        f = fm.get(key, {"state": "", "advice": ""})
        vals = [key[0], key[1], s["judged"], s["ok"], s["bad"], fmt_pct(s["pass_rate"]),
                s["inspected"], s["defects"], fmt_pct(s["rate_ok"], 2), f["state"], f["advice"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            c.alignment = Alignment(horizontal="left" if j in (1, 2, 11) else "center",
                                    vertical="center", wrap_text=j == 11)
        r += 1
    ws.freeze_panes = "A5"

    # --- 月度趋势 ---
    ws = wb.create_sheet("月度趋势")
    title(ws, "按月趋势", 7)
    head = ["月份", "批数", "合格", "不合格", "批合格率", "检验数", "不合格数", "不合格品率"]
    sheet_head(ws, head, [12, 7, 7, 8, 10, 9, 10, 11], row=3)
    for j, d in enumerate(month_groups(recs), 4):
        vals = [d["label"], d["judged"], d["ok"], d["bad"], fmt_pct(d["pass_rate"]),
                d["inspected"], d["defects"], fmt_pct(d["rate_all"], 2)]
        for k, v in enumerate(vals, 1):
            c = ws.cell(j, k, v)
            c.border = border
            c.alignment = Alignment(horizontal="left" if k == 1 else "center")
    ws.freeze_panes = "A4"

    # --- 抽样调整 ---
    ws = wb.create_sheet("抽样调整")
    title(ws, "抽样方案调整记录（GB/T 2828.1 转移规则）", 6)
    note_row(ws, 2, "状态只作提示：加严、放宽检验要用对应的 Ac/Re 表，本工具只内置正常检验表。", 6)
    head = ["产品/物料", "检验项目", "批次号", "从", "到", "依据"]
    sheet_head(ws, head, [18, 16, 16, 8, 8, 44], row=4)
    r = 5
    for key, d, a, b, why in trans:
        for j, v in enumerate([key[0], key[1], d["batch"], a, b, why], 1):
            c = ws.cell(r, j, v)
            c.border = border
            c.alignment = Alignment(horizontal="left" if j in (1, 2, 6) else "center")
        r += 1
    if not trans:
        ws.cell(5, 1, "批次还不够触发转移（正常→加严要 5 批里 2 批不合格，正常→放宽要连续 10 批合格）")
    r += 1
    ws.cell(r, 1, "下一批建议").font = Font(bold=True)
    for f in finals:
        r += 1
        ws.cell(r, 1, f["key"][0])
        ws.cell(r, 2, f["key"][1])
        ws.cell(r, 3, f"{f['state']}：{f['advice']}")

    wb.save(str(out))


def month_groups(recs):
    groups = {}
    for d in recs:
        if d["date"] is None:
            key = ("未填日期", "", "")
        else:
            key = (f"{d['date']:%Y-%m}", d["date"].year, d["date"].month)
        groups.setdefault(key, []).append(d)
    out = []
    for key in sorted(groups):
        s = stats_of(groups[key])
        out.append({"label": key[0], **s})
    return out


# ---------- Markdown ----------

def trend_md(path, src, sheet, recs, stat, finals, base):
    lines = [f"# 检验判定与趋势：{src.name}", ""]
    lines.append(f"- 来源：{src.name}（工作表「{sheet}」），按 {base.isoformat()} 出表")
    lines.append(f"- 判定 {stat['judged']} 批：合格 {stat['ok']} 批、不合格 {stat['bad']} 批")
    lines.append(f"- 批合格率：{fmt_pct(stat['pass_rate'])}")
    lines.append(f"- 过程平均不合格品率（合格批）：{fmt_pct(stat['rate_ok'], 2)}；"
                 f"全部批不合格品率：{fmt_pct(stat['rate_all'], 2)}")
    lines.append(f"- 检验总数 {num(stat['inspected'])} 件，不合格 {num(stat['defects'])} 件")
    lines.append("")

    lines += ["## 按产品/检验项目", "",
              "| 产品/物料 | 检验项目 | 批数 | 合格 | 不合格 | 批合格率 | 过程平均 | 当前状态 | 下一批 |",
              "|---|---|---|---|---|---|---|---|---|"]
    groups = {}
    for d in recs:
        groups.setdefault((d["product"], d["item"]), []).append(d)
    fm = {(f["key"][0], f["key"][1]): f for f in finals}
    for key, rs in groups.items():
        s = stats_of(rs)
        f = fm.get(key, {"state": "—", "advice": ""})
        lines.append(f"| {key[0]} | {key[1]} | {s['judged']} | {s['ok']} | {s['bad']} | "
                     f"{fmt_pct(s['pass_rate'])} | {fmt_pct(s['rate_ok'], 2)} | {f['state']} | "
                     f"{f['advice']} |")
    lines.append("")

    lines += ["## 按月", "", "| 月份 | 批数 | 合格 | 不合格 | 批合格率 | 检验数 | 不合格数 | 不合格品率 |",
              "|---|---|---|---|---|---|---|---|"]
    for m in month_groups(recs):
        lines.append(f"| {m['label']} | {m['judged']} | {m['ok']} | {m['bad']} | "
                     f"{fmt_pct(m['pass_rate'])} | {num(m['inspected'])} | {num(m['defects'])} | "
                     f"{fmt_pct(m['rate_all'], 2)} |")
    lines.append("")

    lines += ["## 抽样方案调整", ""]
    if not any(f["state"] != "正常" for f in finals):
        lines.append("- 全部产品仍在正常检验，没有触发加严或放宽。")
    for f in finals:
        if f["state"] != "正常":
            lines.append(f"- {f['key'][0]} / {f['key'][1]}：当前 {f['state']}，{f['advice']}。")
    lines.append("")

    lines += [
        "## 口径", "",
        f"- {DISCLAIM}",
        "- 批合格率 = 合格批数 ÷ 已判定批数；待判定的批次不计入。",
        "- 过程平均不合格品率 = 合格批的不合格品数 ÷ 合格批的检验数（不合格批通常全检挑选，不计入过程平均）；"
        "另列全部批口径，便于和客户、体系审核对数。",
        "- 转移规则：正常→加严（连续 5 批中 2 批不合格）；加严→正常（连续 5 批合格）；"
        "正常→放宽（连续 10 批合格，且生产稳定、负责部门同意）；放宽→正常（1 批不合格）；"
        "加严后累计 5 批不合格暂停检验。",
        "- 样本量、Ac/Re 都是按表查出来的；箭头（↓）已经按同列下一行换算，批量不够样本量时按全检。",
        "",
    ]
    path.write_text("\n".join(lines), encoding="utf-8")


# ---------- 命令 ----------

def build_entries(recs):
    out = []
    for r in recs:
        e = dict(r)
        try:
            e.update(plan_of(r["lot"], r["aql"], r["level"]))
            e["err"] = ""
        except PlanError as msg:
            e.update({"orig": "—", "letter": "—", "n": None, "ac": None, "re": None,
                      "range": "—", "note": "", "err": str(msg)})
        out.append(e)
    return out


def load_lots(a):
    lf = hk.need_file(a.lots, ".xlsx", ".xlsm", ".csv", ".xls")
    rows, sheet = read_book(lf)
    hit = detect_header(rows)
    if hit is None:
        raise hk.UserError(no_header_msg(lf.name))
    hrow, cols = hit
    recs = parse_rows(rows, hrow, cols)
    if not recs:
        raise hk.UserError(f"{lf.name} 里没读到送检批次")
    return lf, sheet, cols, recs


def cmd_plan(a):
    f, sheet, cols, recs, kind = load_table(a)
    lack = [k for k in ("product", "item", "aql", "lot") if k not in cols]
    if lack:
        raise hk.UserError(
            "缺列：" + "、".join(FIELD_CN[k] for k in lack)
            + "。查样本量和 Ac/Re 这四列缺一不可，先在表里补上；"
            "表头怎么写可以先跑 sample 看示例表，或者跑 check 看还缺什么。")
    entries = build_entries(recs)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()

    lots_given = bool(a.lots)
    rec_rows = []
    if lots_given:
        lf, lsheet, lcols, lots = load_lots(a)
        lookup = {(norm(e["product"]), norm(e["item"])): e for e in entries}
        lookup_p = {norm(e["product"]): e for e in entries}
        for d in lots:
            e = lookup.get((norm(d["product"]), norm(d["item"]))) or lookup_p.get(norm(d["product"]))
            aql = d["aql"] if d["aql"] is not None else (e["aql"] if e else None)
            lot = d["lot"] if d["lot"] is not None else (e["lot"] if e else None)
            level = d["level"] or (e["level"] if e else "")
            row = {"batch": d["batch"], "date": d["date"], "product": d["product"],
                   "item": d["item"], "lot": lot, "aql": aql,
                   "inspected": d["inspected"], "defects": d["defects"],
                   "verdict": "", "note": "", "err": ""}
            if not e:
                row["note"] = "检验要求表里没有这个产品+项目，按送检表里的批量/AQL 查"
            try:
                p = plan_of(lot, aql, level)
                row.update({"letter": p["letter"], "n": p["n"], "ac": p["ac"], "re": p["re"]})
                if d["inspected"] is not None or d["defects"] is not None:
                    row["verdict"] = verdict_of(d["defects"], p["re"])
            except PlanError as msg:
                row.update({"letter": "—", "n": None, "ac": None, "re": None, "err": str(msg)})
            rec_rows.append(row)
    else:
        for e in entries:
            rec_rows.append({"batch": "", "date": None, "product": e["product"], "item": e["item"],
                             "lot": e["lot"], "aql": e["aql"], "letter": e["letter"],
                             "n": e["n"], "ac": e["ac"], "re": e["re"],
                             "inspected": None, "defects": None, "verdict": "",
                             "note": e["note"], "err": e["err"]})

    xls = hk.new_path(out_dir / "检验计划.xlsx")
    plan_xlsx(xls, f, sheet, entries, rec_rows, lots_given)

    errs = [e for e in entries if e["err"]]
    print(f"读表：{f.name}（工作表「{sheet}」）　{len(entries)} 个检验项目　"
          f"表类型：{'检验结果表' if kind == 'result' else '检验要求表'}")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(FIELD_CN[k] for k in FIELD_ORDER if k in cols))
    print()
    rows = [[clip(e["product"], 16), clip(e["item"], 14), fmt_aql(e["aql"]), e["range"],
             e["letter"], e["n"] if e["n"] is not None else "—",
             f"{e['ac']}/{e['re']}" if e["ac"] is not None else "—",
             clip(e["err"] or e["note"], 26)] for e in entries]
    print_table(["产品/物料", "检验项目", "AQL", "批量范围", "字码", "样本量", "Ac/Re", "说明"], rows)
    print()
    if errs:
        print(f"有 {len(errs)} 项查不了表（已标黄，说明列写了原因），先跑 check 改数据：")
        for e in errs[:5]:
            print(f"  · {e['product']} / {e['item']}：{e['err']}")
    if lots_given:
        print(f"送检批次：{len(rec_rows)} 批（按批次表逐批查表，检验数、不合格数照抄）")
    else:
        print(f"抽样记录：{len(rec_rows)} 行（每个检验项目留一行，可打印后手填）")
    print("\n已生成：")
    print(f"  {xls}")
    print("    3 张表：检验计划（一行一个产品×检验项目）、抽样记录（一批一行）、"
          "查表依据（字码表和 Ac/Re 表，可核对）")
    if errs:
        print("\n提示：AQL、批量、检验水平的问题不解决，计划表里这几行就是空的。")
    return 0


def cmd_judge(a):
    f, sheet, cols, recs, kind = load_table(a)
    if kind != "result":
        raise hk.UserError("这是检验要求表，没有「检验数」「不合格数」。judge 要读检验结果表；"
                           "要出计划和抽样表请用 plan")
    req = {}
    if a.req:
        rf, rsheet, rcols, rrecs, _ = load_file(a.req, getattr(a, "req_sheet", None))
        req = {(norm(r["product"]), norm(r["item"])): r for r in rrecs}
        req_p = {norm(r["product"]): r for r in rrecs}
    else:
        req_p = {}
    for d in recs:
        if d["aql"] is None or d["lot"] is None:
            hit = req.get((norm(d["product"]), norm(d["item"]))) or req_p.get(norm(d["product"]))
            if hit:
                if d["aql"] is None:
                    d["aql"] = hit["aql"]
                if d["lot"] is None:
                    d["lot"] = hit["lot"]
                if not d["level"]:
                    d["level"] = hit["level"]
        judge_rec(d)

    trans, finals = adjust(recs)
    stat = stats_of(recs)
    base = date.today()
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "判定结果.xlsx")
    md = hk.new_path(out_dir / "检验趋势.md")
    judge_xlsx(xls, f, sheet, recs, stat, trans, finals, base)
    trend_md(md, f, sheet, recs, stat, finals, base)

    print(f"读表：{f.name}（工作表「{sheet}」）　{len(recs)} 批　按 {base.isoformat()} 出表")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(FIELD_CN[k] for k in FIELD_ORDER if k in cols))
    print()
    rows = []
    for d in recs[:12]:
        if d.get("n") is None:
            rows.append([clip(d["batch"], 14), clip(d["product"], 14), clip(d["item"], 12),
                         "—", "—", num(d["inspected"]), num(d["defects"]), "无法判定", d["err"][:18]])
        else:
            rows.append([clip(d["batch"], 14), clip(d["product"], 14), clip(d["item"], 12),
                         f"{d['n']}/{d['ac']}/{d['re']}", d["letter"], num(d["inspected"]),
                         num(d["defects"]), d["verdict_calc"],
                         f"不合格数 {num(d['defects'])} {'≥' if d['verdict_calc'] == '不合格' else '<'} Re {d['re']}"])
    print_table(["批次号", "产品/物料", "检验项目", "样本/Ac/Re", "字码", "检验数", "不合格数", "判定", "依据"], rows)
    if len(recs) > 12:
        print(f"  …另有 {len(recs) - 12} 批，见判定结果.xlsx")
    print()
    print(f"判定：合格 {stat['ok']} 批、不合格 {stat['bad']} 批"
          f"（另有 {len(recs) - stat['judged']} 批待判定）　批合格率 {fmt_pct(stat['pass_rate'])}")
    print(f"过程平均不合格品率（合格批）：{fmt_pct(stat['rate_ok'], 2)}　"
          f"全部批不合格品率：{fmt_pct(stat['rate_all'], 2)}")
    for k, d, a1, b1, why in trans:
        print(f"抽样调整：{k[0]} / {k[1]}　{d['batch'] or '本批'} 后 {a1} → {b1}（{why}）")
    for fm in finals:
        if fm["state"] != "正常":
            print(f"下一批建议：{fm['key'][0]} / {fm['key'][1]}　{fm['advice']}")
    bad = [d for d in recs if d["verdict_calc"] == "无法判定"]
    if bad:
        print(f"\n有 {len(bad)} 批查不了表（AQL、批量或检验水平有问题），先跑 check 改数据。")
    print("\n已生成：")
    print(f"  {xls}")
    print("    4 张表：判定明细、产品汇总、月度趋势、抽样调整")
    print(f"  {md}")
    print("    结论、按产品、按月、调整建议、口径，可直接贴进质量月报")
    return 0


# ---------- 检查 ----------

def audit(recs, kind):
    issues = []

    def add(lv, where, what, fix):
        issues.append((lv, where, what, fix))

    seen_batch = {}
    seen_req = {}
    for r in recs:
        who = f"{r['product']}" + (f" / {r['item']}" if r["item"] else "")
        where = f"第 {r['row']} 行 · {who}"
        if not r["item"] and kind == "req":
            add("✘", where, "检验项目空着", "填上检验项目（外观、尺寸、硬度、焊点…），一项一行")
        if not r["product"] or r["product"] == "（未填产品）":
            add("✘", where, "产品/物料空着", "填上产品名或物料名；同一产品写法要统一")
        if r["level"] and norm(r["level"]) not in LEVEL_OK:
            add("✘", where, f"检验水平写的是「{clip(r['level'], 10)}」",
                "本工具只内置一般检验水平 II；填 II，特殊水平要查标准原表")
        if r["aql"] is None:
            if sval(r["aql_raw"]).strip():
                add("✘", where, f"AQL 写的是「{clip(sval(r['aql_raw']), 10)}」，认不出",
                    "写成数字：0.65、1.0、1.5、2.5、4.0")
            else:
                add("✘", where, "AQL 空着", "填上 AQL，例如 2.5；不知道填多少的按检验规程来")
        elif not r["aql_ok"]:
            add("✘", where, f"AQL 写的是「{clip(sval(r['aql_raw']), 10)}」，认不出",
                "写成数字：0.65、1.0、1.5、2.5、4.0")
        elif aql_index(r["aql"]) is None:
            add("✘", where, f"AQL {fmt_aql(r['aql'])} 不在内置表里",
                "内置的只有 0.65、1.0、1.5、2.5、4.0；用别的 AQL 要查 GB/T 2828.1 原表")
        if r["lot"] is None:
            if sval(r["lot_raw"]).strip():
                add("✘", where, f"批量写的是「{clip(sval(r['lot_raw']), 10)}」，认不出",
                    "填送检的数量（整数），例如 1000；有小数点的按实际件数写")
            else:
                add("✘", where, "批量空着", "填本批送检数量")
        elif not r["lot_ok"]:
            add("✘", where, f"批量写的是「{clip(sval(r['lot_raw']), 10)}」，认不出", "填整数件数")
        elif r["lot"] <= 0:
            add("✘", where, f"批量 {num(r['lot'])} 不大于 0", "填实际送检件数，至少 1")
        elif r["lot"] < 2:
            add("⚠", where, "批量只有 1 件", "按全检处理，不抽样判定")

        if kind == "req":
            key = (norm(r["product"]), norm(r["item"]))
            if key in seen_req:
                prev = seen_req[key]
                if (prev["aql"] is not None and r["aql"] is not None
                        and abs(prev["aql"] - r["aql"]) > 1e-9):
                    add("⚠", where, f"同一产品+项目出现了两次，AQL 不同（{fmt_aql(prev['aql'])} 和 "
                                    f"{fmt_aql(r['aql'])}）", "同一个项目只能有一个 AQL，合并成一行")
            else:
                seen_req[key] = r
            continue

        # 检验结果表
        if r["batch"]:
            if r["batch"] in seen_batch:
                add("⚠", where, f"批次号「{r['batch']}」重复（第 {seen_batch[r['batch']]} 行也有）",
                    "一批一个批号；同一批分几次检验的，用 批号-1、批号-2 区分")
            else:
                seen_batch[r["batch"]] = r["row"]
        else:
            add("⚠", where, "批次号空着", "填上批号，判定和追溯都要用")
        p = None
        try:
            p = plan_of(r["lot"], r["aql"], r["level"])
        except PlanError:
            p = None
        if p is not None:
            if r["sample_n"] is not None and r["sample_n"] != p["n"]:
                add("⚠", where, f"样本量填的是 {num(r['sample_n'])}，按表应是 {p['n']}"
                                f"（字码 {p['letter']}，批量 {num(r['lot'])}，AQL {fmt_aql(r['aql'])}）",
                    "样本量按表改；改了批量或 AQL 要重新查表")
            if r["ac"] is not None and r["ac"] != p["ac"]:
                add("⚠", where, f"Ac 填的是 {num(r['ac'])}，按表应是 {p['ac']}", "Ac/Re 按表改")
            if r["re"] is not None and r["re"] != p["re"]:
                add("⚠", where, f"Re 填的是 {num(r['re'])}，按表应是 {p['re']}", "Ac/Re 按表改")
            if r["inspected"] is None:
                add("⚠", where, f"检验数空着（样本量应为 {p['n']}）", "填实际检验了多少件")
            elif r["inspected"] < 0:
                add("✘", where, f"检验数是 {num(r['inspected'])}", "检验数不能是负数")
            elif r["inspected"] != p["n"]:
                add("✘", where, f"检验数 {num(r['inspected'])} 不等于样本量 {p['n']}",
                    f"按样本量 {p['n']} 抽足；少抽的补抽再判定，多抽的按实际数量重新查表")
            if r["defects"] is None:
                add("⚠", where, "不合格数空着", "填本批检出的不合格品数，没有就填 0")
            elif r["defects"] < 0:
                add("✘", where, f"不合格数是 {num(r['defects'])}", "不合格数不能是负数")
            elif r["inspected"] is not None and r["defects"] > r["inspected"]:
                add("✘", where, f"不合格数 {num(r['defects'])} 大于检验数 {num(r['inspected'])}",
                    "是不是把缺陷总数写成了不合格品数？不合格数最多等于检验数")
            if r["verdict"] and r["defects"] is not None:
                want = verdict_of(r["defects"], p["re"])
                got = norm_verdict(r["verdict"])
                if got and got != want:
                    add("⚠", where, f"判定写的是「{clip(r['verdict'], 8)}」，按 Ac/Re 应是「{want}」"
                                    f"（不合格数 {num(r['defects'])}，Re {p['re']}）",
                        "以 Ac/Re 为准改判定；判定改了要通知生产")
    return issues


def cmd_check(a):
    f, sheet, cols, recs, kind = load_table(a)
    issues = audit(recs, kind)
    bad = [x for x in issues if x[0] == "✘"]
    warn = [x for x in issues if x[0] == "⚠"]
    print(f"质量检验数据检查：{f.name}（工作表「{sheet}」）　{len(recs)} 行　"
          f"表类型：{'检验结果表' if kind == 'result' else '检验要求表'}")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(FIELD_CN[k] for k in FIELD_ORDER if k in cols))
    for role in ("product", "lot"):
        if role not in cols:
            print(f"  ✘ 缺列：{FIELD_CN[role]}")
    if "aql" not in cols:
        print("  ✘ 缺列：AQL（没有 AQL 查不了表）")
    if kind == "result" and "inspected" not in cols:
        print("  ⚠ 缺列：检验数（判定和过程平均都靠它）")
    print()

    def dump(items_, tag, head):
        if not items_:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items_)}）")
        for i, (lv, where, what, fix) in enumerate(items_, 1):
            print(f"  {i}. {where}　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话样本量、Ac/Re 和判定都会错")
    if warn:
        print()
        dump(warn, "⚠", "留意：不影响查表，但影响判定和追溯")

    print(f"\n合计：{len(recs)} 行，✘ {len(bad)} 条，⚠ {len(warn)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 plan / judge；不然查出来的样本量和判定不可信。")
    else:
        print("✘ 没有。" + ("可以跑 judge 出判定结果和趋势。" if kind == "result"
                            else "可以跑 plan 出检验计划和抽样记录表。"))
    return 0


# ---------- 示例 ----------

REQ_ROWS = [
    # 产品, 项目, 水平, AQL, 批量, 备注
    ["铝合金支架", "外观", "II", 2.5, 1000, "核对用：表上应是 J / 80 / 5 / 6"],
    ["铝合金支架", "尺寸", "II", 1.0, 1000, ""],
    ["注塑外壳", "外观", "II", 4.0, 3200, ""],
    ["注塑外壳", "关键尺寸", "II", 1.5, 3200, ""],
    ["线路板", "焊点", "II", 0.65, 500, "AQL 0.65，批量 500 落在字码 H"],
    ["弹簧", "硬度", "II", 1.0, 120, "批量 120 落在字码 F"],
    ["说明书", "印刷", "II", 3.0, 800, "AQL 3.0 不在内置表里（示例问题 1）"],
    ["螺丝", "螺纹", "II", 2.5, 0, "批量 0（示例问题 2）"],
    ["包装箱", "外观", "III", 4.0, 500, "检验水平 III 不在内置范围（示例问题 3）"],
    ["包装箱", "尺寸", "II", 2.5, 600, "批量 600 落在字码 J，不是 H"],
]

RESULT_ROWS = [
    # 批次号, 检验日期偏移天, 产品, 项目, 批量, AQL, 检验数, 不合格数, 表里写的判定
    ["B-2608-001", -130, "铝合金支架", "外观", 1000, 2.5, 80, 3, "合格"],
    ["B-2608-002", -123, "铝合金支架", "尺寸", 1000, 1.0, 80, 1, "合格"],
    ["B-2608-003", -116, "注塑外壳", "外观", 3300, 4.0, 200, 10, "合格"],
    ["B-2608-004", -109, "线路板", "焊点", 500, 0.65, 50, 1, "不合格"],
    ["B-2609-001", -88, "铝合金支架", "外观", 1000, 2.5, 80, 6, "不合格"],
    ["B-2609-002", -81, "注塑外壳", "关键尺寸", 3300, 1.5, 200, 9, "不合格"],
    ["B-2609-003", -74, "包装箱", "尺寸", 600, 2.5, 80, 2, "合格"],
    ["B-2610-001", -63, "弹簧", "硬度", 120, 1.0, 18, 0, "合格"],      # 检验数≠样本量（32）
    ["B-2610-002", -53, "说明书", "印刷", 800, 1.5, 80, 4, "合格"],      # 判定与 Ac/Re 对不上
    ["B-2610-003", -46, "螺丝", "螺纹", 800, 2.5, 80, 90, ""],           # 不合格数>检验数
    ["B-2610-004", -39, "铝合金支架", "外观", 1000, 2.5, 80, 5, "合格"],
    ["B-2611-001", -32, "包装箱", "外观", 5000, 4.0, 200, 2, "合格"],
    ["B-2611-002", -25, "注塑外壳", "外观", 3300, 4.0, 200, 12, "合格"],
    ["B-2611-003", -18, "铝合金支架", "外观", 1000, 2.5, 80, 7, "不合格"],
    ["B-2611-004", -11, "铝合金支架", "外观", 1000, 2.5, 80, 1, "合格"],
    ["B-2611-005", -4, "线路板", "焊点", 500, 0.65, 50, 0, "合格"],
    ["B-2611-002", -3, "铝合金支架", "尺寸", 1000, 1.0, 80, 2, "合格"],  # 批号重复
]


def write_sample_xlsx(path, head, rows, date_col=None, widths=None, title_text=""):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    if title_text:
        ws["A1"] = title_text
        ws["A1"].font = Font(bold=True, size=12)
    hr = 2 if title_text else 1
    for j, h in enumerate(head, 1):
        c = ws.cell(hr, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, row in enumerate(rows, hr + 1):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if date_col is not None and j == date_col and isinstance(v, (date, datetime)):
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate(widths or [16] * len(head), 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = f"A{hr + 1}"
    wb.save(str(path))


def cmd_sample(a):
    from openpyxl import Workbook  # noqa: F401  确认 openpyxl 在
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    today = date.today()

    req = hk.new_path(out_dir / "检验要求.xlsx")
    write_sample_xlsx(
        req,
        ["产品/物料", "检验项目", "检验水平", "AQL", "批量", "备注"],
        REQ_ROWS, widths=[16, 14, 9, 8, 9, 42],
        title_text="示例检验要求表（产品和数字都是编的，只用来试 plan / check）")

    rows = []
    for b, off, p, it, lot, aql, n, d, v in RESULT_ROWS:
        rows.append([b, today + timedelta(days=off), p, it, lot, aql, n, d, v, ""])
    res = hk.new_path(out_dir / "检验结果.xlsx")
    write_sample_xlsx(
        res,
        ["批次号", "检验日期", "产品/物料", "检验项目", "批量", "AQL", "检验数", "不合格数", "判定", "备注"],
        rows, date_col=2, widths=[14, 12, 16, 14, 9, 7, 9, 10, 9, 24],
        title_text="示例检验结果表（数字是编的，故意留了 6 处问题，用来试 judge / check）")

    print(f"已存：{req}（{len(REQ_ROWS)} 个检验项目）")
    print(f"已存：{res}（{len(rows)} 批，日期排在过去 4 个月里）")
    print("\n检验要求表故意留了 3 处问题，用来试 check 能不能找出来：")
    print("  1. 说明书 / 印刷：AQL 写成 3.0，不在内置的 0.65/1.0/1.5/2.5/4.0 里")
    print("  2. 螺丝 / 螺纹：批量写成 0")
    print("  3. 包装箱 / 外观：检验水平写成 III，本工具只内置一般检验水平 II")
    print("检验结果表另外留了 3 处：")
    print("  4. B-2610-001 弹簧 / 硬度：检验数 18，样本量应是 32（字码 F 按箭头下移到 G）")
    print("  5. B-2610-003 螺丝 / 螺纹：不合格数 90 大于检验数 80")
    print("  6. B-2611-002 批号用了两次；说明书那批判定写「合格」，按 Ac/Re 应是不合格")
    print("另外铝合金支架 / 外观从第 5 批起已经触发「5 批里 2 批不合格」，judge 会标转加严。")
    print("\n核对用：批量 1000、AQL 2.5、水平 II → 字码 J、样本量 80、Ac 5 / Re 6；"
          "不合格数 6 判不合格。")
    print("\n接着跑：check 检验要求.xlsx　→　plan 检验要求.xlsx　→　judge 检验结果.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            can_write = "能读检验表、能写计划表和判定表"
        except Exception:  # noqa: BLE001
            can_write = "能 import，但写不了文件"
            ok = False
        print(f"openpyxl {openpyxl.__version__}：{can_write}")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import importlib
        m = importlib.import_module("hk_route")
        mod = Path(getattr(m, "__file__", ""))
        print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
        for fn in ("UserError", "new_path", "need_file", "run"):
            if not hasattr(m, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
        print(f"工程目录识别：{mod.parent.parent.name}（find / list 靠它找同目录的技能）")
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    print("查表数据是内置的，不联网、不用 Key、不上传检验数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺东西，先按上面的提示处理。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ip.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("plan", help="出检验计划和抽样记录表")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--lots", help="送检批次表（有的话按实际批次逐批查表）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("judge", help="读检验结果，按 Ac/Re 判定并出趋势")
    c.add_argument("file")
    c.add_argument("--sheet")
    c.add_argument("--req", help="检验要求表（结果表里没填批量或 AQL 时用来补）")
    c.add_argument("--out-dir")

    c = s.add_parser("check", help="查 AQL、批量、检验数、不合格数")
    c.add_argument("file")
    c.add_argument("--sheet")

    c = s.add_parser("sample", help="造示例检验要求表和检验结果表，故意留几处问题")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")

    return hk.run(p, {"plan": cmd_plan, "judge": cmd_judge, "check": cmd_check,
                      "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
