"""循环盘点计划：读物料台账（物料编码、名称、库存数量、单价、年用量），按年金额或年用量金额做 ABC 分级
（默认 A 70%、B 20%、C 10%），按级别定盘点频率（A 每月、B 每季、C 每年）和每次应盘数量，按起始和结束
日期生成年度循环盘点计划（哪天盘哪些物料，每天不超过 N 项），出《循环盘点计划.xlsx》；读盘点结果
（物料编码、账面数、实盘数、盘点人、日期），算差异数量、差异金额、差异率和按级别汇总，出
《盘点差异报告.xlsx》和《盘点调整单.xlsx》（盘盈盘亏，带审批栏）。全部在本机算，不联网、不调模型。"""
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

hk.ROOT = Path(__file__).resolve().parent.parent  # 开发态和打包后都指到技能目录

DISCLAIM = ("循环盘点的分级和频率只是排计划的依据，不是财务结论；差异原因、盘盈盘亏的账务处理"
            "（盘盈冲减管理费用、盘亏先记待处理财产损溢再按责任分摊）请按公司制度和会计准则走审批。"
            "调整单只是底稿，必须经仓库主管和财务签字后才入账。")

HEAD_FILL = "DCE6F1"
SUB_FILL = "EDF2F9"
WARN_FILL = "FFF2CC"
BAD_FILL = "F8CBAD"
OK_FILL = "E2EFDA"
GREY_FILL = "F2F2F2"

EXCEL_EPOCH = datetime(1899, 12, 30)
SERIAL_MIN, SERIAL_MAX = 20000, 90000
FW = str.maketrans("０１２３４５６７８９．／－：　，", "0123456789./-: ,")
WEEK = ("周一", "周二", "周三", "周四", "周五", "周六", "周日")

BASIS_CN = {"value": "库存金额（库存数量 × 单价）", "usage": "年用量金额（年用量 × 单价）"}
LEVEL_CN = {"A": "A 类", "B": "B 类", "C": "C 类"}

# ---------- 台账 / 盘点记录认哪些列 ----------

LEDGER_ORDER = ["code", "name", "qty", "price", "usage", "loc", "spec", "cat"]
LEDGER_ALIASES = {
    "code": ("物料编码", "物料编号", "料号", "物料号", "物料代码", "存货编码", "存货编号", "品号",
             "编码", "物料"),
    "name": ("物料名称", "名称", "品名", "存货名称", "物料描述", "描述", "品名规格"),
    "qty": ("库存数量", "库存", "结存数量", "现存数量", "在库数量", "库存量", "当前库存", "结存"),
    "price": ("单价", "单位成本", "成本单价", "标准单价", "单位价格", "价格", "不含税单价"),
    "usage": ("年用量", "年耗用量", "年消耗量", "年度用量", "年需求量", "年使用量", "耗用量", "年用量合计"),
    "loc": ("库位", "存放位置", "仓位", "货位", "仓库", "库房"),
    "spec": ("规格型号", "规格", "型号", "规格/型号"),
    "cat": ("物料类别", "类别", "分类", "物料组", "物料分类", "大类"),
}
LEDGER_CN = {"code": "物料编码", "name": "物料名称", "qty": "库存数量", "price": "单价",
             "usage": "年用量", "loc": "库位", "spec": "规格", "cat": "物料类别"}

REC_ORDER = ["code", "book", "actual", "who", "date", "note"]
REC_ALIASES = {
    "code": LEDGER_ALIASES["code"],
    "book": ("账面数", "账面数量", "账面库存", "账面", "账存数", "系统数量", "账面结存", "库存数量", "库存"),
    "actual": ("实盘数", "实盘数量", "实盘", "实存数", "实盘库存", "盘点数量", "盘点结果", "实际数量"),
    "who": ("盘点人", "盘点员", "盘点人员", "盘点负责人", "经办人", "盘点小组"),
    "date": ("盘点日期", "日期", "盘点时间", "盘存日期", "盘点日"),
    "note": ("备注", "差异原因", "说明", "情况说明", "原因"),
}
REC_CN = {"code": "物料编码", "book": "账面数", "actual": "实盘数", "who": "盘点人",
          "date": "盘点日期", "note": "备注"}

FREQ_WORDS = {"每周": 52, "每月": 12, "每季度": 4, "每季": 4, "每半年": 2, "每年": 1,
              "每两月": 6, "每两个月": 6, "每天": 250}


# ---------- 通用小工具 ----------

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


def norm(s):
    t = str(s or "").replace("\n", "").replace("\r", "")
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    return re.sub(r"[\s　]", "", t).lower().replace("*", "").replace("＊", "")


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = str(s)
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
    if x is None:
        return "—"
    return f"{x * 100:.{nd}f}%"


def weekday_cn(d):
    return WEEK[d.weekday()]


# ---------- 日期和数字 ----------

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


def parse_num(v):
    """返回 (数值, 是否认得出)。空着算认得出（值为 None）。"""
    if v is None:
        return None, True
    if isinstance(v, bool):
        return None, False
    if isinstance(v, (int, float)):
        return float(v), True
    s = str(v).strip().translate(FW)
    if not s:
        return None, True
    s = s.replace(",", "").replace(" ", "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    s = re.sub(r"[^\d.\-+]", "", s)
    if s in ("", "-", "+", ".", "-."):
        return None, False
    try:
        v2 = float(s)
    except ValueError:
        return None, False
    return (-v2 if neg else v2), True


def add_year(d):
    try:
        return d.replace(year=d.year + 1)
    except ValueError:            # 2 月 29 日
        return d.replace(year=d.year + 1, day=28)


def workdays(a, b):
    return [a + timedelta(days=i) for i in range((b - a).days + 1) if (a + timedelta(days=i)).weekday() < 5]


def date_list(ds):
    return "、".join(f"{d:%m-%d}" for d in ds)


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
        hit = detect_header(rows, LEDGER_ORDER, LEDGER_ALIASES, {"code"}) or \
            detect_header(rows, REC_ORDER, REC_ALIASES, {"code"})
        if hit and (best is None or len(hit[1]) > len(best[2])):
            best = (nm, rows, hit[1], hit[0])
    if best is None:
        wb.close()
        raise hk.UserError(f"{f.name} 里没认出表头。第一行至少要写「物料编码」和「物料名称」，"
                           f"再带上「库存数量」「单价」「年用量」；没有示例表可以先跑 sample 造一份。")
    wb.close()
    return best[1], best[0]


def match_headers(cells, order, aliases):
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


def detect_header(rows, order, aliases, keys):
    best = None
    for i, r in enumerate(rows[:15]):
        cols = match_headers(r, order, aliases)
        if len(cols) < 3 or not (set(cols) & keys):
            continue
        score = len(cols) + sum(2 for k in keys if k in cols)
        if best is None or score > best[0]:
            best = (score, cols, i)
    return (best[2], best[1]) if best else None


def cell(r, j):
    return r[j] if j is not None and j < len(r) else None


def load_table(f, sheet, order, aliases, keys):
    f = hk.need_file(f, ".xlsx", ".xlsm", ".csv")
    rows, sheetname = read_book(f, sheet)
    hit = detect_header(rows, order, aliases, keys)
    if not hit:
        raise hk.UserError(f"{f.name} 里没认出表头。第一行至少要写「物料编码」，"
                           f"再带上物料名称和数量、价格列；没有示例表可以先跑 sample。")
    hrow, cols = hit
    return f, sheetname, hrow, cols, rows


# ---------- 台账 ----------

def load_ledger(file, sheet, basis, cut):
    f, sheetname, hrow, cols, rows = load_table(file, sheet, LEDGER_ORDER, LEDGER_ALIASES, {"code"})
    miss = []
    if "name" not in cols:
        miss.append("「物料名称」列（表头写 物料名称 / 品名 / 名称）")
    if "qty" not in cols:
        miss.append("「库存数量」列（表头写 库存数量 / 库存 / 结存数量）")
    if "price" not in cols:
        miss.append("「单价」列（表头写 单价 / 单位成本 / 标准单价）")
    if miss:
        raise hk.UserError(f"{f.name} 没认出 " + "；".join(miss) + "。表头放在前几行、别合并单元格。")
    mats, bad = [], []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        code = sval(cell(r, cols["code"]))
        name = sval(cell(r, cols.get("name")))
        if not code and not name:
            continue
        if norm(code) in ("合计", "小计", "总计", "汇总") or norm(name) in ("合计", "小计", "总计", "汇总"):
            continue
        qty, okq = parse_num(cell(r, cols.get("qty")))
        price, okp = parse_num(cell(r, cols.get("price")))
        usage, oku = parse_num(cell(r, cols.get("usage"))) if "usage" in cols else (None, True)
        if not (okq and okp and oku):
            bad.append(i + 1)
        mats.append({
            "row": i + 1, "code": code, "name": name,
            "qty": qty, "price": price, "usage": usage,
            "loc": sval(cell(r, cols.get("loc"))), "spec": sval(cell(r, cols.get("spec"))),
            "cat": sval(cell(r, cols.get("cat"))),
        })
    if not mats:
        raise hk.UserError(f"{f.name} 里表头在第 {hrow + 1} 行，下面一个物料都没有。"
                           f"一行写一个物料；没有表先跑 sample。")
    classended = classify(mats, basis, cut)
    meta = {"file": f.name, "sheet": sheetname, "hrow": hrow, "cols": cols,
            "basis": basis, "cut": cut, "total": classended["total"],
            "fallback": classended["fallback"], "badnum": bad}
    return f, mats, meta


def classify(mats, basis, cut):
    total = 0.0
    fallback = False
    for m in mats:
        qty = m["qty"] or 0.0
        price = m["price"] or 0.0
        usage = m["usage"] or 0.0
        m["amt"] = (qty if basis == "value" else usage) * price
        total += max(m["amt"], 0.0)
    if total <= 0:
        fallback = True
        for m in mats:
            m["amt"] = max(m["qty"] or 0.0, 0.0)
            total += m["amt"]
        if total <= 0:
            for m in mats:
                m["amt"] = 1.0
            total = float(len(mats))
    order = sorted(mats, key=lambda m: (-max(m["amt"], 0.0), m["code"]))
    cum = 0.0
    for m in order:
        cum += max(m["amt"], 0.0)
        share = cum / total * 100
        m["share"] = share
        m["cls"] = "A" if share <= cut[0] else ("B" if share <= cut[1] else "C")
    return {"total": total, "fallback": fallback}


# ---------- 盘点记录 ----------

def load_records(file, sheet, ledger_map):
    f, sheetname, hrow, cols, rows = load_table(file, sheet, REC_ORDER, REC_ALIASES, {"code", "actual"})
    miss = [REC_CN[k] for k in ("book", "actual") if k not in cols]
    if miss:
        raise hk.UserError(f"{f.name} 没认出 " + "、".join(miss) + "。表头写「账面数」「实盘数」，"
                           f"再带上「盘点人」「盘点日期」；没有示例表先跑 sample。")
    recs, unmatched = [], []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        code = sval(cell(r, cols["code"]))
        book = parse_num(cell(r, cols["book"]))[0]
        actual = parse_num(cell(r, cols["actual"]))[0]
        if not code and book is None and actual is None:
            continue
        if norm(code) in ("合计", "小计", "总计", "汇总"):
            continue
        d = parse_date(cell(r, cols.get("date")))
        rec = {"row": i + 1, "code": code, "book": book, "actual": actual,
               "who": sval(cell(r, cols.get("who"))), "date": d,
               "note": sval(cell(r, cols.get("note")))}
        m = ledger_map.get(norm(code))
        if m is None:
            unmatched.append(rec)
            rec["diff"] = rec["amount"] = None
            rec["price"] = None
            recs.append(rec)
            continue
        rec["name"] = m["name"]
        rec["cls"] = m.get("cls", "")
        rec["price"] = m["price"]
        rec["qty"] = m["qty"]
        rec["loc"] = m.get("loc", "")
        if book is not None and actual is not None:
            rec["diff"] = actual - book
            rec["rate"] = (rec["diff"] / book) if book else None
            rec["amount"] = rec["diff"] * (m["price"] or 0.0)
        else:
            rec["diff"] = rec["amount"] = rec["rate"] = None
        recs.append(rec)
    if not recs:
        raise hk.UserError(f"{f.name} 里表头在第 {hrow + 1} 行，下面一条盘点记录都没有。")
    return f, sheetname, hrow, cols, recs, unmatched


# ---------- 频率、计划 ----------

def parse_freq(text):
    out = {"A": 12, "B": 4, "C": 1}
    if not text:
        return out
    for part in re.split(r"[,，;；\s]+", str(text).strip()):
        if not part:
            continue
        m = re.fullmatch(r"([ABCabc])\s*[=:：]\s*(.+)", part)
        if not m:
            raise hk.UserError(f"--freq 要写成 A=12,B=4,C=1（一年盘几次）或 A=每月,B=每季,C=每年；"
                               f"认不出「{part}」")
        k, v = m.group(1).upper(), m.group(2).strip()
        if v in FREQ_WORDS:
            n = FREQ_WORDS[v]
        else:
            try:
                n = int(float(v))
            except ValueError:
                raise hk.UserError(f"--freq 里 {k} 的次数认不出：{v}。写 1–52 的整数，"
                                   f"或者写 每月 / 每季 / 每半年 / 每年")
        if not 1 <= n <= 52:
            raise hk.UserError(f"--freq 里 {k}={n}，一年盘 1–52 次比较合理")
        out[k] = n
    return out


def parse_abc(text):
    if not text:
        return (70.0, 90.0)
    parts = re.split(r"[,，/\s]+", str(text).strip())
    parts = [p for p in parts if p]
    try:
        a = float(parts[0])
        b = float(parts[1]) if len(parts) > 1 else 20.0
    except (ValueError, IndexError):
        raise hk.UserError("--abc 要写成 70,20（A 占 70%、B 占 20%、其余 C）")
    if not (0 < a < 100 and 0 < b < 100 and a + b <= 100):
        raise hk.UserError(f"--abc 的占比不对：{a},{b}。两个数都要大于 0，加起来不超过 100")
    return (a, a + b)


def freq_str(n):
    return {1: "每年", 2: "每半年", 4: "每季", 6: "每两月", 12: "每月", 52: "每周"}.get(n, f"每年 {n} 次")


def build_plan(mats, a, b, freqs, per_day):
    days = workdays(a, b)
    if not days:
        raise hk.UserError(f"{a:%Y-%m-%d} 到 {b:%Y-%m-%d} 之间没有工作日，换个起止日期")
    span = (b - a).days + 1
    cap = {d: 0 for d in days}
    tasks, overflow = [], 0

    groups = []
    for cls in "ABC":
        items = [m for m in mats if m["cls"] == cls]
        if not items:
            continue
        f = freqs[cls]
        items = sorted(items, key=lambda m: (-m["amt"], m["code"]))
        for k in range(f):
            ws = a + timedelta(days=span * k // f)
            we = a + timedelta(days=span * (k + 1) // f - 1)
            win = [d for d in days if ws <= d <= we]
            if not win:
                later = [d for d in days if d >= ws]
                win = later[:1] or [days[-1]]
            groups.append((win[0], cls, k, f, win, items))
    groups.sort(key=lambda g: (g[0], "ABC".index(g[1]), g[2]))

    for _, cls, k, f, win, items in groups:
        n = len(items)
        for j, m in enumerate(items):
            di = min(len(win) - 1, j * len(win) // n) if n else 0
            placed = None
            for cand in win[di:] + [d for d in days if d > win[-1]]:
                if cap.get(cand, 0) < per_day:
                    placed = cand
                    break
            if placed is None:
                placed = win[-1]
                overflow += 1
            cap[placed] += 1
            tasks.append({"date": placed, "mat": m, "k": k + 1, "f": f, "cls": cls})
    tasks.sort(key=lambda t: (t["date"], "ABC".index(t["cls"]), t["mat"]["code"]))
    return tasks, days, overflow


# ---------- 汇总 ----------

def pct(x, base):
    return (x / base) if base else None


def rec_stats(recs):
    have = [r for r in recs if r["diff"] is not None]
    diffs = [r for r in have if abs(r["diff"]) > 1e-9]
    gain = sum(r["amount"] for r in diffs if r["amount"] and r["amount"] > 0)
    loss = -sum(r["amount"] for r in diffs if r["amount"] and r["amount"] < 0)
    book_amt = sum((r["book"] or 0) * (r["price"] or 0) for r in have)
    return {"n": len(have), "ndiff": len(diffs), "ngain": sum(1 for r in diffs if r["diff"] > 0),
            "nloss": sum(1 for r in diffs if r["diff"] < 0), "gain": gain, "loss": loss,
            "net": gain - loss, "book_amt": book_amt,
            "diff_rate": (gain + loss) / book_amt if book_amt else None,
            "item_rate": len(diffs) / len(have) if have else None}


def by_class(recs):
    out = []
    for cls in "ABC":
        rs = [r for r in recs if r.get("cls") == cls and r["diff"] is not None]
        if not rs:
            continue
        s = rec_stats(rs)
        out.append({"cls": cls, **s})
    return out


# ---------- Excel 小工具 ----------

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
    ws.row_dimensions[row].height = 30


def title(ws, text, span=8, size=14):
    from openpyxl.styles import Font
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=size)
    if span > 1:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
    ws.row_dimensions[1].height = 26


def note(ws, row, text, span=10):
    from openpyxl.styles import Font
    ws.cell(row, 1, text).font = Font(size=10, color="555555")
    if span > 1:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)


def fill_cell(c, color, bold=False):
    from openpyxl.styles import Font, PatternFill
    c.fill = PatternFill("solid", fgColor=color)
    if bold:
        c.font = Font(bold=True)


# ---------- 计划 Excel ----------

def plan_xlsx(out, mats, tasks, days, a, b, meta, freqs, per_day, overflow):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, Side

    thin = Side(style="thin", color="B4B4B4")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    wb = Workbook()

    # 按日期
    ws = wb.active
    ws.title = "按日期"
    title(ws, "年度循环盘点计划·按日期", 8)
    note(ws, 2, f"来源：{meta['file']}（工作表「{meta['sheet']}」）　期间：{a:%Y-%m-%d} ~ {b:%Y-%m-%d}　"
                f"分级依据：{BASIS_CN[meta['basis']]}　A {freq_str(freqs['A'])} / B {freq_str(freqs['B'])} / "
                f"C {freq_str(freqs['C'])}　每天最多 {per_day} 项", 8)
    head = ["日期", "星期", "项数", "级别分布", "物料编码", "物料名称", "库位", "盘点人"]
    sheet_head(ws, head, [12, 8, 7, 14, 34, 34, 10, 10], row=4)
    r = 5
    byday = {}
    for t in tasks:
        byday.setdefault(t["date"], []).append(t)
    for d in sorted(byday):
        ts = byday[d]
        cnt = {c: sum(1 for t in ts if t["cls"] == c) for c in "ABC"}
        vals = [d, weekday_cn(d), len(ts),
                " ".join(f"{c}{cnt[c]}" for c in "ABC" if cnt[c]),
                "、".join(t["mat"]["code"] for t in ts),
                "、".join(t["mat"]["name"] for t in ts),
                "、".join(dict.fromkeys(t["mat"]["loc"] for t in ts if t["mat"]["loc"])),
                ""]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            c.alignment = Alignment(vertical="center", wrap_text=j in (4, 5, 6, 7))
            if j == 1:
                c.number_format = "yyyy-mm-dd"
            if j == 2:
                c.alignment = Alignment(horizontal="center", vertical="center")
        r += 1
    ws.freeze_panes = "A5"

    # 按物料
    ws = wb.create_sheet("按物料")
    title(ws, "年度循环盘点计划·按物料", 13)
    note(ws, 2, f"按{BASIS_CN[meta['basis']]}从高到低分级，A 类约占 70%、B 类约 20%、C 类约 10%；"
                f"「盘点日期」是全年每次盘点的建议日期", 13)
    head = ["物料编码", "物料名称", "级别", "数量（分级依据）" if meta["fallback"] else "年金额（元）",
            "占全部", "库存数量", "单价", "年用量",
            "盘点频率", "全年次数", "每次应盘数量", "盘点日期", "库位"]
    sheet_head(ws, head, [13, 30, 6, 14, 9, 11, 9, 11, 10, 9, 12, 46, 10], row=4)
    r = 5
    bymat = {}
    for t in tasks:
        bymat.setdefault(t["mat"]["code"], []).append(t["date"])
    for m in sorted(mats, key=lambda x: ("ABC".index(x["cls"]), -x["amt"], x["code"])):
        dl = sorted(bymat.get(m["code"], []))
        vals = [m["code"], m["name"], m["cls"], round(m["amt"], 2), m["share"] / 100,
                m["qty"], m["price"], m["usage"], freq_str(freqs[m["cls"]]), len(dl),
                m["qty"], "、".join(f"{d:%m-%d}" for d in dl), m["loc"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j in (4, 6, 7, 8, 11):
                c.number_format = "#,##0.00"
                c.alignment = Alignment(horizontal="right")
            elif j == 5:
                c.number_format = "0.0%"
                c.alignment = Alignment(horizontal="right")
            elif j in (3, 10):
                c.alignment = Alignment(horizontal="center")
            elif j == 12:
                c.alignment = Alignment(vertical="center", wrap_text=True)
        if m["cls"] == "A":
            fill_cell(ws.cell(r, 3), "FCE4D6")
        elif m["cls"] == "B":
            fill_cell(ws.cell(r, 3), "FFF2CC")
        else:
            fill_cell(ws.cell(r, 3), "E2EFDA")
        r += 1

    # 按级别
    ws = wb.create_sheet("按级别")
    title(ws, "年度循环盘点计划·按级别", 8)
    note(ws, 2, "A 类金额高，盘得勤、每次少盘几项；C 类金额低，一年盘一次即可", 8)
    head = ["级别", "说明", "物料数", "物料占比", "数量（分级依据）" if meta["fallback"] else "年金额（元）",
            "金额占比", "每年次数", "全年项次"]
    sheet_head(ws, head, [8, 34, 9, 10, 15, 10, 10, 10], row=4)
    r = 5
    desc = {"A": "重点物料，每月盘一次（金额约占 70%）", "B": "次要物料，每季盘一次（金额约占 20%）",
            "C": "一般物料，每年盘一次（金额约占 10%）"}
    total_amt = sum(max(m["amt"], 0) for m in mats)
    for cls in "ABC":
        items = [m for m in mats if m["cls"] == cls]
        if not items:
            continue
        amt = sum(max(m["amt"], 0) for m in items)
        nt = sum(1 for t in tasks if t["cls"] == cls)
        vals = [cls, desc[cls], len(items), len(items) / len(mats), round(amt, 2),
                (amt / total_amt if total_amt else None), freqs[cls], nt]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j == 4 or j == 6:
                c.number_format = "0.0%"
                c.alignment = Alignment(horizontal="right")
            if j == 5:
                c.number_format = "#,##0.00"
                c.alignment = Alignment(horizontal="right")
            if j in (3, 7, 8):
                c.alignment = Alignment(horizontal="center")
        r += 1
    r += 1
    ws.cell(r, 1, f"合计：{len(mats)} 个物料，全年 {len(tasks)} 个盘点项次，"
                  f"覆盖 {len(days)} 个工作日中的 {len(byday)} 天。").font = Font(bold=True)
    if overflow:
        r += 1
        ws.cell(r, 1, f"注意：有 {overflow} 项排不进每天 {per_day} 项的上限，已压在当天，"
                      f"建议把 --per-day 调大或者把期间拉长。").font = Font(color="C00000")

    wb.save(str(out))
    return byday


# ---------- 差异报告 / 调整单 ----------

def diff_xlsx(out, recs, unmatched, meta, a, b):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, Side

    thin = Side(style="thin", color="B4B4B4")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    st = rec_stats(recs)
    cls_rows = by_class(recs)
    wb = Workbook()

    ws = wb.active
    ws.title = "汇总"
    title(ws, "盘点差异报告·汇总", 8)
    note(ws, 2, f"台账：{meta['file']}　盘点记录：{meta['recfile']}　分级：{BASIS_CN[meta['basis']]}", 8)
    lines = [
        ("盘点项数", st["n"]),
        ("有差异项数", st["ndiff"]),
        ("差异项率", fmt_pct(st["item_rate"])),
        ("盘盈金额（元）", round(st["gain"], 2)),
        ("盘亏金额（元）", round(st["loss"], 2)),
        ("净差异（元）", round(st["net"], 2)),
        ("账面金额（元）", round(st["book_amt"], 2)),
        ("金额差异率（|差异| / 账面）", fmt_pct(st["diff_rate"])),
        ("台账没有的编码", len(unmatched)),
    ]
    r = 4
    for i, (k, v) in enumerate(lines):
        rr = r + i // 4
        cc = 1 + (i % 4) * 2
        ws.cell(rr, cc, k).font = Font(bold=True)
        ws.cell(rr, cc + 1, v)
    r = r + (len(lines) + 3) // 4 + 2

    ws.cell(r, 1, "按级别").font = Font(bold=True, size=12)
    r += 1
    head = ["级别", "盘点项数", "有差异项", "盘盈金额（元）", "盘亏金额（元）", "净差异（元）", "金额差异率"]
    sheet_head(ws, head, [8, 10, 10, 14, 14, 14, 12], row=r)
    r += 1
    for e in cls_rows:
        vals = [e["cls"], e["n"], e["ndiff"], round(e["gain"], 2), round(e["loss"], 2),
                round(e["net"], 2), fmt_pct(e["diff_rate"])]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
        r += 1
    vals = ["合计", st["n"], st["ndiff"], round(st["gain"], 2), round(st["loss"], 2),
            round(st["net"], 2), fmt_pct(st["diff_rate"])]
    for j, v in enumerate(vals, 1):
        c = ws.cell(r, j, v)
        c.border = border
        c.font = Font(bold=True)
    r += 2
    ws.cell(r, 1, "说明：差异数量 = 实盘数 − 账面数，正数是盘盈、负数是盘亏；"
                  "差异金额 = 差异数量 × 台账单价；金额差异率 = 盘盈盘亏绝对值合计 ÷ 账面金额。").font = \
        Font(size=10, color="555555")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)

    # 差异明细
    ws = wb.create_sheet("差异明细")
    title(ws, "盘点差异明细", 12)
    head = ["物料编码", "物料名称", "级别", "账面数量", "实盘数量", "差异数量", "单价", "数量差异率",
            "差异金额", "差异方向", "盘点人", "盘点日期", "备注"]
    sheet_head(ws, head, [13, 28, 6, 11, 11, 11, 9, 11, 12, 9, 10, 12, 22], row=3)
    r = 4
    for x in recs:
        if x["diff"] is None:
            continue
        vals = [x["code"], x.get("name", ""), x.get("cls", ""), x["book"], x["actual"], x["diff"],
                x.get("price"), x.get("rate"), round(x["amount"], 2) if x["amount"] is not None else None,
                ("盘盈" if x["diff"] > 1e-9 else ("盘亏" if x["diff"] < -1e-9 else "无差异")),
                x["who"], x["date"], x["note"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j == 12:
                c.number_format = "yyyy-mm-dd"
            if j in (4, 5, 6, 7):
                c.number_format = "#,##0.##"
            if j == 8:
                c.number_format = "0.00%"
            if j == 9:
                c.number_format = "#,##0.00"
            if j in (3, 10):
                c.alignment = Alignment(horizontal="center")
        if abs(x["diff"]) > 1e-9:
            fill_cell(ws.cell(r, 9), BAD_FILL if x["diff"] < 0 else WARN_FILL)
        r += 1
    ws.freeze_panes = "A4"

    # 差异物料（按金额排）
    ws = wb.create_sheet("差异物料")
    title(ws, "有差异的物料（按差异金额绝对值排）", 10)
    head = ["物料编码", "物料名称", "级别", "差异数量", "单价", "差异金额", "方向", "占差异总额", "盘点人", "日期"]
    sheet_head(ws, head, [13, 28, 6, 11, 9, 12, 8, 11, 10, 12], row=3)
    diffs = [x for x in recs if x["diff"] and abs(x["diff"]) > 1e-9]
    diffs.sort(key=lambda x: -abs(x["amount"] or 0))
    total_abs = sum(abs(x["amount"] or 0) for x in diffs)
    r = 4
    for x in diffs:
        vals = [x["code"], x.get("name", ""), x.get("cls", ""), x["diff"], x.get("price"),
                round(x["amount"], 2), "盘盈" if x["diff"] > 0 else "盘亏",
                abs(x["amount"] or 0) / total_abs if total_abs else None, x["who"], x["date"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j == 10:
                c.number_format = "yyyy-mm-dd"
            if j in (4, 5):
                c.number_format = "#,##0.##"
            if j == 6:
                c.number_format = "#,##0.00"
            if j == 8:
                c.number_format = "0.0%"
        r += 1

    # 未匹配
    ws = wb.create_sheet("未匹配")
    title(ws, "台账里找不到的编码", 7)
    note(ws, 2, "这些记录没算进差异：编码写错、或者物料还没进台账。先核对编码再重跑", 7)
    head = ["物料编码（记录里）", "账面数", "实盘数", "盘点人", "盘点日期", "备注", "怎么处理"]
    sheet_head(ws, head, [18, 11, 11, 10, 12, 24, 30], row=4)
    r = 5
    for x in unmatched:
        vals = [x["code"], x["book"], x["actual"], x["who"], x["date"], x["note"],
                "核对编码；确认是新物料就补进台账"]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j == 5:
                c.number_format = "yyyy-mm-dd"
        r += 1
    wb.save(str(out))
    return st


def adjust_xlsx(out, recs, meta, today):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, Side

    thin = Side(style="thin", color="808080")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    wb = Workbook()
    ws = wb.active
    ws.title = "盘点调整单"
    title(ws, "库存盘点调整单（盘盈 / 盘亏）", 16, size=16)
    ws["A3"] = "单据编号："
    ws["B3"] = f"PD-{today:%Y%m%d}"
    ws["E3"] = "编制日期："
    ws["F3"] = today
    ws["F3"].number_format = "yyyy-mm-dd"
    ws["I3"] = "台账来源："
    ws["J3"] = f"{meta['file']}　盘点记录：{meta['recfile']}"
    note(ws, 4, "盘盈：借记原材料/库存商品，贷记待处理财产损溢，批准后冲减管理费用；"
                "盘亏：先记待处理财产损溢，查明原因后按责任人或保险赔款分别转出，"
                "非正常损失还需转出进项税额。本单只是底稿，以财务审批意见为准。", 16)

    head = ["序号", "物料编码", "物料名称", "规格/库位", "账面数量", "实盘数量", "差异数量", "单价",
            "盘盈金额", "盘亏金额", "差异原因", "盘点人", "盘点日期", "复核人", "仓库主管",
            "财务审核", "审批意见", "审批日期"]
    sheet_head(ws, head, [6, 13, 26, 16, 11, 11, 11, 9, 12, 12, 24, 10, 12, 10, 10, 10, 18, 12], row=6)
    r = 7
    n = 0
    for x in recs:
        if not x["diff"] or abs(x["diff"]) <= 1e-9:
            continue
        n += 1
        vals = [n, x["code"], x.get("name", ""), " ".join(v for v in (x.get("spec", ""), x.get("loc", "")) if v),
                x["book"], x["actual"], x["diff"], x.get("price"),
                round(x["amount"], 2) if x["amount"] > 0 else None,
                round(-x["amount"], 2) if x["amount"] < 0 else None,
                x["note"] or "待查明", x["who"], x["date"], "", "", "", "", ""]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j == 13:
                c.number_format = "yyyy-mm-dd"
            if j in (5, 6, 7):
                c.number_format = "#,##0.##"
            if j in (8, 9, 10):
                c.number_format = "#,##0.00"
            c.alignment = Alignment(vertical="center", wrap_text=j in (3, 4, 11, 17))
        r += 1
    if n == 0:
        ws.cell(7, 1, "这次盘点没有盘盈盘亏，不需要调整。")
        ws.merge_cells(start_row=7, start_column=1, end_row=7, end_column=16)
        r = 8
    # 签字栏
    r += 1
    ws.cell(r, 1, "制单：").font = Font(bold=True)
    ws.cell(r, 3, "")
    ws.cell(r, 5, "复核：").font = Font(bold=True)
    ws.cell(r, 8, "仓库主管：").font = Font(bold=True)
    ws.cell(r, 11, "财务审核：").font = Font(bold=True)
    ws.cell(r, 14, "审批：").font = Font(bold=True)
    r += 2
    ws.cell(r, 1, f"共 {n} 项调整；盘盈 "
                  f"{num(sum(x['amount'] for x in recs if x['diff'] and x['diff'] > 0))} 元，盘亏 "
                  f"{num(-sum(x['amount'] for x in recs if x['diff'] and x['diff'] < 0))} 元。").font = \
        Font(bold=True)
    ws.freeze_panes = "A7"
    wb.save(str(out))
    return n


# ---------- 命令 ----------

def cmd_plan(a):
    cut = parse_abc(a.abc)
    freqs = parse_freq(a.freq)
    if a.per_day < 1:
        raise hk.UserError("--per-day 至少是 1（每天盘 1 项）")
    start = parse_date(a.start) if a.start else date.today()
    if not start:
        raise hk.UserError("--start 要写成 2027-01-01 这样")
    end = parse_date(a.end) if a.end else add_year(start) - timedelta(days=1)
    if not end:
        raise hk.UserError("--end 要写成 2027-12-31 这样")
    if end <= start:
        raise hk.UserError(f"结束日期 {end:%Y-%m-%d} 必须晚于起始日期 {start:%Y-%m-%d}")
    if (end - start).days > 1100:
        raise hk.UserError("起止日期跨度超过 3 年，年度计划请控制在一年左右")

    f, mats, meta = load_ledger(a.file, a.sheet, a.basis, cut)
    if meta["badnum"]:
        print(f"⚠ 有 {len(meta['badnum'])} 行的数量或单价认不出（第 " +
              "、".join(str(x) for x in meta["badnum"][:8]) + " 行），这些按 0 参与分级。先跑 check 看看。")
    if meta["fallback"]:
        print("⚠ 所有物料的金额都是 0，没法按金额分级，这次改按库存数量分级。补上单价再跑更准。")

    tasks, days, overflow = build_plan(mats, start, end, freqs, a.per_day)
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out = hk.new_path(outdir / "循环盘点计划.xlsx")
    byday = plan_xlsx(out, mats, tasks, days, start, end, meta, freqs, a.per_day, overflow)

    cnt = {c: sum(1 for m in mats if m["cls"] == c) for c in "ABC"}
    amt = {c: sum(max(m["amt"], 0) for m in mats if m["cls"] == c) for c in "ABC"}
    total = sum(amt.values()) or 1.0
    if meta["fallback"]:
        print(f"读表：{f.name}（工作表「{meta['sheet']}」）　物料 {len(mats)} 个　"
              f"单价都是 0，改按库存数量分级，数量合计 {num(total, 0)}")
    else:
        print(f"读表：{f.name}（工作表「{meta['sheet']}」）　物料 {len(mats)} 个　"
              f"年金额合计 {num(total, 0)} 元（{BASIS_CN[a.basis]}）")
    print(f"分级：A {cnt['A']} 个（{fmt_pct(amt['A'] / total)}）　B {cnt['B']} 个（{fmt_pct(amt['B'] / total)}）　"
          f"C {cnt['C']} 个（{fmt_pct(amt['C'] / total)}）")
    print(f"频率：A 每年 {freqs['A']} 次（{freq_str(freqs['A'])}）　B 每年 {freqs['B']} 次（{freq_str(freqs['B'])}）　"
          f"C 每年 {freqs['C']} 次（{freq_str(freqs['C'])}）")
    print(f"期间：{start:%Y-%m-%d} 至 {end:%Y-%m-%d}，工作日 {len(days)} 天")
    print(f"计划：全年 {len(tasks)} 个盘点项次，排在 {len(byday)} 天，每天最多 {a.per_day} 项")
    if overflow:
        print(f"⚠ 有 {overflow} 项超过每天 {a.per_day} 项的上限，已压在当天；把 --per-day 调大或期间拉长就好")
    print(f"\n已存：{out}")
    print("按日期：哪天盘哪些物料；按物料：每个物料的级别、频率、全年盘点日；按级别：A/B/C 汇总")
    print("接着跑：record 台账.xlsx 盘点记录.xlsx，出差异报告和调整单")
    return 0


def cmd_record(a):
    cut = parse_abc(a.abc)
    f, mats, meta = load_ledger(a.file, a.sheet, a.basis, cut)
    lmap = {norm(m["code"]): m for m in mats if m["code"]}
    rf, rsheet, rhrow, rcols, recs, unmatched = load_records(a.records, a.rec_sheet, lmap)
    meta["recfile"] = f"{rf.name}（工作表「{rsheet}」）"
    today = date.today()
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()

    rep = hk.new_path(outdir / "盘点差异报告.xlsx")
    st = diff_xlsx(rep, recs, unmatched, meta, None, None)
    adj = hk.new_path(outdir / "盘点调整单.xlsx")
    n_adj = adjust_xlsx(adj, [dict(x, spec=lmap.get(norm(x["code"]), {}).get("spec", ""),
                                  loc=lmap.get(norm(x["code"]), {}).get("loc", "")) for x in recs],
                        meta, today)

    print(f"读表：台账 {f.name}（{len(mats)} 个物料）　盘点记录 {rf.name}（{len(recs)} 条）")
    print(f"盘点 {st['n']} 项：有差异 {st['ndiff']} 项（盘盈 {st['ngain']} 项、盘亏 {st['nloss']} 项），"
          f"差异项率 {fmt_pct(st['item_rate'])}，金额差异率 {fmt_pct(st['diff_rate'])}")
    print(f"金额：盘盈 {num(st['gain'])} 元　盘亏 {num(st['loss'])} 元　净差异 {num(st['net'])} 元")
    print()
    rows = [[e["cls"], e["n"], e["ndiff"], num(e["gain"]), num(e["loss"]), num(e["net"]),
             fmt_pct(e["diff_rate"])] for e in by_class(recs)]
    print_table(["级别", "项数", "有差异", "盘盈(元)", "盘亏(元)", "净差异", "金额差异率"], rows)
    if unmatched:
        print(f"\n⚠ 有 {len(unmatched)} 条记录的编码在台账里没有：" +
              "、".join(dict.fromkeys(x["code"] or "（空）" for x in unmatched)))
        print("  这些没算进差异，核对编码后再跑；明细见《盘点差异报告.xlsx》的「未匹配」页。")
    print(f"\n已存：{rep}")
    if n_adj:
        print(f"已存：{adj}（{n_adj} 项盘盈盘亏，带复核、仓库主管、财务审核和审批栏）")
    else:
        print(f"已存：{adj}（这次没有盘盈盘亏，调整单是空的）")
    print("调整单打印出来签字后才好入账；差异原因空着的，先让盘点人补上。")
    return 0


def cmd_check(a):
    issues = []

    def add(kind, level, where, msg):
        issues.append({"kind": kind, "level": level, "where": where, "msg": msg})

    f, sheetname, hrow, cols, rows = load_table(a.file, a.sheet, LEDGER_ORDER, LEDGER_ALIASES, {"code"})
    print(f"检查：{f.name}（工作表「{sheetname}」，表头第 {hrow + 1} 行）")
    print("认出：" + "、".join(LEDGER_CN[k] for k in LEDGER_ORDER if k in cols))
    miss = [LEDGER_CN[k] for k in ("name", "qty", "price") if k not in cols]
    if miss:
        print("⚠ 缺列：" + "、".join(miss) + "，这几项查不了")

    mats, seen, total = [], {}, 0
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        code = sval(cell(r, cols["code"]))
        name = sval(cell(r, cols.get("name")))
        if not code and not name:
            continue
        total += 1
        where = f"第 {i + 1} 行"
        if not code:
            add("nocode", "✘", where, f"编码空着（{name or '连名称也没有'}）：一行一个物料，编码必填")
        else:
            k = norm(code)
            if k in seen:
                add("dupcode", "✘", where, f"编码重复：{code} 和第 {seen[k]} 行是同一个编码，"
                                          f"同名物料只留一行，或者区分规格后给不同编码")
            else:
                seen[k] = i + 1
        if not name:
            add("noname", "⚠", where, f"{code or '（无编码）'} 没写物料名称")
        qty, okq = parse_num(cell(r, cols.get("qty")))
        price, okp = parse_num(cell(r, cols.get("price")))
        usage, oku = parse_num(cell(r, cols.get("usage"))) if "usage" in cols else (None, True)
        if not okq:
            add("badnum", "✘", where, f"{code or '（无编码）'} 的库存数量认不出"
                                      f"（{sval(cell(r, cols.get('qty')))}）：改成数字，别写「约 100」")
        elif qty is not None and qty < 0:
            add("neg", "✘", where, f"{code or '（无编码）'} 的库存数量是负数（{num(qty)}）："
                                   f"负数库存要么是还没入库就出库，要么是录错了")
        if not okp:
            add("badnum", "✘", where, f"{code or '（无编码）'} 的单价认不出"
                                      f"（{sval(cell(r, cols.get('price')))}）：改成数字")
        elif price is not None and price < 0:
            add("neg", "✘", where, f"{code or '（无编码）'} 的单价是负数（{num(price)}）："
                                   f"单价不能为负，退回、红字要单独处理")
        elif price in (None, 0):
            add("noprice", "⚠", where, f"{code or '（无编码）'} 单价空着或 0：算不了金额，ABC 分级会偏")
        if "usage" in cols:
            if not oku:
                add("badnum", "✘", where, f"{code or '（无编码）'} 的年用量认不出")
            elif usage is not None and usage == 0:
                add("zero_usage", "✘", where, f"{code or '（无编码）'} 的年用量是 0："
                                              f"一年不用一次的东西要么清掉，要么补上真实用量")
            elif usage is None:
                add("nousage", "⚠", where, f"{code or '（无编码）'} 年用量空着：按库存金额分级可以，"
                                          f"按年用量金额分级会算成 0")
        mats.append({"row": i + 1, "code": code, "name": name, "qty": qty, "price": price, "usage": usage})
    if not mats:
        raise hk.UserError(f"{f.name} 里没读到物料行；表头在第 {hrow + 1} 行，下面要一行一个物料。")

    lmap = {norm(m["code"]): m for m in mats if m["code"]}
    print(f"台账：{len(mats)} 行物料，年金额 {num(sum((m['qty'] or 0) * (m['price'] or 0) for m in mats), 0)} 元"
          f"（按库存金额）")

    rfile = getattr(a, "records", None)
    nrec = 0
    if rfile:
        rf, rsheet, rhrow, rcols, recs, unmatched = load_records(rfile, a.rec_sheet, lmap)
        nrec = len(recs)
        print(f"\n盘点记录：{rf.name}（工作表「{rsheet}」，表头第 {rhrow + 1} 行，{len(recs)} 条）")
        print("认出：" + "、".join(REC_CN[k] for k in REC_ORDER if k in rcols))
        for x in recs:
            where = f"第 {x['row']} 行"
            if norm(x["code"]) not in lmap:
                add("rec_code", "✘", where, f"记录里的编码「{x['code'] or '（空）'}」台账没有："
                                            f"要么编码写错，要么物料还没进台账")
                continue
            if x["book"] is None or x["actual"] is None:
                add("rec_num", "✘", where, f"{x['code']} 的账面数或实盘数空着或不是数字："
                                           f"两列都要填数字，空着一行先别提交")
            if x["date"] is None:
                add("rec_date", "⚠", where, f"{x['code']} 的盘点日期认不出：写 2026-12-03 这种")
            if not x["who"]:
                add("rec_who", "⚠", where, f"{x['code']} 没写盘点人：盘盈盘亏要有人负责")
            m = lmap[norm(x["code"])]
            if x["book"] is not None and m["qty"] is not None and abs(x["book"] - m["qty"]) > 1e-9:
                add("rec_book", "⚠", where, f"{x['code']} 账面数 {num(x['book'])} 和台账库存 "
                                            f"{num(m['qty'])} 对不上：先确认盘点那一刻的账面数")
        dup = {}
        for x in recs:
            if x["date"] and x["code"]:
                k = (norm(x["code"]), x["date"])
                dup.setdefault(k, []).append(x["row"])
        for (code, d), rws in dup.items():
            if len(rws) > 1:
                add("rec_dup", "⚠", f"第 {'、'.join(str(x) for x in rws)} 行",
                    f"{code} 在 {d:%Y-%m-%d} 盘了 {len(rws)} 次：留一条，或者分区域盘就加「区域」列")

    if not issues:
        print("\n没发现问题：编码不重复、数量单价都正常、盘点记录的编码都能对上。")
    else:
        cur = None
        for it in issues:
            if it["kind"] != cur:
                cur = it["kind"]
                print(f"\n{it['level']} {it['where']}｜{it['msg']}")
            else:
                print(f"   {it['level']} {it['where']}｜{it['msg']}")
    nbad = sum(1 for x in issues if x["level"] == "✘")
    nwarn = sum(1 for x in issues if x["level"] == "⚠")
    print(f"\n汇总：台账 {len(mats)} 行" + (f"、盘点记录 {nrec} 条" if rfile else "") +
          f"；✘ {nbad} 条，⚠ {nwarn} 条")
    if nbad:
        print("先改 ✘ 的（重复编码、负数、年用量 0、记录编码对不上），改完再 plan / record，分级和差异才准。")
    elif issues:
        print("只有提醒项，可以接着跑 plan / record；顺手改掉更干净。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    wb = Workbook()
    ws = wb.active
    ws.title = "物料台账"
    head = ["物料编码", "物料名称", "库存数量", "单价", "年用量", "库位", "规格型号"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center")
    rows = [
        ("M001", "冷轧钢板 2.0mm", 1000, 70, 4000, "A-01", "1250×2500"),
        ("M002", "铝型材 6063", 500, 130, 1200, "A-02", "40×40"),
        ("M003", "伺服电机 750W", 550, 100, 350, "B-01", "MHMF082L1U2M"),
        ("M004", "不锈钢螺丝 M6×20", 8000, 5, 60000, "C-01", "304"),
        ("M005", "密封圈 φ40", 900, 10, 8000, "C-02", "NBR"),
        ("M006", "轴承 6205", 300, 20, 2000, "B-02", "6205-2RS"),
        ("M007", "润滑油 32#", 700, 20, 900, "D-01", "18L/桶"),
        ("M008", "警示标签", 1600, 5, 6000, "E-01", "60×90"),
        ("M009", "包装纸箱", 1000, 5, 3000, "E-02", "600×400×300"),
        ("M010", "防护手套", 100, 10, 500, "F-01", "L 码"),
    ]
    for i, r in enumerate(rows, 2):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([12, 26, 11, 9, 11, 9, 18], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"
    led = hk.new_path(outdir / "物料台账.xlsx")
    wb.save(str(led))

    wb = Workbook()
    ws = wb.active
    ws.title = "盘点记录"
    head = ["物料编码", "账面数", "实盘数", "盘点人", "盘点日期", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center")
    today = date.today()
    recs = [
        ("M010", 100, 95, "张三", today - timedelta(days=2), "整箱短缺，待查"),
        ("M001", 1000, 998, "张三", today - timedelta(days=2), ""),
        ("M005", 900, 915, "李四", today - timedelta(days=1), "多出零头"),
        ("M003", 550, 550, "李四", today - timedelta(days=1), ""),
        ("M002", 500, 496, "王五", today, "搬运磕碰报废 4 支"),
    ]
    for i, r in enumerate(recs, 2):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 5:
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([12, 10, 10, 10, 13, 26], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"
    rec = hk.new_path(outdir / "盘点记录.xlsx")
    wb.save(str(rec))

    print(f"已存：{led}（10 个物料，金额从 70,000 到 1,000 元，够分出 A/B/C 三级）")
    print(f"已存：{rec}（5 条盘点记录：4 条有差异，1 条账实相符）")
    print("这份示例是干净的：check 不会报错，可以直接往下跑。")
    print("\n接着跑：")
    print(f"  plan {led.name} --start {today:%Y}-01-01 --end {today:%Y}-12-31")
    print(f"  record {led.name} {rec.name}")
    print(f"  check {led.name} {rec.name}")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            can_write = "能读台账、能写计划表和调整单"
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
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺东西，先按上面的提示处理。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="cc2.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("plan", help="生成年度循环盘点计划：ABC 分级、盘点频率、哪天盘哪些物料")
    c.add_argument("file")
    c.add_argument("--start", help="计划起始日，写 2027-01-01（默认今天）")
    c.add_argument("--end", help="计划结束日（默认起始日往后一年减一天）")
    c.add_argument("--basis", choices=["value", "usage"], default="value",
                   help="分级依据：value=库存金额（默认），usage=年用量金额")
    c.add_argument("--abc", default="70,20", help="A/B 占比，默认 70,20（其余是 C）")
    c.add_argument("--freq", default="A=12,B=4,C=1", help="每年盘几次，默认 A=12（每月）、B=4（每季）、C=1（每年）")
    c.add_argument("--per-day", type=int, default=5, help="每天最多安排几项，默认 5")
    c.add_argument("--sheet")
    c.add_argument("--out-dir")

    c = s.add_parser("record", help="读盘点结果，出差异报告和盘盈盘亏调整单")
    c.add_argument("file", help="物料台账")
    c.add_argument("records", help="盘点记录")
    c.add_argument("--basis", choices=["value", "usage"], default="value", help="分级依据")
    c.add_argument("--abc", default="70,20", help="A/B 占比")
    c.add_argument("--sheet", help="台账里第几张表")
    c.add_argument("--rec-sheet", help="盘点记录里第几张表")
    c.add_argument("--out-dir")

    c = s.add_parser("check", help="查编码重复、负数、年用量 0、盘点记录编码对不上")
    c.add_argument("file")
    c.add_argument("records", nargs="?", help="盘点记录（可选，带上就一起查）")
    c.add_argument("--sheet")
    c.add_argument("--rec-sheet")

    c = s.add_parser("sample", help="造示例台账和盘点记录")
    c.add_argument("--out-dir")

    return hk.run(p, {"plan": cmd_plan, "record": cmd_record, "check": cmd_check,
                      "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
