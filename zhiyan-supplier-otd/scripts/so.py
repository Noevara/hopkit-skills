"""供应商准时交付分析：读采购 / 到货记录（供应商、物料、采购单号、订单数量、承诺到货日、实际到货日、
到货数量）和可选的来料检验结果，按供应商、物料、月份算批次准时率、平均延迟天数、加权延迟、延迟分布、
短缺率和批次合格率，标长期延迟的供应商和物料，出分析 Excel 和供应商对比。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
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

DISCLAIM = ("准时率只按表里的承诺到货日和实际到货日算：承诺日以采购订单和供应商回签为准，"
            "实际到货日以仓库收货记录为准；延迟原因、索赔和考核要结合合同和沟通记录。")

MIN_RATE = 0.90    # 供应商 / 物料准时率低于 90% 标出来
MIN_JUDGED = 2     # 至少 2 批已到货才下结论
BANDS = [(0, 0, "准时"), (1, 3, "延迟 1–3 天"), (4, 7, "延迟 4–7 天"),
         (8, 15, "延迟 8–15 天"), (16, 9999, "延迟 16 天以上")]

ALIASES = {
    "po": ("采购单号", "采购订单号", "订单号", "批次号", "到货批次", "收货单号", "入库单号", "单号", "批次"),
    "supplier": ("供应商名称", "供应商简称", "供应商", "厂商", "供货商", "供方"),
    "item": ("物料名称", "物料编码", "物料", "产品", "品名", "型号", "规格", "材料"),
    "qty": ("订单数量", "采购数量", "订购数量", "下单数量", "数量"),
    "recv": ("到货数量", "实收数量", "收货数量", "入库数量", "实际数量", "到货数"),
    "promise": ("承诺到货日", "承诺到货日期", "承诺交期", "承诺日期", "要求到货日", "要求到货日期",
                "计划到货日", "计划到货日期", "约定到货日", "应交日", "应到日期", "承诺日"),
    "actual": ("实际到货日", "实际到货日期", "实际到货", "到货日期", "到货日", "实收日期",
               "入库日期", "实际日期", "实际交期", "收货日期"),
    "note": ("备注", "说明"),
}
ROLES = ["po", "supplier", "item", "qty", "recv", "promise", "actual", "note"]
ROLE_NAME = {"po": "采购单号", "supplier": "供应商", "item": "物料", "qty": "订单数量",
             "recv": "到货数量", "promise": "承诺到货日", "actual": "实际到货日", "note": "备注"}

QC_ALIASES = {
    "po": ("采购单号", "采购订单号", "订单号", "批次号", "到货批次", "报检单号", "单号", "批次"),
    "result": ("检验结果", "检验结论", "判定", "结论", "合格与否", "质量状态", "检验状态", "结果"),
    "date": ("检验日期", "到货日期", "日期"),
    "note": ("备注", "说明"),
}
QC_ROLES = ["po", "result", "date", "note"]
QC_NAME = {"po": "采购单号", "result": "检验结果", "date": "检验日期", "note": "备注"}

PASS_WORDS = ("合格", "通过", "允收", "接收", "pass", "ok", "良好")
FAIL_WORDS = ("不合格", "判退", "拒收", "退货", "不通过", "fail", "ng", "让步接收")

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


# ---------- 表头 ----------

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


def score_main(cols):
    return len(cols) + (4 if "promise" in cols else 0) + (3 if "actual" in cols else 0) \
        + (3 if "supplier" in cols else 0) + (2 if "recv" in cols else 0)


def score_qc(cols):
    return len(cols) + (4 if "result" in cols else 0) + (3 if "po" in cols else 0)


def find_header(rows, kind="main", limit=15):
    aliases, order = (ALIASES, ROLES) if kind == "main" else (QC_ALIASES, QC_ROLES)
    best = (-1, None, {})
    for i, r in enumerate(rows[:limit]):
        cols = detect_columns(r, aliases, order)
        sc = score_main(cols) if kind == "main" else score_qc(cols)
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


# ---------- 日期和数字 ----------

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
    s = s.replace("（", "(").replace("）", ")").replace("%", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    for unit in ("件", "个", "台", "套", "吨", "kg", "KG", "米", "卷", "箱"):
        s = s.replace(unit, "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?", s)
    if not m:
        return None
    x = float(m.group(1)) * {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


def fmt_d(d):
    return "" if d is None else d.isoformat()


def money(x):
    return "—" if x is None else f"{x:,.0f}"


def pct(x, n=1):
    return "—" if x is None else f"{x * 100:.{n}f}%"


def num(x):
    return "—" if x is None else f"{x:,.0f}"


# ---------- 解析 ----------

def parse_rows(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        po = str(g("po") or "").strip()
        if po in ("合计", "小计", "总计") or po.startswith("合计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        rec = {"row": i + 1, "bad": [], "po": po,
               "supplier": str(g("supplier") or "").strip(),
               "item": str(g("item") or "").strip(),
               "note": str(g("note") or "").strip()}
        rec["qty"] = to_num(g("qty"))
        rec["recv"] = to_num(g("recv"))
        for role, label in (("promise", "承诺到货日"), ("actual", "实际到货日")):
            v = g(role)
            rec[role] = parse_date(v)
            raw = str(v if v is not None else "").strip()
            if raw and rec[role] is None:
                rec["bad"].append((label, raw))
        out.append(rec)
    return out


def qc_kind(raw):
    t = norm(raw)
    if not t:
        return ""
    if any(w in t for w in FAIL_WORDS):
        return "不合格"
    if any(w in t for w in PASS_WORDS):
        return "合格"
    return "其他"


def parse_qc(rows, hrow, cols):
    out = {}
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        po = str(g("po") or "").strip()
        if not po or po in ("合计", "小计", "总计"):
            continue
        k = qc_kind(g("result"))
        if not k:
            continue
        # 同一采购单多行：不合格优先，其次合格
        if out.get(po) == "不合格":
            continue
        out[po] = k
    return out


# ---------- 计算 ----------

def enrich(rec, qc, asof):
    d = dict(rec)
    pr, ac = rec["promise"], rec["actual"]
    d["nopromise"] = pr is None
    d["in_transit"] = pr is not None and ac is None
    if pr is not None and ac is not None:
        diff = (ac - pr).days
        d["delay"] = max(diff, 0)
        d["early"] = max(-diff, 0)
        d["status"] = "准时" if diff <= 0 else "延迟"
    else:
        d["delay"] = None
        d["early"] = None
        if pr is None:
            d["status"] = "无承诺日"
        else:
            overdue = (asof - pr).days
            d["status"] = "逾期未到" if overdue > 0 else "在途"
            d["overdue"] = max(overdue, 0)
    d["overdue"] = d.get("overdue", 0)
    d["short"] = max((rec["qty"] or 0) - (rec["recv"] or 0), 0) \
        if (rec["qty"] is not None and rec["recv"] is not None) else 0
    d["over"] = max((rec["recv"] or 0) - (rec["qty"] or 0), 0) \
        if (rec["qty"] is not None and rec["recv"] is not None) else 0
    d["qc"] = qc.get(rec["po"], "") or "未检"
    d["month"] = pr.strftime("%Y-%m") if pr else "无承诺日"
    return d


def stats(rows):
    judged = [d for d in rows if d["delay"] is not None]
    late = [d for d in judged if d["delay"] > 0]
    ontime = [d for d in judged if d["delay"] <= 0]
    recv_all = sum(d["recv"] or 0 for d in judged)
    recv_late = sum(d["recv"] or 0 for d in late)
    order_qty = sum(d["qty"] or 0 for d in judged)
    short = sum(d["short"] for d in judged)
    inspected = [d for d in rows if d["qc"] in ("合格", "不合格")]
    failed = [d for d in inspected if d["qc"] == "不合格"]
    return {
        "n": len(rows), "judged": len(judged), "ontime": len(ontime), "late": len(late),
        "nopromise": sum(1 for d in rows if d["nopromise"]),
        "transit": sum(1 for d in rows if d["status"] in ("在途", "逾期未到")),
        "overdue": sum(1 for d in rows if d["status"] == "逾期未到"),
        "rate": (len(ontime) / len(judged)) if judged else None,
        "avg_late": (sum(d["delay"] for d in late) / len(late)) if late else None,
        "delay_per": (sum(d["delay"] for d in judged) / len(judged)) if judged else None,
        "sum_delay": sum(d["delay"] for d in judged),
        "max_delay": max([d["delay"] for d in judged], default=0),
        "w_rate": (sum(d["recv"] or 0 for d in ontime) / recv_all) if recv_all else None,
        "w_delay": (sum(d["delay"] * (d["recv"] or 0) for d in judged) / recv_all) if recv_all else None,
        "w_delay_late": (sum(d["delay"] * (d["recv"] or 0) for d in late) / recv_late)
        if recv_late else None,
        "order_qty": order_qty, "recv_qty": sum(d["recv"] or 0 for d in judged),
        "short": short, "short_rate": (short / order_qty) if order_qty else None,
        "over": sum(d["over"] for d in judged),
        "qc_n": len(inspected), "qc_fail": len(failed),
        "qc_rate": ((len(inspected) - len(failed)) / len(inspected)) if inspected else None,
        "qc_none": sum(1 for d in rows if d["qc"] == "未检"),
    }


def compute(recs, qc, asof, min_rate=MIN_RATE, min_judged=MIN_JUDGED):
    rows = [enrich(r, qc, asof) for r in recs]

    def group(keyfn):
        gs = {}
        for d in rows:
            k = keyfn(d) or "（未填）"
            gs.setdefault(k, []).append(d)
        out = []
        for k, rs in gs.items():
            s = stats(rs)
            s["name"] = k
            out.append(s)
        return out

    by_sup = group(lambda d: d["supplier"])
    by_item = group(lambda d: d["item"])
    by_month = group(lambda d: d["month"])

    for s in by_sup:
        flags = []
        if s["judged"] >= min_judged and s["rate"] is not None and s["rate"] < min_rate:
            flags.append(f"准时率低于 {min_rate * 100:g}%")
        if s["late"] >= 2 and s["avg_late"] is not None and s["avg_late"] >= 3:
            flags.append("长期延迟")
        if s["qc_fail"]:
            flags.append(f"来料不合格 {s['qc_fail']} 批")
        if s["short_rate"] and s["short_rate"] > 0:
            flags.append(f"短缺率 {s['short_rate'] * 100:.1f}%")
        if s["judged"] < min_judged:
            flags.append("批次太少")
        s["flags"] = flags
        if any(f for f in flags if f.startswith(("准时率", "长期延迟", "来料不合格"))):
            s["status"] = "要盯"
        elif s["judged"] < min_judged:
            s["status"] = "样本少"
        else:
            s["status"] = "正常"
    by_sup.sort(key=lambda s: (-(s["rate"] if s["rate"] is not None else 2), -s["late"], -s["n"]))

    for s in by_item:
        s["flags"] = []
        if s["judged"] >= min_judged and s["rate"] is not None and s["rate"] < min_rate:
            s["flags"].append(f"准时率低于 {min_rate * 100:g}%")
        if s["late"] >= 2 and s["avg_late"] is not None and s["avg_late"] >= 3:
            s["flags"].append("长期延迟")
        if s["qc_fail"]:
            s["flags"].append(f"来料不合格 {s['qc_fail']} 批")
        if s["judged"] < min_judged:
            s["flags"].append("批次太少")
        if any(f.startswith(("准时率", "长期延迟", "来料不合格")) for f in s["flags"]):
            s["status"] = "要盯"
        elif s["judged"] < min_judged:
            s["status"] = "样本少"
        else:
            s["status"] = "正常"
    by_item.sort(key=lambda s: (-(s["rate"] if s["rate"] is not None else 2), -s["late"], -s["n"]))
    by_month.sort(key=lambda s: s["name"])

    overall = stats(rows)
    overall["name"] = "全部"

    bands = []
    for lo, hi, label in BANDS:
        n = sum(1 for d in rows if d["delay"] is not None and lo <= d["delay"] <= hi)
        bands.append((label, n))

    prob = []

    def add(lv, ref, row, what, fix):
        prob.append((lv, ref or "（未填单号）", row, what, fix))

    seen = {}
    for d in rows:
        if d["po"]:
            seen.setdefault(d["po"], []).append(d)
    for d in rows:
        for label, raw in d["bad"]:
            add("✘", d["po"], d["row"], f"「{label}」认不出：{raw}",
                "改成 2026-12-10 这样（或 Excel 日期格式、20261210）；没到货的留空，别写「未到」")
        if not d["supplier"]:
            add("⚠", d["po"], d["row"], "缺供应商", "补上供应商名称：按供应商看准时率要用")
        if not d["item"]:
            add("⚠", d["po"], d["row"], "缺物料", "补上物料名称或编码：按物料看延迟要用")
        if d["qty"] is None:
            add("⚠", d["po"], d["row"], "订单数量没填或不是数字", "补上订单数量（只写数字）：短缺率要用")
        elif d["qty"] <= 0:
            add("⚠", d["po"], d["row"], f"订单数量是 {d['qty']:g}，不是正数", "核对数量：0 或负数算不出短缺率")
        if d["recv"] is None and d["actual"] is not None:
            add("⚠", d["po"], d["row"], "填了到货日，但到货数量没填", "补上到货数量：短缺率和数量加权要用")
        if d["nopromise"]:
            add("·", d["po"], d["row"], "承诺到货日空着",
                "补上承诺到货日；没承诺日的批次不算准时，也不进准时率分母，单独列「无承诺日」")
        if d["status"] == "逾期未到":
            add("⚠", d["po"], d["row"], f"承诺 {fmt_d(d['promise'])} 到货，至今还没到（逾期 {d['overdue']} 天）",
                "马上跟供应商确认到货日：逾期未到不算准时率，但会拖生产计划")
        if d["status"] == "延迟":
            add("·", d["po"], d["row"], f"延迟 {d['delay']} 天到货", "记下原因（产能 / 物流 / 原料），月底一起谈")
        if d["short"]:
            add("⚠", d["po"], d["row"],
                f"到货 {d['recv']:g}，比订单 {d['qty']:g} 少 {d['short']:g}",
                "确认是分批到货还是短装：分批的另起一行记下一批，短装的找供应商补")
        if d["over"]:
            add("·", d["po"], d["row"],
                f"到货 {d['recv']:g}，比订单 {d['qty']:g} 多 {d['over']:g}",
                "确认是不是超发：超发也要入库，和采购单对不上就跟供应商改单")
        if len(seen.get(d["po"], [])) > 1 and d["po"]:
            add("·", d["po"], d["row"], f"采购单号「{d['po']}」出现多次",
                "分批到货的按批次分开记，数量也分开写；不是分批的核对是不是重复录入")
        if d["qc"] == "未检":
            add("·", d["po"], d["row"], "这批没有来料检验记录", "补检验结果：批次合格率只按检验过的批次算")
        if d["qc"] == "不合格":
            add("⚠", d["po"], d["row"], "来料检验不合格", "走让步接收 / 退货 / 挑选，并在供应商档案里记一笔")
        if d["qc"] == "其他":
            add("⚠", d["po"], d["row"], "检验结果认不出，没算进批次合格率",
                "检验结果只写 合格 / 不合格 / 判退 / 让步接收；写别的会被列成「其他」")

    lv_order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (lv_order[p[0]], p[2] or 0))
    return {"rows": rows, "suppliers": by_sup, "items": by_item, "months": by_month,
            "overall": overall, "bands": bands, "problems": prob,
            "params": {"min_rate": min_rate, "min_judged": min_judged}}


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,.]+%?", str(v)) is not None))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def write_xlsx(out, res, asof, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    grey = PatternFill("solid", fgColor="EDEDED")

    o = res["overall"]
    wb = Workbook()

    def head_row(sh, head, row=1):
        for j, h in enumerate(head, 1):
            c = sh.cell(row, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", wrap_text=True)

    def widths(sh, ws):
        for j, w in enumerate(ws, 1):
            sh.column_dimensions[get_column_letter(j)].width = w

    ws = wb.active
    ws.title = "汇总"
    avg_late_txt = "—" if o["avg_late"] is None else f"{o['avg_late']:.1f} 天"
    delay_per_txt = "0" if o["delay_per"] is None else f"{o['delay_per']:.2f}"
    w_delay_txt = "—" if o["w_delay"] is None else f"{o['w_delay']:.2f} 天/批"
    w_late_txt = "—" if o["w_delay_late"] is None else f"{o['w_delay_late']:.2f} 天"
    ws["A1"] = f"供应商准时交付分析（基准日 {asof.isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"共 {o['n']} 批：有承诺日且已到货 {o['judged']} 批（准时 {o['ontime']}、延迟 {o['late']}）"
        f"，无承诺日 {o['nopromise']} 批，在途 / 逾期未到 {o['transit']} 批",
        f"批次准时率 {pct(o['rate'])}；平均延迟（只算延迟批次）{avg_late_txt}；"
        f"每批平均延迟（含准时）{delay_per_txt} 天"
        f" = 总延迟 {o['sum_delay']} 天 ÷ {o['judged']} 批",
        f"按数量加权：准时率 {pct(o['w_rate'])}；加权延迟（全部批次）{w_delay_txt}；"
        f"加权延迟（只算延迟批次）{w_late_txt}",
        f"订单 {num(o['order_qty'])}，到货 {num(o['recv_qty'])}，短缺 {num(o['short'])}，"
        f"短缺率 {pct(o['short_rate'])}；超收 {num(o['over'])}",
        f"来料检验 {o['qc_n']} 批（不合格 {o['qc_fail']} 批，未检 {o['qc_none']} 批），"
        f"批次合格率 {pct(o['qc_rate'])}（只按检验过的批次算）",
    ]
    lines += list(meta)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)

    r0 = 2 + len(lines) + 1
    ws.cell(r0, 1, "延迟分布（已到货批次）").font = Font(bold=True, size=12)
    head_row(ws, ["延迟区间", "批次数", "占比"], r0 + 1)
    tot = sum(n for _, n in res["bands"]) or 1
    for k, (label, n) in enumerate(res["bands"]):
        row = r0 + 2 + k
        ws.cell(row, 1, label)
        ws.cell(row, 2, n).number_format = "#,##0"
        c = ws.cell(row, 3, n / tot)
        c.number_format = "0.0%"
        if label != "准时" and n:
            for j in (1, 2, 3):
                ws.cell(row, j).fill = yellow if label.startswith("延迟 1") else red
    widths(ws, [78, 12, 10])

    # 按供应商
    sh = wb.create_sheet("按供应商")
    head = ["供应商", "批次数", "已到货", "准时", "延迟", "准时率", "平均延迟(天)",
            "每批延迟(天)", "数量加权准时率", "数量加权延迟(天/批)", "最大延迟",
            "订单量", "到货量", "短缺率", "检验批次", "不合格", "批次合格率", "状态", "要盯什么"]
    head_row(sh, head)
    widths(sh, [20, 8, 8, 7, 7, 9, 12, 12, 14, 18, 9, 10, 10, 9, 9, 8, 11, 7, 34])
    sh.freeze_panes = "B2"

    def supplier_rows(items):
        for i, s in enumerate(items, 2):
            vals = [s["name"], s["n"], s["judged"], s["ontime"], s["late"], s["rate"],
                    s["avg_late"], s["delay_per"], s["w_rate"], s["w_delay"], s["max_delay"],
                    s["order_qty"], s["recv_qty"], s["short_rate"], s["qc_n"], s["qc_fail"],
                    s["qc_rate"], s["status"], "；".join(s["flags"])]
            for j, v in enumerate(vals, 1):
                c = sh.cell(i, j, v)
                if j in (6, 9, 14, 17):
                    c.number_format = "0.0%"
                elif j in (7, 8, 10):
                    c.number_format = "0.0"
                elif j in (2, 3, 4, 5, 11, 12, 13, 15, 16):
                    c.number_format = "#,##0"
            if s["status"] == "要盯":
                for j in (1, 6, 18, 19):
                    sh.cell(i, j).fill = red
            elif s["judged"] < 2:
                for j in range(1, len(head) + 1):
                    sh.cell(i, j).fill = grey

    supplier_rows(res["suppliers"])
    if not res["suppliers"]:
        sh.cell(2, 1, "没有数据")

    # 按物料
    sh = wb.create_sheet("按物料")
    head_i = ["物料", "批次数", "已到货", "准时", "延迟", "准时率", "平均延迟(天)",
              "每批延迟(天)", "数量加权准时率", "数量加权延迟(天/批)", "最大延迟",
              "订单量", "到货量", "短缺率", "检验批次", "不合格", "批次合格率", "状态", "要盯什么"]
    head_row(sh, head_i)
    widths(sh, [22, 8, 8, 7, 7, 9, 12, 12, 14, 18, 9, 10, 10, 9, 9, 8, 11, 7, 34])
    sh.freeze_panes = "B2"
    for i, s in enumerate(res["items"], 2):
        vals = [s["name"], s["n"], s["judged"], s["ontime"], s["late"], s["rate"],
                s["avg_late"], s["delay_per"], s["w_rate"], s["w_delay"], s["max_delay"],
                s["order_qty"], s["recv_qty"], s["short_rate"], s["qc_n"], s["qc_fail"],
                s["qc_rate"], s["status"], "；".join(s["flags"])]
        for j, v in enumerate(vals, 1):
            c = sh.cell(i, j, v)
            if j in (6, 9, 14, 17):
                c.number_format = "0.0%"
            elif j in (7, 8, 10):
                c.number_format = "0.0"
            elif j in (2, 3, 4, 5, 11, 12, 13, 15, 16):
                c.number_format = "#,##0"
        if s["status"] == "要盯":
            for j in (1, 6, 18, 19):
                sh.cell(i, j).fill = red

    # 按月
    sh = wb.create_sheet("按月")
    head_m = ["月份", "批次数", "已到货", "准时", "延迟", "准时率", "平均延迟(天)",
              "每批延迟(天)", "数量加权准时率", "数量加权延迟(天/批)", "订单量", "到货量", "短缺率"]
    head_row(sh, head_m)
    widths(sh, [12, 8, 8, 7, 7, 9, 12, 12, 14, 18, 10, 10, 9])
    sh.freeze_panes = "B2"
    for i, s in enumerate(res["months"], 2):
        vals = [s["name"], s["n"], s["judged"], s["ontime"], s["late"], s["rate"],
                s["avg_late"], s["delay_per"], s["w_rate"], s["w_delay"],
                s["order_qty"], s["recv_qty"], s["short_rate"]]
        for j, v in enumerate(vals, 1):
            c = sh.cell(i, j, v)
            if j in (6, 9, 13):
                c.number_format = "0.0%"
            elif j in (7, 8, 10):
                c.number_format = "0.0"
            elif j in (2, 3, 4, 5, 11, 12):
                c.number_format = "#,##0"

    # 问题批次
    sh = wb.create_sheet("问题批次")
    head_p = ["采购单号", "供应商", "物料", "承诺到货日", "实际到货日", "延迟天数",
              "订单量", "到货量", "短缺", "检验结果", "类型", "建议"]
    head_row(sh, head_p)
    widths(sh, [14, 18, 20, 12, 12, 9, 9, 9, 8, 10, 12, 40])
    sh.freeze_panes = "C2"
    bad_rows = [d for d in res["rows"] if d["status"] in ("延迟", "逾期未到")
                or d["short"] or d["qc"] == "不合格"]
    bad_rows.sort(key=lambda d: (-(d["delay"] or d["overdue"] or 0), -d["short"]))
    for i, d in enumerate(bad_rows, 2):
        typ = []
        if d["status"] == "延迟":
            typ.append(f"延迟 {d['delay']} 天")
        elif d["status"] == "逾期未到":
            typ.append(f"逾期 {d['overdue']} 天未到")
        if d["short"]:
            typ.append(f"短缺 {d['short']:g}")
        if d["qc"] == "不合格":
            typ.append("来料不合格")
        if d["qc"] == "未检":
            typ.append("未检")
        adv = []
        if d["status"] == "逾期未到":
            adv.append("今天催到货日，排产计划按最坏情况往后挪")
        elif d["status"] == "延迟":
            adv.append("写清延迟原因，同一个月出现两次就约谈")
        if d["short"]:
            adv.append("确认分批还是短装，短装要求补货")
        if d["qc"] == "不合格":
            adv.append("走让步接收/退货，记进供应商档案")
        vals = [d["po"], d["supplier"], d["item"], d["promise"], d["actual"],
                d["delay"] if d["delay"] is not None else (d["overdue"] or ""),
                d["qty"], d["recv"], d["short"] or "", d["qc"], "、".join(typ), "；".join(adv)]
        for j, v in enumerate(vals, 1):
            c = sh.cell(i, j, v)
            if j in (4, 5):
                c.number_format = "yyyy-mm-dd"
            elif j in (6, 7, 8, 9):
                c.number_format = "#,##0"
        if d["status"] == "逾期未到" or d["qc"] == "不合格":
            for j in (1, 6, 10, 11):
                sh.cell(i, j).fill = red
        elif d["status"] == "延迟" or d["short"]:
            for j in (6, 9, 11):
                sh.cell(i, j).fill = yellow
    if not bad_rows:
        sh.cell(2, 1, "—")
        sh.cell(2, 2, "没有延迟、短缺或不合格的批次")

    # 批次明细
    sh = wb.create_sheet("批次明细")
    head_d = ["序号", "采购单号", "供应商", "物料", "订单数量", "到货数量", "短缺", "超收",
              "承诺到货日", "实际到货日", "延迟天数", "状态", "检验结果", "月份", "备注"]
    head_row(sh, head_d)
    widths(sh, [6, 14, 18, 20, 9, 9, 7, 7, 12, 12, 9, 10, 10, 10, 24])
    sh.freeze_panes = "D2"
    order_idx = {"准时": 0, "延迟": 1, "在途": 2, "逾期未到": 3, "无承诺日": 4}
    rows_sorted = sorted(res["rows"], key=lambda d: (order_idx.get(d["status"], 9),
                                                     -(d["delay"] or 0), d["promise"] or date(2100, 1, 1)))
    for i, d in enumerate(rows_sorted, 2):
        vals = [i - 1, d["po"], d["supplier"], d["item"], d["qty"], d["recv"], d["short"] or "",
                d["over"] or "", d["promise"], d["actual"], d["delay"],
                d["status"], d["qc"], d["month"], d["note"]]
        for j, v in enumerate(vals, 1):
            c = sh.cell(i, j, v)
            if j in (9, 10):
                c.number_format = "yyyy-mm-dd"
            elif j in (5, 6, 7, 8, 11):
                c.number_format = "#,##0"
        if d["status"] == "逾期未到":
            for j in range(1, len(head_d) + 1):
                sh.cell(i, j).fill = red
        elif d["status"] == "延迟":
            for j in (10, 11, 12):
                sh.cell(i, j).fill = yellow
        elif d["status"] == "无承诺日":
            for j in (9, 12):
                sh.cell(i, j).fill = grey

    # 数据检查
    sh = wb.create_sheet("数据检查")
    head_c = ["级别", "采购单号", "所在行", "问题", "怎么改"]
    head_row(sh, head_c)
    widths(sh, [6, 16, 8, 50, 60])
    sh.freeze_panes = "A2"
    for i, (lv, ref, rn, what, fix) in enumerate(res["problems"], 2):
        for j, v in enumerate([lv, ref, rn or "", what, fix], 1):
            c = sh.cell(i, j, v)
            if lv == "✘":
                c.fill = red
            elif lv == "⚠":
                c.fill = yellow
    if not res["problems"]:
        sh.cell(2, 1, "—")
        sh.cell(2, 2, "没发现问题")

    wb.save(str(out))


# ---------- 命令 ----------

def base_date(a):
    if getattr(a, "asof", None):
        d = parse_date(a.asof)
        if d is None:
            raise hk.UserError("--asof 要写成 2026-12-05 这样")
        return d
    return date.today()


def pick_sheet(sheets, kind):
    best = None
    for name, rows in sheets:
        hrow, cols = find_header(rows, kind)
        if hrow is None:
            continue
        sc = score_main(cols) if kind == "main" else score_qc(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def pick_qc_sheet(sheets, skip=None):
    best = None
    for name, rows in sheets:
        if skip is not None and name == skip:
            continue
        hrow, cols = find_header(rows, "qc")
        if hrow is None or "result" not in cols:
            continue
        sc = score_qc(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f, getattr(a, "sheet", None))
    po = pick_sheet(sheets, "main")
    if po is None:
        raise hk.UserError("没认出到货记录：表头至少要有 供应商 和 承诺到货日，表头放在前几行，别合并单元格")
    _, sheet, rows, hrow, cols = po
    if "supplier" not in cols:
        raise hk.UserError("没认出「供应商」列：表头写上 供应商 / 供应商名称")
    if "promise" not in cols:
        raise hk.UserError("没认出「承诺到货日」列：准时率和延迟都靠它，表头写成 承诺到货日 / 交货日期")
    recs = parse_rows(rows, hrow, cols)
    if not recs:
        raise hk.UserError("表头认出来了，但一批也没读到：检查是不是从表头下面就开始空着")

    qc, qc_src = {}, ""
    if getattr(a, "qc", None):
        qf = hk.need_file(a.qc, ".xlsx", ".xlsm", ".csv", ".xls")
        qs = pick_qc_sheet(open_book(qf))
        if qs is None:
            raise hk.UserError("--qc 这个文件里没认出检验表：表头要有 采购单号 和 检验结果")
        _, qname, qrows, qhrow, qcols = qs
        qc = parse_qc(qrows, qhrow, qcols)
        qc_src = f"{qf.name} · {qname}"
    else:
        qs = pick_qc_sheet(sheets, skip=sheet)
        if qs is not None:
            _, qname, qrows, qhrow, qcols = qs
            qc = parse_qc(qrows, qhrow, qcols)
            qc_src = f"{f.name} · {qname}"

    asof = base_date(a)
    res = compute(recs, qc, asof, min_rate=a.min_rate)
    res["source"] = (f, sheet, qc_src, cols, qcols if qc_src else {})
    res["asof"] = asof
    return res


def cmd_otd(a):
    res = load(a)
    f, sheet, qc_src, cols, qcols = res["source"]
    o = res["overall"]
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "供应商准时率.xlsx")

    meta = [f"数据来源：{f.name}（工作表「{sheet}」）"
            + (f"，来料检验来自 {qc_src}" if qc_src else "，没有来料检验表")
            + f"；按 {res['asof'].isoformat()} 算，表改过之后要重新跑。"]
    write_xlsx(xls, res, res["asof"], meta)

    print(f"读表：{f.name}（工作表「{sheet}」）　{len(res['rows'])} 批"
          + (f"　来料检验：{qc_src}" if qc_src else "　没有来料检验表"))
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLES if r in cols))
    if qc_src:
        print("认出检验表 " + str(len(qcols)) + " 列：" + "、".join(QC_NAME[r] for r in QC_ROLES if r in qcols))

    print(f"\n一、总体（基准日 {res['asof'].isoformat()}）")
    avg_late_txt = "—" if o["avg_late"] is None else f"{o['avg_late']:.1f} 天"
    delay_per_txt = "0" if o["delay_per"] is None else f"{o['delay_per']:.2f}"
    w_delay_txt = "—" if o["w_delay"] is None else f"{o['w_delay']:.2f} 天/批"
    w_late_txt = "—" if o["w_delay_late"] is None else f"{o['w_delay_late']:.2f} 天"
    print(f"  {o['n']} 批：有承诺日且已到货 {o['judged']} 批（准时 {o['ontime']}、延迟 {o['late']}），"
          f"无承诺日 {o['nopromise']} 批，在途 / 逾期未到 {o['transit']} 批")
    print(f"  批次准时率 {pct(o['rate'])}；平均延迟（只算延迟批次）{avg_late_txt}；"
          f"每批平均延迟（含准时）{delay_per_txt} 天")
    print(f"  按数量加权：准时率 {pct(o['w_rate'])}；加权延迟（全部）{w_delay_txt}；"
          f"加权延迟（只算延迟批次）{w_late_txt}")
    print(f"  订单 {num(o['order_qty'])}，到货 {num(o['recv_qty'])}，短缺 {num(o['short'])}，"
          f"短缺率 {pct(o['short_rate'])}")
    print(f"  来料检验 {o['qc_n']} 批，不合格 {o['qc_fail']} 批，批次合格率 {pct(o['qc_rate'])}"
          f"（未检 {o['qc_none']} 批单独列）")

    print("\n二、按供应商（准时率高的在前）")
    rows = [[s["name"][:12], s["n"], s["judged"], s["ontime"], s["late"], pct(s["rate"]),
             "—" if s["avg_late"] is None else f"{s['avg_late']:.1f}",
             "—" if s["delay_per"] is None else f"{s['delay_per']:.2f}",
             pct(s["w_rate"]), pct(s["short_rate"]), pct(s["qc_rate"]), s["status"]]
            for s in res["suppliers"]]
    if rows:
        print_table(["供应商", "批次", "已到", "准时", "延迟", "准时率", "均延迟", "每批延迟",
                     "数量加权", "短缺率", "合格率", "状态"], rows)
    else:
        print("  没有数据。")

    print("\n三、要盯的供应商")
    watch = [s for s in res["suppliers"] if s["status"] == "要盯"]
    if watch:
        for s in watch:
            print(f"  {s['name']}：准时率 {pct(s['rate'])}（{s['judged']} 批），"
                  f"{'、'.join(s['flags'])}")
    else:
        print("  没有供应商低于门槛。")

    print("\n四、延迟批次清单（延迟 / 逾期未到 / 短缺 / 不合格）")
    bad = [d for d in res["rows"] if d["status"] in ("延迟", "逾期未到")
           or d["short"] or d["qc"] == "不合格"]
    bad.sort(key=lambda d: (-(d["delay"] or d["overdue"] or 0), -d["short"]))
    if bad:
        rows = [[d["po"][:14], d["supplier"][:10], d["item"][:14], fmt_d(d["promise"]),
                 fmt_d(d["actual"]) or "未到",
                 d["delay"] if d["delay"] is not None else f"逾期 {d['overdue']}",
                 f"{d['qty']:g}" if d["qty"] is not None else "",
                 f"{d['recv']:g}" if d["recv"] is not None else "",
                 d["qc"]] for d in bad[:12]]
        print_table(["采购单号", "供应商", "物料", "承诺", "实际", "延迟", "订单", "到货", "检验"], rows)
        if len(bad) > 12:
            print(f"  （还有 {len(bad) - 12} 批，见 Excel「问题批次」）")
    else:
        print("  没有延迟、短缺或不合格的批次。")

    print("\n五、按物料看谁老拖")
    items = [s for s in res["items"] if s["status"] == "要盯"][:8]
    if items:
        for s in items:
            print(f"  {s['name']}：准时率 {pct(s['rate'])}，{'、'.join(s['flags'])}")
    else:
        print("  没有物料低于门槛。")

    bad_n = len([p for p in res["problems"] if p[0] == "✘"])
    warn_n = len([p for p in res["problems"] if p[0] == "⚠"])
    print(f"\n数据检查：✘ {bad_n} 条，⚠ {warn_n} 条（明细见 Excel「数据检查」）")
    for p in [p for p in res["problems"] if p[0] == "✘"][:5]:
        print(f"  ✘ {p[1]}：{p[3]}")

    print("\n已生成：")
    print(f"  {xls}")
    print("    7 张表：汇总（指标、延迟分布）、按供应商、按物料、按月、问题批次、批次明细、数据检查")
    print("\n口径：准时率分母是「有承诺日且已到货」的批次；承诺到货日当天到算准时；"
          "无承诺日、在途、逾期未到的都不进分母，单独列。")
    return 0


class _T:
    def __init__(self):
        self.bad = 0

    def eq(self, name, got, want, fmt="{}"):
        ok = got == want
        self.bad += 0 if ok else 1
        print(f"  {'✔' if ok else '✘'} {name}：" + (f"{fmt.format(got)}" if ok
              else f"算出 {fmt.format(got)}，应为 {fmt.format(want)}"))

    def close(self, name, got, want, tol=0.005, fmt="{:,.2f}"):
        ok = got is not None and abs(got - want) <= tol
        self.bad += 0 if ok else 1
        print(f"  {'✔' if ok else '✘'} {name}：" + (f"{fmt.format(got)}" if ok
              else f"算出 {got if got is None else fmt.format(got)}，应为 {fmt.format(want)}"))


def _r(po, sup, item, qty, recv, promise, actual):
    return {"row": 0, "po": po, "supplier": sup, "item": item, "qty": float(qty),
            "recv": None if recv is None else float(recv),
            "promise": promise, "actual": actual, "note": "", "bad": []}


def cmd_check(a=None):
    """手算场景：供应商 A 10 批、准时 8 批、延迟 3 天和 7 天各 1 批。"""
    if a is not None and getattr(a, "file", None):
        print(f"（数据检查并进了 otd 出的「数据检查」表；这里只跑内置手算自检，不看 {a.file}）\n")
    print("自检：供应商准时交付手算场景（供应商 A 共 10 批，准时 8 批，延迟 3 天、7 天各 1 批，"
          "基准日 2026-03-01）")
    D = date
    recs = [
        _r("A-01", "供应商A", "物料X", 100, 100, D(2026, 1, 5), D(2026, 1, 5)),
        _r("A-02", "供应商A", "物料X", 100, 100, D(2026, 1, 8), D(2026, 1, 7)),
        _r("A-03", "供应商A", "物料X", 100, 100, D(2026, 1, 12), D(2026, 1, 12)),
        _r("A-04", "供应商A", "物料Y", 100, 100, D(2026, 1, 15), D(2026, 1, 15)),
        _r("A-05", "供应商A", "物料Y", 100, 100, D(2026, 1, 20), D(2026, 1, 20)),
        _r("A-06", "供应商A", "物料Y", 100, 100, D(2026, 2, 2), D(2026, 2, 1)),
        _r("A-07", "供应商A", "物料Y", 100, 100, D(2026, 2, 6), D(2026, 2, 6)),
        _r("A-08", "供应商A", "物料Z", 100, 100, D(2026, 2, 10), D(2026, 2, 10)),
        _r("A-09", "供应商A", "物料Z", 100, 100, D(2026, 2, 13), D(2026, 2, 16)),
        _r("A-10", "供应商A", "物料Z", 100, 80, D(2026, 2, 20), D(2026, 2, 27)),
        _r("B-01", "供应商B", "物料X", 50, 50, D(2026, 1, 10), D(2026, 1, 10)),
        _r("B-02", "供应商B", "物料X", 50, 50, None, D(2026, 1, 15)),
        _r("C-01", "供应商C", "物料W", 60, 60, D(2026, 1, 5), D(2026, 1, 8)),
        _r("C-02", "供应商C", "物料W", 60, None, D(2026, 2, 1), None),
    ]
    qc = {f"A-{i:02d}": "合格" for i in range(1, 11)}
    qc["A-04"] = "不合格"
    qc["A-10"] = "不合格"
    qc["A-08"] = "未检"
    res = compute(recs, qc, D(2026, 3, 1))
    a_ = [s for s in res["suppliers"] if s["name"] == "供应商A"][0]
    t = _T()

    print("\n[1] 批次准时率（承诺日当天或之前算准时）")
    t.eq("供应商 A 批次数", a_["n"], 10)
    t.eq("已到货、有承诺日的批次", a_["judged"], 10)
    t.eq("准时 8 批", a_["ontime"], 8)
    t.eq("延迟 2 批", a_["late"], 2)
    t.close("批次准时率 = 8 / 10", a_["rate"], 0.80, 1e-9, "{:.1%}")
    t.eq("提前 1 天到（1/7 对 1/8）也算准时", a_["ontime"], 8)

    print("\n[2] 延迟天数")
    t.eq("2/16 对 2/13，延迟 3 天", res["rows"][8]["delay"], 3)
    t.eq("2/27 对 2/20，延迟 7 天", res["rows"][9]["delay"], 7)
    t.close("平均延迟（只算延迟批次）= (3 + 7) / 2", a_["avg_late"], 5.0, 1e-9)
    t.close("每批平均延迟 = (0×8 + 3 + 7) / 10", a_["delay_per"], 1.0, 1e-9)
    t.eq("总延迟天数 10", a_["sum_delay"], 10)
    t.eq("最大延迟 7 天", a_["max_delay"], 7)

    print("\n[3] 按数量加权（权重 = 到货数量：准时 800，延迟 100 + 80）")
    t.close("数量加权准时率 = 800 / 980", a_["w_rate"], 800 / 980, 1e-9, "{:.2%}")
    t.close("数量加权延迟（全部）= (3×100 + 7×80) / 980", a_["w_delay"], 860 / 980, 1e-9)
    t.close("数量加权延迟（只算延迟批）= (300 + 560) / 180", a_["w_delay_late"], 860 / 180, 1e-9)

    print("\n[4] 短缺率 = 短缺件数 / 订单件数")
    t.close("订单合计 10 × 100", a_["order_qty"], 1000)
    t.close("到货合计 980", a_["recv_qty"], 980)
    t.close("短缺 20 件", a_["short"], 20)
    t.close("短缺率 = 20 / 1000", a_["short_rate"], 0.02, 1e-9, "{:.2%}")

    print("\n[5] 承诺日为空不进分母")
    b_ = [s for s in res["suppliers"] if s["name"] == "供应商B"][0]
    t.eq("供应商 B 共 2 批", b_["n"], 2)
    t.eq("无承诺日 1 批", b_["nopromise"], 1)
    t.eq("分母只算 1 批", b_["judged"], 1)
    t.eq("准时率 1 / 1", b_["rate"], 1.0)
    t.eq("无承诺日批次状态", [d["status"] for d in res["rows"] if d["po"] == "B-02"][0], "无承诺日")

    print("\n[6] 来料检验：不合格批次单独算")
    t.eq("供应商 A 检验批次 9（1 批未检）", a_["qc_n"], 9)
    t.eq("不合格 2 批", a_["qc_fail"], 2)
    t.close("批次合格率 = 7 / 9", a_["qc_rate"], 7 / 9, 1e-9, "{:.2%}")
    t.eq("未检 1 批单列", a_["qc_none"], 1)

    print("\n[7] 未到货和延迟分布")
    c_ = [s for s in res["suppliers"] if s["name"] == "供应商C"][0]
    t.eq("供应商 C 在途 / 逾期未到 1 批", c_["transit"], 1)
    t.eq("逾期未到的批次", c_["overdue"], 1)
    t.eq("未到货不进准时率分母", c_["judged"], 1)
    t.eq("供应商 C 准时率 0 / 1", c_["rate"], 0.0)
    t.eq("逾期 28 天（2/1 承诺，3/1 基准）", c_["overdue"] and res["rows"][13]["overdue"], 28)
    bands = dict(res["bands"])
    t.eq("延迟 1–3 天 2 批（A-09、C-01）", bands["延迟 1–3 天"], 2)
    t.eq("延迟 4–7 天 1 批（A-10）", bands["延迟 4–7 天"], 1)
    t.eq("准时 9 批（A 8 + B 1）", bands["准时"], 9)

    print("\n[8] 总体")
    o = res["overall"]
    t.eq("全部 14 批", o["n"], 14)
    t.eq("分母 12 批（A 10 + B 1 + C 1）", o["judged"], 12)
    t.close("总体准时率 = 9 / 12", o["rate"], 0.75, 1e-9, "{:.1%}")

    print("\n[9] 边界")
    t.eq("没有批次时准时率为空", compute([], {}, D(2026, 3, 1))["overall"]["rate"], None)
    t.close("没有批次时短缺率为空", compute([], {}, D(2026, 3, 1))["overall"]["short_rate"] or 0, 0)
    one = compute([_r("X-1", "S", "M", 10, 10, D(2026, 1, 1), D(2026, 1, 1))], {}, D(2026, 3, 1))
    t.eq("只有 1 批时标「样本少」", one["suppliers"][0]["status"], "样本少")
    t.eq("批次太少的提示在 flags 里", "批次太少" in one["suppliers"][0]["flags"], True)

    print(f"\n自检结果：{'全部通过' if t.bad == 0 else f'{t.bad} 项不通过'}")
    return 0 if t.bad == 0 else 2


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = date.today()

    def d(n):
        return today - timedelta(days=int(n))

    # 采购单号, 供应商, 物料, 订单数量, 到货数量, 承诺到货日, 实际到货日
    rows = [
        ("PO-2601", "宏达五金", "M8 螺栓", 5000, 5000, d(60), d(60)),
        ("PO-2602", "宏达五金", "M8 螺栓", 5000, 5000, d(52), d(52)),
        ("PO-2603", "宏达五金", "垫片 8mm", 8000, 8000, d(45), d(43)),
        ("PO-2604", "宏达五金", "垫片 8mm", 8000, 7500, d(38), d(38)),
        ("PO-2605", "宏达五金", "M8 螺栓", 5000, 5000, d(30), d(27)),
        ("PO-2606", "宏达五金", "弹簧垫圈", 6000, 6000, d(24), d(24)),
        ("PO-2607", "宏达五金", "弹簧垫圈", 6000, 6000, d(18), d(18)),
        ("PO-2608", "宏达五金", "M8 螺栓", 5000, 5000, d(12), d(2)),
        ("PO-2609", "恒瑞塑胶", "ABS 外壳", 2000, 2000, d(55), d(55)),
        ("PO-2610", "恒瑞塑胶", "ABS 外壳", 2000, 2000, d(47), d(47)),
        ("PO-2611", "恒瑞塑胶", "PC 面板", 1500, 1500, d(40), d(40)),
        ("PO-2612", "恒瑞塑胶", "PC 面板", 1500, 1400, d(33), d(35)),
        ("PO-2613", "恒瑞塑胶", "ABS 外壳", 2000, 2000, d(26), d(26)),
        ("PO-2614", "恒瑞塑胶", "PC 面板", 1500, 1500, d(19), d(14)),
        ("PO-2615", "恒瑞塑胶", "ABS 外壳", 2000, 2000, d(11), d(11)),
        ("PO-2616", "远东电子", "控制板 V2", 800, 800, d(58), d(58)),
        ("PO-2617", "远东电子", "控制板 V2", 800, 800, d(50), d(45)),
        ("PO-2618", "远东电子", "电源模块", 1200, 1200, d(42), d(42)),
        ("PO-2619", "远东电子", "控制板 V2", 800, 700, d(34), d(34)),
        ("PO-2620", "远东电子", "电源模块", 1200, 1200, d(27), d(21)),
        ("PO-2621", "远东电子", "控制板 V2", 800, 800, d(20), d(20)),
        ("PO-2622", "远东电子", "电源模块", 1200, 1200, d(13), d(13)),
        ("PO-2623", "久安包装", "纸箱 30×20", 3000, 3000, d(56), d(56)),
        ("PO-2624", "久安包装", "纸箱 30×20", 3000, 3000, d(48), d(48)),
        ("PO-2625", "久安包装", "泡沫内衬", 4000, 4000, d(41), d(41)),
        ("PO-2626", "久安包装", "纸箱 30×20", 3000, 3000, d(35), d(35)),
        ("PO-2627", "久安包装", "泡沫内衬", 4000, 4000, d(28), d(28)),
        ("PO-2628", "久安包装", "纸箱 30×20", 3000, 3000, d(21), d(21)),
        ("PO-2629", "久安包装", "泡沫内衬", 4000, 4000, d(14), d(14)),
        ("PO-2630", "宏达五金", "M8 螺栓", 5000, 5000, d(7), None),
        # 故意留的问题
        ("PO-2631", "恒瑞塑胶", "ABS 外壳", 2000, 2200, d(9), d(9)),
        ("PO-2632", "远东电子", "控制板 V2", 800, 800, None, d(5)),
        ("PO-2633", "新元金属", "铝型材 6063", 900, 900, d(6), d(1)),
    ]

    qc = [
        ("PO-2601", "合格"), ("PO-2602", "合格"), ("PO-2603", "合格"), ("PO-2604", "合格"),
        ("PO-2605", "合格"), ("PO-2606", "合格"), ("PO-2607", "合格"), ("PO-2608", "不合格"),
        ("PO-2609", "合格"), ("PO-2610", "合格"), ("PO-2611", "合格"), ("PO-2612", "合格"),
        ("PO-2613", "合格"), ("PO-2614", "合格"), ("PO-2615", "合格"),
        ("PO-2616", "合格"), ("PO-2617", "合格"), ("PO-2618", "合格"), ("PO-2619", "不合格"),
        ("PO-2620", "合格"), ("PO-2621", "合格"), ("PO-2622", "合格"),
        ("PO-2623", "合格"), ("PO-2624", "合格"), ("PO-2625", "合格"), ("PO-2626", "合格"),
        ("PO-2627", "合格"), ("PO-2628", "合格"), ("PO-2629", "合格"), ("PO-2631", "合格"),
        ("PO-2632", "合格"), ("PO-2633", "合格"),
    ]

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "到货记录.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "到货记录.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "到货记录"
    ws["A1"] = "示例到货记录（供应商、物料、单号都是编的，只用来试 otd / check）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["采购单号", "供应商", "物料", "订单数量", "到货数量", "承诺到货日", "实际到货日", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(rows, 3):
        for j, v in enumerate(list(r) + [""], 1):
            c = ws.cell(i, j, v)
            if j in (6, 7):
                c.number_format = "yyyy-mm-dd"
            elif j in (4, 5):
                c.number_format = "#,##0"
    for j, w in enumerate([12, 12, 16, 10, 10, 13, 13, 18], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"

    ws2 = wb.create_sheet("来料检验")
    for j, h in enumerate(["采购单号", "检验结果", "检验日期", "备注"], 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, (po, r) in enumerate(qc, 2):
        ws2.cell(i, 1, po)
        ws2.cell(i, 2, r)
        c = ws2.cell(i, 3, today - timedelta(days=1))
        c.number_format = "yyyy-mm-dd"
        ws2.cell(i, 4, "")
    for j, w in enumerate([12, 10, 13, 18], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    print(f"已存：{out}（两张表：到货记录 {len(rows)} 行、来料检验 {len(qc)} 行）")
    print("这份示例故意留了几处要看的：")
    print("  1. PO-2604 到货 7500，比订单少 500（短缺）")
    print("  2. PO-2608 延迟 10 天到货，PO-2612 延迟 2 天且短装 100")
    print("  3. PO-2619 短装 100 且来料检验不合格；PO-2608 检验不合格")
    print("  4. PO-2630 承诺到货日已过、货还没到（逾期未到）")
    print("  5. PO-2631 到货 2200，比订单多 200（超收）")
    print("  6. PO-2632 承诺到货日空着（无承诺日，不进准时率分母）")
    print("  7. 新元金属只有 1 批（样本太少，不下结论）")
    print("\n接着跑：otd 到货记录.xlsx　和　check")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读到货和检验表、能写准时率 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("日期差、准时率和加权延迟只用标准库算；本技能不需要 Word，也不需要联网。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="so.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("otd", help="出供应商准时交付分析 Excel（汇总、按供应商、按物料、按月、问题批次…）")
    c.add_argument("file", help="到货 / 采购记录所在的 Excel（检验结果可以是同一文件里的另一张表）")
    c.add_argument("--qc", help="来料检验在另一个文件里时指定它")
    c.add_argument("--sheet", help="Excel 里有多张表时指定哪一张到货表")
    c.add_argument("--asof", help="按哪天算逾期未到（默认今天），写 2026-12-05 这样")
    c.add_argument("--min-rate", type=float, default=MIN_RATE,
                   help="准时率门槛，低于它就标「要盯」，默认 0.90")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="自检：用 10 批、准时 8 批的手算场景核对准时率、延迟和短缺率")
    c.add_argument("file", nargs="?", help="（可选）这里只跑自检，不看数据文件")
    c = s.add_parser("sample", help="造一份 33 行到货记录 + 来料检验的示例表，故意留几处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"otd": cmd_otd, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
