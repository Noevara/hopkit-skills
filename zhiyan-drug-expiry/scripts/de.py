"""药品近效期管理：读药品库存（药品名称、规格、批号、生产日期、有效期至、数量、单价、库位、供应商），
按基准日算剩余效期天数，分已过期、90 天内、180 天内、正常四档，算金额、报损金额和近效期金额，
按药品和库位汇总，按同药同规格的有效期给先进先出建议；出近效期台账、预警清单和效期提醒日历。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import hashlib
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

DISCLAIM = ("近效期台账只按表里的有效期和数量算：有效期至以药品包装和批件为准，"
            "报损和销毁按本单位质量管理制度和 GSP 要求执行，本表只做提醒和排序。")

NEAR_DAYS = 90        # 近效期：90 天内
MID_DAYS = 180        # 预警期：180 天内
REMIND_DAYS = (90, 30)

B_OVER = "已过期"
B_NEAR = "90 天内"
B_MID = "180 天内"
B_OK = "正常"
B_NONE = "没填效期"
BUCKETS = [B_OVER, B_NEAR, B_MID, B_OK]
BUCKET_RANK = {B_OVER: 0, B_NEAR: 1, B_MID: 2, B_OK: 3, B_NONE: 4}


ALIASES = {
    "name": ("药品名称", "药名", "药品", "品名", "商品名称", "通用名", "产品名称", "名称"),
    "spec": ("规格", "规格型号", "包装规格", "制剂规格", "剂型规格"),
    "batch": ("批号", "生产批号", "批次", "批次号", "产品批号"),
    "mfg": ("生产日期", "生产日", "制造日期", "生产年月"),
    "exp": ("有效期至", "有效期", "效期至", "失效日期", "到期日期", "到期日", "有效期限",
            "效期", "失效期"),
    "qty": ("数量", "库存数量", "结存数量", "库存", "结存", "在库数量"),
    "price": ("单价", "进价", "采购单价", "成本单价", "单位成本", "成本价"),
    "loc": ("库位", "货位", "仓位", "库房", "存放位置", "存放库位"),
    "supplier": ("供应商", "供货商", "生产厂家", "生产企业", "厂家", "供应商名称"),
    "unit": ("单位", "计量单位", "包装单位"),
    "bucket": ("分档", "效期分档", "效期状态", "状态", "效期分类"),
    "note": ("备注", "说明", "备注说明"),
}

ROLE_ORDER = ["name", "spec", "batch", "mfg", "exp", "qty", "price", "loc", "supplier",
              "unit", "bucket", "note"]

ROLE_NAME = {
    "name": "药品名称", "spec": "规格", "batch": "批号", "mfg": "生产日期", "exp": "有效期至",
    "qty": "数量", "price": "单价", "loc": "库位", "supplier": "供应商", "unit": "单位",
    "bucket": "分档", "note": "备注",
}

DATE_FIELDS = {"mfg": "生产日期", "exp": "有效期至"}

BUCKET_ALIAS = {
    B_OVER: ("已过期", "过期", "失效", "已过效期", "过效期", "作废"),
    B_NEAR: ("90 天内", "90天内", "≤90 天", "90天", "近效期", "90"),
    B_MID: ("180 天内", "180天内", "≤180 天", "180天", "180"),
    B_OK: ("正常", "安全", "充足", "远效期", "正常效期"),
}

ADVICE = {
    B_OVER: "立即下架隔离，走报损/销毁流程，不得销售或使用",
    B_NEAR: "优先出库、联系供应商退换或调拨，促销时优先",
    B_MID: "控制采购，按先进先出安排出库",
    B_OK: "正常周转",
    B_NONE: "补上有效期至，不然算不出剩余效期",
}

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s\u00a0]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers, aliases=None, order=None):
    aliases = aliases or ALIASES
    order = order or ROLE_ORDER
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


def score_sheet(cols):
    return (6 if "exp" in cols else 0) + (4 if "name" in cols else 0) \
        + (2 if "batch" in cols else 0) + (2 if "qty" in cols else 0) \
        + (1 if "price" in cols else 0) + len(cols)


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r)
        sc = score_sheet(cols)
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
    s = s.replace("（", "(").replace("）", ")").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    s = s.replace("元", "").replace("盒", "").replace("瓶", "").replace("袋", "").replace("支", "")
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


def r2(x):
    if x is None:
        return None
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def qty_txt(x):
    if x is None:
        return ""
    return f"{x:,.0f}" if abs(x - round(x)) < 1e-9 else f"{x:,.2f}"


def bucket_of(left):
    if left is None:
        return B_NONE
    if left < 0:
        return B_OVER
    if left <= NEAR_DAYS:
        return B_NEAR
    if left <= MID_DAYS:
        return B_MID
    return B_OK


def user_bucket(v):
    t = norm(v)
    if not t:
        return ""
    for b, als in BUCKET_ALIAS.items():
        for a in als:
            if norm(a) == t:
                return b
    return "?"


# ---------- 解析 ----------

def parse_rows(rows, hrow, cols, today):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        name = str(g("name") or "").strip()
        if name in ("合计", "小计", "总计") or name.startswith("合计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        rec = {"row": i + 1, "bad": []}
        rec["name"] = name
        rec["spec"] = str(g("spec") or "").strip()
        rec["batch"] = str(g("batch") or "").strip()
        rec["loc"] = str(g("loc") or "").strip()
        rec["supplier"] = str(g("supplier") or "").strip()
        rec["unit"] = str(g("unit") or "").strip()
        rec["note"] = str(g("note") or "").strip()
        rec["bucket_user_raw"] = str(g("bucket") or "").strip()
        rec["bucket_user"] = user_bucket(g("bucket"))
        for role, label in DATE_FIELDS.items():
            v = g(role)
            rec[role] = parse_date(v)
            raw = str(v if v is not None else "").strip()
            if raw and rec[role] is None:
                rec["bad"].append((role, raw))
        rec["qty"] = to_num(g("qty"))
        rec["price"] = to_num(g("price"))
        rec["amount"] = r2(rec["qty"] * rec["price"]) \
            if rec["qty"] is not None and rec["price"] is not None else None
        out.append(rec)
    return out


def enrich(rec, today):
    d = dict(rec)
    d["left"] = (rec["exp"] - today).days if rec["exp"] else None
    d["bucket"] = bucket_of(d["left"])
    d["fifo"] = ""
    d["advice"] = ADVICE[d["bucket"]]
    if d["bucket"] == B_OVER:
        d["advice"] = f"已过期 {abs(d['left'])} 天：" + ADVICE[B_OVER]
    return d


def mark_fifo(items):
    groups = {}
    for d in items:
        if d["exp"] is None or (d["left"] is not None and d["left"] < 0):
            continue
        if not (d["qty"] or 0) > 0:
            continue
        groups.setdefault((norm(d["name"]), norm(d["spec"])), []).append(d)
    for g in groups.values():
        if len(g) < 2:
            continue
        g.sort(key=lambda x: x["exp"])
        for i, d in enumerate(g):
            d["fifo"] = "应先出" if i == 0 else f"同规格第 {i + 1} 顺位"


def validate(items, cols):
    prob = []

    def add(lv, d, what, fix):
        prob.append((lv, d["name"] or "（没写药品名）", d["row"], what, fix))

    seen = {}
    for d in items:
        if d["name"] and d["batch"]:
            seen.setdefault((norm(d["name"]), norm(d["batch"])), []).append(d)

    for d in items:
        for role, raw in d["bad"]:
            add("✘", d, f"「{DATE_FIELDS[role]}」认不出日期：{raw}",
                "改成 2027-06-30 这样（或 Excel 日期格式、2027年6月30日、20270630）；"
                "确实没有的留空，别写「无」「待定」「长期」")
        if not d["name"]:
            add("✘", d, "缺药品名称", "每一行都要写药品名称：按药品汇总和先进先出都靠它")
        if d["exp"] is None and not any(b[0] == "exp" for b in d["bad"]):
            add("✘", d, "缺有效期至", "补上有效期至：剩余天数和分档全靠它")
        if d["mfg"] is None and not any(b[0] == "mfg" for b in d["bad"]):
            add("⚠", d, "缺生产日期", "补上生产日期：核对有效期和批号时要用")
        if d["exp"] and d["mfg"] and d["exp"] < d["mfg"]:
            add("✘", d, f"有效期至 {fmt_d(d['exp'])} 早于生产日期 {fmt_d(d['mfg'])}",
                "日期倒挂了：多半是年份写错；按包装上印的有效期至改过来，再算分档")
        if d["name"] and d["batch"] and len(seen.get((norm(d["name"]), norm(d["batch"])), [])) > 1:
            rows = "、".join(str(x["row"]) for x in seen[(norm(d["name"]), norm(d["batch"]))])
            add("✘", d, f"「{d['name']}」批号 {d['batch']} 出现多行（第 {rows} 行）",
                "同一批号一个库位一行：不同库位的拆成多行，确认是同一批就把数量合并")
        if d["qty"] is None:
            add("⚠", d, "数量没填或不是数字", "补上数量（只写数字，别写「100 盒」）；金额和汇总靠它")
        elif d["qty"] < 0:
            add("✘", d, f"数量是 {qty_txt(d['qty'])}，是负数",
                "库存不能是负数：核对是不是盘亏、退库或者把出库当成了入库")
        elif d["qty"] == 0:
            add("⚠", d, "数量是 0", "确认这行是不是已经清空；0 库存的批次可以从台账里删掉")
        if d["price"] is None:
            add("⚠", d, "单价空着或不是数字", "补上单价：金额、报损金额和近效期金额都要用")
        elif d["price"] < 0:
            add("✘", d, f"单价是 {money(d['price'])}，是负数",
                "单价不能是负数：核对是不是把退货价写成了负数")
        if not d["batch"]:
            add("⚠", d, "缺批号", "补上批号：同药同批号排查和先进先出都要用")
        if not d["loc"]:
            add("⚠", d, "缺库位", "补上库位：按库位汇总、去货架找这批药都要用")
        if d["bucket_user"] == "?":
            add("✘", d, f"分档写的是「{d['bucket_user_raw']}」，认不出",
                "分档只能写：已过期、90 天内、180 天内、正常；自己没填就留空，脚本会算")
        elif d["bucket_user"] and d["bucket_user"] != B_NONE:
            if d["exp"] is None:
                add("⚠", d, f"填了分档「{d['bucket_user_raw']}」，但没有有效期至",
                    "补上有效期至；有效期为空的没法核对分档")
            elif d["bucket_user"] != d["bucket"]:
                add("✘", d, f"分档写的是「{d['bucket_user_raw']}」，按有效期算是「{d['bucket']}」",
                    f"有效期至 {fmt_d(d['exp'])}，距基准日 {d['left']} 天；把分档改成「{d['bucket']}」")
        if d["bucket"] == B_OVER:
            add("·", d, f"已过期 {abs(d['left'])} 天，金额 {money(d['amount'])}",
                "从货架上撤下来单独存放，按报损流程处理；确认没混在合格品里")
        elif d["bucket"] == B_NEAR:
            add("·", d, f"还有 {d['left']} 天到期，金额 {money(d['amount'])}",
                "进近效期预警：优先出库，联系供应商退换或调拨")

    order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (order[p[0]], p[2]))
    return prob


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,.]+", str(v))))
                       for i, v in enumerate(r)))


# ---------- 汇总 ----------

def summarize(items):
    st = {}
    for b in BUCKETS + [B_NONE]:
        rows = [d for d in items if d["bucket"] == b]
        st[b] = {
            "n": len(rows),
            "qty": sum(d["qty"] or 0 for d in rows),
            "amt": sum(d["amount"] or 0 for d in rows),
        }
    st["total_n"] = len(items)
    st["total_qty"] = sum(d["qty"] or 0 for d in items)
    st["total_amt"] = sum(d["amount"] or 0 for d in items)
    st["loss_amt"] = st[B_OVER]["amt"]
    st["near_amt"] = st[B_NEAR]["amt"]
    st["mid_amt"] = st[B_MID]["amt"]
    return st


# ---------- Excel ----------

def ledger_xlsx(out, items, today, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    grey = PatternFill("solid", fgColor="EDEDED")
    bold = Font(bold=True)

    st = summarize(items)
    rows = sorted(items, key=lambda d: (BUCKET_RANK[d["bucket"]],
                                        d["exp"] or date(2100, 1, 1), d["name"]))
    wb = Workbook()
    ws = wb.active
    ws.title = "明细"
    ws["A1"] = f"药品近效期台账（基准日 {today.isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"共 {st['total_n']} 个批次、{len({d['name'] for d in items if d['name']})} 个药品："
        f"数量合计 {qty_txt(st['total_qty'])}，库存金额 {money(st['total_amt'])}",
        f"分档：已过期 {st[B_OVER]['n']} 批 / {money(st[B_OVER]['amt'])}，"
        f"90 天内 {st[B_NEAR]['n']} 批 / {money(st[B_NEAR]['amt'])}，"
        f"180 天内 {st[B_MID]['n']} 批 / {money(st[B_MID]['amt'])}，"
        f"正常 {st[B_OK]['n']} 批 / {money(st[B_OK]['amt'])}"
        + (f"，没填效期 {st[B_NONE]['n']} 批" if st[B_NONE]["n"] else ""),
        f"报损金额（已过期）{money(st['loss_amt'])}；"
        f"近效期金额（90 天内）{money(st['near_amt'])}；"
        f"预警期金额（180 天内）{money(st['mid_amt'])}",
    ]
    if meta:
        lines += list(meta)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["序号", "药品名称", "规格", "批号", "生产日期", "有效期至", "剩余天数", "效期分档",
            "数量", "单价", "金额", "库位", "供应商", "先进先出", "建议", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = bold
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 3)
    widths = [5, 22, 16, 13, 11, 11, 8, 10, 9, 10, 12, 10, 16, 11, 38, 18]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    for r, d in enumerate(rows, hrow + 1):
        vals = [r - hrow, d["name"], d["spec"], d["batch"], d["mfg"], d["exp"], d["left"],
                d["bucket"], d["qty"], d["price"], d["amount"], d["loc"], d["supplier"],
                d["fifo"], d["advice"], d["note"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (5, 6):
                c.number_format = "yyyy-mm-dd"
            elif j in (9,):
                c.number_format = "#,##0"
            elif j in (10, 11):
                c.number_format = "#,##0.00"
            if j in (1, 7, 8):
                c.alignment = Alignment(horizontal="center")
        if d["bucket"] == B_OVER:
            for j in (6, 7, 8):
                ws.cell(r, j).fill = red
        elif d["bucket"] == B_NEAR:
            for j in (6, 7, 8):
                ws.cell(r, j).fill = yellow
        elif d["bucket"] == B_MID:
            for j in (7, 8):
                ws.cell(r, j).fill = green
        elif d["bucket"] == B_NONE:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = grey
        if d["fifo"] == "应先出":
            ws.cell(r, 14).fill = yellow

    def table_sheet(title, head, rows_, widths_, int_cols=(), money_cols=()):
        sh = wb.create_sheet(title)
        for j, h in enumerate(head, 1):
            c = sh.cell(1, j, h)
            c.font = bold
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        sh.freeze_panes = "B2"
        for j, w in enumerate(widths_, 1):
            sh.column_dimensions[get_column_letter(j)].width = w
        for r, vals in enumerate(rows_, 2):
            for j, v in enumerate(vals, 1):
                c = sh.cell(r, j, v)
                if isinstance(v, date):
                    c.number_format = "yyyy-mm-dd"
                elif j in int_cols:
                    c.number_format = "#,##0"
                elif j in money_cols:
                    c.number_format = "#,##0.00"
        return sh

    # 按药品（同药同规格一组，方便看先进先出）
    head_d = ["药品名称", "规格", "批次数", "数量合计", "金额合计", "已过期金额", "90 天内金额",
              "180 天内金额", "正常金额", "最近到期日", "应先出批号", "处理建议"]
    keys = sorted({(d["name"], d["spec"]) for d in items if d["name"]},
                  key=lambda k: (k[0], k[1]))
    rows_d = []
    for name, spec in keys:
        g = [d for d in items if d["name"] == name and d["spec"] == spec]
        exp_dates = [d["exp"] for d in g if d["exp"]]
        first = next((d["batch"] for d in sorted(g, key=lambda x: x["exp"] or date(2100, 1, 1))
                      if d["fifo"] == "应先出"), "")
        over = sum(d["amount"] or 0 for d in g if d["bucket"] == B_OVER)
        near = sum(d["amount"] or 0 for d in g if d["bucket"] == B_NEAR)
        mid = sum(d["amount"] or 0 for d in g if d["bucket"] == B_MID)
        ok = sum(d["amount"] or 0 for d in g if d["bucket"] == B_OK)
        worst = min((d["bucket"] for d in g), key=lambda b: BUCKET_RANK[b])
        rows_d.append([name, spec, len(g), sum(d["qty"] or 0 for d in g),
                       sum(d["amount"] or 0 for d in g), over, near, mid, ok,
                       min(exp_dates) if exp_dates else None, first, ADVICE[worst]])
    rows_d.sort(key=lambda r: (-(r[5] + r[6]), r[0]))
    table_sheet("按药品", head_d, rows_d,
                [22, 16, 8, 10, 12, 12, 12, 12, 12, 12, 13, 38],
                int_cols=(3, 4), money_cols=(5, 6, 7, 8, 9))

    # 按库位
    head_l = ["库位", "批次数", "药品数", "数量合计", "金额合计", "已过期金额", "90 天内金额",
              "180 天内金额", "近期批次数"]
    locs = sorted({d["loc"] for d in items})
    rows_l = []
    for loc in locs:
        g = [d for d in items if d["loc"] == loc]
        rows_l.append([loc or "（没写库位）", len(g), len({d["name"] for d in g if d["name"]}),
                       sum(d["qty"] or 0 for d in g), sum(d["amount"] or 0 for d in g),
                       sum(d["amount"] or 0 for d in g if d["bucket"] == B_OVER),
                       sum(d["amount"] or 0 for d in g if d["bucket"] == B_NEAR),
                       sum(d["amount"] or 0 for d in g if d["bucket"] == B_MID),
                       sum(1 for d in g if d["bucket"] in (B_OVER, B_NEAR))])
    rows_l.sort(key=lambda r: (-r[4], r[0]))
    table_sheet("按库位", head_l, rows_l, [14, 8, 8, 10, 12, 12, 12, 12, 10],
                int_cols=(2, 3, 4, 9), money_cols=(5, 6, 7, 8))

    # 报损汇总
    sh = wb.create_sheet("报损汇总")
    sh["A1"] = "分档汇总"
    sh["A1"].font = Font(bold=True, size=12)
    head_b = ["分档", "批次数", "数量合计", "金额", "占库存金额"]
    for j, h in enumerate(head_b, 1):
        c = sh.cell(2, j, h)
        c.font = bold
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    total_amt = st["total_amt"] or 1
    r0 = 3
    for b in BUCKETS + [B_NONE]:
        vals = [b, st[b]["n"], st[b]["qty"], st[b]["amt"], st[b]["amt"] / total_amt]
        for j, v in enumerate(vals, 1):
            c = sh.cell(r0, j, v)
            if j == 3:
                c.number_format = "#,##0"
            elif j == 4:
                c.number_format = "#,##0.00"
            elif j == 5:
                c.number_format = "0.0%"
        if b == B_OVER:
            for j in range(1, 6):
                sh.cell(r0, j).fill = red
        elif b == B_NEAR:
            for j in range(1, 6):
                sh.cell(r0, j).fill = yellow
        r0 += 1
    for j, w in enumerate([14, 9, 12, 14, 12], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    miss = [d for d in items if d["bucket"] == B_OVER and d["amount"] is None]
    if miss:
        sh.cell(r0, 1, f"注：已过期里有 {len(miss)} 批没填单价"
                       f"（{'、'.join(d['batch'] or d['name'] for d in miss)}），"
                       f"金额没算进报损总额，补上单价后重新跑")
        r0 += 1

    r0 += 1
    sh.cell(r0, 1, "报损清单（已过期，按金额从大到小）").font = Font(bold=True, size=12)
    r0 += 1
    head_x = ["药品名称", "规格", "批号", "有效期至", "过期天数", "数量", "单价", "金额", "库位", "建议"]
    for j, h in enumerate(head_x, 1):
        c = sh.cell(r0, j, h)
        c.font = bold
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    r0 += 1
    expired = sorted([d for d in items if d["bucket"] == B_OVER],
                     key=lambda d: -(d["amount"] or 0))
    if expired:
        for d in expired:
            vals = [d["name"], d["spec"], d["batch"], d["exp"], abs(d["left"]), d["qty"],
                    d["price"], d["amount"], d["loc"],
                    "立即下架隔离，按报损/销毁流程处理，不得销售或使用"]
            for j, v in enumerate(vals, 1):
                c = sh.cell(r0, j, v)
                if j == 4:
                    c.number_format = "yyyy-mm-dd"
                elif j in (6,):
                    c.number_format = "#,##0"
                elif j in (7, 8):
                    c.number_format = "#,##0.00"
            r0 += 1
    else:
        sh.cell(r0, 1, "没有已过期的批次")
        r0 += 1
    for j, w in enumerate([22, 16, 13, 11, 9, 9, 10, 12, 10, 46], 1):
        sh.column_dimensions[get_column_letter(j)].width = w

    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    from openpyxl.worksheet.properties import PageSetupProperties
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    wb.save(str(out))
    return st


def alert_xlsx(out, items, today, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")

    rows = [d for d in items if d["bucket"] in (B_OVER, B_NEAR, B_MID)]
    rows.sort(key=lambda d: (BUCKET_RANK[d["bucket"]],
                             -(d["amount"] or 0), d["exp"] or date(2100, 1, 1)))
    wb = Workbook()
    ws = wb.active
    ws.title = "预警清单"
    ws["A1"] = f"药品效期预警清单（基准日 {today.isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    n_over = sum(1 for d in rows if d["bucket"] == B_OVER)
    n_near = sum(1 for d in rows if d["bucket"] == B_NEAR)
    n_mid = sum(1 for d in rows if d["bucket"] == B_MID)
    lines = [
        f"共 {len(rows)} 批：已过期 {n_over} 批、90 天内 {n_near} 批、180 天内 {n_mid} 批；"
        f"已过期金额 {money(sum(d['amount'] or 0 for d in rows if d['bucket'] == B_OVER))}，"
        f"90 天内金额 {money(sum(d['amount'] or 0 for d in rows if d['bucket'] == B_NEAR))}",
        "按「分档 → 金额」排序：先处理已过期，再处理 90 天内金额大的批次。",
    ]
    if meta:
        lines += list(meta)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["优先级", "分档", "药品名称", "规格", "批号", "有效期至", "剩余天数", "数量", "单价",
            "金额", "库位", "供应商", "建议"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 3)
    for j, w in enumerate([7, 10, 22, 16, 13, 11, 8, 9, 10, 12, 10, 16, 44], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    for r, d in enumerate(rows, hrow + 1):
        vals = [r - hrow, d["bucket"], d["name"], d["spec"], d["batch"], d["exp"], d["left"],
                d["qty"], d["price"], d["amount"], d["loc"], d["supplier"], d["advice"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j == 6:
                c.number_format = "yyyy-mm-dd"
            elif j == 8:
                c.number_format = "#,##0"
            elif j in (9, 10):
                c.number_format = "#,##0.00"
            if j in (1, 7):
                c.alignment = Alignment(horizontal="center")
        fill = red if d["bucket"] == B_OVER else (yellow if d["bucket"] == B_NEAR else None)
        if fill:
            for j in (2, 6, 7):
                ws.cell(r, j).fill = fill
    if not rows:
        ws.cell(hrow + 1, 1, "没有已过期或 180 天内到期的批次")
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    from openpyxl.worksheet.properties import PageSetupProperties
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    wb.save(str(out))
    return len(rows)


# ---------- 日历 ----------

def ics_esc(s):
    return (str(s).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,")
            .replace("\r\n", "\\n").replace("\n", "\\n"))


def ics_fold(line):
    if len(line.encode("utf-8")) <= 75:
        return line
    out, cur, n = [], "", 0
    for ch in line:
        bl = len(ch.encode("utf-8"))
        if n + bl > 73:
            out.append(cur)
            cur, n = "", 1
        cur += ch
        n += bl
    out.append(cur)
    return "\r\n ".join(out)


def ics_uid(kind, name, batch, day):
    raw = f"{kind}|{name}|{batch}|{day.isoformat()}"
    return hashlib.md5(raw.encode("utf-8")).hexdigest()[:24] + "@hopkit"


def write_ics(out, events):
    stamp = datetime.now().strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Hopkit//药品效期 提醒//CN",
             "CALSCALE:GREGORIAN", "METHOD:PUBLISH", "X-WR-CALNAME:药品效期提醒"]
    seen = set()
    for ev in events:
        d = ev["date"]
        uid = ics_uid(ev["kind"], ev["name"], ev["batch"], d)
        if uid in seen:
            continue
        seen.add(uid)
        lines += [
            "BEGIN:VEVENT",
            f"UID:{uid}",
            f"DTSTAMP:{stamp}",
            f"DTSTART;VALUE=DATE:{d.strftime('%Y%m%d')}",
            f"DTEND;VALUE=DATE:{(d + timedelta(days=1)).strftime('%Y%m%d')}",
            f"SUMMARY:{ics_esc(ev['summary'])}",
            f"DESCRIPTION:{ics_esc(ev['desc'])}",
            f"CATEGORIES:{ics_esc(ev['kind'])}",
            "TRANSP:TRANSPARENT",
            "BEGIN:VALARM",
            "ACTION:DISPLAY",
            "TRIGGER:PT9H",
            f"DESCRIPTION:{ics_esc(ev['summary'])}",
            "END:VALARM",
            "END:VEVENT",
        ]
    lines.append("END:VCALENDAR")
    out.write_bytes(("\r\n".join(ics_fold(x) for x in lines) + "\r\n").encode("utf-8"))


def build_events(items, today):
    ev = []
    for d in items:
        if d["exp"] is None or d["left"] is None or d["left"] < 0:
            continue
        if not (d["qty"] or 0) > 0:
            continue
        for n in REMIND_DAYS:
            rd = max(d["exp"] - timedelta(days=n), today) if d["left"] <= n \
                else d["exp"] - timedelta(days=n)
            ev.append({
                "kind": f"效期提醒-{n}天",
                "name": d["name"], "batch": d["batch"], "date": rd,
                "summary": f"效期提醒：{d['name']} {d['spec']} 批号 {d['batch']} 还剩 {d['left']} 天",
                "desc": (f"有效期至 {fmt_d(d['exp'])}｜剩余 {d['left']} 天｜分档 {d['bucket']}｜"
                         f"数量 {qty_txt(d['qty'])}｜金额 {money(d['amount'])}｜"
                         f"库位 {d['loc'] or '—'}｜{ADVICE[d['bucket']]}"),
            })
    ev.sort(key=lambda x: (x["date"], x["name"], x["batch"]))
    out, seen = [], set()
    for e in ev:
        uid = ics_uid(e["kind"], e["name"], e["batch"], e["date"])
        if uid in seen:
            continue
        seen.add(uid)
        out.append(e)
    return out


# ---------- 命令 ----------

def base_date(a):
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError("--today 要写成 2026-12-05 这样")
        return d
    return date.today()


def pick_sheet(sheets):
    best = None
    for name, rows in sheets:
        hrow, cols = find_header(rows)
        if hrow is None:
            continue
        sc = score_sheet(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f, getattr(a, "sheet", None))
    best = pick_sheet(sheets)
    if best is None:
        raise hk.UserError("没认出库存表：表头至少要有 药品名称 和 有效期至 两列，表头放在前几行，别合并单元格")
    _, sheet, rows, hrow, cols = best
    if "name" not in cols:
        raise hk.UserError("没认出「药品名称」列：表头写上 药品名称 / 药名 / 品名")
    if "exp" not in cols:
        raise hk.UserError("没认出「有效期至」列：剩余天数和分档都靠它，表头写成 有效期至 / 失效日期")
    recs = parse_rows(rows, hrow, cols, base_date(a))
    if not recs:
        raise hk.UserError("表头认出来了，但一行库存也没读到：检查是不是从表头下面就开始空着")
    today = base_date(a)
    items = [enrich(r, today) for r in recs]
    mark_fifo(items)
    prob = validate(items, cols)
    return f, sheet, cols, items, prob, today


def cmd_ledger(a):
    f, sheet, cols, items, prob, today = load(a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "近效期台账.xlsx")
    alerts = hk.new_path(out_dir / "预警清单.xlsx")
    ics = hk.new_path(out_dir / "效期提醒.ics")

    meta = [f"数据来源：{f.name}（工作表「{sheet}」）；按 {today.isoformat()} 算，表改过之后要重新跑。"]
    st = ledger_xlsx(xls, items, today, meta)
    n_alert = alert_xlsx(alerts, items, today, meta)
    events = build_events(items, today)
    write_ics(ics, events)

    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]

    print(f"读表：{f.name}（工作表「{sheet}」）　{len(items)} 个批次")
    print(f"基准日 {today.isoformat()}　库存金额 {money(st['total_amt'])}")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))

    print(f"\n一、效期分档（已过期 {st[B_OVER]['n']}、90 天内 {st[B_NEAR]['n']}、"
          f"180 天内 {st[B_MID]['n']}、正常 {st[B_OK]['n']}"
          + (f"、没填效期 {st[B_NONE]['n']}" if st[B_NONE]["n"] else "") + "）")
    print(f"  报损金额（已过期）{money(st['loss_amt'])}；"
          f"近效期金额（90 天内）{money(st['near_amt'])}；"
          f"预警期金额（180 天内）{money(st['mid_amt'])}")

    top = sorted([d for d in items if d["bucket"] in (B_OVER, B_NEAR)],
                 key=lambda d: (BUCKET_RANK[d["bucket"]], -(d["amount"] or 0)))[:10]
    print(f"\n二、先处理这些批次（已过期 + 90 天内，按分档和金额排，共 "
          f"{sum(1 for d in items if d['bucket'] in (B_OVER, B_NEAR))} 批）")
    if top:
        rows = [[d["name"][:14], d["spec"][:12], d["batch"], fmt_d(d["exp"]), d["left"],
                 d["bucket"], qty_txt(d["qty"]), money(d["amount"]), d["loc"] or "—"]
                for d in top]
        print_table(["药品", "规格", "批号", "有效期至", "剩余", "分档", "数量", "金额", "库位"], rows)
    else:
        print("  没有已过期或 90 天内到期的批次。")

    fifo = [d for d in items if d["fifo"] == "应先出"]
    print(f"\n三、先进先出（同药品同规格按有效期排，标「应先出」的 {len(fifo)} 批）")
    if fifo:
        for d in fifo[:10]:
            print(f"  {d['name']} {d['spec']}｜批号 {d['batch']}｜有效期至 {fmt_d(d['exp'])}"
                  f"（还剩 {d['left']} 天）｜库位 {d['loc'] or '—'}｜数量 {qty_txt(d['qty'])}")

    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条" + ("（先跑 check 看怎么改）" if bad else ""))
    print("\n已生成：")
    print(f"  {xls}")
    print("    4 张表：明细（带剩余天数、分档、标色、先进先出建议）、按药品、按库位、报损汇总")
    print(f"  {alerts}")
    print(f"    {n_alert} 批预警：已过期、90 天内、180 天内，按分档和金额排序")
    print(f"  {ics}")
    print(f"    {len(events)} 条日历：到期前 90 天、30 天各一条（已过期的在报损清单里）")
    print("\n提醒只放今天以后的；库存或效期改过之后重新跑一次。")
    return 0


def cmd_check(a):
    f, sheet, cols, items, prob, today = load(a)
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    info = [p for p in prob if p[0] == "·"]

    print(f"药品效期数据检查：{f.name}（工作表「{sheet}」）　{len(items)} 个批次　"
          f"基准日 {today.isoformat()}")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    for role in ("name", "exp"):
        if role not in cols:
            print(f"  ✘ 缺列：{ROLE_NAME[role]}")
    print()

    def dump(items_, tag, head):
        if not items_:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items_)}）")
        for i, (lv, name, rn, what, fix) in enumerate(items_, 1):
            print(f"  {i}. {name}（第 {rn} 行）　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话剩余天数、分档和报损金额都会算错")
    print()
    dump(warn, "⚠", "留意：日期、数量或单价对不上")
    print()
    dump(info, "·", "看情况：提前知道总比过期了才发现好")

    print(f"\n合计：{len(items)} 个批次，✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 ledger；不然报损金额和预警清单都不可信。")
    else:
        print("✘ 没有；可以跑 ledger 出近效期台账和效期提醒。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = base_date(a)

    def d(n):
        return today + timedelta(days=int(n))

    # 药品名称, 规格, 批号, 生产日期(相对), 有效期至(相对), 数量, 单价, 库位, 供应商, 分档, 单位
    rows = [
        ("阿莫西林胶囊", "0.25g×24粒", "A240901", -270, 45, 180, 18.5, "A-01-03", "国药控股", "正常", "盒"),
        ("阿莫西林胶囊", "0.25g×24粒", "A250302", -120, 300, 240, 18.5, "A-01-04", "国药控股", "正常", "盒"),
        ("阿莫西林胶囊", "0.25g×24粒", "A250620", -90, 720, 300, 18.5, "A-01-05", "上海医药", "正常", "盒"),
        ("头孢克肟片", "0.1g×12片", "T250105", -220, 120, 90, 32.0, "A-02-01", "华润医药", "180 天内", "盒"),
        ("头孢克肟片", "0.1g×12片", "T241220", -300, -3, 40, 32.0, "A-02-01", "华润医药", "已过期", "盒"),
        ("头孢克肟片", "0.1g×12片", "T250201", -180, "2027.13.05", 60, 32.0, "A-02-02", "华润医药", "", "盒"),
        ("布洛芬缓释胶囊", "0.3g×20粒", "B250410", -150, 78, 150, 21.0, "B-01-02", "国药控股", "90 天内", "盒"),
        ("布洛芬缓释胶囊", "0.3g×20粒", "B250615", -80, 400, 200, 21.0, "B-01-03", "上海医药", "正常", "盒"),
        ("布洛芬缓释胶囊", "0.3g×20粒", "B250801", -50, 900, 260, 21.0, "B-01-04", "国药控股", "正常", "盒"),
        ("奥美拉唑肠溶胶囊", "20mg×14粒", "O250301", -200, 150, 120, 26.0, "B-02-01", "华润医药", "180 天内", "盒"),
        ("奥美拉唑肠溶胶囊", "20mg×14粒", "O250505", -100, 540, -20, 26.0, "B-02-02", "华润医药", "正常", "盒"),
        ("蒙脱石散", "3g×10袋", "M250210", -240, -120, 80, None, "C-01-01", "国药控股", "已过期", "盒"),
        ("蒙脱石散", "3g×10袋", "M250701", -60, 178, 160, 15.8, "C-01-02", "上海医药", "180 天内", "盒"),
        ("蒙脱石散", "3g×10袋", "M250901", -30, 800, 200, 15.8, "C-01-03", "上海医药", "正常", "盒"),
        ("氯雷他定片", "10mg×6片", "L250820", -50, -80, 30, 12.6, "C-02-01", "华润医药", "已过期", "盒"),
        ("氯雷他定片", "10mg×6片", "L250601", -150, 90, 110, 12.6, "C-02-02", "华润医药", "90 天内", "盒"),
        ("氯雷他定片", "10mg×6片", "L250901", -30, 1000, 150, 12.6, "C-02-03", "国药控股", "正常", "盒"),
        ("二甲双胍片", "0.5g×48片", "G250401", -180, 120, 300, 9.8, "D-01-01", "国药控股", "180 天内", "盒"),
        ("二甲双胍片", "0.5g×48片", "G250801", -60, 600, 500, 9.8, "D-01-02", "国药控股", "正常", "盒"),
        ("二甲双胍片", "0.5g×48片", "G250901", -30, 1000, 400, 9.8, "D-01-03", "上海医药", "正常", "盒"),
        ("维生素C片", "100mg×100片", "V241101", -400, -35, 60, 6.5, "D-02-01", "上海医药", "已过期", "瓶"),
        ("维生素C片", "100mg×100片", "V250401", -180, 178, 90, 6.5, "D-02-01", "上海医药", "180 天内", "瓶"),
        ("维生素C片", "100mg×100片", "V250401", -180, 178, 45, 6.5, "D-02-02", "上海医药", "180 天内", "瓶"),
        ("维生素C片", "100mg×100片", "V250801", -50, 900, 120, 6.5, "D-02-03", "国药控股", "正常", "瓶"),
        ("阿托伐他汀钙片", "20mg×7片", "At250601", -140, 700, 200, 28.9, "E-01-01", "国药控股", "正常", "盒"),
        ("硝苯地平控释片", "30mg×7片", "N250702", -120, 650, 180, 34.5, "E-01-02", "华润医药", "正常", "盒"),
    ]

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "药品库存.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "药品库存.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "库存"
    ws["A1"] = "示例药品库存（药名、批号、日期都是编的，只用来试 check / ledger）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["药品名称", "规格", "批号", "生产日期", "有效期至", "数量", "单价", "库位", "供应商",
            "分档", "单位", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(rows, 3):
        name, spec, batch, mfg, exp, qty, price, loc, sup, bucket, unit = r
        vals = [name, spec, batch,
                mfg if isinstance(mfg, str) else d(mfg),
                exp if isinstance(exp, str) else d(exp),
                qty, price, loc, sup, bucket, unit, ""]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j in (4, 5) and not isinstance(v, str):
                c.number_format = "yyyy-mm-dd"
            elif j in (6,):
                c.number_format = "#,##0"
            elif j == 7:
                c.number_format = "#,##0.00"
    for j, w in enumerate([20, 16, 13, 11, 11, 8, 9, 10, 14, 10, 7, 16], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"

    wb.save(str(out))

    print(f"已存：{out}（工作表「库存」）")
    print(f"这份示例有 {len(rows)} 行库存，故意留了 6 处问题，用来试 check 能不能找出来：")
    print("  1. 氯雷他定片 L250820：有效期至早于生产日期（日期倒挂）")
    print("  2. 维生素C片 V250401 出现两行（同药品同批号）")
    print("  3. 奥美拉唑肠溶胶囊 O250505：数量是 -20（负数）")
    print("  4. 蒙脱石散 M250210：单价空着")
    print("  5. 头孢克肟片 T250201：有效期至写成「2027.13.05」，认不出")
    print("  6. 阿莫西林胶囊 A240901：分档写「正常」，按有效期算其实是 90 天内")
    print("  另：已过期 4 批、90 天内 3 批、180 天内 6 批；阿莫西林、布洛芬、二甲双胍"
          "等同规格多批次会给出「应先出」。")
    print("\n接着跑：check 药品库存.xlsx　和　ledger 药品库存.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读库存表、能写近效期台账和预警清单")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("日历 .ics 是手写的，只用标准库，不需要额外装包。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="de.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("ledger", help="出近效期台账 Excel、预警清单和效期提醒日历")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算（默认今天），试数据时用")
    c = s.add_parser("check", help="查库存表：日期、批号重复、数量、单价、分档")
    c.add_argument("file")
    c.add_argument("--sheet")
    c.add_argument("--today", help="按哪天算（默认今天）")
    c = s.add_parser("sample", help="造一份 26 行药品库存示例表，故意留 6 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="按哪天算（默认今天）")
    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
