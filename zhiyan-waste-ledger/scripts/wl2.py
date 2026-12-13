"""危废管理台账：读危废产生记录（日期、入库日期、废物名称、废物代码、产生量、单位、产生部门、
贮存位置）和转移记录（日期、废物代码、转移量、接收单位、联单号、运输单位），按代码汇总累计产生、
累计转移和当前贮存（产生 − 转移），按入库批次和贮存期限（默认 1 年，--limit 可改）算超期贮存量和
超期天数；出《危废管理台账.xlsx》（产生台账、转移台账、库存汇总、超期清单）、《危废月报.md》
（本月产生/转移/库存、超期提醒）和《联单核对表.xlsx》；另查联单号重复或缺失、转移量大于贮存量、
代码格式、单位不一致（千克/吨混用）、接收单位缺失。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

DISCLAIM = ("台账按表里的记录和单位算，不做单位换算：同一废物代码既有千克又有吨的，先统一单位再跑，"
            "脚本只报不换。危废的分类、代码、贮存期限和联单管理以《国家危险废物名录》《危险废物贮存污染"
            "控制标准》和当地生态环境部门的要求为准。")

HEAD_FILL = "DCE6F1"
WARN_FILL = "FFEB9C"
BAD_FILL = "FFC7CE"
GREY_FILL = "EDEDED"

EXCLUDE = ("合计", "小计", "总计", "备注", "说明", "序号")

GEN_ALIASES = {
    "date": ("产生日期", "日期", "产生时间", "记录日期", "台账日期"),
    "in_date": ("入库日期", "入库时间", "入库日", "入库存日期", "暂存入库日期", "入库"),
    "name": ("废物名称", "危废名称", "名称", "废物", "废物类别名称"),
    "code": ("废物代码", "危废代码", "代码", "废物类别", "类别代码", "hw代码", "废物编号"),
    "qty": ("产生量", "数量", "重量", "产生数量", "产生重量", "本批产生量"),
    "unit": ("单位", "计量单位", "产生单位"),
    "dept": ("产生部门", "部门", "产生车间", "车间", "产生单位", "产废部门"),
    "loc": ("贮存位置", "贮存地点", "存放位置", "存放地点", "暂存库", "库位", "贮存场所", "仓库"),
}
GEN_ORDER = ["date", "in_date", "name", "code", "qty", "unit", "dept", "loc"]
GEN_NAME = {"date": "产生日期", "in_date": "入库日期", "name": "废物名称", "code": "废物代码",
            "qty": "产生量", "unit": "单位", "dept": "产生部门", "loc": "贮存位置"}

TR_ALIASES = {
    "date": ("转移日期", "日期", "出库日期", "转移时间", "处置日期"),
    "name": ("废物名称", "危废名称", "名称", "废物"),
    "code": ("废物代码", "危废代码", "代码", "废物类别", "类别代码", "hw代码"),
    "qty": ("转移量", "数量", "转移数量", "转移重量", "重量", "出库量"),
    "unit": ("单位", "计量单位"),
    "receiver": ("接收单位", "接收方", "处置单位", "接收单位名称", "委托处置单位", "接收"),
    "carrier": ("运输单位", "承运单位", "运输公司", "承运方", "运输单位名称"),
    "manifest": ("联单号", "转移联单号", "联单编号", "联单号码", "电子联单号", "联单"),
}
TR_ORDER = ["date", "name", "code", "qty", "unit", "receiver", "carrier", "manifest"]
TR_NAME = {"date": "转移日期", "name": "废物名称", "code": "废物代码", "qty": "转移量", "unit": "单位",
           "receiver": "接收单位", "carrier": "运输单位", "manifest": "联单号"}

UNIT_MAP = {
    "千克": "千克", "公斤": "千克", "kg": "千克", "㎏": "千克", "千克(kg)": "千克", "公斤(kg)": "千克",
    "吨": "吨", "t": "吨", "吨(t)": "吨", "公吨": "吨",
    "升": "升", "l": "升", "公升": "升",
    "立方米": "立方米", "m3": "立方米", "m³": "立方米", "方": "立方米",
    "桶": "桶", "个": "个", "只": "只",
}

CODE_RE = re.compile(r"^HW\d{2}(-\d{3}-\d{3}-\d{2})?$")
CODE8_RE = re.compile(r"^\d{3}-\d{3}-\d{2}$")
DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)
EPS = 1e-9


# ---------- 通用小工具 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "").replace("*", "").replace("＊", "")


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


def num(x, nd=3):
    if x is None:
        return ""
    v = round(float(x), nd)
    if abs(v - int(v)) < 1e-9:
        return str(int(round(v)))
    return f"{v:.{nd}f}".rstrip("0").rstrip(".")


def fmt_d(d):
    return "" if d is None else d.isoformat()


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
    s = str(v).strip().replace("　", " ")
    if not s:
        return None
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


def parse_month(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (datetime, date)):
        return v.year, v.month
    s = str(v).strip()
    m = re.search(r"(\d{4})\s*[-/.年]?\s*(\d{1,2})", s)
    if not m:
        return None
    y, mo = int(m.group(1)), int(m.group(2))
    return (y, mo) if 1 <= mo <= 12 and 1990 <= y <= 2100 else None


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace(" ", "").replace("　", "")
    s = s.replace("（", "(").replace("）", ")")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--"):
        return None
    s = re.sub(r"\([^)]*\)", "", s)
    s = s.replace("千克", "").replace("公斤", "").replace("吨", "").replace("kg", "").replace("KG", "")
    s = s.replace("t", "").replace("T", "").replace("升", "").replace("L", "")
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)", s)
    return float(m.group(1)) if m else None


def add_months(d, n):
    y, m = divmod(d.month - 1 + int(n), 12)
    y += d.year
    m += 1
    for day in (d.day, 30, 29, 28):
        try:
            return date(y, m, day)
        except ValueError:
            continue
    return date(y, m, 1)


def month_end(y, m):
    return add_months(date(y, m, 1), 1) - timedelta(days=1)


def norm_unit(u):
    s = str(u or "").strip()
    s = re.sub(r"[（(][^）)]*[）)]", "", s).strip()
    if not s:
        return ""
    key = s.lower() if s.lower() in UNIT_MAP else s
    return UNIT_MAP.get(key, UNIT_MAP.get(s, s))


def code_ok(c):
    s = str(c or "").strip()
    return bool(CODE_RE.match(s) or CODE8_RE.match(s))


# ---------- 表头 ----------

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
            if i in used or not h or any(t in h for t in EXCLUDE):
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


def find_header(rows, aliases, order, key):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r or [], aliases, order)
        score = len(cols) + (3 if key in cols else 0)
        if score > best[0]:
            best = (score, i, cols)
    return best[1], best[2]


def read_rows(f, sheet, aliases, order, key, what):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        import csv
        import io
        return [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)], "CSV"
    if suffix == ".xls":
        raise hk.UserError(f"{f.name} 是老 .xls：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"{f.name} 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        if sheet:
            if sheet not in wb.sheetnames:
                raise hk.UserError(f"{f.name} 里没有叫「{sheet}」的表；有：{'、'.join(wb.sheetnames)}")
            names = [sheet]
        else:
            names = list(wb.sheetnames)
        best = None
        for name in names:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if not rows:
                continue
            if len(rows) > 20000:
                rows = rows[:20000]
            _, cols = find_header(rows, aliases, order, key)
            score = len(cols) + (3 if key in cols else 0)
            if best is None or score > best[0]:
                best = (score, name, rows)
        if best is None:
            raise hk.UserError(f"{f.name} 是空的")
        if key not in find_header(best[2], aliases, order, key)[1]:
            raise hk.UserError(f"{f.name} 里没认出{what}的「{aliases[key][0]}」列："
                               f"表头放在前几行，别合并单元格")
        return best[2], best[1]
    finally:
        wb.close()


# ---------- 读两张表 ----------

def load_gen(f, sheet=None):
    rows, sheet = read_rows(f, sheet, GEN_ALIASES, GEN_ORDER, "code", "危废产生记录")
    hrow, cols = find_header(rows, GEN_ALIASES, GEN_ORDER, "code")
    if "qty" not in cols:
        raise hk.UserError(f"{f.name} 里没认出「产生量」列：表头写成 产生量 / 数量 / 重量")
    items = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        code = str(g("code") or "").strip()
        if code in ("合计", "小计", "总计") or code.startswith("合计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        raw_d, raw_in = g("date"), g("in_date")
        d, din = parse_date(raw_d), parse_date(raw_in)
        bad = []
        if str(raw_d if raw_d is not None else "").strip() and d is None:
            bad.append(("date", str(raw_d).strip()))
        if str(raw_in if raw_in is not None else "").strip() and din is None:
            bad.append(("in_date", str(raw_in).strip()))
        items.append({
            "row": i + 1, "date": d, "in_date": din or d, "raw_in": raw_in,
            "name": str(g("name") or "").strip(), "code": code,
            "qty": to_num(g("qty")), "qty_raw": g("qty"),
            "unit_raw": g("unit"), "unit": norm_unit(g("unit")),
            "dept": str(g("dept") or "").strip(), "loc": str(g("loc") or "").strip(),
            "bad": bad,
        })
    if not items:
        raise hk.UserError("产生记录里一条也没读到：检查是不是表头下面直接空着")
    return items, cols, sheet


def load_trans(f, sheet=None):
    rows, sheet = read_rows(f, sheet, TR_ALIASES, TR_ORDER, "code", "危废转移记录")
    hrow, cols = find_header(rows, TR_ALIASES, TR_ORDER, "code")
    if "qty" not in cols:
        raise hk.UserError(f"{f.name} 里没认出「转移量」列：表头写成 转移量 / 数量 / 重量")
    items = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        code = str(g("code") or "").strip()
        if code in ("合计", "小计", "总计") or code.startswith("合计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        raw_d = g("date")
        d = parse_date(raw_d)
        bad = []
        if str(raw_d if raw_d is not None else "").strip() and d is None:
            bad.append(("date", str(raw_d).strip()))
        items.append({
            "row": i + 1, "date": d,
            "name": str(g("name") or "").strip(), "code": code,
            "qty": to_num(g("qty")), "qty_raw": g("qty"),
            "unit_raw": g("unit"), "unit": norm_unit(g("unit")),
            "receiver": str(g("receiver") or "").strip(),
            "carrier": str(g("carrier") or "").strip(),
            "manifest": str(g("manifest") or "").strip(),
            "bad": bad,
        })
    return items, cols, sheet


# ---------- 汇总 ----------

def primary_units(gen, trans):
    """每个代码的主单位：记录最多的那个；一样多取先出现的"""
    cnt = {}
    for r in list(gen) + list(trans):
        if r["code"] and r["unit"]:
            cnt.setdefault(r["code"], {})
            cnt[r["code"]][r["unit"]] = cnt[r["code"]].get(r["unit"], 0) + 1
    out = {}
    for code, c in cnt.items():
        out[code] = sorted(c.items(), key=lambda kv: (-kv[1], list(c).index(kv[0])))[0][0]
    return out


def build(gen, trans, asof, limit_days):
    """按基准日快照：基准日之后才产生/转移的记录不计入库存，查过去某个月时用得上"""
    gen = [r for r in gen if r["date"] is None or r["date"] <= asof]
    trans = [r for r in trans if r["date"] is None or r["date"] <= asof]
    prim = primary_units(gen, trans)
    codes = sorted({r["code"] for r in gen + trans if r["code"]})
    names = {}
    for r in gen + trans:
        if r["code"] and r["name"] and r["code"] not in names:
            names[r["code"]] = r["name"]

    excl = {}
    batches = []
    for r in gen:
        u = prim.get(r["code"])
        if not r["code"] or r["qty"] is None or u is None:
            continue
        if r["unit"] != u:
            excl.setdefault(r["code"], []).append(r)
            continue
        if r["qty"] <= 0:
            continue
        batches.append({"code": r["code"], "name": r["name"], "in_date": r["in_date"],
                        "qty": r["qty"], "left": r["qty"], "unit": u,
                        "loc": r["loc"], "dept": r["dept"], "row": r["row"]})
    order = {}
    for b in sorted(batches, key=lambda x: ((x["in_date"] or date.min), x["row"])):
        order[b["code"]] = order.get(b["code"], 0) + 1
        b["batch"] = f"{b['code']}-{(b['in_date'] or date.min):%Y%m%d}-{order[b['code']]:02d}"

    trs = []
    for r in trans:
        u = prim.get(r["code"])
        if not r["code"] or r["qty"] is None or u is None:
            continue
        if r["unit"] != u:
            excl.setdefault(r["code"], []).append(r)
            continue
        if r["qty"] <= 0:
            continue
        trs.append({"code": r["code"], "date": r["date"], "qty": r["qty"], "unit": u,
                    "receiver": r["receiver"], "carrier": r["carrier"],
                    "manifest": r["manifest"], "row": r["row"]})

    over = []
    for code in codes:
        bs = sorted([b for b in batches if b["code"] == code],
                    key=lambda x: ((x["in_date"] or date.min), x["row"]))
        ts = sorted([t for t in trs if t["code"] == code],
                    key=lambda x: ((x["date"] or date.min), x["row"]))
        for t in ts:
            left = t["qty"]
            for b in bs:
                if left <= EPS:
                    break
                if b["left"] <= EPS:
                    continue
                take = min(b["left"], left)
                b["left"] -= take
                left -= take
            if left > EPS:
                over.append({"code": code, "date": t["date"], "amount": left,
                             "unit": t["unit"], "row": t["row"], "manifest": t["manifest"]})

    overdue = []
    for b in batches:
        if b["left"] <= EPS or b["in_date"] is None:
            continue
        age = (asof - b["in_date"]).days
        b["age"] = age
        if age > limit_days:
            overdue.append({"batch": b, "days": age - limit_days, "age": age})
    overdue.sort(key=lambda x: -x["days"])

    summary = []
    for code in codes:
        bs = [b for b in batches if b["code"] == code]
        ts = [t for t in trs if t["code"] == code]
        gen_q = sum(b["qty"] for b in bs)
        tr_q = sum(t["qty"] for t in ts)
        od = [x for x in overdue if x["batch"]["code"] == code]
        lefts = [b for b in bs if b["left"] > EPS]
        locs = {}
        for b in lefts:
            if b["loc"]:
                locs[b["loc"]] = locs.get(b["loc"], 0) + b["left"]
        summary.append({
            "code": code, "name": names.get(code, ""),
            "gen": round(gen_q, 3), "trans": round(tr_q, 3), "stock": round(gen_q - tr_q, 3),
            "unit": prim.get(code, ""),
            "batches": len(bs),
            "over_qty": round(sum(x["batch"]["left"] for x in od), 3),
            "max_age": max([b["age"] for b in lefts], default=0) if lefts else 0,
            "over_days": max([x["days"] for x in od], default=0),
            "over_batches": len(od),
            "loc": "、".join(k for k in sorted(locs, key=lambda k: -locs[k])[:2]) or
                   next((b["loc"] for b in lefts if b["loc"]), ""),
            "excl": len(excl.get(code, [])),
        })
    return {"prim": prim, "codes": codes, "names": names, "batches": batches, "trans": trs,
            "overdue": overdue, "over": over, "summary": summary, "excl": excl}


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
    ws.row_dimensions[row].height = 26


def title(ws, text, span=8, size=13):
    from openpyxl.styles import Font
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=size)
    if span > 1:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
    ws.row_dimensions[1].height = 24


def ledger_xlsx(out, data, asof, limit_days, src):
    from openpyxl import Workbook
    from openpyxl.styles import Border, Font, PatternFill, Side

    thin = Side(style="thin", color="B4B4B4")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    wb = Workbook()

    # 一、产生台账
    ws = wb.active
    ws.title = "产生台账"
    title(ws, "危险废物产生台账（按入库批次，后半列是 FIFO 结转后的剩余量）", 12)
    ws["A2"] = (f"基准日 {asof:%Y-%m-%d}　贮存期限 {num(limit_days / 365, 2)} 年（{limit_days} 天）　"
                f"来源：{src}")
    ws["A2"].font = Font(size=10, color="555555")
    head = ["批次号", "产生日期", "入库日期", "废物名称", "废物代码", "产生量", "单位",
            "产生部门", "贮存位置", "剩余量", "贮存天数", "是否超期"]
    sheet_head(ws, head, [22, 11, 11, 18, 11, 10, 7, 12, 14, 10, 9, 12], row=4)
    over_rows = {id(x["batch"]) for x in data["overdue"]}
    r = 5
    for b in sorted(data["batches"], key=lambda x: ((x["in_date"] or date.min), x["code"])):
        age = (asof - b["in_date"]).days if b["in_date"] else None
        vals = [b["batch"], b["in_date"], b["in_date"], b["name"], b["code"], b["qty"], b["unit"],
                b["dept"], b["loc"], round(b["left"], 3), age,
                "超期" if id(b) in over_rows else ""]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j in (2, 3):
                c.number_format = "yyyy-mm-dd"
            if j == 12 and v == "超期":
                c.fill = PatternFill("solid", fgColor=BAD_FILL)
        r += 1
    ws.freeze_panes = "A5"

    # 二、转移台账
    ws = wb.create_sheet("转移台账")
    title(ws, "危险废物转移台账", 11)
    ws["A2"] = f"来源：{src}"
    ws["A2"].font = Font(size=10, color="555555")
    head = ["序号", "转移日期", "废物名称", "废物代码", "转移量", "单位", "接收单位", "运输单位",
            "联单号", "核对", "来源行号"]
    sheet_head(ws, head, [5, 11, 18, 11, 10, 7, 22, 16, 20, 10, 9], row=4)
    seen = {}
    for t in data["trans"]:
        if t["manifest"]:
            seen[t["manifest"]] = seen.get(t["manifest"], 0) + 1
    for i, t in enumerate(sorted(data["trans"], key=lambda x: ((x["date"] or date.min), x["row"])), 1):
        bad = []
        if not t["manifest"]:
            bad.append("缺联单")
        elif seen.get(t["manifest"], 0) > 1:
            bad.append("联单重复")
        if not t["receiver"]:
            bad.append("缺接收单位")
        vals = [i, t["date"], data["names"].get(t["code"], ""), t["code"], t["qty"], t["unit"],
                t["receiver"], t["carrier"], t["manifest"], "、".join(bad) or "正常", t["row"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i + 4, j, v)
            c.border = border
            if j == 2:
                c.number_format = "yyyy-mm-dd"
            if j == 10 and bad:
                c.fill = PatternFill("solid", fgColor=WARN_FILL)
    ws.freeze_panes = "A5"

    # 三、库存汇总
    ws = wb.create_sheet("库存汇总")
    title(ws, "危废贮存汇总（当前贮存 = 累计产生 − 累计转移）", 11)
    ws["A2"] = (f"基准日 {asof:%Y-%m-%d}　单位按各代码的主单位；单位不一致的记录只计数、不并入合计")
    ws["A2"].font = Font(size=10, color="555555")
    head = ["废物代码", "废物名称", "累计产生", "累计转移", "当前贮存", "单位", "批次数",
            "超期量", "最长贮存天数", "超期天数", "状态"]
    sheet_head(ws, head, [11, 18, 11, 11, 11, 7, 8, 10, 12, 9, 16], row=4)
    for i, s in enumerate(data["summary"]):
        if s["stock"] < -EPS:
            st = "转移超量"
        elif s["over_batches"]:
            st = f"超期 {s['over_batches']} 批"
        elif s["stock"] <= EPS:
            st = "已清空"
        else:
            st = "正常"
        if s["excl"]:
            st += f"；单位不一致 {s['excl']} 条"
        vals = [s["code"], s["name"], s["gen"], s["trans"], round(s["stock"], 3), s["unit"],
                s["batches"], s["over_qty"], s["max_age"], s["over_days"], st]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i + 5, j, v)
            c.border = border
            if j == 11 and s["over_batches"]:
                c.fill = PatternFill("solid", fgColor=BAD_FILL)
            elif j == 11 and s["stock"] < -EPS:
                c.fill = PatternFill("solid", fgColor=WARN_FILL)
    r = 5 + len(data["summary"]) + 1
    ws.cell(r, 1, "合计").font = Font(bold=True)
    for j, v in ((3, sum(s["gen"] for s in data["summary"])),
                 (4, sum(s["trans"] for s in data["summary"])),
                 (5, sum(s["stock"] for s in data["summary"])),
                 (8, sum(s["over_qty"] for s in data["summary"]))):
        c = ws.cell(r, j, round(v, 3))
        c.font = Font(bold=True)
    ws.cell(r, 11, "不同单位不能直接相加；按单位看上面的分代码行").font = Font(size=9, color="888888")
    ws.freeze_panes = "C5"

    # 四、超期清单
    ws = wb.create_sheet("超期清单")
    title(ws, f"超期贮存清单（超过 {limit_days} 天）", 10)
    head = ["序号", "批次号", "废物代码", "废物名称", "入库日期", "剩余量", "单位", "贮存天数",
            "超期天数", "贮存位置"]
    sheet_head(ws, head, [5, 22, 11, 18, 11, 10, 7, 10, 10, 16], row=3)
    for i, x in enumerate(data["overdue"], 1):
        b = x["batch"]
        vals = [i, b["batch"], b["code"], b["name"], b["in_date"], round(b["left"], 3), b["unit"],
                x["age"], x["days"], b["loc"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i + 3, j, v)
            c.border = border
            if j == 5:
                c.number_format = "yyyy-mm-dd"
    if not data["overdue"]:
        ws.cell(4, 1, "没有超期贮存的批次。").font = Font(color="888888")
    ws.freeze_panes = "A4"

    wb.save(str(out))


def manifest_xlsx(out, data, asof, src):
    from openpyxl import Workbook
    from openpyxl.styles import Border, Font, PatternFill, Side

    thin = Side(style="thin", color="B4B4B4")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    wb = Workbook()
    ws = wb.active
    ws.title = "联单核对"
    title(ws, "危废转移联单核对表", 11)
    ws["A2"] = f"基准日 {asof:%Y-%m-%d}　来源：{src}"
    ws["A2"].font = Font(size=10, color="555555")
    head = ["序号", "转移日期", "废物代码", "废物名称", "转移量", "单位", "接收单位", "运输单位",
            "联单号", "核对结果", "问题说明"]
    sheet_head(ws, head, [5, 11, 11, 18, 10, 7, 22, 16, 20, 12, 30], row=4)
    cnt = {}
    for t in data["trans"]:
        if t["manifest"]:
            cnt[t["manifest"]] = cnt.get(t["manifest"], 0) + 1
    for i, t in enumerate(sorted(data["trans"], key=lambda x: ((x["date"] or date.min), x["row"])), 1):
        prob = []
        if not t["manifest"]:
            prob.append("联单号空着：补上转移联单号，否则这笔转移没法证明合法去处")
        elif cnt.get(t["manifest"], 0) > 1:
            prob.append(f"联单号重复（一共 {cnt[t['manifest']]} 笔）：核对是不是一单多行，或号写重了")
        if not t["receiver"]:
            prob.append("接收单位空着：补上持证处置单位")
        if not t["carrier"]:
            prob.append("运输单位空着：补上承运单位")
        vals = [i, t["date"], t["code"], data["names"].get(t["code"], ""), t["qty"], t["unit"],
                t["receiver"], t["carrier"], t["manifest"],
                "正常" if not prob else ("缺联单" if not t["manifest"] else "待核"),
                "；".join(prob) or ""]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i + 4, j, v)
            c.border = border
            if j == 2:
                c.number_format = "yyyy-mm-dd"
            if j == 10 and prob:
                c.fill = PatternFill("solid", fgColor=WARN_FILL)
    ws.freeze_panes = "A5"

    ws = wb.create_sheet("按代码汇总")
    title(ws, "按废物代码汇总联单情况", 7)
    head = ["废物代码", "废物名称", "转移笔数", "联单数", "缺联单", "联单重复", "接收单位缺失"]
    sheet_head(ws, head, [11, 18, 9, 8, 8, 9, 12], row=3)
    for i, s in enumerate(data["summary"]):
        ts = [t for t in data["trans"] if t["code"] == s["code"]]
        mans = {t["manifest"] for t in ts if t["manifest"]}
        dup = sum(1 for t in ts if t["manifest"] and cnt.get(t["manifest"], 0) > 1)
        vals = [s["code"], s["name"], len(ts), len(mans),
                sum(1 for t in ts if not t["manifest"]), dup,
                sum(1 for t in ts if not t["receiver"])]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i + 4, j, v)
            c.border = border
    ws.freeze_panes = "A4"
    wb.save(str(out))


# ---------- 月报 ----------

def unit_totals(rs, key="qty"):
    agg = {}
    for r in rs:
        u = r["unit"] or "（无单位）"
        agg[u] = agg.get(u, 0.0) + (r[key] or 0)
    return "、".join(f"{u} {num(v)}" for u, v in sorted(agg.items())) or "无"


def month_md(data, y, m, asof, limit_days, src, month_gen, month_trans):
    mstart, mend = date(y, m, 1), month_end(y, m)
    lines = [f"# 危险废物管理月报（{y} 年 {m} 月）", ""]
    g = lambda s: num(s)  # noqa: E731
    stock = {}
    for s in data["summary"]:
        if s["stock"] > EPS:
            stock[s["unit"] or "（无单位）"] = stock.get(s["unit"] or "（无单位）", 0.0) + s["stock"]
    lines += [
        f"- 数据来源：{src}",
        f"- 统计月份：{mstart:%Y-%m-%d} ~ {mend:%Y-%m-%d}；库存按基准日 {asof:%Y-%m-%d} 算",
        f"- 本月产生 {len(month_gen)} 笔（{len({x['code'] for x in month_gen})} 个代码）："
        + (unit_totals(month_gen) if month_gen else "无") +
        f"；本月转移 {len(month_trans)} 笔：" + (unit_totals(month_trans) if month_trans else "无"),
        "- 当前贮存：" + ("、".join(f"{u} {num(v)}" for u, v in sorted(stock.items())) or "无")
        + "（单位不同分开列，见下表）",
        f"- 超期贮存：{len(data['overdue'])} 个批次，"
        f"合计 {g(sum(x['batch']['left'] for x in data['overdue']))}，"
        f"最长超期 {max([x['days'] for x in data['overdue']], default=0)} 天",
        "",
        "## 本月产生",
        "",
    ]
    if month_gen:
        agg = {}
        for x in month_gen:
            k = (x["code"], x["name"])
            a = agg.setdefault(k, {"qty": 0.0, "n": 0, "unit": x["unit"]})
            a["qty"] += x["qty"] or 0
            a["n"] += 1
        lines += ["| 废物代码 | 废物名称 | 产生量 | 单位 | 笔数 |", "|---|---|---|---|---|"]
        for (code, name), a in sorted(agg.items()):
            lines.append(f"| {code} | {name or '—'} | {g(a['qty'])} | {a['unit']} | {a['n']} |")
    else:
        lines.append("本月没有产生记录。")

    lines += ["", "## 本月转移", ""]
    if month_trans:
        agg = {}
        for x in month_trans:
            k = (x["code"], x["receiver"] or "（缺接收单位）")
            a = agg.setdefault(k, {"qty": 0.0, "n": 0, "unit": x["unit"]})
            a["qty"] += x["qty"] or 0
            a["n"] += 1
        lines += ["| 废物代码 | 接收单位 | 转移量 | 单位 | 笔数 |", "|---|---|---|---|---|"]
        for (code, rec), a in sorted(agg.items()):
            lines.append(f"| {code} | {rec} | {g(a['qty'])} | {a['unit']} | {a['n']} |")
    else:
        lines.append("本月没有转移记录。")

    lines += ["", "## 当前库存（截至 " + f"{asof:%Y-%m-%d}）", "",
              "| 废物代码 | 废物名称 | 累计产生 | 累计转移 | 当前贮存 | 单位 | 贮存位置 |",
              "|---|---|---|---|---|---|---|"]
    for s in data["summary"]:
        lines.append(f"| {s['code']} | {s['name'] or '—'} | {g(s['gen'])} | {g(s['trans'])} | "
                     f"{g(s['stock'])} | {s['unit']} | {s['loc'] or '—'} |")
    if not data["summary"]:
        lines.append("| — | — | — | — | — | — | — |")

    lines += ["", "## 超期贮存提醒", ""]
    if data["overdue"]:
        lines += ["| 批次号 | 代码 | 名称 | 入库日期 | 剩余量 | 单位 | 贮存天数 | 超期天数 |",
                  "|---|---|---|---|---|---|---|---|"]
        for x in data["overdue"]:
            b = x["batch"]
            lines.append(f"| {b['batch']} | {b['code']} | {b['name'] or '—'} | {b['in_date']:%Y-%m-%d} | "
                         f"{g(b['left'])} | {b['unit']} | {x['age']} | {x['days']} |")
    else:
        lines.append("没有超期贮存的批次。")

    todo = []
    if data["overdue"]:
        todo.append(f"- {len(data['overdue'])} 个批次超过 {limit_days} 天（约 {num(limit_days / 365, 2)} 年），"
                    "按贮存规范尽快委托处置，并检查贮存场所的标识、防渗和台账。")
    neg = [s for s in data["summary"] if s["stock"] < -EPS]
    if neg:
        todo.append(f"- {len(neg)} 个代码转移量大于产生量（{'、'.join(s['code'] for s in neg)}）："
                    "核对是不是漏了产生记录或单位填错。")
    no_man = [x for x in data["trans"] if not x["manifest"]]
    if no_man:
        todo.append(f"- {len(no_man)} 笔转移没有联单号：补上电子联单号，联单和台账要一一对应。")
    dup = [x for x in data["trans"] if x["manifest"] and
           sum(1 for y in data["trans"] if y["manifest"] == x["manifest"]) > 1]
    if dup:
        todo.append(f"- {len(dup)} 笔转移的联单号重复：核对是一单多行还是号写重了。")
    if data["excl"]:
        todo.append(f"- {len(data['excl'])} 个代码存在单位混用：统一单位后重新跑，脚本不做换算。")
    lines += ["", "## 要做的事", ""]
    lines += todo or ["- 本月没有要处理的，按期申报即可。"]

    lines += ["", "## 口径", "",
              "- 库存 = 累计产生 − 累计转移，按废物代码算；按入库批次先进先出结转。",
              f"- 贮存期限按 {limit_days} 天算（默认 1 年 = 365 天），超期天数 = 贮存天数 − {limit_days}。",
              "- 单位按每个代码记录最多的那个单位算；单位和主单位不一致的记录只计数、不并入合计，"
              "脚本不做千克/吨换算。",
              "- 只在本地算，不联网、不调模型；危废分类、代码、贮存期限和申报以《国家危险废物名录》、"
              "《危险废物贮存污染控制标准》和当地生态环境部门要求为准。",
              "", f"> {DISCLAIM}"]
    return "\n".join(lines) + "\n"


# ---------- 检查 ----------

def validate(gen, trans, data, asof, limit_days):
    prob = []

    def add(lv, who, row, what, fix):
        prob.append((lv, who, row, what, fix))

    prim = data["prim"]
    for r in gen:
        who = f"{r['code'] or '（没代码）'} {r['name']}".strip()
        for role, raw in r["bad"]:
            add("✘", who, r["row"],
                f"「{GEN_NAME[role]}」认不出日期：{raw}",
                "改成 2026-03-15 这样（或 Excel 日期格式、2026年3月15日、20260315）")
        if not r["code"]:
            add("✘", who, r["row"], "产生记录没有废物代码", "补上代码（如 HW08）；按代码汇总就靠它")
        elif not code_ok(r["code"]):
            add("✘", who, r["row"], f"废物代码「{r['code']}」格式不规范",
                "写成 HW08 这样（大写 HW + 两位数字）；也可以写全码，如 HW08-900-214-08")
        if not r["name"]:
            add("⚠", who, r["row"], "废物名称空着", "补上名称（废矿物油、废乳化液），台账和联单上都要写")
        if r["qty"] is None:
            add("✘", who, r["row"], f"产生量「{r['qty_raw']}」不是数字",
                "只填数字，不要写「约」「吨」；单位写在「单位」列")
        elif r["qty"] <= 0:
            add("✘", who, r["row"], f"产生量是 {num(r['qty'])}", "产生量必须大于 0；没产生的不要记一行")
        if not r["unit"]:
            add("⚠", who, r["row"], "单位空着", "补上单位（千克/吨）；没单位的量和别的对不上")
        if not r["loc"]:
            add("⚠", who, r["row"], "贮存位置空着", "补上贮存位置（危废库 A 区），现场核查要按位置找")
        if not r["date"] and not r["bad"]:
            add("⚠", who, r["row"], "产生日期空着",
                "补上产生日期：月报按它归月；入库日期也空着的话，批次按产生日期算")
        if not r["dept"]:
            add("·", who, r["row"], "产生部门空着", "补上产生部门，月报按部门分不开")
        if r["date"] and r["in_date"] and r["in_date"] < r["date"]:
            add("⚠", who, r["row"], f"入库日期 {r['in_date']:%Y-%m-%d} 早于产生日期 {r['date']:%Y-%m-%d}",
                "核对日期；入库不可能早于产生，改一个")

    seen_man = {}
    for t in trans:
        if t["manifest"]:
            seen_man.setdefault(t["manifest"], []).append(t)
    for t in trans:
        who = f"{t['code'] or '（没代码）'} {t['name']}".strip()
        for role, raw in t["bad"]:
            add("✘", who, t["row"], f"「{TR_NAME[role]}」认不出日期：{raw}",
                "改成 2026-03-15 这样")
        if not t["code"]:
            add("✘", who, t["row"], "转移记录没有废物代码", "补上代码，不然扣不掉对应的库存")
        elif not code_ok(t["code"]):
            add("✘", who, t["row"], f"废物代码「{t['code']}」格式不规范",
                "写成 HW08 这样（大写 HW + 两位数字）")
        if t["qty"] is None:
            add("✘", who, t["row"], f"转移量「{t['qty_raw']}」不是数字", "只填数字，单位写在「单位」列")
        elif t["qty"] <= 0:
            add("✘", who, t["row"], f"转移量是 {num(t['qty'])}", "转移量必须大于 0")
        if not t["manifest"]:
            add("✘", who, t["row"], "联单号空着",
                "补上转移联单号（电子联单号）：没有联单的转移没法证明合法去向")
        if not t["receiver"]:
            add("✘", who, t["row"], "接收单位空着", "补上持证处置单位：没有接收单位的转移不合规")
        if not t["carrier"]:
            add("⚠", who, t["row"], "运输单位空着", "补上承运单位；运输资质要能追溯到")
        if not t["date"] and not t["bad"]:
            add("⚠", who, t["row"], "转移日期空着", "补上转移日期：库存按日期先进先出结转，没日期排不上")
        if t["date"] and t["date"] > asof:
            add("⚠", who, t["row"], f"转移日期 {t['date']:%Y-%m-%d} 在基准日之后", "还没转移的先别记")

    for man, rs in seen_man.items():
        if len(rs) > 1:
            rows = "、".join(str(x["row"]) for x in rs)
            add("✘", f"联单「{man}」", rs[0]["row"],
                f"联单号重复：{len(rs)} 笔转移用了同一个联单号（第 {rows} 行）",
                "一张联单对应一笔转移：一单多行的合并成一行，号写重了的改正另一个")

    for code, rs in data["excl"].items():
        units = sorted({r["unit"] for r in rs} | {prim.get(code, "")} - {""})
        add("✘", f"{code} {data['names'].get(code, '')}".strip(), rs[0]["row"],
            f"单位不一致：这个代码有「{'、'.join(units)}」混用，另有 {len(rs)} 条不在主单位里",
            "把同一代码的所有记录统一成千克或吨再跑；脚本只报不换算，混着算出来的库存是错的")

    for x in data["over"]:
        add("✘", f"{x['code']} {data['names'].get(x['code'], '')}".strip(), x["row"],
            f"{fmt_d(x['date'])} 的转移让库存变成负数：超转 {num(x['amount'])} {x['unit']}",
            "核对是不是少了产生记录、单位填错，或者这笔转移记重了")

    zero = [s for s in data["summary"] if s["gen"] <= EPS and s["trans"] > EPS]
    for s in zero:
        rs = [t for t in trans if t["code"] == s["code"]]
        if rs and not any(x["code"] == s["code"] for x in data["over"]):
            add("✘", f"{s['code']} {s['name']}".strip(), rs[0]["row"],
                "只有转移记录，没有产生记录", "补上这个代码的产生台账；不然库存对不上，也说不清废物从哪来")

    fut = [r for r in gen if r["date"] and r["date"] > asof]
    for r in fut:
        add("⚠", f"{r['code']} {r['name']}".strip(), r["row"],
            f"产生日期 {r['date']:%Y-%m-%d} 在基准日之后", "还没产生的先别记；或者 --today 指定正确的基准日")
    return prob


# ---------- 命令 ----------

def base_date(a):
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError("--today 要写成 2026-12-05 这样")
        return d
    return date.today()


def limit_days_of(a):
    x = getattr(a, "limit", None)
    if x is None:
        return 365
    try:
        v = float(x)
    except (TypeError, ValueError):
        raise hk.UserError("--limit 写年数，比如 1 或 0.5")
    if v <= 0 or v > 20:
        raise hk.UserError("--limit 要在 0 到 20 年之间（默认 1 年）")
    return int(round(v * 365))


def load_all(a):
    fg = hk.need_file(a.gen, ".xlsx", ".xlsm", ".csv", ".xls")
    ft = hk.need_file(a.trans, ".xlsx", ".xlsm", ".csv", ".xls")
    gen, gcols, gsheet = load_gen(fg, getattr(a, "sheet_gen", None))
    trans, tcols, tsheet = load_trans(ft, getattr(a, "sheet_trans", None))
    return (fg, gsheet, gen, gcols), (ft, tsheet, trans, tcols)


def in_month(d, y, m):
    return d is not None and d.year == y and d.month == m


def cmd_ledger(a):
    asof = base_date(a)
    limit_days = limit_days_of(a)
    (fg, gsheet, gen, gcols), (ft, tsheet, trans, tcols) = load_all(a)
    data = build(gen, trans, asof, limit_days)
    mon = parse_month(a.month) if a.month else (asof.year, asof.month)
    if mon is None:
        raise hk.UserError("--month 要写成 2026-12 这样")
    y, m = mon
    stock_asof = min(asof, month_end(y, m)) if (y, m) < (asof.year, asof.month) else asof
    data_m = build(gen, trans, stock_asof, limit_days) if stock_asof != asof else data

    month_gen = [r for r in gen if in_month(r["date"], y, m)]
    month_trans = [r for r in trans if in_month(r["date"], y, m)]

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "危废管理台账.xlsx")
    md = hk.new_path(out_dir / "危废月报.md")
    man = hk.new_path(out_dir / "联单核对表.xlsx")
    src = f"{fg.name}「{gsheet}」/ {ft.name}「{tsheet}」"
    ledger_xlsx(xls, data, asof, limit_days, src)
    md.write_text(month_md(data_m, y, m, stock_asof, limit_days, src, month_gen, month_trans),
                  encoding="utf-8")
    manifest_xlsx(man, data, asof, src)

    print(f"读表：{fg.name}「{gsheet}」{len(gen)} 条产生记录；{ft.name}「{tsheet}」{len(trans)} 条转移记录")
    print(f"基准日 {asof:%Y-%m-%d}　贮存期限 {num(limit_days / 365, 2)} 年（{limit_days} 天）")
    print("\n按代码汇总：")
    rows = []
    for s in data["summary"]:
        rows.append([s["code"], s["name"] or "—", num(s["gen"]), num(s["trans"]), num(s["stock"]),
                     s["unit"], num(s["over_qty"]) if s["over_qty"] else "", s["over_days"] or ""])
    if rows:
        print_table(["代码", "名称", "累计产生", "累计转移", "当前贮存", "单位", "超期量", "超期天数"], rows)
    neg = [s for s in data["summary"] if s["stock"] < -EPS]
    if neg:
        print("  ✘ 转移量大于产生量：" + "、".join(f"{s['code']}（差 {num(-s['stock'])} {s['unit']}）"
                                                    for s in neg))
    if data["overdue"]:
        print(f"\n超期贮存 {len(data['overdue'])} 个批次，"
              f"合计 {num(sum(x['batch']['left'] for x in data['overdue']))}，最长超期 "
              f"{max(x['days'] for x in data['overdue'])} 天：")
        for x in data["overdue"][:6]:
            b = x["batch"]
            print(f"  {b['batch']}　{b['name'] or '—'}　入库 {b['in_date']:%Y-%m-%d}　"
                  f"剩 {num(b['left'])} {b['unit']}　超期 {x['days']} 天　{b['loc'] or '—'}")
    else:
        print("\n没有超期贮存的批次。")
    if data["excl"]:
        print("\n单位不一致（只报不换，不能直接相加）：" +
              "、".join(f"{c}（{len(rs)} 条）" for c, rs in data["excl"].items()))
    no_man = sum(1 for t in trans if not t["manifest"])
    if no_man:
        print(f"联单号空着 {no_man} 笔，详见联单核对表。")

    def month_line(rs):
        if not rs:
            return "无"
        agg = {}
        for r in rs:
            k = (r["code"], r["unit"])
            agg[k] = agg.get(k, 0.0) + (r["qty"] or 0)
        return "、".join(f"{c} {num(q)} {u}" for (c, u), q in sorted(agg.items()))

    print(f"\n本月（{y}-{m:02d}）产生：{month_line(month_gen)}")
    print(f"本月转移：{month_line(month_trans)}")
    print(f"\n已存：{xls}")
    print(f"已存：{md}")
    print(f"已存：{man}")
    return 0


def cmd_check(a):
    asof = base_date(a)
    limit_days = limit_days_of(a)
    (fg, gsheet, gen, gcols), (ft, tsheet, trans, tcols) = load_all(a)
    data = build(gen, trans, asof, limit_days)
    prob = validate(gen, trans, data, asof, limit_days)
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    info = [p for p in prob if p[0] == "·"]

    print(f"危废数据检查：{fg.name}「{gsheet}」{len(gen)} 条产生记录；"
          f"{ft.name}「{tsheet}」{len(trans)} 条转移记录")
    print(f"基准日 {asof:%Y-%m-%d}　贮存期限 {num(limit_days / 365, 2)} 年（{limit_days} 天）")
    print()

    def dump(items_, tag, head):
        print(f"{tag} {head}（{len(items_)}）")
        for i, (lv, who, rn, what, fix) in enumerate(items_, 1):
            print(f"  {i}. {who}（第 {rn} 行）　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话库存和超期都算不准")
    print()
    dump(warn, "⚠", "留意：数据缺口，先补上再出月报")
    print()
    if info:
        dump(info, "·", "看情况：提醒一下，不算错")
        print()
    print(f"合计：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 ledger；不然库存汇总和超期清单都不可信。")
    else:
        print("✘ 没有；可以跑 ledger 出台账、月报和联单核对表。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = base_date(a)

    def dt(days=0):
        return today + timedelta(days=int(days))

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_dir.mkdir(parents=True, exist_ok=True)

    # 代码 名称 产生量 单位 部门 位置 日期 入库日
    gen = [
        ["HW08", "废矿物油", 4, "吨", "机加工车间", "危废库 A 区", dt(-420)],
        ["HW08", "废矿物油", 3, "吨", "机加工车间", "危废库 A 区", dt(-380)],
        ["HW08", "废矿物油", 3, "吨", "设备维修班", "危废库 A 区", dt(-40)],
        ["HW09", "废乳化液", 1.5, "吨", "机加工车间", "危废库 B 区", dt(-200)],
        ["HW09", "废乳化液", 800, "千克", "机加工二班", "危废库 B 区", dt(-60)],
        ["HW12", "废油漆渣", 0.8, "吨", "涂装车间", "危废库 C 区", dt(-400)],
        ["HW49", "废包装桶", 120, "千克", "仓储部", "危废库 D 区", dt(-30)],
        ["HW49", "废包装桶", 20, "千克", "仓储部", "危废库 D 区", dt(-3)],
        ["hw11", "废酸", 0.3, "吨", "表面处理车间", "危废库 C 区", dt(-25)],
        ["HW13", "废树脂", 0.5, "吨", "装配车间", "危废库 C 区", dt(-90)],
    ]
    # 代码 名称 转移量 单位 接收单位 运输单位 联单号 日期
    trans = [
        ["HW08", "废矿物油", 4, "吨", "华信再生资源有限公司", "恒通危运", "L2026-0001", dt(-300)],
        ["HW08", "废矿物油", 2, "吨", "华信再生资源有限公司", "恒通危运", "L2026-0002", dt(-100)],
        ["HW09", "废乳化液", 1, "吨", "绿洲环保处置有限公司", "恒通危运", "L2026-0003", dt(-150)],
        ["HW12", "废油漆渣", 0.2, "吨", "绿洲环保处置有限公司", "", "", dt(-200)],
        ["HW49", "废包装桶", 40, "千克", "", "顺达物流", "L2026-0004", dt(-10)],
        ["HW49", "废包装桶", 30, "千克", "华信再生资源有限公司", "顺达物流", "L2026-0004", dt(-2)],
        ["HW13", "废树脂", 0.8, "吨", "绿洲环保处置有限公司", "恒通危运", "L2026-0005", dt(-20)],
    ]

    def book(name, head, rows, widths, fmts=None, note=""):
        wb = Workbook()
        ws = wb.active
        ws.title = name
        ws["A1"] = note
        ws["A1"].font = Font(bold=True, size=12)
        for j, h in enumerate(head, 1):
            c = ws.cell(2, j, h)
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="DCE6F1")
            c.alignment = Alignment(horizontal="center")
        for i, row in enumerate(rows, 3):
            for j, v in enumerate(row, 1):
                c = ws.cell(i, j, v)
                if fmts and j in fmts:
                    c.number_format = "yyyy-mm-dd"
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = "C3"
        out = hk.new_path(out_dir / f"{name}.xlsx")
        wb.save(str(out))
        return out

    g_out = book("产生记录",
                 ["废物代码", "废物名称", "产生量", "单位", "产生部门", "贮存位置", "产生日期", "入库日期"],
                 [[r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[6]] for r in gen],
                 [11, 16, 9, 7, 13, 14, 12, 12], fmts={7, 8},
                 note="示例危废产生记录（代码、数量、单位都是编的，只用来试 ledger / check）")
    t_out = book("转移记录",
                 ["废物代码", "废物名称", "转移量", "单位", "接收单位", "运输单位", "联单号", "转移日期"],
                 trans, [11, 16, 9, 7, 24, 12, 14, 12], fmts={8},
                 note="示例危废转移记录（故意留了联单和单位的问题）")

    print(f"已存：{g_out}（{len(gen)} 条产生记录）")
    print(f"已存：{t_out}（{len(trans)} 条转移记录）")
    print("\n故意留了 5 处问题，用来试 check 能不能找出来：")
    print("  1. 废酸的代码写成小写 hw11，格式不规范（统一大写，否则会被当成另一个代码分开汇总）")
    print("  2. HW09 一个用吨、一个用千克，单位混用（脚本只报不换算）")
    print("  3. 一笔转移没写联单号（HW12 的 0.2 吨）")
    print("  4. 两笔 HW49 转移用了同一个联单号 L2026-0004，其中一笔没写接收单位")
    print("  5. HW13 只产生 0.5 吨却转移了 0.8 吨，转移大于贮存量")
    print("\n另外：HW08 产生 10 吨、转移 6 吨，当前贮存应该是 4 吨；"
          "HW08 第二批和 HW12 的批次入库超过 1 年，算超期。")
    print("\n接着跑：check 产生记录.xlsx 转移记录.xlsx")
    print("　　　　ledger 产生记录.xlsx 转移记录.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读产生/转移记录、能写台账和联单核对表")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import hk_route
        try:
            n = len(hk_route.routes())
            print(f"公共库 hk_route：在（{n} 条转接路由，find / list / doctor 用它）")
        except Exception:  # noqa: BLE001
            print("公共库 hk_route：在（routes.json 读不到，find / list 用不了）")
    except ImportError:
        ok = False
        print("公共库 hk_route 找不到：本机跑时设 PYTHONPATH 到技能目录的 ../_common")
    print("月报是 Markdown，台账和联单核对表是 Excel，都用 openpyxl 写。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    # 本机用 PYTHONPATH 跑时，公共库算出来的 ROOT 是 skills/，找不到本技能的 routes.json；
    # 打包后 hk_route.py 就在 scripts/ 里，这段不会生效。
    if not (hk.ROOT / "references" / "routes.json").is_file():
        here = Path(__file__).resolve().parent.parent
        if (here / "references" / "routes.json").is_file():
            hk.ROOT = here
    p = argparse.ArgumentParser(prog="wl2.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def common(c):
        c.add_argument("--sheet-gen", help="产生记录用哪张工作表")
        c.add_argument("--sheet-trans", help="转移记录用哪张工作表")
        c.add_argument("--limit", help="贮存期限，单位年（默认 1）")
        c.add_argument("--today", help="基准日（默认今天）")

    c = s.add_parser("ledger", help="出台账 Excel、月报 Markdown 和联单核对表")
    common(c)
    c.add_argument("gen", help="危废产生记录 Excel")
    c.add_argument("trans", help="危废转移记录 Excel")
    c.add_argument("--month", help="月报月份，写 2026-12（默认基准日所在月）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="查两份记录的数据质量：联单、代码、单位、超量、接收单位")
    common(c)
    c.add_argument("gen")
    c.add_argument("trans")

    c = s.add_parser("sample", help="造示例产生记录和转移记录，故意留 5 处问题")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")
    c.add_argument("--today")

    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
