"""仓储费结算：读出入库记录（日期、客户、货品、方向、托盘/体积/件数）和计费规则（日租金、出入库操作费、
免租期、最低消费），逐日算在库量和计费量，按客户算仓储费、操作费和月度账单，出结算 Excel、每日在库明细
和对账单。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
from datetime import date, datetime, timedelta
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("仓储费只按出入库记录和计费规则算：在库量、免租期、操作费和最低消费以合同约定为准，"
            "盘点差异、货损和特殊仓储条件要另行确认；脚本不替你定价。")

D = Decimal
D0 = Decimal("0")
D2 = Decimal("0.01")
MAX_DAYS = 400

ALIASES = {
    "date": ("日期", "业务日期", "发生日期", "出入库日期", "入库日期", "出库日期", "操作日期", "当天"),
    "cust": ("客户", "客户名称", "货主", "客户简称", "委托方", "租户"),
    "goods": ("货品", "品名", "货品名称", "产品", "型号", "货物", "品名规格"),
    "dir": ("方向", "出入库", "类型", "业务类型", "出入库类型", "操作类型"),
    "pallet": ("托盘数", "托盘", "托数", "托盘量", "整托数", "板数", "托盘数量"),
    "cbm": ("体积", "立方数", "立方米", "体积立方", "立方", "m3", "cbm"),
    "piece": ("件数", "数量", "箱数", "件", "件量"),
    "note": ("备注", "说明", "单号", "单据号"),
}
ROLE_ORDER = ["date", "cust", "goods", "dir", "pallet", "cbm", "piece", "note"]
ROLE_NAME = {"date": "日期", "cust": "客户", "goods": "货品", "dir": "方向", "pallet": "托盘数",
             "cbm": "体积", "piece": "件数", "note": "备注"}

RULE_ALIASES = {
    "cust": ("客户", "客户名称", "货主", "客户简称", "委托方"),
    "unit": ("计费单位", "计费方式", "计费口径", "单位", "计价单位"),
    "rate": ("日租金", "仓储费单价", "单价", "每天单价", "日费率", "仓储单价", "元/天"),
    "in_fee": ("入库操作费", "入库费", "入库单价", "上架费"),
    "out_fee": ("出库操作费", "出库费", "出库单价", "下架费"),
    "free": ("免租天数", "免租期", "免租", "免费天数", "免仓天数"),
    "min_charge": ("最低消费", "月最低消费", "最低收费", "保底消费", "最低月费"),
}
RULE_ORDER = ["cust", "unit", "rate", "in_fee", "out_fee", "free", "min_charge"]
RULE_NAME = {"cust": "客户", "unit": "计费单位", "rate": "日租金", "in_fee": "入库操作费",
             "out_fee": "出库操作费", "free": "免租天数", "min_charge": "最低消费"}

UNIT_ALIAS = {"托盘": "pallet", "托": "pallet", "板": "pallet", "托盘位": "pallet",
              "立方": "cbm", "立方米": "cbm", "体积": "cbm", "m3": "cbm", "方": "cbm",
              "件": "piece", "箱": "piece", "件数": "piece"}
UNIT_NAME = {"pallet": "托", "cbm": "立方米", "piece": "件"}
IN_WORDS = ("入库", "入", "进仓", "进库", "收货", "上架", "存入", "入仓", "in", "IN")
OUT_WORDS = ("出库", "出", "出仓", "发货", "下架", "提货", "取出", "out", "OUT")

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


# ---------- 小工具 ----------

def q2(x):
    return Decimal(x).quantize(D2, rounding=ROUND_HALF_UP)


def dec(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, Decimal):
        return v
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "")
    s = s.replace("（", "(").replace("）", ")").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    for suf in ("元", "托", "件", "立方米", "立方", "方", "箱", "m3", "天"):
        s = s.replace(suf, "")
    if not re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s):
        return None
    x = Decimal(s)
    return -x if neg else x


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


def find_header(rows, aliases, order, key_roles):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = sum(3 for r_ in key_roles if r_ in cols) + len(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet")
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
                out.append((name, rows[:50000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


def pick_sheet(sheets, aliases, order, key_roles, prefer=None):
    if prefer:
        for name, rows in sheets:
            if name == prefer:
                return name, rows
        raise hk.UserError(f"没有叫「{prefer}」的表；这个文件里有：{'、'.join(n for n, _ in sheets)}")
    best = None
    for name, rows in sheets:
        hrow, cols = find_header(rows, aliases, order, key_roles)
        sc = (sum(3 for r_ in key_roles if r_ in cols) + len(cols)) if hrow is not None else -1
        if best is None or sc > best[0]:
            best = (sc, name, rows)
    return best[1], best[2]


def last_day(d):
    nxt = date(d.year + (d.month == 12), 1 if d.month == 12 else d.month + 1, 1)
    return date.fromordinal(nxt.toordinal() - 1)


def fmt(x):
    return "—" if x is None else f"{x:,.2f}"


def fmt_qty(x):
    s = f"{Decimal(x).normalize():f}"
    return s


def dir_kind(s):
    t = str(s or "").strip().lower().replace(" ", "")
    if not t:
        return ""
    if any(w in t for w in ("入库", "进仓", "进库", "收货", "上架", "存入", "入仓")) or t in ("入", "in"):
        return "in"
    if any(w in t for w in ("出库", "出仓", "发货", "下架", "提货", "取出")) or t in ("出", "out"):
        return "out"
    return ""


# ---------- 读表 ----------

def load_rules(path, sheet, defaults):
    """返回 ({"__default__": 规则, "__per__": {客户: 规则}}, 问题列表, 表信息)"""
    if not path:
        return {"__default__": dict(defaults), "__per__": {}}, [], None
    f = hk.need_file(path)
    name, rows = pick_sheet(open_book(f, sheet), RULE_ALIASES, RULE_ORDER, ["cust", "rate"])
    hrow, cols = find_header(rows, RULE_ALIASES, RULE_ORDER, ["cust", "rate"])
    if hrow is None or "rate" not in cols:
        raise hk.UserError("规则表里没认到「日租金」列：表头照着 sample 造的写")
    per, problems = {}, []

    def g(r, role):
        i = cols.get(role)
        return r[i] if (i is not None and i < len(r)) else None

    def key_of(r):
        cust = str(g(r, "cust") or "").strip()
        return cust if cust and cust not in ("默认", "其他", "全部", "通用") else "默认"

    data = [(ri, r) for ri, r in enumerate(rows[hrow + 1:], start=hrow + 2)
            if not all(v is None or str(v).strip() == "" for v in r)]
    data.sort(key=lambda x: 0 if key_of(x[1]) == "默认" else 1)   # 先读默认行，客户行没写的项回落到它
    for ri, r in data:
        key = key_of(r)
        if dec(g(r, "rate")) is None:
            problems.append((ri, key, "日租金没填或认不出", "填数字；这一行规则不用"))
            continue
        rule = dict(per.get("默认", defaults)) if key != "默认" else dict(defaults)
        raw_u = str(g(r, "unit") or "").strip()
        if raw_u:
            u = UNIT_ALIAS.get(raw_u)
            if u:
                rule["unit"] = u
            else:
                problems.append((ri, key, f"计费单位「{raw_u}」认不出", "写 托盘 / 立方 / 件；这一项按默认"))
        for role in ("rate", "in_fee", "out_fee", "free", "min_charge"):
            v = dec(g(r, role))
            if v is None:
                continue
            if v < 0:
                problems.append((ri, key, f"{RULE_NAME[role]}是负数", "不能是负数，这一项按默认"))
            else:
                rule[role] = v
        if key in per:
            problems.append((ri, key, "同一客户写了两行规则", "按后面一行算，请删掉多余的"))
        per[key] = rule
    base = per.pop("默认", dict(defaults))
    # 客户规则里没写的项，回落到默认行
    return {"__default__": base, "__per__": per}, problems, (name, hrow, cols)


def unit_of(rules, cust):
    if cust in rules["__per__"]:
        return rules["__per__"][cust]
    return rules["__default__"]


def load_records(path, sheet):
    f = hk.need_file(path)
    name, rows = pick_sheet(open_book(f, sheet), ALIASES, ROLE_ORDER, ["dir", "pallet"])
    hrow, cols = find_header(rows, ALIASES, ROLE_ORDER, ["dir", "pallet"])
    if hrow is None or "dir" not in cols:
        raise hk.UserError("出入库表里没认到「方向」列：表头照着 sample 造的写")
    recs, bad = [], []

    def g(r, role):
        i = cols.get(role)
        return r[i] if (i is not None and i < len(r)) else None

    for ri, r in enumerate(rows[hrow + 1:], start=hrow + 2):
        if all(v is None or str(v).strip() == "" for v in r):
            continue
        d = parse_date(g(r, "date"))
        kind = dir_kind(g(r, "dir"))
        cust = str(g(r, "cust") or "").strip()
        if d is None:
            bad.append((ri, "日期认不出", "写成 2026-03-01 这种；这一行不算"))
            continue
        if not kind:
            bad.append((ri, f"方向认不出（{g(r, 'dir')}）", "写 入库 / 出库；这一行不算"))
            continue
        if not cust:
            bad.append((ri, "客户空着", "补上客户名，不然没法分开算账"))
            cust = "（未填客户）"
        recs.append({"row": ri, "date": d, "cust": cust, "kind": kind,
                     "goods": str(g(r, "goods") or "").strip(),
                     "pallet": dec(g(r, "pallet")), "cbm": dec(g(r, "cbm")),
                     "piece": dec(g(r, "piece")),
                     "note": str(g(r, "note") or "").strip(),
                     "raw_dir": str(g(r, "dir") or "").strip()})
    if not recs:
        raise hk.UserError("出入库表里一条有效记录都没有")
    return recs, bad, (name, hrow, cols)


# ---------- 计算 ----------

def take_fifo(lots, need):
    for l in lots:
        if need <= 0:
            break
        t = min(l[1], need)
        l[1] -= t
        need -= t


def split_free(lots, d, free):
    """当天在库量分成免租中和计费：每批从入库当天起算 free 个自然日免租"""
    fr = ch = D0
    for in_day, left in lots:
        if left <= 0:
            continue
        if (d - in_day).days < free:
            fr += left
        else:
            ch += left
    return fr, ch


def settle(recs, bad, rules, opt):
    """逐客户按批次（先进先出）逐日算在库量和计费量。
    口径：入库当天计费；出库当天默认不计费（opt["out_charge"] 为真时计费）；
    免租按每批入库各自计算，部分出库不重置免租。"""
    anoms = [{"row": ri, "date": "", "cust": "", "type": what, "fix": fix} for ri, what, fix in bad]
    by_cust = {}
    for r in recs:
        rule = unit_of(rules, r["cust"])
        unit = rule["unit"]
        q = r.get(unit)
        if q is None or q < 0:
            anoms.append({"row": r["row"], "date": r["date"], "cust": r["cust"],
                          "type": f"按{UNIT_NAME[unit]}计费，但这行的{UNIT_NAME[unit]}数是空的或负数",
                          "fix": "补上数量，或在规则表里给这个客户换计费单位；这一行不计"})
            continue
        r["unit"], r["qty"] = unit, q
        by_cust.setdefault(r["cust"], []).append(r)
    if not by_cust:
        why = anoms[-1]["type"] if anoms else ""
        raise hk.UserError("没有一行能计费的出入库记录：看看计费单位和数量列对不对得上"
                           + (f"（比如：{why}）" if why else ""))

    dates = sorted(r["date"] for rs in by_cust.values() for r in rs)
    start = opt["start"] or date(dates[-1].year, dates[-1].month, 1)
    end = opt["end"] or last_day(start)
    if end < start:
        raise hk.UserError("结算截止日早于开始日：检查 --from / --to")
    if (end - start).days + 1 > MAX_DAYS:
        raise hk.UserError(f"结算期间超过 {MAX_DAYS} 天：用 --from 2026-03-01 --to 2026-03-31 指定")

    bills, daily = [], []
    for cust, rs in by_cust.items():
        rule = unit_of(rules, cust)
        free = int(rule["free"])
        rate = rule["rate"]
        rs = sorted([r for r in rs if r["date"] <= end],
                    key=lambda r: (r["date"], 0 if r["kind"] == "in" else 1, r["row"]))
        if not rs:
            continue
        lots = []
        unit_days = free_days = in_qty = out_qty = D0
        first = rs[0]["date"] if rs else start
        idx = 0
        d = min(first, start)
        while d <= end:
            if d < start and (idx >= len(rs) or rs[idx]["date"] > d):
                # 结算期之前没有出入库的日子跳过（只要维护批次）
                nxt = rs[idx]["date"] if idx < len(rs) else start
                d = min(nxt, start)
                continue
            opening = sum((l[1] for l in lots), D0)
            ins = outs = D0
            while idx < len(rs) and rs[idx]["date"] == d and rs[idx]["kind"] == "in":
                lots.append([d, rs[idx]["qty"]])
                ins += rs[idx]["qty"]
                idx += 1
            if opt["out_charge"]:
                fr, ch = split_free(lots, d, free)
            while idx < len(rs) and rs[idx]["date"] == d and rs[idx]["kind"] == "out":
                r = rs[idx]
                need = r["qty"]
                avail = sum((l[1] for l in lots), D0)
                if need > avail:
                    if d >= start:
                        anoms.append({"row": r["row"], "date": d, "cust": cust,
                                      "type": f"出库 {fmt_qty(need)} 大于当时在库 {fmt_qty(avail)}",
                                      "fix": "核对这天的出库单和之前的入库是否漏录；超出部分按在库量扣完，不收出库费"})
                    else:
                        anoms.append({"row": r["row"], "date": d, "cust": cust,
                                      "type": f"结算期之前出库 {fmt_qty(need)} 大于在库 {fmt_qty(avail)}",
                                      "fix": "早期入库可能漏录，期初在库会偏少"})
                    need = avail
                take_fifo(lots, need)
                outs += need
                idx += 1
            if not opt["out_charge"]:
                fr, ch = split_free(lots, d, free)
            if d >= start:
                in_qty += ins
                out_qty += outs
                unit_days += ch
                free_days += fr
                daily.append([d, cust, opening, ins, outs, sum((l[1] for l in lots), D0), fr, ch, q2(ch * rate)])
            lots = [l for l in lots if l[1] > 0]
            d += timedelta(days=1)

        storage = q2(unit_days * rate)
        in_amt = q2(in_qty * rule["in_fee"])
        out_amt = q2(out_qty * rule["out_fee"])
        subtotal = q2(storage + in_amt + out_amt)
        minc = rule["min_charge"]
        topup = q2(minc - subtotal) if (minc > 0 and subtotal < minc) else q2(D0)
        bills.append({"cust": cust, "unit": rule["unit"], "rate": rate, "free": free,
                      "in_fee": rule["in_fee"], "out_fee": rule["out_fee"], "min_charge": minc,
                      "pallet_days": unit_days, "free_qty": free_days, "in_qty": in_qty, "out_qty": out_qty,
                      "storage": storage, "in_amt": in_amt, "out_amt": out_amt,
                      "subtotal": subtotal, "topup": topup, "total": q2(subtotal + topup),
                      "end_stock": sum((l[1] for l in lots), D0),
                      "note": (f"按最低消费补足 {fmt(topup)} 元" if topup > 0 else "")})

    bills.sort(key=lambda b: (-b["total"], b["cust"]))
    daily.sort(key=lambda x: (x[1], x[0]))
    return {"bills": bills, "daily": daily, "anoms": anoms, "start": start, "end": end}


# ---------- 输出 ----------

def write_xlsx(out, res, recs, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    yellow = PatternFill("solid", fgColor="FFEB9C")

    def table(sh, head, rows_, widths, money_cols=(), num_cols=()):
        for j, h in enumerate(head, 1):
            c = sh.cell(1, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        sh.freeze_panes = "A2"
        for j, w in enumerate(widths, 1):
            sh.column_dimensions[get_column_letter(j)].width = w
        for r, vals in enumerate(rows_, 2):
            for j, v in enumerate(vals, 1):
                if isinstance(v, Decimal):
                    v = float(v)
                c = sh.cell(r, j, v)
                if j in money_cols:
                    c.number_format = "#,##0.00"
                elif j in num_cols:
                    c.number_format = "0.0##"

    wb = Workbook()
    sh = wb.active
    sh.title = "月度账单"
    head = ["客户", "计费单位", "结算期间", "日租金", "在库计费量", "仓储费", "入库量", "入库操作费",
            "出库量", "出库操作费", "小计", "最低消费", "最低消费补足", "应收金额", "说明"]
    rows = []
    for b in res["bills"]:
        rows.append([b["cust"], UNIT_NAME[b["unit"]],
                     f"{res['start'].isoformat()} 至 {res['end'].isoformat()}",
                     float(b["rate"]), float(b["pallet_days"]), float(b["storage"]),
                     float(b["in_qty"]), float(b["in_amt"]), float(b["out_qty"]), float(b["out_amt"]),
                     float(b["subtotal"]), float(b["min_charge"]), float(b["topup"]),
                     float(b["total"]), b["note"] or "按实结算"])
    table(sh, head, rows, [16, 10, 23, 9, 12, 11, 9, 11, 9, 11, 11, 11, 13, 12, 26],
          money_cols=(4, 6, 8, 10, 11, 12, 13, 14), num_cols=(5, 7, 9))
    tot = sum((b["total"] for b in res["bills"]), D0)
    sh.cell(len(rows) + 2, 1, "合计应收").font = Font(bold=True)
    c = sh.cell(len(rows) + 2, 14, float(tot))
    c.font = Font(bold=True)
    c.number_format = "#,##0.00"
    c.fill = yellow

    sh2 = wb.create_sheet("每日在库")
    table(sh2, ["日期", "客户", "期初在库", "当日入库", "当日出库", "期末在库", "免租中", "计费量", "当天仓储费"],
          res["daily"], [12, 16, 10, 10, 10, 10, 9, 9, 11],
          money_cols=(9,), num_cols=(3, 4, 5, 6, 7, 8))

    sh3 = wb.create_sheet("出入库明细")
    rows3 = []
    for r in recs:
        rows3.append([r["row"], r["date"], r["cust"], r["goods"], "入库" if r["kind"] == "in" else "出库",
                      float(r.get("pallet")) if r.get("pallet") is not None else "",
                      float(r.get("cbm")) if r.get("cbm") is not None else "",
                      float(r.get("piece")) if r.get("piece") is not None else "",
                      float(r["qty"]) if r.get("qty") is not None else "", r.get("note", "")])
    table(sh3, ["行号", "日期", "客户", "货品", "方向", "托盘数", "体积(m³)", "件数", "本次计费量", "备注"],
          rows3, [7, 12, 16, 18, 8, 9, 10, 9, 11, 18], num_cols=(6, 7, 8, 9))

    sh4 = wb.create_sheet("对账单")
    r = 1
    sh4.cell(r, 1, f"仓储费对账单（{res['start'].isoformat()} 至 {res['end'].isoformat()}）").font = Font(bold=True, size=13)
    r += 2
    labels = ["计费单位", "日租金", "免租天数（每批入库各自计算）", "在库计费量（托天/立方天/件天）",
              "仓储费", "入库操作费", "出库操作费", "小计", "最低消费", "最低消费补足", "应收金额"]
    for b in res["bills"]:
        sh4.cell(r, 1, f"客户：{b['cust']}").font = Font(bold=True, size=12)
        r += 1
        vals = [f"{UNIT_NAME[b['unit']]}/天", f"{fmt(b['rate'])} 元", f"{b['free']} 天",
                fmt_qty(b["pallet_days"]), fmt(b["storage"]), fmt(b["in_amt"]), fmt(b["out_amt"]),
                fmt(b["subtotal"]), fmt(b["min_charge"]), fmt(b["topup"]), fmt(b["total"])]
        for lab, v in zip(labels, vals):
            sh4.cell(r, 1, lab)
            cc = sh4.cell(r, 2, v)
            if lab == "应收金额":
                cc.font = Font(bold=True)
                cc.fill = yellow
            r += 1
        if b["topup"] > 0:
            sh4.cell(r, 1, "说明")
            sh4.cell(r, 2, f"按最低消费 {fmt(b['min_charge'])} 元结算，补足 {fmt(b['topup'])} 元")
            r += 1
        sh4.cell(r, 1, "备注")
        sh4.cell(r, 2, DISCLAIM)
        r += 2
    sh4.column_dimensions["A"].width = 34
    sh4.column_dimensions["B"].width = 80

    sh5 = wb.create_sheet("异常清单")
    table(sh5, ["行号", "日期", "客户", "问题", "怎么处理"],
          [[a["row"] or "", a["date"] or "", a["cust"] or "", a["type"], a["fix"]] for a in res["anoms"]],
          [7, 12, 16, 44, 48])

    sh6 = wb.create_sheet("说明")
    info = [
        ("数据来源", meta["src"]), ("规则来源", meta["rule_src"]),
        ("结算期间", f"{res['start'].isoformat()} 至 {res['end'].isoformat()}（{(res['end'] - res['start']).days + 1} 天）"),
        ("出库当天", "不计费（默认）" if not meta["out_charge"] else "计费"),
        ("免租口径", "每批入库各自从入库当天起算免租天数，用完就全额计费；部分出库不重置免租"),
        ("计费量", "逐日累加「当天应计费的在库量」，单位是 托天 / 立方天 / 件天"),
        ("最低消费", "小计（仓储费＋操作费）低于最低消费时，按最低消费收，差额单列"),
        ("提醒", DISCLAIM),
    ]
    for i, (k, v) in enumerate(info, 1):
        sh6.cell(i, 1, k).font = Font(bold=True)
        sh6.cell(i, 2, v)
    sh6.column_dimensions["A"].width = 12
    sh6.column_dimensions["B"].width = 90
    wb.save(str(out))


# ---------- 命令 ----------

def print_table(head, rows):
    def dl(s):
        return sum(2 if ord(ch) > 127 else 1 for ch in s)

    def pad(s, n, right=False):
        gap = max(n - dl(s), 0)
        return (" " * gap + s) if right else (s + " " * gap)

    widths = [max([dl(str(h))] + [dl(str(r[i])) for r in rows]) for i, h in enumerate(head)]
    print("  " + "  ".join(pad(str(h), w) for h, w in zip(head, widths)))
    print("  " + "  ".join("-" * w for w in widths))
    for r in rows:
        print("  " + "  ".join(pad(str(v), w, right=True) for v, w in zip(r, widths)))


def options(a):
    unit = UNIT_ALIAS.get(str(a.basis).strip())
    if not unit:
        raise hk.UserError("--basis 写 托盘、立方 或 件")
    vals = {"unit": unit, "rate": D(str(a.rate)), "in_fee": D(str(a.in_fee)),
            "out_fee": D(str(a.out_fee)), "free": D(str(a.free_days)),
            "min_charge": D(str(a.min_charge))}
    for k in ("rate", "in_fee", "out_fee", "free", "min_charge"):
        if vals[k] < 0:
            raise hk.UserError("日租金、操作费、免租天数、最低消费都不能是负数")
    return vals


def do_settle(a):
    base = options(a)
    rules, rule_problems, rmeta = load_rules(a.rules, a.rules_sheet, base)
    recs, bad, meta = load_records(a.file, a.sheet)
    opt = {"start": parse_date(a.start) if a.start else None,
           "end": parse_date(a.end) if a.end else None,
           "out_charge": str(a.out_day_charge).lower() in ("yes", "y", "1", "true", "计", "计入")}
    if a.start and opt["start"] is None:
        raise hk.UserError("--from 写成 2026-03-01 这种")
    if a.end and opt["end"] is None:
        raise hk.UserError("--to 写成 2026-03-31 这种")
    res = settle(recs, bad, rules, opt)
    for ri, cust, what, fix in rule_problems:
        res["anoms"].append({"row": ri, "date": "", "cust": cust, "type": f"规则表：{what}", "fix": fix})
    print(f"读到 {meta[0]}：{len(recs)} 行出入库记录，跳过 {len(bad)} 行有问题的；客户 {len(res['bills'])} 个")
    print(f"计费规则：{'规则表 ' + rmeta[0] if rmeta else '命令行参数'}；结算期间 "
          f"{res['start'].isoformat()} 至 {res['end'].isoformat()}；出库当天"
          f"{'计费' if opt['out_charge'] else '不计费'}")
    print_table(["客户", "计费量", "仓储费", "操作费", "小计", "最低消费补足", "应收"],
                [[b["cust"], f"{fmt_qty(b['pallet_days'])} {UNIT_NAME[b['unit']]}天", fmt(b["storage"]),
                  fmt(b["in_amt"] + b["out_amt"]), fmt(b["subtotal"]), fmt(b["topup"]), fmt(b["total"])]
                 for b in res["bills"]])
    tot = sum((b["total"] for b in res["bills"]), D0)
    print(f"合计应收：{fmt(tot)} 元")
    if res["anoms"]:
        print(f"\n异常 {len(res['anoms'])} 笔：")
        for x in res["anoms"][:10]:
            print(f"  第 {x['row']} 行 {x['date']} {x['cust']}：{x['type']} → {x['fix']}")
        if len(res["anoms"]) > 10:
            print(f"  ……还有 {len(res['anoms']) - 10} 笔，见 Excel「异常清单」")
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    outdir.mkdir(parents=True, exist_ok=True)
    out = hk.new_path(outdir / "仓储费结算.xlsx")
    write_xlsx(out, res, recs,
               {"src": f"{meta[0]}（表头第 {meta[1] + 1} 行）",
                "rule_src": f"{rmeta[0]}（表头第 {rmeta[1] + 1} 行）" if rmeta else "命令行参数",
                "out_charge": opt["out_charge"]})
    print(f"\n出好了：{out}")
    print("  6 张表：月度账单、每日在库、出入库明细、对账单、异常清单、说明")
    return 0


def cmd_settle(a):
    do_settle(a)
    return 0


def cmd_check(a):
    fails = []

    def eq(label, got, want):
        if got != want:
            fails.append(f"{label}：算出 {got}，应为 {want}")

    rules = {"__default__": {"unit": "pallet", "rate": D("1.5"), "in_fee": D("5"), "out_fee": D("5"),
                             "free": D("7"), "min_charge": D("500")}, "__per__": {}}
    recs = [
        {"row": 2, "date": date(2026, 3, 1), "cust": "客户A", "kind": "in", "pallet": D("10"),
         "cbm": None, "piece": None, "goods": "货品", "note": ""},
        {"row": 3, "date": date(2026, 3, 11), "cust": "客户A", "kind": "out", "pallet": D("4"),
         "cbm": None, "piece": None, "goods": "货品", "note": ""},
    ]
    opt = {"start": date(2026, 3, 1), "end": date(2026, 3, 31), "out_charge": False}
    res = settle(recs, [], rules, opt)
    b = res["bills"][0]
    eq("在库计费量（托天）", b["pallet_days"], D("156"))
    eq("仓储费", b["storage"], D("234.00"))
    eq("入库操作费", b["in_amt"], D("50.00"))
    eq("出库操作费", b["out_amt"], D("20.00"))
    eq("小计", b["subtotal"], D("304.00"))
    eq("最低消费补足", b["topup"], D("196.00"))
    eq("应收", b["total"], D("500.00"))
    eq("每日在库行数", len(res["daily"]), 31)
    eq("3 月 10 日计费量", [r for r in res["daily"] if r[0] == date(2026, 3, 10)][0][7], 10.0)
    eq("3 月 11 日计费量", [r for r in res["daily"] if r[0] == date(2026, 3, 11)][0][7], 6.0)

    # 免租 0：10 托 3/1-3/10 共 10 天 + 6 托 3/11-3/31 共 21 天
    rules0 = {"__default__": dict(rules["__default__"], free=D("0")), "__per__": {}}
    b0 = settle(recs, [], rules0, opt)["bills"][0]
    eq("免租 0 时计费量", b0["pallet_days"], D("226"))
    eq("免租 0 时仓储费", b0["storage"], D("339.00"))
    eq("免租 0 时应收（低于最低消费按 500）", b0["total"], D("500.00"))

    # 出库当天计费：多出 4 托 1 天
    opt2 = dict(opt, out_charge=True)
    b2 = settle(recs, [], rules, opt2)["bills"][0]
    eq("出库当天计费的在库量", b2["pallet_days"], D("160"))
    eq("出库当天计费的仓储费", b2["storage"], D("240.00"))

    # 两批入库各自免租：3/1 入 10、3/20 入 5，3/11 出 4
    recs3 = recs + [{"row": 4, "date": date(2026, 3, 20), "cust": "客户A", "kind": "in", "pallet": D("5"),
                     "cbm": None, "piece": None, "goods": "货品", "note": ""}]
    b3 = settle(recs3, [], rules, opt)["bills"][0]
    # 第一批 156；第二批 5 托 3/20-3/31 共 12 天，免 7 天 → 5 天 × 5 = 25
    eq("两批各自免租后的计费量", b3["pallet_days"], D("181"))
    eq("两批的入库操作费", b3["in_amt"], D("75.00"))

    # 出库超过在库 → 异常
    recs4 = [recs[0], {"row": 3, "date": date(2026, 3, 5), "cust": "客户A", "kind": "out",
                       "pallet": D("12"), "cbm": None, "piece": None, "goods": "货品", "note": ""}]
    res4 = settle(recs4, [], rules, opt)
    eq("出库超量报异常", len(res4["anoms"]), 1)
    eq("超量按在库扣完", res4["bills"][0]["out_qty"], D("10"))

    # 分客户、最低消费不触发
    recs5 = [{"row": 2, "date": date(2026, 3, 1), "cust": "客户B", "kind": "in", "pallet": D("100"),
              "cbm": None, "piece": None, "goods": "货品", "note": ""}]
    res5 = settle(recs5, [], rules, opt)
    b5 = res5["bills"][0]
    eq("客户B 全月不计出库的计费量", b5["pallet_days"], D("2400"))
    eq("客户B 仓储费", b5["storage"], D("3600.00"))
    eq("客户B 最低消费不补差", b5["topup"], D("0.00"))
    eq("客户B 应收", b5["total"], D("4100.00"))
    eq("金额四舍五入到分", q2(D("1") * D("0.005")), D("0.01"))
    eq("入库操作费按 5 元/托", b5["in_amt"], D("500.00"))

    if fails:
        print("✘ 自检没通过：")
        for f in fails:
            print("  -", f)
        return 2
    print("✔ 自检通过：客户A 3/1 入 10 托、3/11 出 4 托、3 月结算 →")
    print("  10 托 3/1–3/10 共 10 天扣免租 7 天 = 30 托天；剩 6 托 3/11–3/31 共 21 天 = 126 托天；")
    print("  合计 156 托天 × 1.5 = 234 元，操作费 50 + 20 = 70，小计 304，低于 500 → 应收 500（补足 196）。")
    print("  另验：免租 0 时 226 托天、出库当天计费时 160 托天、两批各自免租 181 托天、出库超量报异常。")
    if not a.file:
        print("（要连数据一起查，再加：check 出入库记录.xlsx）")
        return 0
    recs, bad, meta = load_records(a.file, a.sheet)
    base = options(a)
    rules, rule_problems, rmeta = load_rules(a.rules, a.rules_sheet, base)
    opt = {"start": parse_date(a.start) if a.start else None,
           "end": parse_date(a.end) if a.end else None,
           "out_charge": str(a.out_day_charge).lower() in ("yes", "y", "1", "true", "计", "计入")}
    res = settle(recs, bad, rules, opt)
    for ri, cust, what, fix in rule_problems:
        res["anoms"].append({"row": ri, "date": "", "cust": cust, "type": f"规则表：{what}", "fix": fix})
    print(f"\n数据检查：{meta[0]} {len(recs)} 行有效、{len(bad)} 行跳过；客户 {len(res['bills'])} 个；"
          f"异常 {len(res['anoms'])} 笔")
    for x in res["anoms"][:40]:
        print(f"  第 {x['row']} 行 {x['date']} {x['cust']}：{x['type']} → {x['fix']}")
    if not res["anoms"]:
        print("没发现问题。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill

    outdir = Path(a.out).expanduser() if a.out else Path.cwd()
    if outdir.suffix.lower() in (".xlsx", ".csv"):
        outdir = outdir.parent
    outdir.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "出入库记录"
    head = ["日期", "客户", "货品", "方向", "托盘数", "体积", "件数", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
    rows = [
        ("2026-03-01", "客户A", "纸箱货", "入库", 10, "", "", "手算例子：结果应为 500（补足 196）"),
        ("2026-03-11", "客户A", "纸箱货", "出库", 4, "", "", ""),
        ("2026-03-02", "客户E", "饮料", "入库", 20, "", "", "第 1 批"),
        ("2026-03-20", "客户E", "饮料", "入库", 5, "", "", "第 2 批，免租单独算"),
        ("2026-03-30", "客户E", "饮料", "出库", 3, "", "", "先进先出，从第 1 批扣"),
        ("2026-03-05", "客户B", "家电", "入库", 40, "", "", ""),
        ("2026-03-28", "客户B", "家电", "出库", 12, "", "", ""),
        ("2026-03-29", "客户B", "家电", "出库", 50, "", "", "故意写成出库超过在库"),
        ("2026-03-15", "客户C", "小件", "入库", "", 12.5, 300, "按立方计费，规则表里写了"),
        ("2026-03-25", "客户C", "小件", "出库", "", 4, 100, ""),
        ("2026-03-31", "客户D", "杂货", "入库", 2, "", "", "月底才入库，会走最低消费"),
        ("3月5日", "客户A", "纸箱货", "入库", 1, "", "", "日期认不出"),
    ]
    for r, vals in enumerate(rows, 2):
        for j, v in enumerate(vals, 1):
            ws.cell(r, j, v)
    for col, w in zip("ABCDEFGH", [12, 10, 12, 8, 9, 9, 8, 30]):
        ws.column_dimensions[col].width = w

    wb2 = Workbook()
    ws2 = wb2.active
    ws2.title = "计费规则"
    head2 = ["客户", "计费单位", "日租金", "入库操作费", "出库操作费", "免租天数", "最低消费"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
    rules = [
        ("默认", "托盘", 1.5, 5, 5, 7, 500),
        ("客户C", "立方", 1.2, 20, 20, 3, 200),
        ("客户D", "托盘", 2.0, 8, 8, 0, 800),
    ]
    for r, vals in enumerate(rules, 2):
        for j, v in enumerate(vals, 1):
            ws2.cell(r, j, v)
    for col, w in zip("ABCDEFG", [10, 10, 9, 11, 11, 10, 10]):
        ws2.column_dimensions[col].width = w

    p1 = hk.new_path(outdir / "出入库记录.xlsx")
    wb.save(str(p1))
    p2 = hk.new_path(outdir / "计费规则.xlsx")
    wb2.save(str(p2))
    print(f"造好了：{p1}")
    print(f"        {p2}")
    print("客户A 就是手算例子（应收 500，按最低消费补足 196）。故意留了两处问题：客户B 3/29 出库超过在库、有一行日期写成「3月5日」。")
    print("\n接着跑：")
    print(f"  check {p1.name} --rules {p2.name}")
    print(f"  settle {p1.name} --rules {p2.name}")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读出入库表、能写结算 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("计算只用标准库的 Decimal，不装 numpy/pandas；对账单写在 Excel 里，不需要 Word。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def common(sub, need_file=True):
    if need_file:
        sub.add_argument("file")
        sub.add_argument("--sheet", help="Excel 里名字含「出入库」的那张表")
    sub.add_argument("--rules", help="计费规则表（客户、计费单位、日租金、操作费、免租天数、最低消费）")
    sub.add_argument("--rules-sheet")
    sub.add_argument("--basis", default="托盘", help="默认计费单位：托盘 / 立方 / 件（规则表可按客户覆盖）")
    sub.add_argument("--rate", default="1.5", help="日租金（元/单位/天，默认 1.5）")
    sub.add_argument("--in-fee", default="5", help="入库操作费（元/单位，默认 5）")
    sub.add_argument("--out-fee", default="5", help="出库操作费（元/单位，默认 5）")
    sub.add_argument("--free-days", default="7", help="免租天数，每批入库各自计算（默认 7，0 表示不免租）")
    sub.add_argument("--min-charge", default="500", help="月最低消费（默认 500，0 表示不设）")
    sub.add_argument("--out-day-charge", default="no", help="出库当天计不计费：no（默认）或 yes")
    sub.add_argument("--from", dest="start", help="结算开始日，如 2026-03-01")
    sub.add_argument("--to", dest="end", help="结算截止日，如 2026-03-31")


def main(argv=None):
    p = argparse.ArgumentParser(prog="st.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("settle", help="算仓储费和操作费，出仓储费结算.xlsx")
    common(c)
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="自检：内置小例子断言算得对；带文件时再查一遍数据")
    c.add_argument("file", nargs="?", help="可选：要一起检查的出入库记录")
    c.add_argument("--sheet")
    common(c, need_file=False)
    c = s.add_parser("sample", help="造一份出入库记录.xlsx 和计费规则.xlsx（故意留两处问题）")
    c.add_argument("--out", help="存到哪个目录")
    return hk.run(p, {"settle": cmd_settle, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
