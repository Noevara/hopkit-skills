"""仓库盘点差异：读账面库存（物料号、名称、仓库、库位、单位、账面数量、单价，类别可选）和
实盘记录（物料号、实盘数量、盘点人、盘点日期、备注），算差异数量、差异率、差异金额，分
一致 / 盘盈 / 盘亏 / 未盘点 / 盘多 五种状态，按仓库和类别汇总盘盈亏，按差异金额绝对值排重点
清单，按差异金额分档给处理建议；查重复盘点、实盘为负、物料号为空、单价为 0、差异率超阈值。
出盘点差异表、盘盈亏汇总、处理建议三个 Excel。全部在本机算，不联网、不调模型。"""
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

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("盘点差异只按两张表算：账面数量、单价以库存系统或财务账面为准，实盘数量以盘点人签字的"
            "盘点表为准；差异金额是管理参考，账务调整（报损、报溢、调账）要走单位审批。")

RATE_LIMIT = Decimal("5")        # 差异率超过 5% 标重点关注（百分数）
CENT = Decimal("0.01")
QTY_EPS = Decimal("0")

S_SAME, S_OVER, S_LOSS, S_NONE, S_EXTRA = "一致", "盘盈", "盘亏", "未盘点", "盘多"
STATUS_ORDER = [S_LOSS, S_OVER, S_NONE, S_EXTRA, S_SAME]

# 按差异金额绝对值分档（元）：越靠前越严重
TIERS = [
    (Decimal("1000"), "A 重大差异",
     "立即冻结该物料出入库，仓库负责人 1 个工作日内组织复盘，财务复核后书面上报"),
    (Decimal("200"), "B 较大差异",
     "3 个工作日内专项复盘：查最近 30 天出入库单、退货单、调拨单，核对账套"),
    (Decimal("50"), "C 一般差异",
     "核对盘点日前后的出入库单据和计量单位，当月内做账务调整"),
    (Decimal("10"), "D 小额差异",
     "记录备查；同一物料连续两期同向差异的，升级为一般差异处理"),
    (Decimal("0"), "E 可接受差异",
     "按盘点制度允许范围记账调整，不用单独追责"),
]

# ---------- 表头 ----------

CODE_ALIASES = ("物料号", "物料编号", "物料代码", "物料编码", "料号", "料品编号", "物品编码",
                "编码", "sku", "物料")

BOOK_ALIASES = {
    "code": CODE_ALIASES,
    "name": ("名称", "物料名称", "品名", "物品名称", "商品名称", "名称规格"),
    "cat": ("类别", "分类", "物料类别", "物料分类", "品类", "物料组", "类别名称", "大类"),
    "wh": ("仓库", "仓别", "库房", "仓库名称", "存放仓库", "仓"),
    "loc": ("库位", "货位", "储位", "存放位置", "位置", "库位号"),
    "unit": ("单位", "计量单位", "规格单位", "基本单位"),
    "qty": ("账面数量", "账面数", "账面库存", "库存数量", "结存数量", "账存数量", "账面结存", "数量"),
    "price": ("单价", "单位成本", "成本单价", "进价", "单价（元）", "单位价格"),
    "note": ("备注", "说明", "库存备注"),
}
BOOK_ORDER = ["code", "name", "cat", "wh", "loc", "unit", "qty", "price", "note"]
BOOK_NAME = {"code": "物料号", "name": "名称", "cat": "类别", "wh": "仓库", "loc": "库位",
             "unit": "单位", "qty": "账面数量", "price": "单价", "note": "备注"}

COUNT_ALIASES = {
    "code": CODE_ALIASES,
    "qty": ("实盘数量", "实盘数", "盘点数量", "盘点数", "实存数量", "实盘库存", "实际数量", "数量"),
    "counter": ("盘点人", "盘点员", "清点人", "盘点人员", "经办人", "盘点"),
    "date": ("盘点日期", "盘点日", "盘核日期", "日期", "清点日期"),
    "note": ("备注", "说明", "盘点说明", "情况"),
}
COUNT_ORDER = ["code", "qty", "counter", "date", "note"]
COUNT_NAME = {"code": "物料号", "qty": "实盘数量", "counter": "盘点人", "date": "盘点日期",
              "note": "备注"}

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


def find_header(rows, aliases, order, must=("code", "qty")):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        if any(m not in cols for m in must):
            continue
        sc = len(cols)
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


# ---------- 数字和日期 ----------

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


def to_dec(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, Decimal):
        return v
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip()
    for ch in ("￥", "¥", "元", "RMB", "rmb", ",", "，", " ", " ", "　"):
        s = s.replace(ch, "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--"):
        return None
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    try:
        x = Decimal(s)
    except InvalidOperation:
        return None
    return -x if neg else x


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(CENT, rounding=ROUND_HALF_UP)


def dsum(xs):
    return q(sum((x for x in xs if x is not None), Decimal("0")))


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def qty(x):
    if x is None:
        return "—"
    x = x if isinstance(x, Decimal) else Decimal(str(x))
    s = f"{x:,.3f}"
    return s.rstrip("0").rstrip(".") if "." in s else s


def pct(x):
    return "N/A" if x is None else f"{x * 100:.2f}%"


def fmt_d(d):
    return "" if d is None else d.isoformat()


# ---------- 读表 ----------

def load_table(path, sheet, aliases, order, label):
    f = hk.need_file(path, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f)
    pick = None
    if sheet:
        for name, rows in sheets:
            if name == sheet:
                pick = (name, rows)
                break
        if pick is None:
            raise hk.UserError(f"没有叫「{sheet}」的表；{f.name} 里有：{'、'.join(n for n, _ in sheets)}")
    else:
        best = (-1, None)
        for name, rows in sheets:
            _, _, sc = find_header(rows, aliases, order)
            if sc > best[0]:
                best = (sc, (name, rows))
        if best[0] < 0:
            raise hk.UserError(f"{label}没找到：{f.name} 里需要表头有「物料号」和数量列，"
                               "表头放在前几行，别合并单元格")
        pick = best[1]
    name, rows = pick
    hrow, cols, _ = find_header(rows, aliases, order)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到{label}表头：需要「物料号」和数量列")
    return f, name, rows, hrow, cols


def parse_rows(rows, hrow, cols, roles, keep):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        first = str(g("code") or "").strip()
        joined = "".join(str(g(k) or "") for k in keep)
        if not first and not joined.strip():
            continue
        if first.startswith(("合计", "小计", "总计", "本页合计", "合 计")):
            continue
        rec = {"row": i + 1}
        for role in roles:
            v = g(role)
            if role in ("qty", "price"):
                rec[role] = to_dec(v)
                rec["raw_" + role] = v
            elif role == "date":
                rec[role] = parse_date(v)
                rec["raw_" + role] = v
            else:
                rec[role] = str(v if v is not None else "").strip()
        rec["key"] = rec["code"].upper()
        out.append(rec)
    return out


# ---------- 计算 ----------

def analyze(book, cnt, today, rate_limit=RATE_LIMIT):
    rows, problems = [], []

    def add(lv, who, row, what, fix):
        problems.append({"lv": lv, "who": who, "row": row, "what": what, "fix": fix})

    # 账面：物料号必填、不重复，数量要能认出来
    books, bseen = [], {}
    for b in book:
        if not b["code"]:
            add("✘", "账面", b["row"], "物料号是空的", "补上物料号；没有物料号的账面记录没法跟实盘对上")
            continue
        if b["qty"] is None:
            add("✘", b["code"], b["row"],
                f"账面数量认不出：{b.get('raw_qty') if b.get('raw_qty') is not None else '（空）'}",
                "账面数量只写数字；认不出的行不计入差异表，补齐后重跑")
            continue
        if b["key"] in bseen:
            first = bseen[b["key"]]
            add("⚠", b["code"], b["row"],
                f"账面里物料号重复（第 {first['row']} 行也有一条），这一条不计入",
                "同一物料号在账面只能有一行；分布在两个仓库的，用不同物料号或在实盘表里分开盘")
            continue
        bseen[b["key"]] = b
        books.append(b)

    # 实盘：同一物料号重复盘点、实盘为负
    counts, cfirst = {}, {}
    for c in cnt:
        if not c["code"]:
            add("✘", "实盘", c["row"], "物料号是空的", "补上物料号：没写物料号的实盘点不出是谁的账")
            continue
        if c["qty"] is None:
            add("✘", c["code"], c["row"],
                f"实盘数量认不出：{c.get('raw_qty') if c.get('raw_qty') is not None else '（空）'}",
                "实盘数量只写数字（0 就写 0，别留空）；认不出的行当作没盘，补齐后重跑")
            continue
        if c["qty"] < 0:
            add("✘", c["code"], c["row"], f"实盘数量是负数（{qty(c['qty'])}）",
                "实盘不可能为负：确认是不是把「盘亏数量」填进了实盘列，或者前导负号打错了；"
                "这条算出来的差异不能直接入账")
        if c["key"] in counts:
            first = cfirst[c["key"]]
            add("✘", c["code"], c["row"],
                f"同一物料重复盘点：第 {first['row']} 行已盘过，这一条按第一次的 "
                f"{qty(first['qty'])} 算",
                "一个物料一次盘点只留一行；二次复盘另存一张复盘表，别叠在同一张里")
            continue
        counts[c["key"]] = c
        cfirst[c["key"]] = c

    # 逐物料算差异
    for b in books:
        c = counts.get(b["key"])
        price = b["price"]
        if price is not None and price == 0:
            add("⚠", b["code"], b["row"], "单价是 0，差异金额会算成 0",
                "补上单价（没有单价的按最近采购价或评估价），否则金额排不出重点")
        if price is None:
            add("⚠", b["code"], b["row"], "没有单价，差异金额算不出来",
                "补一列「单价」；实在没有的，金额留空，只对数量做差异分析")
        rec = {"code": b["code"], "name": b["name"], "cat": b["cat"] or "未分类",
               "wh": b["wh"] or "（未填仓库）", "loc": b["loc"], "unit": b["unit"],
               "book_qty": b["qty"], "price": price, "note": b["note"],
               "counter": "", "count_date": None, "count_note": "", "row_book": b["row"],
               "row_count": None, "diff": None, "rate": None, "amount": None, "focus": False}
        if c is None:
            rec["status"] = S_NONE
            rec["count_qty"] = None
            add("⚠", b["code"], b["row"], "账面有、实盘表里没有 → 未盘点",
                "补盘：漏盘的物料不能按账面数过关，下次盘点先按账面清单点一遍再补")
            rows.append(rec)
            continue
        rec["count_qty"] = c["qty"]
        rec["counter"] = c["counter"]
        rec["count_date"] = c["date"]
        rec["count_note"] = c["note"]
        rec["row_count"] = c["row"]
        diff = c["qty"] - b["qty"]
        rec["diff"] = diff
        if b["qty"] == 0:
            rec["rate"] = None
        else:
            rec["rate"] = (diff / b["qty"]).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
        if price is not None:
            rec["amount"] = q(diff * price)
        if diff == 0:
            rec["status"] = S_SAME
        elif diff > 0:
            rec["status"] = S_OVER
        else:
            rec["status"] = S_LOSS
        raw_rate = (diff / b["qty"]) if b["qty"] != 0 else None
        if raw_rate is not None and abs(raw_rate) > (rate_limit / Decimal("100")):
            rec["focus"] = True
        if c["date"] is None and c["raw_date"] not in (None, ""):
            add("⚠", b["code"], c["row"], f"盘点日期认不出：{c['raw_date']}",
                "改成 2026-11-28、2026/11/28、2026年11月28日 或 Excel 日期")
        rows.append(rec)

    # 盘多：实盘有、账面没有
    for key, c in counts.items():
        if key in bseen:
            continue
        rows.append({"code": c["code"], "name": "（账面没有）", "cat": "未分类",
                     "wh": "（账面没有）", "loc": "", "unit": "", "book_qty": Decimal("0"),
                     "count_qty": c["qty"], "price": None, "note": "",
                     "counter": c["counter"], "count_date": c["date"], "count_note": c["note"],
                     "row_book": None, "row_count": c["row"], "diff": c["qty"], "rate": None,
                     "amount": None, "focus": False, "status": S_EXTRA})
        add("⚠", c["code"], c["row"],
            f"实盘有 {qty(c['qty'])}、账面没有这个物料号 → 盘多，没有单价，金额按 0 计",
            "查来源：是不是漏建账、借入未入账、错仓或别的物料号；核实后补建账再重盘")

    # 汇总
    def group(field, missing):
        order, g = [], {}
        for r in rows:
            k = r[field] or missing
            if k not in g:
                g[k] = {"name": k, "n": 0, "same": 0, "over_n": 0, "over_q": Decimal("0"),
                        "over_a": Decimal("0"), "loss_n": 0, "loss_q": Decimal("0"),
                        "loss_a": Decimal("0"), "none": 0, "extra_n": 0, "extra_q": Decimal("0"),
                        "net": Decimal("0"), "valued": 0}
                order.append(k)
            d = g[k]
            d["n"] += 1
            if r["status"] == S_SAME:
                d["same"] += 1
            elif r["status"] == S_OVER:
                d["over_n"] += 1
                d["over_q"] = q(d["over_q"] + r["diff"])
                d["over_a"] = q(d["over_a"] + (r["amount"] or Decimal("0")))
            elif r["status"] == S_LOSS:
                d["loss_n"] += 1
                d["loss_q"] = q(d["loss_q"] + r["diff"])
                d["loss_a"] = q(d["loss_a"] + (r["amount"] or Decimal("0")))
            elif r["status"] == S_NONE:
                d["none"] += 1
            elif r["status"] == S_EXTRA:
                d["extra_n"] += 1
                d["extra_q"] = q(d["extra_q"] + r["diff"])
            if r["amount"] is not None:
                d["net"] = q(d["net"] + r["amount"])
                d["valued"] += 1
        return [g[k] for k in order]

    by_wh = group("wh", "（未填仓库）")
    by_cat = group("cat", "未分类")

    def total(gs):
        t = {"name": "合计", "n": 0, "same": 0, "over_n": 0, "over_q": Decimal("0"),
             "over_a": Decimal("0"), "loss_n": 0, "loss_q": Decimal("0"), "loss_a": Decimal("0"),
             "none": 0, "extra_n": 0, "extra_q": Decimal("0"), "net": Decimal("0"), "valued": 0}
        for d in gs:
            for k in ("n", "same", "over_n", "over_a", "loss_n", "loss_a", "none", "extra_n",
                      "net", "valued"):
                t[k] = t[k] + d[k]
            for k in ("over_q", "loss_q", "extra_q"):
                t[k] = q(t[k] + d[k])
        return t

    # 处理建议分档
    adv = []
    for r in rows:
        if r["status"] in (S_OVER, S_LOSS):
            a = abs(r["amount"]) if r["amount"] is not None else Decimal("0")
            tier = next((t for t in TIERS if a >= t[0]), TIERS[-1])
            act = tier[2]
            tier = tier[1]
            if r["status"] == S_LOSS and r["focus"]:
                act += "；差异率超阈值，先确认是不是计量单位或换算倍率错（一盒 10 个记成了 1 个）"
            if r["status"] == S_OVER:
                act += "；盘盈多为收货未入账或发料未扣账，倒查单据再决定是否调账"
        elif r["status"] == S_NONE:
            tier, act = ("U 未盘点", "补盘：按账面清单逐项补点，补盘结果单独出一张表，不要用账面数顶替")
        elif r["status"] == S_EXTRA:
            tier, act = ("X 盘多", "倒查来源：漏建账 / 借入未入账 / 错仓 / 物料号写错，核实后补账或调拨")
        else:
            tier, act = ("—", "账实一致，不用处理")
        adv.append({"code": r["code"], "name": r["name"], "wh": r["wh"], "status": r["status"],
                    "diff": r["diff"], "rate": r["rate"], "amount": r["amount"],
                    "tier": tier, "act": act, "focus": r["focus"]})

    focus = [r for r in rows if r["focus"]]
    order = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: (order[p["lv"]], p["row"] or 0))

    return {"rows": rows, "problems": problems, "by_wh": by_wh, "by_cat": by_cat,
            "total_wh": total(by_wh), "total_cat": total(by_cat), "advice": adv,
            "focus": focus, "today": today, "rate_limit": rate_limit}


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.%]+", str(v)))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def build_diff_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "差异明细"
    head = ["序号", "物料号", "名称", "类别", "仓库", "库位", "单位", "账面数量", "实盘数量",
            "差异数量", "差异率", "单价", "差异金额", "状态", "关注", "盘点人", "盘点日期", "备注"]
    ws.append([f"盘点差异表（基准日 {meta['today']}，差异率阈值 {meta['limit']}%）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append(["差异数量 = 实盘 − 账面；差异率 = 差异数量 ÷ 账面（账面为 0 写 N/A）；"
               "差异金额 = 差异数量 × 单价。未盘点、盘多不算盘盈盘亏。"])
    ws.append(head)
    for j in range(1, len(head) + 1):
        c = ws.cell(3, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box

    rows = sorted(res["rows"], key=lambda r: (STATUS_ORDER.index(r["status"]), r["wh"], r["code"]))
    for i, r in enumerate(rows, 1):
        note = r["count_note"] or r["note"]
        ws.append([i, r["code"], r["name"], r["cat"], r["wh"], r["loc"], r["unit"],
                   float(r["book_qty"]) if r["book_qty"] is not None else None,
                   float(r["count_qty"]) if r["count_qty"] is not None else None,
                   float(r["diff"]) if r["diff"] is not None else None,
                   float(r["rate"]) if r["rate"] is not None else "N/A",
                   float(r["price"]) if r["price"] is not None else None,
                   float(r["amount"]) if r["amount"] is not None else None,
                   r["status"], "重点关注" if r["focus"] else "",
                   r["counter"], fmt_d(r["count_date"]), note])
        rr = 4 + i - 1
        for j in range(1, len(head) + 1):
            ws.cell(rr, j).border = box
        for j in (8, 9, 10, 12, 13):
            ws.cell(rr, j).number_format = "#,##0.###"
        ws.cell(rr, 11).number_format = "0.00%"
        if r["status"] == S_LOSS:
            ws.cell(rr, 14).fill = red
        elif r["status"] == S_OVER:
            ws.cell(rr, 14).fill = green
        elif r["status"] == S_NONE:
            ws.cell(rr, 14).fill = yellow
        if r["focus"]:
            for j in (10, 11, 13, 15):
                ws.cell(rr, j).fill = yellow
    tot = 4 + len(rows)
    ws.cell(tot, 1, "合计").font = Font(bold=True)
    ws.cell(tot, 3, f"{len(rows)} 个物料").font = Font(bold=True)
    ws.cell(tot, 13, float(res["total_cat"]["net"])).number_format = "#,##0.00"
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).font = Font(bold=True)
        ws.cell(tot, j).fill = PatternFill("solid", fgColor="E2EFDA")
        ws.cell(tot, j).border = box
    for j, w in enumerate([6, 13, 16, 10, 11, 10, 7, 11, 11, 11, 10, 9, 13, 8, 10, 9, 12, 20], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("异常清单")
    head2 = ["级别", "行号", "对象", "问题", "怎么改"]
    ws2.append(head2)
    for j in range(1, len(head2) + 1):
        c = ws2.cell(1, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    for i, p in enumerate(res["problems"], 2):
        ws2.append([p["lv"], p["row"] or "", p["who"], p["what"], p["fix"]])
        fill = red if p["lv"] == "✘" else (yellow if p["lv"] == "⚠" else None)
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = box
            ws2.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
            if fill:
                ws2.cell(i, j).fill = fill
    for j, w in enumerate([6, 7, 18, 48, 56], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    return len(rows)


def _summary_sheet(ws, title, groups, total, head_fill, box, center, green, red):
    from openpyxl.styles import Alignment, Font
    head = ["分组", "物料数", "一致", "盘盈笔数", "盘盈数量", "盘盈金额", "盘亏笔数", "盘亏数量",
            "盘亏金额", "未盘点", "盘多笔数", "盘多数量", "净差异金额"]
    ws.append([title])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append(head)
    for j in range(1, len(head) + 1):
        c = ws.cell(2, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    for g in groups:
        ws.append([g["name"], g["n"], g["same"], g["over_n"], float(g["over_q"]),
                   float(g["over_a"]), g["loss_n"], float(g["loss_q"]), float(g["loss_a"]),
                   g["none"], g["extra_n"], float(g["extra_q"]), float(g["net"])])
    ws.append([total["name"], total["n"], total["same"], total["over_n"], float(total["over_q"]),
               float(total["over_a"]), total["loss_n"], float(total["loss_q"]),
               float(total["loss_a"]), total["none"], total["extra_n"], float(total["extra_q"]),
               float(total["net"])])
    last = len(groups) + 3
    for r in range(3, last + 1):
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = box
            if j in (5, 6, 8, 9, 12, 13):
                ws.cell(r, j).number_format = "#,##0.###"
    for j in range(1, len(head) + 1):
        ws.cell(last, j).font = Font(bold=True)
        ws.cell(last, j).fill = green
    for r in range(3, last):
        v = ws.cell(r, 13).value or 0
        if v < 0:
            ws.cell(r, 13).font = Font(color="C00000", bold=True)
        elif v > 0:
            ws.cell(r, 13).font = Font(color="1F7A1F")
    return last


def build_summary_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "按仓库"
    _summary_sheet(ws, f"盘盈亏汇总·按仓库（账实差异，基准日 {meta['today']}）",
                   res["by_wh"], res["total_wh"], head_fill, box, center, green, None)
    for j, w in enumerate([16, 9, 7, 9, 11, 12, 9, 11, 12, 8, 9, 10, 13], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("按类别")
    _summary_sheet(ws2, f"盘盈亏汇总·按类别（账实差异，基准日 {meta['today']}）",
                   res["by_cat"], res["total_cat"], head_fill, box, center, green, None)
    for j, w in enumerate([16, 9, 7, 9, 11, 12, 9, 11, 12, 8, 9, 10, 13], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("说明")
    t = res["total_wh"]
    lines = [
        ("盘点基准日", meta["today"]),
        ("账面物料数", t["n"]),
        ("一致", t["same"]),
        ("盘盈", f"{t['over_n']} 笔，{qty(t['over_q'])} 件，{money(t['over_a'])} 元"),
        ("盘亏", f"{t['loss_n']} 笔，{qty(t['loss_q'])} 件，{money(t['loss_a'])} 元"),
        ("未盘点", t["none"]),
        ("盘多（账面没有）", f"{t['extra_n']} 笔，{qty(t['extra_q'])} 件"),
        ("差异金额合计（净）", f"{money(t['net'])} 元"),
        ("其中能计价的行", f"{t['valued']} 行；没有单价的行金额不计入合计"),
        ("重点关注", f"{len(res['focus'])} 个物料（差异率绝对值超过 {meta['limit']}%）"),
        ("口径", "差异数量 = 实盘 − 账面；差异率 = 差异数量 ÷ 账面数量，账面为 0 记 N/A；"
                 "差异金额 = 差异数量 × 单价；盘盈为正、盘亏为负，净差异金额 = 盘盈 + 盘亏。"),
        ("未盘点、盘多", "单列，不进盘盈盘亏；未盘点的物料既不算一致也不算差异，要补盘。"),
        ("按类别", "账面表没有类别列时，全部记「未分类」；类别靠账面表的类别列，实盘表不提供。"),
        ("净差异金额", "正数是净盘盈，负数是净盘亏；同一仓库一盈一亏会互相抵，"
                       "看风险还要看盘盈、盘亏两列各自的大小。"),
    ]
    ws3.append(["项目", "内容"])
    for j in range(1, 3):
        c = ws3.cell(1, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.border = box
    for k, v in lines:
        ws3.append([k, v if not isinstance(v, int) else v])
        r = ws3.max_row
        ws3.cell(r, 1).font = Font(bold=True)
        ws3.cell(r, 2).alignment = Alignment(vertical="top", wrap_text=True)
        ws3.cell(r, 1).border = box
        ws3.cell(r, 2).border = box
    ws3.column_dimensions["A"].width = 22
    ws3.column_dimensions["B"].width = 78
    ws3.append([])
    ws3.append(["声明", DISCLAIM])
    ws3.cell(ws3.max_row, 2).alignment = Alignment(vertical="top", wrap_text=True)

    wb.save(str(out))


def build_advice_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    red = PatternFill("solid", fgColor="FFC7CE")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "建议清单"
    head = ["序号", "物料号", "名称", "仓库", "状态", "差异数量", "差异率", "差异金额", "档位",
            "处理建议"]
    ws.append([f"盘点处理建议（按差异金额分档，基准日 {meta['today']}）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append(["档位：A ≥1000 元，B ≥200，C ≥50，D ≥10，E <10；未盘点、盘多单列。"
               "建议是管理动作，调账要按单位制度审批。"])
    ws.append(head)
    for j in range(1, len(head) + 1):
        c = ws.cell(3, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box

    order = {"A": 0, "B": 1, "C": 2, "D": 3, "E": 4, "U": 5, "X": 6, "—": 7}
    adv = sorted(res["advice"], key=lambda a: (order.get(a["tier"][:1], 9),
                                              -(abs(a["amount"]) if a["amount"] is not None else 0)))
    for i, a in enumerate(adv, 1):
        ws.append([i, a["code"], a["name"], a["wh"], a["status"],
                   float(a["diff"]) if a["diff"] is not None else None,
                   float(a["rate"]) if a["rate"] is not None else "N/A",
                   float(a["amount"]) if a["amount"] is not None else None,
                   a["tier"], a["act"]])
        r = 4 + i - 1
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = box
            ws.cell(r, j).alignment = Alignment(vertical="top", wrap_text=(j == 10))
        for j in (6, 8):
            ws.cell(r, j).number_format = "#,##0.###"
        ws.cell(r, 7).number_format = "0.00%"
        if a["tier"].startswith(("A", "B")):
            ws.cell(r, 9).fill = red
        elif a["tier"].startswith(("C", "D")):
            ws.cell(r, 9).fill = yellow
        elif a["tier"].startswith(("U", "X")):
            ws.cell(r, 9).fill = green
    for j, w in enumerate([6, 13, 16, 11, 9, 11, 10, 12, 11, 62], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("分档统计")
    head2 = ["档位", "笔数", "差异数量合计", "差异金额合计", "金额占比", "说明"]
    ws2.append(head2)
    for j in range(1, len(head2) + 1):
        c = ws2.cell(1, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    total = sum((abs(a["amount"]) for a in adv if a["amount"] is not None), Decimal("0"))
    buckets = {}
    for a in adv:
        t = a["tier"]
        b = buckets.setdefault(t, {"n": 0, "q": Decimal("0"), "a": Decimal("0")})
        b["n"] += 1
        b["q"] = q(b["q"] + (a["diff"] or Decimal("0")))
        b["a"] = q(b["a"] + abs(a["amount"]) if a["amount"] is not None else b["a"])
    tier_note = {t[1]: t[2] for t in TIERS}
    tier_note["U 未盘点"] = "账面有、实盘表里没有，要补盘"
    tier_note["X 盘多"] = "实盘有、账面没有，要倒查来源"
    tier_note["—"] = "账实一致"
    for t in sorted(buckets, key=lambda x: order.get(x[:1], 9)):
        b = buckets[t]
        share = (b["a"] / total) if total else Decimal("0")
        ws2.append([t, b["n"], float(b["q"]), float(b["a"]), float(share),
                    tier_note.get(t, "")])
    last = ws2.max_row + 1
    ws2.cell(last, 1, "合计").font = Font(bold=True)
    ws2.cell(last, 2, len(adv))
    ws2.cell(last, 4, float(total))
    for j in range(1, len(head2) + 1):
        ws2.cell(last, j).fill = PatternFill("solid", fgColor="E2EFDA")
        ws2.cell(last, j).border = box
    for r in range(2, last + 1):
        for j in range(1, len(head2) + 1):
            ws2.cell(r, j).border = box
        ws2.cell(r, 4).number_format = "#,##0.00"
        ws2.cell(r, 3).number_format = "#,##0.###"
        ws2.cell(r, 5).number_format = "0.00%"
    for j, w in enumerate([14, 8, 14, 15, 11, 52], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("重点清单")
    head3 = ["排名", "物料号", "名称", "仓库", "状态", "差异数量", "差异率", "差异金额",
             "差异金额绝对值", "关注"]
    ws3.append([f"重点清单：按差异金额绝对值从大到小（基准日 {meta['today']}）"])
    ws3["A1"].font = Font(bold=True, size=12)
    ws3.append(["没有单价的行金额排 0，排在最后；金额大和比例大要分开看——"
                "一颗 5 元的芯片少 300 个，金额不一定比 2000 元的设备少 1 台大。"])
    ws3.append(head3)
    for j in range(1, len(head3) + 1):
        c = ws3.cell(3, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    ranked = sorted(res["rows"],
                    key=lambda r: (-(abs(r["amount"]) if r["amount"] is not None else Decimal("-1")),
                                   r["code"]))
    for i, r in enumerate(ranked, 1):
        a = abs(r["amount"]) if r["amount"] is not None else None
        ws3.append([i, r["code"], r["name"], r["wh"], r["status"],
                    float(r["diff"]) if r["diff"] is not None else None,
                    float(r["rate"]) if r["rate"] is not None else "N/A",
                    float(r["amount"]) if r["amount"] is not None else None,
                    float(a) if a is not None else None,
                    "重点关注" if r["focus"] else ""])
        rr = 4 + i - 1
        for j in range(1, len(head3) + 1):
            ws3.cell(rr, j).border = box
        for j in (6, 8, 9):
            ws3.cell(rr, j).number_format = "#,##0.###"
        ws3.cell(rr, 7).number_format = "0.00%"
        if r["status"] == S_LOSS and i <= 3:
            for j in range(1, len(head3) + 1):
                ws3.cell(rr, j).fill = red
    for j, w in enumerate([6, 13, 16, 11, 9, 11, 10, 12, 15, 11], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    ws3.freeze_panes = "C4"

    wb.save(str(out))


# ---------- 打印汇总 ----------

def build_summary(res, meta):
    t = res["total_wh"]
    print(f"\n一、总体")
    print(f"  物料 {t['n']} 个：一致 {t['same']}，盘盈 {t['over_n']} 笔（{qty(t['over_q'])} 件，"
          f"{money(t['over_a'])} 元），盘亏 {t['loss_n']} 笔（{qty(t['loss_q'])} 件，"
          f"{money(t['loss_a'])} 元），未盘点 {t['none']}，盘多 {t['extra_n']} 笔（{qty(t['extra_q'])} 件）")
    print(f"  差异金额合计（净）：{money(t['net'])} 元"
          + ("　注意：有行没有单价，金额没算进去" if t["valued"] < t["n"] else ""))
    print(f"  重点关注（差异率绝对值 > {meta['limit']}%）：{len(res['focus'])} 个物料")

    def block(title, groups, total):
        rows = [[g["name"], g["n"], g["over_n"], qty(g["over_q"]), money(g["over_a"]),
                 g["loss_n"], qty(g["loss_q"]), money(g["loss_a"]), g["none"],
                 g["extra_n"], money(g["net"])] for g in groups]
        rows.append([total["name"], total["n"], total["over_n"], qty(total["over_q"]),
                     money(total["over_a"]), total["loss_n"], qty(total["loss_q"]),
                     money(total["loss_a"]), total["none"], total["extra_n"],
                     money(total["net"])])
        print(f"\n{title}")
        print_table(["分组", "物料", "盈笔", "盈数量", "盈金额", "亏笔", "亏数量", "亏金额",
                     "未盘", "盘多", "净差异"], rows)

    block("二、按仓库", res["by_wh"], res["total_wh"])
    block("三、按类别", res["by_cat"], res["total_cat"])

    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    print(f"\n四、数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条")
    for p in res["problems"][:8]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where}　{p['what']}")
    if len(res["problems"]) > 8:
        print(f"  （还有 {len(res['problems']) - 8} 条，见「异常清单」）")
    if not res["problems"]:
        print("  没发现问题。")

    if res["focus"]:
        print(f"\n五、重点物料（差异率超阈值，按金额排序）")
        top = sorted(res["focus"],
                     key=lambda r: -(abs(r["amount"]) if r["amount"] is not None else 0))[:6]
        print_table(["物料号", "名称", "仓库", "差异数量", "差异率", "差异金额"],
                    [[r["code"], r["name"][:10], r["wh"], qty(r["diff"]), pct(r["rate"]),
                      money(r["amount"])] for r in top])


# ---------- 命令 ----------

def cmd_count(a):
    today = parse_date(a.today) or date.today()
    limit = to_dec(a.rate_limit)
    if limit is None or limit < 0:
        raise hk.UserError("--rate-limit 写一个非负数，比如 5 表示 5%")
    book_f, book_sheet, book_rows, bhrow, bcols = load_table(
        a.book, a.book_sheet, BOOK_ALIASES, BOOK_ORDER, "账面库存表")
    cnt_f, cnt_sheet, cnt_rows, chrow, ccols = load_table(
        a.count, a.count_sheet, COUNT_ALIASES, COUNT_ORDER, "实盘记录表")
    book = parse_rows(book_rows, bhrow, bcols, BOOK_ORDER, ("code", "qty"))
    cnt = parse_rows(cnt_rows, chrow, ccols, COUNT_ORDER, ("code", "qty"))
    if not book:
        raise hk.UserError(f"「{book_sheet}」里只有表头，没有账面数据；先跑 sample 看看表该怎么填")
    if not cnt:
        raise hk.UserError(f"「{cnt_sheet}」里只有表头，没有实盘数据；先跑 sample 看看表该怎么填")
    res = analyze(book, cnt, today, limit)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    f1 = hk.new_path(out_dir / "盘点差异表.xlsx")
    f2 = hk.new_path(out_dir / "盘盈亏汇总.xlsx")
    f3 = hk.new_path(out_dir / "处理建议.xlsx")
    meta = {"today": today.isoformat(), "limit": f"{limit.normalize():f}",
            "book": book_f.name, "count": cnt_f.name}
    build_diff_xlsx(f1, res, meta)
    build_summary_xlsx(f2, res, meta)
    build_advice_xlsx(f3, res, meta)

    print(f"读表：{book_f.name}（工作表「{book_sheet}」）账面 {len(book)} 行；"
          f"{cnt_f.name}（工作表「{cnt_sheet}」）实盘 {len(cnt)} 行")
    print("账面认出列：" + "、".join(BOOK_NAME[r] for r in BOOK_ORDER if r in bcols))
    print("实盘认出列：" + "、".join(COUNT_NAME[r] for r in COUNT_ORDER if r in ccols))
    if "cat" not in bcols:
        print("  账面没有「类别」列：按类别汇总全部记「未分类」，需要的话加一列再跑。")
    build_summary(res, meta)
    print("\n已生成：")
    print(f"  {f1}　2 张表：差异明细（逐行差异率、金额、五种状态）、异常清单")
    print(f"  {f2}　3 张表：按仓库、按类别、说明（口径和合计）")
    print(f"  {f3}　3 张表：建议清单（按金额分档）、分档统计、重点清单（按金额绝对值排序）")
    print("\n差异表里「未盘点」要补盘、「盘多」要倒查来源，这两类不进盘盈盘亏合计。"
          "改过表之后重新跑一次，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    """内置小例子自检：算得对不对，不依赖任何文件"""
    print("内置例子自检（仓库盘点差异）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def B(row, code, qty, price, wh="一号仓", cat="电子元件", name=""):
        return {"row": row, "code": code, "name": name or code, "cat": cat, "wh": wh,
                "loc": "", "unit": "个", "qty": Decimal(str(qty)) if qty is not None else None,
                "raw_qty": qty, "price": Decimal(str(price)) if price is not None else None,
                "note": "", "key": code.upper()}

    def C(row, code, qty, counter="张伟", d="2026-11-28"):
        return {"row": row, "code": code, "qty": Decimal(str(qty)) if qty is not None else None,
                "raw_qty": qty, "counter": counter,
                "date": date.fromisoformat(d), "raw_date": d, "note": "", "key": code.upper()}

    today = date(2026, 12, 6)

    print("\n例子 1：盘盈 +20（4%）、盘亏 -15（-5%）、一致、未盘点")
    book = [B(2, "M-1001", 1000, "0.50"), B(3, "M-1002", 300, "1.20"),
            B(4, "M-1003", 200, "3.00"), B(5, "M-1004", 150, "2.00")]
    cnt = [C(2, "M-1001", 1020), C(3, "M-1002", 285), C(4, "M-1003", 200)]
    r = analyze(book, cnt, today, Decimal("5"))
    st = {x["code"]: x for x in r["rows"]}
    ok(st["M-1001"]["status"] == S_OVER, "M-1001 实盘 1020 − 账面 1000 = +20 → 盘盈")
    ok(st["M-1001"]["diff"] == Decimal("20") and st["M-1001"]["amount"] == Decimal("10.00"),
       f"差异金额 = 20 × 0.50 = {money(st['M-1001']['amount'])}（应 10.00）")
    ok(st["M-1002"]["status"] == S_LOSS and st["M-1002"]["amount"] == Decimal("-18.00"),
       f"M-1002 实盘 285 − 账面 300 = −15，金额 −15 × 1.20 = {money(st['M-1002']['amount'])}")
    ok(st["M-1003"]["status"] == S_SAME and st["M-1003"]["diff"] == 0, "M-1003 账实一致")
    ok(st["M-1004"]["status"] == S_NONE and st["M-1004"]["diff"] is None,
       "M-1004 账面有、实盘没盘 → 未盘点，差异留空")
    ok(r["total_wh"]["net"] == Decimal("-8.00"),
       f"净差异金额 = 10.00 − 18.00 = {money(r['total_wh']['net'])}（应 -8.00）")

    print("\n例子 2：差异率 5.00% 不标重点关注，5.01% 标（超过阈值才算）")
    ok(st["M-1002"]["focus"] is False, "300 账实差 −15 正好 5.00%，不标关注（阈值是「超过」）")
    r2 = analyze([B(2, "M-2001", 199, "1.00"), B(3, "M-2002", 100, "1.00")],
                 [C(2, "M-2001", 209), C(3, "M-2002", 95)], today, Decimal("5"))
    d2 = {x["code"]: x for x in r2["rows"]}
    ok(d2["M-2001"]["focus"] is True, "199 → 209 是 5.03%，标重点关注")
    r2b = analyze([B(2, "M-2002", 100, "1.00")], [C(2, "M-2002", 95)], today, Decimal("10"))
    ok(r2b["rows"][0]["focus"] is False, "--rate-limit 10 时 −5% 不再标关注（阈值可配）")

    print("\n例子 3：盘多（账面没有）、账面为 0 差异率写 N/A")
    r3 = analyze([B(2, "M-3001", 100, "1.00")], [C(2, "M-3001", 100), C(3, "M-9009", 12)],
                 today, Decimal("5"))
    e = [x for x in r3["rows"] if x["code"] == "M-9009"][0]
    ok(e["status"] == S_EXTRA and e["diff"] == Decimal("12") and e["amount"] is None,
       "M-9009 实盘 12、账面没有 → 盘多，无单价金额留空")
    ok(e["rate"] is None, "盘多的差异率写 N/A（账面为 0 不能除）")
    r3b = analyze([B(2, "M-3002", 0, "5.00")], [C(2, "M-3002", 3)], today, Decimal("5"))
    ok(r3b["rows"][0]["rate"] is None and r3b["rows"][0]["status"] == S_OVER,
       "账面 0、实盘 3 → 盘盈，差异率 N/A")

    print("\n例子 4：重复盘点、实盘为负、物料号为空")
    r4 = analyze([B(2, "M-1001", 100, "1.00")],
                 [C(2, "M-1001", 98), C(3, "M-1001", 120),
                  {"row": 4, "code": "M-1001", "qty": Decimal("-5"), "raw_qty": -5,
                   "counter": "", "date": None, "raw_date": "", "note": "", "key": "M-1001"},
                  {"row": 5, "code": "", "qty": Decimal("5"), "raw_qty": 5, "counter": "",
                   "date": None, "raw_date": "", "note": "", "key": ""}],
                 today, Decimal("5"))
    bad = " ".join(p["what"] for p in r4["problems"] if p["lv"] == "✘")
    ok("重复盘点" in bad, "同一物料盘两次 → 报 ✘ 重复盘点")
    ok("负数" in bad, "实盘 −5 → 报 ✘ 实盘为负")
    ok("物料号是空的" in bad, "实盘物料号为空 → 报 ✘")
    ok(r4["rows"][0]["count_qty"] == Decimal("98"),
       "重复盘点按第一次的 98 算，第二条不入账")

    print("\n例子 5：单价为 0、按仓库和类别汇总")
    r5 = analyze([B(2, "M-1", 10, "0", wh="一号仓", cat="包材"),
                  B(3, "M-2", 10, "2.00", wh="二号仓", cat="包材"),
                  B(4, "M-3", 10, "1.00", wh="一号仓", cat="电子元件")],
                 [C(2, "M-1", 12), C(3, "M-2", 15), C(4, "M-3", 9)], today, Decimal("5"))
    ok(any("单价是 0" in p["what"] for p in r5["problems"]), "单价 0 → 报 ⚠")
    w1 = [g for g in r5["by_wh"] if g["name"] == "一号仓"][0]
    ok(w1["over_a"] == Decimal("0.00") and w1["loss_a"] == Decimal("-1.00"),
       f"一号仓：M-1 盘盈 0 元、M-3 盘亏 −1.00，净差异 {money(w1['net'])}")
    ok(r5["total_cat"]["net"] == Decimal("9.00"),
       f"按类别合计净差异 {money(r5['total_cat']['net'])}"
       "（包材 5×2=10.00，电子元件 −1.00，应 9.00）")

    print("\n例子 6：处理建议分档（A≥1000、B≥200、C≥50、D≥10、E<10）")
    r6 = analyze([B(2, "M-1", 100, "10.00"), B(3, "M-2", 100, "1.00"),
                  B(4, "M-3", 100, "20.00"), B(5, "M-4", 100, "0.01")],
                 [C(2, "M-1", 50), C(3, "M-2", 90), C(4, "M-3", 96), C(5, "M-4", 96),
                  C(6, "M-9", 1)],
                 today, Decimal("5"))
    tiers = {a["code"]: a["tier"] for a in r6["advice"]}
    ok(tiers["M-1"].startswith("B"), f"M-1 差异 −500.00 元 → {tiers['M-1']}")
    ok(tiers["M-3"].startswith("C"), f"M-3 差异 −80.00 元 → {tiers['M-3']}")
    ok(tiers["M-2"].startswith("D"), f"M-2 差异 −10.00 元 → {tiers['M-2']}（10 元整进 D 档）")
    ok(tiers["M-4"].startswith("E"), f"M-4 差异 −0.04 元 → {tiers['M-4']}")
    ok(tiers["M-9"].startswith("X"), f"M-9 盘多 → {tiers['M-9']}")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：盘盈盘亏方向、差异金额、N/A、阈值边界、重复盘点、负数、盘多、"
          "按仓库类别汇总、建议分档都对。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = parse_date(a.today) or date.today()
    out_dir = Path(a.out).expanduser() if a.out else Path.cwd()
    bpath = hk.new_path(out_dir / "账面库存.xlsx")
    cpath = hk.new_path(out_dir / "实盘记录.xlsx")
    head_fill = PatternFill("solid", fgColor="DCE6F1")

    bhead = ["物料号", "名称", "类别", "仓库", "库位", "单位", "账面数量", "单价", "备注"]
    books = [
        ("M-1001", "电阻 10kΩ", "电子元件", "一号仓", "A-01-1", "个", 1000, 0.50, ""),
        ("M-1002", "电阻 22kΩ", "电子元件", "一号仓", "A-01-2", "个", 800, 0.50, ""),
        ("M-1003", "电容 100μF", "电子元件", "一号仓", "A-02-1", "个", 500, 0.80, ""),
        ("M-1004", "电容 470μF", "电子元件", "二号仓", "B-01-1", "个", 300, 1.20, ""),
        ("M-2001", "螺丝 M4×10", "五金件", "一号仓", "C-01-1", "盒", 200, 3.00, "每盒 100 颗"),
        ("M-2002", "螺母 M4", "五金件", "一号仓", "C-01-2", "盒", 150, 2.00, ""),
        ("M-2003", "平垫片 M4", "五金件", "二号仓", "C-02-1", "包", 400, 0.60, ""),
        ("M-3001", "纸箱 大号", "包材", "二号仓", "D-01-1", "个", 120, 2.50, "这批没盘到"),
        ("M-3002", "气泡膜", "包材", "二号仓", "D-01-2", "卷", 60, 6.00, ""),
        ("M-4001", "电源适配器 12V", "电子元件", "一号仓", "A-03-1", "个", 80, 45.00, ""),
        ("M-4002", "数据线 1m", "电子元件", "二号仓", "B-02-1", "条", 250, 8.00, ""),
        ("M-5001", "打包带", "包材", "一号仓", "D-03-1", "卷", 40, 12.00, ""),
        ("M-5002", "封箱胶带", "包材", "一号仓", "D-03-2", "卷", 90, 4.00, ""),
        ("M-5003", "标签贴 50×30", "包材", "一号仓", "D-03-3", "卷", 100, 1.50, ""),
        ("M-9001", "旧版说明书", "包材", "二号仓", "E-01-1", "本", 30, 0, "待报废"),
    ]
    wb = Workbook()
    ws = wb.active
    ws.title = "账面库存"
    ws["A1"] = "账面库存（示例，数字是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = "一行一个物料；「类别」列可以没有，没有就全部按「未分类」汇总。单价单位：元。"
    ws.merge_cells("A2:I2")
    for j, h in enumerate(bhead, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(books, 4):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 7:
                c.number_format = "#,##0"
            if j == 8:
                c.number_format = "#,##0.00"
    for j, w in enumerate([12, 18, 10, 9, 10, 7, 11, 9, 14], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    chead = ["物料号", "实盘数量", "盘点人", "盘点日期", "备注"]
    counts = [
        ("M-1001", 1000, "张伟", -8, "一致"),
        ("M-1002", 800, "张伟", -8, "一致"),
        ("M-1002", 802, "李娜", -7, "重复盘点：同一物料盘了两次"),
        ("M-1003", 520, "张伟", -8, "盘盈 20，差 4%"),
        ("M-1004", 285, "李娜", -7, "盘亏 15，正好 -5%，不超阈值"),
        ("M-2001", 194, "张伟", -8, "盘亏 6，差 -3%"),
        ("M-2002", 150, "李娜", -7, "一致"),
        ("M-2003", 426, "张伟", -8, "盘盈 26，差 6.5%，超阈值"),
        ("M-3002", 56, "李娜", -7, "盘亏 4，差 -6.67%，超阈值"),
        ("M-4001", 78, "张伟", -8, "盘亏 2，金额 -90"),
        ("M-4002", 250, "李娜", -7, "一致"),
        ("M-5001", 45, "张伟", -8, "盘盈 5，差 12.5%，超阈值"),
        ("M-5002", 88, "李娜", -7, "盘亏 2"),
        ("M-5003", -5, "张伟", -8, "故意填负数，试异常检查"),
        ("M-9001", 30, "李娜", -7, "一致，但单价是 0"),
        ("M-7001", 12, "张伟", -8, "账面没有这个物料号，盘多"),
    ]
    wb2 = Workbook()
    ws2 = wb2.active
    ws2.title = "实盘记录"
    ws2["A1"] = "实盘记录（示例，覆盖一致、盘盈、盘亏、未盘点、盘多、重复盘点、实盘为负）"
    ws2["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(chead, 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, (code, n, who, off, note) in enumerate(counts, 4):
        d = today + timedelta(days=off)
        for j, v in enumerate([code, n, who, d, note], 1):
            c = ws2.cell(i, j, v)
            if j == 2:
                c.number_format = "#,##0"
            if j == 4:
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([12, 11, 9, 12, 34], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb2.create_sheet("问题示例")
    ws3["A1"] = "问题示例表：故意留了 4 处问题，跑 count 账面库存.xlsx 实盘记录.xlsx --count-sheet 问题示例 看会不会被抓出来"
    ws3["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(chead, 1):
        c = ws3.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    bad = [
        ("", 5, "张伟", today + timedelta(days=-6), "1. 物料号为空"),
        ("M-1001", "一箱", "张伟", today + timedelta(days=-6), "2. 数量写成文字，认不出"),
        ("M-1003", "200", "张伟", "上周", "3. 日期认不出，数量是文本"),
        ("M-8888", 3, "", today + timedelta(days=-6), "4. 账面没有 → 盘多"),
    ]
    for i, (code, n, who, d, note) in enumerate(bad, 4):
        for j, v in enumerate([code, n, who, d, note], 1):
            c = ws3.cell(i, j, v)
            if isinstance(v, date):
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([12, 11, 9, 12, 40], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(bpath))
    wb2.save(str(cpath))
    print(f"已存：{bpath}（{len(books)} 个物料，含类别列，单价 0 的一个）")
    print(f"已存：{cpath}（两张表：实盘记录、问题示例）")
    print("实盘记录覆盖：一致 5、盘盈 3（+20/+26/+5）、盘亏 6（含实盘为负 -5）、未盘点 1、"
          "盘多 1、重复盘点 1。")
    print("手算核对：盘盈 51 件 91.60 元，盘亏 -134 件 -315.50 元，净差异 -223.90 元。")
    print("\n接着跑：count 账面库存.xlsx 实盘记录.xlsx")
    print("　　　　count 账面库存.xlsx 实盘记录.xlsx --count-sheet 问题示例")
    print("　　　　check（内置例子自检）")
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
    try:
        from decimal import Decimal as _D
        if _D("0.1") + _D("0.2") != _D("0.3"):
            ok = False
            print("Decimal 算得不对，Python 环境有问题")
    except Exception:  # noqa: BLE001
        ok = False
        print("标准库 decimal 用不了")
    print("只用 openpyxl 和标准库（decimal 做数量和金额），不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="st.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("count", help="出盘点差异表、盘盈亏汇总、处理建议三个 Excel")
    c.add_argument("book", help="账面库存表（xlsx/csv：物料号、名称、仓库、库位、单位、账面数量、单价）")
    c.add_argument("count", help="实盘记录表（xlsx/csv：物料号、实盘数量、盘点人、盘点日期、备注）")
    c.add_argument("--book-sheet", help="账面库存在 Excel 的第几张表")
    c.add_argument("--count-sheet", help="实盘记录在 Excel 的第几张表")
    c.add_argument("--rate-limit", default=str(RATE_LIMIT),
                   help="差异率绝对值超过多少算重点关注（百分数），默认 5")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算（默认今天），只写进表头")

    c = s.add_parser("check", help="内置小例子自检：差异率、金额、五种状态、重复盘点、分档")
    c.add_argument("--today", help="自检用的基准日（默认 2026-12-06，固定值方便核对）")

    c = s.add_parser("sample", help="造示例：账面库存 + 实盘记录（含重复盘点、实盘为负、盘多）")
    c.add_argument("--out", help="存到哪个目录")
    c.add_argument("--today", help="示例盘点日期按哪天往前排（默认今天）")
    return hk.run(p, {"count": cmd_count, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
