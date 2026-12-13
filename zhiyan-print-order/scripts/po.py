"""印刷品台账：读印刷订单（单号、品名、规格、数量、单价、打样费、下单日、约定交付日、实际交付日、
供应商、验收结果）和可选的收货记录（单号、收货日、收货数量），算每单金额（数量 × 单价 + 打样费）、
延误天数、验收合格率，按品名和供应商汇总费用与延误，标延误、超预算、验收不合格、重复下单、
数量/单价异常；出印刷品台账 Excel（明细、按品名、按供应商、延误清单、不合格清单、异常清单）。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("印刷台账只按表里的数量、单价、打样费和日期算：单价、打样费以合同和报价单为准，"
            "交付日期以签收单为准；金额是应付参考，不含税差、运费、加急费和损耗。")

ALIASES = {
    "no": ("单号", "订单号", "印刷单号", "印刷订单号", "编号", "委托单号", "工单号"),
    "prod": ("品名", "产品名称", "产品", "印刷品", "印刷品名称", "名称", "印件名称"),
    "spec": ("规格", "规格型号", "尺寸", "开本", "纸张", "工艺", "印刷要求"),
    "qty": ("数量", "印刷数量", "印数", "份数", "订单数量", "印量"),
    "price": ("单价", "印刷单价", "合同单价", "含税单价", "报价"),
    "fee": ("打样费", "打样", "打样费用", "制版费", "拼版费", "打样制版费"),
    "order": ("下单日", "下单日期", "委托日", "委托日期", "下单时间", "印刷日期"),
    "due": ("约定交付日", "约定交付日期", "约定交期", "交货日期", "交付日期", "要求交付日",
            "应交付日", "交期"),
    "done": ("实际交付日", "实际交付日期", "实际交货日", "实际交货", "实际交付", "到货日期",
             "到货日", "实际到货日", "签收日"),
    "supplier": ("供应商", "印刷厂", "承印商", "印厂", "供货商", "承印单位", "印刷单位"),
    "accept": ("验收结果", "验收结论", "验收", "检验结果", "质检结果", "质量结论", "验收情况"),
    "note": ("备注", "说明", "备注说明"),
}

RECV_ALIASES = {
    "no": ("单号", "订单号", "印刷单号", "印刷订单号", "编号"),
    "date": ("收货日", "收货日期", "到货日期", "入库日期", "签收日期"),
    "qty": ("收货数量", "到货数量", "实收数量", "数量", "签收数量"),
    "note": ("备注", "说明"),
}

ROLE_ORDER = ["no", "prod", "spec", "qty", "price", "fee", "order", "due", "done",
              "supplier", "accept", "note"]

ROLE_NAME = {
    "no": "单号", "prod": "品名", "spec": "规格", "qty": "数量", "price": "单价",
    "fee": "打样费", "order": "下单日", "due": "约定交付日", "done": "实际交付日",
    "supplier": "供应商", "accept": "验收结果", "note": "备注",
}

ACC_OK = ("合格", "通过", "已验收", "验收合格", "合格入库", "ok", "Ok", "OK")
ACC_BAD = ("不合格", "不通过", "退货", "退印", "返工", "返印", "报废", "质次", "次品", "NG")
ACC_WAIT = ("待验", "未验收", "待检", "未检", "待验收", "待质检", "")

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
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


def score_order(cols):
    return len(cols) + (4 if "no" in cols else 0) + (4 if "qty" in cols else 0) \
        + (3 if "due" in cols else 0) + (2 if "prod" in cols else 0) + (1 if "supplier" in cols else 0)


def score_recv(cols):
    return (4 if "no" in cols else 0) + (3 if "qty" in cols else 0) + len(cols)


def find_header(rows, kind="order"):
    best = (-1, None, {})
    al = ALIASES if kind == "order" else RECV_ALIASES
    order = ROLE_ORDER if kind == "order" else ["no", "date", "qty", "note"]
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, al, order)
        sc = score_order(cols) if kind == "order" else score_recv(cols)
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


# ---------- 日期、数字、四舍五入 ----------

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
    for u in ("元", "份", "张", "册", "本", "套", "个", "本册", "pcs"):
        s = s.replace(u, "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?", s)
    if not m:
        return None
    x = float(m.group(1)) * {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


def r2(x):
    """金额四舍五入到分（银行家舍入会让 0.005 变成 0.00，这里按四舍五入）"""
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def money(x, nd=2):
    return "—" if x is None else f"{x:,.{nd}f}"


def fmt_d(d):
    return "" if d is None else d.isoformat()


def accept_kind(s):
    t = norm(s)
    if t in ACC_WAIT:
        return "待验"
    if t in ACC_BAD or any(k in t for k in ACC_BAD):
        return "不合格"
    if t in ACC_OK or any(k in t for k in ACC_OK):
        return "合格"
    return "?"


# ---------- 解析 ----------

def parse_orders(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            if j is None or j >= len(row):
                return None
            v = row[j]
            return None if (isinstance(v, str) and not v.strip()) else v

        raw = {r: g(r) for r in ROLE_ORDER}
        if all(raw[r] is None for r in ("no", "prod", "qty", "price", "fee", "due", "done")):
            continue
        out.append({
            "row": i + 1,
            "no": str(raw["no"]).strip() if raw["no"] is not None else "",
            "prod": str(raw["prod"]).strip() if raw["prod"] is not None else "",
            "spec": str(raw["spec"]).strip() if raw["spec"] is not None else "",
            "qty": to_num(raw["qty"]),
            "price": to_num(raw["price"]),
            "fee": to_num(raw["fee"]),
            "qty_raw": raw["qty"],
            "price_raw": raw["price"],
            "fee_raw": raw["fee"],
            "order": parse_date(raw["order"]),
            "due": parse_date(raw["due"]),
            "done": parse_date(raw["done"]),
            "order_raw": raw["order"],
            "due_raw": raw["due"],
            "done_raw": raw["done"],
            "supplier": str(raw["supplier"]).strip() if raw["supplier"] is not None else "",
            "accept_raw": "" if raw["accept"] is None else str(raw["accept"]).strip(),
            "note": str(raw["note"]).strip() if raw["note"] is not None else "",
        })
    return out


def parse_receipts(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            if j is None or j >= len(row):
                return None
            v = row[j]
            return None if (isinstance(v, str) and not v.strip()) else v

        no = g("no")
        q = g("qty")
        if no is None and q is None:
            continue
        out.append({
            "row": i + 1,
            "no": str(no).strip() if no is not None else "",
            "date": parse_date(g("date")),
            "qty": to_num(q),
            "note": str(g("note") or "").strip(),
        })
    return out


def build(recs, today, recv=None, budget=None):
    """把订单行算成台账；返回 (有效单, 全部单, 问题列表, 预算信息)"""
    probs = []
    seen = {}
    items, dropped = [], []

    def add(lv, no, rn, what, fix):
        probs.append((lv, no, rn, what, fix))

    for r in recs:
        no, rn = r["no"], r["row"]
        if not no:
            add("✘", "（没写单号）", rn, "单号空着，这一行算不进台账", "填上印刷单号；一单一行，拆单用 -1、-2 后缀")
            dropped.append(r)
            continue
        if no in seen:
            add("✘", no, rn, f"单号重复：第 {seen[no]} 行已经有一模一样的单号，这一行不计入统计",
                "确认是重复录入就删掉这一行；真是两次下单就换个单号（比如加 -2）")
            dropped.append(r)
            continue
        seen[no] = rn

        bad = False
        if r["qty"] is None:
            add("✘", no, rn, "数量填的不是数字（或空着）", "写成 1000、1,000 这样的数；数量为 0 也算不出金额")
            bad = True
        elif r["qty"] <= 0:
            add("✘", no, rn, f"数量是 {r['qty']:g}，不是正数", "核实印数再填；数量 0 或负数会让金额和单价都失真")
            bad = True
        if r["price"] is None:
            add("✘", no, rn, "单价填的不是数字（或空着）", "按报价单填单价，单位是元；赠品也要填 0，别空着")
            bad = True
        elif r["price"] <= 0:
            add("✘", no, rn, f"单价是 {r['price']:g} 元，不是正数", "核实单价；单价 0 或负数的单不算金额，也不进汇总")
            bad = True
        if r["fee"] is not None and r["fee"] < 0:
            add("✘", no, rn, f"打样费是 {r['fee']:g} 元，是负数", "打样费按正数填，没收就打 0 或留空")
            bad = True
        if r["due"] is None:
            add("⚠", no, rn, "约定交付日认不出（或空着）", "填成 2026-03-10 这样；没有约定交期就算不了延误")
        if r["done"] is not None and r["done_raw"] is not None and parse_date(r["done_raw"]) is None:
            add("⚠", no, rn, "实际交付日认不出", "填成 2026-03-13 这样，或留空表示还没交")
        if r["order"] and r["due"] and r["due"] < r["order"]:
            add("✘", no, rn, f"约定交付日 {fmt_d(r['due'])} 早于下单日 {fmt_d(r['order'])}",
                "核对合同日期；日期倒挂会让延误天数算成负数")
            bad = True
        if r["order"] and r["done"] and r["done"] < r["order"]:
            add("✘", no, rn, f"实际交付日 {fmt_d(r['done'])} 早于下单日 {fmt_d(r['order'])}",
                "核对下单日和签收单日期")
            bad = True
        ak = accept_kind(r["accept_raw"])
        if ak == "?":
            add("⚠", no, rn, f"验收结果「{r['accept_raw']}」认不出", "统一写 合格 / 不合格 / 待验，认不出就不算进合格率")
        if bad:
            dropped.append(r)
            continue

        fee = r["fee"] or 0.0
        amt = r2(r["qty"] * r["price"] + fee)
        delay = None
        overdue = None
        if r["done"] and r["due"]:
            delay = (r["done"] - r["due"]).days
            st = "已交付" if delay <= 0 else "已交付延期"
        elif r["done"]:
            st = "已交付"
        elif r["due"]:
            if today > r["due"]:
                overdue = (today - r["due"]).days
                st = "逾期未交"
            else:
                st = "在途"
        else:
            st = "日期不全"
        items.append({
            "no": no, "prod": r["prod"] or "（没写品名）", "spec": r["spec"], "qty": r["qty"],
            "price": r["price"], "fee": fee, "amount": amt,
            "order": r["order"], "due": r["due"], "done": r["done"],
            "supplier": r["supplier"] or "（没写供应商）", "accept_raw": r["accept_raw"],
            "accept": ak, "state": st, "delay": delay, "overdue": overdue,
            "recv_qty": None, "short": None, "note": r["note"], "row": rn, "flags": [],
        })

    # 收货记录：同一单号可能分几次到货，数量累加
    if recv:
        by_no = {d["no"]: d for d in items}
        agg = {}
        for x in recv:
            if not x["no"]:
                add("⚠", "（收货记录没写单号）", x["row"], "收货记录缺单号，对不上订单", "补上单号")
                continue
            if x["qty"] is None:
                add("⚠", x["no"], x["row"], "收货数量不是数字", "填实际收到的份数")
                continue
            if x["no"] not in by_no:
                add("⚠", x["no"], x["row"], "收货记录里的单号在订单表里找不到", "核对单号；可能是别的批次或写错了")
                continue
            agg[x["no"]] = agg.get(x["no"], 0.0) + x["qty"]
        for no, q in agg.items():
            d = by_no[no]
            d["recv_qty"] = r2(q)
            if q + 1e-9 < d["qty"]:
                d["short"] = r2(d["qty"] - q)
                add("⚠", no, d["row"], f"收货 {q:g} 少于下单 {d['qty']:g}，短交 {d['short']:g}",
                    "问印刷厂补印还是减单；短交要在验收单上写明，别照全款结")

    for d in items:
        f = []
        if d["state"] == "已交付延期":
            f.append(f"延期 {d['delay']} 天")
        elif d["state"] == "逾期未交":
            f.append(f"逾期 {d['overdue']} 天未交")
        if d["accept"] == "不合格":
            f.append("验收不合格")
        if d["short"]:
            f.append(f"短交 {d['short']:g}")
        d["flags"] = f

    b = {"budget": budget, "total": sum(d["amount"] for d in items), "over": None}
    if budget is not None:
        if b["total"] > budget + 1e-9:
            b["over"] = r2(b["total"] - budget)
            add("⚠", "（合计）", 0, f"台账金额 {money(b['total'])} 元，超出预算 {money(b['over'])} 元",
                "按品名和供应商看哪块超了；要么砍量、要么换厂、要么追加预算审批")

    order = {"✘": 0, "⚠": 1, "·": 2}
    probs.sort(key=lambda p: (order[p[0]], p[2]))
    return items, dropped, probs, b


def validate_extra(recs, cols):
    """列和日期格式层面的提醒，单独列出来给 check 和主命令共用"""
    probs = []
    if "due" not in cols:
        probs.append(("✘", "（整张表）", 0, "没认出「约定交付日」列", "表头写成 约定交付日 / 交货日期 / 交付日期"))
    if "qty" not in cols:
        probs.append(("✘", "（整张表）", 0, "没认出「数量」列", "表头写成 数量 / 印数 / 份数"))
    if "price" not in cols:
        probs.append(("✘", "（整张表）", 0, "没认出「单价」列", "表头写成 单价 / 印刷单价"))
    if "accept" not in cols:
        probs.append(("·", "（整张表）", 0, "没有「验收结果」列", "加上这一列才能算合格率；没有就不算"))
    for r in recs:
        for k, name in (("order", "下单日"), ("due", "约定交付日"), ("done", "实际交付日")):
            raw = r[k + "_raw"]
            if raw is not None and str(raw).strip() and parse_date(raw) is None:
                probs.append(("⚠", r["no"] or "（没写单号）", r["row"],
                              f"{name}「{raw}」认不出是日期",
                              "改成 2026-03-10、2026/3/10、20260310 这样，别写「3月10日」"))
    return probs


# ---------- 汇总 ----------

def pct(a, b):
    return None if not b else a / b


def group_stats(items):
    def stat(rows):
        ok = [d for d in rows if d["accept"] == "合格"]
        bad = [d for d in rows if d["accept"] == "不合格"]
        late = [d for d in rows if (d["delay"] or 0) > 0]
        over = [d for d in rows if d["state"] == "逾期未交"]
        done = [d for d in rows if d["done"] is not None]
        late_done = [d for d in done if (d["delay"] or 0) > 0]
        return {
            "n": len(rows), "qty": sum(d["qty"] for d in rows),
            "amt": r2(sum(d["amount"] for d in rows)),
            "fee": r2(sum(d["fee"] for d in rows)),
            "late": len(late) + len(over),
            "late_days": sum(d["delay"] for d in late) + sum(d["overdue"] or 0 for d in over),
            "avg_late": ((sum(d["delay"] for d in late) + sum(d["overdue"] or 0 for d in over))
                         / (len(late) + len(over))) if (late or over) else None,
            "bad": len(bad), "accept_n": len(ok) + len(bad),
            "bad_rate": pct(len(bad), len(ok) + len(bad)),
            "done": len(done), "ontime": len(done) - len(late_done),
            "ontime_rate": pct(len(done) - len(late_done), len(done)) if done else None,
        }
    return stat


def by_key(items, key):
    out = {}
    for d in items:
        out.setdefault(d[key], []).append(d)
    return out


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


# ---------- Excel ----------

HEAD_FILL = "DCE6F1"
RED = "FFC7CE"
YELLOW = "FFEB9C"
GREEN = "E2EFDA"


def write_book(out, items, probs, b, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor=HEAD_FILL)
    red = PatternFill("solid", fgColor=RED)
    yellow = PatternFill("solid", fgColor=YELLOW)
    green = PatternFill("solid", fgColor=GREEN)
    stat = group_stats(items)

    total = r2(sum(d["amount"] for d in items))
    qty = sum(d["qty"] for d in items)
    late_rows = [d for d in items if (d["delay"] or 0) > 0]
    over_rows = [d for d in items if d["state"] == "逾期未交"]
    bad = [d for d in items if d["accept"] == "不合格"]
    acc_n = sum(1 for d in items if d["accept"] in ("合格", "不合格"))

    wb = Workbook()
    ws = wb.active
    ws.title = "明细"
    ws["A1"] = "印刷品台账"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"共 {len(items)} 单：品名 {len({d['prod'] for d in items})} 个、供应商 {len({d['supplier'] for d in items})} 个，"
        f"印数合计 {qty:,.0f}、金额合计 {money(total)} 元",
        f"交付：按期 {sum(1 for d in items if d['done'] and (d['delay'] or 0) <= 0)} 单、"
        f"延期 {len(late_rows)} 单（合计晚 {sum(d['delay'] for d in late_rows)} 天）、逾期未交 {len(over_rows)} 单",
        f"验收：合格 {sum(1 for d in items if d['accept'] == '合格')}、不合格 {len(bad)}、待验 "
        f"{sum(1 for d in items if d['accept'] == '待验')}；不合格率 "
        + (f"{len(bad) / acc_n * 100:.1f}%（{len(bad)}/{acc_n}）" if acc_n else "算不出来（还没有验收结果）"),
        (f"预算 {money(b['budget'])} 元：" + (f"超 {money(b['over'])} 元" if b["over"] else "没超")
         if b["budget"] is not None else "没填预算（要对比就加 --budget）"),
    ]
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    if meta:
        for i, t in enumerate(meta, 2 + len(lines)):
            ws.cell(i, 1, t)

    hrow = 2 + len(lines) + len(meta) + 1
    head = ["序号", "单号", "品名", "规格", "数量", "单价(元)", "打样费(元)", "金额(元)",
            "下单日", "约定交付日", "实际交付日", "交付状态", "延误天数", "验收结果",
            "供应商", "收货数量", "短交", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 4)
    for j, w in enumerate([5, 12, 20, 16, 9, 10, 11, 11, 11, 11, 11, 11, 8, 9, 14, 9, 7, 26], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    for r, d in enumerate(sorted(items, key=lambda x: (x["due"] or date(2100, 1, 1), x["no"])), hrow + 1):
        vals = [r - hrow, d["no"], d["prod"], d["spec"], d["qty"], d["price"], d["fee"],
                d["amount"], d["order"], d["due"], d["done"], d["state"],
                d["delay"] if d["delay"] is not None and d["delay"] > 0 else (
                    d["overdue"] if d["state"] == "逾期未交" else None),
                d["accept_raw"] or "待验", d["supplier"], d["recv_qty"], d["short"],
                "；".join(d["flags"])]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (9, 10, 11):
                c.number_format = "yyyy-mm-dd"
            elif j in (5, 6, 7):
                c.number_format = "#,##0.00"
            elif j == 8:
                c.number_format = "#,##0.00"
            if j in (1, 12, 13, 14):
                c.alignment = Alignment(horizontal="center")
        if d["state"] == "逾期未交":
            for j in (10, 12, 13):
                ws.cell(r, j).fill = red
        elif (d["delay"] or 0) > 0:
            for j in (11, 13):
                ws.cell(r, j).fill = red
        if d["accept"] == "不合格":
            ws.cell(r, 14).fill = red
        elif d["accept"] == "待验":
            ws.cell(r, 14).fill = yellow
        if d["short"]:
            ws.cell(r, 17).fill = yellow

    def sheet(title, head, rows, widths, num=(), pct_c=(), center=(), money_c=()):
        sh = wb.create_sheet(title)
        for j, h in enumerate(head, 1):
            c = sh.cell(1, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        sh.freeze_panes = "B2"
        for j, w in enumerate(widths, 1):
            sh.column_dimensions[get_column_letter(j)].width = w
        for r, vals in enumerate(rows, 2):
            for j, v in enumerate(vals, 1):
                c = sh.cell(r, j, v)
                if j in money_c:
                    c.number_format = "#,##0.00"
                elif j in num:
                    c.number_format = "#,##0"
                elif j in pct_c:
                    c.number_format = "0.0%"
                if j in center:
                    c.alignment = Alignment(horizontal="center")
        return sh

    # 按品名
    head_p = ["品名", "单数", "数量合计", "打样费合计", "金额合计", "延误/逾期单数", "延误天数合计",
              "平均延误(天)", "不合格单数", "不合格率"]
    rows_p = []
    for p, rows in by_key(items, "prod").items():
        s = stat(rows)
        rows_p.append([p, s["n"], s["qty"], s["fee"], s["amt"], s["late"], s["late_days"],
                       s["avg_late"], s["bad"], s["bad_rate"]])
    rows_p.sort(key=lambda r: (-r[4], r[0]))
    sheet("按品名", head_p, rows_p, [24, 7, 10, 11, 12, 12, 11, 11, 10, 9],
          num=(2, 3, 6, 7, 9), money_c=(5,), pct_c=(10,), center=(2, 6, 7, 9, 10))
    tot = r2(sum(r[4] for r in rows_p))
    sh = wb["按品名"]
    r = len(rows_p) + 2
    sh.cell(r, 1, "合计").font = Font(bold=True)
    sh.cell(r, 2, sum(r[1] for r in rows_p))
    sh.cell(r, 3, sum(r[2] for r in rows_p)).number_format = "#,##0"
    sh.cell(r, 4, r2(sum(r[3] for r in rows_p))).number_format = "#,##0.00"
    sh.cell(r, 5, tot).number_format = "#,##0.00"
    sh.cell(r, 6, sum(r[5] for r in rows_p))
    sh.cell(r, 7, sum(r[6] for r in rows_p))
    sh.cell(r, 9, sum(r[8] for r in rows_p))

    # 按供应商
    head_s = ["供应商", "单数", "金额合计", "打样费合计", "已交付", "按期", "延误", "逾期未交",
              "准时率", "平均延误(天)", "不合格单数", "不合格率"]
    rows_s = []
    for p, rows in by_key(items, "supplier").items():
        done = [d for d in rows if d["done"] is not None]
        late_done = [d for d in done if (d["delay"] or 0) > 0]
        over_n = sum(1 for d in rows if d["state"] == "逾期未交")
        ok = [d for d in rows if d["accept"] == "合格"]
        bg = [d for d in rows if d["accept"] == "不合格"]
        rows_s.append([p, len(rows), r2(sum(d["amount"] for d in rows)), r2(sum(d["fee"] for d in rows)),
                       len(done), len(done) - len(late_done), len(late_done), over_n,
                       pct(len(done) - len(late_done), len(done)),
                       (sum(d["delay"] for d in late_done) / len(late_done)) if late_done else None,
                       len(bg), pct(len(bg), len(ok) + len(bg))])
    rows_s.sort(key=lambda r: (-r[2], r[0]))
    sheet("按供应商", head_s, rows_s, [20, 7, 12, 11, 8, 7, 7, 9, 8, 11, 10, 9],
          num=(2, 5, 6, 7, 8, 11), money_c=(3, 4), pct_c=(9, 12), center=(2, 5, 6, 7, 8, 9, 11, 12))

    # 延误清单
    sh = wb.create_sheet("延误清单")
    head_l = ["序号", "单号", "品名", "供应商", "数量", "金额", "约定交付日", "实际交付日",
              "延误天数", "类型", "验收结果", "建议"]
    for j, h in enumerate(head_l, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "C2"
    for j, w in enumerate([5, 12, 20, 16, 9, 11, 11, 11, 9, 12, 9, 34], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    lst = sorted(late_rows + over_rows, key=lambda d: (-(d["delay"] or d["overdue"] or 0), d["no"]))
    for r, d in enumerate(lst, 2):
        if d["state"] == "逾期未交":
            typ = "逾期未交"
            days = d["overdue"]
            adv = f"已经过了约定交付 {days} 天还没交：今天打电话问排期，必要时换厂补印"
        else:
            typ = "延期交付"
            days = d["delay"]
            adv = (f"晚交 {days} 天：核对是否影响使用，按合同谈扣款；同一供应商反复拖就换人"
                   if days > 3 else f"晚交 {days} 天：记一笔，下次下单把这天的缓冲写进交期")
        vals = [r - 1, d["no"], d["prod"], d["supplier"], d["qty"], d["amount"], d["due"],
                d["done"], days, typ, d["accept_raw"] or "待验", adv]
        for j, v in enumerate(vals, 1):
            c = sh.cell(r, j, v)
            if j in (7, 8):
                c.number_format = "yyyy-mm-dd"
            elif j in (6,):
                c.number_format = "#,##0.00"
            if j == 9:
                c.fill = red
    if not lst:
        sh.cell(2, 1, "—")
        sh.cell(2, 2, "没有延期或逾期未交的单")

    # 不合格清单
    sh = wb.create_sheet("不合格清单")
    head_b = ["序号", "单号", "品名", "供应商", "数量", "金额", "实际交付日", "验收结果", "备注", "建议"]
    for j, h in enumerate(head_b, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "C2"
    for j, w in enumerate([5, 12, 20, 16, 9, 11, 11, 9, 24, 34], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    for r, d in enumerate(sorted(bad, key=lambda x: x["no"]), 2):
        vals = [r - 1, d["no"], d["prod"], d["supplier"], d["qty"], d["amount"], d["done"],
                d["accept_raw"], d["note"], "不合格的先别付款：让厂里返工或重印，验收合格再结；返不了就按合同扣款"]
        for j, v in enumerate(vals, 1):
            c = sh.cell(r, j, v)
            if j == 7:
                c.number_format = "yyyy-mm-dd"
            elif j == 6:
                c.number_format = "#,##0.00"
            if j == 8:
                c.fill = red
    if not bad:
        sh.cell(2, 1, "—")
        sh.cell(2, 2, ("没有验收不合格的单（不合格率算不出来）" if not acc_n
                       else "没有验收不合格的单（不合格率 0%）"))

    # 异常清单
    sh = wb.create_sheet("异常清单")
    head_x = ["级别", "单号", "行号", "问题", "怎么改"]
    for j, h in enumerate(head_x, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "B2"
    for j, w in enumerate([6, 14, 7, 52, 52], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    r = 2
    for lv, no, rn, what, fix in probs:
        sh.cell(r, 1, lv)
        sh.cell(r, 2, no)
        sh.cell(r, 3, rn or None)
        sh.cell(r, 4, what)
        sh.cell(r, 5, fix)
        if lv == "✘":
            sh.cell(r, 1).fill = red
        elif lv == "⚠":
            sh.cell(r, 1).fill = yellow
        r += 1
    if r == 2:
        sh.cell(2, 1, "—")
        sh.cell(2, 2, "没查出异常")

    wb.save(str(out))
    return {"total": total, "qty": qty, "late": len(late_rows) + len(over_rows),
            "bad": len(bad), "acc_n": acc_n, "late_days": sum(d["delay"] for d in late_rows)}


# ---------- 命令 ----------

def base_date(a):
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError("--today 要写成 2026-12-05 这样")
        return d
    return date.today()


def pick_sheet(sheets, kind):
    best = None
    for name, rows in sheets:
        hrow, cols = find_header(rows, kind)
        if hrow is None:
            continue
        sc = score_order(cols) if kind == "order" else score_recv(cols)
        if kind == "recv" and not ("no" in cols and ("qty" in cols or "date" in cols)):
            continue
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f, getattr(a, "sheet", None))
    best = pick_sheet(sheets, "order")
    if best is None:
        raise hk.UserError("没认出印刷订单表：表头至少要有 单号、数量、单价 三列，表头放在前几行，别合并单元格")
    _, sheet, rows, hrow, cols = best
    for need in ("no", "qty", "price"):
        if need not in cols:
            raise hk.UserError(f"没认出「{ROLE_NAME[need]}」列：表头写成 {ROLE_NAME[need]} / "
                               + " / ".join(ALIASES[need][:2]))
    recs = parse_orders(rows, hrow, cols)
    if not recs:
        raise hk.UserError("表头认出来了，但一行订单也没读到：检查是不是从表头下面就开始空着")

    recv, recv_src = [], ""
    if getattr(a, "recv", None):
        rf = hk.need_file(a.recv, ".xlsx", ".xlsm", ".csv", ".xls")
        rb = pick_sheet(open_book(rf), "recv")
        if rb is None:
            raise hk.UserError("--recv 这个文件里没认出收货记录：表头要有 单号 和 收货数量")
        _, rname, rrows, rhrow, rcols = rb
        recv = parse_receipts(rrows, rhrow, rcols)
        recv_src = f"{rf.name} · {rname}"
    else:
        rb = None
        for name, rrows in sheets:
            if name == sheet:
                continue
            h2, c2 = find_header(rrows, "recv")
            if h2 is not None and "no" in c2 and ("qty" in c2 or "date" in c2):
                rb = (name, rrows, h2, c2)
                break
        if rb:
            recv = parse_receipts(rb[1], rb[2], rb[3])
            recv_src = f"{f.name} · {rb[0]}"

    today = base_date(a)
    items, dropped, probs, b = build(recs, today, recv, getattr(a, "budget", None))
    probs = probs + validate_extra(recs, cols)
    return f, sheet, cols, recs, items, dropped, probs, b, today, recv_src


def cmd_ledger(a):
    f, sheet, cols, recs, items, dropped, probs, b, today, recv_src = load(a)
    if not items:
        for lv, no, rn, what, fix in probs:
            if lv == "✘":
                print(f"  {lv} {no}（第 {rn} 行）{what}：{fix}")
        raise hk.UserError("一单有效的都没有：把上面这些 ✘ 改掉再来")
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "印刷品台账.xlsx")

    meta = [f"数据来源：{f.name}（工作表「{sheet}」）"
            + (f"，收货记录来自 {recv_src}" if recv_src else "，没有收货记录")
            + f"；按 {today.isoformat()} 算，表改过之后要重新跑。"]
    st = write_book(xls, items, probs, b, meta)

    bad = [p for p in probs if p[0] == "✘"]
    warn = [p for p in probs if p[0] == "⚠"]
    late = [d for d in items if (d["delay"] or 0) > 0]
    over = [d for d in items if d["state"] == "逾期未交"]
    acc_n = st["acc_n"]

    print(f"读表：{f.name}（工作表「{sheet}」）　{len(recs)} 行，有效 {len(items)} 单"
          + (f"，剔除 {len(dropped)} 行" if dropped else "")
          + (f"　收货记录：{recv_src}" if recv_src else "　没有收货记录"))
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    print(f"\n一、总账（按 {today.isoformat()} 算）")
    print(f"  印数合计 {st['qty']:,.0f}　金额合计 {money(st['total'])} 元"
          + (f"　预算 {money(b['budget'])} 元，超 {money(b['over'])} 元" if b["over"] else
             (f"　预算 {money(b['budget'])} 元，没超" if b["budget"] is not None else "")))
    print(f"  交付：按期 {sum(1 for d in items if d['done'] and (d['delay'] or 0) <= 0)} 单、"
          f"延期 {len(late)} 单（合计晚 {sum(d['delay'] for d in late)} 天）、逾期未交 {len(over)} 单")
    print(f"  验收：不合格率 " + (f"{st['bad'] / acc_n * 100:.1f}%（{st['bad']}/{acc_n}）"
                                  if acc_n else "算不出来（还没有验收结果）"))

    print("\n二、按品名")
    stat = group_stats(items)
    rows = []
    for p, rs in sorted(by_key(items, "prod").items(), key=lambda kv: -sum(d["amount"] for d in kv[1])):
        s = stat(rs)
        rows.append([p[:16], s["n"], f"{s['qty']:,.0f}", money(s["amt"]),
                     s["late"], s["bad"]])
    print_table(["品名", "单数", "数量", "金额(元)", "延误/逾期", "不合格"], rows)

    print("\n三、按供应商")
    rows = []
    for p, rs in sorted(by_key(items, "supplier").items(), key=lambda kv: -sum(d["amount"] for d in kv[1])):
        done = [d for d in rs if d["done"] is not None]
        late_done = [d for d in done if (d["delay"] or 0) > 0]
        okn = len(done) - len(late_done)
        over_n = sum(1 for d in rs if d["state"] == "逾期未交")
        bg = sum(1 for d in rs if d["accept"] == "不合格")
        an = sum(1 for d in rs if d["accept"] in ("合格", "不合格"))
        rows.append([p[:14], len(rs), money(r2(sum(d["amount"] for d in rs))),
                     f"{okn}/{len(done)}" if done else "—",
                     f"{okn / len(done) * 100:.0f}%" if done else "—",
                     f"{bg / an * 100:.0f}%" if an else "—", over_n])
    print_table(["供应商", "单数", "金额(元)", "按期/已交", "准时率", "不合格率", "逾期未交"], rows)

    print(f"\n四、延误清单（{len(late) + len(over)} 单）")
    lst = sorted(late + over, key=lambda d: -(d["delay"] or d["overdue"] or 0))
    for d in lst[:10]:
        days = d["overdue"] if d["state"] == "逾期未交" else d["delay"]
        print(f"  {d['no']}｜{d['prod'][:18]}｜{d['supplier'][:10]}｜"
              f"{'逾期未交' if d['state'] == '逾期未交' else '晚交'} {days} 天")
    if not lst:
        print("  没有延期或逾期未交的单。")

    if st["bad"]:
        print(f"\n五、验收不合格（{st['bad']} 单，不合格率 {st['bad'] / acc_n * 100:.1f}%）")
        for d in [x for x in items if x["accept"] == "不合格"]:
            print(f"  {d['no']}｜{d['prod'][:18]}｜{d['supplier'][:10]}｜{money(d['amount'])} 元"
                  + (f"｜{d['note']}" if d["note"] else ""))

    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条" + ("（跑 check 看完整清单和改法）" if bad else ""))
    print("\n已生成：")
    print(f"  {xls}")
    print("    6 张表：明细、按品名、按供应商、延误清单、不合格清单、异常清单")
    print("\n金额 = 数量 × 单价 + 打样费，四舍五入到分；单价、打样费以合同为准。")
    return 0


def cmd_check(a):  # noqa: ARG001
    """内置小例子自检，不读文件"""
    print("印刷台账自检：用内置小例子核对算法，不读你的文件\n")
    n_ok = n_bad = 0

    def ok(name, got, want):
        nonlocal n_ok, n_bad
        good = (got == want)
        if isinstance(want, float) and isinstance(got, float):
            good = abs(got - want) < 0.005
        if good:
            n_ok += 1
            print(f"  ✔ {name}：{got}")
        else:
            n_bad += 1
            print(f"  ✘ {name}：算出来是 {got}，应该是 {want}")

    def mk(no, prod, qty, price, fee, order, due, done, sup, acc, row=2):
        return {"row": row, "no": no, "prod": prod, "spec": "", "qty": qty, "price": price,
                "fee": fee, "qty_raw": qty, "price_raw": price, "fee_raw": fee,
                "order": parse_date(order), "due": parse_date(due), "done": parse_date(done),
                "order_raw": order, "due_raw": due, "done_raw": done,
                "supplier": sup, "accept_raw": acc, "note": ""}

    recs = [
        mk("P1", "宣传单", 1000, 0.8, 100, "2026-03-01", "2026-03-10", "2026-03-13", "甲印刷厂", "合格", 2),
        mk("P2", "画册", 200, 12, 0, "2026-03-01", "2026-03-15", "2026-03-15", "乙印务", "合格", 3),
        mk("P3", "海报", 500, 3, 0, "2026-03-01", "2026-03-05", "2026-03-08", "乙印务", "不合格", 4),
        mk("P1", "宣传单", 1000, 0.8, 100, "2026-03-01", "2026-03-10", "2026-03-13", "甲印刷厂", "合格", 5),
        mk("P4", "折页", 0, 2, 0, "2026-03-01", "2026-03-20", "", "甲印刷厂", "待验", 6),
        mk("P5", "信封", 300, -2, 0, "2026-03-01", "2026-03-20", "", "甲印刷厂", "待验", 7),
    ]
    items, dropped, probs, b = build(recs, date(2026, 3, 20), None, None)
    by_no = {d["no"]: d for d in items}

    ok("有效单数（重复只算一次、0 数量和负单价剔除）", len(items), 3)
    ok("剔除行数（重复 1 + 数量 0 一单 + 单价负一单）", len(dropped), 3)
    ok("P1 金额 = 1000×0.8 + 打样费 100", by_no["P1"]["amount"], 900.00)
    ok("P2 金额 = 200×12，无打样", by_no["P2"]["amount"], 2400.00)
    ok("P3 金额 = 500×3", by_no["P3"]["amount"], 1500.00)
    ok("P1 延误天数 = 3/13 − 3/10", by_no["P1"]["delay"], 3)
    ok("P2 按期（延误 0 天）", by_no["P2"]["delay"], 0)
    ok("延误清单条数（P1 晚 3 天、P3 晚 3 天）",
       sum(1 for d in items if (d["delay"] or 0) > 0), 2)
    stat = group_stats(items)
    ok("按品名 宣传单金额", stat(by_key(items, "prod")["宣传单"])["amt"], 900.00)
    ok("按品名 画册金额", stat(by_key(items, "prod")["画册"])["amt"], 2400.00)
    ok("按供应商 甲印刷厂金额", stat(by_key(items, "supplier")["甲印刷厂"])["amt"], 900.00)
    ok("按供应商 乙印务金额（2400 + 1500）", stat(by_key(items, "supplier")["乙印务"])["amt"], 3900.00)
    ok("验收不合格单数", stat(items)["bad"], 1)
    ok("不合格率 = 1/3", stat(items)["bad_rate"], 1 / 3)
    ok("不合格率百分比（保留 1 位）", round(stat(items)["bad_rate"] * 100, 1), 33.3)
    ok("合计金额（900 + 2400 + 1500）", r2(sum(d["amount"] for d in items)), 4800.00)
    ok("重复单号被标 ✘",
       sum(1 for p in probs if p[0] == "✘" and "重复" in p[3]), 1)
    ok("数量 0 被标 ✘",
       sum(1 for p in probs if p[0] == "✘" and "数量" in p[3]), 1)
    ok("单价负数被标 ✘",
       sum(1 for p in probs if p[0] == "✘" and "单价" in p[3]), 1)

    # 四舍五入到分：0.005 元按四舍五入进位（Python 的 round 会舍掉）
    ok("金额四舍五入到分：2.005 → 2.01", r2(2.005), 2.01)
    ok("金额四舍五入到分：0.125 → 0.13", r2(0.125), 0.13)

    # 逾期未交：约定 3/10，基准日 3/20，没交付
    r1 = [mk("Q1", "笔袋", 100, 1.5, 0, "2026-03-01", "2026-03-10", "", "甲印刷厂", "待验", 2)]
    it1, _, _, _ = build(r1, date(2026, 3, 20), None, None)
    ok("逾期未交：状态", it1[0]["state"], "逾期未交")
    ok("逾期未交：逾期天数 = 3/20 − 3/10", it1[0]["overdue"], 10)

    # 预算
    it2, _, pr2, b2 = build(recs, date(2026, 3, 20), None, 4000.0)
    ok("超预算：超出额 4800 − 4000", b2["over"], 800.00)
    ok("超预算会写进异常", sum(1 for p in pr2 if "超出预算" in p[3]), 1)

    print(f"\n合计 {n_ok + n_bad} 项，通过 {n_ok}，失败 {n_bad}")
    if n_bad:
        print("有算错的地方，先别拿它出报表。")
        return 2
    print("算法自检通过。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = base_date(a)

    def d(n):
        return today + timedelta(days=int(n))

    # 单号, 品名, 规格, 数量, 单价, 打样费, 下单日, 约定交付, 实际交付, 供应商, 验收结果
    rows = [
        ("PR-2601", "宣传单", "A4 双面 157g", 5000, 0.35, 100, d(-60), d(-52), d(-52), "光华印刷", "合格"),
        ("PR-2602", "画册", "A4 骑马订 32P", 500, 12.00, 300, d(-58), d(-45), d(-44), "光华印刷", "合格"),
        ("PR-2603", "名片", "90×54 铜版 300g", 2000, 0.18, 0, d(-55), d(-50), d(-50), "快印通", "合格"),
        ("PR-2604", "手提袋", "250×320 白卡", 800, 2.60, 200, d(-52), d(-40), d(-42), "恒美包装", "合格"),
        ("PR-2605", "信纸", "A4 80g 单色", 3000, 0.22, 0, d(-50), d(-44), d(-44), "光华印刷", "合格"),
        ("PR-2606", "海报", "A1 四色 200g", 300, 3.80, 150, d(-48), d(-38), d(-35), "彩之源", "不合格"),
        ("PR-2607", "文件袋", "A4 牛皮纸", 1500, 0.90, 0, d(-45), d(-38), d(-38), "恒美包装", "合格"),
        ("PR-2608", "台历", "210×140 13 张", 600, 6.50, 400, d(-44), d(-30), d(-31), "光华印刷", "合格"),
        ("PR-2609", "折页", "三折 A4 128g", 4000, 0.28, 0, d(-40), d(-34), d(-33), "快印通", "合格"),
        ("PR-2610", "画册", "A4 胶装 64P", 300, 18.00, 500, d(-38), d(-20), d(-18), "彩之源", "合格"),
        ("PR-2611", "宣传单", "A4 双面 128g", 8000, 0.28, 0, d(-35), d(-28), d(-28), "光华印刷", "合格"),
        ("PR-2612", "信封", "C5 牛皮 120g", 2000, 0.65, 0, d(-32), d(-25), d(-25), "恒美包装", "合格"),
        ("PR-2613", "海报", "A2 四色 200g", 500, 2.40, 150, d(-30), d(-20), d(-19), "彩之源", "合格"),
        ("PR-2614", "标签贴", "50×30 不干胶", 10000, 0.06, 0, d(-28), d(-22), d(-22), "快印通", "合格"),
        ("PR-2615", "宣传单", "A5 双面 157g", 6000, 0.20, 100, d(-25), d(-15), d(-16), "光华印刷", "合格"),
        ("PR-2616", "画册", "A4 骑马订 24P", 800, 9.50, 300, d(-22), d(-10), d(-9), "恒美包装", "合格"),
        ("PR-2617", "会议手册", "A5 胶装 40P", 200, 14.00, 300, d(-20), d(-8), d(-6), "彩之源", "合格"),
        ("PR-2618", "手提袋", "300×400 覆膜", 500, 3.20, 200, d(-18), d(-5), d(-3), "恒美包装", "待验"),
        ("PR-2619", "名片", "90×54 特种纸", 5000, 0.32, 0, d(-15), d(-2), None, "快印通", "待验"),
        ("PR-2620", "宣传单", "A4 双面 157g", 4000, 0.35, 100, d(-12), d(3), None, "光华印刷", "待验"),
        ("PR-2621", "海报", "A1 四色 200g", 400, 3.80, 150, d(-10), d(5), None, "彩之源", "待验"),
        ("PR-2622", "画册", "A4 胶装 48P", 250, 15.00, 400, d(-8), d(10), None, "恒美包装", "待验"),
        ("PR-2623", "台历", "210×140 13 张", 400, 6.50, 400, d(-6), d(12), None, "光华印刷", "待验"),
        ("PR-2624", "文件袋", "A4 牛皮纸", 1000, 0.90, 0, d(-4), d(14), None, "快印通", "待验"),
        # 故意留的问题
        ("PR-2625", "宣传单", "A4 双面 157g", 3000, 0.35, 0, d(-9), d(-12), d(-11), "彩之源", "合格"),
        ("PR-2626", "折页", "三折 A4 128g", 2000, 0.28, 0, d(-7), d(-2), None, "快印通", "有瑕疵"),
        ("PR-2627", "信纸", "A4 80g 单色", 0, 0.22, 0, d(-5), d(2), None, "光华印刷", "待验"),
        ("PR-2603", "名片", "90×54 铜版 300g", 2000, 0.18, 0, d(-55), d(-50), d(-50), "快印通", "合格"),
        ("PR-2628", "信封", "C5 牛皮 120g", 1000, -0.65, 0, d(-3), d(6), None, "恒美包装", "待验"),
    ]

    recv = [
        ("PR-2601", d(-53), 5000), ("PR-2602", d(-44), 500), ("PR-2603", d(-50), 2000),
        ("PR-2604", d(-42), 780), ("PR-2604", d(-41), 20), ("PR-2605", d(-44), 3000),
        ("PR-2606", d(-35), 300), ("PR-2607", d(-38), 1500), ("PR-2608", d(-31), 600),
        ("PR-2609", d(-33), 4000), ("PR-2610", d(-18), 300), ("PR-2611", d(-28), 8000),
        ("PR-2612", d(-25), 2000), ("PR-2613", d(-19), 500), ("PR-2614", d(-22), 10000),
        ("PR-2615", d(-16), 6000), ("PR-2616", d(-9), 800), ("PR-2617", d(-6), 200),
        ("PR-2618", d(-3), 480), ("PR-9999", d(-4), 100),
    ]

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "印刷订单.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "印刷订单.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "印刷订单"
    ws["A1"] = "示例印刷订单（单号、供应商、日期都是编的，只用来试 check / ledger）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["单号", "品名", "规格", "数量", "单价(元)", "打样费(元)", "下单日", "约定交付日",
            "实际交付日", "供应商", "验收结果", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(rows, 3):
        for j, v in enumerate(r + ("",), 1):
            c = ws.cell(i, j, v)
            if j in (7, 8, 9):
                c.number_format = "yyyy-mm-dd"
            elif j in (4,):
                c.number_format = "#,##0"
            elif j in (5, 6):
                c.number_format = "#,##0.00"
    for j, w in enumerate([12, 14, 18, 8, 10, 10, 11, 11, 11, 12, 9, 16], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"

    ws2 = wb.create_sheet("收货记录")
    for j, h in enumerate(["单号", "收货日", "收货数量", "备注"], 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center")
    for i, (no, dd, q) in enumerate(recv, 2):
        ws2.cell(i, 1, no)
        ws2.cell(i, 2, dd).number_format = "yyyy-mm-dd"
        ws2.cell(i, 3, q).number_format = "#,##0"
    for j, w in enumerate([12, 11, 10, 20], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))

    print(f"已存：{out}（两张表：印刷订单、收货记录）")
    print(f"这份示例有 {len(rows)} 行订单，故意留了 6 处问题，用来试 check 能不能找出来：")
    print("  1. PR-2625：约定交付日早于下单日（日期倒挂）")
    print("  2. PR-2626：验收结果写「有瑕疵」，认不出（统一写 合格 / 不合格 / 待验）")
    print("  3. PR-2627：数量是 0")
    print("  4. PR-2603 出现两次（单号重复，只算第一次）")
    print("  5. PR-2628：单价是负数")
    print("  6. PR-2618：收货 480，比下单 500 短交 20；PR-9999 在收货记录里但订单表没有")
    print("  另：PR-2606 验收不合格、PR-2606 和 PR-2615 晚交、PR-2619 和 PR-2626 已经过了约定交付日还没交。")
    print("\n接着跑：check　和　ledger 印刷订单.xlsx --budget 30000")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读订单表、能写台账 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("这个技能只写 Excel，不需要 Word；日期、金额都用标准库算，不需要别的包。")
    print("本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="po.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("ledger", help="出印刷品台账 Excel（明细、按品名、按供应商、延误、不合格、异常）")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里哪张是订单表")
    c.add_argument("--recv", help="单独的收货记录文件（单号、收货日、收货数量）")
    c.add_argument("--budget", type=float, help="总预算金额，超了就标出来")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算（默认今天）")
    c = s.add_parser("check", help="自检：用内置小例子核对金额、延误、汇总、不合格率")
    c = s.add_parser("sample", help="造一份示例订单 + 收货记录，故意留 6 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="按哪天算（默认今天）")
    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
