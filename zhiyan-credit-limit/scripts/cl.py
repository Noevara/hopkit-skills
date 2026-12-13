"""客户信用额度管理：读客户档案（信用额度、账期天数、结算方式）和应收 / 发货明细（客户、单号、开票日、
金额、已收金额、收款日），算已用额度、待发货、可用额度、逾期未收、账期平均回款天数，
标超限、额度用尽、逾期、临期和超额发货，按客户汇总，出额度台账 Excel（客户台账、发票明细、超限清单、冻结建议）。
全部在本机算，不联网、不调模型。"""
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

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("额度台账只是管理参考：信用额度、账期以合同和客户档案为准，应收金额和回款以财务账、银行回单为准；"
            "冻结发货、停止赊销要有人审批，别让脚本替你做决定。")

SOON_DAYS = 7        # 到期前多少天算「临期」
NEAR_RATE = 0.80     # 占用率超过 80% 算「接近额度」
DEFAULT_TERMS = 30   # 客户档案里没填账期时，按 30 天算
EPS = 0.005          # 金额比较误差（半分钱）

ALIASES_PROF = {
    "cust": ("客户", "客户名称", "客户简称", "客户名", "单位名称", "往来单位", "账户名称", "客户全称"),
    "limit": ("信用额度", "授信额度", "额度", "信用限额", "账期额度", "信用额度元", "额度元"),
    "terms": ("账期天数", "账期", "信用期", "回款账期", "付款账期", "账期天", "信用天数"),
    "pay": ("结算方式", "结算", "付款方式", "结算周期", "收款方式", "结算类型"),
    "note": ("备注", "说明", "备注说明"),
}
ORDER_PROF = ["cust", "limit", "terms", "pay", "note"]
NAME_PROF = {"cust": "客户", "limit": "信用额度", "terms": "账期天数", "pay": "结算方式", "note": "备注"}

ALIASES_LED = {
    "cust": ("客户", "客户名称", "客户简称", "客户名", "单位名称", "往来单位", "账户名称", "客户全称"),
    "no": ("单号", "发票号", "发票号码", "单据号", "应收单号", "出库单号", "订单号", "账单号", "编号"),
    "due": ("到期日", "到期日期", "应回款日", "还款日", "最后付款日", "约定还款日"),
    "inv": ("开票日", "开票日期", "发票日期", "应收日期", "发货日期", "出库日期", "记账日期",
            "业务日期", "日期"),
    "amount": ("金额", "发票金额", "开票金额", "应收金额", "含税金额", "价税合计", "应收款",
               "货款金额", "未税金额"),
    "paid": ("已收金额", "已收", "回款金额", "实收金额", "已收款", "已核销金额", "已回款", "已收货款"),
    "paydate": ("收款日", "收款日期", "回款日期", "到账日期", "核销日期", "实收日期", "回款时间"),
    "kind": ("类型", "单据类型", "业务类型", "单据类别", "状态"),
    "note": ("备注", "说明", "备注说明"),
}
ORDER_LED = ["cust", "no", "due", "inv", "amount", "paid", "paydate", "kind", "note"]
NAME_LED = {"cust": "客户", "no": "单号", "due": "到期日", "inv": "开票日", "amount": "金额",
            "paid": "已收金额", "paydate": "收款日", "kind": "类型", "note": "备注"}

PENDING_WORDS = ("待发", "未开票", "待开票", "发货", "出库", "在途", "订单", "未发货", "待收款")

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


def score_prof(cols):
    return (8 if "limit" in cols else 0) + (5 if "cust" in cols else 0) + (3 if "terms" in cols else 0) + len(cols)


def score_led(cols):
    return ((5 if "cust" in cols else 0) + (8 if "amount" in cols else 0) + (5 if "inv" in cols else 0)
            + (3 if "no" in cols else 0) + (2 if "due" in cols else 0) + len(cols))


def find_header(rows, kind="led"):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = (detect_columns(r, ALIASES_PROF, ORDER_PROF) if kind == "prof"
                else detect_columns(r, ALIASES_LED, ORDER_LED))
        sc = score_prof(cols) if kind == "prof" else score_led(cols)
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
    for u in ("元", "万元", "天", "日", "个月"):
        s = s.replace(u, "")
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
    if x is None:
        return "—"
    return f"{x:,.0f}" if abs(x - round(x)) < EPS else f"{x:,.2f}"


def wan(x):
    return "—" if x is None else f"{x / 10000:,.2f}"


# ---------- 解析 ----------

def parse_profiles(rows, hrow, cols):
    out, bad = {}, []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        cust = str(g("cust") or "").strip()
        if not cust or not any(str(v if v is not None else "").strip() for v in row):
            continue
        if cust in ("合计", "小计", "总计") or cust.startswith("合计"):
            continue
        limit = to_num(g("limit"))
        terms = to_num(g("terms"))
        if terms is not None:
            terms = int(round(terms))
            if terms <= 0 or terms > 3650:
                bad.append((i + 1, cust, f"账期 {terms} 天不像话", "账期按天写，比如 60；按月写的先乘 30"))
                terms = None
        out[cust] = {"limit": limit, "terms": terms,
                     "pay": str(g("pay") or "").strip(), "note": str(g("note") or "").strip()}
    return out, bad


def is_pending(kind_raw, inv):
    if kind_raw:
        t = norm(kind_raw)
        if any(w in t for w in PENDING_WORDS):
            return True
        if t in ("发票", "开票", "应收", "销售", "赊销"):
            return False
    return inv is None


def parse_ledger(rows, hrow, cols):
    out, bad = [], []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        cust = str(g("cust") or "").strip()
        if cust in ("合计", "小计", "总计") or cust.startswith("合计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        if not cust:
            bad.append((i + 1, "（没写客户）", "缺客户", "补上客户名称，不然这笔挂不到任何客户账上"))
            continue
        amount = to_num(g("amount"))
        inv = parse_date(g("inv"))
        raw_inv = str(g("inv") if g("inv") is not None else "").strip()
        if raw_inv and inv is None:
            bad.append((i + 1, cust, f"开票日认不出：{raw_inv}",
                        "改成 2026-05-01 这样（或 Excel 日期格式、2026年5月1日、20260501）"))
        if amount is None:
            bad.append((i + 1, cust, "金额不是数字或没填", "金额只写数字，别写「30 万」以外的文字；一万写成 10000"))
            continue
        kind_raw = str(g("kind") or "").strip()
        out.append({
            "row": i + 1, "cust": cust, "no": str(g("no") or "").strip(),
            "inv": inv, "due_raw": parse_date(g("due")),
            "amount": amount, "paid": to_num(g("paid")) or 0.0,
            "paydate": parse_date(g("paydate")), "kind_raw": kind_raw,
            "note": str(g("note") or "").strip(),
            "pending": is_pending(kind_raw, inv),
        })
    return out, bad


# ---------- 计算 ----------

def compute(profiles, entries, asof):
    rows = []
    for e in entries:
        p = profiles.get(e["cust"]) or {}
        terms = p.get("terms") or DEFAULT_TERMS
        d = dict(e)
        d["terms"] = terms
        if d["pending"]:
            d.update({"due": None, "out": d["amount"], "state": "待发货（未开票）",
                      "over": 0, "age": None, "dso": None})
            rows.append(d)
            continue
        d["due"] = e["due_raw"] or (e["inv"] + timedelta(days=terms) if e["inv"] else None)
        d["out"] = round(d["amount"] - d["paid"], 2)
        d["age"] = (asof - d["inv"]).days if d["inv"] else None
        d["dso"] = ((d["paydate"] - d["inv"]).days
                    if (d["paydate"] and d["inv"]) else None)
        if d["out"] <= EPS:
            d["state"] = "已结清"
            d["over"] = 0
        elif d["due"] is None:
            d["state"] = "没到期日"
            d["over"] = 0
        elif d["due"] < asof:
            d["state"] = "逾期"
            d["over"] = (asof - d["due"]).days
        elif (d["due"] - asof).days <= SOON_DAYS:
            d["state"] = "临期"
            d["over"] = 0
        else:
            d["state"] = "未到期"
            d["over"] = 0
        rows.append(d)

    custs = []
    for name in dict.fromkeys([e["cust"] for e in entries] + list(profiles)):
        p = profiles.get(name)
        mine = [d for d in rows if d["cust"] == name]
        inv = [d for d in mine if not d["pending"]]
        pend = [d for d in mine if d["pending"]]
        used = round(sum(d["out"] for d in inv if d["out"] > 0), 2)
        pending_amt = round(sum(d["amount"] for d in pend), 2)
        occupy = round(used + pending_amt, 2)
        limit = p["limit"] if p else None
        avail = round(limit - used, 2) if limit is not None else None
        rate = (occupy / limit) if (limit and limit > 0) else None
        od = [d for d in inv if d["state"] == "逾期"]
        od_amt = round(sum(d["out"] for d in od), 2)
        due_soon = [d for d in inv if d["state"] == "临期"]
        dsos = [d["dso"] for d in inv if d["dso"] is not None]
        maxod = max([d["over"] for d in od], default=0)

        if p is None:
            state = "未建档"
        elif limit is None:
            state = "没填额度"
        elif occupy > limit + EPS:
            state = "超限"
        elif used >= limit - EPS:
            state = "额度用尽"
        elif od_amt > EPS:
            state = "逾期未收"
        elif rate is not None and rate >= NEAR_RATE:
            state = "接近额度"
        else:
            state = "正常"

        flags = []
        if p is None:
            flags.append("客户档案里没有这个客户")
        elif not (p or {}).get("terms"):
            flags.append(f"账期没填，按 {DEFAULT_TERMS} 天算")
        if pending_amt > EPS:
            flags.append(f"待发货 {wan(pending_amt)} 万未开票")
        if od:
            flags.append(f"逾期 {len(od)} 笔共 {wan(od_amt)} 万，最长 {maxod} 天")
        if due_soon:
            flags.append(f"{len(due_soon)} 笔 {SOON_DAYS} 天内到期")
        if limit is not None and avail is not None and avail < 0:
            flags.append(f"已用超出额度 {wan(-avail)} 万")

        if state == "超限":
            flags = [f for f in flags if not f.startswith("已用超出额度")]
        custs.append({
            "cust": name, "limit": limit, "terms": ((p or {}).get("terms") if p else None),
            "pay": (p or {}).get("pay", ""), "used": used, "pending": pending_amt,
            "occupy": occupy, "avail": avail, "rate": rate,
            "od": od_amt, "od_n": len(od), "maxod": maxod, "soon_n": len(due_soon),
            "dso": (sum(dsos) / len(dsos)) if dsos else None, "dso_n": len(dsos),
            "state": state, "flags": flags, "n_inv": len(inv),
            "over_limit": (occupy - limit) if (limit is not None and occupy > limit + EPS) else 0.0,
        })

    rank = {"超限": 0, "额度用尽": 1, "未建档": 2, "没填额度": 3, "逾期未收": 4, "接近额度": 5, "正常": 6}
    custs.sort(key=lambda c: (rank.get(c["state"], 9), -(c["rate"] or 0), -c["od"], c["cust"]))
    return {"customers": custs, "rows": rows}


def advice(c):
    """冻结 / 放货建议：一句话说清现在该干什么"""
    if c["state"] == "超限":
        tail = (f"，同步催收逾期 {wan(c['od'])} 万" if c["od"] > 0
                else f"，或者把额度临时提到 {wan(c['occupy'])} 万以上")
        return (f"冻结新增发货：占用 {wan(c['occupy'])} 万超出额度 {wan(c['over_limit'])} 万，"
                f"先收回 {wan(c['over_limit'])} 万以上{tail}")
    if c["state"] == "额度用尽":
        tail = f"；另外还有 {wan(c['od'])} 万逾期，一并催收" if c["od"] > 0 else ""
        return f"额度已用满、可用 0：再发货就是超额，回款到账或提额后才能接新单{tail}"
    if c["state"] == "未建档":
        return "先建档：客户档案里补信用额度、账期天数和结算方式，这份台账才管得住它"
    if c["state"] == "没填额度":
        return "档案里额度空着：补上额度，不然超限判断做不了"
    if c["state"] == "逾期未收":
        return f"暂停新单：逾期 {c['od_n']} 笔共 {wan(c['od'])} 万（最长 {c['maxod']} 天），先催收到账再放货"
    if c["state"] == "接近额度":
        return f"占用率 {c['rate'] * 100:.0f}%：接单前先看可用额度 {wan(c['avail'])} 万，别一张大单就顶穿"
    return "正常发货"


def resume(c):
    if c["state"] == "超限":
        return f"收回 {wan(c['over_limit'])} 万以上、占用回到额度内"
    if c["state"] == "额度用尽":
        return "回款到账，可用额度 > 0"
    if c["state"] == "未建档":
        return "档案建好、额度定下来"
    if c["state"] == "没填额度":
        return "额度补上"
    if c["state"] == "逾期未收":
        return "逾期清零，或客户书面确认还款计划"
    if c["state"] == "接近额度":
        return "回款释放额度，或审批提额"
    return "—"


def totals(st):
    cs = [c for c in st["customers"] if c["limit"] is not None]
    return {
        "n": len(st["customers"]),
        "limit": sum(c["limit"] for c in cs),
        "used": sum(c["used"] for c in st["customers"]),
        "pending": sum(c["pending"] for c in st["customers"]),
        "occupy": sum(c["occupy"] for c in st["customers"]),
        "avail": sum(c["avail"] for c in cs),
        "od": sum(c["od"] for c in st["customers"]),
        "od_n": sum(c["od_n"] for c in st["customers"]),
        "over": sum(1 for c in st["customers"] if c["state"] == "超限"),
        "full": sum(1 for c in st["customers"] if c["state"] == "额度用尽"),
        "late": sum(1 for c in st["customers"] if c["state"] == "逾期未收"),
        "none": sum(1 for c in st["customers"] if c["state"] in ("未建档", "没填额度")),
        "soon": sum(c["soon_n"] for c in st["customers"]),
    }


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,.%]+", str(v))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def write_xlsx(out, st, asof, src_prof, src_led):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    grey = PatternFill("solid", fgColor="EDEDED")

    t = totals(st)

    def head_row(sh, row, head, widths):
        for j, h in enumerate(head, 1):
            c = sh.cell(row, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for j, w in enumerate(widths, 1):
            sh.column_dimensions[get_column_letter(j)].width = w

    wb = Workbook()

    # 1. 客户台账
    sh = wb.active
    sh.title = "客户台账"
    sh["A1"] = f"客户信用额度台账（基准日 {asof.isoformat()}）"
    sh["A1"].font = Font(bold=True, size=13)
    lines = [
        f"客户档案：{src_prof}　应收明细：{src_led}",
        f"共 {t['n']} 个客户：总额度 {wan(t['limit'])} 万，已用 {wan(t['used'])} 万，"
        f"待发货 {wan(t['pending'])} 万，占用 {wan(t['occupy'])} 万，可用 {wan(t['avail'])} 万；"
        f"逾期未收 {wan(t['od'])} 万（{t['od_n']} 笔）",
        f"超限 {t['over']} 家、额度用尽 {t['full']} 家、逾期未收 {t['late']} 家、"
        f"{SOON_DAYS} 天内到期 {t['soon']} 笔、没建档 / 没额度 {t['none']} 家",
        "已用额度 = 未收金额合计（发票金额 − 已收金额）；待发货 = 未开票的发货金额；"
        "占用 = 已用 + 待发货；可用 = 额度 − 已用；超限判定看占用是否大于额度",
    ]
    for i, s in enumerate(lines, 2):
        sh.cell(i, 1, s)
    hrow = 2 + len(lines) + 1
    head = ["序号", "客户", "信用额度", "账期(天)", "结算方式", "已用额度", "待发货", "占用合计",
            "可用额度", "占用率", "逾期未收", "逾期笔数", "最长逾期(天)", "临期笔数",
            "平均回款(天)", "状态", "提示"]
    head_row(sh, hrow, head, [5, 20, 13, 9, 14, 13, 12, 13, 12, 9, 12, 9, 11, 9, 11, 11, 46])
    sh.freeze_panes = sh.cell(hrow + 1, 3)
    fill_of = {"超限": red, "额度用尽": yellow, "逾期未收": yellow,
               "未建档": grey, "没填额度": grey, "接近额度": green}
    for i, c in enumerate(st["customers"], hrow + 1):
        vals = [i - hrow, c["cust"], c["limit"], c["terms"], c["pay"], c["used"], c["pending"],
                c["occupy"], c["avail"], c["rate"], c["od"], c["od_n"], c["maxod"],
                c["soon_n"], c["dso"], c["state"], "；".join(c["flags"])]
        for j, v in enumerate(vals, 1):
            cell = sh.cell(i, j, v)
            if j in (3, 6, 7, 8, 9, 11):
                cell.number_format = "#,##0.00"
            elif j == 10:
                cell.number_format = "0.0%"
            elif j == 15:
                cell.number_format = "0.0"
            if j in (1, 4, 12, 13, 14, 16):
                cell.alignment = Alignment(horizontal="center")
        f = fill_of.get(c["state"])
        if f:
            sh.cell(i, 16).fill = f
        if c["maxod"] > 0 and c["maxod"] >= 30:
            sh.cell(i, 13).fill = red

    # 2. 发票明细
    sh = wb.create_sheet("发票明细")
    head = ["客户", "单号", "开票日", "到期日", "金额", "已收", "未收", "状态", "逾期天数",
            "账龄(天)", "收款日", "回款天数", "提示"]
    head_row(sh, 1, head, [20, 14, 12, 12, 13, 13, 13, 14, 9, 9, 12, 9, 40])
    sh.freeze_panes = "C2"
    rows = sorted(st["rows"], key=lambda d: (d["cust"], d["pending"], d["due"] or date(2100, 1, 1)))
    r = 2
    for d in rows:
        tip = ""
        if d["state"] == "逾期":
            tip = f"已逾期 {d['over']} 天：今天定还款日，超过 30 天走催收流程"
        elif d["state"] == "临期":
            tip = f"{(d['due'] - asof).days} 天后到期：提前提醒客户安排付款"
        elif d["state"] == "待发货（未开票）":
            tip = "还没开票：占着额度但不在应收里，开票后要转进来"
        elif d["state"] == "已结清" and d["amount"] and d["paid"] > d["amount"] + EPS:
            tip = f"收款比开票多 {(d['paid'] - d['amount']):,.2f}：核对是不是串单或预收"
        vals = [d["cust"], d["no"], d["inv"], d["due"], d["amount"],
                d["paid"] if not d["pending"] else None,
                d["out"] if not d["pending"] else None, d["state"],
                d["over"] if d["state"] == "逾期" else None, d["age"], d["paydate"], d["dso"], tip]
        for j, v in enumerate(vals, 1):
            cell = sh.cell(r, j, v)
            if j in (5, 6, 7):
                cell.number_format = "#,##0.00"
            elif j in (3, 4, 11):
                cell.number_format = "yyyy-mm-dd"
        if d["state"] == "逾期":
            for j in (4, 7, 8, 9):
                sh.cell(r, j).fill = red
        elif d["state"] == "临期":
            for j in (4, 8):
                sh.cell(r, j).fill = yellow
        elif d["pending"]:
            for j in range(1, len(head) + 1):
                sh.cell(r, j).fill = grey
        r += 1
    if r == 2:
        sh.cell(2, 1, "没有明细")

    # 3. 超限清单
    sh = wb.create_sheet("超限清单")
    sh["A1"] = "超限 / 额度用尽 / 逾期 / 临期清单（按严重程度排）"
    sh["A1"].font = Font(bold=True, size=13)
    sh.cell(2, 1, f"基准日 {asof.isoformat()}；超限按「已用 + 待发货 > 额度」判，正好等于额度只算「额度用尽」不算超限")
    hrow = 4
    head = ["客户", "状态", "信用额度", "已用", "待发货", "占用合计", "超出额度", "逾期未收",
            "原因", "建议"]
    head_row(sh, hrow, head, [20, 11, 13, 13, 12, 13, 12, 13, 46, 50])
    sh.freeze_panes = sh.cell(hrow + 1, 2)
    picks = [c for c in st["customers"]
             if c["state"] in ("超限", "额度用尽", "逾期未收", "未建档", "没填额度", "接近额度")]
    r = hrow + 1
    for c in picks:
        base = {"超限": f"占用 {wan(c['occupy'])} 万超过额度 {wan(c['limit'])} 万",
                "额度用尽": "已用正好等于额度，可用 0",
                "逾期未收": "", "未建档": "客户档案里没有这个客户",
                "没填额度": "档案里有这个客户，但额度空着",
                "接近额度": f"占用率 {(c['rate'] or 0) * 100:.0f}%"}.get(c["state"], "")
        reason = "；".join(dict.fromkeys([x for x in [base] + c["flags"] if x]))
        vals = [c["cust"], c["state"], c["limit"], c["used"], c["pending"], c["occupy"],
                c["over_limit"] or None, c["od"], reason, advice(c)]
        for j, v in enumerate(vals, 1):
            cell = sh.cell(r, j, v)
            if j in (3, 4, 5, 6, 7, 8):
                cell.number_format = "#,##0.00"
        fill_of2 = {"超限": red, "额度用尽": yellow, "逾期未收": yellow,
                    "未建档": grey, "没填额度": grey, "接近额度": green}
        sh.cell(r, 2).fill = fill_of2.get(c["state"], grey)
        r += 1
    if r == hrow + 1:
        sh.cell(r, 1, "—")
        sh.cell(r, 2, "没有超限、逾期或临界的客户")

    # 4. 冻结建议
    sh = wb.create_sheet("冻结建议")
    sh["A1"] = "冻结 / 放货建议（只是建议，冻结要业务和财务一起确认）"
    sh["A1"].font = Font(bold=True, size=13)
    sh.cell(2, 1, "优先处理「超限」和「逾期未收」；「接近额度」不用冻结，接单前看一眼可用额度就行")
    hrow = 4
    head = ["客户", "状态", "建议动作", "触发原因", "恢复条件", "可用额度", "逾期未收"]
    head_row(sh, hrow, head, [20, 11, 58, 42, 40, 13, 13])
    sh.freeze_panes = sh.cell(hrow + 1, 2)
    r = hrow + 1
    for c in picks:
        if c["state"] == "正常":
            continue
        base = {"超限": f"占用超过额度 {wan(c['limit'])} 万",
                "额度用尽": "已用正好等于额度，可用 0",
                "逾期未收": "", "未建档": "客户档案里没有这个客户",
                "没填额度": "档案里有这个客户，但额度空着",
                "接近额度": f"占用率 {(c['rate'] or 0) * 100:.0f}%"}.get(c["state"], "")
        reason = "；".join(dict.fromkeys([x for x in [base] + c["flags"] if x]))
        vals = [c["cust"], c["state"], advice(c), reason, resume(c), c["avail"], c["od"]]
        for j, v in enumerate(vals, 1):
            cell = sh.cell(r, j, v)
            if j in (6, 7):
                cell.number_format = "#,##0.00"
        if c["state"] in ("超限", "逾期未收"):
            sh.cell(r, 2).fill = red
        elif c["state"] == "额度用尽":
            sh.cell(r, 2).fill = yellow
        r += 1
    if r == hrow + 1:
        sh.cell(r, 1, "—")
        sh.cell(r, 2, "所有客户都在额度内、没有逾期，正常放货")

    wb.save(str(out))
    return t


# ---------- 命令 ----------

def pick_profile(sheets):
    best = None
    for name, rows in sheets:
        hrow, cols = find_header(rows, "prof")
        if hrow is None or "cust" not in cols or "limit" not in cols:
            continue
        sc = score_prof(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def pick_ledger(sheets, skip=None):
    best = None
    for name, rows in sheets:
        if skip is not None and name == skip:
            continue
        hrow, cols = find_header(rows, "led")
        if hrow is None or "cust" not in cols or "amount" not in cols:
            continue
        sc = score_led(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def asof_date(a):
    if getattr(a, "asof", None):
        d = parse_date(a.asof)
        if d is None:
            raise hk.UserError("--asof 要写成 2026-06-01 这样")
        return d
    return date.today()


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f)

    if getattr(a, "profile", None):
        pf = hk.need_file(a.profile, ".xlsx", ".xlsm", ".csv", ".xls")
        prof_pick = pick_profile(open_book(pf))
        prof_src = pf.name
    else:
        prof_pick = pick_profile(sheets)
        prof_src = f.name
    if prof_pick is None:
        raise hk.UserError("没认出客户档案表：表头至少要有「客户」和「信用额度」两列"
                           "（自己的文件里表头写成 客户名称 / 授信额度 也认）")
    _, pname, prows, phrow, pcols = prof_pick
    profiles, bad_p = parse_profiles(prows, phrow, pcols)
    if not profiles:
        raise hk.UserError("客户档案表头认出来了，但一家客户也没读到")

    if getattr(a, "detail", None):
        df = hk.need_file(a.detail, ".xlsx", ".xlsm", ".csv", ".xls")
        led_pick = pick_ledger(open_book(df))
        led_src = df.name
    else:
        led_pick = pick_ledger(sheets, skip=pname)
        led_src = f"{f.name}·{pname}"
    if led_pick is None:
        raise hk.UserError("没认出应收 / 发货明细：表头至少要有「客户」和「金额」两列；"
                           "明细在另一个文件里就用 --detail 指定")
    _, lname, lrows, lhrow, lcols = led_pick
    entries, bad_l = parse_ledger(lrows, lhrow, lcols)
    if not entries:
        raise hk.UserError("明细表头认出来了，但一笔也没读到：检查是不是从表头下面就开始空着")

    asof = asof_date(a)
    if lname == "CSV":
        lname = ""
    return (f, pname, lname, profiles, entries, bad_p + bad_l, asof,
            prof_src, (led_src if led_src != f"{f.name}·{pname}" else f.name))


def cmd_credit(a):
    f, pname, lname, profiles, entries, bad, asof, prof_src, led_src = load(a)
    st = compute(profiles, entries, asof)
    t = totals(st)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "额度台账.xlsx")
    write_xlsx(xls, st, asof, prof_src, led_src)

    print(f"读表：客户档案 {prof_src}（工作表「{pname}」）　应收明细 {led_src}"
          + (f"（工作表「{lname}」）" if lname else "") + f"　基准日 {asof.isoformat()}")
    print(f"客户 {t['n']} 家，明细 {len(entries)} 行（其中待发货 {sum(1 for e in entries if e['pending'])} 行）")

    print(f"\n一、额度总览")
    print(f"  总额度 {wan(t['limit'])} 万　已用 {wan(t['used'])} 万　待发货 {wan(t['pending'])} 万")
    print(f"  占用 {wan(t['occupy'])} 万　可用 {wan(t['avail'])} 万　逾期未收 {wan(t['od'])} 万（{t['od_n']} 笔）")
    print(f"  超限 {t['over']} 家，额度用尽 {t['full']} 家，逾期未收 {t['late']} 家，"
          f"没建档 / 没额度 {t['none']} 家，{SOON_DAYS} 天内到期 {t['soon']} 笔")

    risk = [c for c in st["customers"] if c["state"] != "正常"]
    print(f"\n二、要重点看的客户（{len(risk)} 家，按严重程度排）")
    if risk:
        rows = [[c["cust"][:14], c["state"], wan(c["limit"]), wan(c["used"]), wan(c["pending"]),
                 f"{c['rate'] * 100:.0f}%" if c["rate"] is not None else "—",
                 wan(c["od"]), wan(c["avail"])] for c in risk[:12]]
        print_table(["客户", "状态", "额度(万)", "已用(万)", "待发货(万)", "占用率",
                     "逾期(万)", "可用(万)"], rows)
        if len(risk) > 12:
            print(f"  （还有 {len(risk) - 12} 家，见「超限清单」表）")
    else:
        print("  所有客户都在额度内，也没有逾期。")

    od = sorted([d for d in st["rows"] if d["state"] == "逾期"], key=lambda d: -d["over"])
    print(f"\n三、逾期的发票（{len(od)} 笔，按逾期天数排）")
    if od:
        rows = [[d["cust"][:12], d["no"][:14], fmt_d(d["inv"]), fmt_d(d["due"]),
                 money(d["out"]), d["over"]] for d in od[:10]]
        print_table(["客户", "单号", "开票日", "到期日", "未收", "逾期天数"], rows)
        if len(od) > 10:
            print(f"  （还有 {len(od) - 10} 笔，见「发票明细」表）")
    else:
        print("  没有逾期发票。")

    frozen = [c for c in st["customers"] if c["state"] in ("超限", "逾期未收", "额度用尽")]
    print(f"\n四、冻结 / 放货建议（{len(frozen)} 家要处理）")
    if frozen:
        for c in frozen[:6]:
            print(f"  [{c['state']}] {c['cust']}：{advice(c)}")
        if len(frozen) > 6:
            print(f"  （还有 {len(frozen) - 6} 家，见「冻结建议」表）")
    else:
        print("  不用冻结，正常放货。")

    if bad:
        print(f"\n⚠ 有 {len(bad)} 行数据没算进去或者算不准，跑 check 看怎么改（明细不完整时，逾期和额度都会偏低）")

    print("\n已生成：")
    print(f"  {xls}")
    print("    4 张表：客户台账（一行一个客户，超限标红、额度用尽标黄）、发票明细、超限清单、冻结建议")
    print("    到期日 = 开票日 + 账期天数（自然日）；表里填了到期日就按表里的算")
    print(DISCLAIM)
    return 0


def cmd_audit(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f)
    prof_pick = pick_profile(sheets)
    led_pick = pick_ledger(sheets, skip=prof_pick[1] if prof_pick else None)
    asof = asof_date(a)
    if prof_pick is None:
        print("✘ 没认出客户档案表：表头至少要有「客户」和「信用额度」")
        return 2
    if led_pick is None:
        print("✘ 没认出应收 / 发货明细：表头至少要有「客户」和「金额」")
        return 2
    _, pname, prows, phrow, pcols = prof_pick
    _, lname, lrows, lhrow, lcols = led_pick
    profiles, bad_p = parse_profiles(prows, phrow, pcols)
    entries, bad_l = parse_ledger(lrows, lhrow, lcols)

    print(f"数据检查：{f.name}　客户档案「{pname}」（{len(profiles)} 家）、"
          f"明细「{lname}」（{len(entries)} 行）"
          f"　基准日 {asof.isoformat()}")
    print(f"档案认出 " + str(len(pcols)) + " 列：" + "、".join(NAME_PROF[r] for r in ORDER_PROF if r in pcols))
    print(f"明细认出 " + str(len(lcols)) + " 列：" + "、".join(NAME_LED[r] for r in ORDER_LED if r in lcols))
    print()

    prob = list(bad_p) + list(bad_l)
    for name, p in profiles.items():
        if p["limit"] is None:
            prob.append((0, name, "信用额度没填或不是数字", "额度是超限判断的基准，必填；只写数字，一万不用写成 1万"))
        if not p["pay"]:
            prob.append((1, name, "结算方式空着", "补上结算方式（月结 30 天 / 货到付款 / 电汇），催收时有用"))
    for e in entries:
        if not e["pending"] and e["inv"] is None:
            prob.append((0, e["cust"], f"第 {e['row']} 行是发票但没有开票日", "补开票日；还没开票的发货，类型写「待发货」"))
        if e["paid"] > e["amount"] + EPS:
            prob.append((1, e["cust"], f"第 {e['row']} 行已收 {money(e['paid'])} 大于金额 {money(e['amount'])}",
                         "核对是不是预收或多收；多收的部分别挂在应收里，转到预收账款"))
        if e["paydate"] and e["inv"] and e["paydate"] < e["inv"]:
            prob.append((1, e["cust"], f"第 {e['row']} 行收款日早于开票日",
                         "收款日写错了，或者这笔是预收：回款天数会算成负数"))
        if e["pending"] and e["inv"] is not None:
            prob.append((2, e["cust"], f"第 {e['row']} 行有开票日却标了待发货",
                         "确认这笔到底开没开票：开了就删掉「待发货」字样，没开就清空开票日"))
    unknown = sorted({e["cust"] for e in entries} - set(profiles))
    for name in unknown:
        prob.append((0, name, "明细里有这个客户，客户档案里没有", "先在档案里建档定额度和账期，不然管不住"))

    groups = {0: ("✘", "必须改：不改的话额度、逾期和回款天数都会算不准"),
              1: ("⚠", "留意：数据对不上，可能是串单或写错了"),
              2: ("·", "看情况：确认一下就行")}
    order = sorted(prob, key=lambda p: (p[0]))
    for lv in (0, 1, 2):
        items = [p for p in order if p[0] == lv]
        if not items:
            continue
        print(f"{groups[lv][0]} {groups[lv][1]}（{len(items)}）")
        for i, (_, who, what, fix) in enumerate(items, 1):
            print(f"  {i}. {who}：{what}")
            print(f"     怎么改：{fix}")
        print()
    if not prob:
        print("没发现问题：客户都有额度和账期，发票都有开票日，收款没有超过开票金额。")
    print(f"合计：✘ {sum(1 for p in prob if p[0] == 0)} 条，⚠ {sum(1 for p in prob if p[0] == 1)} 条，"
          f"· {sum(1 for p in prob if p[0] == 2)} 条")
    print("数据改完再跑 credit；脏数据会让可用额度和逾期金额都不准。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = asof_date(a)

    def d(n):
        return today + timedelta(days=int(n))

    prof = [
        # 客户, 信用额度, 账期天数, 结算方式
        ("华东机械", 1_000_000, 60, "月结 60 天"),
        ("南方电子", 300_000, 30, "月结 30 天"),
        ("恒信装备", 200_000, 45, "月结 45 天"),
        ("远达自动化", 500_000, 30, "货到付款"),
        ("金泰精密", 800_000, 90, "月结 90 天"),
        ("新元重工", 400_000, 30, "月结 30 天"),
    ]
    led = [
        # 客户, 单号, 开票日, 金额, 已收, 收款日, 类型
        ("华东机械", "FP-1001", d(-100), 300_000, 0, None, "发票"),
        ("华东机械", "FP-1002", d(-70), 200_000, 0, None, "发票"),
        ("华东机械", "FP-1003", d(-30), 100_000, 50_000, d(-10), "发票"),
        ("华东机械", "FH-1004", None, 120_000, 0, None, "待发货"),
        ("南方电子", "FP-2001", d(-80), 250_000, 0, None, "发票"),
        ("南方电子", "FP-2002", d(-10), 80_000, 0, None, "发票"),
        ("恒信装备", "FP-3001", d(-50), 200_000, 0, None, "发票"),
        ("远达自动化", "FP-4001", d(-20), 400_000, 0, None, "发票"),
        ("远达自动化", "FH-4002", None, 50_000, 0, None, "待发货"),
        ("金泰精密", "FP-5001", d(-60), 200_000, 200_000, d(-15), "发票"),
        ("金泰精密", "FP-5002", d(-15), 150_000, 0, None, "发票"),
        ("新元重工", "FP-6001", d(-25), 60_000, 0, None, "发票"),
        ("新元重工", "FP-6002", d(-5), 40_000, 40_000, d(-3), "发票"),
        # 故意留的问题：这个客户只在明细里、档案里没有，用来试 audit 的「未建档」提醒
        ("天工模具", "FP-7001", d(-40), 80_000, 0, None, "发票"),
    ]

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "客户额度.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "客户额度.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "客户档案"
    ws["A1"] = "示例客户档案（额度、账期都是编的，只用来试 credit / check）"
    ws["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["客户", "信用额度", "账期天数", "结算方式"], 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(prof, 3):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 2:
                c.number_format = "#,##0"
    for j, w in enumerate([16, 14, 10, 14], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("应收明细")
    for j, h in enumerate(["客户", "单号", "开票日", "金额", "已收金额", "收款日", "类型", "备注"], 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(led, 2):
        cust, no, inv, amt, paid, payd, kind = r
        vals = [cust, no, inv, amt, paid, payd, kind,
                "未开票的发货，占额度但不算逾期" if kind == "待发货" else ""]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(i, j, v)
            if j in (4, 5):
                c.number_format = "#,##0.00"
            elif j in (3, 6):
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([16, 12, 12, 12, 12, 12, 10, 34], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "C2"

    wb.save(str(out))
    names = {r[0] for r in led}
    print(f"已存：{out}（两张表：客户档案 {len(prof)} 家、应收明细 {len(led)} 行，"
          f"明细里还有 {len(names - {r[0] for r in prof})} 家档案里没有的客户）")
    print("示例里埋了几种情况，开着台账正好能一一对上：")
    print("  华东机械：60 天账期，三张发票已用 55 万，另有 12 万待发货；50 万逾期")
    print("  南方电子：额度 30 万，已用 33 万，超限 3 万")
    print("  恒信装备：额度 20 万，已用正好 20 万，额度用尽（可用 0，不算超限）")
    print("  远达自动化：占用 45 万 / 50 万，接近额度；新元重工：一笔 5 天后到期，其他正常")
    print("  金泰精密：正常，一笔 45 天回款，平均回款天数能算出来")
    print("  天工模具：明细里有、客户档案里没有，故意留的——用来试 audit 的「未建档」提醒")
    print("\n接着跑：credit 客户额度.xlsx　和　check 客户额度.xlsx")
    return 0


# ---------- 自检 ----------

class _T:
    def __init__(self):
        self.bad = 0

    def eq(self, name, got, want, fmt="{}"):
        ok = got == want
        self.bad += 0 if ok else 1
        print(f"  {'✔' if ok else '✘'} {name}：" + (f"{fmt.format(got)}" if ok
              else f"算出 {fmt.format(got)}，应为 {fmt.format(want)}"))

    def close(self, name, got, want, tol=0.005, fmt="{:,.2f}"):
        ok = abs(got - want) <= tol
        self.bad += 0 if ok else 1
        print(f"  {'✔' if ok else '✘'} {name}：" + (f"{fmt.format(got)}" if ok
              else f"算出 {fmt.format(got)}，应为 {fmt.format(want)}"))


def _entry(cust, no, inv, amt, paid=0, payd=None, pending=False):
    return {"row": 0, "cust": cust, "no": no, "inv": inv, "due_raw": None, "amount": amt,
            "paid": paid, "paydate": payd, "kind_raw": "待发货" if pending else "发票",
            "note": "", "pending": pending}


def self_test(_a=None):
    """手算场景：客户 X 额度 100 万、账期 60 天；三张发票；基准日 2026-06-01"""
    print("自检：信用额度手算场景（客户 X，额度 100 万、账期 60 天，基准日 2026-06-01）")
    prof = {"客户X": {"limit": 1_000_000, "terms": 60, "pay": "月结 60 天", "note": ""}}
    ent = [
        _entry("客户X", "FP-001", date(2026, 3, 1), 300_000),
        _entry("客户X", "FP-002", date(2026, 4, 1), 200_000),
        _entry("客户X", "FP-003", date(2026, 5, 1), 100_000, 50_000, date(2026, 5, 20)),
    ]
    asof = date(2026, 6, 1)
    st = compute(prof, ent, asof)
    c = st["customers"][0]
    t = _T()

    print("\n[1] 到期日 = 开票日 + 60 天（自然日）")
    by_no = {d["no"]: d for d in st["rows"]}
    t.eq("3/1 开的票到期日", by_no["FP-001"]["due"], date(2026, 4, 30), "{}")
    t.eq("4/1 开的票到期日", by_no["FP-002"]["due"], date(2026, 5, 31), "{}")
    t.eq("5/1 开的票到期日", by_no["FP-003"]["due"], date(2026, 6, 30), "{}")

    print("\n[2] 已用额度 / 可用额度")
    t.close("已用额度 = 30 + 20 + 5 万", c["used"], 550_000)
    t.close("可用额度 = 100 − 55 万", c["avail"], 450_000)
    t.close("逾期未收 = 30 + 20 万", c["od"], 500_000)
    t.eq("逾期笔数", c["od_n"], 2)
    t.eq("最长逾期天数（4/30 到期，6/1 已过 32 天）", c["maxod"], 32)
    t.eq("5/1 那张未到期，不算逾期", by_no["FP-003"]["state"], "未到期", "{}")
    t.eq("4/1 那张逾期 1 天", by_no["FP-002"]["over"], 1)

    print("\n[3] 回款天数 = 收款日 − 开票日")
    t.eq("5/20 收到 5 万，回款天数", by_no["FP-003"]["dso"], 19)
    t.close("客户平均回款天数", c["dso"], 19.0, 0.001)

    print("\n[4] 超限判定：已用 + 待发货 > 额度")
    t.eq("只有 55 万时不算超限", c["state"], "逾期未收", "{}")
    t.close("占用率 55%", c["rate"], 0.55, 0.001, "{:.2%}")
    st2 = compute(prof, ent + [_entry("客户X", "FH-004", None, 100_000, pending=True)], asof)
    c2 = st2["customers"][0]
    t.close("加 10 万待发货，占用 65 万", c2["occupy"], 650_000)
    t.eq("65 万 < 100 万，不算超限", c2["state"] != "超限", True, "{}")
    st3 = compute(prof, ent + [_entry("客户X", "FH-005", None, 500_000, pending=True)], asof)
    c3 = st3["customers"][0]
    t.close("再加 50 万待发货，占用 105 万", c3["occupy"], 1_050_000)
    t.eq("105 万 > 100 万，判超限", c3["state"], "超限", "{}")
    t.close("超出额度 5 万", c3["over_limit"], 50_000)
    t.close("待发货不占可用额度（可用仍是 45 万），只计入占用", c3["avail"], 450_000)

    print("\n[5] 临界：已用正好等于额度")
    prof2 = {"客户Y": {"limit": 1_000_000, "terms": 30, "pay": "月结 30 天", "note": ""}}
    st4 = compute(prof2, [_entry("客户Y", "FP-901", date(2026, 5, 10), 1_000_000)], asof)
    c4 = st4["customers"][0]
    t.close("已用正好 100 万", c4["used"], 1_000_000)
    t.close("可用额度 0", c4["avail"], 0)
    t.eq("可用 0 不算超限", c4["state"] != "超限", True, "{}")
    t.eq("标「额度用尽」", c4["state"], "额度用尽", "{}")

    print("\n[6] 边界")
    st5 = compute({}, [_entry("客户Z", "FP-001", date(2026, 5, 1), 10_000)], asof)
    t.eq("档案里没有的客户标「未建档」", st5["customers"][0]["state"], "未建档", "{}")
    t.eq("未建档客户不判超限", st5["customers"][0]["limit"] is None, True, "{}")
    st6 = compute(prof, [_entry("客户X", "FP-001", date(2026, 5, 1), 10_000, 10_000, date(2026, 5, 20))], asof)
    t.eq("全额收款算已结清", st6["rows"][0]["state"], "已结清", "{}")
    t.close("已结清不计入已用额度", st6["customers"][0]["used"], 0)

    print(f"\n自检结果：{'全部通过' if t.bad == 0 else f'{t.bad} 项不通过'}")
    return 0 if t.bad == 0 else 2


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读客户档案和应收明细、能写额度台账 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("日期、账期和逾期天数只用标准库算；本技能不需要 Word，也不需要联网。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="cl.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("credit", help="出客户额度台账 Excel（客户台账、发票明细、超限清单、冻结建议）")
    c.add_argument("file", help="客户档案和应收明细所在的 Excel（两张表可以放在一个文件里）")
    c.add_argument("--profile", help="客户档案在另一个文件里时指定它")
    c.add_argument("--detail", help="应收 / 发货明细在另一个文件里时指定它")
    c.add_argument("--asof", help="按哪天算（默认今天），写 2026-06-01 这样")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="自检：用 100 万额度、60 天账期的手工场景核对到期日、额度、逾期和超限判定")
    c = s.add_parser("audit", help="查数据：额度没填、客户没建档、发票没开票日、收款超过开票金额")
    c.add_argument("file")
    c.add_argument("--asof", help="按哪天算（默认今天）")
    c = s.add_parser("sample", help="造一份 6 家客户、13 行明细的示例表")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--asof", help="示例日期按哪天往前推（默认今天）")
    return hk.run(p, {"credit": cmd_credit, "check": self_test, "audit": cmd_audit,
                      "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
