"""业务招待台账：读招待记录（日期、申请人、部门、客户、事由、客人数、陪同人数、金额、
酒水金额、发票号、地点），算人均、陪同比例、酒水占比，按部门、客户、月份汇总次数和金额，
按人均上限、陪同比例、酒水占比标超标，查发票号重复、客人数为 0、金额不是正数、
酒水金额大于金额、同一客户同日多次、日期为空。出招待台账、汇总分析、超标与异常三份 Excel。
全部在本机算，不联网、不调模型。"""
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

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("招待台账只按表里填的数算：人均、陪同比例、酒水占比是管理参考，标准以本单位制度和财务核定为准；"
            "超标只是提示，不改金额、不判定能不能报销。")

PER_CAPITA = Decimal("300")      # 人均上限（元）
ESCORT_RATIO = Decimal("1")      # 陪同人数 ÷ 客人数 上限（默认 1:1）
LIQUOR_PCT = Decimal("30")       # 酒水占比上限（%）
CENT = Decimal("0.01")
RATIO = Decimal("0.0001")
Z = Decimal("0")

# ---------- 表头 ----------

ENT_ALIASES = {
    "date": ("日期", "招待日期", "宴请日期", "消费日期", "发生日期", "时间", "业务日期"),
    "applicant": ("申请人", "经办人", "报销人", "招待人", "申请人姓名", "填报人"),
    "dept": ("部门", "申请部门", "所属部门", "科室", "事业部", "经办部门", "费用部门"),
    "client": ("客户", "客户名称", "来访单位", "客户单位", "招待对象", "对方单位", "来访客户",
               "接待单位", "被招待单位"),
    "reason": ("事由", "招待事由", "申请事由", "业务事项", "事由说明", "用途", "招待原因"),
    "guests": ("客人数", "客户人数", "来客人数", "客人数量", "人数", "来访人数", "客人"),
    "escort": ("陪同人数", "陪同", "我方人数", "陪客人数", "本公司人数", "参加人数", "陪同人员"),
    "amount": ("金额", "招待费", "费用金额", "合计金额", "消费金额", "总金额", "金额（元）",
               "招待金额", "实际金额"),
    "liquor": ("酒水金额", "酒水费", "酒水", "烟酒金额", "酒水费用", "酒水（元）"),
    "invoice": ("发票号", "发票号码", "发票编号", "票据号", "发票", "发票号（代码）"),
    "place": ("地点", "招待地点", "饭店", "餐厅", "场所", "用餐地点", "酒店"),
    "note": ("备注", "注释", "说明", "备注说明"),
}
ENT_ORDER = ["date", "applicant", "dept", "client", "reason", "guests", "escort",
             "amount", "liquor", "invoice", "place", "note"]
ENT_NAME = {"date": "日期", "applicant": "申请人", "dept": "部门", "client": "客户",
            "reason": "事由", "guests": "客人数", "escort": "陪同人数", "amount": "金额",
            "liquor": "酒水金额", "invoice": "发票号", "place": "地点", "note": "备注"}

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


def score_ent(cols):
    if not cols:
        return -1
    if "amount" not in cols and "guests" not in cols:
        return -1
    if "client" not in cols and "reason" not in cols:
        return -1
    return (len(cols) + (3 if "date" in cols else 0) + (2 if "amount" in cols else 0)
            + (2 if "guests" in cols else 0))


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:20]):
        cols = detect_columns(r, ENT_ALIASES, ENT_ORDER)
        sc = score_ent(cols)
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


# ---------- 日期和金额 ----------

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


def to_int(v):
    if v is None or isinstance(v, bool):
        return None
    x = to_dec(v)
    if x is None:
        return None
    if x != x.to_integral_value():
        return None
    return int(x)


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(CENT, rounding=ROUND_HALF_UP)


def q4(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(RATIO, rounding=ROUND_HALF_UP)


def dsum(xs):
    return q(sum(xs, Z))


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def num(x):
    """30 显示成 30，不留 30.0，也不会变成 3E+1"""
    if x is None:
        return "—"
    x = Decimal(x)
    if x == x.to_integral_value():
        return str(int(x))
    return str(x.normalize())


def pct(x, nd=1):
    return "—" if x is None else f"{(x * 100):.{nd}f}%"


def fmt_d(d):
    return "" if d is None else d.isoformat()


# ---------- 解析 ----------

def parse_rows(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        first = str(g("client") or g("reason") or g("applicant") or "").strip()
        if first.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        rec = {
            "row": i + 1,
            "applicant": str(g("applicant") or "").strip(),
            "dept": str(g("dept") or "").strip(),
            "client": str(g("client") or "").strip(),
            "reason": str(g("reason") or "").strip(),
            "invoice": str(g("invoice") or "").strip(),
            "place": str(g("place") or "").strip(),
            "note": str(g("note") or "").strip(),
            "date": parse_date(g("date")),
            "guests": to_int(g("guests")),
            "escort": to_int(g("escort")),
            "amount": to_dec(g("amount")),
            "liquor": to_dec(g("liquor")),
            "raw_date": str(g("date") if g("date") is not None else "").strip(),
            "raw_guests": str(g("guests") if g("guests") is not None else "").strip(),
            "raw_escort": str(g("escort") if g("escort") is not None else "").strip(),
            "raw_amount": str(g("amount") if g("amount") is not None else "").strip(),
            "raw_liquor": str(g("liquor") if g("liquor") is not None else "").strip(),
        }
        rec["amount"] = q(rec["amount"]) if rec["amount"] is not None else None
        rec["liquor"] = q(rec["liquor"]) if rec["liquor"] is not None else None
        out.append(rec)
    return out


# ---------- 计算 ----------

def analyze(recs, cfg=None):
    cfg = cfg or {}
    lim_people = cfg.get("per_capita", PER_CAPITA)
    lim_ratio = cfg.get("escort_ratio", ESCORT_RATIO)
    lim_liquor = cfg.get("liquor_pct", LIQUOR_PCT)
    rows = [dict(e) for e in recs]
    problems = []

    def add(lv, e, kind, what, fix, sub=""):
        problems.append({"lv": lv, "row": e["row"] if e else None, "sub": sub,
                         "who": (e["client"] or e["reason"] or e["applicant"] or "招待记录") if e else "汇总",
                         "kind": kind, "what": what, "fix": fix,
                         "date": e["date"] if e else None,
                         "applicant": e.get("applicant", "") if e else "",
                         "dept": e.get("dept", "") if e else "",
                         "client": e.get("client", "") if e else "",
                         "amount": e.get("amount") if e else None,
                         "e": e})

    for e in rows:
        g_, s_ = e["guests"], e["escort"]
        # 客人数认不出时不算总人数和人均：只按陪同人数算出来的「人均」是假的
        heads = (g_ + (s_ or 0)) if g_ is not None else None
        e["heads"] = heads if (heads is not None and heads > 0) else None
        amt = e["amount"]
        e["valid"] = amt is not None and amt > 0
        e["per_capita"] = q(amt / e["heads"]) if (e["valid"] and e["heads"]) else None
        e["escort_ratio"] = q4(Decimal(s_) / Decimal(g_)) if (g_ is not None and g_ > 0 and s_ is not None) else None
        e["liquor_ratio"] = (q4(e["liquor"] / amt)
                             if (e["valid"] and e["liquor"] is not None) else None)
        e["over"] = []

    # 逐行数据检查
    for e in rows:
        if e["date"] is None:
            add("✘", e, "数据异常", f"日期为空或认不出：{e['raw_date'] or '（空）'}",
                "填 2026-09-03、2026/9/3、2026年9月3日、20260903 或 Excel 日期；"
                "日期按月汇总要用，不能空着")
        if e["guests"] is None:
            add("✘", e, "数据异常", f"客人数认不出：{e['raw_guests'] or '（空）'}",
                "客人数填阿拉伯数字（整数），别写「三人」「若干」")
        elif e["guests"] <= 0:
            add("✘", e, "数据异常", f"客人数是 {e['guests']}，不能是 0 或负数",
                "没有客人就不是业务招待：改成本次实际接待的客户人数；"
                "只请了本公司同事的，走内部费用，不进招待台账")
        if e["escort"] is not None and e["escort"] < 0:
            add("✘", e, "数据异常", f"陪同人数是 {e['escort']}，不能是负数",
                "陪同人数填 0 或正整数")
        if e["amount"] is None:
            add("✘", e, "数据异常", f"金额认不出：{e['raw_amount'] or '（空）'}",
                "只写数字（1,680.00），别写「一千六」「约 2000」")
        elif e["amount"] <= 0:
            add("✘", e, "数据异常", f"金额是 {money(e['amount'])}，不是正数",
                "招待金额一律写正数；这一行不计入合计，改对之后重新跑")
        if (e["valid"] and e["liquor"] is not None and e["liquor"] > e["amount"]):
            add("✘", e, "数据异常",
                f"酒水金额 {money(e['liquor'])} 大于总金额 {money(e['amount'])}",
                "酒水金额是全单里的一部分，不能超过总额；核对是不是把总额填成了菜品金额，"
                "或者酒水和小费加重了")
        if e["liquor"] is None:
            add("·", e, "提醒", "酒水金额空着，按 0 元算", "不含酒水的写 0，别留空：留空和 0 在报表里长得一样，"
                "但审计时说不清")
        if e["escort"] is None:
            add("·", e, "提醒", "陪同人数空着，按 0 人算",
                "我方去了几个人要照实填：陪同比例、人均都靠它")
        if not e["dept"]:
            add("⚠", e, "提醒", "没写部门", "补上部门：按部门汇总、部门费用考核都要用")
        if not e["client"]:
            add("⚠", e, "提醒", "没写客户", "补上客户全称：按客户汇总、查重复招待都要用")
        if not e["invoice"]:
            add("⚠", e, "提醒", "没写发票号", "补上发票号：查重、报销、审计都对不上就靠它")

    # 发票号重复
    inv = {}
    for e in rows:
        if e["invoice"]:
            inv.setdefault(norm(e["invoice"]), []).append(e)
    for _k, es in inv.items():
        if len(es) > 1:
            rws = "、".join(str(x["row"]) for x in es)
            add("⚠", es[0], "提醒",
                f"发票号「{es[0]['invoice']}」出现 {len(es)} 次（第 {rws} 行）",
                "一张发票只能报一次：核对是不是同一张发票拆成两行报，"
                "或者发票号抄错了；拆单的要在备注里写清「与第 X 行同张发票，分摊」")

    # 同一客户同日多次
    grp = {}
    for e in rows:
        if e["client"] and e["date"] is not None:
            grp.setdefault((norm(e["client"]), e["date"]), []).append(e)
    for (_c, _d), es in sorted(grp.items(), key=lambda kv: (kv[0][1], kv[1][0]["row"])):
        if len(es) > 1:
            rws = "、".join(str(x["row"]) for x in es)
            add("⚠", es[0], "提醒",
                f"同一客户「{es[0]['client']}」同一天招待 {len(es)} 次（第 {rws} 行）",
                "同一天接待同一客户两次，多半是午宴和晚宴分开记，或者拆单；"
                "按本单位制度确认能不能合并成一笔，合并后人均会变")

    # 超标
    for e in rows:
        if e["per_capita"] is not None and e["per_capita"] > lim_people:
            e["over"].append("人均")
            add("⚠", e, "超标",
                f"人均 {money(e['per_capita'])} 元，超过上限 {money(lim_people)} 元"
                f"（金额 {money(e['amount'])} ÷ {e['heads']} 人）",
                "核对人数是不是少填了陪同；确实超标的，按制度走超标审批并附说明，"
                "别为了过标准改人数", sub="人均")
        if e["escort_ratio"] is not None and e["escort_ratio"] > lim_ratio:
            e["over"].append("陪同")
            add("⚠", e, "超标",
                f"陪同 {e['escort']} 人，客人 {e['guests']} 人，陪同比例 {pct(e['escort_ratio'])}，"
                f"超过 {pct(lim_ratio)} 的陪同上限",
                "我方陪同人数一般不超过客人人数：精简陪同人员，"
                "确实需要多人对接的（技术、商务、翻译），在事由里写清每个人干什么", sub="陪同")
        if (e["liquor_ratio"] is not None and e["liquor"] <= (e["amount"] or Z)
                and e["liquor_ratio"] > lim_liquor / 100):
            e["over"].append("酒水")
            add("⚠", e, "超标",
                f"酒水 {money(e['liquor'])} 元，占 {pct(e['liquor_ratio'])}，"
                f"超过 {num(lim_liquor)}% 的上限",
                "酒水按制度控制在总额的三成以内：换成按位上的茶水、减少整瓶酒，"
                "或者把酒水单独立项审批", sub="酒水")

    order = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: (order[p["lv"]], p["row"] or 0))

    bade_rows = {p["row"] for p in problems if p["lv"] == "✘" and p["row"]}
    for e in rows:
        e["bad"] = e["row"] in bade_rows

    # 汇总
    valid = [e for e in rows if e["valid"]]
    total_amt = dsum(e["amount"] for e in valid)
    total_liq = dsum(e["liquor"] for e in valid if e["liquor"] is not None)
    total_heads = sum(e["heads"] or 0 for e in valid)

    def agg(key_of, need_date=False):
        out = {}
        for e in valid:
            if need_date and e["date"] is None:
                continue
            k = key_of(e)
            d = out.setdefault(k, {"n": 0, "amt": Z, "liq": Z, "heads": 0, "over": 0,
                                  "last": None, "rows": []})
            d["n"] += 1
            d["amt"] = q(d["amt"] + e["amount"])
            d["liq"] = q(d["liq"] + (e["liquor"] or Z))
            d["heads"] += e["heads"] or 0
            if e["over"]:
                d["over"] += 1
            if e["date"] is not None and (d["last"] is None or e["date"] > d["last"]):
                d["last"] = e["date"]
            d["rows"].append(e)
        return out

    by_dept = agg(lambda e: e["dept"] or "（未填部门）")
    by_client = agg(lambda e: e["client"] or "（未填客户）")
    by_month = agg(lambda e: e["date"].strftime("%Y-%m") if e["date"] else "（日期缺失）")

    months = sorted(k for k in by_month if k != "（日期缺失）")
    if "（日期缺失）" in by_month:
        months.append("（日期缺失）")

    over_count = sum(1 for e in rows if e["over"])
    return {
        "rows": rows, "problems": problems, "valid": valid,
        "total": total_amt, "liquor": total_liq,
        "liquor_ratio": (q4(total_liq / total_amt) if total_amt > 0 else None),
        "heads": total_heads,
        "per_capita": (q(total_amt / total_heads) if total_heads > 0 else None),
        "n_all": len(rows), "n_valid": len(valid),
        "over_count": over_count,
        "over_kind": {t: sum(1 for e in rows if t in e["over"]) for t in ("人均", "陪同", "酒水")},
        "by_dept": by_dept, "by_client": by_client, "by_month": by_month, "months": months,
        "cfg": {"per_capita": lim_people, "escort_ratio": lim_ratio, "liquor_pct": lim_liquor},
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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+%?", str(v)))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def _styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B0B0B0")
    return {
        "head": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "box": Border(left=thin, right=thin, top=thin, bottom=thin),
        "center": Alignment(horizontal="center", vertical="center"),
        "wrap": Alignment(vertical="top", wrap_text=True),
        "bold": Font(bold=True),
    }


def build_ledger_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter
    S = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "明细"
    head = ["序号", "日期", "申请人", "部门", "客户", "事由", "客人数", "陪同人数", "总人数",
            "金额（元）", "酒水金额（元）", "人均（元）", "陪同比例", "酒水占比",
            "发票号", "地点", "超标项", "备注"]
    ws.append([f"业务招待台账明细（共 {res['n_all']} 条，计入合计 {res['n_valid']} 条，"
               f"金额合计 {money(res['total'])} 元）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    for j, _ in enumerate(head, 1):
        c = ws.cell(3, j)
        c.font = S["bold"]
        c.fill = S["head"]
        c.alignment = S["center"]
        c.border = S["box"]
    r0 = 4
    for i, e in enumerate(res["rows"], 1):
        note = e["note"]
        if e["amount"] is not None and not e["valid"]:
            why = "金额不是正数，未计入合计"
            note = f"{why}" + ("；" + note if note else "")
        if e["date"] is None:
            note = ("日期缺失，未进按月汇总" + ("；" + note if note else ""))
        ws.append([i, fmt_d(e["date"]), e["applicant"], e["dept"], e["client"], e["reason"],
                   e["guests"] if e["guests"] is not None else "",
                   e["escort"] if e["escort"] is not None else "",
                   e["heads"] if e["heads"] is not None else "",
                   float(e["amount"]) if e["amount"] is not None else None,
                   float(e["liquor"]) if e["liquor"] is not None else None,
                   float(e["per_capita"]) if e["per_capita"] is not None else None,
                   float(e["escort_ratio"]) if e["escort_ratio"] is not None else None,
                   float(e["liquor_ratio"]) if e["liquor_ratio"] is not None else None,
                   e["invoice"], e["place"], "、".join(e["over"]), note])
        r = r0 + i - 1
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = S["box"]
        for j in (10, 11, 12):
            ws.cell(r, j).number_format = "#,##0.00"
        for j in (13, 14):
            ws.cell(r, j).number_format = "0.0%"
        if e["bad"]:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = S["red"]
        elif e["over"]:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = S["yellow"]
    tot = r0 + len(res["rows"])
    ws.cell(tot, 1, "合计").font = Font(bold=True)
    ws.cell(tot, 6, f"{res['n_valid']} 条计入合计").font = Font(bold=True)
    ws.cell(tot, 10, float(res["total"])).number_format = "#,##0.00"
    ws.cell(tot, 11, float(res["liquor"])).number_format = "#,##0.00"
    ws.cell(tot, 12, float(res["per_capita"]) if res["per_capita"] is not None else None).number_format = "#,##0.00"
    ws.cell(tot, 14, float(res["liquor_ratio"]) if res["liquor_ratio"] is not None else None).number_format = "0.0%"
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).font = Font(bold=True)
        ws.cell(tot, j).fill = S["green"]
        ws.cell(tot, j).border = S["box"]
    for j, w in enumerate([6, 11, 9, 10, 18, 20, 8, 9, 8, 12, 12, 10, 10, 9, 15, 14, 12, 22], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("口径说明")
    ws2.append(["项目", "说明"])
    for j in (1, 2):
        c = ws2.cell(1, j)
        c.font = S["bold"]
        c.fill = S["head"]
        c.border = S["box"]
    lines = [
        ("人均", "金额 ÷（客人数 + 陪同人数），四舍五入到分；客人数和陪同人数都为 0 时不算"),
        ("陪同比例", "陪同人数 ÷ 客人数；客人数为 0 时不算"),
        ("酒水占比", "酒水金额 ÷ 金额；金额不是正数时不算"),
        ("人均上限", f"{money(res['cfg']['per_capita'])} 元（严格大于才算超标，等于不超）"),
        ("陪同上限", f"{pct(res['cfg']['escort_ratio'])}（陪同人数 ÷ 客人数，严格大于才算超标）"),
        ("酒水上限", f"{num(res['cfg']['liquor_pct'])}%（严格大于才算超标）"),
        ("合计口径", "金额大于 0 的记录计入合计和汇总；金额为 0 或负数的记录在明细里列出、标红，但不计入合计"),
        ("按月口径", "日期认不出的记录进部门、客户汇总，不进按月（单独列为「日期缺失」）"),
        ("同一客户同日", "按「客户 + 日期」分组，出现 2 次以上提醒，不自动合并"),
        ("超标处理", "超标只提示，不改金额、不改人数，也不判断能不能报销"),
        ("颜色", "红色 = 数据要改（✘）；黄色 = 超标或要留意（⚠）"),
        ("免责", DISCLAIM),
    ]
    for k, v in lines:
        ws2.append([k, v])
    for r in range(2, 2 + len(lines)):
        for j in (1, 2):
            ws2.cell(r, j).border = S["box"]
            ws2.cell(r, j).alignment = S["wrap"]
    ws2.column_dimensions["A"].width = 14
    ws2.column_dimensions["B"].width = 88
    wb.save(str(out))
    return len(res["rows"])


def build_summary_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    from openpyxl.styles import Font
    S = _styles()
    wb = Workbook()

    ws = wb.active
    ws.title = "总览"
    ws["A1"] = "业务招待汇总分析"
    ws["A1"].font = Font(bold=True, size=13)
    ws.append([])
    ws.append(["指标", "数值", "说明"])
    for j in (1, 2, 3):
        c = ws.cell(3, j)
        c.font = S["bold"]
        c.fill = S["head"]
        c.border = S["box"]
    rows = [
        ("记录条数", res["n_all"], "表里读到的行数"),
        ("计入合计条数", res["n_valid"], "金额大于 0 的行"),
        ("金额合计（元）", float(res["total"]), "所有计入合计的金额相加"),
        ("酒水金额（元）", float(res["liquor"]), "计入合计的记录里的酒水合计"),
        ("酒水占比", float(res["liquor_ratio"]) if res["liquor_ratio"] is not None else None,
         "酒水金额 ÷ 金额合计"),
        ("总人次", res["heads"], "客人数 + 陪同人数，逐条相加"),
        ("平均人均（元）", float(res["per_capita"]) if res["per_capita"] is not None else None,
         "金额合计 ÷ 总人次，和逐条人均上限是两回事"),
        ("人均上限（元）", float(res["cfg"]["per_capita"]), "逐条比较用的标准"),
        ("超标笔数", res["over_count"], "有任意一项超标的记录条数"),
        ("人均超标", res["over_kind"]["人均"], "人均严格大于上限的条数"),
        ("陪同超标", res["over_kind"]["陪同"], "陪同 ÷ 客人 严格大于上限的条数"),
        ("酒水超标", res["over_kind"]["酒水"], "酒水占比严格大于上限的条数"),
        ("数据要改（✘）", sum(1 for p in res["problems"] if p["lv"] == "✘"), "不改会影响金额和汇总"),
        ("要留意（⚠）", sum(1 for p in res["problems"] if p["lv"] == "⚠"), "超标、重复、缺项"),
    ]
    for i, (k, v, note) in enumerate(rows, 4):
        ws.cell(i, 1, k)
        c = ws.cell(i, 2, v)
        if k == "酒水占比":
            c.number_format = "0.00%"
        elif isinstance(v, float):
            c.number_format = "0.00"
        ws.cell(i, 3, note)
    for r in range(4, 4 + len(rows)):
        for j in (1, 2, 3):
            ws.cell(r, j).border = S["box"]
        ws.cell(r, 3).alignment = S["wrap"]
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 52

    def dim_sheet(title, title_text, items, key_name, with_last=False):
        w = wb.create_sheet(title)
        head = [key_name, "次数", "金额（元）", "酒水金额（元）", "酒水占比", "总人次", "人均（元）",
                "超标次数", "金额占比"]
        if with_last:
            head.append("最近一次")
        w.append([title_text])
        w.append(head)
        for j, _ in enumerate(head, 1):
            c = w.cell(2, j)
            c.font = S["bold"]
            c.fill = S["head"]
            c.alignment = S["center"]
            c.border = S["box"]
        order = sorted(items.items(), key=lambda kv: (-kv[1]["amt"], kv[0]))
        for i, (k, d) in enumerate(order, 3):
            share = q4(d["amt"] / res["total"]) if res["total"] > 0 else None
            line = [k, d["n"], float(d["amt"]), float(d["liq"]),
                    float(q4(d["liq"] / d["amt"])) if d["amt"] > 0 else None,
                    d["heads"],
                    float(q(d["amt"] / d["heads"])) if d["heads"] > 0 else None,
                    d["over"], float(share) if share is not None else None]
            if with_last:
                line.append(fmt_d(d["last"]))
            w.append(line)
            for j in range(1, len(head) + 1):
                w.cell(i, j).border = S["box"]
            for j in (3, 4, 7):
                w.cell(i, j).number_format = "#,##0.00"
            for j in (5, 9):
                w.cell(i, j).number_format = "0.0%"
        last = 3 + len(order)
        w.cell(last, 1, "合计").font = Font(bold=True)
        w.cell(last, 2, res["n_valid"])
        w.cell(last, 3, float(res["total"])).number_format = "#,##0.00"
        w.cell(last, 4, float(res["liquor"])).number_format = "#,##0.00"
        w.cell(last, 5, float(res["liquor_ratio"]) if res["liquor_ratio"] is not None else None).number_format = "0.0%"
        w.cell(last, 6, res["heads"])
        w.cell(last, 7, float(res["per_capita"]) if res["per_capita"] is not None else None).number_format = "#,##0.00"
        w.cell(last, 8, res["over_count"])
        w.cell(last, 9, 1.0).number_format = "0.0%"
        for j in range(1, len(head) + 1):
            w.cell(last, j).font = Font(bold=True)
            w.cell(last, j).fill = S["green"]
            w.cell(last, j).border = S["box"]
        w.column_dimensions["A"].width = 20
        for j in range(2, len(head) + 1):
            w.column_dimensions[get_column_letter(j)].width = 12
        return w

    dim_sheet("按部门", "按部门汇总（金额从高到低）", res["by_dept"], "部门")
    dim_sheet("按客户", "按客户汇总（金额从高到低）", res["by_client"], "客户", with_last=True)
    dim_sheet("按月", "按月汇总（含日期缺失）", {m: res["by_month"][m] for m in res["months"]}, "月份")
    wb.save(str(out))


def build_issues_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    from openpyxl.styles import Font
    S = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "超标明细"
    head = ["序号", "行号", "日期", "申请人", "部门", "客户", "超标类型", "实际值", "标准值",
            "超出", "金额（元）"]
    ws.append([f"超标明细（人均上限 {money(res['cfg']['per_capita'])} 元、"
               f"陪同上限 {pct(res['cfg']['escort_ratio'])}、"
               f"酒水上限 {num(res['cfg']['liquor_pct'])}%）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append(head)
    for j, _ in enumerate(head, 1):
        c = ws.cell(2, j)
        c.font = S["bold"]
        c.fill = S["head"]
        c.alignment = S["center"]
        c.border = S["box"]
    overs = [p for p in res["problems"] if p["kind"] == "超标"]
    for i, p in enumerate(overs, 1):
        e = p["e"]
        sub = p.get("sub") or "人均"
        if sub == "人均":
            actual = float(e["per_capita"]) if e["per_capita"] is not None else None
            std = float(res["cfg"]["per_capita"])
            diff = f"{money((e['per_capita'] or Z) - res['cfg']['per_capita'])} 元"
            fmt = "#,##0.00"
        elif sub == "陪同":
            actual = float(e["escort_ratio"]) if e["escort_ratio"] is not None else None
            std = float(res["cfg"]["escort_ratio"])
            diff = f"{(float(e['escort_ratio'] or Z) - float(res['cfg']['escort_ratio'])) * 100:.1f} 个百分点"
            fmt = "0.00%"
        else:
            actual = float(e["liquor_ratio"]) if e["liquor_ratio"] is not None else None
            std = float(res["cfg"]["liquor_pct"] / 100)
            diff = f"{(float(e['liquor_ratio'] or Z) - float(res['cfg']['liquor_pct'] / 100)) * 100:.1f} 个百分点"
            fmt = "0.00%"
        ws.append([i, e["row"], fmt_d(e["date"]), e["applicant"], e["dept"], e["client"],
                   sub + "超标", actual, std, diff,
                   float(e["amount"]) if e["amount"] is not None else None])
        r = 2 + i
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = S["box"]
        ws.cell(r, 8).number_format = fmt
        ws.cell(r, 9).number_format = fmt
        ws.cell(r, 11).number_format = "#,##0.00"
    for j, w in enumerate([6, 7, 11, 9, 10, 18, 14, 12, 12, 16, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    if not overs:
        ws.cell(3, 1, "没有超标记录")

    ws2 = wb.create_sheet("异常清单")
    head2 = ["级别", "行号", "对象", "类别", "问题", "怎么改"]
    ws2.append(head2)
    for j, _ in enumerate(head2, 1):
        c = ws2.cell(1, j)
        c.font = S["bold"]
        c.fill = S["head"]
        c.alignment = S["center"]
        c.border = S["box"]
    for i, p in enumerate(res["problems"], 2):
        ws2.append([p["lv"], p["row"] or "", p["who"], p["kind"], p["what"], p["fix"]])
        fill = S["red"] if p["lv"] == "✘" else (S["yellow"] if p["lv"] == "⚠" else None)
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = S["box"]
            ws2.cell(i, j).alignment = S["wrap"]
            if fill:
                ws2.cell(i, j).fill = fill
    for j, w in enumerate([6, 7, 20, 12, 52, 56], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("小结")
    ws3.append(["类别", "条数", "说明"])
    for j in (1, 2, 3):
        c = ws3.cell(1, j)
        c.font = S["bold"]
        c.fill = S["head"]
        c.border = S["box"]
    kinds = {}
    for p in res["problems"]:
        kinds[(p["lv"], p["kind"])] = kinds.get((p["lv"], p["kind"]), 0) + 1
    tips = {
        ("✘", "数据异常"): "先改这些：金额、人数、日期、酒水不对，汇总和人均都会歪",
        ("⚠", "超标"): "超标是管理提示：核对人数有没有少填，确实超的走超标审批",
        ("⚠", "提醒"): "重复、缺项：补信息、核对是不是拆单",
        ("·", "提醒"): "看一眼就行，多半是空着按 0 算的字段",
    }
    lv_order = [("✘", "数据异常"), ("⚠", "超标"), ("⚠", "提醒"), ("·", "提醒")]
    for k in lv_order:
        if k in kinds:
            ws3.append([f"{k[0]} {k[1]}", kinds[k], tips.get(k, "")])
    ws3.append(["合计", len(res["problems"]), "每条都在「异常清单」里写了第几行、怎么改"])
    for r in range(2, 2 + len(kinds) + 1):
        for j in (1, 2, 3):
            ws3.cell(r, j).border = S["box"]
    ws3.column_dimensions["A"].width = 16
    ws3.column_dimensions["B"].width = 8
    ws3.column_dimensions["C"].width = 62
    wb.save(str(out))


def print_summary(res):
    cfg = res["cfg"]
    print(f"\n一、总量")
    print(f"  记录 {res['n_all']} 条，计入合计 {res['n_valid']} 条，金额 {money(res['total'])} 元")
    print(f"  酒水 {money(res['liquor'])} 元，占 {pct(res['liquor_ratio'])}；"
          f"总人次 {res['heads']}，平均人均 {money(res['per_capita'])} 元"
          f"（人均上限 {money(cfg['per_capita'])} 元）")

    def dim_table(title, items, key_name, limit=8):
        print(f"\n{title}")
        order = sorted(items.items(), key=lambda kv: (-kv[1]["amt"], kv[0]))[:limit]
        if not order:
            print("  （没有数据）")
            return
        rows = [[k, d["n"], money(d["amt"]), money(q(d["amt"] / d["heads"])) if d["heads"] else "—",
                 d["over"]] for k, d in order]
        print_table([key_name, "次数", "金额", "人均", "超标"], rows)

    dim_table("二、按部门", res["by_dept"], "部门", 8)
    dim_table("三、按客户（前 8）", res["by_client"], "客户", 8)
    dim_table("四、按月", {m: res["by_month"][m] for m in res["months"]}, "月份", 12)

    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    print(f"\n五、超标与异常")
    print(f"  超标：人均 {res['over_kind']['人均']} 笔、陪同 {res['over_kind']['陪同']} 笔、"
          f"酒水 {res['over_kind']['酒水']} 笔（共 {res['over_count']} 条记录）")
    print(f"  数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    for p in res["problems"][:10]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where}　{p['what']}")
    if len(res["problems"]) > 10:
        print(f"  （还有 {len(res['problems']) - 10} 条，见「超标与异常」的异常清单）")
    if not res["problems"]:
        print("  没发现问题。")


# ---------- 命令 ----------

def load_ledger(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, a.sheet)
    if a.sheet:
        name, rows = sheets[0]
    else:
        best = (-1, None)
        for name, rows in sheets:
            _, _, sc = find_header(rows)
            if sc > best[0]:
                best = (sc, (name, rows))
        if best[0] < 0:
            raise hk.UserError("没找到招待记录表：表头里要有「金额」（或客人数）和「客户」（或事由）两列")
        name, rows = best[1]
    hrow, cols, _ = find_header(rows)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到表头：需要「金额」和「客户」两列，"
                           "表头放在前几行，别合并单元格")
    if "amount" not in cols:
        raise hk.UserError(f"「{name}」里没认出「金额」列：招待记录至少要有一列金额"
                           "（别名：招待费、费用金额、消费金额、总金额）")
    if "guests" not in cols:
        raise hk.UserError(f"「{name}」里没认出「客人数」列：没有客人数就算不了人均和陪同比例"
                           "（别名：客户人数、来客人数、人数）")
    return f, name, rows, hrow, cols


def parse_ratio(v):
    if v is None:
        return None
    s = str(v).strip().replace("：", ":")
    if ":" in s:
        a, _, b = s.partition(":")
        x, y = to_dec(a), to_dec(b)
        if x is None or y is None or y == 0:
            raise hk.UserError(f"陪同比例「{v}」看不懂：写 1:1、1:2 或 0.5")
        return q4(x / y)
    x = to_dec(s)
    if x is None or x < 0:
        raise hk.UserError(f"陪同比例「{v}」看不懂：写 1:1、1:2 或 0.5")
    return q4(x)


def parse_pct_arg(v, default):
    if v is None:
        return default
    x = to_dec(v)
    if x is None or x < 0:
        raise hk.UserError(f"「{v}」不是有效百分比：写 30 表示 30%，也可以写 0.3")
    if x <= 1:
        x = x * 100
    return q(x)


def cmd_ledger(a):
    f, sheet, rows, hrow, cols = load_ledger(a)
    recs = parse_rows(rows, hrow, cols)
    if not recs:
        raise hk.UserError(f"「{sheet}」里只有表头，没有招待记录；先跑 sample 看看表该怎么填")
    per_capita = to_dec(a.per_capita) if a.per_capita is not None else PER_CAPITA
    if per_capita is None or per_capita < 0:
        raise hk.UserError(f"人均上限「{a.per_capita}」不是有效金额")
    cfg = {
        "per_capita": q(per_capita),
        "escort_ratio": parse_ratio(a.escort_ratio) if a.escort_ratio is not None else ESCORT_RATIO,
        "liquor_pct": parse_pct_arg(a.liquor_pct, LIQUOR_PCT),
    }
    res = analyze(recs, cfg)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    meta = {
        "note": (f"数据来源：{f.name}（工作表「{sheet}」）。人均上限 {money(cfg['per_capita'])} 元、"
                 f"陪同上限 {pct(cfg['escort_ratio'])}、酒水上限 {num(cfg['liquor_pct'])}%；"
                 "超标只提示，不改金额。"),
    }
    p1 = hk.new_path(out_dir / "招待台账.xlsx")
    p2 = hk.new_path(out_dir / "汇总分析.xlsx")
    p3 = hk.new_path(out_dir / "超标与异常.xlsx")
    build_ledger_xlsx(p1, res, meta)
    build_summary_xlsx(p2, res, meta)
    build_issues_xlsx(p3, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ENT_NAME[r] for r in ENT_ORDER if r in cols))
    print_summary(res)
    print("\n已生成：")
    print(f"  {p1}")
    print("    明细（逐条人均、陪同比例、酒水占比，数据要改的标红、超标的标黄）+ 口径说明")
    print(f"  {p2}")
    print("    总览、按部门、按客户、按月")
    print(f"  {p3}")
    print("    超标明细、异常清单（每条写清第几行、怎么改）、小结")
    print("\n改过表之后重新跑一次，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "招待记录.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "招待记录.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "招待记录"
    ws["A1"] = "业务招待记录（示例，公司、客户、金额都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = ("一行一次招待。金额、酒水金额写数字；客人数、陪同人数写整数。"
                "第 24–30 行是故意留的问题记录，跑一遍看能不能被抓出来。")
    ws.merge_cells("A2:K2")
    head = ["日期", "申请人", "部门", "客户", "事由", "客人数", "陪同人数",
            "金额", "酒水金额", "发票号", "地点"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    data = [
        ("2026-09-03", "张伟", "销售部", "华东机电", "项目洽谈", 4, 2, 1680, 300, "FP-0903-01", "江南春饭店"),
        ("2026-09-08", "李娜", "市场部", "恒信物流", "年度框架沟通", 3, 3, 2100, 600, "FP-0908-01", "海港酒楼"),
        ("2026-09-12", "王强", "采购部", "蓝海科技", "供应商考察接待", 2, 2, 960, 260, "FP-0912-01", "蓝湾咖啡"),
        ("2026-09-18", "赵敏", "行政部", "瑞达建材", "来访接待", 5, 1, 1500, 0, "FP-0918-01", "公司食堂"),
        ("2026-09-25", "陈涛", "销售部", "新程电子", "签约庆功", 4, 2, 2860, 1080, "FP-0925-01", "金鼎酒店"),
        ("2026-09-29", "张伟", "销售部", "华东机电", "中秋拜访", 3, 2, 1200, 260, "FP-0929-01", "江南春饭店"),
        ("2026-09-30", "李娜", "市场部", "恒信物流", "合同签订接待", 4, 2, 1320, 380, "FP-0930-01", "海港酒楼"),
        ("2026-10-09", "刘洋", "市场部", "中远重工", "展会接待", 6, 6, 3600, 900, "FP-1009-01", "国际会展中心"),
        ("2026-10-09", "刘洋", "市场部", "中远重工", "晚间续摊", 3, 2, 1200, 300, "FP-1009-02", "会展中心西餐厅"),
        ("2026-10-14", "周敏", "采购部", "康泰医疗", "招标前沟通", 2, 1, 780, 0, "FP-1014-01", "商务楼茶室"),
        ("2026-10-16", "张伟", "销售部", "华东机电", "二次拜访", 3, 1, 1100, 320, "FP-1016-01", "江南春饭店"),
        ("2026-10-20", "李娜", "市场部", "恒信物流", "季度沟通", 4, 6, 2400, 500, "FP-1020-01", "海港酒楼"),
        ("2026-10-23", "王强", "采购部", "蓝海科技", "技术交流", 5, 2, 1750, 0, "FP-1023-01", "公司食堂"),
        ("2026-10-28", "赵敏", "行政部", "瑞达建材", "合同洽谈", 2, 2, 900, 0, "FP-1028-01", "蓝湾咖啡"),
        ("2026-10-30", "周敏", "采购部", "康泰医疗", "考察接待", 2, 1, 690, 140, "FP-1030-01", "商务楼茶室"),
        ("2026-11-04", "陈涛", "销售部", "新程电子", "年度合作洽谈", 4, 2, 2000, 700, "FP-1104-01", "金鼎酒店"),
        ("2026-11-06", "刘洋", "市场部", "中远重工", "项目对接", 3, 1, 840, 0, "FP-1106-01", "商务楼茶室"),
        ("2026-11-10", "周敏", "采购部", "康泰医疗", "验收接待", 2, 1, 660, 180, "FP-1110-01", "康泰附近餐厅"),
        ("2026-11-13", "张伟", "销售部", "华东机电", "年终回访", 4, 2, 1800, 540, "FP-1113-01", "江南春饭店"),
        ("2026-11-17", "李娜", "市场部", "恒信物流", "商务宴请", 6, 6, 3300, 1100, "FP-1117-01", "海港酒楼"),
        ("2026-11-20", "王强", "采购部", "蓝海科技", "年终答谢", 3, 2, 1350, 420, "FP-1120-01", "蓝湾咖啡"),
        ("2026-11-24", "赵敏", "行政部", "瑞达建材", "来访接待", 5, 2, 1400, 0, "FP-1124-01", "公司食堂"),
        ("2026-11-26", "陈涛", "销售部", "新程电子", "项目启动会", 8, 3, 2640, 0, "FP-1126-01", "金鼎酒店"),
        ("2026-11-25", "王强", "采购部", "蓝海科技", "供应商走访接待", 3, 0, -900, 0, "FP-1125-01", "蓝湾咖啡"),
        ("2026-11-27", "李娜", "市场部", "恒信物流", "续约谈话", 2, 1, 880, 0, "FP-1104-01", "蓝湾咖啡"),
        ("2026-11-28", "王强", "采购部", "蓝海科技", "临时接待", 0, 2, 600, 0, "FP-1128-01", "公司食堂"),
        ("2026-11-28", "赵敏", "行政部", "瑞达建材", "客户答谢", 3, 1, 0, 0, "FP-1128-02", "公司食堂"),
        ("2026-11-29", "陈涛", "销售部", "新程电子", "业务洽谈", 2, 1, 800, 950, "FP-1129-01", "金鼎酒店"),
        ("", "刘洋", "市场部", "中远重工", "会议接待", 3, 1, 900, 0, "FP-1130-01", "商务楼茶室"),
        ("2026-11-30", "周敏", "采购部", "康泰医疗", "验收沟通", 3, 1, 1020, 200, "FP-1130-02", "康泰附近餐厅"),
    ]
    for i, r in enumerate(data, 5):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 1 and v:
                c.number_format = "yyyy-mm-dd"
            if j in (8, 9):
                c.number_format = "#,##0.00"
    for j, w in enumerate([12, 9, 9, 14, 18, 8, 9, 11, 11, 14, 16], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("问题说明")
    ws2["A1"] = "这 30 条里故意留了这些情形，用来试检查"
    ws2["A1"].font = Font(bold=True, size=12)
    notes = [
        ("第 1 条", "人均 280 元，未超 300；陪同 2:4，酒水 17.9%——正常样例"),
        ("第 2 条", "人均 350 元，超 300 上限"),
        ("第 5 条", "人均 476.67 元、酒水 37.8%，两项都超"),
        ("第 8 条", "人均正好 300 元、陪同 6:6 正好 100%、酒水 25%，三条都在线上，不算超标"),
        ("第 9 条", "与第 8 行同一客户同一天，报「同一客户同日多次」"),
        ("第 12 条", "陪同 6 人超过客户 4 人（150%）"),
        ("第 16 条", "人均 333.33 元、酒水 35%，两项都超"),
        ("第 19 条", "人均正好 300 元、酒水正好 30%，都在线上，不算超标"),
        ("第 20 条", "酒水 33.3%，超 30%"),
        ("第 21 条", "酒水 31.1%，超 30%"),
        ("第 24 条", "金额是负数，不计入合计"),
        ("第 25 条", "发票号 FP-1104-01 与第 16 行重复"),
        ("第 26 条", "客人数是 0"),
        ("第 27 条", "金额是 0"),
        ("第 28 条", "酒水 950 元大于金额 800 元"),
        ("第 29 条", "日期空着"),
    ]
    ws2.append([])
    ws2.append(["第几条（按记录顺序）", "是什么"])
    ws2.cell(3, 1).font = Font(bold=True)
    ws2.cell(3, 2).font = Font(bold=True)
    for i, (k, v) in enumerate(notes, 4):
        ws2.cell(i, 1, k)
        ws2.cell(i, 2, v)
    ws2.column_dimensions["A"].width = 12
    ws2.column_dimensions["B"].width = 78

    wb.save(str(out))
    print(f"已存：{out}（两张表：招待记录 30 条、问题说明）")
    print("手算对照：第 1 行人均 1680 ÷ 6 = 280 元，未超 300；第 8 行人均 3600 ÷ 12 = 300 元，不超；"
          "第 12 行陪同 6 人 > 客户 4 人；第 16 行酒水 700 ÷ 2000 = 35%。")
    print("跑完 ledger 应该看到：计入合计 28 条、金额 42,230.00 元、酒水 9,130.00 元（21.6%）、"
          "总人次 157、平均人均 268.98 元。")
    print("\n接着跑：ledger 招待记录.xlsx　　check（内置例子自检）")
    return 0


def cmd_check(a):
    print("内置例子自检（业务招待台账）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def R(d, dept, client, guests, escort, amount, liquor, invoice="", applicant="张伟",
          reason="业务洽谈"):
        return {"row": 0, "date": parse_date(d), "dept": dept, "client": client,
                "applicant": applicant, "reason": reason,
                "guests": guests, "escort": escort,
                "amount": q(Decimal(str(amount))) if amount is not None else None,
                "liquor": q(Decimal(str(liquor))) if liquor is not None else None,
                "invoice": invoice, "place": "", "note": "",
                "raw_date": d or "", "raw_guests": str(guests) if guests is not None else "",
                "raw_escort": str(escort) if escort is not None else "",
                "raw_amount": str(amount) if amount is not None else "",
                "raw_liquor": str(liquor) if liquor is not None else ""}

    print("\n例子 1：4 客 2 陪、金额 1680、酒水 300")
    r = analyze([R("2026-09-03", "销售部", "华东机电", 4, 2, 1680, 300, "FP-01")])
    e = r["rows"][0]
    ok(e["heads"] == 6, f"总人数 = 4 + 2 = {e['heads']}")
    ok(e["per_capita"] == Decimal("280.00"),
       f"人均 = 1680 ÷ 6 = {money(e['per_capita'])} 元（应 280.00，未超 300）")
    ok(e["over"] == [], f"未超标：{e['over'] or '无'}")
    ok(e["escort_ratio"] == Decimal("0.5000"),
       f"陪同比例 = 2 ÷ 4 = {pct(e['escort_ratio'])}")
    ok(e["liquor_ratio"] == Decimal("0.1786"),
       f"酒水占比 = 300 ÷ 1680 = {pct(e['liquor_ratio'])}")

    print("\n例子 2：陪同 6 人 > 客户 4 人（1:1 上限）")
    r = analyze([R("2026-10-20", "市场部", "恒信物流", 4, 6, 2400, 500, "FP-02")])
    e = r["rows"][0]
    ok("陪同" in e["over"] and e["per_capita"] == Decimal("240.00"),
       f"陪同 {e['escort']} 人超过客户 {e['guests']} 人：人均 {money(e['per_capita'])} 元不超，"
       f"陪同比例 {pct(e['escort_ratio'])} 报超标")
    ok(any("陪同比例" in p["what"] for p in r["problems"]), "异常清单里有陪同超标这一条")

    print("\n例子 3：酒水 700 ÷ 2000 = 35%，超 30%")
    r = analyze([R("2026-11-04", "销售部", "新程电子", 4, 2, 2000, 700, "FP-03")])
    e = r["rows"][0]
    ok(e["liquor_ratio"] == Decimal("0.3500"), f"酒水占比 {pct(e['liquor_ratio'])}")
    ok("酒水" in e["over"] and "人均" in e["over"],
       f"人均 {money(e['per_capita'])} 元、酒水 {pct(e['liquor_ratio'])} 两项都超")

    print("\n例子 4：边界——人均正好 300、陪同正好 6:6、酒水正好 30%，都不算超")
    r = analyze([R("2026-10-09", "市场部", "中远重工", 6, 6, 3600, 1080, "FP-04")])
    e = r["rows"][0]
    ok(e["per_capita"] == Decimal("300.00") and e["over"] == [],
       f"人均 {money(e['per_capita'])}、陪同 {pct(e['escort_ratio'])}、酒水 {pct(e['liquor_ratio'])}："
       "严格大于才超标，这三项都不报")

    print("\n例子 5：参数可改——人均上限提到 500 就不再报")
    r = analyze([R("2026-09-25", "销售部", "新程电子", 4, 2, 2860, 1080, "FP-05")],
                {"per_capita": Decimal("500")})
    ok("人均" not in r["rows"][0]["over"], "人均 476.67 元，上限 500 时不超标")
    r2 = analyze([R("2026-09-25", "销售部", "新程电子", 4, 2, 2860, 1080, "FP-05")],
                 {"liquor_pct": Decimal("40")})
    ok("酒水" not in r2["rows"][0]["over"], "酒水 37.8%，上限 40% 时不超标")

    print("\n例子 6：客人数 0、金额 0、酒水大于金额、日期为空 → ✘")
    r = analyze([
        R("2026-11-28", "采购部", "蓝海科技", 0, 2, 600, 0, "FP-06"),
        R("2026-11-28", "行政部", "瑞达建材", 3, 1, 0, 0, "FP-07"),
        R("2026-11-29", "销售部", "新程电子", 2, 1, 800, 950, "FP-08"),
        R("", "市场部", "中远重工", 3, 1, 900, 0, "FP-09"),
    ])
    whats = " ".join(p["what"] for p in r["problems"])
    ok("客人数是 0" in whats, "客人数为 0 → 报 ✘")
    ok("不是正数" in whats, "金额为 0 → 报 ✘")
    ok("大于总金额" in whats, "酒水 950 > 金额 800 → 报 ✘")
    ok("日期为空" in whats, "日期空着 → 报 ✘")
    ok(r["n_valid"] == 3, f"4 条里只有 3 条金额大于 0（600、800、900）计入合计，金额为 0 的那条不算"
       f"（实际 {r['n_valid']} 条，合计 {money(r['total'])} 元）")

    print("\n例子 7：发票号重复、同一客户同日多次")
    r = analyze([
        R("2026-11-04", "销售部", "新程电子", 4, 2, 2000, 700, "FP-1005"),
        R("2026-11-27", "市场部", "恒信物流", 2, 1, 880, 0, "FP-1005"),
        R("2026-10-09", "市场部", "中远重工", 6, 6, 3600, 900, "FP-11"),
        R("2026-10-09", "市场部", "中远重工", 3, 2, 1200, 300, "FP-12"),
    ])
    whats = " ".join(p["what"] for p in r["problems"])
    ok("出现 2 次" in whats, "同一发票号出现两次 → 报 ⚠")
    ok("同一天招待 2 次" in whats, "同一客户同日两次 → 报 ⚠")

    print("\n例子 8：按部门、按客户、按月汇总")
    r = analyze([
        R("2026-09-03", "销售部", "华东机电", 4, 2, 1680, 300, "FP-21"),
        R("2026-09-25", "销售部", "新程电子", 4, 2, 2860, 1080, "FP-22"),
        R("2026-10-09", "市场部", "中远重工", 6, 6, 3600, 900, "FP-23"),
    ])
    ok(r["by_dept"]["销售部"]["amt"] == Decimal("4540.00") and r["by_dept"]["销售部"]["n"] == 2,
       "销售部：2 次、1680 + 2860 = 4,540.00 元")
    ok(r["by_month"]["2026-09"]["amt"] == Decimal("4540.00"),
       "2026-09：4,540.00 元")
    ok(r["by_client"]["中远重工"]["heads"] == 12, "中远重工：6 客 + 6 陪 = 12 人次")
    ok(r["total"] == Decimal("8140.00") and r["heads"] == 6 + 6 + 12,
       f"合计 {money(r['total'])} 元、{r['heads']} 人次、平均人均 {money(r['per_capita'])} 元")

    print("\n例子 9：金额精度（Decimal，四舍五入到分）")
    r = analyze([R("2026-09-01", "销售部", "A 客户", 1, 0, 100.10, 0, "FP-31"),
                 R("2026-09-02", "销售部", "B 客户", 1, 0, 100.20, 0, "FP-32")])
    ok(r["total"] == Decimal("200.30"), "100.10 + 100.20 = 200.30（不会出现 200.29999）")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：人均、陪同比例、酒水占比、三条上限和边界、参数可改、五类数据错误、"
          "发票重复、同日多次、部门客户月份汇总、金额精度都对。")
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
    print("只用 openpyxl 和标准库（decimal 做金额），不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="entertain_ledger.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("ledger", help="出招待台账：招待台账.xlsx、汇总分析.xlsx、超标与异常.xlsx")
    c.add_argument("file", help="招待记录文件（xlsx/csv）")
    c.add_argument("--sheet", help="记录在 Excel 的第几张表")
    c.add_argument("--per-capita", help=f"人均上限（元），默认 {PER_CAPITA}")
    c.add_argument("--escort-ratio", help="陪同比例上限，写 1:1 或 1，默认 1:1")
    c.add_argument("--liquor-pct", help=f"酒水占比上限（%），默认 {LIQUOR_PCT}，也可写 0.3")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    s.add_parser("check", help="内置小例子自检：人均、陪同、酒水、超标、数据检查算得对不对")

    c = s.add_parser("sample", help="造示例：招待记录 30 条（含各类异常）+ 问题说明")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
