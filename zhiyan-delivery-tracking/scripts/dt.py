"""订单交期跟踪：读订单表（订单号、客户、产品、数量、下单日、承诺交期、预计完工日、实际发货日、
状态）和可选的工单进度表（订单号、工序、完成比例），算剩余天数、交期判定（已延期、7 天内到期、
30 天内到期、正常、已发货）、是否准时；按客户和产品算准时率和平均延期，按「延期天数 × 金额（或数量）」
排风险优先级；出交期跟踪 Excel 和到期提醒日历。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import hashlib
import re
import sys
import unicodedata
from datetime import date, datetime, time, timedelta
from pathlib import Path

import hk_route as hk

DISCLAIM = ("交期跟踪只按表里的日期和进度算：承诺交期、预计完工日由业务和维护人填，延迟原因以生产记录为准；"
            "日历提醒只是提示，客户交期变更要重新跑一次。")

SOON_DAYS = 7         # 7 天内到期
MID_DAYS = 30         # 30 天内到期
REMIND_DAYS = (7, 1)  # 日历提醒：到期前 7 天、1 天
LAG_ALERT = 0.20      # 进度落后：时间过了多少、完成比例落后多少


ALIASES = {
    "no": ("订单号", "订单编号", "订单单号", "po号", "采购订单号", "销售订单号", "单号", "订单"),
    "cust": ("客户", "客户名称", "客户简称", "客户名", "买方", "订货单位"),
    "prod": ("产品", "产品名称", "品名", "产品型号", "型号", "物料", "物料名称", "货物名称"),
    "qty": ("数量", "订单数量", "订购数量", "台数", "件数", "套数"),
    "price": ("单价", "含税单价", "销售单价", "合同单价"),
    "amount": ("金额", "订单金额", "含税金额", "合同金额", "总额", "价税合计"),
    "order": ("下单日", "下单日期", "订单日期", "签订日", "接单日", "接单日期", "下单时间"),
    "promise": ("承诺交期", "承诺交货日", "承诺交货日期", "合同交期", "交货日期", "交付日期",
                "要求交期", "发货期限", "交期"),
    "eta": ("预计完工日", "预计完工日期", "预计完成日", "预计完成日期", "计划完工日", "预计交期",
            "预计发货日", "完工日期", "预计入库日"),
    "ship": ("实际发货日", "实际发货日期", "发货日", "发货日期", "实际发货", "出库日期", "实际出货日"),
    "status": ("状态", "订单状态", "执行状态", "进度状态", "生产状态"),
    "owner": ("业务员", "销售", "负责人", "客户经理", "跟单员"),
    "note": ("备注", "说明", "备注说明"),
}

PROG_ALIASES = {
    "no": ("订单号", "订单编号", "单号", "工单号", "生产单号"),
    "step": ("工序", "工序名称", "流程", "环节", "工艺", "车间"),
    "pct": ("完成比例", "完成率", "完成进度", "进度", "百分比", "完工比例", "已完比例"),
    "qty": ("数量", "计划数量", "完工数量"),
}

ROLE_ORDER = ["no", "cust", "prod", "qty", "price", "amount", "order", "promise", "eta",
              "ship", "status", "owner", "note"]

ROLE_NAME = {
    "no": "订单号", "cust": "客户", "prod": "产品", "qty": "数量", "price": "单价",
    "amount": "金额", "order": "下单日", "promise": "承诺交期", "eta": "预计完工日",
    "ship": "实际发货日", "status": "状态", "owner": "业务员", "note": "备注",
}

DATE_FIELDS = {"order": "下单日", "promise": "承诺交期", "eta": "预计完工日", "ship": "实际发货日"}

ST_PENDING = ("待生产", "未投产", "未开始", "待排产", "计划中", "未开工", "待下单", "待安排")
ST_INPROG = ("生产中", "在制", "加工中", "进行中", "投产", "备料中", "已投产", "加工")
ST_READY = ("待发货", "已完工待发货", "待出库", "完工待发", "已完工", "待发运")
ST_SHIPPED = ("已发货", "已出库", "已发运", "发货", "已出运", "在途")
ST_DONE = ("已完成", "完成", "已收货", "已签收", "结案", "已交付", "已完结", "已开票")
ST_CANCEL = ("已取消", "取消", "作废", "已撤销", "关闭", "已关闭")
ST_HOLD = ("暂停", "挂起", "待定", "延期", "暂缓")

ST_LABEL = {"pending": "待生产", "inprog": "生产中", "ready": "待发货", "shipped": "已发货",
            "done": "已完成", "cancel": "已取消", "hold": "暂停", "": "未填"}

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


def score_order(cols):
    return len(cols) + (4 if "no" in cols else 0) + (4 if "promise" in cols else 0) \
        + (2 if "order" in cols else 0) + (1 if "cust" in cols else 0)


def score_prog(cols):
    return (4 if "no" in cols else 0) + (4 if "pct" in cols else 0) + (2 if "step" in cols else 0) \
        + len(cols)


def find_header(rows, kind="order"):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, ALIASES if kind == "order" else PROG_ALIASES,
                              ROLE_ORDER if kind == "order" else ["no", "step", "pct", "qty"])
        sc = score_order(cols) if kind == "order" else score_prog(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def open_book(f, sheet=None):
    """一次读进所有工作表，订单表和工单进度表可能就在同一个文件里"""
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
    s = s.replace("元", "").replace("台", "").replace("件", "").replace("套", "")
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


def status_kind(s):
    t = norm(s)
    if not t:
        return ""
    for k, al in (("cancel", ST_CANCEL), ("done", ST_DONE), ("shipped", ST_SHIPPED),
                  ("ready", ST_READY), ("inprog", ST_INPROG), ("pending", ST_PENDING),
                  ("hold", ST_HOLD)):
        if t in al:
            return k
    return "?"


# ---------- 解析 ----------

def parse_orders(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        no = str(g("no") or "").strip()
        if no in ("合计", "小计", "总计") or no.startswith("合计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        rec = {"row": i + 1, "bad": []}
        rec["no"] = no
        rec["cust"] = str(g("cust") or "").strip()
        rec["prod"] = str(g("prod") or "").strip()
        rec["owner"] = str(g("owner") or "").strip()
        rec["note"] = str(g("note") or "").strip()
        rec["status_raw"] = str(g("status") or "").strip()
        rec["kind"] = status_kind(rec["status_raw"])
        for role, label in DATE_FIELDS.items():
            v = g(role)
            rec[role] = parse_date(v)
            raw = str(v if v is not None else "").strip()
            if raw and rec[role] is None:
                rec["bad"].append((role, raw))
        rec["qty"] = to_num(g("qty"))
        rec["price"] = to_num(g("price"))
        amt = to_num(g("amount"))
        if amt is None and rec["qty"] is not None and rec["price"] is not None:
            amt = rec["qty"] * rec["price"]
        rec["amount"] = amt
        out.append(rec)
    return out


def parse_progress(rows, hrow, cols):
    out = {}
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        no = str(g("no") or "").strip()
        if not no or no in ("合计", "小计", "总计"):
            continue
        pct = to_num(g("pct"))
        if pct is None:
            continue
        if pct > 1.5:
            pct = pct / 100.0
        pct = min(max(pct, 0.0), 1.0)
        step = str(g("step") or "").strip()
        out.setdefault(no, []).append((step, pct))
    return out


# ---------- 计算 ----------

def track_state(d, today):
    if d["kind"] == "cancel":
        return "已取消"
    if d["ship"] is not None:
        return "已发货"
    if d["promise"] is None:
        return "没填交期"
    left = (d["promise"] - today).days
    if left < 0:
        return "已延期"
    if left <= SOON_DAYS:
        return "7 天内到期"
    if left <= MID_DAYS:
        return "30 天内到期"
    return "正常"


def enrich(rec, today, prog):
    d = dict(rec)
    promise, ship, eta, od = rec["promise"], rec["ship"], rec["eta"], rec["order"]
    d["canceled"] = rec["kind"] == "cancel"
    d["left"] = (promise - today).days if promise else None
    d["state"] = track_state(d, today)

    if promise and ship:
        d["delay"] = (ship - promise).days
        d["ontime"] = "准时" if d["delay"] <= 0 else f"延期 {d['delay']} 天"
    else:
        d["delay"] = None
        d["ontime"] = "" if d["canceled"] else "未发货"

    # 已经发了货的，预计完工日就没意义了：只看实际发货
    if promise and eta and ship is None:
        d["proj_late"] = (eta - promise).days
    else:
        d["proj_late"] = None
    if promise and ship is None and today > promise:
        d["overdue_days"] = (today - promise).days
    else:
        d["overdue_days"] = 0

    if ship is not None:
        risk_days = max(d["delay"] or 0, 0)
    else:
        risk_days = max(d["proj_late"] or 0, d["overdue_days"] or 0, 0)
    base = rec["amount"] if rec["amount"] is not None else rec["qty"]
    d["risk_base"] = "金额" if rec["amount"] is not None else ("数量" if rec["qty"] is not None else "")
    d["risk_days"] = risk_days
    d["risk"] = (risk_days * base) if (base is not None and not d["canceled"]) else 0.0

    steps = prog.get(rec["no"]) if prog else None
    if steps:
        d["prog_n"] = len(steps)
        d["prog"] = sum(p for _, p in steps) / len(steps)
        d["prog_last"] = steps[-1][0]
        if od and promise and promise > od:
            span = (promise - od).days
            d["time_prog"] = min(max((today - od).days / span, 0.0), 1.0)
        else:
            d["time_prog"] = None
        if d["canceled"]:
            d["prog_flag"] = ""
        elif d["ship"] is not None:
            d["prog_flag"] = "已发货"
        elif d["prog"] >= 0.999:
            d["prog_flag"] = "已完工待发货"
        elif promise and today > promise:
            d["prog_flag"] = "已逾期未完工"
        elif d["time_prog"] is not None and d["time_prog"] - d["prog"] > LAG_ALERT:
            d["prog_flag"] = f"进度落后（时间 {d['time_prog'] * 100:.0f}%，完成 {d['prog'] * 100:.0f}%）"
        else:
            d["prog_flag"] = "进度正常"
    else:
        d["prog_n"] = None
        d["prog"] = None
        d["prog_last"] = ""
        d["time_prog"] = None
        d["prog_flag"] = ""

    flags = []
    if d["canceled"]:
        flags.append("已取消")
    if d["state"] == "已延期":
        flags.append(f"逾期 {d['overdue_days']} 天未发货")
    if d["ontime"].startswith("延期"):
        flags.append(d["ontime"])
    if d["proj_late"] and d["proj_late"] > 0 and not d["canceled"] and d["ship"] is None:
        flags.append(f"预计延期 {d['proj_late']} 天")
    if d["prog_flag"].startswith(("进度落后", "已逾期未完工")):
        flags.append(d["prog_flag"])
    d["flags"] = flags
    return d


def rank_risk(items):
    live = [d for d in items if d["risk"] and d["risk"] > 0]
    live.sort(key=lambda x: (-x["risk"], x["left"] if x["left"] is not None else 9999))
    for i, d in enumerate(live, 1):
        d["prio"] = i
    for d in items:
        d.setdefault("prio", 0)
    return live


def validate(items, cols, today):
    prob = []

    def add(lv, d, what, fix):
        prob.append((lv, d["no"] or "（没写订单号）", d["row"], what, fix))

    seen = {}
    for d in items:
        if d["no"]:
            seen.setdefault(d["no"], []).append(d)

    for d in items:
        for role, raw in d["bad"]:
            add("✘", d, f"「{DATE_FIELDS[role]}」认不出日期：{raw}",
                "改成 2026-12-10 这样（或 Excel 日期格式、2026年12月10日、20261210）；"
                "确实没有的留空，别写「无」「待定」「TBD」")
        if not d["no"]:
            add("✘", d, "缺订单号", "每一行都要有订单号：按订单号跟进度、出提醒都靠它")
        elif len(seen.get(d["no"], [])) > 1:
            rows = "、".join(str(x["row"]) for x in seen[d["no"]])
            add("✘", d, f"订单号「{d['no']}」重复（第 {rows} 行）",
                "一个订单一行：拆单的用 -1、-2 后缀；确实是同一单的，合并成一行再跑")
        if not d["cust"]:
            add("⚠", d, "缺客户", "补上客户名称：按客户算准时率要用")
        if not d["prod"]:
            add("⚠", d, "缺产品", "补上产品名称：按产品算准时率要用")
        if not d["promise"] and not any(b[0] == "promise" for b in d["bad"]):
            add("✘", d, "缺承诺交期", "补上承诺交期：剩余天数、延期和提醒全靠它")
        if d["order"] is None and not any(b[0] == "order" for b in d["bad"]):
            add("⚠", d, "缺下单日", "补上下单日：算生产周期和进度是否落后要用")
        if d["promise"] and d["order"] and d["promise"] < d["order"]:
            add("✘", d, f"承诺交期 {fmt_d(d['promise'])} 早于下单日 {fmt_d(d['order'])}",
                "日期倒挂了：多半是年份写错；改对之后剩余天数和延期才算得准")
        if d["ship"] and d["order"] and d["ship"] < d["order"]:
            add("✘", d, f"实际发货日 {fmt_d(d['ship'])} 早于下单日 {fmt_d(d['order'])}",
                "发货不可能早于下单：确认是不是写成了别的日期")
        if d["eta"] and d["order"] and d["eta"] < d["order"]:
            add("⚠", d, f"预计完工日 {fmt_d(d['eta'])} 早于下单日 {fmt_d(d['order'])}",
                "预计完工日要晚于下单日；已经完工的，把这列改成实际完工日或清空")
        if d["kind"] == "?":
            add("✘", d, f"状态写的是「{d['status_raw']}」，认不出",
                "状态只能写：待生产、生产中、待发货、已发货、已完成、已取消（暂停/挂起也认）；"
                "「做完了」这种写法认不出")
        if d["kind"] in ("shipped", "done") and d["ship"] is None:
            add("✘", d, f"状态是「{d['status_raw'] or ST_LABEL[d['kind']]}」，但没有实际发货日",
                "补上实际发货日，或者把状态改回「待发货」；准时率按实际发货日算")
        if d["kind"] in ("pending", "inprog", "ready", "hold") and d["ship"] is not None:
            add("✘", d, f"状态是「{d['status_raw']}」，但已经填了实际发货日 {fmt_d(d['ship'])}",
                "改状态为「已发货」，或者把发货日清空——两者矛盾时准时率会算错")
        if d["kind"] == "cancel" and d["ship"] is not None:
            add("⚠", d, f"状态是「{d['status_raw'] or '已取消'}」，却填了实际发货日 {fmt_d(d['ship'])}",
                "确认是发货后取消还是取消后误填；取消的订单不参与准时率")
        if not d["status_raw"]:
            add("⚠", d, "状态空着，按日期推", "补上状态：待生产 / 生产中 / 待发货 / 已发货 / 已完成 / 已取消")
        if d["qty"] is None:
            add("⚠", d, "数量没填或不是数字", "补上数量（只写数字，别写「10 台」）；风险排序按数量算权重")
        elif d["qty"] <= 0:
            add("⚠", d, f"数量是 {d['qty']:g}，不是正数", "核对数量：0 或负数的订单不能用来排风险")
        if d["promise"] and d["state"] == "已延期":
            add("⚠", d, f"已经过了承诺交期 {d['overdue_days']} 天还没发货",
                "今天定：能不能发、什么时候发；跟客户重新确认交期，别等客户来问")
        if d["proj_late"] is not None and d["proj_late"] > 0 and d["ship"] is None and not d["canceled"]:
            add("·", d, f"预计完工 {fmt_d(d['eta'])} 比承诺交期晚 {d['proj_late']} 天",
                "提前跟客户报延期，或者调产线把完工日拉回来")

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


# ---------- Excel ----------

def track_xlsx(out, items, today, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    grey = PatternFill("solid", fgColor="EDEDED")

    act = [d for d in items if not d["canceled"]]
    shipped = [d for d in act if d["ship"] is not None]
    ontime = [d for d in shipped if (d["delay"] or 0) <= 0]
    late_ship = [d for d in shipped if (d["delay"] or 0) > 0]
    states = {s: sum(1 for d in act if d["state"] == s) for s in
              ("已延期", "7 天内到期", "30 天内到期", "正常", "已发货")}
    qty_sum = sum(d["qty"] or 0 for d in act)
    amt_sum = sum(d["amount"] or 0 for d in act)
    ontime_rate = (len(ontime) / len(shipped)) if shipped else None
    avg_late = (sum(d["delay"] for d in late_ship) / len(late_ship)) if late_ship else 0
    max_late = max([d["delay"] or 0 for d in act], default=0)

    def stat(rows):
        s = [d for d in rows if not d["canceled"]]
        sh = [d for d in s if d["ship"] is not None]
        ot = [d for d in sh if (d["delay"] or 0) <= 0]
        lt = [d for d in sh if (d["delay"] or 0) > 0]
        return {
            "n": len(s), "qty": sum(d["qty"] or 0 for d in s),
            "amt": sum(d["amount"] or 0 for d in s),
            "ship": len(sh), "ontime": len(ot), "late": len(lt),
            "rate": (len(ot) / len(sh)) if sh else None,
            "avg_late": (sum(d["delay"] for d in lt) / len(lt)) if lt else None,
            "max_late": max([d["delay"] or 0 for d in s], default=0),
            "wip": sum(1 for d in s if d["ship"] is None),
            "overdue": sum(1 for d in s if d["state"] == "已延期"),
            "proj": sum(1 for d in s if (d["proj_late"] or 0) > 0 and d["ship"] is None),
            "risk_n": sum(1 for d in s if (d["risk"] or 0) > 0),
            "risk": sum(d["risk"] or 0 for d in s),
        }

    wb = Workbook()
    ws = wb.active
    ws.title = "明细"
    ws["A1"] = f"订单交期跟踪（基准日 {today.isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"共 {len(items)} 个订单（已取消 {sum(1 for d in items if d['canceled'])} 个）："
        f"客户 {len({d['cust'] for d in act if d['cust']})} 个、产品 {len({d['prod'] for d in act if d['prod']})} 个，"
        f"数量合计 {qty_sum:,.0f}、金额合计 {money(amt_sum)}",
        f"判定：已延期 {states['已延期']}、7 天内到期 {states['7 天内到期']}、"
        f"30 天内到期 {states['30 天内到期']}、正常 {states['正常']}、已发货 {states['已发货']}",
        f"准时率 {ontime_rate * 100:.0f}%（已发货 {len(shipped)} 单里准时 {len(ontime)} 单）；"
        f"延期单平均延期 {avg_late:.1f} 天，最长 {max_late} 天" if shipped else "还没有发货的订单，准时率算不出来",
        f"在途（未发货）{sum(1 for d in act if d['ship'] is None)} 单，"
        f"其中已过承诺交期 {states['已延期']} 单、预计会延期 {sum(1 for d in act if (d['proj_late'] or 0) > 0 and d['ship'] is None)} 单",
    ]
    if meta:
        lines += list(meta)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["序号", "订单号", "客户", "产品", "数量", "金额", "下单日", "承诺交期", "预计完工日",
            "实际发货日", "订单状态", "交期判定", "剩余天数", "是否准时", "延期天数", "预计延期",
            "风险分", "优先级", "工单进度", "进度判断", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 4)
    for j, w in enumerate([5, 13, 12, 22, 8, 11, 11, 11, 11, 11, 9, 11, 8, 9, 8, 8, 10, 7, 9, 20, 24], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    rows = sorted(items, key=lambda d: (d["canceled"], d["promise"] or date(2100, 1, 1)))
    for r, d in enumerate(rows, hrow + 1):
        vals = [r - hrow, d["no"], d["cust"], d["prod"], d["qty"], d["amount"], d["order"],
                d["promise"], d["eta"], d["ship"], d["status_raw"] or ST_LABEL[d["kind"]],
                d["state"], d["left"], d["ontime"], d["delay"], d["proj_late"],
                d["risk"] if d["risk"] else None, d["prio"] or None,
                f"{d['prog'] * 100:.0f}%" if d["prog"] is not None else "",
                d["prog_flag"], "；".join(d["flags"])]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (7, 8, 9, 10):
                c.number_format = "yyyy-mm-dd"
            elif j in (5, 6, 17):
                c.number_format = "#,##0"
            if j in (1, 11, 12, 13, 14, 15, 16, 18):
                c.alignment = Alignment(horizontal="center")
        if d["canceled"]:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = grey
        elif d["state"] == "已延期":
            for j in (8, 12, 13, 21):
                ws.cell(r, j).fill = red
        elif d["state"] == "7 天内到期":
            for j in (8, 12, 13):
                ws.cell(r, j).fill = yellow
        elif d["state"] == "30 天内到期":
            for j in (12, 13):
                ws.cell(r, j).fill = green
        if d["ontime"].startswith("延期"):
            ws.cell(r, 14).fill = red

    def table_sheet(title, head, rows_, widths_, num_cols=(), pct_cols=(), h_col=()):
        sh = wb.create_sheet(title)
        for j, h in enumerate(head, 1):
            c = sh.cell(1, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        sh.freeze_panes = "B2"
        for j, w in enumerate(widths_, 1):
            sh.column_dimensions[get_column_letter(j)].width = w
        for r, vals in enumerate(rows_, 2):
            for j, v in enumerate(vals, 1):
                c = sh.cell(r, j, v)
                if j in num_cols:
                    c.number_format = "0.0"
                elif j in pct_cols:
                    c.number_format = "0%"
                elif j in (5, 6) or (isinstance(v, (int, float)) and j > 1 and j not in num_cols):
                    c.number_format = "#,##0"
                if j in h_col:
                    c.alignment = Alignment(horizontal="center")

    head_c = ["客户", "订单数", "数量合计", "金额合计", "已发货", "准时", "延期", "准时率",
              "平均延期(天)", "最大延期(天)", "在途", "已延期未发货", "预计延期", "风险订单", "风险分合计"]
    rows_c = []
    for c_ in sorted({d["cust"] for d in act if d["cust"]}):
        s = stat([d for d in act if d["cust"] == c_])
        rows_c.append([c_, s["n"], s["qty"], s["amt"], s["ship"], s["ontime"], s["late"], s["rate"],
                       s["avg_late"], s["max_late"], s["wip"], s["overdue"], s["proj"],
                       s["risk_n"], s["risk"]])
    if any(not d["cust"] for d in act):
        s = stat([d for d in act if not d["cust"]])
        rows_c.append(["（没写客户）", s["n"], s["qty"], s["amt"], s["ship"], s["ontime"], s["late"],
                       s["rate"], s["avg_late"], s["max_late"], s["wip"], s["overdue"], s["proj"],
                       s["risk_n"], s["risk"]])
    rows_c.sort(key=lambda r: (-(r[7] if r[7] is not None else -1), -r[1]))
    table_sheet("按客户", head_c, rows_c, [16, 8, 10, 12, 8, 7, 7, 8, 10, 10, 7, 10, 8, 8, 12],
                num_cols=(9, 10), pct_cols=(8,), h_col=(2, 5, 6, 7, 11, 12, 13, 14))

    rows_p = []
    for p in sorted({d["prod"] for d in act if d["prod"]}):
        s = stat([d for d in act if d["prod"] == p])
        rows_p.append([p, s["n"], s["qty"], s["amt"], s["ship"], s["ontime"], s["late"], s["rate"],
                       s["avg_late"], s["max_late"], s["wip"], s["overdue"], s["proj"],
                       s["risk_n"], s["risk"]])
    if any(not d["prod"] for d in act):
        s = stat([d for d in act if not d["prod"]])
        rows_p.append(["（没写产品）", s["n"], s["qty"], s["amt"], s["ship"], s["ontime"], s["late"],
                       s["rate"], s["avg_late"], s["max_late"], s["wip"], s["overdue"], s["proj"],
                       s["risk_n"], s["risk"]])
    rows_p.sort(key=lambda r: (-(r[7] if r[7] is not None else -1), -r[1]))
    head_p = list(head_c)
    head_p[0] = "产品"
    table_sheet("按产品", head_p, rows_p, [22, 8, 10, 12, 8, 7, 7, 8, 10, 10, 7, 10, 8, 8, 12],
                num_cols=(9, 10), pct_cols=(8,), h_col=(2, 5, 6, 7, 11, 12, 13, 14))

    # 延期清单
    sh = wb.create_sheet("延期清单")
    head = ["优先级", "订单号", "客户", "产品", "数量", "金额", "承诺交期", "预计完工日",
            "剩余天数", "延期天数", "类型", "风险分", "进度", "建议"]
    for j, h in enumerate(head, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "C2"
    for j, w in enumerate([7, 13, 12, 22, 8, 11, 11, 11, 8, 8, 12, 10, 8, 34], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    rows_l = [d for d in act if (d["state"] == "已延期") or d["ontime"].startswith("延期")
              or ((d["proj_late"] or 0) > 0 and d["ship"] is None)]
    rows_l.sort(key=lambda d: (-(d["risk"] or 0), d["left"] if d["left"] is not None else 9999))
    for r, d in enumerate(rows_l, 2):
        left_txt = d["left"] if d["left"] is not None else ""
        if d["ship"] is not None:
            typ = "已发货但延期"
            adv = f"已晚 {d['delay']} 天发货：跟客户确认收货安排，记录延误原因"
        elif d["state"] == "已延期":
            typ = "已延期未发货"
            adv = "今天定交期：能发的排到今天，发不了的马上跟客户改交期并写进备注"
        else:
            typ = "预计延期"
            adv = f"预计比承诺晚 {d['proj_late']} 天：提前报延期，或调产线把完工日拉回承诺日前"
        vals = [d["prio"] or (r - 1), d["no"], d["cust"], d["prod"], d["qty"], d["amount"],
                d["promise"], d["eta"], left_txt,
                d["delay"] if d["ship"] is not None else (d["overdue_days"] or d["proj_late"] or 0),
                typ, d["risk"] or None,
                f"{d['prog'] * 100:.0f}%" if d["prog"] is not None else "", adv]
        for j, v in enumerate(vals, 1):
            c = sh.cell(r, j, v)
            if j in (7, 8):
                c.number_format = "yyyy-mm-dd"
            elif j in (5, 6, 12):
                c.number_format = "#,##0"
        if typ == "已延期未发货":
            for j in (7, 9, 10, 11):
                sh.cell(r, j).fill = red
        elif typ == "预计延期":
            for j in (8, 10, 11):
                sh.cell(r, j).fill = yellow
    if not rows_l:
        sh.cell(2, 1, "—")
        sh.cell(2, 2, "没有延期的订单")

    wb.save(str(out))
    return {
        "states": states, "ontime_rate": ontime_rate, "late": len(late_ship),
        "avg_late": avg_late, "max_late": max_late, "qty": qty_sum, "amt": amt_sum,
        "wip": sum(1 for d in act if d["ship"] is None), "shipped": len(shipped),
    }


# ---------- 日历 ----------

def ics_esc(s):
    return (str(s).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,")
            .replace("\r\n", "\\n").replace("\n", "\\n"))


def ics_fold(line):
    """按 75 字节折行（UTF-8 一个汉字 3 字节），续行以一个空格开头"""
    if len(line.encode("utf-8")) <= 75:
        return line
    out, cur, n = [], "", 0
    for ch in line:
        bl = len(ch.encode("utf-8"))
        if n + bl > 73:
            out.append(cur)
            cur, n = "", 1  # 续行的空格由 join 加
        cur += ch
        n += bl
    out.append(cur)
    return "\r\n ".join(out)


def ics_uid(kind, no, day):
    raw = f"{kind}|{no}|{day.isoformat()}"
    return hashlib.md5(raw.encode("utf-8")).hexdigest()[:24] + "@hopkit"


def write_ics(out, events):
    stamp = datetime.now().strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Hopkit//订单交期 提醒//CN",
             "CALSCALE:GREGORIAN", "METHOD:PUBLISH", "X-WR-CALNAME:订单交期提醒"]
    seen = set()
    for ev in events:
        d = ev["date"]
        uid = ics_uid(ev["kind"], ev["no"], d)
        if uid in seen:      # 订单号重复时只留一条，别让日历里出现两张一样的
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
        if d["canceled"] or d["ship"] is not None or d["promise"] is None:
            continue
        left = (d["promise"] - today).days
        if left < 0:
            continue  # 已经逾期的看台账和延期清单
        for n in REMIND_DAYS:
            if left <= n:
                rd = max(d["promise"] - timedelta(days=n), today)
            else:
                rd = d["promise"] - timedelta(days=n)
            ev.append({
                "kind": f"交期提醒-{n}天", "no": d["no"], "date": rd,
                "summary": f"交期提醒：{d['no']} {d['prod'] or ''} 还剩 {left} 天",
                "desc": (f"客户 {d['cust'] or '—'}｜承诺交期 {fmt_d(d['promise'])}｜数量 "
                         f"{d['qty']:g}" if d["qty"] is not None else
                         f"客户 {d['cust'] or '—'}｜承诺交期 {fmt_d(d['promise'])}")
                        + (f"｜工单完成 {d['prog'] * 100:.0f}%" if d["prog"] is not None else "")
                        + f"｜{d['state']}。发货前确认物流和客户收货安排。",
            })
    ev.sort(key=lambda x: (x["date"], x["no"]))
    out, seen = [], set()
    for e in ev:
        uid = ics_uid(e["kind"], e["no"], e["date"])
        if uid in seen:      # 订单号重复时只留一条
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


def pick_order_sheet(sheets):
    best = None
    for name, rows in sheets:
        hrow, cols = find_header(rows, "order")
        if hrow is None:
            continue
        sc = score_order(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def pick_prog_sheet(sheets, skip=None):
    best = None
    for name, rows in sheets:
        if skip is not None and name == skip:
            continue
        hrow, cols = find_header(rows, "prog")
        if hrow is None or "no" not in cols or "pct" not in cols:
            continue
        sc = score_prog(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f, getattr(a, "sheet", None))
    best = pick_order_sheet(sheets)
    if best is None:
        raise hk.UserError("没认出订单表：表头至少要有 订单号 和 承诺交期 两列，表头放在前几行，别合并单元格")
    _, sheet, rows, hrow, cols = best
    if "no" not in cols:
        raise hk.UserError("没认出「订单号」列：表头写上 订单号 / 订单编号")
    if "promise" not in cols:
        raise hk.UserError("没认出「承诺交期」列：剩余天数、延期和提醒都靠它，表头写成 承诺交期 / 交货日期")
    recs = parse_orders(rows, hrow, cols)
    if not recs:
        raise hk.UserError("表头认出来了，但一个订单也没读到：检查是不是从表头下面就开始空着")

    prog, prog_src = {}, ""
    if getattr(a, "progress", None):
        pf = hk.need_file(a.progress, ".xlsx", ".xlsm", ".csv", ".xls")
        ps = pick_prog_sheet(open_book(pf))
        if ps is None:
            raise hk.UserError("--progress 这个文件里没认出工单进度表：表头要有 订单号 和 完成比例")
        _, pname, prows, phrow, pcols = ps
        prog = parse_progress(prows, phrow, pcols)
        prog_src = f"{pf.name} · {pname}"
    else:
        ps = pick_prog_sheet(sheets, skip=sheet)
        if ps is not None:
            _, pname, prows, phrow, pcols = ps
            prog = parse_progress(prows, phrow, pcols)
            prog_src = f"{f.name} · {pname}"

    today = base_date(a)
    items = [enrich(r, today, prog) for r in recs]
    live = rank_risk(items)
    prob = validate(items, cols, today)
    return f, sheet, cols, items, live, prob, today, prog_src


def cmd_track(a):
    f, sheet, cols, items, live, prob, today, prog_src = load(a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "交期跟踪.xlsx")
    ics = hk.new_path(out_dir / "交期提醒.ics")

    meta = [f"数据来源：{f.name}（工作表「{sheet}」）" +
            (f"，工单进度来自 {prog_src}" if prog_src else "，没有工单进度表") +
            f"；按 {today.isoformat()} 算，表改过之后要重新跑。"]
    st = track_xlsx(xls, items, today, meta)
    events = build_events(items, today)
    write_ics(ics, events)

    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    act = [d for d in items if not d["canceled"]]
    states = st["states"]

    print(f"读表：{f.name}（工作表「{sheet}」）　{len(items)} 个订单"
          + (f"　工单进度：{prog_src}" if prog_src else "　没有工单进度表"))
    print(f"基准日 {today.isoformat()}　数量合计 {st['qty']:,.0f}　金额合计 {money(st['amt'])}")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))

    print(f"\n一、交期判定（已发货 {states['已发货']}、已延期 {states['已延期']}、"
          f"7 天内 {states['7 天内到期']}、30 天内 {states['30 天内到期']}、正常 {states['正常']}"
          + (f"、已取消 {sum(1 for d in items if d['canceled'])}" if any(d["canceled"] for d in items) else "")
          + "）")
    if st["ontime_rate"] is not None:
        print(f"  准时率 {st['ontime_rate'] * 100:.0f}%（已发货 {st['shipped']} 单，延期 {st['late']} 单，"
              f"延期单平均晚 {st['avg_late']:.1f} 天，最长 {st['max_late']} 天）")
    else:
        print("  还没有发货的订单，准时率算不出来")

    print(f"\n二、按风险排优先级（延期天数 × {('金额' if any(d['risk_base'] == '金额' for d in act) else '数量')}）")
    rows = [[d["prio"], d["no"], d["cust"][:10], d["prod"][:14], d["qty"] if d["qty"] is not None else "",
             fmt_d(d["promise"]), d["left"] if d["left"] is not None else "",
             d["delay"] if d["ship"] is not None else (d["overdue_days"] or d["proj_late"] or 0),
             f"{d['risk']:,.0f}", d["state"]] for d in live[:10]]
    if rows:
        print_table(["序", "订单号", "客户", "产品", "数量", "承诺交期", "剩余", "延期", "风险分", "判定"], rows)
        if len(live) > 10:
            print(f"  （还有 {len(live) - 10} 单有延期风险，见「延期清单」）")
    else:
        print("  没有延期风险。")

    soon = sorted([d for d in act if d["state"] in ("已延期", "7 天内到期")],
                  key=lambda x: (x["left"] if x["left"] is not None else 0))
    print(f"\n三、盯这几天（{len(soon)} 单）")
    if soon:
        for d in soon[:8]:
            tail = ""
            if d["prog"] is not None:
                tail = f"，工单完成 {d['prog'] * 100:.0f}%"
            print(f"  {d['no']} {d['cust'] or '—'}｜{d['prod'][:16]}｜承诺 {fmt_d(d['promise'])}"
                  f"（{d['state']}）{tail}")
    else:
        print("  没有 7 天内到期或已延期的。")

    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条" + ("（先跑 check 看怎么改）" if bad else ""))
    print("\n已生成：")
    print(f"  {xls}")
    print("    4 张表：明细（一行一单，带剩余天数、判定、准时、风险分、优先级、工单进度）、"
          "按客户、按产品、延期清单")
    print(f"  {ics}")
    print(f"    {len(events)} 条日历：到期前 7 天、1 天各一条（已逾期的在台账里）")
    print("\n提醒只放今天以后的；交期改过之后重新跑一次，日历会跟着更新。")
    return 0


def cmd_check(a):
    f, sheet, cols, items, live, prob, today, prog_src = load(a)
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    info = [p for p in prob if p[0] == "·"]

    print(f"交期数据检查：{f.name}（工作表「{sheet}」）　{len(items)} 个订单　基准日 {today.isoformat()}")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    for role in ("no", "promise"):
        if role not in cols:
            print(f"  ✘ 缺列：{ROLE_NAME[role]}")
    if not prog_src:
        print("  ⚠ 没有工单进度表：进度是否落后算不出来（可以在同一个文件里加一张：订单号、工序、完成比例）")
    print()

    def dump(items_, tag, head):
        if not items_:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items_)}）")
        for i, (lv, no, rn, what, fix) in enumerate(items_, 1):
            print(f"  {i}. {no}（第 {rn} 行）　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话剩余天数、准时率和提醒都会算错")
    print()
    dump(warn, "⚠", "留意：日期、状态或数量对不上")
    print()
    dump(info, "·", "看情况：提前知道总比被客户追着问好")

    print(f"\n合计：{len(items)} 个订单，✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 track；不然延期清单和准时率都不可信。")
    else:
        print("✘ 没有；可以跑 track 出交期跟踪表和提醒日历。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = base_date(a)

    def d(n):
        return today + timedelta(days=int(n))

    # 订单号, 客户, 产品, 数量, 单价, 下单日, 承诺交期, 预计完工, 实际发货, 状态
    rows = [
        ("SO-2401", "华东机械", "HK-2000 伺服驱动器", 12, 4200, d(-80), d(-50), d(-52), d(-55), "已完成"),
        ("SO-2402", "华东机械", "HK-500 电源模块", 30, 860, d(-70), d(-40), d(-38), d(-36), "已完成"),
        ("SO-2403", "南方电子", "HK-3100 变频器", 8, 6800, d(-60), d(-20), d(-18), d(-22), "已完成"),
        ("SO-2404", "南方电子", "HK-88 传感器", 200, 95, d(-55), d(-25), d(-26), d(-30), "已完成"),
        ("SO-2405", "恒信装备", "HK-2000 伺服驱动器", 6, 4200, d(-40), d(-10), d(-9), d(-9), "已完成"),
        ("SO-2406", "恒信装备", "HK-3100 变频器", 4, 6800, d(-35), d(-5), d(-6), d(-1), "已发货"),
        ("SO-2407", "远达自动化", "HK-500 电源模块", 50, 860, d(-30), d(2), d(1), None, "生产中"),
        ("SO-2408", "远达自动化", "HK-2000 伺服驱动器", 10, 4200, d(-28), d(5), d(4), None, "生产中"),
        ("SO-2409", "金泰精密", "HK-88 传感器", 300, 95, d(-26), d(6), d(9), None, "生产中"),
        ("SO-2410", "金泰精密", "HK-3100 变频器", 5, 6800, d(-25), d(20), d(18), None, "生产中"),
        ("SO-2411", "新元重工", "HK-500 电源模块", 80, 860, d(-24), d(25), d(23), None, "待生产"),
        ("SO-2412", "新元重工", "HK-2000 伺服驱动器", 14, 4200, d(-22), d(45), d(44), None, "待生产"),
        ("SO-2413", "华东机械", "HK-88 传感器", 150, 95, d(-20), d(28), d(27), None, "已发货"),
        ("SO-2414", "南方电子", "HK-2000 伺服驱动器", 9, 4200, d(-18), d(-3), d(-2), None, "生产成了"),
        ("SO-2415", "恒信装备", "HK-500 电源模块", 40, 860, d(-16), d(35), d(33), None, "待生产"),
        ("SO-2416", "远达自动化", "HK-88 传感器", 120, 95, d(-15), d(-1), d(-4), None, "待发货"),
        ("SO-2417", "金泰精密", "HK-2000 伺服驱动器", 7, 4200, d(-14), d(10), d(8), None, "生产中"),
        ("SO-2418", "新元重工", "HK-3100 变频器", 3, 6800, d(-12), d(14), d(13), d(-2), "待发货"),
        ("SO-2419", "华东机械", "HK-3100 变频器", 6, 6800, d(-10), d(40), d(39), None, "待生产"),
        ("SO-2420", "南方电子", "HK-88 传感器", 250, 95, d(-8), d(60), d(58), None, "待生产"),
        ("SO-2421", "恒信装备", "HK-88 传感器", 180, 95, d(-7), d(12), d(11), None, "生产中"),
        ("SO-2422", "远达自动化", "HK-3100 变频器", 2, 6800, d(-6), d(3), d(15), None, "生产中"),
        ("SO-2423", "金泰精密", "HK-500 电源模块", 60, 860, d(-5), d(30), d(28), None, "待生产"),
        ("SO-2424", "新元重工", "HK-88 传感器", 90, 95, d(-4), d(-2), d(-4), None, "生产中"),
        ("SO-2425", "华东机械", "HK-500 电源模块", 25, 860, d(-3), d(21), d(20), None, "待生产"),
        ("SO-2426", "南方电子", "HK-3100 变频器", 4, 6800, d(-2), d(50), d(48), None, "待生产"),
        ("SO-2427", "恒信装备", "HK-2000 伺服驱动器", 5, 4200, d(-1), d(23), d(22), None, "待生产"),
        ("SO-2428", "远达自动化", "HK-88 传感器", 60, 95, d(-45), d(-30), d(-31), None, "已取消"),
        # 故意留的问题
        ("SO-2429", "金泰精密", "HK-88 传感器", 20, 95, d(-10), d(-15), d(-14), None, "待生产"),
        ("SO-2430", "新元重工", "HK-500 电源模块", 15, 860, d(-9), d(9), d(8), d(-12), "已发货"),
        ("SO-2411", "新元重工", "HK-500 电源模块", 80, 860, d(-24), d(25), d(23), None, "待生产"),
    ]

    prog = [
        ("SO-2407", "备料", 100), ("SO-2407", "装配", 80), ("SO-2407", "调试", 40),
        ("SO-2408", "备料", 100), ("SO-2408", "装配", 60),
        ("SO-2409", "备料", 100), ("SO-2409", "装配", 30),
        ("SO-2410", "备料", 100), ("SO-2410", "装配", 90), ("SO-2410", "调试", 70),
        ("SO-2411", "备料", 50),
        ("SO-2412", "备料", 10),
        ("SO-2413", "备料", 100), ("SO-2413", "装配", 85),
        ("SO-2414", "备料", 100), ("SO-2414", "装配", 100),
        ("SO-2415", "备料", 30),
        ("SO-2416", "备料", 100), ("SO-2416", "装配", 100), ("SO-2416", "包装", 100),
        ("SO-2417", "备料", 100), ("SO-2417", "装配", 45),
        ("SO-2418", "备料", 100), ("SO-2418", "装配", 100), ("SO-2418", "包装", 100),
        ("SO-2419", "备料", 20),
        ("SO-2421", "备料", 100), ("SO-2421", "装配", 55),
        ("SO-2422", "备料", 100), ("SO-2422", "装配", 70),
        ("SO-2424", "备料", 100), ("SO-2424", "装配", 90),
        ("SO-2425", "备料", 10),
        ("SO-2429", "备料", 20),
        ("SO-2430", "备料", 100), ("SO-2430", "装配", 100),
    ]

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "订单跟踪.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "订单跟踪.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "订单"
    ws["A1"] = "示例订单表（订单号、客户、日期都是编的，只用来试 check / track）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["订单号", "客户", "产品", "数量", "单价（元）", "下单日", "承诺交期", "预计完工日",
            "实际发货日", "状态", "业务员"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    owners = ["张蕾", "王涛", "李静", "赵鹏"]
    for i, r in enumerate(rows, 3):
        vals = list(r) + [owners[i % 4]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j in (6, 7, 8, 9):
                c.number_format = "yyyy-mm-dd"
            elif j in (4, 5):
                c.number_format = "#,##0"
    for j, w in enumerate([12, 12, 22, 8, 11, 11, 11, 11, 11, 9, 8], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"

    ws2 = wb.create_sheet("工单进度")
    for j, h in enumerate(["订单号", "工序", "完成比例"], 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, (no, step, pct) in enumerate(prog, 2):
        ws2.cell(i, 1, no)
        ws2.cell(i, 2, step)
        c = ws2.cell(i, 3, pct / 100)
        c.number_format = "0%"
    for j, w in enumerate([12, 12, 12], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))

    print(f"已存：{out}（两张表：订单、工单进度）")
    print(f"这份示例有 {len(rows)} 行订单，故意留了 6 处问题，用来试 check 能不能找出来：")
    print("  1. SO-2429：承诺交期早于下单日（日期倒挂）")
    print("  2. SO-2430：实际发货日早于下单日")
    print("  3. SO-2414：状态写成「生产成了」，认不出")
    print("  4. SO-2413：状态是「已发货」，却没填实际发货日")
    print("  5. SO-2418：状态是「待发货」，却填了实际发货日")
    print("  6. SO-2411 出现两次（订单号重复）")
    print("  另：SO-2422 预计完工比承诺晚 12 天，会进延期清单；SO-2406 晚发货 1 天（已发货但延期）；"
          "SO-2416、SO-2424 已经过了承诺交期还没发货。")
    print("\n接着跑：check 订单跟踪.xlsx　和　track 订单跟踪.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读订单表、能写交期跟踪 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("日历 .ics 是手写的，只用标准库，不需要额外装包；本技能不需要 Word。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="dt.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("track", help="出交期跟踪 Excel 和到期提醒日历")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--progress", help="单独的工单进度表文件（订单号、工序、完成比例）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算（默认今天），试数据时用")
    c = s.add_parser("check", help="查订单表：日期格式、日期倒挂、状态和日期矛盾、订单号重复")
    c.add_argument("file")
    c.add_argument("--sheet")
    c.add_argument("--progress", help="单独的工单进度表文件")
    c.add_argument("--today", help="按哪天算（默认今天）")
    c = s.add_parser("sample", help="造一份 31 行订单 + 工单进度的示例表，故意留 6 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="按哪天算（默认今天）")
    return hk.run(p, {"track": cmd_track, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
