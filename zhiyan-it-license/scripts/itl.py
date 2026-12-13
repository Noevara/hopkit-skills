"""软件许可证台账：读许可证台账（软件、版本、授权类型 订阅/永久/浮动、席位或数量、单价、
采购日、到期日、供应商、使用部门、续费提醒天数）和可选使用记录（软件、部门、在用席位数），
算席位使用率和超配、剩余天数和到期状态、年化成本和未来 12 个月续费预算（按到期月汇总），
排续费优先级（到期近 × 席位多 × 关键系统，权重可配），出许可证台账 Excel、续费清单 Markdown。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

DISCLAIM = ("许可证台账是管理参考：席位、到期日和金额按表里登记的信息算，实际授权数量、"
            "续费价格和条款以合同、订单和供应商报价为准；超配的软件先补授权再用。")

DEFAULT_REMIND = 60      # 没填「续费提醒天数」时，到期前多少天开始提醒
DEFAULT_AMORTIZE = 3.0   # 永久授权的摊销年数（算年化成本用）
W_EXPIRE, W_SEATS, W_CRITICAL = 5, 3, 2   # 续费优先级权重：到期近、席位多、关键系统

ALIASES = {
    "software": ("软件名称", "软件", "产品名称", "产品", "应用", "系统", "应用软件", "许可软件"),
    "version": ("版本号", "版本", "版次"),
    "lictype": ("授权类型", "授权方式", "许可类型", "许可方式", "购买类型", "类型"),
    "seats": ("席位数", "席位", "授权数量", "许可数量", "用户数", "点位数", "数量", "许可数"),
    "price": ("单价", "单位价格", "每个席位单价", "席位单价", "许可单价", "价格"),
    "amount": ("合同金额", "采购金额", "含税金额", "总价", "总金额", "金额", "采购价", "合同价"),
    "buy": ("采购日期", "采购日", "购买日期", "购买日", "签约日期", "签约日", "下单日期", "下单日"),
    "expiry": ("到期日期", "到期日", "有效期至", "服务到期日", "续费日期", "续费日", "截止日期", "到期时间"),
    "vendor": ("供应商", "厂商", "服务商", "销售商", "代理商", "供货商"),
    "dept": ("使用部门", "归属部门", "采购部门", "部门"),
    "remind": ("续费提醒天数", "提醒天数", "提前提醒天数", "到期提醒天数", "提前提醒"),
    "inuse": ("在用席位数", "在用席位", "在用数量", "实际使用", "已使用席位", "已用席位", "在用数"),
    "critical": ("关键系统", "是否关键系统", "是否关键", "核心系统", "重要系统", "关键"),
    "note": ("备注", "说明", "备注说明"),
}

ROLE_ORDER = ["software", "version", "lictype", "seats", "price", "amount", "buy", "expiry",
              "vendor", "dept", "remind", "inuse", "critical", "note"]

ROLE_NAME = {
    "software": "软件", "version": "版本", "lictype": "授权类型", "seats": "席位或数量",
    "price": "单价", "amount": "合同金额", "buy": "采购日", "expiry": "到期日",
    "vendor": "供应商", "dept": "使用部门", "remind": "续费提醒天数",
    "inuse": "在用席位", "critical": "关键系统", "note": "备注",
}

EXCLUDE = ("合计", "小计", "总计", "序号", "说明")

USAGE_ALIASES = {
    "software": ("软件名称", "软件", "产品名称", "产品", "应用", "系统"),
    "dept": ("使用部门", "部门", "归属部门", "成本中心"),
    "inuse": ("在用席位数", "在用席位", "在用数量", "实际使用", "已使用席位", "已用席位", "在用数", "席位数"),
}

USAGE_ROLE = {"software": "软件", "dept": "部门", "inuse": "在用席位"}

SUBSCRIPTION = ("订阅", "年费", "按年", "SaaS", "租用")
PERPETUAL = ("永久", "买断", "一次性", "终身")
FLOATING = ("浮动", "并发", "网络版")

CRITICAL_TRUE = ("是", "关键", "核心", "重要", "y", "yes", "true", "1", "√", "是（关键）")

STATUS_ORDER = ["已过期", "30 天内到期", "90 天内到期", "正常", "无到期日"]


# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s\u00a0]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect(aliases, order, headers):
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


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect(ALIASES, ROLE_ORDER, r)
        score = len(cols) + (3 if "software" in cols else 0) + (2 if "expiry" in cols else 0) \
            + (2 if "seats" in cols else 0)
        if score > best[0]:
            best = (score, i, cols)
    return best[1], best[2]


def find_usage_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect(USAGE_ALIASES, ["software", "dept", "inuse"], r)
        score = len(cols) + (3 if "software" in cols else 0) + (2 if "inuse" in cols else 0)
        if score > best[0]:
            best = (score, i, cols)
    return best[1], best[2]


def read_sheets(f):
    """一次读进来所有工作表：主表挑最像许可证台账的，使用记录挑有「软件 + 在用席位」的"""
    suffix = f.suffix.lower()
    if suffix == ".csv":
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        import csv
        import io
        return {"CSV": [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)]}
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        out = {}
        for name in wb.sheetnames:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            out[name] = rows[:20000]
        return out
    finally:
        wb.close()


def pick_license(sheets, sheet=None):
    if sheet:
        if sheet not in sheets:
            raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(sheets)}")
        rows = sheets[sheet]
        hrow, cols = find_header(rows)
        return sheet, rows, hrow, cols
    best = None
    for name, rows in sheets.items():
        if not rows:
            continue
        hrow, cols = find_header(rows)
        score = len(cols) + (3 if "software" in cols else 0) + (2 if "expiry" in cols else 0) \
            + (2 if "seats" in cols else 0)
        if best is None or score > best[0]:
            best = (score, name, rows, hrow, cols)
    if best is None:
        raise hk.UserError("这个 Excel 是空的")
    return best[1], best[2], best[3], best[4]


def pick_usage(sheets, skip=None):
    best = None
    for name, rows in sheets.items():
        if name == skip or not rows:
            continue
        hrow, cols = find_usage_header(rows)
        if "software" not in cols or "inuse" not in cols:
            continue
        score = len(cols) + 3 + 2
        if best is None or score > best[0]:
            best = (score, name, rows, hrow, cols)
    return (best[1], best[2], best[3], best[4]) if best else (None, None, None, None)


# ---------- 日期和数字 ----------

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)

EXCEL_EPOCH = date(1899, 12, 30)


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


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "")
    s = s.replace("（", "(").replace("）", ")").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    s = s.replace("元", "").replace("整", "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?", s)
    if not m:
        return None
    x = float(m.group(1))
    x *= {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


def add_months(d, n):
    y, m = divmod(d.month - 1 + n, 12)
    y += d.year
    m += 1
    for day in (d.day, 30, 29, 28):
        try:
            return date(y, m, day)
        except ValueError:
            continue
    return date(y, m, 1)


def fmt_d(d):
    return d.isoformat() if d else ""


def money(x):
    return "—" if x is None else f"{x:,.0f}"


def num(x):
    """整数就转成 int，免得显示成 40.0"""
    if x is None:
        return None
    x = float(x)
    return int(x) if x.is_integer() else x


def fmt_n(x):
    return "—" if x is None else f"{x:g}"


def pct(x):
    return "—" if x is None else f"{x * 100:.0f}%"


# ---------- 规则 ----------

def lic_kind(raw):
    s = str(raw or "").strip()
    up = s.upper()
    if any(k in s for k in SUBSCRIPTION) or "订阅" in s:
        return "订阅"
    if any(k in s for k in PERPETUAL):
        return "永久"
    if any(k in s for k in FLOATING):
        return "浮动"
    if "SAAS" in up:
        return "订阅"
    return s or ""


def is_subscription(kind):
    return kind == "订阅"


def status_of(left, has_expiry):
    if not has_expiry or left is None:
        return "无到期日"
    if left < 0:
        return "已过期"
    if left <= 30:
        return "30 天内到期"
    if left <= 90:
        return "90 天内到期"
    return "正常"


def is_due(it):
    return it["status"] in ("已过期", "30 天内到期", "90 天内到期")


def truthy(v):
    s = str(v or "").strip().lower()
    return s in CRITICAL_TRUE or "关键" in s or "核心" in s


# ---------- 解析 ----------

def parse_rows(rows, hrow, cols):
    recs = []
    for i, r in enumerate(rows[hrow + 1:], hrow + 2):
        if not any(str(x).strip() for x in r if x is not None):
            continue

        def get(role):
            j = cols.get(role)
            return r[j] if j is not None and j < len(r) else None

        name = str(get("software") or "").strip()
        joined = "".join(str(x) for x in r if x is not None)
        if any(t in joined for t in ("合计", "小计", "总计")) and not name:
            continue
        rec = {"row": i}
        for role in ROLE_ORDER:
            rec[role] = str(get(role) or "").strip()
        rec["seats_raw"] = get("seats")
        rec["price_raw"] = get("price")
        rec["amount_raw"] = get("amount")
        rec["remind_raw"] = get("remind")
        rec["inuse_raw"] = get("inuse")
        rec["buy_d"] = parse_date(get("buy"))
        rec["expiry_d"] = parse_date(get("expiry"))
        rec["kind"] = lic_kind(rec["lictype"])
        recs.append(rec)
    return recs


def parse_usage(rows, hrow, cols):
    out = {}
    names = {}
    for i, r in enumerate(rows[hrow + 1:], hrow + 2):
        if not any(str(x).strip() for x in r if x is not None):
            continue
        j = cols.get("software")
        k = cols.get("inuse")
        name = str(r[j] or "").strip() if j is not None and j < len(r) else ""
        if not name:
            continue
        n = to_num(r[k]) if k is not None and k < len(r) else None
        if n is None:
            continue
        key = norm(name)
        names.setdefault(key, (name, i))
        out[key] = out.get(key, 0.0) + n
    return names, out


# ---------- 算数 ----------

def enrich(rec, today, amortize, usage, dup=False):
    d = dict(rec)
    d["dup"] = dup
    d["has_expiry"] = d["expiry_d"] is not None
    d["left"] = (d["expiry_d"] - today).days if d["has_expiry"] else None
    d["status"] = status_of(d["left"], d["has_expiry"])
    d["overdue_days"] = -d["left"] if d["left"] is not None and d["left"] < 0 else None

    seats = to_num(d["seats_raw"])
    d["seats_bad"] = bool(str(d["seats_raw"] or "").strip()) and seats is None
    if d["seats_bad"]:
        d["seats"] = None
    elif seats is None:
        d["seats"] = 1
    else:
        d["seats"] = num(seats)

    price = to_num(d["price_raw"])
    amount = to_num(d["amount_raw"])
    d["price"] = price
    d["amount_bad"] = bool(str(d["amount_raw"] or "").strip()) and amount is None
    if amount is not None:
        d["amount"] = amount
    elif price is not None and d["seats"] is not None:
        d["amount"] = price * d["seats"]
    else:
        d["amount"] = None

    # 年化：有到期日的按 采购日→到期日 摊，没有到期日的按摊销年数
    if d["has_expiry"]:
        if d["buy_d"] and d["expiry_d"] > d["buy_d"]:
            years = max((d["expiry_d"] - d["buy_d"]).days / 365.25, 1 / 12)
        else:
            years = 1.0
        d["years"] = years
    else:
        d["years"] = amortize
    d["annual"] = (d["amount"] / d["years"]) if d["amount"] is not None else None

    r = to_num(d["remind_raw"])
    d["remind"] = int(r) if r is not None else DEFAULT_REMIND

    d["critical"] = truthy(d["critical"])

    key = norm(d["software"])
    if key in usage and not dup:
        d["inuse"] = num(usage[key])
        d["inuse_src"] = "使用记录"
    else:
        n = to_num(d["inuse_raw"])
        d["inuse"] = num(n)
        d["inuse_src"] = "台账列" if n is not None else ""

    if d["inuse"] is not None and d["seats"]:
        d["rate"] = d["inuse"] / d["seats"]
        d["over"] = num(d["inuse"] - d["seats"]) if d["inuse"] > d["seats"] else 0
        d["spare"] = num(d["seats"] - d["inuse"]) if d["inuse"] < d["seats"] else 0
    else:
        d["rate"] = d["over"] = d["spare"] = None
    return d


def urgency_score(left):
    """到期紧迫度 0–100：分档比线性更好解释，已过期最高"""
    if left is None:
        return 0.0
    if left <= 0:
        return 100.0
    if left <= 7:
        return 98.0
    if left <= 30:
        return 90.0
    if left <= 90:
        return 70.0
    if left <= 180:
        return 45.0
    if left <= 365:
        return 25.0
    return 10.0


def score_of(d, max_seats, w_expire, w_seats, w_crit):
    u = urgency_score(d["left"])
    s = 100.0 * (d["seats"] / max_seats) if max_seats and d["seats"] is not None else 0.0
    c = 100.0 if d["critical"] else 0.0
    total = w_expire + w_seats + w_crit
    return (w_expire * u + w_seats * s + w_crit * c) / total if total else 0.0


def priority(items, w):
    top = max([d["seats"] or 0 for d in items] or [0])
    for d in items:
        d["score"] = score_of(d, top, *w)
    return sorted(items, key=lambda x: (-x["score"], x["software"], x["version"]))


def budget(items, today):
    """未来 12 个月按到期月汇总：合同金额（到期时要付的钱），已过期的不算进来"""
    start = date(today.year, today.month, 1)
    rows = []
    total = 0.0
    cnt = 0
    for i in range(12):
        m = add_months(start, i)
        end = add_months(m, 1)
        hit = [d for d in items if d["expiry_d"] and m <= d["expiry_d"] < end
               and not d["dup"] and d["amount"] is not None]
        amt = sum(d["amount"] or 0 for d in hit)
        total += amt
        cnt += len(hit)
        rows.append({"month": m.strftime("%Y-%m"), "n": len(hit), "amount": amt,
                     "items": hit})
    expired = [d for d in items if d["status"] == "已过期" and not d["dup"]]
    return rows, total, cnt, expired


def validate(items, cols, today, usage_names, usage_used, cols_usage):
    prob = []

    def add(lv, it, what, fix):
        prob.append((lv, it["software"] or "（没写软件名）", it["row"], what, fix))

    seen = {}
    for it in items:
        key = (norm(it["software"]), norm(it["version"]))
        if it["software"]:
            seen.setdefault(key, []).append(it)
    for (sw, ver), group in seen.items():
        if len(group) > 1:
            rows_ = "、".join(str(x["row"]) for x in group)
            for it in group:
                add("✘", it, f"同一软件同一版本重复登记（第 {rows_} 行）",
                    "一个软件一个版本只留一行；分部门采购的，把部门拆到使用记录里，"
                    "别在台账里重复算预算")

    for it in items:
        if not it["software"]:
            add("✘", it, "没写软件名称", "补上软件名和版本：续费清单、预算表都按它归集")
        # 席位
        if it["seats_bad"]:
            add("✘", it, f"席位「{it['seats_raw']}」不是数字",
                "席位填数字（50、120），写「五十个」这种认不出；不确定就先填合同上的授权数")
        elif to_num(it["seats_raw"]) is not None and to_num(it["seats_raw"]) <= 0:
            add("✘", it, "席位是 0 或负数", "按合同填实际授权的席位数")
        # 到期日早于采购日
        if it["buy_d"] and it["expiry_d"] and it["expiry_d"] < it["buy_d"]:
            add("✘", it, f"到期日 {fmt_d(it['expiry_d'])} 早于采购日 {fmt_d(it['buy_d'])}，"
                          f"差了 {(it['buy_d'] - it['expiry_d']).days} 天",
                "八成是年份填错了：对着合同改；续费过的，采购日改成最近一次续费日")
        # 日期认不出
        for role, label in (("buy", "采购日"), ("expiry", "到期日")):
            raw = str(it.get(role) or "").strip()
            if not raw:
                continue
            parsed = it["buy_d"] if role == "buy" else it["expiry_d"]
            if parsed is None:
                add("✘", it, f"{label}「{raw}」认不出",
                    "改成 2027-03-01 / 2027/3/1 / 2027年3月1日 都行；只写「2027年3月」认不出")
        # 订阅制必须有到期日
        if is_subscription(it["kind"]) and not it["expiry_d"]:
            add("✘", it, "授权类型是订阅，但没有到期日",
                "订阅按年/按期到期，补上到期日；确实是永久买断的把授权类型改成「永久」")
        # 授权类型认不出
        if it["lictype"] and not it["kind"]:
            add("⚠", it, f"授权类型「{it['lictype']}」认不出",
                "写「订阅」「永久」「浮动」三种之一；买断写永久，并发/网络版写浮动")
        # 金额
        if it["amount"] is None:
            add("⚠", it, "算不出合同金额", "填单价（每个席位）或合同金额，预算表和年化成本都要用")
        if it["amount_bad"]:
            add("✘", it, f"合同金额「{it['amount_raw']}」不是数字", "填数字，不要带说明文字")
        # 超配
        if it["over"]:
            add("⚠", it, f"席位超配：授权 {it['seats']:g}、在用 {it['inuse']:g}，多了 {it['over']:g}",
                "补授权或停用账号：超配被厂商查到要补费，审计也过不去")
        if it["inuse"] is not None and it["inuse"] < 0:
            add("✘", it, "在用席位是负数", "按实际在用的账号数填，退了账号要减掉")
        # 其他提醒
        if not it["vendor"]:
            add("·", it, "没填供应商", "补上：续费找谁、报价跟谁要")
        if not it["dept"]:
            add("·", it, "没填使用部门", "补上：预算分摊到部门要用")
    for key, (name, rn) in usage_names.items():
        if key not in {norm(d["software"]) for d in items}:
            prob.append(("⚠", name, rn, "使用记录里的软件在台账里没有",
                         "要么台账漏登记，要么软件名写法不一致（多了空格/全半角括号）；"
                         "统一写法后再跑"))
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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,]+(?:\.\d+)?", str(v))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def ledger_xlsx(out, items, prob, today, meta, rows_budget, total_budget, n_budget, expired):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    orange = PatternFill("solid", fgColor="FCD5B4")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    grey = PatternFill("solid", fgColor="EDEDED")
    wb = Workbook()

    cnt = {s: sum(1 for d in items if d["status"] == s) for s in STATUS_ORDER}
    over = [d for d in items if d["over"]]
    spare = [d for d in items if d["spare"] and d["spare"] > 0]
    seat_sum = sum(d["seats"] or 0 for d in items)
    use_sum = sum(d["inuse"] or 0 for d in items)

    def fill_for(status):
        return {"已过期": red, "30 天内到期": orange, "90 天内到期": yellow,
                "无到期日": grey}.get(status)

    # 一、台账
    ws = wb.active
    ws.title = "台账"
    ws["A1"] = f"软件许可证台账（基准日 {today.isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"共 {len(items)} 项：正常 {cnt['正常']}、90 天内到期 {cnt['90 天内到期']}、"
        f"30 天内到期 {cnt['30 天内到期']}、已过期 {cnt['已过期']}、无到期日 {cnt['无到期日']}",
        f"席位：授权合计 {seat_sum:g}、在用合计 {use_sum:g}；超配 {len(over)} 项、有空置 "
        f"{len(spare)} 项",
        "年化成本 = 合同金额 ÷ 覆盖年数：有到期日的按「采购日 → 到期日」摊，"
        "没有到期日的按摊销年数摊。",
    ]
    if meta:
        lines += list(meta)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["序号", "软件", "版本", "授权类型", "席位", "单价", "合同金额", "年化成本",
            "采购日", "到期日", "剩余天数", "状态", "使用部门", "供应商", "在用席位",
            "使用率", "超配", "关键系统", "续费提醒", "优先级分", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 3)
    widths = [5, 24, 10, 9, 7, 10, 12, 12, 12, 12, 9, 12, 12, 16, 9, 8, 7, 8, 9, 8, 26]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    for r, d in enumerate(items, hrow + 1):
        vals = [r - hrow, d["software"], d["version"], d["kind"] or d["lictype"],
                d["seats"], d["price"], d["amount"], d["annual"], d["buy_d"], d["expiry_d"],
                d["left"], d["status"], d["dept"], d["vendor"], d["inuse"],
                d["rate"], d["over"], "是" if d["critical"] else "",
                d["remind"], round(d.get("score", 0), 1), d["note"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (9, 10):
                c.number_format = "yyyy-mm-dd"
            elif j in (6, 7, 8):
                c.number_format = "#,##0"
            elif j == 16:
                c.number_format = "0%"
            elif j in (5, 15, 17):
                c.number_format = "0.##"
        f = fill_for(d["status"])
        if f:
            for j in (10, 11, 12):
                ws.cell(r, j).fill = f
        if d["over"]:
            ws.cell(r, 17).fill = red

    # 二、到期清单
    ws2 = wb.create_sheet("到期清单")
    due = sorted([d for d in items if is_due(d)],
                 key=lambda x: (x["left"] if x["left"] is not None else 9999, x["software"]))
    ws2["A1"] = f"到期清单（已过期 + 90 天内到期，共 {len(due)} 项，按到期日排）"
    ws2["A1"].font = Font(bold=True, size=12)
    head = ["序号", "软件", "版本", "席位", "到期日", "剩余天数", "状态", "合同金额",
            "年化成本", "供应商", "使用部门", "建议"]
    for j, h in enumerate(head, 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws2.freeze_panes = "C4"
    for j, w in enumerate([5, 24, 10, 7, 12, 9, 13, 12, 12, 16, 12, 40], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    for r, d in enumerate(due, 4):
        if d["status"] == "已过期":
            tip = "已过期的先停用或临时续上，再和供应商谈续费价；别等审计时才发现"
        elif d["left"] is not None and d["left"] <= 30:
            tip = "本周确认续不续、要几个席位，留出采购和审批时间"
        else:
            tip = "一个月内发起续费申请，比价时把在用席位和空置数一起给采购"
        vals = [r - 3, d["software"], d["version"], d["seats"], d["expiry_d"], d["left"],
                d["status"], d["amount"], d["annual"], d["vendor"], d["dept"], tip]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(r, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=(j == 12))
            if j == 5:
                c.number_format = "yyyy-mm-dd"
            elif j == 6:
                c.number_format = "0"
            elif j in (8, 9):
                c.number_format = "#,##0"
        f = fill_for(d["status"])
        if f:
            for j in (5, 6, 7):
                ws2.cell(r, j).fill = f
    if not due:
        ws2.cell(4, 1, "·")
        ws2.cell(4, 2, "90 天内没有到期的")

    # 三、使用率
    ws3 = wb.create_sheet("使用率")
    ws3["A1"] = f"席位使用率（授权合计 {seat_sum:g}，在用合计 {use_sum:g}）"
    ws3["A1"].font = Font(bold=True, size=12)
    head = ["软件", "版本", "授权席位", "在用席位", "使用率", "超配", "空置", "判定"]
    for j, h in enumerate(head, 1):
        c = ws3.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for j, w in enumerate([24, 10, 10, 10, 9, 8, 8, 34], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    used = sorted([d for d in items if d["inuse"] is not None],
                  key=lambda x: (-(x["rate"] or 0), x["software"]))
    for r, d in enumerate(used, 4):
        if d["over"]:
            verdict = f"超配 {d['over']:g} 席：补授权或停用账号"
        elif d["rate"] is not None and d["rate"] < 0.6 and d["seats"] and d["seats"] >= 5:
            verdict = f"空置 {d['spare']:g} 席（不到 60%）：续费时减席位"
        else:
            verdict = "正常"
        vals = [d["software"], d["version"], d["seats"], d["inuse"], d["rate"], d["over"],
                d["spare"], verdict]
        for j, v in enumerate(vals, 1):
            c = ws3.cell(r, j, v)
            if j in (3, 4, 6, 7):
                c.number_format = "0.##"
            elif j == 5:
                c.number_format = "0%"
        if d["over"]:
            ws3.cell(r, 6).fill = red
        elif d["rate"] is not None and d["rate"] < 0.6 and d["seats"] and d["seats"] >= 5:
            ws3.cell(r, 7).fill = yellow
    if not used:
        ws3.cell(4, 1, "·")
        ws3.cell(4, 2, "没有使用记录：加了使用记录（软件、部门、在用席位数）再跑，或填「在用席位」列")

    # 四、预算表
    ws4 = wb.create_sheet("预算表")
    ws4["A1"] = f"未来 12 个月续费预算（{rows_budget[0]['month']} 至 {rows_budget[-1]['month']}）"
    ws4["A1"].font = Font(bold=True, size=12)
    ws4["A2"] = f"合计 {n_budget} 项、{money(total_budget)} 元（按合同金额算，到期时要付的钱）"
    head = ["月份", "笔数", "金额", "含哪些软件"]
    for j, h in enumerate(head, 1):
        c = ws4.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for j, w in enumerate([11, 7, 14, 70], 1):
        ws4.column_dimensions[get_column_letter(j)].width = w
    r = 5
    for b in rows_budget:
        vals = [b["month"], b["n"], b["amount"],
                "、".join(f"{d['software']} {d['version']}".strip() for d in b["items"])]
        for j, v in enumerate(vals, 1):
            c = ws4.cell(r, j, v)
            if j == 3:
                c.number_format = "#,##0"
            elif j == 2:
                c.alignment = Alignment(horizontal="center")
        if b["n"]:
            ws4.cell(r, 2).fill = yellow
        r += 1
    ws4.cell(r, 1, "合计").font = Font(bold=True)
    ws4.cell(r, 2, n_budget).font = Font(bold=True)
    c = ws4.cell(r, 3, total_budget)
    c.font = Font(bold=True)
    c.number_format = "#,##0"
    r += 2
    ws4.cell(r, 1, "说明：")
    notes = [
        "· 预算按「合同金额」算：到期续费时要一次性付的钱；年化成本在台账页，用来摊到年度。",
        "· 永久授权、无到期日的不占这 12 个月的预算，按摊销年数算年化成本。",
        f"· 已过期 {len(expired)} 项不在这张表里，单独处理（到期清单页有）。" if expired else
        "· 没有已过期的。",
        "· 没填合同金额、只填了单价的，按 单价 × 席位 算；两个都没填的没进预算，check 会提醒。",
    ]
    for t in notes:
        ws4.cell(r, 1, t)
        r += 1

    wb.save(str(out))


# ---------- Markdown ----------

def md_cell(s):
    return str(s or "").replace("|", "\\|").replace("\n", " ")


def renewal_md(out, items, ranked, today, rows_budget, total_budget, n_budget, expired,
               src, weights):
    cnt = {s: sum(1 for d in items if d["status"] == s) for s in STATUS_ORDER}
    due = [d for d in items if is_due(d)]
    over = [d for d in items if d["over"]]
    spare = [d for d in items if d["spare"] and d["spare"] > 0 and d["rate"] is not None
             and d["rate"] < 0.6 and d["seats"] and d["seats"] >= 5]
    no_usage = [d for d in items if d["inuse"] is None]
    overdue = [d for d in items if d["status"] == "已过期"]

    L = [f"# 软件许可证续费清单（基准日 {today.isoformat()}）", "",
         f"数据来源：{src}。共 {len(items)} 项：正常 {cnt['正常']}、"
         f"90 天内到期 {cnt['90 天内到期']}、30 天内到期 {cnt['30 天内到期']}、"
         f"已过期 {cnt['已过期']}、无到期日 {cnt['无到期日']}。", ""]

    if overdue:
        L += ["## 一、已经过期，先处理", ""]
        for d in sorted(overdue, key=lambda x: -(x["overdue_days"] or 0)):
            L.append(f"- **{d['software']} {d['version']}**：{fmt_d(d['expiry_d'])} 到期，"
                     f"已过 {d['overdue_days']} 天，{fmt_n(d['seats'])} 席，"
                     f"合同金额 {money(d['amount'])} 元。先停用或临时续上，再谈续费价。")
        L.append("")

    L += [f"## 二、续费优先级（权重：到期 {weights[0]}、席位 {weights[1]}、关键系统 {weights[2]}）", "",
          "| 优先级 | 软件 | 版本 | 席位 | 到期日 | 剩余 | 合同金额 | 关键 | 分数 |",
          "|---|---|---|---|---|---|---|---|---|"]
    top = ranked[:20]
    for n, d in enumerate(top, 1):
        L.append(f"| {n} | {md_cell(d['software'])} | {md_cell(d['version'])} | {fmt_n(d['seats'])} | "
                 f"{fmt_d(d['expiry_d']) or '无到期日'} | "
                 f"{d['left'] if d['left'] is not None else '—'} | {money(d['amount'])} | "
                 f"{'是' if d['critical'] else ''} | {d['score']:.1f} |")
    if len(ranked) > 20:
        L.append(f"\n（还有 {len(ranked) - 20} 项，见台账 Excel「台账」页的优先级分）")
    L.append("")

    L += ["## 三、未来 12 个月续费预算（按到期月）", "",
          "| 月份 | 笔数 | 金额 | 软件 |", "|---|---|---|---|"]
    for b in rows_budget:
        if not b["n"]:
            continue
        L.append(f"| {b['month']} | {b['n']} | {money(b['amount'])} | "
                 f"{md_cell('、'.join(d['software'] for d in b['items']))} |")
    L.append(f"| **合计** | **{n_budget}** | **{money(total_budget)}** | |")
    L.append("")
    noamt = [d for d in items if d["expiry_d"] and not d["dup"] and d["amount"] is None]
    if noamt:
        L.append(f"另有 {len(noamt)} 项这 12 个月到期但没填金额，没算进预算："
                 + "、".join(f"{d['software']} {d['version']}".strip() for d in noamt)
                 + "（补单价或合同金额后再跑）")
        L.append("")

    L += ["## 四、席位使用情况", ""]
    if over:
        L.append("**超配（在用 > 授权，先补授权或停账号）：**")
        for d in sorted(over, key=lambda x: -x["over"]):
            L.append(f"- {d['software']} {d['version']}：授权 {fmt_n(d['seats'])}、在用 {fmt_n(d['inuse'])}，"
                     f"多 {fmt_n(d['over'])} 席（使用率 {pct(d['rate'])}）")
        L.append("")
    if spare:
        L.append("**空置（续费时可以减席位）：**")
        for d in sorted(spare, key=lambda x: x["rate"]):
            L.append(f"- {d['software']} {d['version']}：授权 {fmt_n(d['seats'])}、在用 {fmt_n(d['inuse'])}，"
                     f"空 {fmt_n(d['spare'])} 席（使用率 {pct(d['rate'])}）")
        L.append("")
    if no_usage:
        L.append(f"**{len(no_usage)} 项没有使用数据**：加一份使用记录（软件、部门、在用席位数）"
                 "再跑，或在台账里填「在用席位」列；没数据不判超配和空置。")
        L.append("")
    if not over and not spare and not no_usage:
        L.append("· 席位都在合理范围，没有超配和明显空置。")
        L.append("")

    L += ["## 五、要确认的事", ""]
    if due:
        L.append("1. 到期清单：")
        for d in sorted(due, key=lambda x: (x["left"] if x["left"] is not None else 9999)):
            when = (f"已过期 {d['overdue_days']} 天" if d["left"] < 0
                    else f"{d['status']}，还剩 {d['left']} 天")
            L.append(f"   - {d['software']} {d['version']}：{fmt_d(d['expiry_d'])}，{when}，"
                     f"找 {d['vendor'] or '供应商没填'}")
    else:
        L.append("1. 90 天内没有到期的。")
    L.append("2. 续费前和采购、IT 对一遍：还要几个席位、有没有替代方案、能不能年付换折扣。")
    L.append("3. 订阅制的发票、订单和到期日对一遍，别按供应商的自动续费扣款。")
    L.append("")

    L += ["## 六、口径和注意", "",
          "- 剩余天数 = 到期日 − 基准日。小于 0 已过期，0–30 天 30 天内到期，31–90 天 90 天内到期；"
          "没有到期日的算无到期日。",
          "- 使用率 = 在用席位 ÷ 授权席位；在用大于授权就是超配，超配数量 = 两者之差。",
          "- 年化成本 = 合同金额 ÷ 覆盖年数：有到期日的按「采购日 → 到期日」算，最少按 1 个月；"
          "没有到期日的按摊销年数（默认 3 年，--amortize 可改）。",
          "- 合同金额：填了「合同金额」就用它，没填按「单价 × 席位」算。",
          "- 未来 12 个月预算按到期月汇总合同金额，是到期时要付的钱，不是年化成本。",
          f"- 续费优先级分数 = （{weights[0]}×到期紧迫 + {weights[1]}×席位规模 + "
          f"{weights[2]}×关键系统）÷ 权重和，满分 100；权重可用 --w-expire / --w-seats / "
          f"--w-critical 改。",
          "- 台账是管理参考：授权数量、价格和条款以合同、订单和供应商报价为准；超配的先补授权再用。"]
    L.append("")
    out.write_text("\n".join(L), encoding="utf-8")


# ---------- 命令 ----------

def base_date(a):
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError("--today 要写成 2026-12-05 这样")
        return d
    return date.today()


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = read_sheets(f)
    name, rows, hrow, cols = pick_license(sheets, getattr(a, "sheet", None))
    if hrow is None or "software" not in cols:
        raise hk.UserError("没认出「软件」列：表头写上 软件 / 软件名称 / 产品名称，"
                           "表头放在前几行，别合并单元格")
    recs = parse_rows(rows, hrow, cols)
    if not recs:
        raise hk.UserError("表头认出来了，但一行许可证也没读到：检查是不是表头下面就开始空着")

    usage_names, usage, usage_src, cols_usage = {}, {}, "", None
    if getattr(a, "usage", None):
        uf = hk.need_file(a.usage, ".xlsx", ".xlsm", ".csv", ".xls")
        usheets = read_sheets(uf)
        uname, urows, uhrow, ucols = pick_usage(usheets)
        if uname is None:
            raise hk.UserError("使用记录里没认出「软件 + 在用席位数」两列：表头写 软件、部门、在用席位数")
        usage_names, usage = parse_usage(urows, uhrow, ucols)
        usage_src = f"{uf.name}（工作表「{uname}」）"
        cols_usage = uhrow + 1
    else:
        uname, urows, uhrow, ucols = pick_usage(sheets, skip=name)
        if uname is not None:
            usage_names, usage = parse_usage(urows, uhrow, ucols)
            usage_src = f"{f.name}（工作表「{uname}」）"
            cols_usage = uhrow + 1

    today = base_date(a)
    amort = a.amortize if getattr(a, "amortize", None) else DEFAULT_AMORTIZE
    items, seen = [], set()
    for r in recs:
        key = norm(r["software"])
        items.append(enrich(r, today, amort, usage, dup=key in seen))
        seen.add(key)
    w = (a.w_expire, a.w_seats, a.w_critical)
    ranked = priority(items, w)
    prob = validate(items, cols, today, usage_names, usage, cols_usage)
    return f, name, cols, items, ranked, prob, today, usage_src, w


def cmd_ledger(a):
    f, sheet, cols, items, ranked, prob, today, usage_src, w = load(a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "许可证台账.xlsx")
    md = hk.new_path(out_dir / "续费清单.md")

    rows_b, total_b, n_b, expired = budget(items, today)
    src = f"{f.name}（工作表「{sheet}」）"
    meta = [f"数据来源：{src}，按 {today.isoformat()} 算好；表改过之后要重新跑。"]
    if usage_src:
        meta.append(f"使用记录：{usage_src}。")
    else:
        meta.append("没有使用记录：使用率和超配算不了，加一份使用记录或在台账里填「在用席位」。")
    ledger_xlsx(xls, items, prob, today, meta, rows_b, total_b, n_b, expired)
    renewal_md(md, items, ranked, today, rows_b, total_b, n_b, expired, src, w)

    cnt = {s: sum(1 for d in items if d["status"] == s) for s in STATUS_ORDER}
    due = [d for d in items if is_due(d)]
    over = [d for d in items if d["over"]]
    spare = [d for d in items if d["spare"] and d["rate"] is not None and d["rate"] < 0.6
             and d["seats"] and d["seats"] >= 5]
    bad = [p for p in prob if p[0] == "✘"]
    annual = sum(d["annual"] or 0 for d in items if not d["dup"])

    print(f"读表：{f.name}（工作表「{sheet}」）　{len(items)} 项许可证")
    print(f"基准日 {today.isoformat()}　使用记录：{usage_src or '没有'}")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))

    print(f"\n一、到期（已过期 {cnt['已过期']}，30 天内 {cnt['30 天内到期']}，"
          f"90 天内 {cnt['90 天内到期']}，无到期日 {cnt['无到期日']}）")
    rows = [[d["software"], d["version"] or "—", d["seats"], fmt_d(d["expiry_d"]) or "—",
             d["left"] if d["left"] is not None else "—", d["status"]]
            for d in sorted(due, key=lambda x: (x["left"] if x["left"] is not None else 9999))[:12]]
    if rows:
        print_table(["软件", "版本", "席位", "到期日", "剩余", "状态"], rows)
        if len(due) > 12:
            print(f"  （还有 {len(due) - 12} 项，见到期清单页）")
    else:
        print("  90 天内没有到期的。")

    print(f"\n二、席位（授权合计 {sum(d['seats'] or 0 for d in items):g}，"
          f"在用合计 {sum(d['inuse'] or 0 for d in items):g}，超配 {len(over)} 项）")
    if over:
        print_table(["软件", "授权", "在用", "超配", "使用率"],
                    [[d["software"], d["seats"], d["inuse"], d["over"], pct(d["rate"])]
                     for d in sorted(over, key=lambda x: -x["over"])])
    else:
        print("  没有超配的。")
    if spare:
        print(f"  空置（不到 60%）：" + "、".join(
            f"{d['software']} {d['spare']:g} 席" for d in sorted(spare, key=lambda x: x["rate"])[:5]))

    print(f"\n三、未来 12 个月续费预算（{rows_b[0]['month']} 至 {rows_b[-1]['month']}）："
          f"{n_b} 项，{money(total_b)} 元；年化成本合计 {money(annual)} 元")
    rows = [[b["month"], b["n"], money(b["amount"]),
             "、".join(d["software"] for d in b["items"])[:40]] for b in rows_b if b["n"]]
    if rows:
        print_table(["月份", "笔数", "金额", "软件"], rows)
    else:
        print("  这 12 个月没有到期的。")

    print(f"\n四、续费优先级（前 5，权重 {w[0]}/{w[1]}/{w[2]}）")
    for n, d in enumerate(ranked[:5], 1):
        print(f"  {n}. {d['software']} {d['version']}　{d['score']:.1f} 分　"
              f"{d['status']}　{fmt_n(d['seats'])} 席")

    print(f"\n五、数据检查：✘ {len(bad)} 条，⚠ {sum(1 for p in prob if p[0] == '⚠')} 条"
          + ("（先跑 check 看怎么改）" if bad else ""))

    print("\n已生成：")
    print(f"  {xls}")
    print("    4 张表：台账（一行一项，席位/剩余天数/年化成本/优先级分）、到期清单（已过期 + 90 天内）、"
          "使用率（超配和空置）、预算表（按到期月）")
    print(f"  {md}")
    print("    续费优先级、未来 12 个月预算、席位使用情况、要确认的事和口径")
    print("\n提醒：授权数量、价格和条款以合同和供应商报价为准；超配的先补授权再用。")
    return 0


def cmd_check(a):
    f, sheet, cols, items, ranked, prob, today, usage_src, w = load(a)
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    info = [p for p in prob if p[0] == "·"]

    print(f"许可证数据检查：{f.name}（工作表「{sheet}」）　{len(items)} 项　"
          f"基准日 {today.isoformat()}　使用记录：{usage_src or '没有'}")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    for role in ("software", "seats", "expiry"):
        if role not in cols:
            print(f"  ✘ 缺列：{ROLE_NAME[role]}")
    print()

    def dump(items_, tag, head):
        if not items_:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items_)}）")
        for i, (lv, nm, rn, what, fix) in enumerate(items_, 1):
            print(f"  {i}. {nm}（第 {rn} 行）　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话预算、年化和超配都会算错")
    print()
    dump(warn, "⚠", "留意：数据缺口和授权风险")
    print()
    dump(info, "·", "看情况：提醒一下，不算错")

    print(f"\n合计：{len(items)} 项，✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 ledger；不然续费预算和超配数量都不可信。")
    else:
        print("✘ 没有；可以跑 ledger 出台账、续费清单和使用率。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = base_date(a)

    def y(days):
        return today + timedelta(days=days)

    rows = [
        # 软件, 版本, 授权类型, 席位, 单价, 合同金额, 采购日, 到期日, 供应商, 使用部门, 提醒, 关键
        ["Microsoft 365 E3", "2026", "订阅", 80, 1800, None, y(-300), y(65), "微软（中国）",
         "全公司", 60, "是"],
        ["Adobe Creative Cloud", "2026", "订阅", 12, 6800, None, y(-340), y(25), "奥多比",
         "市场部", 60, "否"],
        ["AutoCAD", "2025", "订阅", 20, 4200, None, y(-200), y(160), "欧特克",
         "研发部", 90, "是"],
        ["Oracle Database EE", "19c", "永久", 4, None, 480000, y(-900), None, "甲骨文",
         "研发部", None, "是"],
        ["VMware vSphere", "8", "永久", 16, 22000, None, y(-1100), None, "威睿",
         "运维部", None, "是"],
        ["SAP S/4HANA", "2024", "订阅", 120, None, 960000, y(-500), y(-10), "SAP",
         "财务部", 90, "是"],
        ["用友 U8", "16.5", "永久", 60, None, 260000, y(-1500), None, "用友",
         "财务部", None, "是"],
        ["金蝶 KIS", "专业版", "订阅", 15, 1600, None, y(-350), y(15), "金蝶",
         "财务部", 30, "否"],
        ["钉钉专业版", "2026", "订阅", 500, 60, None, y(-100), y(265), "阿里钉钉",
         "全公司", 60, "是"],
        ["企业微信", "2026", "订阅", 500, 50, None, y(-100), y(265), "腾讯",
         "全公司", 60, "否"],
        ["JetBrains All Products", "2026.1", "订阅", 25, 2600, None, y(-320), y(45),
         "JetBrains", "研发部", 30, "否"],
        ["MATLAB", "R2025b", "浮动", 10, 12000, None, y(-600), y(120), "MathWorks",
         "研发部", 60, "否"],
        ["深信服 SSL VPN", "7.6", "永久", 200, 800, None, y(-800), None, "深信服",
         "运维部", None, "是"],
        ["360 终端安全", "企业版", "订阅", 300, 120, None, y(-330), y(35), "360 企业安全",
         "运维部", 30, "是"],
        ["飞书", "2026", "订阅", 50, 240, None, y(-200), y(200), "字节跳动",
         "全公司", 60, "否"],
        # 故意留的问题行
        ["Notion", "2026", "订阅", 30, 600, None, y(-100), None, "Notion",
         "市场部", 30, "否"],
        ["Microsoft 365 E3", "2026", "订阅", 20, 1800, None, y(-100), y(250), "微软（中国）",
         "市场部", 60, "否"],
        ["Foxit PDF Editor", "2024", "订阅", "三十", 900, None, y(-100), y(210), "福昕",
         "行政部", 30, "否"],
        ["Zoom", "6.0", "订阅", 40, 1400, None, y(-100), y(-400), "Zoom",
         "市场部", 60, "否"],
        ["Navicat Premium", "17", "随服务器", 8, 3600, None, y(-500), None, "PremiumSoft",
         "研发部", None, "否"],
    ]

    usage = [
        # 软件, 部门, 在用席位数
        ["Microsoft 365 E3", "研发部", 30],
        ["Microsoft 365 E3", "市场部", 18],
        ["Microsoft 365 E3", "财务部", 12],
        ["Microsoft 365 E3", "行政部", 10],
        ["Adobe Creative Cloud", "市场部", 12],
        ["AutoCAD", "研发部", 18],
        ["SAP S/4HANA", "财务部", 115],
        ["用友 U8", "财务部", 58],
        ["金蝶 KIS", "财务部", 8],
        ["钉钉专业版", "全公司", 460],
        ["企业微信", "全公司", 210],
        ["JetBrains All Products", "研发部", 20],
        ["MATLAB", "研发部", 9],
        ["360 终端安全", "运维部", 280],
        ["飞书", "全公司", 55],
        ["Notion", "市场部", 12],
        ["Foxit PDF Editor", "行政部", 26],
        ["Zoom", "市场部", 30],
        ["Navicat Premium", "研发部", 8],
    ]

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "许可证台账.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "许可证台账.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "许可证台账"
    ws["A1"] = "示例软件许可证台账（软件、版本、金额、日期都是编的，只用来试 check / ledger）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["软件", "版本", "授权类型", "席位", "单价（元）", "合同金额（元）", "采购日",
            "到期日", "供应商", "使用部门", "续费提醒天数", "关键系统"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, row in enumerate(rows, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j in (7, 8) and isinstance(v, date):
                c.number_format = "yyyy-mm-dd"
            elif j in (5, 6) and isinstance(v, (int, float)):
                c.number_format = "#,##0"
    for j, w in enumerate([24, 10, 10, 8, 12, 14, 12, 12, 16, 12, 12, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"

    ws2 = wb.create_sheet("使用记录")
    ws2["A1"] = "示例使用记录（软件、部门、在用席位数）：ledger 会自动认出这张表"
    ws2["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["软件", "部门", "在用席位数"], 1):
        c = ws2.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(usage, 3):
        for j, v in enumerate(row, 1):
            ws2.cell(i, j, v)
    for j, w in enumerate([26, 14, 12], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))

    print(f"已存：{out}（两个工作表：许可证台账、使用记录）")
    print(f"这份示例有 {len(rows)} 项许可证、{len(usage)} 条使用记录，故意留了几处问题：")
    print("  1. Notion：授权类型是订阅，但没有到期日")
    print("  2. Microsoft 365 E3 2026 登记了两次（第 3 行和第 18 行）")
    print("  3. Foxit PDF Editor：席位写成「三十」，不是数字")
    print("  4. Zoom：到期日比采购日早一年（日期倒挂）")
    print("  5. Navicat Premium：授权类型写「随服务器」，认不出（买断写「永久」）")
    print(f"\n正常的数据也有：以 {today.isoformat()} 算，有已过期 10 天的 SAP、"
          "15 天和 25 天内到期的、65 天后到期的；飞书授权 50、在用 55（超配 5），"
          "还有永久授权和浮动授权。")
    print("\n接着跑：check 许可证台账.xlsx　和　ledger 许可证台账.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读许可证台账和使用记录、能写台账 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("续费清单 Markdown 是手写的，只用标准库，不需要额外装包。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="itl.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("ledger", help="出许可证台账 Excel 和续费清单 Markdown")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--usage", help="使用记录文件（软件、部门、在用席位数）；不传就找同一文件里的使用记录表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--amortize", type=float, help="永久授权按几年摊销（默认 3）")
    c.add_argument("--w-expire", type=float, default=W_EXPIRE, help="续费优先级里到期紧迫的权重（默认 5）")
    c.add_argument("--w-seats", type=float, default=W_SEATS, help="席位规模的权重（默认 3）")
    c.add_argument("--w-critical", type=float, default=W_CRITICAL, help="关键系统的权重（默认 2）")
    c.add_argument("--today", help="按哪天算（默认今天），试数据时用")
    c = s.add_parser("check", help="查许可证表：席位、日期、重复登记、订阅没到期日、超配")
    c.add_argument("file")
    c.add_argument("--sheet")
    c.add_argument("--usage", help="使用记录文件（可选）")
    c.add_argument("--amortize", type=float, help="永久授权按几年摊销（默认 3）")
    c.add_argument("--w-expire", type=float, default=W_EXPIRE)
    c.add_argument("--w-seats", type=float, default=W_SEATS)
    c.add_argument("--w-critical", type=float, default=W_CRITICAL)
    c.add_argument("--today", help="按哪天算（默认今天）")
    c = s.add_parser("sample", help="造一份 20 项的示例许可证台账（含使用记录表），故意留了几处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="按哪天算（默认今天）")
    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
