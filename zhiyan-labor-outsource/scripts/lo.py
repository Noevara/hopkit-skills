"""劳务外包结算：读外包人员名单（姓名、岗位、供应商、计费方式、单价、合同起止、状态）、
考勤工时（姓名、日期、工时、加班工时）和可选的结算单/发票（供应商、期间、结算金额、发票号、
发票金额），按时薪 / 月薪 / 计件算每人每月应结，按人、按供应商、按月份汇总，和结算单、发票
三方对账，标合同到期、月工时超 174 小时、名单外人员、离职仍有工时、单价缺失。
出结算台账、对账差异表、预警清单三个 Excel。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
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

DISCLAIM = ("结算只能按名单和考勤表算：单价、计费方式以外包合同为准，工时以双方确认的考勤为准，"
            "发票和结算单以供应商开具的为准；差异要找供应商对账，不是改表就完事。")

CENT = Decimal("0.01")
MONTH_HOURS = Decimal("174")   # 月标准工时：21.75 天 × 8 小时
OT_RATE = Decimal("1.5")       # 加班系数
EXPIRE_DAYS = 30               # 合同到期前多少天提醒

# ---------- 表头 ----------

WORKER_ALIASES = {
    "name": ("姓名", "人员姓名", "员工姓名", "外包人员", "人员", "名字", "人员名单", "姓名全称"),
    "job": ("岗位", "职位", "工种", "职务", "岗位名称", "岗位类别"),
    "vendor": ("供应商", "外包公司", "服务商", "人力公司", "供应商名称", "劳务公司", "外包单位"),
    "mode": ("计费方式", "结算方式", "计费类型", "计价方式", "计薪方式", "结算类型", "计费模式", "结算模式"),
    "price": ("单价", "单价元", "时薪", "月薪", "计件单价", "标准单价", "价格", "单价（元）"),
    "start": ("合同开始", "合同起始", "合同起始日", "开始日期", "入职日期", "合同开始日期", "起算日"),
    "end": ("合同结束", "合同终止", "合同到期", "结束日期", "合同结束日期", "到期日", "止算日"),
    "status": ("状态", "在职状态", "是否在职", "人员状态", "合同状态", "用工状态"),
}
WORKER_ORDER = ["name", "job", "vendor", "mode", "price", "start", "end", "status"]
WORKER_NAME = {"name": "姓名", "job": "岗位", "vendor": "供应商", "mode": "计费方式",
               "price": "单价", "start": "合同开始", "end": "合同结束", "status": "状态"}

TS_ALIASES = {
    "name": ("姓名", "人员姓名", "员工姓名", "外包人员", "人员", "名字"),
    "date": ("日期", "考勤日期", "工作日期", "出勤日期", "时间", "务工日期"),
    "hours": ("工时", "正常工时", "工作时长", "出勤工时", "小时数", "工时数", "小时"),
    "ot": ("加班工时", "加班时长", "加班小时", "加班", "延时工时", "延时"),
    "note": ("备注", "说明", "注释"),
}
TS_ORDER = ["name", "date", "hours", "ot", "note"]
TS_NAME = {"name": "姓名", "date": "日期", "hours": "工时", "ot": "加班工时", "note": "备注"}

INV_ALIASES = {
    "vendor": ("供应商", "外包公司", "服务商", "供应商名称", "劳务公司", "外包单位"),
    "period": ("结算期间", "期间", "月份", "结算月份", "所属期间", "账期", "结算期"),
    "settle_amt": ("结算金额", "结算价", "应付金额", "结算款", "对账金额", "结算总额"),
    "inv_no": ("发票号", "发票号码", "发票编号", "票据号", "发票代码号"),
    "inv_amt": ("发票金额", "开票金额", "价税合计", "含税金额", "发票总额"),
    "inv_date": ("开票日期", "开票时间", "发票日期", "开具日期"),
}
INV_ORDER = ["vendor", "period", "settle_amt", "inv_no", "inv_amt", "inv_date"]
INV_NAME = {"vendor": "供应商", "period": "结算期间", "settle_amt": "结算金额",
            "inv_no": "发票号", "inv_amt": "发票金额", "inv_date": "开票日期"}

QTY_ALIASES = {
    "name": ("姓名", "人员姓名", "员工姓名", "外包人员", "人员", "名字"),
    "period": ("期间", "月份", "结算期间", "所属期间", "日期", "统计周期"),
    "qty": ("数量", "件数", "产量", "完成数量", "计件数量", "完成件数"),
}
QTY_ORDER = ["name", "period", "qty"]
QTY_NAME = {"name": "姓名", "period": "期间", "qty": "数量"}

MODE_HOUR = ("时薪", "小时", "计时", "按小时", "工时", "钟点", "时")
MODE_MONTH = ("月薪", "按月", "包月", "月工", "固定月")
MODE_PIECE = ("计件", "按件", "件计", "按量", "件数")

ST_OFF = ("离职", "已离职", "退出", "离场", "停用", "解除", "终止")
ST_ON = ("在职", "在岗", "正常", "有效", "在册", "续签")

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
PERIOD_RE = re.compile(r"^(\d{4})\s*[-/.年]\s*(\d{1,2})\s*月?$")
EXCEL_EPOCH = date(1899, 12, 30)


# ---------- 工具 ----------

def norm(h):
    s = str(h if h is not None else "").replace("　", " ").strip().lower()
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


def score_worker(cols):
    if "name" not in cols:
        return -1
    if not any(k in cols for k in ("mode", "price")):
        return -1
    return (len(cols) + (3 if "vendor" in cols else 0) + (3 if "mode" in cols else 0)
            + (3 if "price" in cols else 0) + (2 if "start" in cols else 0)
            + (2 if "end" in cols else 0))


def score_ts(cols):
    if not all(k in cols for k in ("name", "date", "hours")):
        return -1
    return len(cols) + (2 if "ot" in cols else 0) + 3


def score_inv(cols):
    if "vendor" not in cols or "period" not in cols:
        return -1
    if not any(k in cols for k in ("settle_amt", "inv_amt")):
        return -1
    return len(cols) + (3 if "inv_no" in cols else 0)


def score_qty(cols):
    if "name" not in cols or "qty" not in cols:
        return -1
    if "period" not in cols:
        return -1
    return len(cols) + 4


def find_header(rows, aliases, order, scorer):
    best = (-1, None, {})
    for i, r in enumerate(rows[:20]):
        cols = detect_columns(r or [], aliases, order)
        sc = scorer(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


def open_book(f):
    if f.suffix.lower() == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        out = []
        for name in wb.sheetnames:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if rows:
                out.append((name, rows[:30000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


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


def parse_period(v):
    if v is None:
        return None
    if isinstance(v, datetime):
        return f"{v.year:04d}-{v.month:02d}"
    if isinstance(v, date):
        return f"{v.year:04d}-{v.month:02d}"
    s = str(v).strip()
    m = PERIOD_RE.match(s)
    if m:
        try:
            mm = int(m.group(2))
        except ValueError:
            return None
        return f"{int(m.group(1)):04d}-{mm:02d}" if 1 <= mm <= 12 else None
    d = parse_date(s)
    if d:
        return f"{d.year:04d}-{d.month:02d}"
    m = re.search(r"(\d{4})\s*[-/.年]\s*(\d{1,2})", s)
    if m:
        mm = int(m.group(2))
        return f"{int(m.group(1)):04d}-{mm:02d}" if 1 <= mm <= 12 else None
    return None


def to_dec(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, Decimal):
        return v
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip()
    for ch in ("￥", "¥", "元", "RMB", "rmb", ",", "，", " ", "　"):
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


def num(x):
    s = f"{x:f}"
    if "." in s:
        s = s.rstrip("0").rstrip(".")
    return s or "0"


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(CENT, rounding=ROUND_HALF_UP)


def dsum(xs):
    return q(sum(xs, Decimal("0")))


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def fmt_d(d):
    return "" if d is None else d.isoformat()


def mode_of(v):
    s = norm(v)
    if not s:
        return None
    for k in MODE_PIECE:
        if k in s:
            return "piece"
    for k in MODE_MONTH:
        if k in s:
            return "month"
    for k in MODE_HOUR:
        if k in s:
            return "hour"
    return None


def status_of(v):
    s = norm(v)
    if not s:
        return "在职"
    for k in ST_OFF:
        if k in s:
            return "离职"
    for k in ST_ON:
        if k in s:
            return "在职"
    return s


MODE_LABEL = {"hour": "时薪", "month": "月薪", "piece": "计件", None: "认不出"}


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


def print_table(head, rows):
    widths = [max([dw(h)] + [dw(r[i]) for r in rows]) for i, h in enumerate(head)]
    print("  ".join(pad(h, widths[i]) for i in range(len(head))))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+", str(v)))))
                       for i, v in enumerate(r)))


# ---------- 解析 ----------

def parse_workers(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        name = str(g("name") or "").strip()
        if name.startswith(("合计", "小计", "总计")):
            continue
        out.append({"row": i + 1, "name": name, "job": str(g("job") or "").strip(),
                    "vendor": str(g("vendor") or "").strip() or "（未填供应商）",
                    "mode_raw": str(g("mode") or "").strip(), "mode": mode_of(g("mode")),
                    "price": to_dec(g("price")), "price_raw": g("price"),
                    "start": parse_date(g("start")), "end": parse_date(g("end")),
                    "status": status_of(g("status")),
                    "start_raw": g("start"), "end_raw": g("end")})
    return out


def parse_ts(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        name = str(g("name") or "").strip()
        if name.startswith(("合计", "小计", "总计")):
            continue
        out.append({"row": i + 1, "name": name, "date": parse_date(g("date")),
                    "date_raw": g("date"), "hours": to_dec(g("hours")),
                    "ot": to_dec(g("ot")), "note": str(g("note") or "").strip()})
    return out


def parse_inv(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        vendor = str(g("vendor") or "").strip()
        if vendor.startswith(("合计", "小计", "总计")):
            continue
        out.append({"row": i + 1, "vendor": vendor, "period": parse_period(g("period")),
                    "period_raw": g("period"), "settle_amt": to_dec(g("settle_amt")),
                    "inv_no": str(g("inv_no") or "").strip(), "inv_amt": to_dec(g("inv_amt")),
                    "inv_date": parse_date(g("inv_date"))})
    return out


def parse_qty(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        name = str(g("name") or "").strip()
        if name.startswith(("合计", "小计", "总计")):
            continue
        out.append({"row": i + 1, "name": name, "period": parse_period(g("period")),
                    "period_raw": g("period"), "qty": to_dec(g("qty"))})
    return out


# ---------- 计算 ----------

def amount_of(mode, price, hours, ot, qty, opt):
    """返回 (应结金额或 None, 算式说明)"""
    if price is None:
        return None, "单价缺失"
    if mode == "hour":
        amt = hours * price + ot * price * opt["ot_rate"]
        txt = f"{num(hours)}h × {money(price)}"
        if ot:
            txt += f" + {num(ot)}h × {money(price)} × {num(opt['ot_rate'])}"
        return q(amt), txt
    if mode == "month":
        hourly = price / opt["month_hours"]
        lack = max(opt["month_hours"] - hours, Decimal("0"))
        ded = q(price * lack / opt["month_hours"]) if opt["absence"] else Decimal("0.00")
        otpay = q(ot * hourly * opt["ot_rate"])
        amt = q(price - ded + otpay)
        txt = f"月薪 {money(price)}"
        if ded:
            txt += f" − 缺勤 {num(lack)}h × {money(q(hourly))}"
        if ot:
            txt += f" + 加班 {num(ot)}h × {money(q(hourly))} × {num(opt['ot_rate'])}"
        return amt, txt
    if mode == "piece":
        if qty is None:
            return None, "缺计件数量"
        return q(qty * price), f"{num(qty)} 件 × {money(price)}"
    return None, "计费方式认不出"


def settle_core(workers, trows, irows, qrows, opt):
    problems, warns, excluded = [], [], []
    wmap = {}
    for w in workers:
        if w["name"]:
            wmap.setdefault(w["name"], w)
        else:
            problems.append({"lv": "✘", "row": w["row"], "who": "（空）",
                             "what": "人员名单里有一行没写姓名",
                             "fix": "补上姓名；没姓名的行不会参与结算"})

    # 工时逐行校验
    good = []
    for t in trows:
        name, d, h, ot = t["name"], t["date"], t["hours"], t["ot"]
        bad = False
        if not name:
            problems.append({"lv": "✘", "row": t["row"], "who": "（空）",
                             "what": "考勤记录没写姓名", "fix": "补上姓名，否则无法归属"})
            continue
        if d is None:
            problems.append({"lv": "✘", "row": t["row"], "who": name,
                             "what": f"日期认不出：{t['date_raw'] if t['date_raw'] is not None else '（空）'}",
                             "fix": "改成 2026-10-15、2026/10/15、2026年10月15日、20261015 或 Excel 日期"})
            bad = True
        if h is None:
            problems.append({"lv": "⚠", "row": t["row"], "who": name,
                             "what": "工时为空，按 0 计", "fix": "补上工时；休息日不要留空行"})
            t["hours"] = Decimal("0")
            h = Decimal("0")
        elif h < 0:
            problems.append({"lv": "✘", "row": t["row"], "who": name,
                             "what": f"工时为负：{num(h)}",
                             "fix": "工时写正数，扣减另用单独一行注明；负数不计入结算"})
            bad = True
        elif h > 24:
            problems.append({"lv": "✘", "row": t["row"], "who": name,
                             "what": f"单日工时 {num(h)} 小时，超过 24 小时",
                             "fix": "确认是不是把两天并成一行、或者小数点写错了；先按原数结算，"
                                    "但这条一定会被财务打回"})
        if ot is not None and ot < 0:
            problems.append({"lv": "✘", "row": t["row"], "who": name,
                             "what": f"加班工时为负：{num(ot)}",
                             "fix": "加班工时写正数，调休扣减单独注明；这一行加班按 0 计"})
            t["ot"] = Decimal("0")
        w = wmap.get(name)
        if w is None:
            problems.append({"lv": "✘", "row": t["row"], "who": name,
                             "what": "名单外人员：考勤表里有，人员名单里没有",
                             "fix": "确认是哪个供应商的人，补进人员名单（带单价和合同期）；"
                                    "没补之前不计入结算"})
            excluded.append({"row": t["row"], "who": name, "month": f"{d.year:04d}-{d.month:02d}" if d else "",
                             "hours": h, "why": "名单外人员"})
            bad = True
        elif d and ((w["start"] and d < w["start"]) or (w["end"] and d > w["end"])):
            rng = f"{fmt_d(w['start']) or '—'} 至 {fmt_d(w['end']) or '—'}"
            problems.append({"lv": "✘", "row": t["row"], "who": name,
                             "what": f"日期 {fmt_d(d)} 在合同期外（合同 {rng}）",
                             "fix": "核对合同起止或这一行日期；合同期外的工时不计入结算，"
                                    "确实要做的话先签补充协议"})
            excluded.append({"row": t["row"], "who": name,
                             "month": f"{d.year:04d}-{d.month:02d}", "hours": h,
                             "why": f"合同期外（{rng}）"})
            bad = True
        if not bad:
            good.append(t)

    # 同一人同一天重复
    seen = {}
    for t in good:
        seen.setdefault((t["name"], t["date"]), []).append(t["row"])
    for (name, d), rws in seen.items():
        if len(rws) > 1:
            for r in rws:
                problems.append({"lv": "✘", "row": r, "who": name,
                                 "what": f"{fmt_d(d)} 有 {len(rws)} 条记录（第 "
                                         f"{'、'.join(map(str, rws))} 行）",
                                 "fix": "同一人同一天正常只有一条；两条都计入结算，确认是重复填报还是"
                                        "分时段记录，重复的删掉一条再跑"})

    # 按月归集
    buckets = {}
    for t in good:
        key = (t["name"], f"{t['date'].year:04d}-{t['date'].month:02d}")
        b = buckets.setdefault(key, {"hours": Decimal("0"), "ot": Decimal("0"), "rows": 0})
        b["hours"] += t["hours"] or Decimal("0")
        b["ot"] += t["ot"] or Decimal("0")
        b["rows"] += 1

    qty_map = {}
    for r in qrows:
        if r["qty"] is not None and r["period"]:
            qty_map[(r["name"], r["period"])] = qty_map.get((r["name"], r["period"]), Decimal("0")) + r["qty"]

    # 每人每月应结
    people = []
    months = set()
    done = set()
    for w in workers:
        if not w["name"]:
            continue
        name = w["name"]
        if name in done:
            problems.append({"lv": "✘", "row": w["row"], "who": name,
                             "what": "人员在名单里出现了不止一次",
                             "fix": "同一人只能有一行；重名要在姓名后加部门或工号区分，"
                                    "否则第二次出现的那行不会结算"})
            continue
        done.add(name)
        wmonths = {m for (n, m) in buckets if n == name}
        qmonths = {m for (n, m) in qty_map if n == name}
        if w["mode"] == "piece":
            wmonths |= qmonths
            if not qmonths and wmonths:
                warns.append({"lv": "✘", "type": "计件缺数量", "who": name, "period": "",
                              "what": "计件人员只有工时记录，没有数量数据",
                              "fix": "计件按「数量 × 单价」结算，另给一张数量表（姓名、期间、数量），"
                                     "用 --piece 指过去；或者改成时薪"})
        if w["price"] is None:
            warns.append({"lv": "✘", "type": "单价缺失", "who": name, "period": "",
                          "what": f"计费方式「{w['mode_raw'] or '（空）'}」，但单价空着",
                          "fix": "按外包合同补单价；单价缺失的人不计入结算，台账里单列"})
        for m in sorted(wmonths):
            b = buckets.get((name, m), {"hours": Decimal("0"), "ot": Decimal("0"), "rows": 0})
            qty = qty_map.get((name, m))
            amt, txt = amount_of(w["mode"], w["price"], b["hours"], b["ot"], qty, opt)
            months.add(m)
            if amt is None:
                excluded.append({"row": "", "who": name, "month": m,
                                 "hours": b["hours"] + b["ot"], "why": txt})
                continue
            people.append({"name": name, "job": w["job"], "vendor": w["vendor"],
                           "month": m, "mode": w["mode"], "mode_label": MODE_LABEL.get(w["mode"], "认不出"),
                           "price": w["price"], "hours": b["hours"], "ot": b["ot"],
                           "qty": qty, "amount": amt, "calc": txt,
                           "status": w["status"], "start": w["start"], "end": w["end"]})
            if b["hours"] + b["ot"] > opt["month_hours"]:
                warns.append({"lv": "⚠", "type": "月工时超限", "who": name, "period": m,
                              "what": f"月工时 {b['hours']:.2f} + 加班 {b['ot']:.2f} = "
                                      f"{b['hours'] + b['ot']:.2f} 小时，超过 {opt['month_hours']:g} 小时",
                              "fix": "综合工时制下这是加班，要算加班费或者安排调休；"
                                     "长期超 174 小时要重新评估人数"})
            if w["status"] == "离职" and b["rows"]:
                warns.append({"lv": "✘", "type": "离职人员仍有工时", "who": name, "period": m,
                              "what": f"状态是离职，{m} 仍记了 {b['hours']:.2f} 小时 + 加班 {b['ot']:.2f} 小时",
                              "fix": "确认是离职前的工时（可以结）还是离职后还在干（要补协议）；"
                                     "离职日期之后的不该结算"})

    # 合同到期
    today = opt["today"]
    for w in workers:
        if not w["name"] or not w["end"]:
            continue
        days = (w["end"] - today).days
        if days < 0 and w["status"] == "在职":
            warns.append({"lv": "✘", "type": "合同已到期", "who": w["name"], "period": fmt_d(w["end"]),
                          "what": f"合同已于 {fmt_d(w['end'])} 到期（{-days} 天前），状态还是在职",
                          "fix": "续签或换人；到期后的工时按合同期外处理，结算前先补协议"})
        elif 0 <= days <= opt["expire_days"]:
            warns.append({"lv": "⚠", "type": "合同将到期", "who": w["name"], "period": fmt_d(w["end"]),
                          "what": f"合同 {fmt_d(w['end'])} 到期，还有 {days} 天",
                          "fix": "提前和供应商确认续签或退场，别让工时断在合同缝里"})

    # 汇总
    by_vendor, by_month = {}, {}
    for p in people:
        v = by_vendor.setdefault(p["vendor"], {"n": set(), "amount": Decimal("0"),
                                               "hours": Decimal("0"), "ot": Decimal("0"),
                                               "per_month": {}})
        v["n"].add(p["name"])
        v["amount"] += p["amount"]
        v["hours"] += p["hours"]
        v["ot"] += p["ot"]
        pm = v["per_month"].setdefault(p["month"], {"n": set(), "amount": Decimal("0"),
                                                    "hours": Decimal("0"), "ot": Decimal("0")})
        pm["n"].add(p["name"])
        pm["amount"] += p["amount"]
        pm["hours"] += p["hours"]
        pm["ot"] += p["ot"]
        m = by_month.setdefault(p["month"], {"n": set(), "amount": Decimal("0"),
                                             "hours": Decimal("0"), "ot": Decimal("0")})
        m["n"].add(p["name"])
        m["amount"] += p["amount"]
        m["hours"] += p["hours"]
        m["ot"] += p["ot"]

    for v in by_vendor.values():
        for pm in v["per_month"].values():
            pm["amount"] = q(pm["amount"])
        v["amount"] = q(v["amount"])
    for m in by_month.values():
        m["amount"] = q(m["amount"])

    due_map = {}
    for p in people:
        due_map[(p["vendor"], p["month"])] = due_map.get((p["vendor"], p["month"]), Decimal("0")) + p["amount"]
    due_map = {k: q(v) for k, v in due_map.items()}

    # 对账
    inv_map, inv_nos = {}, {}
    for r in irows:
        key = (r["vendor"], r["period"])
        e = inv_map.setdefault(key, {"settle": Decimal("0"), "inv": Decimal("0"),
                                     "nos": [], "rows": []})
        e["settle"] += r["settle_amt"] or Decimal("0")
        e["inv"] += r["inv_amt"] or Decimal("0")
        if r["inv_no"]:
            e["nos"].append(r["inv_no"])
            inv_nos[r["inv_no"]] = inv_nos.get(r["inv_no"], 0) + 1
        e["rows"].append(r["row"])

    keys = sorted(set(due_map) | set(inv_map), key=lambda k: (k[1] or "", k[0]))
    recon = []
    for key in keys:
        vendor, period = key
        due = due_map.get(key, Decimal("0.00"))
        e = inv_map.get(key)
        settle = q(e["settle"]) if e else Decimal("0.00")
        inv = q(e["inv"]) if e else Decimal("0.00")
        nos = e["nos"] if e else []
        d1, d2, d3 = q(due - settle), q(settle - inv), q(due - inv)
        notes = []
        status = "✔ 一致"
        if e is None:
            status = "⚠ 未结算"
            notes.append("有应结金额但没有结算单和发票：供应商还没开单，或者漏记了")
        elif not due:
            status = "⚠ 无对应应结"
            notes.append("有结算单/发票，但台账里没有这个供应商这个月的应结：人名或月份对不上？")
        else:
            if d1:
                notes.append(f"应结和结算单差 {money(d1)}")
            if d2:
                notes.append(f"结算金额和发票金额差 {money(d2)}（发票金额与结算金额不符）")
            if d1 or d2:
                status = "⚠ 有差异"
        dup = [n for n in nos if inv_nos.get(n, 0) > 1]
        if dup:
            status = "✘ 发票号重复"
            notes.append("发票号 " + "、".join(sorted(set(dup))) + " 在多行出现：同一张发票别重复入账")
        recon.append({"vendor": vendor, "period": period, "due": due, "settle": settle,
                      "inv": inv, "nos": "、".join(nos), "d1": d1, "d2": d2, "d3": d3,
                      "status": status, "note": "；".join(notes) or "三方金额对得上"})
        if status == "⚠ 未结算":
            warns.append({"lv": "⚠", "type": "未结算/未开票", "who": vendor, "period": period or "",
                          "what": f"应结 {money(due)}，没有结算单和发票",
                          "fix": "月底前催供应商开单；没开票的应结挂账，不要直接付款"})
        elif status == "⚠ 无对应应结":
            warns.append({"lv": "✘", "type": "结算无对应人员", "who": vendor, "period": period or "",
                          "what": f"结算 {money(settle)}、发票 {money(inv)}，台账里没有应结",
                          "fix": "核对供应商名称和月份写法；也可能这几个人没进名单"})
        elif status == "✘ 发票号重复":
            warns.append({"lv": "✘", "type": "发票号重复", "who": vendor, "period": period or "",
                          "what": "发票号重复：" + "、".join(sorted(set(dup))),
                          "fix": "一张发票只能对一次账；重复入账要红冲或换票"})

    # 排序
    order = {"✘": 0, "⚠": 1, "·": 2}
    warns.sort(key=lambda x: (order.get(x["lv"], 3), x["type"], x["who"]))
    problems.sort(key=lambda x: (order.get(x["lv"], 3), x["row"]))
    people.sort(key=lambda p: (p["month"], p["vendor"], p["name"]))

    total = dsum(p["amount"] for p in people)
    return {"people": people, "by_vendor": by_vendor, "by_month": by_month,
            "excluded": excluded, "recon": recon, "warns": warns, "problems": problems,
            "months": sorted(months), "total": total,
            "n_people": len({p["name"] for p in people}),
            "n_person_month": len(people)}


# ---------- Excel ----------

def _styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B0B0B0")
    return {
        "head": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "gray": PatternFill("solid", fgColor="EDEDED"),
        "box": Border(left=thin, right=thin, top=thin, bottom=thin),
        "center": Alignment(horizontal="center", vertical="center"),
        "wrap": Alignment(vertical="top", wrap_text=True),
    }


def write_sheet(ws, title, note, head, rows, widths, fills=None):
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter
    st = _styles()
    ws.append([title])
    ws["A1"].font = Font(bold=True, size=12)
    if note:
        ws.append([note])
        ws.cell(ws.max_row, 1).alignment = st["wrap"]
        ws.merge_cells(start_row=ws.max_row, start_column=1, end_row=ws.max_row, end_column=len(head))
    ws.append(head)
    hr = ws.max_row
    for j in range(1, len(head) + 1):
        c = ws.cell(hr, j)
        c.font = Font(bold=True)
        c.fill = st["head"]
        c.alignment = st["center"]
        c.border = st["box"]
    for i, row in enumerate(rows):
        ws.append(row)
        r = hr + 1 + i
        for j in range(1, len(head) + 1):
            cell = ws.cell(r, j)
            cell.border = st["box"]
            cell.alignment = st["wrap"]
        f = fills[i] if fills and i < len(fills) else None
        if f:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = st[f]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate
    ws.auto_filter.ref = f"A{hr}:{get_column_letter(len(head))}{hr}"
    return hr


def build_ledger(out, res, meta):
    from openpyxl import Workbook
    wb = Workbook()

    ws = wb.active
    ws.title = "按人"
    rows, fills = [], []
    for p in res["people"]:
        rows.append([p["name"], p["job"], p["vendor"], p["month"], p["mode_label"],
                     float(p["price"]) if p["price"] is not None else None,
                     float(p["hours"]), float(p["ot"]),
                     float(p["qty"]) if p["qty"] is not None else None,
                     float(p["amount"]), p["calc"], p["status"]])
        fills.append("yellow" if p["status"] == "离职" else None)
    write_sheet(ws, f"按人结算（{res['n_person_month']} 人月，合计 {money(res['total'])} 元）",
                meta["note"],
                ["姓名", "岗位", "供应商", "月份", "计费方式", "单价", "正常工时", "加班工时",
                 "计件数量", "应结金额", "算式", "状态"],
                rows, [10, 12, 14, 10, 10, 10, 10, 10, 10, 13, 46, 8], fills)
    for r in range(4, 4 + len(rows)):
        for j in (6, 10):
            ws.cell(r, j).number_format = "#,##0.00"
    tr = 4 + len(rows)
    ws.cell(tr, 1, "合计").font = __import__("openpyxl").styles.Font(bold=True)
    ws.cell(tr, 10, float(res["total"])).font = __import__("openpyxl").styles.Font(bold=True)
    ws.cell(tr, 10).number_format = "#,##0.00"
    for j in range(1, 13):
        ws.cell(tr, j).border = _styles()["box"]

    ws2 = wb.create_sheet("按供应商")
    rows = []
    for v in sorted(res["by_vendor"], key=lambda x: -res["by_vendor"][x]["amount"]):
        d = res["by_vendor"][v]
        pct = (d["amount"] / res["total"] * 100) if res["total"] else Decimal("0")
        rows.append([v, len(d["n"]), float(d["hours"]), float(d["ot"]),
                     float(d["amount"]), f"{pct:.1f}%"])
    rows.append(["合计", res["n_people"], "", "",
                 float(res["total"]), "100.0%"])
    write_sheet(ws2, "按供应商汇总", "同一个供应商的人、工时、应结合计；占比看外包集中度。",
                ["供应商", "人数", "正常工时", "加班工时", "应结金额", "占比"],
                rows, [18, 10, 12, 12, 15, 10], ["green"] if rows else None)
    for r in range(4, 4 + len(rows)):
        ws2.cell(r, 5).number_format = "#,##0.00"

    ws3 = wb.create_sheet("按月")
    rows = []
    for m in sorted(res["by_month"]):
        d = res["by_month"][m]
        rows.append([m, len(d["n"]), float(d["hours"]), float(d["ot"]), float(d["amount"])])
    rows.append(["合计", res["n_people"], "", "", float(res["total"])])
    write_sheet(ws3, "按月汇总", "月份合计：人数按整月去重，跨月的人会在两个月里各算一次。",
                ["月份", "人数", "正常工时", "加班工时", "应结金额"],
                rows, [12, 10, 12, 12, 15], ["green"] if rows else None)
    for r in range(4, 4 + len(rows)):
        ws3.cell(r, 5).number_format = "#,##0.00"

    ws4 = wb.create_sheet("未结算")
    rows = []
    for e in res["excluded"]:
        rows.append([e.get("row") or "", e["who"], e.get("month") or "",
                     float(e["hours"]) if e.get("hours") is not None else "",
                     e["why"], "补齐数据后重跑；这些人不计入上面的合计"])
    write_sheet(ws4, f"未结算记录（{len(rows)} 条）",
                "名单外、合同期外、单价缺失、缺数量、计费方式认不出的记录都列在这里：不是算错，"
                "是数据不全，先补齐。",
                ["行号", "姓名", "月份", "涉及工时", "原因", "怎么处理"],
                rows or [["—", "—", "—", "", "没有未结算记录", "—"]],
                [8, 12, 10, 12, 30, 44], ["yellow"] * len(rows))

    wb.save(str(out))


def build_recon(out, res, meta):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "对账明细"
    rows, fills = [], []
    for r in res["recon"]:
        rows.append([r["vendor"], r["period"] or "", float(r["due"]), float(r["settle"]),
                     float(r["inv"]), r["nos"], float(r["d1"]), float(r["d2"]), float(r["d3"]),
                     r["status"], r["note"]])
        fills.append("red" if r["status"].startswith("✘") else
                     ("yellow" if r["status"].startswith("⚠") else None))
    write_sheet(ws, "三方对账：应结 vs 结算单 vs 发票",
                meta["note"] + "　差异 = 应结 − 结算金额（第一条）、结算金额 − 发票金额（第二条）。"
                "差一分钱也要查：多半是人名、天数或月份对不上。",
                ["供应商", "期间", "应结金额", "结算金额", "发票金额", "发票号",
                 "差1 应结−结算", "差2 结算−发票", "差3 应结−发票", "状态", "说明"],
                rows or [["—", "—", 0, 0, 0, "", 0, 0, 0, "没有结算单数据", "没给结算单/发票就不用对账"]],
                [16, 10, 13, 13, 13, 20, 14, 14, 14, 16, 52], fills)
    for r in range(4, 4 + len(rows)):
        for j in (3, 4, 5, 7, 8, 9):
            ws.cell(r, j).number_format = "#,##0.00"

    ws2 = wb.create_sheet("对账汇总")
    agg = {}
    for r in res["recon"]:
        a = agg.setdefault(r["vendor"], {"due": Decimal("0"), "settle": Decimal("0"),
                                         "inv": Decimal("0"), "bad": 0})
        a["due"] += r["due"]
        a["settle"] += r["settle"]
        a["inv"] += r["inv"]
        if r["status"] != "✔ 一致":
            a["bad"] += 1
    rows = []
    for v in sorted(agg):
        a = agg[v]
        rows.append([v, float(q(a["due"])), float(q(a["settle"])), float(q(a["inv"])),
                     float(q(a["due"] - a["inv"])), a["bad"]])
    tot = [sum(q(agg[v]["due"]) for v in agg), sum(q(agg[v]["settle"]) for v in agg),
           sum(q(agg[v]["inv"]) for v in agg), sum(agg[v]["bad"] for v in agg)]
    rows.append(["合计", float(tot[0]), float(tot[1]), float(tot[2]),
                 float(tot[0] - tot[2]), tot[3]])
    write_sheet(ws2, "按供应商对账汇总", "差异笔数 = 这个供应商有差异或异常的期间数。",
                ["供应商", "应结合计", "结算合计", "发票合计", "应结−发票", "差异笔数"],
                rows, [18, 15, 15, 15, 15, 10], ["green"])
    for r in range(4, 4 + len(rows)):
        for j in (2, 3, 4, 5):
            ws2.cell(r, j).number_format = "#,##0.00"

    wb.save(str(out))


def build_warn(out, res, meta):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "预警清单"
    rows, fills = [], []
    for w in res["warns"]:
        rows.append([w["lv"], w["type"], w["who"], w["period"], w["what"], w["fix"]])
        fills.append("red" if w["lv"] == "✘" else "yellow")
    write_sheet(ws, f"预警清单（{len(rows)} 条）",
                meta["note"] + "　✘ 必须处理（会算错钱或违规）、⚠ 留意（要确认口径）。",
                ["级别", "类型", "对象", "期间", "说明", "建议"],
                rows or [["", "", "", "", "没发现预警", ""]],
                [6, 18, 14, 12, 52, 56], fills)

    ws2 = wb.create_sheet("校验问题")
    rows, fills = [], []
    for p in res["problems"]:
        rows.append([p["row"], p["who"], p["lv"], p["what"], p["fix"]])
        fills.append("red" if p["lv"] == "✘" else "yellow")
    write_sheet(ws2, f"考勤表校验（{len(rows)} 条）",
                "表本身的问题：工时超 24、工时为负、日期在合同期外、同一人同一天重复。"
                "✘ 的记录不进结算，先改表再跑。",
                ["Excel 行号", "姓名", "级别", "问题", "怎么改"],
                rows or [["—", "—", "—", "考勤表没发现问题", "—"]],
                [10, 12, 8, 50, 56], fills)

    ws3 = wb.create_sheet("汇总")
    agg = {}
    for w in res["warns"]:
        a = agg.setdefault(w["type"], {"n": 0, "bad": 0})
        a["n"] += 1
        if w["lv"] == "✘":
            a["bad"] += 1
    rows = [[t, agg[t]["n"], agg[t]["bad"], agg[t]["n"] - agg[t]["bad"]] for t in agg]
    rows.append(["合计", len(res["warns"]), sum(1 for w in res["warns"] if w["lv"] == "✘"),
                 sum(1 for w in res["warns"] if w["lv"] != "✘")])
    write_sheet(ws3, "按类型汇总", "同一类反复出现，多半是流程问题，不是数据问题。",
                ["类型", "条数", "✘ 必须处理", "⚠ 留意"], rows or [["—", 0, 0, 0]],
                [22, 10, 14, 12], ["green"])
    wb.save(str(out))


def build_summary(res, meta):
    print(f"结算月份：{'、'.join(res['months']) or '（无）'}")
    print(f"结算 {res['n_people']} 人、{res['n_person_month']} 人月，应结合计 {money(res['total'])} 元")
    for m in sorted(res["by_month"]):
        d = res["by_month"][m]
        print(f"  {m}：{len(d['n'])} 人，{money(d['amount'])} 元")
    for v in sorted(res["by_vendor"], key=lambda x: -res["by_vendor"][x]["amount"]):
        d = res["by_vendor"][v]
        print(f"  {v}：{len(d['n'])} 人，{money(d['amount'])} 元")
    if res["recon"]:
        bad = [r for r in res["recon"] if r["status"] != "✔ 一致"]
        print(f"对账 {len(res['recon'])} 个供应商月，{len(bad)} 个有差异或异常")
        for r in bad[:6]:
            print(f"  {r['status']} {r['vendor']} {r['period'] or ''}：{r['note']}")
    if res["excluded"]:
        print(f"未结算记录 {len(res['excluded'])} 条（名单外 / 合同期外 / 单价缺失等）")
    print(f"预警 {len(res['warns'])} 条（✘ {sum(1 for w in res['warns'] if w['lv'] == '✘')} 条）；"
          f"考勤表校验 {len(res['problems'])} 条")


# ---------- 命令 ----------

def gather(a):
    main = hk.need_file(a.file, ".xlsx", ".xlsm")
    tabs = []
    pairs = [("main", main)]
    for k in ("workers", "timesheet", "invoices", "piece"):
        p = getattr(a, k, None)
        if p:
            pairs.append((k, hk.need_file(p, ".xlsx", ".xlsm")))
    for label, f in pairs:
        for name, rows in open_book(f):
            tabs.append({"file": f, "sheet": name, "rows": rows, "label": label})
    return main, tabs


def pick(tabs, aliases, order, scorer, prefer=None, name=""):
    best = (-1, None, None, None)
    for t in tabs:
        hrow, cols, sc = find_header(t["rows"], aliases, order, scorer)
        if hrow is None or sc < 0:
            continue
        bonus = 1000 if (prefer and t["label"] == prefer) else 0
        if sc + bonus > best[0]:
            best = (sc + bonus, t, hrow, cols)
    if best[1] is None:
        return None, None, None
    return best[1], best[2], best[3]


def cmd_settle(a):
    f, tabs = gather(a)
    opt = {"ot_rate": to_dec(a.ot_rate) or OT_RATE,
           "month_hours": to_dec(a.month_hours) or MONTH_HOURS,
           "absence": not a.no_absence,
           "today": parse_date(a.today) or date.today(),
           "expire_days": int(a.expire_days)}

    tw, wh, wc = pick(tabs, WORKER_ALIASES, WORKER_ORDER, score_worker, a.workers)
    if tw is None:
        raise hk.UserError("没找到人员名单：表头要有「姓名」和「单价」（或「时薪」「月薪」），"
                           "最好还有「岗位」「供应商」「计费方式」「合同开始」「合同结束」「状态」")
    tt, th, tc = pick(tabs, TS_ALIASES, TS_ORDER, score_ts, a.timesheet)
    if tt is None:
        raise hk.UserError("没找到考勤表：表头要有「姓名」「日期」「工时」三列，加班工时列可选")
    ti, ih, ic = pick(tabs, INV_ALIASES, INV_ORDER, score_inv, a.invoices)
    tq, qh, qc = pick(tabs, QTY_ALIASES, QTY_ORDER, score_qty, a.piece)

    workers = parse_workers(tw["rows"], wh, wc)
    trows = parse_ts(tt["rows"], th, tc)
    irows = parse_inv(ti["rows"], ih, ic) if ti else []
    qrows = parse_qty(tq["rows"], qh, qc) if tq else []
    if not workers:
        raise hk.UserError(f"「{tw['sheet']}」里只有表头，没有人员；先跑 sample 看看表该怎么填")
    if not trows:
        raise hk.UserError(f"「{tt['sheet']}」里只有表头，没有考勤记录；先跑 sample 看看表该怎么填")

    res = settle_core(workers, trows, irows, qrows, opt)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "结算台账.xlsx")
    x2 = hk.new_path(out_dir / "对账差异表.xlsx")
    x3 = hk.new_path(out_dir / "预警清单.xlsx")
    note = (f"数据来源：{f.name}（人员「{tw['sheet']}」、考勤「{tt['sheet']}」"
            + (f"、结算单「{ti['sheet']}」" if ti else "、未提供结算单")
            + (f"、计件「{tq['sheet']}」" if tq else "")
            + f"）；加班系数 {num(opt['ot_rate'])}，月标准工时 {num(opt['month_hours'])} 小时。")
    build_ledger(x1, res, {"note": note})
    build_recon(x2, res, {"note": note})
    build_warn(x3, res, {"note": note})

    print(f"读表：{f.name}")
    print(f"  人员名单「{tw['sheet']}」认出 " + "、".join(WORKER_NAME[r] for r in WORKER_ORDER if r in wc))
    print(f"  考勤工时「{tt['sheet']}」认出 " + "、".join(TS_NAME[r] for r in TS_ORDER if r in tc))
    if ti:
        print(f"  结算单「{ti['sheet']}」" + str(len(irows)) + " 行")
    if tq:
        print(f"  计件数量「{tq['sheet']}」" + str(len(qrows)) + " 行")
    if "mode" not in wc:
        print("⚠ 没认出「计费方式」列：全部按单价和工时猜，结果可能不对")
    build_summary(res, opt)

    hot = [w for w in res["warns"] if w["lv"] == "✘"][:6]
    if hot:
        print("\n最该先处理的：")
        for w in hot:
            print(f"  ✘ {w['type']}：{w['who']}{(' ' + w['period']) if w['period'] else ''}——{w['what']}")

    print("\n已生成：")
    print(f"  {x1}")
    print("    按人、按供应商、按月、未结算")
    print(f"  {x2}")
    print("    对账明细（三方差异）、对账汇总")
    print(f"  {x3}")
    print("    预警清单、考勤表校验、按类型汇总")
    print("\n应结合计 " + money(res["total"]) + " 元；改过表重新跑一次，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    """内置小例子自检：时薪、月薪缺勤、计件、超时、对账、校验算得对不对"""
    print("内置例子自检（劳务外包结算）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def W(name, vendor, mode, price, end="2026-12-31", status="在职", start="2026-01-01", row=0):
        return {"row": row, "name": name, "job": "", "vendor": vendor, "mode_raw": MODE_LABEL[mode],
                "mode": mode, "price": to_dec(price) if price is not None else None, "price_raw": price,
                "start": parse_date(start), "end": parse_date(end), "status": status,
                "start_raw": start, "end_raw": end}

    def T(name, d, h, ot=None, row=0):
        return {"row": row, "name": name, "date": parse_date(d), "date_raw": d,
                "hours": to_dec(h), "ot": to_dec(ot) if ot is not None else None, "note": ""}

    opt = {"ot_rate": OT_RATE, "month_hours": MONTH_HOURS, "absence": True,
           "today": date(2026, 11, 5), "expire_days": 30}

    print("\n例子 1：时薪和加班系数")
    amt, txt = amount_of("hour", Decimal("60"), Decimal("168"), Decimal("8"), None, opt)
    ok(amt == Decimal("10800.00"),
       f"168h × 60 + 8h × 60 × 1.5 = {money(amt)}（应 10,800.00）：{txt}")
    amt2, _ = amount_of("hour", Decimal("60"), Decimal("168"), Decimal("8"), None,
                        dict(opt, ot_rate=Decimal("2")))
    ok(amt2 == Decimal("11040.00"), f"加班系数改成 2.0：{money(amt2)}（应 11,040.00）")

    print("\n例子 2：月薪按月固定，缺勤按比例扣")
    amt, txt = amount_of("month", Decimal("8700"), Decimal("160"), Decimal("6"), None, opt)
    ok(amt == Decimal("8450.00"),
       f"月薪 8700、160h、加班 6h：8700 − 14h×50 + 6h×50×1.5 = {money(amt)}（应 8,450.00）：{txt}")
    amt, _ = amount_of("month", Decimal("10440"), Decimal("176"), Decimal("0"), None, opt)
    ok(amt == Decimal("10440.00"), f"176h 满月不扣：{money(amt)}（应 10,440.00）")
    amt, _ = amount_of("month", Decimal("8700"), Decimal("160"), Decimal("0"), None,
                       dict(opt, absence=False))
    ok(amt == Decimal("8700.00"), f"--no-absence 时不扣缺勤：{money(amt)}（应 8,700.00）")

    print("\n例子 3：计件")
    amt, txt = amount_of("piece", Decimal("12"), Decimal("0"), Decimal("0"), Decimal("1200"), opt)
    ok(amt == Decimal("14400.00"), f"1200 件 × 12 = {money(amt)}（应 14,400.00）：{txt}")
    amt, txt = amount_of("piece", Decimal("12"), Decimal("0"), Decimal("0"), None, opt)
    ok(amt is None and "数量" in txt, "计件没有数量 → 结算不了，明确报「缺计件数量」")

    print("\n例子 4：单价缺失")
    amt, txt = amount_of("hour", None, Decimal("100"), Decimal("0"), None, opt)
    ok(amt is None and "单价" in txt, "单价空着 → 不结算，报「单价缺失」")

    print("\n例子 5：整表跑一遍（名单外、离职仍有工时、合同到期、超 174 小时）")
    ws_ = [W("甲", "A公司", "hour", "60", row=1),
           W("乙", "A公司", "month", "8700", end="2026-11-15", row=2),
           W("丙", "B公司", "piece", "12", row=3),
           W("丁", "B公司", "hour", None, row=4),
           W("戊", "B公司", "hour", "58", end="2026-09-30", status="离职", row=5)]
    ts_ = [T("甲", "2026-09-01", "8", row=10), T("甲", "2026-09-02", "8", row=11),
           T("甲", "2026-09-03", "8", "8", row=12),
           T("乙", "2026-09-01", "8", "6", row=13),
           T("戊", "2026-09-01", "10", row=14),
           T("外协", "2026-09-01", "8", row=15),
           T("丁", "2026-09-01", "8", row=16)]
    qs_ = [{"row": 20, "name": "丙", "period": "2026-09", "period_raw": "2026-09", "qty": Decimal("1200")}]
    r = settle_core(ws_, ts_, [], qs_, opt)
    amap = {p["name"]: p for p in r["people"]}
    ok(len(r["people"]) == 4, f"结算 {len(r['people'])} 人月（甲、乙、丙、戊；丁单价缺失、外协名单外）")
    ok(amap.get("甲", {}).get("amount") == Decimal("2160.00"),
       f"甲：24h × 60 + 8h × 60 × 1.5 = {money(amap.get('甲', {}).get('amount'))}（应 2,160.00）")
    ok(amap["乙"]["amount"] == Decimal("8700.00") - q(Decimal("8700") * 166 / 174) + q(Decimal("6") * (Decimal("8700") / 174) * Decimal("1.5")),
       f"乙：月薪 8700、只记 8h → 缺勤 166h 扣钱、加班 6h 加钱 = {money(amap.get('乙', {}).get('amount'))}")
    ok(amap["丙"]["amount"] == Decimal("14400.00"), f"丙按 1200 件 × 12 = {money(amap.get('丙', {}).get('amount'))}")
    ok(any("名单外" in w["what"] for w in r["problems"]), "名单外人员「外协」→ 报 ✘")
    ok(any(w["type"] == "离职人员仍有工时" for w in r["warns"]), "戊 离职仍有工时 → 报 ✘")
    ok(any(w["type"] == "合同将到期" and "10 天" in w["what"] for w in r["warns"]),
       "乙合同 2026-11-15 到期，今天 2026-11-05 → 还有 10 天，报 ⚠")
    ok(any(w["type"] == "单价缺失" for w in r["warns"]), "丁 单价缺失 → 报 ✘")
    ok(any(e["who"] == "丁" and "单价缺失" in e["why"] for e in r["excluded"]), "丁 进未结算清单")

    print("\n例子 6：考勤表校验（超 24 小时、负工时、合同期外、同一天重复）")
    ts2 = [T("甲", "2026-09-01", "26", row=30),
           T("甲", "2026-09-02", "-4", row=31),
           T("甲", "2026-09-03", "8", row=32),
           T("甲", "2026-09-03", "8", row=33),
           T("甲", "2025-12-31", "8", row=34)]
    r2 = settle_core([W("甲", "A公司", "hour", "60", row=1)], ts2, [], [], opt)
    lv = [p["what"] for p in r2["problems"]]
    ok(any("超过 24 小时" in w for w in lv), "26 小时 → 报 ✘")
    ok(any("工时为负" in w for w in lv), "−4 小时 → 报 ✘ 且不计入")
    ok(any("合同期外" in w for w in lv), "2025-12-31 在合同期外 → 报 ✘ 且不计入")
    ok(any("有 2 条记录" in w for w in lv), "同一人同一天两条 → 报 ✘")
    amap2 = {p["name"]: p for p in r2["people"]}
    ok(amap2["甲"]["hours"] == Decimal("42"),
       f"计入结算的只有 26 + 8 + 8 = {num(amap2['甲']['hours'])} 小时（负数、合同期外不计）")

    print("\n例子 7：三方对账")
    r3 = settle_core([W("甲", "B公司", "hour", "60", row=1)],
                     [T("甲", "2026-09-01", "168", row=10)], [], [], opt)
    inv = [{"row": 1, "vendor": "B公司", "period": "2026-09", "settle_amt": to_dec("10132"),
            "inv_no": "FP-001", "inv_amt": to_dec("9968"), "inv_date": None}]
    r3 = settle_core([W("甲", "B公司", "hour", "60", row=1)],
                     [T("甲", "2026-09-01", "168", row=10)], inv, [], opt)
    rec = r3["recon"][0]
    ok(rec["due"] == Decimal("10080.00"), f"应结 = 168h × 60 = {money(rec['due'])}")
    ok(rec["d1"] == Decimal("-52.00"), f"应结 − 结算 = {money(rec['d1'])}（应 −52.00）")
    ok(rec["d2"] == Decimal("164.00"), f"结算 − 发票 = {money(rec['d2'])}（应 164.00）")
    ok(rec["status"].startswith("⚠"), f"有差异 → 状态「{rec['status']}」")

    print("\n例子 8：发票号重复、未结算")
    inv2 = [{"row": 1, "vendor": "B公司", "period": "2026-09", "settle_amt": to_dec("10080"),
             "inv_no": "FP-1", "inv_amt": to_dec("10080"), "inv_date": None},
            {"row": 2, "vendor": "B公司", "period": "2026-10", "settle_amt": to_dec("10080"),
             "inv_no": "FP-1", "inv_amt": to_dec("10080"), "inv_date": None}]
    r4 = settle_core([W("甲", "B公司", "hour", "60", row=1)],
                     [T("甲", "2026-09-01", "168", row=10), T("甲", "2026-10-01", "168", row=11),
                      T("甲", "2026-11-01", "168", row=12)],
                     inv2, [], opt)
    ok(any(x["status"] == "✘ 发票号重复" for x in r4["recon"]),
       "同一发票号出现两次（9 月和 10 月都写了 FP-1）→ 报 ✘ 发票号重复")
    ok(any(x["status"] == "⚠ 未结算" and x["period"] == "2026-11" for x in r4["recon"]),
       "11 月有应结、结算单里没有 → 报 ⚠ 未结算")
    ok(any(w["type"] == "未结算/未开票" for w in r4["warns"]), "未结算也进预警清单")

    print("\n例子 9：金额精度（Decimal，四舍五入到分）")
    a1, _ = amount_of("hour", Decimal("33.33"), Decimal("1"), Decimal("0"), None, opt)
    a2, _ = amount_of("hour", Decimal("33.33"), Decimal("3"), Decimal("0"), None, opt)
    ok(a1 + a2 == Decimal("133.32"), f"33.33 + 99.99 = {money(a1 + a2)}（不出现 133.32000000000002）")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：时薪、加班系数、月薪缺勤、计件、单价缺失、名单外、离职工时、合同到期、"
          "超 174 小时、考勤校验、三方对账、发票号重复、未结算、金额精度都对。")
    return 0


SPEC = [
    ("张伟", "宏远人力", "安装工", "时薪", 60, "2026-01-01", "2026-12-31", "在职", {(2026, 9): (21, 0), (2026, 10): (22, 8)}),
    ("李静", "宏远人力", "焊工", "时薪", 55, "2026-01-01", "2026-12-31", "在职", {(2026, 9): (20, 0), (2026, 10): (20, 4)}),
    ("王强", "宏远人力", "班组长", "月薪", 8700, "2026-01-01", "2026-12-31", "在职", {(2026, 9): (22, 0), (2026, 10): (20, 6)}),
    ("刘洋", "宏远人力", "普工", "时薪", 50, "2026-01-01", "2026-12-31", "在职", {(2026, 9): (19, 0), (2026, 10): (21, 2)}),
    ("陈刚", "恒信服务", "电工", "时薪", 65, "2026-03-01", "2026-11-15", "在职", {(2026, 9): (22, 0), (2026, 10): (20, 0)}),
    ("赵敏", "恒信服务", "质检员", "月薪", 10440, "2026-01-01", "2026-12-31", "在职", {(2026, 9): (22, 0), (2026, 10): (22, 4)}),
    ("孙丽", "恒信服务", "包装工", "时薪", 58, "2026-01-01", "2026-10-31", "离职", {(2026, 9): (22, 0), (2026, 10): (8, 0)}),
    ("周杰", "恒信服务", "叉车工", "时薪", 60, "2026-01-01", "2026-12-31", "在职", {(2026, 9): (21, 0), (2026, 10): (22, 0)}),
    ("吴磊", "金桥劳务", "装配工", "计件", 12, "2026-01-01", "2026-12-31", "在职", {}),
    ("郑华", "金桥劳务", "包装工", "时薪", 52, "2026-01-01", "2026-12-31", "在职", {(2026, 9): (20, 0), (2026, 10): (19, 3)}),
    ("冯燕", "金桥劳务", "文员", "月薪", 7830, "2026-05-01", "2026-12-31", "在职", {(2026, 9): (21, 0), (2026, 10): (22, 0)}),
    ("何平", "金桥劳务", "搬运工", "时薪", None, "2026-01-01", "2026-12-31", "在职", {(2026, 9): (18, 0), (2026, 10): (18, 0)}),
]

PIECE = [("吴磊", "2026-09", 1200), ("吴磊", "2026-10", 1350)]

INVOICES = [
    ("宏远人力", "2026-09", 35180, "FP-202609-A", 35180, "2026-10-08"),
    ("宏远人力", "2026-10", 37410, "FP-202610-A", 37010, "2026-11-06"),
    ("恒信服务", "2026-09", 42300, "FP-202609-B", 41800, "2026-10-09"),
    ("恒信服务", "2026-10", 35472, "FP-202609-B", 35472, "2026-11-07"),
    ("金桥劳务", "2026-10", 32168, "FP-202610-C", 32168, "2026-11-05"),
]


def month_weekdays(y, m, n):
    d, out = date(y, m, 1), []
    while d.month == m and len(out) < n:
        if d.weekday() < 5:
            out.append(d)
        d += timedelta(days=1)
    return out


def spread_ot(n_days, total):
    out = [0] * n_days
    left, i = int(total), 0
    while left > 0 and i < n_days:
        k = min(2, left)
        out[i] = k
        left -= k
        i += 1
    return out


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "劳务外包结算示例.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "劳务外包结算示例.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()

    ws = wb.active
    ws.title = "人员名单"
    ws["A1"] = "人员名单（示例，12 人 3 家供应商，数字都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    whead = ["姓名", "岗位", "供应商", "计费方式", "单价", "合同开始", "合同结束", "状态"]
    for j, h in enumerate(whead, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, s in enumerate(SPEC, 4):
        vals = [s[0], s[2], s[1], s[3], s[4], s[5], s[6], s[7]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j in (6, 7):
                c.value = parse_date(v)
                c.number_format = "yyyy-mm-dd"
            if j == 5 and v is not None:
                c.number_format = "#,##0.00"
    for j, w in enumerate([10, 12, 14, 10, 10, 13, 13, 8], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("考勤工时")
    ws2["A1"] = "考勤工时（一行一天；加班工时单独一列；金额按工时和单价算，这里不填钱）"
    ws2["A1"].font = Font(bold=True, size=12)
    thead = ["姓名", "日期", "工时", "加班工时", "备注"]
    for j, h in enumerate(thead, 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    rows = []
    for s in SPEC:
        name = s[0]
        for (y, m), (days, ot) in s[8].items():
            ds = month_weekdays(y, m, days)
            ots = spread_ot(len(ds), ot)
            for d, o in zip(ds, ots):
                rows.append((name, d, 8, o if o else None, ""))
    rows.append(("孙丽", date(2026, 11, 2), 8, None, "离职后还记了工时，合同 10-31 已结束"))
    for d, h, note in [(date(2026, 9, 1), 8, ""), (date(2026, 9, 2), 8, ""),
                       (date(2026, 9, 8), 8, "名单里没有这个人"), (date(2026, 9, 8), 8, "同一天又记了一次"),
                       (date(2026, 9, 10), 26, "一天 26 小时"), (date(2026, 9, 11), -4, "负工时")]:
        rows.append(("钱多多", d, h, None, note))
    r = 4
    for rec in rows:
        for j, v in enumerate(rec, 1):
            c = ws2.cell(r, j, v)
            if j == 2:
                c.number_format = "yyyy-mm-dd"
        r += 1
    for j, w in enumerate([10, 12, 9, 11, 34], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A4"

    ws3 = wb.create_sheet("结算单")
    ws3["A1"] = "结算单 / 发票（供应商开来的对账单；故意留了差异和重复发票号）"
    ws3["A1"].font = Font(bold=True, size=12)
    ihead = ["供应商", "结算期间", "结算金额", "发票号", "发票金额", "开票日期"]
    for j, h in enumerate(ihead, 1):
        c = ws3.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, rec in enumerate(INVOICES, 4):
        for j, v in enumerate(rec, 1):
            c = ws3.cell(i, j, v)
            if j in (3, 5):
                c.number_format = "#,##0.00"
            if j == 6:
                c.value = parse_date(v)
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([14, 12, 14, 16, 14, 13], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    ws4 = wb.create_sheet("计件数量")
    ws4["A1"] = "计件数量（计件人员按「数量 × 单价」结算，数据单独一张表）"
    ws4["A1"].font = Font(bold=True, size=12)
    qhead = ["姓名", "期间", "数量"]
    for j, h in enumerate(qhead, 1):
        c = ws4.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, rec in enumerate(PIECE, 4):
        for j, v in enumerate(rec, 1):
            ws4.cell(i, j, v)
    for j, w in enumerate([10, 12, 10], 1):
        ws4.column_dimensions[get_column_letter(j)].width = w

    ws5 = wb.create_sheet("说明")
    ws5["A1"] = "示例数据的预期结果（手算核对用）"
    ws5["A1"].font = Font(bold=True, size=12)
    lines = [
        "12 人 3 家供应商：宏远人力（张伟、李静、王强、刘洋）、恒信服务（陈刚、赵敏、孙丽、周杰）、"
        "金桥劳务（吴磊、郑华、冯燕、何平）。",
        "两个结算月：2026-09、2026-10。加班系数 1.5，月标准工时 174 小时。",
        "宏远人力 9 月应结 35,180：张伟 168h×60=10,080；李静 160h×55=8,800；"
        "王强月薪 8,700（176h 不扣）；刘洋 152h×50=7,600。",
        "宏远人力 10 月应结 37,410：张伟 176h+8h 加班=11,280；李静 160h+4h 加班=9,130；"
        "王强 160h 缺勤 14h 扣 700、加班 6h 加 450=8,450；刘洋 168h+2h 加班=8,550。",
        "恒信服务 9 月应结 42,168：陈刚 11,440；赵敏月薪 10,440（176h）；孙丽 10,208；周杰 10,080。",
        "恒信服务 10 月应结 35,472：陈刚 10,400；赵敏 10,800（176h+4h 加班）；孙丽 3,712（离职前 64h）；周杰 10,560。",
        "金桥劳务 9 月应结 30,280：吴磊 1200 件×12=14,400；郑华 8,320；冯燕月薪 7,830 扣缺勤 6h=7,560；何平单价缺失未结算。",
        "金桥劳务 10 月应结 32,168：吴磊 1350 件×12=16,200；郑华 152h+3h 加班=8,138；冯燕 7,830。",
        "两个月合计应结 212,678 元。",
        "故意留的问题：钱多多名单外（还带 26 小时、负工时、同一天重复）；孙丽离职仍有工时、"
        "11-02 在合同期外；陈刚合同 11-15 到期；8 个人月超 174 小时（张伟 10 月 184h、王强 9 月、陈刚 9 月、"
        "赵敏 9 月和 10 月、孙丽 9 月、周杰 10 月、冯燕 10 月）；"
        "何平单价缺失。",
        "对账：恒信服务 9 月应结 42,168、结算 42,300、发票 41,800（差 132 和 500）；"
        "宏远 10 月发票比结算少 400；恒信 10 月发票号和 9 月重复；金桥 9 月没结算单。",
    ]
    for i, t in enumerate(lines, 3):
        ws5.cell(i, 1, t).alignment = Alignment(wrap_text=True, vertical="top")
        ws5.merge_cells(start_row=i, start_column=1, end_row=i, end_column=6)
        ws5.row_dimensions[i].height = 32
    ws5.column_dimensions["A"].width = 110

    wb.save(str(out))
    print(f"已存：{out}（五张表：人员名单、考勤工时、结算单、计件数量、说明）")
    print("12 人 3 家供应商，2026-09 和 2026-10 两个月工时。")
    print("跑完 settle 应该看到：应结合计 212,678.00 元；9 月 107,628.00、10 月 105,050.00；"
          "宏远 35,180 / 37,410，恒信 42,168 / 35,472，金桥 30,280 / 32,168。")
    print("对账应该看到：恒信 9 月应结 42,168、结算 42,300、发票 41,800（差 132 / 500）；"
          "宏远 10 月发票少 400；恒信 10 月发票号重复；金桥 9 月未结算。")
    print("\n接着跑：settle 劳务外包结算示例.xlsx --today 2026-11-05")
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
        if Decimal("0.1") + Decimal("0.2") != Decimal("0.3"):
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
    p = argparse.ArgumentParser(prog="lo.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("settle", help="算应结、按人/供应商/月汇总、和结算单发票对账")
    c.add_argument("file", help="含人员名单和考勤表的 xlsx（可以四张表放一个文件）")
    c.add_argument("--workers", help="人员名单单独一个文件时指定它")
    c.add_argument("--timesheet", help="考勤工时单独一个文件时指定它")
    c.add_argument("--invoices", help="结算单/发票单独一个文件时指定它")
    c.add_argument("--piece", help="计件数量单独一个文件时指定它（列：姓名、期间、数量）")
    c.add_argument("--ot-rate", default="1.5", help="加班系数，默认 1.5")
    c.add_argument("--month-hours", default="174", help="月标准工时，月薪缺勤按它折算，默认 174")
    c.add_argument("--no-absence", action="store_true", help="月薪不按缺勤扣（默认按缺勤扣）")
    c.add_argument("--expire-days", default=EXPIRE_DAYS, help="合同到期前几天提醒，默认 30")
    c.add_argument("--today", help="按哪天算合同到期（默认今天）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    s.add_parser("check", help="内置小例子自检：时薪、月薪缺勤、计件、对账、校验")
    c = s.add_parser("sample", help="造示例：12 人 3 家供应商 2 个月工时 + 结算单 + 计件数量")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"settle": cmd_settle, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
