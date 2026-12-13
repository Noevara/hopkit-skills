"""ETC 通行费对账：读 ETC 明细（日期、车牌、入口、出口、通行费、优惠金额、实收、流水号）、
发票表（发票号、车牌、所属月份、金额、开票日期）和可选车辆清单（车牌、部门、司机）。
实收为空按 通行费 − 优惠 补算，按车 + 月汇总实收和发票对账，标未开票、多开票和差额；
查发票号重复、车牌不在车辆清单、同车同日通行次数过多、流水号重复、实收和应收不符。
出通行汇总、对账差异、异常清单三份 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import calendar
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

DISCLAIM = ("通行费对账只按表里的明细和发票算：通行费、优惠以 ETC 账单为准，发票以开票系统为准；"
            "差额是账面差，查不清的要回 ETC 平台和发票查验平台核对。")

MAX_DAILY = 6          # 同一辆车同一天超过几次通行要提醒
CENT = Decimal("0.01")

# ---------- 表头 ----------

ETC_ALIASES = {
    "date": ("日期", "通行日期", "交易日期", "扣款日期", "通行时间", "流水日期", "记账日期"),
    "plate": ("车牌", "车牌号", "车牌号码", "号牌", "车牌号牌", "车号", "车辆号牌"),
    "entry": ("入口", "入口站", "入口收费站", "进站", "上站", "入口名称", "驶入站"),
    "exit": ("出口", "出口站", "出口收费站", "出站", "下站", "出口名称", "驶出站"),
    "fee": ("通行费", "通行费金额", "应收金额", "金额", "费额", "交易金额", "通行费用", "通行费（元）"),
    "discount": ("优惠金额", "优惠", "折扣", "减免金额", "折扣金额", "优惠（元）", "减免"),
    "actual": ("实收", "实收金额", "实际金额", "实扣", "扣款金额", "实际收费", "实收（元）", "实付"),
    "serial": ("流水号", "交易流水号", "流水编号", "交易号", "通行流水号", "订单号", "流水"),
    "note": ("备注", "说明", "备注说明"),
}
ETC_ORDER = ["date", "plate", "entry", "exit", "fee", "discount", "actual", "serial", "note"]
ETC_NAME = {"date": "日期", "plate": "车牌", "entry": "入口", "exit": "出口", "fee": "通行费",
            "discount": "优惠金额", "actual": "实收", "serial": "流水号", "note": "备注"}

INV_ALIASES = {
    "no": ("发票号", "发票号码", "发票编号", "发票流水号", "票号"),
    "plate": ("车牌", "车牌号", "车牌号码", "号牌", "车号", "车辆号牌"),
    "month": ("所属月份", "月份", "所属期", "所属月", "账期", "期间", "开票月份", "所属所属月份"),
    "amount": ("金额", "发票金额", "价税合计", "开票金额", "含税金额", "金额（元）", "合计金额"),
    "date": ("开票日期", "日期", "开具日期", "发票日期"),
    "note": ("备注", "说明"),
}
INV_ORDER = ["no", "plate", "month", "amount", "date", "note"]
INV_NAME = {"no": "发票号", "plate": "车牌", "month": "所属月份", "amount": "金额",
            "date": "开票日期", "note": "备注"}

VEH_ALIASES = {
    "plate": ("车牌", "车牌号", "车牌号码", "号牌", "车号", "车辆号牌"),
    "dept": ("部门", "所属部门", "使用部门", "归属部门"),
    "driver": ("司机", "驾驶员", "使用人", "责任人", "车主", "常用司机"),
}
VEH_ORDER = ["plate", "dept", "driver"]
VEH_NAME = {"plate": "车牌", "dept": "部门", "driver": "司机"}

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
MONTH_RE = re.compile(r"(?P<y>20\d{2})\s*[-/.年]\s*(?P<m>\d{1,2})(?!\d)"
                      r"|^(?P<y6>20\d{2})(?P<m6>\d{2})$")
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


def score_etc(cols):
    if not all(k in cols for k in ("date", "plate", "fee")):
        return -1
    if not any(k in cols for k in ("serial", "entry", "exit", "discount", "actual")):
        return -1
    return len(cols) + (3 if "serial" in cols else 0) + (2 if "actual" in cols else 0)


def score_inv(cols):
    if "no" not in cols or "amount" not in cols:
        return -1
    return len(cols) + (3 if "month" in cols else 0) + (2 if "plate" in cols else 0)


def score_veh(cols):
    if "plate" not in cols:
        return -1
    if any(k in cols for k in ("date", "fee", "no", "serial", "amount")):
        return -1
    return len(cols)


def find_header(rows, aliases, order, score):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = score(cols)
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


# ---------- 日期、月份、金额 ----------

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


def parse_month(v):
    """所属月份：2026-11、2026/11、2026年11月、202611、2026-11-01、Excel 日期都认。"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.strftime("%Y-%m")
    if isinstance(v, date):
        return v.strftime("%Y-%m")
    if isinstance(v, (int, float)):
        x = int(v)
        if 190001 <= x <= 210012:
            return f"{x // 100:04d}-{x % 100:02d}"
        d = parse_date(v)
        return d.strftime("%Y-%m") if d else None
    s = str(v).strip()
    if not s:
        return None
    m = MONTH_RE.search(s)
    if not m:
        d = parse_date(s)
        return d.strftime("%Y-%m") if d else None
    y = int(m.group("y") or m.group("y6"))
    mo = int(m.group("m") or m.group("m6"))
    if not 1 <= mo <= 12:
        return None
    return f"{y:04d}-{mo:02d}"


def to_dec(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, Decimal):
        return v
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip()
    for ch in ("￥", "¥", "元", "RMB", "rmb", ",", "，", " ", " ", "　"):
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
    return q(sum(xs, Decimal("0")))


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def fmt_d(d):
    return "" if d is None else d.isoformat()


def norm_plate(v):
    s = unicodedata.normalize("NFKC", str(v or "")).upper()
    return re.sub(r"[\s\-·.．]+", "", s)


# ---------- 解析 ----------

def parse_etc(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        first = str(g("plate") or g("note") or "").strip()
        if first.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        rec = {
            "row": i + 1,
            "date": parse_date(g("date")),
            "plate": norm_plate(g("plate")),
            "entry": str(g("entry") or "").strip(),
            "exit": str(g("exit") or "").strip(),
            "fee": to_dec(g("fee")),
            "discount": to_dec(g("discount")),
            "actual": to_dec(g("actual")),
            "serial": str(g("serial") or "").strip(),
            "note": str(g("note") or "").strip(),
            "raw_date": str(g("date") or "").strip(),
            "raw_fee": g("fee"),
        }
        rec["month"] = rec["date"].strftime("%Y-%m") if rec["date"] else None
        out.append(rec)
    return out


def parse_invoices(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        first = str(g("no") or "").strip()
        if first.startswith(("合计", "小计", "总计")):
            continue
        month = parse_month(g("month"))
        if month is None and g("date") is not None:
            d = parse_date(g("date"))
            month = d.strftime("%Y-%m") if d else None
        out.append({
            "row": i + 1,
            "no": str(g("no") or "").strip(),
            "plate": norm_plate(g("plate")),
            "month": month,
            "amount": to_dec(g("amount")),
            "date": parse_date(g("date")),
            "note": str(g("note") or "").strip(),
            "raw_month": str(g("month") or "").strip(),
        })
    return out


def parse_vehicles(rows, hrow, cols):
    out = {}
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        plate = norm_plate(g("plate"))
        if not plate or plate.startswith(("合计", "小计", "总计")):
            continue
        if plate not in out:
            out[plate] = {"dept": str(g("dept") or "").strip(),
                          "driver": str(g("driver") or "").strip(), "row": i + 1}
    return out


# ---------- 计算 ----------

def analyze(etc, invoices, vehicles, max_daily=MAX_DAILY):
    problems = []

    def add(lv, who, row, what, fix):
        problems.append({"lv": lv, "who": who or "通行", "row": row, "what": what, "fix": fix})

    veh_on = bool(vehicles)
    blank_actual = 0
    mismatch = 0

    serials = {}
    for e in etc:
        e["status"] = []
        ok = True
        if e["date"] is None:
            add("✘", e["plate"] or "通行", e["row"],
                f"日期认不出：{e['raw_date'] or '（空）'}",
                "改成 2026-12-05、2026/12/5、2026年12月5日、20261205 或 Excel 日期")
            ok = False
        if not e["plate"]:
            add("✘", "通行", e["row"], "缺车牌", "补上车牌：按车对账、查次数都靠它")
            ok = False
        if e["fee"] is None:
            add("✘", e["plate"] or "通行", e["row"],
                f"通行费认不出：{e['raw_fee'] if e['raw_fee'] is not None else '（空）'}",
                "只写数字（35 或 35.00），别写「35 元」「约 40」")
            ok = False
        elif e["fee"] < 0:
            add("✘", e["plate"] or "通行", e["row"], f"通行费是 {money(e['fee'])}，不能为负",
                "通行费写正数；红冲、退费单独记，别用负数混在明细里")
            ok = False
        if e["discount"] is not None and e["discount"] < 0:
            add("✘", e["plate"] or "通行", e["row"], f"优惠金额是 {money(e['discount'])}，不能为负",
                "优惠写 0 或正数")
            ok = False
        if e["fee"] is not None and e["discount"] is not None and e["discount"] > e["fee"]:
            add("✘", e["plate"] or "通行", e["row"],
                f"优惠 {money(e['discount'])} 大于通行费 {money(e['fee'])}",
                "核对优惠金额是不是多写了一位；优惠不能超过应收")
            ok = False
        if e["actual"] is not None and e["actual"] < 0:
            add("✘", e["plate"] or "通行", e["row"], f"实收是 {money(e['actual'])}，不能为负",
                "实收写 0 或正数")
            ok = False

        disc = e["discount"] if e["discount"] is not None else Decimal("0")
        if e["fee"] is not None:
            e["due"] = q(e["fee"] - disc)
        else:
            e["due"] = None
        if e["actual"] is None:
            e["receiv"] = e["due"]
            if e["due"] is not None:
                blank_actual += 1
                e["status"].append("实收补算")
        else:
            e["receiv"] = q(e["actual"])
            if e["due"] is not None and e["receiv"] != e["due"]:
                mismatch += 1
                add("⚠", e["plate"] or "通行", e["row"],
                    f"实收 {money(e['receiv'])} 和 通行费−优惠 = {money(e['due'])} 不符，"
                    f"差 {money(e['receiv'] - e['due'])}",
                    "核对 ETC 账单上的实扣金额；常年有折扣的，把优惠金额填上，别直接改实收")
        e["ok"] = ok and e["receiv"] is not None

        if not e["serial"]:
            add("⚠", e["plate"] or "通行", e["row"], "缺流水号",
                "补上 ETC 交易流水号：查重、和平台核对都靠它")
        else:
            serials.setdefault(norm(e["serial"]), []).append(e)

        if veh_on and e["plate"] and e["plate"] not in vehicles:
            e["status"].append("车牌不在清单")

    # 流水号重复
    for _k, es in serials.items():
        if len(es) > 1:
            add("⚠", es[0]["plate"] or "通行", es[0]["row"],
                f"流水号「{es[0]['serial']}」出现 {len(es)} 次（第 "
                f"{'、'.join(str(x['row']) for x in es)} 行）",
                "同一笔通行只该有一条；重复导入的删掉，分段的拆成明细行并注明")

    # 车牌不在车辆清单（按车牌汇总一次）
    if veh_on:
        missing = {}
        for e in etc:
            if e["plate"] and e["plate"] not in vehicles and e["ok"]:
                missing.setdefault(e["plate"], []).append(e)
        for plate, es in missing.items():
            add("⚠", plate, es[0]["row"],
                f"车牌「{plate}」不在车辆清单（{len(es)} 条通行记录，"
                f"实收 {money(dsum(x['receiv'] for x in es))}）",
                "补进车辆清单（车牌、部门、司机），或者核对是不是外单位车辆、临时借用车")

    # 同车同日通行次数
    by_day = {}
    for e in etc:
        if e["ok"] and e["date"] is not None and e["plate"]:
            by_day.setdefault((e["plate"], e["date"]), []).append(e)
    for (plate, day), es in by_day.items():
        if len(es) > max_daily:
            add("⚠", plate, es[0]["row"],
                f"{plate} 在 {day.isoformat()} 通行 {len(es)} 次，超过 {max_daily} 次",
                "核对是不是同一天多次进出高速、班车往返，或者 ETC 被蹭刷；"
                "正常往返多的车，用 --max-daily 调高阈值")

    # 发票校验
    inv_nos = {}
    for v in invoices:
        if not v["no"]:
            add("✘", v["plate"] or "发票", v["row"], "缺发票号",
                "补上发票号码：查重、和开票系统核对都靠它")
        else:
            inv_nos.setdefault(norm(v["no"]), []).append(v)
        if v["amount"] is None:
            add("✘", v["plate"] or "发票", v["row"], "发票金额认不出或为空",
                "只写数字（1200 或 1,200.00）")
        elif v["amount"] == 0:
            add("✘", v["plate"] or "发票", v["row"], "发票金额是 0.00",
                "发票金额不能是 0；作废的发票别放进对账表")
        elif v["amount"] < 0:
            add("·", v["plate"] or "发票", v["row"],
                f"发票金额是负数（{money(v['amount'])}），按红冲发票计入合计",
                "红冲发票单独放一张表更清楚；和蓝票混在一起要注意月份")
        if not v["plate"]:
            add("✘", "发票", v["row"], "缺车牌", "补上车牌：按车对账靠它")
        if v["month"] is None:
            add("✘", v["plate"] or "发票", v["row"],
                f"所属月份认不出：{v['raw_month'] or '（空）'}",
                "写成 2026-11、2026年11月、202611 或 2026-11-01；"
                "只有开票日期的，脚本会按开票日期取月份")
    for _k, vs in inv_nos.items():
        if len(vs) > 1:
            add("⚠", vs[0]["plate"] or "发票", vs[0]["row"],
                f"发票号「{vs[0]['no']}」出现 {len(vs)} 次（第 "
                f"{'、'.join(str(x['row']) for x in vs)} 行）",
                "同一张发票只能出现一次；红冲、重开要在备注写清，别把旧号再录一遍")

    # 按车 + 月汇总
    toll_g, inv_g = {}, {}
    for e in etc:
        if not e["ok"] or not e["plate"] or not e["month"]:
            continue
        k = (e["plate"], e["month"])
        g = toll_g.setdefault(k, {"n": 0, "fee": Decimal("0"), "discount": Decimal("0"),
                                  "receiv": Decimal("0"), "rows": []})
        g["n"] += 1
        g["fee"] = q(g["fee"] + (e["fee"] or Decimal("0")))
        g["discount"] = q(g["discount"] + (e["discount"] or Decimal("0")))
        g["receiv"] = q(g["receiv"] + e["receiv"])
        g["rows"].append(e)
    for v in invoices:
        if not v["plate"] or not v["month"] or v["amount"] is None:
            continue
        k = (v["plate"], v["month"])
        g = inv_g.setdefault(k, {"n": 0, "amount": Decimal("0"), "rows": []})
        g["n"] += 1
        g["amount"] = q(g["amount"] + v["amount"])
        g["rows"].append(v)

    pairs = []
    for k in set(toll_g) | set(inv_g):
        t = toll_g.get(k, {"n": 0, "fee": Decimal("0"), "discount": Decimal("0"),
                           "receiv": Decimal("0"), "rows": []})
        v = inv_g.get(k, {"n": 0, "amount": Decimal("0"), "rows": []})
        diff = q(t["receiv"] - v["amount"])
        if not v["n"]:
            status = "未开票" if t["receiv"] != 0 else "对平"
        elif not t["n"]:
            status = "多开票"
        elif diff > 0:
            status = "未开票"
        elif diff < 0:
            status = "多开票"
        else:
            status = "对平"
        info = vehicles.get(k[0], {}) if veh_on else {}
        pairs.append({"plate": k[0], "month": k[1], "n": t["n"], "fee": t["fee"],
                      "discount": t["discount"], "receiv": t["receiv"],
                      "inv": v["amount"], "inv_n": v["n"], "diff": diff,
                      "status": status, "dept": info.get("dept", ""),
                      "driver": info.get("driver", ""),
                      "row0": t["rows"][0]["row"] if t["rows"] else None,
                      "irow0": v["rows"][0]["row"] if v["rows"] else None})
    rank = {"未开票": 0, "多开票": 1, "对平": 2}
    pairs.sort(key=lambda p: (rank[p["status"]], -abs(p["diff"]), p["plate"], p["month"]))

    for p in pairs:
        label = f"{p['plate']} {p['month']}"
        if p["status"] == "未开票":
            if p["inv_n"]:
                add("⚠", p["plate"], p["irow0"],
                    f"{label} 实收 {money(p['receiv'])}，发票 {money(p['inv'])}，"
                    f"少开 {money(p['diff'])}",
                    "按实收金额补开发票；ETC 月结发票可以和平台账单核对后一起开")
            else:
                add("⚠", p["plate"], p["row0"],
                    f"{label} 实收 {money(p['receiv'])}，没有发票",
                    "整月没开票：核对是不是走个人报销、或者发票开给了别的抬头；补开或说明原因")
        elif p["status"] == "多开票":
            if p["n"]:
                add("⚠", p["plate"], p["row0"],
                    f"{label} 发票 {money(p['inv'])}，实收 {money(p['receiv'])}，"
                    f"多开 {money(-p['diff'])}",
                    "发票比通行多：核对是不是把别的车、别的月份开进来了，或者重复开票")
            else:
                add("⚠", p["plate"], p["irow0"],
                    f"{label} 有发票 {money(p['inv'])}，没有对应的通行记录",
                    "核对车牌、月份是不是写错；确实是本月通行的，把 ETC 明细补齐")

    receiv_total = dsum(e["receiv"] for e in etc if e["ok"])
    inv_total = dsum(p["inv"] for p in pairs)
    diff_total = q(receiv_total - inv_total)
    unpaid = dsum(p["diff"] for p in pairs if p["status"] == "未开票")
    over = dsum(-p["diff"] for p in pairs if p["status"] == "多开票")
    n_ok = sum(1 for p in pairs if p["status"] == "对平")
    n_unpaid = sum(1 for p in pairs if p["status"] == "未开票")
    n_over = sum(1 for p in pairs if p["status"] == "多开票")
    fee_total = dsum(e["fee"] for e in etc if e["ok"] and e["fee"] is not None)
    disc_total = dsum(e["discount"] or Decimal("0") for e in etc if e["ok"])

    order = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: (order[p["lv"]], p["row"] or 0))

    return {
        "rows": etc, "invoices": invoices, "pairs": pairs, "problems": problems,
        "vehicles": vehicles, "veh_on": veh_on,
        "n": len(etc), "n_inv": len(invoices),
        "plates": sorted({e["plate"] for e in etc if e["plate"]}),
        "months": sorted({e["month"] for e in etc if e["month"]}),
        "fee": fee_total, "discount": disc_total, "receiv": receiv_total,
        "inv": inv_total, "diff": diff_total,
        "unpaid": unpaid, "over": over,
        "n_ok": n_ok, "n_unpaid": n_unpaid, "n_over": n_over,
        "blank_actual": blank_actual, "mismatch": mismatch,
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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+", str(v)))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def _head(ws, row, head, fill, border, center):
    from openpyxl.styles import Font
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = fill
        c.alignment = center
        c.border = border


def build_summary_book(out, res, meta):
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
    ws.title = "总览"
    ws.append(["项目", "数值", "说明"])
    _head(ws, 1, ["项目", "数值", "说明"], head_fill, box, center)
    rows = [
        ("通行记录数", res["n"], "ETC 明细的条数"),
        ("车辆数", len(res["plates"]), "明细里出现的车牌"),
        ("月份数", len(res["months"]), "明细里出现的月份"),
        ("通行费合计", float(res["fee"]), "优惠前的通行费"),
        ("优惠合计", float(res["discount"]), "ETC 折扣、减免"),
        ("实收合计", float(res["receiv"]), "实收为空时按 通行费−优惠 补算"),
        ("发票合计", float(res["inv"]), "发票表按车+月汇总"),
        ("差额（实收−发票）", float(res["diff"]), "正数=少开票，负数=多开票"),
        ("对平车月数", res["n_ok"], "实收和发票一致的车牌+月份"),
        ("未开票车月数", res["n_unpaid"], "实收 > 发票"),
        ("多开票车月数", res["n_over"], "发票 > 实收或没有通行"),
        ("未开票金额", float(res["unpaid"]), "少开的合计"),
        ("多开票金额", float(res["over"]), "多开的合计"),
        ("实收补算条数", res["blank_actual"], "实收为空、按 通行费−优惠 算的条数"),
        ("实收不符条数", res["mismatch"], "填了实收但和 通行费−优惠 不等"),
        ("车辆清单", "有" if res["veh_on"] else "没有", "没有清单就不查车牌是否在册"),
    ]
    for i, (k, v, note) in enumerate(rows, 2):
        ws.cell(i, 1, k).border = box
        c = ws.cell(i, 2, v)
        c.border = box
        if isinstance(v, float) or k in ("通行费合计", "优惠合计", "实收合计", "发票合计",
                                         "差额（实收−发票）", "未开票金额", "多开票金额"):
            c.number_format = "#,##0.00"
        ws.cell(i, 3, note).border = box
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 44

    ws2 = wb.create_sheet("按车按月")
    head = ["车牌", "月份", "部门", "司机", "通行次数", "通行费", "优惠金额", "实收",
            "发票金额", "差额（实收−发票）", "状态"]
    ws2.append(head)
    _head(ws2, 1, head, head_fill, box, center)
    for i, p in enumerate(res["pairs"], 2):
        for j, v in enumerate([p["plate"], p["month"], p["dept"], p["driver"], p["n"],
                               float(p["fee"]), float(p["discount"]), float(p["receiv"]),
                               float(p["inv"]), float(p["diff"]), p["status"]], 1):
            c = ws2.cell(i, j, v)
            c.border = box
            if 6 <= j <= 10:
                c.number_format = "#,##0.00"
        fill = None
        if p["status"] == "未开票":
            fill = yellow
        elif p["status"] == "多开票":
            fill = red
        elif p["status"] == "对平":
            fill = green
        if fill:
            for j in range(1, len(head) + 1):
                ws2.cell(i, j).fill = fill
    tr = len(res["pairs"]) + 2
    ws2.cell(tr, 1, "合计").font = Font(bold=True)
    ws2.cell(tr, 5, sum(p["n"] for p in res["pairs"])).font = Font(bold=True)
    for j, val in ((6, res["fee"]), (7, res["discount"]), (8, res["receiv"]),
                   (9, res["inv"]), (10, res["diff"])):
        c = ws2.cell(tr, j, float(val))
        c.number_format = "#,##0.00"
        c.font = Font(bold=True)
    for j in range(1, len(head) + 1):
        ws2.cell(tr, j).fill = green
        ws2.cell(tr, j).border = box
    for j, w in enumerate([14, 10, 12, 10, 10, 12, 11, 12, 12, 16, 10], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A2"

    ws3 = wb.create_sheet("按车")
    head = ["车牌", "部门", "司机", "月份数", "通行次数", "通行费", "优惠金额", "实收",
            "发票金额", "差额（实收−发票）", "未开票月", "多开票月"]
    ws3.append(head)
    _head(ws3, 1, head, head_fill, box, center)
    by_car = {}
    for p in res["pairs"]:
        g = by_car.setdefault(p["plate"], {"months": 0, "n": 0, "fee": Decimal("0"),
                                           "discount": Decimal("0"), "receiv": Decimal("0"),
                                           "inv": Decimal("0"), "unpaid": 0, "over": 0,
                                           "dept": p["dept"], "driver": p["driver"]})
        g["months"] += 1
        g["n"] += p["n"]
        g["fee"] = q(g["fee"] + p["fee"])
        g["discount"] = q(g["discount"] + p["discount"])
        g["receiv"] = q(g["receiv"] + p["receiv"])
        g["inv"] = q(g["inv"] + p["inv"])
        if p["status"] == "未开票":
            g["unpaid"] += 1
        elif p["status"] == "多开票":
            g["over"] += 1
    cars = sorted(by_car.items(), key=lambda kv: (-kv[1]["receiv"], kv[0]))
    for i, (plate, g) in enumerate(cars, 2):
        vals = [plate, g["dept"], g["driver"], g["months"], g["n"], float(g["fee"]),
                float(g["discount"]), float(g["receiv"]), float(g["inv"]),
                float(q(g["receiv"] - g["inv"])), g["unpaid"], g["over"]]
        for j, v in enumerate(vals, 1):
            c = ws3.cell(i, j, v)
            c.border = box
            if 6 <= j <= 10:
                c.number_format = "#,##0.00"
    tr = len(cars) + 2
    ws3.cell(tr, 1, "合计").font = Font(bold=True)
    for j, val in ((5, sum(g["n"] for _, g in cars)), (6, res["fee"]), (7, res["discount"]),
                   (8, res["receiv"]), (9, res["inv"]), (10, res["diff"]),
                   (11, res["n_unpaid"]), (12, res["n_over"])):
        c = ws3.cell(tr, j, float(val) if isinstance(val, Decimal) else val)
        if j >= 6:
            c.number_format = "#,##0.00"
        c.font = Font(bold=True)
    for j in range(1, len(head) + 1):
        ws3.cell(tr, j).fill = green
        ws3.cell(tr, j).border = box
    for j, w in enumerate([14, 12, 10, 9, 10, 12, 11, 12, 12, 16, 10, 10], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    ws3.freeze_panes = "A2"

    wb.save(str(out))
    return len(res["pairs"])


def build_diff_book(out, res, meta):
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
    ws.append([f"按车 + 月对账（实收 − 发票；正数=少开票，负数=多开票）　"
               f"数据：{meta['src']}"])
    ws["A1"].font = Font(bold=True, size=12)
    head = ["车牌", "月份", "部门", "司机", "通行次数", "实收", "发票金额", "发票张数",
            "差额（实收−发票）", "状态", "怎么处理"]
    ws.append(head)
    _head(ws, 2, head, head_fill, box, center)
    for i, p in enumerate(res["pairs"], 3):
        if p["status"] == "未开票":
            fix = ("补开发票" if p["inv_n"] else "整月没开票，核对抬头和报销方式后补开")
        elif p["status"] == "多开票":
            fix = ("核对发票是不是开多了或开错车" if p["n"] else "有票无通行，核对车牌和月份")
        else:
            fix = "对平"
        vals = [p["plate"], p["month"], p["dept"], p["driver"], p["n"], float(p["receiv"]),
                float(p["inv"]), p["inv_n"], float(p["diff"]), p["status"], fix]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            c.border = box
            if 6 <= j <= 9:
                c.number_format = "#,##0.00"
        if p["status"] == "未开票":
            fill = yellow
        elif p["status"] == "多开票":
            fill = red
        else:
            fill = green
        for j in range(1, len(head) + 1):
            ws.cell(i, j).fill = fill
    tr = len(res["pairs"]) + 3
    ws.cell(tr, 1, "合计").font = Font(bold=True)
    ws.cell(tr, 5, sum(p["n"] for p in res["pairs"])).font = Font(bold=True)
    for j, val in ((6, res["receiv"]), (7, res["inv"]), (8, res["n_inv"]), (9, res["diff"])):
        c = ws.cell(tr, j, float(val) if isinstance(val, Decimal) else val)
        if j != 8:
            c.number_format = "#,##0.00"
        c.font = Font(bold=True)
    for j in range(1, len(head) + 1):
        ws.cell(tr, j).fill = green
        ws.cell(tr, j).border = box
    for j, w in enumerate([14, 10, 12, 10, 10, 13, 13, 10, 16, 10, 30], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"

    ws2 = wb.create_sheet("发票明细")
    head2 = ["发票号", "车牌", "所属月份", "发票金额", "开票日期", "该车月发票合计",
             "该车月实收", "差额（实收−发票）", "状态", "备注"]
    ws2.append(head2)
    _head(ws2, 1, head2, head_fill, box, center)
    pair_map = {(p["plate"], p["month"]): p for p in res["pairs"]}
    no_count = {}
    for v in res["invoices"]:
        if v["no"]:
            no_count.setdefault(norm(v["no"]), 0)
            no_count[norm(v["no"])] += 1
    for i, v in enumerate(res["invoices"], 2):
        p = pair_map.get((v["plate"], v["month"]))
        note = v["note"]
        if v["no"] and no_count.get(norm(v["no"]), 0) > 1:
            note = ("发票号重复；" + note) if note else "发票号重复"
        state = "无通行记录" if (p is None or not p["n"]) else (
            "已对平" if p["status"] == "对平" else p["status"])
        vals = [v["no"], v["plate"], v["month"] or "", float(v["amount"]) if v["amount"] is not None else None,
                fmt_d(v["date"]), float(p["inv"]) if p else None,
                float(p["receiv"]) if p else None,
                float(p["diff"]) if p else None, state, note]
        for j, val in enumerate(vals, 1):
            c = ws2.cell(i, j, val)
            c.border = box
            if j in (4, 6, 7, 8):
                c.number_format = "#,##0.00"
    for j, w in enumerate([20, 14, 10, 13, 12, 15, 13, 16, 12, 22], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    return len(res["pairs"])


def build_issue_book(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "异常清单"
    head = ["级别", "行号", "对象", "问题", "怎么改"]
    ws.append(head)
    _head(ws, 1, head, head_fill, box, center)
    for i, p in enumerate(res["problems"], 2):
        ws.append([p["lv"], p["row"] or "", p["who"], p["what"], p["fix"]])
        fill = red if p["lv"] == "✘" else (yellow if p["lv"] == "⚠" else None)
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = box
            ws.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
            if fill:
                ws.cell(i, j).fill = fill
    for j, w in enumerate([6, 7, 16, 52, 54], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("口径说明")
    ws2["A1"] = "这份对账怎么算的"
    ws2["A1"].font = Font(bold=True, size=12)
    notes = [
        ("应收", "通行费 − 优惠金额；优惠没填按 0 算"),
        ("实收", "表里填了实收就用实收，空着按 应收 补算（台账里标「实收补算」）"),
        ("对账口径", "按 车牌 + 所属月份 汇总实收和发票，两边相减；一张月票拆成几张的，加总后比"),
        ("未开票", "实收 > 发票，或整月没有发票；差额就是少开金额"),
        ("多开票", "发票 > 实收，或有发票没有通行记录；差额就是多开金额"),
        ("同车同日", f"同一车牌同一天通行超过 {meta['max_daily']} 次就提醒，"
                    "--max-daily 可改；正常班车往返调高阈值"),
        ("车牌不在清单", "只在给了车辆清单时查；清单外的车按「外单位车辆 / 临时借用车」核对"),
        ("金额口径", "用 Decimal 算，四舍五入到分；不做四舍五入到元"),
        ("税", "这里只对通行费和发票金额，不判断发票能不能抵扣、不算税额"),
    ]
    for i, (k, v) in enumerate(notes, 3):
        ws2.cell(i, 1, k).font = Font(bold=True)
        ws2.cell(i, 2, v)
        ws2.cell(i, 1).border = box
        ws2.cell(i, 2).border = box
        ws2.cell(i, 2).alignment = Alignment(vertical="top", wrap_text=True)
    ws2.column_dimensions["A"].width = 16
    ws2.column_dimensions["B"].width = 82

    wb.save(str(out))
    return len(res["problems"])


def build_summary(res, meta):
    print(f"ETC 记录 {res['n']} 条，车辆 {len(res['plates'])} 辆，月份 "
          f"{'、'.join(res['months']) if res['months'] else '—'}；发票 {res['n_inv']} 张")
    print(f"通行费 {money(res['fee'])}，优惠 {money(res['discount'])}，"
          f"实收 {money(res['receiv'])}，发票 {money(res['inv'])}，"
          f"差额 {money(res['diff'])}（正数=少开票）")
    if res["blank_actual"]:
        print(f"（{res['blank_actual']} 条实收为空，已按 通行费−优惠 补算）")
    print(f"对平 {res['n_ok']} 个车月，未开票 {res['n_unpaid']} 个（{money(res['unpaid'])}），"
          f"多开票 {res['n_over']} 个（{money(res['over'])}）")

    bad = [p for p in res["pairs"] if p["status"] != "对平"]
    if bad:
        print("\n一、对不上的车月")
        rows = [[p["plate"], p["month"], money(p["receiv"]), money(p["inv"]),
                 money(p["diff"]), p["status"]] for p in bad[:12]]
        print_table(["车牌", "月份", "实收", "发票", "差额", "状态"], rows)
        if len(bad) > 12:
            print(f"  （还有 {len(bad) - 12} 个，见「对账差异」）")
    else:
        print("\n一、对不上的车月：没有，全对平。")

    print("\n二、按车")
    by_car = {}
    for p in res["pairs"]:
        g = by_car.setdefault(p["plate"], [0, Decimal("0"), Decimal("0")])
        g[0] += p["n"]
        g[1] = q(g[1] + p["receiv"])
        g[2] = q(g[2] + p["inv"])
    rows = [[k, v[0], money(v[1]), money(v[2]), money(q(v[1] - v[2]))]
            for k, v in sorted(by_car.items(), key=lambda kv: (-kv[1][1], kv[0]))[:10]]
    print_table(["车牌", "次数", "实收", "发票", "差额"], rows)

    x = [p for p in res["problems"] if p["lv"] == "✘"]
    w = [p for p in res["problems"] if p["lv"] == "⚠"]
    i = [p for p in res["problems"] if p["lv"] == "·"]
    print(f"\n三、数据检查：✘ {len(x)} 条，⚠ {len(w)} 条，· {len(i)} 条")
    for p in res["problems"][:8]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where}　{p['what']}")
    if len(res["problems"]) > 8:
        print(f"  （还有 {len(res['problems']) - 8} 条，见「异常清单」）")
    if not res["problems"]:
        print("  没发现问题。")


# ---------- 命令 ----------

def load_tables(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, None)
    if a.sheet and a.sheet not in {nm for nm, _ in sheets}:
        raise hk.UserError(f"没有叫「{a.sheet}」的表；这个文件里有："
                           f"{'、'.join(nm for nm, _ in sheets)}")
    picked = {}

    def take(rows_list, aliases, order, score):
        best = (-1, None, None, {})
        used = {v.get("name") for v in picked.values()}
        for idx, (nm, rows) in enumerate(rows_list):
            if nm in used:
                continue
            h, cols, sc = find_header(rows, aliases, order, score)
            if sc > best[0]:
                best = (sc, idx, h, cols)
        return best

    etc_rows = [(nm, rows) for nm, rows in sheets if not a.sheet or nm == a.sheet]
    etc_best = take(etc_rows, ETC_ALIASES, ETC_ORDER, score_etc)
    if etc_best[0] < 0:
        raise hk.UserError("没找到 ETC 明细：表头里要有「日期」「车牌」「通行费」"
                           "（再加流水号、入口、出口、实收里的任意几列）")
    idx = etc_best[1]
    picked["etc"] = {"name": etc_rows[idx][0], "rows": etc_rows[idx][1],
                     "hrow": etc_best[2], "cols": etc_best[3]}

    if a.invoice:
        f2 = hk.need_file(a.invoice, ".xlsx", ".xlsm", ".csv")
        for nm, rows in open_book(f2, None):
            h, cols, sc = find_header(rows, INV_ALIASES, INV_ORDER, score_inv)
            if sc > 0:
                picked["inv"] = {"name": nm, "rows": rows, "hrow": h, "cols": cols, "file": f2}
                break
        if "inv" not in picked:
            raise hk.UserError("发票表里没找到表头：要有「发票号」和「金额」（车牌、所属月份也要有）")
    else:
        b = take(sheets, INV_ALIASES, INV_ORDER, score_inv)
        if b[0] > 0:
            picked["inv"] = {"name": sheets[b[1]][0], "rows": sheets[b[1]][1],
                             "hrow": b[2], "cols": b[3], "file": f}

    if a.vehicles:
        f3 = hk.need_file(a.vehicles, ".xlsx", ".xlsm", ".csv")
        for nm, rows in open_book(f3, None):
            h, cols, sc = find_header(rows, VEH_ALIASES, VEH_ORDER, score_veh)
            if sc > 0:
                picked["veh"] = {"name": nm, "rows": rows, "hrow": h, "cols": cols, "file": f3}
                break
        if "veh" not in picked:
            raise hk.UserError("车辆清单里没找到表头：至少要有「车牌」一列")
    else:
        b = take(sheets, VEH_ALIASES, VEH_ORDER, score_veh)
        if b[0] > 0:
            picked["veh"] = {"name": sheets[b[1]][0], "rows": sheets[b[1]][1],
                             "hrow": b[2], "cols": b[3], "file": f}
    return f, picked


def cmd_recon(a):
    try:
        max_daily = int(a.max_daily)
    except (TypeError, ValueError):
        raise hk.UserError(f"--max-daily 要写整数：{a.max_daily}")
    if max_daily <= 0:
        raise hk.UserError("--max-daily 要大于 0")

    f, picked = load_tables(a)
    if "inv" not in picked:
        raise hk.UserError("没有发票表：用 --invoice 指定，或者把发票放在同一个 Excel 的另一张表里"
                           "（表头要有 发票号、车牌、所属月份、金额）")
    etc = parse_etc(picked["etc"]["rows"], picked["etc"]["hrow"], picked["etc"]["cols"])
    if not etc:
        raise hk.UserError(f"「{picked['etc']['name']}」里只有表头，没有通行记录；先跑 sample 看看")
    invs = parse_invoices(picked["inv"]["rows"], picked["inv"]["hrow"], picked["inv"]["cols"])
    if not invs:
        raise hk.UserError(f"「{picked['inv']['name']}」里没有发票记录：核对表头和月份列")
    vehicles = {}
    if "veh" in picked:
        vehicles = parse_vehicles(picked["veh"]["rows"], picked["veh"]["hrow"], picked["veh"]["cols"])

    res = analyze(etc, invs, vehicles, max_daily)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls1 = hk.new_path(out_dir / "通行汇总.xlsx")
    xls2 = hk.new_path(out_dir / "对账差异.xlsx")
    xls3 = hk.new_path(out_dir / "异常清单.xlsx")
    src = f"{f.name}"
    if "inv" in picked and picked["inv"].get("file") and picked["inv"]["file"] != f:
        src += f" + {picked['inv']['file'].name}"
    meta = {"src": src, "max_daily": max_daily}
    build_summary_book(xls1, res, meta)
    build_diff_book(xls2, res, meta)
    build_issue_book(xls3, res, meta)

    inv_src = picked["inv"]["name"]
    if picked["inv"].get("file") and picked["inv"]["file"] != f:
        inv_src = picked["inv"]["file"].name
    veh_src = ""
    if "veh" in picked:
        veh_src = picked["veh"]["name"]
        if picked["veh"].get("file") and picked["veh"]["file"] != f:
            veh_src = picked["veh"]["file"].name
    print(f"读表：{f.name}（ETC 明细「{picked['etc']['name']}」、发票「{inv_src}」"
          + (f"、车辆清单「{veh_src}」" if "veh" in picked else "、没有车辆清单")
          + "）")
    print("认出 " + str(len(picked["etc"]["cols"])) + " 列："
          + "、".join(ETC_NAME[r] for r in ETC_ORDER if r in picked["etc"]["cols"]))
    build_summary(res, meta)
    print("\n已生成：")
    print(f"  {xls1}")
    print("    总览 + 按车按月 + 按车")
    print(f"  {xls2}")
    print("    差异明细（实收−发票）+ 发票明细")
    print(f"  {xls3}")
    print("    异常清单 + 口径说明（✘ 必须改、⚠ 留意、· 看一眼）")
    print("\n实收空着没关系，按 通行费−优惠 补算；改过表之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    """内置小例子自检：算得对不对，不依赖任何文件"""
    print("内置例子自检（ETC 通行费对账）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def E(row, d, plate, fee, disc=None, actual=None, serial="LS001"):
        dd = date.fromisoformat(d)
        return {"row": row, "date": dd, "plate": plate, "entry": "入口", "exit": "出口",
                "fee": q(Decimal(str(fee))), "discount": None if disc is None else q(Decimal(str(disc))),
                "actual": None if actual is None else q(Decimal(str(actual))),
                "serial": serial, "note": "", "month": dd.strftime("%Y-%m"),
                "raw_date": d, "raw_fee": fee}

    def I(row, no, plate, month, amount, d="2026-12-01"):
        return {"row": row, "no": no, "plate": plate, "month": month,
                "amount": q(Decimal(str(amount))), "date": date.fromisoformat(d),
                "note": "", "raw_month": month}

    print("\n例子 1：实收为空按 通行费−优惠 补算；实收和应收不符")
    r = analyze([E(2, "2026-11-02", "沪A11111", 100, 10, None, "L1"),
                 E(3, "2026-11-03", "沪A11111", 50, None, 50, "L2"),
                 E(4, "2026-11-04", "沪A11111", 30, None, 25, "L3")],
                [I(2, "INV1", "沪A11111", "2026-11", 165)], {}, MAX_DAILY)
    ok(r["rows"][0]["receiv"] == Decimal("90.00"),
       f"100 − 10 = {money(r['rows'][0]['receiv'])}（应 90.00）")
    ok(r["receiv"] == Decimal("165.00"),
       f"实收合计 = 90 + 50 + 25 = {money(r['receiv'])}（应 165.00）")
    ok(r["blank_actual"] == 1, f"实收补算 {r['blank_actual']} 条（应 1）")
    ok(r["mismatch"] == 1, f"实收不符 {r['mismatch']} 条（30−25=5，应 1）")

    print("\n例子 2：按车+月对账，未开票 / 多开票 / 对平")
    etc2 = [E(2, "2026-11-02", "沪A11111", 300, None, 300, "L1"),
            E(3, "2026-11-03", "沪B22222", 200, None, 200, "L2"),
            E(4, "2026-11-04", "沪C33333", 100, None, 100, "L3")]
    inv2 = [I(2, "INV1", "沪A11111", "2026-11", 300),
            I(3, "INV2", "沪B22222", "2026-11", 150),
            I(4, "INV3", "沪C33333", "2026-11", 120),
            I(5, "INV4", "沪D44444", "2026-11", 80)]
    r2 = analyze(etc2, inv2, {}, MAX_DAILY)
    st = {(p["plate"], p["status"]): p for p in r2["pairs"]}
    ok(r2["n_ok"] == 1 and ("沪A11111", "对平") in st, "沪A 实收 300 = 发票 300 → 对平")
    ok(st[("沪B22222", "未开票")]["diff"] == Decimal("50.00"),
       "沪B 实收 200、发票 150 → 未开票，少开 50.00")
    ok(st[("沪C33333", "多开票")]["diff"] == Decimal("-20.00"),
       "沪C 实收 100、发票 120 → 多开 20.00")
    ok(st[("沪D44444", "多开票")]["diff"] == Decimal("-80.00"),
       "沪D 只有发票没有通行 → 多开 80.00")
    ok(r2["n_unpaid"] == 1 and r2["n_over"] == 2,
       f"未开票 {r2['n_unpaid']} 个车月、多开票 {r2['n_over']} 个（应 1 / 2）")
    ok(r2["receiv"] == Decimal("600.00") and r2["inv"] == Decimal("650.00")
       and r2["diff"] == Decimal("-50.00"),
       f"实收 {money(r2['receiv'])}、发票 {money(r2['inv'])}、差额 {money(r2['diff'])}"
       "（应 600.00 / 650.00 / −50.00）")
    ok(r2["unpaid"] == Decimal("50.00") and r2["over"] == Decimal("100.00"),
       f"未开票金额 {money(r2['unpaid'])}、多开票金额 {money(r2['over'])}（应 50.00 / 100.00）")

    print("\n例子 3：流水号重复、发票号重复、车牌不在清单、同车同日超过 6 次")
    etc3 = [E(i, "2026-11-05", "沪B22222", 10, None, 10, "LS-DUP") for i in range(2, 9)]
    etc3.append(E(9, "2026-11-05", "沪Z99999", 20, None, 20, "LS-Z"))
    inv3 = [I(2, "INV-DUP", "沪B22222", "2026-11", 70),
            I(5, "INV-DUP", "沪B22222", "2026-11", 10)]
    veh3 = {"沪A11111": {"dept": "销售部", "driver": "张伟"}}
    r3 = analyze(etc3, inv3, veh3, MAX_DAILY)
    ok(any("流水号" in p["what"] and "出现" in p["what"] for p in r3["problems"]),
       "同一个流水号 7 行 → 报 ⚠")
    ok(any("发票号" in p["what"] and "出现 2 次" in p["what"] for p in r3["problems"]),
       "同一张发票号 2 行 → 报 ⚠")
    ok(any("不在车辆清单" in p["what"] and "沪Z99999" in p["what"] for p in r3["problems"]),
       "沪Z99999 不在车辆清单 → 报 ⚠")
    ok(any("通行 7 次" in p["what"] for p in r3["problems"]),
       "沪B 同一天 7 次 → 报 ⚠（默认上限 6）")
    r3b = analyze(etc3, inv3, veh3, 8)
    ok(not any("通行 7 次" in p["what"] for p in r3b["problems"]),
       "--max-daily 8 时同样 7 次不再提醒（阈值可配）")

    print("\n例子 4：金额精度（Decimal，四舍五入到分）")
    r4 = analyze([E(2, "2026-11-02", "沪A11111", "0.10", None, "0.10", "L1"),
                  E(3, "2026-11-03", "沪A11111", "0.20", None, "0.20", "L2")],
                 [I(2, "INV1", "沪A11111", "2026-11", "0.30")], {}, MAX_DAILY)
    ok(r4["receiv"] == Decimal("0.30"), f"0.10 + 0.20 = {r4['receiv']}（应 0.30，不出现浮点尾数）")
    ok("对平" in [p["status"] for p in r4["pairs"]], "0.30 的发票和 0.30 的实收对平")

    print("\n例子 5：月份写法")
    for raw, want in [("2026-11", "2026-11"), ("2026/11", "2026-11"), ("2026年11月", "2026-11"),
                      ("202611", "2026-11"), ("2026-11-01", "2026-11")]:
        got = parse_month(raw)
        ok(got == want, f"「{raw}」→ {got}（应 {want}）")
    ok(parse_month("2026年13月") is None, "「2026年13月」认不出 → None")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：实收补算、实收不符、对账三态、未开票/多开票金额、流水号重复、"
          "发票号重复、车牌不在清单、同日次数、阈值可配、金额精度、月份写法都对。")
    return 0


SAMPLE_FEES = ["15", "25", "40", "8", "60", "12", "35", "45"]
SAMPLE_STATIONS = ["沪A收费站", "苏州新区", "昆山", "花桥", "陆家", "江桥", "安亭"]


def sample_months(today):
    first = today.replace(day=1)
    m1 = (first - timedelta(days=1)).replace(day=1)
    m2 = (m1 - timedelta(days=1)).replace(day=1)
    return [m2.strftime("%Y-%m"), m1.strftime("%Y-%m")]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = parse_date(a.today) or date.today()
    months = sample_months(today)
    out = Path(a.out).expanduser() if a.out else Path.cwd() / "ETC通行对账.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "ETC通行对账.xlsx"
    out = hk.new_path(out)

    cars = [("沪A12345", "销售部", "张伟"), ("沪B67890", "配送部", "李强"),
            ("苏E11111", "采购部", "王芳")]
    extra = "浙A88888"

    rows = []
    for ci, (plate, _dept, _driver) in enumerate(cars + [(extra, "", "")]):
        for mi, ym in enumerate(months):
            y, m = int(ym[:4]), int(ym[5:])
            last = calendar.monthrange(y, m)[1]
            n = 8 if ci % 2 == 0 else 7
            for k in range(n):
                if plate == "沪B67890" and mi == 1:
                    day = 12                      # 7 次全挤在同一天，触发同日次数提醒
                else:
                    day = 1 + (k * 3 + ci * 2 + mi * 5) % 27
                day = min(day, last)
                d = date(y, m, day)
                fee = q(Decimal(SAMPLE_FEES[(ci * 3 + mi + k) % len(SAMPLE_FEES)]))
                disc = q(fee * Decimal("0.05")) if k % 4 == 0 else Decimal("0")
                due = q(fee - disc)
                if (ci * 7 + mi * 3 + k) % 11 == 3:
                    actual = None                 # 实收空着，交给脚本补算
                else:
                    actual = due
                if plate == "沪A12345" and mi == 0 and k == 0:
                    actual = q(due - Decimal("5"))   # 实收和应收不符
                serial = f"LS{ym.replace('-', '')}{ci + 1}{k + 1:02d}"
                entry = SAMPLE_STATIONS[(k + ci) % len(SAMPLE_STATIONS)]
                exit_ = SAMPLE_STATIONS[(k + ci + 2) % len(SAMPLE_STATIONS)]
                rows.append([d, plate, entry, exit_, float(fee), float(disc),
                             None if actual is None else float(actual), serial, ""])
    # 流水号重复：把第一条的流水号抄给最后一条
    rows[-1][7] = rows[0][7]

    # 按车+月算实收（用于开发票）
    actual_sum = {}
    for d, plate, _e, _x, fee, disc, actual, _s, _n in rows:
        due = Decimal(str(fee)) - Decimal(str(disc))
        val = Decimal(str(actual)) if actual is not None else due
        key = (plate, d.strftime("%Y-%m"))
        actual_sum[key] = q(actual_sum.get(key, Decimal("0")) + val)

    invs = []
    seq = 1

    def add_inv(plate, ym, amount, day=None):
        nonlocal seq
        y, m = int(ym[:4]), int(ym[5:])
        last = calendar.monthrange(y, m)[1]
        nd = (date(y, m, last) + timedelta(days=3)).isoformat()
        invs.append([f"INV-{ym.replace('-', '')}-{seq:02d}", plate, ym,
                     float(q(Decimal(str(amount)))), nd, ""])
        seq += 1

    rules = {
        ("沪A12345", 0): 0,          # 对平
        ("沪A12345", 1): -30,        # 少开 30
        ("沪B67890", 0): 25,         # 多开 25
        ("沪B67890", 1): None,       # 整月没开票
        ("苏E11111", 0): 0,          # 对平
        ("苏E11111", 1): 0,          # 对平
        (extra, 0): 0,               # 对平（但车牌不在清单）
        (extra, 1): None,            # 没开票
    }
    for ci, (plate, _d, _dr) in enumerate(cars + [(extra, "", "")]):
        for mi, ym in enumerate(months):
            adj = rules.get((plate, mi))
            if adj is None:
                continue
            base = actual_sum[(plate, ym)]
            add_inv(plate, ym, base + Decimal(str(adj)))
    add_inv("沪C55555", months[1], 88)      # 有票没通行
    # 发票号重复：两张开成同一个号
    if len(invs) >= 2:
        invs[2][0] = invs[0][0]

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()

    ws = wb.active
    ws.title = "通行明细"
    ws["A1"] = "ETC 通行明细（示例，金额和流水号都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = f"故意留的：{len(rows)} 条记录，4 辆车 2 个月；实收空着会按通行费−优惠补算。"
    head = ["日期", "车牌", "入口", "出口", "通行费", "优惠金额", "实收", "流水号", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(rows, 4):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 1:
                c.number_format = "yyyy-mm-dd"
            if j in (5, 6, 7):
                c.number_format = "#,##0.00"
    for j, w in enumerate([12, 14, 14, 14, 11, 11, 11, 18, 14], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("发票表")
    ws2["A1"] = "发票表（按车 + 所属月份开）"
    ws2["A1"].font = Font(bold=True, size=12)
    head2 = ["发票号", "车牌", "所属月份", "金额", "开票日期", "备注"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(invs, 4):
        for j, v in enumerate(r, 1):
            c = ws2.cell(i, j, v)
            if j == 5:
                c.number_format = "yyyy-mm-dd"
            if j == 4:
                c.number_format = "#,##0.00"
    for j, w in enumerate([20, 14, 11, 12, 12, 20], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("车辆清单")
    ws3["A1"] = "车辆清单（浙A88888 故意没写进来，用来试「车牌不在清单」）"
    ws3["A1"].font = Font(bold=True, size=12)
    head3 = ["车牌", "部门", "司机"]
    for j, h in enumerate(head3, 1):
        c = ws3.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, (plate, dept, driver) in enumerate(cars, 4):
        for j, v in enumerate([plate, dept, driver], 1):
            ws3.cell(i, j, v)
    for j, w in enumerate([14, 12, 10], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    print(f"已存：{out}（{len(rows)} 条通行记录、{len(invs)} 张发票、3 辆在册车）")
    print(f"月份：{'、'.join(months)}；4 辆车（浙A88888 不在车辆清单）")
    print("故意留的：实收空着补算、实收和应收不符、少开票、多开票、有票没通行、"
          "发票号重复、流水号重复、同车同日 7 次、车牌不在清单。")
    print("\n接着跑：recon ETC通行对账.xlsx")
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
    print("只用 openpyxl 和标准库（decimal 做金额），不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="toll_recon.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("recon", help="出通行汇总、对账差异、异常清单三份 Excel")
    c.add_argument("file", help="ETC 明细（xlsx/csv；发票表、车辆清单可以放在同一个文件里）")
    c.add_argument("--sheet", help="ETC 明细在 Excel 的第几张表")
    c.add_argument("--invoice", help="单独的发票表文件")
    c.add_argument("--vehicles", help="单独的车辆清单文件（车牌、部门、司机）")
    c.add_argument("--max-daily", default=str(MAX_DAILY),
                   help="同车同日通行超过几次要提醒，默认 6")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="内置小例子自检：实收补算、对账三态、重复、次数、月份算得对不对")

    c = s.add_parser("sample", help="造示例：4 辆车 2 个月约 60 条 ETC 明细 + 发票 + 车辆清单")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="示例月份按哪天往前排（默认今天）")
    return hk.run(p, {"recon": cmd_recon, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
