"""优惠券核销对账：读券台账（券码、类型、面额、门槛、有效期、渠道、批次）和核销记录
（券码、订单号、订单金额、核销时间、门店），算发放量、有效核销、核销率、结算金额，
按渠道和门店汇总，查重复核销、过期核销、未达门槛、券码不存在，出对账 Excel 和异常清单。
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

DISCLAIM = ("核销对账只按两张表上的券码、时间、订单金额和有效期比：券码写错、订单金额含运费、"
            "有效期跨天都可能影响判定，异常项要拿平台后台和订单记录再确认。")

DEFAULT_RATE = 1.0          # 结算折扣率：默认按面额 100% 结算
INVALID_STATUS = ("作废", "已作废", "冻结", "停用", "异常")

# ---------- 表头 ----------

LEDGER_ALIASES = {
    "code": ("券码", "优惠券码", "券号", "优惠券编号", "券编号", "兑换码", "券id", "code", "优惠码"),
    "type": ("券类型", "类型", "优惠券类型", "券种", "活动类型"),
    "face": ("面额", "券面额", "面值", "优惠金额", "抵扣金额"),
    "threshold": ("门槛", "使用门槛", "满减门槛", "最低消费", "订单门槛", "门槛金额",
                  "最低订单金额", "满多少可用", "门槛（元）"),
    "start": ("有效期起", "生效日期", "开始日期", "有效开始", "起用日期", "有效期开始", "生效时间"),
    "end": ("有效期止", "有效期至", "失效日期", "到期日", "截止日期", "有效截止",
            "结束日期", "有效期结束"),
    "channel": ("渠道", "发放渠道", "来源渠道", "平台", "发放平台"),
    "batch": ("发放批次", "批次", "批次号", "活动", "活动名称"),
    "store": ("发放门店", "门店", "店铺", "门店名称"),
    "issue": ("发放时间", "发放日期", "发放日"),
    "status": ("状态", "券状态", "使用状态"),
}
REDEEM_ALIASES = {
    "code": ("券码", "优惠券码", "券号", "优惠券编号", "券编号", "兑换码", "券id", "code", "优惠码"),
    "order": ("订单号", "订单编号", "单号", "交易号", "订单id", "订单"),
    "amount": ("订单金额", "金额", "订单总额", "实付金额", "消费金额", "支付金额", "订单实付"),
    "time": ("核销时间", "核销日期", "使用时间", "使用日期", "验证时间", "核销"),
    "store": ("门店", "核销门店", "店铺", "门店名称", "使用门店"),
    "person": ("核销人", "收银员", "操作人", "核销员"),
    "channel": ("渠道", "核销渠道"),
}
LEDGER_ORDER = ["code", "type", "face", "threshold", "start", "end", "channel", "batch",
                "store", "issue", "status"]
REDEEM_ORDER = ["code", "order", "amount", "time", "store", "person", "channel"]
NAME = {"code": "券码", "type": "券类型", "face": "面额", "threshold": "门槛",
        "start": "有效期起", "end": "有效期止", "channel": "渠道", "batch": "发放批次",
        "store": "门店", "issue": "发放时间", "status": "状态", "order": "订单号",
        "amount": "订单金额", "time": "核销时间", "person": "核销人"}

DT_RE = re.compile(
    r"(?P<y>\d{4})\s*[-/.年]\s*(?P<m>\d{1,2})\s*[-/.月]\s*(?P<d>\d{1,2})\s*日?"
    r"(?:[ T]+(?P<H>\d{1,2})\s*[:：时]\s*(?P<M>\d{1,2})(?:\s*[:：分]\s*(?P<S>\d{1,2}))?\s*秒?)?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = datetime(1899, 12, 30)


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def norm_code(v):
    s = unicodedata.normalize("NFKC", str(v if v is not None else "")).strip()
    return re.sub(r"\s+", "", s).upper()


def detect_columns(headers, aliases, order):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in order:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in aliases.get(role, ()):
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
            hit = [a for a in aliases.get(role, ()) if a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def find_header(rows, aliases, order, need):
    best = (-1, 0, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = len(cols) + sum(4 for k in need if k in cols)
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
                out.append((name, rows[:50000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


def pick_sheets(sheets, sled=None, srec=None):
    led = rec = None
    best_l, best_r = (-1, None), (-1, None)
    for name, rows in sheets:
        if sled and name == sled:
            hr, c = find_header(rows, LEDGER_ALIASES, LEDGER_ORDER, ["code", "face"])
            led = (name, rows, hr, c)
            continue
        if srec and name == srec:
            hr, c = find_header(rows, REDEEM_ALIASES, REDEEM_ORDER, ["code", "time"])
            rec = (name, rows, hr, c)
            continue
        if sled or srec:
            continue
        lh, lc = find_header(rows, LEDGER_ALIASES, LEDGER_ORDER, ["code", "face"])
        rh, rc = find_header(rows, REDEEM_ALIASES, REDEEM_ORDER, ["code", "time"])
        ls = len(lc) + sum(5 for k in ("code", "face") if k in lc) + (4 if "台账" in name or "发放" in name else 0) \
            - (4 if "核销" in name or "使用" in name else 0)
        rs = len(rc) + sum(5 for k in ("code", "time") if k in rc) + (4 if "核销" in name or "使用" in name else 0) \
            - (4 if "台账" in name or "发放" in name else 0)
        if "code" in lc and ls > best_l[0]:
            best_l = (ls, (name, rows, lh, lc))
        if "code" in rc and rs > best_r[0]:
            best_r = (rs, (name, rows, rh, rc))
    if led is None and best_l[1] is not None:
        led = best_l[1]
    if rec is None and best_r[1] is not None and (led is None or best_r[1][0] != led[0]):
        rec = best_r[1]
    if rec is None:
        for name, rows, rh, rc in [best_r[1]] if best_r[1] else []:
            if led is None or name != led[0]:
                rec = (name, rows, rh, rc)
    return led, rec


# ---------- 数值和日期 ----------

def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = unicodedata.normalize("NFKC", str(v)).strip()
    s = s.replace(",", "").replace("，", "").replace("￥", "").replace("¥", "").replace(" ", "").replace("%", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定", "不限"):
        return None
    s = s.replace("元", "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?", s)
    if not m:
        return None
    x = float(m.group(1)) * {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


def parse_dt(v, end_of_day=False):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v
    if isinstance(v, date):
        return datetime(v.year, v.month, v.day, 23, 59, 59) if end_of_day else datetime(v.year, v.month, v.day)
    if isinstance(v, (int, float)):
        x = int(v)
        if 20000 <= x <= 80000:
            d = EXCEL_EPOCH + timedelta(days=x)
            return d.replace(hour=23, minute=59, second=59) if end_of_day else d
        if 19000101 <= x <= 21001231:
            y, mo, da = x // 10000, x // 100 % 100, x % 100
            try:
                return datetime(y, mo, da, 23, 59, 59) if end_of_day else datetime(y, mo, da)
            except ValueError:
                return None
        return None
    s = unicodedata.normalize("NFKC", str(v)).strip()
    if not s:
        return None
    m = DT_RE.search(s)
    if not m:
        return None
    try:
        if m.group("y"):
            y, mo, da = int(m.group("y")), int(m.group("m")), int(m.group("d"))
            hh = int(m.group("H") or 0)
            mi = int(m.group("M") or 0)
            ss = int(m.group("S") or 0)
            has_time = m.group("H") is not None
        else:
            y, mo, da = int(m.group("y8")), int(m.group("m8")), int(m.group("d8"))
            hh = mi = ss = 0
            has_time = False
        if not has_time and end_of_day:
            hh, mi, ss = 23, 59, 59
        return datetime(y, mo, da, hh, mi, ss)
    except ValueError:
        return None


def fmt_dt(d):
    if d is None:
        return ""
    if (d.hour, d.minute, d.second) in ((0, 0, 0), (23, 59, 59)):
        return d.strftime("%Y-%m-%d")
    return d.strftime("%Y-%m-%d %H:%M")


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def allocate(total, weights):
    """按权重把 total 分到分，差额给权重最大的一项，保证合计不差分"""
    total = round(total, 2)
    n = len(weights)
    if n == 0:
        return []
    if sum(weights) <= 0:
        weights = [1.0] * n
    s = sum(weights)
    vals = [round(total * w / s, 2) for w in weights]
    diff = round(total - sum(vals), 2)
    if diff:
        i = max(range(n), key=lambda k: weights[k])
        vals[i] = round(vals[i] + diff, 2)
    return vals


# ---------- 解析 ----------

def parse_ledger(rows, hrow, cols):
    out, bad = [], []
    seen = {}
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        vals = [str(v if v is not None else "").strip() for v in row]
        if any(v in ("合计", "小计", "总计") for v in vals[:3]):
            continue
        if not any(vals):
            continue
        code = str(g("code") or "").strip()
        key = norm_code(code)
        if not key:
            bad.append(("券台账", i + 1, "", "缺券码", "补上券码：对账全靠它匹配", "补券码或删掉空行"))
            continue
        face = to_num(g("face"))
        if face is None:
            bad.append(("券台账", i + 1, code, "面额认不出", f"面额写的是「{g('face')}」",
                        "填数字（元）；赠送券面额写 0"))
        elif face < 0:
            bad.append(("券台账", i + 1, code, "面额为负", f"{face:,.2f} 元", "面额改成正数"))
            face = None
        thr = to_num(g("threshold"))
        if thr is not None and thr < 0:
            bad.append(("券台账", i + 1, code, "门槛为负", f"{thr:,.2f} 元", "门槛改成 0 或正数"))
            thr = None
        start = parse_dt(g("start"), end_of_day=False)
        end = parse_dt(g("end"), end_of_day=True)
        if g("start") not in (None, "") and start is None:
            bad.append(("券台账", i + 1, code, "有效期起认不出", f"写的是「{g('start')}」",
                        "写成 2026-11-01；不设开始时间就留空"))
        if g("end") not in (None, "") and end is None:
            bad.append(("券台账", i + 1, code, "有效期止认不出", f"写的是「{g('end')}」",
                        "写成 2026-11-30；当天 23:59 前都算有效"))
        if start and end and end < start:
            bad.append(("券台账", i + 1, code, "有效期倒挂", f"起 {fmt_dt(start)}，止 {fmt_dt(end)}",
                        "止日期要晚于起日期；多半是年份写错"))
        if key in seen:
            bad.append(("券台账", i + 1, code, "券码重复",
                        f"和第 {seen[key]} 行重复", "一张券一行；重复发放的合并或作废一条"))
            continue
        seen[key] = i + 1
        rec = {"row": i + 1, "code": code, "key": key,
               "type": str(g("type") or "").strip(),
               "face": (round(face, 2) if face is not None else None),
               "threshold": (round(thr, 2) if thr is not None else None),
               "start": start, "end": end,
               "channel": str(g("channel") or "").strip() or "未填渠道",
               "batch": str(g("batch") or "").strip(),
               "store": str(g("store") or "").strip(),
               "status": str(g("status") or "").strip()}
        out.append(rec)
    return out, bad


def parse_redeem(rows, hrow, cols):
    out, bad = [], []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        vals = [str(v if v is not None else "").strip() for v in row]
        if any(v in ("合计", "小计", "总计") for v in vals[:3]):
            continue
        if not any(vals):
            continue
        code = str(g("code") or "").strip()
        t = parse_dt(g("time"), end_of_day=True)
        if g("time") not in (None, "") and t is None:
            bad.append(("核销记录", i + 1, code, "核销时间认不出", f"写的是「{g('time')}」",
                        "写成 2026-11-05 或 2026-11-05 18:30；只写日期按当天 23:59 算"))
        rec = {"row": i + 1, "code": code, "key": norm_code(code),
               "order": str(g("order") or "").strip(),
               "amount": to_num(g("amount")), "time": t,
               "store": str(g("store") or "").strip(),
               "person": str(g("person") or "").strip(),
               "channel": str(g("channel") or "").strip()}
        out.append(rec)
    return out, bad


# ---------- 对账 ----------

def analyze(ledger, records, rate=DEFAULT_RATE):
    by_key = {r["key"]: r for r in ledger}
    ordered = sorted(records, key=lambda r: (r["time"] is None, r["time"] or datetime.max, r["row"]))
    first = {}
    for r in ordered:
        if r["key"] and r["key"] not in first:
            first[r["key"]] = r

    details = []
    for r in records:
        led = by_key.get(r["key"]) if r["key"] else None
        verdict, reason, fix = "有效", "", ""
        if not r["key"]:
            verdict, reason, fix = "无效", "缺券码", "补上券码：没有券码没法匹配台账"
        elif led is None:
            verdict, reason, fix = "无效", "券码不存在", "核对券码；确实是我们发的就补进台账，不是就找渠道确认"
        elif first.get(r["key"]) is not r:
            prior = first[r["key"]]
            verdict, reason = "无效", f"重复核销（第 {prior['row']} 行已核销）"
            fix = "同一券码只能核销一次；确认第二笔是否重复提交，重复的找平台冲正"
        elif r["time"] is None:
            verdict, reason, fix = "无效", "缺核销时间", "补上核销时间：判过期和未生效都靠它"
        elif led["face"] is None:
            verdict, reason, fix = "无效", "台账面额有问题", "先修台账里的面额，再重新对账"
        elif led["status"] in INVALID_STATUS:
            verdict, reason, fix = "无效", f"券已{led['status']}", "台账里这张券是作废/冻结状态，核销要找平台确认"
        elif led["start"] and r["time"] < led["start"]:
            verdict, reason = "无效", f"未生效（{fmt_dt(led['start'])} 起可用）"
            fix = "核销早于生效日期；确认是不是提前使用"
        elif led["end"] and r["time"] > led["end"]:
            verdict, reason = "无效", f"已过期（{fmt_dt(led['end'])} 到期）"
            fix = "过期券不应核销；找平台确认是否延期过"
        elif r["amount"] is None:
            verdict, reason, fix = "无效", "缺订单金额", "补上订单金额：判断是否达到门槛要用"
        elif r["amount"] < 0:
            verdict, reason, fix = "无效", f"订单金额为负（{money(r['amount'])}）", "核对订单，退款单不应算核销"
        elif led["threshold"] and r["amount"] + 1e-9 < led["threshold"]:
            verdict, reason = "无效", f"未达门槛（订单 {money(r['amount'])} < 门槛 {money(led['threshold'])}）"
            fix = "确认订单实付是否含运费、是否拆单；真没达门槛就不能核销"
        d = dict(r)
        d.update({"led": led, "verdict": verdict, "reason": reason, "fix": fix,
                  "face": led["face"] if led else None,
                  "type": led["type"] if led else "",
                  "channel": (led["channel"] if led else (r["channel"] or "未匹配台账")),
                  "batch": led["batch"] if led else "",
                  "settle": round(led["face"] * rate, 2)
                  if (verdict == "有效" and led and led["face"] is not None) else 0.0})
        details.append(d)

    valid = [d for d in details if d["verdict"] == "有效"]
    invalid = [d for d in details if d["verdict"] == "无效"]
    issued = len(ledger)
    face_total = round(sum((r["face"] or 0) for r in ledger), 2)
    valid_face = round(sum((d["face"] or 0) for d in valid), 2)
    settle = round(valid_face * rate, 2)
    valid_keys = {d["key"] for d in valid}
    unredeemed = [r for r in ledger if r["key"] not in valid_keys]

    # 按渠道
    chans = list(dict.fromkeys([r["channel"] for r in ledger] +
                               [d["channel"] for d in details]))
    ch_rows = []
    for ch in chans:
        lrows = [r for r in ledger if r["channel"] == ch]
        vrows = [d for d in valid if d["channel"] == ch]
        face = round(sum(d["face"] for d in vrows), 2)
        ch_rows.append({"name": ch, "issued": len(lrows),
                        "face_total": round(sum((r["face"] or 0) for r in lrows), 2),
                        "valid": len(vrows), "records": sum(1 for d in details if d["channel"] == ch),
                        "invalid": sum(1 for d in invalid if d["channel"] == ch),
                        "rate": (len(vrows) / len(lrows)) if lrows else None,
                        "face": face})
    if ch_rows:
        vals = allocate(settle, [max(x["face"], 0.001) for x in ch_rows]) if valid else [0.0] * len(ch_rows)
        for x, v in zip(ch_rows, vals):
            x["settle"] = v

    # 按门店（按核销门店）
    stores = list(dict.fromkeys([d["store"] or "未填门店" for d in details]))
    st_rows = []
    for st in stores:
        vrows = [d for d in valid if (d["store"] or "未填门店") == st]
        st_rows.append({"name": st, "records": sum(1 for d in details if (d["store"] or "未填门店") == st),
                        "valid": len(vrows), "invalid": sum(1 for d in invalid if (d["store"] or "未填门店") == st),
                        "face": round(sum(d["face"] for d in vrows), 2)})
    if st_rows:
        vals = allocate(settle, [max(x["face"], 0.001) for x in st_rows]) if valid else [0.0] * len(st_rows)
        for x, v in zip(st_rows, vals):
            x["settle"] = v

    kinds = {}
    for d in invalid:
        k = d["reason"].split("（")[0]
        kinds[k] = kinds.get(k, 0) + 1

    summary = {"issued": issued, "face_total": face_total, "records": len(records),
               "valid": len(valid), "invalid": len(invalid),
               "rate": (len(valid) / issued) if issued else None,
               "valid_face": valid_face, "settle": settle, "rate_factor": rate,
               "unredeemed": len(unredeemed), "unredeemed_rate": (len(unredeemed) / issued) if issued else None,
               "kinds": kinds}
    return {"details": details, "valid": valid, "invalid": invalid,
            "channels": ch_rows, "stores": st_rows, "unredeemed": unredeemed,
            "summary": summary}


# ---------- 控制台 ----------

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


def cmd_recon(a):
    led, rec, ctx = load(a)
    res = analyze(led, rec, a.rate)
    s = res["summary"]
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "优惠券对账.xlsx")
    write_xlsx(xls, ctx, res, led, rec)

    print(f"读表：{ctx['file'].name}（券台账「{ctx['lname']}」{len(led)} 张，"
          f"核销记录「{ctx['rname']}」{len(rec)} 条）")
    if ctx["issues"]:
        print(f"  数据问题 {len(ctx['issues'])} 条（缺券码、面额/日期认不出），已列进「异常清单」，先跑 check 看怎么改")
    print("\n一、总览")
    print(f"  发放 {s['issued']} 张，面额合计 {money(s['face_total'])} 元")
    print(f"  核销记录 {s['records']} 条：有效 {s['valid']}，无效 {s['invalid']}"
          + ("（" + "、".join(f"{k} {v}" for k, v in s["kinds"].items()) + "）" if s["kinds"] else ""))
    print(f"  核销率 {pct(s['rate'])}（有效核销 ÷ 发放张数）")
    print(f"  结算 {money(s['settle'])} 元（有效核销面额 {money(s['valid_face'])} × 结算率 {s['rate_factor']:.2f}）")
    print(f"  未核销 {s['unredeemed']} 张（{pct(s['unredeemed_rate'])}）")

    if res["invalid"]:
        print(f"\n二、异常清单（{len(res['invalid'])} 条，按原表行号）")
        rows = []
        for d in res["invalid"]:
            rows.append([d["row"], d["code"] or "（空）", d["reason"].split("（")[0],
                         d["order"], money(d["amount"]), fmt_dt(d["time"])])
        print_table(["行号", "券码", "原因", "订单号", "订单金额", "核销时间"], rows[:15])
        if len(rows) > 15:
            print(f"  （还有 {len(rows) - 15} 条，完整清单见 Excel「异常清单」）")

    print("\n三、按渠道")
    rows = []
    for c in res["channels"]:
        rows.append([c["name"], c["issued"], c["valid"], pct(c["rate"]),
                     money(c["settle"]), c["invalid"]])
    rows.append(["合计", s["issued"], s["valid"], pct(s["rate"]), money(s["settle"]), s["invalid"]])
    print_table(["渠道", "发放", "有效核销", "核销率", "结算金额", "异常"], rows)

    print("\n四、按门店（核销门店）")
    rows = []
    for c in res["stores"]:
        rows.append([c["name"], c["records"], c["valid"], c["invalid"], money(c["settle"])])
    print_table(["门店", "核销记录", "有效", "异常", "结算金额"], rows)

    print("\n已生成：")
    print(f"  {xls}")
    print("    7 张表：汇总、按渠道、按门店、核销明细、异常清单、未核销券、口径说明")
    print("\n结算默认按面额；平台按折扣率结算时加 --rate 0.9（按面额的 90%）。")
    return 0


def load(a):
    f = hk.need_file(a.file)
    book = open_book(f)
    led_item, rec_item = pick_sheets(book, a.sheet_ledger, a.sheet_redeem)
    issues = []
    if a.redeem_file:
        rf = hk.need_file(a.redeem_file)
        rbook = open_book(rf)
        _, rec_item = pick_sheets(rbook, None, None)
        if rec_item is None:
            raise hk.UserError(f"{rf.name} 里没认出核销记录：表头要有 券码 和 核销时间")
    if led_item is None:
        raise hk.UserError("没认出券台账：表头要有 券码 和 面额（表名叫「券台账」或「发放台账」更稳）")
    if rec_item is None:
        raise hk.UserError("没认出核销记录：表头要有 券码 和 核销时间（表名叫「核销记录」更稳）")
    lname, lrows, lhrow, lcols = led_item
    rname, rrows, rhrow, rcols = rec_item
    ledger, lbad = parse_ledger(lrows, lhrow, lcols)
    if not ledger:
        raise hk.UserError("券台账里没有能用的行：检查券码和面额两列")
    records, rbad = parse_redeem(rrows, rhrow, rcols)
    if not records:
        raise hk.UserError("核销记录里没有能用的行：检查券码、核销时间、订单金额三列")
    issues = lbad + rbad
    ctx = {"file": f, "lname": lname, "rname": rname, "issues": issues,
           "lcols": lcols, "rcols": rcols}
    return ledger, records, ctx


# ---------- Excel ----------

def write_xlsx(out, ctx, res, ledger, records):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    hf = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="C6EFCE")
    bold = Font(bold=True)
    s = res["summary"]

    def head(ws, names, row=2, widths=None):
        for j, h in enumerate(names, 1):
            c = ws.cell(row, j, h)
            c.font = bold
            c.fill = hf
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        if widths:
            for j, w in enumerate(widths, 1):
                ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = ws.cell(row + 1, 1)

    def money(c):
        c.number_format = "#,##0.00"

    def rate(c):
        c.number_format = "0.0%"

    wb = Workbook()

    # 汇总
    ws = wb.active
    ws.title = "汇总"
    ws["A1"] = "优惠券核销对账"
    ws["A1"].font = Font(bold=True, size=14)
    info = [
        ("券台账", f"{ctx['lname']}（{len(ledger)} 张）", "同一券码只算一张；台账重复会单列"),
        ("核销记录", f"{ctx['rname']}（{len(records)} 条）", "一条核销一行"),
        ("发放张数", s["issued"], "台账里去重后的券码数"),
        ("发放面额合计（元）", s["face_total"], "所有发放券的面额之和"),
        ("核销记录数", s["records"], "原始核销条数"),
        ("有效核销", s["valid"], "通过券码、时间、门槛全部检查的记录数"),
        ("无效核销", s["invalid"], "重复、过期、未达门槛、券码不存在等"),
        ("核销率", s["rate"], "有效核销 ÷ 发放张数"),
        ("有效核销面额（元）", s["valid_face"], "有效核销对应券的面额合计"),
        ("结算金额（元）", s["settle"], f"有效核销面额 × 结算率 {s['rate_factor']:.2f}（默认按面额）"),
        ("未核销张数", s["unredeemed"], "发放了但没有有效核销的券"),
        ("未核销率", s["unredeemed_rate"], "未核销张数 ÷ 发放张数"),
        ("异常类型", "、".join(f"{k} {v}" for k, v in s["kinds"].items()) or "无", "按原因归类"),
    ]
    for i, (k, v, note) in enumerate(info, 3):
        ws.cell(i, 1, k).font = bold
        c = ws.cell(i, 2, v)
        if isinstance(v, float):
            if "率" in k:
                rate(c)
            else:
                money(c)
        ws.cell(i, 3, note)
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 56

    # 按渠道
    ws = wb.create_sheet("按渠道")
    ws["A1"] = "按渠道汇总"
    ws["A1"].font = Font(bold=True, size=12)
    head(ws, ["渠道", "发放张数", "发放面额", "核销记录", "有效核销", "核销率",
              "有效核销面额", "结算金额", "异常条数"],
         widths=[14, 11, 14, 11, 11, 10, 15, 14, 11])
    rownum = 3
    for c in res["channels"]:
        ws.cell(rownum, 1, c["name"])
        ws.cell(rownum, 2, c["issued"])
        money(ws.cell(rownum, 3, c["face_total"]))
        ws.cell(rownum, 4, c["records"])
        ws.cell(rownum, 5, c["valid"])
        rate(ws.cell(rownum, 6, c["rate"]))
        money(ws.cell(rownum, 7, c["face"]))
        money(ws.cell(rownum, 8, c["settle"]))
        ws.cell(rownum, 9, c["invalid"])
        rownum += 1
    ws.cell(rownum, 1, "合计").font = bold
    ws.cell(rownum, 2, s["issued"])
    money(ws.cell(rownum, 3, s["face_total"]))
    ws.cell(rownum, 4, s["records"])
    ws.cell(rownum, 5, s["valid"])
    rate(ws.cell(rownum, 6, s["rate"]))
    money(ws.cell(rownum, 7, s["valid_face"]))
    money(ws.cell(rownum, 8, s["settle"]))
    ws.cell(rownum, 9, s["invalid"])

    # 按门店
    ws = wb.create_sheet("按门店")
    ws["A1"] = "按核销门店汇总"
    ws["A1"].font = Font(bold=True, size=12)
    head(ws, ["门店", "核销记录", "有效核销", "异常条数", "有效核销面额", "结算金额"],
         widths=[18, 11, 11, 11, 15, 14])
    rownum = 3
    for c in res["stores"]:
        ws.cell(rownum, 1, c["name"])
        ws.cell(rownum, 2, c["records"])
        ws.cell(rownum, 3, c["valid"])
        ws.cell(rownum, 4, c["invalid"])
        money(ws.cell(rownum, 5, c["face"]))
        money(ws.cell(rownum, 6, c["settle"]))
        rownum += 1
    ws.cell(rownum, 1, "合计").font = bold
    ws.cell(rownum, 2, s["records"])
    ws.cell(rownum, 3, s["valid"])
    ws.cell(rownum, 4, s["invalid"])
    money(ws.cell(rownum, 5, s["valid_face"]))
    money(ws.cell(rownum, 6, s["settle"]))

    # 核销明细
    ws = wb.create_sheet("核销明细")
    ws["A1"] = "核销明细（一行一条核销记录）"
    ws["A1"].font = Font(bold=True, size=12)
    head(ws, ["序", "原表行号", "券码", "券类型", "面额", "门槛", "渠道", "发放批次",
              "核销时间", "订单号", "订单金额", "门店", "核销人", "判定", "原因", "结算金额"],
         widths=[6, 9, 14, 10, 8, 8, 12, 12, 18, 16, 11, 12, 10, 8, 34, 11])
    for i, d in enumerate(res["details"], 1):
        row = i + 2
        ws.cell(row, 1, i)
        ws.cell(row, 2, d["row"])
        ws.cell(row, 3, d["code"])
        ws.cell(row, 4, d["type"])
        money(ws.cell(row, 5, d["face"]))
        money(ws.cell(row, 6, d["led"]["threshold"] if d["led"] else None))
        ws.cell(row, 7, d["channel"])
        ws.cell(row, 8, d["batch"])
        ws.cell(row, 9, fmt_dt(d["time"]))
        ws.cell(row, 10, d["order"])
        money(ws.cell(row, 11, d["amount"]))
        ws.cell(row, 12, d["store"])
        ws.cell(row, 13, d["person"])
        c = ws.cell(row, 14, d["verdict"])
        c.fill = green if d["verdict"] == "有效" else red
        ws.cell(row, 15, d["reason"])
        money(ws.cell(row, 16, d["settle"]))

    # 异常清单
    ws = wb.create_sheet("异常清单")
    ws["A1"] = "异常清单（每条标原因和原表行号）"
    ws["A1"].font = Font(bold=True, size=12)
    head(ws, ["序", "来源", "原表行号", "券码", "原因", "订单号", "订单金额",
              "核销时间", "门店", "怎么处理"],
         widths=[6, 10, 9, 14, 36, 16, 11, 18, 12, 48])
    rownum = 3
    n = 1
    for src, row, code, kind, detail, fix in ctx["issues"]:
        ws.cell(rownum, 1, n)
        ws.cell(rownum, 2, src)
        ws.cell(rownum, 3, row)
        ws.cell(rownum, 4, code)
        ws.cell(rownum, 5, f"{kind}：{detail}" if detail else kind)
        ws.cell(rownum, 10, fix)
        rownum += 1
        n += 1
    for d in res["invalid"]:
        ws.cell(rownum, 1, n)
        ws.cell(rownum, 2, "核销记录")
        ws.cell(rownum, 3, d["row"])
        ws.cell(rownum, 4, d["code"])
        ws.cell(rownum, 5, d["reason"])
        ws.cell(rownum, 6, d["order"])
        money(ws.cell(rownum, 7, d["amount"]))
        ws.cell(rownum, 8, fmt_dt(d["time"]))
        ws.cell(rownum, 9, d["store"])
        ws.cell(rownum, 10, d["fix"])
        rownum += 1
        n += 1

    # 未核销券
    ws = wb.create_sheet("未核销券")
    ws["A1"] = "未核销券（发放了但没有有效核销）"
    ws["A1"].font = Font(bold=True, size=12)
    head(ws, ["序", "原表行号", "券码", "券类型", "面额", "门槛", "渠道", "发放批次",
              "有效期止", "状态"],
         widths=[6, 9, 14, 10, 8, 8, 12, 12, 12, 10])
    for i, r in enumerate(res["unredeemed"], 1):
        row = i + 2
        ws.cell(row, 1, i)
        ws.cell(row, 2, r["row"])
        ws.cell(row, 3, r["code"])
        ws.cell(row, 4, r["type"])
        money(ws.cell(row, 5, r["face"]))
        money(ws.cell(row, 6, r["threshold"]))
        ws.cell(row, 7, r["channel"])
        ws.cell(row, 8, r["batch"])
        ws.cell(row, 9, fmt_dt(r["end"]))
        ws.cell(row, 10, r["status"])

    # 口径说明
    ws = wb.create_sheet("口径说明")
    lines = [
        "判定顺序（先命中先算）：缺券码 → 券码不在台账 → 重复核销 → 缺核销时间 → 券已作废/冻结 → "
        "未生效（早于有效期起）→ 已过期（晚于有效期止）→ 缺订单金额 → 订单金额为负 → 未达门槛 → 有效。",
        "重复核销：同一券码只认最早的一次核销（按核销时间，时间相同按原表行号）；后面的都算重复，"
        "不因为它前面那次过期/未达门槛就变成有效——一张券只能核销一次。",
        "有效期：有效期起当天 00:00 起、有效期止当天 23:59:59 前都算有效；只写日期的核销按当天 23:59 算。",
        "门槛：订单金额 ≥ 门槛才算达到；门槛空着或 0 表示不设门槛。订单金额按表里的数算，是否含运费、"
        "是否拆单以订单系统为准。",
        "核销率 = 有效核销 ÷ 发放张数（按券去重后的台账张数），不是 ÷ 核销记录数。",
        "结算金额 = 有效核销对应券的面额 × 结算率；默认结算率 1.00（按面额全额），"
        "平台按折扣结算时用 --rate 指定（例如 0.9 就是面额的 90%）。",
        "按渠道、按门店的结算金额按各自的核销面额比例分摊，合计和总结算金额一致，不会差一分钱。",
        "券码匹配会去掉空格、全角转半角、统一转大写；券码本身区分大小写时以平台后台为准。",
        "金额一律四舍五入到分。",
        "只按台账和核销记录对账：平台后台的核销状态、退款、拆单、跨店核销要另行核对。",
    ]
    for i, line in enumerate(lines, 1):
        ws.cell(i, 1, line)
        ws.cell(i, 1).alignment = Alignment(wrap_text=True, vertical="top")
    ws.column_dimensions["A"].width = 120

    wb.save(str(out))


# ---------- 检查 ----------

def cmd_check(a):
    if not a.file:
        print("不带文件：用内置小例子自检测券码、有效期、门槛、重复和结算\n")
        return selftest()
    led, rec, ctx = load(a)
    res = analyze(led, rec, a.rate)
    s = res["summary"]
    issues = list(ctx["issues"])
    print(f"优惠券数据检查：{ctx['file'].name}　券台账「{ctx['lname']}」{len(led)} 张　"
          f"核销记录「{ctx['rname']}」{len(rec)} 条")
    print(f"  发放面额合计 {money(s['face_total'])} 元")
    if issues:
        print(f"\n✘ 台账和记录里的数据问题（{len(issues)} 条）")
        for i, (src, row, code, kind, detail, fix) in enumerate(issues, 1):
            print(f"  {i}. {src} 第 {row} 行 {code}　{kind}" + (f"：{detail}" if detail else ""))
            print(f"     怎么改：{fix}")
    else:
        print("\n✘ 没有数据问题：券码、面额、有效期、核销时间都能认出来。")
    print(f"\n对账异常预览（{s['invalid']} 条）："
          + (("、".join(f"{k} {v}" for k, v in s["kinds"].items())) if s["kinds"] else "没有"))
    if s["kinds"]:
        print("  明细和原表行号跑 recon 看「异常清单」，或在输出里直接筛「判定 = 无效」。")
    print(f"\n核销率 {pct(s['rate'])}，结算 {money(s['settle'])} 元；"
          + ("可以跑 recon 出对账表。" if not issues else "先把 ✘ 改掉再跑 recon。"))
    return 0


def selftest():
    cases = []

    def eq(name, got, want, tol=0.006):
        ok = abs(got - want) <= tol if isinstance(want, (int, float)) and not isinstance(want, bool) else got == want
        cases.append(ok)
        shown = f"{got:,.2f}" if isinstance(got, float) else str(got)
        print(f"  {'✔' if ok else '✘'} {name}：得到 {shown}，应为 {want}")

    def mk_ledger(n=100, ch_x=60):
        out = []
        for i in range(1, n + 1):
            code = f"A{i:04d}"
            out.append({"row": i + 1, "code": code, "key": code,
                        "type": "满减券", "face": 10.0, "threshold": 100.0,
                        "start": datetime(2026, 11, 1), "end": datetime(2026, 11, 30, 23, 59, 59),
                        "channel": "渠道X" if i <= ch_x else "渠道Y", "batch": "双11",
                        "store": "", "status": ""})
        return out

    def rec(row, code, order, amount, when, store="门店一"):
        return {"row": row, "code": code, "key": norm_code(code), "order": order,
                "amount": amount, "time": parse_dt(when, end_of_day=True),
                "store": store, "person": "", "channel": ""}

    ledger = mk_ledger()
    records = []
    row = 2
    # 渠道 X：A0001–A0020 各核销一次（20 条有效）
    for i in range(1, 21):
        records.append(rec(row, f"A{i:04d}", f"O{1000 + i}", 120.0, "2026-11-05 10:00", "门店一"))
        row += 1
    # 渠道 Y：A0061–A0075 各核销一次（15 条有效）
    for i in range(61, 76):
        records.append(rec(row, f"A{i:04d}", f"O{2000 + i}", 150.0, "2026-11-06 11:00", "门店二"))
        row += 1
    # 2 条重复：A0019、A0020 再核销一次
    records.append(rec(row, "A0019", "O9001", 130.0, "2026-11-20 12:00", "门店一"))
    row += 1
    records.append(rec(row, "A0020", "O9002", 110.0, "2026-11-21 13:00", "门店一"))
    row += 1
    # 1 条过期：A0076 有效期 11-30，12-02 才核销
    records.append(rec(row, "A0076", "O9003", 120.0, "2026-12-02 09:00", "门店二"))
    row += 1
    # 1 条未达门槛：A0077 订单 80 元 < 门槛 100
    records.append(rec(row, "A0077", "O9004", 80.0, "2026-11-15 10:00", "门店二"))
    row += 1
    # 1 条不在台账：A9999
    records.append(rec(row, "A9999", "O9005", 150.0, "2026-11-18 10:00", "门店三"))
    row += 1
    assert len(records) == 40, len(records)

    print("算例 1：券 A 面额 10 元、门槛 100 元，发放 100 张；核销记录 40 条")
    res = analyze(ledger, records)
    s = res["summary"]
    eq("有效核销", s["valid"], 35)
    eq("无效核销", s["invalid"], 5)
    eq("核销率", s["rate"], 0.35)
    eq("结算金额（按面额）", s["settle"], 350.0)
    eq("有效核销面额", s["valid_face"], 350.0)
    eq("未核销张数", s["unredeemed"], 65)
    eq("异常类型：重复核销", s["kinds"].get("重复核销"), 2)
    eq("异常类型：已过期", s["kinds"].get("已过期"), 1)
    eq("异常类型：未达门槛", s["kinds"].get("未达门槛"), 1)
    eq("异常类型：券码不存在", s["kinds"].get("券码不存在"), 1)
    eq("异常清单的原表行号（37–41）", [d["row"] for d in res["invalid"]], [37, 38, 39, 40, 41])

    print("算例 2：重复核销只认最早一次，第二笔标出前一笔的行号")
    dup = [d for d in res["invalid"] if d["code"] == "A0019"][0]
    eq("A0019 判定", dup["verdict"], "无效")
    eq("A0019 原因里带第一次核销行号（第 20 行）", "第 20 行" in dup["reason"], True)
    first = [d for d in res["valid"] if d["code"] == "A0019"]
    eq("A0019 第一次核销有效", len(first), 1)

    print("算例 3：按渠道汇总（X 发放 60、有效 20）")
    chx = [c for c in res["channels"] if c["name"] == "渠道X"][0]
    chy = [c for c in res["channels"] if c["name"] == "渠道Y"][0]
    eq("渠道X 发放", chx["issued"], 60)
    eq("渠道X 有效核销", chx["valid"], 20)
    eq("渠道X 核销率", chx["rate"], 20 / 60)
    eq("渠道X 结算", chx["settle"], 200.0)
    eq("渠道Y 有效核销", chy["valid"], 15)
    eq("两个渠道结算合计 = 总结算", round(chx["settle"] + chy["settle"], 2), 350.0)

    print("算例 4：门槛和有效期的边界")
    led2 = mk_ledger(3)
    rec2 = [
        rec(2, "A0001", "B1", 100.0, "2026-11-30 23:59:59", "门店一"),
        rec(3, "A0002", "B2", 99.99, "2026-11-30 23:59:59", "门店一"),
        rec(4, "A0003", "B3", 100.0, "2026-12-01 00:00:00", "门店一"),
    ]
    res2 = analyze(led2, rec2)
    eq("订单 100 = 门槛 100 算有效", res2["details"][0]["verdict"], "有效")
    eq("订单 99.99 < 门槛 100 算无效", res2["details"][1]["verdict"], "无效")
    eq("有效期止当天 23:59:59 有效", res2["details"][0]["reason"], "")
    eq("过了有效期止才无效", res2["details"][2]["verdict"], "无效")

    print("算例 5：结算折扣率和四舍五入")
    res3 = analyze(ledger, records, rate=0.9)
    eq("结算率 0.9：350 × 0.9", res3["summary"]["settle"], 315.0)
    eq("渠道分摊合计仍等于总额", round(sum(c["settle"] for c in res3["channels"]), 2), 315.0)
    v = allocate(100.0, [1, 1, 1])
    eq("100 元三等分合计", round(sum(v), 2), 100.0)
    eq("100 元三等分第一项", v[0], 33.34)
    eq("9.99 × 3 四舍五入到分", round(9.99 * 3, 2), 29.97)

    print("算例 6：券码空格、全角、大小写")
    led3 = [{"row": 2, "code": "A0001", "key": norm_code("A0001"), "type": "满减券",
             "face": 10.0, "threshold": None, "start": None, "end": None,
             "channel": "渠道X", "batch": "", "store": "", "status": ""},
            {"row": 3, "code": "A0002", "key": norm_code("A0002"), "type": "满减券",
             "face": 10.0, "threshold": None, "start": None, "end": None,
             "channel": "渠道X", "batch": "", "store": "", "status": ""}]
    rec3 = [rec(2, " ａ０００１ ", "C1", 200.0, "2026-11-05", "门店一")]
    eq("全角/空格/小写都能匹配", analyze(led3, rec3)["details"][0]["verdict"], "有效")

    print("算例 7：缺券码、缺核销时间、缺订单金额")
    rec4 = [rec(2, "", "D1", 120, "2026-11-05"), rec(3, "A0001", "D2", 120, None),
            rec(4, "A0002", "D3", None, "2026-11-05")]
    res4 = analyze(led3, rec4)
    eq("缺券码无效", res4["details"][0]["reason"], "缺券码")
    eq("缺核销时间无效", res4["details"][1]["reason"], "缺核销时间")
    eq("缺订单金额无效", res4["details"][2]["reason"], "缺订单金额")

    ok = all(cases)
    print(f"\n{sum(cases)}/{len(cases)} 项通过。" + ("结论：计算引擎正常。" if ok else "结论：有算错的，别用，先查脚本。"))
    return 0 if ok else 2


# ---------- 示例 ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "优惠券核销示例.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "优惠券核销示例.xlsx"
    out = hk.new_path(out)
    hf = PatternFill("solid", fgColor="DCE6F1")
    bold = Font(bold=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "券台账"
    heads = ["券码", "券类型", "面额", "门槛", "有效期起", "有效期止", "渠道", "发放批次", "状态"]
    for j, h in enumerate(heads, 1):
        c = ws.cell(1, j, h)
        c.font = bold
        c.fill = hf
    for i in range(1, 101):
        ch = "渠道X" if i <= 60 else "渠道Y"
        ws.cell(i + 1, 1, f"A{i:04d}")
        ws.cell(i + 1, 2, "满减券")
        ws.cell(i + 1, 3, 10)
        ws.cell(i + 1, 4, 100)
        ws.cell(i + 1, 5, "2026-11-01")
        ws.cell(i + 1, 6, "2026-11-30")
        ws.cell(i + 1, 7, ch)
        ws.cell(i + 1, 8, "双11")
        ws.cell(i + 1, 9, "")
    for j, w in enumerate([12, 10, 8, 8, 12, 12, 10, 10, 8], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"

    ws = wb.create_sheet("核销记录")
    heads = ["券码", "订单号", "订单金额", "核销时间", "门店"]
    for j, h in enumerate(heads, 1):
        c = ws.cell(1, j, h)
        c.font = bold
        c.fill = hf
    rows = []
    for i in range(1, 21):
        rows.append((f"A{i:04d}", f"O{1000 + i}", 120, "2026-11-05 10:00", "门店一"))
    for i in range(61, 76):
        rows.append((f"A{i:04d}", f"O{2000 + i}", 150, "2026-11-06 11:00", "门店二"))
    rows += [
        ("A0019", "O9001", 130, "2026-11-20 12:00", "门店一"),
        ("A0020", "O9002", 110, "2026-11-21 13:00", "门店一"),
        ("A0076", "O9003", 120, "2026-12-02 09:00", "门店二"),
        ("A0077", "O9004", 80, "2026-11-15 10:00", "门店二"),
        ("A9999", "O9005", 150, "2026-11-18 10:00", "门店三"),
    ]
    for i, r in enumerate(rows, 2):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([12, 14, 11, 18, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"

    wb.save(str(out))
    print(f"已存：{out}（两张表：券台账 100 张、核销记录 40 条；数据是编的）")
    print("这份示例就是手算场景：")
    print("  券 A 面额 10 元、门槛 100 元，发放 100 张；核销 40 条")
    print("  2 条重复核销、1 条已过期、1 条订单 80 元未达门槛、1 条券码不在台账")
    print("  → 有效核销 40 − 5 = 35 条，核销率 35%，结算 35 × 10 = 350 元")
    print("  渠道X 发放 60、有效核销 20 → 核销率 33.3%")
    print(f"\n接着跑：recon {out.name}　和　check {out.name}")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读券台账和核销记录、能写对账 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("只用标准库做匹配和汇总，不需要 numpy / pandas；CSV 也能读。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="cp.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("recon", help="主命令：核销对账，出汇总、按渠道、按门店、明细和异常清单")
    c.add_argument("file", help="券台账和核销记录（可以放在同一个 Excel 的两张表里）")
    c.add_argument("--redeem", dest="redeem_file", help="核销记录在单独的文件里时指定")
    c.add_argument("--sheet-ledger", help="券台账是哪一张工作表")
    c.add_argument("--sheet-redeem", help="核销记录是哪一张工作表")
    c.add_argument("--rate", type=float, default=DEFAULT_RATE,
                   help="结算率：1.0 按面额（默认），0.9 按面额 90%")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="不带文件：内置小例子自检；带文件：查券码、面额、有效期、核销时间")
    c.add_argument("file", nargs="?")
    c.add_argument("--redeem", dest="redeem_file")
    c.add_argument("--sheet-ledger")
    c.add_argument("--sheet-redeem")
    c.add_argument("--rate", type=float, default=DEFAULT_RATE)
    c = s.add_parser("sample", help="造一份券台账 + 核销记录的示例表（对应手算场景）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"recon": cmd_recon, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
