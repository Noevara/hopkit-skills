"""达人佣金结算：读达人名单（达人ID、昵称、平台、约定佣金率、服务费率、结算周期 周/月）和
订单（订单号、达人ID、下单日、GMV、退款金额、订单佣金率、状态），算净 GMV、佣金、服务费、
应结金额，按达人和结算周期汇总，算退款率；查订单佣金率与约定不符、退款大于 GMV、GMV 为负、
订单号重复、达人不在名单、缺下单日。出佣金结算表、达人汇总、异常清单三个 Excel。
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

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("佣金结算只按表里的订单算：佣金率以双方约定为准，服务费口径（平台另收还是付给达人）"
            "在跑的时候选定；结算金额是账面数，实际打款还要走对账和审批。")

CENT = Decimal("0.01")

# ---------- 表头 ----------

CREATOR_ALIASES = {
    "cid": ("达人id", "达人编号", "达人号", "达人账号", "账号id", "达人账户", "id"),
    "name": ("昵称", "达人昵称", "达人名称", "账号昵称", "账号名称", "主播昵称", "名称"),
    "platform": ("平台", "渠道", "平台名称", "直播平台", "电商平台"),
    "rate": ("约定佣金率", "佣金率", "约定佣金比例", "约定佣金", "达人佣金率", "佣金比例"),
    "svc": ("服务费率", "平台服务费率", "服务费比例", "平台服务费", "服务费"),
    "cycle": ("结算周期", "结算方式", "结算频次", "结账周期", "周期", "账期"),
}
CREATOR_ORDER = ["cid", "name", "platform", "rate", "svc", "cycle"]
CREATOR_NAME = {"cid": "达人ID", "name": "昵称", "platform": "平台", "rate": "约定佣金率",
                "svc": "服务费率", "cycle": "结算周期"}

ORDER_ALIASES = {
    "order": ("订单号", "订单编号", "子订单号", "交易订单号", "订单id", "交易单号"),
    "cid": ("达人id", "达人编号", "达人号", "达人账号", "归属达人"),
    "date": ("下单日", "下单日期", "订单日期", "成交日期", "交易日期", "支付日期", "时间"),
    "gmv": ("gmv", "成交金额", "订单金额", "支付金额", "销售额", "实付金额", "商品金额"),
    "refund": ("退款金额", "退款", "退货金额", "已退款金额", "售后金额", "退换货金额"),
    "rate": ("订单佣金率", "佣金率", "实际佣金率", "结算佣金率", "本单佣金率"),
    "status": ("状态", "订单状态", "交易状态", "售后状态", "订单情况"),
}
ORDER_ORDER = ["order", "cid", "date", "gmv", "refund", "rate", "status"]
ORDER_NAME = {"order": "订单号", "cid": "达人ID", "date": "下单日", "gmv": "GMV",
              "refund": "退款金额", "rate": "订单佣金率", "status": "状态"}

STATUS_DONE = ("已完成", "完成", "已签收", "交易成功", "成功", "已结算", "确认收货")
STATUS_FULL = ("已退款", "全额退款", "退款成功", "已退货", "退货退款", "关单", "已关闭")
STATUS_PART = ("部分退款", "部分退", "部分退货", "售后部分退款")

CYCLE_WEEK = ("周", "周结", "每周", "周度", "按周", "一周")
CYCLE_MONTH = ("月", "月结", "每月", "月度", "按月", "自然月")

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


def score_order(cols):
    if "order" not in cols or "gmv" not in cols:
        return -1
    return (len(cols) + (2 if "date" in cols else 0) + (2 if "cid" in cols else 0)
            + (2 if "refund" in cols else 0) + (1 if "status" in cols else 0)
            + (1 if "rate" in cols else 0))


def score_creator(cols):
    if "cid" not in cols or not ("rate" in cols or "cycle" in cols):
        return -1
    return (len(cols) + (3 if "rate" in cols else 0) + (3 if "cycle" in cols else 0)
            + (2 if "name" in cols else 0) + (1 if "platform" in cols else 0))


def find_header(rows, aliases, order, scorer):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = scorer(cols)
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


# ---------- 日期、金额、比例 ----------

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


def parse_rate(v):
    """20% / 0.2 / 20 都当成 20%；小于等于 1 的纯数字当小数，大于 1 的当百分数"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        x = Decimal(str(v))
        return x / 100 if x > 1 else x
    s = str(v).strip().replace("％", "%")
    if not s:
        return None
    pct = s.endswith("%")
    s = s.replace("%", "").strip()
    x = to_dec(s)
    if x is None:
        return None
    if pct or x > 1:
        x = x / 100
    return x


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(CENT, rounding=ROUND_HALF_UP)


def dsum(xs):
    return q(sum(xs, Decimal("0")))


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def pct(x):
    return "—" if x is None else f"{x * 100:.2f}%"


def rate_str(r):
    return "—" if r is None else f"{r * 100:.2f}%"


def fmt_d(d):
    return "" if d is None else d.isoformat()


def cycle_kind(v):
    t = norm(v)
    if not t:
        return None
    if any(k in t for k in CYCLE_WEEK):
        return "week"
    if any(k in t for k in CYCLE_MONTH):
        return "month"
    return None


def period_of(d, kind):
    if kind == "week":
        y, w, _ = d.isocalendar()
        start = d - timedelta(days=d.isoweekday() - 1)
        return f"{y}-W{w:02d}", start, start + timedelta(days=6)
    start = date(d.year, d.month, 1)
    end = (start + timedelta(days=32)).replace(day=1) - timedelta(days=1)
    return f"{d.year}-{d.month:02d}", start, end


def status_kind(v):
    t = norm(v)
    if not t:
        return None
    if any(k in t for k in STATUS_PART):
        return "part"
    if any(k in t for k in STATUS_FULL):
        return "full"
    if any(k in t for k in STATUS_DONE):
        return "done"
    return None


# ---------- 解析 ----------

def parse_creators(rows, hrow, cols):
    out, dups = {}, []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        if sum(1 for v in row if str(v if v is not None else "").strip()) <= 1:
            continue  # 合并单元格写的说明行，只有一个值
        cid = str(g("cid") or "").strip()
        name = str(g("name") or "").strip()
        if not cid or cid.startswith(("合计", "小计", "总计")) or name.startswith(("合计", "小计", "总计")):
            continue
        rec = {"cid": cid, "name": name, "row": i + 1,
               "platform": str(g("platform") or "").strip(),
               "rate": parse_rate(g("rate")), "rate_raw": g("rate"),
               "svc": parse_rate(g("svc")), "svc_raw": g("svc"),
               "cycle_raw": str(g("cycle") or "").strip(),
               "kind": cycle_kind(g("cycle"))}
        key = norm(cid)
        if key in out:
            dups.append((out[key], rec))
            continue
        out[key] = rec
    return out, dups


def parse_orders(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        if sum(1 for v in row if str(v if v is not None else "").strip()) <= 1:
            continue  # 合并单元格写的说明行，只有一个值
        ono = str(g("order") or "").strip()
        if ono.startswith(("合计", "小计", "总计")):
            continue
        out.append({"row": i + 1, "order": ono, "cid": str(g("cid") or "").strip(),
                    "date": parse_date(g("date")), "date_raw": g("date"),
                    "gmv": to_dec(g("gmv")), "gmv_raw": g("gmv"),
                    "refund": to_dec(g("refund")), "refund_raw": g("refund"),
                    "rate": parse_rate(g("rate")), "rate_raw": g("rate"),
                    "status": str(g("status") or "").strip(),
                    "status_kind": status_kind(g("status"))})
    return out


# ---------- 计算 ----------

def analyze(orders, creators, today, to_creator=False):
    problems = []
    rows = [dict(o) for o in orders]

    def add(lv, who, rw, what, fix):
        problems.append({"lv": lv, "who": who, "row": rw, "what": what, "fix": fix})

    # 达人名单先过一遍
    for c in creators.values():
        who = c["name"] or c["cid"]
        if c["rate"] is None:
            add("✘", who, c["row"], "约定佣金率没填或认不出",
                "佣金率写成 20%、0.2、20 都认，这一列必须有；没有佣金率算不出佣金")
        elif not (Decimal("0") <= c["rate"] <= Decimal("1")):
            add("✘", who, c["row"],
                f"约定佣金率 {rate_str(c['rate'])} 不在 0–100% 之间", "改成 20% 或 0.2 这种写法")
        if c["svc"] is None:
            add("⚠", who, c["row"], "平台服务费率没填，按 0 算",
                "补上服务费率；确实不收服务费的填 0，别空着")
        elif not (Decimal("0") <= c["svc"] <= Decimal("1")):
            add("✘", who, c["row"],
                f"服务费率 {rate_str(c['svc'])} 不在 0–100% 之间", "写成 10% 或 0.1")
        if c["kind"] is None:
            add("✘", who, c["row"],
                f"结算周期「{c['cycle_raw'] or '（空）'}」认不出",
                "只能写 周 或 月（周结、月结也认）；周期决定按周还是按月出结算批次")

    seen = {}
    for r in rows:
        who = r["cid"] or "订单"
        bad = False

        def bad_here(lv, what, fix):
            nonlocal bad
            add(lv, who, r["row"], what, fix)
            if lv == "✘":
                bad = True

        if not r["order"]:
            bad_here("✘", "缺订单号", "订单号是去重和对账的钥匙，不能空着")
        else:
            key = norm(r["order"])
            if key in seen:
                bad_here("✘", f"订单号「{r['order']}」重复（第一次出现在第 {seen[key]} 行）",
                         "同一单只留一行：重复的行多半是导出时没去重，删掉多出来的")
            else:
                seen[key] = r["row"]
        if not r["cid"]:
            bad_here("✘", "缺达人ID", "补上归属达人；没有达人ID的订单算不出佣金")
        elif norm(r["cid"]) not in creators:
            bad_here("✘", f"达人「{r['cid']}」不在达人名单里",
                     "要么在达人名单里补上这位达人（佣金率、服务费率、结算周期），"
                     "要么核对订单表里的达人ID是不是抄错了")
        if r["date"] is None:
            bad_here("✘", f"缺下单日（原值：{r['date_raw'] if r['date_raw'] is not None else '空'}）",
                     "改成 2026-11-03、2026/11/3 或 Excel 日期；没有下单日就分不出结算周期")
        if r["gmv"] is None:
            bad_here("✘", "GMV 认不出", "GMV 只写数字；没有成交的订单不应该出现在结算表里")
        elif r["gmv"] < 0:
            bad_here("✘", f"GMV 是 {money(r['gmv'])}，负数",
                     "GMV 写正数，退款单独填在「退款金额」里；负数会把佣金算反")
        if r["refund"] is None:
            r["refund"] = Decimal("0")
            add("·", who, r["row"], "退款金额空着，按 0 算", "没有退款的填 0，别留空；留空和 0 看起来一样，对账时不好查")
        elif r["refund"] < 0:
            bad_here("✘", f"退款金额是 {money(r['refund'])}，负数", "退款写正数；没有退款填 0")
        elif r["gmv"] is not None and r["gmv"] >= 0 and r["refund"] > r["gmv"]:
            bad_here("✘", f"退款 {money(r['refund'])} 大于 GMV {money(r['gmv'])}",
                     "退款不会超过成交额：核对是不是把别的订单的退款抄进来了，或者 GMV 少填了")

        c = creators.get(norm(r["cid"])) if r["cid"] else None
        rate = r["rate"]
        if c is not None and rate is None and c["rate"] is None:
            bad_here("✘", "订单佣金率空着，达人名单里的约定佣金率也没有", "两处至少填一处")
        if rate is not None:
            if not (Decimal("0") <= rate <= Decimal("1")):
                bad_here("✘", f"订单佣金率 {rate_str(rate)} 不在 0–100% 之间", "写成 20% 或 0.2")
            elif c is not None and c["rate"] is not None and rate != c["rate"]:
                add("⚠", who, r["row"],
                    f"订单佣金率 {rate_str(rate)} 和约定 {rate_str(c['rate'])} 不一致",
                    "核实哪边是对的：谈过单独提成的，在达人名单里按新比例更新；"
                    "填错的，把订单佣金率改回约定值。本单按订单佣金率算")
        if r["status_kind"] is None:
            add("⚠", who, r["row"],
                f"状态「{r['status'] or '（空）'}」认不出",
                "只能写 已完成、已退款、部分退款；认不出的状态只好按退款金额算，对账时容易漏")
        elif r["status_kind"] == "full" and r["gmv"] is not None and r["refund"] != r["gmv"]:
            add("⚠", who, r["row"],
                f"状态是已退款，但退款金额 {money(r['refund'])} 不等于 GMV {money(r['gmv'])}",
                "全额退款的退款金额应该等于 GMV；差的那部分是平台补贴还是漏填，核对清楚")
        elif r["status_kind"] == "done" and r["refund"] > 0:
            add("⚠", who, r["row"],
                f"状态是已完成，但有退款 {money(r['refund'])}",
                "多半是退了部分款、状态没改：改成部分退款，结算时按净 GMV 算")

        r["counted"] = not bad
        r["net"] = None
        r["rate_used"] = None
        r["commission"] = r["service"] = r["payable"] = None
        r["period"] = r["pstart"] = r["pend"] = None
        r["pkind"] = None
        r["note"] = ""
        if bad:
            r["note"] = "有 ✘ 问题，未计入结算，先修数据再跑"
            continue
        r["net"] = q(r["gmv"] - r["refund"])
        r["rate_used"] = rate if rate is not None else c["rate"]
        svc = c["svc"] if c["svc"] is not None else Decimal("0")
        svc = max(svc, Decimal("0"))
        r["commission"] = q(r["net"] * r["rate_used"])
        r["service"] = q(r["net"] * svc)
        r["payable"] = q(r["commission"] + (r["service"] if to_creator else Decimal("0")))
        kind = c["kind"] or "month"
        r["pkind"] = kind
        r["period"], r["pstart"], r["pend"] = period_of(r["date"], kind)
        if r["rate"] is None:
            r["note"] = "订单佣金率空着，按约定佣金率算"
        if r["net"] == 0:
            add("·", who, r["row"], "净 GMV 为 0，本单佣金和服务费都是 0",
                "全额退款的订单留在表里备查没问题，不用删")

    counted = [r for r in rows if r["counted"]]
    total = {
        "orders": len(counted),
        "gmv": dsum(r["gmv"] for r in counted),
        "refund": dsum(r["refund"] for r in counted),
        "net": dsum(r["net"] for r in counted),
        "commission": dsum(r["commission"] for r in counted),
        "service": dsum(r["service"] for r in counted),
        "payable": dsum(r["payable"] for r in counted),
    }
    total["refund_rate"] = (total["refund"] / total["gmv"]) if total["gmv"] else None

    # 按达人
    by_creator = []
    for key, c in creators.items():
        rs = [r for r in counted if norm(r["cid"]) == key]
        by_creator.append({
            "cid": c["cid"], "name": c["name"], "platform": c["platform"],
            "rate": c["rate"], "svc": c["svc"],
            "cycle": "周" if c["kind"] == "week" else ("月" if c["kind"] == "month" else "认不出"),
            "orders": len(rs),
            "gmv": dsum(r["gmv"] for r in rs),
            "refund": dsum(r["refund"] for r in rs),
            "net": dsum(r["net"] for r in rs),
            "commission": dsum(r["commission"] for r in rs),
            "service": dsum(r["service"] for r in rs),
            "payable": dsum(r["payable"] for r in rs),
        })
    for b in by_creator:
        b["refund_rate"] = (b["refund"] / b["gmv"]) if b["gmv"] else None
        b["avg_net"] = (b["net"] / b["orders"]) if b["orders"] else None
    by_creator.sort(key=lambda x: (-x["payable"], x["cid"]))

    # 按 达人 × 结算周期
    by_period = {}
    for r in counted:
        key = (norm(r["cid"]), r["period"])
        d = by_period.setdefault(key, {
            "cid": r["cid"], "name": (creators[norm(r["cid"])]["name"] or r["cid"]),
            "cycle": r["period"], "kind": "周" if r["pkind"] == "week" else "月",
            "start": r["pstart"], "end": r["pend"], "orders": 0,
            "gmv": Decimal("0"), "refund": Decimal("0"), "net": Decimal("0"),
            "commission": Decimal("0"), "service": Decimal("0"), "payable": Decimal("0")})
        d["orders"] += 1
        for k in ("gmv", "refund", "net", "commission", "service", "payable"):
            d[k] = q(d[k] + r[k])
    by_period = sorted(by_period.values(), key=lambda x: (x["cid"], x["start"]))
    for d in by_period:
        d["refund_rate"] = (d["refund"] / d["gmv"]) if d["gmv"] else None

    # 按平台
    by_platform = {}
    for b in by_creator:
        p = b["platform"] or "未填平台"
        d = by_platform.setdefault(p, {"platform": p, "creators": 0, "orders": 0,
                                       "gmv": Decimal("0"), "refund": Decimal("0"),
                                       "net": Decimal("0"), "commission": Decimal("0"),
                                       "service": Decimal("0"), "payable": Decimal("0")})
        d["creators"] += 1
        d["orders"] += b["orders"]
        for k in ("gmv", "refund", "net", "commission", "service", "payable"):
            d[k] = q(d[k] + b[k])
    by_platform = sorted(by_platform.values(), key=lambda x: (-x["payable"], x["platform"]))
    for d in by_platform:
        d["refund_rate"] = (d["refund"] / d["gmv"]) if d["gmv"] else None

    order = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: (order[p["lv"]], p["row"] or 0))
    return {"rows": rows, "creators": creators, "problems": problems, "total": total,
            "by_creator": by_creator, "by_period": by_period, "by_platform": by_platform,
            "to_creator": to_creator, "today": today,
            "skipped": [r for r in rows if not r["counted"]]}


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

def _style(ws, row, n, fill, center, box):
    from openpyxl.styles import Font
    for j in range(1, n + 1):
        c = ws.cell(row, j)
        c.font = Font(bold=True)
        c.fill = fill
        c.alignment = center
        c.border = box


def build_settle_xlsx(out, res, meta):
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
    ws.title = "结算明细"
    ws.append(["达人佣金结算明细"])
    ws["A1"].font = Font(bold=True, size=13)
    ws.append([meta["note"]])
    head = ["序号", "订单号", "下单日", "达人ID", "昵称", "平台", "结算周期", "周期起", "周期止",
            "GMV", "退款", "净GMV", "佣金率", "佣金", "服务费率", "服务费", "应结",
            "状态", "计入", "备注"]
    ws.append(head)
    _style(ws, 3, len(head), head_fill, center, box)
    r0 = 4
    for i, r in enumerate(res["rows"], 1):
        c = res["creators"].get(norm(r["cid"])) if r["cid"] else None
        ws.append([i, r["order"], fmt_d(r["date"]), r["cid"], c["name"] if c else "",
                   c["platform"] if c else "",
                   r["period"] or "", fmt_d(r["pstart"]), fmt_d(r["pend"]),
                   float(r["gmv"]) if r["gmv"] is not None else None,
                   float(r["refund"]) if r["refund"] is not None else None,
                   float(r["net"]) if r["net"] is not None else None,
                   float(r["rate_used"]) if r["rate_used"] is not None else None,
                   float(r["commission"]) if r["commission"] is not None else None,
                   float(c["svc"]) if (c and c["svc"] is not None) else None,
                   float(r["service"]) if r["service"] is not None else None,
                   float(r["payable"]) if r["payable"] is not None else None,
                   r["status"], "是" if r["counted"] else "否", r["note"]])
        rr = r0 + i - 1
        for j in range(1, len(head) + 1):
            ws.cell(rr, j).border = box
        for j in (10, 11, 12, 14, 16, 17):
            ws.cell(rr, j).number_format = "#,##0.00"
        for j in (13, 15):
            ws.cell(rr, j).number_format = "0.00%"
        if not r["counted"]:
            for j in range(1, len(head) + 1):
                ws.cell(rr, j).fill = red
        elif r["rate"] is not None and c is not None and c["rate"] is not None and r["rate"] != c["rate"]:
            for j in range(1, len(head) + 1):
                ws.cell(rr, j).fill = yellow
    tot = r0 + len(res["rows"])
    t = res["total"]
    ws.cell(tot, 1, "合计").font = Font(bold=True)
    ws.cell(tot, 2, f"计入 {t['orders']} 单 / 共 {len(res['rows'])} 单").font = Font(bold=True)
    for col, key in ((10, "gmv"), (11, "refund"), (12, "net"), (14, "commission"),
                     (16, "service"), (17, "payable")):
        cell = ws.cell(tot, col, float(t[key]))
        cell.number_format = "#,##0.00"
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).font = Font(bold=True)
        ws.cell(tot, j).fill = green
        ws.cell(tot, j).border = box
    for j, w in enumerate([6, 18, 11, 10, 14, 9, 11, 11, 11, 12, 11, 12, 9, 11, 10, 11, 12, 10, 6, 34], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "F4"

    ws2 = wb.create_sheet("按周期小计")
    head2 = ["达人ID", "昵称", "结算周期", "周期类型", "周期起", "周期止", "订单数",
             "GMV", "退款", "净GMV", "退款率", "佣金", "服务费", "应结"]
    ws2.append(head2)
    _style(ws2, 1, len(head2), head_fill, center, box)
    for i, d in enumerate(res["by_period"], 2):
        ws2.append([d["cid"], d["name"], d["cycle"], d["kind"], fmt_d(d["start"]), fmt_d(d["end"]),
                    d["orders"], float(d["gmv"]), float(d["refund"]), float(d["net"]),
                    float(d["refund_rate"]) if d["refund_rate"] is not None else None,
                    float(d["commission"]), float(d["service"]), float(d["payable"])])
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = box
        for j in (8, 9, 10, 12, 13, 14):
            ws2.cell(i, j).number_format = "#,##0.00"
        ws2.cell(i, 11).number_format = "0.00%"
    for j, w in enumerate([10, 15, 12, 9, 11, 11, 8, 13, 12, 13, 9, 12, 11, 12], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A2"

    ws3 = wb.create_sheet("口径说明")
    lines = [
        ("净 GMV", "= GMV − 退款金额"),
        ("佣金", "= 净 GMV × 佣金率；订单佣金率为空时用达人名单里的约定佣金率，两处都有时以订单上的为准"),
        ("服务费", "= 净 GMV × 达人名单里的服务费率"),
        ("应结", "= 佣金" + ("＋服务费（本次按「服务费付给达人」算）" if res["to_creator"]
                             else "（默认：服务费是平台另收，不付给达人，不计入应结）")),
        ("结算周期", "看达人名单里的「结算周期」：写周按 ISO 周（周一至周日）汇总，写月按自然月汇总"),
        ("退款率", "= 退款合计 ÷ GMV 合计"),
        ("有问题不计入", "一行只要有 ✘（缺订单号/订单号重复/达人不在名单/缺下单日/GMV 认不出或为负/"
                         "退款大于 GMV），就不计入结算，先修数据再跑；⚠ 只提醒，照常计入"),
        ("金额精度", "每单先四舍五入到分，再按达人和周期求和，避免先加后舍的误差"),
    ]
    ws3.append(["项目", "怎么算"])
    _style(ws3, 1, 2, head_fill, center, box)
    for i, (k, v) in enumerate(lines, 2):
        ws3.append([k, v])
        ws3.cell(i, 1).font = Font(bold=True)
        for j in (1, 2):
            ws3.cell(i, j).border = box
            ws3.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
    ws3.column_dimensions["A"].width = 16
    ws3.column_dimensions["B"].width = 86
    for i in range(2, 2 + len(lines)):
        ws3.row_dimensions[i].height = 30

    wb.save(str(out))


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
    ws.title = "达人汇总"
    ws.append(["达人佣金汇总（" + meta["today"] + "，服务费" +
               ("付给达人、计入应结" if res["to_creator"] else "平台另收、不计入应结") + "）"])
    ws["A1"].font = Font(bold=True, size=13)
    head = ["达人ID", "昵称", "平台", "约定佣金率", "服务费率", "结算周期", "订单数",
            "GMV", "退款", "净GMV", "退款率", "佣金", "服务费", "应结", "单均净GMV"]
    ws.append(head)
    _style(ws, 2, len(head), head_fill, center, box)
    for i, b in enumerate(res["by_creator"], 3):
        ws.append([b["cid"], b["name"], b["platform"], float(b["rate"]) if b["rate"] is not None else None,
                   float(b["svc"]) if b["svc"] is not None else None, b["cycle"], b["orders"],
                   float(b["gmv"]), float(b["refund"]), float(b["net"]),
                   float(b["refund_rate"]) if b["refund_rate"] is not None else None,
                   float(b["commission"]), float(b["service"]), float(b["payable"]),
                   float(b["avg_net"]) if b["avg_net"] is not None else None])
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = box
        for j in (8, 9, 10, 12, 13, 14, 15):
            ws.cell(i, j).number_format = "#,##0.00"
        for j in (4, 5, 11):
            ws.cell(i, j).number_format = "0.00%"
    t = res["total"]
    last = 3 + len(res["by_creator"])
    ws.cell(last, 1, "合计").font = Font(bold=True)
    ws.cell(last, 7, t["orders"]).font = Font(bold=True)
    for col, key in ((8, "gmv"), (9, "refund"), (10, "net"), (12, "commission"),
                     (13, "service"), (14, "payable")):
        c = ws.cell(last, col, float(t[key]))
        c.number_format = "#,##0.00"
    if t["refund_rate"] is not None:
        c = ws.cell(last, 11, float(t["refund_rate"]))
        c.number_format = "0.00%"
    for j in range(1, len(head) + 1):
        ws.cell(last, j).font = Font(bold=True)
        ws.cell(last, j).fill = green
        ws.cell(last, j).border = box
    for j, w in enumerate([10, 16, 10, 11, 10, 9, 8, 13, 12, 13, 9, 12, 11, 12, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"

    ws2 = wb.create_sheet("按平台")
    head2 = ["平台", "达人数", "订单数", "GMV", "退款", "净GMV", "退款率", "佣金", "服务费", "应结"]
    ws2.append(head2)
    _style(ws2, 1, len(head2), head_fill, center, box)
    for i, d in enumerate(res["by_platform"], 2):
        ws2.append([d["platform"], d["creators"], d["orders"], float(d["gmv"]), float(d["refund"]),
                    float(d["net"]),
                    float(d["refund_rate"]) if d["refund_rate"] is not None else None,
                    float(d["commission"]), float(d["service"]), float(d["payable"])])
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = box
        for j in (4, 5, 6, 8, 9, 10):
            ws2.cell(i, j).number_format = "#,##0.00"
        ws2.cell(i, 7).number_format = "0.00%"
    for j, w in enumerate([12, 8, 8, 13, 12, 13, 9, 12, 11, 12], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))


def build_problems_xlsx(out, res, meta):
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
    ws.append(["异常清单（✘ 必须改、⚠ 留意、· 看一眼）"])
    ws["A1"].font = Font(bold=True, size=13)
    n_bad = sum(1 for p in res["problems"] if p["lv"] == "✘")
    n_warn = sum(1 for p in res["problems"] if p["lv"] == "⚠")
    n_info = sum(1 for p in res["problems"] if p["lv"] == "·")
    ws.append([f"共 {len(res['problems'])} 条：✘ {n_bad} 条，⚠ {n_warn} 条，· {n_info} 条。"
               f"有 ✘ 的订单不计入结算，金额合计里没有它。"])
    head = ["级别", "行号", "对象", "问题", "怎么改"]
    ws.append(head)
    _style(ws, 3, len(head), head_fill, center, box)
    for i, p in enumerate(res["problems"], 4):
        ws.append([p["lv"], p["row"] or "", p["who"], p["what"], p["fix"]])
        fill = red if p["lv"] == "✘" else (yellow if p["lv"] == "⚠" else None)
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = box
            ws.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
            if fill:
                ws.cell(i, j).fill = fill
    for j, w in enumerate([6, 7, 16, 52, 58], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    if not res["problems"]:
        ws.cell(4, 1, "没有发现问题。")
    wb.save(str(out))


def build_text(res, meta):
    t = res["total"]
    print(f"达人 {len(res['by_creator'])} 位，订单 {len(res['rows'])} 单，"
          f"计入结算 {t['orders']} 单（有 ✘ 的 {len(res['rows']) - t['orders']} 单不计）")
    print(f"\n一、总计")
    print(f"  GMV {money(t['gmv'])}　退款 {money(t['refund'])}　净 GMV {money(t['net'])}"
          f"　退款率 {pct(t['refund_rate'])}")
    print(f"  佣金 {money(t['commission'])}　服务费 {money(t['service'])}"
          f"　应结 {money(t['payable'])}")
    print("  服务费口径：" + ("付给达人，已计入应结" if res["to_creator"]
                              else "平台另收，不计入应结（要算进去加 --service-to-creator）"))
    print(f"\n二、按达人")
    rows = []
    for b in res["by_creator"][:12]:
        rows.append([b["cid"], b["name"][:8], b["cycle"], str(b["orders"]), money(b["net"]),
                     money(b["commission"]), money(b["service"]), money(b["payable"]),
                     pct(b["refund_rate"])])
    rows.append(["合计", "", "", str(t["orders"]), money(t["net"]), money(t["commission"]),
                 money(t["service"]), money(t["payable"]), pct(t["refund_rate"])])
    print_table(["达人ID", "昵称", "周期", "单数", "净GMV", "佣金", "服务费", "应结", "退款率"], rows)
    if len(res["by_creator"]) > 12:
        print(f"  （还有 {len(res['by_creator']) - 12} 位达人，见「达人汇总」）")
    print(f"\n三、按结算周期（共 {len(res['by_period'])} 个批次）")
    rows = []
    for d in res["by_period"][:10]:
        rows.append([d["cid"], d["cycle"], f"{fmt_d(d['start'])}~{fmt_d(d['end'])}",
                     str(d["orders"]), money(d["net"]), money(d["payable"])])
    print_table(["达人ID", "周期", "起止", "单数", "净GMV", "应结"], rows)
    if len(res["by_period"]) > 10:
        print(f"  （还有 {len(res['by_period']) - 10} 个批次，见「佣金结算表」的按周期小计）")
    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    print(f"\n四、数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    for p in res["problems"][:8]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where}　{p['who']}　{p['what']}")
    if len(res["problems"]) > 8:
        print(f"  （还有 {len(res['problems']) - 8} 条，见「异常清单」）")
    if not res["problems"]:
        print("  没发现问题。")


# ---------- 命令 ----------

def load_inputs(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, a.sheet)
    pick = None
    if a.sheet:
        name, rows = sheets[0]
        hrow, cols, sc = find_header(rows, ORDER_ALIASES, ORDER_ORDER, score_order)
        if hrow is None or sc < 0:
            raise hk.UserError(f"「{name}」不像订单表：需要表头里有「订单号」和「GMV」两列")
        pick = (name, rows, hrow, cols)
    else:
        best = (-1, None)
        for name, rows in sheets:
            hrow, cols, sc = find_header(rows, ORDER_ALIASES, ORDER_ORDER, score_order)
            if sc > best[0]:
                best = (sc, (name, rows, hrow, cols))
        if best[0] < 0:
            raise hk.UserError("没找到订单表：需要表头里有「订单号」和「GMV」（或成交金额/订单金额）两列")
        pick = best[1]
    oname, orows, ohrow, ocols = pick

    if a.creators:
        cf = hk.need_file(a.creators, ".xlsx", ".xlsm", ".csv")
        best = (-1, None)
        for name, rows in open_book(cf, None):
            hrow, cols, sc = find_header(rows, CREATOR_ALIASES, CREATOR_ORDER, score_creator)
            if sc > best[0]:
                best = (sc, (name, rows, hrow, cols))
        if best[0] < 0:
            raise hk.UserError("达人名单里没找到表头：需要「达人ID」和「约定佣金率」「结算周期」")
        cname, crows, chrow, ccols = best[1]
        csrc = f"{cf.name}（工作表「{cname}」）"
    else:
        best = (-1, None)
        for name, rows in open_book(f, None):
            if name == oname:
                continue
            hrow, cols, sc = find_header(rows, CREATOR_ALIASES, CREATOR_ORDER, score_creator)
            if sc > best[0]:
                best = (sc, (name, rows, hrow, cols))
        if best[0] < 0:
            raise hk.UserError("没找到达人名单：在同一个文件里放一张「达人名单」表，"
                               "或者用 --creators 指定另一个文件")
        cname, crows, chrow, ccols = best[1]
        csrc = f"{f.name}（工作表「{cname}」）"

    creators, dups = parse_creators(crows, chrow, ccols)
    orders = parse_orders(orows, ohrow, ocols)
    if not creators:
        raise hk.UserError(f"「{cname}」里只有表头，没有达人；先跑 sample 看看表该怎么填")
    if not orders:
        raise hk.UserError(f"「{oname}」里只有表头，没有订单；先跑 sample 看看表该怎么填")
    return f, oname, orows, ocols, creators, dups, orders, csrc


def cmd_settle(a):
    f, oname, orows, ocols, creators, dups, orders, csrc = load_inputs(a)
    today = parse_date(a.today) or date.today()
    res = analyze(orders, creators, today, to_creator=bool(a.service_to_creator))
    for c1, c2 in dups:
        res["problems"].insert(0, {
            "lv": "⚠", "who": c2["name"] or c2["cid"], "row": c2["row"],
            "what": f"达人ID「{c2['cid']}」在名单里重复（第一行是第 {c1['row']} 行）",
            "fix": "同一个达人只留一行，按最新的佣金率、服务费率、结算周期改；两份都在会让对账对不上"})
    order = {"✘": 0, "⚠": 1, "·": 2}
    res["problems"].sort(key=lambda p: (order[p["lv"]], p["row"] or 0))

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "佣金结算表.xlsx")
    x2 = hk.new_path(out_dir / "达人汇总.xlsx")
    x3 = hk.new_path(out_dir / "异常清单.xlsx")
    meta = {
        "today": today.isoformat(),
        "note": (f"数据来源：订单「{f.name}（工作表「{oname}」）」，达人名单「{csrc}」；"
                 f"服务费{'付给达人、计入应结' if a.service_to_creator else '平台另收、不计入应结'}；"
                 f"有 ✘ 的订单标红、不计入结算。"),
    }
    build_settle_xlsx(x1, res, meta)
    build_summary_xlsx(x2, res, meta)
    build_problems_xlsx(x3, res, meta)

    print(f"读表：订单「{f.name}」工作表「{oname}」，达人名单「{csrc}」")
    print("订单表认出 " + str(len(ocols)) + " 列：" + "、".join(ORDER_NAME[r] for r in ORDER_ORDER if r in ocols))
    build_text(res, meta)
    print("\n已生成：")
    print(f"  {x1}")
    print("    3 张表：结算明细（逐单净 GMV、佣金、服务费、应结）、按周期小计、口径说明")
    print(f"  {x2}")
    print("    2 张表：达人汇总（含退款率、单均净 GMV）、按平台")
    print(f"  {x3}")
    print("    1 张表：异常清单（级别、行号、问题、怎么改）")
    print("\n改完数据重跑一次即可；同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    """内置小例子自检：算得对不对，不依赖任何文件"""
    print("内置例子自检（达人佣金结算）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def C(cid, name, plat, rate, svc, cycle, row=0):
        return {"cid": cid, "name": name, "platform": plat, "rate": parse_rate(rate),
                "rate_raw": rate, "svc": parse_rate(svc), "svc_raw": svc,
                "cycle_raw": cycle, "kind": cycle_kind(cycle), "row": row}

    def O(ono, cid, d, gmv, refund, rate="", status="已完成", row=0):
        return {"order": ono, "cid": cid, "date": parse_date(d), "date_raw": d,
                "gmv": to_dec(gmv), "gmv_raw": gmv, "refund": to_dec(refund),
                "refund_raw": refund, "rate": parse_rate(rate), "rate_raw": rate,
                "status": status, "status_kind": status_kind(status), "row": row}

    creators = {"a": C("A", "阿甲", "抖音", "20%", "10%", "月"),
                "b": C("B", "阿乙", "快手", "15%", "8%", "周")}
    base = [
        O("D001", "A", "2026-11-03", "10000", "0"),
        O("D002", "A", "2026-11-18", "10000", "2000", status="部分退款"),
        O("D003", "B", "2026-11-18", "5000", "0", rate="12%"),
    ]

    print("\n例子 1：A 约定 20%+服务费 10%，单 1 GMV 10000 无退款；单 2 GMV 10000 退 2000")
    r = analyze(base, creators, date(2026, 12, 7))
    ca = next(b for b in r["by_creator"] if b["cid"] == "A")
    ok(ca["net"] == Decimal("18000.00"), f"A 净 GMV = 10000 + (10000 − 2000) = {money(ca['net'])}")
    ok(ca["commission"] == Decimal("3600.00"),
       f"A 佣金 = 10000×20% + 8000×20% = 2000 + 1600 = {money(ca['commission'])}")
    ok(ca["service"] == Decimal("1800.00"),
       f"A 服务费 = 18000×10% = {money(ca['service'])}")
    ok(ca["payable"] == Decimal("3600.00"),
       f"默认服务费平台另收：A 应结 = 佣金 {money(ca['payable'])}（不含服务费 1800）")

    print("\n例子 2：--service-to-creator 时服务费付给达人")
    r2 = analyze(base, creators, date(2026, 12, 7), to_creator=True)
    ca2 = next(b for b in r2["by_creator"] if b["cid"] == "A")
    ok(ca2["payable"] == Decimal("5400.00"),
       f"A 应结 = 佣金 3600 + 服务费 1800 = {money(ca2['payable'])}")

    print("\n例子 3：订单佣金率 12% 与约定 15% 不符，按订单佣金率算")
    cb = next(b for b in r["by_creator"] if b["cid"] == "B")
    ok(cb["commission"] == Decimal("600.00"), f"B 佣金 = 5000×12% = {money(cb['commission'])}")
    ok(any(p["lv"] == "⚠" and "不一致" in p["what"] for p in r["problems"]),
       "订单佣金率与约定不符 → 报 ⚠")

    print("\n例子 4：退款率")
    ok(r["total"]["refund_rate"] == Decimal("2000") / Decimal("25000"),
       f"退款率 = 2000 ÷ 25000 = {pct(r['total']['refund_rate'])}")

    print("\n例子 5：结算周期归类（月 / ISO 周）")
    pa = sorted({d["cycle"] for d in r["by_period"] if d["cid"] == "A"})
    pb = sorted({d["cycle"] for d in r["by_period"] if d["cid"] == "B"})
    ok(pa == ["2026-11"], f"A 按月 → {pa}（11-03、11-18 都在 2026-11）")
    ok(pb == ["2026-W47"], f"B 按周 → {pb}（2026-11-18 是第 47 周）")
    ok(all(d["start"] == date(2026, 11, 16) for d in r["by_period"] if d["cid"] == "B"),
       "周批次从周一开始：2026-11-16")

    print("\n例子 6：各种数据错误")
    bad = [
        O("D001", "A", "2026-11-03", "1000", "0", row=2),
        O("D001", "A", "2026-11-03", "1000", "0", row=3),
        O("D010", "A", "2026-11-04", "1000", "1500", row=4),
        O("D011", "A", "2026-11-05", "-500", "0", row=5),
        O("D012", "C999", "2026-11-06", "1000", "0", row=6),
        O("D013", "A", "", "1000", "0", row=7),
        O("D014", "A", "2026-11-07", "1000", "0", status="已退款", row=8),
    ]
    r3 = analyze(bad, creators, date(2026, 12, 7))
    what = [p["what"] for p in r3["problems"]]
    ok(any("重复" in w for w in what), "订单号重复 → 报 ✘")
    ok(any("大于 GMV" in w for w in what), "退款 1500 > GMV 1000 → 报 ✘")
    ok(any("负数" in w for w in what), "GMV −500 → 报 ✘")
    ok(any("不在达人名单" in w for w in what), "达人 C999 不在名单 → 报 ✘")
    ok(any("缺下单日" in w for w in what), "缺下单日 → 报 ✘")
    ok(r3["total"]["orders"] == 2 and r3["total"]["gmv"] == Decimal("2000.00"),
       f"有 ✘ 的 5 行不计入，只有第一条 D001 和状态可疑的 D014 计入"
       f"（计入 {r3['total']['orders']} 单，GMV {money(r3['total']['gmv'])}）")
    ok(not [r for r in r3["rows"] if r["row"] == 3 and r["counted"]],
       "重复的第二个 D001 不计入结算")
    ok(any("已退款，但退款金额" in w for w in what), "状态已退款但退款金额为 0 → 报 ⚠")

    print("\n例子 7：金额精度")
    r4 = analyze([O("E1", "A", "2026-11-03", "99.99", "0")], creators, date(2026, 12, 7))
    ok(r4["total"]["commission"] == Decimal("20.00"),
       f"99.99 × 20% = 19.998 → 四舍五入到分 {money(r4['total']['commission'])}")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：净 GMV、佣金、服务费、应结两种口径、佣金率覆盖、退款率、"
          "周期归类、重复单、退款超 GMV、负 GMV、达人不在名单、缺下单日、金额精度都对。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = parse_date(a.today) or date.today()

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "达人结算.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "达人结算.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    center = Alignment(horizontal="center")
    wb = Workbook()

    creators = [
        ("C001", "小林种草", "抖音", "20%", "10%", "月"),
        ("C002", "阿May的店", "抖音", "18%", "10%", "周"),
        ("C003", "老周说家电", "快手", "15%", "8%", "月"),
        ("C004", "甜筒日记", "小红书", "12%", "6%", "月"),
        ("C005", "数据派阿哲", "视频号", "22%", "10%", "周"),
        ("C006", "大壮严选", "抖音", "25%", "12%", "月"),
        ("C007", "豆豆穿搭", "小红书", "10%", "5%", "月"),
        ("C008", "老李开箱", "快手", "16%", "8%", "周"),
    ]
    counts = [8, 7, 8, 7, 8, 7, 8, 7]
    pool = [1200, 800, 2500, 600, 3200, 1500, 900, 2000]

    # 达人名单
    ws = wb.active
    ws.title = "达人名单"
    ws["A1"] = "达人名单（示例，数字是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["达人ID", "昵称", "平台", "约定佣金率", "服务费率", "结算周期"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
    for i, row in enumerate(creators, 4):
        for j, v in enumerate(row, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([10, 16, 10, 12, 10, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws["A13"] = "佣金率写 20% 或 0.2，写 20 也当 20%；结算周期只能写 周 或 月。"
    ws.merge_cells("A13:F13")

    # 订单明细：60 单
    ws2 = wb.create_sheet("订单明细")
    ws2["A1"] = "订单明细（60 单：已完成 / 部分退款 / 已退款）"
    ws2["A1"].font = Font(bold=True, size=12)
    head2 = ["订单号", "达人ID", "下单日", "GMV", "退款金额", "订单佣金率", "状态"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
    orders = []
    n = 0
    for idx, (cid, name, plat, rate, svc, cyc) in enumerate(creators):
        for k in range(counts[idx]):
            gmv = pool[(k + idx * 3) % 8]
            refund = 0
            if k == 2:
                refund = int(gmv * 0.3)
            elif k == 5 and cyc == "月":
                refund = gmv
            if refund == 0:
                status = "已完成"
            elif refund == gmv:
                status = "已退款"
            else:
                status = "部分退款"
            orate = rate if k % 3 == 0 else ""
            day = today - timedelta(days=3 + (n * 42 // 59))
            orders.append((f"DZ{20261100 + n:04d}", cid, day, gmv, refund, orate, status))
            n += 1
    for i, row in enumerate(orders, 4):
        for j, v in enumerate(row, 1):
            c = ws2.cell(i, j, v)
            if j == 3:
                c.number_format = "yyyy-mm-dd"
            if j in (4, 5):
                c.number_format = "#,##0.00"
    for j, w in enumerate([14, 10, 12, 11, 11, 12, 10], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    # 问题示例
    ws3 = wb.create_sheet("问题示例")
    ws3["A1"] = "问题示例表：故意留了 6 处问题，跑 settle 达人结算.xlsx --sheet 问题示例 看会不会被抓出来"
    ws3["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(head2, 1):
        c = ws3.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
    bad = [
        ("DZ9001", "C001", today - timedelta(days=10), 2000, 0, "12%", "已完成"),
        ("DZ9002", "C001", today - timedelta(days=9), 1000, 1500, "", "已退款"),
        ("DZ9003", "C001", today - timedelta(days=8), -500, 0, "", "已完成"),
        ("DZ9001", "C002", today - timedelta(days=7), 1800, 0, "", "已完成"),
        ("DZ9005", "C999", today - timedelta(days=6), 1500, 0, "", "已完成"),
        ("DZ9006", "C001", "", 1600, 0, "", "已完成"),
    ]
    for i, row in enumerate(bad, 4):
        for j, v in enumerate(row, 1):
            c = ws3.cell(i, j, v)
            if j == 3 and v != "":
                c.number_format = "yyyy-mm-dd"
            if j in (4, 5):
                c.number_format = "#,##0.00"
    for j, w in enumerate([14, 10, 12, 11, 11, 12, 10], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    ws3["A12"] = "1. 订单佣金率 12% 与约定 20% 不符（⚠，按 12% 算）"
    ws3["A13"] = "2. 退款 1500 大于 GMV 1000（✘，不计入）"
    ws3["A14"] = "3. GMV 是 −500（✘，不计入）"
    ws3["A15"] = "4. 订单号 DZ9001 和第 1 行重复（✘，只计第一次）"
    ws3["A16"] = "5. 达人 C999 不在达人名单（✘，不计入）"
    ws3["A17"] = "6. 缺下单日（✘，不计入）"
    ws3.merge_cells("A12:G12")
    ws3.merge_cells("A13:G13")
    ws3.merge_cells("A14:G14")
    ws3.merge_cells("A15:G15")
    ws3.merge_cells("A16:G16")
    ws3.merge_cells("A17:G17")

    wb.save(str(out))
    print(f"已存：{out}（三张表：达人名单 8 位、订单明细 60 单、问题示例 6 行）")
    print("达人名单：8 位达人，佣金率 10%–25%，服务费率 5%–12%，4 位按月结、4 位按周结。")
    print("订单明细：60 单，GMV 600–3200 元，下单日排在过去 45 天里；"
          "每 3 单有 1 单填了订单佣金率（和约定一致），第 3 单退 30%（部分退款），"
          "按月结的达人第 6 单全额退款（已退款）。")
    print("\n接着跑：settle 达人结算.xlsx")
    print("　　　　settle 达人结算.xlsx --sheet 问题示例（看检查抓不抓得住）")
    print("　　　　settle 达人结算.xlsx --service-to-creator（服务费付给达人，计入应结）")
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
    p = argparse.ArgumentParser(prog="cs.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("settle", help="出佣金结算表、达人汇总、异常清单三个 Excel")
    c.add_argument("file", help="订单文件（xlsx/csv；达人名单可以和订单在同一个文件里）")
    c.add_argument("--sheet", help="订单在第几张表")
    c.add_argument("--creators", help="单独的达人名单文件")
    c.add_argument("--service-to-creator", action="store_true",
                   help="服务费付给达人、计入应结（默认：平台另收，不计入应结）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="基准日（默认今天，只写进报表抬头）")

    c = s.add_parser("check", help="内置小例子自检：佣金、服务费、应结、退款率、检查项算得对不对")
    c.add_argument("--today", help="自检用的基准日（默认 2026-12-07，固定值方便核对）")

    c = s.add_parser("sample", help="造示例：达人名单 8 位 + 订单 60 单 + 问题示例")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="示例日期按哪天往前排（默认今天）")
    return hk.run(p, {"settle": cmd_settle, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
