"""快递费用对账：读寄件记录（单号、日期、寄件人、部门、目的地、重量、件数、渠道、报价）和快递
对账单（单号、计费重量、单价、运费、附加费、燃油费、折扣），按单号匹配，标对账单有寄件记录没有
（无寄件记录）、计费重量对不上、单价和报价不符、寄件记录有对账单没算（未计费）、同一单号重复计费，
算差异金额和差异率，按寄件人所在部门归集费用，出对账 Excel、差异清单和按部门汇总。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("对账只按两张表上的单号、重量、单价和金额算：单号写法不一致就配不上，脚本不会替你猜；"
            "差异金额是「对账单金额 − 按寄件记录应计」，不含月结折扣返还、超重罚款等合同条款，"
            "有争议的以快递公司回单、称重记录和合同为准。")

W_TOL = 0.5        # 计费重量容差（kg）：差超过 0.5kg 才标重量不符
P_TOL = 0.01       # 单价的容差（元/kg）
EXTRA_RATE = 0.5   # 附加费超过运费的 50% 算异常（提示）
NONE_DEPT = "无法归属"

# ---------- 表头 ----------

SEND_ALIASES = {
    "no": ("单号", "运单号", "快递单号", "寄件单号", "面单号", "物流单号", "订单号", "快递号"),
    "date": ("日期", "寄件日期", "发货日期", "下单日期", "寄出日期", "运送日期"),
    "sender": ("寄件人", "寄件员", "发件人", "申请人", "寄件人姓名"),
    "dept": ("部门", "寄件部门", "申请部门", "所属部门", "科室", "成本中心"),
    "dest": ("目的地", "收件地", "收件地址", "寄达地", "目的城市", "收件人", "收件城市", "到站"),
    "weight": ("重量", "重量(kg)", "重量（kg）", "寄件重量", "计费重量", "实重", "公斤"),
    "pkgs": ("件数", "件", "包裹数", "箱数", "票数"),
    "channel": ("渠道", "快递公司", "承运商", "快递", "物流公司", "服务商", "产品类型"),
    "rate": ("报价", "单价", "报价单价", "协议价", "单价（元/kg）", "报价（元/kg）", "费率"),
    "note": ("备注", "说明", "备注说明"),
}
SEND_ORDER = ["no", "date", "sender", "dept", "dest", "weight", "pkgs", "channel", "rate", "note"]
SEND_NAME = {"no": "单号", "date": "日期", "sender": "寄件人", "dept": "部门", "dest": "目的地",
             "weight": "重量", "pkgs": "件数", "channel": "渠道", "rate": "报价", "note": "备注"}

BILL_ALIASES = {
    "no": ("单号", "运单号", "快递单号", "面单号", "物流单号", "货运单号", "账单单号", "快递号"),
    "date": ("日期", "寄件日期", "发件日期", "出库日期", "运单日期", "发货日期"),
    "bweight": ("计费重量", "重量", "结算重量", "计重", "计费重", "计费重量(kg)", "计费重量（kg）"),
    "rate": ("单价", "费率", "单价(元/kg)", "单价（元/kg）", "报价", "计费单价", "结算单价"),
    "freight": ("运费", "运费金额", "快递费", "运输费", "基本运费", "基础运费"),
    "extra": ("附加费", "其他费用", "附加费用", "杂费", "服务费", "操作费"),
    "fuel": ("燃油费", "燃油附加费", "燃油", "燃油附加"),
    "discount": ("折扣", "折扣金额", "优惠", "优惠金额", "减免"),
    "amount": ("金额", "合计", "合计金额", "应付金额", "账单金额", "小计"),
    "note": ("备注", "说明", "备注说明"),
}
BILL_ORDER = ["no", "date", "bweight", "rate", "freight", "extra", "fuel", "discount", "amount", "note"]
BILL_NAME = {"no": "单号", "date": "日期", "bweight": "计费重量", "rate": "单价", "freight": "运费",
             "extra": "附加费", "fuel": "燃油费", "discount": "折扣", "amount": "金额", "note": "备注"}

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)

LV_NAME = {"✘": "异常", "⚠": "留意", "·": "提示"}


# ---------- 表头识别 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    return s.replace("：", "").replace(":", "")


def norm_keep_paren(h):
    """重量、单价这类靠括号里的单位区分，括号不能整个删掉"""
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s]+", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers, aliases, order):
    hs = [norm_keep_paren(h) for h in headers]
    hs2 = [norm(h) for h in headers]
    found, used = {}, set()
    for role in order:
        for i in range(len(hs)):
            if i in used or not hs[i]:
                continue
            if hs[i] in aliases[role] or hs2[i] in aliases[role]:
                found[role] = i
                used.add(i)
                break
    cand = []
    for ri, role in enumerate(order):
        if role in found:
            continue
        for i in range(len(hs)):
            if i in used or not hs[i]:
                continue
            hit = [a for a in aliases[role] if a in hs[i]]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def score_send(cols):
    return len(cols) + (4 if "no" in cols else 0) + (4 if "weight" in cols else 0) \
        + (2 if "dept" in cols else 0) + (1 if "rate" in cols else 0)


def score_bill(cols):
    return len(cols) + (4 if "no" in cols else 0) + (4 if "bweight" in cols else 0) \
        + (2 if "amount" in cols else 0) + (2 if "freight" in cols else 0)


def find_header(rows, kind):
    aliases, order = (SEND_ALIASES, SEND_ORDER) if kind == "send" else (BILL_ALIASES, BILL_ORDER)
    score = score_send if kind == "send" else score_bill
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = score(cols)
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


# ---------- 日期、数字、金额 ----------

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
    s = s.replace("（", "(").replace("）", ")").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    s = s.replace("元", "").replace("kg", "").replace("KG", "").replace("公斤", "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?%?", s)
    if not m:
        return None
    x = float(m.group(1)) * {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


def r2(x):
    """金额四舍五入到分（不是银行家舍入）"""
    if x is None:
        return None
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def fmt_d(d):
    return "" if d is None else d.isoformat()


def money(x, nd=2):
    if x is None:
        return "—"
    s = f"{x:,.{nd}f}"
    return s


def pct(x):
    return "—" if x is None else f"{x * 100:.2f}%"


def signed(x, nd=2):
    if x is None:
        return "—"
    return ("+" if x > 0 else "") + f"{x:,.{nd}f}"


# ---------- 解析 ----------

def parse_send(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        no = str(g("no") or "").strip()
        if no in ("合计", "小计", "总计") or no.startswith(("合计", "小计", "总计")):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        out.append({
            "row": i + 1, "no": no, "date": parse_date(g("date")),
            "sender": str(g("sender") or "").strip(), "dept": str(g("dept") or "").strip(),
            "dest": str(g("dest") or "").strip(),
            "weight": to_num(g("weight")), "pkgs": to_num(g("pkgs")),
            "channel": str(g("channel") or "").strip(), "rate": to_num(g("rate")),
            "note": str(g("note") or "").strip(), "issues": [], "bad": [], "warn": [], "hint": [],
        })
    return out


def parse_bill(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        no = str(g("no") or "").strip()
        if no in ("合计", "小计", "总计") or no.startswith(("合计", "小计", "总计")):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        rec = {
            "row": i + 1, "no": no, "date": parse_date(g("date")),
            "bweight": to_num(g("bweight")), "rate": to_num(g("rate")),
            "freight": to_num(g("freight")), "extra": to_num(g("extra")) or 0.0,
            "fuel": to_num(g("fuel")) or 0.0, "discount": to_num(g("discount")) or 0.0,
            "amount_raw": to_num(g("amount")), "note": str(g("note") or "").strip(),
            "issues": [], "bad": [], "warn": [], "hint": [],
        }
        finalize_bill(rec)
        out.append(rec)
    return out


def finalize_bill(rec):
    """对账单金额：有金额列用金额列，没有就用 运费 + 附加费 + 燃油费 − 折扣；
    运费也没有的按 计费重量 × 单价 算。单价缺失时从运费反推，好和报价比。"""
    if rec["amount_raw"] is not None:
        # 账单自带金额列就以它为准：有的账单把附加费、燃油费合并写在一个数里
        rec["amount"] = r2(rec["amount_raw"])
    else:
        base = rec["freight"]
        if base is None and rec["bweight"] is not None and rec["rate"] is not None:
            base = r2(rec["bweight"] * rec["rate"])
        if base is None:
            base = 0.0
        rec["amount"] = r2(base + rec["extra"] + rec["fuel"] - rec["discount"])
    if rec["rate"] is None and rec["freight"] is not None and rec["bweight"]:
        rec["rate"] = round(rec["freight"] / rec["bweight"], 4)
    return rec


def require_cols(cols, kind):
    """没有这几列就没法对账，早点报错，别出一张全是 0 的表"""
    need = ("weight", "rate") if kind == "send" else ("bweight",)
    lack = [n for n in need if n not in cols]
    if kind == "bill" and "amount" in cols:
        lack = [n for n in lack if n != "bweight"]
    if lack:
        names = SEND_NAME if kind == "send" else BILL_NAME
        raise hk.UserError("缺列：" + "、".join(names[n] for n in lack) +
                           ("（寄件记录要「重量」和「报价」才能算应计金额）" if kind == "send"
                            else "（对账单要「计费重量」或「金额」至少一列）"))


def load_one(f, kind, sheet):
    books = open_book(f, sheet)
    best = (-1, None, None, None, None)
    for name, rows in books:
        hrow, cols = find_header(rows, kind)
        sc = (score_send if kind == "send" else score_bill)(cols)
        if sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    sc, name, rows, hrow, cols = best
    if hrow is None or not cols or "no" not in cols:
        raise hk.UserError(f"{f.name} 认不出表头：第一行要有「单号」这一列")
    return f, name, cols, rows, hrow


# ---------- 对账 ----------

def analyze(sends, bills, tol, price_tol):
    for s in sends:
        s["issues"] = []
        if not s["no"]:
            s["issues"].append(("✘", "缺单号", "这一行没有单号，没法和对账单配", "补上快递单号"))
        if s["weight"] is None:
            s["issues"].append(("✘", "缺重量", "重量空着，应计金额算不出来", "补上寄件重量（kg）"))
        elif s["weight"] <= 0:
            s["issues"].append(("⚠", "重量不对", f"重量 {s['weight']:g} kg 不是正数", "核对重量"))
        if s["rate"] is None:
            s["issues"].append(("✘", "缺报价", "报价（单价）空着，应计金额算不出来", "补上协议单价，元/kg"))
        if not s["dept"]:
            s["issues"].append(("⚠", "缺部门", "没填部门，差异归不到部门", "补上寄件人所在部门"))
        s["due"] = r2((s["weight"] or 0) * (s["rate"] or 0))

    for b in bills:
        b["issues"] = []
        if not b["no"]:
            b["issues"].append(("✘", "缺单号", "对账单这一行没有单号", "补上单号，或删掉这一行"))
        if b["bweight"] is None:
            b["issues"].append(("✘", "缺计费重量", "计费重量空着", "补上计费重量（kg）"))
        if b["amount_raw"] is None and b["freight"] is None and b["rate"] is None:
            b["issues"].append(("✘", "金额算不出", "运费和单价都没填，算不出金额", "补上运费、单价或金额"))

    # 寄件记录里重复的单号只算一次
    smap, sdups = {}, []
    for s in sends:
        if not s["no"]:
            continue
        if s["no"] in smap:
            sdups.append(s)
            s["issues"].append(("✘", "重复寄件",
                                f"单号 {s['no']} 在寄件记录里出现了多次（第 {smap[s['no']]['row']} 行也有）",
                                "一单一行：删掉重复的那行，或改成正确的单号"))
        else:
            smap[s["no"]] = s

    # 对账单里重复的单号只算一次
    bmap, bdups = {}, []
    for b in bills:
        if not b["no"]:
            continue
        if b["no"] in bmap:
            bdups.append(b)
            b["dup"] = True
            b["issues"].append(("✘", "重复计费",
                                f"单号 {b['no']} 在对账单里出现了多次（第 {bmap[b['no']]['row']} 行已有）",
                                "同一单只该计一次：找快递公司确认，多计的这行要求冲回"))
        else:
            bmap[b["no"]] = b
            b["dup"] = False

    orders = []
    for no, b in bmap.items():
        s = smap.get(no)
        o = {"no": no, "bill": b, "send": s, "issues": [], "bad": [], "warn": [], "hint": []}
        if s is None:
            o["dept"] = NONE_DEPT
            o["due"] = 0.0
            o["paid"] = b["amount"]
            o["diff"] = b["amount"]
            o["kind"] = "无寄件记录"
            o["issues"].append(("✘", "无寄件记录",
                                f"对账单上的 {no}（{money(b['amount'])} 元）在寄件记录里找不到",
                                "问寄件人补登记；确实不是本公司寄的，找快递公司从账单里剔除"))
        else:
            o["dept"] = s["dept"] or "（未填部门）"
            o["due"] = s["due"]
            o["paid"] = b["amount"]
            o["diff"] = r2(b["amount"] - s["due"])
            o["kind"] = "已匹配"
            if b["bweight"] is not None and s["weight"] is not None:
                dw_ = r2(b["bweight"] - s["weight"])
                if abs(dw_) > tol:
                    o["issues"].append(("✘", "重量不符",
                                        f"计费重量 {b['bweight']:g} kg、寄件重量 {s['weight']:g} kg，"
                                        f"差 {signed(dw_, 2)} kg",
                                        "要快递公司的称重记录和回单；差得多就申请按实重重新计费"))
            if b["rate"] is not None and s["rate"] is not None:
                dr = r2(b["rate"] - s["rate"])
                if abs(dr) > price_tol:
                    o["issues"].append(("✘", "单价不符",
                                        f"账单单价 {b['rate']:g} 元/kg、报价 {s['rate']:g} 元/kg，"
                                        f"差 {signed(dr, 2)} 元/kg",
                                        "按协议价核对：没写进合同的附加涨价要事先谈，谈不拢就别认这笔"))
            freight = b["freight"] if b["freight"] is not None else 0.0
            if b["extra"] < 0:
                o["issues"].append(("·", "附加费异常", f"附加费是负数（{money(b['extra'])}）", "核对这张账单的加减项"))
            elif freight > 0 and b["extra"] > freight * EXTRA_RATE:
                o["issues"].append(("·", "附加费异常",
                                    f"附加费 {money(b['extra'])} 超过运费的 {EXTRA_RATE * 100:.0f}%",
                                    "问清是什么附加费（偏远、超区、保价），下次寄件前说清楚"))
        if o["due"]:
            o["ratio"] = r2(o["diff"] / o["due"] * 10000) / 10000
        else:
            o["ratio"] = None
        orders.append(o)

    for no, s in smap.items():
        if no in bmap:
            continue
        o = {"no": no, "bill": None, "send": s, "issues": [], "bad": [], "warn": [], "hint": [],
             "dept": s["dept"] or "（未填部门）", "due": s["due"], "paid": 0.0,
             "diff": r2(0 - s["due"]), "ratio": -1.0 if s["due"] else None, "kind": "未计费"}
        o["issues"].append(("✘", "未计费",
                            f"寄件记录里的 {no} 没在对账单里出现（应计 {money(s['due'])} 元）",
                            "让快递公司补计或说明原因：可能是月底截单、丢单，也可能是漏结"))
        orders.append(o)

    for o in orders:
        for lv, tag, what, fix in o["issues"]:
            if lv == "✘":
                o["bad"].append((lv, tag, what, fix))
            elif lv == "⚠":
                o["warn"].append((lv, tag, what, fix))
            else:
                o["hint"].append((lv, tag, what, fix))
        o["n_bad"] = len(o["bad"])
        o["tags"] = "、".join(dict.fromkeys(i[1] for i in o["issues"]))

    return orders, sdups, bdups


def totals(orders, bills):
    due = r2(sum(o["due"] or 0 for o in orders))
    paid = r2(sum(o["paid"] or 0 for o in orders))
    diff = r2(paid - due)
    ratio = (diff / due) if due else None
    tags = {}
    for o in orders:
        for lv, tag, what, fix in o["bad"]:
            tags[tag] = tags.get(tag, 0) + 1
    hints = {}
    for o in orders:
        for lv, tag, what, fix in o["hint"]:
            hints[tag] = hints.get(tag, 0) + 1
    n_dup = sum(1 for b in bills if b.get("dup"))
    if n_dup:
        tags["重复计费"] = n_dup
    return {"due": due, "paid": paid, "diff": diff, "ratio": ratio, "tags": tags, "hints": hints,
            "orders": len(orders),
            "matched": sum(1 for o in orders if o["kind"] == "已匹配"),
            "orphan": sum(1 for o in orders if o["kind"] == "无寄件记录"),
            "unbilled": sum(1 for o in orders if o["kind"] == "未计费"),
            "dup": n_dup,
            "n_bad": sum(o["n_bad"] for o in orders)}


def dept_stat(orders):
    d = {}
    for o in orders:
        d.setdefault(o["dept"], []).append(o)
    rows = []
    for dept, g in d.items():
        due = r2(sum(x["due"] or 0 for x in g))
        paid = r2(sum(x["paid"] or 0 for x in g))
        diff = r2(paid - due)
        rows.append({
            "dept": dept, "n": len(g), "due": due, "paid": paid, "diff": diff,
            "ratio": (diff / due) if due else None,
            "bad": sum(1 for x in g if x["n_bad"]),
            "unbilled": sum(1 for x in g if x["kind"] == "未计费"),
        })
    rows.sort(key=lambda x: (x["dept"] == NONE_DEPT, -abs(x["diff"]), x["dept"]))
    return rows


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

def build_xlsx(out, orders, s, depts, src1, src2, tol):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")

    wb = Workbook()
    ws = wb.active
    ws.title = "逐单对账"
    ws["A1"] = "快递费用对账（口径：差异 = 对账单金额 − 按寄件记录应计）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"来源：{src1}、{src2}",
        f"共 {s['orders']} 单：已匹配 {s['matched']}、无寄件记录 {s['orphan']}、未计费 {s['unbilled']}；"
        f"对账单重复单号 {s['dup']} 条（只算一次）",
        f"应计 {money(s['due'])} 元、对账单 {money(s['paid'])} 元，差异 {signed(s['diff'])} 元（{pct(s['ratio'])}）",
        "异常：" + ("、".join(f"{k} {v} 条" for k, v in s["tags"].items()) if s["tags"] else "没有"),
    ]
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1

    head = ["序号", "单号", "寄件日期", "寄件人", "部门", "目的地", "重量(kg)", "计费重量(kg)",
            "重量差(kg)", "报价(元/kg)", "账单单价(元/kg)", "运费", "附加费", "燃油费", "折扣",
            "对账单金额", "应计金额", "差异金额", "差异率", "状态", "异常类型"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 3)
    for j, w in enumerate([5, 14, 12, 9, 10, 10, 9, 10, 9, 9, 10, 10, 9, 9, 9, 11, 11, 11, 9, 12, 24], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    rows = sorted(orders, key=lambda o: (o["send"]["date"] if o["send"] and o["send"]["date"] else
                                         (o["bill"]["date"] if o["bill"] and o["bill"]["date"] else date(2100, 1, 1)),
                                         o["no"]))
    for i, o in enumerate(rows, hrow + 1):
        sd, bd = o["send"], o["bill"]
        wdiff = r2(bd["bweight"] - sd["weight"]) if (bd and sd and bd["bweight"] is not None
                                                    and sd["weight"] is not None) else None
        vals = [i - hrow, o["no"],
                sd["date"] if sd else (bd["date"] if bd else None),
                sd["sender"] if sd else "", o["dept"], sd["dest"] if sd else "",
                sd["weight"] if sd else None, bd["bweight"] if bd else None, wdiff,
                sd["rate"] if sd else None, bd["rate"] if bd else None,
                bd["freight"] if bd else None, bd["extra"] if bd else None,
                bd["fuel"] if bd else None, bd["discount"] if bd else None,
                o["paid"], o["due"], o["diff"], pct(o["ratio"]), o["kind"], o["tags"] or "正常"]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j == 3:
                c.number_format = "yyyy-mm-dd"
            elif j in (12, 13, 14, 15, 16, 17, 18):
                c.number_format = "#,##0.00"
            elif j in (7, 8, 9):
                c.number_format = "0.00"
            elif j in (10, 11):
                c.number_format = "0.00"
        if o["n_bad"]:
            for j in range(1, len(vals) + 1):
                ws.cell(i, j).fill = red
        elif o["hint"]:
            for j in range(1, len(vals) + 1):
                ws.cell(i, j).fill = yellow
        elif o["kind"] == "已匹配":
            ws.cell(i, 18).fill = green

    # 差异清单
    ws2 = wb.create_sheet("差异清单")
    head2 = ["序号", "单号", "状态", "部门", "寄件人", "应计金额", "对账单金额", "差异金额",
             "差异率", "问题", "怎么处理"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    diff_orders = [o for o in orders if o["n_bad"] or (o["diff"] or 0) != 0]
    diff_orders.sort(key=lambda o: (-abs(o["diff"] or 0), o["no"]))
    for i, o in enumerate(diff_orders, 2):
        what = "；".join(x[2] for x in o["bad"]) or "；".join(x[2] for x in o["hint"])
        fix = "；".join(x[3] for x in o["bad"]) or "；".join(x[3] for x in o["hint"]) or "核对回单"
        if not what:
            bd = o["bill"]
            if bd is not None and (bd["extra"] or bd["fuel"] or bd["discount"]):
                what = (f"附加费 {money(bd['extra'])}、燃油费 {money(bd['fuel'])}、"
                        f"折扣 {money(bd['discount'])} 造成差异，没有单价或重量问题")
                fix = "确认附加费和燃油费按合同费率收；折扣有没有按协议给全"
            else:
                what = "金额对不上：单价和重量都在容差内，但金额差"
                fix = "拿回单逐笔核对，可能是整单抹零或多算了别的费用"
        vals = [i - 1, o["no"], o["kind"], o["dept"], o["send"]["sender"] if o["send"] else "",
                o["due"], o["paid"], o["diff"], pct(o["ratio"]), what, fix]
        for j, v in enumerate(vals, 1):
            ws2.cell(i, j, v)
        for j in (6, 7, 8):
            ws2.cell(i, j).number_format = "#,##0.00"
        if o["n_bad"]:
            for j in range(1, len(vals) + 1):
                ws2.cell(i, j).fill = red
    for j, w in enumerate([5, 14, 12, 10, 9, 11, 12, 11, 9, 42, 42], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A2"

    # 按部门
    ws3 = wb.create_sheet("按部门")
    head3 = ["部门", "对账单数", "应计金额", "对账单金额", "差异金额", "差异率", "异常单数", "未计费单数"]
    for j, h in enumerate(head3, 1):
        c = ws3.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, x in enumerate(depts, 2):
        for j, v in enumerate([x["dept"], x["n"], x["due"], x["paid"], x["diff"], pct(x["ratio"]),
                               x["bad"], x["unbilled"]], 1):
            ws3.cell(i, j, v)
        for j in (3, 4, 5):
            ws3.cell(i, j).number_format = "#,##0.00"
    tail = len(depts) + 2
    for j, v in enumerate(["合计", s["orders"], s["due"], s["paid"], s["diff"], pct(s["ratio"]),
                           s["n_bad"], s["unbilled"]], 1):
        c = ws3.cell(tail, j, v)
        c.font = Font(bold=True)
    for j, w in enumerate([16, 8, 13, 13, 12, 10, 10, 12], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    # 口径
    ws4 = wb.create_sheet("对账口径")
    notes = [
        "对账口径（写清楚，免得跟财务、快递公司各说各话）",
        "",
        "1. 匹配：按快递单号一对一配；对账单里同一单号出现多次的，只算第一条，其余标「重复计费」。",
        "2. 应计金额 = 寄件记录重量 × 报价（元/kg），四舍五入到分。",
        "3. 对账单金额 = 运费 + 附加费 + 燃油费 − 折扣；运费没填的按 计费重量 × 单价 算。",
        "4. 差异金额 = 对账单金额 − 应计金额；正数是账单多收，负数是账单少收或没算。",
        "5. 重量不符：计费重量和寄件重量差超过 %.2f kg。" % tol,
        "6. 单价不符：账单单价和报价差超过 0.01 元/kg。",
        "7. 无寄件记录的对账单单，差异全额计入，部门记「无法归属」。",
        "8. 未计费的寄件单，差异 = −应计金额，归到寄件人所在部门。",
        "9. 「按部门」里的对账单数含对账单有、寄件记录无的单（部门记「无法归属」），和寄件单数不一定相等。",
        "10. 本表不含月结折扣返还、超重罚款、保价费以外的合同条款，有争议以回单和合同为准。",
    ]
    for i, t in enumerate(notes, 1):
        ws4.cell(i, 1, t)
    ws4.column_dimensions["A"].width = 96

    wb.save(str(out))


# ---------- 子命令 ----------

def cmd_recon(a):
    f1, n1, c1, r1, h1 = load_one(hk.need_file(a.send, ".xlsx", ".csv", ".xls"), "send", a.send_sheet)
    f2, n2, c2, r2_, h2 = load_one(hk.need_file(a.bill, ".xlsx", ".csv", ".xls"), "bill", a.bill_sheet)
    require_cols(c1, "send")
    require_cols(c2, "bill")
    sends = parse_send(r1, h1, c1)
    bills = parse_bill(r2_, h2, c2)
    if not sends:
        raise hk.UserError("寄件记录里没有数据行：第 1 行是表头，从第 2 行开始一单一行")
    if not bills:
        raise hk.UserError("对账单里没有数据行：第 1 行是表头，从第 2 行开始一行一条")
    tol = a.tol
    orders, sdups, bdups = analyze(sends, bills, tol, a.price_tol)
    s = totals(orders, bills)
    depts = dept_stat(orders)

    print(f"读到寄件记录 {len(sends)} 单（{f1.name}，工作表「{n1}」）、"
          f"对账单 {len(bills)} 条（{f2.name}，工作表「{n2}」）")
    print(f"认出：寄件记录 {len(c1)} 列，对账单 {len(c2)} 列")
    missing = [SEND_NAME[r] for r in ("dept", "rate", "weight") if r not in c1]
    if missing:
        print("  ⚠ 寄件记录没有这些列：" + "、".join(missing))
    missing = [BILL_NAME[r] for r in ("bweight", "rate", "freight") if r not in c2]
    if missing:
        print("  ⚠ 对账单没有这些列：" + "、".join(missing))
    print()
    lost = [b for b in bills if not b["no"]]
    if lost:
        print(f"  ⚠ 对账单有 {len(lost)} 行没填单号，没参与对账：补上单号再跑")
    print(f"匹配 {s['matched']} 单；对账单有、寄件记录无 {s['orphan']} 单；"
          f"寄件记录有、对账单无 {s['unbilled']} 单；对账单重复单号 {s['dup']} 条（只算一次）")
    print()
    print("一、异常")
    if s["tags"]:
        print("  " + "、".join(f"{k} {v} 条" for k, v in s["tags"].items()))
    else:
        print("  没有异常。")
    if s["hints"]:
        print("  提示：" + "、".join(f"{k} {v} 条" for k, v in s["hints"].items()))
    print()
    print("二、金额")
    print(f"  对账单 {money(s['paid'])} − 应计 {money(s['due'])} = 差异 {signed(s['diff'])}"
          f"（差异率 {pct(s['ratio'])}）")
    if s["diff"] > 0:
        print("  正数表示账单多收，要从下月账单里扣回来或者找快递公司冲回。")
    elif s["diff"] < 0:
        print("  负数表示账单少收，确认是不是月底截单没算进来，别等着下月突然补一笔。")
    print()
    print("三、差异最大的 10 单")
    top = sorted(orders, key=lambda o: -abs(o["diff"] or 0))[:10]
    print_table(["单号", "部门", "状态", "应计", "对账单", "差异", "异常"],
                [[o["no"], o["dept"], o["kind"], money(o["due"]), money(o["paid"]),
                  signed(o["diff"]), o["tags"] or "正常"] for o in top])
    print()
    print("四、按部门")
    print_table(["部门", "单数", "应计", "对账单", "差异", "差异率", "异常单"],
                [[x["dept"], x["n"], money(x["due"]), money(x["paid"]), signed(x["diff"]),
                  pct(x["ratio"]), x["bad"]] for x in depts])
    print()

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out = hk.new_path(out_dir / "快递对账.xlsx")
    build_xlsx(out, orders, s, depts, f1.name, f2.name, tol)
    print("已生成：")
    print(f"  {out}")
    print("    4 张表：逐单对账（异常标红、附加费提示标黄）、差异清单（按差异金额排序）、按部门、对账口径")
    print("\n先把「无寄件记录」和「重复计费」两类的单号发给快递公司，这两类是直接多付的钱。")
    return 0


def cmd_check(a):
    if a.send or a.bill:
        if not (a.send and a.bill):
            raise hk.UserError("查表要同时给寄件记录和对账单两个文件；不带文件就是内置算例自检")
        return check_files(a)
    return self_test()


def self_test():
    from collections import Counter

    bad = 0

    def want(name, got, exp):
        nonlocal bad
        ok = (got == exp) if not isinstance(exp, float) else (abs(got - exp) < 0.005)
        if not ok:
            bad += 1
        print(f"  {'✔' if ok else '✘'} {name}：{got}" + ("" if ok else f"（应为 {exp}）"))

    print("快递对账自检：内置算例（30 单寄件、32 条对账单）\n")
    sends = [dict(x) for x in sample_sends(date(2026, 12, 6))]
    bills = [dict(x) for x in sample_bills(date(2026, 12, 6), sends)]
    orders, _, _ = analyze(sends, bills, W_TOL, P_TOL)
    s = totals(orders, bills)
    depts = {x["dept"]: x["diff"] for x in dept_stat(orders)}
    kind = Counter(o["kind"] for o in orders)

    want("寄件记录单数", len(sends), 30)
    want("对账单条数", len(bills), 32)
    want("对账单不同单号", len({b["no"] for b in bills}), 31)
    want("已匹配", kind["已匹配"], 29)
    want("无寄件记录", s["tags"].get("无寄件记录", 0), 2)
    want("重量不符", s["tags"].get("重量不符", 0), 3)
    want("单价不符", s["tags"].get("单价不符", 0), 1)
    want("未计费", s["tags"].get("未计费", 0), 1)
    want("重复计费", s["tags"].get("重复计费", 0), 1)
    want("应计合计", s["due"], 834.70)
    want("对账单合计", s["paid"], 887.30)
    want("差异金额", s["diff"], 52.60)
    want("差异率", round(s["ratio"] * 100, 2), 6.30)
    want("销售部差异", depts.get("销售部"), 5.00)
    want("采购部差异", depts.get("采购部"), 9.00)
    want("财务部差异", depts.get("财务部"), -15.00)
    want("行政部差异", depts.get("行政部"), 0.00)
    want("生产部差异", depts.get("生产部"), 15.60)
    want("无法归属差异", depts.get("无法归属"), 38.00)
    want("重复计费的单只算一次（SF-0010 金额不变）",
         [o["paid"] for o in orders if o["no"] == "SF-0010"][0], 60.00)

    print("\n边界算例：走真实的读表逻辑")
    srows = [["单号", "寄件日期", "寄件人", "部门", "目的地", "重量(kg)", "件数", "渠道", "报价(元/kg)"],
             ["X1", "2026-12-01", "甲", "行政部", "北京", 2.0, 1, "顺丰", 10],
             ["X2", "2026-12-02", "乙", "行政部", "上海", 3.0, 1, "顺丰", 10]]
    brows = [["单号", "计费重量(kg)", "单价(元/kg)", "运费", "附加费", "燃油费", "折扣", "金额"],
             ["X1", 2.3, 10.0, None, 0, 0, 0, None],
             ["X2", 3.0, None, None, 0, 0, 0, 28.5]]
    sh, sc = find_header(srows, "send")
    ss = parse_send(srows, sh, sc)
    bh, bc = find_header(brows, "bill")
    bb = parse_bill(brows, bh, bc)
    o2, _, _ = analyze(ss, bb, W_TOL, P_TOL)
    got = {o["no"]: o for o in o2}
    want("没填运费时按 计费重量 × 单价 算（X1）", got["X1"]["paid"], 23.00)
    want("重量差 0.3kg 在容差内，不标重量不符（X1）", got["X1"]["n_bad"], 0)
    want("账单只给金额列的，直接用金额（X2）", got["X2"]["paid"], 28.50)
    want("X2 单价从运费反推后和报价一致，不标单价不符", got["X2"]["n_bad"], 0)

    print()
    if bad:
        print(f"结论：{bad} 项对不上，先修脚本再用。")
        return 2
    print("结论：30 单算例的匹配、异常、差异金额和按部门归集都对，可以出账。")
    return 0


def check_files(a):
    _, n1, c1, r1, h1 = load_one(hk.need_file(a.send, ".xlsx", ".csv", ".xls"), "send", a.send_sheet)
    _, n2, c2, r2_, h2 = load_one(hk.need_file(a.bill, ".xlsx", ".csv", ".xls"), "bill", a.bill_sheet)
    require_cols(c1, "send")
    require_cols(c2, "bill")
    sends = parse_send(r1, h1, c1)
    bills = parse_bill(r2_, h2, c2)
    orders, sdups, bdups = analyze(sends, bills, a.tol, a.price_tol)
    print(f"快递对账检查：寄件记录 {len(sends)} 单（工作表「{n1}」）、"
          f"对账单 {len(bills)} 条（工作表「{n2}」）")
    print("寄件记录认出：" + "、".join(SEND_NAME[r] for r in SEND_ORDER if r in c1))
    print("对账单认出：" + "、".join(BILL_NAME[r] for r in BILL_ORDER if r in c2))
    print()
    b = [i for s_ in sends + bills for i in s_["issues"] if i[0] == "✘"]
    w = [i for s_ in sends + bills for i in s_["issues"] if i[0] == "⚠"]
    h = [i for s_ in sends + bills for i in s_["issues"] if i[0] == "·"]
    for tag, items, head in (("✘", b, "必须改"), ("⚠", w, "留意"), ("·", h, "提示")):
        print(f"{tag} {head}（{len(items)}）")
        for i, (lv, name, what, fix) in enumerate(items, 1):
            print(f"  {i}. {what}")
            print(f"     怎么改：{fix}")
        print()
    dups = len(sdups) + len(bdups)
    print(f"合计：寄件记录 ✘ {len(b)}、⚠ {len(w)}；重复单号 {dups} 个（对账时只算一次）")
    return 0 if not b else 2


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    base = parse_date(a.today) if a.today else date.today()
    if base is None:
        raise hk.UserError(f"--today 认不出日期：{a.today}，写成 2026-12-06 这样")
    sends = sample_sends(base)
    bill_rows = sample_bills(base, sends)

    out = Path(a.out).expanduser() if a.out else Path.cwd()
    if out.suffix.lower() == ".xlsx":
        out = out.parent
    out.mkdir(parents=True, exist_ok=True)
    f1 = hk.new_path(out / "寄件记录.xlsx")
    f2 = hk.new_path(out / "对账单.xlsx")

    def sheet(path, title, head, rows, widths, date_cols, num_cols):
        wb = Workbook()
        ws = wb.active
        ws.title = title
        ws["A1"] = f"示例{title}（单号、人名、金额都是编的，只用来试 check / recon）"
        ws["A1"].font = Font(bold=True, size=12)
        for j, h in enumerate(head, 1):
            c = ws.cell(2, j, h)
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="DCE6F1")
            c.alignment = Alignment(horizontal="center")
        for i, r in enumerate(rows, 3):
            for j, v in enumerate(r, 1):
                c = ws.cell(i, j, v)
                if j in date_cols:
                    c.number_format = "yyyy-mm-dd"
                elif j in num_cols:
                    c.number_format = "#,##0.00"
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = "C3"
        wb.save(str(path))

    srows = [(x["no"], x["date"], x["sender"], x["dept"], x["dest"], x["weight"], x["pkgs"],
              x["channel"], x["rate"]) for x in sends]
    sheet(f1, "寄件记录",
          ["单号", "寄件日期", "寄件人", "部门", "目的地", "重量(kg)", "件数", "渠道", "报价(元/kg)"],
          srows, [14, 12, 9, 10, 10, 9, 7, 9, 11], {2}, {6, 9})

    brows = [(b["no"], b["date"], b["bweight"], b["rate"], b["freight"], b["extra"], b["fuel"],
              b["discount"]) for b in bill_rows]
    sheet(f2, "对账单",
          ["单号", "寄件日期", "计费重量(kg)", "单价(元/kg)", "运费", "附加费", "燃油费", "折扣"],
          brows, [14, 12, 12, 11, 10, 10, 10, 9], {2}, {3, 4, 5, 6, 7, 8})

    print(f"已存：{f1}（{len(sends)} 单寄件记录）")
    print(f"已存：{f2}（{len(bill_rows)} 条对账单）")
    print("这份示例故意留了这些差异，用来试 recon 能不能找出来：")
    print("  1. 对账单上有 BD-9001、BD-9002 两单，寄件记录里没有 → 无寄件记录（差异全额，部门无法归属）")
    print("  2. SF-0005、SF-0015、SF-0025 的计费重量比寄件重量多 0.6～1.2 kg → 重量不符")
    print("  3. SF-0018 的账单单价 14 元/kg，报价 12 元/kg → 单价不符")
    print("  4. SF-0019 寄了但没在对账单里出现 → 未计费")
    print("  5. SF-0010 在对账单里出现两次 → 重复计费，只算一次")
    print("  另：SF-0012 带附加费、燃油费和折扣，走通这三列的算法。")
    print("\n接着跑：recon 寄件记录.xlsx 对账单.xlsx　和　check（不带文件是自检）")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读寄件记录和对账单、能写对账 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    from decimal import Decimal as _D  # noqa: F401
    print("金额按四舍五入到分（Decimal，不是银行家舍入）；只用标准库和 openpyxl。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


# ---------- 示例数据 ----------

def sample_sends(base):
    def d(n):
        return base + timedelta(days=int(n))

    raw = [
        ("SF-0001", -28, "张伟", "销售部", "上海", 2.0, 1, "顺丰", 10),
        ("SF-0002", -27, "张伟", "销售部", "北京", 3.5, 1, "顺丰", 12),
        ("SF-0003", -26, "李娜", "采购部", "广州", 1.0, 1, "顺丰", 15),
        ("SF-0004", -26, "王强", "财务部", "深圳", 0.5, 1, "顺丰", 20),
        ("SF-0005", -25, "赵鹏", "生产部", "苏州", 8.0, 2, "德邦", 6),
        ("SF-0006", -24, "孙悦", "行政部", "杭州", 1.2, 1, "顺丰", 15),
        ("SF-0007", -23, "张伟", "销售部", "成都", 4.0, 1, "顺丰", 12),
        ("SF-0008", -22, "李娜", "采购部", "武汉", 2.5, 1, "顺丰", 12),
        ("SF-0009", -21, "王强", "财务部", "西安", 1.0, 1, "顺丰", 15),
        ("SF-0010", -20, "赵鹏", "生产部", "宁波", 12.0, 3, "德邦", 5),
        ("SF-0011", -19, "孙悦", "行政部", "南京", 0.8, 1, "顺丰", 18),
        ("SF-0012", -18, "张伟", "销售部", "天津", 2.0, 1, "顺丰", 10),
        ("SF-0013", -17, "李娜", "采购部", "青岛", 3.0, 1, "顺丰", 12),
        ("SF-0014", -16, "王强", "财务部", "重庆", 1.5, 1, "顺丰", 12),
        ("SF-0015", -15, "赵鹏", "生产部", "合肥", 6.0, 2, "德邦", 6),
        ("SF-0016", -14, "孙悦", "行政部", "福州", 1.0, 1, "顺丰", 15),
        ("SF-0017", -13, "张伟", "销售部", "长沙", 2.5, 1, "顺丰", 12),
        ("SF-0018", -12, "李娜", "采购部", "郑州", 4.5, 1, "顺丰", 12),
        ("SF-0019", -11, "王强", "财务部", "昆明", 1.0, 1, "顺丰", 15),
        ("SF-0020", -10, "赵鹏", "生产部", "无锡", 9.0, 3, "德邦", 5),
        ("SF-0021", -9, "孙悦", "行政部", "济南", 0.6, 1, "顺丰", 18),
        ("SF-0022", -8, "张伟", "销售部", "大连", 2.0, 1, "顺丰", 10),
        ("SF-0023", -7, "李娜", "采购部", "沈阳", 3.5, 1, "顺丰", 12),
        ("SF-0024", -6, "王强", "财务部", "贵阳", 2.0, 1, "顺丰", 12),
        ("SF-0025", -5, "赵鹏", "生产部", "常州", 7.0, 2, "德邦", 6),
        ("SF-0026", -4, "孙悦", "行政部", "厦门", 1.0, 1, "顺丰", 15),
        ("SF-0027", -3, "张伟", "销售部", "南宁", 1.5, 1, "顺丰", 15),
        ("SF-0028", -2, "李娜", "采购部", "太原", 2.0, 1, "顺丰", 12),
        ("SF-0029", -1, "王强", "财务部", "兰州", 1.0, 1, "顺丰", 15),
        ("SF-0030", 0, "赵鹏", "生产部", "嘉兴", 5.0, 2, "德邦", 6),
    ]
    return [{"row": i + 3, "no": no, "date": d(off), "sender": sd, "dept": dp, "dest": ds,
             "weight": w, "pkgs": p, "channel": ch, "rate": r, "note": "",
             "issues": [], "bad": [], "warn": [], "hint": []}
            for i, (no, off, sd, dp, ds, w, p, ch, r) in enumerate(raw)]


BILL_SKIP = {"SF-0019"}                      # 寄件记录有、对账单没有
BILL_WEIGHT = {"SF-0005": 8.6, "SF-0015": 7.2, "SF-0025": 7.8}   # 计费重量多算
BILL_RATE = {"SF-0018": 14.0}                # 单价高于报价 2 元
BILL_SUR = {"SF-0012": (4.0, 2.0, 1.0)}      # 附加费、燃油费、折扣
BILL_EXTRA = [("BD-9001", -5, 2.0, 10.0), ("BD-9002", -2, 1.5, 12.0)]  # 寄件记录里没有
BILL_DUP = "SF-0010"                         # 同一单号计两次


def sample_bills(base, sends):
    def d(n):
        return base + timedelta(days=int(n))

    out = []
    for s in sends:
        no = s["no"]
        if no in BILL_SKIP:
            continue
        bw = BILL_WEIGHT.get(no, s["weight"])
        rate = BILL_RATE.get(no, s["rate"])
        extra, fuel, disc = BILL_SUR.get(no, (0.0, 0.0, 0.0))
        out.append({"row": len(out) + 3, "no": no, "date": s["date"], "bweight": bw, "rate": rate,
                    "freight": r2(bw * rate), "extra": extra, "fuel": fuel, "discount": disc,
                    "amount_raw": None, "note": "", "dup": False,
                    "issues": [], "bad": [], "warn": [], "hint": []})
        if no == BILL_DUP:
            out.append({"row": len(out) + 3, "no": no, "date": s["date"], "bweight": bw, "rate": rate,
                        "freight": r2(bw * rate), "extra": extra, "fuel": fuel, "discount": disc,
                        "amount_raw": None, "note": "上月漏结补计", "dup": True,
                        "issues": [], "bad": [], "warn": [], "hint": []})
    for no, off, bw, rate in BILL_EXTRA:
        out.append({"row": len(out) + 3, "no": no, "date": d(off), "bweight": bw, "rate": rate,
                    "freight": r2(bw * rate), "extra": 0.0, "fuel": 0.0, "discount": 0.0,
                    "amount_raw": None, "note": "", "dup": False,
                    "issues": [], "bad": [], "warn": [], "hint": []})
    for b in out:
        finalize_bill(b)
    return out


def main(argv=None):
    p = argparse.ArgumentParser(prog="cr.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("recon", help="对账：出对账 Excel、差异清单、按部门汇总")
    c.add_argument("send", help="寄件记录")
    c.add_argument("bill", help="快递对账单")
    c.add_argument("--send-sheet", help="寄件记录里第几张表")
    c.add_argument("--bill-sheet", help="对账单里第几张表")
    c.add_argument("--tol", type=float, default=W_TOL, help="计费重量容差（kg），默认 0.5")
    c.add_argument("--price-tol", type=float, default=P_TOL, help="单价容差（元/kg），默认 0.01")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="不带文件：用内置算例自检；带两个文件：查数据质量")
    c.add_argument("send", nargs="?", help="寄件记录；不给就跑内置算例")
    c.add_argument("bill", nargs="?", help="对账单")
    c.add_argument("--send-sheet")
    c.add_argument("--bill-sheet")
    c.add_argument("--tol", type=float, default=W_TOL)
    c.add_argument("--price-tol", type=float, default=P_TOL)
    c = s.add_parser("sample", help="造示例：30 单寄件记录 + 32 条对账单")
    c.add_argument("--out", help="存到哪个目录")
    c.add_argument("--today", help="按哪天造数据（默认今天）")
    return hk.run(p, {"recon": cmd_recon, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
