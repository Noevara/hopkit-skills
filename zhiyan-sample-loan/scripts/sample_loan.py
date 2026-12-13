"""样品借还台账：读样品目录（样品号、名称、规格、单价、库存数量、存放位置）和借还记录（样品号、
借用人、客户、借出日、应还日、归还日、数量、已还数量、状态、押金），算在借、可借、超期天数、
实际借用天数、押金应退、损耗或丢失赔偿和实际退回；按客户、按样品汇总在借数量、押金余额、赔偿
金额；查借出超库存、同一样品多条未归还、归还日早于借出日、超期未还、押金为 0、状态缺失；
出借还台账、超期清单、押金结算表三个 Excel。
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

DISCLAIM = ("样品台账只按表里的目录和借还记录算：库存数量、单价以仓库和财务台账为准，押金以实际收退为准；"
            "损耗、丢失的样品已经不在库，确认后要把库存数量核减掉；超期天数按基准日算，催还以借用协议为准。")

DEF_SOON_DAYS = 7      # 还有几天到期算「即将到期」
CAT_FILE = "samples.xlsx"
LOAN_FILE = "loans.xlsx"
CENT = Decimal("0.01")
ZERO = Decimal("0")

# ---------- 表头 ----------

CAT_ALIASES = {
    "code": ("样品号", "样品编号", "样品编码", "产品编号", "料号", "编号"),
    "name": ("名称", "样品名称", "产品名称", "品名", "物品名称"),
    "spec": ("规格", "规格型号", "型号规格", "型号", "规格/型号"),
    "price": ("单价", "样品单价", "参考单价", "成本单价", "价值", "金额"),
    "stock": ("库存数量", "库存", "在库数量", "库存件数", "库存数", "数量"),
    "loc": ("存放位置", "存放地点", "库位", "位置", "存放", "仓位"),
    "note": ("备注", "说明", "备注说明"),
}
CAT_ORDER = ["code", "name", "spec", "price", "stock", "loc", "note"]

LOAN_ALIASES = {
    "code": ("样品号", "样品编号", "样品编码", "产品编号", "料号", "编号"),
    "borrower": ("借用人", "借用人员", "借出人", "领取人", "使用人", "申请人", "经办人", "姓名"),
    "customer": ("客户", "客户名称", "借用单位", "租用单位", "单位", "客户单位", "对方单位"),
    "date": ("借出日", "借出日期", "借用日期", "出库日期", "领用日期", "日期"),
    "due": ("应还日", "应还日期", "计划归还日", "约定归还日", "到期日", "归还期限"),
    "ret": ("归还日", "归还日期", "实际归还日", "返还日", "退库日", "还回日期"),
    "qty": ("数量", "借出数量", "借用数量", "件数", "领用数量"),
    "back": ("已还数量", "已归还数量", "已还件数", "已还", "归还数量", "已退数量"),
    "status": ("状态", "借用状态", "当前状态", "单据状态", "处理状态"),
    "deposit": ("押金", "押金金额", "保证金", "押金（元）", "押金金额（元）"),
    "claim": ("借用单号", "借出单号", "借用编号", "单号", "单据号", "领用单号"),
    "note": ("备注", "说明", "备注说明"),
}
LOAN_ORDER = ["code", "borrower", "customer", "date", "due", "ret", "qty", "back",
              "status", "deposit", "claim", "note"]

CAT_NAME = {"code": "样品号", "name": "名称", "spec": "规格", "price": "单价",
            "stock": "库存数量", "loc": "存放位置", "note": "备注"}
LOAN_NAME = {"code": "样品号", "borrower": "借用人", "customer": "客户", "date": "借出日",
             "due": "应还日", "ret": "归还日", "qty": "数量", "back": "已还数量",
             "status": "状态", "deposit": "押金", "claim": "借用单号", "note": "备注"}

ST_OUT = ("借出", "在借", "未还", "借用中", "已借出", "外借", "部分归还", "部分还")
ST_BACK = ("已还", "已归还", "归还", "已退回", "已返还", "已完成", "已结束", "结案")
ST_DMG = ("损耗", "损坏", "破损", "报废", "毁损", "损坏赔偿")
ST_LOST = ("丢失", "遗失", "丢件", "灭失")

ST_LABEL = {"out": "借出", "returned": "已还", "damaged": "损耗", "lost": "丢失", "?": "认不出"}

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


def score_cat(cols):
    if "code" not in cols:
        return -1
    if not any(k in cols for k in ("stock", "price", "loc")):
        return -1
    return len(cols) + (2 if "stock" in cols else 0) + (1 if "name" in cols else 0)


def score_loan(cols):
    if "code" not in cols:
        return -1
    if not any(k in cols for k in ("borrower", "status", "customer", "due")):
        return -1
    sc = len(cols) + (2 if "status" in cols else 0) + (2 if "deposit" in cols else 0)
    return sc + (2 if "date" in cols else 0)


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
    """一次读进所有工作表：样品目录和借还记录常常就在同一个文件里"""
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        import csv
        import io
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


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(CENT, rounding=ROUND_HALF_UP)


def dsum(xs):
    return q(sum(xs, ZERO))


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def fmt_d(d):
    return "" if d is None else d.isoformat()


def status_of(text):
    t = norm(text)
    if not t:
        return "?"
    if "部分" in t:
        return "out"
    if any(k in t for k in ST_BACK):
        return "returned"
    if any(k in t for k in ST_LOST):
        return "lost"
    if any(k in t for k in ST_DMG):
        return "damaged"
    if any(k in t for k in ST_OUT):
        return "out"
    return "?"


# ---------- 解析 ----------

def parse_catalog(rows, hrow, cols):
    out, probs = {}, []

    def g(row, role):
        j = cols.get(role)
        return row[j] if j is not None and j < len(row) else None

    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        code = str(g(row, "code") or "").strip()
        name = str(g(row, "name") or "").strip()
        first = code or name
        if first.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        if not code:
            if name:
                probs.append(("⚠", name, i + 1, "这一行有名称但没有样品号",
                              "补上样品号：借还记录按样品号对目录，没有样品号这一行用不上"))
            continue
        key = norm(code)
        if key in out:
            probs.append(("⚠", name or code, i + 1,
                          f"（样品目录）样品号「{code}」出现两次",
                          "一个样品只留一行；重复的话库存、单价按第一次出现的那行算"))
            continue
        rec = {"row": i + 1, "code": code, "name": name,
               "spec": str(g(row, "spec") or "").strip(),
               "loc": str(g(row, "loc") or "").strip(),
               "note": str(g(row, "note") or "").strip(),
               "price": to_dec(g(row, "price")), "stock": to_dec(g(row, "stock"))}
        if rec["price"] is not None:
            rec["price"] = q(rec["price"])
        if rec["stock"] is not None:
            rec["stock"] = q(rec["stock"])
        out[key] = rec
    return out, probs


def parse_loans(rows, hrow, cols):
    out = []

    def g(row, role):
        j = cols.get(role)
        return row[j] if j is not None and j < len(row) else None

    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        code = str(g(row, "code") or "").strip()
        borrower = str(g(row, "borrower") or "").strip()
        first = code or borrower
        if first.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        out.append({
            "row": i + 1, "code": code, "borrower": borrower,
            "customer": str(g(row, "customer") or "").strip(),
            "claim": str(g(row, "claim") or "").strip(),
            "status_raw": str(g(row, "status") or "").strip(),
            "note": str(g(row, "note") or "").strip(),
            "date": parse_date(g(row, "date")),
            "due": parse_date(g(row, "due")),
            "ret": parse_date(g(row, "ret")),
            "qty": to_dec(g(row, "qty")),
            "back": to_dec(g(row, "back")),
            "deposit": to_dec(g(row, "deposit")),
            "raw": {"date": g(row, "date"), "qty": g(row, "qty"),
                    "deposit": g(row, "deposit")},
        })
    return out


# ---------- 计算 ----------

def analyze(loans, catalog, today, soon=DEF_SOON_DAYS, extra=None):
    rows = [dict(e) for e in loans]
    problems = list(extra or [])

    def add(lv, who, row, what, fix):
        problems.append({"lv": lv, "who": who, "row": row, "what": what, "fix": fix})

    for r in rows:
        code = r["code"]
        who = r["borrower"] or code or "记录"
        st = status_of(r["status_raw"])
        r["st"] = st
        cat = catalog.get(norm(code)) if code else None
        r["cat"] = cat

        if not code:
            add("✘", who, r["row"], "没填样品号", "样品号必填：借还记录靠它跟样品目录对上")
        elif cat is None:
            hit = next((c for c in catalog.values() if c["name"] and c["name"] == code), None)
            if hit is not None:
                r["cat"] = hit
                add("·", who, r["row"], f"样品号位置写的是名称「{code}」，按目录对到了 {hit['code']}",
                    "样品号那列统一写编号，名称另放一列，免得对错")
            else:
                add("✘", who, r["row"], f"样品号「{code}」在样品目录里找不到",
                    "核对样品号是不是抄错了；目录里没有的样品，先在样品目录里补上")

        if st == "?":
            if r["status_raw"]:
                add("✘", who, r["row"], f"状态认不出：{r['status_raw']}",
                    "状态只能写：借出 / 已还 / 损耗 / 丢失（部分归还写「借出」，另填「已还数量」列）")
            else:
                add("✘", who, r["row"], "状态没填，这笔算不算在借说不清",
                    "补上状态：借出 / 已还 / 损耗 / 丢失；没填的行不计入在借和押金结算")

        if r["date"] is None:
            add("✘", who, r["row"],
                f"借出日认不出：{r['raw']['date'] if r['raw']['date'] is not None else '（空）'}",
                "改成 2026-12-05、2026/12/5、2026年12月5日、20261205 或 Excel 日期；"
                "超期天数和借用天数都靠它")
        if r["due"] is None and st == "out":
            add("⚠", who, r["row"], "借出中但没填应还日",
                "补上应还日：不填就算不出超期，催还也没依据")
        if r["due"] and r["date"] and r["due"] < r["date"]:
            add("⚠", who, r["row"], f"应还日 {fmt_d(r['due'])} 早于借出日 {fmt_d(r['date'])}",
                "核对日期：应还日一般晚于借出日，抄反了超期天数会多算一大截")

        qty = r["qty"]
        if qty is None:
            add("✘", who, r["row"],
                f"数量认不出：{r['raw']['qty'] if r['raw']['qty'] is not None else '（空）'}",
                "只写数字（3、3.0、1,000），别写「三台」「约 5」")
            qty = ZERO
        elif qty <= 0:
            add("✘", who, r["row"], f"数量是 {money(qty)}，不是正数",
                "借出数量一律写正数；退回、损耗另外记在状态和已还数量里")
            qty = ZERO
        back = r["back"]
        if back is None:
            back = qty if st == "returned" else ZERO
        if back < 0:
            add("✘", who, r["row"], f"已还数量是 {money(back)}，不能是负数",
                "已还数量写实际还回来的件数，没还就写 0 或留空")
            back = ZERO
        if back > qty:
            add("✘", who, r["row"], f"已还数量 {money(back)} 超过借出数量 {money(qty)}",
                "已还数量不能多于借出数量：核一下是不是两笔借还记到一行里了")
            back = qty
        r["qty_s"] = qty
        r["back_s"] = back
        r["out_"] = q(qty - back) if st == "out" else ZERO

        if st == "returned" and back < qty:
            add("⚠", who, r["row"],
                f"状态是已还，但只还了 {money(back)} 件，还差 {money(qty - back)} 件",
                "没还完的改成「借出」并填已还数量，或者把剩下的另起一行记在借")
        if st == "out" and qty > 0 and back >= qty:
            add("⚠", who, r["row"],
                f"已还数量 {money(back)} 件等于借出数量，状态还是「借出」",
                "还完了就把状态改成「已还」并填归还日；不改的话押金会一直挂在在借里，退不出去")
        if st == "returned" and r["ret"] is None:
            add("⚠", who, r["row"], "状态是已还，但没填归还日",
                "补上归还日：实际借用天数靠它算，押金结算也按归还日")
        if st == "out" and r["ret"] is not None and back == 0:
            add("⚠", who, r["row"],
                f"填了归还日 {fmt_d(r['ret'])}，但已还数量是 0",
                "归还日和已还数量对不上：要么改成已还，要么把归还日去掉")
        if r["ret"] and r["date"] and r["ret"] < r["date"]:
            add("✘", who, r["row"],
                f"归还日 {fmt_d(r['ret'])} 早于借出日 {fmt_d(r['date'])}",
                "核对日期：多半是年份或月份抄错，实际借用天数会变成负数")

        dep = r["deposit"]
        if dep is None:
            dep = ZERO
        elif dep < 0:
            add("⚠", who, r["row"], f"押金是 {money(dep)}，负数说不通",
                "押金写实际收的正数；退押金记在结算里，不要在借还记录里写负数")
            dep = ZERO
        r["dep_s"] = q(dep)
        if st in ("out", "returned", "damaged", "lost") and dep == 0:
            add("⚠", who, r["row"], "押金是 0 或没填",
                "样品外借一般要收押金：补上金额；确实不收（内部借用）的写「无」并在备注里说明")

        price = cat["price"] if cat else None
        r["price"] = price
        comp = ZERO
        if st in ("damaged", "lost"):
            if price is None:
                add("⚠", who, r["row"], "样品目录里没有单价，损耗或丢失的赔偿算不出",
                    "在样品目录里补上单价（按重置价或账面价），赔偿 = 单价 × 数量")
            else:
                comp = q(price * qty)
        r["comp"] = comp

        if st in ("returned", "damaged", "lost"):
            r["refund_due"] = q(dep)
            r["actual"] = q(dep - comp)
        else:
            r["refund_due"] = None
            r["actual"] = None

        od = 0
        if st == "out" and r["out_"] > 0 and r["due"] is not None:
            od = (today - r["due"]).days
            if od > 0:
                add("⚠", who, r["row"],
                    f"超期未还 {od} 天（应还 {fmt_d(r['due'])}，还有 {money(r['out_'])} 件没还）",
                    "今天就把催还发出去：先电话确认，再补书面催还；"
                    "确实要不回来的，按丢失走赔偿结算")
            elif od == 0:
                add("·", who, r["row"], f"今天到期（应还 {fmt_d(r['due'])}）",
                    "到期当天提醒一次，别直接算超期")
        r["overdue"] = max(od, 0)

        if st == "returned" and r["ret"] and r["date"] and r["ret"] >= r["date"]:
            r["days"] = (r["ret"] - r["date"]).days
        elif st == "out" and r["date"] and 0 < back < qty:
            r["days"] = (today - r["date"]).days
            add("·", who, r["row"],
                f"部分归还：借 {money(qty)} 件，已还 {money(back)} 件，还有 {money(qty - back)} 件在借"
                f"（已借 {r['days']} 天）",
                "部分归还按「借出」记，已还数量填清楚；押金等全部还清再退")
        else:
            r["days"] = None

        if st in ("damaged", "lost") and cat is not None:
            add("·", who, r["row"],
                f"{ST_LABEL[st]} {money(qty)} 件，赔偿 {money(comp)}（单价 {money(price)} × 数量）",
                "确认后把样品目录里的库存数量核减掉，别让损耗的样品还挂在可借里")

    rows.sort(key=lambda e: (e["date"] or date(1900, 1, 1), e["row"]))

    # 按样品
    per_code = {}
    for key, c in catalog.items():
        per_code[key] = {"cat": c, "on": ZERO, "dep": ZERO, "comp": ZERO, "refund": ZERO,
                         "actual": ZERO, "out_n": 0, "n": 0, "lost_n": 0, "overdue_n": 0,
                         "out_rows": []}
    for r in rows:
        cat = r["cat"]
        if cat is None:
            continue
        key = norm(cat["code"])
        p = per_code.setdefault(key, {"cat": cat, "on": ZERO, "dep": ZERO, "comp": ZERO,
                                      "refund": ZERO, "actual": ZERO, "out_n": 0, "n": 0,
                                      "lost_n": 0, "overdue_n": 0, "out_rows": []})
        p["n"] += 1
        if r["st"] == "out":
            p["on"] = q(p["on"] + r["out_"])
            p["dep"] = q(p["dep"] + r["dep_s"])
            p["out_n"] += 1
            p["out_rows"].append(r)
            if r["overdue"] > 0:
                p["overdue_n"] += 1
        elif r["st"] in ("returned", "damaged", "lost"):
            p["refund"] = q(p["refund"] + (r["refund_due"] or ZERO))
            p["actual"] = q(p["actual"] + (r["actual"] or ZERO))
            if r["st"] in ("damaged", "lost"):
                p["lost_n"] += 1
                p["comp"] = q(p["comp"] + r["comp"])
    for key, p in per_code.items():
        c = p["cat"]
        p["can"] = q(c["stock"] - p["on"]) if c["stock"] is not None else None
        if c["stock"] is not None and p["on"] > c["stock"]:
            add("✘", c["name"] or c["code"], c["row"],
                f"（样品目录第 {c['row']} 行）在借 {money(p['on'])} 件，超过库存 "
                f"{money(c['stock'])} 件，可借成了 {money(p['can'])}",
                "借出前先看可借数量：要么催回在借的，要么补库存；台账里超出的部分是负的可借")
        if len(p["out_rows"]) > 1:
            rws = "、".join(str(x["row"]) for x in p["out_rows"])
            add("⚠", c["name"] or c["code"], p["out_rows"][0]["row"],
                f"同一样品有 {len(p['out_rows'])} 条未归还记录（第 {rws} 行），在借 {money(p['on'])} 件",
                "同一样品同时借给多家时，确认库存够、押金分开收；"
                "如果是同一笔借还重复登记，删掉重复的那行")

    # 按客户
    per_cust = {}
    for r in rows:
        cname = r["customer"] or "（没写客户）"
        p = per_cust.setdefault(cname, {"n": 0, "out_n": 0, "on": ZERO, "dep": ZERO,
                                        "comp": ZERO, "refund": ZERO, "actual": ZERO,
                                        "overdue_n": 0, "unknown": ZERO})
        p["n"] += 1
        if r["st"] == "out":
            p["out_n"] += 1
            p["on"] = q(p["on"] + r["out_"])
            p["dep"] = q(p["dep"] + r["dep_s"])
            if r["overdue"] > 0:
                p["overdue_n"] += 1
        elif r["st"] in ("returned", "damaged", "lost"):
            p["refund"] = q(p["refund"] + (r["refund_due"] or ZERO))
            p["actual"] = q(p["actual"] + (r["actual"] or ZERO))
            p["comp"] = q(p["comp"] + r["comp"])
        elif r["st"] == "?":
            p["unknown"] = q(p["unknown"] + r["dep_s"])
    for p in per_cust.values():
        p["due_back"] = q(max(ZERO, -p["actual"]))

    total_on = dsum(p["on"] for p in per_code.values())
    total_dep = dsum(p["dep"] for p in per_code.values())
    total_comp = dsum(r["comp"] for r in rows if r["st"] in ("damaged", "lost"))
    total_refund = dsum(r["refund_due"] for r in rows if r["refund_due"] is not None)
    total_actual = dsum(r["actual"] for r in rows if r["actual"] is not None)
    # 需补收按客户净额算：同一客户有退有赔的，先冲抵再让客户补差额
    total_need = dsum(p["due_back"] for p in per_cust.values())
    unknown_dep = dsum(r["dep_s"] for r in rows if r["st"] == "?")

    overdue = [r for r in rows if r["overdue"] > 0]
    soon_list = [r for r in rows if r["st"] == "out" and r["out_"] > 0 and r["due"] is not None
                 and 0 <= (r["due"] - today).days <= soon]

    order = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: (order[p["lv"]], p["row"] or 0))

    return {"rows": rows, "catalog": catalog, "per_code": per_code, "per_cust": per_cust,
            "problems": problems, "overdue": overdue, "soon": soon_list,
            "on": total_on, "dep": total_dep, "comp": total_comp,
            "refund": total_refund, "actual": total_actual, "need": total_need,
            "unknown_dep": unknown_dep, "today": today, "soon_days": soon,
            "settled": [r for r in rows if r["st"] in ("returned", "damaged", "lost")]}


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

def style_head(ws, row, n, fill, font=None):
    from openpyxl.styles import Alignment, Font, PatternFill
    for j in range(1, n + 1):
        c = ws.cell(row, j)
        c.font = font or Font(bold=True)
        c.fill = fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def build_ledger(out, res, meta):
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
    ws.title = "借用明细"
    head = ["序号", "样品号", "名称", "规格", "借用人", "客户", "借出日", "应还日", "归还日",
            "数量", "已还", "在借", "状态", "超期天数", "借用天数", "单价", "押金",
            "赔偿", "应退押金", "实际退回", "借用单号", "备注"]
    ws.append([f"样品借还明细（{meta['n_cat']} 种样品、{len(res['rows'])} 条记录，按 {meta['today']} 算）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    style_head(ws, 3, len(head), head_fill)
    r0 = 4
    for i, e in enumerate(res["rows"], 1):
        cat = e["cat"] or {}
        note = e["note"]
        if e["st"] == "?":
            note = "状态认不出，不计入在借和押金结算" + ("；" + note if note else "")
        ws.append([i, e["code"], cat.get("name", ""), cat.get("spec", ""), e["borrower"],
                   e["customer"], fmt_d(e["date"]), fmt_d(e["due"]), fmt_d(e["ret"]),
                   float(e["qty_s"]), float(e["back_s"]), float(e["out_"]),
                   ST_LABEL.get(e["st"], e["st"]),
                   e["overdue"] or "", e["days"] if e["days"] is not None else "",
                   float(e["price"]) if e["price"] is not None else None,
                   float(e["dep_s"]),
                   float(e["comp"]) if e["comp"] else None,
                   float(e["refund_due"]) if e["refund_due"] is not None else None,
                   float(e["actual"]) if e["actual"] is not None else None,
                   e["claim"], note])
        r = r0 + i - 1
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = box
        for j in (10, 11, 12):
            ws.cell(r, j).number_format = "0.##"
        for j in (16, 17, 18, 19, 20):
            ws.cell(r, j).number_format = "#,##0.00;[Red]-#,##0.00"
        fill = None
        if e["st"] == "?":
            fill = red
        elif e["overdue"] > 0:
            fill = yellow
        elif e["actual"] is not None and e["actual"] < 0:
            fill = red
        if fill:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = fill
    tot = r0 + len(res["rows"])
    ws.cell(tot, 1, "合计").font = Font(bold=True)
    ws.cell(tot, 3, f"共 {len(res['rows'])} 条").font = Font(bold=True)
    ws.cell(tot, 12, float(res["on"])).number_format = "0.##"
    ws.cell(tot, 16, "").number_format = "0.##"
    ws.cell(tot, 17, float(dsum(e["dep_s"] for e in res["rows"]))).number_format = "#,##0.00"
    ws.cell(tot, 18, float(res["comp"])).number_format = "#,##0.00"
    ws.cell(tot, 19, float(res["refund"])).number_format = "#,##0.00"
    ws.cell(tot, 20, float(res["actual"])).number_format = "#,##0.00;[Red]-#,##0.00"
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).font = Font(bold=True)
        ws.cell(tot, j).fill = green
        ws.cell(tot, j).border = box
    for j, w in enumerate([6, 10, 16, 14, 9, 14, 11, 11, 11, 7, 7, 7, 8, 9, 9, 10, 10,
                           10, 10, 10, 14, 28], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "D4"

    # 按样品汇总
    ws2 = wb.create_sheet("按样品汇总")
    head2 = ["样品号", "名称", "规格", "单价", "库存数量", "在借数量", "可借数量",
             "在借押金", "赔偿金额", "损耗丢失", "未还笔数", "存放位置"]
    ws2.append(head2)
    style_head(ws2, 1, len(head2), head_fill)
    for i, (key, p) in enumerate(sorted(res["per_code"].items(), key=lambda kv: kv[1]["cat"]["code"]), 2):
        c = p["cat"]
        ws2.append([c["code"], c["name"], c["spec"],
                    float(c["price"]) if c["price"] is not None else None,
                    float(c["stock"]) if c["stock"] is not None else None,
                    float(p["on"]), float(p["can"]) if p["can"] is not None else None,
                    float(p["dep"]), float(p["comp"]), p["lost_n"] or None,
                    p["out_n"] or None, c["loc"]])
        r = i
        for j in range(1, len(head2) + 1):
            ws2.cell(r, j).border = box
        for j in (4, 8, 9):
            ws2.cell(r, j).number_format = "#,##0.00"
        for j in (5, 6, 7):
            ws2.cell(r, j).number_format = "0.##"
        if p["can"] is not None and p["can"] < 0:
            for j in range(1, len(head2) + 1):
                ws2.cell(r, j).fill = red
    tot2 = len(res["per_code"]) + 2
    ws2.cell(tot2, 1, "合计").font = Font(bold=True)
    ws2.cell(tot2, 6, float(res["on"])).number_format = "0.##"
    ws2.cell(tot2, 8, float(res["dep"])).number_format = "#,##0.00"
    ws2.cell(tot2, 9, float(res["comp"])).number_format = "#,##0.00"
    for j in range(1, len(head2) + 1):
        ws2.cell(tot2, j).font = Font(bold=True)
        ws2.cell(tot2, j).fill = green
        ws2.cell(tot2, j).border = box
    for j, w in enumerate([10, 16, 14, 10, 10, 10, 10, 11, 11, 9, 9, 14], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "B2"

    # 按客户汇总
    ws3 = wb.create_sheet("按客户汇总")
    head3 = ["客户", "记录笔数", "在借笔数", "在借数量", "在借押金", "应退押金",
             "赔偿金额", "实际退回", "需补收", "超期笔数", "状态待定押金"]
    ws3.append(head3)
    style_head(ws3, 1, len(head3), head_fill)
    custs = sorted(res["per_cust"].items(), key=lambda kv: (-kv[1]["on"], kv[0]))
    for i, (name, p) in enumerate(custs, 2):
        ws3.append([name, p["n"], p["out_n"] or None, float(p["on"]), float(p["dep"]),
                    float(p["refund"]), float(p["comp"]), float(p["actual"]),
                    float(p["due_back"]) or None, p["overdue_n"] or None,
                    float(p["unknown"]) or None])
        for j in range(1, len(head3) + 1):
            ws3.cell(i, j).border = box
        for j in (5, 6, 7, 8, 9, 11):
            ws3.cell(i, j).number_format = "#,##0.00;[Red]-#,##0.00"
        ws3.cell(i, 4).number_format = "0.##"
        if p["due_back"] > 0:
            for j in range(1, len(head3) + 1):
                ws3.cell(i, j).fill = yellow
    tot3 = len(custs) + 2
    ws3.cell(tot3, 1, "合计").font = Font(bold=True)
    ws3.cell(tot3, 4, float(res["on"])).number_format = "0.##"
    ws3.cell(tot3, 5, float(res["dep"])).number_format = "#,##0.00"
    ws3.cell(tot3, 6, float(res["refund"])).number_format = "#,##0.00"
    ws3.cell(tot3, 7, float(res["comp"])).number_format = "#,##0.00"
    ws3.cell(tot3, 8, float(res["actual"])).number_format = "#,##0.00;[Red]-#,##0.00"
    ws3.cell(tot3, 9, float(res["need"])).number_format = "#,##0.00"
    ws3.cell(tot3, 11, float(res["unknown_dep"])).number_format = "#,##0.00"
    for j in range(1, len(head3) + 1):
        ws3.cell(tot3, j).font = Font(bold=True)
        ws3.cell(tot3, j).fill = green
        ws3.cell(tot3, j).border = box
    for j, w in enumerate([18, 9, 9, 10, 11, 11, 11, 11, 10, 9, 13], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    # 口径说明
    ws4 = wb.create_sheet("口径说明")
    ws4["A1"] = "这份台账怎么算的"
    ws4["A1"].font = Font(bold=True, size=14)
    lines = [
        ("在借数量", "状态写「借出」的记录的 数量 − 已还数量，逐件相加"),
        ("可借数量", "样品目录的库存数量 − 在借数量；负数说明借超了"),
        ("超期天数", "只对状态「借出」且有剩余未还的：基准日 − 应还日，0 表示今天到期，不算超期"),
        ("借用天数", "已还的记录：归还日 − 借出日；部分归还的按月累计在借天数"),
        ("押金应退", "已还、损耗、丢失的记录按整笔押金算；借出中的押金仍在收，不退"),
        ("赔偿金额", "损耗或丢失：样品单价 × 数量"),
        ("实际退回", "押金应退 − 赔偿；负数表示押金不够赔，客户还要补钱"),
        ("在借押金", "状态「借出」的押金合计，是客户手里还押着的钱"),
        ("未计入", "状态认不出、样品号对不上目录的记录不进汇总，只在异常清单里列出来"),
        ("提醒", "损耗、丢失的样品已经不在库，确认后要把样品目录的库存数量核减掉"),
    ]
    for i, (k, v) in enumerate(lines, 3):
        ws4.cell(i, 1, k).font = Font(bold=True)
        ws4.cell(i, 1).border = box
        ws4.cell(i, 2, v).border = box
        ws4.cell(i, 2).alignment = Alignment(wrap_text=True, vertical="top")
        ws4.merge_cells(start_row=i, start_column=2, end_row=i, end_column=4)
    ws4.column_dimensions["A"].width = 14
    ws4.column_dimensions["B"].width = 40
    ws4.column_dimensions["C"].width = 20
    ws4.column_dimensions["D"].width = 20

    wb.save(str(out))
    return len(res["rows"])


def build_overdue(out, res, meta):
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

    def advice(days):
        if days > 30:
            return "超 30 天：发书面催还并通知销售；仍不还的按丢失结算赔偿"
        if days > 7:
            return "超一周：电话催还，同时发书面提醒"
        return "刚超期：电话或微信提醒一次，约归还时间"

    wb = Workbook()
    ws = wb.active
    ws.title = "超期未还"
    head = ["序号", "样品号", "名称", "借用人", "客户", "借出日", "应还日", "超期天数",
            "在借数量", "单价", "押金", "借用单号", "催还建议"]
    ws.append([f"超期未还清单（按 {meta['today']} 算，共 {len(res['overdue'])} 笔）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append(["超期天数 = 基准日 − 应还日；只列状态「借出」、还有剩余未还的"])
    ws.append(head)
    style_head(ws, 3, len(head), head_fill)
    for i, e in enumerate(res["overdue"], 1):
        cat = e["cat"] or {}
        ws.append([i, e["code"], cat.get("name", ""), e["borrower"], e["customer"],
                   fmt_d(e["date"]), fmt_d(e["due"]), e["overdue"], float(e["out_"]),
                   float(e["price"]) if e["price"] is not None else None,
                   float(e["dep_s"]), e["claim"], advice(e["overdue"])])
        r = 3 + i
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = box
            ws.cell(r, j).alignment = Alignment(vertical="top", wrap_text=(j == 13))
        ws.cell(r, 8).number_format = "0"
        ws.cell(r, 9).number_format = "0.##"
        for j in (10, 11):
            ws.cell(r, j).number_format = "#,##0.00"
        if e["overdue"] > 30:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = red
        elif e["overdue"] > 7:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = yellow
    tot = 4 + len(res["overdue"])
    ws.cell(tot, 1, "合计").font = Font(bold=True)
    ws.cell(tot, 8, f"{len(res['overdue'])} 笔").font = Font(bold=True)
    ws.cell(tot, 9, float(dsum(e["out_"] for e in res["overdue"]))).number_format = "0.##"
    ws.cell(tot, 11, float(dsum(e["dep_s"] for e in res["overdue"]))).number_format = "#,##0.00"
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).font = Font(bold=True)
        ws.cell(tot, j).fill = green
        ws.cell(tot, j).border = box
    for j, w in enumerate([6, 10, 16, 9, 14, 11, 11, 9, 9, 10, 10, 14, 40], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    # 即将到期
    ws2 = wb.create_sheet("即将到期")
    head2 = ["样品号", "名称", "借用人", "客户", "应还日", "还剩天数", "在借数量", "押金", "借用单号"]
    ws2.append([f"未来 {res['soon_days']} 天内到期（含今天），共 {len(res['soon'])} 笔"])
    ws2["A1"].font = Font(bold=True, size=12)
    ws2.append(head2)
    style_head(ws2, 2, len(head2), head_fill)
    for i, e in enumerate(sorted(res["soon"], key=lambda x: x["due"]), 3):
        cat = e["cat"] or {}
        left = (e["due"] - res["today"]).days
        ws2.append([e["code"], cat.get("name", ""), e["borrower"], e["customer"],
                    fmt_d(e["due"]), left, float(e["out_"]), float(e["dep_s"]), e["claim"]])
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = box
        ws2.cell(i, 6).number_format = "0"
        ws2.cell(i, 7).number_format = "0.##"
        ws2.cell(i, 8).number_format = "#,##0.00"
        if left == 0:
            for j in range(1, len(head2) + 1):
                ws2.cell(i, j).fill = yellow
    for j, w in enumerate([10, 16, 9, 14, 11, 9, 9, 10, 14], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    if not res["soon"]:
        ws2.cell(3, 1, "（没有即将到期的记录）")

    # 催还通知
    ws3 = wb.create_sheet("催还通知")
    ws3["A1"] = "样品催还通知（按客户汇总，可打印）"
    ws3["A1"].font = Font(bold=True, size=14)
    ws3.merge_cells("A1:D1")
    ws3["A1"].alignment = center
    row = 3
    groups = {}
    for e in res["overdue"]:
        groups.setdefault(e["customer"] or "（没写客户）", []).append(e)
    if not groups:
        ws3.cell(row, 1, "（没有超期记录，不用发催还）")
    for cname, es in groups.items():
        ws3.cell(row, 1, f"致：{cname}").font = Font(bold=True)
        row += 1
        ws3.cell(row, 1, f"    贵司借用的下列样品已超过约定归还日，请于 3 个工作日内安排归还；"
                         f"如继续使用，请补办续借手续。")
        ws3.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
        row += 1
        for e in es:
            cat = e["cat"] or {}
            ws3.cell(row, 1, f"    {cat.get('name') or e['code']}（{e['code']}）"
                             f"{money(e['out_'])} 件，应还日 {fmt_d(e['due'])}，已超 {e['overdue']} 天")
            ws3.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
            row += 1
        ws3.cell(row, 1, "    合计押金：" + money(dsum(e["dep_s"] for e in es))
                 + " 元；归还验收合格后原路退回。")
        ws3.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
        row += 2
        ws3.cell(row, 1, "发件人：____________　　日期：____________　　客户签收：____________")
        ws3.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
        row += 3
    for j, w in enumerate([44, 16, 16, 16], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))


def build_deposit(out, res, meta):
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
    head = ["序号", "样品号", "名称", "借用人", "客户", "数量", "已还", "状态",
            "单价", "押金", "应退押金", "赔偿", "实际退回", "结算说明"]
    ws.append([f"押金结算明细（按 {meta['today']} 算）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append(["实际退回 = 应退押金 − 赔偿；负数表示押金不够赔，要客户补钱。借出中的记录只记在借押金，不结算"])
    ws.append(head)
    style_head(ws, 3, len(head), head_fill)
    i = 0
    for e in res["rows"]:
        cat = e["cat"] or {}
        if e["st"] == "out":
            why = f"在借，押金 {money(e['dep_s'])} 仍由客户押着"
        elif e["st"] == "returned":
            why = "已还，押金全退"
        elif e["st"] in ("damaged", "lost"):
            why = (f"{ST_LABEL[e['st']]} {money(e['qty_s'])} 件，赔偿 {money(e['comp'])}"
                   + ("，押金不够赔，需补 " + money(-e["actual"]) if e["actual"] is not None and e["actual"] < 0 else ""))
        else:
            why = "状态认不出，押金待定"
        i += 1
        ws.append([i, e["code"], cat.get("name", ""), e["borrower"], e["customer"],
                   float(e["qty_s"]), float(e["back_s"]), ST_LABEL.get(e["st"], e["st"]),
                   float(e["price"]) if e["price"] is not None else None,
                   float(e["dep_s"]),
                   float(e["refund_due"]) if e["refund_due"] is not None else None,
                   float(e["comp"]) if e["comp"] else None,
                   float(e["actual"]) if e["actual"] is not None else None, why])
        r = 3 + i
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = box
            ws.cell(r, j).alignment = Alignment(vertical="top", wrap_text=(j == 14))
        for j in (6, 7):
            ws.cell(r, j).number_format = "0.##"
        for j in (9, 10, 11, 12, 13):
            ws.cell(r, j).number_format = "#,##0.00;[Red]-#,##0.00"
        if e["actual"] is not None and e["actual"] < 0:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = red
        elif e["st"] == "?":
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = yellow
    tot = 4 + i
    ws.cell(tot, 1, "合计").font = Font(bold=True)
    ws.cell(tot, 10, float(dsum(e["dep_s"] for e in res["rows"]))).number_format = "#,##0.00"
    ws.cell(tot, 11, float(res["refund"])).number_format = "#,##0.00"
    ws.cell(tot, 12, float(res["comp"])).number_format = "#,##0.00"
    ws.cell(tot, 13, float(res["actual"])).number_format = "#,##0.00;[Red]-#,##0.00"
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).font = Font(bold=True)
        ws.cell(tot, j).fill = green
        ws.cell(tot, j).border = box
    for j, w in enumerate([6, 10, 16, 9, 14, 7, 7, 8, 10, 10, 10, 10, 11, 42], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    # 按客户结算
    ws2 = wb.create_sheet("按客户结算")
    head2 = ["客户", "借用笔数", "在借押金", "应退押金", "赔偿金额", "实际退回",
             "需补收", "状态待定押金"]
    ws2.append(head2)
    style_head(ws2, 1, len(head2), head_fill)
    custs = sorted(res["per_cust"].items(), key=lambda kv: (-kv[1]["due_back"], -kv[1]["dep"], kv[0]))
    for i, (name, p) in enumerate(custs, 2):
        ws2.append([name, p["n"], float(p["dep"]), float(p["refund"]), float(p["comp"]),
                    float(p["actual"]), float(p["due_back"]) or None,
                    float(p["unknown"]) or None])
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = box
            ws2.cell(i, j).number_format = ("#,##0.00;[Red]-#,##0.00" if j in (3, 4, 5, 6, 7, 8) else "0")
        if p["due_back"] > 0:
            for j in range(1, len(head2) + 1):
                ws2.cell(i, j).fill = red
    tot2 = len(custs) + 2
    ws2.cell(tot2, 1, "合计").font = Font(bold=True)
    ws2.cell(tot2, 3, float(res["dep"])).number_format = "#,##0.00"
    ws2.cell(tot2, 4, float(res["refund"])).number_format = "#,##0.00"
    ws2.cell(tot2, 5, float(res["comp"])).number_format = "#,##0.00"
    ws2.cell(tot2, 6, float(res["actual"])).number_format = "#,##0.00;[Red]-#,##0.00"
    ws2.cell(tot2, 7, float(res["need"])).number_format = "#,##0.00"
    ws2.cell(tot2, 8, float(res["unknown_dep"])).number_format = "#,##0.00"
    for j in range(1, len(head2) + 1):
        ws2.cell(tot2, j).font = Font(bold=True)
        ws2.cell(tot2, j).fill = green
        ws2.cell(tot2, j).border = box
    for j, w in enumerate([18, 9, 11, 11, 11, 11, 10, 13], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    # 结算汇总
    ws3 = wb.create_sheet("结算汇总")
    ws3["A1"] = "押金结算汇总"
    ws3["A1"].font = Font(bold=True, size=14)
    ws3.append([])
    rows = [
        ("在借押金（客户手上）", res["dep"], "状态「借出」的押金合计，还没到退的时候"),
        ("应退押金", res["refund"], "已还、损耗、丢失记录按整笔押金算"),
        ("赔偿金额", res["comp"], "损耗或丢失：单价 × 数量"),
        ("实际退回", res["actual"], "= 应退押金 − 赔偿；负数表示客户还要补钱"),
        ("需补收合计", res["need"], "实际退回为负的部分，向客户追收"),
        ("状态待定押金", res["unknown_dep"], "状态认不出的记录，先别退，核实后再说"),
        ("已结算笔数", Decimal(len(res["settled"])), "已还 + 损耗 + 丢失的笔数"),
        ("在借笔数", Decimal(len([r for r in res["rows"] if r["st"] == "out"])), "状态「借出」的笔数"),
    ]
    ws3.append(["项目", "金额（元）", "说明"])
    style_head(ws3, 3, 3, head_fill)
    for i, (k, v, note) in enumerate(rows, 4):
        ws3.cell(i, 1, k)
        c = ws3.cell(i, 2, float(v))
        c.number_format = "#,##0.00;[Red]-#,##0.00"
        ws3.cell(i, 3, note)
        for j in range(1, 4):
            ws3.cell(i, j).border = box
    for j, w in enumerate([22, 14, 52], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))


def build_summary(res, meta):
    print(f"样品目录 {meta['n_cat']} 种　借还记录 {len(res['rows'])} 条　按 {meta['today']} 算")
    out_n = len([r for r in res["rows"] if r["st"] == "out"])
    print("\n一、借还与押金")
    print(f"  在借 {money(res['on'])} 件（{out_n} 笔）　"
          f"超期 {len(res['overdue'])} 笔 {money(dsum(r['out_'] for r in res['overdue']))} 件　"
          f"{res['soon_days']} 天内到期 {len(res['soon'])} 笔")
    print(f"  在借押金 {money(res['dep'])}　应退押金 {money(res['refund'])}　"
          f"赔偿 {money(res['comp'])}　实际退回 {money(res['actual'])}"
          + (f"（需补收 {money(res['need'])}）" if res["need"] > 0 else ""))
    if res["unknown_dep"] > 0:
        print(f"  另有状态待定的押金 {money(res['unknown_dep'])}，没算进上面几个数")

    print("\n二、可按客户看（前 6 个）")
    custs = sorted(res["per_cust"].items(), key=lambda kv: (-kv[1]["on"], kv[0]))[:6]
    if custs:
        rows = [[n, p["out_n"], money(p["on"]), money(p["dep"]), money(p["comp"]),
                 money(p["actual"])] for n, p in custs]
        print_table(["客户", "在借笔", "在借件数", "在借押金", "赔偿", "实际退回"], rows)
    else:
        print("  没有借还记录。")

    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    print(f"\n三、数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    for p in res["problems"][:8]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where}　{p['what']}")
    if len(res["problems"]) > 8:
        print(f"  （还有 {len(res['problems']) - 8} 条，见台账「异常清单」/超期清单）")
    if not res["problems"]:
        print("  没发现问题。")

    bad_codes = [p["cat"]["code"] for p in res["per_code"].values()
                 if p["can"] is not None and p["can"] < 0]
    if bad_codes:
        print(f"\n注意：{'、'.join(bad_codes)} 借超了库存，可借数量是负的——收回或补库存之前别再借出。")


# ---------- 命令 ----------

def pick_sheet(sheets, aliases, order, scorer):
    best = (-1, None)
    for name, rows in sheets:
        hrow, cols, sc = find_header(rows, aliases, order, scorer)
        if sc > best[0]:
            best = (sc, (name, rows, hrow, cols))
    return best[1] if best[0] >= 0 else None


def load_catalog(a):
    p = a.file or CAT_FILE
    f = hk.need_file(p, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, None)
    if a.sheet:
        pick = next(((n, rows) for n, rows in sheets if n == a.sheet), None)
        if pick is None:
            raise hk.UserError(f"没有叫「{a.sheet}」的表；这个文件里有："
                               f"{'、'.join(n for n, _ in sheets)}")
        name, rows = pick
        hrow, cols, sc = find_header(rows, CAT_ALIASES, CAT_ORDER, score_cat)
        if sc < 0:
            raise hk.UserError(f"「{name}」里没找到样品目录表头：至少要有「样品号」和「库存数量」")
    else:
        got = pick_sheet(sheets, CAT_ALIASES, CAT_ORDER, score_cat)
        if got is None:
            raise hk.UserError("没找到样品目录：表头里要有「样品号」和「库存数量」（或单价、存放位置），"
                               "表头放在前几行，别合并单元格")
        name, rows, hrow, cols = got
    return f, name, rows, hrow, cols


def load_loans(a, cat_file, cat_sheets):
    sheets = cat_sheets
    lf = cat_file
    if a.loans:
        lf = hk.need_file(a.loans, ".xlsx", ".xlsm", ".csv")
        sheets = open_book(lf, None)
    elif pick_sheet(sheets, LOAN_ALIASES, LOAN_ORDER, score_loan) is None:
        alt = Path(LOAN_FILE)
        if not alt.is_file():
            raise hk.UserError("没找到借还记录：用 --loans 借还记录.xlsx 指定，"
                               "或者把它放在样品目录同一个 Excel 的另一张表里")
        lf = alt
        sheets = open_book(lf, None)
    got = pick_sheet(sheets, LOAN_ALIASES, LOAN_ORDER, score_loan)
    if got is None:
        raise hk.UserError("借还记录里没找到表头：至少要有「样品号」「借用人」「状态」；"
                           "表头放在前几行，别合并单元格")
    name, rows, hrow, cols = got
    return lf, name, rows, hrow, cols


def cmd_ledger(a):
    today = parse_date(a.today) or date.today()
    soon = int(a.soon_days)
    f, sheet, rows, hrow, cols = load_catalog(a)
    catalog, cat_probs = parse_catalog(rows, hrow, cols)
    if not catalog:
        raise hk.UserError(f"「{sheet}」里没有样品：先跑 sample 看看表该怎么填")
    cat_sheets = open_book(f, None)
    lf, lsheet, lrows, lhrow, lcols = load_loans(a, f, cat_sheets)
    loans = parse_loans(lrows, lhrow, lcols)
    if not loans:
        raise hk.UserError(f"「{lsheet}」里只有表头，没有借还记录；先跑 sample 看看表该怎么填")

    extra = [{"lv": lv, "who": who, "row": row, "what": what, "fix": fix}
             for lv, who, row, what, fix in cat_probs]
    res = analyze(loans, catalog, today, soon, extra)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "借还台账.xlsx")
    x2 = hk.new_path(out_dir / "超期清单.xlsx")
    x3 = hk.new_path(out_dir / "押金结算表.xlsx")
    meta = {"today": today.isoformat(), "n_cat": len(catalog), "soon_days": soon,
            "note": f"数据来源：样品目录 {f.name}（工作表「{sheet}」）、借还记录 {lf.name}"
                    f"（工作表「{lsheet}」）；按 {today.isoformat()} 算超期，"
                    f"{soon} 天内到期的列进「即将到期」。"}
    build_ledger(x1, res, meta)
    build_overdue(x2, res, meta)
    build_deposit(x3, res, meta)

    print(f"读表：样品目录 {f.name}（工作表「{sheet}」）、借还记录 {lf.name}（工作表「{lsheet}」）")
    print("目录认出 " + str(len(cols)) + " 列：" + "、".join(CAT_NAME[r] for r in CAT_ORDER if r in cols))
    print("记录认出 " + str(len(lcols)) + " 列：" + "、".join(LOAN_NAME[r] for r in LOAN_ORDER if r in lcols))
    build_summary(res, meta)
    print("\n已生成：")
    print(f"  {x1}")
    print("    4 张表：借用明细（在借、超期、押金、赔偿）、按样品汇总、按客户汇总、口径说明")
    print(f"  {x2}")
    print("    3 张表：超期未还（带催还建议）、即将到期、催还通知（可打印）")
    print(f"  {x3}")
    print("    3 张表：结算明细、按客户结算、结算汇总")
    print("\n改过数据之后重新跑一次，同名文件不覆盖，会自动加 _2。")
    print("\n" + DISCLAIM)
    return 0


def cmd_check(a):
    """内置小例子自检：算得对不对，不依赖任何文件；给了文件就顺便查数据"""
    if a.file or a.loans:
        return check_file(a)

    print("内置例子自检（样品借还台账）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def cat(price, stock):
        return {"row": 1, "code": "A", "name": "样品 A", "spec": "", "price": q(Decimal(str(price))),
                "stock": q(Decimal(str(stock))), "loc": "A-01", "note": ""}

    def L(d, due, ret=None, qty="1", back=None, st="借出", dep="100", code="A", cust="甲公司", row=2):
        return {"row": row, "code": code, "borrower": "张三", "customer": cust, "claim": "",
                "status_raw": st, "note": "",
                "date": date.fromisoformat(d) if d else None,
                "due": date.fromisoformat(due) if due else None,
                "ret": date.fromisoformat(ret) if ret else None,
                "qty": Decimal(str(qty)), "back": None if back is None else Decimal(str(back)),
                "deposit": Decimal(str(dep)), "raw": {}}

    today = date(2026, 12, 6)
    catalog = {"a": cat(100, 3), "b": dict(cat(50, 10), code="B", name="样品 B")}

    print("\n例子 1：在借、可借、超期天数、借用天数")
    r = analyze([L("2026-11-01", "2026-11-20", qty="2", dep="200", row=2),
                 L("2026-11-10", "2026-11-30", ret="2026-11-25", qty="1", st="已还", row=3)],
                {"a": catalog["a"]}, today)
    ok(r["on"] == Decimal("2.00"), f"在借 = 2（只算状态借出的）→ {money(r['on'])}")
    ok(r["per_code"]["a"]["can"] == Decimal("1.00"),
       f"可借 = 库存 3 − 在借 2 = {money(r['per_code']['a']['can'])}（应 1.00）")
    ok(r["overdue"][0]["overdue"] == 16,
       f"11-20 到期，到 12-06 超期 {r['overdue'][0]['overdue']} 天（应 16）")
    ok(r["rows"][1]["days"] == 15, f"11-10 借、11-25 还，借用 {r['rows'][1]['days']} 天（应 15）")

    print("\n例子 2：押金应退、赔偿、实际退回")
    r2 = analyze([L("2026-11-10", "2026-11-30", ret="2026-11-25", qty="1", st="已还", dep="100", row=2),
                  L("2026-11-05", "2026-11-15", qty="4", st="损耗", dep="100", code="B", row=3)],
                 catalog, today)
    ok(r2["refund"] == Decimal("200.00"),
       f"应退押金 = 100（已还）+ 100（损耗按整笔押金）= {money(r2['refund'])}")
    ok(r2["comp"] == Decimal("200.00"), f"赔偿 = 单价 50 × 4 = {money(r2['comp'])}（应 200.00）")
    ok(r2["actual"] == Decimal("0.00"),
       f"实际退回 = 应退 200 − 赔偿 200 = {money(r2['actual'])}（应 0.00）")
    ok(r2["need"] == Decimal("0.00"), "恰好抵平，不用补收")

    print("\n例子 3：押金不够赔，实际退回是负数")
    r3 = analyze([L("2026-11-05", "2026-11-15", qty="4", st="丢失", dep="50", code="B", row=2)],
                 catalog, today)
    ok(r3["comp"] == Decimal("200.00"), f"丢失 4 件 × 单价 50 = {money(r3['comp'])}")
    ok(r3["actual"] == Decimal("-150.00"),
       f"实际退回 = 50 − 200 = {money(r3['actual'])}（负数：客户还要补 150）")
    ok(r3["need"] == Decimal("150.00"), f"需补收 {money(r3['need'])}")

    print("\n例子 4：借超库存、同一样品多条未归还")
    r4 = analyze([L("2026-11-01", "2026-11-20", qty="3", dep="300", row=2),
                  L("2026-11-05", "2026-11-25", qty="1", dep="100", row=3)],
                 {"a": catalog["a"]}, today)
    ok(any(p["lv"] == "✘" and "超过库存" in p["what"] for p in r4["problems"]),
       "在借 4 件 > 库存 3 件 → 报 ✘ 超库存")
    ok(r4["per_code"]["a"]["can"] == Decimal("-1.00"),
       f"可借 = 3 − 4 = {money(r4['per_code']['a']['can'])}（负数）")
    ok(any(p["lv"] == "⚠" and "未归还记录" in p["what"] for p in r4["problems"]),
       "同一样品 2 条未归还 → 报 ⚠")

    print("\n例子 5：归还日早于借出日、状态缺失、押金为 0")
    r5 = analyze([L("2026-11-10", "2026-11-30", ret="2026-10-01", qty="1", st="已还", row=2),
                  L("2026-11-10", "2026-11-30", qty="1", st="", row=3),
                  L("2026-11-10", "2026-11-30", qty="1", dep="0", code="B", row=4)],
                 catalog, today)
    ok(any(p["lv"] == "✘" and "早于借出日" in p["what"] for p in r5["problems"]), "归还日早于借出日 → 报 ✘")
    ok(any(p["lv"] == "✘" and "状态没填" in p["what"] for p in r5["problems"]), "状态缺失 → 报 ✘")
    ok(any(p["lv"] == "⚠" and "押金是 0" in p["what"] for p in r5["problems"]), "押金为 0 → 报 ⚠")
    ok(r5["on"] == Decimal("1.00"), f"状态缺失的那笔不计入在借，在借仍是 {money(r5['on'])}")

    print("\n例子 6：部分归还")
    r6 = analyze([L("2026-11-01", "2026-11-20", ret="2026-12-01", qty="3", back="2", row=2)],
                 {"a": cat(100, 5)}, today)
    ok(r6["on"] == Decimal("1.00"), f"借 3 还 2，在借 {money(r6['on'])} 件（应 1.00）")
    ok(r6["per_code"]["a"]["can"] == Decimal("4.00"), f"可借 = 5 − 1 = {money(r6['per_code']['a']['can'])}")

    print("\n例子 7：金额精度（Decimal，四舍五入到分）")
    r7 = analyze([L("2026-11-01", "2026-11-20", qty="1", st="损耗", dep="0.1", code="B", row=2)],
                 {"b": dict(catalog["b"], price=Decimal("0.02"))}, today)
    ok(r7["comp"] == Decimal("0.02"), f"赔偿 0.02 × 1 = {r7['comp']}（不出现 0.0200000001）")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：在借、可借、超期天数、借用天数、押金应退、赔偿、实际退回、超库存、"
          "多条未还、押金为 0、状态缺失、部分归还、金额精度都对。")
    return 0


def check_file(a):
    today = parse_date(a.today) or date.today()
    f, sheet, rows, hrow, cols = load_catalog(a)
    catalog, cat_probs = parse_catalog(rows, hrow, cols)
    cat_sheets = open_book(f, None)
    lf, lsheet, lrows, lhrow, lcols = load_loans(a, f, cat_sheets)
    loans = parse_loans(lrows, lhrow, lcols)
    extra = [{"lv": lv, "who": who, "row": row, "what": what, "fix": fix}
             for lv, who, row, what, fix in cat_probs]
    res = analyze(loans, catalog, today, int(a.soon_days), extra)
    print(f"读表：样品目录 {f.name}（「{sheet}」{len(catalog)} 种）、"
          f"借还记录 {lf.name}（「{lsheet}」{len(loans)} 条）")
    print(f"检查结果：✘ {len([p for p in res['problems'] if p['lv'] == '✘'])} 条，"
          f"⚠ {len([p for p in res['problems'] if p['lv'] == '⚠'])} 条，"
          f"· {len([p for p in res['problems'] if p['lv'] == '·'])} 条")
    for p in res["problems"]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"\n{p['lv']} {where}　{p['who']}")
        print(f"    {p['what']}")
        print(f"    怎么改：{p['fix']}")
    if not res["problems"]:
        print("没发现问题。")
    print("\n要生成三个 Excel：ledger " + f.name + (" --loans " + lf.name if a.loans else ""))
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = parse_date(a.today) or date.today()

    def d(n):
        return today + timedelta(days=int(n))

    out_dir = Path(a.out).expanduser() if a.out else Path.cwd()
    if out_dir.suffix.lower() == ".xlsx":
        out_dir = out_dir.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    cat_out = hk.new_path(out_dir / CAT_FILE)
    loan_out = hk.new_path(out_dir / LOAN_FILE)

    head_fill = PatternFill("solid", fgColor="DCE6F1")

    catalog = [
        ("S-001", "智能温控器", "A 型 220V", 1280, 5, "A 架 01", "主推样品"),
        ("S-002", "无线传感器", "S2 无线", 360, 8, "A 架 02", ""),
        ("S-003", "工业网关", "GW-200", 2600, 3, "B 架 01", "单价高，借出要审批"),
        ("S-004", "电源模块", "24V/5A", 180, 12, "B 架 02", ""),
        ("S-005", "触摸屏", "7 寸电容", 950, 4, "C 架 01", ""),
        ("S-006", "电机驱动板", "DRV-3", 720, 6, "C 架 02", ""),
        ("S-007", "摄像头模组", "4K 广角", 1500, 4, "D 架 01", ""),
        ("S-008", "线束样品", "1.5m 屏蔽", 45, 20, "D 架 02", "易损"),
        ("S-009", "外壳样件", "ABS 白色", 60, 10, "E 架 01", ""),
        ("S-010", "便携检测仪", "PT-9", 3200, 2, "E 架 02", "贵重"),
        ("S-011", "电池包", "48V 20Ah", 1100, 6, "A 架 03", ""),
        ("S-012", "演示说明书", "套装", 5, 30, "F 架 01", "随样品附送"),
    ]
    # 样品号, 借用人, 客户, 借出, 应还, 归还, 数量, 已还数量, 状态, 押金, 单号, 备注
    loans = [
        ("S-001", "张伟", "华信科技", -40, -10, -12, 1, None, "已还", 500, "JY-2026-001", "提前 2 天还"),
        ("S-002", "李娜", "华信科技", -35, -5, None, 3, None, "借出", 300, "JY-2026-002", "超期未还"),
        ("S-003", "王强", "瑞达自动化", -30, 0, None, 1, None, "借出", 800, "JY-2026-003", "今天到期"),
        ("S-004", "赵敏", "瑞达自动化", -25, -3, -6, 2, None, "已还", 200, "JY-2026-004", ""),
        ("S-005", "陈刚", "明远电子", -20, -2, None, 2, None, "借出", 600, "JY-2026-005", ""),
        ("S-006", "刘洋", "明远电子", -60, -30, None, 2, None, "借出", 400, "JY-2026-006", "借出两个月没还"),
        ("S-007", "孙丽", "海川智能", -15, 3, -1, 3, 2, "借出", 700, "JY-2026-007", "部分归还：原借 3 台，已还 2 台"),
        ("S-008", "周涛", "海川智能", -45, -20, None, 6, None, "损耗", 100, "JY-2026-008", "客户测试时烧毁 6 条"),
        ("S-009", "吴敏", "博远仪器", -50, -25, None, 4, None, "丢失", 50, "JY-2026-009", "展会撤展时丢失"),
        ("S-010", "郑凯", "博远仪器", -10, 10, None, 1, None, "借出", 1000, "JY-2026-010", ""),
        ("S-011", "冯磊", "华信科技", -22, -8, -9, 1, None, "已还", 400, "JY-2026-011", ""),
        ("S-002", "何静", "华信科技", -12, 2, None, 4, None, "借出", 400, "JY-2026-012", "同一样品第二次借出，还没还"),
        ("S-001", "许阳", "瑞达自动化", -18, -8, None, 5, None, "借出", 1500, "JY-2026-013", "5 台全借出"),
        ("S-003", "马超", "明远电子", -8, 6, None, 3, None, "借出", 900, "JY-2026-014", "库存只有 3 台，又借了 3 台"),
        ("S-004", "黄磊", "启明工控", -5, 9, None, 2, None, "借出", 200, "JY-2026-015", ""),
        ("S-005", "潘婷", "启明工控", -9, 5, None, 2, None, "借出", 0, "JY-2026-016", "没收押金"),
        ("S-010", "蒋波", "启明工控", -3, 11, None, 2, None, "借出", 0, "JY-2026-017", "库存 2 台全借出，押金也没收"),
        ("S-012", "顾芳", "华信科技", -7, 7, None, 10, None, "", 30, "JY-2026-018", "状态没填"),
        ("S-011", "邵峰", "明远电子", -12, 2, -20, 1, 1, "已还", 400, "JY-2026-019", "归还日抄错了"),
    ]

    wb = Workbook()
    ws = wb.active
    ws.title = "样品目录"
    ws["A1"] = "样品目录（示例数据，样品号、单价都是编的，只用来试 check / ledger）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["样品号", "名称", "规格", "单价", "库存数量", "存放位置", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(catalog, 4):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 4:
                c.number_format = "#,##0.00"
            if j == 5:
                c.number_format = "0"
    for j, w in enumerate([10, 16, 16, 10, 10, 12, 22], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    wb2 = Workbook()
    ws2 = wb2.active
    ws2.title = "借还记录"
    ws2["A1"] = "借还记录（状态写：借出 / 已还 / 损耗 / 丢失；部分归还写借出 + 已还数量）"
    ws2["A1"].font = Font(bold=True, size=12)
    head2 = ["样品号", "借用人", "客户", "借出日", "应还日", "归还日", "数量",
             "已还数量", "状态", "押金", "借用单号", "备注"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, (code, who, cust, bo, du, re_, qty, back, st, dep, claim, note) in enumerate(loans, 4):
        vals = [code, who, cust, d(bo), d(du), d(re_) if re_ is not None else None,
                qty, back, st, dep, claim, note]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(i, j, v)
            if j in (4, 5, 6) and v is not None:
                c.number_format = "yyyy-mm-dd"
            if j in (7, 8):
                c.number_format = "0.##"
            if j == 10:
                c.number_format = "#,##0.00"
    for j, w in enumerate([10, 9, 14, 11, 11, 11, 7, 9, 9, 10, 14, 30], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "C4"

    wb.save(str(cat_out))
    wb2.save(str(loan_out))

    print(f"已存：{cat_out}（12 种样品）")
    print(f"已存：{loan_out}（19 条借还记录）")
    print("手算能对上的数（按今天或 --today 指定的日子）：")
    print("  在借 28 件：S-001 5、S-002 3+4=7、S-003 1+3=4、S-005 2+2=4、S-006 2、S-007 3−2=1、"
          "S-010 1+2=3、S-004 2")
    print("  在借押金 6,800 元；已还应退 1,500 元；损耗赔偿 45×6=270、丢失赔偿 60×4=240，合计 510 元")
    print("  实际退回 = 1,650 − 510 = 1,140 元；海川、博远两家押金不够赔，要补收 170 + 190 = 360 元")
    print("故意留了 6 类问题，用来试 check 能不能找出来：")
    print("  1. S-003 在借 4 台 > 库存 3 台、S-010 在借 3 台 > 库存 2 台（超库存 ✘）")
    print("  2. S-002、S-003、S-005、S-010 同一样品都有两条未归还记录（⚠）")
    print("  3. 第 19 行归还日早于借出日（✘）")
    print("  4. 第 2、5、6、13 行超期未还（⚠，超期天数按运行当天算）")
    print("  5. 第 16、17 行押金是 0（⚠）")
    print("  6. 第 18 行状态没填（✘，这笔不计入在借）")
    print("\n接着跑：ledger 和 check samples.xlsx --loans loans.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            can = "能读样品目录、能写三个台账 Excel"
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
    p = argparse.ArgumentParser(prog="sample_loan.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("ledger", help="出借还台账、超期清单、押金结算表三个 Excel")
    c.add_argument("file", nargs="?", help=f"样品目录文件（默认找当前目录的 {CAT_FILE}）")
    c.add_argument("--loans", help="借还记录文件（默认找同目录的 loans.xlsx，或样品目录文件里的另一张表）")
    c.add_argument("--sheet", help="样品目录在哪张表（默认自动认）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算超期（默认今天），试数据、做月末台账时用")
    c.add_argument("--soon-days", type=int, default=DEF_SOON_DAYS,
                   help="还有几天到期算「即将到期」，默认 7")
    c = s.add_parser("check", help="自检：不带文件跑内置例子断言口径；带文件就检查真实数据")
    c.add_argument("file", nargs="?", help="要检查的样品目录文件（可不填）")
    c.add_argument("--loans", help="借还记录文件")
    c.add_argument("--sheet", help="样品目录在哪张表")
    c.add_argument("--today", help="按哪天算（默认今天）")
    c.add_argument("--soon-days", type=int, default=DEF_SOON_DAYS)
    c = s.add_parser("sample", help="造示例：samples.xlsx（12 种样品）+ loans.xlsx（19 条记录）")
    c.add_argument("--out", help="存到哪个目录")
    c.add_argument("--today", help="示例日期按哪天往前排（默认今天）")
    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
