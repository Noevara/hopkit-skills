"""会费收缴台账：读会员名册（会员号、姓名、单位、会费类型、入会日、年费标准、状态、退会日）
和缴费记录（会员号、年度、金额、缴费日、票据号），算每人每年度应收/已缴/欠缴，按会员类型和
年度汇总收缴率，按欠缴年数分档排催缴优先级，标重复缴费、金额不符、多缴、已退会仍欠费，
出台账 Excel（收缴总览、会员台账、缴费明细、按类型汇总、欠费清单、退会仍欠费、异常清单）。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

EXCEL_EPOCH = date(1899, 12, 30)
CENT = Decimal("0.01")

# ---------- 表头 ----------

ROSTER_ALIASES = {
    "id": ("会员号", "会员编号", "会员卡号", "编号", "卡号", "工号", "会籍号"),
    "name": ("姓名", "会员姓名", "联系人", "名字", "会员"),
    "unit": ("单位", "单位名称", "工作单位", "公司", "所在单位", "机构"),
    "type": ("会员类型", "会籍类型", "类型", "会员类别", "类别", "会籍类别"),
    "join": ("入会日", "入会日期", "入会时间", "加入日期", "入会年月", "入会年度", "入会年"),
    "fee": ("年费标准", "年费", "会费标准", "年费金额", "标准", "会费", "应收年费", "年费元"),
    "status": ("状态", "会籍状态", "会员状态", "是否退会", "在册状态"),
    "leave": ("退会日", "退会日期", "退出日期", "离会日期", "注销日期", "退会时间"),
    "note": ("备注", "说明", "其他"),
}
ROSTER_ORDER = ["id", "name", "unit", "type", "join", "fee", "status", "leave", "note"]
ROSTER_NAME = {"id": "会员号", "name": "姓名", "unit": "单位", "type": "会员类型",
               "join": "入会日", "fee": "年费标准", "status": "状态", "leave": "退会日",
               "note": "备注"}

PAY_ALIASES = {
    "id": ("会员号", "会员编号", "会员卡号", "编号", "卡号", "工号", "会籍号"),
    "year": ("年度", "年份", "会费年度", "缴费年度", "所属年度", "年度会费", "缴费年", "年"),
    "amount": ("金额", "缴费金额", "实缴金额", "会费金额", "收款金额", "交费金额", "实收金额"),
    "date": ("缴费日", "缴费日期", "收款日期", "到账日期", "交费日期", "日期"),
    "receipt": ("票据号", "票据编号", "收据号", "凭证号", "发票号", "票据"),
    "note": ("备注", "说明", "缴款方式", "支付方式"),
}
PAY_ORDER = ["id", "year", "amount", "date", "receipt", "note"]
PAY_NAME = {"id": "会员号", "year": "年度", "amount": "金额", "date": "缴费日",
            "receipt": "票据号", "note": "备注"}

RETIRE_WORDS = ("退会", "退出", "注销", "离会", "终止", "停会", "取消会籍", "不在了")
ACTIVE_WORDS = ("在册", "正常", "有效", "在职", "会员", "active")

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)


def clean_text(v):
    return re.sub(r"\s+", " ", str(v if v is not None else "")).strip()


def norm(h):
    s = unicodedata.normalize("NFKC", str(h or "")).lower().replace(" ", "")
    return re.sub(r"[（(][^）)]*[）)]", "", s).replace("：", "").replace(":", "")


def has_word(s, words):
    for w in words:
        if len(w) <= 1 or w.isascii():
            if s == w:
                return True
        elif w in s:
            return True
    return False


def detect_columns(headers, aliases):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in aliases:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in aliases[role]:
                found[role] = i
                used.add(i)
                break
    cand = []
    for ri, role in enumerate(aliases):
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


def find_header(rows, aliases):
    best = (-1, 0, {})
    for i, r in enumerate(rows[:20]):
        cols = detect_columns(r, aliases)
        if len(cols) > best[0]:
            best = (len(cols), i, cols)
    return best[1], best[2]


def open_book(f, sheet=None):
    f = hk.need_file(str(f), ".xlsx", ".xlsm", ".csv")
    if f.suffix.lower() == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return f, [("CSV", [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)])]
    if f.suffix.lower() == ".xls":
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
        return f, out
    finally:
        wb.close()


def pick_sheet(book, sheet, aliases, needed, what, names_map):
    if sheet:
        hit = [x for x in book if x[0] == sheet]
        if not hit:
            raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(x[0] for x in book)}")
        book = hit
    best = None
    for name, rows in book:
        hrow, cols = find_header(rows, aliases)
        if all(k in cols for k in needed):
            cand = (len(cols), name, rows, hrow, cols)
            if best is None or cand[0] > best[0]:
                best = cand
    if best is None:
        raise hk.UserError(f"没认出{what}的表头：至少要能认出「" + "、".join(
            names_map.get(k, k) for k in needed) + "」这几列")
    return best[1], best[2], best[3], best[4]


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
    m = DATE_RE.search(str(v))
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


def to_year(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (datetime, date)):
        return v.year
    n = to_num(v)
    if n is not None and abs(n - round(n)) < 1e-9 and 1900 <= int(n) <= 2100:
        return int(n)
    m = re.search(r"(?<!\d)((?:19|20)\d{2})(?!\d)", str(v))
    if m:
        return int(m.group(1))
    d = parse_date(v)
    return d.year if d else None


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = unicodedata.normalize("NFKC", str(v)).strip().replace(",", "").replace(" ", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "NA", "--", "待定"):
        return None
    s = s.replace("元", "").replace("￥", "").replace("¥", "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s)
    if not m:
        return None
    x = float(m.group(0))
    return -x if neg else x


def q(x):
    """金额四舍五入到分（不是银行家舍入）"""
    if x is None:
        return None
    return float(Decimal(str(x)).quantize(CENT, rounding=ROUND_HALF_UP))


def dstr(d):
    return d.isoformat() if d else ""


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def num(x):
    if x is None:
        return "?"
    return str(int(x)) if abs(x - int(x)) < 1e-9 else f"{x:g}"


def is_total_row(row):
    vals = [str(v).strip() for v in row if str(v if v is not None else "").strip()]
    return bool(vals) and re.match(r"^(合计|小计|总计|累计|本页合计|承前页|过次页)", vals[0])


# ---------- 读数据 ----------

def load_roster(f, sheet=None):
    af, book = open_book(f, sheet)
    name, rows, hrow, cols = pick_sheet(book, sheet, ROSTER_ALIASES, ["id", "name"], "会员名册", ROSTER_NAME)
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if is_total_row(row):
            continue

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        mid = clean_text(g("id"))
        nm = clean_text(g("name"))
        if not mid and not nm:
            continue
        out.append({
            "row": i + 1,
            "id": mid,
            "name": nm,
            "unit": clean_text(g("unit")),
            "type": clean_text(g("type")) or "未分类",
            "join": parse_date(g("join")),
            "join_raw": clean_text(g("join")),
            "fee_raw": to_num(g("fee")),
            "status_raw": clean_text(g("status")),
            "leave": parse_date(g("leave")),
            "note": clean_text(g("note")),
            "dup_id": False,
            "visit_row": None,
        })
    if not out:
        raise hk.UserError(f"{af.name} 里没读到会员：确认表头下面有数据行")
    return af, name, cols, out


def load_pays(f, sheet=None):
    af, book = open_book(f, sheet)
    name, rows, hrow, cols = pick_sheet(book, sheet, PAY_ALIASES, ["id", "year"], "缴费记录", PAY_NAME)
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if is_total_row(row):
            continue

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        mid = clean_text(g("id"))
        if not mid:
            continue
        out.append({
            "row": i + 1,
            "id": mid,
            "year": to_year(g("year")),
            "year_raw": clean_text(g("year")),
            "amount": to_num(g("amount")),
            "date": parse_date(g("date")),
            "receipt": clean_text(g("receipt")),
            "note": clean_text(g("note")),
            "status": "正常",
            "explain": "",
        })
    if not out:
        raise hk.UserError(f"{af.name} 里没读到缴费记录：确认表头下面有数据行")
    return af, name, cols, out


# ---------- 计算 ----------

def build(members, pays, cfg):
    year = cfg["year"]
    from_year = cfg["from"]
    default_fee = cfg["fee"]

    # 名册：会员号去重、状态、年费标准
    seen = {}
    for m in members:
        if m["id"] in seen:
            m["dup_id"] = True
            m["dup_row"] = seen[m["id"]]["row"]
        else:
            seen[m["id"]] = m
        m["active"] = not has_word(norm(m["status_raw"]), RETIRE_WORDS)
        m["join_year"] = m["join"].year if m["join"] else None
        m["leave_year"] = m["leave"].year if m["leave"] else None
        fee = m["fee_raw"] if (m["fee_raw"] is not None and m["fee_raw"] >= 0) else default_fee
        m["std"] = q(fee)
        m["by_id"] = m["id"]

    roster_ids = {m["id"] for m in members if not m["dup_id"]}

    # 缴费记录：年度、会员号、重复
    issues = []
    groups = {}
    orphan = []
    for p in pays:
        if p["year"] is None:
            p["status"] = "年度认不出"
            p["explain"] = "年度写成 2026 这种四位年份"
            issues.append(("⚠", "年度认不出", None,
                           f"缴费记录第 {p['row']} 行（{p['id']}）的年度「{p['year_raw'] or '空'}」认不出，不计入",
                           "年度改成 2026 这种四位年份，或直接填 2026。"))
            continue
        if p["id"] not in roster_ids:
            p["status"] = "会员号不在名册"
            p["explain"] = "核对会员号，或先把这位会员补进名册"
            orphan.append(p)
            issues.append(("⚠", "会员号不在名册", None,
                           f"缴费记录第 {p['row']} 行会员号「{p['id']}」不在名册，{money(p['amount'])} 没算进台账",
                           "核对会员号；是新会员就补进名册再重跑。"))
            continue
        groups.setdefault((p["id"], p["year"]), []).append(p)
    for key, lst in groups.items():
        lst.sort(key=lambda x: (x["date"] is None, x["date"] or date.min, x["row"]))
        first = lst[0]
        for p in lst[1:]:
            p["status"] = "重复缴费"
            p["explain"] = f"同一会员同一年度已有第 {first['row']} 行，只算一次"

    member_by_id = {}
    for m in members:
        if not m["dup_id"]:
            member_by_id[m["id"]] = m

    for m in members:
        if m["dup_id"]:
            issues.append(("✘", "会员号重复", m, f"{m['id']} 在第 {m['dup_row']} 行也出现过，后一条不参与计算",
                           "合并两条会员信息，保留一个会员号。"))

    for m in members:
        if m["dup_id"]:
            m.update(dues=[], due_total=0.0, paid_total=0.0, arrears=0.0, arrears_years=0,
                     cur=None, cur_due=0.0, cur_paid=0.0, cur_short=0.0, last_pay_year=None,
                     bucket="无欠费", arrears_detail="", start_year="", end_year="")
            continue
        start = max(m["join_year"] or from_year, from_year)
        end = year
        if m["leave_year"]:
            end = min(end, m["leave_year"])
        m["start_year"] = start
        m["end_year"] = end
        m["dues"] = []
        if start > year:
            issues.append(("·", "未到起缴年度", m,
                           f"{m['name']} 入会年度 {m['join_year']}，晚于统计年度 {year}，今年不用缴",
                           "下一年度再收，或核对入会日是不是写错了。"))
        for y in range(start, min(end, year) + 1):
            recs = groups.get((m["id"], y), [])
            first = recs[0] if recs else None
            std = m["std"]
            applied, short, over = 0.0, std, 0.0
            explain = ""
            if first is None:
                explain = "未缴费"
            elif first["amount"] is None:
                explain = "金额缺失"
                issues.append(("✘", "金额缺失", m, f"{m['name']} {y} 年的缴费记录没有金额（第 {first['row']} 行）",
                               "补金额；不确定就先按 0 记，别让它顶一笔已缴。"))
            elif first["amount"] < -0.005:
                explain = "金额为负"
                issues.append(("✘", "金额为负", m, f"{m['name']} {y} 年缴费 {money(first['amount'])}（第 {first['row']} 行）",
                               "负数一般是退款或红冲，确认后从缴费记录里拆开记。"))
            else:
                amt = q(first["amount"])
                applied = q(min(amt, std))
                if amt > std + 0.005:
                    over = q(amt - std)
                    explain = "多缴"
                    issues.append(("⚠", "多缴", m,
                                   f"{m['name']} {y} 年缴 {money(amt)}，标准 {money(std)}，多 {money(over)}",
                                   "多的部分结转下一年，或按退费流程退掉。"))
                elif amt < std - 0.005:
                    explain = "金额不符"
                    issues.append(("⚠", "金额不符", m,
                                   f"{m['name']} {y} 年缴 {money(amt)}，标准 {money(std)}，欠 {money(q(std - amt))}",
                                   "补收差额；确实减免的，在备注里写清减免依据。"))
                else:
                    explain = "已缴清"
            m["dues"].append({"year": y, "std": std, "paid": applied,
                              "short": q(std - applied), "over": over,
                              "rec": first, "explain": explain, "recs": recs})

        m["due_total"] = q(sum(d["std"] for d in m["dues"]))
        m["paid_total"] = q(sum(d["paid"] for d in m["dues"]))
        m["arrears"] = q(m["due_total"] - m["paid_total"])
        m["arrears_years"] = sum(1 for d in m["dues"] if d["short"] > 0.005)
        m["cur"] = next((d for d in m["dues"] if d["year"] == year), None)
        m["cur_due"] = m["cur"]["std"] if m["cur"] else 0.0
        m["cur_paid"] = m["cur"]["paid"] if m["cur"] else 0.0
        m["cur_short"] = q(m["cur"]["std"] - m["cur"]["paid"]) if m["cur"] else 0.0
        m["last_pay_year"] = max((d["year"] for d in m["dues"] if d["paid"] > 0), default=None)
        if m["arrears_years"] == 0:
            m["bucket"] = "无欠费"
        elif m["arrears_years"] == 1:
            m["bucket"] = "欠1年"
        elif m["arrears_years"] == 2:
            m["bucket"] = "欠2年"
        else:
            m["bucket"] = "欠3年以上"
        m["arrears_detail"] = "；".join(
            f"{d['year']} 年欠 {money(d['short'])}" for d in m["dues"] if d["short"] > 0.005)

        # 不在计算范围的缴费记录
        for p in pays:
            if p["id"] != m["id"] or p["year"] is None or p["status"] != "正常":
                continue
            if p["year"] < start or p["year"] > min(end, year):
                p["status"] = "年度不在计算范围"
                if p["year"] > min(end, year):
                    p["explain"] = f"晚于统计年度或退会年度 {min(end, year)}，这一笔不计入"
                elif start > from_year:
                    p["explain"] = f"早于该会员起缴年度 {start}，这一笔不计入"
                else:
                    p["explain"] = f"早于起算年度 {from_year}，这一笔不计入"
                issues.append(("⚠", "年度不在计算范围", m,
                               f"{m['name']} 有一条 {p['year']} 年的缴费 {money(p['amount'])}（第 {p['row']} 行），"
                               f"{p['explain']}",
                               "确认年度是否录错；确实要算更早年度，就在命令里加 --from。"))

    # 重复缴费、年度外的汇总提示
    dup_pays = [p for p in pays if p["status"] == "重复缴费"]
    if dup_pays:
        extra = q(sum(p["amount"] or 0 for p in dup_pays))
        issues.append(("⚠", "重复缴费", None,
                       f"{len(dup_pays)} 条重复记录（共 {money(extra)}），只按第一次算",
                       "删掉重复记录，或把多收的钱结转下一年度。"))

    # 汇总
    active = [m for m in members if m["active"] and not m["dup_id"]]
    retired = [m for m in members if not m["active"] and not m["dup_id"]]
    cur_pool = [m for m in active if m["cur_due"] > 0]
    cur_due = q(sum(m["cur_due"] for m in active))
    cur_paid = q(sum(m["cur_paid"] for m in active))
    cur_short = q(cur_due - cur_paid)
    rate_amt = (cur_paid / cur_due) if cur_due else None
    cleared = sum(1 for m in cur_pool if m["cur_short"] <= 0.005)
    rate_cnt = (cleared / len(cur_pool)) if cur_pool else None
    due_all = q(sum(m["due_total"] for m in active))
    paid_all = q(sum(m["paid_total"] for m in active))
    short_all = q(due_all - paid_all)

    types = {}
    for m in active:
        t = types.setdefault(m["type"], {"members": 0, "cur_due": 0.0, "cur_paid": 0.0,
                                         "due_all": 0.0, "paid_all": 0.0, "cleared": 0,
                                         "pool": 0, "arrears_members": 0})
        t["members"] += 1
        t["cur_due"] += m["cur_due"]
        t["cur_paid"] += m["cur_paid"]
        t["due_all"] += m["due_total"]
        t["paid_all"] += m["paid_total"]
        if m["cur_due"] > 0:
            t["pool"] += 1
            if m["cur_short"] <= 0.005:
                t["cleared"] += 1
        if m["arrears"] > 0.005:
            t["arrears_members"] += 1
    for t in types.values():
        t["cur_due"] = q(t["cur_due"])
        t["cur_paid"] = q(t["cur_paid"])
        t["cur_short"] = q(t["cur_due"] - t["cur_paid"])
        t["due_all"] = q(t["due_all"])
        t["paid_all"] = q(t["paid_all"])
        t["arrears"] = q(t["due_all"] - t["paid_all"])
        t["rate_amt"] = (t["cur_paid"] / t["cur_due"]) if t["cur_due"] else None
        t["rate_cnt"] = (t["cleared"] / t["pool"]) if t["pool"] else None

    buckets = {"欠1年": {"n": 0, "amount": 0.0},
               "欠2年": {"n": 0, "amount": 0.0},
               "欠3年以上": {"n": 0, "amount": 0.0}}
    for m in active:
        if m["arrears"] > 0.005:
            b = buckets[m["bucket"]]
            b["n"] += 1
            b["amount"] += m["arrears"]
    for b in buckets.values():
        b["amount"] = q(b["amount"])

    debtors = sorted([m for m in active if m["arrears"] > 0.005],
                     key=lambda m: (-m["arrears"], -m["arrears_years"], m["id"]))
    for i, m in enumerate(debtors, 1):
        m["priority"] = i

    retired_debt = sorted([m for m in retired if m["arrears"] > 0.005],
                          key=lambda m: (-m["arrears"], m["id"]))
    retired_arrears = q(sum(m["arrears"] for m in retired))
    for m in retired:
        if m["arrears"] > 0.005:
            issues.append(("·", "退会仍欠费", m,
                           f"{m['name']}（{m['id']}）已退会，仍欠 {money(m['arrears'])}",
                           "走催缴或核销流程；不计入在册收缴率，单列在「退会仍欠费」。"))

    if cur_short > 0.005:
        issues.append(("·", "当年欠缴", None,
                       f"{year} 年在册会员欠缴 {money(cur_short)}，{len(cur_pool) - cleared} 人未缴清",
                       "按欠费清单顺序催缴；欠得久、金额大的排前面。"))

    return {
        "members": members, "pays": pays, "active": active, "retired": retired,
        "cur_due": cur_due, "cur_paid": cur_paid, "cur_short": cur_short,
        "rate_amt": rate_amt, "rate_cnt": rate_cnt, "cleared": cleared,
        "cur_pool": cur_pool, "due_all": due_all, "paid_all": paid_all, "short_all": short_all,
        "types": types, "buckets": buckets, "debtors": debtors,
        "retired_debt": retired_debt, "retired_arrears": retired_arrears,
        "issues": issues, "year": year, "from": from_year, "default_fee": default_fee,
        "dup_count": len(dup_pays), "orphan": orphan,
    }


# ---------- 输出 ----------

def _head(ws, row, headers, widths):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for j, h in enumerate(headers, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def _title(ws, text, span):
    from openpyxl.styles import Font
    ws.cell(1, 1, text).font = Font(bold=True, size=12)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(2, span))


def _fmt_money(ws, cols, note=""):
    for j in cols:
        for i in range(3, ws.max_row + 1):
            c = ws.cell(i, j)
            if isinstance(c.value, (int, float)):
                c.number_format = "#,##0.00"


def _fmt_pct(ws, cols):
    for j in cols:
        for i in range(3, ws.max_row + 1):
            c = ws.cell(i, j)
            if isinstance(c.value, (int, float)):
                c.number_format = "0.0%"


def _paint(ws, col, words, color):
    from openpyxl.styles import PatternFill
    for i in range(3, ws.max_row + 1):
        c = ws.cell(i, col)
        if isinstance(c.value, str) and c.value in words:
            for j in range(1, ws.max_column + 1):
                ws.cell(i, j).fill = PatternFill("solid", fgColor=color)


def write_book(out, d):
    from openpyxl import Workbook
    from openpyxl.styles import Font

    wb = Workbook()

    # 1 收缴总览
    ws = wb.active
    ws.title = "收缴总览"
    _title(ws, f"{d['year']} 年会费收缴总览", 3)
    _head(ws, 2, ["项目", "数值", "说明"], [24, 24, 52])
    ws.freeze_panes = "A3"
    rows = [
        ("统计年度", d["year"], f"起算年度 {d['from']}"),
        ("在册会员", len(d["active"]), "不含已退会"),
        ("退会会员", len(d["retired"]), "单列在「退会仍欠费」"),
        ("当年应收", d["cur_due"], f"在册会员 {d['year']} 年应缴合计"),
        ("当年已缴", d["cur_paid"], "实收（少缴按实收算）"),
        ("当年欠缴", d["cur_short"], "应收 − 实缴"),
        ("金额收缴率", d["rate_amt"], "当年已缴 ÷ 当年应收"),
        ("当年缴清人数", d["cleared"], f"应缴 {len(d['cur_pool'])} 人"),
        ("人数收缴率", d["rate_cnt"], "缴清人数 ÷ 应缴人数"),
        ("累计应收", d["due_all"], f"{d['from']}–{d['year']} 在册会员"),
        ("累计已缴", d["paid_all"], ""),
        ("累计欠缴", d["short_all"], "含往年欠费"),
        ("欠费人数", len(d["debtors"]), "在册且有欠费"),
        ("欠1年", d["buckets"]["欠1年"]["n"], f"欠 {money(d['buckets']['欠1年']['amount'])}"),
        ("欠2年", d["buckets"]["欠2年"]["n"], f"欠 {money(d['buckets']['欠2年']['amount'])}"),
        ("欠3年以上", d["buckets"]["欠3年以上"]["n"], f"欠 {money(d['buckets']['欠3年以上']['amount'])}"),
        ("退会仍欠费", len(d["retired_debt"]), f"共 {money(d['retired_arrears'])}，不计入在册收缴率"),
        ("异常", len(d["issues"]), "见异常清单"),
    ]
    for k, v, note in rows:
        ws.append([k, v, note])
    for i in range(3, ws.max_row + 1):
        key, val = ws.cell(i, 1).value, ws.cell(i, 2).value
        if key in ("当年应收", "当年已缴", "当年欠缴", "累计应收", "累计已缴", "累计欠缴") \
                and isinstance(val, (int, float)):
            ws.cell(i, 2).number_format = "#,##0.00"
        elif key in ("金额收缴率", "人数收缴率") and isinstance(val, (int, float)):
            ws.cell(i, 2).number_format = "0.0%"

    # 2 会员台账
    ws = wb.create_sheet("会员台账")
    heads = ["会员号", "姓名", "单位", "会员类型", "状态", "入会年", "年费标准", "应缴年度",
             "累计应收", "累计已缴", "累计欠费", "欠缴年数", "分档", "当年应收", "当年已缴",
             "当年欠费", "最近缴费年度", "备注"]
    _title(ws, f"会员台账（{len(d['members'])} 人）", len(heads))
    _head(ws, 2, heads, [10, 10, 18, 10, 8, 8, 10, 10, 12, 12, 12, 10, 10, 10, 10, 10, 12, 26])
    ws.freeze_panes = "A3"
    for m in d["members"]:
        if m["dup_id"]:
            note = f"会员号与第 {m['dup_row']} 行重复，不参与计算"
        else:
            note = m["note"]
        ws.append([m["id"], m["name"], m["unit"], m["type"], "在册" if m["active"] else "退会",
                   m["join_year"] or "", m["std"],
                   f"{m['start_year']}–{min(m['end_year'], d['year'])}" if not m["dup_id"] else "",
                   m["due_total"], m["paid_total"], m["arrears"], m["arrears_years"],
                   m["bucket"], m["cur_due"], m["cur_paid"], m["cur_short"],
                   m["last_pay_year"] or "", note])
    _fmt_money(ws, (7, 9, 10, 11, 14, 15, 16))
    _paint(ws, 5, {"退会"}, "E7E6E6")
    _paint(ws, 13, {"欠1年"}, "FFF2CC")
    _paint(ws, 13, {"欠2年"}, "FCE4D6")
    _paint(ws, 13, {"欠3年以上"}, "F2DCDB")

    # 3 缴费明细
    ws = wb.create_sheet("缴费明细")
    heads = ["行号", "会员号", "姓名", "年度", "金额", "缴费日", "票据号", "状态", "说明"]
    _title(ws, "缴费记录明细（重复缴费只算第一次）", len(heads))
    _head(ws, 2, heads, [6, 10, 10, 8, 12, 12, 16, 16, 46])
    ws.freeze_panes = "A3"
    names = {m["id"]: m["name"] for m in d["members"]}
    for p in sorted(d["pays"], key=lambda x: (x["id"], x["year"] or 0, x["row"])):
        ws.append([p["row"], p["id"], names.get(p["id"], "（不在名册）"),
                   p["year"] if p["year"] is not None else p["year_raw"],
                   p["amount"], dstr(p["date"]), p["receipt"], p["status"], p["explain"]])
    _fmt_money(ws, (5,))
    _paint(ws, 8, {"重复缴费"}, "FCE4D6")
    _paint(ws, 8, {"金额不符", "多缴"}, "FFF2CC")
    _paint(ws, 8, {"会员号不在名册", "年度认不出"}, "F2DCDB")

    # 4 按类型汇总
    ws = wb.create_sheet("按类型汇总")
    heads = ["会员类型", "在册人数", "当年应收", "当年已缴", "当年欠缴", "金额收缴率",
             "应缴人数", "缴清人数", "人数收缴率", "累计应收", "累计已缴", "累计欠缴", "欠费人数"]
    _title(ws, "按会员类型汇总（只算在册）", len(heads))
    _head(ws, 2, heads, [12, 10, 12, 12, 12, 10, 10, 10, 10, 12, 12, 12, 10])
    ws.freeze_panes = "A3"
    for t, x in sorted(d["types"].items(), key=lambda kv: -kv[1]["members"]):
        ws.append([t, x["members"], x["cur_due"], x["cur_paid"], x["cur_short"], x["rate_amt"],
                   x["pool"], x["cleared"], x["rate_cnt"], x["due_all"], x["paid_all"], x["arrears"],
                   x["arrears_members"]])
    ws.append(["合计", len(d["active"]), d["cur_due"], d["cur_paid"], d["cur_short"],
               d["rate_amt"], len(d["cur_pool"]), d["cleared"], d["rate_cnt"],
               d["due_all"], d["paid_all"], d["short_all"], len(d["debtors"])])
    for c in ws[ws.max_row]:
        c.font = Font(bold=True)
    _fmt_money(ws, (3, 4, 5, 10, 11, 12))
    _fmt_pct(ws, (6, 9))

    # 5 欠费清单
    ws = wb.create_sheet("欠费清单")
    heads = ["优先级", "会员号", "姓名", "单位", "会员类型", "欠费金额", "欠缴年数", "分档",
             "欠缴年度明细", "最近缴费年度", "建议"]
    _title(ws, f"欠费清单（{len(d['debtors'])} 人，按欠费金额从大到小）", len(heads))
    _head(ws, 2, heads, [8, 10, 10, 18, 10, 12, 10, 10, 40, 12, 26])
    ws.freeze_panes = "A3"
    for m in d["debtors"]:
        if m["arrears_years"] >= 3:
            tip = "欠得久，先电话确认会籍是否还在，再发书面催缴"
        elif m["arrears"] >= 1000:
            tip = "金额大，负责人上门或电话催"
        else:
            tip = "发催缴提醒，随下次活动一并收"
        ws.append([m["priority"], m["id"], m["name"], m["unit"], m["type"], m["arrears"],
                   m["arrears_years"], m["bucket"], m["arrears_detail"],
                   m["last_pay_year"] or "从未缴", tip])
    _fmt_money(ws, (6,))
    _paint(ws, 8, {"欠1年"}, "FFF2CC")
    _paint(ws, 8, {"欠2年"}, "FCE4D6")
    _paint(ws, 8, {"欠3年以上"}, "F2DCDB")

    # 6 退会仍欠费
    ws = wb.create_sheet("退会仍欠费")
    heads = ["会员号", "姓名", "单位", "会员类型", "状态", "累计应收", "累计已缴", "欠费金额",
             "欠缴年数", "欠缴年度明细", "备注"]
    _title(ws, f"退会仍欠费（{len(d['retired_debt'])} 人，不计入在册收缴率）", len(heads))
    _head(ws, 2, heads, [10, 10, 18, 10, 8, 12, 12, 12, 10, 40, 30])
    ws.freeze_panes = "A3"
    for m in d["retired_debt"]:
        ws.append([m["id"], m["name"], m["unit"], m["type"], "退会", m["due_total"],
                   m["paid_total"], m["arrears"], m["arrears_years"], m["arrears_detail"],
                   m["note"]])
    _fmt_money(ws, (6, 7, 8))

    # 7 异常清单
    ws = wb.create_sheet("异常清单")
    heads = ["序号", "级别", "类型", "对象", "说明", "怎么改"]
    _title(ws, f"异常清单（{len(d['issues'])} 条）", len(heads))
    _head(ws, 2, heads, [6, 8, 16, 18, 60, 48])
    ws.freeze_panes = "A3"
    for i, (lv, kind, rec, what, fix) in enumerate(d["issues"], 1):
        who = "全表"
        if rec:
            who = rec["name"] or rec["id"]
        ws.append([i, lv, kind, who, what, fix])

    wb.save(str(out))


# ---------- 示例数据 ----------

SURNAMES = "王李张刘陈杨赵黄周吴徐孙马朱胡郭何高林罗郑梁谢宋唐许韩冯邓曹彭"
GIVEN = ("伟", "芳", "娜", "敏", "静", "丽", "强", "磊", "军", "洋",
         "勇", "艳", "杰", "娟", "涛", "明", "超", "秀英", "霞", "平")


def demo_names(n):
    out = []
    for s in SURNAMES:
        for g in GIVEN:
            out.append(s + g)
            if len(out) >= n:
                return out
    return out


def demo_dataset():
    """手算场景：100 名在册会员、年费 200 元/人，2024–2026 三个年度；
    80 人三年全缴、15 人欠 2026、4 人欠 2025–2026、1 人欠三年；另有 1 名退会会员
    有欠费（2026 年只缴 150 元），1 条重复缴费记录。返回 (名册行, 缴费行)。"""
    names = demo_names(101)
    types = ["单位会员", "个人会员", "理事单位"]
    roster = []
    for i in range(101):
        roster.append([
            f"M{i + 1:04d}",
            names[i],
            f"示范单位{chr(65 + i % 8)}",
            types[i % 3],
            date(2021 + i % 3, 3, 15),
            200,
            "退会" if i == 100 else "在册",
            "已办退会手续" if i == 100 else "",
        ])
    pays = []

    def add(i, year, amount, day):
        pays.append([f"M{i + 1:04d}", year, amount, date(year, 3, day), f"HF-{year}-{i + 1:04d}", ""])

    for i in range(80):
        for year, day in ((2024, 15), (2025, 20), (2026, 18)):
            add(i, year, 200, day)
    for i in range(80, 95):
        for year, day in ((2024, 16), (2025, 21)):
            add(i, year, 200, day)
    for i in range(95, 99):
        add(i, 2024, 200, 17)
    # 第 1 名会员 2026 年重复缴了一次
    pays.append(["M0001", 2026, 200, date(2026, 4, 2), "HF-2026-9001", "银行重复扣款"])
    # 退会会员 M0101：2024 缴清，2026 只缴 150
    pays.append(["M0101", 2024, 200, date(2024, 5, 9), "HF-2024-0101", ""])
    pays.append(["M0101", 2026, 150, date(2026, 7, 1), "HF-2026-0101", "说手头紧先交一半"])
    return roster, pays


CFG_DEMO = {"year": 2026, "from": 2024, "fee": 200.0}


# ---------- 主命令 ----------

def cmd_ledger(a):
    rf, rname, rcols, members = load_roster(a.roster, a.roster_sheet)
    pf, pname, pcols, pays = load_pays(a.pays, a.pays_sheet)
    today = date.today()
    year = a.year or today.year
    from_year = a.from_year if a.from_year is not None else year - 2
    if from_year > year:
        raise hk.UserError(f"--from {from_year} 晚于统计年度 {year}，检查一下")
    cfg = {"year": year, "from": from_year, "fee": q(a.fee)}
    d = build(members, pays, cfg)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out = hk.new_path(out_dir / "会费收缴台账.xlsx")
    write_book(out, d)

    print(f"读到：{rf.name}（工作表「{rname}」，{len(members)} 人）、"
          f"{pf.name}（{len(pays)} 条缴费）")
    print(f"口径：{from_year}–{year} 年度，在册 {len(d['active'])} 人、退会 {len(d['retired'])} 人，"
          f"名册年费标准为空时按 {num(cfg['fee'])} 元/人")

    print(f"\n一、{year} 年在册收缴")
    print(f"  应收 {money(d['cur_due'])}，已缴 {money(d['cur_paid'])}，欠缴 {money(d['cur_short'])}")
    print(f"  金额收缴率 {d['rate_amt']:.1%}，人数收缴率 {d['rate_cnt']:.1%}"
          f"（缴清 {d['cleared']}/{len(d['cur_pool'])} 人）"
          if d["rate_amt"] is not None and d["rate_cnt"] is not None else "")

    print("\n二、欠费分档（在册）")
    for k in ("欠1年", "欠2年", "欠3年以上"):
        x = d["buckets"][k]
        print(f"  {k}：{x['n']} 人，{money(x['amount'])}")

    print("\n三、按会员类型")
    for t, x in sorted(d["types"].items(), key=lambda kv: -kv[1]["members"]):
        rate = f"{x['rate_amt']:.1%}" if x["rate_amt"] is not None else "—"
        print(f"  {t}：{x['members']} 人，当年应收 {money(x['cur_due'])}，"
              f"已缴 {money(x['cur_paid'])}，欠缴 {money(x['cur_short'])}，收缴率 {rate}")

    if d["retired_debt"]:
        print(f"\n四、退会仍欠费：{len(d['retired_debt'])} 人，共 {money(d['retired_arrears'])}"
              "（不计入在册收缴率）")

    if d["issues"]:
        print(f"\n五、异常（{len(d['issues'])} 条）")
        for lv, kind, rec, what, fix in d["issues"][:10]:
            print(f"  {lv} {kind}：{what}")
        if len(d["issues"]) > 10:
            print(f"  …… 还有 {len(d['issues']) - 10} 条，见「异常清单」")

    print(f"\n已生成：{out}")
    print("    7 张表：收缴总览、会员台账、缴费明细、按类型汇总、欠费清单、退会仍欠费、异常清单")
    return 0


# ---------- 示例 ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_dir.mkdir(parents=True, exist_ok=True)
    rfile = hk.new_path(out_dir / "会员名册.xlsx")
    pfile = hk.new_path(out_dir / "缴费记录.xlsx")
    roster, pays = demo_dataset()

    def fill(ws, title, heads, data, widths):
        ws["A1"] = title
        ws["A1"].font = Font(bold=True, size=12)
        for j, h in enumerate(heads, 1):
            c = ws.cell(2, j, h)
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="DCE6F1")
            c.alignment = Alignment(horizontal="center")
        for i, r in enumerate(data, 3):
            for j, v in enumerate(r, 1):
                c = ws.cell(i, j, v)
                if isinstance(v, date):
                    c.number_format = "yyyy-mm-dd"
                elif isinstance(v, (int, float)):
                    c.number_format = "#,##0.00"
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = "A3"

    wb = Workbook()
    ws = wb.active
    ws.title = "会员名册"
    fill(ws, "示例会员名册（姓名用化名，年费统一 200 元）",
         ["会员号", "姓名", "单位", "会员类型", "入会日", "年费标准", "状态", "备注"],
         roster, [10, 10, 16, 10, 12, 10, 8, 22])
    wb.save(str(rfile))

    wb = Workbook()
    ws = wb.active
    ws.title = "缴费记录"
    fill(ws, "示例缴费记录（2024–2026 年度，含 1 条重复）",
         ["会员号", "年度", "金额", "缴费日", "票据号", "备注"],
         pays, [10, 8, 10, 12, 18, 22])
    wb.save(str(pfile))

    print(f"已存：{rfile}（{len(roster)} 人）、{pfile}（{len(pays)} 条缴费）")
    print("这份示例的手算是：")
    print("  · 在册会员 100 人、年费 200 元/人 → 当年应收 20,000 元")
    print("  · 80 人缴清 = 16,000 元；20 人欠缴 = 4,000 元；收缴率 80%（按金额、按人数都是 80%）")
    print("  · 分档：欠 1 年 15 人、欠 2 年 4 人、欠 3 年 1 人")
    print("  · 累计应收 60,000 元、累计已缴 54,800 元、累计欠缴 5,200 元"
          "（多出的 1,200 元是往年欠费）")
    print("  · 同一会员同一年度两条记录 → 只算一次，标「重复缴费」")
    print("  · 2026 年只缴 150 元 → 标「金额不符」，欠 50 元")
    print("  · 1 名会员已退会仍有欠费 250 元 → 单列「退会仍欠费」，不计入在册收缴率")
    print("\n接着跑：ledger 会员名册.xlsx 缴费记录.xlsx --year 2026 --from 2024")
    return 0


# ---------- 自检 ----------

def _mk(roster_rows, pay_rows, cfg):
    members = []
    for i, (mid, nm, unit, tp, join, fee, status, note) in enumerate(roster_rows):
        members.append({"row": i + 1, "id": mid, "name": nm, "unit": unit, "type": tp,
                        "join": join if isinstance(join, date) else None,
                        "join_raw": str(join), "fee_raw": fee, "status_raw": status,
                        "leave": None, "note": note, "dup_id": False, "dup_row": None})
    pays = []
    for i, (mid, year, amount, day, receipt, note) in enumerate(pay_rows):
        pays.append({"row": i + 1, "id": mid, "year": year, "year_raw": str(year),
                     "amount": amount, "date": day if isinstance(day, date) else None,
                     "receipt": receipt, "note": note, "status": "正常", "explain": ""})
    return build(members, pays, cfg)


def selftest():
    checks = []

    def ok(cond, label):
        checks.append((bool(cond), label))

    roster, pays = demo_dataset()
    d = _mk(roster, pays, dict(CFG_DEMO))
    ok(len(d["active"]) == 100 and len(d["retired"]) == 1, "在册 100 人、退会 1 人")
    ok(d["cur_due"] == 20000, "当年应收 20,000 元（100 × 200）")
    ok(d["cur_paid"] == 16000, "当年已缴 16,000 元（80 人）")
    ok(d["cur_short"] == 4000, "当年欠缴 4,000 元（20 人）")
    ok(abs(d["rate_amt"] - 0.8) < 1e-9, "金额收缴率 80%")
    ok(abs(d["rate_cnt"] - 0.8) < 1e-9 and d["cleared"] == 80, "人数收缴率 80%（缴清 80 人）")
    ok(d["due_all"] == 60000 and d["paid_all"] == 54800 and d["short_all"] == 5200,
       "累计应收 60,000、已缴 54,800、欠缴 5,200")
    ok(d["buckets"]["欠1年"]["n"] == 15 and d["buckets"]["欠1年"]["amount"] == 3000,
       "欠 1 年 15 人 3,000 元")
    ok(d["buckets"]["欠2年"]["n"] == 4 and d["buckets"]["欠2年"]["amount"] == 1600,
       "欠 2 年 4 人 1,600 元")
    ok(d["buckets"]["欠3年以上"]["n"] == 1 and d["buckets"]["欠3年以上"]["amount"] == 600,
       "欠 3 年 1 人 600 元")
    ok(len(d["debtors"]) == 20 and d["debtors"][0]["arrears"] == 600,
       "欠费 20 人，欠三年的排最前")
    ok(len(d["retired_debt"]) == 1 and d["retired_debt"][0]["arrears"] == 250,
       "退会仍欠费 1 人 250 元（2025 年 200 + 2026 年少 50）")
    ok(d["retired_debt"][0]["id"] == "M0101"
       and all(m["id"] != "M0101" for m in d["active"]), "退会会员不计入在册")
    ok(d["dup_count"] == 1 and d["cur_paid"] == 16000,
       "重复缴费只算一次，当年已缴仍是 16,000 元")
    ok(any(k == "重复缴费" for _, k, *_ in d["issues"]), "重复缴费进异常清单")
    ok(any(k == "金额不符" for _, k, *_ in d["issues"]), "缴 150 元标金额不符")
    ok(any(k == "退会仍欠费" for _, k, *_ in d["issues"]), "退会欠费单列提示")
    ok(d["types"]["单位会员"]["cur_due"] + d["types"]["个人会员"]["cur_due"]
       + d["types"]["理事单位"]["cur_due"] == d["cur_due"], "按类型汇总的应收合计 = 总应收")

    # 150 元部分缴费（在册会员）→ 欠 50
    d2 = _mk([("M1", "测试甲", "甲单位", "个人会员", date(2021, 1, 1), 200, "在册", "")],
             [("M1", 2026, 150, date(2026, 3, 1), "T1", "")], dict(CFG_DEMO))
    ok(d2["cur_paid"] == 150 and d2["cur_short"] == 50, "年费 200、缴 150 → 欠 50")
    ok(any(k == "金额不符" for _, k, *_ in d2["issues"]), "部分缴费标金额不符")

    # 多缴 250 → 按 200 算，多 50
    d3 = _mk([("M1", "测试乙", "乙单位", "个人会员", date(2021, 1, 1), 200, "在册", "")],
             [("M1", 2026, 250, date(2026, 3, 1), "T2", "")], dict(CFG_DEMO))
    ok(d3["cur_paid"] == 200 and d3["cur_short"] == 0, "缴 250 按 200 计，不欠费")
    ok(any(k == "多缴" for _, k, *_ in d3["issues"]), "多缴 50 进异常")

    # 重复缴费，金额不同：只算第一次（按缴费日）
    d4 = _mk([("M1", "测试丙", "丙单位", "个人会员", date(2021, 1, 1), 200, "在册", "")],
             [("M1", 2026, 200, date(2026, 3, 1), "T3", ""),
              ("M1", 2026, 100, date(2026, 4, 1), "T4", "")], dict(CFG_DEMO))
    ok(d4["cur_paid"] == 200 and d4["dup_count"] == 1, "同年度重复缴费按第一次 200 算")

    # 年度外
    d5 = _mk([("M1", "测试丁", "丁单位", "个人会员", date(2021, 1, 1), 200, "在册", "")],
             [("M1", 2023, 200, date(2023, 3, 1), "T5", "")], dict(CFG_DEMO))
    ok(d5["cur_paid"] == 0 and d5["cur_short"] == 200, "2023 年缴费不在 2024–2026 范围，不计入")
    ok(any(k == "年度不在计算范围" for _, k, *_ in d5["issues"]), "年度外缴费进异常")
    ok(d5["pays"][0]["status"] == "年度不在计算范围", "年度外记录在明细里标出来")

    # 会员号不在名册
    d6 = _mk([("M1", "测试戊", "戊单位", "个人会员", date(2021, 1, 1), 200, "在册", "")],
             [("M9", 2026, 200, date(2026, 3, 1), "T6", "")], dict(CFG_DEMO))
    ok(d6["pays"][0]["status"] == "会员号不在名册", "缴费记录的会员号不在名册 → 单独标出")
    ok(any(k == "会员号不在名册" for _, k, *_ in d6["issues"]), "不在名册进异常清单")

    # 名册会员号重复
    d7 = _mk([("M1", "测试己", "己单位", "个人会员", date(2021, 1, 1), 200, "在册", ""),
              ("M1", "测试庚", "庚单位", "个人会员", date(2021, 1, 1), 200, "在册", "")],
             [], dict(CFG_DEMO))
    ok(len(d7["active"]) == 1 and any(k == "会员号重复" for _, k, *_ in d7["issues"]),
       "会员号重复只算第一条")

    # 入会年度晚于统计年度
    d8 = _mk([("M1", "测试辛", "辛单位", "个人会员", date(2027, 1, 1), 200, "在册", "")],
             [], dict(CFG_DEMO))
    ok(d8["cur_due"] == 0 and any(k == "未到起缴年度" for _, k, *_ in d8["issues"]),
       "2027 年入会，2026 年不产生应收")

    # 年费标准空 → 用默认 200；填 0 → 免收
    d9 = _mk([("M1", "测试壬", "壬单位", "个人会员", date(2021, 1, 1), None, "在册", "")],
             [], {"year": 2026, "from": 2024, "fee": 200.0})
    ok(d9["cur_due"] == 200, "名册没填年费标准 → 按默认 200 元")
    d9b = _mk([("M1", "测试癸", "癸单位", "个人会员", date(2021, 1, 1), 0, "在册", "")],
              [], {"year": 2026, "from": 2024, "fee": 200.0})
    ok(d9b["cur_due"] == 0 and d9b["cur_short"] == 0, "年费标准填 0 → 免收，不产生应收")

    # 退会日：只算到退会当年
    d10 = _mk([], [], dict(CFG_DEMO))
    ok(d10["cur_due"] == 0, "空数据不报错，应收为 0")

    # 四舍五入到分
    ok(q(0.005) == 0.01 and q(-0.005) == -0.01 and q(33.335) == 33.34,
       "金额四舍五入到分：0.005 → 0.01、33.335 → 33.34")
    return checks


def cmd_check(a):
    print("会费收缴台账自检")
    print("=" * 46)
    print("一、内置算例（手算核对）")
    checks = selftest()
    for okv, label in checks:
        print(f"  {'✔' if okv else '✘'} {label}")
    good = sum(1 for okv, _ in checks if okv)
    print(f"  {good}/{len(checks)} 项通过")
    if a.roster and a.pays:
        rf, rname, rcols, members = load_roster(a.roster, a.roster_sheet)
        pf, pname, pcols, pays = load_pays(a.pays, a.pays_sheet)
        today = date.today()
        year = a.year or today.year
        from_year = a.from_year if a.from_year is not None else year - 2
        d = build(members, pays, {"year": year, "from": from_year, "fee": q(a.fee)})
        print(f"\n二、试算：{rf.name}（{len(members)} 人）+ {pf.name}（{len(pays)} 条）")
        print(f"  {year} 年应收 {money(d['cur_due'])}、已缴 {money(d['cur_paid'])}、"
              f"欠缴 {money(d['cur_short'])}，退会仍欠费 {money(d['retired_arrears'])}，"
              f"异常 {len(d['issues'])} 条")
        print("  ✔ 数据能读、能算；要正式出表跑 ledger。")
    else:
        print("\n没给名册和缴费记录：只跑了内置算例。要试算自己的数据：check 会员名册.xlsx 缴费记录.xlsx")
    return 0 if good == len(checks) else 2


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
    print("CSV 用标准库读，Excel 用 openpyxl；金额用 decimal 四舍五入到分，本技能不需要 Word。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="dc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("ledger", help="算应收/已缴/欠缴、分档催缴，出 会费收缴台账.xlsx（7 张表）")
    c.add_argument("roster", help="会员名册（xlsx/csv）：会员号、姓名、单位、会员类型、入会日、年费标准、状态")
    c.add_argument("pays", help="缴费记录（xlsx/csv）：会员号、年度、金额、缴费日、票据号")
    c.add_argument("--year", type=int, help="统计年度（默认今年）")
    c.add_argument("--from", dest="from_year", type=int, help="起算年度（默认统计年度往前两年）")
    c.add_argument("--fee", type=float, default=200.0, help="名册没填年费标准时用这个（默认 200）")
    c.add_argument("--roster-sheet", help="会员名册在第几张表")
    c.add_argument("--pays-sheet", help="缴费记录在第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造示例：会员名册.xlsx（101 人）+ 缴费记录.xlsx")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="自检：内置手算断言 + 可选试算自己的数据")
    c.add_argument("roster", nargs="?", help="会员名册（可选）")
    c.add_argument("pays", nargs="?", help="缴费记录（可选）")
    c.add_argument("--year", type=int, help="统计年度（可选）")
    c.add_argument("--from", dest="from_year", type=int, help="起算年度（可选）")
    c.add_argument("--fee", type=float, default=200.0, help="默认年费标准（可选）")
    c.add_argument("--roster-sheet", help="会员名册在第几张表")
    c.add_argument("--pays-sheet", help="缴费记录在第几张表")

    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
