"""活动报名管理：读报名记录（姓名、单位、联系方式、报名时间、缴费状态、缴费金额、状态、备注）
和活动设置（名额、报名截止、费用、是否允许候补），按报名时间排序分配名额，超出名额进候补队列，
取消报名自动补位，算应收/实收/未缴，查重复报名、超截止报名、联系方式缺失，出报名管理 Excel
（活动概况、录取名单、候补名单、缴费汇总、全部明细、异常清单）。全部在本机算，不联网、不调模型。"""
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

SIGN_ALIASES = {
    "name": ("姓名", "名字", "报名人", "参会人", "学员姓名", "参加人", "联系人", "真实姓名"),
    "unit": ("单位", "单位名称", "所在单位", "公司", "部门", "机构", "单位部门", "工作单位"),
    "contact": ("联系方式", "手机", "手机号", "电话", "联系电话", "微信号", "邮箱", "手机号码",
                "联系手机", "报名手机", "联系电话手机"),
    "time": ("报名时间", "报名日期", "提交时间", "提交日期", "登记时间", "登记日期", "时间", "日期"),
    "pay": ("缴费状态", "缴费情况", "交费状态", "付款状态", "是否缴费", "是否已缴费", "缴费"),
    "amount": ("缴费金额", "实收金额", "交费金额", "已缴金额", "金额", "收款金额", "付款金额"),
    "status": ("状态", "报名状态", "报名情况", "是否取消", "参加状态"),
    "note": ("备注", "说明", "其他", "附注"),
}
SIGN_ORDER = ["name", "unit", "contact", "time", "pay", "amount", "status", "note"]
SIGN_NAME = {"name": "姓名", "unit": "单位", "contact": "联系方式", "time": "报名时间",
             "pay": "缴费状态", "amount": "缴费金额", "status": "状态", "note": "备注"}

SET_ALIASES = {
    "quota": ("名额", "限额", "人数上限", "报名上限", "名额数", "最多人数", "计划人数", "招生名额"),
    "deadline": ("报名截止", "报名截止时间", "截止日期", "截止时间", "报名截止日", "截止"),
    "fee": ("费用", "报名费", "每人费用", "收费标准", "单价", "会务费", "参会费", "人均费用"),
    "waitlist": ("是否允许候补", "允许候补", "是否候补", "候补", "开放候补"),
}
SET_REV = {a: role for role, als in SET_ALIASES.items() for a in als}
SET_NAME = {"quota": "名额", "deadline": "报名截止", "fee": "费用", "waitlist": "是否允许候补"}

CANCEL_WORDS = ("取消", "退出", "退订", "不参加", "放弃", "请假", "已退", "退报")
PAID_WORDS = ("已缴", "已交", "已付", "已支付", "已收", "已到账", "缴清", "已汇", "已转",
              "缴费完成", "是", "y", "yes", "已缴费")
UNPAID_WORDS = ("未缴", "未交", "未付", "未支付", "待缴", "待交", "欠", "否", "no", "n",
                "未", "缓交", "未缴费", "待收")
NO_WORDS = {"否", "no", "false", "0", "n", "不允许", "不开放", "关闭", "无", "不候补"}

YES_WORDS = {"是", "yes", "true", "1", "y", "允许", "开放", "要", "有"}

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
TIME_RE = re.compile(r"(?<!\d)(?P<h>\d{1,2})\s*[:：点]\s*(?P<mi>\d{1,2})?")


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


def parse_dt(v):
    if isinstance(v, datetime):
        return v
    if isinstance(v, date):
        return datetime(v.year, v.month, v.day)
    d = parse_date(v)
    if not d:
        return None
    m = TIME_RE.search(str(v))
    h, mi = 0, 0
    if m:
        h = int(m.group("h"))
        mi = int(m.group("mi") or 0)
        if h > 23:
            h = 0
        if mi > 59:
            mi = 0
    return datetime(d.year, d.month, d.day, h, mi)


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


def dtstr(x):
    if not x:
        return ""
    return x.strftime("%Y-%m-%d %H:%M") if (x.hour or x.minute) else x.strftime("%Y-%m-%d")


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def num(x):
    if x is None:
        return "?"
    return str(int(x)) if abs(x - int(x)) < 1e-9 else f"{x:g}"


def is_total_row(row):
    vals = [str(v).strip() for v in row if str(v if v is not None else "").strip()]
    return bool(vals) and re.match(r"^(合计|小计|总计|累计|本页合计|承前页|过次页)", vals[0])


# ---------- 读设置 ----------

def _kv_settings(rows):
    got = {}
    for r in rows[:40]:
        cells = [c for c in r if clean_text(c)]
        if len(cells) != 2:
            continue
        role = SET_REV.get(norm(cells[0]))
        if role:
            got[role] = cells[1]
    return got


def _wide_settings(rows):
    hrow, cols = find_header(rows, SET_ALIASES)
    if len(cols) < 2:
        return {}
    if cols.get("quota") is None and cols.get("fee") is None:
        return {}
    for i in range(hrow + 1, min(hrow + 4, len(rows))):
        row = rows[i] or []
        got = {}
        for role, j in cols.items():
            if j < len(row) and clean_text(row[j]):
                got[role] = row[j]
        if len(got) >= 2:
            return got
    return {}


def settings_from(book):
    """从 (表名, 行列表) 里找活动设置：先找名字像设置的，再看宽表和键值表。"""
    order = sorted(book, key=lambda x: 0 if any(k in x[0] for k in ("设置", "活动信息", "活动概况", "参数")) else 1)
    for name, rows in order:
        got = _wide_settings(rows)
        if got:
            return got, name
    for name, rows in order:
        got = _kv_settings(rows)
        if len(got) >= 2:
            return got, name
    return {}, ""


def apply_settings(raw, cfg):
    """把读到的原始值转成算数用的设置。"""
    if "quota" in raw:
        n = to_num(raw["quota"])
        if n is None or n < 0:
            raise hk.UserError(f"名额「{clean_text(raw['quota'])}」不是数字：填一个 0 或正整数")
        cfg["quota"] = int(n)
    if "deadline" in raw:
        d = parse_date(raw["deadline"])
        if not d:
            raise hk.UserError(f"报名截止「{clean_text(raw['deadline'])}」认不出：写成 2026-11-20 这种格式")
        cfg["deadline"] = d
    if "fee" in raw:
        n = to_num(raw["fee"])
        if n is None or n < 0:
            raise hk.UserError(f"费用「{clean_text(raw['fee'])}」不是数字：填 0 或正数")
        cfg["fee"] = q(n)
    if "waitlist" in raw:
        cfg["allow_wait"] = not has_word(norm(raw["waitlist"]), tuple(x for x in NO_WORDS))


def load_settings(f=None, sheet=None, base_book=None, overrides=None):
    cfg = {"quota": None, "deadline": None, "fee": None, "allow_wait": True}
    src = ""
    books = None
    if f:
        _af, books = open_book(f, sheet)
        src = _af.name
    elif base_book:
        books = base_book
    raw = {}
    if books:
        raw, sheetname = settings_from(books)
        if raw and not src:
            src = f"报名表里的「{sheetname}」"
        elif raw:
            src = f"{src} 的「{sheetname}」"
    if raw:
        apply_settings(raw, cfg)
    ov = overrides or {}
    if ov.get("quota") is not None:
        if ov["quota"] < 0:
            raise hk.UserError("--quota 要 ≥ 0")
        cfg["quota"] = int(ov["quota"])
        src = src or "命令行 --quota"
    if ov.get("fee") is not None:
        if ov["fee"] < 0:
            raise hk.UserError("--fee 要 ≥ 0")
        cfg["fee"] = q(ov["fee"])
    if ov.get("deadline"):
        d = parse_date(ov["deadline"])
        if not d:
            raise hk.UserError(f"--deadline「{ov['deadline']}」认不出：写成 2026-11-20")
        cfg["deadline"] = d
    if ov.get("allow_wait") is not None:
        cfg["allow_wait"] = ov["allow_wait"]
    if cfg["quota"] is None:
        raise hk.UserError("没读到名额：给一份活动设置表（名额、报名截止、费用、是否允许候补），"
                           "或在命令后面加 --quota 100")
    return cfg, src


# ---------- 读报名记录 ----------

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


def load_signups(f, sheet=None):
    af, book = open_book(f, sheet)
    name, rows, hrow, cols = pick_sheet(book, sheet, SIGN_ALIASES, ["name", "time"], "报名记录", SIGN_NAME)
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if is_total_row(row):
            continue

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        nm = clean_text(g("name"))
        if not nm:
            continue
        out.append({
            "row": i + 1,
            "name": nm,
            "unit": clean_text(g("unit")),
            "contact": clean_text(g("contact")),
            "dt": parse_dt(g("time")),
            "dt_raw": clean_text(g("time")),
            "pay_raw": clean_text(g("pay")),
            "amount": to_num(g("amount")),
            "status_raw": clean_text(g("status")),
            "note": clean_text(g("note")),
        })
    if not out:
        raise hk.UserError(f"{af.name} 里没读到报名记录：确认表头下面有数据行")
    return af, name, cols, out


# ---------- 计算 ----------

def _cancelled(r):
    return has_word(norm(r["status_raw"]), CANCEL_WORDS) or has_word(norm(r["pay_raw"]), CANCEL_WORDS)


def _pay_state(r):
    s = norm(r["pay_raw"])
    if not s:
        return None
    if has_word(s, PAID_WORDS):
        return "已缴"
    if has_word(s, UNPAID_WORDS):
        return "未缴"
    return None


def build(records, cfg):
    quota = cfg["quota"]
    deadline = cfg["deadline"]
    fee = cfg["fee"]
    allow_wait = cfg["allow_wait"]

    for r in records:
        r["cancelled"] = _cancelled(r)
        r["pay"] = _pay_state(r)
        if r["pay"] is None and r["amount"] is not None and r["amount"] > 0:
            r["pay"] = "已缴"
            r["pay_inferred"] = True
        else:
            r["pay_inferred"] = False
        r["dup"] = False
        r["dup_row"] = None
        r["late"] = False
        r["rank"] = None
        r["final"] = ""
        r["promoted"] = False

    seen = {}
    for r in records:
        key = (r["name"], r["contact"] or r["unit"] or "")
        if key in seen:
            r["dup"] = True
            r["dup_row"] = seen[key]["row"]
        else:
            seen[key] = r

    for r in records:
        if deadline and r["dt"] and r["dt"].date() > deadline:
            r["late"] = True

    cands = [r for r in records if not r["dup"] and not r["late"]]
    cands.sort(key=lambda r: (r["dt"] is None, r["dt"] or datetime.max, r["row"]))
    for i, r in enumerate(cands, 1):
        r["rank"] = i

    initial = cands[:quota]
    rest = cands[quota:]
    cancelled_init = [r for r in initial if r["cancelled"]]
    accepted = [r for r in initial if not r["cancelled"]]
    promoted = []
    pool = [r for r in rest if not r["cancelled"]]
    if allow_wait:
        need = len(cancelled_init)
        promoted = pool[:need]
    for r in promoted:
        r["promoted"] = True
    accepted += promoted
    wait_left = [r for r in pool if not r["promoted"]]
    wait_all = [r for r in rest if not r["promoted"]]
    wait_show = wait_left if allow_wait else []
    unplaced = [] if allow_wait else wait_left

    for r in records:
        if r["dup"]:
            r["final"] = "重复报名"
        elif r["late"]:
            r["final"] = "超截止报名"
        elif r["cancelled"]:
            r["final"] = "已取消"
        elif r["promoted"]:
            r["final"] = "候补转正"
        elif r["rank"] is not None and r["rank"] <= quota:
            r["final"] = "录取"
        elif allow_wait:
            r["final"] = "候补"
        else:
            r["final"] = "未录取"
    for i, r in enumerate(wait_left, 1):
        r["wait_no"] = i
    for r in wait_all:
        r.setdefault("wait_no", None)

    # 缴费
    for r in accepted:
        if r["pay"] == "已缴":
            r["paid_amt"] = q(r["amount"] if r["amount"] is not None else (fee or 0))
        else:
            r["paid_amt"] = 0.0
    paid = [r for r in accepted if r["pay"] == "已缴"]
    unpaid = [r for r in accepted if r["pay"] != "已缴"]
    receivable = q(fee * len(accepted)) if fee is not None else None
    received = q(sum(r["paid_amt"] for r in paid))
    arrears = q(receivable - received) if receivable is not None else None
    rate = (received / receivable) if receivable else None
    refund_recs = [r for r in records if r["cancelled"] and r["pay"] == "已缴"]
    refund = q(sum(q(r["amount"] if r["amount"] is not None else (fee or 0)) for r in refund_recs))

    # 异常
    issues = []
    for r in records:
        if r["dup"]:
            issues.append(("⚠", "重复报名", r,
                           f"{r['name']} 重复报名（与第 {r['dup_row']} 行同一人），只算第一次",
                           "确认哪次报名有效，删掉或标注另一条。"))
            continue
        if r["late"]:
            issues.append(("⚠", "超截止报名", r,
                           f"{r['name']} 在 {dtstr(r['dt'])} 报名，晚于 {dstr(deadline)}，不占名额",
                           "按活动规则决定退费或转下一场；以后把报名入口按时关掉。"))
        if not r["contact"]:
            issues.append(("⚠", "联系方式为空", r, f"{r['name']}（{r['unit'] or '单位未填'}）没有联系方式",
                           "补手机号或微信；不影响录取，但通知发不出去。"))
        if not r["dt"]:
            issues.append(("⚠", "报名时间缺失", r,
                           f"{r['name']} 的报名时间「{r['dt_raw'] or '空'}」认不出，排在最后",
                           "补成 2026-11-15 09:30 这种格式，名额分配才按真实先后。"))
        if r["final"] in ("录取", "候补转正"):
            if r["pay"] is None:
                issues.append(("⚠", "缴费状态为空", r, f"{r['name']} 已录取，缴费状态空着，按未缴算",
                               "补「已缴」或「未缴」，或填上缴费金额。"))
            elif r["pay"] == "已缴" and fee is not None and abs((r["paid_amt"] or 0) - fee) > 0.005:
                diff = q((r["paid_amt"] or 0) - fee)
                issues.append(("⚠", "金额不符", r,
                               f"{r['name']} 应收 {money(fee)}，实收 {money(r['paid_amt'])}，"
                               f"差 {money(abs(diff))}" + ("（多收）" if diff > 0 else "（少收）"),
                               "核对收款记录；少收的补收，多收的退差额。"))
        if r["cancelled"] and r["pay"] == "已缴":
            issues.append(("·", "取消后需退费", r,
                           f"{r['name']} 已取消但已缴费 "
                           f"{money(r['amount'] if r['amount'] is not None else (fee or 0))}",
                           "按报名须知退款，或在备注里写清转下一场。"))
    if allow_wait and len(accepted) < quota and not wait_left:
        issues.append(("⚠", "名额未满", None,
                       f"录取 {len(accepted)} 人，名额 {quota}，候补已排完仍不足",
                       "再放一轮报名，或把不候补的取消名额转给别的场次。"))
    if not allow_wait and rest:
        issues.append(("·", "未录取", None,
                       f"不允许候补，超出的 {len(rest)} 人标为未录取",
                       "需要等位的话把设置里的「是否允许候补」改成「是」。"))

    return {
        "records": records, "cands": cands, "initial": initial, "accepted": accepted,
        "promoted": promoted, "cancelled": [r for r in records if r["cancelled"] and not r["dup"]],
        "cancelled_init": cancelled_init, "wait": wait_show, "wait_all": wait_all,
        "unplaced": unplaced,
        "paid": paid, "unpaid": unpaid, "receivable": receivable, "received": received,
        "arrears": arrears, "rate": rate, "refund": refund, "refund_recs": refund_recs,
        "issues": issues, "quota": quota, "deadline": deadline, "fee": fee,
        "allow_wait": allow_wait,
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


def _money_cells(ws, cols):
    for j in cols:
        for i in range(3, ws.max_row + 1):
            c = ws.cell(i, j)
            if isinstance(c.value, (int, float)):
                c.number_format = "#,##0.00"


def _pct_cells(ws, cols):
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

    # 1 活动概况
    ws = wb.active
    ws.title = "活动概况"
    _title(ws, "活动报名概况", 3)
    _head(ws, 2, ["项目", "数值", "说明"], [22, 22, 46])
    ws.freeze_panes = "A3"
    rows = [
        ("名额", d["quota"], "录取上限"),
        ("报名截止", dstr(d["deadline"]) or "未设置", "截止当天 24:00 前都算按时"),
        ("费用", d["fee"] if d["fee"] is not None else "未设置", "元/人"),
        ("是否允许候补", "是" if d["allow_wait"] else "否", "超出名额的进候补队列"),
        ("报名记录", len(d["records"]), "含重复和超截止的"),
        ("有效报名", len(d["cands"]), "去掉重复和超截止"),
        ("录取", len(d["accepted"]), f"其中候补补位 {len(d['promoted'])} 人"),
        ("候补", len(d["wait"]),
         "不允许候补，超出名额的标未录取" if not d["allow_wait"] else "补位后仍候补的人数"),
        ("取消", len(d["cancelled"]), "含录取后取消和候补中取消"),
        ("应收", d["receivable"] if d["receivable"] is not None else "—",
         f"{len(d['accepted'])} 人 × {num(d['fee'])} 元" if d["fee"] is not None else "没设费用"),
        ("实收", d["received"], f"已缴 {len(d['paid'])} 人"),
        ("未缴", d["arrears"] if d["arrears"] is not None else "—", f"未缴 {len(d['unpaid'])} 人"),
        ("收缴率", d["rate"] if d["rate"] is not None else "—", "实收 ÷ 应收"),
        ("需退费", d["refund"], f"{len(d['refund_recs'])} 人取消且已缴费"),
        ("异常", len(d["issues"]), "见异常清单"),
    ]
    for k, v, note in rows:
        ws.append([k, v, note])
    for i in range(3, ws.max_row + 1):
        key, val = ws.cell(i, 1).value, ws.cell(i, 2).value
        if key in ("应收", "实收", "未缴", "需退费") and isinstance(val, (int, float)):
            ws.cell(i, 2).number_format = "#,##0.00"
        elif key == "收缴率" and isinstance(val, (int, float)):
            ws.cell(i, 2).number_format = "0.0%"

    # 2 录取名单
    ws = wb.create_sheet("录取名单")
    heads = ["序号", "姓名", "单位", "联系方式", "报名时间", "报名序号", "来源", "缴费状态",
             "缴费金额", "备注"]
    _title(ws, f"录取名单（{len(d['accepted'])} 人）", len(heads))
    _head(ws, 2, heads, [6, 10, 16, 16, 16, 10, 10, 10, 12, 26])
    ws.freeze_panes = "A3"
    for i, r in enumerate(sorted(d["accepted"], key=lambda x: (x["rank"] or 0)), 1):
        ws.append([i, r["name"], r["unit"], r["contact"], dtstr(r["dt"]), r["rank"],
                   "候补补位" if r["promoted"] else "直接录取",
                   r["pay"] or "未填", r["paid_amt"] if r["pay"] == "已缴" else None,
                   r["note"]])
    _money_cells(ws, (9,))

    # 3 候补名单
    ws = wb.create_sheet("候补名单")
    heads = ["候补位次", "姓名", "单位", "联系方式", "报名时间", "报名序号", "缴费状态", "备注"]
    _title(ws, f"候补名单（{len(d['wait'])} 人，有人取消时按位次补位）", len(heads))
    _head(ws, 2, heads, [10, 10, 16, 16, 16, 10, 10, 26])
    ws.freeze_panes = "A3"
    for r in sorted(d["wait"], key=lambda x: (x["wait_no"] or 0)):
        ws.append([r["wait_no"], r["name"], r["unit"], r["contact"], dtstr(r["dt"]),
                   r["rank"], r["pay"] or "未填", r["note"]])

    # 4 缴费汇总
    ws = wb.create_sheet("缴费汇总")
    heads = ["项目", "人数", "金额", "说明"]
    _title(ws, "缴费汇总", len(heads))
    _head(ws, 2, heads, [22, 10, 16, 40])
    ws.freeze_panes = "A3"
    ws.append(["应收（录取）", len(d["accepted"]), d["receivable"],
               f"{num(d['fee'])} 元/人" if d["fee"] is not None else "没设费用"])
    ws.append(["已缴", len(d["paid"]), d["received"], "实收"])
    ws.append(["未缴", len(d["unpaid"]), d["arrears"], "应收 − 实收，含少缴部分"])
    ws.append(["需退费", len(d["refund_recs"]), d["refund"], "取消且已缴费"])
    for c in ws[ws.max_row]:
        c.font = Font(bold=False)
    ws.append(["收缴率", "", d["rate"], "实收 ÷ 应收（按金额）"])
    for i in range(3, ws.max_row + 1):
        key, val = ws.cell(i, 1).value, ws.cell(i, 3).value
        if key == "收缴率" and isinstance(val, (int, float)):
            ws.cell(i, 3).number_format = "0.0%"
        elif isinstance(val, (int, float)):
            ws.cell(i, 3).number_format = "#,##0.00"
    r = ws.max_row + 2
    ws.cell(r, 1, "未缴人数按「缴费状态不是已缴」数；金额按应收减实收，少缴的差额也计入。").font = Font(italic=True)

    # 5 全部明细
    ws = wb.create_sheet("全部明细")
    heads = ["行号", "姓名", "单位", "联系方式", "报名时间", "报名序号", "缴费状态", "缴费金额",
             "报名状态", "处理结果", "说明"]
    _title(ws, "全部报名明细（含重复、超截止、取消）", len(heads))
    _head(ws, 2, heads, [6, 10, 16, 16, 16, 10, 10, 12, 10, 12, 34])
    ws.freeze_panes = "A3"
    for r in d["records"]:
        tail = r["note"]
        if r["dup"]:
            tail = f"与第 {r['dup_row']} 行同一人；" + tail
        ws.append([r["row"], r["name"], r["unit"], r["contact"], dtstr(r["dt"]), r["rank"],
                   r["pay"] or "未填", r["amount"], r["status_raw"], r["final"], tail])
    _money_cells(ws, (8,))
    _paint(ws, 10, {"候补"}, "FFF2CC")
    _paint(ws, 10, {"超截止报名", "重复报名"}, "F2DCDB")
    _paint(ws, 10, {"已取消"}, "E7E6E6")

    # 6 异常清单
    ws = wb.create_sheet("异常清单")
    heads = ["序号", "级别", "类型", "对象", "说明", "怎么改"]
    _title(ws, f"异常清单（{len(d['issues'])} 条）", len(heads))
    _head(ws, 2, heads, [6, 8, 14, 18, 58, 46])
    ws.freeze_panes = "A3"
    for i, (lv, kind, rec, what, fix) in enumerate(d["issues"], 1):
        who = rec["name"] if rec else "全表"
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
    """手算场景：名额 100、费用 50；110 人按时有效报名，前 100 录取、后 10 候补；
    录取的 5 人取消，候补前 5 名补位；录取 100 人中 90 人已缴；另有 2 人超截止、1 人重复、
    1 人联系方式为空。返回 (报名行列表, 设置行列表)。"""
    names = demo_names(112)
    cancel_idx = {2, 16, 27, 43, 58}
    unpaid_idx = {0, 1, 4, 7, 10, 13, 19, 24, 32, 40}
    empty_contact = 8
    rows = []
    start = datetime(2026, 11, 10, 9, 0)
    for i in range(110):
        status = "已取消" if i in cancel_idx else "正常"
        paid = (i not in cancel_idx) and (i not in unpaid_idx)
        if i >= 100:
            paid = True
        rows.append([
            names[i],
            f"示范单位{chr(65 + i % 8)}",
            "" if i == empty_contact else f"1380000{i + 1:04d}",
            start + timedelta(minutes=9 * i),
            "已缴" if paid else "未缴",
            50 if paid else None,
            status,
            "临时有事取消" if i in cancel_idx else "",
        ])
    # 同一人（第 7 条）重复报名
    rows.append([names[6], rows[6][1], rows[6][2], datetime(2026, 11, 12, 10, 30),
                 "未缴", None, "正常", "同一人再提交了一次"])
    # 超截止报名
    rows.append([names[110], "示范单位A", "1380000111", datetime(2026, 11, 21, 9, 10),
                 "未缴", None, "正常", "报名截止后提交"])
    rows.append([names[111], "示范单位B", "1380000112", datetime(2026, 11, 21, 9, 40),
                 "未缴", None, "正常", "报名截止后提交"])
    settings = [("名额", 100), ("报名截止", date(2026, 11, 20)), ("费用", 50), ("是否允许候补", "是")]
    return rows, settings


# ---------- 主命令 ----------

def cmd_roster(a):
    sf, sheetname, cols, records = load_signups(a.signup, a.sheet)
    cfg, src = load_settings(a.settings, a.settings_sheet,
                             base_book=None if a.settings else open_book(a.signup, a.sheet)[1],
                             overrides={"quota": a.quota, "fee": a.fee,
                                        "deadline": a.deadline,
                                        "allow_wait": False if a.no_waitlist else None})
    d = build(records, cfg)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out = hk.new_path(out_dir / "活动报名管理.xlsx")
    write_book(out, d)

    print(f"读到：{sf.name}（工作表「{sheetname}」，{len(records)} 行）")
    print(f"设置：名额 {cfg['quota']}、报名截止 {dstr(cfg['deadline']) or '未设'}、"
          f"费用 {num(cfg['fee']) if cfg['fee'] is not None else '未设'} 元/人、"
          f"{'允许' if cfg['allow_wait'] else '不允许'}候补"
          + (f"（来自 {src}）" if src else ""))

    print("\n一、名额分配")
    print(f"  有效报名 {len(d['cands'])} 人（重复 {sum(1 for r in records if r['dup'])}、"
          f"超截止 {sum(1 for r in records if r['late'])} 不算）")
    print(f"  录取 {len(d['accepted'])} 人：直接录取 {len(d['accepted']) - len(d['promoted'])}、"
          f"候补补位 {len(d['promoted'])}")
    if cfg["allow_wait"]:
        print(f"  取消 {len(d['cancelled'])} 人，候补还剩 {len(d['wait'])} 人")
    else:
        print(f"  取消 {len(d['cancelled'])} 人，未录取 {len(d['unplaced'])} 人（不开放候补）")

    print("\n二、缴费")
    if d["fee"] is None:
        print(f"  没设费用：只统计缴费状态，已缴 {len(d['paid'])} 人、未缴 {len(d['unpaid'])} 人")
    else:
        print(f"  应收 {money(d['receivable'])}（{len(d['accepted'])} 人 × {num(d['fee'])}）")
        print(f"  实收 {money(d['received'])}（已缴 {len(d['paid'])} 人）")
        print(f"  未缴 {money(d['arrears'])}（未缴 {len(d['unpaid'])} 人），"
              f"收缴率 {d['rate']:.1%}" if d["rate"] is not None else "")
        if d["refund_recs"]:
            print(f"  取消且已缴费 {len(d['refund_recs'])} 人，需退费 {money(d['refund'])}")

    if d["issues"]:
        print("\n三、异常")
        for lv, kind, rec, what, fix in d["issues"][:10]:
            print(f"  {lv} {kind}：{what}")
        if len(d["issues"]) > 10:
            print(f"  …… 还有 {len(d['issues']) - 10} 条，见「异常清单」")

    print(f"\n已生成：{out}")
    print("    6 张表：活动概况、录取名单、候补名单、缴费汇总、全部明细、异常清单")
    return 0


# ---------- 示例 ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_dir.mkdir(parents=True, exist_ok=True)
    sfile = hk.new_path(out_dir / "报名记录.xlsx")
    cfile = hk.new_path(out_dir / "活动设置.xlsx")
    rows, settings = demo_dataset()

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
                if isinstance(v, datetime):
                    c.number_format = "yyyy-mm-dd hh:mm"
                elif isinstance(v, date):
                    c.number_format = "yyyy-mm-dd"
                elif isinstance(v, (int, float)):
                    c.number_format = "#,##0.00"
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = "A3"

    wb = Workbook()
    ws = wb.active
    ws.title = "报名记录"
    fill(ws, "示例报名记录（姓名用化名，时间只用来排序）",
         ["姓名", "单位", "联系方式", "报名时间", "缴费状态", "缴费金额", "状态", "备注"],
         rows, [10, 14, 16, 18, 10, 10, 10, 26])
    wb.save(str(sfile))

    wb = Workbook()
    ws = wb.active
    ws.title = "活动设置"
    fill(ws, "活动设置（改这里就能换名额、截止、费用）", ["设置项", "值"], settings, [18, 22])
    wb.save(str(cfile))

    print(f"已存：{sfile}（{len(rows)} 行报名，含 1 条重复、2 条超截止）、{cfile}")
    print("这份示例的手算是：")
    print("  · 110 人按时有效报名 → 前 100 录取、后 10 候补")
    print("  · 录取的 5 人取消 → 候补第 1–5 名自动补位，候补还剩 5 人")
    print("  · 费用 50 元/人，录取 100 人中 90 人已缴 → 应收 5,000、实收 4,500、未缴 10 人 500 元")
    print("  · 报名截止后提交的 2 人 → 标「超截止报名」，不占名额")
    print("  · 同一人重复报名 2 次 → 只算第一次，第二次标「重复报名」")
    print("  · 1 人联系方式为空 → 标异常，但不影响录取")
    print("\n接着跑：roster 报名记录.xlsx 活动设置.xlsx")
    return 0


# ---------- 自检 ----------

def _mk(rows, settings):
    records = []
    for i, (name, unit, contact, when, pay, amt, status, note) in enumerate(rows):
        records.append({"row": i + 1, "name": name, "unit": unit, "contact": contact,
                        "dt": when if isinstance(when, datetime) else parse_dt(when),
                        "dt_raw": str(when), "pay_raw": pay, "amount": amt,
                        "status_raw": status, "note": note})
    cfg = {"quota": settings["quota"], "deadline": settings["deadline"],
           "fee": settings["fee"], "allow_wait": settings["allow_wait"]}
    return build(records, cfg)


def selftest():
    checks = []

    def ok(cond, label):
        checks.append((bool(cond), label))

    rows, settings = demo_dataset()
    cfg_raw = {"quota": 100, "deadline": date(2026, 11, 20), "fee": 50.0, "allow_wait": True}
    d = _mk(rows, cfg_raw)
    ok(len(d["cands"]) == 110, "有效报名 110 人（重复 1、超截止 2 不算）")
    ok(len(d["accepted"]) == 100, "录取 100 人")
    ok(len(d["promoted"]) == 5, "5 人取消后候补前 5 名补位")
    ok(len(d["wait"]) == 5, "补位后候补还剩 5 人")
    ok(len(d["cancelled_init"]) == 5, "录取后取消 5 人")
    ok(sum(1 for r in d["records"] if r["dup"]) == 1, "重复报名 1 条，只算第一次")
    ok(sum(1 for r in d["records"] if r["late"]) == 2, "超截止报名 2 条，不占名额")
    ok(d["receivable"] == 5000, "应收 5,000 元（100 × 50）")
    ok(d["received"] == 4500, "实收 4,500 元（90 人已缴）")
    ok(len(d["paid"]) == 90 and len(d["unpaid"]) == 10, "已缴 90 人、未缴 10 人")
    ok(d["arrears"] == 500, "未缴 500 元（10 × 50）")
    ok(abs(d["rate"] - 0.9) < 1e-9, "收缴率 90%")
    ok(d["refund"] == 0, "取消的 5 人都没缴费，不用退费")
    empty = [r for r in d["records"] if not r["contact"]]
    ok(len(empty) == 1 and empty[0]["final"] in ("录取", "候补转正"),
       "联系方式为空 1 人：标异常但照常录取")
    ok(any(k == "联系方式为空" for _, k, *_ in d["issues"]), "联系方式为空进异常清单")
    ok(any(k == "重复报名" for _, k, *_ in d["issues"]), "重复报名进异常清单")
    ok(any(k == "超截止报名" for _, k, *_ in d["issues"]), "超截止报名进异常清单")

    # 补位后缴费跟着算：把候补第 1 名改成未缴，实收应当少 50
    rows2 = [list(r) for r in rows]
    idx = next(i for i, r in enumerate(rows2) if r[0] == rows2[100][0])
    rows2[idx][4], rows2[idx][5] = "未缴", None
    d2 = _mk(rows2, cfg_raw)
    ok(len(d2["accepted"]) == 100 and d2["received"] == 4450 and d2["unpaid"] and len(d2["unpaid"]) == 11,
       "候补补位的人未缴 → 实收 4,450、未缴 11 人")

    # 不允许候补：取消不退名额，录取 95
    d3 = _mk(rows, {"quota": 100, "deadline": date(2026, 11, 20), "fee": 50.0, "allow_wait": False})
    ok(len(d3["accepted"]) == 95 and not d3["promoted"], "不允许候补时，5 人取消后只剩 95 人")
    ok(any(k == "未录取" for _, k, *_ in d3["issues"]), "不允许候补时多出的人标未录取")

    # 超截止判定按日期：截止当天 23:59 仍算按时
    d4 = _mk([("测试甲", "单位", "13900000001", datetime(2026, 11, 20, 23, 59), "已缴", 50, "正常", ""),
              ("测试乙", "单位", "13900000002", datetime(2026, 11, 21, 0, 1), "未缴", None, "正常", "")],
             {"quota": 5, "deadline": date(2026, 11, 20), "fee": 50.0, "allow_wait": True})
    ok(not d4["records"][0]["late"] and d4["records"][1]["late"],
       "截止当天 24:00 前算按时，第二天才算超截止")

    # 金额不符
    d5 = _mk([("测试丙", "单位", "13900000003", datetime(2026, 11, 15, 9, 0), "已缴", 30, "正常", "")],
             {"quota": 5, "deadline": None, "fee": 50.0, "allow_wait": True})
    ok(d5["received"] == 30 and d5["arrears"] == 20, "实收 30 → 少缴 20")
    ok(any(k == "金额不符" for _, k, *_ in d5["issues"]), "缴费 30 元（应收 50）标金额不符")

    # 名额 0 和空联系方式仍录取
    d6 = _mk([("测试丁", "", "", datetime(2026, 11, 15, 9, 0), "", None, "", "")],
             {"quota": 0, "deadline": None, "fee": None, "allow_wait": True})
    ok(len(d6["accepted"]) == 0 and d6["records"][0]["final"] == "候补", "名额 0 → 全部候补")

    # 重复判定按姓名 + 联系方式（同名不同人）
    d7 = _mk([("测试戊", "甲单位", "13900000004", datetime(2026, 11, 15, 9, 0), "已缴", 50, "", ""),
              ("测试戊", "乙单位", "13900000005", datetime(2026, 11, 15, 9, 5), "已缴", 50, "", "")],
             {"quota": 5, "deadline": None, "fee": 50.0, "allow_wait": True})
    ok(len(d7["cands"]) == 2, "同名不同手机号算两个人")

    # 四舍五入到分
    d8 = _mk([("测试己", "", "13900000006", datetime(2026, 11, 15, 9, 0), "已缴", 33.335, "", "")],
             {"quota": 5, "deadline": None, "fee": 33.335, "allow_wait": True})
    ok(d8["received"] == 33.34 and q(0.005) == 0.01 and q(-0.005) == -0.01,
       "金额四舍五入到分：33.335 → 33.34，0.005 → 0.01")
    return checks


def cmd_check(a):
    print("活动报名管理自检")
    print("=" * 46)
    print("一、内置算例（手算核对）")
    checks = selftest()
    for okv, label in checks:
        print(f"  {'✔' if okv else '✘'} {label}")
    good = sum(1 for okv, _ in checks if okv)
    print(f"  {good}/{len(checks)} 项通过")
    if a.signup:
        sf, sheetname, cols, records = load_signups(a.signup, a.sheet)
        cfg, src = load_settings(a.settings, a.settings_sheet,
                                 base_book=None if a.settings else open_book(a.signup, a.sheet)[1],
                                 overrides={"quota": a.quota, "fee": a.fee,
                                            "deadline": a.deadline,
                                            "allow_wait": False if a.no_waitlist else None})
        d = build(records, cfg)
        print(f"\n二、试算：{sf.name}（{len(records)} 行）")
        print(f"  录取 {len(d['accepted'])}、候补 {len(d['wait'])}、取消 {len(d['cancelled'])}，"
              f"实收 {money(d['received'])}、未缴 {money(d['arrears'])}，异常 {len(d['issues'])} 条")
        print("  ✔ 数据能读、能算；要正式出表跑 roster。")
    else:
        print("\n没给报名文件：只跑了内置算例。要试算自己的数据：check 报名记录.xlsx 活动设置.xlsx")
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
    p = argparse.ArgumentParser(prog="es.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("roster", help="分配名额、排候补、算缴费，出 活动报名管理.xlsx（6 张表）")
    c.add_argument("signup", help="报名记录（xlsx/csv）：姓名、单位、联系方式、报名时间、缴费状态、缴费金额、状态")
    c.add_argument("settings", nargs="?", help="活动设置（xlsx）：名额、报名截止、费用、是否允许候补")
    c.add_argument("--sheet", help="报名记录在第几张表")
    c.add_argument("--settings-sheet", help="活动设置在第几张表")
    c.add_argument("--quota", type=int, help="名额（覆盖设置表）")
    c.add_argument("--fee", type=float, help="每人费用（覆盖设置表）")
    c.add_argument("--deadline", help="报名截止日期 2026-11-20（覆盖设置表）")
    c.add_argument("--no-waitlist", action="store_true", help="不允许候补（覆盖设置表）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造示例：报名记录.xlsx（113 行）+ 活动设置.xlsx")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="自检：内置手算断言 + 可选试算自己的数据")
    c.add_argument("signup", nargs="?", help="报名记录（可选）")
    c.add_argument("settings", nargs="?", help="活动设置（可选）")
    c.add_argument("--sheet", help="报名记录在第几张表")
    c.add_argument("--settings-sheet", help="活动设置在第几张表")
    c.add_argument("--quota", type=int, help="名额（可选）")
    c.add_argument("--fee", type=float, help="每人费用（可选）")
    c.add_argument("--deadline", help="报名截止日期（可选）")
    c.add_argument("--no-waitlist", action="store_true", help="不允许候补")

    return hk.run(p, {"roster": cmd_roster, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
