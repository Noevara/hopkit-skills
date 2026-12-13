"""建筑施工财税自查：读项目台账（项目、所在地、计税方式、合同额、结算额、已开票、预收款、
分包额、分包发票额、农民工工资应付与实发、进项发票额、月份、已预缴），
算预缴增值税（一般计税 9% 换算、预征率 2%；简易计税 3% 换算、预征率 3%，都可配）、
应预缴与已预缴差额、分包占比、工资专户发放比例、进项与分包差额，
查分包超合同、分包发票缺失或超分包额、预收款未预缴、工资发放不足、合同额结算额为负、
所在地为空、计税方式认不出。
出预缴核对表、风险清单、汇总三份 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("建筑施工自查只按项目台账里的数字算：预缴 = (预收款 − 分包款) ÷ (1 + 换算税率) × 预征率，"
            "不含附加税费、企业所得税和个税；实际预缴以项目所在地主管税务机关口径为准。")

# 计税方式 → 换算税率、默认预征率
CONV = {"general": Decimal("0.09"), "simple": Decimal("0.03")}
PRE = {"general": Decimal("0.02"), "simple": Decimal("0.03")}
METHOD_NAME = {"general": "一般计税", "simple": "简易计税"}
WAGE_RATIO = Decimal("100")     # 工资专户发放比例下限，%

# ---------- 表头 ----------

PRJ_ALIASES = {
    "project": ("项目", "项目名称", "工程名称", "项目名", "工程", "标段", "项目编号", "工程编号"),
    "site": ("所在地", "项目所在地", "施工地", "项目地址", "所在地区", "地区", "城市", "施工地点",
             "工程所在地", "属地"),
    "method": ("计税方式", "计税方法", "计税类型", "征收方式", "计税", "一般计税还是简易计税",
               "计税模式", "增值税计税方式"),
    "contract": ("合同额", "合同金额", "合同价", "合同总价", "合同额（元）", "总包合同额", "签约金额"),
    "settle": ("结算额", "结算金额", "已结算", "已结算金额", "结算", "验工计价", "已完工程结算"),
    "invoiced": ("已开票", "已开票金额", "开票金额", "已开发票", "开票额", "已开票额"),
    "prepay": ("预收款", "预收账款", "预收金额", "预收款金额", "已收工程款", "收款金额", "预收工程款"),
    "sub": ("分包额", "分包金额", "分包款", "已分包", "分包合同额", "专业分包", "劳务分包"),
    "sub_inv": ("分包发票额", "分包发票", "分包发票金额", "已取得分包发票", "分包进项发票",
                "分包发票（元）"),
    "wage_due": ("农民工工资应付", "工资应付", "应付工资", "农民工工资应发", "应发工资",
                 "农民工工资总额", "工资总额"),
    "wage_paid": ("农民工工资实发", "工资实发", "实发工资", "农民工工资已发", "已发工资",
                  "工资实际发放", "专户实发"),
    "input_inv": ("进项发票额", "进项发票", "进项发票金额", "进项税额发票", "取得进项发票",
                  "进项金额", "进项"),
    "month": ("月份", "所属月份", "所属期", "期间", "月度", "账期", "申报月份"),
    "paid": ("已预缴", "已预缴税额", "已预缴增值税", "预缴税额", "已预缴金额", "已缴税额",
             "已预缴税款"),
}
PRJ_ORDER = ["project", "site", "method", "contract", "settle", "invoiced", "prepay", "sub",
             "sub_inv", "wage_due", "wage_paid", "input_inv", "month", "paid"]
PRJ_NAME = {"project": "项目", "site": "所在地", "method": "计税方式", "contract": "合同额",
            "settle": "结算额", "invoiced": "已开票", "prepay": "预收款", "sub": "分包额",
            "sub_inv": "分包发票额", "wage_due": "农民工工资应付", "wage_paid": "农民工工资实发",
            "input_inv": "进项发票额", "month": "月份", "paid": "已预缴"}
MONEY_ROLES = ["contract", "settle", "invoiced", "prepay", "sub", "sub_inv",
               "wage_due", "wage_paid", "input_inv", "paid"]

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})(?:\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?)?"
    r"|(?<!\d)(?P<y6>\d{4})(?P<m6>\d{2})(?!\d)"
)
NUM_RE = re.compile(r"^(?P<sign>[+-]?)(?P<num>\d+(?:\.\d+)?|\d*\.\d+)(?P<wan>万)?$")
EXCEL_EPOCH = date(1899, 12, 30)


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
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


def score_prj(cols):
    if "project" not in cols:
        return -1
    need = [c for c in ("prepay", "sub", "contract", "method") if c in cols]
    if len(need) < 2:
        return -1
    return len(cols) + 2 * len(need) + (2 if "paid" in cols else 0)


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, PRJ_ALIASES, PRJ_ORDER)
        sc = score_prj(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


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


# ---------- 数字、月份、计税方式 ----------

def parse_money(v):
    """金额：金额、带千分位、带元/¥、带万都认；括号表示负数。认不出返回 (None, True)。"""
    if v is None or isinstance(v, bool):
        return None, False
    if isinstance(v, (int, float)):
        return Decimal(str(v)), False
    s = str(v).strip().replace("，", ",").replace("￥", "").replace("¥", "") \
        .replace("元", "").replace(",", "").replace(" ", "").replace("　", "")
    if not s:
        return None, False
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg, s = True, s[1:-1]
    m = NUM_RE.match(s)
    if not m:
        return None, True
    x = Decimal(m.group("num"))
    if m.group("wan"):
        x *= 10000
    if neg or m.group("sign") == "-":
        x = -x
    return x, False


def parse_month(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return f"{v.year:04d}-{v.month:02d}"
    if isinstance(v, date):
        return f"{v.year:04d}-{v.month:02d}"
    if isinstance(v, (int, float)):
        x = int(v)
        if 200001 <= x <= 210012 and 1 <= x % 100 <= 12:
            return f"{x // 100:04d}-{x % 100:02d}"
        if 20000 <= x <= 80000:
            d = EXCEL_EPOCH + timedelta(days=x)
            return f"{d.year:04d}-{d.month:02d}"
        return None
    s = str(v).strip()
    m = DATE_RE.search(s)
    if not m:
        return None
    try:
        if m.group("y4"):
            y, mo = int(m.group("y4")), int(m.group("m4"))
        else:
            y, mo = int(m.group("y6")), int(m.group("m6"))
        if not (1 <= mo <= 12):
            return None
        return f"{y:04d}-{mo:02d}"
    except (TypeError, ValueError):
        return None


def parse_method(v):
    t = norm(v)
    if not t:
        return None
    if "简易" in t or "征收率" in t or "清包工" in t:
        return "simple"
    if "一般" in t or "general" in t or "一般计征" in t:
        return "general"
    return None


def method_label(v):
    t = norm(v)
    return t or "（空）"


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def pct(x, nd=2):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def ratio(a, b):
    if a is None or b is None or b == 0:
        return None
    return a / b


# ---------- 读表 ----------

def parse_projects(rows, hrow, cols):
    out = []
    for i, r in enumerate(rows[hrow + 1:], hrow + 2):     # Excel 行号
        if not any(str(c).strip() for c in r if c is not None):
            continue

        def g(role):
            j = cols.get(role)
            return r[j] if j is not None and j < len(r) else None

        e = {"row": i, "raw": {}}
        e["project"] = str(g("project") or "").strip() or "（未命名项目）"
        e["site"] = str(g("site") or "").strip()
        e["method_raw"] = str(g("method") or "").strip()
        e["method"] = parse_method(g("method"))
        e["month"] = parse_month(g("month"))
        e["bad"] = []
        for role in MONEY_ROLES:
            x, bad = parse_money(g(role))
            e[role] = x
            if bad:
                e["bad"].append((role, str(g(role)).strip()))
        out.append(e)
    return out


# ---------- 算账与检查 ----------

def analyze(items, params):
    forced = params.get("method", "auto")
    rate = params.get("rate")
    prepaid = params.get("prepaid") or Decimal("0")
    wage_ratio = params.get("wage_ratio")
    if wage_ratio is None:
        wage_ratio = WAGE_RATIO

    problems = []

    def add(lv, row, who, what, fix):
        problems.append({"lv": lv, "row": row, "who": who, "what": what, "fix": fix})

    rows = []
    for e in items:
        who = e["project"]
        for role, raw in e["bad"]:
            add("✘", e["row"], who,
                f"{PRJ_NAME[role]}「{raw}」不是数字，这一行没法算",
                "删掉单位、空格和多余字符，只写数字；没有就留空")
        m = forced if forced in ("general", "simple") else e["method"]     # type: ignore[assignment]
        conv = CONV.get(m)
        ptr = rate if rate is not None else PRE.get(m)
        base = (e["prepay"] or Decimal("0")) - (e["sub"] or Decimal("0"))
        due = None
        taxable = None
        if m is not None and base > 0:
            taxable = base / (1 + conv)
            due = q(taxable * ptr)
        elif m is not None:
            due = Decimal("0.00")
            taxable = Decimal("0.00")
        paid = e["paid"] if e["paid"] is not None else prepaid
        gap = (due - paid) if due is not None else None

        e["m"] = m
        e["conv"] = conv
        e["ptr"] = ptr if m is not None else None
        e["base"] = base if base > 0 else Decimal("0.00")
        e["taxable"] = taxable
        e["due"] = due
        e["paid"] = paid
        e["gap"] = gap
        e["sub_ratio"] = ratio(e["sub"], e["contract"])
        e["wage_ratio"] = ratio(e["wage_paid"], e["wage_due"])
        e["input_gap"] = ((e["input_inv"] or Decimal("0")) - (e["sub"] or Decimal("0"))
                          if e["input_inv"] is not None or e["sub"] is not None else None)
        e["sub_inv_gap"] = ((e["sub_inv"] or Decimal("0")) - (e["sub"] or Decimal("0"))
                            if e["sub"] is not None else None)
        if m is None:
            e["status"] = "计税方式认不出"
        elif due is None:
            e["status"] = "算不出"
        elif paid <= 0 and due > 0:
            e["status"] = "未预缴"
        elif gap > Decimal("0.01"):
            e["status"] = "预缴不足"
        elif gap < Decimal("-0.01"):
            e["status"] = "多缴"
        elif due == 0:
            e["status"] = "不用预缴"
        else:
            e["status"] = "足额"
        rows.append(e)

        # ---- 检查 ----
        if not e["site"]:
            add("⚠", e["row"], who, "所在地为空", "填项目所在城市/区县，预缴对应项目所在地主管税务机关")
        if forced == "auto" and e["method_raw"] == "":
            add("✘", e["row"], who, "计税方式为空", "填「一般计税」或「简易计税」")
        elif forced == "auto" and e["method"] is None:
            add("✘", e["row"], who, f"计税方式「{e['method_raw']}」认不出",
                "只能填一般计税或简易计税；核定征收、差额征税等要单独处理")
        if e["contract"] is not None and e["contract"] < 0:
            add("✘", e["row"], who, f"合同额为负（{money(e['contract'])}）", "合同额写正数；红字冲回请在备注说明，别用负数")
        if e["settle"] is not None and e["settle"] < 0:
            add("✘", e["row"], who, f"结算额为负（{money(e['settle'])}）", "结算额写正数；冲减请在备注说明")
        for role in MONEY_ROLES:
            if role in ("contract", "settle"):
                continue
            v = e[role]
            if v is not None and v < 0:
                add("✘", e["row"], who, f"{PRJ_NAME[role]}为负（{money(v)}）", "金额一律写正数；冲回请在备注说明")

        sub = e["sub"] or Decimal("0")
        sub_inv = e["sub_inv"] or Decimal("0")
        contract = e["contract"] or Decimal("0")
        if sub > 0 and contract > 0 and sub > contract:
            add("✘", e["row"], who,
                f"分包超合同：分包 {money(sub)} > 合同 {money(contract)}",
                "核对分包合同是否漏签、是否把劳务和材料重复计入；超合同部分不能全额扣除")
        if sub > 0 and sub_inv <= 0:
            add("✘", e["row"], who, f"分包发票缺失：分包 {money(sub)}，分包发票 0",
                "向分包方索取增值税发票；没有发票的，分包款不能在预缴时扣除")
        elif sub > 0 and sub_inv + Decimal("0.01") < sub:
            add("⚠", e["row"], who,
                f"分包发票不足：少 {money(sub - sub_inv)}（分包发票 {money(sub_inv)} / 分包 {money(sub)}）",
                "差额部分不能扣除，未开票的催分包方补开")
        elif sub > 0 and sub_inv > sub + Decimal("0.01"):
            add("⚠", e["row"], who,
                f"分包发票超分包额：多 {money(sub_inv - sub)}",
                "核对是否把材料发票、其他项目发票算进来了；只能扣除与分包款对应的部分")

        if due is not None and due > 0 and paid <= 0:
            add("✘", e["row"], who,
                f"预收款未预缴：应预缴 {money(due)}，已预缴 0",
                "收到预收款当月按项目所在地预缴，跨月申报会有滞纳金")
        elif due is not None and gap > Decimal("0.01"):
            add("⚠", e["row"], who,
                f"预缴不足：应预缴 {money(due)}，已预缴 {money(paid)}，差 {money(gap)}",
                "补缴差额，并核对是不是按含税价直接乘了预征率（要先除以 1+税率）")

        if e["wage_due"] and e["wage_due"] > 0:
            wr = e["wage_ratio"]
            if e["wage_paid"] is not None and wr < wage_ratio / 100:
                add("⚠", e["row"], who,
                    f"农民工工资发放不足：实发 {money(e['wage_paid'])} / 应付 {money(e['wage_due'])} = "
                    f"{pct(wr)}，低于 {wage_ratio:.0f}%",
                    "农民工工资要通过专用账户按月足额发放；差额查明是没发还是没登记")
            if e["wage_paid"] is not None and e["wage_paid"] > e["wage_due"]:
                add("⚠", e["row"], who,
                    f"农民工工资实发超应付：多 {money(e['wage_paid'] - e['wage_due'])}",
                    "核对是否把上月补发、奖金或社保代扣算错")
        elif e["wage_paid"] and e["wage_paid"] > 0:
            add("⚠", e["row"], who, "有农民工工资实发，但应付为空", "补上应付工资，否则发放比例算不出来")

        if e["input_inv"] is not None and sub > 0 and e["input_inv"] + Decimal("0.01") < sub:
            add("·", e["row"], who,
                f"进项发票额低于分包额：进项 {money(e['input_inv'])} / 分包 {money(sub)}",
                "一般计税下进项不足会多缴税，核对材料、机械、分包发票是否都已取得")
        if not e["month"]:
            add("·", e["row"], who, "月份为空", "填所属月份（如 2026-11），按月汇总要用")
        if base < 0:
            add("·", e["row"], who,
                f"预收款小于分包额（{money(e['prepay'] or 0)} < {money(sub)}），本月不用预缴",
                "核对预收款和分包款是否记在同一期；分包发票不要提前抵扣")
        if contract == 0:
            add("·", e["row"], who, "合同额为 0 或为空，分包占比算不出来", "补上合同额")

    tot = {k: sum((r[k] or Decimal("0")) for r in rows) for k in MONEY_ROLES}
    due_total = sum((r["due"] or Decimal("0")) for r in rows)
    paid_total = sum((r["paid"] or Decimal("0")) for r in rows)
    gap_total = due_total - paid_total

    by_site, by_method, by_month = {}, {}, {}
    for r in rows:
        for bucket, key in ((by_site, r["site"] or "（未填）"),
                            (by_method, METHOD_NAME.get(r["m"], "认不出")),
                            (by_month, r["month"] or "（未填）")):
            b = bucket.setdefault(key, {"n": 0, "contract": Decimal("0"), "prepay": Decimal("0"),
                                        "sub": Decimal("0"), "due": Decimal("0"),
                                        "paid": Decimal("0"), "gap": Decimal("0")})
            b["n"] += 1
            b["contract"] += r["contract"] or Decimal("0")
            b["prepay"] += r["prepay"] or Decimal("0")
            b["sub"] += r["sub"] or Decimal("0")
            b["due"] += r["due"] or Decimal("0")
            b["paid"] += r["paid"] or Decimal("0")
            b["gap"] += (r["gap"] or Decimal("0")) if r["due"] is not None else Decimal("0")

    return {
        "rows": rows,
        "problems": problems,
        "n": len(rows),
        "tot": tot,
        "due_total": due_total,
        "paid_total": paid_total,
        "gap_total": gap_total,
        "n_short": sum(1 for r in rows if r["due"] is not None and r["gap"] > Decimal("0.01")),
        "n_unpaid": sum(1 for r in rows if r["due"] is not None and r["due"] > 0 and r["paid"] <= 0),
        "n_over": sum(1 for r in rows if (r["sub"] or 0) > 0 and (r["contract"] or 0) > 0
                      and r["sub"] > r["contract"]),
        "n_noinv": sum(1 for r in rows if (r["sub"] or 0) > 0 and (r["sub_inv"] or 0) <= 0),
        "n_wage": sum(1 for r in rows if r["wage_due"] and r["wage_due"] > 0
                      and r["wage_paid"] is not None and r["wage_ratio"] < wage_ratio / 100),
        "n_bad_method": sum(1 for r in rows if r["m"] is None),
        "sub_ratio": ratio(tot["sub"], tot["contract"]),
        "wage_ratio": ratio(tot["wage_paid"], tot["wage_due"]),
        "input_gap": tot["input_inv"] - tot["sub"],
        "by_site": by_site,
        "by_method": by_method,
        "by_month": by_month,
        "params": {"method": forced, "rate": rate, "prepaid": prepaid, "wage_ratio": wage_ratio},
    }


# ---------- 输出 ----------

def _style():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    return {
        "head": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "grey": PatternFill("solid", fgColor="F2F2F2"),
        "box": Border(left=Side(style="thin", color="B0B0B0"), right=Side(style="thin", color="B0B0B0"),
                      top=Side(style="thin", color="B0B0B0"), bottom=Side(style="thin", color="B0B0B0")),
        "center": Alignment(horizontal="center", vertical="center"),
        "font": Font,
    }


def _head(ws, row, head, st):
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = st["font"](bold=True)
        c.fill = st["head"]
        c.alignment = st["center"]
        c.border = st["box"]


def _widths(ws, ws_w):
    from openpyxl.utils import get_column_letter
    for j, w in enumerate(ws_w, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def build_due(out, res, meta):
    from openpyxl import Workbook
    st = _style()
    wb = Workbook()
    ws = wb.active
    ws.title = "预缴核对"
    ws["A1"] = f"预缴增值税核对表（{res['n']} 个项目，应预缴合计 {money(res['due_total'])}）"
    ws["A1"].font = st["font"](bold=True, size=12)
    ws["A2"] = meta["note"]
    head = ["序号", "项目", "所在地", "月份", "计税方式", "换算税率", "预征率", "合同额", "结算额",
            "预收款", "分包额", "扣除后金额", "计税额（不含税）", "应预缴", "已预缴", "差额", "状态", "备注"]
    _head(ws, 3, head, st)
    row_notes = {}
    for p in res["problems"]:
        row_notes.setdefault(p["row"], []).append(p["what"])
    r = 4
    for i, e in enumerate(res["rows"], 1):
        ws.append([i, e["project"], e["site"], e["month"] or "",
                   METHOD_NAME.get(e["m"], method_label(e["method_raw"])),
                   pct(e["conv"]) if e["conv"] is not None else "",
                   pct(e["ptr"]) if e["ptr"] is not None else "",
                   float(e["contract"]) if e["contract"] is not None else None,
                   float(e["settle"]) if e["settle"] is not None else None,
                   float(e["prepay"]) if e["prepay"] is not None else None,
                   float(e["sub"]) if e["sub"] is not None else None,
                   float(e["base"]),
                   float(e["taxable"]) if e["taxable"] is not None else None,
                   float(e["due"]) if e["due"] is not None else None,
                   float(e["paid"]),
                   float(e["gap"]) if e["gap"] is not None else None,
                   e["status"], "；".join(row_notes.get(e["row"], []))])
        for j in range(8, 17):
            ws.cell(r, j).number_format = "#,##0.00"
        fill = None
        if e["status"] in ("未预缴", "预缴不足"):
            fill = st["red"]
        elif e["status"] == "多缴":
            fill = st["yellow"]
        elif e["status"] == "足额":
            fill = st["green"]
        if fill:
            ws.cell(r, 17).fill = fill
        r += 1
    ws.append(["", "合计", "", "", "", "", "", float(res["tot"]["contract"]), float(res["tot"]["settle"]),
               float(res["tot"]["prepay"]), float(res["tot"]["sub"]), "", "",
               float(res["due_total"]), float(res["paid_total"]), float(res["gap_total"]), "", ""])
    for j in range(8, 17):
        ws.cell(r, j).number_format = "#,##0.00"
    for j in range(1, len(head) + 1):
        ws.cell(r, j).font = st["font"](bold=True)
        ws.cell(r, j).fill = st["grey"]
    ws.freeze_panes = "C4"
    _widths(ws, [6, 20, 10, 9, 10, 9, 8, 14, 14, 14, 14, 14, 15, 13, 13, 12, 12, 30])

    ws2 = wb.create_sheet("口径说明")
    ws2["A1"] = "每个数怎么来的"
    ws2["A1"].font = st["font"](bold=True, size=12)
    lines = [
        "扣除后金额 = 预收款 − 分包额（含税，小于 0 按 0）。",
        "计税额（不含税）= 扣除后金额 ÷ (1 + 换算税率)：一般计税 9%，简易计税 3%。",
        "应预缴 = 计税额 × 预征率：一般计税 2%，简易计税 3%；--rate 可以改成项目所在地执行的预征率。",
        "已预缴：表里有「已预缴」列就用表里的；没有就用 --prepaid 给的值（每个项目都按这个数算）。",
        "差额 = 应预缴 − 已预缴：大于 0 是没缴够，小于 0 是多缴。",
        "分包占比 = 分包额 ÷ 合同额；工资发放比例 = 农民工工资实发 ÷ 应付。",
        "进项与分包差额 = 进项发票额 − 分包额，负数说明进项不足以覆盖分包款。",
        "本表只算增值税预缴，不含城建税及附加、企业所得税、个人所得税；预征率、计税方式以项目所在地主管税务机关口径为准。",
        "不是审计意见，也不是税务意见：申报前请与主管税务机关或税务顾问核对。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 96
    wb.save(str(out))


def build_risk(out, res, meta):
    from openpyxl import Workbook
    st = _style()
    wb = Workbook()
    ws = wb.active
    ws.title = "风险清单"
    ws["A1"] = "风险清单（✘ 必须改、⚠ 留意、· 看一眼）"
    ws["A1"].font = st["font"](bold=True, size=12)
    ws["A2"] = meta["note"]
    head = ["序号", "级别", "行号", "项目", "问题", "怎么改"]
    _head(ws, 3, head, st)
    r = 4
    for i, p in enumerate(res["problems"], 1):
        ws.append([i, p["lv"], p["row"], p["who"], p["what"], p["fix"]])
        ws.cell(r, 2).fill = st["red"] if p["lv"] == "✘" else (st["yellow"] if p["lv"] == "⚠" else st["grey"])
        r += 1
    if not res["problems"]:
        ws.append(["", "", "", "", "没发现问题", ""])
    _widths(ws, [6, 7, 8, 20, 62, 56])
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("统计")
    ws2["A1"] = "按级别统计"
    ws2["A1"].font = st["font"](bold=True, size=12)
    _head(ws2, 3, ["级别", "条数", "说明"], st)
    stat = [("✘", sum(1 for p in res["problems"] if p["lv"] == "✘"), "必须改，错在这里"),
            ("⚠", sum(1 for p in res["problems"] if p["lv"] == "⚠"), "留意，可能要补资料或补缴"),
            ("·", sum(1 for p in res["problems"] if p["lv"] == "·"), "看一眼，填全更好算")]
    for i, (lv, n, t) in enumerate(stat, 4):
        ws2.append([lv, n, t])
        ws2.cell(i, 1).fill = st["red"] if lv == "✘" else (st["yellow"] if lv == "⚠" else st["grey"])
    ws2.append(["合计", len(res["problems"]), ""])
    ws2.cell(7, 1).font = st["font"](bold=True)
    _widths(ws2, [8, 8, 40])
    wb.save(str(out))


def build_summary(out, res, meta):
    from openpyxl import Workbook
    st = _style()
    wb = Workbook()
    ws = wb.active
    ws.title = "总览"
    ws["A1"] = "建筑施工财税自查总览"
    ws["A1"].font = st["font"](bold=True, size=12)
    ws["A2"] = meta["note"]
    _head(ws, 3, ["项目", "数值", "说明"], st)
    t = res["tot"]
    lines = [
        ("项目数", res["n"], "台账里的行数"),
        ("合同额合计", money(t["contract"]), "所有项目合同额相加"),
        ("结算额合计", money(t["settle"]), "已验工计价/结算金额"),
        ("已开票合计", money(t["invoiced"]), "已开具发票金额"),
        ("预收款合计", money(t["prepay"]), "收到预收款，是预缴的计税基础"),
        ("分包额合计", money(t["sub"]), "支付的分包款（含税）"),
        ("分包发票额合计", money(t["sub_inv"]), "已取得的分包发票"),
        ("进项发票额合计", money(t["input_inv"]), "项目取得的进项发票"),
        ("应预缴合计", money(res["due_total"]), "Σ (预收款 − 分包额) ÷ (1+换算税率) × 预征率"),
        ("已预缴合计", money(res["paid_total"]), "表里已预缴列或 --prepaid"),
        ("差额合计", money(res["gap_total"]), "应预缴 − 已预缴，正数是还差"),
        ("未足额项目数", res["n_short"], "差额大于 0"),
        ("其中未预缴", res["n_unpaid"], "应预缴 > 0 且已预缴 = 0"),
        ("分包超合同项目数", res["n_over"], "分包额 > 合同额"),
        ("分包发票缺失项目数", res["n_noinv"], "有分包但分包发票为 0"),
        ("工资发放不足项目数", res["n_wage"], f"实发 ÷ 应付 < {res['params']['wage_ratio']:.0f}%"),
        ("计税方式认不出", res["n_bad_method"], "一行都算不出应预缴"),
        ("综合分包占比", pct(res["sub_ratio"]), "分包额合计 ÷ 合同额合计"),
        ("综合工资发放比例", pct(res["wage_ratio"]), "实发合计 ÷ 应付合计"),
        ("进项与分包差额", money(res["input_gap"]), "进项发票额合计 − 分包额合计"),
        ("问题条数", len(res["problems"]), "风险清单里的全部条目"),
    ]
    r = 4
    for k, v, note in lines:
        ws.cell(r, 1, k)
        ws.cell(r, 2, v)
        ws.cell(r, 3, note)
        if isinstance(v, str) and re.fullmatch(r"-?[\d,]+\.\d{2}", v):
            ws.cell(r, 2).number_format = "#,##0.00"
        r += 1
    _widths(ws, [20, 18, 58])

    for title, key, first in (("按所在地", "by_site", "所在地"),
                              ("按计税方式", "by_method", "计税方式"),
                              ("按月", "by_month", "月份")):
        w = wb.create_sheet(title)
        w["A1"] = title
        w["A1"].font = st["font"](bold=True, size=12)
        head = [first, "项目数", "合同额", "预收款", "分包额", "应预缴", "已预缴", "差额"]
        _head(w, 3, head, st)
        data = sorted(res[key].items(), key=lambda kv: -kv[1]["due"])
        rr = 4
        for name, b in data:
            w.append([name, b["n"], float(b["contract"]), float(b["prepay"]), float(b["sub"]),
                      float(b["due"]), float(b["paid"]), float(b["gap"])])
            for j in range(3, 9):
                w.cell(rr, j).number_format = "#,##0.00"
            rr += 1
        w.append(["合计", res["n"], float(t["contract"]), float(t["prepay"]), float(t["sub"]),
                  float(res["due_total"]), float(res["paid_total"]), float(res["gap_total"])])
        for j in range(1, 9):
            w.cell(rr, j).font = st["font"](bold=True)
            w.cell(rr, j).fill = st["grey"]
        for j in range(3, 9):
            w.cell(rr, j).number_format = "#,##0.00"
        _widths(w, [16, 8, 16, 16, 16, 14, 14, 14])
        w.freeze_panes = "A4"
    wb.save(str(out))


def build_summary_text(res, meta):
    t = res["tot"]
    print(f"\n参数：一般计税 换算 9%、预征率 {pct(res['params']['rate']) if res['params']['rate'] is not None else '2%'}；"
          f"简易计税 换算 3%、预征率 {pct(res['params']['rate']) if res['params']['rate'] is not None else '3%'}；"
          f"工资发放下限 {res['params']['wage_ratio']:.0f}%")
    print("\n一、预缴增值税")
    print(f"  项目 {res['n']} 个：应预缴 {money(res['due_total'])}，已预缴 {money(res['paid_total'])}，"
          f"差额 {money(res['gap_total'])}")
    print(f"  未足额 {res['n_short']} 个（其中未预缴 {res['n_unpaid']} 个）")
    if res["n_bad_method"]:
        print(f"  计税方式认不出 {res['n_bad_method']} 个，没算进合计（见风险清单）")
    print("\n二、分包与发票")
    print(f"  分包额 {money(t['sub'])}，合同额 {money(t['contract'])}，分包占比 {pct(res['sub_ratio'])}")
    print(f"  分包发票 {money(t['sub_inv'])}（与分包额差 {money(t['sub_inv'] - t['sub'])}）；"
          f"超合同 {res['n_over']} 个，发票缺失 {res['n_noinv']} 个")
    print("\n三、农民工工资")
    print(f"  应付 {money(t['wage_due'])}，实发 {money(t['wage_paid'])}，"
          f"发放比例 {pct(res['wage_ratio'])}；不足 {res['n_wage']} 个")
    print("\n四、进项发票")
    print(f"  进项 {money(t['input_inv'])}，分包 {money(t['sub'])}，进项与分包差额 {money(res['input_gap'])}")
    bad = sum(1 for p in res["problems"] if p["lv"] == "✘")
    warn = sum(1 for p in res["problems"] if p["lv"] == "⚠")
    info = sum(1 for p in res["problems"] if p["lv"] == "·")
    print(f"\n五、风险：✘ {bad} 条　⚠ {warn} 条　· {info} 条，共 {len(res['problems'])} 条")
    for p in res["problems"][:12]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where} {p['who']}：{p['what']}")
    if len(res["problems"]) > 12:
        print(f"  ……还有 {len(res['problems']) - 12} 条，见风险清单")
    if not res["problems"]:
        print("  没发现问题。")


# ---------- 命令 ----------

def load_projects(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, getattr(a, "sheet", None))
    pick = None
    for name, rows in sheets:
        hrow, cols, sc = find_header(rows)
        if sc > 0 and (pick is None or sc > pick[3]):
            pick = (name, rows, hrow, sc, cols)
    if pick is None:
        raise hk.UserError("没找到项目台账：表头里要有「项目」，还要有「预收款」「分包额」「合同额」"
                           "里的至少两列；表头放在前几行，别合并单元格")
    name, rows, hrow, _sc, cols = pick
    items = parse_projects(rows, hrow, cols)
    return f, name, cols, items


def parse_params(a):
    forced = (a.method or "auto").strip().lower()
    alias = {"auto": "auto", "自动": "auto", "自动按列": "auto", "": "auto",
             "general": "general", "一般": "general", "一般计税": "general",
             "simple": "simple", "简易": "simple", "简易计税": "simple"}
    if forced not in alias:
        raise hk.UserError(f"--method 只能写 auto（按列）、general（一般计税）或 simple（简易计税）：{a.method}")
    forced = alias[forced]
    rate = None
    if a.rate is not None:
        rate, bad = parse_money(a.rate)
        if bad or rate is None:
            raise hk.UserError(f"--rate 要写数字（百分数，比如 2 或 3）：{a.rate}")
        rate = rate / 100
        if not (Decimal("0") < rate <= Decimal("0.2")):
            raise hk.UserError(f"--rate 是预征率百分数，要在 0–20 之间：{a.rate}")
    prepaid = Decimal("0")
    if a.prepaid is not None:
        prepaid, bad = parse_money(a.prepaid)
        if bad or prepaid is None:
            raise hk.UserError(f"--prepaid 要写数字：{a.prepaid}")
        if prepaid < 0:
            raise hk.UserError("--prepaid 不能是负数")
    wrv = a.wage_ratio if a.wage_ratio not in (None, "") else WAGE_RATIO
    try:
        wage_ratio = Decimal(str(wrv))
    except (InvalidOperation, ValueError):
        raise hk.UserError(f"--wage-ratio 要写数字（百分数）：{a.wage_ratio}")
    if not (Decimal("0") <= wage_ratio <= Decimal("200")):
        raise hk.UserError("--wage-ratio 要在 0–200 之间（100 表示足额发放）")
    return {"method": forced, "rate": rate, "prepaid": prepaid, "wage_ratio": wage_ratio}


def cmd_check(a):
    if getattr(a, "file", None):
        return check_file(a)
    return selftest()


def check_file(a):
    params = parse_params(a)
    f, sheet, cols, items = load_projects(a)
    if not items:
        raise hk.UserError(f"「{sheet}」里只有表头，没有项目；先跑 sample 看看表该怎么填")
    res = analyze(items, params)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    due_x = hk.new_path(out_dir / "预缴核对表.xlsx")
    risk_x = hk.new_path(out_dir / "风险清单.xlsx")
    sum_x = hk.new_path(out_dir / "汇总.xlsx")
    meta = {
        "note": (f"数据来源：{f.name}（工作表「{sheet}」）；"
                 f"应预缴 = (预收款 − 分包额) ÷ (1 + 换算税率) × 预征率。" + DISCLAIM),
    }
    build_due(due_x, res, meta)
    build_risk(risk_x, res, meta)
    build_summary(sum_x, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(PRJ_NAME[r] for r in PRJ_ORDER if r in cols))
    if "paid" not in cols:
        print(f"没有「已预缴」列，按 --prepaid {money(params['prepaid'])} 算已预缴")
    build_summary_text(res, meta)
    print("\n六、已生成")
    print(f"  {due_x}")
    print("    预缴核对（逐项目应预缴、已预缴、差额）+ 口径说明")
    print(f"  {risk_x}")
    print("    风险清单 + 按级别统计")
    print(f"  {sum_x}")
    print("    总览 + 按所在地 + 按计税方式 + 按月")
    print("\n改过台账之后重新跑一次，同名文件不覆盖，会自动加 _2。")
    print("本表只算增值税预缴，不含附加税费和企业所得税；不是审计/税务意见，以主管机关口径为准。")
    return 0


def selftest():
    print("内置例子自检（建筑施工财税自查）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    D = Decimal

    def P(row, name, site="杭州", method="一般计税", contract=10_000_000, settle=8_000_000,
          invoiced=6_000_000, prepay=1_090_000, sub=218_000, sub_inv=218_000,
          wage_due=1_000_000, wage_paid=1_000_000, input_inv=500_000, month="2026-11",
          paid=None):
        return {"row": row, "project": name, "site": site, "method_raw": method,
                "method": parse_method(method), "month": month, "bad": [],
                "contract": D(contract) if contract is not None else None,
                "settle": D(settle) if settle is not None else None,
                "invoiced": D(invoiced) if invoiced is not None else None,
                "prepay": D(prepay) if prepay is not None else None,
                "sub": D(sub) if sub is not None else None,
                "sub_inv": D(sub_inv) if sub_inv is not None else None,
                "wage_due": D(wage_due) if wage_due is not None else None,
                "wage_paid": D(wage_paid) if wage_paid is not None else None,
                "input_inv": D(input_inv) if input_inv is not None else None,
                "paid": D(paid) if paid is not None else None}

    base = {"method": "auto", "rate": None, "prepaid": D("0"), "wage_ratio": D("100")}

    print("\n例子 1：一般计税 9% 换算、预征率 2%")
    r = analyze([P(4, "城东安置房")], base)
    ok(r["rows"][0]["due"] == D("16000.00"),
       f"(1,090,000 − 218,000) ÷ 1.09 × 2% = {money(r['rows'][0]['due'])}（应 16,000.00）")
    ok(r["rows"][0]["taxable"] == D("800000.00"),
       f"计税额 = 872,000 ÷ 1.09 = {money(r['rows'][0]['taxable'])}（应 800,000.00）")
    ok(r["rows"][0]["status"] == "未预缴", "没填已预缴 → 未预缴（✘）")
    ok(any(p["lv"] == "✘" and "未预缴" in p["what"] for p in r["problems"]), "报出预收款未预缴")

    print("\n例子 2：简易计税 3% 换算、预征率 3%")
    r = analyze([P(4, "滨江厂房", method="简易计税", prepay=515_000, sub=103_000, sub_inv=103_000)], base)
    ok(r["rows"][0]["due"] == D("12000.00"),
       f"(515,000 − 103,000) ÷ 1.03 × 3% = {money(r['rows'][0]['due'])}（应 12,000.00）")

    print("\n例子 3：已预缴足额、工资足额、分包占比")
    r = analyze([P(4, "城东安置房", paid=16_000)], base)
    ok(r["rows"][0]["status"] == "足额", "已预缴 16,000 = 应预缴 → 足额")
    ok(r["rows"][0]["gap"] == D("0.00"), "差额 0.00")
    ok(abs(float(r["rows"][0]["sub_ratio"]) - 218_000 / 10_000_000) < 1e-12,
       f"分包占比 = 218,000 ÷ 10,000,000 = {pct(r['rows'][0]['sub_ratio'])}（应 2.18%）")
    ok(r["rows"][0]["wage_ratio"] == D("1"), "工资发放比例 = 1,000,000 ÷ 1,000,000 = 100%")
    ok(r["rows"][0]["input_gap"] == D("282000"), "进项与分包差额 = 500,000 − 218,000 = 282,000")

    print("\n例子 4：分包超合同、分包发票缺失、工资发放不足")
    r = analyze([P(4, "西溪食堂", contract=300_000, prepay=436_000, sub=327_000,
                   sub_inv=0, wage_due=600_000, wage_paid=480_000)], base)
    ok(any(p["lv"] == "✘" and "分包超合同" in p["what"] for p in r["problems"]), "327,000 > 300,000 → 分包超合同")
    ok(any(p["lv"] == "✘" and "分包发票缺失" in p["what"] for p in r["problems"]), "有分包、发票为 0 → 发票缺失")
    ok(any(p["lv"] == "⚠" and "工资发放不足" in p["what"] for p in r["problems"]),
       "480,000 ÷ 600,000 = 80% < 100% → 工资发放不足")

    print("\n例子 5：负数、所在地为空、计税方式认不出")
    r = analyze([
        P(4, "老城管网", contract=-1_000_000),
        P(5, "城北管廊", site=""),
        P(6, "5G 基站", method="核定征收"),
    ], base)
    ok(any(p["lv"] == "✘" and "合同额为负" in p["what"] and p["row"] == 4 for p in r["problems"]),
       "合同额 −1,000,000 → ✘ 负数")
    ok(any(p["lv"] == "⚠" and "所在地为空" in p["what"] and p["row"] == 5 for p in r["problems"]),
       "所在地空 → ⚠")
    ok(any(p["lv"] == "✘" and "认不出" in p["what"] and p["row"] == 6 for p in r["problems"]),
       "「核定征收」→ ✘ 计税方式认不出")
    ok(r["rows"][2]["due"] is None, "认不出的项目不算应预缴，不硬套税率")

    print("\n例子 6：--rate 改预征率、--method 强制、--prepaid 给已预缴")
    r = analyze([P(4, "滨江厂房", method="简易计税", prepay=515_000, sub=103_000)],
                {"method": "general", "rate": D("0.03"), "prepaid": D("5000"), "wage_ratio": D("100")})
    ok(r["rows"][0]["due"] == D("11339.45"),
       f"--method general + --rate 3：412,000 ÷ 1.09 × 3% = {money(r['rows'][0]['due'])}（应 11,339.45）")
    r2 = analyze([P(4, "滨江厂房", method="简易计税", prepay=515_000, sub=103_000)],
                 {"method": "auto", "rate": D("0.03"), "prepaid": D("0"), "wage_ratio": D("100")})
    ok(r2["rows"][0]["due"] == D("12000.00"), "简易计税 --rate 3：400,000 × 3% = 12,000.00（与默认一致）")
    r3 = analyze([P(4, "城东安置房")],
                 {"method": "auto", "rate": None, "prepaid": D("16000"), "wage_ratio": D("100")})
    ok(r3["rows"][0]["status"] == "足额", "--prepaid 16000 → 足额")

    print("\n例子 7：预收款小于分包额、多缴")
    r = analyze([P(4, "南湖道路", prepay=100_000, sub=218_000, sub_inv=218_000, paid=5000)], base)
    ok(r["rows"][0]["due"] == D("0.00"), "预收款 100,000 < 分包 218,000 → 应预缴 0")
    ok(r["rows"][0]["status"] == "多缴" and any(p["lv"] == "·" for p in r["problems"]),
       "已预缴 5,000 → 多缴，并提示本月不用预缴")
    r = analyze([P(4, "城东安置房", paid=20_000)], base)
    ok(r["rows"][0]["gap"] == D("-4000.00") and r["rows"][0]["status"] == "多缴", "已预缴 20,000 → 多缴 4,000.00")

    print(f"\n{'全部通过' if not fails else f'有 {len(fails)} 项没过'}（共 {len(fails)} 项失败）")
    return 0 if not fails else 1


SAMPLE_ROWS = [
    # 项目, 所在地, 计税方式, 合同额, 结算额, 已开票, 预收款, 分包额, 分包发票额,
    # 工资应付, 工资实发, 进项发票额, 月份, 已预缴
    ("城东安置房项目", "杭州", "一般计税", 10_000_000, 8_000_000, 6_000_000, 1_090_000, 218_000,
     218_000, 1_000_000, 1_000_000, 500_000, "第二个月前", 16_000),
    ("滨江厂房改造", "杭州", "简易计税", 3_000_000, 1_500_000, 1_000_000, 515_000, 103_000,
     103_000, 400_000, 400_000, 120_000, "第二个月前", 12_000),
    ("西溪学校食堂", "宁波", "一般计税", 2_000_000, 1_200_000, 900_000, 436_000, 327_000,
     0, 600_000, 480_000, 100_000, "上个月", 0),
    ("南湖市政道路", "嘉兴", "一般计税", 5_000_000, 4_000_000, 3_000_000, 800_000, 5_500_000,
     5_000_000, 900_000, 900_000, 4_000_000, "上个月", 0),
    ("老城区管网改造", "绍兴", "一般计税", -1_000_000, 500_000, 0, 109_000, 0,
     0, 200_000, 200_000, 30_000, "上个月", 2_000),
    ("城北综合管廊", "", "一般计税", 8_000_000, 3_000_000, 2_000_000, 654_000, 109_000,
     109_000, 500_000, 500_000, 200_000, "上个月", 10_000),
    ("开发区 5G 基站", "金华", "核定征收", 1_200_000, 600_000, 300_000, 103_000, 0,
     0, 150_000, 150_000, 20_000, "上个月", 0),
    ("跨海大桥养护", "台州", "简易计税", 1_000_000, 600_000, 400_000, 309_000, 0,
     0, 200_000, 200_000, 40_000, "上个月", 3_000),
    ("城南安置房二期", "杭州", "一般计税", 12_000_000, 6_000_000, 4_000_000, 0, 436_000,
     436_000, 800_000, 800_000, 600_000, "", 0),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = parse_month(a.today) if getattr(a, "today", None) else None
    if getattr(a, "today", None) and today is None:
        raise hk.UserError(f"--today 要写月份或日期（比如 2026-11）：{a.today}")
    base = today or f"{date.today().year:04d}-{date.today().month:02d}"
    y, mo = int(base[:4]), int(base[5:])
    months = []
    for k in (2, 1, 0):
        m0 = mo - k
        yy = y
        while m0 <= 0:
            m0 += 12
            yy -= 1
        months.append(f"{yy:04d}-{m0:02d}")

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "项目台账.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "项目台账.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "项目台账"
    ws["A1"] = "项目台账（示例，项目名和数字都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["项目", "所在地", "计税方式", "合同额", "结算额", "已开票", "预收款", "分包额",
            "分包发票额", "农民工工资应付", "农民工工资实发", "进项发票额", "月份", "已预缴"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(SAMPLE_ROWS, 4):
        vals = list(row)
        if vals[12] == "第二个月前":
            vals[12] = months[0]
        elif vals[12] == "上个月":
            vals[12] = months[1]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j in (4, 5, 6, 7, 8, 9, 10, 11, 12, 14):
                c.number_format = "#,##0.00"
    for j, w in enumerate([20, 10, 10, 14, 14, 13, 13, 13, 14, 15, 16, 14, 9, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "9 行项目，一般计税 6 个、简易计税 2 个、认不出 1 个（核定征收）。",
        "分包超合同 1 个：南湖市政道路，分包 5,500,000 > 合同 5,000,000。",
        "分包发票缺失 1 个：西溪学校食堂，分包 327,000、发票 0；南湖市政道路发票还差 500,000。",
        "预收款未预缴 1 个：西溪学校食堂，应预缴 2,000、已预缴 0。",
        "预缴不足 1 个：跨海大桥养护，应预缴 9,000、已预缴 3,000。",
        "农民工工资发放不足 1 个：西溪学校食堂，480,000 ÷ 600,000 = 80%。",
        "合同额为负 1 个：老城区管网改造 −1,000,000；所在地为空 1 个：城北综合管廊。",
        "月份为空 1 个：城南安置房二期。",
        "手算：城东安置房 (1,090,000 − 218,000) ÷ 1.09 × 2% = 16,000.00；"
        "滨江厂房 (515,000 − 103,000) ÷ 1.03 × 3% = 12,000.00。",
        "跑 check 项目台账.xlsx 看风险清单；改 --rate、--wage-ratio 能看出不同结果。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 96

    wb.save(str(out))
    print(f"已存：{out}（项目台账 {len(SAMPLE_ROWS)} 行 + 说明）")
    print("故意留的：分包超合同 1、发票缺失 1、未预缴 1、预缴不足 1、工资不足 1、"
          "负数 1、所在地空 1、方式认不出 1、月份空 1。")
    print("\n接着跑：check 项目台账.xlsx　（默认一般计税预征率 2%、简易 3%）")
    print("　　　　check 项目台账.xlsx --rate 3　（按项目所在地预征率改）")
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
    print("只用 openpyxl 和标准库，不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="jz.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("check", help="不带文件：内置例子自检；带文件：体检并出三份表")
    c.add_argument("file", nargs="?", help="项目台账 Excel（不写就跑内置自检）")
    c.add_argument("--sheet", help="台账在 Excel 的第几张表")
    c.add_argument("--method", default="auto",
                   help="计税方式：auto（按列，默认）、general（一般计税）、simple（简易计税）")
    c.add_argument("--rate", help="预征率百分数（默认一般 2、简易 3，比如 3）")
    c.add_argument("--prepaid", help="台账里没有「已预缴」列时，按这个数算已预缴")
    c.add_argument("--wage-ratio", default=str(WAGE_RATIO),
                   help="农民工工资发放比例下限，百分数，默认 100")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造示例项目台账：9 行，含超合同、缺票、未预缴、工资不足")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="示例月份按哪个月往前排（默认本月）")

    return hk.run(p, {"check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
