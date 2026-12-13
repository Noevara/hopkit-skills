"""税收优惠资质自查：读企业情况（年度、从业人数、资产总额、应纳税所得额、行业、是否高新技术、
研发费用、残疾人职工数、退役士兵数、留抵税额），逐年判断小型微利企业三项条件、算减免额，
算研发费用加计扣除、残疾人工资加计、退役士兵定额扣减的额度和节税额，留抵退税只给条件提示；
查数值为负、从业人数 0、行业为空、年度缺失或重复、研发费异常。
出优惠自查表、可享清单、风险清单三份 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("这份自查表只按表里的数判断资质和算额度：金额单位都是万元（退役士兵扣减另按元算）。"
            "不是审计报告，也不是税务意见；能不能享受、享受多少，以主管税务机关的认定和汇算结果为准。")

D0 = Decimal("0")
CENT = Decimal("0.01")
WAN = Decimal("10000")
EIT = Decimal("0.25")               # 企业所得税法定税率
STAFF_MAX = Decimal("300")          # 小型微利：从业人数上限
ASSET_MAX = Decimal("5000")         # 小型微利：资产总额上限（万元）
TAX_MAX = Decimal("300")            # 小型微利：应纳税所得额上限（万元）
RD_RATE = Decimal("1.00")           # 研发费用加计比例 100%
DISABLED_WAGE = Decimal("6")        # 残疾人工资 6 万元/人/年
VETERAN_AMOUNT = Decimal("6000")    # 退役士兵定额扣减 6000 元/人/年

# ---------- 表头 ----------

YH_ALIASES = {
    "year": ("年度", "年份", "所属年度", "汇算年度", "纳税年度", "年报年度"),
    "staff": ("从业人数", "职工人数", "员工人数", "从业人员", "人数", "职工总数", "从业职工人数"),
    "assets": ("资产总额", "资产合计", "总资产", "资产总计", "资产总额万元"),
    "taxable": ("应纳税所得额", "所得额", "应纳税所得", "应纳税所得额万元", "利润总额"),
    "industry": ("行业", "所属行业", "行业门类", "主营业务", "行业类别", "国民经济行业"),
    "hightech": ("是否高新技术", "高新技术企业", "是否高新", "高新企业", "是否高新技术企业"),
    "rd": ("研发费用", "研发费", "研发投入", "研发费用万元", "研发支出", "研发费用总额"),
    "disabled": ("残疾人职工数", "残疾人数", "残疾人就业人数", "安置残疾人", "残疾职工人数",
                 "残疾人"),
    "veteran": ("退役士兵数", "退役士兵人数", "退役士兵", "招用退役士兵", "退役军人",
                "自主就业退役士兵"),
    "credit": ("留抵税额", "留抵", "增值税留抵税额", "期末留抵", "留抵退税"),
    "income": ("营业收入", "收入总额", "主营业务收入", "销售收入", "收入"),
}
YH_ORDER = ["year", "staff", "assets", "taxable", "industry", "hightech", "rd",
            "disabled", "veteran", "credit", "income"]
YH_NAME = {"year": "年度", "staff": "从业人数", "assets": "资产总额", "taxable": "应纳税所得额",
           "industry": "行业", "hightech": "是否高新技术", "rd": "研发费用",
           "disabled": "残疾人职工数", "veteran": "退役士兵数", "credit": "留抵税额",
           "income": "营业收入"}
NUM_KEYS = ["staff", "assets", "taxable", "rd", "disabled", "veteran", "credit", "income"]


def norm(h):
    t = unicodedata.normalize("NFKC", str(h or "")).strip().lower()
    t = re.sub(r"[\s　]+", "", t)
    t = re.sub(r"[（(][^)）]*[)）]", "", t)
    return t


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


def score_yh(cols):
    if not all(k in cols for k in ("year", "staff", "taxable")):
        return -1
    return (len(cols) + (2 if "assets" in cols else 0) + (2 if "rd" in cols else 0)
            + (2 if "industry" in cols else 0))


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, YH_ALIASES, YH_ORDER)
        sc = score_yh(cols)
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


# ---------- 数字、文字 ----------

def blank(v):
    return v is None or (isinstance(v, str) and not v.strip())


def to_dec(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, Decimal):
        return v
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = unicodedata.normalize("NFKC", str(v)).strip()
    if not s:
        return None
    s = s.replace(",", "").replace("¥", "").replace("￥", "").replace("元", "").replace(" ", "")
    s = s.replace("万元", "").replace("万", "")
    neg = False
    m = re.fullmatch(r"\((.+)\)", s)
    if m:
        neg, s = True, m.group(1).strip()
    if s.endswith("%"):
        try:
            return q(Decimal(s[:-1]) / Decimal(100))
        except InvalidOperation:
            return None
    try:
        d = Decimal(s)
    except InvalidOperation:
        return None
    return -d if neg else d


def parse_year(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.year
    if isinstance(v, date):
        return v.year
    if isinstance(v, (int, float)):
        x = int(v)
        return x if 1900 <= x <= 2100 else None
    s = unicodedata.normalize("NFKC", str(v)).strip()
    m = re.search(r"(?<!\d)((?:19|20)\d{2})(?!\d)", s)
    return int(m.group(1)) if m else None


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(CENT, rounding=ROUND_HALF_UP)


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def cnt(x):
    """人数：整数显示"""
    return "—" if x is None else f"{x:,.0f}"


def pct(x, digits=2):
    return "—" if x is None else f"{x * 100:.{digits}f}%"


def sval(v):
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.isoformat()
    if isinstance(v, float) and float(v).is_integer():
        return str(int(v))
    return str(v).strip()


def yes_no(v):
    t = norm(v)
    if not t:
        return None
    if t in ("是", "y", "yes", "true", "1", "有", "符合"):
        return True
    if t in ("否", "n", "no", "false", "0", "无", "不符合", "不是"):
        return False
    if "高新" in t:
        return "否" not in t and "不是" not in t
    return None


def rate_arg(text, default, flag):
    if text is None:
        return default
    d = to_dec(text)
    if d is None:
        raise hk.UserError(f"{flag} 要写数字（比如 100 或 1）：{text}")
    if d < 0:
        raise hk.UserError(f"{flag} 不能是负数：{text}")
    return d / Decimal(100) if d > 1 else d


def dec_arg(text, default, flag):
    if text is None:
        return default
    d = to_dec(text)
    if d is None:
        raise hk.UserError(f"{flag} 要写数字：{text}")
    if d < 0:
        raise hk.UserError(f"{flag} 不能是负数：{text}")
    return d


# ---------- 解析 ----------

def parse_rows(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not r or all(blank(x) for x in r):
            continue

        def get(k):
            j = cols.get(k)
            return r[j] if j is not None and j < len(r) else None

        rec = {"row": i + 1, "raw_year": sval(get("year")), "vals": {}, "bad": [],
               "industry": sval(get("industry")), "hightech_raw": sval(get("hightech"))}
        rec["year"] = parse_year(get("year")) if not blank(get("year")) else None
        rec["hightech"] = yes_no(get("hightech"))
        for k in NUM_KEYS:
            raw = get(k)
            if blank(raw):
                rec["vals"][k] = None if k in ("staff", "assets", "taxable", "rd") else D0
                continue
            d = to_dec(raw)
            if d is None:
                rec["vals"][k] = D0
                rec["bad"].append(("数值认不出", f"{YH_NAME[k]}「{raw}」不是数字",
                                   "改成纯数字（去掉「万元」「万」可以留），或者留空"))
            else:
                rec["vals"][k] = d
        out.append(rec)
    return out


# ---------- 计算 ----------

def analyze(rows, opt):
    rd_rate = opt["rd_rate"]
    d_wage = opt["disabled_wage"]
    v_amt = opt["veteran_amount"]
    problems = []
    tags = {}

    def add(row, lv, item, what, fix="", tag=True):
        problems.append({"row": row, "lv": lv, "item": item, "what": what, "fix": fix})
        if tag and row:
            tags.setdefault(row, []).append(item)

    seen = {}
    for rec in rows:
        v = rec["vals"]
        staff, assets, taxable = v["staff"], v["assets"], v["taxable"]
        rd, dis, vet, credit = v["rd"] or D0, v["disabled"] or D0, v["veteran"] or D0, v["credit"] or D0
        income = v["income"]

        for item, what, fix in rec["bad"]:
            add(rec["row"], "✘", item, what, fix)

        if rec["year"] is None:
            add(rec["row"], "✘", "年度缺失",
                "年度空着或认不出" + (f"（「{rec['raw_year']}」）" if rec["raw_year"] else ""),
                "填成 2025、2025年 这种；资质和额度都是按年度判断的")
        else:
            if rec["year"] in seen:
                add(rec["row"], "⚠", "年度重复",
                    f"{rec['year']} 年度和第 {seen[rec['year']]} 行重复",
                    "一个年度只能一行；不同口径（合并/单体）分文件跑，别混在一张表里")
            else:
                seen[rec["year"]] = rec["row"]

        neg_bad = [YH_NAME[k] for k in ("staff", "assets", "rd", "disabled", "veteran", "credit")
                   if v[k] is not None and v[k] < 0]
        if neg_bad:
            add(rec["row"], "✘", "数值为负", "、".join(neg_bad) + "是负数",
                "人数、资产、研发费、留抵税额不可能是负数：核对是不是把冲减写成负数了")
        if taxable is not None and taxable < 0:
            add(rec["row"], "⚠", "数值为负",
                f"应纳税所得额 {money(taxable)} 万元是负数（亏损）",
                "亏损年度不享受小微减免，研发费加计、残疾人加计形成的亏损可以结转到以后年度扣除")

        if staff is not None and staff == 0:
            add(rec["row"], "⚠", "人数为 0", "从业人数是 0",
                "核对是不是漏填；真没有雇员的个体户写 1（经营者本人）")

        if not rec["industry"]:
            add(rec["row"], "⚠", "行业为空", "行业那一格是空的",
                "小微要求从事国家非限制和禁止行业，不填没法判断；填主营业务所属行业")

        if income is not None and income > 0:
            if rd > income:
                add(rec["row"], "⚠", "研发费异常",
                    f"研发费用 {money(rd)} 万大于营业收入 {money(income)} 万",
                    "研发费不可能超过收入：核对是不是把元填成了万元，或者把外协、设备重复计入")
            elif income > 0 and rd / income > Decimal("1"):
                add(rec["row"], "⚠", "研发费异常", "研发费用超过营业收入", "核对单位和归集口径")
        elif rd > 0 and taxable is not None and taxable > 0 and rd > taxable:
            add(rec["row"], "⚠", "研发费异常",
                f"研发费用 {money(rd)} 万大于应纳税所得额 {money(taxable)} 万",
                "核对是不是把元填成了万元；研发费确实大的，加计形成的亏损可以结转以后年度")

        if rec["hightech"] is True and rd == 0:
            add(rec["row"], "·", "高新研发费", "高新技术企业但研发费用是 0",
                "高企资格复审看研发费用占比，研发费为 0 会被质疑；确认是不是没归集")

        # 小型微利：三项同时满足
        c_staff = staff is not None and 0 < staff <= STAFF_MAX
        c_asset = assets is not None and assets <= ASSET_MAX
        c_tax = taxable is not None and taxable <= TAX_MAX and taxable > 0
        small = c_staff and c_asset and c_tax
        relief = (taxable * EIT * Decimal("0.20")) if small else D0
        relief_save = q(taxable * EIT - relief) if small else D0
        rec.update({"c_staff": c_staff, "c_asset": c_asset, "c_tax": c_tax, "small": small,
                    "relief": q(relief), "relief_save": q(relief_save),
                    "tax_normal": q(taxable * EIT) if taxable is not None and taxable > 0 else D0})
        if not small:
            miss = []
            if not c_staff:
                if staff is None:
                    miss.append("从业人数空着")
                elif staff <= 0:
                    miss.append(f"从业人数 {cnt(staff)} 人（是 0）")
                else:
                    miss.append(f"从业人数 {cnt(staff)} 人（超过 300 人）")
            if not c_asset:
                if assets is None:
                    miss.append("资产总额空着")
                else:
                    miss.append(f"资产总额 {money(assets)} 万元（超过 5,000 万）")
            if not c_tax:
                if taxable is None or taxable <= 0:
                    miss.append("应纳税所得额不是正数")
                else:
                    miss.append(f"应纳税所得额 {money(taxable)} 万元（超过 300 万）")
            add(rec["row"], "⚠", "小微条件不满足", "；".join(miss) + "，不能按小型微利企业算",
                "三条件要同时满足（从业 ≤300 人、资产 ≤5000 万、应纳税所得 ≤300 万）；"
                "有一项不满足就按 25% 全额计税")

        rd_add = q(rd * rd_rate) if rd >= 0 else D0
        rec["rd_add"] = rd_add
        rec["rd_save"] = q(rd_add * EIT)
        dis_wage = q(dis * d_wage)
        rec["dis_wage"] = dis_wage
        rec["dis_add"] = dis_wage
        rec["dis_save"] = q(dis_wage * EIT)
        rec["vet_cut"] = q(vet * v_amt)
        rec["total_save"] = q(rec["relief_save"] + rec["rd_save"] + rec["dis_save"]
                              + rec["vet_cut"] / WAN)
        rec["credit"] = credit

        if credit > 0:
            add(rec["row"], "·", "留抵退税", f"期末留抵税额 {money(credit)} 万元",
                "留抵退税要同时满足：纳税信用 A/B 级、36 个月没有骗取留抵退税和虚开、没有欠税；"
                "本表只给条件提示，不算退税金额，口径问主管税务机关")

    t = {"n": len(rows), "staff": dsum_or_none(r["vals"]["staff"] for r in rows),
         "assets": dsum_or_none(r["vals"]["assets"] for r in rows),
         "taxable": dsum(r["vals"]["taxable"] for r in rows),
         "rd": dsum(r["vals"]["rd"] for r in rows),
         "disabled": dsum(r["vals"]["disabled"] for r in rows),
         "veteran": dsum(r["vals"]["veteran"] for r in rows),
         "credit": dsum(r["vals"]["credit"] for r in rows),
         "relief_save": dsum(r["relief_save"] for r in rows),
         "rd_add": dsum(r["rd_add"] for r in rows),
         "rd_save": dsum(r["rd_save"] for r in rows),
         "dis_add": dsum(r["dis_add"] for r in rows),
         "dis_save": dsum(r["dis_save"] for r in rows),
         "vet_cut": dsum(r["vet_cut"] for r in rows),
         "total_save": dsum(r["total_save"] for r in rows),
         "small_n": sum(1 for r in rows if r["small"]),
         "ht_n": sum(1 for r in rows if r["hightech"] is True),
         "credit_n": sum(1 for r in rows if r["credit"] > 0)}

    problems.sort(key=lambda p: (p["row"] is None, p["row"] or 0,
                                 {"✘": 0, "⚠": 1, "·": 2}.get(p["lv"], 3)))
    return {"rows": rows, "problems": problems, "tags": tags, "totals": t}


def dsum(xs):
    return q(sum((x for x in xs if x is not None), D0))


def dsum_or_none(xs):
    vals = [x for x in xs if x is not None]
    return q(sum(vals, D0)) if vals else None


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.%—]+", str(v)))))
                       for i, v in enumerate(r)))


def build_summary(res, opt):
    t = res["totals"]
    print(f"\n一、小型微利企业（三条件同时满足：从业 ≤300 人、资产 ≤5,000 万、应纳税所得 ≤300 万）")
    print(f"  共 {t['n']} 个年度，其中 {t['small_n']} 个年度满足")
    tab = []
    for r in res["rows"]:
        v = r["vals"]
        tab.append([str(r["year"] or "—"), cnt(v["staff"]), money(v["assets"]),
                    money(v["taxable"]), "满足" if r["small"] else "不满足",
                    money(r["relief_save"])])
    print_table(["年度", "从业人数", "资产总额(万)", "应纳税所得(万)", "是否小微", "减免(万)"], tab)
    print(f"  小微减免合计 {money(t['relief_save'])} 万元（应纳税所得 × 25% × 20% 与 25% 的差额）")

    print("\n二、研发费用加计扣除")
    print(f"  加计比例 {pct(opt['rd_rate'], 0)}，研发费合计 {money(t['rd'])} 万元，"
          f"加计额 {money(t['rd_add'])} 万元，按 25% 算节税 {money(t['rd_save'])} 万元")

    print("\n三、残疾人工资加计（{0} 万元/人/年）".format(money(opt["disabled_wage"]).rstrip("0").rstrip(".")))
    print(f"  残疾人职工合计 {cnt(t['disabled'])} 人，工资金额 {money(t['dis_add'])} 万元"
          f"（加计 100%），节税 {money(t['dis_save'])} 万元")

    print("\n四、退役士兵定额扣减（{0:,.0f} 元/人/年）".format(float(opt["veteran_amount"])))
    print(f"  退役士兵合计 {cnt(t['veteran'])} 人，可扣减 {money(t['vet_cut'])} 元，"
          "直接抵减税额，不乘税率")

    print("\n五、留抵退税（只给条件提示，不算金额）")
    if t["credit_n"]:
        print(f"  有 {t['credit_n']} 个年度期末留抵税额大于 0："
              "纳税信用 A/B 级、36 个月无骗取留抵退税和虚开、无欠税才申请，口径问主管税务机关")
    else:
        print("  表里没有留抵税额大于 0 的年度")

    print(f"\n六、合计节税 {money(t['total_save'])} 万元"
          "（小微减免 + 研发节税 + 残疾人节税 + 退役士兵扣减）")

    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    print(f"\n七、风险：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    for p in res["problems"][:8]:
        print(f"  {p['lv']} 第 {p['row']} 行　{p['item']}：{p['what']}")
    if len(res["problems"]) > 8:
        print(f"  （还有 {len(res['problems']) - 8} 条，见风险清单和 check）")
    if not res["problems"]:
        print("  没发现问题。")


# ---------- Excel ----------

def _styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    return {
        "head_fill": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "box": Border(left=Side(style="thin", color="B0B0B0"),
                      right=Side(style="thin", color="B0B0B0"),
                      top=Side(style="thin", color="B0B0B0"),
                      bottom=Side(style="thin", color="B0B0B0")),
        "center": Alignment(horizontal="center", vertical="center"),
    }


def _head_row(ws, head, row=1):
    from openpyxl.styles import Font
    st = _styles()
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = st["head_fill"]
        c.alignment = st["center"]
        c.border = st["box"]


def fnum(x):
    return None if x is None else float(x)


def build_check_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter

    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "优惠自查"
    ws["A1"] = f"税收优惠资质自查表　{meta['file']}（工作表「{meta['sheet']}」）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = DISCLAIM
    head = ["年度", "从业人数", "资产总额(万)", "应纳税所得(万)", "行业", "高新",
            "研发费用(万)", "残疾人", "退役士兵", "留抵税额(万)",
            "人数≤300", "资产≤5000", "所得≤300", "是否小微", "正常税额(万)", "小微实缴(万)",
            "小微减免(万)", "研发加计(万)", "研发节税(万)", "残疾人工资(万)", "残疾人节税(万)",
            "退役士兵扣减(元)", "合计节税(万)", "备注"]
    _head_row(ws, head, 3)
    r0 = 4
    for i, r in enumerate(res["rows"], 1):
        v = r["vals"]
        note = "；".join(dict.fromkeys(res["tags"].get(r["row"], [])))
        ws.append([r["year"], fnum(v["staff"]), fnum(v["assets"]), fnum(v["taxable"]),
                   r["industry"], "是" if r["hightech"] is True else ("否" if r["hightech"] is False else ""),
                   fnum(v["rd"]), fnum(v["disabled"]), fnum(v["veteran"]), fnum(v["credit"]),
                   "是" if r["c_staff"] else "否", "是" if r["c_asset"] else "否",
                   "是" if r["c_tax"] else "否", "是" if r["small"] else "否",
                   fnum(r["tax_normal"]), fnum(q(r["tax_normal"] - r["relief_save"])) if r["small"] else None,
                   fnum(r["relief_save"]), fnum(r["rd_add"]), fnum(r["rd_save"]),
                   fnum(r["dis_wage"]), fnum(r["dis_save"]), fnum(r["vet_cut"]),
                   fnum(r["total_save"]), note])
        rr = r0 + i - 1
        lv = 0
        for p in res["problems"]:
            if p["row"] == r["row"]:
                lv = max(lv, {"✘": 2, "⚠": 1}.get(p["lv"], 0))
        fill = st["red"] if lv == 2 else (st["yellow"] if lv == 1 else None)
        for j in range(1, len(head) + 1):
            c = ws.cell(rr, j)
            c.border = st["box"]
            c.alignment = Alignment(vertical="top", wrap_text=(j == len(head)))
            if fill:
                c.fill = fill
            if j in (3, 4, 7, 10, 15, 16, 17, 18, 19, 20, 21, 23):
                c.number_format = "#,##0.00"
            if j == 22:
                c.number_format = "#,##0"
    tr = r0 + len(res["rows"])
    t = res["totals"]
    ws.cell(tr, 1, "合计").font = Font(bold=True)
    ws.cell(tr, 2, f"{t['n']} 个年度").font = Font(bold=True)
    for j, val in ((3, t["assets"]), (4, t["taxable"]), (7, t["rd"]), (8, t["disabled"]),
                   (9, t["veteran"]), (10, t["credit"]), (17, t["relief_save"]),
                   (18, t["rd_add"]), (19, t["rd_save"]), (20, t["dis_add"]),
                   (21, t["dis_save"]), (22, t["vet_cut"]), (23, t["total_save"])):
        c = ws.cell(tr, j, fnum(val))
        c.number_format = "#,##0" if j == 22 else "#,##0.00"
    for j in range(1, len(head) + 1):
        ws.cell(tr, j).font = Font(bold=True)
        ws.cell(tr, j).fill = st["green"]
        ws.cell(tr, j).border = st["box"]
    for j, w in enumerate([8, 9, 13, 14, 16, 6, 12, 9, 10, 13, 9, 10, 10, 9, 12, 12, 12,
                           12, 12, 13, 13, 14, 12, 30], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "B4"

    sh = wb.create_sheet("口径")
    lines = [
        DISCLAIM,
        "",
        "金额单位：万元；人数单位：人；退役士兵扣减按元算（6000 元/人/年 × 人数），"
        "算进合计时折成 1.2 万元这种。",
        "小型微利企业：从业人数 ≤300 人、资产总额 ≤5,000 万元、应纳税所得额 ≤300 万元，"
        "三项同时满足，且从事国家非限制和禁止行业。",
        "小微减免 = 应纳税所得额 × 25% − 应纳税所得额 × 25% × 20%，即应纳税所得额 × 20%；"
        "实际税负 5%。",
        f"研发费用加计扣除：研发费用 × {pct(meta['rd_rate'], 0)} = 加计额，加计额 × 25% = 节税额。",
        f"残疾人工资加计：残疾人数 × {money(meta['disabled_wage'])} 万元/人/年 = 工资，"
        "工资加计 100%，再加 ×25% 算节税。",
        f"退役士兵定额扣减：人数 × {meta['veteran_amount']:,.0f} 元/人/年，直接抵减税额，"
        "依次抵增值税、城建税、教育费附加、地方教育附加和企业所得税。",
        "留抵退税：只给条件提示（信用 A/B、36 个月无违规、无欠税），本表不算退税金额。",
        "节税额按 25% 法定税率算；高新技术企业按 15% 实际税率，节税会低一些，以汇算结果为准。",
    ]
    for i, line in enumerate(lines, 1):
        c = sh.cell(i, 1, line)
        c.alignment = Alignment(wrap_text=True, vertical="top")
    sh.column_dimensions["A"].width = 100
    wb.save(str(out))


def build_avail_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter

    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "可享清单"
    ws["A1"] = "可享优惠清单（按年度逐项列，能不能享看「是否可享」）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = DISCLAIM
    head = ["年度", "优惠项目", "是否可享", "条件 / 口径", "怎么算", "金额", "要准备的材料"]
    _head_row(ws, head, 3)

    for rec in res["rows"]:
        y = rec["year"]
        v = rec["vals"]
        items = []
        if rec["small"]:
            items.append(("小型微利企业", "是",
                          f"从业 {cnt(v['staff'])} 人、资产 {money(v['assets'])} 万、"
                          f"所得 {money(v['taxable'])} 万，三项都满足；从事国家非限制和禁止行业",
                          "应纳税所得 × 25% × 20%（实际税负 5%），与 25% 的差额就是减免",
                          f"减免 {money(rec['relief_save'])} 万元",
                          "从业人数、资产总额、应纳税所得额台账；行业证明；申报表 A100000、A107040"))
        else:
            items.append(("小型微利企业", "否",
                          "三项条件没有同时满足（从业 ≤300 人、资产 ≤5,000 万、所得 ≤300 万）",
                          "按 25% 全额计税", "—", "—"))
        if rec["rd_add"] > 0:
            items.append(("研发费用加计扣除", "是",
                          f"研发费用 {money(v['rd'])} 万元；归集口径要符合规定（人员人工、直接投入、"
                          "折旧、无形资产摊销、新产品设计等）",
                          f"研发费 × {pct(meta['rd_rate'], 0)} = 加计 {money(rec['rd_add'])} 万元，"
                          f"再 ×25% → 节税 {money(rec['rd_save'])} 万元",
                          f"加计 {money(rec['rd_add'])} 万元 / 节税 {money(rec['rd_save'])} 万元",
                          "研发项目立项资料、研发辅助账、工时分配表、委托研发合同、发票"))
        else:
            items.append(("研发费用加计扣除", "否", "没有研发费用，或没归集", "—", "—", "—"))
        if rec["dis_add"] > 0:
            items.append(("残疾人工资加计", "是",
                          f"残疾人职工 {cnt(v['disabled'])} 人；要签 1 年以上合同、实际发工资、"
                          "缴社保、有残疾人证或残疾军人证",
                          f"工资 {money(rec['dis_wage'])} 万元 × 100% = 加计 {money(rec['dis_add'])} 万元，"
                          f"再 ×25% → 节税 {money(rec['dis_save'])} 万元",
                          f"加计 {money(rec['dis_add'])} 万元 / 节税 {money(rec['dis_save'])} 万元",
                          "残疾人证或残疾军人证、劳动合同、工资表、社保缴费记录、银行流水"))
        else:
            items.append(("残疾人工资加计", "否", "没有安置残疾人职工", "—", "—", "—"))
        if rec["vet_cut"] > 0:
            items.append(("退役士兵定额扣减", "是",
                          f"招用自主就业退役士兵 {cnt(v['veteran'])} 人；要签 1 年以上合同、"
                          "依法缴社保",
                          f"人数 × {float(meta['veteran_amount']):,.0f} 元/人/年，直接抵减税额",
                          f"扣减 {money(rec['vet_cut'])} 元",
                          "退役士兵证、劳动合同、社保缴费记录、招用人员名单"))
        else:
            items.append(("退役士兵定额扣减", "否", "没有招用自主就业退役士兵", "—", "—", "—"))
        if rec["credit"] > 0:
            items.append(("增值税留抵退税（条件提示）", "看条件",
                          f"期末留抵 {money(rec['credit'])} 万元；要纳税信用 A/B 级、36 个月没有骗取"
                          "留抵退税和虚开、没有欠税",
                          "按申请条件判断，本表不算金额", "看条件",
                          "纳税信用等级证明、申报表、留抵税额台账、无欠税证明"))
        else:
            items.append(("增值税留抵退税", "否", "没有期末留抵税额", "—", "—", "—"))

        for name, ok, cond, calc, amount, mats in items:
            ws.append([y, name, ok, cond, calc, amount, mats])
            rr = ws.max_row
            for j in range(1, len(head) + 1):
                c = ws.cell(rr, j)
                c.border = st["box"]
                c.alignment = Alignment(vertical="top", wrap_text=True)
                if ok == "是":
                    c.fill = st["green"]
                elif ok == "看条件":
                    c.fill = st["yellow"]

    for j, w in enumerate([8, 26, 9, 46, 40, 26, 46], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))


def build_risk_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter

    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "风险清单"
    ws["A1"] = "风险清单（✘ 必须改、⚠ 留意、· 看一眼）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = DISCLAIM
    head = ["序号", "级别", "行号", "项目", "问题", "怎么改"]
    _head_row(ws, head, 3)
    fills = {"✘": st["red"], "⚠": st["yellow"]}
    for i, p in enumerate(res["problems"], 1):
        ws.append([i, p["lv"], p["row"] or "", p["item"], p["what"], p["fix"]])
        rr = 3 + i
        for j in range(1, len(head) + 1):
            c = ws.cell(rr, j)
            c.border = st["box"]
            c.alignment = Alignment(vertical="top", wrap_text=(j >= 5))
            if p["lv"] in fills:
                c.fill = fills[p["lv"]]
    for j, w in enumerate([6, 6, 7, 14, 52, 52], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    sh = wb.create_sheet("统计")
    sh["A1"] = "按级别"
    sh["A1"].font = Font(bold=True)
    _head_row(sh, ["级别", "条数"], 2)
    cnt = {"✘": 0, "⚠": 0, "·": 0}
    for p in res["problems"]:
        cnt[p["lv"]] = cnt.get(p["lv"], 0) + 1
    for i, (lv, nm) in enumerate((("✘", "必须改"), ("⚠", "留意"), ("·", "看一眼")), 3):
        sh.cell(i, 1, f"{lv} {nm}")
        sh.cell(i, 2, cnt.get(lv, 0))
    r = 7
    sh.cell(r, 1, "按项目").font = Font(bold=True)
    _head_row(sh, ["项目", "条数"], r + 1)
    items = {}
    for p in res["problems"]:
        items[p["item"]] = items.get(p["item"], 0) + 1
    for i, (it, n) in enumerate(sorted(items.items(), key=lambda x: (-x[1], x[0])), r + 2):
        sh.cell(i, 1, it)
        sh.cell(i, 2, n)
    sh.column_dimensions["A"].width = 22
    sh.column_dimensions["B"].width = 10
    wb.save(str(out))


# ---------- 命令 ----------

def load_file(path, sheet=None):
    f = hk.need_file(path, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, sheet)
    if sheet:
        name, rows = sheets[0]
    else:
        best = (-1, None)
        for nm, rows in sheets:
            _, _, sc = find_header(rows)
            if sc > best[0]:
                best = (sc, (nm, rows))
        if best[0] < 0:
            raise hk.UserError("没找到企业情况表：表头里要有「年度」「从业人数」「应纳税所得额」三列")
        name, rows = best[1]
    hrow, cols, _ = find_header(rows)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到企业情况表头：需要「年度」「从业人数」「应纳税所得额」，"
                           "表头放在前几行，别合并单元格")
    recs = parse_rows(rows, hrow, cols)
    if not recs:
        raise hk.UserError(f"「{name}」里只有表头，没有数据；先跑 sample 看看表该怎么填")
    return {"f": f, "sheet": name, "rows": recs, "cols": cols}


def read_opts(a):
    return {"rd_rate": rate_arg(getattr(a, "rd_rate", None), RD_RATE, "--rd-rate"),
            "disabled_wage": dec_arg(getattr(a, "disabled_wage", None), DISABLED_WAGE,
                                     "--disabled-wage"),
            "veteran_amount": dec_arg(getattr(a, "veteran_amount", None), VETERAN_AMOUNT,
                                      "--veteran-amount")}


def write_all(a, data, opt, res):
    od = getattr(a, "out_dir", None)
    out_dir = Path(od).expanduser() if od else Path.cwd()
    x1 = hk.new_path(out_dir / "优惠自查表.xlsx")
    x2 = hk.new_path(out_dir / "可享清单.xlsx")
    x3 = hk.new_path(out_dir / "风险清单.xlsx")
    meta = {"file": data["f"].name, "sheet": data["sheet"], "rd_rate": opt["rd_rate"],
            "disabled_wage": opt["disabled_wage"], "veteran_amount": opt["veteran_amount"]}
    build_check_xlsx(x1, res, meta)
    build_avail_xlsx(x2, res, meta)
    build_risk_xlsx(x3, res, meta)
    return x1, x2, x3


def cmd_audit(a):
    data = load_file(a.file, a.sheet)
    opt = read_opts(a)
    res = analyze(data["rows"], opt)
    x1, x2, x3 = write_all(a, data, opt, res)
    print(f"读表：{data['f'].name}（工作表「{data['sheet']}」）　{len(data['rows'])} 行")
    print("认出 " + str(len(data["cols"])) + " 列："
          + "、".join(YH_NAME[r] for r in YH_ORDER if r in data["cols"]))
    build_summary(res, opt)
    print("\n已生成：")
    print(f"  {x1}")
    print("    优惠自查表（逐年度三项条件、减免、加计、扣减，问题行标红标黄）+ 口径")
    print(f"  {x2}")
    print("    可享清单（每项优惠：能不能享、怎么算、要准备什么材料）")
    print(f"  {x3}")
    print("    风险清单（✘ 必须改、⚠ 留意、· 看一眼）+ 统计")
    print("\n加计比例、残疾人工资、退役士兵定额可以改："
          "--rd-rate 100 --disabled-wage 6 --veteran-amount 6000。"
          "改完重跑一次，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    if not a.file:
        print("内置例子自检（税收优惠资质自查）")
        return selftest()
    data = load_file(a.file, a.sheet)
    opt = read_opts(a)
    res = analyze(data["rows"], opt)
    x1, x2, x3 = write_all(a, data, opt, res)
    print(f"体检：{data['f'].name}（工作表「{data['sheet']}」）　{len(data['rows'])} 行")
    print("认出 " + str(len(data["cols"])) + " 列："
          + "、".join(YH_NAME[r] for r in YH_ORDER if r in data["cols"]))
    build_summary(res, opt)
    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    print(f"\n✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    for p in res["problems"]:
        print(f"  {p['lv']} 第 {p['row']} 行　{p['item']}：{p['what']}")
        if p["fix"]:
            print(f"     怎么改：{p['fix']}")
    if not res["problems"]:
        print("  ✔ 没发现问题")
    print(f"\n三份表也一起出了：{x1.name}、{x2.name}、{x3.name}（在当前目录）")
    return 0


def _rec(row, year, staff, assets, taxable, industry, hightech, rd, disabled, veteran,
         credit, income=None):
    def d(x):
        return None if x is None else Decimal(str(x))

    return {"row": row, "raw_year": str(year), "year": parse_year(year),
            "industry": industry, "hightech_raw": hightech, "hightech": yes_no(hightech),
            "bad": [], "vals": {"staff": d(staff), "assets": d(assets), "taxable": d(taxable),
                                "rd": d(rd) if rd is not None else D0,
                                "disabled": d(disabled) if disabled is not None else D0,
                                "veteran": d(veteran) if veteran is not None else D0,
                                "credit": d(credit) if credit is not None else D0,
                                "income": d(income) if income is not None else None}}


def selftest():
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    opt = {"rd_rate": RD_RATE, "disabled_wage": DISABLED_WAGE, "veteran_amount": VETERAN_AMOUNT}

    print("\n例子 1：小型微利三项条件都满足")
    r = analyze([_rec(2, 2025, 280, 4800, 260, "软件开发", "是", 100, 3, 2, 50)], opt)
    x = r["rows"][0]
    ok(x["small"] and x["c_staff"] and x["c_asset"] and x["c_tax"],
       "从业 280 ≤300、资产 4,800 ≤5,000、所得 260 ≤300 → 是小型微利")
    ok(x["relief_save"] == Decimal("52.00"),
       f"减免 = 260 × 25% − 260 × 5% = {money(x['relief_save'])} 万元（应 52.00）")
    ok(x["tax_normal"] == Decimal("65.00"), f"正常税额 260 × 25% = {money(x['tax_normal'])} 万元")

    print("\n例子 2：三项条件逐项比（边界）")
    r2 = analyze([_rec(2, 2025, 300, 5000, 300, "批发", "否", 0, 0, 0, 0)], opt)
    ok(r2["rows"][0]["small"], "从业正好 300、资产正好 5,000、所得正好 300 → 仍满足")
    ok(r2["rows"][0]["relief_save"] == Decimal("60.00"), "所得 300 → 减免 60.00 万元")
    r2b = analyze([_rec(2, 2025, 301, 5000, 300, "批发", "否", 0, 0, 0, 0)], opt)
    ok(not r2b["rows"][0]["small"] and not r2b["rows"][0]["c_staff"], "从业 301 → 不满足")
    ok(any(p["item"] == "小微条件不满足" and "300 人" in p["what"] for p in r2b["problems"]),
       "不满足时报「小微条件不满足」，并说清是哪一项")
    r2c = analyze([_rec(2, 2025, 280, 5001, 300, "批发", "否", 0, 0, 0, 0)], opt)
    ok(not r2c["rows"][0]["small"], "资产 5,001 万 → 不满足")
    r2d = analyze([_rec(2, 2025, 280, 4800, 301, "批发", "否", 0, 0, 0, 0)], opt)
    ok(not r2d["rows"][0]["small"], "所得 301 万 → 不满足")

    print("\n例子 3：研发费用加计 100%")
    ok(x["rd_add"] == Decimal("100.00"), f"研发 100 万 × 100% = 加计 {money(x['rd_add'])} 万元")
    ok(x["rd_save"] == Decimal("25.00"), f"加计 100 × 25% = 节税 {money(x['rd_save'])} 万元")
    r3 = analyze([_rec(2, 2025, 50, 1000, 100, "软件", "是", 100, 0, 0, 0)], {"rd_rate": Decimal("0.75"),
                                                                           "disabled_wage": DISABLED_WAGE,
                                                                           "veteran_amount": VETERAN_AMOUNT})
    ok(r3["rows"][0]["rd_add"] == Decimal("75.00"), "--rd-rate 75 → 加计 75.00 万元（可配）")

    print("\n例子 4：残疾人工资加计 100%")
    ok(x["dis_wage"] == Decimal("18.00"),
       f"残疾 3 人 × 6 万 = 工资 {money(x['dis_wage'])} 万元")
    ok(x["dis_add"] == Decimal("18.00"), "工资加计 100% = 18.00 万元")
    ok(x["dis_save"] == Decimal("4.50"), f"加计 18 × 25% = 节税 {money(x['dis_save'])} 万元")
    r4 = analyze([_rec(2, 2025, 50, 1000, 100, "软件", "是", 10, 2, 0, 0)], {"rd_rate": RD_RATE,
                                                                           "disabled_wage": Decimal("5"),
                                                                           "veteran_amount": VETERAN_AMOUNT})
    ok(r4["rows"][0]["dis_wage"] == Decimal("10.00"), "--disabled-wage 5 → 2 人 = 10.00 万元")

    print("\n例子 5：退役士兵定额扣减")
    ok(x["vet_cut"] == Decimal("12000.00"),
       f"2 人 × 6,000 元 = 扣减 {money(x['vet_cut'])} 元（直接抵减，不乘税率）")
    r5 = analyze([_rec(2, 2025, 50, 1000, 100, "软件", "是", 0, 0, 3, 0)],
                 {"rd_rate": RD_RATE, "disabled_wage": DISABLED_WAGE,
                  "veteran_amount": Decimal("9000")})
    ok(r5["rows"][0]["vet_cut"] == Decimal("27000.00"), "--veteran-amount 9000 → 3 人 = 27,000 元")

    print("\n例子 6：合计节税")
    ok(x["total_save"] == Decimal("82.70"),
       f"52.00 + 25.00 + 4.50 + 1.20 = {money(x['total_save'])} 万元（应 82.70）")

    print("\n例子 7：留抵退税只给条件提示，不算金额")
    ok(any(p["item"] == "留抵退税" and p["lv"] == "·" and "信用" in p["fix"] for p in r["problems"]),
       "留抵 50 万 → · 提示（信用 A/B、36 个月无违规、无欠税），不给金额")
    ok(x["total_save"] == Decimal("82.70"), "留抵税额不进节税合计")

    print("\n例子 8：风险自查")
    r8 = analyze([_rec(2, 2025, 0, 4800, 260, "", "否", 0, -1, 0, -5)], opt)
    items8 = [p["item"] for p in r8["problems"]]
    ok("人数为 0" in items8, "从业人数 0 → 报 ⚠")
    ok("行业为空" in items8, "行业空 → 报 ⚠")
    ok("数值为负" in items8, "残疾人 −1、留抵 −5 → 报负数")
    r8b = analyze([_rec(2, "", 280, 4800, 260, "软件", "否", 100, 0, 0, 0),
                   _rec(3, 2025, 280, 4800, 260, "软件", "否", 100, 0, 0, 0),
                   _rec(4, 2025, 300, 4800, 260, "软件", "否", 100, 0, 0, 0)], opt)
    ok(any(p["item"] == "年度缺失" and p["row"] == 2 for p in r8b["problems"]), "年度空 → 报 ✘")
    dup = [p for p in r8b["problems"] if p["item"] == "年度重复"]
    ok(len(dup) == 1 and dup[0]["row"] == 4,
       f"第二个 2025 年度（第 4 行）→ 报 1 条重复，指到第 4 行（实际 {len(dup)} 条）")
    r8c = analyze([_rec(2, 2025, 280, 4800, 80, "软件", "是", 150, 0, 0, 0)], opt)
    ok(any(p["item"] == "研发费异常" for p in r8c["problems"]),
       "研发费 150 万 > 应纳税所得 80 万 → 报 ⚠ 研发费异常")
    r8d = analyze([_rec(2, 2025, 280, 4800, 80, "软件", "是", 150, 0, 0, 0, income=120)], opt)
    ok(any(p["item"] == "研发费异常" and "营业收入" in p["what"] for p in r8d["problems"]),
       "有营业收入列时按营业收入判断（150 > 120）")

    print("\n例子 9：亏损年度")
    r9 = analyze([_rec(2, 2025, 280, 4800, -20, "软件", "否", 30, 0, 0, 0)], opt)
    ok(not r9["rows"][0]["small"], "应纳税所得 −20 万（亏损）→ 不算小微")
    ok(any(p["item"] == "数值为负" and p["lv"] == "⚠" for p in r9["problems"]),
       "亏损报 ⚠（不算 ✘）")
    ok(r9["rows"][0]["rd_save"] == Decimal("7.50"), "亏损年度研发加计额照样列出（30 × 25% = 7.50）")

    print("\n例子 10：参数容错")
    ok(rate_arg("100", RD_RATE, "-") == Decimal("1.00"), "--rd-rate 100 → 100%")
    ok(rate_arg("0.5", RD_RATE, "-") == Decimal("0.5"), "--rd-rate 0.5 → 50%")
    try:
        rate_arg("abc", RD_RATE, "--rd-rate")
        ok(False, "参数不是数字要报错")
    except hk.UserError:
        ok(True, "参数不是数字 → 中文报错")

    print("\n例子 11：三份 Excel 真的写得出来")
    import tempfile
    with tempfile.TemporaryDirectory() as td:
        data = {"f": Path("企业情况.xlsx"), "sheet": "企业情况", "rows": r["rows"],
                "cols": {k: i for i, k in enumerate(YH_ORDER)}}
        x1, x2, x3 = write_all(type("A", (), {"out_dir": td})(), data, opt, r)
        sizes = [p.stat().st_size for p in (x1, x2, x3)]
        ok(all(s > 4000 for s in sizes), f"优惠自查表/可享清单/风险清单 都写出内容（{sizes} 字节）")
        n2 = hk.new_path(Path(td) / "风险清单.xlsx")
        ok(n2.name == "风险清单_2.xlsx", f"同名再加一次 → {n2.name}")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：小微三条件（含 300/5000/300 边界）、减免 52 万、研发加计（可配）、"
          "残疾人工资加计（可配）、退役士兵扣减（可配）、合计节税、留抵只提示、负数、人数 0、"
          "行业空、年度缺失/重复、研发费异常、亏损年度、参数容错、三份表输出都对。")
    return 0


SAMPLE_ROWS = [
    # (年度, 从业人数, 资产总额万, 应纳税所得万, 行业, 高新, 研发费万, 残疾人数, 退役士兵, 留抵万)
    (2023, 300, 5000, 300, "软件开发", "是", 120, 4, 3, 20),
    (2024, 320, 5600, 280, "批发零售", "否", 60, 2, 1, 0),
    (2025, 280, 4800, 260, "软件开发", "是", 100, 3, 2, 50),
    (2025, 290, 4900, 240, "软件开发", "是", 90, 3, 2, 30),
    (2026, 0, 4600, 80, "", "否", 150, 0, 0, -5),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "企业情况.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "企业情况.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "企业情况"
    ws["A1"] = "企业情况（示例，数字是编的）：一行 = 一个年度"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["年度", "从业人数", "资产总额万元", "应纳税所得额万元", "行业", "是否高新技术",
            "研发费用万元", "残疾人职工数", "退役士兵数", "留抵税额万元"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE_ROWS, 4):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j in (3, 4, 7, 10):
                c.number_format = "#,##0.00"
    for j, w in enumerate([8, 10, 13, 15, 14, 12, 12, 12, 11, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "5 行，2023–2026 年度；金额单位万元，人数单位人。",
        "2023：从业 300、资产 5,000、所得 300，三项正好卡在上限，仍算小微。",
        "2024：从业 320、资产 5,600 → 两项超限，不满足小微（小微条件不满足）。",
        "2025：三项都在范围内，可享小微减免、研发加计、残疾人加计、退役士兵扣减、留抵提示。",
        "2025 重复：第 5 行又是一个 2025 年度（年度重复）。",
        "2026：从业人数 0（人数为 0）、行业空着（行业为空）、研发费 150 大于应纳税所得 80",
        "（研发费异常）、留抵税额 −5（数值为负）。",
        "",
        "手算核对（2025 年度）：",
        "小型微利：从业 280 ≤300、资产 4,800 ≤5,000、所得 260 ≤300 → 满足；",
        "  正常税额 260 × 25% = 65.00 万，小微实缴 260 × 5% = 13.00 万，减免 52.00 万。",
        "研发加计：100 × 100% = 100.00 万，× 25% = 节税 25.00 万。",
        "残疾人工资：3 人 × 6 万 = 18.00 万，加计 100% = 18.00 万，× 25% = 节税 4.50 万。",
        "退役士兵：2 人 × 6,000 元 = 12,000 元抵减（折 1.20 万）。",
        "2025 年度合计节税 = 52.00 + 25.00 + 4.50 + 1.20 = 82.70 万。",
        "2023 年度：减免 300 × 20% = 60.00 万；研发 120 → 节税 30.00 万；残疾 4 人 → 24.00 万 ×",
        "  25% = 6.00 万；退役 3 人 × 6,000 = 18,000 元；合计 96.00 + 1.80 = 97.80 万。",
        "2024 年度：不算小微；研发 60 → 15.00 万；残疾 2 人 → 12.00 万 × 25% = 3.00 万；",
        "  退役 1 人 6,000 元；合计 18.00 + 0.60 = 18.60 万。",
        "",
        "第 4 次数据行（第二个 2025）也算进来：减免 240 × 20% = 48.00 万，研发 90 → 22.50 万，",
        "残疾 3 人 → 4.50 万，退役 2 人 → 1.20 万，合计 76.20 万。",
        "2026 年度：不算小微（从业 0 人）；研发 150 → 37.50 万；其余 0；合计 37.50 万。",
        "全表合计节税 = 97.80 + 18.60 + 82.70 + 76.20 + 37.50 = 312.80 万。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 100

    wb.save(str(out))
    print(f"已存：{out}")
    print("5 行年度数据，含三项卡上限、条件不满足、年度重复、人数 0、行业空、研发费异常、负数。")
    print("\n接着跑：check 企业情况.xlsx　或　audit 企业情况.xlsx")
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
    p = argparse.ArgumentParser(prog="yh.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("audit", help="主命令：出优惠自查表、可享清单、风险清单三份 Excel")
    c.add_argument("file", help="企业情况表（xlsx/csv：年度、从业人数、资产总额万元、"
                                "应纳税所得额万元、行业、是否高新技术、研发费用万元、残疾人职工数、"
                                "退役士兵数、留抵税额万元）")
    c.add_argument("--sheet", help="企业情况在 Excel 的第几张表")
    c.add_argument("--rd-rate", help="研发费用加计比例（百分数），默认 100")
    c.add_argument("--disabled-wage", help="残疾人工资（万元/人/年），默认 6")
    c.add_argument("--veteran-amount", help="退役士兵定额扣减（元/人/年），默认 6000")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件=内置例子自检；带文件=体检并列出问题")
    c.add_argument("file", nargs="?", help="企业情况表（给了就体检）")
    c.add_argument("--sheet")
    c.add_argument("--rd-rate")
    c.add_argument("--disabled-wage")
    c.add_argument("--veteran-amount")
    c.add_argument("--out-dir", help="体检时三份表出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造示例 企业情况.xlsx（5 行，含问题）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"audit": cmd_audit, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
