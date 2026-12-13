"""质保金台账：读项目质保金清单（项目号、客户、合同额、质保金比例、质保金金额、质保开始日、
质保结束日、退还条件、已退金额、最后退还日）和可选的回款记录（项目号、日期、金额、类型），
算质保金应收、已退、未退、到期未退天数，按客户和年度汇总，分三档提醒（N 天内到期、已到期未退、
逾期超过 N 天），查已退超额、日期倒挂、比例异常、退还条件为空、回款对不上；
出质保金台账 Excel、到期提醒 Excel 和按客户生成的催办函 Word。全部在本机算，不联网、不调模型。"""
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

DISCLAIM = ("质保金台账只按表里的数算：合同额、质保金比例、已退金额以合同和财务账面为准；"
            "退还条件能不能满足要按合同条款和验收资料判断，本技能不替你下结论。")

SOON_DAYS = 60      # 多少天内到期要提醒
OVERDUE_DAYS = 90   # 逾期超过多少天算重点
MAX_RATE = Decimal("10")   # 质保金比例上限（%），超过就提醒
CENT = Decimal("0.01")

# ---------- 表头 ----------

PROJ_ALIASES = {
    "no": ("项目号", "项目编号", "项目代码", "合同号", "合同编号", "项目"),
    "customer": ("客户", "客户名称", "客户单位", "甲方", "甲方名称", "业主", "业主单位"),
    "contract": ("合同额", "合同金额", "合同总额", "合同价款", "合同价", "合同总价"),
    "rate": ("质保金比例", "质量保证金比例", "质保比例", "质保金比率", "保证金比例", "比例"),
    "dep": ("质保金金额", "质保金", "质量保证金", "质保金额", "保证金金额", "质保金总额"),
    "start": ("质保开始日", "质保起始日", "质保开始日期", "质保期开始", "开始日期", "质保起"),
    "end": ("质保结束日", "质保到期日", "质保截止日", "质保期满日", "结束日期", "质保止"),
    "cond": ("退还条件", "退款条件", "返还条件", "退付条件", "质保金退还条件", "退还约定"),
    "refunded": ("已退金额", "已退还金额", "已退", "已返还金额", "累计已退", "已退款金额"),
    "last": ("最后退还日", "最后退款日", "最近退还日", "最后一次退还日", "末次退还日"),
    "note": ("备注", "说明"),
}
PROJ_ORDER = ["no", "customer", "contract", "rate", "dep", "start", "end",
              "cond", "refunded", "last", "note"]
PROJ_NAME = {"no": "项目号", "customer": "客户", "contract": "合同额", "rate": "质保金比例",
             "dep": "质保金金额", "start": "质保开始日", "end": "质保结束日",
             "cond": "退还条件", "refunded": "已退金额", "last": "最后退还日", "note": "备注"}

REC_ALIASES = {
    "no": ("项目号", "项目编号", "合同号", "合同编号", "项目"),
    "date": ("日期", "退款日期", "到账日期", "收款日期", "回款日期", "时间"),
    "amount": ("金额", "退款金额", "到账金额", "回款金额", "收款金额", "金额（元）"),
    "kind": ("类型", "款项类型", "款项", "收款类型", "回款类型", "款项性质"),
    "note": ("备注", "说明"),
}
REC_ORDER = ["no", "date", "amount", "kind", "note"]
REC_NAME = {"no": "项目号", "date": "日期", "amount": "金额", "kind": "类型", "note": "备注"}

KIND_REFUND = ("质保金退回", "质保金退还", "质保金", "退还质保金", "退回质保金")
KIND_ADV = ("预付款", "预付", "首付款")
KIND_PROG = ("进度款", "工程款", "结算款")

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)

BUCKET_ORDER = ["soon", "due", "over", "notdue", "closed", "zero", "bad"]
BUCKET_HINT = {
    "soon": "质保期快满了，提前准备退还申请和验收资料",
    "due": "质保期已满但钱没退回来，按合同催办",
    "over": "拖得久了，函件 + 电话 + 上门，必要时走法务",
    "notdue": "还在质保期内，按月看一次就行",
    "closed": "已退还完毕，留档备查",
    "zero": "比例是 0 或金额是 0，确认是不是不用留质保金",
    "bad": "日期或金额有问题，先补全再看提醒",
}


# ---------- 文本工具 ----------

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


def score_proj(cols):
    if "no" not in cols:
        return -1
    if "contract" not in cols and "dep" not in cols:
        return -1
    return (len(cols) + (3 if "end" in cols else 0) + (2 if "customer" in cols else 0)
            + (2 if "refunded" in cols else 0) + (1 if "cond" in cols else 0))


def score_rec(cols):
    if "no" not in cols or "amount" not in cols:
        return -1
    if "date" not in cols and "kind" not in cols:
        return -1
    return len(cols) + (2 if "date" in cols else 0) + (2 if "kind" in cols else 0)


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


def parse_rate(v):
    """比例统一换成百分数：5、5%、0.05 都算 5（%）；空返回 None。"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float, Decimal)):
        x = Decimal(str(v))
    else:
        s = str(v).strip().replace("％", "%").replace(" ", "")
        s = s.replace("百分之", "").rstrip("%").rstrip("个点")
        if not s:
            return None
        try:
            x = Decimal(s)
        except InvalidOperation:
            return None
    if x < 0:
        return None
    return x if x > 1 else x * 100


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(CENT, rounding=ROUND_HALF_UP)


def dsum(xs):
    t = Decimal("0")
    for x in xs:
        if x is not None:
            t += x
    return q(t)


def money(x):
    if x is None:
        return "—"
    return f"{x:,.2f}"


def fmt_d(d):
    return d.isoformat() if d else ""


def pct(x):
    if x is None:
        return "—"
    return f"{x.normalize():f}%"


# ---------- 解析 ----------

def cell(r, cols, role):
    i = cols.get(role)
    if i is None or i >= len(r):
        return None
    return r[i]


def s_of(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).replace(" ", " ").strip()


def parse_projects(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(s_of(x) for x in r):
            continue
        no = s_of(cell(r, cols, "no"))
        dep_raw = to_dec(cell(r, cols, "dep"))
        out.append({
            "row": i + 1, "no": no,
            "customer": s_of(cell(r, cols, "customer")),
            "contract": to_dec(cell(r, cols, "contract")),
            "rate": parse_rate(cell(r, cols, "rate")),
            "dep_raw": dep_raw,
            "start": parse_date(cell(r, cols, "start")),
            "end": parse_date(cell(r, cols, "end")),
            "cond": s_of(cell(r, cols, "cond")),
            "refunded": to_dec(cell(r, cols, "refunded")),
            "last": parse_date(cell(r, cols, "last")),
            "note": s_of(cell(r, cols, "note")),
            "raw": {"contract": cell(r, cols, "contract"),
                    "rate": cell(r, cols, "rate"),
                    "start": cell(r, cols, "start"),
                    "end": cell(r, cols, "end")},
        })
    return out


def parse_receipts(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(s_of(x) for x in r):
            continue
        kind = s_of(cell(r, cols, "kind"))
        out.append({"row": i + 1, "no": s_of(cell(r, cols, "no")),
                    "date": parse_date(cell(r, cols, "date")),
                    "amount": to_dec(cell(r, cols, "amount")),
                    "kind": kind, "note": s_of(cell(r, cols, "note"))})
    return out


def is_refund_kind(kind):
    k = norm(kind)
    if not k:
        return False
    return any(norm(x) in k for x in KIND_REFUND)


def kind_group(kind):
    k = norm(kind)
    if is_refund_kind(kind):
        return "质保金退回"
    if any(norm(x) in k for x in KIND_ADV):
        return "预付款"
    if any(norm(x) in k for x in KIND_PROG):
        return "进度款"
    return "其他"


# ---------- 计算 ----------

def analyze(projects, receipts, today, soon_days=SOON_DAYS, overdue_days=OVERDUE_DAYS,
            max_rate=MAX_RATE, company="看合同"):
    labels = {
        "soon": f"{soon_days} 天内到期",
        "due": "已到期未退",
        "over": f"已逾期超过 {overdue_days} 天",
        "notdue": "未到期",
        "closed": "已结清",
        "zero": "无需退还",
        "bad": "数据待核",
    }
    rows = []
    problems = []

    def add(lv, who, row, what, fix):
        problems.append({"lv": lv, "who": who, "row": row, "what": what, "fix": fix})

    # 回款记录按项目号汇总（只看质保金退回）
    rec_ref, rec_all = {}, {}
    for r in receipts or []:
        if not r["no"] or r["amount"] is None:
            continue
        rec_all.setdefault(r["no"], []).append(r)
        g = kind_group(r["kind"])
        if g == "质保金退回":
            rec_ref[r["no"]] = rec_ref.get(r["no"], Decimal("0")) + r["amount"]

    seen = {}
    for p in projects:
        who = p["no"] or p["customer"] or "（没写项目号）"
        dep = p["dep_raw"]
        calc = None
        if p["contract"] is not None and p["rate"] is not None:
            calc = q(p["contract"] * p["rate"] / Decimal("100"))
        if dep is None:
            dep = calc
        refunded = p["refunded"] if p["refunded"] is not None else Decimal("0")
        refunded = q(refunded)
        unpaid = Decimal("0")
        overdue_days_n = None
        bucket = "bad"

        if not p["no"]:
            add("⚠", who, p["row"], "项目号空着", "补上项目号或合同号：按客户、按年度汇总和催办函都靠它认项目")
        elif p["no"] in seen:
            add("⚠", who, p["row"],
                f"项目号「{p['no']}」重复（第一次在第 {seen[p['no']]} 行）",
                "一个项目一行：同一个项目分几次退质保金的，在「已退金额」里写累计数，别再开一行")
        else:
            seen[p["no"]] = p["row"]
        if not p["customer"]:
            add("⚠", who, p["row"], "客户空着", "补上客户名称：催办函按客户出，没客户名发不出去")

        if p["contract"] is None:
            add("✘", who, p["row"],
                f"合同额认不出：{s_of(p['raw']['contract']) or '（空）'}",
                "合同额写数字（2000000 或 2,000,000.00）；质保金金额有填的话合同额也补上，"
                "不然没法核对比例")
        elif p["contract"] <= 0:
            add("✘", who, p["row"], f"合同额是 {money(p['contract'])}，不是正数",
                "合同额一律写正数；负数会把质保金算反")

        if dep is None:
            add("✘", who, p["row"], "质保金金额算不出来：合同额和质保金比例都没填明白",
                "要么直接填质保金金额，要么填合同额 + 质保金比例（如 5% 或 0.05）")
        if p["rate"] is None:
            if p["dep_raw"] is None:
                add("✘", who, p["row"], "质保金比例认不出",
                    "比例写 5%、5 或 0.05 都行；空着就没法按合同额算质保金")
            else:
                add("·", who, p["row"], "质保金比例空着（金额是直接填的）",
                    "有合同的话把比例补上，方便核对金额对不对")
        else:
            if p["rate"] == 0:
                add("⚠", who, p["row"], "质保金比例是 0%",
                    "确认是不是真的不收质保金（政府项目、小额合同常见）；比例写成 0 就不会算未退金额")
            elif p["rate"] > max_rate:
                add("⚠", who, p["row"],
                    f"质保金比例 {pct(p['rate'])} 超过 {pct(max_rate)}",
                    f"工程类质保金一般不超过结算价的 3%–5%，货物类也少见超过 {pct(max_rate)}；"
                    "确认是不是把履约保证金、保证金合计写进来了，或者比例填错了")

        if p["dep_raw"] is not None and calc is not None and p["dep_raw"] != calc:
            diff = q(p["dep_raw"] - calc)
            if abs(diff) > Decimal("1"):
                add("⚠", who, p["row"],
                    f"手填质保金 {money(p['dep_raw'])} 和 合同额×比例 算出的 {money(calc)} 差 {money(diff)}",
                    "按合同约定为准：合同写的是固定金额就按金额，写的是比例就按比例算；"
                    "差得多说明合同额或比例抄错了")

        if p["start"] is None or p["end"] is None:
            add("✘", who, p["row"],
                "质保开始日或结束日认不出："
                f"{s_of(p['raw']['start']) or '（空）'} / {s_of(p['raw']['end']) or '（空）'}",
                "日期写 2026-12-05、2026/12/5、2026年12月5日 或 Excel 日期；"
                "没有这两个日子就排不出到期提醒")
        elif p["end"] < p["start"]:
            add("✘", who, p["row"],
                f"质保结束日 {fmt_d(p['end'])} 早于开始日 {fmt_d(p['start'])}",
                "质保期是从验收合格之日起算的，结束日一定在开始日之后；"
                "多半是年份或月份抄错了，改过来再跑")

        if not p["cond"]:
            add("⚠", who, p["row"], "退还条件空着",
                "写上合同里的退还条件（如：质保期满且无质量问题、提交退还申请后 30 日内退还）；"
                "没写条件，到期了也不一定退得回来")

        if dep is not None and dep > 0 and refunded > dep:
            add("✘", who, p["row"],
                f"已退 {money(refunded)} 超过质保金 {money(dep)}（多退 {money(q(refunded - dep))}）",
                "核对是不是把别的款项记成质保金退回了，或者质保金金额少算了；"
                "未退金额按 0 算，多退的钱要单独查")

        if p["no"] and p["no"] in rec_ref and dep is not None:
            got = q(rec_ref[p["no"]])
            if got != refunded:
                add("⚠", who, p["row"],
                    f"回款记录里质保金退回合计 {money(got)}，项目表已退金额 {money(refunded)}，"
                    f"差 {money(q(refunded - got))}",
                    "两边对一下：以银行到账为准改已退金额；回款记录缺行的补上，"
                    "不然催办函上的数会被人当场问住")
        if p["no"] and rec_all.get(p["no"]) and not any(is_refund_kind(r["kind"])
                                                       for r in rec_all[p["no"]]):
            pass

        # 分档
        if dep is None:
            bucket = "bad"
        elif dep == 0:
            bucket = "zero"
        elif refunded >= dep:
            bucket, unpaid = "closed", Decimal("0")
        elif p["start"] is None or p["end"] is None or p["end"] < p["start"]:
            bucket = "bad"
            unpaid = q(max(dep - refunded, Decimal("0")))
        elif p["end"] > today:
            unpaid = q(dep - refunded)
            bucket = "soon" if (p["end"] - today).days <= soon_days else "notdue"
        else:
            unpaid = q(dep - refunded)
            overdue_days_n = (today - p["end"]).days
            bucket = "over" if overdue_days_n > overdue_days else "due"

        if dep is not None and dep > 0 and refunded > dep:
            unpaid = Decimal("0")

        rows.append({
            **p, "dep": q(dep) if dep is not None else None,
            "dep_src": "填写" if p["dep_raw"] is not None else ("算出" if calc is not None else "缺"),
            "admin": q(calc) if calc is not None else None,
            "refunded": refunded, "unpaid": unpaid,
            "overdue": overdue_days_n, "bucket": bucket,
            "to_end": (p["end"] - today).days if p["end"] and p["end"] > today else None,
        })

    for no, rs in rec_all.items():
        if projects and no not in {p["no"] for p in projects}:
            add("⚠", "回款记录", rs[0]["row"],
                f"回款记录里的项目号「{no}」在项目表里找不到",
                "核对项目号是不是抄错了；项目表漏了这个项目的补上，不然这笔质保金退在哪都对不上")

    counts, amounts = {}, {}
    for k in BUCKET_ORDER:
        counts[k] = 0
        amounts[k] = Decimal("0")
    for e in rows:
        counts[e["bucket"]] += 1
        if e["unpaid"]:
            amounts[e["bucket"]] += e["unpaid"]
    amounts = {k: q(v) for k, v in amounts.items()}

    by_customer, by_year = {}, {}
    for e in rows:
        c = e["customer"] or "（没写客户）"
        d = by_customer.setdefault(c, {"n": 0, "contract": Decimal("0"), "dep": Decimal("0"),
                                       "refunded": Decimal("0"), "unpaid": Decimal("0"),
                                       "overdue": Decimal("0"), "bad": 0})
        d["n"] += 1
        d["contract"] += e["contract"] or Decimal("0")
        d["dep"] += e["dep"] or Decimal("0")
        d["refunded"] += e["refunded"]
        d["unpaid"] += e["unpaid"]
        if e["bucket"] in ("due", "over"):
            d["overdue"] += e["unpaid"]
        elif e["bucket"] == "bad":
            d["bad"] += 1

        yr = str(e["end"].year) if e["end"] and e["start"] and e["end"] >= e["start"] else "待核"
        y = by_year.setdefault(yr, {"n": 0, "dep": Decimal("0"), "refunded": Decimal("0"),
                                    "unpaid": Decimal("0")})
        y["n"] += 1
        y["dep"] += e["dep"] or Decimal("0")
        y["refunded"] += e["refunded"]
        y["unpaid"] += e["unpaid"]

    for d in list(by_customer.values()) + list(by_year.values()):
        for k in ("contract", "dep", "refunded", "unpaid", "overdue"):
            if k in d:
                d[k] = q(d[k])

    # 催办函：质保期已过、钱没退完的客户
    letters = {}
    for e in rows:
        if e["bucket"] not in ("due", "over") or not e["unpaid"]:
            continue
        L = letters.setdefault(e["customer"] or "（没写客户）",
                               {"customer": e["customer"] or "（没写客户）", "items": [],
                                "total": Decimal("0"), "maxdays": 0})
        L["items"].append(e)
        L["total"] += e["unpaid"]
        L["maxdays"] = max(L["maxdays"], e["overdue"] or 0)
    letters = sorted(letters.values(), key=lambda x: (-x["maxdays"], -x["total"]))
    for L in letters:
        L["total"] = q(L["total"])
        L["items"].sort(key=lambda e: -(e["overdue"] or 0))

    return {
        "rows": rows, "problems": problems, "counts": counts, "amounts": amounts,
        "labels": labels,
        "contract_total": dsum(e["contract"] for e in rows),
        "dep_total": dsum(e["dep"] for e in rows),
        "refunded_total": dsum(e["refunded"] for e in rows),
        "unpaid_total": dsum(e["unpaid"] for e in rows),
        "overdue_total": dsum(e["unpaid"] for e in rows if e["bucket"] in ("due", "over")),
        "by_customer": by_customer, "by_year": by_year,
        "letters": letters,
        "rec_rows": len(receipts or []),
        "today": today,
        "params": {"soon": soon_days, "over": overdue_days,
                   "max_rate": max_rate, "company": company},
    }


# ---------- 打印 ----------

def dw(s):
    return sum(2 if ord(ch) > 127 else 1 for ch in str(s))


def pad(s, n, right=False):
    s = str(s)
    gap = max(0, n - dw(s))
    return (" " * gap + s) if right else (s + " " * gap)


def print_table(head, rows):
    widths = [dw(h) for h in head]
    for r in rows:
        for i, c in enumerate(r):
            widths[i] = max(widths[i], dw(c))
    print("  " + "  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  " + "  ".join("-" * widths[i] for i in range(len(head))))
    for r in rows:
        print("  " + "  ".join(pad(c, widths[i], right=(i > 0 and _num(c)))
                               for i, c in enumerate(r)))


def _num(c):
    s = str(c).replace(",", "").replace("%", "").replace("—", "")
    try:
        Decimal(s)
        return True
    except Exception:  # noqa: BLE001
        return False


def build_summary(res, meta):
    labels = res["labels"]
    print(f"读表：{meta['src']}")
    print("认出 " + str(len(meta["cols"])) + " 列：" +
          "、".join(PROJ_NAME[r] for r in PROJ_ORDER if r in meta["cols"])
          + (f"；回款记录 {res['rec_rows']} 笔" if res["rec_rows"] else ""))

    print("\n一、总览")
    print(f"  项目 {len(res['rows'])} 个　合同额 {money(res['contract_total'])}　"
          f"质保金 {money(res['dep_total'])}　已退 {money(res['refunded_total'])}　"
          f"未退 {money(res['unpaid_total'])}")
    print(f"  逾期未退（质保期已满、钱没退完）{money(res['overdue_total'])}"
          f"　按 {meta['today']} 算")

    print("\n二、三档提醒")
    for k in ("soon", "due", "over"):
        print(f"  {pad(labels[k], 18)} {res['counts'][k]:>3} 笔　{money(res['amounts'][k]):>14}")
    other = [k for k in ("notdue", "closed", "zero", "bad") if res["counts"][k]]
    if other:
        print("  其他：" + "　".join(f"{labels[k]} {res['counts'][k]} 笔" for k in other))

    print("\n三、按客户")
    cs = sorted(res["by_customer"].items(), key=lambda x: (-x[1]["unpaid"], x[0]))
    print_table(["客户", "项目", "质保金", "已退", "未退", "逾期未退"],
                [[c, str(v["n"]), money(v["dep"]), money(v["refunded"]),
                  money(v["unpaid"]), money(v["overdue"])] for c, v in cs])

    print("\n四、按年度（质保期满的年度）")
    ys = sorted(res["by_year"].items(), key=lambda x: x[0])
    print_table(["年度", "项目", "质保金", "已退", "未退"],
                [[y, str(v["n"]), money(v["dep"]), money(v["refunded"]), money(v["unpaid"])]
                 for y, v in ys])

    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    print(f"\n五、数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    for p in res["problems"][:10]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where}　{p['what']}")
    if len(res["problems"]) > 10:
        print(f"  （还有 {len(res['problems']) - 10} 条，见台账的「异常清单」）")
    if not res["problems"]:
        print("  没发现问题。")


# ---------- Excel ----------

def _head(ws, row, head, fill, box, center, font):
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = font
        c.fill = fill
        c.alignment = center
        c.border = box


def _widths(ws, widths):
    from openpyxl.utils import get_column_letter
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def build_ledger(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    grey = PatternFill("solid", fgColor="EDEDED")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    def m(row):
        return float(row) if row is not None else None

    wb = Workbook()
    ws = wb.active
    ws.title = "总览"
    ws.append(["质保金台账（" + meta["today"] + "）"])
    ws["A1"].font = Font(bold=True, size=13)
    ws.append([meta["src"]])
    ws.append([DISCLAIM])
    ws.merge_cells("A2:J2")
    ws.merge_cells("A3:J3")
    ws.append([])
    head = ["指标", "数值", "说明"]
    _head(ws, 5, head, head_fill, box, center, Font(bold=True))
    items = [
        ("项目数", len(res["rows"]), "项目表里的行数"),
        ("合同额合计", m(res["contract_total"]), "所有项目的合同额加总"),
        ("质保金合计", m(res["dep_total"]), "按 质保金金额 或 合同额 × 比例 算"),
        ("已退合计", m(res["refunded_total"]), "项目表「已退金额」加总"),
        ("未退合计", m(res["unpaid_total"]), "= 质保金 − 已退（已退超额的行按 0 算）"),
        ("逾期未退", m(res["overdue_total"]), "质保期已满、钱没退完的部分，要催办"),
        (res["labels"]["soon"], res["counts"]["soon"], f"金额 {money(res['amounts']['soon'])}"),
        (res["labels"]["due"], res["counts"]["due"], f"金额 {money(res['amounts']['due'])}"),
        (res["labels"]["over"], res["counts"]["over"], f"金额 {money(res['amounts']['over'])}"),
        (res["labels"]["notdue"], res["counts"]["notdue"], "还在质保期内"),
        (res["labels"]["closed"], res["counts"]["closed"], "已退还完毕"),
        (res["labels"]["bad"], res["counts"]["bad"], "日期或金额有问题，先补全"),
        ("数据问题", len(res["problems"]),
         f"✘ {len([p for p in res['problems'] if p['lv'] == '✘'])} 条，"
         f"⚠ {len([p for p in res['problems'] if p['lv'] == '⚠'])} 条"),
    ]
    for name, val, note in items:
        ws.append([name, val, note])
        r = ws.max_row
        ws.cell(r, 2).alignment = Alignment(horizontal="right")
        if isinstance(val, float):
            ws.cell(r, 2).number_format = "#,##0.00"
        for j in range(1, 4):
            ws.cell(r, j).border = box
    _widths(ws, [22, 16, 52])

    # 明细
    ws2 = wb.create_sheet("明细")
    head = ["序号", "项目号", "客户", "合同额", "比例", "质保金金额", "金额来源",
            "质保开始日", "质保结束日", "退还条件", "已退金额", "未退金额",
            "到期未退天数", "状态", "备注"]
    ws2.append(["质保金明细（未退金额 = 质保金金额 − 已退金额；已退清标「已结清」）"])
    ws2["A1"].font = Font(bold=True, size=12)
    _head(ws2, 3, head, head_fill, box, center, Font(bold=True))
    for i, e in enumerate(res["rows"], 1):
        ws2.append([
            i, e["no"], e["customer"], m(e["contract"]),
            pct(e["rate"]) if e["rate"] is not None else "",
            m(e["dep"]), e["dep_src"], fmt_d(e["start"]), fmt_d(e["end"]),
            e["cond"], m(e["refunded"]), m(e["unpaid"]),
            e["overdue"] if e["bucket"] in ("due", "over") else None,
            ("已结清" if e["bucket"] == "closed" else res["labels"][e["bucket"]]),
            e["note"]])
        r = ws2.max_row
        for j in range(1, len(head) + 1):
            ws2.cell(r, j).border = box
        for j in (4, 6, 11, 12):
            ws2.cell(r, j).number_format = "#,##0.00"
        ws2.cell(r, 13).number_format = "0"
        if e["bucket"] == "over":
            for j in range(1, len(head) + 1):
                ws2.cell(r, j).fill = red
        elif e["bucket"] == "due":
            for j in range(1, len(head) + 1):
                ws2.cell(r, j).fill = yellow
        elif e["bucket"] == "closed":
            for j in range(1, len(head) + 1):
                ws2.cell(r, j).fill = green
        elif e["bucket"] == "bad":
            for j in range(1, len(head) + 1):
                ws2.cell(r, j).fill = grey
    tot = ws2.max_row + 1
    ws2.cell(tot, 1, "合计").font = Font(bold=True)
    ws2.cell(tot, 3, f"共 {len(res['rows'])} 个项目").font = Font(bold=True)
    ws2.cell(tot, 4, m(res["contract_total"])).number_format = "#,##0.00"
    ws2.cell(tot, 6, m(res["dep_total"])).number_format = "#,##0.00"
    ws2.cell(tot, 11, m(res["refunded_total"])).number_format = "#,##0.00"
    ws2.cell(tot, 12, m(res["unpaid_total"])).number_format = "#,##0.00"
    for j in range(1, len(head) + 1):
        ws2.cell(tot, j).font = Font(bold=True)
        ws2.cell(tot, j).fill = green
        ws2.cell(tot, j).border = box
    _widths(ws2, [6, 15, 22, 14, 8, 14, 9, 12, 12, 34, 12, 12, 11, 16, 18])
    ws2.freeze_panes = "C4"

    # 按客户
    ws3 = wb.create_sheet("按客户")
    head = ["客户", "项目数", "合同额", "质保金", "已退", "未退", "逾期未退", "数据待核"]
    ws3.append(["按客户汇总（按未退金额从大到小）"])
    ws3["A1"].font = Font(bold=True, size=12)
    _head(ws3, 3, head, head_fill, box, center, Font(bold=True))
    cs = sorted(res["by_customer"].items(), key=lambda x: (-x[1]["unpaid"], x[0]))
    for c, v in cs:
        ws3.append([c, v["n"], m(v["contract"]), m(v["dep"]), m(v["refunded"]),
                    m(v["unpaid"]), m(v["overdue"]), v["bad"]])
        for j in (3, 4, 5, 6, 7):
            ws3.cell(ws3.max_row, j).number_format = "#,##0.00"
    tot = ws3.max_row + 1
    ws3.append(["合计", sum(v["n"] for _, v in cs), m(res["contract_total"]), m(res["dep_total"]),
                m(res["refunded_total"]), m(res["unpaid_total"]), m(res["overdue_total"]),
                sum(v["bad"] for _, v in cs)])
    for j in range(1, len(head) + 1):
        ws3.cell(tot, j).font = Font(bold=True)
        ws3.cell(tot, j).fill = green
        ws3.cell(tot, j).border = box
        if j in (3, 4, 5, 6, 7):
            ws3.cell(tot, j).number_format = "#,##0.00"
    _widths(ws3, [24, 8, 15, 15, 14, 14, 14, 9])

    # 按年度
    ws4 = wb.create_sheet("按年度")
    head = ["年度（质保期满）", "项目数", "质保金", "已退", "未退"]
    ws4.append(["按年度汇总（年度 = 质保结束日的年份，还没满的是未来年度）"])
    ws4["A1"].font = Font(bold=True, size=12)
    _head(ws4, 3, head, head_fill, box, center, Font(bold=True))
    for y, v in sorted(res["by_year"].items(), key=lambda x: x[0]):
        ws4.append([y, v["n"], m(v["dep"]), m(v["refunded"]), m(v["unpaid"])])
        for j in (3, 4, 5):
            ws4.cell(ws4.max_row, j).number_format = "#,##0.00"
    tot = ws4.max_row + 1
    ws4.append(["合计", sum(v["n"] for v in res["by_year"].values()), m(res["dep_total"]),
                m(res["refunded_total"]), m(res["unpaid_total"])])
    for j in range(1, len(head) + 1):
        ws4.cell(tot, j).font = Font(bold=True)
        ws4.cell(tot, j).fill = green
        ws4.cell(tot, j).border = box
        if j in (3, 4, 5):
            ws4.cell(tot, j).number_format = "#,##0.00"
    _widths(ws4, [18, 9, 16, 16, 16])

    # 异常清单
    ws5 = wb.create_sheet("异常清单")
    head = ["级别", "项目", "行号", "问题", "怎么改"]
    ws5.append(["数据检查：✘ 必须改，⚠ 建议核对，· 看一眼"])
    ws5["A1"].font = Font(bold=True, size=12)
    _head(ws5, 3, head, head_fill, box, center, Font(bold=True))
    for p in res["problems"]:
        ws5.append([p["lv"], p["who"], p["row"] or "", p["what"], p["fix"]])
        r = ws5.max_row
        for j in range(1, len(head) + 1):
            ws5.cell(r, j).border = box
            ws5.cell(r, j).alignment = Alignment(vertical="top", wrap_text=(j in (4, 5)))
        if p["lv"] == "✘":
            ws5.cell(r, 1).fill = red
        elif p["lv"] == "⚠":
            ws5.cell(r, 1).fill = yellow
    if not res["problems"]:
        ws5.append(["", "", "", "没发现问题", ""])
    _widths(ws5, [6, 18, 7, 58, 62])

    wb.save(str(out))


def build_reminder(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")
    labels = res["labels"]

    wb = Workbook()
    ws = wb.active
    ws.title = "提醒汇总"
    ws.append(["质保金到期提醒（" + meta["today"] + "）"])
    ws["A1"].font = Font(bold=True, size=13)
    ws.append([f"口径：{labels['soon']}、{labels['due']}、{labels['over']} 三档；"
               "只算没退完的钱（未退金额 = 质保金 − 已退）"])
    ws.merge_cells("A2:E2")
    ws.append([])
    head = ["档位", "项目数", "未退金额", "该做什么"]
    _head(ws, 4, head, head_fill, box, center, Font(bold=True))
    for k in ("soon", "due", "over", "notdue", "closed", "bad"):
        ws.append([labels[k], res["counts"][k], float(res["amounts"][k]), BUCKET_HINT[k]])
        r = ws.max_row
        ws.cell(r, 3).number_format = "#,##0.00"
        for j in range(1, 5):
            ws.cell(r, j).border = box
        ws.cell(r, 4).alignment = Alignment(wrap_text=True, vertical="top")
        if k == "over":
            ws.cell(r, 1).fill = red
        elif k in ("due", "soon"):
            ws.cell(r, 1).fill = yellow
    _widths(ws, [20, 10, 16, 52])

    # 到期明细
    ws2 = wb.create_sheet("到期明细")
    head = ["序号", "档位", "项目号", "客户", "质保结束日", "剩余天数", "逾期天数",
            "质保金", "已退", "未退", "退还条件", "最后退还日"]
    ws2.append(["到期明细（快到期的排前面，逾期的按天数从多到少）"])
    ws2["A1"].font = Font(bold=True, size=12)
    _head(ws2, 3, head, head_fill, box, center, Font(bold=True))
    sel = [e for e in res["rows"] if e["bucket"] in ("soon", "due", "over")]
    sel.sort(key=lambda e: (0 if e["bucket"] in ("due", "over") else 1,
                            -(e["overdue"] or 0) if e["bucket"] in ("due", "over")
                            else (e["to_end"] if e["to_end"] is not None else 9999)))
    for i, e in enumerate(sel, 1):
        ws2.append([i, labels[e["bucket"]], e["no"], e["customer"], fmt_d(e["end"]),
                    e["to_end"], e["overdue"],
                    float(e["dep"] or 0), float(e["refunded"]), float(e["unpaid"]),
                    e["cond"], fmt_d(e["last"])])
        r = ws2.max_row
        for j in range(1, len(head) + 1):
            ws2.cell(r, j).border = box
        for j in (8, 9, 10):
            ws2.cell(r, j).number_format = "#,##0.00"
        if e["bucket"] == "over":
            for j in range(1, len(head) + 1):
                ws2.cell(r, j).fill = red
        elif e["bucket"] == "due":
            for j in range(1, len(head) + 1):
                ws2.cell(r, j).fill = yellow
    if not sel:
        ws2.append(["", "", "", "没有快到期的项目", "", "", "", "", "", "", "", ""])
    _widths(ws2, [6, 18, 15, 22, 12, 10, 10, 14, 12, 14, 34, 12])
    ws2.freeze_panes = "C4"

    # 催办清单
    ws3 = wb.create_sheet("催办清单")
    head = ["序号", "客户", "逾期项目数", "逾期未退金额", "最长逾期天数",
            "建议动作", "联系人", "电话", "跟进结果"]
    ws3.append(["催办清单（质保期已满、钱没退完的客户；跑完看「催办函.docx」直接发）"])
    ws3["A1"].font = Font(bold=True, size=12)
    _head(ws3, 3, head, head_fill, box, center, Font(bold=True))
    for i, L in enumerate(res["letters"], 1):
        if L["maxdays"] > meta["params"]["over"]:
            act = "发催办函 + 电话跟进 + 上门对账，仍不退还的报法务"
        elif L["maxdays"] > 30:
            act = "发催办函，约定具体退还日期并留书面记录"
        else:
            act = "电话/邮件提醒，催齐验收资料和退还申请"
        ws3.append([i, L["customer"], len(L["items"]), float(L["total"]), L["maxdays"],
                    act, "", "", ""])
        r = ws3.max_row
        for j in range(1, len(head) + 1):
            ws3.cell(r, j).border = box
        ws3.cell(r, 4).number_format = "#,##0.00"
        if L["maxdays"] > meta["params"]["over"]:
            ws3.cell(r, 5).fill = red
    if not res["letters"]:
        ws3.append(["", "没有要催办的客户", "", "", "", "", "", "", ""])
    _widths(ws3, [6, 24, 12, 16, 12, 46, 12, 16, 24])
    wb.save(str(out))


def build_letters(out, res, meta):
    try:
        from docx import Document
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.oxml.ns import qn
        from docx.shared import Pt
    except ImportError:
        raise hk.UserError("出催办函要 python-docx：pip install python-docx；"
                           "不想装就只用台账和到期提醒两个 Excel")
    if not res["letters"]:
        return 0

    doc = Document()
    try:
        st = doc.styles["Normal"]
        st.font.name = "宋体"
        st.font.size = Pt(10.5)
        st.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    except Exception:  # noqa: BLE001
        pass

    today = meta["today_d"]
    company = meta["params"]["company"] or "＿＿＿＿＿＿＿＿（我方单位名称）"
    for idx, L in enumerate(res["letters"]):
        if idx:
            doc.add_page_break()
        h = doc.add_paragraph()
        h.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = h.add_run("关于退还质量保证金的催办函")
        run.bold = True
        run.font.size = Pt(16)

        p = doc.add_paragraph()
        p.add_run(f"编号：ZBJ-{today:%Y%m%d}-{idx + 1:02d}　　致：{L['customer']}")

        p = doc.add_paragraph()
        p.add_run(f"{L['customer']}：")

        body = (f"　　贵我双方合作的下述项目，质量保证期已经届满，按合同约定应由我方提交退还申请、"
                f"贵方办理质量保证金退还。截至 {today.year} 年 {today.month} 月 {today.day} 日，"
                f"仍有 {len(L['items'])} 个项目、合计 {money(L['total'])} 元质量保证金未退还，"
                f"最长已逾期 {L['maxdays']} 天。明细如下：")
        doc.add_paragraph(body)

        cols = ["项目号", "质保期满日", "质保金（元）", "已退（元）", "未退（元）", "逾期天数"]
        table = doc.add_table(rows=1, cols=len(cols))
        try:
            table.style = "Table Grid"
        except Exception:  # noqa: BLE001
            pass
        for j, c in enumerate(cols):
            cell = table.rows[0].cells[j]
            cell.text = ""
            r0 = cell.paragraphs[0].add_run(c)
            r0.bold = True
        for e in L["items"]:
            cells = table.add_row().cells
            vals = [e["no"] or "—", fmt_d(e["end"]) or "—", money(e["dep"]),
                    money(e["refunded"]), money(e["unpaid"]), str(e["overdue"] or 0)]
            for j, v in enumerate(vals):
                cells[j].text = v

        doc.add_paragraph(
            "　　请贵方在收到本函后 10 个工作日内核对上述金额并办理退还手续；"
            "如对金额或退还条件有异议，请在同期内书面回复，我方将安排专人对接。"
            "逾期未处理的，我方将按合同约定继续主张权利。")
        doc.add_paragraph(
            "　　收款单位：＿＿＿＿＿＿＿＿＿＿　开户行：＿＿＿＿＿＿＿＿＿＿　账号：＿＿＿＿＿＿＿＿＿＿")
        doc.add_paragraph("　　联系人：＿＿＿＿＿＿＿＿　电话：＿＿＿＿＿＿＿＿　邮箱：＿＿＿＿＿＿＿＿")

        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p.add_run(company)
        p2 = doc.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p2.add_run(f"{today.year} 年 {today.month} 月 {today.day} 日")

    from docx.shared import Pt as _Pt  # noqa: F401
    doc.save(str(out))
    return len(res["letters"])


# ---------- 命令 ----------

def parse_common(a):
    today = parse_date(a.today) or date.today()
    soon = int(a.soon_days)
    over = int(a.overdue_days)
    mr = to_dec(a.max_rate)
    mr = MAX_RATE if mr is None else mr
    if soon < 0 or over < 0:
        raise hk.UserError("--soon-days 和 --overdue-days 要填正数天数")
    return today, soon, over, mr


def load_projects(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, a.sheet)
    pick = None
    for name, rows in sheets:
        hrow, cols, sc = find_header(rows, PROJ_ALIASES, PROJ_ORDER, score_proj)
        if sc > 0 and (pick is None or sc > pick[3]):
            pick = (name, rows, hrow, sc, cols)
    if pick is None:
        raise hk.UserError("没找到项目表：表头里要有「项目号」，还要有「合同额」或「质保金金额」；"
                           "表头放在前几行，别合并单元格")
    name, rows, hrow, _sc, cols = pick
    projects = parse_projects(rows, hrow, cols)
    return f, name, rows, cols, projects


def load_receipts(a, sheets, proj_name, projects):
    recs, src = [], ""
    if a.receipts:
        f2 = hk.need_file(a.receipts, ".xlsx", ".xlsm", ".csv")
        for name, rows in open_book(f2, None):
            hrow, cols, sc = find_header(rows, REC_ALIASES, REC_ORDER, score_rec)
            if sc > 0:
                recs = parse_receipts(rows, hrow, cols)
                src = f"{f2.name}（工作表「{name}」）"
                break
        if not src:
            raise hk.UserError(f"{f2.name} 里没找到回款记录：表头要有「项目号」「金额」，"
                               "最好再加「日期」「类型」")
        return recs, src
    for name, rows in sheets:
        if name == proj_name:
            continue
        hrow, cols, sc = find_header(rows, REC_ALIASES, REC_ORDER, score_rec)
        if sc > 0:
            got = parse_receipts(rows, hrow, cols)
            if got and len(got) >= 1:
                return got, f"{a.file}（工作表「{name}」）"
    return [], ""


def cmd_ledger(a):
    today, soon, over, mr = parse_common(a)
    f, name, rows, cols, projects = load_projects(a)
    if not projects:
        raise hk.UserError(f"「{name}」里只有表头，没有项目；先跑 sample 看看表该怎么填")
    recs, rec_src = load_receipts(a, open_book(f, None), name, projects)
    res = analyze(projects, recs, today, soon, over, mr, a.company or "")

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "质保金台账.xlsx")
    rem = hk.new_path(out_dir / "到期提醒.xlsx")
    src = f"{f.name}（工作表「{name}」）" + (f"；回款记录：{rec_src}" if rec_src else "")
    meta = {"today": today.isoformat(), "today_d": today, "src": src, "cols": cols,
            "params": res["params"]}
    build_ledger(xls, res, meta)
    build_reminder(rem, res, meta)
    letters = 0
    docx_path = None
    if res["letters"]:
        docx_path = hk.new_path(out_dir / "催办函.docx")
        letters = build_letters(docx_path, res, meta)

    build_summary(res, {"src": src, "cols": cols, "today": today.isoformat()})

    print("\n六、已生成")
    print(f"  {xls}")
    print("    5 张表：总览、明细（逐项未退金额和档位）、按客户、按年度、异常清单")
    print(f"  {rem}")
    print("    3 张表：提醒汇总、到期明细、催办清单（带联系人和跟进栏）")
    if docx_path:
        print(f"  {docx_path}")
        print(f"    按客户生成 {letters} 封催办函，联系人、电话、账号留了占位")
    else:
        print("  没有要催办的客户（质保期都还没满，或者都退完了），所以没出催办函。")
    print("\n改过表之后重新跑一次，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    """不带文件：内置小例子自检；带文件：把这批数据检查一遍，报问题清单。"""
    if getattr(a, "file", None):
        return check_file(a)
    print("内置例子自检（质保金台账）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    today = date(2026, 12, 6)
    D = Decimal

    def P(no, customer, contract, rate, dep, start, end, cond, refunded, row=0):
        return {"row": row, "no": no, "customer": customer,
                "contract": D(str(contract)) if contract is not None else None,
                "rate": D(str(rate)) if rate is not None else None,
                "dep_raw": D(str(dep)) if dep is not None else None,
                "start": start, "end": end, "cond": cond,
                "refunded": D(str(refunded)) if refunded is not None else None,
                "last": None, "note": "", "raw": {}}

    base = [
        P("HT-1", "甲公司", 2000000, 5, None, date(2023, 1, 1), date(2025, 11, 1),
          "质保期满无质量问题", 0, 3),
        P("HT-2", "甲公司", 1500000, 5, None, date(2023, 6, 1), date(2026, 5, 20),
          "质保期满无质量问题", 30000, 4),
        P("HT-3", "乙公司", 3000000, 10, 300000, date(2023, 6, 1), date(2026, 8, 8),
          "质保期满验收合格", 300000, 5),
        P("HT-4", "丙公司", 800000, 5, None, date(2024, 1, 1), date(2027, 1, 5),
          "质保期满无质量事故", 0, 6),
        P("HT-5", "丙公司", 1200000, 5, None, date(2024, 1, 1), date(2027, 6, 30),
          "质保期满结清尾款", 20000, 7),
    ]
    r = analyze(base, [], today, 60, 90, D("10"), "我司")

    print("\n例子 1：质保金金额按 合同额 × 比例 算")
    ok(r["rows"][0]["dep"] == D("100000.00"), "2000000 × 5% = 100,000.00（空金额按比例算）")
    ok(r["rows"][0]["unpaid"] == D("100000.00"), "未退 = 100,000 − 0 = 100,000.00")
    print("\n例子 2：已退一部分")
    ok(r["rows"][1]["unpaid"] == D("45000.00"), "75000 − 30000 = 45,000.00")
    print("\n例子 3：已退清标已结清")
    ok(r["rows"][2]["bucket"] == "closed" and r["rows"][2]["unpaid"] == D("0.00"),
       "300000 − 300000 = 0，状态「已结清」")
    print("\n例子 4：到期未退天数（今天 2026-12-06）")
    ok(r["rows"][0]["overdue"] == 400, f"2025-11-01 到 2026-12-06 = {r['rows'][0]['overdue']} 天（应 400）")
    ok(r["rows"][0]["bucket"] == "over", "400 天 > 90 天 → 「已逾期超过 90 天」")
    ok(r["rows"][1]["overdue"] == 200 and r["rows"][1]["bucket"] == "over",
       "2026-05-20 到 12-06 = 200 天 → 超过 90 天档")
    print("\n例子 5：三档提醒")
    ok(r["rows"][3]["bucket"] == "soon" and r["rows"][3]["to_end"] == 30,
       "2027-01-05 还有 30 天 → 「60 天内到期」")
    ok(r["counts"]["soon"] == 1 and r["counts"]["over"] == 2 and r["counts"]["closed"] == 1
       and r["counts"]["notdue"] == 1,
       f"档位计数：60 天内 1、逾期超 90 天 2、已结清 1、未到期 1（实得 "
       f"{r['counts']['soon']}/{r['counts']['over']}/{r['counts']['closed']}/"
       f"{r['counts']['notdue']}）")
    print("\n例子 6：汇总")
    ok(r["dep_total"] == D("575000.00"), f"质保金合计 {money(r['dep_total'])}（应 575,000.00）")
    ok(r["unpaid_total"] == D("225000.00"), f"未退合计 {money(r['unpaid_total'])}（应 225,000.00）")
    ok(r["overdue_total"] == D("145000.00"), f"逾期未退 {money(r['overdue_total'])}（应 145,000.00）")
    ok(r["by_customer"]["甲公司"]["unpaid"] == D("145000.00"), "按客户：甲公司未退 145,000.00")

    print("\n例子 7：已退超额、日期倒挂、比例异常、退还条件空")
    bad = [P("HT-6", "丁公司", 2200000, 5, None, date(2025, 1, 1), date(2026, 11, 6),
             "质保期满退还", 130000, 3),
           P("HT-7", "丁公司", 400000, 5, None, date(2027, 3, 1), date(2026, 8, 1),
             "质保期满退还", 0, 4),
           P("HT-8", "戊公司", 900000, 12, None, date(2025, 1, 1), date(2027, 12, 1),
             "", 0, 5),
           P("HT-9", "戊公司", 700000, 0, None, date(2025, 1, 1), date(2027, 3, 1),
             "质保期满退还", 0, 6)]
    r7 = analyze(bad, [], today, 60, 90, D("10"), "我司")
    texts = " ".join(p["what"] for p in r7["problems"])
    ok(any(p["lv"] == "✘" and "超过质保金" in p["what"] for p in r7["problems"]),
       "已退 130000 > 质保金 110000 → 报 ✘「超过质保金」")
    ok(r7["rows"][0]["unpaid"] == D("0.00"), "已退超额时未退按 0 算，不出负数")
    ok(any(p["lv"] == "✘" and "早于开始日" in p["what"] for p in r7["problems"]),
       "结束日早于开始日 → 报 ✘")
    ok(any(p["lv"] == "⚠" and "12%" in p["what"] and "超过" in p["what"] for p in r7["problems"]),
       "比例 12% > 10% → 报 ⚠")
    ok(any(p["lv"] == "⚠" and "0%" in p["what"] for p in r7["problems"]), "比例 0 → 报 ⚠")
    ok(any(p["lv"] == "⚠" and "退还条件空着" in p["what"] for p in r7["problems"]),
       "退还条件为空 → 报 ⚠")
    ok(getattr(r7, "__len__", None) is not None and "比例" in texts, "检查项跑全了")

    print("\n例子 8：回款记录对不上")
    recs = [{"row": 2, "no": "HT-1", "date": today, "amount": D("60000"),
             "kind": "质保金退回", "note": ""},
            {"row": 3, "no": "HT-9", "date": today, "amount": D("10000"),
             "kind": "预付款", "note": ""}]
    r8 = analyze(base, recs, today, 60, 90, D("10"), "我司")
    ok(any("回款记录里质保金退回合计" in p["what"] for p in r8["problems"]),
       "回款 60,000 ≠ 已退 0 → 报 ⚠ 金额对不上")
    ok(any("在项目表里找不到" in p["what"] for p in r8["problems"]),
       "回款里出现项目表没有的项目号 → 报 ⚠")
    ok(r8["rec_rows"] == 2, "回款记录读进 2 笔")

    print("\n例子 9：比例写法（5 / 5% / 0.05 都是 5）")
    ok(parse_rate("5") == D("5") and parse_rate("5%") == D("5") and parse_rate("0.05") == D("5"),
       "5、5%、0.05 都解析成 5（%）")
    ok(parse_rate("10%") == D("10") and parse_rate(None) is None, "10% → 10；空 → None")

    print("\n例子 10：催办函按客户生成")
    ok(len(r["letters"]) == 1 and r["letters"][0]["customer"] == "甲公司",
       "只有甲公司质保期已过且没退完 → 1 封催办函")
    ok(r["letters"][0]["total"] == D("145000.00"), "催办金额 = 100,000 + 45,000 = 145,000.00")

    print("\n例子 11：手填金额和算出金额差得多")
    r11 = analyze([P("HT-10", "己公司", 1000000, 5, 40000, date(2024, 1, 1),
                     date(2027, 1, 1), "质保期满退还", 0, 3)], [], today, 60, 90, D("10"))
    ok(any("算出的" in p["what"] for p in r11["problems"]),
       "手填 40,000 vs 算 50,000 → 报 ⚠ 差 10,000")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：比例算金额、未退、结清、到期天数、三档提醒、汇总、超额、日期倒挂、"
          "比例异常、退还条件、回款对账、催办函都对。")
    return 0


def check_file(a):
    today, soon, over, mr = parse_common(a)
    f, name, rows, cols, projects = load_projects(a)
    recs, rec_src = load_receipts(a, open_book(f, None), name, projects)
    res = analyze(projects, recs, today, soon, over, mr, a.company or "")
    p = res["problems"]
    bad = [x for x in p if x["lv"] == "✘"]
    warn = [x for x in p if x["lv"] == "⚠"]
    info = [x for x in p if x["lv"] == "·"]
    print(f"检查：{f.name}（工作表「{name}」）{len(projects)} 个项目"
          + (f"，回款 {len(recs)} 笔（{rec_src}）" if recs else ""))
    print(f"✘ {len(bad)} 条　⚠ {len(warn)} 条　· {len(info)} 条，共 {len(p)} 条\n")
    for x in p:
        where = f"第 {x['row']} 行" if x["row"] else "汇总"
        print(f"  {x['lv']} {where}　{x['who']}：{x['what']}")
        print(f"      → {x['fix']}")
    if not p:
        print("  没发现问题。")
    print(f"\n汇总：质保金 {money(res['dep_total'])}　已退 {money(res['refunded_total'])}　"
          f"未退 {money(res['unpaid_total'])}　逾期未退 {money(res['overdue_total'])}")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = parse_date(a.today) or date.today()

    def d(n):
        return today + timedelta(days=int(n))

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "质保金项目.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "质保金项目.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()

    ws = wb.active
    ws.title = "质保金项目"
    ws["A1"] = "项目质保金清单（示例，数字是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = ("12 个项目覆盖：未到期、60 天内到期、已到期未退、逾期超 90 天、已结清、"
                "比例异常、已退超额、日期倒挂。质保金金额空着的按 合同额 × 比例 算。")
    ws.merge_cells("A2:J2")
    head = ["项目号", "客户", "合同额", "质保金比例", "质保金金额", "质保开始日", "质保结束日",
            "退还条件", "已退金额", "最后退还日", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    rows = [
        ("HT-2023-011", "华东建设集团", 2000000, "5%", None, d(-760), d(-400),
         "质保期满、无质量问题并提交退还申请", 0, None, "逾期最久的一笔"),
        ("HT-2023-012", "华东建设集团", 1500000, "0.05", None, d(-560), d(-200),
         "质保期满无质量问题", 30000, d(-150), "分两次退，先退 3 万"),
        ("HT-2023-013", "北方能源", 3000000, "10%", 300000, d(-480), d(-120),
         "质保期满验收合格", 300000, d(-115), "已退清"),
        ("HT-2024-001", "北方能源", 800000, "5%", None, d(-365), d(30),
         "质保期满且无质量事故", 0, None, "还有一个月到期"),
        ("HT-2024-002", "南方水务", 1200000, "5%", None, d(-330), d(55),
         "质保期满并结清尾款", 20000, d(-100), "快到期的"),
        ("HT-2024-003", "南方水务", 600000, "3%", None, d(-200), d(200),
         "质保期满无索赔", 0, None, ""),
        ("HT-2024-004", "西部交通", 5000000, "10%", 500000, d(-425), d(-60),
         "质保期满并提交竣工验收资料", 200000, d(-180), "回款记录只记了 18 万"),
        ("HT-2024-005", "西部交通", 900000, "12%", 108000, d(-300), d(400),
         "质保期满无质量问题", 0, None, "比例 12%，超上限"),
        ("HT-2025-001", "中部机械", 2200000, "5%", None, d(-150), d(-30),
         "质保期满退还", 130000, d(-40), "已退超过质保金"),
        ("HT-2025-002", "中部机械", 700000, "0%", None, d(-100), d(100),
         "质保期满退还", 0, None, "比例 0"),
        ("HT-2025-003", "东部电子", 1800000, "5%", None, d(-700), d(-10),
         "", 0, None, "退还条件空着"),
        ("HT-2025-004", "东部电子", 400000, "5%", None, d(100), d(-100),
         "质保期满退还", 0, None, "结束日早于开始日"),
    ]
    for i, r in enumerate(rows, 5):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j in (6, 7, 10):
                c.number_format = "yyyy-mm-dd"
            if j in (3, 5, 9):
                c.number_format = "#,##0.00"
    for j, w in enumerate([15, 16, 14, 10, 14, 12, 12, 34, 12, 12, 18], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("回款记录")
    ws2["A1"] = "回款记录（示例）：类型写 预付款 / 进度款 / 质保金退回；只有「质保金退回」参与对账"
    ws2["A1"].font = Font(bold=True, size=12)
    head2 = ["项目号", "日期", "金额", "类型", "备注"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    recs = [
        ("HT-2023-011", d(-800), 600000, "预付款", "30% 预付"),
        ("HT-2023-011", d(-600), 800000, "进度款", "第一批进度款"),
        ("HT-2023-012", d(-150), 30000, "质保金退回", "第一次退还"),
        ("HT-2023-013", d(-115), 300000, "质保金退回", "全额退还"),
        ("HT-2024-002", d(-100), 20000, "质保金退回", "部分退还"),
        ("HT-2024-004", d(-180), 180000, "质保金退回", "实际只到账 18 万"),
        ("HT-2025-001", d(-40), 130000, "质保金退回", "退多了"),
        ("HT-2024-001", d(-300), 120000, "进度款", ""),
        ("HT-2099-999", d(-120), 50000, "质保金退回", "项目表里没有这个项目号"),
    ]
    for i, r in enumerate(recs, 4):
        for j, v in enumerate(r, 1):
            c = ws2.cell(i, j, v)
            if j == 2:
                c.number_format = "yyyy-mm-dd"
            if j == 3:
                c.number_format = "#,##0.00"
    for j, w in enumerate([15, 12, 14, 10, 30], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    print(f"已存：{out}（两张表：质保金项目、回款记录）")
    print("12 个项目，质保金合计 1,421,000.00，已退 680,000.00，未退 761,000.00。")
    print("三档提醒应该看到：60 天内到期 2 笔 80,000.00；已到期未退 2 笔 390,000.00；"
          "已逾期超过 90 天 2 笔 145,000.00。")
    print("故意留的问题：已退超过质保金（HT-2025-001）、日期倒挂（HT-2025-004）、"
          "比例 12%（HT-2024-005）、比例 0%（HT-2025-002）、退还条件空（HT-2025-003）、"
          "回款对不上（HT-2024-004）、回款里有项目表没有的项目号（HT-2099-999）。")
    print("\n接着跑：ledger 质保金项目.xlsx")
    print("　　　　check（内置例子自检）、check 质保金项目.xlsx（检查这批数据）")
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
        import docx
        print(f"python-docx {getattr(docx, '__version__', '已装')}：能出催办函")
    except ImportError:
        print("python-docx 没装：催办函出不了（台账和到期提醒还是能出）；装了更好："
              "pip install python-docx")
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
    print("只用 openpyxl、python-docx（可选）和标准库（decimal 做金额），不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="warranty_deposit.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("ledger", help="出质保金台账、到期提醒和催办函")
    c.add_argument("file", help="项目质保金清单（xlsx/csv；回款记录可以和项目表在同一个文件里）")
    c.add_argument("--sheet", help="项目表在 Excel 的第几张表")
    c.add_argument("--receipts", help="单独的回款记录文件（项目号、日期、金额、类型）")
    c.add_argument("--soon-days", type=int, default=SOON_DAYS, help="多少天内到期要提醒，默认 60")
    c.add_argument("--overdue-days", type=int, default=OVERDUE_DAYS,
                   help="逾期超过多少天算重点，默认 90")
    c.add_argument("--max-rate", default=str(MAX_RATE), help="质保金比例上限（%%），默认 10")
    c.add_argument("--company", help="催办函落款的我方单位名称")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算到期（默认今天）")

    c = s.add_parser("check", help="不带文件时自检算法；带文件时检查这批数据")
    c.add_argument("file", nargs="?", help="要检查的项目表（可省）")
    c.add_argument("--sheet", help="项目表在 Excel 的第几张表")
    c.add_argument("--receipts", help="单独的回款记录文件")
    c.add_argument("--soon-days", type=int, default=SOON_DAYS)
    c.add_argument("--overdue-days", type=int, default=OVERDUE_DAYS)
    c.add_argument("--max-rate", default=str(MAX_RATE))
    c.add_argument("--company", help="我方单位名称（检查时不影响结果）")
    c.add_argument("--today", help="按哪天算到期（默认今天）")

    c = s.add_parser("sample", help="造示例：质保金项目 + 回款记录（故意留了 7 处问题）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="示例日期按哪天往前排（默认今天）")
    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
