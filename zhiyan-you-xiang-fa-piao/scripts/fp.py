"""发票台账与查重：读发票清单（发票代码、发票号码、开票日期、类型、销方、购方、金额、税额、
价税合计、状态、报销人、报销日期、税号），查代码+号码完全重复、同一代码内号码断号、价税合计
和金额+税额对不上、税额/金额与税率不符、作废红冲仍报销、同一张票换人换日期重复报销、开票日期
晚于报销日期、税号缺失或长度不对；按类型、月份、销方汇总金额和税额。
出台账、查重结果、异常清单三份 Excel。全部在本机算，不联网、不调模型。"""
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

DISCLAIM = ("发票台账只按清单里的记录算：金额、税额、价税合计以发票原件为准，"
            "是否重复报销以报销审批结果为准；断号只提示缺口区间，不代表发票一定有问题。")

CENT = Decimal("0.01")
D0 = Decimal("0")
RATE_TOL = Decimal("0.001")     # 税额/金额与税率的容差
TOTAL_TOL = Decimal("0.01")     # 价税合计与金额+税额的容差
GAP_BIG = 500                   # 缺号跨度超过这么多，提示可能是不同批次
GAP_MAX = 20                    # 每个代码最多列几段缺口

# ---------- 表头 ----------

INV_ALIASES = {
    "code": ("发票代码", "代码", "发票代码10位", "发票代码（10位）"),
    "number": ("发票号码", "号码", "发票号", "发票号码8位", "发票号码（8位）"),
    "date": ("开票日期", "发票日期", "开具日期", "日期"),
    "kind": ("类型", "进销项", "发票类型", "进项销项", "收支类型"),
    "seller": ("销方", "销售方", "销方名称", "销售方名称", "开票方", "销货单位"),
    "buyer": ("购方", "购买方", "购方名称", "购买方名称", "受票方", "购货单位"),
    "amount": ("金额", "不含税金额", "金额（不含税）", "不含税价", "销售额"),
    "tax": ("税额", "税款", "增值税额", "税额（元）"),
    "total": ("价税合计", "含税金额", "合计金额", "价税合计金额"),
    "status": ("状态", "发票状态", "发票状态（正常/作废/红冲）"),
    "person": ("报销人", "报销经办人", "经办人", "报销人姓名", "报销"),
    "rdate": ("报销日期", "报销时间", "报账日期", "报销日"),
    "tid": ("税号", "纳税人识别号", "统一社会信用代码", "销方税号", "购方税号",
            "纳税人识别号（销方）"),
}
INV_ORDER = ["code", "number", "date", "kind", "seller", "buyer", "amount", "tax",
             "total", "status", "person", "rdate", "tid"]
INV_NAME = {"code": "发票代码", "number": "发票号码", "date": "开票日期", "kind": "类型",
            "seller": "销方", "buyer": "购方", "amount": "金额", "tax": "税额",
            "total": "价税合计", "status": "状态", "person": "报销人",
            "rdate": "报销日期", "tid": "税号"}

STATUS_LABEL = {"ok": "正常", "void": "作废", "red": "红冲", "?": "认不出"}
KIND_LABEL = {"in": "进项", "out": "销项", "?": "认不出"}

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)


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


def score_inv(cols):
    if "code" not in cols or "number" not in cols:
        return -1
    if "amount" not in cols and "total" not in cols:
        return -1
    return (len(cols) + (3 if "amount" in cols else 0) + (2 if "tax" in cols else 0)
            + (2 if "status" in cols else 0) + (2 if "person" in cols else 0))


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, INV_ALIASES, INV_ORDER)
        sc = score_inv(cols)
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
            return date(1899, 12, 30) + timedelta(days=x)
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
    return q(sum((x for x in xs if x is not None), D0))


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def rate(x):
    return "—" if x is None else f"{x * 100:.2f}%"


def fmt_d(d):
    return "" if d is None else d.isoformat()


def sval(v):
    """代码、号码这类要原样保留的文本：去掉 Excel 的 .0 和空格，别把前导零吃掉"""
    if v is None or isinstance(v, bool):
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, int):
        return str(v)
    s = str(v).strip().replace(" ", "").replace("　", "")
    if s.startswith("'"):
        s = s[1:]
    return s


def pct(v, default):
    if v is None:
        return default
    s = str(v).strip()
    try:
        x = Decimal(s.rstrip("%"))
    except InvalidOperation:
        raise hk.UserError(f"税率认不出：{v}（写 13 表示 13%，也可以写 13% 或 0.13）")
    if "%" in s:
        x = x / Decimal("100")
    elif x >= 1:
        x = x / Decimal("100")
    if x <= 0 or x > 1:
        raise hk.UserError(f"税率要在 0–100% 之间：{v}")
    return x


def parse_rates(text):
    if not text:
        return [Decimal("0.13"), Decimal("0.09"), Decimal("0.06"),
                Decimal("0.03"), Decimal("0.01")]
    parts = [p for p in re.split(r"[,，、;；\s]+", str(text)) if p]
    out = [pct(p, None) for p in parts]
    if not out:
        raise hk.UserError("--rates 至少给一个税率，比如 --rates 13,9,6,3,1")
    return out


def status_of(v):
    s = norm(v)
    if not s:
        return "?"
    if "作废" in s:
        return "void"
    if "红冲" in s or "红字" in s:
        return "red"
    if "正常" in s or "有效" in s or "已开" in s:
        return "ok"
    return "?"


def kind_of(v):
    s = norm(v)
    if "进" in s:
        return "in"
    if "销" in s:
        return "out"
    return "?"


# ---------- 解析 ----------

def parse_invoices(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        code = sval(g("code"))
        number = sval(g("number"))
        if not code and not number:
            continue  # 空行或后面的说明行
        first = code or number
        if first.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        out.append({
            "row": i + 1,
            "code": code, "number": number,
            "date": parse_date(g("date")),
            "raw_date": "" if g("date") is None else str(g("date")).strip(),
            "kind": kind_of(g("kind")),
            "kind_raw": "" if g("kind") is None else str(g("kind")).strip(),
            "seller": str(g("seller") or "").strip(),
            "buyer": str(g("buyer") or "").strip(),
            "amount": to_dec(g("amount")),
            "tax": to_dec(g("tax")),
            "total": to_dec(g("total")),
            "status": (status_of(g("status")) if str(g("status") or "").strip() else "ok"),
            "status_raw": "" if g("status") is None else str(g("status")).strip(),
            "person": str(g("person") or "").strip(),
            "rdate": parse_date(g("rdate")),
            "raw_rdate": "" if g("rdate") is None else str(g("rdate")).strip(),
            "tid": sval(g("tid")),
            "rate": None,
        })
    return out


# ---------- 计算 ----------

def analyze(rows, opt):
    problems = []
    tags = {}

    def add(lv, row, item, what, fix):
        problems.append({"lv": lv, "row": row, "item": item, "what": what, "fix": fix})
        if row:
            tags.setdefault(row, []).append(item)

    # 1. 代码 + 号码重复
    groups = {}
    for r in rows:
        if not r["code"] or not r["number"]:
            continue
        groups.setdefault((r["code"], r["number"]), []).append(r)
    dups = [g for g in groups.values() if len(g) > 1]
    dups.sort(key=lambda g: (g[0]["code"], g[0]["number"]))
    for g in dups:
        code, number = g[0]["code"], g[0]["number"]
        where = "、".join(str(x["row"]) for x in g)
        amounts = {(x["amount"], x["tax"], x["total"]) for x in g}
        add("✘", g[1]["row"], "重复发票",
            f"发票代码 {code} 号码 {number} 出现 {len(g)} 次（第 {where} 行）"
            + ("，各行金额不一致" if len(amounts) > 1 else "，金额完全一样"),
            "同一张发票只能记一次；多出来的行核对是重复录入还是同一张票分次报销，删掉多余行")
        persons = sorted({x["person"] for x in g if x["person"]})
        rdates = sorted({x["rdate"] for x in g if x["rdate"]})
        if len(persons) > 1 or len(rdates) > 1:
            add("✘", g[1]["row"], "重复报销",
                f"同一张发票（{code} {number}）在不同报销人/报销日期下出现："
                f"报销人 {'、'.join(persons) or '（空）'}，"
                f"报销日期 {'、'.join(fmt_d(x) for x in rdates) or '（空）'}",
                "同一张发票只能报销一次；换人再报、换日期再报都算重复报销，退回多余的那笔")

    # 2. 断号
    by_code = {}
    for r in rows:
        if r["code"] and r["number"].isdigit():
            by_code.setdefault(r["code"], []).append(r)
    gaps = []
    for code in sorted(by_code):
        rs = by_code[code]
        nums = sorted({int(r["number"]) for r in rs})
        if len(nums) < 2:
            continue
        width = max(len(r["number"]) for r in rs)
        seg, skipped = 0, 0
        for a, b in zip(nums, nums[1:]):
            if b - a <= 1:
                continue
            lo, hi = a + 1, b - 1
            missing = b - a - 1
            big = (hi - lo) > GAP_BIG
            if seg >= GAP_MAX:
                skipped += 1
                continue
            seg += 1
            gaps.append({"code": code, "lo": f"{lo:0{width}d}", "hi": f"{hi:0{width}d}",
                         "missing": missing, "big": big,
                         "have": f"{nums[0]:0{width}d}–{nums[-1]:0{width}d}"})
            add("·" if big else "⚠", rs[0]["row"], "号码断号",
                f"代码 {code} 号码 {lo:0{width}d}–{hi:0{width}d} 缺 {missing} 张"
                + ("（跨度大，可能不是同一批次）" if big else ""),
                "断号只提示缺口区间，不代表一定有问题：作废票、跨批次领用都会断号；"
                "对不上就去开票系统查这段号码的实际流向")
        if skipped:
            add("·", rs[0]["row"], "号码断号",
                f"代码 {code} 还有 {skipped} 段缺口没列出来（缺口太多）",
                "确认这些号码是不是跨批次领用；是的话按批次分表登记")

    # 3. 逐张检查
    for r in rows:
        label = f"{r['code']} {r['number']}".strip() or f"第 {r['row']} 行"
        if not r["code"] or not r["number"]:
            add("✘", r["row"], "缺发票代码或号码",
                f"代码「{r['code'] or '空'}」、号码「{r['number'] or '空'}」，对不上是哪张票",
                "代码、号码都要填，按发票原件抄；缺一个都会影响查重和断号")
        if r["date"] is None:
            add("⚠", r["row"], "开票日期认不出",
                f"开票日期是「{r['raw_date'] or '空'}」",
                "改成 2026-03-01、2026/3/1、2026年3月1日、20260301 或 Excel 日期")
        if r["kind"] == "?" and r["kind_raw"]:
            add("⚠", r["row"], "发票类型认不出",
                f"类型「{r['kind_raw'] or '空'}」不是进项也不是销项",
                "类型只能写 进项 / 销项；汇总按这两类分")
        if r["status"] == "?" and r["status_raw"]:
            add("⚠", r["row"], "发票状态认不出",
                f"状态「{r['status_raw'] or '空'}」不是正常、作废、红冲",
                "状态只能写 正常 / 作废 / 红冲；作废红冲仍报销会被单独标出来")
        if r["amount"] is not None and r["amount"] < 0:
            add("⚠", r["row"], "金额为负", f"金额 {money(r['amount'])} 不是正数",
                "金额写正数；红冲发票用状态「红冲」表示，别用负数")
        if r["tax"] is not None and r["tax"] < 0:
            add("⚠", r["row"], "税额为负", f"税额 {money(r['tax'])} 不是正数",
                "税额写正数；红冲发票用状态「红冲」表示，别用负数")
        if r["amount"] is None and r["total"] is None:
            add("✘", r["row"], "金额缺失", "金额和价税合计都是空的",
                "至少填一个：金额（不含税）或价税合计（含税）")
        if r["total"] is None and opt.get("has_total", True):
            add("⚠", r["row"], "价税合计缺失", "价税合计是空的，没法验算",
                "填价税合计（含税金额），一般等于金额 + 税额")

        # 价税合计 = 金额 + 税额
        if r["total"] is not None and r["amount"] is not None and r["tax"] is not None:
            calc = q(r["amount"] + r["tax"])
            diff = q(r["total"] - calc)
            if abs(diff) > TOTAL_TOL:
                add("✘", r["row"], "价税合计不等",
                    f"价税合计 {money(r['total'])} ≠ 金额 {money(r['amount'])} + "
                    f"税额 {money(r['tax'])} = {money(calc)}（差 {money(diff)}）",
                    "按发票原件核对金额、税额、价税合计三个数；差一分钱以内算容差，超过要改")
        # 税率
        if r["amount"] is not None and r["amount"] > 0 and r["tax"] is not None:
            ratio = r["tax"] / r["amount"]
            best = min(opt["rates"], key=lambda x: abs(x - ratio))
            if abs(best - ratio) <= RATE_TOL:
                r["rate"] = best.quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
            else:
                add("⚠", r["row"], "税率不符",
                    f"税额 {money(r['tax'])} ÷ 金额 {money(r['amount'])} = {rate(ratio)}，"
                    f"对不上 {'、'.join(f'{x * 100:g}%' for x in opt['rates'])}；"
                    f"最接近 {best * 100:g}%",
                    "核对发票上的税率和税额：13%、9%、6%、3%、1% 是常见档；"
                    "算出来不在档位上的，可能是价税混填或税率开错")

        # 作废红冲仍报销
        if r["status"] in ("void", "red") and r["person"]:
            add("✘", r["row"], "作废红冲报销",
                f"{STATUS_LABEL[r['status']]}发票还挂在报销人「{r['person']}」名下"
                + (f"，报销日期 {fmt_d(r['rdate'])}" if r["rdate"] else ""),
                "作废、红冲发票不能报销；已经报的退回或换开正常发票，"
                "红冲对应的进项也要按规定转出")

        # 日期倒挂
        if r["date"] is not None and r["rdate"] is not None and r["date"] > r["rdate"]:
            days = (r["date"] - r["rdate"]).days
            add("⚠", r["row"], "日期倒挂",
                f"开票日期 {fmt_d(r['date'])} 晚于报销日期 {fmt_d(r['rdate'])} {days} 天",
                "一般是日期填错：先开票后报销，报销日期不能早于开票日期")
        if r["person"] and r["rdate"] is None:
            add("·", r["row"], "报销日期缺失",
                f"有报销人「{r['person']}」却没填报销日期",
                "补上报销日期；查日期倒挂、按月看报销都靠它")

        # 税号
        tid = re.sub(r"[\s\-－]", "", r["tid"] or "")
        if not tid and not opt.get("has_tid", True):
            tid = ""  # 整列没有税号，不逐行提示
        elif not tid:
            add("⚠", r["row"], "税号异常", "税号是空的",
                "补上销方或购方的纳税人识别号（统一社会信用代码），15–20 位")
        elif not (15 <= len(tid) <= 20):
            add("⚠", r["row"], "税号异常",
                f"税号「{tid}」{len(tid)} 位，不是 15–20 位",
                "统一社会信用代码一般 18 位，老税号 15–20 位；数一下别漏抄")
        elif not re.fullmatch(r"[0-9A-Za-z]+", tid):
            add("⚠", r["row"], "税号异常",
                f"税号「{tid}」有数字、字母以外的字符",
                "统一社会信用代码只由数字和大写字母组成")

    for r in rows:
        if (r["total"] is None and r["amount"] is not None and r["tax"] is not None
                and not opt.get("has_total", True)):
            r["total"] = q(r["amount"] + r["tax"])

    # 4. 汇总
    def blank():
        return {"n": 0, "amount": D0, "tax": D0, "total": D0, "void": 0}

    by_type, by_month, by_seller = {}, {}, {}
    tot = blank()
    for r in rows:
        t = KIND_LABEL.get(r["kind"], r["kind"])
        m = f"{r['date'].year:04d}-{r['date'].month:02d}" if r["date"] else "（日期认不出）"
        s = r["seller"] or "（销方空）"
        for book, key in ((by_type, t), (by_month, m), (by_seller, s)):
            b = book.setdefault(key, blank())
            b["n"] += 1
            b["amount"] += r["amount"] or D0
            b["tax"] += r["tax"] or D0
            b["total"] += r["total"] or D0
            if r["status"] in ("void", "red"):
                b["void"] += 1
        tot["n"] += 1
        tot["amount"] += r["amount"] or D0
        tot["tax"] += r["tax"] or D0
        tot["total"] += r["total"] or D0
        if r["status"] in ("void", "red"):
            tot["void"] += 1

    for book in (by_type, by_month, by_seller):
        for b in book.values():
            for k in ("amount", "tax", "total"):
                b[k] = q(b[k])
    for k in ("amount", "tax", "total"):
        tot[k] = q(tot[k])

    problems.sort(key=lambda x: (x["row"] or 0, {"✘": 0, "⚠": 1, "·": 2}.get(x["lv"], 9)))

    return {"rows": rows, "problems": problems, "tags": tags, "dups": dups, "gaps": gaps,
            "by_type": by_type, "by_month": by_month, "by_seller": by_seller,
            "totals": tot, "opt": opt,
            "dup_rows": sum(len(g) - 1 for g in dups),
            "gap_missing": sum(g["missing"] for g in gaps)}


def build_summary(res):
    t = res["totals"]
    print(f"\n一、汇总")
    print(f"  发票 {t['n']} 张（作废红冲 {t['void']} 张）　金额 {money(t['amount'])}　"
          f"税额 {money(t['tax'])}　价税合计 {money(t['total'])}")
    for k in ("进项", "销项"):
        b = res["by_type"].get(k)
        if not b:
            continue
        print(f"  {k} {b['n']} 张　金额 {money(b['amount'])}　税额 {money(b['tax'])}")
    print(f"\n二、查重")
    print(f"  重复发票 {len(res['dups'])} 组（多出 {res['dup_rows']} 张）　"
          f"断号 {len(res['gaps'])} 段（缺 {res['gap_missing']} 张）")
    for g in res["gaps"][:6]:
        print(f"  断号：{g['code']} {g['lo']}–{g['hi']}，缺 {g['missing']} 张")
    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    print(f"\n三、检查：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    for p in res["problems"][:12]:
        print(f"  {p['lv']} 第 {p['row']} 行　{p['item']}：{p['what']}")
    if len(res["problems"]) > 12:
        print(f"  （还有 {len(res['problems']) - 12} 条，见「异常清单」）")
    if not res["problems"]:
        print("  没发现问题。")
    if res["by_month"]:
        print("\n四、按月")
        rows = [[m, b["n"], money(b["amount"]), money(b["tax"])]
                for m, b in sorted(res["by_month"].items())]
        print_table(["月份", "张数", "金额", "税额"], rows)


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


def build_ledger_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter

    st = _styles()
    head_fill, red, yellow, green = st["head_fill"], st["red"], st["yellow"], st["green"]
    wb = Workbook()
    ws = wb.active
    ws.title = "发票明细"
    head = ["序号", "发票代码", "发票号码", "开票日期", "类型", "销方", "购方", "金额",
            "税额", "价税合计", "税率", "状态", "报销人", "报销日期", "税号", "备注"]
    ws.append([f"发票台账　{meta['file']}（工作表「{meta['sheet']}」）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([DISCLAIM])
    ws.append(head)
    _head_row(ws, head, 3)
    r0 = 4
    for i, r in enumerate(res["rows"], 1):
        note = "；".join(dict.fromkeys(res["tags"].get(r["row"], [])))
        ws.append([i, r["code"], r["number"], fmt_d(r["date"]), KIND_LABEL.get(r["kind"], ""),
                   r["seller"], r["buyer"],
                   float(r["amount"]) if r["amount"] is not None else None,
                   float(r["tax"]) if r["tax"] is not None else None,
                   float(r["total"]) if r["total"] is not None else None,
                   f"{r['rate'] * 100:g}%" if r["rate"] is not None else "",
                   STATUS_LABEL.get(r["status"], ""), r["person"], fmt_d(r["rdate"]),
                   r["tid"], note])
        rr = r0 + i - 1
        lv = 0
        for it in res["tags"].get(r["row"], []):
            for p in res["problems"]:
                if p["row"] == r["row"] and p["item"] == it:
                    lv = max(lv, {"✘": 2, "⚠": 1}.get(p["lv"], 0))
                    break
        fill = red if lv == 2 else (yellow if lv == 1 else None)
        for j in range(1, len(head) + 1):
            c = ws.cell(rr, j)
            c.border = st["box"]
            c.alignment = Alignment(vertical="top", wrap_text=(j == len(head)))
            if fill:
                c.fill = fill
        for j in (8, 9, 10):
            ws.cell(rr, j).number_format = "#,##0.00"
    tr = r0 + len(res["rows"])
    t = res["totals"]
    ws.cell(tr, 1, "合计").font = Font(bold=True)
    ws.cell(tr, 3, f"{t['n']} 张").font = Font(bold=True)
    for j, v in ((8, t["amount"]), (9, t["tax"]), (10, t["total"])):
        c = ws.cell(tr, j, float(v))
        c.number_format = "#,##0.00"
    for j in range(1, len(head) + 1):
        ws.cell(tr, j).font = Font(bold=True)
        ws.cell(tr, j).fill = green
        ws.cell(tr, j).border = st["box"]
    for j, w in enumerate([6, 14, 11, 11, 7, 26, 26, 12, 11, 13, 8, 8, 10, 11, 22, 26], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "D4"

    def block_sheet(title, book, keyname, with_void=True):
        sh = wb.create_sheet(title)
        head2 = [keyname, "张数", "金额", "税额", "价税合计"] + (["其中作废红冲"] if with_void else [])
        sh.append(head2)
        _head_row(sh, head2, 1)
        items = sorted(book.items(), key=lambda x: (-x[1]["total"], x[0]))
        for i, (k, b) in enumerate(items, 2):
            row = [k, b["n"], float(b["amount"]), float(b["tax"]), float(b["total"])]
            if with_void:
                row.append(b["void"])
            sh.append(row)
            for j in range(1, len(head2) + 1):
                sh.cell(i, j).border = st["box"]
            for j in (3, 4, 5):
                sh.cell(i, j).number_format = "#,##0.00"
        rl = len(items) + 2
        sh.cell(rl, 1, "合计").font = Font(bold=True)
        sh.cell(rl, 2, sum(b["n"] for _, b in items)).font = Font(bold=True)
        for j, key in ((3, "amount"), (4, "tax"), (5, "total")):
            c = sh.cell(rl, j, float(res["totals"][key]))
            c.number_format = "#,##0.00"
            c.font = Font(bold=True)
        if with_void:
            sh.cell(rl, 6, res["totals"]["void"]).font = Font(bold=True)
        for j in range(1, len(head2) + 1):
            sh.cell(rl, j).fill = green
            sh.cell(rl, j).border = st["box"]
        widths = [30, 8, 14, 12, 14] + ([12] if with_void else [])
        for j, w in enumerate(widths, 1):
            sh.column_dimensions[get_column_letter(j)].width = w

    block_sheet("按类型", res["by_type"], "类型")
    block_sheet("按月", res["by_month"], "月份")
    block_sheet("按销方", res["by_seller"], "销方")

    ws5 = wb.create_sheet("口径说明")
    notes = [
        ("项目", "口径"),
        ("张数", "按清单行数算，重复录入的行也算在内（查重结果里单独列）"),
        ("金额", "不含税金额"),
        ("税额", "发票税额；税额/金额对不上税率的在异常清单里标 ⚠"),
        ("价税合计", "含税金额，应等于金额 + 税额（容差 0.01）"),
        ("作废红冲", "状态是作废或红冲的行，仍出现在汇总里，方便核对"),
        ("税率", "按税额 ÷ 金额自动匹配 13%、9%、6%、3%、1%，容差 0.1 个百分点"),
        ("断号", "同一发票代码内，号码之间缺的区间；只提示区间，不逐张列"),
        ("", ""),
        ("提醒", "本表只按清单算，是自查参考；发票真伪、抵扣和税前扣除以税务系统为准。"),
    ]
    for i, (a, b) in enumerate(notes, 1):
        ws5.cell(i, 1, a).font = Font(bold=True)
        ws5.cell(i, 2, b)
        ws5.cell(i, 1).alignment = Alignment(vertical="top", wrap_text=True)
        ws5.cell(i, 2).alignment = Alignment(vertical="top", wrap_text=True)
        ws5.cell(i, 1).border = st["box"]
        ws5.cell(i, 2).border = st["box"]
    ws5.column_dimensions["A"].width = 14
    ws5.column_dimensions["B"].width = 72

    wb.save(str(out))
    return len(res["rows"])


def build_dup_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter

    st = _styles()
    head_fill, green = st["head_fill"], st["green"]
    wb = Workbook()
    ws = wb.active
    ws.title = "重复发票"
    head = ["发票代码", "发票号码", "出现次数", "行号", "金额", "税额", "价税合计",
            "状态", "报销人", "报销日期", "说明"]
    ws.append(head)
    _head_row(ws, head, 1)
    i = 2
    for g in res["dups"]:
        persons = sorted({x["person"] for x in g if x["person"]})
        rdates = sorted({x["rdate"] for x in g if x["rdate"]})
        if len(persons) > 1 or len(rdates) > 1:
            why = "不同报销人/报销日期重复，疑似重复报销"
        elif len({(x["amount"], x["tax"], x["total"]) for x in g}) > 1:
            why = "金额不一致，核对是不是同一张票"
        else:
            why = "完全相同，疑似重复录入"
        for x in g:
            ws.append([x["code"], x["number"], len(g),
                       "、".join(str(y["row"]) for y in g),
                       float(x["amount"]) if x["amount"] is not None else None,
                       float(x["tax"]) if x["tax"] is not None else None,
                       float(x["total"]) if x["total"] is not None else None,
                       STATUS_LABEL.get(x["status"], ""), x["person"], fmt_d(x["rdate"]), why])
            for j in range(1, len(head) + 1):
                ws.cell(i, j).border = st["box"]
                ws.cell(i, j).alignment = Alignment(vertical="top", wrap_text=(j == len(head)))
            for j in (5, 6, 7):
                ws.cell(i, j).number_format = "#,##0.00"
            i += 1
    if i == 2:
        ws.cell(2, 1, "（没有重复发票）")
    for j, w in enumerate([14, 12, 9, 14, 12, 11, 13, 8, 10, 11, 34], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("断号")
    head2 = ["发票代码", "缺号区间", "缺张数", "该代码现有号码", "说明"]
    ws2.append(head2)
    _head_row(ws2, head2, 1)
    for i, g in enumerate(res["gaps"], 2):
        ws2.append([g["code"], f"{g['lo']}–{g['hi']}", g["missing"], g["have"],
                    "跨度大，可能不是同一批次" if g["big"] else "同一代码内的连续号段缺口"])
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = st["box"]
            ws2.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
    if not res["gaps"]:
        ws2.cell(2, 1, "（没有断号）")
    for j, w in enumerate([14, 22, 9, 22, 34], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("汇总")
    ws3.append(["项目", "数值", "说明"])
    _head_row(ws3, ["项目", "数值", "说明"], 1)
    lines = [
        ("总张数", res["totals"]["n"], "清单行数"),
        ("作废红冲张数", res["totals"]["void"], "状态是作废或红冲"),
        ("重复发票组数", len(res["dups"]), "代码 + 号码完全相同的组数"),
        ("重复多出的张数", res["dup_rows"], "重复组里多出来的行数"),
        ("断号段数", len(res["gaps"]), "同一代码内号码不连续"),
        ("断号缺张数", res["gap_missing"], "缺口区间合计缺多少张"),
    ]
    for i, (k, v, note) in enumerate(lines, 2):
        ws3.append([k, v, note])
        for j in range(1, 4):
            ws3.cell(i, j).border = st["box"]
    ws3.cell(2 + len(lines), 1, "重复发票、断号都只是线索；确认以发票原件和开票系统为准。").font = Font(bold=True)
    ws3.cell(2 + len(lines), 1).fill = green
    for j, w in enumerate([18, 10, 46], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    return len(res["dups"]) + len(res["gaps"])


def build_issue_xlsx(out, res):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter

    st = _styles()
    head_fill, red, yellow, green = st["head_fill"], st["red"], st["yellow"], st["green"]
    wb = Workbook()
    ws = wb.active
    ws.title = "异常清单"
    head = ["级别", "行号", "发票", "问题", "怎么改"]
    ws.append(head)
    _head_row(ws, head, 1)
    by_row = {r["row"]: r for r in res["rows"]}
    for i, p in enumerate(res["problems"], 2):
        r = by_row.get(p["row"])
        label = f"{r['code']} {r['number']}".strip() if r else ""
        ws.append([p["lv"], p["row"], label, f"{p['item']}：{p['what']}", p["fix"]])
        fill = red if p["lv"] == "✘" else (yellow if p["lv"] == "⚠" else None)
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = st["box"]
            ws.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
            if fill:
                ws.cell(i, j).fill = fill
    for j, w in enumerate([6, 7, 20, 58, 50], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("统计")
    ws2.append(["口径", "名称", "条数"])
    _head_row(ws2, ["口径", "名称", "条数"], 1)
    r = 2
    for lv in ("✘", "⚠", "·"):
        ws2.append(["级别", lv, sum(1 for p in res["problems"] if p["lv"] == lv)])
        r += 1
    items = {}
    for p in res["problems"]:
        items[p["item"]] = items.get(p["item"], 0) + 1
    for item, n in sorted(items.items(), key=lambda x: (-x[1], x[0])):
        ws2.append(["检查项", item, n])
        r += 1
    ws2.append(["合计", "全部", len(res["problems"])])
    for rr in range(2, r + 2):
        for j in range(1, 4):
            ws2.cell(rr, j).border = st["box"]
    ws2.cell(r + 1, 1).font = Font(bold=True)
    ws2.cell(r + 1, 3).font = Font(bold=True)
    ws2.cell(r + 1, 3).fill = green
    for j, w in enumerate([10, 22, 10], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    return len(res["problems"])


# ---------- 命令 ----------

def load_file(path, sheet=None):
    f = hk.need_file(path, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, sheet)
    pick = (-1, None)
    for name, rows in sheets:
        _, _, sc = find_header(rows)
        if sc > pick[0]:
            pick = (sc, (name, rows))
    if pick[0] < 0:
        raise hk.UserError(f"「{f.name}」里没找到发票表头：至少要有「发票代码」「发票号码」"
                           "和「金额」（或价税合计），表头放在前几行，别合并单元格")
    name, rows = pick[1]
    hrow, cols, _ = find_header(rows)
    invs = parse_invoices(rows, hrow, cols)
    if not invs:
        raise hk.UserError(f"「{name}」里只有表头，没有发票数据；先跑 sample 看看表该怎么填")
    return {"f": f, "sheet": name, "rows": invs, "cols": cols}


def read_opts(a, cols=None):
    return {"rates": parse_rates(getattr(a, "rates", None)),
            "has_total": (cols is None or "total" in cols),
            "has_tid": (cols is None or "tid" in cols)}


def cmd_ledger(a):
    data = load_file(a.file, a.sheet)
    opt = read_opts(a, data["cols"])
    res = analyze(data["rows"], opt)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "台账.xlsx")
    x2 = hk.new_path(out_dir / "查重结果.xlsx")
    x3 = hk.new_path(out_dir / "异常清单.xlsx")
    meta = {"file": data["f"].name, "sheet": data["sheet"]}
    build_ledger_xlsx(x1, res, meta)
    build_dup_xlsx(x2, res, meta)
    build_issue_xlsx(x3, res)

    print(f"读表：{data['f'].name}（工作表「{data['sheet']}」）　{len(data['rows'])} 行")
    print("认出 " + str(len(data["cols"])) + " 列："
          + "、".join(INV_NAME[r] for r in INV_ORDER if r in data["cols"]))
    build_summary(res)
    print("\n已生成：")
    print(f"  {x1}")
    print("    发票明细（逐张，问题行标红或标黄）、按类型、按月、按销方、口径说明")
    print(f"  {x2}")
    print("    重复发票、断号、汇总")
    print(f"  {x3}")
    print("    异常清单（✘ 必须改、⚠ 留意、· 看一眼）+ 统计")
    print("\n税率档位可以改：--rates 13,9,6,3,1（默认就是这五档）。"
          "改完重跑一次，同名文件不覆盖，会自动加 _2。")
    return 0


def _inv(row, code, number, d, kind, seller, buyer, amt, tax, total,
         status="正常", person="", rdate=None, tid="91330100MA27XK3F2B"):
    return {"row": row, "code": code, "number": number,
            "date": date.fromisoformat(d) if d else None, "raw_date": d or "",
            "kind": kind, "kind_raw": KIND_LABEL.get(kind, ""),
            "seller": seller, "buyer": buyer,
            "amount": None if amt is None else q(Decimal(str(amt))),
            "tax": None if tax is None else q(Decimal(str(tax))),
            "total": None if total is None else q(Decimal(str(total))),
            "status": status_of(status), "status_raw": status,
            "person": person, "rdate": date.fromisoformat(rdate) if rdate else None,
            "raw_rdate": rdate or "", "tid": tid, "rate": None}


def selftest():
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    opt = {"rates": [Decimal("0.13"), Decimal("0.09"), Decimal("0.06"),
                     Decimal("0.03"), Decimal("0.01")]}
    A = "011002100111"
    rows = [
        _inv(2, A, "00000001", "2026-03-01", "out", "甲公司", "乙公司", 1000, 130, 1130,
             "正常", "张三", "2026-03-05"),
        _inv(3, A, "00000002", "2026-03-02", "out", "甲公司", "乙公司", 1000, 130, 1130,
             "正常", "张三", "2026-03-05"),
        _inv(4, A, "00000005", "2026-03-03", "out", "甲公司", "乙公司", 2000, 260, 2260,
             "正常", "张三", "2026-03-06"),
        _inv(5, A, "00000001", "2026-03-01", "out", "甲公司", "乙公司", 1000, 130, 1130,
             "正常", "李四", "2026-03-08"),
        _inv(6, A, "00000006", "2026-03-04", "out", "甲公司", "乙公司", 4000, 520, 4500,
             "正常", "张三", "2026-03-09"),
        _inv(7, A, "00000007", "2026-03-05", "out", "甲公司", "乙公司", 3000, 300, 3300,
             "正常", "张三", "2026-03-10"),
        _inv(8, A, "00000008", "2026-03-06", "out", "甲公司", "乙公司", 2000, 260, 2260,
             "作废", "王五", "2026-03-11"),
        _inv(9, A, "00000009", "2026-03-20", "out", "甲公司", "乙公司", 7000, 910, 7910,
             "正常", "张三", "2026-03-12"),
        _inv(10, A, "00000010", "2026-04-02", "out", "甲公司", "乙公司", 9000, 1170, 10170,
             "正常", "张三", "2026-04-06", "1234567890"),
        _inv(11, A, "00000011", "2026-04-05", "out", "甲公司", "乙公司", 5000, 650, 5650,
             "红冲", "王五", "2026-04-10", ""),
        _inv(12, "033001900211", "00002001", "2026-04-08", "in", "丙公司", "乙公司", 3000, 90, 3090,
             "正常", "", "", "91320500MA1YH8L95K"),
    ]
    r = analyze(rows, opt)
    items = [p["item"] for p in r["problems"]]

    print("\n例子 1：重复发票、重复报销、断号、价税合计、税率、作废红冲、日期倒挂、税号")
    ok(len(r["dups"]) == 1 and items.count("重复发票") == 1,
       "00000001 出现两次 → 报 1 组「重复发票」")
    ok(items.count("重复报销") == 1,
       "同一张票报销人张三/李四、日期不同 → 报「重复报销」")
    ok(len(r["gaps"]) == 1 and r["gaps"][0]["lo"] == "00000003"
       and r["gaps"][0]["hi"] == "00000004" and r["gaps"][0]["missing"] == 2,
       "号码 00000001–00000011 缺 00000003–00000004 → 报 1 段断号，缺 2 张")
    ok(items.count("价税合计不等") == 1,
       "00000006 价税合计 4,500 ≠ 4,000 + 520 = 4,520 → 报 ✘")
    ok(items.count("税率不符") == 1,
       "00000007 税额 300 ÷ 金额 3,000 = 10% → 报税率不符")
    ok(items.count("作废红冲报销") == 2,
       "作废票、红冲票都挂在报销人名下 → 报 2 条 ✘")
    ok(items.count("日期倒挂") == 1, "00000009 开票 03-20 晚于报销 03-12 → 报日期倒挂")
    ok(items.count("税号异常") == 2, "00000010 税号 10 位、00000011 税号空 → 报 2 条")
    ok(rows[-1]["rate"] == Decimal("0.0300"), "00002001 税额 90 ÷ 金额 3,000 = 3%（自动匹配）")

    print("\n例子 2：汇总")
    ok(r["totals"]["n"] == 11, f"共 11 张（实际 {r['totals']['n']}）")
    ok(r["totals"]["amount"] == Decimal("38000.00"),
       f"金额合计 38,000.00（实际 {money(r['totals']['amount'])}）")
    ok(r["totals"]["tax"] == Decimal("4550.00"),
       f"税额合计 4,550.00（实际 {money(r['totals']['tax'])}）")
    ok(r["by_type"]["销项"]["amount"] == Decimal("35000.00"), "销项金额 35,000.00")
    ok(r["by_month"]["2026-03"]["amount"] == Decimal("21000.00"), "2026-03 金额 21,000.00")
    ok(r["by_seller"]["甲公司"]["amount"] == Decimal("35000.00"), "按销方：甲公司 35,000.00")

    print("\n例子 3：连续号码不断号")
    r3 = analyze([
        _inv(2, A, "00000101", "2026-03-01", "out", "甲", "乙", 100, 13, 113),
        _inv(3, A, "00000102", "2026-03-02", "out", "甲", "乙", 100, 13, 113),
    ], opt)
    ok(not r3["gaps"], "00000101、00000102 连续 → 不报断号")
    ok(not r3["problems"], "两张都正常 → 没有问题")

    print("\n例子 4：价税合计容差一分钱")
    r4 = analyze([
        _inv(2, A, "00000201", "2026-03-01", "out", "甲", "乙", 1000, 130, 1130.01),
    ], opt)
    ok(not any(p["item"] == "价税合计不等" for p in r4["problems"]),
       "价税合计 1,130.01 vs 1,130.00，差一分在容差内 → 不报")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：重复发票、重复报销、断号、价税合计、税率、作废红冲、日期倒挂、税号、"
          "汇总和容差都对。")
    return 0


def cmd_check(a):
    print("内置例子自检（发票台账与查重）")
    rc = selftest()
    if a.file:
        data = load_file(a.file, a.sheet)
        res = analyze(data["rows"], read_opts(a, data["cols"]))
        print(f"\n体检：{data['f'].name}（工作表「{data['sheet']}」）　{len(data['rows'])} 行")
        print("认出 " + str(len(data["cols"])) + " 列："
              + "、".join(INV_NAME[r] for r in INV_ORDER if r in data["cols"]))
        bad = [p for p in res["problems"] if p["lv"] == "✘"]
        warn = [p for p in res["problems"] if p["lv"] == "⚠"]
        info = [p for p in res["problems"] if p["lv"] == "·"]
        print(f"✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
        for p in res["problems"]:
            print(f"  {p['lv']} 第 {p['row']} 行　{p['item']}：{p['what']}")
            print(f"     怎么改：{p['fix']}")
        if not res["problems"]:
            print("  ✔ 没发现问题")
        else:
            print("\n完整清单见 ledger 生成的「异常清单.xlsx」。")
    print()
    if rc:
        return rc
    if a.file:
        return 0
    print("自检通过。接着跑：sample 造示例，ledger 发票清单.xlsx 出台账。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "发票清单.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "发票清单.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    T = "91330100MA27XK3F2B"      # 18 位
    T2 = "91320500MA1YH8L95K"     # 18 位
    rows = [
        ("011002100111", "00001001", "2026-01-06", "销项", "杭州云帆科技有限公司", "宁波恒达贸易有限公司",
         10000, 1300, 11300, "正常", "陈静", "2026-01-10", T),
        ("011002100111", "00001002", "2026-01-12", "销项", "杭州云帆科技有限公司", "宁波恒达贸易有限公司",
         8000, 1040, 9040, "正常", "陈静", "2026-01-15", T),
        ("011002100111", "00001005", "2026-02-03", "销项", "杭州云帆科技有限公司", "宁波恒达贸易有限公司",
         6000, 780, 6780, "正常", "陈静", "2026-02-08", T),
        ("033001900211", "00002001", "2026-02-10", "进项", "苏州恒信供应链有限公司", "杭州云帆科技有限公司",
         20000, 2600, 22600, "正常", "李伟", "2026-02-18", T2),
        ("033001900211", "00002002", "2026-02-11", "进项", "苏州恒信供应链有限公司", "杭州云帆科技有限公司",
         5000, 450, 5450, "正常", "李伟", "2026-02-18", T2),
        ("033001900211", "00002003", "2026-02-20", "进项", "上海启明广告有限公司", "杭州云帆科技有限公司",
         3000, 300, 3300, "正常", "李伟", "2026-02-25", "91310115MA1K4Q7R6T"),
        ("011002100111", "00001006", "2026-03-01", "销项", "杭州云帆科技有限公司", "宁波恒达贸易有限公司",
         12000, 1560, 13560, "正常", "王芳", "2026-03-05", T),
        ("011002100111", "00001001", "2026-01-06", "销项", "杭州云帆科技有限公司", "宁波恒达贸易有限公司",
         10000, 1300, 11300, "正常", "王芳", "2026-03-08", T),
        ("011002100111", "00001007", "2026-03-10", "销项", "杭州云帆科技有限公司", "宁波恒达贸易有限公司",
         4000, 520, 4500, "正常", "王芳", "2026-03-15", T),
        ("033001900211", "00002004", "2026-03-15", "进项", "苏州恒信供应链有限公司", "杭州云帆科技有限公司",
         2000, 260, 2260, "作废", "李伟", "2026-03-20", T2),
        ("033001900211", "00002005", "2026-03-28", "进项", "苏州恒信供应链有限公司", "杭州云帆科技有限公司",
         7000, 910, 7910, "正常", "李伟", "2026-03-20", T2),
        ("011002100111", "00001008", "2026-04-02", "销项", "杭州云帆科技有限公司", "宁波恒达贸易有限公司",
         9000, 1170, 10170, "正常", "王芳", "2026-04-06", "1234567890"),
        ("011002100111", "00001009", "2026-04-05", "销项", "杭州云帆科技有限公司", "宁波恒达贸易有限公司",
         5000, 650, 5650, "红冲", "王芳", "2026-04-10", ""),
        ("033001900211", "00002006", "2026-04-08", "进项", "苏州恒信供应链有限公司", "杭州云帆科技有限公司",
         3000, 90, 3090, "正常", "", "", T2),
    ]

    wb = Workbook()
    ws = wb.active
    ws.title = "发票清单"
    ws["A1"] = "发票清单（示例，数字是编的）：一行一张发票，代码、号码按原件抄成文本"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["发票代码", "发票号码", "开票日期", "类型", "销方", "购方", "金额", "税额",
            "价税合计", "状态", "报销人", "报销日期", "税号"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(rows, 4):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j in (7, 8, 9):
                c.number_format = "#,##0.00"
            if j in (1, 2):
                c.number_format = "@"
    for j, w in enumerate([15, 12, 11, 7, 26, 26, 12, 11, 13, 8, 9, 11, 22], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("说明")
    notes = [
        "这份示例故意留了几处问题，用来试检查：",
        "1. 00001001 出现两次，第二次报销人王芳、报销日期 2026-03-08（重复发票 + 重复报销）；",
        "2. 代码 011002100111 从 00001001 到 00001009，缺 00001003–00001004（断号 2 张）；",
        "3. 00001007 价税合计 4,500，但 4,000 + 520 = 4,520，差 20（价税合计不等）；",
        "4. 00002003 税额 300 ÷ 金额 3,000 = 10%，不在 13/9/6/3/1% 里（税率不符）；",
        "5. 00002004 状态作废，还挂着报销人李伟（作废仍报销）；",
        "6. 00001009 状态红冲，还挂着报销人王芳（红冲仍报销）；",
        "7. 00002005 开票 2026-03-28，报销 2026-03-20，开票晚于报销（日期倒挂）；",
        "8. 00001008 税号 1234567890 只有 10 位；00001009 税号是空的。",
        "",
        "手算核对：14 张，金额 104,000.00，税额 12,930.00，价税合计 116,910.00。",
        "销项 8 张 64,000.00 / 8,320.00，进项 6 张 40,000.00 / 4,610.00。",
    ]
    for i, t in enumerate(notes, 1):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 100

    wb.save(str(out))
    print(f"已存：{out}")
    print("14 张发票，含重复、断号、价税合计不等、税率不符、作废红冲报销、日期倒挂、税号异常。")
    print("跑完 ledger 应该看到：金额 104,000.00、税额 12,930.00、重复 1 组、断号 1 段缺 2 张、"
          "✘ 5 条、⚠ 5 条。")
    print("\n接着跑：ledger 发票清单.xlsx　和　check 发票清单.xlsx")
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
    p = argparse.ArgumentParser(prog="fp.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("ledger", help="出台账、查重结果、异常清单三份 Excel")
    c.add_argument("file", help="发票清单文件（xlsx/csv：发票代码、发票号码、开票日期、类型、销方、购方、"
                                "金额、税额、价税合计、状态、报销人、报销日期、税号）")
    c.add_argument("--sheet", help="发票清单在 Excel 的第几张表")
    c.add_argument("--rates", help="税率档位，默认 13,9,6,3,1（百分数）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件=内置例子自检；带文件=体检并列出问题")
    c.add_argument("file", nargs="?", help="发票清单（给了就体检）")
    c.add_argument("--sheet")
    c.add_argument("--rates")

    c = s.add_parser("sample", help="造示例 发票清单.xlsx（14 张，含问题）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
