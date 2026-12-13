"""银行流水对账：读银行流水（交易日期、摘要、借方/贷方 或 金额+方向、对方户名、流水号、余额）
和账簿（日期、摘要、收入/支出、往来单位），按金额容差、日期窗口、摘要相似度逐笔匹配，分成
已匹配、银行有账簿无、账簿有银行无（未达账项）、金额不符四类，算余额调节表；出对账结果 Excel
（明细、未达账项、匹配汇总、余额调节表）。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import itertools
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from difflib import SequenceMatcher
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("对账只按两张表上的金额、日期和摘要比：摘要写法差太多就可能配不上，脚本不会替你改数；"
            "未达账项和差额要拿银行回单、发票、合同再确认，确认后再调账。")

DAY_TOL = 3       # 日期窗口默认 3 天
AMT_TOL = 0.01    # 金额容差默认 1 分
SIM_MIN = 0.5     # 摘要相似度门槛

# ---------- 表头 ----------

BANK_ALIASES = {
    "date": ("交易日期", "记账日期", "日期", "交易时间", "入账日期", "发生日期", "交易发生日", "业务日期"),
    "summary": ("摘要", "用途", "交易摘要", "附言", "说明", "事由", "交易说明", "交易用途", "摘要说明", "备注"),
    "debit": ("借方发生额", "借方金额", "借方", "支出", "支出金额", "付款金额", "付出金额", "借方本币"),
    "credit": ("贷方发生额", "贷方金额", "贷方", "收入", "收入金额", "收款金额", "存入金额", "贷方本币"),
    "amount": ("金额", "发生额", "交易金额", "本次金额", "交易额"),
    "dir": ("方向", "借贷标志", "收付标志", "收支方向", "借贷方向", "进出", "收付"),
    "party": ("对方户名", "对方账户名称", "对方账户", "交易对手", "对方单位", "对手方名称",
              "对方名称", "户名", "对方"),
    "serial": ("流水号", "交易流水号", "银行流水号", "交易编号", "回单号", "业务编号"),
    "balance": ("余额", "账户余额", "交易后余额", "当前余额", "余额元"),
}
BANK_ORDER = ["date", "summary", "debit", "credit", "amount", "dir", "party", "serial", "balance"]

BOOK_ALIASES = {
    "date": ("日期", "记账日期", "业务日期", "凭证日期", "发生日期"),
    "summary": ("摘要", "说明", "事由", "业务内容", "摘要说明", "内容", "备注"),
    "income": ("收入", "收入金额", "借方", "借方金额", "借方发生额", "收款金额", "收款", "进账金额"),
    "expense": ("支出", "支出金额", "贷方", "贷方金额", "贷方发生额", "付款金额", "付款", "出账金额"),
    "amount": ("金额", "发生额", "交易金额"),
    "dir": ("方向", "借贷标志", "收付标志", "收支方向", "借贷方向"),
    "party": ("往来单位", "对方单位", "对方户名", "客户", "供应商", "单位名称", "往来户名",
              "对方名称", "往来客户"),
    "serial": ("凭证号", "单据号", "凭证编号", "业务号"),
}
BOOK_ORDER = ["date", "summary", "income", "expense", "amount", "dir", "party", "serial"]

BANK_NAME = {"date": "交易日期", "summary": "摘要", "debit": "借方", "credit": "贷方", "amount": "金额",
             "dir": "方向", "party": "对方户名", "serial": "流水号", "balance": "余额"}
BOOK_NAME = {"date": "日期", "summary": "摘要", "income": "收入", "expense": "支出", "amount": "金额",
             "dir": "方向", "party": "往来单位", "serial": "凭证号"}

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)
PUNCT = re.compile(r"[\s 　，。、；：？！“”‘’（）()《》〈〉【】\[\]{}<>·…—–_/\\|@#$%^&*+=~`'\",.!?;:-]+")


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def norm_text(s):
    """摘要归一化：全角转半角、去空格和标点、转小写"""
    s = unicodedata.normalize("NFKC", str(s or "")).lower()
    return PUNCT.sub("", s)


def clean_text(v):
    return re.sub(r"\s+", " ", str(v if v is not None else "")).strip()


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


def score_cols(cols, side):
    s = len(cols)
    if "date" not in cols:
        return 0
    s += 3
    if side == "bank":
        if "debit" in cols and "credit" in cols:
            s += 4
        elif "amount" in cols:
            s += 2
        if "balance" in cols:
            s += 3
        if "serial" in cols:
            s += 2
        if "party" in cols:
            s += 2
    else:
        if "income" in cols and "expense" in cols:
            s += 4
        elif "amount" in cols:
            s += 2
        if "party" in cols:
            s += 2
    if "summary" in cols:
        s += 1
    return s


def find_header(rows, side):
    aliases, order = (BANK_ALIASES, BANK_ORDER) if side == "bank" else (BOOK_ALIASES, BOOK_ORDER)
    best = (-1, None, {})
    for i, r in enumerate(rows[:20]):
        cols = detect_columns(r, aliases, order)
        sc = score_cols(cols, side)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet / --bank-sheet / --book-sheet")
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
    s = s.replace("元", "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)", s)
    if not m:
        return None
    x = float(m.group(1))
    return -x if neg else x


def fmt_d(d):
    return "" if d is None else d.isoformat()


def money(x, nd=2):
    return "—" if x is None else f"{x:,.{nd}f}"


def day_gap(d1, d2):
    if d1 is None or d2 is None:
        return None
    return abs((d1 - d2).days)


DIR_IN = ("收", "收入", "贷", "贷方", "进", "入", "存入", "转入", "收款", "入账", "贷记", "c", "cr", "credit")
DIR_OUT = ("付", "支出", "借", "借方", "出", "付方", "付款", "转出", "出账", "借记", "d", "dr", "debit")


def dir_kind(raw):
    t = norm_text(raw)
    if not t:
        return ""
    if t in DIR_IN:
        return "in"
    if t in DIR_OUT:
        return "out"
    return "?"


def flow_amount(rec, side):
    """返回 (flow, 金额, 说明)。flow: in / out / zero / ? / '' """
    inv = rec["in"]
    outv = rec["out"]
    note = ""
    if inv is not None or outv is not None:
        filled = [v for v in (inv, outv) if v is not None]
        if len(filled) == 2:
            net = outv - inv
            if abs(net) < 1e-9:
                return "zero", 0.0, "借贷方都填了，净额 0，未参与匹配"
            return ("out" if net > 0 else "in"), abs(net), f"借贷方都填了，按净额 {abs(net):,.2f}"
        v = filled[0]
        flow = "in" if inv is not None else "out"
        return flow, abs(v), ""
    amt = rec["amount_raw"]
    if amt is not None:
        a = abs(amt)
        dk = rec["dir_kind"]
        if dk == "in":
            return "in", a, ""
        if dk == "out":
            return "out", a, ""
        return "?", a, "方向认不出"
    return "", 0.0, "没有金额"


# ---------- 解析 ----------

def parse_rows(rows, hrow, cols, side):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        nz = [str(v).strip() for v in row if str(v if v is not None else "").strip()]
        if not nz:
            continue
        if re.match(r"^(合计|小计|总计|累计|本页合计|本页小计|承前页|过次页)", nz[0]):
            continue
        rec = {"row": i + 1, "side": side, "bad": []}
        raw_date = g("date")
        rec["date_raw"] = clean_text(raw_date)
        rec["date"] = parse_date(raw_date)
        if rec["date_raw"] and rec["date"] is None:
            rec["bad"].append(("date", rec["date_raw"]))
        rec["summary"] = clean_text(g("summary"))
        rec["norm"] = norm_text(rec["summary"])
        rec["party"] = clean_text(g("party"))
        rec["serial"] = clean_text(g("serial"))
        if side == "bank":
            rec["in"] = to_num(g("credit")) if "credit" in cols else None
            rec["out"] = to_num(g("debit")) if "debit" in cols else None
        else:
            rec["in"] = to_num(g("income")) if "income" in cols else None
            rec["out"] = to_num(g("expense")) if "expense" in cols else None
        rec["amount_raw"] = to_num(g("amount")) if "amount" in cols else None
        rec["dir_raw"] = clean_text(g("dir"))
        rec["dir_kind"] = dir_kind(rec["dir_raw"])
        rec["balance"] = to_num(g("balance")) if "balance" in cols else None
        rec["cast"] = 0.0
        for key in ("in", "out", "amount_raw"):
            if rec[key] is not None:
                rec["cast"] += rec[key]
        rec["flow"], rec["amt"], rec["flow_note"] = flow_amount(rec, side)
        rec["skip"] = ""
        if rec["flow"] in ("", "?"):
            rec["skip"] = rec["flow_note"] or "方向和金额认不出"
        elif rec["flow"] == "zero":
            rec["skip"] = rec["flow_note"] or "金额为 0"
        elif rec["date"] is None:
            rec["skip"] = "日期认不出"
        out.append(rec)
    return out


def summary_match(a, b):
    sa, sb = a["norm"], b["norm"]
    if not sa or not sb:
        return True, 0.30
    r = SequenceMatcher(None, sa, sb).ratio()
    cont = (len(sa) >= 2 and sa in sb) or (len(sb) >= 2 and sb in sa)
    if cont:
        return True, max(r, 0.90)
    return (r >= SIM_MIN), r


def match_all(bank, book, tol, days, split):
    used_b, used_k = set(), set()
    pairs = []
    cand = []
    for i, b in enumerate(bank):
        if b["skip"]:
            continue
        for j, k in enumerate(book):
            if k["skip"] or b["flow"] != k["flow"]:
                continue
            if abs(b["amt"] - k["amt"]) > tol:
                continue
            dd = day_gap(b["date"], k["date"])
            if dd is None or dd > days:
                continue
            ok, s = summary_match(b, k)
            if not ok:
                continue
            cand.append((dd, -s, i, j))
    cand.sort()
    for dd, ns, i, j in cand:
        if i in used_b or j in used_k:
            continue
        used_b.add(i)
        used_k.add(j)
        pairs.append({"kind": "已匹配", "bank": bank[i], "books": [book[j]],
                      "dd": dd, "sim": -ns, "note": ""})

    if split:
        for i, b in enumerate(bank):
            if i in used_b or b["skip"] or b["amt"] <= 0:
                continue
            pool = []
            for j, k in enumerate(book):
                if j in used_k or k["skip"] or k["flow"] != b["flow"] or k["amt"] <= 0:
                    continue
                dd = day_gap(b["date"], k["date"])
                if dd is None or dd > days:
                    continue
                pool.append((dd, j))
            pool.sort()
            pool = [j for _, j in pool[:12]]
            best = None
            for r in (2, 3):
                for combo in itertools.combinations(pool, r):
                    ssum = sum(book[j]["amt"] for j in combo)
                    if abs(ssum - b["amt"]) > tol:
                        continue
                    dd = max(day_gap(b["date"], book[j]["date"]) for j in combo)
                    sims = max(summary_match(b, book[j])[1] for j in combo)
                    key = (dd, -sims)
                    if best is None or key < best[0]:
                        best = (key, combo, sims)
            if best:
                combo = best[1]
                for j in combo:
                    used_k.add(j)
                used_b.add(i)
                pairs.append({"kind": "拆分匹配", "bank": b, "books": [book[j] for j in combo],
                              "dd": best[0][0], "sim": best[2],
                              "note": f"一笔流水对 {len(combo)} 笔账簿，合计 {money(b['amt'])}"})

    cand2 = []
    for i, b in enumerate(bank):
        if i in used_b or b["skip"] or not b["norm"]:
            continue
        for j, k in enumerate(book):
            if j in used_k or k["skip"] or not k["norm"] or b["flow"] != k["flow"]:
                continue
            if abs(b["amt"] - k["amt"]) <= tol:
                continue
            dd = day_gap(b["date"], k["date"])
            if dd is None or dd > days:
                continue
            ok, s = summary_match(b, k)
            if not ok or s < SIM_MIN:
                continue
            cand2.append((-s, dd, i, j))
    cand2.sort()
    for ns, dd, i, j in cand2:
        if i in used_b or j in used_k:
            continue
        used_b.add(i)
        used_k.add(j)
        diff = bank[i]["amt"] - book[j]["amt"]
        pairs.append({"kind": "金额不符", "bank": bank[i], "books": [book[j]],
                      "dd": dd, "sim": -ns,
                      "note": f"同摘要、日期差 {dd} 天，金额差 {money(diff)}"})

    bank_only = [b for i, b in enumerate(bank) if i not in used_b]
    book_only = [k for j, k in enumerate(book) if j not in used_k]
    return pairs, bank_only, book_only


def build_results(pairs, bank_only, book_only):
    rows = []
    for p in pairs:
        rows.append(p)
    for b in bank_only:
        rows.append({"kind": "银行有账簿无", "bank": b, "books": [], "dd": None, "sim": None,
                     "note": b["skip"] or "银行已记、企业未记"})
    for k in book_only:
        rows.append({"kind": "账簿有银行无", "bank": None, "books": [k], "dd": None, "sim": None,
                     "note": k["skip"] or "企业已记、银行未记"})

    def key(r):
        d = r["bank"]["date"] if r["bank"] else (r["books"][0]["date"] if r["books"] else None)
        order = {"已匹配": 0, "拆分匹配": 1, "金额不符": 2, "银行有账簿无": 3, "账簿有银行无": 4}
        return (d or date(2100, 1, 1), order.get(r["kind"], 9),
                r["bank"]["row"] if r["bank"] else r["books"][0]["row"])

    rows.sort(key=key)
    return rows


# ---------- 检查 ----------

def validate(bank, book, bcols, kcols):
    prob = []

    def add(lv, what, rn, what2, fix):
        prob.append((lv, what, rn, what2, fix))

    for rec in bank:
        who = rec["serial"] or rec["summary"] or "（没写摘要）"
        for role, raw in rec["bad"]:
            add("✘", who, rec["row"], f"「交易日期」认不出：{raw}",
                "改成 2026-12-05 这样（或 Excel 日期格式、2026年12月5日、20261205）；"
                "只写「12月5日」认不出，要带年份")
        if not rec["summary"]:
            add("⚠", who, rec["row"], "摘要空着", "补上摘要：银行流水和账簿主要靠摘要比，空着只能按金额和日期硬配")
        if not rec["party"]:
            add("⚠", who, rec["row"], "缺对方户名", "补上对方户名：按户名汇总和核对收付款都要用")
        has_dc = "debit" in bcols and "credit" in bcols
        if has_dc:
            if rec["in"] is None and rec["out"] is None:
                add("✘", who, rec["row"], "借方、贷方都空着",
                    "这笔没有金额：补到借方（支出）或贷方（收入）；确实是空行就删掉")
            elif rec["in"] is not None and rec["out"] is not None:
                add("✘", who, rec["row"],
                    f"借方 {money(rec['out'])} 和贷方 {money(rec['in'])} 都填了",
                    "一笔流水只能填一边：收入填贷方、支出填借方；两边都填会按净额算，对账容易错")
            if rec["in"] == 0 and rec["out"] == 0:
                add("⚠", who, rec["row"], "借贷方都是 0", "金额为 0 的流水没有对账意义，确认后删掉")
        if rec["dir_kind"] == "?":
            add("✘", who, rec["row"], f"方向写的是「{rec['dir_raw']}」，认不出",
                "方向只能写 收/付、收入/支出、借/贷；「转」「冲」这种认不出，"
                "或者干脆用借方/贷方两列")
        for key, label in (("in", "收入"), ("out", "支出"), ("amount_raw", "金额")):
            v = rec[key]
            if v is not None and v < 0:
                add("✘", who, rec["row"], f"{label}是负数：{money(v)}",
                    "银行流水一般不会出现负数：确认是不是冲正、退款，或者符号填反了；"
                    "负数的这一笔按绝对值参与匹配，先核对清楚")
                break
        if "balance" in bcols and rec["balance"] is None:
            add("⚠", who, rec["row"], "余额空着", "补上交易后余额：余额连不连得住是查漏流水最快的办法")

    prev = None
    for rec in bank:
        if rec["balance"] is None:
            prev = None
            continue
        if prev is not None and prev["flow"] in ("in", "out") and rec["flow"] in ("in", "out", "zero"):
            signed = rec["amt"] if rec["flow"] == "in" else (-rec["amt"] if rec["flow"] == "out" else 0.0)
            expected = prev["balance"] + signed
            diff = rec["balance"] - expected
            if abs(diff) > 0.01:
                add("✘", rec["serial"] or rec["summary"] or "（没写摘要）", rec["row"],
                    f"余额断点：上一行余额 {money(prev['balance'])} {'+' if signed >= 0 else '-'} "
                    f"{money(abs(signed))} 应该等于 {money(expected)}，表里写的是 {money(rec['balance'])}，"
                    f"差 {money(diff)}",
                    "要么这一笔金额填错，要么中间漏了一笔流水；顺着流水号去银行回单里找，补上再对")
        prev = rec

    seen = {}
    for rec in bank:
        if rec["serial"]:
            seen.setdefault(rec["serial"], []).append(rec)
    for sn, recs in seen.items():
        if len(recs) < 2:
            continue
        rn = "、".join(str(r["row"]) for r in recs)
        for rec in recs:
            add("✘", sn, rec["row"], f"流水号「{sn}」重复（第 {rn} 行）",
                "一笔流水一个流水号：重复多半是复制粘贴带出来的；确认后删掉多余的那行，"
                "不然会当成两笔对账")

    for rec in book:
        who = rec["serial"] or rec["summary"] or "（没写摘要）"
        for role, raw in rec["bad"]:
            add("✘", who, rec["row"], f"「日期」认不出：{raw}",
                "改成 2026-12-05 这样；日期认不出的账簿行不参与匹配")
        if not rec["summary"]:
            add("⚠", who, rec["row"], "摘要空着", "补上摘要：和银行流水比对主要靠它")
        if not rec["party"]:
            add("⚠", who, rec["row"], "缺往来单位", "补上往来单位：按户名汇总要用")
        if rec["in"] is not None and rec["out"] is not None:
            add("✘", who, rec["row"],
                f"收入 {money(rec['in'])} 和支出 {money(rec['out'])} 都填了",
                "一行只能填一边：收入填收入、支出填支出；两边都填会按净额算")
        if rec["in"] is None and rec["out"] is None and rec["amount_raw"] is None:
            add("✘", who, rec["row"], "收入、支出都空着",
                "这笔没有金额：补到收入或支出；确实是空行的删掉")
        for key, label in (("in", "收入"), ("out", "支出"), ("amount_raw", "金额")):
            v = rec[key]
            if v is not None and v < 0:
                add("✘", who, rec["row"], f"{label}是负数：{money(v)}",
                    "确认是不是红字冲销；负数按绝对值参与匹配，先核对清楚")
                break

    for side, cols, need in (("银行流水", bcols, [("date", "日期"), ("summary", "摘要")]),
                             ("账簿", kcols, [("date", "日期"), ("summary", "摘要")])):
        for role, label in need:
            if role not in cols:
                lv = "✘" if role == "date" else "⚠"
                add(lv, side, 0, f"没认出「{label}」列",
                    f"表头写成 {label}：对账主要靠它")
    if "balance" not in bcols:
        add("⚠", "银行流水", 0, "没有余额列",
            "有余额列才能查余额断点、算对账截止余额；没有的话用 --bank-balance 直接给期末余额")

    order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (order[p[0]], p[2]))
    return prob


# ---------- 余额调节 ----------

def recon_numbers(bank, book, results, a):
    def total(recs, flow):
        return sum(r["amt"] for r in recs if r["flow"] == flow)

    bank_in, bank_out = total(bank, "in"), total(bank, "out")
    book_in, book_out = total(book, "in"), total(book, "out")

    bank_bal = None
    bank_bal_note = ""
    if getattr(a, "bank_balance", None):
        bank_bal = to_num(a.bank_balance)
        if bank_bal is None:
            raise hk.UserError("--bank-balance 要写成数字，比如 224100.00")
        bank_bal_note = "--bank-balance 指定"
    else:
        last = next((r for r in reversed(bank) if r["balance"] is not None), None)
        if last is not None:
            bank_bal = last["balance"]
            bank_bal_note = f"取流水余额列第 {last['row']} 行（{fmt_d(last['date']) or '日期未填'}）"
        else:
            bank_bal = bank_in - bank_out
            bank_bal_note = "流水没有余额列，按收入合计 − 支出合计（视同期初为 0）"

    bank_open = None
    if getattr(a, "bank_opening", None):
        bank_open = to_num(a.bank_opening)
        if bank_open is None:
            raise hk.UserError("--bank-opening 要写成数字")
    else:
        first = next((r for r in bank if r["balance"] is not None and r["flow"] in ("in", "out")), None)
        if first is not None:
            signed = first["amt"] if first["flow"] == "in" else -first["amt"]
            bank_open = first["balance"] - signed

    book_open = None
    if getattr(a, "book_opening", None):
        book_open = to_num(a.book_opening)
        if book_open is None:
            raise hk.UserError("--book-opening 要写成数字")
    book_bal = None
    book_bal_note = ""
    if getattr(a, "book_balance", None):
        book_bal = to_num(a.book_balance)
        if book_bal is None:
            raise hk.UserError("--book-balance 要写成数字")
        book_bal_note = "--book-balance 指定"
    else:
        opening = book_open if book_open is not None else (bank_open if bank_open is not None else 0.0)
        book_bal = opening + book_in - book_out
        if book_open is not None:
            book_bal_note = f"--book-opening {money(book_open)} + 账簿收入 {money(book_in)} − 支出 {money(book_out)}"
        elif bank_open is not None:
            book_bal_note = (f"期初按银行流水首行倒推 {money(bank_open)}（如账面期初不同，用 --book-opening 指定）"
                             f" + 账簿收入 {money(book_in)} − 支出 {money(book_out)}")
        else:
            book_bal_note = f"没给期初，按期初 0 + 账簿收入 {money(book_in)} − 支出 {money(book_out)}"

    bank_only = [r for r in results if r["kind"] == "银行有账簿无"]
    book_only = [r for r in results if r["kind"] == "账簿有银行无"]
    bko_in = sum(r["bank"]["amt"] for r in bank_only if r["bank"]["flow"] == "in")
    bko_out = sum(r["bank"]["amt"] for r in bank_only if r["bank"]["flow"] == "out")
    boo_in = sum(r["books"][0]["amt"] for r in book_only if r["books"][0]["flow"] == "in")
    boo_out = sum(r["books"][0]["amt"] for r in book_only if r["books"][0]["flow"] == "out")

    adj_bank = bank_bal + boo_in - boo_out
    adj_book = book_bal + bko_in - bko_out
    diff = adj_bank - adj_book

    mism = [r for r in results if r["kind"] == "金额不符"]
    mism_sum = sum(r["bank"]["amt"] - r["books"][0]["amt"] for r in mism)

    breaks = 0
    break_sum = 0.0
    prev = None
    for rec in bank:
        if rec["balance"] is None:
            prev = None
            continue
        if prev is not None and prev["flow"] in ("in", "out") and rec["flow"] in ("in", "out", "zero"):
            signed = rec["amt"] if rec["flow"] == "in" else (-rec["amt"] if rec["flow"] == "out" else 0.0)
            dv = rec["balance"] - (prev["balance"] + signed)
            if abs(dv) > 0.01:
                breaks += 1
                break_sum += dv
        prev = rec

    return {
        "bank_in": bank_in, "bank_out": bank_out, "book_in": book_in, "book_out": book_out,
        "bank_bal": bank_bal, "bank_bal_note": bank_bal_note,
        "book_bal": book_bal, "book_bal_note": book_bal_note,
        "bank_open": bank_open, "book_open": book_open,
        "bko_in": bko_in, "bko_out": bko_out, "boo_in": boo_in, "boo_out": boo_out,
        "adj_bank": adj_bank, "adj_book": adj_book, "diff": diff,
        "mism_n": len(mism), "mism_sum": mism_sum,
        "breaks": breaks, "break_sum": break_sum,
    }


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


def flow_label(rec):
    if rec is None:
        return "—"
    return {"in": "收入", "out": "支出"}.get(rec["flow"], "—")


# ---------- Excel ----------

def write_book(out, results, bank, book, rec, meta, a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    blue = PatternFill("solid", fgColor="DDEBF7")
    grey = PatternFill("solid", fgColor="EDEDED")

    wb = Workbook()
    ws = wb.active
    ws.title = "明细"

    n_match = sum(1 for r in results if r["kind"] in ("已匹配", "拆分匹配"))
    n_mism = sum(1 for r in results if r["kind"] == "金额不符")
    n_bko = sum(1 for r in results if r["kind"] == "银行有账簿无")
    n_boo = sum(1 for r in results if r["kind"] == "账簿有银行无")

    ws["A1"] = "银行流水对账结果"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"银行流水 {len(bank)} 笔（收入 {money(rec['bank_in'])}、支出 {money(rec['bank_out'])}）；"
        f"账簿 {len(book)} 笔（收入 {money(rec['book_in'])}、支出 {money(rec['book_out'])}）",
        f"已匹配 {n_match} 笔、金额不符 {n_mism} 笔、银行有账簿无 {n_bko} 笔、账簿有银行无 {n_boo} 笔",
        f"调节后银行 {money(rec['adj_bank'])}，调节后账面 {money(rec['adj_book'])}，差额 {money(rec['diff'])}"
        + ("（两边对上了）" if abs(rec["diff"]) < 0.01 else "（不等于 0，看「余额调节表」的差异说明）"),
    ]
    lines += list(meta)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)

    hrow = 2 + len(lines) + 1
    head = ["序号", "分类", "流水号", "银行日期", "银行摘要", "对方户名", "方向", "银行金额", "银行余额",
            "账簿日期", "账簿摘要", "往来单位", "账簿金额", "差额", "日期差(天)", "摘要相似度", "说明"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 4)
    for j, w in enumerate([5, 12, 17, 11, 26, 14, 7, 13, 13, 20, 26, 14, 13, 11, 9, 10, 34], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    for idx, r in enumerate(results, 1):
        rn = hrow + idx
        b = r["bank"]
        books = r["books"]
        bdates = "、".join(fmt_d(k["date"]) for k in books if k["date"]) if books else ""
        bsumm = "；".join(k["summary"] for k in books) if books else ""
        bparty = "、".join(dict.fromkeys(k["party"] for k in books if k["party"])) if books else ""
        bamt = sum(k["amt"] for k in books) if books else None
        if b is not None:
            bamt_for_diff = b["amt"]
        else:
            bamt_for_diff = None
        diff = (bamt_for_diff - bamt) if (bamt_for_diff is not None and bamt is not None) else None
        if r["kind"] == "已匹配" and abs(diff or 0) < 0.01:
            diff = 0.0
        vals = [idx, r["kind"], b["serial"] if b else "", b["date"] if b else None,
                b["summary"] if b else "", b["party"] if b else "", flow_label(b),
                b["amt"] if b else None, b["balance"] if b else None,
                bdates, bsumm, bparty, bamt, diff,
                r["dd"] if r["dd"] is not None else None,
                f"{r['sim'] * 100:.0f}%" if r["sim"] is not None else "",
                r["note"] or ("金额、日期、摘要都对上" if r["kind"] == "已匹配" else "")]
        for j, v in enumerate(vals, 1):
            c = ws.cell(rn, j, v)
            if j in (4, 10):
                c.number_format = "yyyy-mm-dd"
            elif j in (8, 9, 13, 14):
                c.number_format = "#,##0.00"
            if j in (1, 7, 15, 16):
                c.alignment = Alignment(horizontal="center")
        if r["kind"] == "金额不符":
            for j in (2, 8, 13, 14):
                ws.cell(rn, j).fill = red
        elif r["kind"] == "银行有账簿无":
            for j in (2, 8):
                ws.cell(rn, j).fill = yellow
        elif r["kind"] == "账簿有银行无":
            for j in (2, 13):
                ws.cell(rn, j).fill = blue

    # 未达账项
    sh = wb.create_sheet("未达账项")
    head = ["类型", "日期", "摘要", "对方户名", "方向", "金额", "银行/账簿", "建议"]
    for j, h in enumerate(head, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "B2"
    for j, w in enumerate([30, 12, 28, 16, 8, 14, 9, 40], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    rn = 2
    for r in results:
        if r["kind"] == "银行有账簿无":
            b = r["bank"]
            tip = ("银行已收、企业未收：核对后补记银行存款收入" if b["flow"] == "in"
                   else "银行已付、企业未付：核对后补记银行存款支出" if b["flow"] == "out"
                   else "金额或方向没认出来：先核对这一行再补记")
            vals = ["银行有账簿无（银行已记、企业未记）", b["date"], b["summary"], b["party"],
                    flow_label(b), b["amt"], "银行", tip + ("；" + b["skip"] if b["skip"] else "")]
        elif r["kind"] == "账簿有银行无":
            k = r["books"][0]
            tip = ("企业已收、银行未收：看下一期流水有没有到账" if k["flow"] == "in"
                   else "企业已付、银行未付：确认是否已付款、有没有在途")
            vals = ["账簿有银行无（企业已记、银行未记）", k["date"], k["summary"], k["party"],
                    flow_label(k), k["amt"], "账簿", tip + ("；" + k["skip"] if k["skip"] else "")]
        else:
            continue
        for j, v in enumerate(vals, 1):
            c = sh.cell(rn, j, v)
            if j == 2:
                c.number_format = "yyyy-mm-dd"
            elif j == 6:
                c.number_format = "#,##0.00"
        rn += 1
    if rn == 2:
        sh.cell(2, 1, "—")
        sh.cell(2, 2, "没有未达账项，两边全部对上")
    else:
        sh.cell(rn + 1, 1, f"合计：银行有账簿无 {n_bko} 笔、账簿有银行无 {n_boo} 笔").font = Font(bold=True)

    # 匹配汇总（按对方户名）
    sh = wb.create_sheet("匹配汇总")
    pstat = {}

    def pg(name):
        return pstat.setdefault(name or "（未填对方户名）", {
            "bank_n": 0, "bank_in": 0.0, "bank_out": 0.0,
            "book_n": 0, "book_in": 0.0, "book_out": 0.0,
            "matched": 0, "mism": 0, "bko": 0, "boo": 0, "open_amt": 0.0})

    for r in results:
        b, books = r["bank"], r["books"]
        if r["kind"] == "账簿有银行无":
            k = books[0]
            s = pg(k["party"])
            s["book_n"] += 1
            s["book_in" if k["flow"] == "in" else "book_out"] += k["amt"]
            s["boo"] += 1
            s["open_amt"] += k["amt"]
            continue
        s = pg(b["party"] or (books[0]["party"] if books else ""))
        s["bank_n"] += 1
        s["bank_in" if b["flow"] == "in" else "bank_out"] += b["amt"]
        for k in books:
            s["book_n"] += 1
            s["book_in" if k["flow"] == "in" else "book_out"] += k["amt"]
        if r["kind"] in ("已匹配", "拆分匹配"):
            s["matched"] += 1
        elif r["kind"] == "金额不符":
            s["mism"] += 1
            s["open_amt"] += abs(b["amt"] - books[0]["amt"])
        else:
            s["bko"] += 1
            s["open_amt"] += b["amt"]

    head = ["对方户名", "流水笔数", "流水收入", "流水支出", "账簿笔数", "账簿收入", "账簿支出",
            "已匹配", "金额不符", "银行有账簿无", "账簿有银行无", "未达金额"]
    for j, h in enumerate(head, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "B2"
    for j, w in enumerate([18, 9, 13, 13, 9, 13, 13, 8, 9, 12, 12, 13], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    rows = sorted(pstat.items(), key=lambda kv: (-(kv[1]["bank_n"] + kv[1]["book_n"]), kv[0]))
    for i, (name, s) in enumerate(rows, 2):
        vals = [name, s["bank_n"], s["bank_in"], s["bank_out"], s["book_n"], s["book_in"], s["book_out"],
                s["matched"], s["mism"], s["bko"], s["boo"], s["open_amt"]]
        for j, v in enumerate(vals, 1):
            c = sh.cell(i, j, v)
            if j in (3, 4, 6, 7, 12):
                c.number_format = "#,##0.00"
            if j >= 2:
                c.alignment = Alignment(horizontal="center")
    if not rows:
        sh.cell(2, 1, "—")
        sh.cell(2, 2, "没有可汇总的对方户名")

    # 余额调节表
    sh = wb.create_sheet("余额调节表")
    sh["A1"] = "银行存款余额调节表"
    sh["A1"].font = Font(bold=True, size=13)
    cutoff = max([r["date"] for r in bank if r["date"]] + [r["date"] for r in book if r["date"]],
                 default=None)
    sh["A2"] = f"对账截止日：{fmt_d(cutoff) or '（日期没认出来）'}　单位：元"
    head = ["项目", "金额", "说明"]
    for j, h in enumerate(head, 1):
        c = sh.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for j, w in enumerate([34, 16, 60], 1):
        sh.column_dimensions[get_column_letter(j)].width = w

    rows = [
        ("一、银行对账单", None, "", False),
        ("　银行对账单期末余额", rec["bank_bal"], rec["bank_bal_note"], False),
        ("　加：企业已收、银行未收", rec["boo_in"], f"账簿有、流水无的收入 {sum(1 for r in results if r['kind'] == '账簿有银行无' and r['books'][0]['flow'] == 'in')} 笔", False),
        ("　减：企业已付、银行未付", rec["boo_out"], f"账簿有、流水无的支出 {sum(1 for r in results if r['kind'] == '账簿有银行无' and r['books'][0]['flow'] == 'out')} 笔", False),
        ("　调节后银行余额", rec["adj_bank"], "", True),
        ("二、企业账面", None, "", False),
        ("　企业账面期末余额", rec["book_bal"], rec["book_bal_note"], False),
        ("　加：银行已收、企业未收", rec["bko_in"], f"流水有、账簿无的收入 {sum(1 for r in results if r['kind'] == '银行有账簿无' and r['bank']['flow'] == 'in')} 笔", False),
        ("　减：银行已付、企业未付", rec["bko_out"], f"流水有、账簿无的支出 {sum(1 for r in results if r['kind'] == '银行有账簿无' and r['bank']['flow'] == 'out')} 笔", False),
        ("　调节后账面余额", rec["adj_book"], "", True),
        ("三、差额（调节后银行 − 调节后账面）", rec["diff"], "0.00 表示两边对上了", True),
    ]
    for i, (label, val, note, bold) in enumerate(rows, 5):
        c = sh.cell(i, 1, label)
        if bold:
            c.font = Font(bold=True)
        if val is not None:
            c2 = sh.cell(i, 2, val)
            c2.number_format = "#,##0.00"
            if bold:
                c2.font = Font(bold=True)
        sh.cell(i, 3, note)

    rn = 5 + len(rows) + 1
    sh.cell(rn, 1, "差异说明").font = Font(bold=True)
    notes = []
    if abs(rec["diff"]) < 0.01:
        notes.append("两边相等：已匹配、未达账项和金额差异都对得上，可以出对账结论。")
    else:
        if rec["breaks"]:
            notes.append(f"余额断点 {rec['breaks']} 处，合计 {money(rec['break_sum'])}："
                         "流水余额列本身连不住，先查漏记或金额填错的那几笔。")
        if rec["mism_n"]:
            notes.append(f"金额不符 {rec['mism_n']} 笔，银行比账簿多记 {money(rec['mism_sum'])}："
                         "按回单和发票确认正确金额，改好再跑一次。")
        if not notes:
            notes.append("未达账项之外还有差额：多半是流水或账簿缺页、跨期记账；"
                         "先看「未达账项」和「明细」里没配上的行。")
        notes.append(f"当前差额 {money(rec['diff'])}，说明里列的是能直接对上的部分，剩下的要人工核。")
    notes.append("账面期初、期末如与财务系统不一致，用 --book-balance / --book-opening 指定后重跑。")
    for i, t in enumerate(notes, rn + 1):
        cc = sh.cell(i, 1, t)
        cc.alignment = Alignment(wrap_text=False)
        sh.merge_cells(start_row=i, start_column=1, end_row=i, end_column=3)

    sh.cell(rn + len(notes) + 2, 1, DISCLAIM).font = Font(italic=True)

    wb.save(str(out))
    return {"n_match": n_match, "n_mism": n_mism, "n_bko": n_bko, "n_boo": n_boo}


# ---------- 读入 ----------

def profile(sheets, side):
    best = None
    for name, rows in sheets:
        hrow, cols = find_header(rows, side)
        if hrow is None:
            continue
        sc = score_cols(cols, side)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def load(a):
    bf = hk.need_file(a.bank, ".xlsx", ".xlsm", ".csv", ".xls")
    kf = hk.need_file(a.book, ".xlsx", ".xlsm", ".csv", ".xls")
    bsheets = open_book(bf, getattr(a, "bank_sheet", None))
    ksheets = open_book(kf, getattr(a, "book_sheet", None))
    bp = profile(bsheets, "bank")
    kp = profile(ksheets, "book")
    swapped = False
    # 两个文件给反了：第一个没有余额/流水号（银行流水才有的列），第二个有
    bp_alt = profile(ksheets, "bank")
    if (bp is None or ("balance" not in bp[4] and "serial" not in bp[4])) and bp_alt is not None \
            and ("balance" in bp_alt[4] or "serial" in bp_alt[4]):
        bf, kf = kf, bf
        bsheets, ksheets = ksheets, bsheets
        bp, kp = bp_alt, profile(bsheets, "book")
        swapped = True
    if bp is None:
        raise hk.UserError("第一个文件没认出银行流水：表头至少要有交易日期和摘要（或借方/贷方、金额+方向）")
    if kp is None:
        raise hk.UserError("第二个文件没认出账簿：表头至少要有日期和摘要，以及收入/支出（或借方/贷方）")

    _, bname, brows, bhrow, bcols = bp
    _, kname, krows, khrow, kcols = kp

    if "date" not in bcols:
        raise hk.UserError("银行流水里没认出日期列：表头写成 交易日期 / 记账日期 / 日期")
    if "date" not in kcols:
        raise hk.UserError("账簿里没认出日期列：表头写成 日期 / 记账日期")

    bank = parse_rows(brows, bhrow, bcols, "bank")
    book = parse_rows(krows, khrow, kcols, "book")
    if not bank:
        raise hk.UserError("银行流水表头认出来了，但一笔流水也没读到：检查是不是从表头下面就开始空着")
    if not book:
        raise hk.UserError("账簿表头认出来了，但一笔也没读到：检查是不是从表头下面就开始空着")

    if getattr(a, "tol", None) is not None and a.tol < 0:
        raise hk.UserError("--tol 不能是负数，默认 0.01 元")
    if getattr(a, "days", None) is not None and a.days < 0:
        raise hk.UserError("--days 不能是负数，默认 3 天")

    prob = validate(bank, book, bcols, kcols)
    return {"bf": bf, "bname": bname, "bcols": bcols, "bank": bank,
            "kf": kf, "kname": kname, "kcols": kcols, "book": book, "prob": prob,
            "swapped": swapped}


def cmd_reconcile(a):
    d = load(a)
    bank, book = d["bank"], d["book"]
    tol = AMT_TOL if a.tol is None else a.tol
    days = DAY_TOL if a.days is None else a.days
    pairs, bank_only, book_only = match_all(bank, book, tol, days, a.split)
    results = build_results(pairs, bank_only, book_only)
    rec = recon_numbers(bank, book, results, a)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out = hk.new_path(out_dir / "对账结果.xlsx")

    meta = [f"数据来源：银行流水 {d['bf'].name}（工作表「{d['bname']}」）、"
            f"账簿 {d['kf'].name}（工作表「{d['kname']}」）",
            f"匹配口径：金额容差 {tol:g} 元、日期窗口 {days} 天、摘要归一化后包含或相似度 ≥ {SIM_MIN:.0%}"
            + ("、允许一笔流水对多笔账簿" if a.split else "")]

    st = write_book(out, results, bank, book, rec, meta, a)

    print(f"读表：{d['bf'].name}（工作表「{d['bname']}」）{len(bank)} 笔；"
          f"{d['kf'].name}（工作表「{d['kname']}」）{len(book)} 笔")
    if d["swapped"]:
        print("  注意：两个文件看着给反了（第二个才是银行流水），已自动对调；"
              "下次按「流水在前、账簿在后」传")
    print(f"匹配口径：金额容差 {tol:g} 元　日期窗口 {days} 天　摘要相似度 ≥ {SIM_MIN:.0%}"
          f"　拆分配对：{'开' if a.split else '关'}")
    print("认出列：银行 " + "、".join(BANK_NAME[r] for r in BANK_ORDER if r in d["bcols"])
          + "；账簿 " + "、".join(BOOK_NAME[r] for r in BOOK_ORDER if r in d["kcols"]))

    print(f"\n一、对账结果（{len(results)} 行）")
    print(f"  已匹配 {st['n_match']} 处、金额不符 {st['n_mism']} 笔、"
          f"银行有账簿无 {st['n_bko']} 笔、账簿有银行无 {st['n_boo']} 笔")

    print("\n二、余额调节")
    print(f"  银行对账单 {money(rec['bank_bal'])} + 企业已收银行未收 {money(rec['boo_in'])} "
          f"− 企业已付银行未付 {money(rec['boo_out'])} = {money(rec['adj_bank'])}")
    print(f"  企业账面   {money(rec['book_bal'])} + 银行已收企业未收 {money(rec['bko_in'])} "
          f"− 银行已付企业未付 {money(rec['bko_out'])} = {money(rec['adj_book'])}")
    print(f"  差额 {money(rec['diff'])}" + ("（两边对上了）" if abs(rec["diff"]) < 0.01 else ""))
    if rec["breaks"]:
        print(f"  余额断点 {rec['breaks']} 处，合计 {money(rec['break_sum'])}")
    if rec["mism_n"]:
        print(f"  金额不符 {rec['mism_n']} 笔，银行比账簿多记 {money(rec['mism_sum'])}")

    un = [r for r in results if r["kind"] in ("银行有账簿无", "账簿有银行无")]
    print(f"\n三、未达账项（{len(un)} 笔，按金额从大到小）")
    rows = []
    for r in sorted(un, key=lambda x: -(x["bank"]["amt"] if x["bank"] else x["books"][0]["amt"])):
        b = r["bank"]
        k = r["books"][0] if r["books"] else None
        raw = b or k
        rows.append([("银行有" if r["kind"] == "银行有账簿无" else "账簿有"),
                     fmt_d(raw["date"]) or "日期未填", (raw["summary"] or "")[:20],
                     (raw["party"] or "")[:12], flow_label(raw), f"{raw['amt']:,.2f}"])
    if rows:
        print_table(["哪边有", "日期", "摘要", "对方", "方向", "金额"], rows[:8])
        if len(rows) > 8:
            print(f"  （共 {len(rows)} 笔，其余见「未达账项」表）")
    else:
        print("  没有未达账项。")

    bad = [p for p in d["prob"] if p[0] == "✘"]
    warn = [p for p in d["prob"] if p[0] == "⚠"]
    if bad:
        print(f"\n数据检查：✘ {len(bad)} 条、⚠ {len(warn)} 条——先跑 check 看怎么改，"
              "脏数据下对出来的结论不可信。")

    print("\n已生成：")
    print(f"  {out}")
    print("    4 张表：明细（一行一处匹配或未达）、未达账项（银行有账簿无 / 账簿有银行无）、"
          "匹配汇总（按对方户名）、余额调节表（含差异说明）")
    return 0


def cmd_check(a):
    d = load(a)
    bank, book = d["bank"], d["book"]
    prob = d["prob"]
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    info = [p for p in prob if p[0] == "·"]

    print(f"对账数据检查：{d['bf'].name}（银行流水 {len(bank)} 笔）、"
          f"{d['kf'].name}（账簿 {len(book)} 笔）")
    if d["swapped"]:
        print("  注意：两个文件看着给反了（第二个才是银行流水），已自动对调")
    print("认出列：银行 " + "、".join(BANK_NAME[r] for r in BANK_ORDER if r in d["bcols"])
          + "；账簿 " + "、".join(BOOK_NAME[r] for r in BOOK_ORDER if r in d["kcols"]))
    print()

    def dump(items, tag, text):
        if not items:
            print(f"{tag} {text}（0）")
            return
        print(f"{tag} {text}（{len(items)}）")
        for i, (lv, who, rn, what, fix) in enumerate(items, 1):
            pos = f"第 {rn} 行" if rn else "整表"
            print(f"  {i}. {who}（{pos}）　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话金额、日期和余额都对不准")
    print()
    dump(warn, "⚠", "留意：不补会影响汇总和匹配成功率")
    print()
    dump(info, "·", "看情况")
    print(f"\n合计：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 reconcile；余额断点和重复流水号最影响结论。")
    else:
        print("✘ 没有；可以跑 reconcile 出对账结果和余额调节表。")
    return 0


# ---------- 示例 ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_dir.mkdir(parents=True, exist_ok=True)
    bpath = hk.new_path(out_dir / "银行流水.xlsx")
    kpath = hk.new_path(out_dir / "账簿.xlsx")

    bank = [
        (date(2026, 12, 1), "收到华东贸易货款", None, 58000, "华东贸易", "B20261201-001", 258000, "贷"),
        (date(2026, 12, 1), "支付南方五金货款", 23500, None, "南方五金", "B20261201-002", 234500, "借"),
        (date(2026, 12, 2), "支付云海服务费", 1200, None, "云海服务", "B20261202-003", 233300, "借"),
        (date(2026, 12, 2), "收到恒信科技货款", None, 12800, "恒信科技", "B20261202-004", 246100, "贷"),
        (date(2026, 12, 3), "支付南方五金货款", 8400, None, "南方五金", "B20261203-005", 237700, "借"),
        (date(2026, 12, 3), "收到恒信科技货款", None, 5600, "恒信科技", "B20261203-005", 243300, "贷"),
        (date(2026, 12, 4), "支付员工工资", 36000, None, "本公司代发", "B20261204-007", 207300, "借"),
        (date(2026, 12, 4), "收到华东贸易货款", None, 9900, "华东贸易", "B20261204-008", 217200, "贷"),
        (date(2026, 12, 5), "支付恒信科技货款", 3200, None, "恒信科技", "B20261205-009", 214000, "借"),
        (date(2026, 12, 5), "收到远方物流货款", None, 15000, "远方物流", "B20261205-010", 229000, "贷"),
        ("12月06日", "支付云海服务费", 2600, None, "云海服务", "B20261206-011", 226400, "借"),
        (date(2026, 12, 6), "收到恒信科技货款", None, 7500, "恒信科技", "B20261206-012", 233900, "贷"),
        (date(2026, 12, 7), "支付南方五金货款", 12000, None, "南方五金", "B20261207-013", 231900, "借"),
        (date(2026, 12, 7), "收到华东贸易货款", None, 4300, "华东贸易", "B20261207-014", 236200, "贷"),
        (date(2026, 12, 8), "支付恒信科技货款", 6800, None, "恒信科技", "B20261208-015", 229400, "借"),
        (date(2026, 12, 8), "支付南方五金货款", -3500, None, "南方五金", "B20261208-016", 225900, "借"),
        (date(2026, 12, 9), "支付远方物流运费", 1800, None, "远方物流", "B20261209-017", 224100, "转"),
        (date(2026, 12, 9), "银行手续费", 1800, 1800, "中国银行", "B20261209-018", 224100, "借"),
    ]
    book = [
        (date(2026, 12, 1), "记-001", "收华东贸易货款", 58000, None, "华东贸易"),
        (date(2026, 12, 1), "记-002", "付南方五金货款", None, 23500, "南方五金"),
        (date(2026, 12, 2), "记-003", "付云海服务费", None, 1200, "云海服务"),
        (date(2026, 12, 2), "记-004", "收恒信科技货款", 12800, None, "恒信科技"),
        (date(2026, 12, 3), "记-005", "付南方五金货款", None, 8400, "南方五金"),
        (date(2026, 12, 3), "记-006", "收恒信科技货款", 5600, None, "恒信科技"),
        (date(2026, 12, 4), "记-007", "付员工工资", None, 36000, "本公司代发"),
        (date(2026, 12, 4), "记-008", "收华东贸易货款", 9900, None, "华东贸易"),
        (date(2026, 12, 5), "记-009", "付恒信科技货款", None, 3000, "恒信科技"),
        (date(2026, 12, 6), "记-010", "收恒信科技货款", 7500, None, "恒信科技"),
        (date(2026, 12, 7), "记-011", "付南方五金货款", None, 12000, "南方五金"),
        (date(2026, 12, 7), "记-012", "收华东贸易货款", 4300, None, "华东贸易"),
        (date(2026, 12, 8), "记-013", "付恒信科技货款", None, 6800, "恒信科技"),
        (date(2026, 12, 8), "记-014", "付南方五金货款", None, 3500, "南方五金"),
        (date(2026, 12, 9), "记-015", "付远方物流运费", None, 1800, "远方物流"),
        (date(2026, 12, 9), "记-016", "收远方物流运费退款", 2000, None, "远方物流"),
        (date(2026, 12, 10), "记-017", "付云海服务费", None, 900, "云海服务"),
    ]

    wb = Workbook()
    ws = wb.active
    ws.title = "流水"
    ws["A1"] = "示例银行流水（日期、户名、金额都是编的，只用来试 check / reconcile）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["交易日期", "摘要", "借方发生额", "贷方发生额", "方向", "对方户名", "流水号", "余额"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    # 每行顺序：日期、摘要、借方、贷方、对方户名、流水号、余额、方向
    for i, (d, sm, dr, cr, party, sn, bal, dk) in enumerate(bank, 3):
        vals = (d, sm, dr, cr, dk, party, sn, bal)
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j == 1 and not isinstance(v, str):
                c.number_format = "yyyy-mm-dd"
            elif j in (3, 4, 8):
                c.number_format = "#,##0.00"
    for j, w in enumerate([12, 24, 14, 14, 8, 16, 18, 14], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"

    wb2 = Workbook()
    ws = wb2.active
    ws.title = "账簿"
    ws["A1"] = "示例银行存款日记账（和左边流水是同一批业务）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["日期", "凭证号", "摘要", "收入", "支出", "往来单位"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(book, 3):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 1:
                c.number_format = "yyyy-mm-dd"
            elif j in (4, 5):
                c.number_format = "#,##0.00"
    for j, w in enumerate([12, 10, 24, 14, 14, 16], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "D3"

    wb.save(str(bpath))
    wb2.save(str(kpath))

    print(f"已存：{bpath}（{len(bank)} 笔流水）、{kpath}（{len(book)} 笔账簿）")
    print("这份示例故意留了 6 类问题，用来试 check 能不能找出来：")
    print("  1. B20261206-011 那笔日期写「12月06日」，没有年份，认不出")
    print("  2. 流水号 B20261203-005 出现两次（第 5、6 笔）")
    print("  3. 最后一笔 B20261209-018 借方、贷方都填了 1,800，净额 0")
    print("  4. 余额断点：B20261207-013 余额 231,900，按上一条 233,900 减 12,000 应为 221,900，多出 10,000")
    print("  5. B20261208-016 借方是负数 -3,500")
    print("  6. B20261209-017 方向写「转」，认不出")
    print("业务上还留了：1 笔金额不符（银行 3,200 / 账簿 3,000）、1 笔银行有账簿无（15,000）、"
          "2 笔账簿有银行无（2,000 收、900 付）。")
    print("\n接着跑：check 银行流水.xlsx 账簿.xlsx　和　reconcile 银行流水.xlsx 账簿.xlsx")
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
    print("CSV 用标准库读，Excel 用 openpyxl；本技能不需要 Word。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="br.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    for name, help_text in (
            ("reconcile", "对账：出对账结果 Excel（明细、未达账项、匹配汇总、余额调节表）"),
            ("check", "查数据：日期、流水号、借贷方、余额断点、负数、方向")):
        c = s.add_parser(name, help=help_text)
        c.add_argument("bank", help="银行流水文件（xlsx/csv）")
        c.add_argument("book", help="账簿文件（xlsx/csv）")
        c.add_argument("--bank-sheet", help="银行流水在 Excel 的第几张表")
        c.add_argument("--book-sheet", help="账簿在 Excel 的第几张表")
        c.add_argument("--tol", type=float, default=AMT_TOL, help="金额容差（元），默认 0.01")
        c.add_argument("--days", type=int, default=DAY_TOL, help="日期窗口（天），默认 3")
        if name == "reconcile":
            c.add_argument("--split", action="store_true", help="允许一笔流水对多笔账簿合计")
            c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
            c.add_argument("--bank-balance", help="银行对账单期末余额（默认取流水余额列最后一行）")
            c.add_argument("--book-balance", help="企业账面期末余额（默认按期初 + 收入 − 支出算）")
            c.add_argument("--bank-opening", help="银行期初余额（默认按流水首行余额倒推）")
            c.add_argument("--book-opening", help="账面期初余额（默认与银行期初相同）")

    c = s.add_parser("sample", help="造示例：银行流水.xlsx + 账簿.xlsx，故意留 6 类问题")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")
    return hk.run(p, {"reconcile": cmd_reconcile, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
