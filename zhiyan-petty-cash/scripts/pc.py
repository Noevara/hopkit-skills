"""备用金台账：读备用金账户（持有人、额度、期初余额）和收支流水（日期、摘要、类型、金额、
凭证号、报销单号、用途），逐笔算余额，算支出、报销冲抵、补足、未冲抵占用和可补足金额；
按月 × 用途汇总支出；查余额为负、单笔超过额度、凭证号缺失或重复、超过 30 天没冲抵、
补足后余额和额度对不上。出备用金台账 Excel（明细、余额表、按月用途、补足申请、异常清单）。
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

DISCLAIM = ("备用金台账只按表里的流水算：额度、期初余额以财务核定为准，报销冲抵以报销单审批结果为准；"
            "余额和可补足金额是账面数，钱对不对还要和库存现金、银行回单核对。")

UNOFFSET_DAYS = 30     # 超过多少天没冲抵要提醒
CENT = Decimal("0.01")

# ---------- 表头 ----------

ACC_ALIASES = {
    "holder": ("持有人", "保管人", "备用金持有人", "经办人", "出纳", "姓名", "使用人"),
    "quota": ("额度", "备用金额度", "限额", "核定额度", "核定额", "备用金限额", "定额"),
    "opening": ("期初余额", "期初金额", "期初", "年初余额", "上期结余", "上期余额", "起始余额"),
    "note": ("备注", "说明"),
}
ACC_ORDER = ["holder", "quota", "opening", "note"]
ACC_NAME = {"holder": "持有人", "quota": "额度", "opening": "期初余额", "note": "备注"}

BOOK_ALIASES = {
    "date": ("日期", "记账日期", "发生日期", "交易日期", "业务日期", "时间", "报销日期"),
    "summary": ("摘要", "事由", "说明", "内容", "业务摘要", "事项", "摘要说明"),
    "kind": ("类型", "收支类型", "业务类型", "业务性质", "收支项目", "发生类型"),
    "dir": ("方向", "收支", "借贷", "收付", "借/贷", "收支方向"),
    "amount": ("金额", "发生金额", "交易金额", "报销金额", "金额（元）", "本次金额"),
    "in_amt": ("收入金额", "收入", "借方金额", "借方", "收回金额", "补足金额"),
    "out_amt": ("支出金额", "支出", "贷方金额", "贷方", "付出金额", "支付金额"),
    "voucher": ("凭证号", "凭证编号", "记账凭证号", "凭证", "单号", "票据号", "单据号"),
    "claim": ("报销单号", "报销编号", "报销凭证号", "报销单", "原报销单号", "关联报销单", "对应报销单"),
    "use": ("用途", "费用用途", "费用类别", "用途类别", "费用项目", "支出用途", "开支用途"),
    "note": ("备注", "注释", "说明备注"),
}
BOOK_ORDER = ["date", "summary", "kind", "dir", "amount", "in_amt", "out_amt",
              "voucher", "claim", "use", "note"]
BOOK_NAME = {"date": "日期", "summary": "摘要", "kind": "类型", "dir": "方向", "amount": "金额",
             "in_amt": "收入金额", "out_amt": "支出金额", "voucher": "凭证号",
             "claim": "报销单号", "use": "用途", "note": "备注"}

KIND_OUT = ("支出", "支付", "付款", "报销", "采购", "购买", "费用", "开支", "借出", "垫付")
KIND_OFF = ("冲抵", "冲销", "冲回", "抵冲", "核销", "还款", "还回")
KIND_REP = ("补足", "补款", "补充", "拨入", "拨付", "存入", "收款", "收入", "拨补")

KIND_LABEL = {"out": "支出", "offset": "报销冲抵", "replenish": "补足", "opening": "期初", "?": "认不出"}

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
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


def score_book(cols):
    if "date" not in cols:
        return -1
    if not any(k in cols for k in ("amount", "in_amt", "out_amt")):
        return -1
    return (len(cols) + (3 if "kind" in cols or "dir" in cols else 0)
            + (2 if "summary" in cols else 0) + (2 if "voucher" in cols else 0))


def score_acc(cols):
    if "quota" not in cols and "opening" not in cols:
        return -1
    return len(cols) + (3 if "quota" in cols else 0) + (3 if "opening" in cols else 0)


def find_book_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, BOOK_ALIASES, BOOK_ORDER)
        sc = score_book(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


def find_acc_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, ACC_ALIASES, ACC_ORDER)
        sc = score_acc(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


# ---------- 读文件 ----------

def open_book(f, sheet=None):
    """一次读进所有工作表：账户表和流水表常常就在同一个文件里"""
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
    for ch in ("￥", "¥", "元", "RMB", "rmb", ",", "，", " ", " ", "　"):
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
    return q(sum(xs, Decimal("0")))


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def fmt_d(d):
    return "" if d is None else d.isoformat()


def kind_of_summary(text):
    """没有「类型」列时，摘要里出现「冲抵」「补足」也能认出来（只认这两类，支出仍是默认）"""
    t = norm(text)
    if any(k in t for k in KIND_OFF):
        return "offset"
    if any(k in t for k in KIND_REP):
        return "replenish"
    if "期初" in t or "结转" in t:
        return "opening"
    return "?"


def kind_of(text, direction):
    t = norm(text)
    if t:
        if any(k in t for k in KIND_OFF):
            return "offset"
        if any(k in t for k in KIND_REP):
            return "replenish"
        if any(k in t for k in KIND_OUT):
            return "out"
        if "期初" in t or "结转" in t:
            return "opening"
    d = norm(direction)
    if d:
        if d in ("借", "借方", "收", "收入", "入", "存入", "收方"):
            return "replenish"
        if d in ("贷", "贷方", "支", "支出", "付出", "出", "付方"):
            return "out"
    return "?"


# ---------- 解析 ----------

def parse_account(rows):
    """账户表两种写法都认：一行一条（表头 持有人/额度/期初余额），或者「额度 | 5000」的键值对"""
    acc = {}
    hrow, cols, _ = find_acc_header(rows)
    # 键值对：只认「一项一格、右边紧挨着值」的行，免得把表头行当成数据
    for i, r in enumerate(rows[:30]):
        if hrow is not None and i >= hrow:
            break
        cells = [v for v in (r or [])]
        filled = [v for v in cells if str(v if v is not None else "").strip()]
        if len(filled) != 2:
            continue
        j = next(k for k, v in enumerate(cells) if str(v if v is not None else "").strip())
        k, raw = norm(cells[j]), cells[j + 1]
        for role, al in ACC_ALIASES.items():
            if k in al and role not in acc:
                if role in ("quota", "opening"):
                    x = to_dec(raw)
                    if x is not None:
                        acc[role] = q(x)
                elif str(raw or "").strip() and norm(raw) not in sum(ACC_ALIASES.values(), ()):
                    acc[role] = str(raw).strip()
    if hrow is not None:
        for i in range(hrow + 1, len(rows)):
            row = rows[i] or []
            if not any(str(v if v is not None else "").strip() for v in row):
                continue
            for role, j in cols.items():
                if role in acc:
                    continue
                v = row[j] if j < len(row) else None
                if role in ("quota", "opening"):
                    x = to_dec(v)
                    if x is not None:
                        acc[role] = q(x)
                elif str(v or "").strip():
                    acc[role] = str(v).strip()
            break
    return acc


def parse_entries(rows, hrow, cols):
    out, bad = [], []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        summary = str(g("summary") or "").strip()
        first = summary or str(g("kind") or "").strip()
        if first.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        rec = {"row": i + 1, "summary": summary,
               "voucher": str(g("voucher") or "").strip(),
               "claim": str(g("claim") or "").strip(),
               "use": str(g("use") or "").strip(),
               "note": str(g("note") or "").strip()}
        rec["date"] = parse_date(g("date"))
        raw_date = str(g("date") if g("date") is not None else "").strip()

        amt = to_dec(g("amount"))
        inn = to_dec(g("in_amt"))
        out_ = to_dec(g("out_amt"))
        if inn is not None and inn != 0:
            amt, rec["_kind"] = inn, "replenish"
        elif out_ is not None and out_ != 0:
            amt, rec["_kind"] = out_, "out"
        k_text = kind_of(g("kind"), None)
        k_sum = kind_of_summary(g("summary")) if k_text == "?" else "?"
        k_dir = kind_of(None, g("dir"))
        rec["by_dir"] = (k_text == "?" and k_sum == "?" and k_dir != "?")
        k = k_text if k_text != "?" else (k_sum if k_sum != "?" else k_dir)
        if "_kind" in rec:
            k = rec.pop("_kind")
            rec["by_dir"] = False
        rec["kind"] = k
        rec["amount"] = q(amt) if amt is not None else None
        rec["raw"] = {"date": raw_date, "amount": g("amount") if g("amount") is not None
                      else (g("in_amt") if g("in_amt") is not None else g("out_amt"))}
        out.append(rec)
    return out, bad


# ---------- 计算 ----------

def analyze(entries, quota, opening, today, limit=UNOFFSET_DAYS, holder=""):
    rows = [dict(e) for e in entries]
    for e in rows:
        e.setdefault("offset", Decimal("0"))
        e["applied"] = Decimal("0")
        e["bal"] = None
    problems = []

    def add(lv, who, row, what, fix):
        problems.append({"lv": lv, "who": who, "row": row, "what": what, "fix": fix})

    open_rows = [e for e in rows if e["kind"] == "opening"]
    if open_rows and opening is None:
        opening = dsum(e["amount"] for e in open_rows if e["amount"] is not None)
        add("·", "账户", open_rows[0]["row"],
            f"期初余额从流水里读到 {money(opening)}（类型写了「期初」的行）",
            "更稳的写法是在账户表里单独写期初余额，流水只记发生额")
    rows = [e for e in rows if e["kind"] != "opening"]
    opening = q(opening or Decimal("0"))

    rows.sort(key=lambda e: (e["date"] or date(1900, 1, 1), e["row"]))

    # 逐行校验
    vouchers = {}
    for e in rows:
        who = e["summary"] or KIND_LABEL.get(e["kind"], "流水")
        if e["date"] is None:
            add("✘", who, e["row"],
                f"日期认不出：{(e.get('raw') or {}).get('date') or '（空）'}",
                "改成 2026-12-05、2026/12/5、2026年12月5日、20261205 或 Excel 日期；"
                "日期用来排序、算账龄，不能空着")
        if e["amount"] is None:
            add("✘", who, e["row"],
                f"金额认不出：{(e.get('raw') or {}).get('amount') if (e.get('raw') or {}).get('amount') is not None else '（空）'}",
                "只写数字（1200 或 1,200.00），别写「一千二」「约 500」")
        elif e["amount"] <= 0:
            add("✘", who, e["row"], f"金额是 {money(e['amount'])}，不是正数",
                "金额一律写正数，收支靠「类型」区分；负数会把余额算反")
        if e["kind"] == "?":
            add("✘", who, e["row"], "类型认不出，不知道这笔是支出还是收入",
                "类型只能写：支出、报销冲抵、补足（或另加「方向」列写 借/贷）；"
                "摘要写得再清楚，类型那一列也要填对")
        if not e["voucher"]:
            add("⚠", who, e["row"], "缺凭证号",
                "补上记账凭证号或单据号：对账、查账、审计都靠它；实在没有的写「无」")
        else:
            vouchers.setdefault(norm(e["voucher"]), []).append(e)
        if e["kind"] == "out" and not e["use"]:
            add("⚠", who, e["row"], "支出没写用途",
                "补上用途（办公用品、快递、差旅、水电……）：按月汇总用途要靠它")
        if e["kind"] == "out" and quota is not None and e["amount"] is not None \
                and e["amount"] > quota:
            add("✘", who, e["row"],
                f"单笔支出 {money(e['amount'])} 超过备用金额度 {money(quota)}",
                "备用金是零星开支用的，这么大一笔要走银行付款或专项借款；"
                "确实是备用金付的，先申请提高额度再入账")

    for k, es in vouchers.items():
        if len(es) > 1:
            rws = "、".join(str(x["row"]) for x in es)
            add("⚠", es[0]["summary"] or "流水", es[0]["row"],
                f"凭证号「{es[0]['voucher']}」出现 {len(es)} 次（第 {rws} 行）",
                "一张凭证一行：同一张凭证有多笔的，拆成明细行并在备注里注明；"
                "重号会让对账时分不清哪笔是哪笔")

    dir_rows = [e for e in rows if e.get("by_dir")]
    if dir_rows:
        add("·", dir_rows[0]["summary"] or "流水", dir_rows[0]["row"],
            "类型是按「方向」列推出来的：收入（借）= 现金增加（补足、冲抵），支出（贷）= 现金减少",
            "如果你的表是按银行流水的习惯记的（借 = 支出），把「类型」列填成 支出 / 报销冲抵 / 补足 再跑，"
            "免得收付记反")

    # 报销冲抵：先按报销单号配，再按日期先后的顺序补
    def usable(e):
        return e["kind"] in ("out", "offset", "replenish") and e["amount"] is not None and e["amount"] > 0

    expenses = [e for e in rows if e["kind"] == "out" and e["amount"] is not None and e["amount"] > 0]
    for e in expenses:
        e["rem"] = e["amount"]
    for o in rows:
        if o["kind"] != "offset" or o["amount"] is None:
            continue
        left = o["amount"]
        claim = norm(o["claim"])
        if claim:
            hit = [e for e in expenses if norm(e["claim"]) == claim]
            if not hit:
                add("⚠", o["summary"] or "报销冲抵", o["row"],
                    f"报销单号「{o['claim']}」在支出里找不到对应的报销单",
                    "核对报销单号是不是抄错了；找不到对应支出的冲抵，钱从哪来的说不清")
            for e in hit:
                if left <= 0:
                    break
                if e["rem"] <= 0:
                    continue
                take = min(left, e["rem"])
                e["rem"] = q(e["rem"] - take)
                o["applied"] = q(o["applied"] + take)
                left = q(left - take)
        if left > 0:
            for e in expenses:
                if left <= 0:
                    break
                if e["rem"] <= 0:
                    continue
                take = min(left, e["rem"])
                e["rem"] = q(e["rem"] - take)
                o["applied"] = q(o["applied"] + take)
                left = q(left - take)
        o["left"] = left
        if left > 0:
            add("✘", o["summary"] or "报销冲抵", o["row"],
                f"这笔冲抵 {money(o['amount'])}，只有 {money(o['applied'])} 能找到对应支出，多出 {money(left)}",
                "冲抵不能超过已发生的支出：核对是不是把补足款记成了冲抵，或者支出漏记了")

    # 逐笔余额
    bal = opening
    neg_first = None
    for e in rows:
        if not usable(e):
            e["bal"] = bal
            continue
        if e["kind"] == "out":
            bal = q(bal - e["amount"])
        else:
            bal = q(bal + e["amount"])
        e["bal"] = bal
        if bal < 0 and neg_first is None:
            neg_first = e
    balance = bal

    if neg_first is not None:
        add("✘", neg_first["summary"] or "流水", neg_first["row"],
            f"余额在这里变成 {money(neg_first['bal'])}，备用金不够支",
            "备用金花超了：要么漏记了补足，要么这笔不该从备用金出；"
            "把补足款补记上，或者改成向公司借款")
    if quota is not None and balance > quota:
        add("⚠", "余额", None,
            f"期末余额 {money(balance)} 超过额度 {money(quota)}",
            f"多出 {money(balance - quota)}：备用金不用留这么多，交回财务或者冲减下次补足")

    out_sum = dsum(e["amount"] for e in rows if e["kind"] == "out" and usable(e))
    off_sum = dsum(e["amount"] for e in rows if e["kind"] == "offset" and usable(e))
    rep_sum = dsum(e["amount"] for e in rows if e["kind"] == "replenish" and usable(e))
    unoffset = dsum(e["rem"] for e in expenses)
    can_rep = q(quota - balance) if (quota is not None and balance < quota) else Decimal("0")

    # 长期未冲抵
    over = []
    for e in expenses:
        if e["rem"] <= 0 or e["date"] is None:
            continue
        days = (today - e["date"]).days
        e["age"] = days
        if days > limit:
            over.append(e)
            add("⚠", e["summary"] or "支出", e["row"],
                f"支出 {money(e['amount'])} 还有 {money(e['rem'])} 没冲抵，已经 {days} 天（超过 {limit} 天）",
                "催报销单：先拿发票和审批单走报销，别让个人一直垫着；"
                f"确实还没报的，在台账里写清原因（--unoffset-days 可以改这个天数）")
    for e in expenses:
        e.setdefault("age", (today - e["date"]).days if e["date"] else None)

    # 补足和额度
    reps = [e for e in rows if e["kind"] == "replenish" and usable(e)]
    if reps and quota is not None:
        if balance < quota:
            add("⚠", "补足", reps[-1]["row"],
                f"补足了 {money(rep_sum)}，余额还差 {money(quota - balance)} 才回到额度 {money(quota)}",
                "补足金额按「额度 − 当前余额」算：先跑一次看可补足金额，再照着填请款单")
        elif balance == quota:
            add("·", "补足", reps[-1]["row"],
                f"补足后余额 {money(balance)}，正好等于额度",
                "余额对了，但补足不等于结清：没冲抵的支出还是要走报销")
    if unoffset > 0 and reps:
        add("·", "余额", None,
            f"余额 {money(balance)} 里，有 {money(unoffset)} 是还没冲抵的支出占用的",
            "补足只是把额度填满，未冲抵的钱仍是个人垫付；看「余额表」里的「补足后仍占用」")

    order = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: (order[p["lv"]], p["row"] or 0))

    # 按月 × 用途
    months, uses = {}, {}
    by_month = {}
    for e in rows:
        if e["kind"] != "out" or e["date"] is None or not usable(e):
            continue
        m = e["date"].strftime("%Y-%m")
        u = e["use"] or "未填用途"
        by_month.setdefault(m, {}).setdefault(u, Decimal("0"))
        by_month[m][u] = q(by_month[m][u] + e["amount"])
        months[m] = months.get(m, 0) + 1
        uses[u] = q(uses.get(u, Decimal("0")) + e["amount"])

    return {
        "rows": rows, "expenses": expenses, "problems": problems,
        "quota": quota, "opening": opening, "out": out_sum, "offset": off_sum,
        "replenish": rep_sum, "balance": balance, "can_replenish": can_rep,
        "unoffset": unoffset, "overdue": over, "by_month": by_month,
        "months": months, "uses": uses, "holder": holder or "",
        "unclosed": [e for e in expenses if e["rem"] > 0],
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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+", str(v)))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def build_xlsx(out, res, meta):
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
    ws.title = "明细"
    head = ["序号", "日期", "摘要", "类型", "支出", "收入", "余额", "用途",
            "凭证号", "报销单号", "已冲抵", "未冲抵", "备注"]
    ws.append([f"备用金台账明细（{meta['holder'] or '未写持有人'}，额度 {money(res['quota'])}）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    for j, _ in enumerate(head, 1):
        c = ws.cell(3, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    r0 = 4
    for i, e in enumerate(res["rows"], 1):
        good = e["kind"] in ("out", "offset", "replenish") and e["amount"] is not None and e["amount"] > 0
        outv = e["amount"] if (e["kind"] == "out" and good) else None
        inv = e["amount"] if (e["kind"] in ("offset", "replenish") and good) else None
        note = e["note"]
        if e["amount"] is not None and not good:
            why = "类型认不出" if e["kind"] == "?" else "金额不是正数"
            note = f"原金额 {money(e['amount'])}（{why}，未计入合计）" + ("；" + note if note else "")
        ws.append([i, fmt_d(e["date"]) or "", e["summary"], KIND_LABEL.get(e["kind"], e["kind"]),
                   float(outv) if outv is not None else None,
                   float(inv) if inv is not None else None,
                   float(e["bal"]) if e["bal"] is not None else None,
                   e["use"], e["voucher"], e["claim"],
                   float(e["applied"]) if e["applied"] else None,
                   float(e["rem"]) if e.get("rem") else None,
                   note])
        r = r0 + i - 1
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = box
        for j in (5, 6, 7, 11, 12):
            ws.cell(r, j).number_format = "#,##0.00"
        if e["bal"] is not None and e["bal"] < 0:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = red
        elif e.get("rem") and e.get("age") is not None and e["age"] > UNOFFSET_DAYS:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = yellow
    tot = r0 + len(res["rows"])
    ws.cell(tot, 1, "合计").font = Font(bold=True)
    ws.cell(tot, 3, f"共 {len(res['rows'])} 笔").font = Font(bold=True)
    ws.cell(tot, 5, float(res["out"])).number_format = "#,##0.00"
    ws.cell(tot, 6, float(res["offset"] + res["replenish"])).number_format = "#,##0.00"
    ws.cell(tot, 7, float(res["balance"])).number_format = "#,##0.00"
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).font = Font(bold=True)
        ws.cell(tot, j).fill = green
        ws.cell(tot, j).border = box
    for j, w in enumerate([6, 11, 24, 10, 12, 12, 12, 14, 12, 13, 11, 11, 16], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    # 余额表
    ws2 = wb.create_sheet("余额表")
    ws2.append(["项目", "金额（元）", "说明"])
    for j in range(1, 4):
        c = ws2.cell(1, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    rep_after = res["balance"] + res["can_replenish"]
    rows2 = [
        ("备用金额度", res["quota"], "财务核定的备用金上限"),
        ("期初余额", res["opening"], meta.get("opening_src", "")),
        ("本期支出", res["out"], "所有「支出」类型的合计"),
        ("本期报销冲抵", res["offset"], "已报销回来的钱，记入备用金"),
        ("本期补足", res["replenish"], "财务拨入的补足款"),
        ("期末余额", res["balance"], "= 期初 + 补足 + 报销冲抵 − 支出"),
        ("可补足金额", res["can_replenish"], "= 额度 − 期末余额（余额超额度时为 0）"),
        ("未冲抵占用", res["unoffset"], "支出里还没报销回来的部分，钱是个人垫着的"),
        ("补足后余额", rep_after, "按可补足金额拨足之后的余额"),
        ("补足后仍占用", res["unoffset"], "补足不冲销垫付：这部分仍是待报销的占用"),
        ("未冲抵笔数", Decimal(len(res["unclosed"])), "还没冲完的支出笔数"),
        ("超期未冲抵", Decimal(len(res["overdue"])), f"超过 {meta['limit']} 天没冲抵的笔数"),
    ]
    for name, val, note in rows2:
        ws2.append([name, float(val) if val is not None else None, note])
    for r in range(2, 2 + len(rows2)):
        ws2.cell(r, 2).number_format = "#,##0.00"
        for j in range(1, 4):
            ws2.cell(r, j).border = box
    ws2.cell(7, 1).font = Font(bold=True)
    ws2.cell(7, 2).font = Font(bold=True)
    for j, w in enumerate([18, 15, 46], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    # 按月用途
    ws3 = wb.create_sheet("按月用途")
    months = sorted(res["by_month"])
    uses = sorted(res["uses"], key=lambda u: (-res["uses"][u], u))
    ws3.append(["月份", *uses, "合计"])
    for j in range(1, len(uses) + 3):
        c = ws3.cell(1, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    for i, m in enumerate(months, 2):
        ws3.cell(i, 1, m)
        tot = Decimal("0")
        for j, u in enumerate(uses, 2):
            v = res["by_month"][m].get(u, Decimal("0"))
            tot = q(tot + v)
            c = ws3.cell(i, j, float(v) if v else None)
            c.number_format = "#,##0.00"
        c = ws3.cell(i, len(uses) + 2, float(tot))
        c.number_format = "#,##0.00"
        c.font = Font(bold=True)
    rlast = len(months) + 1
    ws3.cell(rlast + 1, 1, "合计").font = Font(bold=True)
    for j, u in enumerate(uses, 2):
        c = ws3.cell(rlast + 1, j, float(res["uses"][u]))
        c.number_format = "#,##0.00"
        c.font = Font(bold=True)
        c.fill = green
    c = ws3.cell(rlast + 1, len(uses) + 2, float(res["out"]))
    c.number_format = "#,##0.00"
    c.font = Font(bold=True)
    c.fill = green
    for r in range(1, rlast + 3):
        for j in range(1, len(uses) + 3):
            ws3.cell(r, j).border = box
    ws3.column_dimensions["A"].width = 11
    for j in range(2, len(uses) + 3):
        ws3.column_dimensions[get_column_letter(j)].width = 13

    # 补足申请
    ws4 = wb.create_sheet("补足申请")
    ws4["A1"] = "备用金补足申请单"
    ws4["A1"].font = Font(bold=True, size=14)
    ws4.merge_cells("A1:D1")
    ws4["A1"].alignment = center
    form = [
        ("持有人", res["holder"] or "　"),
        ("申请日期", meta["today"]),
        ("备用金额度", money(res["quota"])),
        ("期初余额", money(res["opening"])),
        ("本期支出", money(res["out"])),
        ("本期已报销冲抵", money(res["offset"])),
        ("当前余额", money(res["balance"])),
        ("未冲抵占用", money(res["unoffset"])),
        ("申请补足金额", money(res["can_replenish"])),
        ("补足后余额", money(res["balance"] + res["can_replenish"])),
        ("补足后仍占用", money(res["unoffset"])),
    ]
    for i, (k, v) in enumerate(form, 3):
        ws4.cell(i, 1, k).font = Font(bold=True)
        ws4.cell(i, 2, v)
        ws4.cell(i, 1).border = box
        ws4.cell(i, 2).border = box
        ws4.merge_cells(start_row=i, start_column=2, end_row=i, end_column=4)
    note_row = 3 + len(form) + 1
    ws4.cell(note_row, 1, "未冲抵明细：").font = Font(bold=True)
    ws4.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=4)
    un = res["unclosed"]
    if un:
        for i, e in enumerate(un[:10], note_row + 1):
            ws4.cell(i, 1, f"{fmt_d(e['date'])}　{e['summary']}　{e['voucher']}")
            ws4.cell(i, 4, f"{money(e['rem'])} 元")
            ws4.merge_cells(start_row=i, start_column=1, end_row=i, end_column=3)
    else:
        ws4.cell(note_row + 1, 1, "（没有未冲抵的支出）")
    sign = note_row + max(len(un[:10]), 1) + 2
    ws4.cell(sign, 1, "部门负责人：____________　　财务审核：____________　　出纳付款：____________")
    ws4.cell(sign, 1).font = Font(bold=True)
    ws4.merge_cells(start_row=sign, start_column=1, end_row=sign, end_column=4)
    tip = ("说明：补足只把额度填满，不冲销个人垫付；未冲抵的报销单要同步走完审批。"
           if res["can_replenish"] > 0 else
           "说明：当前余额已达到或超过额度，本期不用补足；未冲抵的报销单要同步走完审批。")
    ws4.cell(sign + 1, 1, tip)
    ws4.merge_cells(start_row=sign + 1, start_column=1, end_row=sign + 1, end_column=4)
    for j, w in enumerate([18, 18, 18, 20], 1):
        ws4.column_dimensions[get_column_letter(j)].width = w

    # 异常清单
    ws5 = wb.create_sheet("异常清单")
    head5 = ["级别", "行号", "对象", "问题", "怎么改"]
    ws5.append(head5)
    for j, _ in enumerate(head5, 1):
        c = ws5.cell(1, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    for i, p in enumerate(res["problems"], 2):
        ws5.append([p["lv"], p["row"] or "", p["who"], p["what"], p["fix"]])
        fill = red if p["lv"] == "✘" else (yellow if p["lv"] == "⚠" else None)
        for j in range(1, len(head5) + 1):
            ws5.cell(i, j).border = box
            ws5.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
            if fill:
                ws5.cell(i, j).fill = fill
    for j, w in enumerate([6, 7, 20, 44, 52], 1):
        ws5.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    return len(res["rows"])


def build_summary(res, meta):
    print(f"账户：{res['holder'] or '（没写持有人）'}　额度 {money(res['quota'])}　"
          f"期初 {money(res['opening'])}　流水 {len(res['rows'])} 笔")
    print(f"\n一、余额")
    print(f"  支出 {money(res['out'])}　报销冲抵 {money(res['offset'])}　补足 {money(res['replenish'])}")
    print(f"  期末余额 {money(res['balance'])}　可补足 {money(res['can_replenish'])}"
          + (f"（补足后回到 {money(res['balance'] + res['can_replenish'])}）"
             if res["can_replenish"] > 0 else ""))
    print(f"  未冲抵占用 {money(res['unoffset'])}（{len(res['unclosed'])} 笔没冲完，"
          f"超过 {meta['limit']} 天的 {len(res['overdue'])} 笔）")
    if res["unoffset"] > 0:
        print("  注意：余额是账面的钱，未冲抵的部分是个人垫付；补足只填满额度，不等于报销结清。")

    print(f"\n二、按月汇总支出用途")
    months = sorted(res["by_month"])
    if months:
        uses = sorted(res["uses"], key=lambda u: (-res["uses"][u], u))[:6]
        rows = [[m, len(res["by_month"][m])] + [money(res["by_month"][m].get(u, Decimal("0")))
                                               for u in uses] for m in months]
        rows.append(["合计", sum(len(res["by_month"][m]) for m in months)]
                    + [money(res["uses"][u]) for u in uses])
        print_table(["月份", "笔数"] + [u[:8] for u in uses], rows)
    else:
        print("  没有支出记录。")

    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    print(f"\n三、数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    for p in res["problems"][:8]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where}　{p['what']}")
    if len(res["problems"]) > 8:
        print(f"  （还有 {len(res['problems']) - 8} 条，见「异常清单」）")
    if not res["problems"]:
        print("  没发现问题。")


# ---------- 命令 ----------

def parse_args_common(a):
    return (to_dec(a.quota), to_dec(a.opening), parse_date(a.today) or date.today(),
            int(a.unoffset_days))


def load_book(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, None)
    pick = None
    if a.sheet:
        for name, rows in sheets:
            if name == a.sheet:
                pick = (name, rows)
                break
        if pick is None:
            raise hk.UserError(f"没有叫「{a.sheet}」的表；这个文件里有："
                               f"{'、'.join(n for n, _ in sheets)}")
    else:
        best = (-1, None)
        for name, rows in sheets:
            _, _, sc = find_book_header(rows)
            if sc > best[0]:
                best = (sc, (name, rows))
        if best[0] < 0:
            raise hk.UserError("没找到流水表：需要表头里有「日期」和「金额」（或收入/支出金额）两列")
        pick = best[1]
    name, rows = pick
    hrow, cols, sc = find_book_header(rows)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到流水表头：需要「日期」和「金额」两列，"
                           "表头放在前几行，别合并单元格")
    return f, name, rows, hrow, cols


def load_account(a, sheets, book_name):
    acc = {}
    if a.account:
        f2 = hk.need_file(a.account, ".xlsx", ".xlsm", ".csv")
        for _n, rows in open_book(f2, None):
            acc.update({k: v for k, v in parse_account(rows).items() if k not in acc})
    for name, rows in sheets:
        if name == book_name:
            continue
        got = parse_account(rows)
        if got:
            acc.update({k: v for k, v in got.items() if k not in acc})
    return acc


def cmd_book(a):
    quota, opening, today, limit = parse_args_common(a)
    f, sheet, rows, hrow, cols = load_book(a)
    acc = load_account(a, open_book(f, None), sheet)
    if a.holder:
        acc["holder"] = a.holder
    if quota is None:
        quota = acc.get("quota")
    if opening is None:
        opening = acc.get("opening")
    if quota is None:
        raise hk.UserError("没有备用金额度：在文件里放一张账户表（列名：额度、期初余额），"
                           "或者用 --quota 5000")
    entries, _ = parse_entries(rows, hrow, cols)
    if not entries:
        raise hk.UserError(f"「{sheet}」里只有表头，没有流水；先跑 sample 看看表该怎么填")
    res = analyze(entries, quota, opening, today, limit, holder=acc.get("holder", ""))

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "备用金台账.xlsx")
    meta = {
        "holder": res["holder"],
        "today": today.isoformat(),
        "limit": limit,
        "note": f"数据来源：{f.name}（工作表「{sheet}」）；按 {today.isoformat()} 算，"
                f"超过 {limit} 天未冲抵的标黄。额度、期初余额以财务核定为准。",
        "opening_src": "期初余额来自账户表" if acc.get("opening") is not None else "手工指定或默认 0",
    }
    build_xlsx(xls, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(BOOK_NAME[r] for r in BOOK_ORDER if r in cols))
    build_summary(res, meta)
    print("\n已生成：")
    print(f"  {xls}")
    print("    5 张表：明细（逐笔余额、已冲抵、未冲抵）、余额表（额度/余额/可补足/未冲抵占用）、"
          "按月用途、补足申请（带签字栏）、异常清单")
    print("\n补足金额按「额度 − 当前余额」算；改过流水之后重新跑一次，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    """内置小例子自检：算得对不对，不依赖任何文件"""
    print("内置例子自检（备用金台账）")

    def E(d, summary, kind, amount, voucher, use="", claim=""):
        return {"row": 0, "date": date.fromisoformat(d), "summary": summary, "kind": kind,
                "amount": q(Decimal(str(amount))), "voucher": voucher, "claim": claim,
                "use": use, "note": ""}

    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    today = date(2026, 12, 6)
    base = [
        E("2026-11-02", "购办公用品", "out", "1200", "记-001", "办公用品", "BX-001"),
        E("2026-11-05", "快递费", "out", "300", "记-002", "快递", "BX-002"),
        E("2026-11-10", "报销冲抵（第一笔部分报销）", "offset", "800", "记-003", "", "BX-001"),
        E("2026-11-15", "报销冲抵（第二笔）", "offset", "300", "记-004", "", "BX-002"),
    ]
    r = analyze(base, q(Decimal("5000")), q(Decimal("5000")), today, 30, "王会计")
    print("\n例子 1：额度 5000、期初 5000，支出 1200 + 300，报销冲抵 800 + 300")
    ok(r["balance"] == Decimal("4600.00"),
       f"余额 = 5000 − 1200 − 300 + 800 + 300 = {money(r['balance'])}（应 4,600.00）")
    ok(r["can_replenish"] == Decimal("400.00"),
       f"可补足 = 额度 − 余额 = {money(r['can_replenish'])}（应 400.00）")
    ok(r["unoffset"] == Decimal("400.00"),
       f"未冲抵占用 = 1200 − 800 = {money(r['unoffset'])}（第二笔 300 已冲，应 400.00）")
    ok(r["out"] == Decimal("1500.00") and r["offset"] == Decimal("1100.00"),
       f"支出合计 {money(r['out'])}、报销冲抵合计 {money(r['offset'])}")

    r2 = analyze(base + [E("2026-11-20", "财务补足", "replenish", "400", "记-005")],
                 q(Decimal("5000")), q(Decimal("5000")), today, 30, "王会计")
    print("\n例子 2：再补足 400，余额回到额度")
    ok(r2["balance"] == Decimal("5000.00"), f"补足 400 后余额 = {money(r2['balance'])}（应 5,000.00）")
    ok(r2["can_replenish"] == Decimal("0.00"), "可补足变成 0.00")
    ok(r2["unoffset"] == Decimal("400.00"),
       f"补足不冲销垫付：未冲抵占用仍是 {money(r2['unoffset'])}（补足掩盖了占用）")

    print("\n例子 3：单笔 6200 超过额度、凭证号缺失")
    r3 = analyze([E("2026-11-03", "付印刷费", "out", "6200", "记-010", "印刷"),
                  E("2026-11-04", "买纸", "out", "200", "", "办公用品")],
                 q(Decimal("5000")), q(Decimal("5000")), today, 30)
    lv = {(p["lv"], p["row"]) for p in r3["problems"]}
    ok(any(p["lv"] == "✘" and "超过备用金额度" in p["what"] for p in r3["problems"]),
       "单笔 6200 超过额度 5000 → 报 ✘")
    ok(any(p["lv"] == "⚠" and "缺凭证号" in p["what"] for p in r3["problems"]),
       "凭证号缺失 → 报 ⚠")
    ok(r3["balance"] == Decimal("-1400.00"),
       f"余额 = 5000 − 6200 − 200 = {money(r3['balance'])}")

    print("\n例子 4：期初 1000 支出 1500，余额为负")
    r4 = analyze([E("2026-11-03", "付押金", "out", "1500", "记-011", "其他")],
                 q(Decimal("5000")), q(Decimal("1000")), today, 30)
    ok(any(p["lv"] == "✘" and "余额在这里变成" in p["what"] for p in r4["problems"]),
       "期初 1000 支出 1500 → 余额为负，报 ✘")

    print("\n例子 5：超过 30 天没冲抵（--unoffset-days 可配）")
    r5 = analyze([E("2026-10-01", "买耗材", "out", "500", "记-020", "办公用品")],
                 q(Decimal("5000")), q(Decimal("5000")), today, 30)
    ok(any("没冲抵" in p["what"] and "66 天" in p["what"] for p in r5["problems"]),
       "10-01 的支出到 12-06 已 66 天未冲抵 → 报 ⚠")
    r5b = analyze([E("2026-10-01", "买耗材", "out", "500", "记-020", "办公用品")],
                  q(Decimal("5000")), q(Decimal("5000")), today, 90)
    ok(not any("没冲抵" in p["what"] for p in r5b["problems"]),
       "--unoffset-days 90 时同样一笔不再提醒（天数可配）")

    print("\n例子 6：按月汇总用途")
    r6 = analyze([E("2026-11-01", "买办公用品", "out", "300", "记-030", "办公用品"),
                  E("2026-11-02", "打款", "replenish", "500", "记-031")],
                 q(Decimal("5000")), q(Decimal("5000")), today, 30)
    ok(r6["by_month"]["2026-11"]["办公用品"] == Decimal("300.00"), "按月汇总：2026-11 办公用品 300.00")

    print("\n例子 7：金额精度（Decimal，四舍五入到分）")
    r7 = analyze([E("2026-11-01", "付零钱", "out", "0.10", "记-040", "其他"),
                  E("2026-11-02", "付零钱", "out", "0.20", "记-041", "其他")],
                 q(Decimal("5000")), q(Decimal("5000")), today, 30)
    ok(r7["out"] == Decimal("0.30"), "0.10 + 0.20 = 0.30（用 Decimal，不出现 0.30000000000000004）")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：余额、可补足、未冲抵占用、超额度、缺凭证、余额为负、超期提醒、按月汇总、金额精度都对。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = parse_date(a.today) or date.today()

    def d(n):
        return today + timedelta(days=int(n))

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "备用金流水.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "备用金流水.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()

    ws = wb.active
    ws.title = "备用金账户"
    ws["A1"] = "备用金账户（示例，数字是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    for j, (k, v) in enumerate([("持有人", "王会计"), ("额度", 5000), ("期初余额", 5000),
                                ("起用日", d(-60))], 1):
        ws.cell(3, j, k).font = Font(bold=True)
        ws.cell(3, j).fill = head_fill
        ws.cell(3, j).alignment = Alignment(horizontal="center")
        c = ws.cell(4, j, v)
        if j == 4:
            c.number_format = "yyyy-mm-dd"
        if j in (2, 3):
            c.number_format = "#,##0.00"
    for j, w in enumerate([10, 10, 12, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws["A6"] = "额度 5,000 元、期初余额 5,000 元。下面的「收支流水」就是 SKILL.md 里的手算例子："
    ws["A7"] = "支出 1200 + 300，报销冲抵 800 + 300 → 余额 4,600，可补足 400，未冲抵占用 400。"
    ws.merge_cells("A6:D6")
    ws.merge_cells("A7:D7")

    ws2 = wb.create_sheet("收支流水")
    ws2["A1"] = "收支流水（类型写：支出 / 报销冲抵 / 补足）"
    ws2["A1"].font = Font(bold=True, size=12)
    head = ["日期", "摘要", "类型", "金额", "凭证号", "报销单号", "用途", "备注"]
    for j, h in enumerate(head, 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    rows = [
        (d(-50), "购办公用品（打印纸、墨盒）", "支出", 1200, "记-1201", "BX-001", "办公用品", ""),
        (d(-47), "快递费", "支出", 300, "记-1202", "BX-002", "快递", ""),
        (d(-40), "报销冲抵（第一笔部分报销）", "报销冲抵", 800, "记-1203", "BX-001", "", "1200 只报了 800"),
        (d(-36), "报销冲抵（第二笔）", "报销冲抵", 300, "记-1204", "BX-002", "", "300 全额报回"),
    ]
    for i, r in enumerate(rows, 4):
        for j, v in enumerate(r, 1):
            c = ws2.cell(i, j, v)
            if j == 1:
                c.number_format = "yyyy-mm-dd"
            if j == 4:
                c.number_format = "#,##0.00"
    for j, w in enumerate([12, 30, 12, 11, 11, 12, 12, 16], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("问题示例")
    ws3["A1"] = "问题示例表：故意留了 6 处问题，跑 book --sheet 问题示例 看会不会被抓出来"
    ws3["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(head, 1):
        c = ws3.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    bad = [
        (d(-20), "付设备款", "支出", 6200, "记-1301", "", "设备", "1. 单笔超过额度 5000"),
        (d(-18), "买打印纸", "支出", 200, "", "", "办公用品", "2. 缺凭证号"),
        (d(-70), "买文件夹", "支出", 150, "记-1303", "", "办公用品", "3. 超过 30 天没冲抵"),
        (d(-15), "买了个打印机", "记账", 800, "记-1304", "", "办公用品", "4. 类型认不出"),
        (d(-12), "付水电费", "支出", -60, "记-1305", "", "水电", "5. 金额是负数"),
        (d(-10), "财务补足", "补足", 4000, "记-1306", "", "", "6. 补足后余额超过额度"),
        (d(-9), "冲抵", "报销冲抵", 5000, "记-1307", "BX-999", "", "多出来的冲抵，找不到对应支出"),
    ]
    for i, r in enumerate(bad, 4):
        for j, v in enumerate(r, 1):
            c = ws3.cell(i, j, v)
            if j == 1:
                c.number_format = "yyyy-mm-dd"
            if j == 4:
                c.number_format = "#,##0.00"
    for j, w in enumerate([12, 26, 12, 11, 11, 12, 12, 26], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    print(f"已存：{out}（三张表：备用金账户、收支流水、问题示例）")
    print("「收支流水」是手算例子：额度 5000、期初 5000，支出 1200 + 300，报销冲抵 800 + 300。")
    print("跑完 book 应该看到：余额 4,600.00　可补足 400.00　未冲抵占用 400.00。")
    print("「问题示例」留了 6 处问题（超额度、缺凭证、超 30 天未冲抵、类型认不出、金额负数、"
          "补足后超额度），用来试检查。")
    print("\n接着跑：book 备用金流水.xlsx　和　book 备用金流水.xlsx --sheet 问题示例")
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
    p = argparse.ArgumentParser(prog="pc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("book", help="出备用金台账 Excel（明细、余额表、按月用途、补足申请、异常清单）")
    c.add_argument("file", help="备用金流水文件（xlsx/csv，账户表可以和流水在同一个文件里）")
    c.add_argument("--sheet", help="流水在 Excel 的第几张表")
    c.add_argument("--account", help="单独的账户表文件（持有人、额度、期初余额）")
    c.add_argument("--quota", help="直接指定备用金额度（元）")
    c.add_argument("--opening", help="直接指定期初余额（元）")
    c.add_argument("--holder", help="直接指定持有人")
    c.add_argument("--unoffset-days", type=int, default=UNOFFSET_DAYS,
                   help="超过多少天没冲抵要提醒，默认 30")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算账龄（默认今天）")

    c = s.add_parser("check", help="内置小例子自检：余额、可补足、未冲抵、超额度、超期提醒算得对不对")
    c.add_argument("--today", help="自检用的基准日（默认 2026-12-06，固定值方便核对）")

    c = s.add_parser("sample", help="造示例：备用金账户 + 收支流水（手算例子）+ 问题示例表")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="示例日期按哪天往前排（默认今天）")
    return hk.run(p, {"book": cmd_book, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
