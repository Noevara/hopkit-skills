"""应标可行性评估：读招标资格条件（条款号、类别、要求、是否否决项）和企业资料库
（证书、业绩、财务、人员、设备、信用），逐条判满足 / 不满足 / 待确认，算资格满足率、
否决项缺口、业绩数量差额、财务指标差额、保证金占比和工期风险，给「建议投 / 有风险 /
不建议投」三档结论；出资格核对表、缺口清单、评估结论三份 Excel。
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

DISCLAIM = ("评估只按表里的条款和资料算：资料没写、写得对不上的，一律判「待确认」，不替企业补资料；"
            "最终能不能投，还要看招标文件的实质要求和现场核实。")

CATS = ("资质", "业绩", "财务", "人员", "设备", "信用")
CAT_ALIAS = {
    "资质": ("资质", "资格", "证书", "施工资质", "许可证", "认证"),
    "业绩": ("业绩", "类似业绩", "工程业绩", "案例", "项目业绩", "同类业绩", "供货业绩"),
    "财务": ("财务", "财务状况", "财务指标", "资产", "财务能力", "财务数据"),
    "人员": ("人员", "人员配置", "项目班子", "人员要求", "班组"),
    "设备": ("设备", "机械", "机械设备", "装备", "施工设备", "机具"),
    "信用": ("信用", "信誉", "信用记录", "信用评价", "诚信", "失信"),
}

DEPOSIT_LIMIT = Decimal("2")     # 投标保证金一般不超过招标项目估算价的 2%

# ---------- 表头 ----------

BID_ALIASES = {
    "no": ("条款号", "序号", "编号", "条款编号", "条款", "项号", "资格条件编号"),
    "cat": ("类别", "条款类别", "资格类别", "分类", "类型", "资格条件类别", "条件类别"),
    "req": ("要求", "资格要求", "条件", "具体要求", "内容", "条款内容", "资格条件", "要求内容"),
    "veto": ("是否否决项", "否决项", "是否废标项", "废标项", "是否实质性条款", "实质性条款",
             "是否关键项", "关键项", "是否否决"),
    "note": ("备注", "说明"),
}
BID_ORDER = ["no", "cat", "req", "veto", "note"]
BID_NAME = {"no": "条款号", "cat": "类别", "req": "要求", "veto": "是否否决项", "note": "备注"}

ENT_ALIASES = {
    "cat": ("类别", "资料类别", "证书类别", "分类", "类型", "资料类型"),
    "name": ("名称", "资料名称", "证书名称", "项目名称", "指标名称", "名称及编号"),
    "grade": ("等级", "级别", "资质等级", "信用等级", "证书等级", "资质级别"),
    "qty": ("数量", "数目", "件数", "份数", "台数", "人数", "项数", "个数"),
    "amt": ("金额", "金额（万元）", "金额(万元)", "合同金额", "数值", "指标值", "万元"),
    "exp": ("有效期", "有效期至", "截止日期", "到期日", "证书有效期", "有效期截止"),
    "note": ("备注", "说明", "编号"),
}
ENT_ORDER = ["cat", "name", "grade", "qty", "amt", "exp", "note"]
ENT_NAME = {"cat": "类别", "name": "名称", "grade": "等级", "qty": "数量", "amt": "金额",
            "exp": "有效期", "note": "备注"}

VETO_YES = ("是", "y", "yes", "true", "1", "否决", "否决项", "废标", "废标项", "实质性",
            "关键", "必须", "强制", "√", "✔", "★")
VETO_NO = ("否", "n", "no", "false", "0", "非否决", "非否决项", "不否决", "一般", "普通",
           "-", "/", "×", "无")

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
QTY_RE = re.compile(r"(?<![\d.])(\d+(?:\.\d+)?)\s*(个|项|份|名|人|台|套|家|条|张|辆)")
AMT_RE = re.compile(r"(?<![\d.])(\d+(?:\.\d+)?)\s*(万元|万|元)")
GRADE_RE = re.compile(
    r"(特\s*级|一\s*级|二\s*级|三\s*级|四\s*级|甲\s*级|乙\s*级|丙\s*级|丁\s*级"
    r"|AAA\s*级?|AA\s*级?|BBB\s*级?|BB\s*级?|A\s*级|B\s*级)"
)
GRADE_RANK = {"特": 6, "一": 5, "甲": 5, "二": 4, "乙": 4,
              "三": 3, "丙": 3, "四": 2, "丁": 2,
              "AAA": 6, "AA": 5, "A": 4, "BBB": 3, "BB": 2, "B": 1, "C": 0, "D": -1}

EXCEL_EPOCH = date(1899, 12, 30)


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def norm_text(s):
    t = str(s or "").lower()
    t = re.sub(r"[\s　()（）\[\]【】,，。、；;：:·\-—_/／*×%％]+", "", t)
    return t


def norm_cat(v):
    t = norm_text(v)
    if not t:
        return ""
    for c in CATS:
        if t == norm_text(c):
            return c
    for c in CATS:
        if any(norm_text(a) == t for a in CAT_ALIAS[c]):
            return c
    for c in CATS:
        if any(norm_text(a) in t for a in CAT_ALIAS[c]):
            return c
    return ""


def parse_veto(v):
    if isinstance(v, bool):
        return v
    t = norm_text(v)
    if not t:
        return None
    for x in VETO_NO:
        if t == norm_text(x):
            return False
    for x in VETO_YES:
        if t == norm_text(x):
            return True
    # 「非否决」里含「否决」，先判否
    if any(k in t for k in ("非否决", "不否决", "不是否决")):
        return False
    if any(k in t for k in ("否决", "废标", "实质性", "必须", "强制", "关键", "★")):
        return True
    return None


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


def find_header(rows, aliases, order, need):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        if not all(k in cols for k in need):
            continue
        sc = len(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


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


def load_table(f, sheet, aliases, order, need, label):
    sheets = open_book(f, sheet)
    best = None
    for nm, rows in sheets:
        hrow, cols = find_header(rows, aliases, order, need)
        if hrow is None:
            continue
        if best is None or len(cols) > best[0]:
            best = (len(cols), nm, rows, hrow, cols)
    if best is None:
        raise hk.UserError(f"{f.name} 里没找到{label}：表头要有 " +
                           "、".join(BID_NAME[r] if label == "招标条件" else ENT_NAME[r] for r in need) +
                           "；表头放在前几行，别合并单元格")
    _, nm, rows, hrow, cols = best
    return nm, rows, hrow, cols


# ---------- 日期、数字 ----------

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


def parse_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, int):
        return Decimal(v)
    if isinstance(v, float):
        return Decimal(str(v))
    s = str(v).strip().replace(",", "").replace("，", "").replace(" ", "")
    if not s:
        return None
    m = re.search(r"[+-]?\d+(?:\.\d+)?", s)
    if not m:
        return None
    return Decimal(m.group(0))


def parse_qty(text):
    m = QTY_RE.search(str(text or ""))
    return Decimal(m.group(1)) if m else None


def parse_amt(text):
    m = AMT_RE.search(str(text or ""))
    if not m:
        return None
    v = Decimal(m.group(1))
    return v if m.group(2) in ("万元", "万") else (v / Decimal(10000))


def parse_grade(text):
    m = GRADE_RE.search(str(text or ""))
    return m.group(1).replace(" ", "") if m else None


def grade_rank(tok):
    t = re.sub(r"\s+", "", str(tok or "")).replace("级", "").upper()
    if not t:
        return None
    if t in GRADE_RANK:
        return GRADE_RANK[t]
    return GRADE_RANK.get(t[0])


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def num(x):
    if x is None:
        return "—"
    d = Decimal(x)
    return f"{d.normalize():f}" if d == d.to_integral() else f"{d.normalize():f}"


def fmt_d(d):
    return "" if d is None else d.isoformat()


def trunc(s, n):
    s = "" if s is None else str(s)
    out, w = "", 0
    for c in s:
        cw = 2 if unicodedata.east_asian_width(c) in "WF" else 1
        if w + cw > n:
            return out + "…"
        out += c
        w += cw
    return out


# ---------- 解析 ----------

def parse_bid(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        req = str(g("req") or "").strip()
        no = str(g("no") or "").strip()
        cat_raw = str(g("cat") or "").strip()
        if not no and not req and not cat_raw:
            continue
        if req.startswith(("合计", "小计", "总计")):
            continue
        out.append({
            "row": i + 1,
            "no": no,
            "cat_raw": cat_raw,
            "cat": norm_cat(cat_raw),
            "req": req,
            "veto": parse_veto(g("veto")),
            "veto_raw": str(g("veto") or "").strip(),
            "note": str(g("note") or "").strip(),
        })
    return out


def parse_ent(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        name = str(g("name") or "").strip()
        cat_raw = str(g("cat") or "").strip()
        if not name and not cat_raw:
            continue
        out.append({
            "row": i + 1,
            "cat_raw": cat_raw,
            "cat": norm_cat(cat_raw),
            "name": name,
            "grade": str(g("grade") or "").strip(),
            "qty": parse_num(g("qty")),
            "amt": parse_num(g("amt")),
            "exp": parse_date(g("exp")),
            "exp_raw": str(g("exp") or "").strip(),
            "note": str(g("note") or "").strip(),
        })
    return out


# ---------- 评估 ----------

def describe(e):
    bits = []
    if e["grade"]:
        bits.append(e["grade"])
    if e["qty"] is not None:
        bits.append(f"数量 {num(e['qty'])}")
    if e["amt"] is not None:
        bits.append(f"{money(e['amt'])} 万元")
    if e["exp"] is not None:
        bits.append(f"有效至 {fmt_d(e['exp'])}")
    name = e["name"] or e["cat_raw"] or "（没写名称）"
    return name + ("（" + "，".join(bits) + "）" if bits else "")


def pick_entries(req, cat, entries):
    pool = [e for e in entries if e["cat"] == cat]
    if not pool:
        return [], 0
    matched = [e for e in pool if e["name"] and norm_text(e["name"]) in norm_text(req)]
    if matched:
        return matched, len(pool)
    if len(pool) == 1:
        return pool, len(pool)
    return [], len(pool)


def evaluate(b, entries, deadline):
    cat, req = b["cat"], b["req"]
    r = {"status": "待确认", "why": "", "lack_type": "", "lack_qty": None, "lack_amt": None,
         "detail": "", "fix": ""}
    if not req:
        r["why"] = "条款要求是空的"
        r["detail"] = "无从判断"
        r["fix"] = "把招标文件里这一条的原话抄进「要求」列"
        return r
    if not cat:
        r["why"] = f"类别「{b['cat_raw'] or '（空）'}」不在 资质/业绩/财务/人员/设备/信用 里"
        r["detail"] = "没按六类归档，配不上资料"
        r["fix"] = "把类别改成六类之一，或者人工核这一条"
        return r
    picked, pooln = pick_entries(req, cat, entries)
    if not picked:
        if pooln == 0:
            r["why"] = f"资料里没有「{cat}」类的记录"
            r["fix"] = f"补一份{cat}类资料，或者确认真拿不出来（拿不出来多半是硬伤）"
        else:
            r["why"] = f"资料里「{cat}」类有 {pooln} 条，没有一条名称和要求对得上"
            r["fix"] = "把资料名称改成和条款一致的说法，或者人工核这一条"
        r["detail"] = "未找到对应资料"
        return r
    expired = [e for e in picked if e["exp"] is not None and e["exp"] < deadline]
    valid = [e for e in picked if not (e["exp"] is not None and e["exp"] < deadline)]
    r["detail"] = "；".join(describe(e) for e in picked)
    if not valid:
        r["status"] = "不满足"
        r["lack_type"] = "资料过期"
        r["why"] = "资料已过期（" + "、".join(f"{e['name']} 有效至 {fmt_d(e['exp'])}" for e in expired) + "）"
        r["fix"] = "换新证或补年检页；过期资料在评审时等于没有"
        return r

    req_qty = parse_qty(req)
    req_amt = parse_amt(req)
    req_grade = parse_grade(req)
    have_qty = sum((e["qty"] if e["qty"] is not None else Decimal(1)) for e in valid)
    have_amt = sum((e["amt"] if e["amt"] is not None else Decimal(0)) for e in valid)
    ranks = [(grade_rank(e["grade"]), e["grade"]) for e in valid if e["grade"]]
    ranks = [x for x in ranks if x[0] is not None]
    have_rank = max((x[0] for x in ranks), default=None)

    lacks, lq, la = [], None, None
    if req_qty is not None and have_qty < req_qty:
        lq = req_qty - have_qty
        lacks.append(f"数量不足：要求 {num(req_qty)}，具备 {num(have_qty)}，缺 {num(lq)}")
    if req_amt is not None and have_amt < req_amt:
        la = req_amt - have_amt
        lacks.append(f"金额不足：要求 {money(req_amt)} 万元，具备 {money(have_amt)} 万元，缺 {money(la)} 万元")
    if req_grade is not None:
        if have_rank is None:
            r["why"] = f"要求 {req_grade}，资料里没写等级"
            r["fix"] = "在「等级」列补上证书等级"
            return r
        need_rank = grade_rank(req_grade)
        if need_rank is not None and have_rank < need_rank:
            lacks.append(f"等级不足：要求 {req_grade}，最高只有 {max(ranks)[1]}")
    r["lack_qty"], r["lack_amt"] = lq, la
    if lacks:
        r["status"] = "不满足"
        r["why"] = "；".join(lacks)
        r["lack_type"] = "数量不足" if lq is not None else ("金额不足" if la is not None else "等级不足")
        r["fix"] = {"数量不足": "补合同/中标通知书，或者联合体、分包补齐",
                    "金额不足": "补更大的合同或财务数据，注意评审按哪个口径算",
                    "等级不足": "升级证书来不及就考虑联合体或放弃这一条"}[r["lack_type"]]
        return r
    r["status"] = "满足"
    r["why"] = "对照得上"
    return r


def assess(bid_rows, ent_rows, deadline, deposit, contract, duration, lead):
    clauses = []
    for b in bid_rows:
        e = evaluate(b, ent_rows, deadline)
        e.update(b)
        clauses.append(e)
    total = len(clauses)
    sat = sum(1 for c in clauses if c["status"] == "满足")
    uns = sum(1 for c in clauses if c["status"] == "不满足")
    pen = sum(1 for c in clauses if c["status"] == "待确认")
    veto = [c for c in clauses if c["veto"] is True]
    veto_gap = [c for c in veto if c["status"] != "满足"]
    qty_gap = sum((c["lack_qty"] or Decimal(0)) for c in clauses if c["cat"] == "业绩")
    amt_gap = sum((c["lack_amt"] or Decimal(0)) for c in clauses if c["cat"] == "财务")

    if veto_gap:
        tier = "不建议投"
        reason = f"有 {len(veto_gap)} 条否决项没满足：{veto_gap[0]['no'] or '第 ' + str(veto_gap[0]['row']) + ' 行'}"
    elif uns == 0 and pen == 0:
        tier = "建议投"
        reason = "全部条款都对得上，没有否决项缺口"
    elif uns == 0:
        tier = "有风险"
        reason = f"{pen} 条待确认，资料补齐前不能当满足"
    else:
        tier = "有风险"
        reason = f"{uns} 条非否决项不满足，能不能过要看评审口径"
    if veto_gap and uns:
        reason += f"；另有 {uns - len(veto_gap)} 条非否决项不满足"

    notes = []
    ratio = None
    if deposit is not None and contract:
        ratio = deposit / contract * 100
        if ratio > DEPOSIT_LIMIT:
            notes.append(f"保证金 {money(deposit)} ÷ 合同额 {money(contract)} = {ratio:.2f}%，"
                         f"超过 {DEPOSIT_LIMIT}% 上限（招标投标法实施条例），要求招标人澄清")
        else:
            notes.append(f"保证金 {money(deposit)} ÷ 合同额 {money(contract)} = {ratio:.2f}%，在 {DEPOSIT_LIMIT}% 以内")
    over = None
    if duration is not None and lead is not None:
        over = duration - lead
        if over > 0:
            notes.append(f"投标工期 {duration} 天 > 招标要求 {lead} 天，超 {over} 天，属于实质性偏离")
        else:
            notes.append(f"投标工期 {duration} 天 ≤ 招标要求 {lead} 天，工期可接受")

    return {
        "clauses": clauses, "total": total, "sat": sat, "uns": uns, "pen": pen,
        "rate": (Decimal(sat) / Decimal(total) * 100) if total else Decimal(0),
        "veto": len(veto), "veto_gap": len(veto_gap), "veto_gap_list": veto_gap,
        "qty_gap": qty_gap, "amt_gap": amt_gap,
        "tier": tier, "reason": reason, "notes": notes, "ratio": ratio,
    }


# ---------- 数据问题 ----------

def lint_bid(bid_rows):
    issues = []
    seen = {}
    for b in bid_rows:
        where = f"第 {b['row']} 行" + (f"（条款 {b['no']}）" if b["no"] else "")
        if not b["no"]:
            issues.append(("⚠", "招标条件", where, "条款号为空", "补上条款号，方便和招标文件逐条对号"))
        else:
            seen.setdefault(b["no"], []).append(b["row"])
        if not b["cat_raw"]:
            issues.append(("✘", "招标条件", where, "类别为空", "填 资质/业绩/财务/人员/设备/信用 之一"))
        elif not b["cat"]:
            issues.append(("✘", "招标条件", where, f"类别「{b['cat_raw']}」不在枚举里",
                           "改成 资质/业绩/财务/人员/设备/信用 之一，否则配不上资料、只会判待确认"))
        if not b["req"]:
            issues.append(("✘", "招标条件", where, "要求为空",
                           "把招标文件这一条的原话抄进「要求」列；空条款等于放弃核对"))
        if b["veto"] is None:
            issues.append(("⚠", "招标条件", where, f"是否否决项为空（写的是「{b.get('veto_raw', '')}」）",
                           "填 是/否；空着按「否」算，但要回招标文件确认，别漏掉废标项"))
    for no, rows in seen.items():
        if len(rows) > 1:
            issues.append(("✘", "招标条件", "第 " + "、".join(str(x) for x in rows) + " 行",
                           f"条款号 {no} 重复 {len(rows)} 次",
                           "重复的条款要么合并，要么改成不同编号；重复会让缺口数翻倍"))
    return issues


def lint_ent(ent_rows, deadline):
    issues = []
    for e in ent_rows:
        where = f"第 {e['row']} 行" + (f"（{e['name']}）" if e["name"] else "")
        if not e["name"]:
            issues.append(("✘", "企业资料", where, "名称为空", "补上证书 / 业绩 / 指标的名称，名称要和条款说法对得上"))
        if not e["cat_raw"]:
            issues.append(("✘", "企业资料", where, "类别为空", "填 资质/业绩/财务/人员/设备/信用 之一"))
        elif not e["cat"]:
            issues.append(("⚠", "企业资料", where, f"类别「{e['cat_raw']}」不在枚举里", "改成六类之一，否则配不上条款"))
        if e["qty"] is not None and e["qty"] < 0:
            issues.append(("✘", "企业资料", where, f"数量是负数：{num(e['qty'])}", "数量不能为负"))
        if e["amt"] is not None and e["amt"] < 0:
            issues.append(("✘", "企业资料", where, f"金额是负数：{money(e['amt'])}", "金额不能为负"))
        if e["exp_raw"] and e["exp"] is None:
            issues.append(("⚠", "企业资料", where, f"有效期认不出：{e['exp_raw']}",
                           "写成 2027-06-30 或 2027/6/30，Exp 日期也认"))
        if e["exp"] is not None and e["exp"] < deadline:
            issues.append(("✘", "企业资料", where, f"资料过期：有效至 {fmt_d(e['exp'])}，早于 {fmt_d(deadline)}",
                           "换新证或补年检页；过期资料在评审时不算数"))
    return issues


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

def _head(ws, row, head, fill, border, center, bold=True):
    from openpyxl.styles import Font
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=bold)
        c.fill = fill
        c.alignment = center
        c.border = border


def _widths(ws, widths):
    from openpyxl.utils import get_column_letter
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def build_check_table(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")
    wrap = Alignment(vertical="top", wrap_text=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "资格核对"
    head = ["序号", "条款号", "类别", "要求", "是否否决项", "判定", "企业具备情况", "核对说明", "备注"]
    ws.append([f"资格条件核对表（共 {res['total']} 条：满足 {res['sat']}、不满足 {res['uns']}、"
               f"待确认 {res['pen']}；满足率 {res['rate']:.1f}%）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _head(ws, 3, head, head_fill, box, center)
    r0 = 4
    for i, c in enumerate(res["clauses"], 1):
        veto = "是" if c["veto"] is True else ("否" if c["veto"] is False else "未填")
        ws.append([i, c["no"] or f"第 {c['row']} 行", c["cat"] or c["cat_raw"] or "（空）",
                   c["req"] or "（空）", veto, c["status"], c["detail"], c["why"], c["note"]])
        r = r0 + i - 1
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = box
            ws.cell(r, j).alignment = wrap if j in (4, 7, 8, 9) else center
        fill = red if c["status"] == "不满足" else (yellow if c["status"] == "待确认" else green)
        ws.cell(r, 6).fill = fill
        if c["veto"] is True and c["status"] != "满足":
            ws.cell(r, 5).fill = red
    for j in range(1, len(head) + 1):
        ws.cell(r0 + len(res["clauses"]), j).border = box
    tot = r0 + len(res["clauses"])
    ws.cell(tot, 1, "合计").font = Font(bold=True)
    ws.cell(tot, 6, f"满足率 {res['rate']:.1f}%").font = Font(bold=True)
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).fill = head_fill
    _widths(ws, [6, 10, 9, 46, 9, 9, 40, 40, 18])
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("口径说明")
    ws2["A1"] = "这份核对表怎么判的"
    ws2["A1"].font = Font(bold=True, size=12)
    notes = [
        ("配对", "同类别里，资料名称出现在条款要求原文里就算配上；同类只有一条资料时直接用它；"
                 "都配不上判「待确认」，宁可人工看一眼，也不乱套资料"),
        ("满足", "条款里能看出来的要求（数量、金额、等级）都达到，且资料在有效期内"),
        ("不满足", "数量不够、金额不够、等级不够，或者资料全部过期"),
        ("待确认", "资料里没有同类记录、名称对不上、要求写的是空的、类别认不出——都要人去补或去核"),
        ("数量", "要求里「3 项」「2 名」「2 台」这类数字；企业具备 = 对应资料数量列相加，空着按 1 算"),
        ("金额", "要求里「1500 万元」「300 万元」这类；企业资料金额列一律按万元填，多条相加"),
        ("等级", "特级>一级>二级>三级>四级，甲级>乙级>丙级>丁级，AAA>AA>A>BBB>BB>B>C；"
                 "要求写「二级及以上」按二级比"),
        ("有效期", f"有效期早于 {fmt_d(meta['deadline'])} 的资料不算数（--deadline 可改，默认今天）"),
        ("三档结论", "不建议投：有否决项没满足；建议投：全部满足；有风险：其余情况（含待确认）"),
        ("保证金", f"保证金 ÷ 合同额，超过 {DEPOSIT_LIMIT}% 提示（招标投标法实施条例的上限）"),
        ("工期", "投标承诺工期 > 招标要求工期，提示实质性偏离"),
    ]
    for i, (k, v) in enumerate(notes, 3):
        ws2.cell(i, 1, k).font = Font(bold=True)
        ws2.cell(i, 2, v)
        ws2.cell(i, 1).border = box
        ws2.cell(i, 2).border = box
        ws2.cell(i, 2).alignment = wrap
    _widths(ws2, [12, 90])

    wb.save(str(out))
    return len(res["clauses"])


def build_gaps(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")
    wrap = Alignment(vertical="top", wrap_text=True)

    gaps = [c for c in res["clauses"] if c["status"] != "满足"]
    wb = Workbook()
    ws = wb.active
    ws.title = "缺口清单"
    head = ["序号", "条款号", "类别", "缺口类型", "要求", "企业现状", "判定", "是否否决项", "怎么补"]
    ws.append([f"缺口清单（共 {len(gaps)} 条：不满足 {res['uns']}、待确认 {res['pen']}；"
               f"其中否决项缺口 {res['veto_gap']} 条）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _head(ws, 3, head, head_fill, box, center)
    r0 = 4
    for i, c in enumerate(gaps, 1):
        typ = c["lack_type"] or ("资料未提供" if c["status"] == "待确认" else "不满足")
        veto = "是" if c["veto"] is True else ("否" if c["veto"] is False else "未填")
        ws.append([i, c["no"] or f"第 {c['row']} 行", c["cat"] or c["cat_raw"] or "（空）",
                   typ, c["req"] or "（空）", c["detail"], c["status"], veto, c["fix"]])
        r = r0 + i - 1
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = box
            ws.cell(r, j).alignment = wrap if j in (5, 6, 9) else center
        if c["veto"] is True:
            ws.cell(r, 8).fill = red
        ws.cell(r, 7).fill = red if c["status"] == "不满足" else yellow
    _widths(ws, [6, 10, 9, 12, 42, 36, 9, 9, 36])
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("缺口汇总")
    ws2.append(["按类别", None, None, None, None])
    _head(ws2, 1, ["类别", "条款数", "满足", "不满足", "待确认"], head_fill, box, center)
    for cat in CATS + ("未归类",):
        rows = [c for c in res["clauses"] if (c["cat"] or "未归类") == cat]
        if not rows:
            continue
        ws2.append([cat, len(rows),
                    sum(1 for c in rows if c["status"] == "满足"),
                    sum(1 for c in rows if c["status"] == "不满足"),
                    sum(1 for c in rows if c["status"] == "待确认")])
    ws2.append(["合计", res["total"], res["sat"], res["uns"], res["pen"]])
    for j in range(1, 6):
        ws2.cell(ws2.max_row, j).font = Font(bold=True)
    ws2.append([])
    base = ws2.max_row + 1
    ws2.cell(base, 1, "否决项").font = Font(bold=True)
    ws2.cell(base, 2, f"{res['veto']} 条")
    ws2.cell(base + 1, 1, "否决项缺口").font = Font(bold=True)
    ws2.cell(base + 1, 2, f"{res['veto_gap']} 条")
    ws2.cell(base + 2, 1, "业绩数量差额").font = Font(bold=True)
    ws2.cell(base + 2, 2, f"{num(res['qty_gap'])} 项")
    ws2.cell(base + 3, 1, "财务指标差额").font = Font(bold=True)
    ws2.cell(base + 3, 2, f"{money(res['amt_gap'])} 万元")
    _widths(ws2, [16, 12, 10, 10, 10])
    wb.save(str(out))
    return len(gaps)


def build_conclusion(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")
    wrap = Alignment(vertical="top", wrap_text=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "评估结论"
    ws["A1"] = "应标可行性评估结论"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = "结论"
    ws["A2"].font = Font(bold=True)
    ws["B2"] = res["tier"]
    ws["B2"].font = Font(bold=True, size=16)
    ws["B2"].fill = {"建议投": green, "有风险": yellow, "不建议投": red}[res["tier"]]
    ws["B2"].alignment = center
    ws["A3"] = "一句话"
    ws["A3"].font = Font(bold=True)
    ws["B3"] = res["reason"]
    ws["B3"].alignment = wrap

    ws.append([])
    ws.append(["指标", "数值", "说明"])
    _head(ws, ws.max_row, ["指标", "数值", "说明"], head_fill, box, center)
    rows = [
        ("条款总数", res["total"], "招标条件表里的条款条数"),
        ("满足", res["sat"], "要求都达到且资料有效"),
        ("不满足", res["uns"], "数量/金额/等级不够，或资料过期"),
        ("待确认", res["pen"], "资料里找不到同类、要求为空、类别认不出"),
        ("资格满足率", f"{res['rate']:.1f}%", "满足 ÷ 条款总数"),
        ("否决项条款", res["veto"], "是否否决项=是 的条数"),
        ("否决项缺口", res["veto_gap"], "否决项里没满足的条数；>0 就不建议投"),
        ("业绩数量差额", f"{num(res['qty_gap'])} 项", "业绩类条款要求数量 − 具备数量，逐条正差相加"),
        ("财务指标差额", f"{money(res['amt_gap'])} 万元", "财务类条款要求金额 − 具备金额，逐条正差相加"),
        ("保证金比例", (f"{res['ratio']:.2f}%" if res["ratio"] is not None else "未提供"),
         "保证金 ÷ 合同额；--deposit 和 --contract 一起给才算"),
    ]
    for k, v, n in rows:
        ws.append([k, v, n])
        r = ws.max_row
        for j in range(1, 4):
            ws.cell(r, j).border = box
        ws.cell(r, 3).alignment = wrap

    ws.append([])
    ws.append(["风险提示", "内容"])
    _head(ws, ws.max_row, ["风险提示", "内容"], head_fill, box, center)
    if res["notes"]:
        for t in res["notes"]:
            ws.append(["提示", t])
            ws.cell(ws.max_row, 2).alignment = wrap
            for j in range(1, 3):
                ws.cell(ws.max_row, j).border = box
    else:
        ws.append(["提示", "没给保证金（--deposit/--contract）或工期（--duration/--lead），这两项没算"])
        ws.cell(ws.max_row, 2).alignment = wrap
    if res["veto_gap_list"]:
        ws.append([])
        ws.append(["否决项缺口明细", "条款 / 问题"])
        _head(ws, ws.max_row, ["否决项缺口明细", "条款 / 问题"], head_fill, box, center)
        for c in res["veto_gap_list"]:
            ws.append([c["no"] or f"第 {c['row']} 行", f"{c['cat']}：{c['req']} → {c['status']}（{c['why']}）"])
            ws.cell(ws.max_row, 2).alignment = wrap
    _widths(ws, [20, 60, 46])
    wb.save(str(out))
    return res["tier"]


def print_summary(res, meta):
    print(f"\n一、总体：条款 {res['total']} 条，满足 {res['sat']}、不满足 {res['uns']}、"
          f"待确认 {res['pen']}；资格满足率 {res['rate']:.1f}%")
    print(f"    否决项 {res['veto']} 条，缺口 {res['veto_gap']} 条；业绩数量差额 {num(res['qty_gap'])} 项；"
          f"财务指标差额 {money(res['amt_gap'])} 万元")
    print(f"    结论：{res['tier']}（{res['reason']}）")
    rows = []
    for c in res["clauses"]:
        veto = "是" if c["veto"] is True else ("否" if c["veto"] is False else "未填")
        rows.append([c["no"] or f"行{c['row']}", c["cat"] or c["cat_raw"] or "空", veto,
                     c["status"], trunc(c["req"] or "（空）", 34), trunc(c["why"], 40)])
    print("\n二、逐条")
    print_table(["条款", "类别", "否决", "判定", "要求", "说明"], rows)
    if res["notes"]:
        print("\n三、风险提示")
        for t in res["notes"]:
            print(f"    · {t}")


# ---------- 命令 ----------

def _dec(v, name):
    if v is None:
        return None
    try:
        return Decimal(str(v).replace(",", ""))
    except (InvalidOperation, ValueError):
        raise hk.UserError(f"{name} 要写数字：{v}")


def _int(v, name):
    if v is None:
        return None
    n = parse_num(v)
    if n is None or n != n.to_integral_value():
        raise hk.UserError(f"{name} 要写整数天数：{v}")
    return int(n)


def load_bid(f, sheet):
    nm, rows, hrow, cols = load_table(f, sheet, BID_ALIASES, BID_ORDER, ("cat", "req"), "招标条件")
    return nm, parse_bid(rows, hrow, cols), cols


def load_ent(f, sheet):
    nm, rows, hrow, cols = load_table(f, sheet, ENT_ALIASES, ENT_ORDER, ("cat", "name"), "企业资料")
    return nm, parse_ent(rows, hrow, cols), cols


def cmd_assess(a):
    bidf = hk.need_file(a.bid, ".xlsx", ".xlsm", ".csv")
    entf = hk.need_file(a.ent, ".xlsx", ".xlsm", ".csv")
    deadline = date.today()
    if a.deadline:
        deadline = parse_date(a.deadline)
        if deadline is None:
            raise hk.UserError(f"--deadline 认不出：{a.deadline}，写成 2026-12-31")
    deposit = _dec(a.deposit, "--deposit")
    contract = _dec(a.contract, "--contract")
    if deposit is not None and contract is None:
        raise hk.UserError("--deposit 要和 --contract 一起给，才能算保证金占合同额比例")
    if contract is not None and contract <= 0:
        raise hk.UserError("--contract 要大于 0")
    if deposit is not None and deposit <= 0:
        raise hk.UserError("--deposit 要大于 0")
    duration = _int(a.duration, "--duration")
    lead = _int(a.lead, "--lead")
    if duration is not None and lead is None:
        raise hk.UserError("--duration 要和 --lead 一起给，才能比工期")
    if lead is not None and lead <= 0:
        raise hk.UserError("--lead 要大于 0")

    bnm, bids, bcols = load_bid(bidf, a.sheet)
    enm, ents, ecols = load_ent(entf, a.ent_sheet)
    if not bids:
        raise hk.UserError(f"「{bnm}」里只有表头，没有条款；先跑 sample 看看表该怎么填")
    if not ents:
        raise hk.UserError(f"「{enm}」里只有表头，没有企业资料；先跑 sample 看看表该怎么填")

    res = assess(bids, ents, deadline, deposit, contract, duration, lead)
    issues = lint_bid(bids) + lint_ent(ents, deadline)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "资格核对表.xlsx")
    x2 = hk.new_path(out_dir / "缺口清单.xlsx")
    x3 = hk.new_path(out_dir / "评估结论.xlsx")
    meta = {
        "deadline": deadline,
        "note": (f"数据来源：{bidf.name}（工作表「{bnm}」）{len(bids)} 条 + "
                 f"{entf.name}（工作表「{enm}」）{len(ents)} 条；有效期基准日 {fmt_d(deadline)}。{DISCLAIM}"),
    }
    build_check_table(x1, res, meta)
    build_gaps(x2, res, meta)
    build_conclusion(x3, res, meta)

    print(f"读表：{bidf.name}（工作表「{bnm}」）{len(bids)} 条；{entf.name}（工作表「{enm}」）{len(ents)} 条")
    print("招标条件认出 " + str(len(bcols)) + " 列：" + "、".join(BID_NAME[r] for r in BID_ORDER if r in bcols))
    print("企业资料认出 " + str(len(ecols)) + " 列：" + "、".join(ENT_NAME[r] for r in ENT_ORDER if r in ecols))
    print_summary(res, meta)
    if issues:
        print(f"\n四、表里的数据问题 {len(issues)} 条（详见下面，先改表再重跑）")
        for lv, where, pos, what, fix in issues[:12]:
            print(f"    {lv} {where} {pos}：{what}")
        if len(issues) > 12:
            print(f"    …还有 {len(issues) - 12} 条，跑 check 看全部")
    print("\n已生成：")
    print(f"  {x1}")
    print("    资格核对（逐条判定、企业具备情况、核对说明）+ 口径说明")
    print(f"  {x2}")
    print("    缺口清单（缺口类型、怎么补）+ 缺口汇总（按类别、否决项、差额）")
    print(f"  {x3}")
    print("    评估结论（三档、各项指标、风险提示、否决项缺口明细）")
    print("\n改过表之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def sibling(f, names):
    for n in names:
        p = f.parent / n
        if p.is_file():
            return p
    return None


def cmd_check(a):
    """不带文件 = 内置小例子自检；带文件 = 体检"""
    if not a.files:
        return inner_check()
    return file_check(a)


def file_check(a):
    deadline = date.today()
    if a.deadline:
        deadline = parse_date(a.deadline)
        if deadline is None:
            raise hk.UserError(f"--deadline 认不出：{a.deadline}，写成 2026-12-31")
    files = [hk.need_file(p, ".xlsx", ".xlsm", ".csv") for p in a.files]
    if len(files) > 2:
        raise hk.UserError("check 最多看两个文件：招标条件 + 企业资料")
    bids, ents, bname, ename = None, None, "", ""
    for f in files:
        sheets = open_book(f, a.sheet if len(files) == 1 else None)
        kind = None
        for nm, rows in sheets:
            hb, _ = find_header(rows, BID_ALIASES, BID_ORDER, ("cat", "req"))
            he, _ = find_header(rows, ENT_ALIASES, ENT_ORDER, ("cat", "name"))
            if he is not None and hb is None:
                kind = "ent"
                break
            if hb is not None and he is None:
                kind = "bid"
                break
            if hb is not None and he is not None:
                kind = "bid" if ("要求" in [norm(x) for x in (rows[hb] or [])]) else "ent"
                break
        if kind is None:
            raise hk.UserError(f"{f.name} 看不出是招标条件还是企业资料：招标条件要有「类别」「要求」，"
                               "企业资料要有「类别」「名称」")
        if kind == "bid":
            nm, bids, cols = load_bid(f, a.sheet if len(files) == 1 else None)
            bname = f"{f.name}（工作表「{nm}」）"
        else:
            nm, ents, cols = load_ent(f, a.sheet if len(files) == 1 else None)
            ename = f"{f.name}（工作表「{nm}」）"

    extra = []
    if bids is not None and ents is None:
        sib = sibling(files[0], ("企业资料.xlsx", "企业资料表.xlsx", "企业资料库.xlsx"))
        if sib is not None:
            nm, ents, _ = load_ent(sib, None)
            ename = f"{sib.name}（工作表「{nm}」，同目录顺带读的）"
            extra.append(sib.name)
    if ents is not None and bids is None:
        sib = sibling(files[0], ("招标条件.xlsx", "招标条件表.xlsx", "资格条件.xlsx"))
        if sib is not None:
            nm, bids, _ = load_bid(sib, None)
            bname = f"{sib.name}（工作表「{nm}」，同目录顺带读的）"
            extra.append(sib.name)

    issues = []
    print("体检：")
    if bids is not None:
        print(f"  {bname}：条款 {len(bids)} 条")
    if ents is not None:
        print(f"  {ename}：资料 {len(ents)} 条")
    if bids is not None:
        issues += lint_bid(bids)
    if ents is not None:
        issues += lint_ent(ents, deadline)
    if bids is not None and ents is not None:
        res = assess(bids, ents, deadline, None, None, None, None)
        for c in res["veto_gap_list"]:
            issues.append(("✘", "否决项缺口", f"条款 {c['no'] or '第 ' + str(c['row']) + ' 行'}",
                           f"{c['cat']}：{c['why']}", "否决项不满足，按招标文件基本要废标；先补这一条"))

    if not issues:
        print("\n没发现问题：条款号不重复、类别都认识、要求都写了、资料都在有效期内。")
        print("体检完毕：0 个问题。")
        return 0
    print(f"\n发现 {len(issues)} 个问题：")
    for lv, where, pos, what, fix in issues:
        print(f"  {lv} {where} {pos}：{what}")
        print(f"     改法：{fix}")
    bad = sum(1 for x in issues if x[0] == "✘")
    print(f"\n体检完毕：{len(issues)} 个问题（✘ {bad} 必须改、⚠ {len(issues) - bad} 留意）。")
    if bids is None or ents is None:
        print("想连否决项缺口、资料过期一起看，把两个文件都传上：check 招标条件.xlsx 企业资料.xlsx")
    return 0


def inner_check():
    print("内置例子自检（应标可行性评估）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    D = date(2026, 12, 31)
    bids = [
        {"row": 2, "no": "3.1", "cat_raw": "资质", "cat": "资质",
         "req": "具备建筑工程施工总承包二级及以上资质", "veto": True},
        {"row": 3, "no": "3.2", "cat_raw": "资质", "cat": "资质",
         "req": "具备安全生产许可证且在有效期内", "veto": True},
        {"row": 4, "no": "3.3", "cat_raw": "业绩", "cat": "业绩",
         "req": "近三年类似工程业绩不少于 3 项，合同金额合计不低于 1500 万元", "veto": True},
        {"row": 5, "no": "3.4", "cat_raw": "业绩", "cat": "业绩",
         "req": "近三年同类市政道路业绩不少于 2 项", "veto": False},
        {"row": 6, "no": "3.5", "cat_raw": "财务", "cat": "财务",
         "req": "近一年营业收入不低于 3000 万元", "veto": True},
        {"row": 7, "no": "3.6", "cat_raw": "财务", "cat": "财务",
         "req": "净资产不低于 800 万元", "veto": False},
        {"row": 8, "no": "3.7", "cat_raw": "人员", "cat": "人员",
         "req": "项目经理不少于 2 名，具备一级建造师", "veto": True},
        {"row": 9, "no": "3.8", "cat_raw": "人员", "cat": "人员",
         "req": "专职安全员不少于 1 名", "veto": False},
        {"row": 10, "no": "3.9", "cat_raw": "设备", "cat": "设备",
         "req": "自有塔式起重机不少于 2 台", "veto": False},
        {"row": 11, "no": "3.10", "cat_raw": "信用", "cat": "信用",
         "req": "信用等级 AA 级以上，无失信被执行人记录", "veto": True},
        {"row": 12, "no": "3.10", "cat_raw": "信用", "cat": "信用", "req": "", "veto": False},
        {"row": 13, "no": "3.12", "cat_raw": "其他", "cat": "",
         "req": "具备 ISO9001 质量管理体系认证", "veto": False},
        {"row": 14, "no": "3.13", "cat_raw": "资质", "cat": "资质",
         "req": "具备市政公用工程施工总承包三级资质", "veto": None},
    ]

    def E(cat, name, grade="", qty=None, amt=None, exp=None):
        return {"row": 2, "cat_raw": cat, "cat": norm_cat(cat), "name": name, "grade": grade,
                "qty": None if qty is None else Decimal(qty),
                "amt": None if amt is None else Decimal(amt), "exp": exp, "exp_raw": ""}

    ents = [
        E("资质", "建筑工程施工总承包", "二级", exp=date(2028, 6, 30)),
        E("资质", "安全生产许可证", exp=date(2025, 12, 31)),
        E("业绩", "类似工程业绩", qty=2, amt=1200, exp=date(2027, 3, 31)),
        E("业绩", "市政道路业绩", qty=1, amt=200, exp=date(2027, 3, 31)),
        E("财务", "营业收入", amt=3500, exp=date(2027, 4, 30)),
        E("财务", "净资产", amt=750, exp=date(2027, 4, 30)),
        E("人员", "项目经理", "一级建造师", qty=1, exp=date(2027, 9, 30)),
        E("人员", "专职安全员", qty=2, exp=date(2027, 9, 30)),
        E("设备", "塔式起重机", qty=1),
        E("信用", "信用等级评价", "A", exp=date(2027, 12, 31)),
    ]
    res = assess(bids, ents, D, Decimal(100), Decimal(4000), 180, 150)

    st = {c["no"]: c["status"] for c in res["clauses"]}
    ok(res["total"] == 13, f"条款 13 条，实际 {res['total']}")
    ok(res["sat"] == 3, f"满足 3 条，实际 {res['sat']}")
    ok(res["uns"] == 7, f"不满足 7 条，实际 {res['uns']}")
    ok(res["pen"] == 3, f"待确认 3 条，实际 {res['pen']}")
    ok(f"{res['rate']:.1f}%" == "23.1%", f"资格满足率 23.1%，实际 {res['rate']:.1f}%")
    ok(st.get("3.1") == "满足", f"3.1 二级资质满足，实际 {st.get('3.1')}")
    ok(st.get("3.2") == "不满足", f"3.2 安全许可证过期判不满足，实际 {st.get('3.2')}")
    ok(st.get("3.5") == "满足", f"3.5 营业收入 3500≥3000 满足，实际 {st.get('3.5')}")
    ok(st.get("3.8") == "满足", f"3.8 安全员 2≥1 满足，实际 {st.get('3.8')}")
    ok(st.get("3.12") == "待确认", f"3.12 类别「其他」判待确认，实际 {st.get('3.12')}")
    ok(st.get("3.13") == "待确认", f"3.13 名称对不上判待确认，实际 {st.get('3.13')}")
    ok(res["veto"] == 6, f"否决项 6 条，实际 {res['veto']}")
    ok(res["veto_gap"] == 4, f"否决项缺口 4 条，实际 {res['veto_gap']}")
    ok(res["qty_gap"] == Decimal(2), f"业绩数量差额 2 项，实际 {num(res['qty_gap'])}")
    ok(res["amt_gap"] == Decimal(50), f"财务指标差额 50 万元，实际 {money(res['amt_gap'])}")
    ok(res["tier"] == "不建议投", f"结论不建议投，实际 {res['tier']}")
    ok(res["ratio"] is not None and f"{res['ratio']:.2f}" == "2.50", f"保证金比例 2.50%，实际 {res['ratio']}")

    # 三档：全满足 → 建议投
    good = [b for b in bids if b["no"] in ("3.1", "3.5", "3.8")]
    r2 = assess(good, ents, D, None, None, None, None)
    ok(r2["tier"] == "建议投", f"全部满足判建议投，实际 {r2['tier']}")
    # 三档：只有非否决项缺口 → 有风险
    r3 = assess([b for b in bids if b["no"] == "3.6"], ents, D, None, None, None, None)
    ok(r3["tier"] == "有风险", f"非否决项缺口判有风险，实际 {r3['tier']}")

    li = lint_bid(bids)
    ok(any("条款号 3.10 重复" in x[3] for x in li), "查得出条款号 3.10 重复")
    ok(any("不在枚举里" in x[3] for x in li), "查得出类别「其他」不在枚举")
    ok(any(x[3] == "要求为空" for x in li), "查得出要求为空")
    ok(any("是否否决项为空" in x[3] for x in li), "查得出否决项为空")
    le = lint_ent(ents, D)
    ok(any("资料过期" in x[3] for x in le), "查得出安全生产许可证过期")
    ok(parse_qty("不少于 3 项") == Decimal(3), "数量解析：3 项")
    ok(parse_amt("不低于 1500 万元") == Decimal(1500), "金额解析：1500 万元")
    ok(parse_grade("二级及以上") == "二级", "等级解析：二级")
    ok(grade_rank("AA") > grade_rank("A"), "等级排序：AA > A")

    if fails:
        print(f"\n自检没通过：{len(fails)} 项不对。")
        return 2
    print("\n自检通过：13 条条款的判定、三档结论、6 项缺口和 5 类数据问题都对。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    base = Path(a.out).expanduser() if a.out else Path.cwd()
    if base.suffix.lower() == ".xlsx":
        base = base.parent
    out_bid = hk.new_path(base / "招标条件.xlsx")
    out_ent = hk.new_path(base / "企业资料.xlsx")

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "招标条件"
    ws["A1"] = "招标公告资格条件（示例，条款和数字都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["条款号", "类别", "要求", "是否否决项", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    rows = [
        ("3.1", "资质", "具备建筑工程施工总承包二级及以上资质", "是", "营业执照、资质证书"),
        ("3.2", "资质", "具备安全生产许可证且在有效期内", "是", "注意有效期"),
        ("3.3", "业绩", "近三年类似工程业绩不少于 3 项，合同金额合计不低于 1500 万元", "是", "合同+中标通知书"),
        ("3.4", "业绩", "近三年同类市政道路业绩不少于 2 项", "否", ""),
        ("3.5", "财务", "近一年营业收入不低于 3000 万元", "是", "以审计报告为准"),
        ("3.6", "财务", "净资产不低于 800 万元", "否", ""),
        ("3.7", "人员", "项目经理不少于 2 名，具备一级建造师", "是", "社保在本单位"),
        ("3.8", "人员", "专职安全员不少于 1 名", "否", ""),
        ("3.9", "设备", "自有塔式起重机不少于 2 台", "否", "发票或产权证明"),
        ("3.10", "信用", "信用等级 AA 级以上，无失信被执行人记录", "是", "信用中国截图"),
        ("3.10", "信用", "", "否", "示例：重复条款号 + 要求为空"),
        ("3.12", "其他", "具备 ISO9001 质量管理体系认证", "否", "示例：类别不在枚举里"),
        ("3.13", "资质", "具备市政公用工程施工总承包三级资质", "", "示例：否决项空着 + 名称对不上"),
    ]
    for i, r in enumerate(rows, 4):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([10, 9, 56, 11, 26], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "13 条条款、10 条企业资料，跑 assess 能看出满足、不满足、待确认三种判定。",
        "条款号 3.10 出现两次（重复）；3.12 类别写「其他」（不在枚举）；",
        "3.10 第二行要求空着；3.13 的是否否决项空着。",
        "企业资料里安全生产许可证有效至 2025-12-31，早于基准日 → 资料过期 → 否决项缺口。",
        "业绩 2 项 / 1200 万元 vs 要求 3 项 / 1500 万元；净资产 750 vs 要求 800；",
        "项目经理 1 名 vs 要求 2 名；塔吊 1 台 vs 要求 2 台；信用 A vs 要求 AA。",
        "跑：assess 招标条件.xlsx 企业资料.xlsx --deposit 100 --contract 4000 --duration 180 --lead 150",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 80
    wb.save(str(out_bid))

    wb2 = Workbook()
    w2 = wb2.active
    w2.title = "企业资料"
    w2["A1"] = "企业资料库（示例，证书编号、金额都是编的）"
    w2["A1"].font = Font(bold=True, size=12)
    head2 = ["类别", "名称", "等级", "数量", "金额", "有效期", "备注"]
    for j, h in enumerate(head2, 1):
        c = w2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    rows2 = [
        ("资质", "建筑工程施工总承包", "二级", None, None, date(2028, 6, 30), "证书编号 A123"),
        ("资质", "安全生产许可证", "", None, None, date(2025, 12, 31), "已过期，待换新证"),
        ("业绩", "类似工程业绩", "", 2, 1200, date(2027, 3, 31), "近三年，金额单位万元"),
        ("业绩", "市政道路业绩", "", 1, 200, date(2027, 3, 31), ""),
        ("财务", "营业收入", "", None, 3500, date(2027, 4, 30), "2025 年度，万元"),
        ("财务", "净资产", "", None, 750, date(2027, 4, 30), "2025 年末，万元"),
        ("人员", "项目经理", "一级建造师", 1, None, date(2027, 9, 30), "社保在本单位"),
        ("人员", "专职安全员", "", 2, None, date(2027, 9, 30), ""),
        ("设备", "塔式起重机", "", 1, None, None, "自有"),
        ("信用", "信用等级评价", "A", None, None, date(2027, 12, 31), "无失信记录"),
    ]
    for i, r in enumerate(rows2, 4):
        for j, v in enumerate(r, 1):
            c = w2.cell(i, j, v)
            if j == 6 and isinstance(v, date):
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([9, 26, 14, 8, 10, 13, 24], 1):
        w2.column_dimensions[get_column_letter(j)].width = w
    w2.freeze_panes = "A4"
    wb2.save(str(out_ent))

    print(f"已存：{out_bid}（招标条件 13 条 + 说明）")
    print(f"已存：{out_ent}（企业资料 10 条）")
    print("故意留的：条款号重复 1 处、类别不认识 1 条、要求为空 1 条、否决项为空 1 条、"
          "资料过期 1 条、否决项缺口 4 条。")
    print("\n接着跑：assess 招标条件.xlsx 企业资料.xlsx --deposit 100 --contract 4000 "
          "--duration 180 --lead 150")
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
    p = argparse.ArgumentParser(prog="yb.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("assess", help="逐条核对资格条件，出资格核对表、缺口清单、评估结论")
    c.add_argument("bid", help="招标条件表（xlsx/csv：条款号、类别、要求、是否否决项）")
    c.add_argument("ent", help="企业资料表（xlsx/csv：类别、名称、等级、数量、金额、有效期）")
    c.add_argument("--sheet", help="招标条件在 Excel 的第几张表")
    c.add_argument("--ent-sheet", help="企业资料在 Excel 的第几张表")
    c.add_argument("--deadline", help="资料有效期基准日，默认今天，写成 2026-12-31")
    c.add_argument("--deposit", help="投标保证金金额（和 --contract 一起给）")
    c.add_argument("--contract", help="招标项目合同额 / 估算价（和 --deposit 一起给）")
    c.add_argument("--duration", help="投标承诺工期（天，和 --lead 一起给）")
    c.add_argument("--lead", help="招标要求工期（天，和 --duration 一起给）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件=内置例子自检；带文件=体检条款和数据")
    c.add_argument("files", nargs="*", help="要体检的 Excel（招标条件、企业资料，可只给一个）")
    c.add_argument("--sheet", help="只看某一张表")
    c.add_argument("--deadline", help="资料有效期基准日，默认今天")

    c = s.add_parser("sample", help="造示例：招标条件 13 条 + 企业资料 10 条")
    c.add_argument("--out", help="存到哪个目录")
    return hk.run(p, {"assess": cmd_assess, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
