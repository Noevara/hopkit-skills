"""审计报告复核：读审计报告要素表（报告文号、被审计单位、收件人、意见类型、事务所、
签字注册会计师、报告日期、报表日、说明段）和报表数据（科目、期末数、期初数、本年数、上年数），
查要素缺失、意见类型与说明段不匹配、文号重复、报告日期早于报表日，勾稽资产 = 负债 + 权益、
流动资产合计 = 分项之和、净利润与未分配利润变动、现金流量表期末 = 期初 + 净增加，
再对一遍附注金额；出复核清单、勾稽差异表、问题汇总三份 Excel。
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

DISCLAIM = ("复核按表里的要素和数字做：表里没写、写得对不上的算问题，不替客户补数；"
            "勾稽只核有行项目的科目，附注只核给出的金额。最终意见以签字会计师的判断为准。")

TOL = Decimal("0.01")
OPINIONS = ("无保留", "带强调事项", "保留", "否定", "无法表示")
NEED_PARA = ("保留", "否定", "无法表示", "带强调事项")

CURRENT_ASSETS = ("货币资金", "交易性金融资产", "衍生金融资产", "应收票据", "应收账款",
                  "应收款项融资", "预付款项", "其他应收款", "存货", "合同资产",
                  "持有待售资产", "一年内到期的非流动资产", "其他流动资产")

# ---------- 表头 ----------

REP_ALIASES = {
    "no": ("报告文号", "文号", "报告编号", "审计报告编号", "报告号", "报告编码"),
    "entity": ("被审计单位", "被审计单位名称", "单位名称", "公司名称", "客户名称"),
    "to": ("收件人", "报告收件人", "报送对象", "致"),
    "opinion": ("意见类型", "审计意见", "审计意见类型", "意见", "意见种类"),
    "firm": ("事务所", "会计师事务所", "事务所名称", "审计机构"),
    "sign": ("签字注册会计师", "签字会计师", "注册会计师", "签字人", "签字"),
    "rdate": ("报告日期", "出具日期", "签发日期", "签署日期", "报告日"),
    "bdate": ("报表日", "资产负债表日", "报表截止日", "会计期间截止日", "期末日"),
    "para": ("说明段", "强调事项段", "强调事项", "形成保留意见的基础", "形成否定意见的基础",
             "形成无法表示意见的基础", "说明段内容", "关键审计事项"),
    "note": ("备注", "其他说明"),
}
REP_ORDER = ["no", "entity", "to", "opinion", "firm", "sign", "rdate", "bdate", "para", "note"]
REP_NAME = {"no": "报告文号", "entity": "被审计单位", "to": "收件人", "opinion": "意见类型",
            "firm": "事务所", "sign": "签字注册会计师", "rdate": "报告日期", "bdate": "报表日",
            "para": "说明段", "note": "备注"}

FIN_ALIASES = {
    "item": ("科目", "项目", "行项目", "报表项目", "会计科目", "名称"),
    "end": ("期末数", "期末余额", "期末金额", "年末数", "年末余额", "本期期末"),
    "begin": ("期初数", "期初余额", "年初数", "年初余额", "本期期初"),
    "cur": ("本年数", "本期数", "本年金额", "本期金额", "本年累计", "本年累计数"),
    "prev": ("上年数", "上期数", "上年金额", "上期金额", "上年同期"),
    "note": ("备注",),
}
FIN_ORDER = ["item", "end", "begin", "cur", "prev", "note"]
FIN_NAME = {"item": "科目", "end": "期末数", "begin": "期初数", "cur": "本年数", "prev": "上年数",
            "note": "备注"}

NOTE_ALIASES = {
    "item": ("项目", "科目", "报表项目", "披露项目", "名称"),
    "end": ("附注金额", "披露金额", "金额", "期末余额", "附注数"),
    "note": ("备注", "说明"),
}
NOTE_ORDER = ["item", "end", "note"]
NOTE_NAME = {"item": "项目", "end": "附注金额", "note": "备注"}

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


def norm_text(s):
    t = str(s or "").lower()
    t = re.sub(r"[\s　()（）\[\]【】,，。、；;：:·\-—_/／*×%％]+", "", t)
    return t


def norm_opinion(v):
    t = norm_text(v)
    if not t:
        return ""
    if "无法表示" in t or "无法出具" in t or "拒绝表示" in t:
        return "无法表示"
    if "否定" in t:
        return "否定"
    if "强调" in t:
        return "带强调事项"
    if "保留" in t and "无保留" not in t:
        return "保留"
    if "无保留" in t or t in ("标准", "清洁", "标准无保留"):
        return "无保留"
    return ""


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


def load_table(f, sheet, aliases, order, need, label, name_map):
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
                           "、".join(name_map[r] for r in need) + "；表头放在前几行，别合并单元格")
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
    neg = s.startswith("(") and s.endswith(")")
    m = re.search(r"[+-]?\d+(?:\.\d+)?", s)
    if not m:
        return None
    d = Decimal(m.group(0))
    return -d if neg and d > 0 else d


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def money(x):
    return "—" if x is None else f"{x:,.2f}"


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

def parse_reports(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        rec = {
            "row": i + 1,
            "no": str(g("no") or "").strip(),
            "entity": str(g("entity") or "").strip(),
            "to": str(g("to") or "").strip(),
            "opinion_raw": str(g("opinion") or "").strip(),
            "firm": str(g("firm") or "").strip(),
            "sign": str(g("sign") or "").strip(),
            "rdate": parse_date(g("rdate")),
            "rdate_raw": str(g("rdate") or "").strip(),
            "bdate": parse_date(g("bdate")),
            "bdate_raw": str(g("bdate") or "").strip(),
            "para": str(g("para") or "").strip(),
            "note": str(g("note") or "").strip(),
        }
        rec["opinion"] = norm_opinion(rec["opinion_raw"])
        if not any([rec["no"], rec["entity"], rec["to"], rec["opinion_raw"], rec["firm"],
                    rec["sign"], rec["rdate_raw"], rec["bdate_raw"], rec["para"]]):
            continue
        out.append(rec)
    return out


def parse_fin(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        item = str(g("item") or "").strip()
        if not item:
            continue
        if item.startswith(("合计行", "说明")):
            continue
        vals = {k: parse_num(g(k)) for k in ("end", "begin", "cur", "prev")}
        out.append({"row": i + 1, "item": item, "vals": vals,
                    "note": str(g("note") or "").strip()})
    return out


def parse_notes(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        item = str(g("item") or "").strip()
        if not item:
            continue
        out.append({"row": i + 1, "item": item, "amt": parse_num(g("end")),
                    "note": str(g("note") or "").strip()})
    return out


# ---------- 找科目 ----------

def find_item(items, *names):
    for nm in names:
        t = norm_text(nm)
        for it in items:
            if norm_text(it["item"]) == t:
                return it
    for nm in names:
        t = norm_text(nm)
        if not t:
            continue
        cand = [it for it in items if t in norm_text(it["item"])]
        if cand:
            return min(cand, key=lambda x: len(norm_text(x["item"])))
    return None


def val(it, *pref):
    if it is None:
        return None
    for k in pref:
        if it["vals"].get(k) is not None:
            return it["vals"][k]
    return None


# ---------- 检查 ----------

def check_reports(reps):
    issues = []
    seen = {}
    for r in reps:
        where = f"第 {r['row']} 行" + (f"（{r['no']}）" if r["no"] else "")
        label = r["no"] or r["entity"] or f"第 {r['row']} 行"
        for key, name in (("no", "报告文号"), ("to", "收件人"), ("opinion_raw", "意见类型"),
                          ("sign", "签字注册会计师"), ("rdate", "报告日期")):
            if not str(r.get(key) or "").strip():
                issues.append({"cat": "报告要素", "where": where, "lv": "✘", "report": label, "rows": [r["row"]],
                               "what": f"缺{name}",
                               "fix": f"补上{name}；报告要素不全，事务所归档和对外报送都会被退"})
        if r["opinion_raw"] and not r["opinion"]:
            issues.append({"cat": "意见类型", "where": where, "lv": "✘", "report": label, "rows": [r["row"]],
                           "what": f"意见类型「{r['opinion_raw']}」认不出",
                           "fix": "只能写 无保留 / 带强调事项 / 保留 / 否定 / 无法表示 之一"})
        if not r["entity"]:
            issues.append({"cat": "报告要素", "where": where, "lv": "⚠", "report": label, "rows": [r["row"]],
                           "what": "缺被审计单位", "fix": "补上被审计单位全称"})
        if not r["firm"]:
            issues.append({"cat": "报告要素", "where": where, "lv": "⚠", "report": label, "rows": [r["row"]],
                           "what": "缺事务所名称", "fix": "补上会计师事务所全称"})
        if not r["bdate"]:
            issues.append({"cat": "报告要素", "where": where, "lv": "⚠", "report": label, "rows": [r["row"]],
                           "what": "缺报表日", "fix": "补上资产负债表日，日期倒挂和勾稽都要用它"})
        elif r["rdate"] and r["rdate"] < r["bdate"]:
            issues.append({"cat": "日期", "where": where, "lv": "✘", "report": label, "rows": [r["row"]],
                           "what": f"报告日期 {fmt_d(r['rdate'])} 早于报表日 {fmt_d(r['bdate'])}",
                           "fix": "报告日期不能早于报表日：按实际签发日改，或者核对报表日是不是写错了"})
        if r["opinion"] in NEED_PARA and not r["para"]:
            issues.append({"cat": "意见类型", "where": where, "lv": "✘", "report": label, "rows": [r["row"]],
                           "what": f"{r['opinion']}意见没有说明段",
                           "fix": "保留/否定/无法表示/带强调事项都要有说明段（形成意见的基础或强调事项），空着等于意见没交代清楚"})
        if r["opinion"] == "无保留" and r["para"]:
            issues.append({"cat": "意见类型", "where": where, "lv": "⚠", "report": label, "rows": [r["row"]],
                           "what": "无保留意见却写了说明段",
                           "fix": "真要强调事项，意见类型改成「带强调事项」；否则说明段要删掉或并到关键审计事项"})
        if r["no"]:
            seen.setdefault(r["no"], []).append(r)
    for no, lst in seen.items():
        if len(lst) > 1:
            issues.append({"cat": "文号", "where": "第 " + "、".join(str(x["row"]) for x in lst) + " 行",
                           "lv": "✘", "report": no, "rows": [x["row"] for x in lst], "what": f"报告文号 {no} 重复 {len(lst)} 次",
                           "fix": "一文一号：重复的多半是照抄了上一份，改成本份报告的编号"})
    return issues


def cross_checks(items):
    rows = []
    missing = []

    def add(name, left, right, note, ok=None):
        if left is None or right is None:
            rows.append({"name": name, "left": None, "right": None, "diff": None,
                         "ok": None, "note": note})
            return
        diff = left - right
        good = abs(diff) <= TOL if ok is None else ok
        rows.append({"name": name, "left": left, "right": right, "diff": diff,
                     "ok": good, "note": note})

    # 资产 = 负债 + 所有者权益
    a = find_item(items, "资产总计", "资产合计", "资产总额")
    l = find_item(items, "负债合计", "负债总计", "负债总额")
    e = find_item(items, "所有者权益合计", "股东权益合计", "所有者权益或股东权益合计",
                  "所有者权益（或股东权益）合计", "净资产合计")
    for col, tag in (("end", "期末"), ("begin", "期初")):
        if not (a and l and e):
            miss = [n for n, x in (("资产总计", a), ("负债合计", l), ("所有者权益合计", e)) if not x]
            rows.append({"name": f"资产 = 负债 + 所有者权益（{tag}）", "left": None, "right": None,
                         "diff": None, "ok": None, "note": "缺行项目：" + "、".join(miss)})
            continue
        lv, ev = val(a, col), val(l, col)
        sv = val(e, col)
        if lv is None or sv is None:
            rows.append({"name": f"资产 = 负债 + 所有者权益（{tag}）", "left": None, "right": None,
                         "diff": None, "ok": None, "note": f"缺{tag}数"})
            continue
        add(f"资产 = 负债 + 所有者权益（{tag}）", lv, sv + ev,
            f"资产 {money(lv)}；负债 {money(sv)} + 权益 {money(ev)}")

    # 流动资产合计 = 分项之和
    ca = find_item(items, "流动资产合计")
    parts = [(n, find_item(items, n)) for n in CURRENT_ASSETS]
    found = [(n, it) for n, it in parts if it is not None]
    for col, tag in (("end", "期末"), ("begin", "期初")):
        tv = val(ca, col) if ca else None
        if tv is None:
            rows.append({"name": f"流动资产合计 = 分项之和（{tag}）", "left": None, "right": None,
                         "diff": None, "ok": None, "note": "缺「流动资产合计」这一行"})
            continue
        if not found:
            rows.append({"name": f"流动资产合计 = 分项之和（{tag}）", "left": None, "right": None,
                         "diff": None, "ok": None,
                         "note": "没认出流动资产分项（货币资金、应收账款、存货等）"})
            continue
        s = sum((val(it, col) or Decimal(0)) for _, it in found)
        add(f"流动资产合计 = 分项之和（{tag}）", tv, s,
            "分项：" + "、".join(n for n, _ in found))

    # 净利润与未分配利润变动
    ue = find_item(items, "未分配利润")
    ni = find_item(items, "净利润", "归属于母公司所有者的净利润")
    sy = find_item(items, "提取盈余公积", "提取法定盈余公积")
    dv = find_item(items, "应付股利", "对所有者的分配", "分配股利", "利润分配", "提取任意盈余公积")
    if ue and ni:
        beg, end = val(ue, "begin"), val(ue, "end")
        if beg is None or end is None:
            rows.append({"name": "未分配利润变动 vs 净利润（本年）", "left": None, "right": None,
                         "diff": None, "ok": None, "note": "缺未分配利润期初或期末数"})
        else:
            profit = val(ni, "cur", "end")
            syv = val(sy, "cur", "end") or Decimal(0)
            dvv = val(dv, "cur", "end") or Decimal(0)
            if profit is None:
                rows.append({"name": "未分配利润变动 vs 净利润（本年）", "left": None, "right": None,
                             "diff": None, "ok": None, "note": "缺净利润本年数"})
            else:
                add("未分配利润变动 vs 净利润（本年）", end - beg, profit - syv - dvv,
                    f"期末 {money(end)} − 期初 {money(beg)}；净利润 {money(profit)} − 提取盈余公积 "
                    f"{money(syv)} − 分配 {money(dvv)}")
    else:
        rows.append({"name": "未分配利润变动 vs 净利润（本年）", "left": None, "right": None,
                     "diff": None, "ok": None, "note": "缺「未分配利润」或「净利润」行项目"})

    # 现金流量表：期末 = 期初 + 净增加
    cf_end = find_item(items, "期末现金及现金等价物余额", "现金及现金等价物期末余额", "期末现金余额")
    cf_beg = find_item(items, "期初现金及现金等价物余额", "现金及现金等价物期初余额", "期初现金余额")
    cf_net = find_item(items, "现金及现金等价物净增加额", "净增加额", "现金净增加额")
    cash = find_item(items, "货币资金")
    for cur, prev, tag in (("cur", "prev", "本年"), ("prev", None, "上年")):
        if not (cf_end and cf_beg and cf_net):
            rows.append({"name": f"现金流量表期末 = 期初 + 净增加（{tag}）", "left": None, "right": None,
                         "diff": None, "ok": None,
                         "note": "缺「期末/期初现金及现金等价物余额」或「净增加额」行"})
            continue
        ev = val(cf_end, cur, "end")
        bv = val(cf_beg, cur, "end")
        nv = val(cf_net, cur, "end")
        if ev is None or bv is None or nv is None:
            rows.append({"name": f"现金流量表期末 = 期初 + 净增加（{tag}）", "left": None, "right": None,
                         "diff": None, "ok": None, "note": f"缺{tag}数"})
            continue
        add(f"现金流量表期末 = 期初 + 净增加（{tag}）", ev, bv + nv,
            f"期末 {money(ev)}；期初 {money(bv)} + 净增加 {money(nv)}")

    if cash and cf_end:
        c1 = val(cash, "end")
        c2 = val(cf_end, "cur", "end")
        if c1 is not None and c2 is not None:
            add("现金及现金等价物期末余额 = 货币资金期末数", c2, c1,
                f"现金流量表 {money(c2)}；资产负债表货币资金 {money(c1)}（有受限资金时允许差）")
    return rows


def note_checks(notes, items):
    rows = []
    seen = {}
    for n in notes:
        seen.setdefault(norm_text(n["item"]), []).append(n)
    for n in notes:
        if len(seen[norm_text(n["item"])]) > 1:
            rows.append({"name": f"附注项目重复：{n['item']}", "lv": "⚠",
                         "note": "同一个项目在附注里出现多次，先确认是不是合并了两版",
                         "nrow": n["row"]})
            continue
        tgt = find_item(items, n["item"])
        if tgt is None:
            rows.append({"name": f"附注项目在报表里找不到：{n['item']}", "lv": "⚠",
                         "note": "报表里没有同名科目，核对一下名称写法", "nrow": n["row"]})
            continue
        rv = val(tgt, "end", "cur", "begin", "prev")
        if rv is None:
            rows.append({"name": f"附注金额无法比对：{n['item']}", "lv": "⚠",
                         "note": "报表这一行没有金额", "nrow": n["row"]})
            continue
        if n["amt"] is None:
            rows.append({"name": f"附注金额为空：{n['item']}", "lv": "⚠",
                         "note": "附注写了项目但没填金额", "nrow": n["row"]})
            continue
        diff = n["amt"] - rv
        if abs(diff) > TOL:
            rows.append({"name": f"附注金额与报表不一致：{n['item']}", "lv": "⚠",
                         "note": f"附注 {money(n['amt'])}；报表 {money(rv)}；差 {money(diff)}",
                         "nrow": n["row"]})
    return rows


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


def build_list(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")
    wrap = Alignment(vertical="top", wrap_text=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "复核清单"
    head = ["序号", "类别", "位置", "问题", "严重度", "怎么改"]
    allrows = list(res["issues"]) + [
        {"cat": "附注", "where": f"第 {n['nrow']} 行", "lv": n["lv"], "what": n["name"],
         "fix": n["note"]} for n in res["note_rows"]]
    bad = sum(1 for x in allrows if x["lv"] == "✘")
    ws.append([f"审计报告复核清单（共 {len(allrows)} 条：✘ {bad}、⚠ {len(allrows) - bad}；"
               f"复核报告 {res['nrep']} 份）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _head(ws, 3, head, head_fill, box, center)
    r0 = 4
    for i, it in enumerate(allrows, 1):
        ws.append([i, it["cat"], it["where"], it["what"], it["lv"], it["fix"]])
        r = r0 + i - 1
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = box
            ws.cell(r, j).alignment = wrap if j in (3, 4, 6) else center
        ws.cell(r, 5).fill = red if it["lv"] == "✘" else yellow
    _widths(ws, [6, 12, 26, 52, 8, 52])
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("口径说明")
    ws2["A1"] = "这份清单怎么查的"
    ws2["A1"].font = Font(bold=True, size=12)
    notes = [
        ("要素", "报告文号、收件人、意见类型、签字注册会计师、报告日期缺一项就是 ✘；"
                 "被审计单位、事务所、报表日缺了算 ⚠"),
        ("意见类型", "无保留 / 带强调事项 / 保留 / 否定 / 无法表示；保留、否定、无法表示、带强调事项都必须有说明段，"
                     "标准无保留不该带说明段"),
        ("文号", "同一份表里报告文号重复，标出来：一文一号，重复多半是照抄了上一份"),
        ("日期", "报告日期早于报表日 = 日期倒挂，✘"),
        ("资产平衡", "资产总计 = 负债合计 + 所有者权益合计，差超过 0.01 算不平"),
        ("流动资产", "流动资产合计 = 货币资金、应收账款、存货等分项之和，只加认得出的分项"),
        ("未分配利润", "期末 − 期初 = 净利润 − 提取盈余公积 − 分配股利（没这两行按 0 算）"),
        ("现金流量", "期末现金及现金等价物 = 期初 + 净增加额；另和资产负债表货币资金对一次"),
        ("附注", "附注金额和报表同一科目对，差超过 0.01 标 ⚠"),
        ("口径", "只核表里有的行项目，缺行的地方写「缺数据」，不替报表补数；金额按元，不要混万元"),
    ]
    for i, (k, v) in enumerate(notes, 3):
        ws2.cell(i, 1, k).font = Font(bold=True)
        ws2.cell(i, 2, v)
        ws2.cell(i, 1).border = box
        ws2.cell(i, 2).border = box
        ws2.cell(i, 2).alignment = wrap
    _widths(ws2, [12, 92])
    wb.save(str(out))


def build_diff(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    green = PatternFill("solid", fgColor="E2EFDA")
    gray = PatternFill("solid", fgColor="EDEDED")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")
    wrap = Alignment(vertical="top", wrap_text=True)

    rows = res["diffs"]
    bad = sum(1 for d in rows if d["ok"] is False)
    wb = Workbook()
    ws = wb.active
    ws.title = "勾稽差异"
    head = ["序号", "检查项", "左边", "右边", "差额（左−右）", "结果", "说明"]
    ws.append([f"勾稽差异表（共 {len(rows)} 项：平 {sum(1 for d in rows if d['ok'] is True)}、"
               f"不平 {bad}、缺数据 {sum(1 for d in rows if d['ok'] is None)}）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _head(ws, 3, head, head_fill, box, center)
    r0 = 4
    for i, d in enumerate(rows, 1):
        res_txt = "平" if d["ok"] is True else ("不平" if d["ok"] is False else "缺数据")
        ws.append([i, d["name"],
                   None if d["left"] is None else float(d["left"]),
                   None if d["right"] is None else float(d["right"]),
                   None if d["diff"] is None else float(d["diff"]),
                   res_txt, d["note"]])
        r = r0 + i - 1
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = box
            ws.cell(r, j).alignment = wrap if j in (2, 7) else center
            if j in (3, 4, 5):
                ws.cell(r, j).number_format = "#,##0.00"
        if d["ok"] is True:
            ws.cell(r, 6).fill = green
        elif d["ok"] is False:
            ws.cell(r, 6).fill = red
            ws.cell(r, 5).fill = red
        else:
            ws.cell(r, 6).fill = gray
    _widths(ws, [6, 44, 16, 16, 16, 9, 56])
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("报表索引")
    ws2.append(["科目", "期末数", "期初数", "本年数", "上年数", "备注"])
    _head(ws2, 1, ["科目", "期末数", "期初数", "本年数", "上年数", "备注"], head_fill, box, center)
    for it in res["items"]:
        ws2.append([it["item"],
                    None if it["vals"]["end"] is None else float(it["vals"]["end"]),
                    None if it["vals"]["begin"] is None else float(it["vals"]["begin"]),
                    None if it["vals"]["cur"] is None else float(it["vals"]["cur"]),
                    None if it["vals"]["prev"] is None else float(it["vals"]["prev"]),
                    it["note"]])
    for r in range(2, ws2.max_row + 1):
        for j in range(1, 7):
            ws2.cell(r, j).border = box
            if j in (2, 3, 4, 5):
                ws2.cell(r, j).number_format = "#,##0.00"
    _widths(ws2, [30, 16, 16, 16, 16, 26])
    wb.save(str(out))


def build_summary(out, res, meta):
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
    ws.title = "总览"
    ws["A1"] = "审计报告复核汇总"
    ws["A1"].font = Font(bold=True, size=14)
    ws.append([])
    ws.append(["项目", "数值", "说明"])
    _head(ws, ws.max_row, ["项目", "数值", "说明"], head_fill, box, center)
    rows = [
        ("复核报告份数", res["nrep"], "报告要素表里的行数"),
        ("报表行项目", res["nitem"], "报表数据里认出的科目行"),
        ("附注项目", res["nnote"], "附注表里的行（没给附注就是 0）"),
        ("问题合计", len(res["issues"]) + len(res["note_rows"]), "✘ + ⚠"),
        ("✘ 必须改", res["bad"], "要素缺失、文号重复、意见类型不匹配、日期倒挂、勾稽不平"),
        ("⚠ 留意", res["warn"] + len(res["note_rows"]), "建议核对的项（含附注不一致）"),
        ("勾稽不平", sum(1 for d in res["diffs"] if d["ok"] is False), "资产、流动分项、未分配利润、现金流"),
        ("附注不一致", sum(1 for n in res["note_rows"] if n["lv"] == "⚠"), "附注金额和报表对不上"),
    ]
    for k, v, n in rows:
        ws.append([k, v, n])
        r = ws.max_row
        for j in range(1, 4):
            ws.cell(r, j).border = box
        ws.cell(r, 3).alignment = wrap
        if k.startswith("✘"):
            ws.cell(r, 2).fill = red
        elif k.startswith("⚠"):
            ws.cell(r, 2).fill = yellow
    ws.append([])
    base = ws.max_row + 1
    ws.cell(base, 1, "结论").font = Font(bold=True, size=12)
    ws.cell(base, 2, res["verdict"]).font = Font(bold=True, size=12)
    ws.cell(base, 2).fill = green if res["bad"] == 0 and not res["note_rows"] else red
    _widths(ws, [20, 30, 62])

    ws2 = wb.create_sheet("按类别")
    ws2.append(["类别", "✘", "⚠", "合计", "主要问题"])
    _head(ws2, 1, ["类别", "✘", "⚠", "合计", "主要问题"], head_fill, box, center)
    for cat in ("报告要素", "意见类型", "文号", "日期", "勾稽", "附注"):
        rs = [x for x in res["issues"] if x["cat"] == cat] + \
             [{"cat": "附注", "what": n["name"], "lv": n["lv"]} for n in res["note_rows"] if cat == "附注"]
        if not rs:
            continue
        bad = sum(1 for x in rs if x["lv"] == "✘")
        ws2.append([cat, bad, len(rs) - bad, len(rs), rs[0]["what"]])
        for j in range(1, 6):
            ws2.cell(ws2.max_row, j).border = box
        ws2.cell(ws2.max_row, 5).alignment = wrap
    _widths(ws2, [14, 8, 8, 8, 52])

    ws3 = wb.create_sheet("按报告")
    ws3.append(["报告文号", "被审计单位", "意见类型", "报告日期", "✘", "⚠"])
    _head(ws3, 1, ["报告文号", "被审计单位", "意见类型", "报告日期", "✘", "⚠"], head_fill, box, center)
    for rp in res["reps"]:
        rs = [x for x in res["issues"] if rp["row"] in x.get("rows", [])]
        bad = sum(1 for x in rs if x["lv"] == "✘")
        ws3.append([rp["no"], rp["entity"], rp["opinion_raw"], fmt_d(rp["rdate"]),
                    bad, len(rs) - bad])
        for j in range(1, 7):
            ws3.cell(ws3.max_row, j).border = box
    _widths(ws3, [24, 26, 14, 12, 6, 6])
    wb.save(str(out))


def print_summary(res):
    print(f"\n一、报告要素：{res['nrep']} 份")
    rows = []
    for rp in res["reps"]:
        rs = [x for x in res["issues"] if rp["row"] in x.get("rows", [])]
        bad = sum(1 for x in rs if x["lv"] == "✘")
        rows.append([trunc(rp["no"] or "（空）", 22), trunc(rp["entity"] or "（空）", 16),
                     rp["opinion_raw"] or "（空）", fmt_d(rp["rdate"]) or "（空）",
                     f"{bad} ✘", f"{len(rs) - bad} ⚠"])
    print_table(["文号", "被审计单位", "意见类型", "报告日期", "必须改", "留意"], rows)

    if res["diffs"]:
        print("\n二、勾稽")
        rows = []
        for d in res["diffs"]:
            rows.append([trunc(d["name"], 34), money(d["left"]), money(d["right"]),
                         money(d["diff"]),
                         "平" if d["ok"] is True else ("不平" if d["ok"] is False else "缺数据")])
        print_table(["检查项", "左边", "右边", "差额", "结果"], rows)

    print(f"\n三、问题：{len(res['issues'])} 条（✘ {res['bad']}、⚠ {res['warn']}）"
          + (f"；附注另有 {len(res['note_rows'])} 条" if res["note_rows"] else ""))
    for it in res["issues"][:20]:
        print(f"    {it['lv']} {it['cat']} {it['where']}：{it['what']}")
    if len(res["issues"]) > 20:
        print(f"    …还有 {len(res['issues']) - 20} 条，见复核清单.xlsx")
    for n in res["note_rows"]:
        print(f"    {n['lv']} 附注 第 {n['nrow']} 行：{n['name']}（{n['note']}）")
    print(f"\n结论：{res['verdict']}")


# ---------- 命令 ----------

def load_rep(f, sheet):
    nm, rows, hrow, cols = load_table(f, sheet, REP_ALIASES, REP_ORDER, ("opinion",), "报告要素表", REP_NAME)
    return nm, parse_reports(rows, hrow, cols), cols


def load_fin(f, sheet):
    nm, rows, hrow, cols = load_table(f, sheet, FIN_ALIASES, FIN_ORDER, ("item",), "报表数据", FIN_NAME)
    return nm, parse_fin(rows, hrow, cols), cols


def load_note(f, sheet):
    nm, rows, hrow, cols = load_table(f, sheet, NOTE_ALIASES, NOTE_ORDER, ("item",), "附注表", NOTE_NAME)
    return nm, parse_notes(rows, hrow, cols), cols


def review(reps, items, notes):
    issues = check_reports(reps)
    diffs = cross_checks(items) if items else []
    for d in diffs:
        if d["ok"] is False:
            issues.append({"cat": "勾稽", "where": "报表数据", "lv": "✘", "report": "", "rows": [],
                           "what": f"{d['name']}：差 {money(d['diff'])}（左 {money(d['left'])}，右 {money(d['right'])}）",
                           "fix": "先查是不是漏行、串行或口径不同（合并抵消、重分类），再回底稿核数"})
        elif d["ok"] is None:
            issues.append({"cat": "勾稽", "where": "报表数据", "lv": "⚠", "report": "", "rows": [],
                           "what": f"{d['name']} 没算成：{d['note']}",
                           "fix": "把缺的行项目补进报表数据，或者人工核这一项"})
    nr = note_checks(notes, items) if notes else []
    bad = sum(1 for x in issues if x["lv"] == "✘")
    warn = len(issues) - bad
    if bad == 0:
        verdict = "要素齐、勾稽平，可以出报告（仍要签字会计师过一遍）"
    elif any(x["cat"] in ("文号", "日期", "意见类型") or x["what"].startswith("缺报告文号")
             for x in issues if x["lv"] == "✘"):
        verdict = f"有 {bad} 个必须改的问题，改完再出报告"
    else:
        verdict = f"有 {bad} 个必须改的问题，先核数再出报告"
    return {"issues": issues, "diffs": diffs, "note_rows": nr, "bad": bad, "warn": warn,
            "nrep": len(reps), "nitem": len(items), "nnote": len(notes),
            "reps": reps, "items": items, "verdict": verdict}


def cmd_review(a):
    repf = hk.need_file(a.rep, ".xlsx", ".xlsm", ".csv")
    finf = hk.need_file(a.fin, ".xlsx", ".xlsm", ".csv")
    notef = hk.need_file(a.notes, ".xlsx", ".xlsm", ".csv") if a.notes else None

    rnm, reps, rcols = load_rep(repf, a.report_sheet)
    fnm, items, fcols = load_fin(finf, a.fin_sheet)
    if not reps:
        raise hk.UserError(f"「{rnm}」里只有表头，没有报告；先跑 sample 看看表该怎么填")
    if not items:
        raise hk.UserError(f"「{fnm}」里只有表头，没有科目；先跑 sample 看看表该怎么填")
    notes, nnm, ncols = [], "", {}
    if notef is not None:
        nnm, notes, ncols = load_note(notef, a.note_sheet)
        if not notes:
            raise hk.UserError(f"「{nnm}」里只有表头，没有附注项目")

    res = review(reps, items, notes)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "复核清单.xlsx")
    x2 = hk.new_path(out_dir / "勾稽差异表.xlsx")
    x3 = hk.new_path(out_dir / "问题汇总.xlsx")
    meta = {"note": f"数据来源：{repf.name}（{rnm}）{len(reps)} 份报告；{finf.name}（{fnm}）"
                    f"{len(items)} 行" + (f"；{notef.name}（{nnm}）{len(notes)} 项" if notef else "")
                    + "。" + DISCLAIM}
    build_list(x1, res, meta)
    build_diff(x2, res, meta)
    build_summary(x3, res, meta)

    print(f"读表：{repf.name}（工作表「{rnm}」）{len(reps)} 份报告；"
          f"{finf.name}（工作表「{fnm}」）{len(items)} 行" +
          (f"；{notef.name}（工作表「{nnm}」）{len(notes)} 项" if notef else "（没给附注，跳过附注核对）"))
    print("报告要素认出 " + str(len(rcols)) + " 列：" + "、".join(REP_NAME[r] for r in REP_ORDER if r in rcols))
    print("报表数据认出 " + str(len(fcols)) + " 列：" + "、".join(FIN_NAME[r] for r in FIN_ORDER if r in fcols))
    print_summary(res)
    print("\n已生成：")
    print(f"  {x1}")
    print("    复核清单（类别、位置、问题、严重度、怎么改）+ 口径说明")
    print(f"  {x2}")
    print("    勾稽差异（左右值、差额、平/不平）+ 报表索引")
    print(f"  {x3}")
    print("    问题汇总（总览、按类别、按报告）")
    print("\n改过表之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def sibling(f, names):
    for n in names:
        p = f.parent / n
        if p.is_file():
            return p
    return None


def classify(f, sheet=None):
    sheets = open_book(f, sheet)
    best = (0, None)
    for nm, rows in sheets:
        hr, cr = find_header(rows, REP_ALIASES, REP_ORDER, ("opinion",))
        hf, cf = find_header(rows, FIN_ALIASES, FIN_ORDER, ("item",))
        hn, cn = find_header(rows, NOTE_ALIASES, NOTE_ORDER, ("item", "end"))
        sc = {"rep": len(cr) if hr is not None else 0,
              "fin": len(cf) if hf is not None else 0,
              "note": len(cn) if hn is not None else 0}
        if sc["fin"] and sc["note"] and "附注金额" in [norm(x) for x in (rows[hn] or [])]:
            sc["fin"] = 0
        kind = max(sc, key=lambda k: (sc[k], k == "fin"))
        if sc[kind] > best[0]:
            best = (sc[kind], kind)
    return best[1]


def cmd_check(a):
    if not a.files:
        return inner_check()
    return file_check(a)


def file_check(a):
    files = [hk.need_file(p, ".xlsx", ".xlsm", ".csv") for p in a.files]
    if len(files) > 3:
        raise hk.UserError("check 最多看三个文件：报告要素 + 报表数据 + 附注")
    reps, items, notes, names = None, None, [], {}
    for f in files:
        kind = classify(f, a.sheet if len(files) == 1 else None)
        if kind == "rep":
            nm, reps, _ = load_rep(f, a.sheet if len(files) == 1 else None)
            names["rep"] = f"{f.name}（工作表「{nm}」）"
        elif kind == "fin":
            nm, items, _ = load_fin(f, a.sheet if len(files) == 1 else None)
            names["fin"] = f"{f.name}（工作表「{nm}」）"
        elif kind == "note":
            nm, notes, _ = load_note(f, a.sheet if len(files) == 1 else None)
            names["note"] = f"{f.name}（工作表「{nm}」）"
        else:
            raise hk.UserError(f"{f.name} 看不出是什么：报告要素要有「意见类型」，报表数据要有「科目」，"
                               "附注要有「项目」「附注金额」")
    if reps is not None and items is None:
        sib = sibling(files[0], ("报表数据.xlsx", "报表数据表.xlsx", "三张表.xlsx"))
        if sib is not None:
            nm, items, _ = load_fin(sib, None)
            names["fin"] = f"{sib.name}（工作表「{nm}」，同目录顺带读的）"
    if items is not None and reps is None:
        sib = sibling(files[0], ("报告要素.xlsx", "报告要素表.xlsx", "审计报告要素.xlsx"))
        if sib is not None:
            nm, reps, _ = load_rep(sib, None)
            names["rep"] = f"{sib.name}（工作表「{nm}」，同目录顺带读的）"
    if reps is not None and items is not None and not notes:
        sib = sibling(files[0], ("附注.xlsx", "附注表.xlsx", "报表附注.xlsx"))
        if sib is not None:
            nm, notes, _ = load_note(sib, None)
            names["note"] = f"{sib.name}（工作表「{nm}」，同目录顺带读的）"

    print("体检：")
    for k, label in (("rep", "报告要素"), ("fin", "报表数据"), ("note", "附注")):
        if k in names:
            print(f"  {names[k]}")
        elif k in ("rep", "fin"):
            print(f"  （没给{label}，相关检查跳过）")

    res = review(reps or [], items or [], notes)
    print(f"\n发现 {len(res['issues']) + len(res['note_rows'])} 个问题：")
    for it in res["issues"]:
        print(f"  {it['lv']} {it['cat']} {it['where']}：{it['what']}")
        print(f"     改法：{it['fix']}")
    for n in res["note_rows"]:
        print(f"  {n['lv']} 附注 第 {n['nrow']} 行：{n['name']}（{n['note']}）")
    if not res["issues"] and not res["note_rows"]:
        print("  没发现问题：要素齐、意见类型和说明段对得上、文号不重复、日期不倒挂。")
    bad = sum(1 for x in res["issues"] if x["lv"] == "✘") + sum(1 for n in res["note_rows"] if n["lv"] == "✘")
    total = len(res["issues"]) + len(res["note_rows"])
    print(f"\n体检完毕：{total} 个问题（✘ {bad} 必须改、⚠ {total - bad} 留意）。")
    if items is None:
        print("想连资产平不平、合计对不对一起看，把报表数据也传上：check 报告要素.xlsx 报表数据.xlsx")
    return 0


def inner_check():
    print("内置例子自检（审计报告复核）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def R(row, no, entity, to, op, sign, rd, bd, para=""):
        return {"row": row, "no": no, "entity": entity, "to": to, "opinion_raw": op,
                "opinion": norm_opinion(op), "firm": "诚信会计师事务所", "sign": sign,
                "rdate": rd, "rdate_raw": "", "bdate": bd, "bdate_raw": "", "para": para, "note": ""}

    reps = [
        R(2, "诚信审字[2026]第 012 号", "甲建设有限公司", "全体股东", "无保留", "张三、李四",
          date(2027, 3, 15), date(2026, 12, 31)),
        R(3, "诚信审字[2026]第 012 号", "乙贸易有限公司", "", "保留", "",
          date(2027, 2, 20), date(2026, 12, 31)),
        R(4, "诚信审字[2026]第 015 号", "丙科技有限公司", "董事会", "无保留", "王五",
          date(2026, 11, 30), date(2026, 12, 31), "强调事项：……"),
    ]
    iss = check_reports(reps)
    ok(any("报告文号 诚信审字[2026]第 012 号 重复" in x["what"] for x in iss), "查得出报告文号重复")
    ok(any(x["what"] == "缺收件人" for x in iss), "查得出缺收件人")
    ok(any(x["what"] == "缺签字注册会计师" for x in iss), "查得出缺签字")
    ok(any("保留意见没有说明段" in x["what"] for x in iss), "查得出保留意见没有说明段")
    ok(any("无保留意见却写了说明段" in x["what"] for x in iss), "查得出无保留带说明段")
    ok(any("早于报表日" in x["what"] for x in iss), "查得出日期倒挂")

    def I(item, end=None, begin=None, cur=None, prev=None):
        d = lambda v: None if v is None else Decimal(v)  # noqa: E731
        return {"row": 2, "item": item,
                "vals": {"end": d(end), "begin": d(begin), "cur": d(cur), "prev": d(prev)}, "note": ""}

    items = [
        I("货币资金", 500, 400), I("应收账款", 300, 250), I("存货", 200, 150),
        I("流动资产合计", 1000, 820), I("资产总计", 2000, 1800),
        I("负债合计", 1200, 1100), I("所有者权益合计", 700, 700),
        I("营业收入", None, None, 3000, 2600), I("净利润", None, None, 300, 260),
        I("提取盈余公积", None, None, 30, 26), I("应付股利", None, None, 50, 40),
        I("未分配利润", 400, 190),
        I("现金及现金等价物期初余额", None, None, 400, 350),
        I("现金及现金等价物净增加额", None, None, 80, 60),
        I("现金及现金等价物期末余额", None, None, 500, 410),
    ]
    diffs = cross_checks(items)
    d = {x["name"]: x for x in diffs}
    ok(d["资产 = 负债 + 所有者权益（期末）"]["diff"] == Decimal(100), "资产期末差 100")
    ok(d["资产 = 负债 + 所有者权益（期初）"]["ok"] is True, "资产期初平")
    ok(d["流动资产合计 = 分项之和（期末）"]["ok"] is True, "流动资产期末平")
    ok(d["流动资产合计 = 分项之和（期初）"]["diff"] == Decimal(20), "流动资产期初差 20")
    ok(d["未分配利润变动 vs 净利润（本年）"]["diff"] == Decimal(-10), "未分配利润差 -10")
    ok(d["现金流量表期末 = 期初 + 净增加（本年）"]["diff"] == Decimal(20), "现金流本年差 20")
    ok(d["现金流量表期末 = 期初 + 净增加（上年）"]["ok"] is True, "现金流上年平")
    ok(d["现金及现金等价物期末余额 = 货币资金期末数"]["ok"] is True, "现金期末和货币资金一致")

    notes = [{"row": 2, "item": "货币资金", "amt": Decimal(480), "note": ""},
             {"row": 3, "item": "应收账款", "amt": Decimal(300), "note": ""}]
    nr = note_checks(notes, items)
    ok(len(nr) == 1 and "货币资金" in nr[0]["name"], "查得出附注货币资金差 20")
    ok(norm_opinion("带强调事项段的无保留意见") == "带强调事项", "意见类型：带强调事项段的无保留意见")
    ok(norm_opinion("无法表示意见") == "无法表示", "意见类型：无法表示")
    ok(norm_opinion("标准无保留") == "无保留", "意见类型：标准无保留")

    res = review(reps, items, notes)
    ok(res["bad"] == 9, f"✘ 共 9 条，实际 {res['bad']}")
    ok(res["warn"] == 1, f"⚠ 共 1 条，实际 {res['warn']}")
    ok(len(res["note_rows"]) == 1, f"附注问题 1 条，实际 {len(res['note_rows'])}")

    if fails:
        print(f"\n自检没通过：{len(fails)} 项不对。")
        return 2
    print("\n自检通过：要素、意见类型、文号、日期、4 类勾稽、附注和问题分级都对。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    base = Path(a.out).expanduser() if a.out else Path.cwd()
    if base.suffix.lower() == ".xlsx":
        base = base.parent
    f1 = hk.new_path(base / "报告要素.xlsx")
    f2 = hk.new_path(base / "报表数据.xlsx")
    f3 = hk.new_path(base / "附注.xlsx")
    head_fill = PatternFill("solid", fgColor="DCE6F1")

    def sheet(ws, title, head, rows, widths, date_cols=()):
        ws["A1"] = title
        ws["A1"].font = Font(bold=True, size=12)
        for j, h in enumerate(head, 1):
            c = ws.cell(3, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center")
        for i, r in enumerate(rows, 4):
            for j, v in enumerate(r, 1):
                c = ws.cell(i, j, v)
                if j in date_cols and isinstance(v, date):
                    c.number_format = "yyyy-mm-dd"
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = "A4"

    wb = Workbook()
    ws = wb.active
    ws.title = "报告要素"
    rows = [
        ("诚信审字[2026]第 012 号", "甲建设有限公司", "甲建设有限公司全体股东", "无保留",
         "诚信会计师事务所", "张三、李四", date(2027, 3, 15), date(2026, 12, 31), ""),
        ("诚信审字[2026]第 012 号", "乙贸易有限公司", "", "保留",
         "诚信会计师事务所", "", date(2027, 2, 20), date(2026, 12, 31), ""),
        ("诚信审字[2026]第 015 号", "丙科技有限公司", "丙科技有限公司董事会", "无保留",
         "恒信会计师事务所", "王五", date(2026, 11, 30), date(2026, 12, 31), "强调事项：……"),
        ("诚信审字[2026]第 018 号", "丁物流有限公司", "丁物流有限公司股东会", "带强调事项",
         "诚信会计师事务所", "赵六、孙七", date(2027, 4, 10), date(2026, 12, 31),
         "强调事项：存货跌价准备计提"),
    ]
    sheet(ws, "审计报告要素（示例，文号、单位、人名都是编的）",
          ["报告文号", "被审计单位", "收件人", "意见类型", "事务所", "签字注册会计师",
           "报告日期", "报表日", "说明段"], rows, [24, 20, 26, 14, 20, 18, 12, 12, 30], (7, 8))
    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "4 份报告：第 1、4 份干净；第 2 份文号和第 1 份重复、缺收件人、缺签字、保留意见没有说明段；",
        "第 3 份报告日期 2026-11-30 早于报表日 2026-12-31（日期倒挂），无保留却写了说明段。",
        "对应的报表数据在 报表数据.xlsx，附注在 附注.xlsx。",
        "跑：review 报告要素.xlsx 报表数据.xlsx 附注.xlsx",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 86
    wb.save(str(f1))

    wb2 = Workbook()
    w2 = wb2.active
    w2.title = "报表数据"
    rows2 = [
        ("货币资金", 500, 400, None, None),
        ("应收账款", 300, 250, None, None),
        ("存货", 200, 150, None, None),
        ("流动资产合计", 1000, 820, None, None),
        ("资产总计", 2000, 1800, None, None),
        ("负债合计", 1200, 1100, None, None),
        ("所有者权益合计", 700, 700, None, None),
        ("营业收入", None, None, 3000, 2600),
        ("净利润", None, None, 300, 260),
        ("提取盈余公积", None, None, 30, 26),
        ("应付股利", None, None, 50, 40),
        ("未分配利润", 400, 190, None, None),
        ("现金及现金等价物期初余额", None, None, 400, 350),
        ("现金及现金等价物净增加额", None, None, 80, 60),
        ("现金及现金等价物期末余额", None, None, 500, 410),
    ]
    sheet(w2, "报表数据（示例，金额单位：元，数字都是编的）",
          ["科目", "期末数", "期初数", "本年数", "上年数"], rows2, [30, 14, 14, 14, 14])
    ws3 = wb2.create_sheet("说明")
    ws3["A1"] = "这份示例故意留了这些情况"
    ws3["A1"].font = Font(bold=True, size=12)
    lines = [
        "资产期末 2000 vs 负债 1200 + 权益 700 = 1900，差 100（不平）；期初 1800 是平的。",
        "流动资产期初 820 vs 分项 400+250+150 = 800，差 20；期末 1000 是平的。",
        "未分配利润 400−190=210，净利润 300−提取 30−分配 50=220，差 -10。",
        "现金流量本年 400+80=480 vs 期末 500，差 20；上年 350+60=410 是平的。",
        "现金期末 500 = 货币资金期末 500，这一项是平的。",
    ]
    for i, t in enumerate(lines, 3):
        ws3.cell(i, 1, t)
    ws3.column_dimensions["A"].width = 80
    wb2.save(str(f2))

    wb3 = Workbook()
    w3 = wb3.active
    w3.title = "附注"
    rows3 = [("货币资金", 480, "示例：附注比报表少 20"), ("应收账款", 300, ""),
             ("存货", 200, ""), ("营业收入", 3000, "")]
    sheet(w3, "附注（示例）", ["项目", "附注金额", "备注"], rows3, [26, 14, 30])
    wb3.save(str(f3))

    print(f"已存：{f1}（报告要素 4 份 + 说明）")
    print(f"已存：{f2}（报表数据 15 行 + 说明）")
    print(f"已存：{f3}（附注 4 项）")
    print("故意留的：文号重复 1 处、缺收件人 1、缺签字 1、保留意见缺说明段 1、日期倒挂 1、"
          "无保留带说明段 1、附注差 20 1。")
    print("\n接着跑：review 报告要素.xlsx 报表数据.xlsx 附注.xlsx")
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
    p = argparse.ArgumentParser(prog="sj.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("review", help="复核审计报告：出复核清单、勾稽差异表、问题汇总")
    c.add_argument("rep", help="报告要素表（xlsx/csv：文号、收件人、意见类型、签字、日期）")
    c.add_argument("fin", help="报表数据（xlsx/csv：科目、期末数、期初数、本年数、上年数）")
    c.add_argument("notes", nargs="?", help="附注表（可选：项目、附注金额）")
    c.add_argument("--report-sheet", help="报告要素在 Excel 的第几张表")
    c.add_argument("--fin-sheet", help="报表数据在 Excel 的第几张表")
    c.add_argument("--note-sheet", help="附注在 Excel 的第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件=内置例子自检；带文件=体检要素和勾稽")
    c.add_argument("files", nargs="*", help="要体检的 Excel（报告要素、报表数据、附注，可只给一个）")
    c.add_argument("--sheet", help="只看某一张表")

    c = s.add_parser("sample", help="造示例：报告要素 4 份 + 报表数据 15 行 + 附注 4 项")
    c.add_argument("--out", help="存到哪个目录")
    return hk.run(p, {"review": cmd_review, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
