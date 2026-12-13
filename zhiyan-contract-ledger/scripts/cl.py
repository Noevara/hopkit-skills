"""合同台账·到期提醒：读合同表（合同名称、对方单位、金额、签订日、生效日、到期日、付款节点、付款条件、
续签提醒天数、负责人、状态），算到期前 N 天提醒、付款节点提醒、续签提醒；查到期日早于生效日、金额缺失、
付款节点合计与合同金额不符、到期未续签、已过期仍标「履行中」、缺违约/管辖条款标记；出《合同台账.xlsx》
（状态、剩余天数、下次提醒，带公式）、《到期提醒.ics》（每个到期/付款节点一条日历）和《风险清单.docx》。
只用标准库 + openpyxl + python-docx，在本机算，不联网、不调模型、不上传数据。"""
from __future__ import annotations

import argparse
import hashlib
import re
import sys
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

import hk_route as hk

DEFAULT_DAYS = 30      # 到期前多少天提醒（命令行 --days）
DEFAULT_RENEW = 30     # 表里没写续签提醒天数时按 30 天
DISCLAIM = ("台账只按表里的数算：金额、日期、状态是用户填的，提醒日也是按填的日期推出来的。"
            "合同是否已经履行完、款是否已经付过、能不能自动续签，要看合同原件和付款凭证。")

# ---------- 表头 ----------

ALIASES = {
    "name": ["合同名称", "合同名", "协议名称", "合同标题", "协议名", "合同/协议", "名称", "合同", "协议"],
    "party": ["对方单位", "对方公司", "对方名称", "相对方", "供应商名称", "客户名称",
              "供应商", "客户", "对方", "乙方", "甲方"],
    "amount": ["合同金额", "含税金额", "合同总额", "合同价款", "总金额", "合同额", "金额", "价款", "总价"],
    "sign": ["签订日期", "签署日期", "签订日", "签署日", "签约日期", "签约日", "签订", "签署", "签约"],
    "start": ["生效日期", "生效日", "开始日期", "起始日期", "履行开始日期", "履行开始", "生效", "开始"],
    "end": ["到期日期", "到期日", "终止日期", "结束日期", "届满日期", "合同到期日", "合同到期",
            "到期", "终止", "结束", "届满"],
    "nodes": ["付款节点", "付款计划", "收款节点", "收款计划", "付款安排", "节点计划", "付款进度", "节点"],
    "terms": ["付款条件", "付款方式", "结算方式", "结算条件", "支付条件", "付款条款"],
    "renew": ["续签提醒天数", "续签提醒", "提醒天数", "提前提醒天数", "提前提醒", "提前天数", "续签天数", "续签"],
    "owner": ["负责人", "经办人", "责任人", "跟进人", "跟单", "负责"],
    "status": ["合同状态", "当前状态", "履行状态", "状态"],
    "breach": ["违约条款", "违约责任", "违约金", "违约"],
    "juris": ["管辖条款", "争议解决", "争议管辖", "管辖", "争议"],
}
ROLE_ORDER = ["name", "party", "amount", "sign", "start", "end", "nodes", "terms",
              "renew", "owner", "status", "breach", "juris"]
ROLE_NAME = {"name": "合同名称", "party": "对方单位", "amount": "金额", "sign": "签订日", "start": "生效日",
             "end": "到期日", "nodes": "付款节点", "terms": "付款条件", "renew": "续签提醒天数",
             "owner": "负责人", "status": "状态", "breach": "违约条款", "juris": "管辖条款"}
REQUIRED = ("name", "end")
EXCLUDE = ("合计", "小计", "总计", "剩余", "占比", "比重", "天数", "笔数", "编号", "序号")

ACTIVE = ("履行中", "执行中", "生效中", "有效", "在履行", "正常")
TERMINAL = ("已终止", "已解除", "解除", "已归档", "归档", "已续签", "续签完成", "已到期", "已失效", "已关闭",
            "终止", "失效")
YES = ("有", "是", "√", "✓", "已约定", "约定", "y", "yes", "1", "true", "有约定")
NO = ("无", "否", "×", "x", "没", "没有", "未约定", "none", "n", "no", "0", "false")


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s\u00a0]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def unit_of(h):
    s = str(h or "")
    if "亿元" in s:
        return 1e8
    if "千元" in s:
        return 1e3
    if "万元" in s or "万" in s:
        return 1e4
    return 1


def detect_columns(headers):
    """先精确匹配，再按最长别名匹配，避免「付款条件」被「付款节点」抢走"""
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in ROLE_ORDER:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in ALIASES[role]:
                found[role] = i
                used.add(i)
                break
    cand = []
    for ri, role in enumerate(ROLE_ORDER):
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i in used or not h or any(t in h for t in EXCLUDE):
                continue
            hit = [a for a in ALIASES[role] if a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r)
        score = len(cols) + (3 if "end" in cols else 0) + (2 if "name" in cols else 0)
        if score > best[0]:
            best = (score, i, cols)
    return best[1], best[2]


def read_rows(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        import csv
        import io
        return [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)], "CSV"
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
        best = None
        for name in names:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if not rows:
                continue
            if len(rows) > 20000:
                rows = rows[:20000]
            _, cols = find_header(rows)
            score = len(cols) + (3 if "end" in cols else 0) + (2 if "name" in cols else 0)
            if best is None or score > best[0]:
                best = (score, name, rows)
        if best is None:
            raise hk.UserError("这个 Excel 是空的")
        return best[2], best[1]
    finally:
        wb.close()


# ---------- 解析 ----------

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
    r"|(?<![\d年])(?P<m>\d{1,2})\s*月\s*(?P<d>\d{1,2})\s*日?"
)

EXCEL_EPOCH = date(1899, 12, 30)


def parse_date(v, default_year=None):
    """认日期：datetime、Excel 日期序列号、2025-01-10、2025/1/10、2025年1月10日、20250110、1月10日"""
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
    s = str(v).strip().replace("　", " ")
    if not s:
        return None
    m = DATE_RE.search(s)
    if not m:
        return None
    try:
        if m.group("y4"):
            return date(int(m.group("y4")), int(m.group("m4")), int(m.group("d4")))
        if m.group("y8"):
            return date(int(m.group("y8")), int(m.group("m8")), int(m.group("d8")))
        if m.group("m") and default_year:
            return date(int(default_year), int(m.group("m")), int(m.group("d")))
    except ValueError:
        return None
    return None


def find_dates(text, default_year=None):
    """在文字里按出现顺序找日期，返回 [(起, 止, date, 有没有写年份)]"""
    out = []
    for m in DATE_RE.finditer(text):
        noyear = bool(m.group("m"))
        d = parse_date(m.group(0), default_year)
        if d:
            out.append((m.start(), m.end(), d, noyear))
    return out


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "").replace("$", "")
    s = s.replace("（", "(").replace("）", ")").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    s = s.replace("元", "").replace("整", "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    neg = neg or s.startswith("负")
    s = s.lstrip("负")
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?", s)
    if not m:
        return None
    x = float(m.group(1))
    x *= {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


def roll_to_anchor(d, anchor):
    """「3 月 15 日」这种没写年份的，落在合同开始之前就往后滚一年"""
    for _ in range(3):
        if d >= anchor:
            return d
        try:
            d = d.replace(year=d.year + 1)
        except ValueError:
            d = date(d.year + 1, 12, 31)
    return d


def make_node(chunk, d, dtxt, i):
    pct = None
    m = re.search(r"(\d+(?:\.\d+)?)\s*%", chunk)
    if m:
        pct = float(m.group(1)) / 100
    amt = None
    for m in re.finditer(r"(?:[¥￥]\s*)?([\d,]+(?:\.\d+)?)\s*(万元|元|块)", chunk):
        v = to_num(m.group(1))
        if v is not None:
            amt = v * (1e4 if m.group(2) == "万元" else 1)
    label = re.sub(re.escape(dtxt), " ", chunk)
    label = re.sub(r"\d+(?:\.\d+)?\s*%", " ", label)
    label = re.sub(r"(?:[¥￥]\s*)?[\d,]+(?:\.\d+)?\s*(?:万元|元|块)", " ", label)
    label = re.sub(r"[（(][^）)]*[）)]", " ", label)
    label = label.strip(" \t:：,，、;；-—–()（）[]【】/")
    return {"date": d, "pct": pct, "amount": amt, "label": label or f"第{i}期"}


def parse_nodes(cell, default_year=None, anchor=None):
    """付款节点一格写多期：『首款 30% 2025-03-01；尾款 70% 2025-09-01』，认日期、比例、金额、期次名"""
    s = str(cell or "").strip()
    if not s or s in ("无", "—", "-", "/", "无节点"):
        return []
    nodes = []
    for part in (p for p in re.split(r"[;；\n\r]+", s) if p.strip()):
        ds = find_dates(part, default_year)
        if not ds:
            continue
        if len(ds) == 1:
            st, en, d, ny = ds[0]
            nodes.append(make_node(part, roll_to_anchor(d, anchor) if ny and anchor else d,
                                   part[st:en], len(nodes) + 1))
            continue
        for i, (st, en, d, ny) in enumerate(ds):
            nxt = ds[i + 1][0] if i + 1 < len(ds) else len(part)
            beg = 0 if i == 0 else st
            nodes.append(make_node(part[beg:nxt], roll_to_anchor(d, anchor) if ny and anchor else d,
                                   part[st:en], len(nodes) + 1))
    nodes.sort(key=lambda n: n["date"])
    return nodes


def renew_days_of(v):
    if v is None or str(v).strip() == "":
        return DEFAULT_RENEW
    m = re.search(r"\d+", str(v))
    if not m:
        return DEFAULT_RENEW
    n = int(m.group(0))
    return n if 0 < n <= 3650 else DEFAULT_RENEW


def parse_rows(rows, hrow, cols, units=None):
    units = units or {}
    recs = []
    for idx in range(hrow + 1, len(rows)):
        r = rows[idx] or []
        if all(c is None or str(c).strip() == "" for c in r):
            continue
        first = str(r[0] if r else "").strip()
        if re.match(r"^(合\s*计|总\s*计|小\s*计|以上|合计)", first):
            continue

        def cell(role):
            i = cols.get(role)
            return r[i] if i is not None and i < len(r) else None

        name = str(cell("name") or "").strip()
        if not name:
            continue
        sign = parse_date(cell("sign"))
        start = parse_date(cell("start"), (sign or date(2000, 1, 1)).year)
        end = parse_date(cell("end"), (start or sign or date(2000, 1, 1)).year)
        raw_amt = cell("amount")
        amt = to_num(raw_amt)
        if amt is not None:
            u = units.get("amount", 1)
            if isinstance(raw_amt, str) and re.search(r"[万千]", raw_amt):
                u = 1  # 格子里自己写了「8万」，表头的（万元）就不要再乘一次
            amt *= u
        rec = {
            "row": idx + 1, "name": name,
            "party": str(cell("party") or "").strip(),
            "amount": amt, "sign": sign, "start": start, "end": end,
            "status": str(cell("status") or "").strip(),
            "terms": str(cell("terms") or "").strip(),
            "renew": renew_days_of(cell("renew")),
            "owner": str(cell("owner") or "").strip(),
            "breach": str(cell("breach") or "").strip(),
            "juris": str(cell("juris") or "").strip(),
            "nodes": parse_nodes(cell("nodes"), (start or sign or date(2000, 1, 1)).year, start or sign),
        }
        recs.append(rec)
    return recs


# ---------- 算 ----------

def status_kind(st):
    s = re.sub(r"[\s　]", "", str(st or ""))
    if not s:
        return "empty"
    if any(t in s for t in ACTIVE):
        return "active"
    if any(t in s for t in TERMINAL):
        return "terminal"
    return "other"


def is_yes(v):
    s = str(v or "").strip().lower()
    if not s:
        return None
    if any(w in s for w in NO):
        return False
    if any(w in s for w in YES):
        return True
    return None


def collect(recs, cols, today, days):
    """把提醒和问题算出来"""
    has = set(cols)
    rem, prob = [], []

    def add(kind, d, rec, note, amount=None, label="", pct=None):
        rem.append({"kind": kind, "date": d, "left": (d - today).days, "rec": rec,
                    "note": note, "amount": amount, "label": label, "pct": pct})

    for rec in recs:
        nm, end = rec["name"], rec["end"]
        sk = status_kind(rec["status"])
        if "status" in has and sk == "empty":
            prob.append(("⚠", nm, rec["row"], "状态没填", "填履行中 / 已终止 / 已续签，到期提醒要靠它判断"))

        # 到期 / 续签
        if end is None:
            if "end" in has:
                prob.append(("⚠", nm, rec["row"], "缺到期日", "补上到期日；没有固定期限的写「长期」并每年复核"))
        else:
            left = (end - today).days
            renew_at = end - timedelta(days=rec["renew"])
            if left < 0:
                if sk in ("active", "empty"):
                    prob.append(("✘", nm, rec["row"],
                                 f"已过期 {-left} 天，状态还是「{rec['status'] or '空'}」",
                                 "确认是终止、续签还是补签：终止就改状态，续签就改新到期日"))
                elif sk == "other":
                    prob.append(("⚠", nm, rec["row"],
                                 f"到期未续签：已于 {end.isoformat()} 到期 {-left} 天，状态「{rec['status']}」",
                                 "补签或续签后更新到期日；不再合作的改「已终止」"))
            elif sk != "terminal":
                # 提醒明细和日历都放全部未来的事件；控制台和风险清单只挑窗口内的看
                add("到期", end, rec, f"{left} 天到期，状态 {rec['status'] or '空'}")
                add("续签", renew_at, rec,
                    (f"续签提醒日已到：到期 {end.isoformat()}，提前 {rec['renew']} 天" if today >= renew_at
                     else f"续签提醒日：到期 {end.isoformat()}，提前 {rec['renew']} 天"))

        # 付款节点（已终止、已归档的合同不再排付款提醒，历史节点没人会去付）
        for nd in (rec["nodes"] if sk != "terminal" else []):
            left = (nd["date"] - today).days
            what = nd["label"] + (" " + f"{nd['pct'] * 100:.0f}%" if nd["pct"] else "")
            if left < 0:
                add("付款逾期", nd["date"], rec,
                    f"{what} 已于 {nd['date'].isoformat()} 到期，核对是否已付",
                    nd["amount"], nd["label"], nd["pct"])
            else:
                add("付款", nd["date"], rec, f"{what} {left} 天后到期",
                    nd["amount"], nd["label"], nd["pct"])

        # 金额 / 日期 / 节点合计
        if "amount" not in has:
            pass
        elif rec["amount"] is None:
            prob.append(("✘", nm, rec["row"], "金额缺失",
                         "补含税总价；框架协议填年度上限或预计额，并在备注里写明"))
        elif rec["amount"] <= 0:
            prob.append(("✘", nm, rec["row"], f"金额是 {rec['amount']:.0f}，不是正数", "核对是不是填错了"))

        if rec["end"] and rec["start"] and rec["end"] < rec["start"]:
            prob.append(("✘", nm, rec["row"],
                         f"到期日 {rec['end'].isoformat()} 早于生效日 {rec['start'].isoformat()}",
                         "多半是年份写错，或者把签订日填进了生效日；到期必须晚于生效"))

        if rec["nodes"]:
            total = sum(n["amount"] for n in rec["nodes"] if n["amount"])
            pct = sum(n["pct"] for n in rec["nodes"] if n["pct"])
            amt_ok = None
            if total and rec["amount"]:
                tol = max(1.0, rec["amount"] * 0.005)
                amt_ok = abs(total - rec["amount"]) <= tol
            pct_ok = None if not pct else abs(pct - 1) <= 0.005
            if amt_ok is False:
                gap = total - rec["amount"]
                extra = f"，比例合计 {pct * 100:.0f}%" if pct else ""
                word = "多" if gap > 0 else "少"
                prob.append(("✘", nm, rec["row"],
                             f"付款节点合计 {total:,.0f} 元{extra}，比合同金额 {rec['amount']:,.0f} 元"
                             f"{word} {abs(gap):,.0f} 元",
                             "核对是漏了一期、写错比例，还是合同金额含了不含税的差；补一期待付或改金额"))
            elif amt_ok is None and pct_ok is False:
                prob.append(("✘", nm, rec["row"], f"付款节点比例合计 {pct * 100:.0f}%，不是 100%",
                             "补上少的那一期（预付/尾款/质保金），比例加起来要是 100%"))
        elif "nodes" in has and rec["end"] and status_kind(rec["status"]) == "active":
            prob.append(("·", nm, rec["row"], "付款节点是空的", "填上付款日期和比例，才排得出付款提醒和现金流"))

        # 条款标记
        for role, label in (("breach", "违约条款"), ("juris", "管辖条款")):
            if role not in has:
                continue
            ok = is_yes(rec[role])
            if ok is False:
                prob.append(("⚠", nm, rec["row"], f"没标{label}",
                             f"合同里没有{label}的，补签补充协议；有就回表里标「有」"))
            elif ok is None:
                prob.append(("⚠", nm, rec["row"], f"{label}没填",
                             "填「有 / 无」，写清在第几条"))

    if "amount" not in has:
        prob.insert(0, ("✘", "（整张表）", 0, "没认出金额列",
                        "表头写上「合同金额」或「含税金额」；没有金额就算不了节点合计"))
    if "end" not in has:
        prob.insert(0, ("✘", "（整张表）", 0, "没认出到期日列",
                        "表头写上「到期日」或「终止日期」；到期提醒全靠它"))
    for role, label in (("breach", "违约条款"), ("juris", "管辖条款")):
        if role not in has:
            prob.append(("·", "（整张表）", 0, f"表里没有「{label}」这一列",
                         f"加一列「{label}」，填有/无，以后新签合同才能一眼看出缺没缺"))
    if "renew" not in has:
        prob.append(("·", "（整张表）", 0, f"表里没有续签提醒天数，按 {DEFAULT_RENEW} 天算",
                     "加一列「续签提醒天数」，重要合同可以提前 60 天或 90 天"))
    order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (order.get(p[0], 3), p[2]))
    rem.sort(key=lambda r: r["date"])
    return rem, prob


# ---------- 显示 ----------

def dw(s):
    import unicodedata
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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,]+(?:\.\d+)?", str(v))))
                       for i, v in enumerate(r)))


def money(x):
    return "—" if x is None else f"{x:,.0f}"


def short(d):
    return "" if d is None else d.isoformat()


# ---------- Excel ----------

def ledger_xlsx(out, recs, rem, prob, today, days, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    wb = Workbook()

    # 一、合同台账
    ws = wb.active
    ws.title = "合同台账"
    head = ["序号", "合同名称", "对方单位", "金额", "签订日", "生效日", "到期日", "状态",
            "剩余天数", "续签提醒天数", "到期判定", "付款节点合计", "下次付款日", "下次提醒",
            "提醒事项", "负责人"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    ws.freeze_panes = "C2"
    widths = [5, 30, 20, 13, 11, 11, 11, 10, 9, 11, 13, 13, 11, 11, 34, 9]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    L = {k: get_column_letter(i + 1) for i, k in enumerate(
        ["no", "name", "party", "amount", "sign", "start", "end", "status", "left",
         "renew", "verdict", "paytotal", "nextpay", "next", "todo", "owner"])}

    for r, rec in enumerate(recs, 2):
        left = (rec["end"] - today).days if rec["end"] else None
        pays = [n for n in rec["nodes"] if n["amount"]]
        paytotal = sum(n["amount"] for n in pays) if pays else None
        future = [n["date"] for n in rec["nodes"] if n["date"] >= today]
        nextpay = min(future) if future else None
        todo = []
        if left is not None:
            if left < 0:
                todo.append(f"已过期 {-left} 天，状态「{rec['status'] or '空'}」")
            elif left <= days:
                todo.append(f"到期 {rec['end'].isoformat()}（{left} 天）")
            if rec["end"]:
                todo.append(f"续签提醒 {(rec['end'] - timedelta(days=rec['renew'])).isoformat()}")
        for n in (rec["nodes"] if status_kind(rec["status"]) != "terminal" else []):
            if n["date"] >= today and (n["date"] - today).days <= days:
                todo.append(f"付款 {n['date'].isoformat()}（{n['label']}）")
        todo = list(dict.fromkeys(todo))[:4]

        vals = [r - 1, rec["name"], rec["party"], rec["amount"], rec["sign"], rec["start"], rec["end"],
                rec["status"], f'=IF({L["end"]}{r}="","",{L["end"]}{r}-TODAY())', rec["renew"],
                f'=IF({L["end"]}{r}="","缺到期日",IF(AND({L["start"]}{r}<>"",{L["end"]}{r}<{L["start"]}{r}),'
                f'"到期早于生效",IF({L["left"]}{r}<0,"已过期",IF({L["left"]}{r}<={L["renew"]}{r},"快到期","未到期"))))',
                paytotal, nextpay,
                f'=IF(AND({L["end"]}{r}="",COUNT({L["nextpay"]}{r})=0),"",'
                f'IF({L["end"]}{r}="",{L["nextpay"]}{r},'
                f'IF(COUNT({L["nextpay"]}{r})=0,{L["end"]}{r}-{L["renew"]}{r},'
                f'MIN({L["nextpay"]}{r},{L["end"]}{r}-{L["renew"]}{r}))))',
                "；".join(todo), rec["owner"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (4, 12):
                c.number_format = "#,##0"
            elif j in (5, 6, 7, 13, 14):
                c.number_format = "yyyy-mm-dd"
            elif j in (9, 10):
                c.number_format = "0"
            if j in (1, 8, 9, 10, 11):
                c.alignment = Alignment(horizontal="center")
        if left is not None and left < 0:
            for j in (7, 8, 9, 11):
                ws.cell(r, j).fill = red
        elif left is not None and left <= rec["renew"]:
            for j in (7, 9, 11):
                ws.cell(r, j).fill = yellow

    # 二、提醒明细
    ws2 = wb.create_sheet("提醒明细")
    head2 = ["日期", "类型", "合同名称", "对方单位", "金额", "剩余天数", "负责人", "说明"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    ws2.freeze_panes = "A2"
    for j, w in enumerate([12, 10, 30, 20, 13, 9, 9, 40], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    for r, x in enumerate(rem, 2):
        vals = [x["date"], x["kind"], x["rec"]["name"], x["rec"]["party"], x["amount"],
                x["left"], x["rec"]["owner"], x["note"]]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(r, j, v)
            if j == 1:
                c.number_format = "yyyy-mm-dd"
            elif j == 5:
                c.number_format = "#,##0"
            elif j == 6:
                c.number_format = "0"
        if x["left"] < 0:
            ws2.cell(r, 2).fill = red
        elif x["left"] <= 7:
            ws2.cell(r, 2).fill = yellow

    # 三、检查结果
    ws3 = wb.create_sheet("检查结果")
    head3 = ["级别", "合同名称", "问题", "怎么改"]
    for j, h in enumerate(head3, 1):
        c = ws3.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for j, w in enumerate([6, 28, 52, 46], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    for r, (lv, nm, _, what, fix) in enumerate(prob, 2):
        ws3.cell(r, 1, lv).alignment = Alignment(horizontal="center")
        ws3.cell(r, 2, nm)
        ws3.cell(r, 3, what)
        ws3.cell(r, 4, fix)
        if lv == "✘":
            ws3.cell(r, 1).fill = red
        elif lv == "⚠":
            ws3.cell(r, 1).fill = yellow
    if not prob:
        ws3.cell(2, 1, "·")
        ws3.cell(2, 2, "（整张表）")
        ws3.cell(2, 3, "没查出问题")

    # 四、说明
    ws4 = wb.create_sheet("说明")
    ws4.column_dimensions["A"].width = 110
    ws4["A1"] = "合同台账（公式版）：改日期和金额，剩余天数和下次提醒自动重算"
    ws4["A1"].font = Font(bold=True, size=12)
    lines = [
        f"统计基准日：{today.isoformat()}　｜　到期提醒窗口：{days} 天　｜　合同 {len(recs)} 份",
        "",
        "· 剩余天数 = 到期日 − 今天（TODAY()），已过期是负数。",
        f"· 到期判定：没到期日 → 缺到期日；到期日早于生效日 → 到期早于生效；剩余天数 < 0 → 已过期；"
        f"剩余天数 ≤ 续签提醒天数 → 快到期；否则未到期。",
        "· 下次提醒 = MIN(下次付款日, 到期日 − 续签提醒天数)。付款节点在过去的不再排进下次提醒，看「提醒明细」。",
        "· 付款节点合计是按「付款节点」里写的金额加出来的；只写比例不写金额的，去「检查结果」看比例合计。",
        "· 提醒明细放全部提醒：未来所有的到期、付款、续签（不限 30 天），加上已过期的付款节点（标红，用来核对是不是漏付）。"
        "日历和这一页一一对应，只是日历不放已经过去的日期。",
        "",
        "口径：金额按表里的含税数，没写单位的按元；日期认不出的一律当空值处理，不会瞎猜。",
        DISCLAIM,
    ]
    for i, t in enumerate(lines, 2):
        ws4.cell(i, 1, t)
    for t in meta:
        ws4.cell(len(lines) + 3, 1, "· " + t)
        lines.append(t)

    wb.save(str(out))


# ---------- 日历 ----------

def ics_esc(s):
    return (str(s).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,")
            .replace("\r\n", "\\n").replace("\n", "\\n"))


def ics_fold(line):
    """按 75 字节折行（UTF-8 一个汉字 3 字节），续行以一个空格开头"""
    if len(line.encode("utf-8")) <= 75:
        return line
    out, cur, n = [], "", 0
    for ch in line:
        bl = len(ch.encode("utf-8"))
        if n + bl > 73:
            out.append(cur)
            cur, n = "", 1  # 续行的空格由 join 加
        cur += ch
        n += bl
    out.append(cur)
    return "\r\n ".join(out)


def ics_uid(kind, rec, d):
    raw = f"{kind}|{rec['name']}|{rec['party']}|{d.isoformat()}"
    return hashlib.md5(raw.encode("utf-8")).hexdigest()[:24] + "@hopkit"


def write_ics(out, events):
    stamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Hopkit//合同台账 到期提醒//CN",
             "CALSCALE:GREGORIAN", "METHOD:PUBLISH", "X-WR-CALNAME:合同到期提醒"]
    for ev in events:
        d = ev["date"]
        lines += [
            "BEGIN:VEVENT",
            f"UID:{ics_uid(ev['kind'], ev['rec'], d)}",
            f"DTSTAMP:{stamp}",
            f"DTSTART;VALUE=DATE:{d.strftime('%Y%m%d')}",
            f"DTEND;VALUE=DATE:{(d + timedelta(days=1)).strftime('%Y%m%d')}",
            f"SUMMARY:{ics_esc(ev['summary'])}",
            f"DESCRIPTION:{ics_esc(ev['desc'])}",
            f"CATEGORIES:{ics_esc(ev['kind'])}",
            f"TRANSP:TRANSPARENT",
        ]
        if ev.get("alarm") is not None:
            lines += ["BEGIN:VALARM", "ACTION:DISPLAY", f"TRIGGER:-P{ev['alarm']}D",
                      f"DESCRIPTION:{ics_esc(ev['summary'])}", "END:VALARM"]
        lines.append("END:VEVENT")
    lines.append("END:VCALENDAR")
    out.write_bytes(("\r\n".join(ics_fold(x) for x in lines) + "\r\n").encode("utf-8"))


def build_events(recs, today, days):
    """日历只放今天以后的：到期、付款节点、续签提醒，各一条"""
    ev = []
    for rec in recs:
        if rec["end"] and rec["end"] >= today and status_kind(rec["status"]) in ("active", "empty", "other"):
            ev.append({"kind": "到期", "date": rec["end"], "rec": rec, "alarm": 3,
                       "summary": f"合同到期：{rec['name']}",
                       "desc": f"对方：{rec['party'] or '—'}\n金额：{money(rec['amount'])} 元\n"
                               f"负责人：{rec['owner'] or '—'}\n状态：{rec['status'] or '—'}"})
            rd = rec["end"] - timedelta(days=rec["renew"])
            if rd >= today:
                ev.append({"kind": "续签", "date": rd, "rec": rec, "alarm": 0,
                           "summary": f"续签提醒：{rec['name']}",
                           "desc": f"到期 {rec['end'].isoformat()}，提前 {rec['renew']} 天提醒\n"
                                   f"对方：{rec['party'] or '—'}\n负责人：{rec['owner'] or '—'}"})
        for n in rec["nodes"]:
            if n["date"] >= today:
                pct = f"{n['pct'] * 100:.0f}%" if n["pct"] else ""
                amt = f"{n['amount']:,.0f} 元" if n["amount"] else ""
                ev.append({"kind": "付款", "date": n["date"], "rec": rec, "alarm": 1,
                           "summary": f"付款：{rec['name']}（{n['label']}）",
                           "desc": f"节点：{n['label']}　{pct} {amt}\n对方：{rec['party'] or '—'}\n"
                                   f"合同金额：{money(rec['amount'])} 元\n负责人：{rec['owner'] or '—'}\n"
                                   f"付款条件：{rec['terms'] or '—'}"})
    ev.sort(key=lambda e: (e["date"], e["kind"]))
    return ev


# ---------- Word ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.2)
        sec.left_margin = sec.right_margin = Cm(2.2)

    def run(self, p, text, size=11, font="宋体", bold=False, color=None):
        from docx.oxml.ns import qn
        from docx.shared import Pt, RGBColor
        r = p.add_run("" if text is None else str(text))
        r.font.name = "Times New Roman"
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        r.font.size = Pt(size)
        r.bold = bold
        if color:
            r.font.color.rgb = RGBColor(*color)
        return r

    def p(self, text="", size=11, font="宋体", bold=False, center=False, before=0, after=2, color=None):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt
        q = self.d.add_paragraph()
        f = q.paragraph_format
        f.line_spacing = 1.38
        f.space_before, f.space_after = Pt(before), Pt(after)
        if center:
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            self.run(q, text, size, font, bold, color)
        return q

    def hint(self, text):
        return self.p(text, 9, color=(120, 120, 120))

    def h(self, text, size=13):
        q = self.p(text, size, "黑体", True, before=10, after=4)
        q.paragraph_format.keep_with_next = True
        return q

    def table(self, head, rows, widths, size=9):
        from docx.shared import Cm
        allr = ([head] if head else []) + rows
        t = self.d.add_table(rows=len(allr), cols=len(widths))
        t.style = "Table Grid"
        t.autofit = False
        for i, r in enumerate(allr):
            hd = bool(head) and i == 0
            for j, v in enumerate(r):
                c = t.cell(i, j)
                c.width = Cm(widths[j])
                c.paragraphs[0].text = ""
                self.run(c.paragraphs[0], v, size, "黑体" if hd else "宋体", hd)
        for j, w in enumerate(widths):
            t.columns[j].width = Cm(w)
        self.p(after=4)
        return t

    def save(self, out):
        self.d.save(str(out))


def risk_docx(out, recs, rem, prob, today, days, src):
    d = Doc()
    total = sum(r["amount"] or 0 for r in recs)
    expired = [r for r in recs if r["end"] and (r["end"] - today).days < 0 and status_kind(r["status"]) != "terminal"]
    soon = [r for r in recs if r["end"] and 0 <= (r["end"] - today).days <= days
            and status_kind(r["status"]) != "terminal"]
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    pay = [x for x in rem if x["kind"] == "付款逾期" or (x["kind"] == "付款" and x["left"] <= days)]
    renew = [x for x in rem if x["kind"] == "续签" and x["left"] <= 0]
    pay_sum = sum(x["amount"] or 0 for x in pay if x["kind"] == "付款")

    d.p("合同台账与风险清单", 20, "黑体", True, center=True, after=2)
    d.p(f"基准日 {today.isoformat()}　｜　合同 {len(recs)} 份　｜　金额合计 {money(total)} 元　｜　"
        f"来源：{src}", 9.5, color=(110, 110, 110), center=True, after=10)

    d.h("一、结论")
    d.p(f"· 到期：已过期 {len(expired)} 份，{days} 天内到期 {len(soon)} 份。", after=3)
    d.p(f"· 付款：{days} 天内要付 {sum(1 for x in pay if x['kind'] == '付款')} 笔，合计 "
        f"{money(pay_sum)} 元；日期已过、要核对是否已付 {sum(1 for x in pay if x['kind'] == '付款逾期')} 笔。", after=3)
    d.p(f"· 续签：{len(renew)} 份到了该定续签的时候。", after=3)
    d.p(f"· 数据：必须改 {len(bad)} 条，留意 {len(warn)} 条；问题清单见第五部分。", after=3)
    if expired:
        d.p("先处理已过期的合同：状态没改的，台账和提醒都是错的。", 11, "黑体", True, before=4)

    d.h("二、到期风险")
    rows = []
    for r in sorted([r for r in recs if r["end"]], key=lambda x: x["end"]):
        left = (r["end"] - today).days
        if left > days or status_kind(r["status"]) == "terminal":
            continue
        lv = "已过期" if left < 0 else ("快到期" if left <= r["renew"] else "到期")
        act = ("确认终止还是续签，状态和到期日一起改" if left < 0
               else ("本周定：续签、重新招标还是到期结束" if left <= 30 else "安排对接人谈续签"))
        rows.append([r["name"], r["party"] or "—", r["end"].isoformat(),
                     f"{left}" if left >= 0 else f"-{-left}", r["status"] or "空", lv, act])
    if rows:
        d.table(["合同", "对方", "到期日", "剩余天数", "状态", "判定", "建议动作"], rows,
                [4.4, 3.2, 2.3, 1.7, 1.9, 1.6, 3.8])
        d.hint(f"剩余天数 = 到期日 − {today.isoformat()}；负数表示已经过期。表里 {days} 天以后的到期没列出来，看合同台账。")
    else:
        d.p(f"没有已过期或 {days} 天内到期的合同。")

    d.h("三、付款节点")
    rows = []
    for x in pay:
        n = x["label"] or "—"
        amt = money(x["amount"]) if x["amount"] else (f"{x['pct'] * 100:.0f}%" if x["pct"] else "—")
        what = "已过日期，核对是否已付" if x["kind"] == "付款逾期" else f"{x['left']} 天后到期"
        rows.append([x["rec"]["name"], n, x["date"].isoformat(), amt, what, x["rec"]["owner"] or "—"])
    if rows:
        d.table(["合同", "节点", "日期", "金额/比例", "情况", "负责人"], rows,
                [4.6, 2.6, 2.4, 2.8, 4.0, 2.2])
        d.hint("金额列是按付款节点里写的数；只写比例的先看合同金额乘出来对不对。已过日期的要拿付款凭证核一遍，别默认已经付了。")
    else:
        d.p(f"{days} 天内没有到期的付款节点。")

    d.h("四、续签提醒")
    rows = [[x["rec"]["name"], x["rec"]["end"].isoformat() if x["rec"]["end"] else "—",
             f"{x['rec']['renew']} 天", x["date"].isoformat(),
             f"还剩 {x['left']} 天" if x["left"] >= 0 else f"已过 {-x['left']} 天"]
            for x in renew]
    if rows:
        d.table(["合同", "到期日", "提前提醒", "该提醒的日期", "情况"], rows, [5.0, 2.6, 2.2, 3.4, 3.0])
        d.hint("「该提醒的日期」= 到期日 − 提前提醒天数。已经过了这个日期的，说明现在就该定续签了。")
    else:
        d.p("没有到续签提醒时间的合同。")

    d.h("五、数据与条款问题")
    if prob:
        d.table(["级别", "合同", "问题", "怎么改"], [[p[0], p[1], p[3], p[4]] for p in prob],
                [1.2, 4.4, 6.6, 5.2])
        d.hint("✘ 是必须改的（算出来的提醒和合计都不可信）；⚠ 是合同或表里的缺口；· 是表结构的建议。")
    else:
        d.p("没查出问题：日期顺序、金额、付款节点合计、状态、条款标记都对得上。")

    d.h("六、建议动作")
    acts = []
    if bad:
        acts.append(f"先改 {len(bad)} 条 ✘：金额缺失、日期写反、节点合计对不上，改完再重新跑一遍，提醒才准。")
    if expired:
        acts.append(f"{len(expired)} 份已过期：逐份确认是终止、续签还是补签，状态和到期日一起更新；"
                    "不再合作的把状态改成已终止，别再进提醒。")
    if soon:
        acts.append(f"{len(soon)} 份 {days} 天内到期：把续签谈判、重新招标的时间倒排，负责人给到人。")
    if pay:
        acts.append(f"{len(pay)} 个付款节点：{days} 天内的提前走付款审批（合计 {money(pay_sum)} 元），"
                    "已过日期的核对付款凭证。")
    if renew:
        acts.append(f"{len(renew)} 份到了续签提醒：先看对方履约情况和价格，再决定续不续、按什么条件续。")
    acts.append("把「到期提醒.ics」导入手机或 Outlook 日历，到期、付款、续签各一条，别只靠这张表。")
    for i, t in enumerate(acts, 1):
        d.p(f"{i}. {t}", 11, after=3)

    d.h("七、口径和没算的")
    for t in [
        f"统计基准日 {today.isoformat()}；到期提醒窗口 {days} 天；续签提醒天数按每份合同填的（没填的按 {DEFAULT_RENEW} 天）。",
        "金额按表里的含税数，表头写了万元、千元的已换算成元；付款节点合计只用写了金额的节点相加。",
        "日历文件只放今天以后的事件；已经过期的到期日和付款节点在台账和本清单里，别指望日历提醒。",
        "不判断合同条款合不合法、有没有效，也不判断对方会不会履约——这些要看合同原件和律师意见。",
        "状态是按表里写的字判断的：写着「履行中」「执行中」「有效」的算在履行，写着「已终止」「已归档」的不再提醒。",
    ]:
        d.p("· " + t)
    d.p()
    d.hint(DISCLAIM)
    d.save(out)


# ---------- 命令 ----------

def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    rows, sheet = read_rows(f, getattr(a, "sheet", None))
    hrow, cols = find_header(rows)
    if hrow is None or "name" not in cols:
        raise hk.UserError("没认出「合同名称」列：表头写上 合同名称 / 合同名 / 协议名称，"
                           "表头放在前几行，别合并单元格")
    head = rows[hrow] or []
    units = {}
    if "amount" in cols and cols["amount"] < len(head):
        units["amount"] = unit_of(head[cols["amount"]])
    recs = parse_rows(rows, hrow, cols, units)
    if not recs:
        raise hk.UserError("表头认出来了，但一行合同也没读到：检查是不是从第二行开始就没填，或者整列是空的")
    return f, sheet, cols, recs


def base_date(a):
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError("--today 要写成 2026-06-30 这样")
        return d
    return date.today()


def cmd_ledger(a):
    f, sheet, cols, recs = load(a)
    today, days = base_date(a), a.days
    rem, prob = collect(recs, cols, today, days)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "合同台账.xlsx")
    ics = hk.new_path(out_dir / "到期提醒.ics")
    doc = hk.new_path(out_dir / "风险清单.docx")

    meta = [f"{ROLE_NAME[r]} 认的是第 {cols[r] + 1} 列" for r in ROLE_ORDER if r in cols]
    ledger_xlsx(xls, recs, rem, prob, today, days, meta)
    events = build_events(recs, today, days)
    write_ics(ics, events)
    risk_docx(doc, recs, rem, prob, today, days, f"{f.name} · {sheet}")

    total = sum(r["amount"] or 0 for r in recs)
    expired = [r for r in recs if r["end"] and (r["end"] - today).days < 0 and status_kind(r["status"]) != "terminal"]
    soon = [r for r in recs if r["end"] and 0 <= (r["end"] - today).days <= days
            and status_kind(r["status"]) != "terminal"]
    pay = [x for x in rem if x["kind"] == "付款" and x["left"] <= days]
    old_pay = [x for x in rem if x["kind"] == "付款逾期"]
    renew = [x for x in rem if x["kind"] == "续签" and x["left"] <= 0]
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]

    print(f"读表：{f.name}（工作表「{sheet}」）　{len(recs)} 份合同　金额合计 {money(total)} 元")
    print(f"基准日 {today.isoformat()}，到期提醒窗口 {days} 天。")
    print(f"认出 {len(cols)} 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))

    print(f"\n一、到期（已过期 {len(expired)}，{days} 天内 {len(soon)}）")
    rows = [[r["name"], r["party"] or "—", short(r["end"]), (r["end"] - today).days,
             r["status"] or "空", r["owner"] or "—"] for r in sorted(expired + soon, key=lambda x: x["end"])]
    if rows:
        print_table(["合同", "对方", "到期日", "剩余天数", "状态", "负责人"], rows)
    else:
        print("  没有。")

    print(f"\n二、付款节点（{days} 天内 {len(pay)} 笔" + (f"，已过日期 {len(old_pay)} 笔" if old_pay else "") + "）")
    def amt_of(x):
        if x["amount"]:
            return money(x["amount"])
        return f"{x['pct'] * 100:.0f}%" if x["pct"] else "—"

    rows = [[x["rec"]["name"], x["label"] or "—", short(x["date"]), x["left"],
             amt_of(x), x["kind"]] for x in pay + old_pay]
    if rows:
        print_table(["合同", "节点", "日期", "剩余天数", "金额", "类型"], rows)
    else:
        print("  没有。")

    print(f"\n三、续签提醒（{len(renew)}）")
    rows = [[x["rec"]["name"], short(x["rec"]["end"]), f"{x['rec']['renew']} 天", short(x["date"]),
             x["left"]] for x in renew]
    if rows:
        print_table(["合同", "到期日", "提前", "该提醒日", "剩余天数"], rows)
    else:
        print("  没有。")

    print(f"\n四、检查：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(prob) - len(bad) - len(warn)} 条（明细在台账「检查结果」页）")
    for lv, nm, _, what, _ in (bad + warn)[:8]:
        print(f"  {lv} {nm}：{what}")

    print("\n已生成：")
    print(f"  {xls}")
    print(f"    4 张表：合同台账（剩余天数、到期判定、下次提醒都是公式）、提醒明细 {len(rem)} 条、检查结果、说明")
    print(f"  {ics}")
    print(f"    {len(events)} 条日历：到期 {sum(1 for e in events if e['kind'] == '到期')}、"
          f"付款 {sum(1 for e in events if e['kind'] == '付款')}、续签 {sum(1 for e in events if e['kind'] == '续签')}")
    print(f"  {doc}")
    print(f"    七个部分：结论、到期风险、付款节点、续签、数据与条款问题、建议动作、口径")
    print("\n日历只放今天以后的；已过期的到期日和付款节点在台账和风险清单里。合同是否真的履行完、款是否真的付了，以原件和付款凭证为准。")
    return 0


def cmd_check(a):
    f, sheet, cols, recs = load(a)
    today, days = base_date(a), DEFAULT_DAYS
    rem, prob = collect(recs, cols, today, days)
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    info = [p for p in prob if p[0] == "·"]

    print(f"合同数据检查：{f.name}（工作表「{sheet}」）　{len(recs)} 份合同　基准日 {today.isoformat()}")
    print(f"认出 {len(cols)} 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    for role in REQUIRED:
        if role not in cols:
            print(f"  ✘ 缺列：{ROLE_NAME[role]}")
    print()

    def dump(items, tag, head):
        if not items:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items)}）")
        for i, (lv, nm, rn, what, fix) in enumerate(items, 1):
            row = f"（第 {rn} 行）" if rn else ""
            print(f"  {i}. {nm}{row}　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：算出来的提醒和合计都不可信")
    print()
    dump(warn, "⚠", "留意：合同或表里的缺口")
    print()
    dump(info, "·", "看情况：表结构的建议")

    print(f"\n合计：{len(recs)} 份合同，✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 ledger；不然台账里的剩余天数和付款合计都是错的。")
    else:
        print("✘ 没有；可以跑 ledger 出台账、日历和风险清单。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    today = base_date(a)

    def d(n):
        return today + timedelta(days=n)

    def nd(n, pct, amt, label):
        return f"{label} {pct}% {amt:,.0f} 元：{d(n).isoformat()}"

    rows = [
        ["办公用品年度采购框架协议", "晨光文具有限公司", 120000, d(-305), d(-300), d(18),
         f"首款 50% 60,000 元：{d(-300).isoformat()}；尾款 50% 60,000 元：{d(15).isoformat()}",
         "验收后 30 天内付款", 30, "张敏", "履行中", "有", "有"],
        ["云服务器采购合同", "阿里云", 86400, d(-360), d(-360), d(5),
         f"年付 100% 86,400 元：{d(-360).isoformat()}", "开通后 7 天内付清", 30, "张敏", "履行中", "有", "有"],
        ["办公室租赁合同", "城建物业", 480000, d(-420), d(-400), d(-430),
         f"年付 100% 480,000 元：{d(-400).isoformat()}", "每年 1 月预付全年", 30, "李强", "已终止", "有", "有"],
        ["市场推广服务合同", "星火传媒", None, d(-30), d(-20), d(200),
         f"首款 50%：{d(-20).isoformat()}；尾款 50%：{d(180).isoformat()}", "验收后 15 天内付款",
         30, "王芳", "履行中", "有", "有"],
        ["软件维护服务合同", "蓝湾科技", 240000, d(-60), d(-60), d(240),
         f"首款 30% 72,000 元：{d(30).isoformat()}；中期 40% 96,000 元：{d(120).isoformat()}；"
         f"尾款 20% 48,000 元：{d(240).isoformat()}", "每期验收后 10 天内付款",
         30, "王芳", "履行中", "有", "有"],
        ["员工体检服务合同", "康泰体检", 48000, d(-15), d(-10), d(45),
         f"全款 100% 48,000 元：{d(10).isoformat()}", "体检完成后一次性付", 30, "陈静", "履行中", "有", "有"],
        ["展会特装搭建合同", "博艺展览", 68000, d(-40), d(-35), d(2),
         f"预付 60% 40,800 元：{d(-35).isoformat()}；尾款 40% 27,200 元：{d(-10).isoformat()}",
         "搭建验收后 10 天内付尾款", 30, "陈静", "履行中", "有", "有"],
        ["保安服务外包合同", "恒卫保安", 300000, d(-340), d(-335), d(25),
         f"一季度 25%：{d(-335).isoformat()}；二季度 25%：{d(-245).isoformat()}；"
         f"三季度 25%：{d(-155).isoformat()}；四季度 25%：{d(-65).isoformat()}",
         "季度末考核后付", 45, "赵磊", "履行中", "有", "有"],
    ]

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "合同示例.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "合同示例.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "合同台账"
    ws["A1"] = "示例合同台账（数字和单位都是编的，只用来试 check / ledger）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["合同名称", "对方单位", "合同金额（元）", "签订日期", "生效日期", "到期日期",
            "付款节点", "付款条件", "续签提醒天数", "负责人", "状态", "违约条款", "管辖条款"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(rows, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j == 3:
                c.number_format = "#,##0"
            elif j in (4, 5, 6):
                c.number_format = "yyyy-mm-dd"
            elif j == 7:
                c.alignment = Alignment(wrap_text=True, vertical="top")
    for j, w in enumerate([26, 18, 14, 11, 11, 11, 52, 20, 11, 8, 9, 9, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "B3"
    wb.save(str(out))

    print(f"已存：{out}")
    print("这份示例有 8 份合同，故意留了 3 处问题，用来试 check 能不能找出来：")
    print("  1. 办公室租赁合同：到期日早于生效日（年份写错了）")
    print("  2. 市场推广服务合同：金额没填（只写了比例）")
    print("  3. 软件维护服务合同：付款节点 30%+40%+20% = 90%，少一期质保金")
    print(f"\n其他 5 份是正常的：{today.isoformat()} 起算，有 5 天内到期的、18 天到期的、"
          f"25 天到期且要求提前 45 天续签的、10 天后要付款的，还有一笔付款节点已经过了日期。")
    print("\n接着跑：check 合同示例.xlsx　和　ledger 合同示例.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读合同表、能写台账 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写风险清单 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("日历 .ics 是手写的，只用标准库，不需要额外装包。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="cl.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("ledger", help="出台账 Excel、到期提醒日历和风险清单 Word")
    c.add_argument("file")
    c.add_argument("--days", type=int, default=DEFAULT_DAYS, help="到期前多少天提醒（默认 30）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--today", help="按哪天算（默认今天），试数据时用")
    c = s.add_parser("check", help="查合同表：日期、金额、付款节点合计、状态、条款")
    c.add_argument("file")
    c.add_argument("--sheet")
    c.add_argument("--today", help="按哪天算（默认今天）")
    c = s.add_parser("sample", help="造一份 8 份合同的示例表，故意留 3 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="按哪天算（默认今天）")
    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
