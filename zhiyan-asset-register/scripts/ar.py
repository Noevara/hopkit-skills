"""固定资产盘点：读资产台账（资产编号、名称、类别、购置日期、原值、预计使用年限、残值率、使用部门、
使用人、存放地点、状态）和盘点结果（实盘编号、实盘地点、实盘状态），按直线法算月折旧、累计折旧、
净值、已使用月数；比对台账和实盘，找盘盈、盘亏、地点/使用人不一致、状态异常（闲置/报废仍在用），
出《盘点表.xlsx》（台账+折旧+盘点结果+差异，带公式）、《盘点报告.docx》和《资产标签.xlsx》（按标签
纸尺寸排好，可直接打印）。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from datetime import date, datetime
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import hk_route as hk

DISCLAIM = ("折旧口径以财务为准：使用年限、残值率、开始计提时间、一次性扣除或加速折旧，财务账和税务"
            "处理可能都不一样；本表只用于盘点对账和估算，账面数请以财务系统为准。")

ROLE_NAME = {"code": "资产编号", "name": "名称", "cat": "类别", "date": "购置日期", "cost": "原值",
             "life": "使用年限", "salvage": "残值率", "dept": "使用部门", "user": "使用人",
             "place": "存放地点", "status": "状态"}
ROLE_ORDER = ["code", "name", "cat", "date", "cost", "life", "salvage", "dept", "user", "place", "status"]

ALIASES = {
    "code": ["资产编号", "资产编码", "资产卡号", "卡片编号", "固定资产编号", "编号", "编码", "assetno", "assetcode"],
    "name": ["资产名称", "固定资产名称", "设备名称", "名称", "品名"],
    "cat": ["资产类别", "资产分类", "类别", "分类", "category"],
    "date": ["购置日期", "购入日期", "购买日期", "启用日期", "开始使用日期", "入账日期", "日期"],
    "cost": ["资产原值", "原值", "购置金额", "购置成本", "入账价值", "入账金额", "金额", "cost", "value"],
    "life": ["预计使用年限", "使用年限", "折旧年限", "预计使用月数", "使用期限", "年限", "life"],
    "salvage": ["预计净残值率", "净残值率", "残值率", "残值比例", "残值百分比", "salvagerate"],
    "dept": ["使用部门", "所属部门", "归口部门", "管理部门", "部门", "dept"],
    "user": ["使用人", "领用人", "保管人", "使用人员", "责任人", "负责人"],
    "place": ["存放地点", "使用地点", "所在地点", "存放位置", "放置地点", "地点", "位置"],
    "status": ["资产状态", "使用状态", "状态", "status"],
}

COUNT_ALIASES = {
    "ccode": ["实盘编号", "实盘资产编号", "盘点编号", "实际编号", "资产编号", "编号", "编码"],
    "cname": ["实盘名称", "资产名称", "名称", "品名"],
    "cplace": ["实盘地点", "盘点地点", "实际地点", "存放地点", "所在地点", "地点", "位置"],
    "cstatus": ["实盘状态", "盘点状态", "实际状态", "资产状态", "状态"],
    "cuser": ["实盘使用人", "盘点使用人", "实际使用人", "使用人", "领用人"],
}
COUNT_ORDER = ["ccode", "cname", "cplace", "cstatus", "cuser"]

EXCLUDE = ("累计折旧", "月折旧", "年折旧", "已提折旧", "折旧额", "净值", "账面价值", "净额", "剩余价值")

FIX = {
    "code": "加一列「资产编号」，每项资产一个编号，不能空、不能重复；没编号就没法对台账和实盘。",
    "name": "加一列「资产名称」，写清是什么东西（品牌 + 型号 + 规格），盘点时好认。",
    "cat": "加一列「资产类别」（电子设备、办公家具、机器设备、运输工具……），折旧汇总按类别出。",
    "date": "加一列「购置日期」，写成 2023-05-01 或 2023年5月，Excel 设成日期格式也行；没有日期算不了折旧。",
    "cost": "加一列「原值」，填购置时的入账金额，表头写「原值（万元）」会自动换算。",
    "life": "加一列「使用年限」，填年数（如 5）；没有年限算不了月折旧。",
    "salvage": "加一列「残值率」，写 5% 或 0.05；不写就按 5% 算。",
    "dept": "加一列「使用部门」，标签表和差异清单都要用。",
    "user": "加一列「使用人」，盘点和交接时认人用。",
    "place": "加一列「存放地点」，没有地点就没法和实盘比对位置。",
    "status": "加一列「状态」（在用/闲置/报废），用来找「闲置报废还在用」的资产。",
}

ST_USE = ("在用", "正常", "使用中", "使用", "运行", "ok")
ST_IDLE = ("闲置", "停用", "封存")
ST_SCRAP = ("报废", "处置", "待处理")

TYPE_ORDER = ["盘盈", "盘亏", "地点不一致", "使用人不一致", "状态异常"]
TYPE_COLOR = {"盘盈": "E2EFDA", "盘亏": "FCE4E4", "地点不一致": "FFF2CC",
              "使用人不一致": "FFF2CC", "状态异常": "E4E1F5"}


# ---------- 显示 ----------

def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


def print_table(head, rows):
    widths = [max([dw(h)] + [dw(r[i]) for r in rows]) if rows else dw(h) for i, h in enumerate(head)]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=(i > 0)) for i, v in enumerate(r)))


def fmt_num(x, nd=0):
    return "—" if x is None else f"{x:,.{nd}f}"


def fmt_money(x):
    if x is None:
        return "—"
    a = abs(x)
    if a >= 1e8:
        return f"{x / 1e8:,.2f} 亿元"
    if a >= 1e4:
        return f"{x / 1e4:,.1f} 万元"
    return f"{x:,.0f} 元"


def fmt_pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def money(x):
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


# ---------- 读表 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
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


def detect_columns(headers, aliases, order):
    """先整列精确匹配，再按最长别名做包含匹配，避免「使用年限」被「使用人」抢走"""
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
            if i in used or not h or any(t in h for t in EXCLUDE):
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


def find_header(rows, aliases, order, must=()):
    best = (0, None, {})
    for i, r in enumerate(rows[:12]):
        cols = detect_columns(r or [], aliases, order)
        score = len(cols) + sum(2 for m in must if m in cols)
        if score > best[0]:
            best = (score, i, cols)
    return best[1], best[2]


def read_book(f, sheet, aliases, order, must=()):
    """读成 (行, sheet 名, 表头行号, 认出的列, 表头)；多张 sheet 时挑最像的那张"""
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        rows = [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)]
        hrow, cols = find_header(rows, aliases, order, must)
        return rows, "CSV", hrow, cols, (rows[hrow] if hrow is not None else [])
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：先用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    if suffix not in (".xlsx", ".xlsm"):
        raise hk.UserError("只认 .xlsx、.xlsm、.csv；老的 .xls 先用 Excel 另存为 .xlsx")
    from openpyxl import load_workbook
    try:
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
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)][:50000]
            if not rows:
                continue
            hrow, cols = find_header(rows, aliases, order, must)
            if hrow is None:
                continue
            score = len(cols) + sum(2 for m in must if m in cols)
            if best is None or score > best[0]:
                best = (score, name, rows, hrow, cols)
        if best is None:
            raise hk.UserError("这个文件是空的，或者没有一行像表头")
        return best[2], best[1], best[3], best[4], (best[2][best[3]] if best[3] is not None else [])
    finally:
        wb.close()


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "").replace("$", "")
    s = s.replace("（", "(").replace("）", ")").replace("元", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--"):
        return None
    s = s.split("(")[0]
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    neg = neg or s.startswith("负")
    s = s.lstrip("负")
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*万", s)
    if m:
        return float(m.group(1)) * 1e4
    if not re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s):
        return None
    x = float(s)
    return -x if neg else x


def date_of(v):
    """认日期：datetime、Excel 序列号、2023-05、2023年5月、20230512 都认，只取年月"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (datetime, date)):
        return (v.year, v.month)
    if isinstance(v, (int, float)):
        x = int(v)
        s = str(x)
        if len(s) == 8 and 19000101 <= x <= 21001231:
            y, m = int(s[:4]), int(s[4:6])
            return (y, m) if 1 <= m <= 12 else None
        if len(s) == 6 and 190001 <= x <= 210012:
            y, m = int(s[:4]), int(s[4:])
            return (y, m) if 1 <= m <= 12 else None
        if 20000 <= x <= 80000:
            try:
                from openpyxl.utils.datetime import from_excel
                d = from_excel(x)
                return (d.year, d.month)
            except Exception:  # noqa: BLE001
                return None
        return None
    s = re.sub(r"\s+", "", str(v))
    if not s:
        return None
    if re.fullmatch(r"\d{8}", s):
        y, m = int(s[:4]), int(s[4:6])
        return (y, m) if 1 <= m <= 12 else None
    if re.fullmatch(r"\d{6}", s):
        y, m = int(s[:4]), int(s[4:])
        return (y, m) if 1 <= m <= 12 else None
    s = (s.replace("年", "-").replace("月", "-").replace("日", "")
          .replace("/", "-").replace(".", "-").replace("_", "-")).rstrip("-")
    m = re.fullmatch(r"(\d{4})-(\d{1,2})(?:-\d{1,2})?", s)
    if m:
        y, mo = int(m.group(1)), int(m.group(2))
        return (y, mo) if 1900 <= y <= 2100 and 1 <= mo <= 12 else None
    return None


def parse_rate(v):
    """残值率：返回 (比率, 是否有效)；空值算有效（后面按 5% 处理）"""
    if v is None:
        return None, True
    if isinstance(v, bool):
        return None, False
    if isinstance(v, (int, float)):
        x = float(v)
    else:
        s = str(v).strip().replace(" ", "").replace("　", "")
        if not s:
            return None, True
        pct = s.endswith("%") or s.endswith("％")
        if pct:
            s = s[:-1]
        x = to_num(s)
        if x is None:
            return None, False
        if pct:
            x /= 100
    if 0 <= x <= 1:
        return x, True
    return x, False


def sval(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def norm_t(s):
    s = str(s or "").lower()
    s = s.replace("（", "(").replace("）", ")").replace("　", "")
    return re.sub(r"[\s\-_]+", "", s)


def st_class(s):
    t = str(s or "")
    if any(k in t for k in ST_SCRAP):
        return "报废"
    if any(k in t for k in ST_IDLE):
        return "闲置"
    if any(k in t for k in ST_USE):
        return "在用"
    return ""


def months_between(py, pm, ay, am):
    """购置月到盘点月的月数；当月购入当月不提，次月起计提，所以等于跨过的整月数"""
    return max(0, (ay - py) * 12 + (am - pm))


# ---------- 解析台账 / 盘点 ----------

def parse_ledger(rows, hrow, cols, units):
    recs, bad_date, bad_cost, bad_life, bad_rate, dup_seen = [], [], [], [], [], {}
    for idx in range(hrow + 1, len(rows)):
        r = rows[idx] or []
        if all(c is None or str(c).strip() == "" for c in r):
            continue

        def get(role):
            i = cols.get(role)
            return r[i] if i is not None and i < len(r) else None

        first = sval(r[0] if r else "")
        if re.match(r"^(合\s*计|总\s*计|小\s*计|平均)", f"{first} {sval(get('code'))}".strip()):
            continue
        code = sval(get("code"))
        if not code:
            continue
        rn = idx + 1
        d = date_of(get("date"))
        cost = to_num(get("cost"))
        if cost is not None:
            cost = cost * units
        life = to_num(get("life"))
        rate, rate_ok = parse_rate(get("salvage"))
        rec = {
            "row": rn, "code": code, "name": sval(get("name")), "cat": sval(get("cat")),
            "date": d, "cost": cost, "life": life, "rate": rate if rate is not None else 0.05,
            "dept": sval(get("dept")), "user": sval(get("user")), "place": sval(get("place")),
            "status": sval(get("status")), "note": "",
            "months": None, "monthly": None, "acc": None, "net": None, "cur": None,
        }
        if d is None:
            bad_date.append((rn, sval(get("date"))))
            rec["note"] = "购置日期认不出，没算折旧"
        if cost is None or cost <= 0:
            bad_cost.append((rn, sval(get("cost"))))
            rec["note"] = (rec["note"] + "；" if rec["note"] else "") + "原值不是正数，没算折旧"
        if life is None or life <= 0:
            bad_life.append((rn, sval(get("life"))))
            rec["note"] = (rec["note"] + "；" if rec["note"] else "") + "使用年限不是正数，没算折旧"
        if not rate_ok:
            bad_rate.append((rn, sval(get("salvage"))))
        dup_seen[code] = dup_seen.get(code, 0) + 1
        recs.append(rec)
    dup = [c for c, n in dup_seen.items() if n > 1]
    return {"recs": recs, "bad_date": bad_date, "bad_cost": bad_cost,
            "bad_life": bad_life, "bad_rate": bad_rate, "dup": dup}


def parse_count(rows, hrow, cols):
    out, dup_seen = [], {}
    for idx in range(hrow + 1, len(rows)):
        r = rows[idx] or []
        if all(c is None or str(c).strip() == "" for c in r):
            continue

        def get(role):
            i = cols.get(role)
            return r[i] if i is not None and i < len(r) else None

        first = sval(r[0] if r else "")
        if re.match(r"^(合\s*计|总\s*计|小\s*计|平均)", first):
            continue
        code = sval(get("ccode"))
        if not code:
            continue
        out.append({"row": idx + 1, "code": code, "name": sval(get("cname")),
                    "place": sval(get("cplace")), "status": sval(get("cstatus")),
                    "user": sval(get("cuser"))})
        dup_seen[code] = dup_seen.get(code, 0) + 1
    dup = [c for c, n in dup_seen.items() if n > 1]
    return out, dup


def depreciate(recs, as_of):
    ay, am = as_of
    for rec in recs:
        if not rec["date"] or not rec["cost"] or not rec["life"]:
            continue
        cap = rec["life"] * 12
        used = months_between(rec["date"][0], rec["date"][1], ay, am)
        monthly = money(rec["cost"] * (1 - rec["rate"]) / (rec["life"] * 12))
        acc = money(min(monthly * min(used, cap), rec["cost"] * (1 - rec["rate"])))
        rec["months"] = used
        rec["monthly"] = monthly
        rec["acc"] = acc
        rec["net"] = money(rec["cost"] - acc)
        rec["cur"] = 0.0 if used >= cap else monthly
        if used >= cap:
            rec["note"] = (rec["note"] + "；" if rec["note"] else "") + "已提足折旧"


# ---------- 比对 ----------

def compare(ledger, counts):
    lmap = {}
    for r in ledger:
        lmap.setdefault(r["code"], r)
    cmap = {}
    for c in counts:
        cmap.setdefault(c["code"], []).append(c)

    diffs, matched = [], 0
    for code in cmap:
        if code in lmap:
            continue
        c = cmap[code][0]
        diffs.append({
            "type": "盘盈", "code": code, "name": c["name"] or "—",
            "ledger": "—（台账没有这个编号）",
            "count": "　".join(x for x in (c["place"], c["status"]) if x) or "—",
            "cost": None, "net": None,
            "note": "台账里没有这条：先确认是漏登记，还是别的部门/外单位的资产；确认后补编号、建卡片再入账",
        })
    for rec in ledger:
        code = rec["code"]
        if code not in cmap:
            diffs.append({
                "type": "盘亏", "code": code, "name": rec["name"] or "—",
                "ledger": "　".join(x for x in (rec["place"], rec["status"]) if x) or "—",
                "count": "—（没盘到）", "cost": rec["cost"], "net": rec["net"],
                "note": "实盘没盘到：先查借出、送修、搬到别处；确实找不到的走资产减少审批，按账面净值处理",
            })
            continue
        matched += 1
        c = cmap[code][0]
        if rec["place"] and c["place"] and norm_t(rec["place"]) != norm_t(c["place"]):
            diffs.append({
                "type": "地点不一致", "code": code, "name": rec["name"] or "—",
                "ledger": rec["place"], "count": c["place"],
                "cost": rec["cost"], "net": rec["net"],
                "note": "以实盘为准改台账，同时补一条调拨记录（谁批的、什么时候搬的）",
            })
        if rec["user"] and c["user"] and norm_t(rec["user"]) != norm_t(c["user"]):
            diffs.append({
                "type": "使用人不一致", "code": code, "name": rec["name"] or "—",
                "ledger": rec["user"], "count": c["user"],
                "cost": rec["cost"], "net": rec["net"],
                "note": "把使用人改成实盘的人，让对方签收；没走流程的补一张资产交接单",
            })
        lc, cc = st_class(rec["status"]), st_class(c["status"])
        if lc and cc and lc != cc:
            if lc in ("闲置", "报废") and cc == "在用":
                note = f"台账记「{rec['status']}」，实盘「{c['status']}」还在用：闲置/报废资产该调拨就调拨、该处置就处置，别挂在账上照用"
            elif lc == "在用" and cc in ("闲置", "报废"):
                note = f"台账记「{rec['status']}」，实盘「{c['status']}」：台账状态没跟上实际，按实盘改"
            else:
                note = f"台账记「{rec['status']}」，实盘「{c['status']}」：核对使用状态后更新台账"
            diffs.append({"type": "状态异常", "code": code, "name": rec["name"] or "—",
                          "ledger": rec["status"], "count": c["status"],
                          "cost": rec["cost"], "net": rec["net"], "note": note})

    diffs.sort(key=lambda d: (TYPE_ORDER.index(d["type"]), d["code"]))
    stat = {t: sum(1 for d in diffs if d["type"] == t) for t in TYPE_ORDER}
    stat["matched"] = matched
    stat["shortage_net"] = sum(d["net"] or 0 for d in diffs if d["type"] == "盘亏")
    stat["dup"] = [c for c, v in cmap.items() if len(v) > 1]
    return diffs, stat


def summarize(ledger, counts, diffs, stat, as_of):
    sm = {"n": len(ledger), "cost": 0.0, "monthly": 0.0, "acc": 0.0, "net": 0.0, "cur": 0.0,
          "full": 0, "nodep": 0}
    for r in ledger:
        for k in ("cost", "monthly", "acc", "net", "cur"):
            if r.get(k):
                sm[k] += r[k]
        if r.get("monthly") is not None and r.get("cur") == 0:
            sm["full"] += 1
        if r.get("monthly") is None:
            sm["nodep"] += 1
    sm["net_rate"] = (sm["net"] / sm["cost"]) if sm["cost"] else None
    cats = {}
    for r in ledger:
        key = r["cat"] or "未分类"
        e = cats.setdefault(key, {"n": 0, "cost": 0.0, "monthly": 0.0, "acc": 0.0, "net": 0.0, "cur": 0.0})
        e["n"] += 1
        for k in ("cost", "monthly", "acc", "net", "cur"):
            if r.get(k):
                e[k] += r[k]
    sm["by_cat"] = sorted(cats.items(), key=lambda kv: -kv[1]["cost"])
    sm["count_n"] = len(counts)
    sm["diffs"] = diffs
    sm["stat"] = stat
    sm["as_of"] = as_of
    return sm


# ---------- Word ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.2)
        sec.left_margin = sec.right_margin = Cm(2.4)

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
        f.line_spacing = 1.4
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


ADVICE = {
    "盘盈": ("盘盈", "先补编号、建卡片：确认是哪年买的、谁在用、值多少钱（可参考同期同类资产的购置价），"
                     "补一笔固定资产入账；金额大的走审批，别直接挂在「待处理财产损溢」上不动。"),
    "盘亏": ("盘亏", "先查借出、送修、搬到别处、外包人员带走的情况；确认丢了或损坏到不能再用的，"
                     "走资产减少审批，按账面净值转出，涉及赔偿、保险的单独立账。"),
    "地点不一致": ("地点不一致", "以实盘地点为准更新台账，同时补一条调拨记录（谁批的、什么时候搬的）；"
                              "经常搬动的资产建议贴二维码，扫码就能改位置。"),
    "使用人不一致": ("使用人不一致", "更新使用人，让对方签收确认；没走交接流程的补一张资产交接单，"
                                "人走了资产没交接是盘亏的头号原因。"),
    "状态异常": ("状态异常", "闲置的先看能不能调给别的部门用、或对外出租，连续 6 个月以上没人用的建议处置；"
                          "报废的要有报废审批单和移交记录，别只在台账上改个字。"),
}


def report_docx(out, sm, meta):
    d = Doc()
    d.p("固定资产盘点报告", 20, "黑体", True, center=True, after=2)
    d.p(f"截止 {meta['as_of_label']}　｜　台账 {sm['n']} 项　｜　数据来源：{meta['source']}", 9.5,
        color=(110, 110, 110), center=True, after=10)

    st = sm["stat"]
    d.h("一、概览")
    d.p(f"台账共 {sm['n']} 项固定资产，原值合计 {fmt_money(sm['cost'])}，累计折旧 {fmt_money(sm['acc'])}，"
        f"账面净值 {fmt_money(sm['net'])}，净值率 {fmt_pct(sm['net_rate'])}。"
        f"按直线法，当前每月计提 {fmt_money(sm['cur'])}；已提足、不再计提的 {sm['full']} 项。", 11)
    if sm["count_n"]:
        parts = [f"{t} {st[t]} 项" for t in TYPE_ORDER if st[t]]
        d.p(f"本次实盘 {sm['count_n']} 条记录，覆盖台账 {st['matched']} 项（{fmt_pct(st['matched'] / sm['n'] if sm['n'] else None)}）。"
            f"差异共 {len(sm['diffs'])} 条" + ("：" + "、".join(parts) if parts else "") + "。"
            + (f"盘亏资产账面净值 {fmt_money(st['shortage_net'])}。" if st["盘亏"] else ""), 11)
        if st["dup"]:
            d.p(f"注意：实盘里有 {len(st['dup'])} 个编号重复（{'、'.join(st['dup'][:6])}），可能是同一资产扫了两次，"
                f"也可能编号贴错了；先核实再改台账。", 11)
    else:
        d.p("这次只给了台账，没有给盘点结果，所以没有做盘盈盘亏比对；台账和折旧已经算好，"
            "拿到实盘表再跑一次 `register 资产.xlsx --count 盘点.xlsx` 就有差异清单。", 11)
    if sm["nodep"]:
        d.p(f"另有 {sm['nodep']} 项因为日期、原值或年限缺失没算出折旧，在盘点表里留了备注，补齐再跑一次。", 11)

    d.h("二、差异清单")
    if sm["count_n"] and sm["diffs"]:
        rows = [[x["type"], x["code"], x["name"], x["ledger"], x["count"]] for x in sm["diffs"]]
        d.table(["类型", "资产编号", "名称", "台账", "实盘"], rows, [2.2, 2.8, 3.6, 3.8, 3.8])
        d.p("每条差异怎么处理：", 10.5, "黑体", True, before=6, after=2)
        for x in sm["diffs"]:
            d.p(f"{x['type']}　{x['code']} {x['name']}：{x['note']}", 10.5, after=1)
    elif sm["count_n"]:
        d.p("台账和实盘完全对上了：编号、地点、使用人、状态都没有差异。按季度抽盘即可，"
            "把这次的盘点表和报告存档。", 11)
    else:
        d.p("没有实盘数据，这一节空着。", 11)

    d.h("三、折旧汇总")
    d.p(f"按直线法测算：原值 {fmt_money(sm['cost'])}，累计折旧 {fmt_money(sm['acc'])}，"
        f"净值 {fmt_money(sm['net'])}，净值率 {fmt_pct(sm['net_rate'])}。", 11)
    rows = [[cat, str(e["n"]), fmt_num(e["cost"]), fmt_num(e["monthly"]), fmt_num(e["acc"]), fmt_num(e["net"])]
            for cat, e in sm["by_cat"]]
    rows.append(["合计", str(sm["n"]), fmt_num(sm["cost"]), fmt_num(sm["monthly"]),
                 fmt_num(sm["acc"]), fmt_num(sm["net"])])
    d.table(["类别", "项数", "原值", "月折旧", "累计折旧", "净值"], rows, [4.0, 2.0, 2.8, 2.4, 2.6, 2.4])
    d.hint("金额单位：元。「月折旧」是按年限平均的标准月折旧额；已提足折旧的资产实际不再计提，"
           "当前每月计提额见盘点表「本月应提」列。")

    d.h("四、处理建议")
    if sm["count_n"] and sm["diffs"]:
        seen = []
        for x in sm["diffs"]:
            if x["type"] in seen:
                continue
            seen.append(x["type"])
            name, text = ADVICE[x["type"]]
            d.p(f"{name}（{st[x['type']]} 条）：{text}", 11, after=4)
    else:
        d.p("没有差异，不需要特别处理。把盘点表、报告和标签存档，下次盘点前先更新台账。", 11)
    for t in ("标签已经按台账生成（资产标签.xlsx），把这次差异确认、台账改完之后再打印一次，别贴旧标签。",
              "盘点结果和台账改完，记得同步给财务：资产减少、部门调拨要能在账上对上，不然下次盘点还是对不上。",
              "下次盘点前先跑 check，把编号重复、日期认不出、原值年限非数字这些改掉，盘起来会快很多。"):
        d.p("· " + t, 11, after=2)

    d.h("五、口径和说明")
    for t in ("折旧按直线法：月折旧 = 原值 ×（1 − 残值率）÷（使用年限 × 12）；残值率没写的按 5%。",
              "当月新增的资产当月不提折旧，从下月起计提；用满使用年限后只留残值，不再计提。",
              "已使用月数 = 购置月到盘点月跨过的整月数；累计折旧按「月折旧 × 已使用月数」估，封顶到可折旧总额。",
              "净值 = 原值 − 累计折旧，是账面净值，不是评估价、也不是二手能卖多少钱。"):
        d.p("· " + t, 11, after=2)
    d.p()
    d.hint(DISCLAIM)
    d.save(out)


# ---------- Excel ----------

HEAD_FILL = "DCE6F1"
THIN = "B4B4B4"


def sheet_header(ws, head, widths, row=1):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.row_dimensions[row].height = 30


def ledger_sheet(ws, ledger, as_of):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    head = ["序号", "资产编号", "资产名称", "类别", "购置日期", "原值", "使用年限", "残值率",
            "月折旧", "已使用月数", "累计折旧", "净值", "本月应提", "使用部门", "使用人", "存放地点", "状态", "备注"]
    widths = [6, 14, 24, 12, 11, 13, 8, 8, 11, 10, 12, 12, 11, 12, 9, 18, 8, 26]
    sheet_header(ws, head, widths)
    r = 2
    for i, rec in enumerate(ledger, 1):
        ws.cell(r, 1, i)
        ws.cell(r, 2, rec["code"])
        ws.cell(r, 3, rec["name"])
        ws.cell(r, 4, rec["cat"])
        if rec["date"]:
            c = ws.cell(r, 5, date(rec["date"][0], rec["date"][1], 1))
            c.number_format = "yyyy-mm"
        ws.cell(r, 6, rec["cost"])
        ws.cell(r, 7, rec["life"])
        ws.cell(r, 8, rec["rate"])
        if rec["monthly"] is not None:
            ws.cell(r, 9, f"=ROUND(F{r}*(1-H{r})/(G{r}*12),2)")
            ws.cell(r, 10, rec["months"])
            ws.cell(r, 11, f"=MIN(ROUND(I{r}*J{r},2),ROUND(F{r}*(1-H{r}),2))")
            ws.cell(r, 12, f"=F{r}-K{r}")
            ws.cell(r, 13, f"=IF(J{r}>=G{r}*12,0,I{r})")
        else:
            ws.cell(r, 10, rec["months"])
        ws.cell(r, 14, rec["dept"])
        ws.cell(r, 15, rec["user"])
        ws.cell(r, 16, rec["place"])
        ws.cell(r, 17, rec["status"])
        ws.cell(r, 18, rec["note"])
        for j in (6, 9, 11, 12, 13):
            ws.cell(r, j).number_format = "#,##0.00"
        ws.cell(r, 10).number_format = "0"
        ws.cell(r, 8).number_format = "0.0%"
        if i % 2 == 0:
            for j in range(1, 19):
                ws.cell(r, j).fill = PatternFill("solid", fgColor="F7F9FC")
        r += 1
    last = r - 1
    if ledger:
        ws.cell(last + 1, 1, "合计").font = Font(bold=True)
        for j, col in ((6, "F"), (9, "I"), (11, "K"), (12, "L"), (13, "M")):
            c = ws.cell(last + 1, j, f"=SUM({col}2:{col}{last})")
            c.font = Font(bold=True)
            c.number_format = "#,##0.00"
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:R{max(last, 1)}"
    for j in (1, 8, 10):
        for row in range(2, last + 1):
            ws.cell(row, j).alignment = Alignment(horizontal="center")
    ws.cell(last + 2, 2, f"截止 {as_of[0]}-{as_of[1]:02d}；月折旧 = 原值×(1−残值率)÷(年限×12)，"
                         f"累计折旧封顶到可折旧总额；已使用月数从购置月算到盘点月").font = Font(size=9, color="808080")
    return last


def count_sheet(ws, counts, cmap_status):
    from openpyxl.styles import Alignment
    has_name = any(c["name"] for c in counts)
    has_user = any(c["user"] for c in counts)
    head = ["实盘编号"] + (["名称"] if has_name else []) + ["实盘地点", "实盘状态"] \
        + (["实盘使用人"] if has_user else []) + ["核对"]
    widths = [16] + ([24] if has_name else []) + [20, 12] + ([12] if has_user else []) + [16]
    sheet_header(ws, head, widths)
    for i, c in enumerate(counts, 2):
        j = 1
        ws.cell(i, j, c["code"])
        j += 1
        if has_name:
            ws.cell(i, j, c["name"])
            j += 1
        ws.cell(i, j, c["place"])
        ws.cell(i, j + 1, c["status"])
        j += 2
        if has_user:
            ws.cell(i, j, c["user"])
            j += 1
        ws.cell(i, j, cmap_status.get(c["code"], ""))
        ws.cell(i, j).alignment = Alignment(horizontal="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{chr(64 + len(head))}{max(len(counts) + 1, 2)}"


def diff_sheet(ws, diffs):
    from openpyxl.styles import Alignment, Font, PatternFill
    head = ["类型", "资产编号", "名称", "台账", "实盘", "原值", "净值", "说明"]
    sheet_header(ws, head, [12, 16, 24, 20, 20, 12, 12, 46])
    for i, x in enumerate(diffs, 2):
        for j, v in enumerate([x["type"], x["code"], x["name"], x["ledger"], x["count"],
                               x["cost"], x["net"], x["note"]], 1):
            c = ws.cell(i, j, v)
            if j in (6, 7):
                c.number_format = "#,##0.00"
        ws.cell(i, 1).fill = PatternFill("solid", fgColor=TYPE_COLOR.get(x["type"], "FFFFFF"))
        ws.cell(i, 1).font = Font(bold=True)
        ws.cell(i, 8).alignment = Alignment(wrap_text=True, vertical="top")
    if not diffs:
        ws.cell(2, 1, "没有差异")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:H{max(len(diffs) + 1, 2)}"


def summary_sheet(ws, sm, meta):
    from openpyxl.styles import Alignment, Font, PatternFill
    ws.column_dimensions["A"].width = 24
    for col in ("B", "C", "D", "E", "F"):
        ws.column_dimensions[col].width = 16
    ws["A1"] = "固定资产盘点汇总"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = f"截止 {meta['as_of_label']}　台账 {sm['n']} 项　数据来源：{meta['source']}"
    ws["A2"].font = Font(size=9, color="808080")

    def block(r, title, head):
        c = ws.cell(r, 1, title)
        c.font = Font(bold=True, size=11)
        r += 1
        for j, h in enumerate(head, 1):
            c = ws.cell(r, j, h)
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor=HEAD_FILL)
            c.alignment = Alignment(horizontal="center")
        return r + 1

    last = meta["last"]
    r = block(4, "一、资产与折旧", ["项目", "数值"])
    base = r
    rows = [("台账项数", sm["n"], "0"),
            ("原值合计", f"=SUM('台账与折旧'!F2:F{last})", "#,##0.00"),
            ("月折旧合计（标准）", f"=SUM('台账与折旧'!I2:I{last})", "#,##0.00"),
            ("累计折旧合计", f"=SUM('台账与折旧'!K2:K{last})", "#,##0.00"),
            ("净值合计", f"=SUM('台账与折旧'!L2:L{last})", "#,##0.00"),
            ("当前每月计提", f"=SUM('台账与折旧'!M2:M{last})", "#,##0.00"),
            ("净值率", f"=IF(B{base + 1}=0,0,B{base + 4}/B{base + 1})", "0.0%")]
    for k, (name, val, fmt) in enumerate(rows):
        ws.cell(base + k, 1, name)
        c = ws.cell(base + k, 2, val)
        c.number_format = fmt
    ws.cell(base + 7, 1, f"已提足折旧 {sm['full']} 项；没算出折旧 {sm['nodep']} 项").font = Font(size=9, color="808080")
    r = base + 9

    r = block(r, "二、盘点差异", ["类型", "条数", "涉及净值"])
    st = sm["stat"]
    for k, t in enumerate(TYPE_ORDER):
        ws.cell(r + k, 1, t)
        ws.cell(r + k, 2, st[t])
        if t == "盘亏":
            c = ws.cell(r + k, 3, round(st["shortage_net"], 2))
            c.number_format = "#,##0.00"
    ws.cell(r + len(TYPE_ORDER), 1, "实盘条数").font = Font(bold=True)
    ws.cell(r + len(TYPE_ORDER), 2, sm["count_n"])
    r += len(TYPE_ORDER) + 2

    r = block(r, "三、按类别", ["类别", "项数", "原值", "月折旧", "累计折旧", "净值"])
    for cat, e in sm["by_cat"]:
        ws.cell(r, 1, cat)
        ws.cell(r, 2, e["n"])
        for j, k in ((3, "cost"), (4, "monthly"), (5, "acc"), (6, "net")):
            c = ws.cell(r, j, round(e[k], 2))
            c.number_format = "#,##0.00"
        r += 1
    ws.cell(r, 1, "合计").font = Font(bold=True)
    for j, col in ((2, "B"), (3, "C"), (4, "D"), (5, "E"), (6, "F")):
        c = ws.cell(r, j, f"=SUM({col}{r - len(sm['by_cat'])}:{col}{r - 1})")
        c.font = Font(bold=True)
        if j > 2:
            c.number_format = "#,##0.00"


def write_xlsx(out, ledger, counts, diffs, sm, meta):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "台账与折旧"
    last = ledger_sheet(ws, ledger, sm["as_of"])
    meta["last"] = last
    if counts is not None:
        cmap = {}
        for c in counts:
            cmap[c["code"]] = cmap.get(c["code"], 0) + 1
        lcodes = {r["code"] for r in ledger}
        status = {}
        for code, cnt in cmap.items():
            if code not in lcodes:
                status[code] = "台账无（盘盈）"
            elif cnt > 1:
                status[code] = f"重复 {cnt} 条"
            else:
                status[code] = "对上"
        count_sheet(wb.create_sheet("盘点结果"), counts, status)
        diff_sheet(wb.create_sheet("差异"), diffs)
    summary_sheet(wb.create_sheet("汇总"), sm, meta)
    wb.save(str(out))


def write_labels(out, ledger):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.pagebreak import Break
    wb = Workbook()
    ws = wb.active
    ws.title = "资产标签"
    PER_ROW, PER_PAGE, LBL_ROWS = 3, 8, 3
    per_page = PER_ROW * PER_PAGE
    rows_per_page = PER_PAGE * LBL_ROWS
    side = Side(style="thin", color=THIN)
    for j in range(1, PER_ROW * 2 + 1):
        ws.column_dimensions[get_column_letter(j)].width = 14
    for i, rec in enumerate(ledger):
        page, slot = divmod(i, per_page)
        grp_row, grp_col = divmod(slot, PER_ROW)
        r1 = page * rows_per_page + grp_row * LBL_ROWS + 1
        c1 = grp_col * 2 + 1
        for rr in range(r1, r1 + LBL_ROWS):
            ws.row_dimensions[rr].height = 27
            for cc in range(c1, c1 + 2):
                ws.cell(rr, cc).border = Border(left=side, right=side, top=side, bottom=side)
        ws.merge_cells(start_row=r1, start_column=c1, end_row=r1 + LBL_ROWS - 1, end_column=c1 + 1)
        cell = ws.cell(r1, c1)
        name = rec["name"] or "—"
        if len(name) > 18:
            name = name[:17] + "…"
        dept = rec["dept"] or "—"
        text = f"{rec['code']}\n{name}\n{dept}"
        try:
            from openpyxl.cell.rich_text import CellRichText, TextBlock
            from openpyxl.cell.text import InlineFont
            cell.value = CellRichText([
                TextBlock(InlineFont(rFont="微软雅黑", sz=11, b=True), rec["code"]),
                TextBlock(InlineFont(rFont="微软雅黑", sz=9), f"\n{name}\n{dept}"),
            ])
        except Exception:  # noqa: BLE001
            cell.value = text
        cell.font = Font(name="微软雅黑", size=9)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    n_pages = (len(ledger) + per_page - 1) // per_page
    for p in range(1, n_pages):
        ws.row_breaks.append(Break(id=p * rows_per_page))
    if ledger:
        ws.print_area = f"A1:F{n_pages * rows_per_page}"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.orientation = "portrait"
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.page_margins.left = ws.page_margins.right = 0.4
        ws.page_margins.top = ws.page_margins.bottom = 0.4
        ws.print_options.horizontalCentered = True
    wb.save(str(out))
    return n_pages


# ---------- 命令 ----------

def require_ledger_cols(cols, headers):
    missing = [r for r in ("code", "name", "date", "cost", "life") if r not in cols]
    if missing:
        names = "、".join(str(h) for h in headers if str(h or "").strip())[:160]
        tips = "\n".join(f"  · 缺「{ROLE_NAME[r]}」：{FIX[r]}" for r in missing)
        raise hk.UserError(f"台账缺列，没认出：{'、'.join(ROLE_NAME[r] for r in missing)}。\n"
                           f"  现在的表头是：{names}\n{tips}")


def cmd_register(a):
    f = hk.need_file(a.file)
    rows, sheet, hrow, cols, headers = read_book(f, a.sheet, ALIASES, ROLE_ORDER,
                                                 must=("code", "cost", "date"))
    if hrow is None or "code" not in cols:
        raise hk.UserError("没找到表头：第一行写列名（资产编号、资产名称、类别、购置日期、原值、使用年限、"
                           "残值率、使用部门、使用人、存放地点、状态），第二行开始写资产")
    require_ledger_cols(cols, headers)

    as_of = date_of(a.as_of) if a.as_of else (date.today().year, date.today().month)
    if as_of is None:
        raise hk.UserError(f"截止日期认不出：{a.as_of}，写成 2025-12-31 或 2025-12")
    units = unit_of(headers[cols["cost"]]) if "cost" in cols else 1
    parsed = parse_ledger(rows, hrow, cols, units)
    ledger = parsed["recs"]
    if not ledger:
        raise hk.UserError("一行资产都没读到：检查是不是表头下面才开始写数据，编号列有没有填")
    if parsed["bad_rate"]:
        rn, v = parsed["bad_rate"][0]
        raise hk.UserError(f"残值率不对（第 {rn} 行写的是「{v}」）：残值率要在 0–1 之间，写成 5% 或 0.05；"
                           f"写成 5 会被当成 500%。共 {len(parsed['bad_rate'])} 处要改")
    depreciate(ledger, as_of)

    print(f"读到：{f.name}（sheet：{sheet}，表头第 {hrow + 1} 行）")
    print("认出：" + "　".join(f"{ROLE_NAME[r]}={headers[cols[r]]}" for r in ROLE_ORDER if r in cols))
    print(f"截止：{as_of[0]}-{as_of[1]:02d}，台账 {len(ledger)} 项")
    if parsed["dup"]:
        print(f"注意：台账里有 {len(parsed['dup'])} 个编号重复（{'、'.join(parsed['dup'][:6])}），"
              f"折旧会重复算，先跑 check 改掉")
    if parsed["bad_date"]:
        print(f"跳过 {len(parsed['bad_date'])} 行的折旧：购置日期认不出（第 {parsed['bad_date'][0][0]} 行"
              f"「{parsed['bad_date'][0][1]}」）")

    counts = None
    diffs, stat = [], {t: 0 for t in TYPE_ORDER}
    stat.update({"matched": 0, "shortage_net": 0.0, "dup": []})
    if a.count:
        cf = hk.need_file(a.count)
        crow, csheet, chrow, ccols, cheaders = read_book(cf, a.count_sheet, COUNT_ALIASES,
                                                         COUNT_ORDER, must=("ccode",))
        if chrow is None or "ccode" not in ccols:
            raise hk.UserError("盘点结果里没找到「实盘编号」列：第一行写「实盘编号」，下面是盘点扫到的编号；"
                               "地点、状态写「实盘地点」「实盘状态」")
        counts, cdup = parse_count(crow, chrow, ccols)
        if not counts:
            raise hk.UserError("盘点结果一行都没读到：检查「实盘编号」列有没有填")
        diffs, stat = compare(ledger, counts)
        print(f"盘点：{cf.name}（sheet：{csheet}，表头第 {chrow + 1} 行，{len(counts)} 条）"
              + ("，有「实盘地点」列" if "cplace" in ccols else "，没有地点列，跳过地点比对")
              + ("，有「实盘使用人」列" if "cuser" in ccols else ""))
        if cdup:
            print(f"注意：实盘有 {len(cdup)} 个编号重复（{'、'.join(cdup[:6])}），可能是同一资产扫了两次")

    sm = summarize(ledger, counts or [], diffs, stat, as_of)

    print("\n== 折旧 ==")
    print(f"原值合计 {fmt_money(sm['cost'])}；累计折旧 {fmt_money(sm['acc'])}；净值 {fmt_money(sm['net'])}"
          f"（净值率 {fmt_pct(sm['net_rate'])}）；当前每月计提 {fmt_money(sm['cur'])}")
    if sm["full"]:
        print(f"其中已提足折旧 {sm['full']} 项，当前不再计提")
    if sm["nodep"]:
        print(f"其中 {sm['nodep']} 项没算出折旧（日期/原值/年限缺失），盘点表里标了备注")
    print_table(["类别", "项数", "原值", "月折旧", "累计折旧", "净值"],
                [[cat, str(e["n"]), fmt_num(e["cost"]), fmt_num(e["monthly"]), fmt_num(e["acc"]), fmt_num(e["net"])]
                 for cat, e in sm["by_cat"]][:10])

    if counts is not None:
        print(f"\n== 盘点 {len(counts)} 条 ==")
        print(f"对上 {stat['matched']} 项；盘盈 {stat['盘盈']}；盘亏 {stat['盘亏']}；地点不一致 {stat['地点不一致']}；"
              f"使用人不一致 {stat['使用人不一致']}；状态异常 {stat['状态异常']}")
        if diffs:
            print_table(["类型", "资产编号", "名称", "台账", "实盘"],
                        [[d["type"], d["code"], d["name"][:18], d["ledger"][:18], d["count"][:18]] for d in diffs])
            print("每条怎么处理见报告第四部分。")
        else:
            print("✔ 台账和实盘完全对上：编号、地点、使用人、状态都没有差异。")

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx_out = hk.new_path(outdir / "盘点表.xlsx")
    docx_out = hk.new_path(outdir / "盘点报告.docx")
    lab_out = hk.new_path(outdir / "资产标签.xlsx")
    meta = {"as_of": as_of, "as_of_label": f"{as_of[0]}-{as_of[1]:02d}",
            "source": f"{f.name}（sheet：{sheet}）" + (f" + {Path(a.count).name}" if a.count else "")}
    write_xlsx(xlsx_out, ledger, counts, diffs, sm, meta)
    pages = write_labels(lab_out, ledger)
    if counts is not None:
        report_docx(docx_out, sm, meta)

    print("\n已出：")
    print(f"  {xlsx_out}（台账与折旧 / {'盘点结果 / 差异 / ' if counts is not None else ''}汇总，带公式）")
    print(f"  {lab_out}（{len(ledger)} 张标签，每页 3 列 × 8 行 = 24 张，共 {pages} 页，A4 直接打印）")
    if counts is not None:
        print(f"  {docx_out}（概览、差异清单、折旧汇总、处理建议）")
    else:
        print("没给盘点结果，所以没有差异清单和报告；有实盘表就加 --count 盘点.xlsx 再跑一次。")
    if counts is not None and diffs:
        print("\n下一步：盘盈的补编号建卡，盘亏的走资产减少审批，地点和使用人按实盘改台账；"
              "台账改完再打一次标签贴上去。")
        print("要汇报用 PPT，把盘点报告交给 hopkit-report-ppt。")
    elif counts is not None:
        print("\n下一步：台账和实盘对上了，按季度再抽盘一次；标签打出来贴上去。")
    else:
        print("\n下一步：拿到实盘表后加 --count 盘点.xlsx 再跑一次，就有盘盈盘亏、差异清单和报告。")
    print("\n" + DISCLAIM)
    return 0


def cmd_check(a):
    f = hk.need_file(a.file)
    rows, sheet, hrow, cols, headers = read_book(f, a.sheet, ALIASES, ROLE_ORDER,
                                                 must=("code", "cost", "date"))
    if hrow is None:
        raise hk.UserError("没找到表头：第一行写列名（资产编号、资产名称、类别、购置日期、原值、使用年限、"
                           "残值率、使用部门、使用人、存放地点、状态）")
    data_rows = [i for i in range(hrow + 1, len(rows))
                 if rows[i] and any(c is not None and str(c).strip() != "" for c in rows[i])]
    print(f"检查：{f.name}（sheet：{sheet}，表头第 {hrow + 1} 行，数据 {len(data_rows)} 行）")
    print("认出的列：" + ("　".join(f"{ROLE_NAME[r]}={headers[cols[r]]}" for r in ROLE_ORDER if r in cols)
                          or "一列都没认出来"))
    print()
    issues = []

    for role in ("code", "cost", "date", "life", "name"):
        if role not in cols:
            issues.append(("✘" if role != "name" else "⚠", f"没认出{ROLE_NAME[role]}列", FIX[role]))
    miss_opt = [ROLE_NAME[r] for r in ("cat", "dept", "user", "place", "status") if r not in cols]
    if miss_opt:
        issues.append(("⚠", "没认出：" + "、".join(miss_opt),
                       "类别缺了折旧汇总只能按一个类出；部门缺了标签上没有部门；地点缺了没法比对位置；"
                       "状态缺了找不出「闲置/报废还在用」。这几个列有就加上。"))

    parsed = parse_ledger(rows, hrow, cols, units=unit_of(headers[cols["cost"]]) if "cost" in cols else 1)
    recs = parsed["recs"]

    if not recs:
        issues.append(("✘", "一条资产都没读到", "编号列是不是空的？表头下面至少要有编号、名称、原值、购置日期。"))

    code_i = cols.get("code")
    blank = []
    if code_i is not None:
        for i in data_rows:
            r = rows[i] or []
            v = r[code_i] if code_i < len(r) else None
            if not sval(v) and any(c is not None and str(c).strip() != "" for j, c in enumerate(r) if j != code_i):
                blank.append(i + 1)
    if blank:
        issues.append(("✘", f"{len(blank)} 行没有资产编号（第 {'、'.join(str(x) for x in blank[:6])} 行）",
                       "编号是台账和实盘对上的唯一凭据，没编号的行补上；确实没有的给个临时编号（如 TJ-001）先入账。"))
    if parsed["dup"]:
        rows_of = [r["row"] for r in recs if r["code"] in parsed["dup"]]
        issues.append(("✘", f"{len(parsed['dup'])} 个编号重复：{'、'.join(parsed['dup'][:6])}"
                             + (" 等" if len(parsed["dup"]) > 6 else ""),
                       f"重复的行在第 {'、'.join(str(x) for x in rows_of[:8])} 行。同一资产只留一行；"
                       f"如果是同型号买了几台，各自编一个号（A-001、A-002），不然盘点和折旧都会乱。"))
    if "date" in cols and parsed["bad_date"]:
        b = parsed["bad_date"]
        issues.append(("✘", f"{len(b)} 行购置日期认不出（第 {'、'.join(str(x[0]) for x in b[:6])} 行，"
                             f"如「{b[0][1]}」）",
                       "统一成 2023-05-01、2023/5/1、2023年5月 或 Excel 的日期格式；认不出的行算不了折旧。"))
    if "cost" in cols and parsed["bad_cost"]:
        b = parsed["bad_cost"]
        issues.append(("✘", f"{len(b)} 行原值不是正数（第 {'、'.join(str(x[0]) for x in b[:6])} 行，"
                             f"如「{b[0][1]}」）",
                       "原值填购置入账的金额（元）；写成「1.2万」认，写成「约 1 万」不认。赠品或盘盈按同类资产市价估。"))
    if "life" in cols and parsed["bad_life"]:
        b = parsed["bad_life"]
        issues.append(("✘", f"{len(b)} 行使用年限不是正数（第 {'、'.join(str(x[0]) for x in b[:6])} 行，"
                             f"如「{b[0][1]}」）",
                       "年限填年数（如 5），别写「5 年」以外的单位；电子设备一般 3–5 年，机器设备 10 年，"
                       "房屋建筑物 20 年以上，具体按公司折旧政策。"))
    if "salvage" in cols and parsed["bad_rate"]:
        b = parsed["bad_rate"]
        issues.append(("✘", f"{len(b)} 行残值率不在 0–1（第 {'、'.join(str(x[0]) for x in b[:6])} 行，"
                             f"如「{b[0][1]}」）",
                       "写成 5% 或 0.05，两种都认；直接写 5 会被当成 500%，跑 register 会报错。"))
    elif "salvage" not in cols:
        issues.append(("·", "没有残值率列", "按 5% 算。想改就在表头加一列「残值率」写 5% 或 0.03。"))

    if "status" in cols:
        bad_st = [(r["row"], r["status"]) for r in recs if r["status"] and not st_class(r["status"])]
        if bad_st:
            issues.append(("⚠", f"{len(bad_st)} 行状态认不出（第 {'、'.join(str(x[0]) for x in bad_st[:6])} 行，"
                                 f"如「{bad_st[0][1]}」）",
                           "状态统一写「在用 / 闲置 / 报废」三种；要细分就在后面加括号（像「在用（借用）」），"
                           "认状态只看前面这几个字。"))

    today = (date.today().year, date.today().month)
    future = [r["row"] for r in recs if r["date"] and r["date"] > today]
    if future:
        issues.append(("⚠", f"{len(future)} 行购置日期在今天之后（第 {'、'.join(str(x) for x in future[:6])} 行）",
                       "核对是不是把年份写错了（2026 写成 2062）；未来日期会算出 0 个月折旧。"))

    costs = [r["cost"] for r in recs if r["cost"]]
    if costs:
        costs_sorted = sorted(costs)
        med = costs_sorted[len(costs_sorted) // 2]
        has_unit = unit_of(headers[cols["cost"]]) > 1 if "cost" in cols else False
        if 0 < med < 500 and not has_unit:
            issues.append(("⚠", f"原值中位数只有 {med:,.0f}，像是用「万元」记的",
                           "如果单位是万元，把表头改成「原值（万元）」，技能会自动乘 10000；不改的话净值、"
                           "盘亏金额会小 10000 倍。"))
        big = [r for r in recs if r["cost"] and r["cost"] >= 1e8]
        if big:
            issues.append(("⚠", f"{len(big)} 项原值超过 1 亿（如 {big[0]['code']}）", "核对是不是多写了一个 0。"))

    for lv, title, fix in issues:
        print(f"{lv} {title}")
        print(f"   怎么补：{fix}\n")
    if not issues:
        print("✔ 没查出明显问题，可以直接 register。")
    else:
        n_bad = sum(1 for x in issues if x[0] == "✘")
        print(f"共 {len(issues)} 条：✘ {n_bad} 条必须先改，其余留意。改完再跑：register {f.name}")
    return 0


SAMPLE = [
    # 编号, 名称, 类别, 购置日期, 原值, 年限, 残值率, 部门, 使用人, 地点, 状态
    ("DN-2020-001", "联想 ThinkPad T14 笔记本", "电子设备", "2020-03-15", 6800, 4, 0.05, "技术部", "张伟", "3楼技术部 A-301", "在用"),
    ("DN-2020-002", "戴尔 U2720Q 显示器", "电子设备", "2020-03-15", 1599, 4, 0.05, "技术部", "张伟", "3楼技术部 A-301", "在用"),
    ("DN-2021-003", "惠普 M405 激光打印机", "电子设备", "2021-06-01", 2450, 5, 0.05, "行政部", "李静", "3楼行政区 B-210", "在用"),
    ("DN-2019-004", "实木会议桌 2.4 米", "办公家具", "2019-08-20", 8600, 10, 0.05, "行政部", "王强", "2楼会议室 201", "在用"),
    ("DN-2019-005", "人体工学办公椅", "办公家具", "2019-09-10", 1280, 5, 0.05, "行政部", "王强", "2楼会议室 201", "在用"),
    ("DN-2022-006", "数控切割机", "机器设备", "2022-01-20", 186000, 10, 0.05, "生产部", "赵磊", "1楼车间 101", "在用"),
    ("DN-2022-007", "空压机 75kW", "机器设备", "2022-01-20", 68000, 10, 0.05, "生产部", "赵磊", "1楼车间 102", "在用"),
    ("DN-2023-008", "五菱宏光 面包车", "运输工具", "2023-04-08", 78000, 4, 0.05, "物流部", "陈刚", "地下车库 B01", "在用"),
    ("DN-2020-009", "丰田卡罗拉 轿车", "运输工具", "2020-11-25", 158000, 8, 0.05, "销售部", "刘洋", "地下车库 B03", "在用"),
    ("DN-2018-010", "厂房中央空调", "机器设备", "2018-05-30", 420000, 15, 0.05, "行政部", "王强", "1楼机房 001", "在用"),
    ("DN-2021-011", "服务器机柜", "电子设备", "2021-09-15", 12000, 6, 0.05, "技术部", "孙浩", "3楼机房 305", "在用"),
    ("DN-2021-012", "爱普生 CB-X06 投影仪", "电子设备", "2021-09-15", 4200, 5, 0.05, "行政部", "李静", "2楼会议室 201", "在用"),
    ("DN-2019-013", "铁皮文件柜", "办公家具", "2019-03-12", 760, 10, 0.05, "行政部", "李静", "3楼档案室 308", "在用"),
    ("DN-2022-014", "数字示波器", "电子设备", "2022-07-01", 15600, 5, 0.05, "生产部", "赵磊", "1楼车间 103", "在用"),
    ("DN-2024-015", "MacBook Pro 16", "电子设备", "2024-02-19", 24999, 3, 0.05, "设计部", "周敏", "4楼设计部 401", "在用"),
    ("DN-2024-016", "A0 绘图仪", "电子设备", "2024-03-08", 32800, 5, 0.05, "设计部", "周敏", "4楼设计部 402", "在用"),
    ("DN-2017-017", "重型仓储货架", "办公家具", "2017-12-01", 3400, 10, 0.03, "物流部", "陈刚", "1楼仓库 110", "闲置"),
    ("DN-2016-018", "1.5 吨叉车", "机器设备", "2016-06-15", 56000, 10, 0.05, "物流部", "陈刚", "1楼仓库 111", "报废"),
    ("DN-2025-019", "小米 65 寸电视", "电子设备", "2025-03-10", 4999, 5, 0.05, "行政部", "李静", "2楼会议室 202", "在用"),
    ("DN-2025-020", "空气净化器", "电子设备", "2025-11-05", 2699, 3, 0.05, "行政部", "李静", "3楼行政区 B-205", "在用"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    wb = Workbook()
    ws = wb.active
    ws.title = "资产台账"
    ws["A1"] = "示例公司固定资产台账（20 项，数字是编的，只用来试 check / register）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["资产编号", "资产名称", "资产类别", "购置日期", "原值", "使用年限", "残值率",
            "使用部门", "使用人", "存放地点", "状态"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center")
    for i, row in enumerate(SAMPLE, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j == 4:
                from datetime import date as _d
                y, m, d = (int(x) for x in str(v).split("-"))
                c.value = _d(y, m, d)
                c.number_format = "yyyy-mm-dd"
            elif j == 5:
                c.number_format = "#,##0"
            elif j == 7:
                c.number_format = "0.0%"
    for j, w in enumerate([14, 26, 12, 12, 12, 9, 8, 10, 8, 20, 8], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    xlsx = hk.new_path(outdir / "资产示例.xlsx")
    wb.save(str(xlsx))

    wb2 = Workbook()
    ws2 = wb2.active
    ws2.title = "盘点结果"
    ws2["A1"] = "固定资产盘点结果（示例：实盘扫到的编号，故意留了 4 处差异）"
    ws2["A1"].font = Font(bold=True, size=12)
    head2 = ["实盘编号", "实盘地点", "实盘状态"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center")
    move = "DN-2021-003"
    status_bad = "DN-2017-017"
    rows2 = []
    for code, _n, _c, _d, _v, _l, _s, _dp, _u, place, status in SAMPLE:
        if code == "DN-2019-005":      # 盘亏：这台椅子实盘没扫到
            continue
        if code == move:               # 地点不一致：打印机搬去了 2 楼会议室
            rows2.append((code, "2楼会议室 203", "在用"))
        elif code == status_bad:       # 状态异常：台账写闲置，实际还在用
            rows2.append((code, place, "在用"))
        else:
            rows2.append((code, place, status))
    rows2.append(("DN-2014-021", "1楼仓库 112", "在用"))   # 盘盈：台账没有这台
    for i, row in enumerate(rows2, 3):
        for j, v in enumerate(row, 1):
            ws2.cell(i, j, v)
    for j, w in enumerate([16, 22, 12], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A3"
    count = hk.new_path(outdir / "盘点示例.xlsx")
    wb2.save(str(count))

    print(f"已存：{xlsx}（20 项资产）")
    print(f"已存：{count}（{len(rows2)} 条实盘记录）")
    print("这份示例里故意留了 4 处问题，用来试 register 能不能找出来：")
    print("  · 盘盈：实盘里有 DN-2014-021，台账里没有这条")
    print("  · 盘亏：台账里的 DN-2019-005 人体工学办公椅，实盘没扫到")
    print("  · 地点不一致：DN-2021-003 惠普打印机，台账 3楼行政区 B-210，实盘 2楼会议室 203")
    print("  · 状态异常：DN-2017-017 重型仓储货架，台账写闲置，实盘还在用")
    print("\n接着跑：check 资产示例.xlsx　和　register 资产示例.xlsx --count 盘点示例.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读台账、能写盘点表和标签表")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写盘点报告")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ar.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("register", help="读台账（可选盘点结果），出盘点表、报告和资产标签")
    c.add_argument("file")
    c.add_argument("--count", help="盘点结果表（实盘编号、实盘地点、实盘状态）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--sheet", help="台账在 Excel 的第几张表")
    c.add_argument("--count-sheet", help="盘点结果在 Excel 的第几张表")
    c.add_argument("--as-of", help="折旧算到哪个月，写 2025-12-31 或 2025-12（默认今天）")
    c = s.add_parser("check", help="台账体检：缺列、编号重复、日期认不出、原值年限非数字、残值率越界")
    c.add_argument("file")
    c.add_argument("--sheet")
    c = s.add_parser("sample", help="造 20 项示例台账和盘点结果")
    c.add_argument("--out-dir")
    return hk.run(p, {"register": cmd_register, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
