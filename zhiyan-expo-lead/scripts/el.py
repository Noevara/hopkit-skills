"""展会线索跟进：读展会线索（线索号、姓名、公司、职位、电话、邮箱、来源展会、展位、收集日期）
和跟进记录（线索号、跟进日期、方式、结果、下一步、负责人），按最近一次结果定阶段，算跟进次数、
首次/最后跟进日、停滞天数、距收集日天数，按展会汇总线索量和成交转化率，按阶段和负责人出跟进
看板；查重复线索、无联系方式、超 30 天未跟进、跟进指向不存在的线索号、阶段为空。
出线索明细、跟进看板、展会转化汇总三个 Excel。全部在本机算，不联网、不调模型。"""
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

_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("展会线索看板只按两张表算：线索和跟进记录以业务员填的为准，阶段以最近一次跟进结果为准；"
            "成交以合同/订单为准，看板上的「已成交」是业务员标记，不是财务确认的收入。")

STALE_DAYS = 30
S_NEW = "新线索"
S_NOCALL = "未接通"
S_CONTACT = "已联系"
S_QUOTE = "已报价"
S_WON = "已成交"
S_LOST = "已流失"
S_EMPTY = "未填写"

STAGES = [S_NEW, S_NOCALL, S_CONTACT, S_QUOTE, S_WON, S_LOST, S_EMPTY]
RANK = {S_NEW: 0, S_NOCALL: 1, S_LOST: 1, S_CONTACT: 2, S_QUOTE: 3, S_WON: 4}
STAGE_NOTE = {
    S_NEW: "还没跟进，按收集日期从早到晚排",
    S_NOCALL: "电话没通，换时间段或换微信/邮件再试",
    S_CONTACT: "联系上了，要推下一步：寄样、约访、要需求",
    S_QUOTE: "已报价，等客户反馈，超两周要主动问",
    S_WON: "已成交，转合同/订单，注意别停在口头",
    S_LOST: "已流失，写清原因，别再重复打",
    S_EMPTY: "最近一次跟进没填结果，阶段判不了，先补",
}

# ---------- 表头 ----------

LID_ALIASES = ("线索号", "线索编号", "线索id", "客户编号", "编号", "线索")

LEAD_ALIASES = {
    "lid": LID_ALIASES,
    "name": ("姓名", "联系人", "客户姓名", "名字", "称呼"),
    "company": ("公司", "公司名称", "单位", "企业名称", "客户名称", "企业", "单位名称"),
    "title": ("职位", "职务", "岗位", "岗位名称"),
    "phone": ("电话", "手机", "手机号", "手机号码", "联系电话", "电话号码", "联系方式"),
    "email": ("邮箱", "电子邮箱", "邮件", "邮件地址", "email", "e-mail"),
    "expo": ("来源展会", "展会", "展会名称", "来源", "活动", "活动名称"),
    "booth": ("展位", "展位号", "摊位", "展台", "摊位号"),
    "date": ("收集日期", "采集日期", "录入日期", "登记日期", "名片日期", "日期"),
    "note": ("备注", "说明", "意向", "客户需求"),
}
LEAD_ORDER = ["lid", "name", "company", "title", "phone", "email", "expo", "booth", "date", "note"]
LEAD_NAME = {"lid": "线索号", "name": "姓名", "company": "公司", "title": "职位", "phone": "电话",
             "email": "邮箱", "expo": "来源展会", "booth": "展位", "date": "收集日期", "note": "备注"}

FU_ALIASES = {
    "lid": LID_ALIASES,
    "date": ("跟进日期", "日期", "联系日期", "跟进时间", "沟通日期"),
    "way": ("方式", "跟进方式", "联系形式", "渠道", "形式", "沟通方式"),
    "result": ("结果", "跟进结果", "阶段", "状态", "结果状态", "跟进阶段"),
    "next": ("下一步", "下一步计划", "后续", "下次动作", "跟进计划", "计划"),
    "owner": ("负责人", "跟进人", "销售", "业务员", "责任人", "跟进同事"),
}
FU_ORDER = ["lid", "date", "way", "result", "next", "owner"]
FU_NAME = {"lid": "线索号", "date": "跟进日期", "way": "方式", "result": "结果", "next": "下一步",
           "owner": "负责人"}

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


def find_header(rows, aliases, order, must=("lid",)):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        if any(m not in cols for m in must):
            continue
        sc = len(cols)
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


# ---------- 日期 ----------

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


def fmt_d(d):
    return "" if d is None else d.isoformat()


def pct(x):
    return "—" if x is None else f"{x * 100:.2f}%"


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(Decimal("0.01"),
                                                                      rounding=ROUND_HALF_UP)


# ---------- 阶段识别 ----------

STAGE_RULES = [
    (S_WON, ("成交", "签单", "签约", "下单", "已购", "已采购", "合同已签", "中标")),
    (S_LOST, ("流失", "丢单", "放弃", "不合作", "无意向", "没意向", "不需要", "拒绝", "失败", "死单")),
    (S_QUOTE, ("报价", "方案", "预算", "投标", "打样", "寄样", "送样")),
    (S_NOCALL, ("未接通", "没接通", "未通", "无人接", "没接", "不接", "关机", "空号", "拒接",
                "未联系上", "联系不上")),
    (S_CONTACT, ("已联系", "接通", "沟通", "微信", "加微", "拜访", "见面", "面谈", "回访",
                 "跟进中", "有意向")),
]


def stage_of(text):
    t = norm(text)
    if not t:
        return ""
    for stage, keys in STAGE_RULES:
        if any(k in t for k in keys):
            return stage
    return ""


# ---------- 读表 ----------

def load_table(path, sheet, aliases, order, label):
    f = hk.need_file(path, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f)
    pick = None
    if sheet:
        for name, rows in sheets:
            if name == sheet:
                pick = (name, rows)
                break
        if pick is None:
            raise hk.UserError(f"没有叫「{sheet}」的表；{f.name} 里有：{'、'.join(n for n, _ in sheets)}")
    else:
        best = (-1, None)
        for name, rows in sheets:
            _, _, sc = find_header(rows, aliases, order)
            if sc > best[0]:
                best = (sc, (name, rows))
        if best[0] < 0:
            raise hk.UserError(f"{label}没找到：{f.name} 里需要表头有「线索号」，表头放在前几行，别合并单元格")
        pick = best[1]
    name, rows = pick
    hrow, cols, _ = find_header(rows, aliases, order)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到{label}表头：需要「线索号」列")
    return f, name, rows, hrow, cols


def parse_rows(rows, hrow, cols, roles):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        lid = str(g("lid") or "").strip()
        if lid.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        rec = {"row": i + 1}
        for role in roles:
            v = g(role)
            if role == "date":
                rec[role] = parse_date(v)
                rec["raw_" + role] = v
            else:
                rec[role] = str(v if v is not None else "").strip()
        rec["lid"] = lid
        out.append(rec)
    return out


# ---------- 计算 ----------

def analyze(leads, fus, today, stale=STALE_DAYS):
    problems = []

    def add(lv, who, row, what, fix):
        problems.append({"lv": lv, "who": who, "row": row, "what": what, "fix": fix})

    lead_by_lid, ordered = {}, []
    for l in leads:
        if not l["lid"]:
            add("✘", l["name"] or "线索", l["row"], "线索号是空的",
                "每条线索给一个唯一编号（L001 这种就行）；没有编号，跟进记录对不上人")
            continue
        key = l["lid"].upper()
        if key in lead_by_lid:
            first = lead_by_lid[key]
            add("✘", l["lid"], l["row"],
                f"线索号重复（第 {first['row']} 行也是这个号），这一条不计入",
                "线索号必须唯一；同一个客户分两个业务员跟的，用不同线索号再标公司名")
            continue
        lead_by_lid[key] = l
        ordered.append(l)

    # 联系方式
    for l in ordered:
        phone = re.sub(r"[^\d]", "", l["phone"])
        email = l["email"].strip()
        if not phone and not email:
            add("✘", l["lid"], l["row"],
                f"{l['name'] or ''}{l['company'] or ''}既没电话也没邮箱",
                "补一个能联系上的方式；名片拍漏了的，回展会名单里找，找不到就标「无效线索」")
        elif phone and len(phone) == 11 and not phone.startswith("1"):
            add("⚠", l["lid"], l["row"], f"手机号看着不对：{l['phone']}",
                "11 位手机号以 1 开头；座机请写区号，例如 0755-12345678")
        if l["date"] is None:
            add("⚠", l["lid"], l["row"],
                f"收集日期认不出：{l['raw_date'] if l['raw_date'] not in (None, '') else '（空）'}",
                "改成 2026-11-20 或 Excel 日期；算「距收集日天数」和停滞天数要用它")

    # 公司 + 电话重复
    seen = {}
    for l in ordered:
        phone = re.sub(r"[^\d]", "", l["phone"])
        comp = norm(l["company"])
        if not comp or not phone:
            continue
        k = (comp, phone)
        if k in seen:
            first = seen[k]
            add("⚠", l["lid"], l["row"],
                f"和 {first['lid']}（第 {first['row']} 行）公司、电话都一样，可能是同一张名片录了两次",
                "确认是不是同一个人：是就合并，跟进记录并到保留的那条线索号下；不是就改公司名区分")
        else:
            seen[k] = l

    # 跟进记录
    fus_by_lid, orphans = {}, []
    for f in fus:
        key = f["lid"].upper()
        if key not in lead_by_lid:
            orphans.append(f)
            add("✘", f["lid"] or "（空）", f["row"],
                f"跟进记录的线索号「{f['lid']}」在名单里找不到",
                "核对线索号是不是抄错了一位；确实没有这条线索的，先在名单里补建，不然这条跟进白记")
            continue
        if f["date"] is None:
            add("✘", f["lid"], f["row"],
                f"跟进日期认不出：{f['raw_date'] if f['raw_date'] not in (None, '') else '（空）'}",
                "改成 2026-11-25 或 Excel 日期；日期用来排序、找最近一次结果")
        f["stage"] = stage_of(f["result"])
        if not f["stage"]:
            add("✘", f["lid"], f["row"],
                f"结果没填或认不出：{f['result'] if f['result'] else '（空）'}",
                "结果只能写：未接通、已联系、已报价、已成交、已流失（写「已联系（客户在比价）」这种也认）")
        fus_by_lid.setdefault(key, []).append(f)

    rows = []
    for l in ordered:
        key = l["lid"].upper()
        fs = sorted(fus_by_lid.get(key, []), key=lambda x: (x["date"] or date(1900, 1, 1), x["row"]))
        known = [f for f in fs if f["stage"]]
        last = fs[-1] if fs else None
        if not fs:
            stage = S_NEW
        elif last["stage"]:
            stage = last["stage"]
        else:
            stage = S_EMPTY
        best = S_NEW
        for f in known:
            if RANK[f["stage"]] > RANK[best]:
                best = f["stage"]
        if best == S_NEW and any(f["stage"] == S_LOST for f in known):
            best = S_LOST
        first_d = next((f["date"] for f in fs if f["date"]), None)
        last_d = next((f["date"] for f in reversed(fs) if f["date"]), None)
        anchor = last_d or l["date"]
        stall = (today - anchor).days if anchor else None
        age = (today - l["date"]).days if l["date"] else None
        flags = []
        if not fs:
            flags.append("还没跟进")
        elif stage not in (S_WON, S_LOST) and stall is not None and stall > stale:
            flags.append(f"超 {stale} 天没跟进")
        if not re.sub(r"[^\d]", "", l["phone"]) and not l["email"].strip():
            flags.append("无联系方式")
        if last_d and l["date"] and last_d < l["date"]:
            add("⚠", l["lid"], last["row"], "跟进日期早于收集日期",
                "跟进不可能发生在收集之前：核对日期，或者收集日期是补录的")
        if last and last["date"] is None and last["raw_date"] not in (None, ""):
            pass
        rows.append({
            "lid": l["lid"], "name": l["name"], "company": l["company"], "title": l["title"],
            "phone": l["phone"], "email": l["email"], "expo": l["expo"] or "（未填展会）",
            "booth": l["booth"], "date": l["date"], "note": l["note"],
            "n": len(fs), "first_d": first_d, "last_d": last_d, "stage": stage, "best": best,
            "owner": last["owner"] if last else "", "next": last["next"] if last else "",
            "way": last["way"] if last else "", "stall": stall, "age": age,
            "flags": flags, "row": l["row"],
        })

    # 按展会
    def expo_rows():
        order, g = [], {}
        for r in rows:
            k = r["expo"]
            if k not in g:
                g[k] = {"name": k, "n": 0, "contact": 0, "quote": 0, "won": 0, "lost": 0,
                        "new": 0, "fu": 0, "first": None}
                order.append(k)
            d = g[k]
            d["n"] += 1
            d["fu"] += r["n"]
            if RANK[r["best"]] >= 2:
                d["contact"] += 1
            if RANK[r["best"]] >= 3:
                d["quote"] += 1
            if r["best"] == S_WON:
                d["won"] += 1
            if r["stage"] == S_LOST or (r["best"] == S_LOST):
                d["lost"] += 1
            if r["stage"] == S_NEW:
                d["new"] += 1
            if r["date"] and (d["first"] is None or r["date"] < d["first"]):
                d["first"] = r["date"]
        out = []
        for k in order:
            d = g[k]
            d["conv"] = (Decimal(d["won"]) / Decimal(d["n"])) if d["n"] else Decimal("0")
            d["avg"] = (Decimal(d["fu"]) / Decimal(d["n"])) if d["n"] else Decimal("0")
            out.append(d)
        return out

    def stage_rows():
        order, g = [], {}
        for r in rows:
            k = r["stage"]
            if k not in g:
                g[k] = {"name": k, "n": 0, "fu": 0, "stall": [], "won": 0}
                order.append(k)
            d = g[k]
            d["n"] += 1
            d["fu"] += r["n"]
            if r["stall"] is not None and r["stage"] not in (S_WON, S_LOST):
                d["stall"].append(r["stall"])
            if r["best"] == S_WON:
                d["won"] += 1
        out = []
        for k in sorted(order, key=lambda x: (STAGES.index(x) if x in STAGES else 9)):
            d = g[k]
            d["avg_fu"] = (Decimal(d["fu"]) / Decimal(d["n"])) if d["n"] else Decimal("0")
            d["avg_stall"] = (Decimal(sum(d["stall"])) / Decimal(len(d["stall"]))) \
                if d["stall"] else None
            out.append(d)
        return out

    def owner_rows():
        order, g = [], {}
        for r in rows:
            if not r["n"]:
                continue          # 一次都没跟过的线索没有负责人，不算在谁头上
            k = r["owner"] or "（没写负责人）"
            if k not in g:
                g[k] = {"name": k, "n": 0, "leads": 0, "won": 0, "quote": 0, "contact": 0,
                        "stall": []}
                order.append(k)
            d = g[k]
            d["n"] += r["n"]
            if r["n"]:
                d["leads"] += 1
            if RANK[r["best"]] >= 2:
                d["contact"] += 1
            if RANK[r["best"]] >= 3:
                d["quote"] += 1
            if r["best"] == S_WON:
                d["won"] += 1
            if r["stall"] is not None and r["n"] and r["stage"] not in (S_WON, S_LOST):
                d["stall"].append(r["stall"])
        out = []
        for k in order:
            d = g[k]
            d["avg_stall"] = (Decimal(sum(d["stall"])) / Decimal(len(d["stall"]))) \
                if d["stall"] else None
            d["max_stall"] = max(d["stall"]) if d["stall"] else None
            out.append(d)
        return out

    stages = stage_rows()
    expos = expo_rows()
    owners = owner_rows()
    tot = {"n": len(rows), "contact": sum(1 for r in rows if RANK[r["best"]] >= 2),
           "quote": sum(1 for r in rows if RANK[r["best"]] >= 3),
           "won": sum(1 for r in rows if r["best"] == S_WON),
           "lost": sum(1 for r in rows if r["stage"] == S_LOST or r["best"] == S_LOST),
           "new": sum(1 for r in rows if r["stage"] == S_NEW),
           "fu": sum(r["n"] for r in rows), "orphan": len(orphans)}
    tot["conv"] = (Decimal(tot["won"]) / Decimal(tot["n"])) if tot["n"] else Decimal("0")
    tot["avg"] = (Decimal(tot["fu"]) / Decimal(tot["n"])) if tot["n"] else Decimal("0")
    stale_rows = [r for r in rows if r["n"] and r["stage"] not in (S_WON, S_LOST)
                  and r["stall"] is not None and r["stall"] > stale]

    order = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: (order[p["lv"]], p["row"] or 0))
    return {"rows": rows, "problems": problems, "stages": stages, "expos": expos,
            "owners": owners, "total": tot, "stale": sorted(stale_rows,
                                                           key=lambda r: -r["stall"]),
            "today": today, "stale_days": stale, "orphans": orphans}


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

def build_detail_xlsx(out, res, meta):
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
    ws.title = "线索明细"
    head = ["序号", "线索号", "姓名", "公司", "职位", "电话", "邮箱", "来源展会", "展位",
            "收集日期", "跟进次数", "首次跟进日", "最后跟进日", "距收集日", "停滞天数", "阶段",
            "最高阶段", "负责人", "下一步", "关注", "备注"]
    ws.append([f"展会线索明细（基准日 {meta['today']}，停滞超过 {meta['stale']} 天标黄）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append(["阶段 = 最近一次跟进的结果；没有跟进记录的算「新线索」。最高阶段 = 这条线索"
               "历史上走到过的最好阶段，成交转化率按它算。"])
    ws.append(head)
    for j in range(1, len(head) + 1):
        c = ws.cell(3, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    rows = sorted(res["rows"], key=lambda r: (STAGES.index(r["stage"]) if r["stage"] in STAGES else 9,
                                              -(r["stall"] or 0)))
    for i, r in enumerate(rows, 1):
        ws.append([i, r["lid"], r["name"], r["company"], r["title"], r["phone"], r["email"],
                   r["expo"], r["booth"], fmt_d(r["date"]), r["n"], fmt_d(r["first_d"]),
                   fmt_d(r["last_d"]), r["age"], r["stall"], r["stage"], r["best"],
                   r["owner"], r["next"], "；".join(r["flags"]), r["note"]])
        rr = 4 + i - 1
        for j in range(1, len(head) + 1):
            ws.cell(rr, j).border = box
        if r["stall"] is not None and r["n"] and r["stage"] not in (S_WON, S_LOST) \
                and r["stall"] > meta["stale"]:
            for j in range(1, len(head) + 1):
                ws.cell(rr, j).fill = yellow
        if r["stage"] == S_WON:
            ws.cell(rr, 16).fill = green
        elif r["stage"] == S_LOST:
            ws.cell(rr, 16).fill = red
    tot = 4 + len(rows)
    ws.cell(tot, 1, "合计").font = Font(bold=True)
    ws.cell(tot, 3, f"{len(rows)} 条线索，{res['total']['fu']} 条跟进").font = Font(bold=True)
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).font = Font(bold=True)
        ws.cell(tot, j).fill = green
        ws.cell(tot, j).border = box
    for j, w in enumerate([6, 11, 9, 26, 11, 14, 22, 18, 8, 11, 9, 11, 11, 9, 9, 9, 9, 9, 24,
                           20, 16], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("异常清单")
    head2 = ["级别", "行号", "对象", "问题", "怎么改"]
    ws2.append(head2)
    for j in range(1, len(head2) + 1):
        c = ws2.cell(1, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    for i, p in enumerate(res["problems"], 2):
        ws2.append([p["lv"], p["row"] or "", p["who"], p["what"], p["fix"]])
        fill = red if p["lv"] == "✘" else (yellow if p["lv"] == "⚠" else None)
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = box
            ws2.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
            if fill:
                ws2.cell(i, j).fill = fill
    for j, w in enumerate([6, 7, 14, 50, 56], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))


def build_board_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "按阶段"
    head = ["阶段", "线索数", "占比", "平均跟进次数", "平均停滞天数", "其中已成交", "怎么推"]
    ws.append([f"跟进看板·按阶段（基准日 {meta['today']}）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append(head)
    for j in range(1, len(head) + 1):
        c = ws.cell(2, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    tn = max(res["total"]["n"], 1)
    for st in res["stages"]:
        ws.append([st["name"], st["n"], float(Decimal(st["n"]) / Decimal(tn)),
                   float(st["avg_fu"]),
                   float(st["avg_stall"]) if st["avg_stall"] is not None else "—",
                   st["won"], STAGE_NOTE.get(st["name"], "")])
    last = ws.max_row
    for r in range(3, last + 1):
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = box
            ws.cell(r, j).alignment = Alignment(vertical="top", wrap_text=(j == 7))
        ws.cell(r, 3).number_format = "0.00%"
        ws.cell(r, 4).number_format = "0.00"
        ws.cell(r, 5).number_format = "0.0"
    ws.append(["合计", res["total"]["n"], 1.0, float(res["total"]["avg"]), "",
               res["total"]["won"], ""])
    for j in range(1, len(head) + 1):
        ws.cell(last + 1, j).font = Font(bold=True)
        ws.cell(last + 1, j).fill = green
        ws.cell(last + 1, j).border = box
    ws.cell(last + 1, 3).number_format = "0.00%"
    for j, w in enumerate([10, 9, 9, 13, 14, 11, 44], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("按负责人")
    head2 = ["负责人", "跟进笔数", "跟过的线索", "已联系", "已报价", "已成交", "平均停滞天数",
             "最长停滞天数"]
    ws2.append([f"跟进看板·按负责人（基准日 {meta['today']}，已成交和已流失不算停滞）"])
    ws2["A1"].font = Font(bold=True, size=12)
    ws2.append(head2)
    for j in range(1, len(head2) + 1):
        c = ws2.cell(2, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    for o in res["owners"]:
        ws2.append([o["name"], o["n"], o["leads"], o["contact"], o["quote"], o["won"],
                    float(o["avg_stall"]) if o["avg_stall"] is not None else "—",
                    o["max_stall"] if o["max_stall"] is not None else "—"])
    last2 = ws2.max_row
    for r in range(3, last2 + 1):
        for j in range(1, len(head2) + 1):
            ws2.cell(r, j).border = box
        ws2.cell(r, 7).number_format = "0.0"
        ws2.cell(r, 8).number_format = "0"
    ws2.append(["合计", res["total"]["fu"],
                sum(o["leads"] for o in res["owners"]),
                sum(o["contact"] for o in res["owners"]),
                sum(o["quote"] for o in res["owners"]),
                sum(o["won"] for o in res["owners"]), "", ""])
    for j in range(1, len(head2) + 1):
        ws2.cell(last2 + 1, j).font = Font(bold=True)
        ws2.cell(last2 + 1, j).fill = green
        ws2.cell(last2 + 1, j).border = box
    for j, w in enumerate([14, 11, 12, 9, 9, 9, 14, 14], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("停滞明细")
    head3 = ["线索号", "姓名", "公司", "阶段", "来源展会", "最后跟进日", "停滞天数", "下一步"]
    ws3.append([f"超过 {meta['stale']} 天没跟进的线索（已成交、已流失的除外），从久到近"])
    ws3["A1"].font = Font(bold=True, size=12)
    ws3.append(head3)
    for j in range(1, len(head3) + 1):
        c = ws3.cell(2, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    for r in res["stale"]:
        ws3.append([r["lid"], r["name"], r["company"], r["stage"], r["expo"],
                    fmt_d(r["last_d"]), r["stall"], r["next"]])
        rr = ws3.max_row
        for j in range(1, len(head3) + 1):
            ws3.cell(rr, j).border = box
        ws3.cell(rr, 7).fill = yellow
    if not res["stale"]:
        ws3.append(["（没有超过阈值没跟进的线索）"])
    for j, w in enumerate([11, 9, 26, 9, 18, 11, 9, 24], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))


def build_expo_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "按展会"
    head = ["来源展会", "线索数", "已联系数", "已报价数", "已成交数", "已流失数", "新线索数",
            "成交转化率", "平均跟进次数", "最早收集日"]
    ws.append([f"展会转化汇总（基准日 {meta['today']}）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append(["已联系/已报价按「最高阶段」累计：走到过已报价的，也算已联系。"
               "成交转化率 = 已成交 ÷ 线索数。"])
    ws.append(head)
    for j in range(1, len(head) + 1):
        c = ws.cell(3, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = center
        c.border = box
    expos = sorted(res["expos"], key=lambda e: (-e["n"], e["name"]))
    for e in expos:
        ws.append([e["name"], e["n"], e["contact"], e["quote"], e["won"], e["lost"],
                   e["new"], float(e["conv"]), float(e["avg"]), fmt_d(e["first"])])
    t = res["total"]
    ws.append(["合计", t["n"], t["contact"], t["quote"], t["won"], t["lost"], t["new"],
               float(t["conv"]), float(t["avg"]), ""])
    last = ws.max_row
    for r in range(4, last + 1):
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = box
        ws.cell(r, 8).number_format = "0.00%"
        ws.cell(r, 9).number_format = "0.00"
    for j in range(1, len(head) + 1):
        ws.cell(last, j).font = Font(bold=True)
        ws.cell(last, j).fill = green
    for j, w in enumerate([24, 9, 11, 11, 11, 11, 11, 12, 13, 13], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("说明")
    lines = [
        ("线索数", f"{t['n']} 条，其中 {t['fu']} 条跟进记录"),
        ("已成交", f"{t['won']} 条，成交转化率 {pct(t['conv'])}"),
        ("已联系", f"{t['contact']} 条（含已报价、已成交）"),
        ("已报价", f"{t['quote']} 条（含已成交）"),
        ("新线索", f"{t['new']} 条（最近一次还是新线索，或根本没跟进）"),
        ("跟丢的跟进记录", f"{t['orphan']} 条指向名单里没有的线索号"),
        ("阶段口径", "阶段 = 该线索最近一次跟进的结果；没有跟进记录的算「新线索」。"
                     "最近一次结果没填的，阶段记「未填写」，要补。"),
        ("最高阶段口径", "最高阶段 = 这条线索历史上走到过的最好阶段（未接通 < 已联系 < 已报价 < 已成交）。"
                         "谈过价后来又没接通的，不算白跟，转化率按最高阶段算。"),
        ("转化率", "已成交 ÷ 线索数。一个展会 5 条线索成交 1 条是 20%，"
                   "样本小的时候差一条就差好几个点，别拿两个展会硬比。"),
        ("停滞天数", "今天 − 最后跟进日；没跟进过的按收集日期算。已成交、已流失的不算停滞。"),
        ("距收集日", "今天 − 收集日期，看这条线索放了多久。"),
        ("声明", DISCLAIM),
    ]
    ws2.append(["项目", "内容"])
    for j in range(1, 3):
        c = ws2.cell(1, j)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.border = box
    for k, v in lines:
        ws2.append([k, v])
        r = ws2.max_row
        ws2.cell(r, 1).font = Font(bold=True)
        ws2.cell(r, 2).alignment = Alignment(vertical="top", wrap_text=True)
        ws2.cell(r, 1).border = box
        ws2.cell(r, 2).border = box
    ws2.column_dimensions["A"].width = 18
    ws2.column_dimensions["B"].width = 82

    wb.save(str(out))


def build_summary(res, meta):
    t = res["total"]
    print(f"\n一、总体")
    print(f"  线索 {t['n']} 条，跟进 {t['fu']} 条（另有 {t['orphan']} 条指向不存在的线索号）")
    dist = "、".join(f"{s['name']} {s['n']}" for s in res["stages"])
    print(f"  阶段（最近一次跟进）：{dist}")
    print(f"  漏斗（累计）：联系过 {t['contact']}、报过价 {t['quote']}、成交 {t['won']}，"
          f"成交转化率 {pct(t['conv'])}　平均跟进 {t['avg']:.2f} 次/条")

    print("\n二、按阶段")
    print_table(["阶段", "线索", "占比", "平均跟进", "平均停滞", "怎么推"],
                [[s["name"], s["n"], pct(Decimal(s["n"]) / Decimal(max(t["n"], 1))),
                  f"{s['avg_fu']:.2f}",
                  "—" if s["avg_stall"] is None else f"{s['avg_stall']:.0f} 天",
                  STAGE_NOTE.get(s["name"], "")[:22]] for s in res["stages"]])

    print("\n三、按展会")
    print_table(["展会", "线索", "已联系", "已报价", "已成交", "转化率", "平均跟进"],
                [[e["name"][:14], e["n"], e["contact"], e["quote"], e["won"], pct(e["conv"]),
                  f"{e['avg']:.2f}"] for e in sorted(res["expos"], key=lambda x: -x["n"])]
                + [["合计", t["n"], t["contact"], t["quote"], t["won"], pct(t["conv"]),
                    f"{t['avg']:.2f}"]])

    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    print(f"\n四、数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条")
    for p in res["problems"][:8]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where}　{p['what']}")
    if len(res["problems"]) > 8:
        print(f"  （还有 {len(res['problems']) - 8} 条，见「异常清单」）")
    if not res["problems"]:
        print("  没发现问题。")

    if res["stale"]:
        print(f"\n五、超过 {meta['stale']} 天没跟进的 {len(res['stale'])} 条（从久到近）")
        print_table(["线索号", "公司", "阶段", "最后跟进日", "停滞天数"],
                    [[r["lid"], r["company"][:14], r["stage"], fmt_d(r["last_d"]),
                      f"{r['stall']} 天"] for r in res["stale"][:8]])


# ---------- 命令 ----------

def cmd_report(a):
    today = parse_date(a.today) or date.today()
    stale = int(a.stale_days)
    lead_f, lead_sheet, lead_rows, lhrow, lcols = load_table(
        a.leads, a.leads_sheet, LEAD_ALIASES, LEAD_ORDER, "线索名单")
    fu_f, fu_sheet, fu_rows, fhrow, fcols = load_table(
        a.followups, a.followups_sheet, FU_ALIASES, FU_ORDER, "跟进记录")
    leads = parse_rows(lead_rows, lhrow, lcols, LEAD_ORDER)
    fus = parse_rows(fu_rows, fhrow, fcols, FU_ORDER)
    if not leads:
        raise hk.UserError(f"「{lead_sheet}」里只有表头，没有线索；先跑 sample 看看表该怎么填")
    if not fus:
        raise hk.UserError(f"「{fu_sheet}」里只有表头，没有跟进记录；先跑 sample 看看表该怎么填")
    res = analyze(leads, fus, today, stale)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    f1 = hk.new_path(out_dir / "线索明细.xlsx")
    f2 = hk.new_path(out_dir / "跟进看板.xlsx")
    f3 = hk.new_path(out_dir / "展会转化汇总.xlsx")
    meta = {"today": today.isoformat(), "stale": stale}
    build_detail_xlsx(f1, res, meta)
    build_board_xlsx(f2, res, meta)
    build_expo_xlsx(f3, res, meta)

    print(f"读表：{lead_f.name}（工作表「{lead_sheet}」）线索 {len(leads)} 条；"
          f"{fu_f.name}（工作表「{fu_sheet}」）跟进 {len(fus)} 条")
    print("线索认出列：" + "、".join(LEAD_NAME[r] for r in LEAD_ORDER if r in lcols))
    print("跟进认出列：" + "、".join(FU_NAME[r] for r in FU_ORDER if r in fcols))
    build_summary(res, meta)
    print("\n已生成：")
    print(f"  {f1}　2 张表：线索明细（阶段、最高阶段、跟进次数、停滞天数）、异常清单")
    print(f"  {f2}　3 张表：按阶段、按负责人、停滞明细（超 {stale} 天没跟进）")
    print(f"  {f3}　2 张表：按展会（线索量、转化率、平均跟进）、说明（口径）")
    print("\n阶段按最近一次跟进结果定；成交转化率按「最高阶段」算。"
          "改过表之后重新跑一次，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    """内置小例子自检：阶段、跟进次数、停滞天数、转化率、各类异常算得对不对"""
    print("内置例子自检（展会线索跟进）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    today = date(2026, 12, 6)

    def L(row, lid, company, phone="13800000000", email="", expo="华南电子展",
          d="2026-11-01", name="张三"):
        return {"row": row, "lid": lid, "name": name, "company": company, "title": "",
                "phone": phone, "email": email, "expo": expo, "booth": "", "note": "",
                "date": date.fromisoformat(d), "raw_date": d}

    def F(row, lid, d, result, owner="张敏", way="电话", nxt=""):
        return {"row": row, "lid": lid, "date": date.fromisoformat(d), "raw_date": d,
                "way": way, "result": result, "next": nxt, "owner": owner}

    print("\n例子 1：阶段取最近一次跟进，跟进次数、首次/最后跟进日、停滞天数")
    r = analyze([L(2, "L001", "宏创电子", d="2026-11-01")],
                [F(2, "L001", "2026-11-03", "已联系"),
                 F(3, "L001", "2026-11-20", "已报价"),
                 F(4, "L001", "2026-11-30", "已联系")], today, 30)
    x = r["rows"][0]
    ok(x["stage"] == "已联系", "三次跟进：已联系 → 已报价 → 已联系，阶段取最近一次「已联系」")
    ok(x["best"] == "已报价", "最高阶段是「已报价」（走到过的最好阶段）")
    ok(x["n"] == 3, f"跟进次数 {x['n']}（应 3）")
    ok(x["first_d"] == date(2026, 11, 3) and x["last_d"] == date(2026, 11, 30),
       "首次 11-03、最后 11-30")
    ok(x["stall"] == 6, f"停滞天数 = 12-06 − 11-30 = {x['stall']}（应 6）")
    ok(x["age"] == 35, f"距收集日 = 12-06 − 11-01 = {x['age']}（应 35）")

    print("\n例子 2：没有跟进记录算新线索，跟进晚于收集日、超 30 天没跟进")
    r2 = analyze([L(2, "L001", "宏创电子", d="2026-11-01"),
                  L(3, "L002", "立德五金", d="2026-09-01")],
                 [F(2, "L002", "2026-09-05", "已联系")], today, 30)
    d = {x["lid"]: x for x in r2["rows"]}
    ok(d["L001"]["stage"] == "新线索" and d["L001"]["n"] == 0,
       "L001 没有跟进 → 新线索，跟进 0 次")
    ok(d["L001"]["stall"] == 35, f"没跟进过的新线索，停滞从收集日算：{d['L001']['stall']} 天")
    ok(any("超 30 天没跟进" in "；".join(x["flags"]) for x in r2["rows"] if x["lid"] == "L002"),
       "L002 最后跟进 09-05，停滞 92 天 → 标超期")
    ok(not d["L001"]["flags"] or "还没跟进" in d["L001"]["flags"], "新线索标「还没跟进」")

    print("\n例子 3：按展会汇总，已成交 ÷ 线索数")
    leads = [L(2, "L001", "A 公司", expo="华南展", d="2026-10-01"),
             L(3, "L002", "B 公司", expo="华南展", d="2026-10-01"),
             L(4, "L003", "C 公司", expo="华南展", d="2026-10-01"),
             L(5, "L004", "D 公司", expo="华南展", d="2026-10-01"),
             L(6, "L005", "E 公司", expo="上海展", d="2026-11-01")]
    fus = [F(2, "L001", "2026-10-05", "已联系"), F(3, "L001", "2026-10-20", "已成交"),
           F(4, "L002", "2026-10-06", "已报价"), F(5, "L003", "2026-10-07", "已流失"),
           F(6, "L004", "2026-10-08", "未接通"), F(7, "L005", "2026-11-03", "已联系")]
    r3 = analyze(leads, fus, today, 30)
    e = {x["name"]: x for x in r3["expos"]}
    ok(e["华南展"]["n"] == 4 and e["华南展"]["won"] == 1,
       "华南展 4 条线索、1 条成交")
    ok(e["华南展"]["contact"] == 2, "已联系 2 条（L001 成交、L002 报价；L003 流失后只剩已联系）")
    ok(e["华南展"]["quote"] == 2, "已报价 2 条（含已成交）")
    ok(pct(e["华南展"]["conv"]) == "25.00%", f"转化率 1/4 = {pct(e['华南展']['conv'])}")
    ok(e["华南展"]["lost"] == 1, "已流失 1 条")
    ok(pct(r3["total"]["conv"]) == "20.00%", f"总转化率 1/5 = {pct(r3['total']['conv'])}")
    ok(r3["total"]["avg"] == Decimal("1.20"), f"平均跟进 6/5 = {r3['total']['avg']}（应 1.20）")

    print("\n例子 4：阶段为空、跟进指向不存在的线索号、无联系方式、重复线索")
    r4 = analyze([L(2, "L001", "宏创电子", phone="13800000001"),
                  L(3, "L002", "宏创电子", phone="13800000001", d="2026-11-02"),
                  L(4, "L003", "", phone="", email="", d="2026-11-02")],
                 [F(2, "L001", "2026-11-03", ""), F(3, "L999", "2026-11-04", "已联系")],
                 today, 30)
    bad = " ".join(p["what"] for p in r4["problems"] if p["lv"] == "✘")
    warn = " ".join(p["what"] for p in r4["problems"] if p["lv"] == "⚠")
    ok("结果没填或认不出" in bad, "跟进结果为空 → 报 ✘ 阶段为空")
    ok("在名单里找不到" in bad, "跟进指向 L999 → 报 ✘")
    ok("既没电话也没邮箱" in bad, "L003 无电话无邮箱 → 报 ✘")
    ok("公司、电话都一样" in warn, "L001 和 L002 公司+电话重复 → 报 ⚠")
    ok(r4["rows"][0]["stage"] == "未填写", "最近一次结果为空，阶段记「未填写」")

    print("\n例子 5：阶段认得出常见写法")
    cases = {"已成交": "已成交", "成交": "已成交", "已报价": "已报价", "报价了": "已报价",
             "未接通": "未接通", "无人接听": "未接通", "已联系": "已联系",
             "加了微信": "已联系", "已流失": "已流失", "客户不需要了": "已流失",
             "": "", "随便写写": ""}
    bad5 = [k for k, v in cases.items() if stage_of(k) != v]
    ok(not bad5, f"12 种写法都认（认错的：{bad5 or '无'}）")

    print("\n例子 6：按负责人汇总")
    r6 = analyze([L(2, "L001", "A 公司"), L(3, "L002", "B 公司")],
                 [F(2, "L001", "2026-11-03", "已联系", "张敏"),
                  F(3, "L001", "2026-11-10", "已报价", "张敏"),
                  F(4, "L002", "2026-11-05", "已成交", "王磊")], today, 30)
    o = {x["name"]: x for x in r6["owners"]}
    ok(o["张敏"]["n"] == 2 and o["张敏"]["leads"] == 1, "张敏：2 笔跟进、跟过 1 条线索")
    ok(o["王磊"]["won"] == 1, "王磊：1 条已成交")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：阶段取最近一次、最高阶段、跟进次数、停滞天数、按展会转化率、"
          "阶段为空、孤立跟进、无联系方式、重复线索、负责人汇总都对。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = parse_date(a.today) or date.today()

    def d(n):
        return today + timedelta(days=int(n))

    out_dir = Path(a.out).expanduser() if a.out else Path.cwd()
    lpath = hk.new_path(out_dir / "展会线索.xlsx")
    fpath = hk.new_path(out_dir / "跟进记录.xlsx")
    head_fill = PatternFill("solid", fgColor="DCE6F1")

    leads = [
        ("L001", "陈志强", "深圳市宏创电子有限公司", "采购经理", "13800001001",
         "chen@hongchuang.example", "华南电子展", "A12", -92, "问过电源类"),
        ("L002", "李敏", "东莞立德五金制品厂", "生产主管", "13800001002", "",
         "华南电子展", "A15", -92, ""),
        ("L003", "王海涛", "广州弘远智能科技", "研发总监", "13800001003",
         "wang@hongyuan.example", "华南电子展", "B03", -92, ""),
        ("L004", "张倩", "佛山南海电器", "采购", "13800001004", "", "华南电子展", "B07", -91, ""),
        ("L005", "刘洋", "中山明辉照明", "总经理", "13800001005", "", "华南电子展", "B09", -91,
         "老客户介绍"),
        ("L006", "陈静", "珠海优能电源", "外贸经理", "13800001006", "chen@youpower.example",
         "深圳工业自动化展", "C02", -52, ""),
        ("L007", "赵国庆", "惠州精工模具", "设备主管", "13800001007", "", "深圳工业自动化展",
         "C05", -52, "要看样机"),
        ("L008", "周婷", "深圳赛格数码", "采购助理", "13800001008", "", "深圳工业自动化展",
         "C08", -51, ""),
        ("L009", "吴刚", "广州弘远电子科技有限公司", "销售", "13900001111", "",
         "深圳工业自动化展", "D01", -50, "名片是销售代收的"),
        ("L010", "吴刚", "广州弘远电子科技有限公司", "销售", "13900001111", "",
         "深圳工业自动化展", "D01", -50, "和 L009 重复收了两次"),
        ("L011", "郑丽", "上海申通机械", "采购经理", "13800001011", "zheng@shentong.example",
         "上海国际工业博览会", "E03", -22, ""),
        ("L012", "孙浩", "苏州新元自动化", "工程师", "", "", "上海国际工业博览会", "E05", -21,
         "名片只留了公司，没电话"),
        ("L013", "马超", "无锡恒信电气", "技术总监", "13800001013", "",
         "上海国际工业博览会", "E07", -21, ""),
        ("L014", "胡雪", "杭州瑞博仪器", "市场经理", "13800001014", "hu@ruibo.example",
         "上海国际工业博览会", "E09", -20, "现场看得很细"),
        ("L015", "林峰", "宁波海天注塑", "采购", "13800001015", "", "上海国际工业博览会",
         "E11", -20, ""),
        ("L016", "何静", "南京华瑞医疗", "采购主管", "13800001016", "", "华南电子展", "A18",
         -90, "还没联系"),
    ]
    fus = [
        ("L001", -85, "电话", "已联系", "寄产品册", "张敏"),
        ("L001", -70, "微信", "已报价", "等客户比价", "张敏"),
        ("L001", -30, "见面", "已成交", "走合同", "张敏"),
        ("L002", -88, "电话", "已联系", "再约技术对接", "张敏"),
        ("L002", -60, "微信", "已报价", "等反馈", "张敏"),
        ("L003", -89, "电话", "已联系", "发方案", "张敏"),
        ("L003", -75, "邮件", "已流失", "预算砍了", "张敏"),
        ("L004", -86, "电话", "已联系", "约下周上门", "张敏"),
        ("L004", -10, "微信", "", "补结果", "张敏"),
        ("L005", -87, "电话", "已联系", "报价前先看现场", "张敏"),
        ("L005", -55, "电话", "已联系", "再约时间", "张敏"),
        ("L006", -48, "电话", "已联系", "要样品", "王磊"),
        ("L006", -20, "微信", "已报价", "等采购审批", "王磊"),
        ("L007", -50, "电话", "已联系", "约看样机", "王磊"),
        ("L007", -35, "见面", "已报价", "报了含税价", "王磊"),
        ("L007", -12, "见面", "已成交", "等合同盖章", "王磊"),
        ("L008", -49, "电话", "未接通", "明天再打", "王磊"),
        ("L008", -40, "电话", "未接通", "换下午打", "王磊"),
        ("L008", -15, "电话", "未接通", "加微信试试", "王磊"),
        ("L009", -47, "电话", "已联系", "发资料", "王磊"),
        ("L011", -20, "电话", "已联系", "发规格书", "刘畅"),
        ("L011", -8, "微信", "已报价", "等回签", "刘畅"),
        ("L013", -18, "见面", "已联系", "等需求清单", "刘畅"),
        ("L014", -20, "电话", "已联系", "约到展位细谈", "刘畅"),
        ("L014", -14, "见面", "已报价", "按批量报价", "刘畅"),
        ("L014", -5, "见面", "已成交", "下小批量试单", "刘畅"),
        ("L999", -30, "电话", "已联系", "线索号写错了", "王磊"),
    ]

    wb = Workbook()
    ws = wb.active
    ws.title = "线索"
    ws["A1"] = "展会线索（示例，数字是编的；覆盖各阶段和常见问题）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = "一行一条线索。L009/L010 是同一个人录了两次；L012 没电话没邮箱；L016 还没跟进。"
    ws.merge_cells("A2:J2")
    lhead = ["线索号", "姓名", "公司", "职位", "电话", "邮箱", "来源展会", "展位", "收集日期", "备注"]
    for j, h in enumerate(lhead, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, (lid, name, comp, title, phone, email, expo, booth, off, note) in enumerate(leads, 4):
        for j, v in enumerate([lid, name, comp, title, phone, email, expo, booth, d(off), note], 1):
            c = ws.cell(i, j, v)
            if j == 9:
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([9, 9, 28, 11, 14, 24, 20, 7, 12, 26], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    wb2 = Workbook()
    ws2 = wb2.active
    ws2.title = "跟进记录"
    ws2["A1"] = "跟进记录（示例；一条线索可以有多条，阶段取最近一次的结果）"
    ws2["A1"].font = Font(bold=True, size=12)
    ws2["A2"] = "结果只能写：未接通 / 已联系 / 已报价 / 已成交 / 已流失。L999 这条故意写错线索号。"
    ws2.merge_cells("A2:F2")
    fhead = ["线索号", "跟进日期", "方式", "结果", "下一步", "负责人"]
    for j, h in enumerate(fhead, 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, (lid, off, way, result, nxt, owner) in enumerate(fus, 4):
        for j, v in enumerate([lid, d(off), way, result, nxt, owner], 1):
            c = ws2.cell(i, j, v)
            if j == 2:
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([9, 12, 9, 11, 20, 9], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(lpath))
    wb2.save(str(fpath))
    print(f"已存：{lpath}（16 条线索，3 个展会）")
    print(f"已存：{fpath}（27 条跟进，含 1 条线索号写错的）")
    print("覆盖到的阶段：已成交 3、已报价 3、已联系 3、未接通 1、已流失 1、新线索 4，"
          "另有 1 条最新跟进没填结果（阶段「未填写」）。")
    print("问题样例：L009/L010 重复（公司+电话一样）、L012 无电话无邮箱、L016 还没跟进、"
          "L999 是孤立的跟进记录、L004 最新跟进结果为空。")
    print("手算核对：16 条线索、26 条有效跟进（另 1 条孤立），成交 3 条，总转化率 18.75%；"
          "华南展 1/6 = 16.67%，深圳 1/5 = 20%，上海 1/5 = 20%。")
    print("\n接着跑：report 展会线索.xlsx 跟进记录.xlsx")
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
    print("只用 openpyxl 和标准库（decimal 算比例），不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="el.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("report", help="出线索明细、跟进看板、展会转化汇总三个 Excel")
    c.add_argument("leads", help="展会线索表（xlsx/csv：线索号、姓名、公司、职位、电话、邮箱、来源展会、展位、收集日期）")
    c.add_argument("followups", help="跟进记录表（xlsx/csv：线索号、跟进日期、方式、结果、下一步、负责人）")
    c.add_argument("--leads-sheet", help="线索在 Excel 的第几张表")
    c.add_argument("--followups-sheet", help="跟进记录在 Excel 的第几张表")
    c.add_argument("--stale-days", type=int, default=STALE_DAYS,
                   help="超过多少天没跟进算停滞，默认 30")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算停滞天数（默认今天）")

    c = s.add_parser("check", help="内置小例子自检：阶段、跟进次数、停滞、转化率、各类异常")
    c.add_argument("--today", help="自检用的基准日（默认 2026-12-06，固定值方便核对）")

    c = s.add_parser("sample", help="造示例：展会线索 + 跟进记录（含重复线索、无联系方式、孤立跟进）")
    c.add_argument("--out", help="存到哪个目录")
    c.add_argument("--today", help="示例日期按哪天往前排（默认今天）")
    return hk.run(p, {"report": cmd_report, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
