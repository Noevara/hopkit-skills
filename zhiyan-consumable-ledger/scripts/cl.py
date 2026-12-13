"""耗材领用台账：读耗材台账（编码、名称、规格、单位、单价、期初、安全库存）和出入库/领用记录
（日期、耗材、数量、方向、领用部门、领用人、用途），按日期排序后逐笔算结存，按部门和个人汇总
领用金额，算近 N 个月的月均耗用、日均耗用和可用天数，低于安全库存或按当前速度不足 N 天时给
补货建议；出耗材领用台账 Excel、部门明细和补货清单。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import math
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("耗材台账只按表里的期初、出入库记录和单价算：数量以仓库和领用登记为准，单价以最新采购价为准；"
            "补货建议是按历史耗用推的，真下采购单还要看供应商交期和最小起订量。")

DEF_MONTHS = 3      # 月均耗用按近 3 个月算
DEF_MIN_DAYS = 15   # 按当前速度不足 15 天就提醒补货
DAYS_PER_MONTH = 30

# ---------- 表头 ----------

CAT_ALIASES = {
    "code": ("编码", "耗材编码", "物料编码", "物品编码", "存货编码", "料号", "编号", "代码"),
    "name": ("名称", "耗材名称", "物品名称", "物料名称", "用品名称", "品名", "耗材", "物品"),
    "spec": ("规格", "规格型号", "型号", "规格/型号", "规格及型号"),
    "unit": ("单位", "计量单位", "基本单位"),
    "price": ("单价", "参考单价", "采购单价", "含税单价", "价格", "均价"),
    "init": ("期初", "期初库存", "期初结存", "期初数量", "上期结存", "初始库存", "期初余额"),
    "safety": ("安全库存", "最低库存", "警戒库存", "安全存量", "补货点", "最低存量", "库存下限"),
    "note": ("备注", "说明", "备注说明"),
}
CAT_ORDER = ["code", "name", "spec", "unit", "price", "init", "safety", "note"]

MOVE_ALIASES = {
    "date": ("日期", "领用日期", "出入库日期", "入库日期", "出库日期", "发生日期", "业务日期", "时间"),
    "code": ("编码", "耗材编码", "物料编码", "物品编码", "存货编码", "料号", "代码"),
    "item": ("耗材", "耗材名称", "物品", "物料", "名称", "品名", "物品名称", "物料名称", "用品"),
    "qty": ("数量", "领用数量", "入库数量", "出库数量", "本次数量", "变动数量"),
    "dir": ("方向", "类型", "出入库", "出入库类型", "业务类型", "变动类型", "收付", "增减"),
    "dept": ("领用部门", "部门", "使用部门", "申请部门", "领用单位", "领用科室"),
    "person": ("领用人", "领取人", "经办人", "使用人", "申请人", "领用者"),
    "use": ("用途", "事由", "使用用途", "领用事由", "用在哪"),
    "note": ("备注", "说明", "备注说明"),
}
MOVE_ORDER = ["date", "code", "item", "qty", "dir", "dept", "person", "use", "note"]

CAT_NAME = {"code": "编码", "name": "名称", "spec": "规格", "unit": "单位", "price": "单价",
            "init": "期初", "safety": "安全库存", "note": "备注"}
MOVE_NAME = {"date": "日期", "code": "编码", "item": "耗材", "qty": "数量", "dir": "方向",
             "dept": "领用部门", "person": "领用人", "use": "用途", "note": "备注"}

KIND_IN = ("入库", "采购入库", "进货", "收货", "验收入库", "入库单", "增加", "调增", "盘盈", "退库",
           "退回", "退料", "入")
KIND_OUT = ("领用", "出库", "发放", "消耗", "使用", "领取", "调出", "报废", "损耗", "盘亏", "借出",
            "退料出库", "出")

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


def cell_text(v):
    if v is None or isinstance(v, bool):
        return "" if v is None else str(v)
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.isoformat()
    return str(v).strip()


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


def score_cat(cols):
    return (len(cols) + (4 if "name" in cols else 0) + (3 if "init" in cols else 0)
            + (2 if "safety" in cols else 0) + (2 if "code" in cols else 0)
            + (1 if "price" in cols else 0))


def score_move(cols):
    return (len(cols) + (4 if "date" in cols else 0) + (4 if "qty" in cols else 0)
            + (3 if "dir" in cols else 0) + (2 if ("code" in cols or "item" in cols) else 0))


def find_header(rows, kind):
    aliases, order = (CAT_ALIASES, CAT_ORDER) if kind == "cat" else (MOVE_ALIASES, MOVE_ORDER)
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = score_cat(cols) if kind == "cat" else score_move(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def open_book(f, sheet=None):
    """一次读进所有工作表，台账和出入库记录可能就在同一个文件里"""
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        import csv
        import io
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
    s = s.replace("（", "(").replace("）", ")").replace("%", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    s = s.replace("元", "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?", s)
    if not m:
        return None
    x = float(m.group(1)) * {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


def fmt_d(d):
    return "" if d is None else d.isoformat()


def money(x):
    return "—" if x is None else f"{x:,.2f}".rstrip("0").rstrip(".")


def num(x):
    if x is None:
        return "—"
    return f"{x:,.2f}".rstrip("0").rstrip(".")


def days_txt(x):
    if x is None:
        return "—"
    return f"{x:.0f}" if abs(x - round(x)) < 0.05 else f"{x:.1f}"


def kind_of(s):
    t = norm(s)
    if not t:
        return ""
    if t in KIND_IN:
        return "in"
    if t in KIND_OUT:
        return "out"
    for k in ("入库", "进货", "收货", "增加", "调增", "盘盈", "退库", "退回", "退料"):
        if k in t:
            return "in"
    for k in ("领用", "出库", "发放", "消耗", "使用", "领取", "报废", "损耗", "盘亏", "借出", "调出"):
        if k in t:
            return "out"
    if t in ("+", "收", "入", "增"):
        return "in"
    if t in ("-", "支", "出", "付", "减"):
        return "out"
    return ""


# ---------- 解析 ----------

def parse_catalog(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        code = cell_text(g("code"))
        name = cell_text(g("name"))
        if not code and not name:
            continue
        out.append({
            "row": i + 1, "code": code, "name": name,
            "spec": cell_text(g("spec")), "unit": cell_text(g("unit")),
            "price": to_num(g("price")), "init": to_num(g("init")),
            "safety": to_num(g("safety")), "note": cell_text(g("note")),
        })
    return out


def parse_moves(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        vals = [cell_text(g(r)) for r in MOVE_ORDER]
        if not any(vals):
            continue
        out.append({
            "row": i + 1, "idx": len(out),
            "date": parse_date(g("date")), "date_raw": g("date"),
            "code": cell_text(g("code")), "item": cell_text(g("item")),
            "qty": to_num(g("qty")), "qty_raw": g("qty"),
            "dir": cell_text(g("dir")), "dept": cell_text(g("dept")),
            "person": cell_text(g("person")), "use": cell_text(g("use")),
            "note": cell_text(g("note")),
        })
    return out


# ---------- 计算 ----------

def analyze(items, moves, today, months=DEF_MONTHS, min_days=DEF_MIN_DAYS):
    issues = []

    def add(lv, typ, where, desc, fix):
        issues.append({"lv": lv, "type": typ, "where": where, "desc": desc, "fix": fix})

    its = [dict(x) for x in items]
    mvs = [dict(x) for x in moves]
    for it in its:
        it.setdefault("price", None)
        it.setdefault("init", None)
        it.setdefault("safety", None)
    start = today - timedelta(days=months * DAYS_PER_MONTH)

    by_code, by_name = {}, {}
    for it in its:
        kc = norm(it.get("code"))
        if kc:
            if kc in by_code:
                add("⚠", "编号重复", f"第 {it['row']} 行",
                    f"编码「{it['code']}」在第 {by_code[kc]['row']} 行已经出现过，这一行不参与匹配",
                    "两张台账合并时最容易撞号：改成不同的编码，或者把两行合成一行")
            else:
                by_code[kc] = it
        kn = norm(it.get("name"))
        if kn and kn not in by_name:
            by_name[kn] = it

    def find_item(*raws):
        for raw in raws:
            k = norm(raw)
            if not k:
                continue
            if k in by_code:
                return by_code[k]
            if k in by_name:
                return by_name[k]
        return None

    for mv in mvs:
        hard, soft = [], []
        it = find_item(mv.get("code"), mv.get("item"))
        mv["item_obj"] = it
        mv["kind"] = kind_of(mv.get("dir"))
        raw_name = mv.get("code") or mv.get("item") or ""
        if it is None:
            hard.append("耗材对不上")
            add("✘", "耗材对不上", f"第 {mv['row']} 行",
                f"记录里的「{raw_name}」在耗材台账里找不到，这一笔没算进结存",
                "核对编码或名称；台账里先补这一行（编码、名称、单位、单价、期初、安全库存）")
        if mv.get("date") is None:
            hard.append("日期认不出")
            add("✘", "日期认不出", f"第 {mv['row']} 行",
                f"日期「{cell_text(mv.get('date_raw'))}」认不出，这一笔没算进结存",
                "写成 2026-12-05、2026/12/5、2026年12月5日 都行；只写 12月5日 认不出，要带年份")
        q = mv.get("qty")
        if q is None:
            hard.append("数量不是数字")
            add("✘", "数量不是数字", f"第 {mv['row']} 行",
                f"数量「{cell_text(mv.get('qty_raw'))}」不是数字，这一笔没算进结存",
                "只写数字，单位写到台账的「单位」列，不要写成 10 包")
        elif q < 0:
            hard.append("领用数为负")
            add("✘", "领用数为负", f"第 {mv['row']} 行",
                f"数量是负数（{num(q)}），这一笔没算进结存",
                "领用和入库都写正数，方向靠「入库 / 领用」区分；确实要冲销就写一条方向相反的正数")
        elif q == 0:
            soft.append("数量为 0")
            add("⚠", "数量为 0", f"第 {mv['row']} 行", "数量是 0，算了也不影响结存",
                "确认是不是漏填；没有发生就删掉这一行")
        if not mv["kind"]:
            hard.append("方向认不出")
            add("✘", "方向认不出", f"第 {mv['row']} 行",
                f"方向「{mv.get('dir') or '空'}」认不出，这一笔没算进结存",
                "方向写 入库 / 领用；出库、发放、消耗当领用，采购入库、退库当入库")
        if mv.get("date") and mv["date"] > today:
            soft.append("日期晚于基准日")
            add("⚠", "日期晚于基准日", f"第 {mv['row']} 行",
                f"日期 {fmt_d(mv['date'])} 晚于基准日 {today.isoformat()}，仍按这一笔记账",
                "核对是不是写错了年份；还没发生的出入库先别记")
        if it is not None and q is not None and q > 0 and it.get("price") is not None:
            mv["amount"] = q * it["price"]
        else:
            mv["amount"] = None
        mv["why"] = hard + soft
        mv["ok"] = not hard

    # 记录顺序：只提示，不报错；算的时候按日期重排
    last, disorder_rows = None, []
    for mv in mvs:
        if mv.get("date") is None:
            continue
        if last is not None and mv["date"] < last:
            disorder_rows.append(mv["row"])
        last = mv["date"] if last is None else max(last, mv["date"])
    if disorder_rows:
        add("⚠", "记录未按时间排序", f"共 {len(disorder_rows)} 行",
            "表里的记录顺序和日期对不上（比如领用写在入库前面）",
            "不用改表：算的时候已经按日期重排、逐笔算结存；想要表好看可以按日期排一下")

    for it in its:
        if it.get("init") is None:
            it["init"] = 0.0
            add("⚠", "没填期初", f"第 {it['row']} 行（{it.get('name') or it.get('code')}）",
                "期初空着，按 0 算，结存会偏小", "补上期初库存；新上的耗材就写 0")
        if it.get("safety") is None:
            add("⚠", "没填安全库存", f"第 {it['row']} 行（{it.get('name') or it.get('code')}）",
                "没有安全库存就只按可用天数判断要不要补货",
                "按采购提前期和用量估一个：安全库存 ≈ 日均耗用 × 补货在路上的天数")
        if it.get("price") is None:
            add("⚠", "没填单价", f"第 {it['row']} 行（{it.get('name') or it.get('code')}）",
                "没有单价，这一项的领用金额和库存金额算不出来",
                "补上最新采购单价（含税），金额按它算")

    for it in its:
        ms = sorted([m for m in mvs if m.get("item_obj") is it and m["ok"]],
                    key=lambda m: (m["date"], m["idx"]))
        bal = it["init"]
        iq = oq = win = 0.0
        first_neg = None
        for m in ms:
            if m["kind"] == "in":
                iq += m["qty"]
                bal += m["qty"]
            else:
                oq += m["qty"]
                bal -= m["qty"]
                if m["date"] and start <= m["date"] <= today:
                    win += m["qty"]
            m["bal"] = bal
            if bal < 0 and first_neg is None:
                first_neg = (m["row"], m["date"], bal)
        it["in_qty"], it["out_qty"], it["bal"] = iq, oq, bal
        it["win_out"] = win
        it["per_month"] = win / months if months else 0.0
        it["per_day"] = it["per_month"] / DAYS_PER_MONTH
        it["days_left"] = (bal / it["per_day"]) if it["per_day"] > 0 and bal > 0 else None
        it["amount"] = (bal * it["price"]) if it.get("price") is not None else None

        safety = it.get("safety")
        if bal < 0:
            judge = "结存为负"
        elif bal == 0:
            judge = "已用完"
        elif safety is not None and bal < safety:
            judge = "需补货"
        elif it["days_left"] is not None and it["days_left"] < min_days:
            judge = "需补货"
        else:
            judge = "正常"
        it["judge"] = judge

        need_days = math.ceil(it["per_day"] * min_days - 1e-9) if it["per_day"] > 0 else 0
        targets = [x for x in (safety, need_days) if x is not None]
        target = max(targets) if targets else 0
        it["suggest"] = max(0, math.ceil(target - bal - 1e-9))
        if first_neg is not None:
            add("✘", "结存为负", f"第 {first_neg[0]} 行（{it.get('name') or it.get('code')}）",
                f"{fmt_d(first_neg[1])} 这一笔之后结存 {num(first_neg[2])}，前面已经领超了",
                "先查是不是领用多记了、期初少记了或入库漏记了；按日期重排后先领后入也会出现负数，"
                "把入库日期改对或者补一笔期初，改完再跑")
        if it["judge"] == "需补货" and safety is not None and bal >= safety:
            add("⚠", "只够用几天", f"第 {it['row']} 行（{it.get('name') or it.get('code')}）",
                f"结存 {num(bal)} 还高于安全库存，但按现在速度只够 {days_txt(it['days_left'])} 天"
                f"（不足 {min_days} 天）",
                "提前下单，别等跌破安全库存再补")

    depts, persons = {}, {}
    no_dept, no_person = 0, 0
    for m in mvs:
        if not m["ok"] or m["kind"] != "out" or m.get("item_obj") is None:
            continue
        it = m["item_obj"]
        dept = m.get("dept") or "（没写部门）"
        if not m.get("dept"):
            no_dept += 1
        person = m.get("person") or ""
        if not person:
            no_person += 1
        amt = m["amount"]
        d = depts.setdefault(dept, {"n": 0, "amt": 0.0, "has": False, "names": set(), "last": None})
        d["n"] += 1
        nm = it.get("name") or it.get("code")
        d["names"].add(nm)
        if amt is not None:
            d["amt"] += amt
            d["has"] = True
        if m["date"] and (d["last"] is None or m["date"] > d["last"]):
            d["last"] = m["date"]
        key = (person or "（没写领用人）", dept)
        p = persons.setdefault(key, {"n": 0, "amt": 0.0, "has": False, "last": None})
        p["n"] += 1
        if amt is not None:
            p["amt"] += amt
            p["has"] = True
        if m["date"] and (p["last"] is None or m["date"] > p["last"]):
            p["last"] = m["date"]
        d.setdefault("items", {})
        if amt is not None:
            d["items"][nm] = d["items"].get(nm, 0.0) + amt
    if no_dept:
        add("⚠", "领用没填部门", f"共 {no_dept} 笔",
            "这些领用归到「（没写部门）」，部门金额会缺一块", "补上领用部门，按部门的表才完整")
    if no_person:
        add("⚠", "领用没填领用人", f"共 {no_person} 笔",
            "这些领用归到「（没写领用人）」，按人的表会有个汇总项", "补上领用人")

    total_out_amt = sum(d["amt"] for d in depts.values() if d["has"])
    for d in depts.values():
        d["share"] = (d["amt"] / total_out_amt) if total_out_amt else None
        d["top"] = max(d["items"].items(), key=lambda x: x[1])[0] if d.get("items") else ""

    return {
        "items": its, "moves": mvs, "issues": issues, "today": today,
        "months": months, "min_days": min_days, "start": start,
        "depts": depts, "persons": persons,
        "disorder_rows": disorder_rows, "total_out_amt": total_out_amt,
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

def write_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    grey = PatternFill("solid", fgColor="EDEDED")

    its, mvs = res["items"], res["moves"]
    today, months, min_days = res["today"], res["months"], res["min_days"]
    need = [d for d in its if d["judge"] in ("需补货", "已用完", "结存为负")]

    wb = Workbook()
    ws = wb.active
    ws.title = "台账汇总"
    ws["A1"] = f"耗材领用台账（基准日 {today.isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    total_amt = sum(d["amount"] for d in its if d["amount"] is not None)
    lines = [
        f"共 {len(its)} 种耗材，出入库记录 {len(mvs)} 笔；"
        f"结存金额合计 {money(total_amt)}",
        f"近 {months} 个月（{res['start'].isoformat()} 起）领用金额 {money(res['total_out_amt'])}；"
        f"月均耗用按近 {months} 个月领用合计 ÷ {months}，可用天数 = 结存 ÷ 日均耗用（月均 ÷ {DAYS_PER_MONTH}）",
        f"需补货 {sum(1 for d in its if d['judge'] == '需补货')} 种、已用完 "
        f"{sum(1 for d in its if d['judge'] == '已用完')} 种、结存为负 "
        f"{sum(1 for d in its if d['judge'] == '结存为负')} 种",
    ]
    for t in meta:
        lines.append(t)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1

    head = ["序号", "编码", "名称", "规格", "单位", "单价", "期初", "入库", "领用", "结存",
            "结存金额", "安全库存", f"近{months}月领用", "月均耗用", "日均耗用", "可用天数",
            "判定", "建议补货", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 4)
    for j, w in enumerate([5, 11, 18, 16, 7, 9, 8, 8, 8, 8, 12, 9, 10, 9, 9, 8, 10, 9, 20], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    order = {"结存为负": 0, "已用完": 1, "需补货": 2, "正常": 3}
    rows = sorted(its, key=lambda d: (order.get(d["judge"], 9),
                                      d["days_left"] if d["days_left"] is not None else 9999,
                                      d.get("name") or d.get("code")))
    for r, d in enumerate(rows, hrow + 1):
        vals = [r - hrow, d.get("code"), d.get("name"), d.get("spec"), d.get("unit"),
                d.get("price"), d.get("init"), d["in_qty"], d["out_qty"], d["bal"], d.get("amount"),
                d.get("safety"), d["win_out"], round(d["per_month"], 2), round(d["per_day"], 3),
                d["days_left"], d["judge"], d["suggest"] or None, d.get("note")]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (6, 11, 14, 15):
                c.number_format = "#,##0.00"
            elif j in (7, 8, 9, 10, 12, 13, 18):
                c.number_format = "#,##0.##"
            elif j == 16:
                c.number_format = "0.0"
            if j in (1, 5, 16, 17, 18):
                c.alignment = Alignment(horizontal="center")
        if d["judge"] == "结存为负":
            for j in (10, 17):
                ws.cell(r, j).fill = red
        elif d["judge"] == "已用完":
            for j in (10, 17):
                ws.cell(r, j).fill = red
        elif d["judge"] == "需补货":
            for j in (10, 16, 17, 18):
                ws.cell(r, j).fill = yellow
        else:
            ws.cell(r, 17).fill = green

    def table_sheet(title, head_, rows_, widths_, money_cols=(), num_cols=(), pct_cols=(),
                    center_cols=()):
        sh = wb.create_sheet(title)
        for j, h in enumerate(head_, 1):
            c = sh.cell(1, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        sh.freeze_panes = "B2"
        for j, w in enumerate(widths_, 1):
            sh.column_dimensions[get_column_letter(j)].width = w
        for r, vals in enumerate(rows_, 2):
            for j, v in enumerate(vals, 1):
                c = sh.cell(r, j, v)
                if j in money_cols:
                    c.number_format = "#,##0.00"
                elif j in num_cols:
                    c.number_format = "#,##0.##"
                elif j in pct_cols:
                    c.number_format = "0.0%"
                if j in center_cols:
                    c.alignment = Alignment(horizontal="center")
        return sh

    md = [m for m in mvs if m["ok"]]
    md.sort(key=lambda m: (m["date"] or date(2100, 1, 1), m.get("item_obj", {}).get("code", ""), m["idx"]))
    head_d = ["序号", "日期", "编码", "名称", "方向", "数量", "单位", "单价", "金额", "结存",
              "领用部门", "领用人", "用途", "备注", "标记"]
    rows_d = []
    skipped = [m for m in mvs if not m["ok"]]
    for k, m in enumerate(md + sorted(skipped, key=lambda x: x["row"]), 1):
        it = m.get("item_obj") or {}
        rows_d.append([k, m["date"], it.get("code"), it.get("name"),
                       "入库" if m["kind"] == "in" else ("领用" if m["kind"] == "out" else ""),
                       m.get("qty"), it.get("unit"), it.get("price"), m.get("amount"),
                       m.get("bal"), m.get("dept"), m.get("person"), m.get("use"), m.get("note"),
                       "、".join(m["why"])])
    sh = table_sheet("出入库明细", head_d, rows_d,
                     [5, 11, 11, 18, 7, 8, 6, 9, 10, 8, 12, 10, 16, 16, 22],
                     money_cols=(8, 9), num_cols=(6, 10), center_cols=(1, 2, 5, 7))
    for r in range(2, 2 + len(rows_d)):
        sh.cell(r, 2).number_format = "yyyy-mm-dd"
        if not sh.cell(r, 10).value and sh.cell(r, 15).value:
            for j in range(1, 16):
                sh.cell(r, j).fill = grey

    head_p = ["部门", "领用笔数", "领用金额", "金额占比", "涉及耗材数", "主要耗材", "最近领用日"]
    rows_p = []
    for name, d in sorted(res["depts"].items(), key=lambda x: -x[1]["amt"]):
        rows_p.append([name, d["n"], d["amt"] if d["has"] else None, d["share"],
                       len(d["names"]), d["top"], d["last"]])
    table_sheet("按部门", head_p, rows_p, [16, 9, 13, 9, 11, 18, 12],
                money_cols=(3,), pct_cols=(4,), center_cols=(2, 4, 5, 7))

    head_u = ["领用人", "部门", "领用笔数", "领用金额", "最近领用日"]
    rows_u = []
    for (person, dept), d in sorted(res["persons"].items(), key=lambda x: -x[1]["amt"]):
        rows_u.append([person, dept, d["n"], d["amt"] if d["has"] else None, d["last"]])
    sh = table_sheet("按人", head_u, rows_u, [12, 16, 9, 13, 12],
                     money_cols=(4,), center_cols=(3, 5))
    for r in range(2, 2 + len(rows_u)):
        sh.cell(r, 5).number_format = "yyyy-mm-dd"

    head_r = ["编码", "名称", "规格", "单位", "单价", "结存", "安全库存", "月均耗用", "可用天数",
              "判定", "建议补货量", "预估金额", "建议动作"]
    rows_r = []
    for d in sorted(need, key=lambda x: (order.get(x["judge"], 9),
                                         x["days_left"] if x["days_left"] is not None else 9999)):
        if d["judge"] == "结存为负":
            act = f"先查账：结存 {num(d['bal'])}{d['unit']}，核对领用和入库记录；建议补 {d['suggest']}{d['unit']}"
        elif d["judge"] == "已用完":
            act = f"马上补 {d['suggest']}{d['unit']}"
        elif d["days_left"] is not None and d["days_left"] < min_days:
            act = f"按现在用法只够 {days_txt(d['days_left'])} 天，尽快补 {d['suggest']}{d['unit']}"
        else:
            act = f"结存低于安全库存，补 {d['suggest']}{d['unit']} 到安全库存"
        rows_r.append([d.get("code"), d.get("name"), d.get("spec"), d.get("unit"), d.get("price"),
                       d["bal"], d.get("safety"), round(d["per_month"], 2), d["days_left"],
                       d["judge"], d["suggest"], (d["suggest"] * d["price"]) if d.get("price") is not None else None,
                       act])
    sh = table_sheet("补货清单", head_r, rows_r, [11, 18, 16, 7, 9, 8, 9, 9, 9, 10, 10, 12, 46],
                     money_cols=(5, 12), num_cols=(6, 7, 8), center_cols=(4, 9, 10, 11))
    for r in range(2, 2 + len(rows_r)):
        sh.cell(r, 9).number_format = "0.0"

    wb.save(str(out))
    return {"need": need, "detail_rows": rows_d}


# ---------- 命令 ----------

def base_date(a):
    if getattr(a, "today", None):
        d = parse_date(a.today)
        if d is None:
            raise hk.UserError("--today 要写成 2026-12-05 这样")
        return d
    return date.today()


def pick_sheet(sheets, kind, skip=None):
    best = None
    for name, rows in sheets:
        if skip is not None and name == skip:
            continue
        hrow, cols = find_header(rows, kind)
        if hrow is None:
            continue
        if kind == "cat" and "name" not in cols:
            continue
        if kind == "move" and ("date" not in cols or "qty" not in cols or "dir" not in cols):
            continue
        sc = score_cat(cols) if kind == "cat" else score_move(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f)          # 整个文件都读进来；--sheet 只用来指定记录表
    names = [n for n, _ in sheets]
    want = getattr(a, "sheet", None)
    if want and want not in names:
        if len(names) == 1 and names[0] == "CSV":
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        raise hk.UserError(f"没有叫「{want}」的表；这个文件里有：{'、'.join(names)}")
    cb = pick_sheet(sheets, "cat")
    if cb is None:
        raise hk.UserError("没认出耗材台账：表头至少要有「名称」和「期初」两列，表头放在前几行，别合并单元格")
    _, cname, crows, chrow, ccols = cb
    items = parse_catalog(crows, chrow, ccols)
    if not items:
        raise hk.UserError("台账表头认出来了，但一种耗材也没读到：检查是不是从表头下面就开始空着")

    mb = pick_sheet(sheets, "move", skip=cname)
    src = f"{f.name} · {cname}"
    if getattr(a, "records", None):
        rf = hk.need_file(a.records, ".xlsx", ".xlsm", ".csv", ".xls")
        mb2 = pick_sheet(open_book(rf), "move")
        if mb2 is None:
            raise hk.UserError("--records 这个文件里没认出出入库记录：表头要有 日期、耗材（或编码）、数量、方向")
        _, mname, mrows, mhrow, mcols = mb2
        src += f"；记录来自 {rf.name} · {mname}"
    elif want:
        rows = dict(sheets)[want]
        hrow, cols = find_header(rows, "move")
        if hrow is None or "date" not in cols or "qty" not in cols or "dir" not in cols:
            raise hk.UserError(f"「{want}」这张表里没认出出入库记录：表头要有 日期、耗材（或编码）、数量、方向")
        mrows, mhrow, mcols = rows, hrow, cols
        src += f" · {want}"
    elif mb is not None:
        _, mname, mrows, mhrow, mcols = mb
        src += f" · {mname}"
    else:
        raise hk.UserError("没认出出入库记录：表头要有 日期、耗材（或编码）、数量、方向；"
                           "在同一个 Excel 里加一张表，或者用 --records 指定单独的文件")
    moves = parse_moves(mrows, mhrow, mcols)
    if not moves:
        raise hk.UserError("出入库记录一行也没读到：检查是不是只有表头")

    months = int(getattr(a, "months", DEF_MONTHS) or DEF_MONTHS)
    if months <= 0:
        raise hk.UserError("--months 要大于 0，比如 3")
    today = base_date(a)
    res = analyze(items, moves, today, months, getattr(a, "min_days", DEF_MIN_DAYS))
    res["source"] = src
    res["cat_cols"], res["move_cols"] = ccols, mcols
    return f, res


def cmd_ledger(a):
    f, res = load(a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "耗材领用台账.xlsx")

    meta = [f"数据来源：{res['source']}；按 {res['today'].isoformat()} 算，表改过之后要重新跑。"]
    wr = write_xlsx(xls, res, meta)
    its, issues = res["items"], res["issues"]
    bad = [i for i in issues if i["lv"] == "✘"]
    warn = [i for i in issues if i["lv"] == "⚠"]
    need = wr["need"]
    today, months = res["today"], res["months"]

    print(f"读表：{res['source']}")
    print(f"耗材 {len(its)} 种，出入库记录 {len(res['moves'])} 笔；基准日 {today.isoformat()}，"
          f"近 {months} 个月窗口 {res['start'].isoformat()} ~ {today.isoformat()}")
    print("台账认出 " + str(len(res["cat_cols"])) + " 列："
          + "、".join(CAT_NAME[r] for r in CAT_ORDER if r in res["cat_cols"]))
    print("记录认出 " + str(len(res["move_cols"])) + " 列："
          + "、".join(MOVE_NAME[r] for r in MOVE_ORDER if r in res["move_cols"]))

    print(f"\n一、结存与补货（需补货 {sum(1 for d in its if d['judge'] == '需补货')} 种、"
          f"已用完 {sum(1 for d in its if d['judge'] == '已用完')} 种、"
          f"结存为负 {sum(1 for d in its if d['judge'] == '结存为负')} 种）")
    order = {"结存为负": 0, "已用完": 1, "需补货": 2, "正常": 3}
    rows = [[d.get("code") or "", d.get("name") or "", d.get("unit") or "",
             num(d.get("init")), num(d["in_qty"]), num(d["out_qty"]), num(d["bal"]),
             num(d.get("safety")), num(round(d["per_month"], 1)), days_txt(d["days_left"]),
             d["judge"]] for d in sorted(its, key=lambda x: (order.get(x["judge"], 9),
                                                             x.get("name") or ""))]
    print_table(["编码", "名称", "单位", "期初", "入库", "领用", "结存", "安全", "月均", "可用天数", "判定"], rows)

    print(f"\n二、按部门（近 {months} 个月领用金额 {money(res['total_out_amt'])}）")
    drows = [[k, str(v["n"]), money(v["amt"] if v["has"] else None),
              f"{v['share'] * 100:.1f}%" if v["share"] is not None else "—", str(len(v["names"])), v["top"]]
             for k, v in sorted(res["depts"].items(), key=lambda x: -x[1]["amt"])]
    if drows:
        print_table(["部门", "笔数", "领用金额", "占比", "耗材数", "主要耗材"], drows)
    else:
        print("  这段时间没有领用记录。")

    print(f"\n三、补货清单（{len(need)} 种）")
    if need:
        for d in sorted(need, key=lambda x: (order.get(x["judge"], 9),
                                             x["days_left"] if x["days_left"] is not None else 9999))[:10]:
            if d["days_left"] is not None:
                tail = f"，按现在用法够 {days_txt(d['days_left'])} 天"
            elif d["per_month"] > 0:
                tail = f"，按现在用法已经不够用（月均 {num(round(d['per_month'], 1))}）"
            else:
                tail = "，近几个月没领用"
            print(f"  {d.get('code') or '—'} {d.get('name') or ''}｜结存 {num(d['bal'])} {d.get('unit') or ''}"
                  f"（安全库存 {num(d.get('safety'))}）{tail} → 建议补 {d['suggest']} {d.get('unit') or ''}")
        if len(need) > 10:
            print(f"  （还有 {len(need) - 10} 种见「补货清单」）")
    else:
        print("  都够用，暂时不用补。")

    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条"
          + ("（先跑 check 看怎么改）" if bad else ""))
    if bad:
        for i in bad[:5]:
            print(f"  ✘ {i['type']}｜{i['where']}　{i['desc']}")

    print("\n已生成：")
    print(f"  {xls}")
    print("    5 张表：台账汇总（期初、入库、领用、结存、月均、可用天数、判定、建议补货）、"
          "出入库明细（按日期逐笔带结存）、按部门、按人、补货清单")
    print("\n" + DISCLAIM)
    return 0


def cmd_check(a):
    fails, lines = selftest()
    print("自检：内置小例子（不读文件，直接断言计算口径）")
    for lv, label, got in lines:
        print(f"  {lv} {label}　实际：{got}")
    print(f"  {len(lines) - len(fails)}/{len(lines)} 项通过")

    if getattr(a, "file", None):
        print()
        try:
            f, res = load(a)
        except hk.UserError as e:
            print(f"✘ {e}")
            return 2
        issues = res["issues"]
        order = {"✘": 0, "⚠": 1, "·": 2}
        print(f"数据检查：{res['source']}　{len(res['items'])} 种耗材 / {len(res['moves'])} 笔记录　"
              f"基准日 {res['today'].isoformat()}")
        if not issues:
            print("  没有发现问题。")
        for i in sorted(issues, key=lambda x: order.get(x["lv"], 3)):
            print(f"  {i['lv']} {i['type']}｜{i['where']}　{i['desc']}")
            print(f"     怎么改：{i['fix']}")
        bad = sum(1 for i in issues if i["lv"] == "✘")
        warn = sum(1 for i in issues if i["lv"] == "⚠")
        print(f"  合计 ✘ {bad} 条、⚠ {warn} 条")
        if bad:
            print("  先把 ✘ 改掉再出表，不然结存和补货建议都不可信。")

    print()
    print("结论：" + ("全部通过，计算口径没问题。" if not fails else f"{len(fails)} 项不对，先别用这个结果。"))
    return 2 if fails else 0


def selftest():
    """内置小例子，断言计算口径。返回 (fails, lines)。"""
    fails, lines = [], []

    def ok(cond, label, got):
        lines.append(("✔" if cond else "✘", label, got))
        if not cond:
            fails.append(label)

    TODAY = date(2026, 12, 6)

    def item(**kw):
        base = {"row": 2, "code": "A4", "name": "A4 纸", "spec": "80g", "unit": "包",
                "price": 25.0, "init": 100.0, "safety": 40.0, "note": ""}
        base.update(kw)
        return base

    def mv(day, qty, kind="领用", code="A4", dept="", person="", row=3):
        return {"row": row, "idx": 0, "date": day, "date_raw": day, "code": code, "item": "",
                "qty": qty, "qty_raw": qty, "dir": kind, "dept": dept, "person": person,
                "use": "", "note": ""}

    def run(items_, moves_, months=3, min_days=15):
        for k, m in enumerate(moves_):
            m["idx"] = k
        return analyze(items_, moves_, TODAY, months, min_days)

    # 1. 期初 100、入库 50、领用 120 → 结存 30
    r = run([item()], [mv(date(2026, 9, 20), 50, "入库"), mv(date(2026, 10, 10), 120, "领用")])
    it = r["items"][0]
    ok(it["bal"] == 30, "结存 = 100 + 50 − 120", num(it["bal"]))

    # 2. 近 3 个月领用 90 包（更早还领过 30）→ 月均 30 包/月，日均 1 包/天，可用 30 天
    r = run([item()], [mv(date(2026, 8, 8), 30, "领用", dept="行政"),
                       mv(date(2026, 9, 17), 50, "入库"),
                       mv(date(2026, 11, 6), 90, "领用", dept="行政")])
    it = r["items"][0]
    ok(abs(it["per_month"] - 30) < 1e-9, "近 3 个月领用 90 包：月均 30 包/月", num(round(it["per_month"], 2)))
    ok(abs(it["per_day"] - 1) < 1e-9, "日均 = 30 ÷ 30：1 包/天", num(round(it["per_day"], 3)))
    ok(abs(it["days_left"] - 30) < 1e-9, "可用天数 = 结存 30 ÷ 1：30 天", days_txt(it["days_left"]))

    # 3. 结存 30 < 安全库存 40 → 需补货，补到安全库存要补 10
    ok(it["judge"] == "需补货" and it["suggest"] == 10,
       "结存 30 < 安全库存 40：需补货，建议补 10", f"{it['judge']} / 补 {it['suggest']}")

    # 4. 按部门：行政 80 包、财务 40 包，单价 25 → 2000 元、1000 元
    r = run([item(init=200)], [mv(date(2026, 10, 10), 80, "领用", dept="行政"),
                               mv(date(2026, 11, 10), 40, "领用", dept="财务")])
    xz = r["depts"].get("行政", {})
    cw = r["depts"].get("财务", {})
    ok(abs((xz.get("amt") or 0) - 2000) < 1e-9 and abs((cw.get("amt") or 0) - 1000) < 1e-9,
       "按部门金额：行政 80 × 25、财务 40 × 25", f"行政 {money(xz.get('amt'))} / 财务 {money(cw.get('amt'))}")

    # 5. 领用数为负 → ✘
    r = run([item()], [mv(date(2026, 10, 10), -5, "领用", dept="行政")])
    ok(any(i["type"] == "领用数为负" and i["lv"] == "✘" for i in r["issues"]),
       "领用数 −5：报 ✘「领用数为负」，不算进结存",
       f"结存 {num(r['items'][0]['bal'])} / " + ("有 ✘" if any(i["type"] == "领用数为负" for i in r["issues"]) else "没标"))

    # 6. 结存为负 → ✘
    r = run([item(init=20)], [mv(date(2026, 10, 10), 30, "领用")])
    ok(r["items"][0]["bal"] == -10 and any(i["type"] == "结存为负" for i in r["issues"]),
       "期初 20、领用 30：结存 −10，报 ✘", f"{num(r['items'][0]['bal'])} / 有标记")

    # 7. 表里记录乱序：不报错，只提示，按日期重算后结存还是 30
    r = run([item()], [mv(date(2026, 10, 10), 120, "领用"), mv(date(2026, 9, 20), 50, "入库")])
    it = r["items"][0]
    ok(it["bal"] == 30 and not any(i["lv"] == "✘" for i in r["issues"])
       and any(i["type"] == "记录未按时间排序" and i["lv"] == "⚠" for i in r["issues"]),
       "记录乱序：按日期重排后结存仍是 30，只给 ⚠", f"{num(it['bal'])} / 有 ⚠")

    # 8. 领用早于入库：按日期逐笔算，中间结存为负要报 ✘
    r = run([item()], [mv(date(2026, 9, 1), 120, "领用"), mv(date(2026, 9, 20), 50, "入库")])
    it = r["items"][0]
    ok(it["bal"] == 30 and any(i["type"] == "结存为负" for i in r["issues"]),
       "先领 120 后入 50：期末 30，但中间 −20 报 ✘", f"期末 {num(it['bal'])} / 有 ✘")

    # 9. 结存高于安全库存、但只够 10 天（不足 15 天）→ 也要标补货
    r = run([item(init=1000, safety=10)], [mv(date(2026, 10, 10), 900, "领用")], min_days=15)
    it = r["items"][0]
    ok(it["judge"] == "需补货" and abs(it["days_left"] - 10) < 1e-9,
       "结存 100、月均 300：只够 10 天，仍标需补货", f"{it['judge']} / {days_txt(it['days_left'])} 天")

    # 10. 近 3 个月没领用：算不出可用天数，按安全库存判断
    r = run([item(init=100, safety=40)], [mv(date(2026, 1, 10), 20, "领用")])
    it = r["items"][0]
    ok(it["days_left"] is None and it["judge"] == "正常",
       "近 3 个月没领用：可用天数不显示，结存够就不标补货",
       f"{days_txt(it['days_left'])} / {it['judge']}")

    # 11. 耗材对不上 → ✘
    r = run([item()], [mv(date(2026, 10, 10), 5, "领用", code="不存在的耗材")])
    ok(any(i["type"] == "耗材对不上" and i["lv"] == "✘" for i in r["issues"]),
       "记录里的耗材在台账里找不到：报 ✘", "有 ✘" if r["issues"] else "没标")

    return fails, lines


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = base_date(a)

    def d(n):
        return today + timedelta(days=int(n))

    cat_rows = [
        ("HC-001", "A4 纸", "80g 500 张/包", "包", 25.0, 100, 40, "常用办公纸"),
        ("HC-002", "打印机墨盒", "HP 88A 黑色", "个", 180.0, 20, 6, "激光打印机用"),
        ("HC-003", "订书钉", "24/6 通用", "盒", 3.5, 20, 10, ""),
        ("HC-004", "牛皮纸档案袋", "A4 加厚", "个", 0.8, 200, 100, ""),
        ("HC-005", "5 号电池", "碱性", "节", 2.0, 50, 30, "会议室遥控器"),
        ("HC-006", "洗手液", "500ml", "瓶", 12.0, 30, 10, "卫生间"),
        ("HC-007", "复印纸 A3", "80g", "包", 28.0, 10, 5, "打印图纸"),
    ]
    # 日期, 耗材, 数量, 方向, 部门, 领用人, 用途
    move_rows = [
        (d(-120), "HC-001", 30, "领用", "行政", "张伟", "日常打印"),
        (d(-60), "HC-001", 40, "领用", "行政", "张伟", "日常打印"),
        (d(-80), "HC-001", 50, "入库", "", "", "月度采购"),
        (d(-30), "HC-001", 30, "领用", "财务", "李娜", "报表打印"),
        (d(-10), "HC-001", 10, "领用", "财务", "李娜", "凭证打印"),
        (d(-3), "HC-001", 10, "领用", "行政", "王强", "会议材料"),
        (d(-60), "HC-002", 20, "入库", "", "", "季度采购"),
        (d(-45), "HC-002", 6, "领用", "行政", "王强", "更换墨盒"),
        (d(-20), "HC-002", -5, "领用", "行政", "王强", "录错了"),
        (d(-10), "HC-002", 8, "领用", "财务", "李娜", "更换墨盒"),
        (d(-20), "HC-003", 30, "领用", "行政", "李娜", "装订凭证"),
        (d(-70), "HC-004", 500, "入库", "", "", "年度采购"),
        (d(-50), "HC-004", 120, "领用", "行政", "张伟", "归档"),
        (d(-15), "HC-004", 100, "领用", "人事", "赵敏", "入职材料"),
        (d(-5), "档案袋（加厚）", 20, "领用", "人事", "赵敏", "漏登台账"),
        (d(-25), "HC-005", 40, "领用", "行政", "王强", "会议室"),
        (d(-10), "HC-007", 2, "领用", "行政", "张伟", "图纸打印"),
    ]

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "耗材台账.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "耗材台账.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "耗材台账"
    ws["A1"] = "示例耗材台账（编码、名称、数量都是编的，只用来试 check / ledger）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["编码", "名称", "规格", "单位", "单价（元）", "期初", "安全库存", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(cat_rows, 3):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 5:
                c.number_format = "#,##0.00"
    for j, w in enumerate([10, 16, 18, 7, 11, 8, 10, 20], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"

    ws2 = wb.create_sheet("出入库记录")
    head2 = ["日期", "耗材", "数量", "方向", "领用部门", "领用人", "用途"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(move_rows, 2):
        for j, v in enumerate(r, 1):
            c = ws2.cell(i, j, v)
            if j == 1:
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([11, 16, 8, 7, 11, 10, 16], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A2"

    wb.save(str(out))

    print(f"已存：{out}（两张表：耗材台账、出入库记录）")
    print(f"7 种耗材、{len(move_rows)} 笔记录；A4 纸正好是 期初 100 + 入库 50 − 领用 120 = 结存 30。")
    print("故意留了 4 处问题，用来试 check 能不能找出来：")
    print("  1. A4 纸的入库行排在两条领用后面（记录没按日期排序，只提示、不报错）")
    print("  2. 墨盒有一笔领用写成了 −5（领用数为负，✘）")
    print("  3. 订书钉期初 20、领用 30（结存 −10，✘）")
    print("  4. 第 15 行写的是「档案袋（加厚）」，台账里只有「牛皮纸档案袋」（耗材对不上，✘）")
    print("\n接着跑：check 耗材台账.xlsx　和　ledger 耗材台账.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读台账、能写耗材领用台账 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="cl.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("ledger", help="出耗材领用台账 Excel（台账汇总、出入库明细、按部门、按人、补货清单）")
    c.add_argument("file")
    c.add_argument("--records", help="出入库记录单独一个文件时指定它")
    c.add_argument("--sheet", help="出入库记录在哪张表（默认自动认）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算（默认今天），试数据时用")
    c.add_argument("--months", type=int, default=DEF_MONTHS, help="月均耗用按近几个月算，默认 3")
    c.add_argument("--min-days", type=float, default=DEF_MIN_DAYS,
                   help="按当前速度不足几天就提醒补货，默认 15")
    c = s.add_parser("check", help="自检：内置小例子断言计算口径；给文件时顺便查数据")
    c.add_argument("file", nargs="?", help="要检查的台账文件（可不填）")
    c.add_argument("--records")
    c.add_argument("--sheet")
    c.add_argument("--today", help="按哪天算（默认今天）")
    c.add_argument("--months", type=int, default=DEF_MONTHS)
    c.add_argument("--min-days", type=float, default=DEF_MIN_DAYS)
    c = s.add_parser("sample", help="造一份示例台账 + 出入库记录，故意留 4 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="按哪天造示例日期（默认今天）")
    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
