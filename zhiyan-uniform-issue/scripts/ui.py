"""工装发放台账：读人员名单（工号、姓名、部门、岗位、入职日、尺码）、工装标准（岗位、品类、
年发放数量、更换周期、单价）、发放记录（工号、姓名、品类、尺码、发放日、数量）和库存（品类、
尺码、数量、单价），算每人应发、累计已发、缺发、超发、到期该换、新人待观察；按部门和品类汇总
需求、库存缺口和采购预算；出分配 Excel、待发放清单、采购建议和异常清单。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("工装台账只按表上的人、标准、发放记录算：岗位标准、更换周期和单价由人事/行政确认，"
            "库存以仓库实盘为准；尺码、岗位写法不一致时先改表再跑。")

NEW_DAYS = 90          # 入职不满 90 天算新人，可延后
CYCLE_DEFAULT = 365    # 标准里没写更换周期时按 365 天

# ---------- 表头 ----------

ALIASES_PEOPLE = {
    "no": ("工号", "员工编号", "职工号", "人员编号", "员工号", "编号"),
    "name": ("姓名", "名字", "员工姓名", "人员姓名", "员工", "人员"),
    "dept": ("部门", "所属部门", "科室", "车间", "单位", "部室"),
    "post": ("岗位", "职位", "工种", "岗位名称", "职务", "职别"),
    "hire": ("入职日", "入职日期", "到岗日", "入职时间", "进厂日期", "入职"),
    "sex": ("性别",),
    "size": ("尺码", "工装尺码", "服装尺码", "号型", "衣服尺码"),
}
ALIASES_STD = {
    "post": ("岗位", "职位", "工种", "岗位名称", "职务", "职别"),
    "cat": ("品类", "类别", "品名", "工装名称", "名称", "物料", "品项", "服装名称"),
    "qty": ("年发放数量", "数量", "标准数量", "发放数量", "套数", "应发数量", "每年数量",
            "年数量", "配置数量"),
    "cycle": ("更换周期", "周期", "使用年限", "更换年限", "有效期", "周期天数", "更换周期天"),
    "price": ("单价", "价格", "含税单价", "工装单价"),
}
ALIASES_ISSUE = {
    "no": ("工号", "员工编号", "职工号", "人员编号", "员工号"),
    "name": ("姓名", "员工姓名", "领用人", "人员姓名", "人员"),
    "cat": ("品类", "类别", "品名", "工装名称", "服装名称", "名称", "物料"),
    "size": ("尺码", "工装尺码", "服装尺码", "号型", "规格"),
    "date": ("发放日期", "发放日", "领用日期", "领用日", "日期", "出库日期", "发放时间"),
    "qty": ("数量", "套数", "件数", "发放数量", "领用数量"),
    "by": ("经手人", "发放人", "经办人", "仓管", "仓库"),
}
ALIASES_STOCK = {
    "cat": ("品类", "类别", "品名", "工装名称", "名称", "物料"),
    "size": ("尺码", "规格", "号型"),
    "qty": ("库存数量", "库存", "数量", "结存数量", "结存", "库存数", "现有数量", "可用数量"),
    "price": ("单价", "价格", "含税单价"),
}

KIND_ALIASES = {"people": ALIASES_PEOPLE, "std": ALIASES_STD, "issue": ALIASES_ISSUE, "stock": ALIASES_STOCK}
KIND_W = {
    "people": {"no": 4, "name": 4, "dept": 3, "post": 3, "hire": 2, "sex": 0.5, "size": 0.5},
    "std": {"post": 4, "cat": 4, "qty": 3, "cycle": 2, "price": 1.5},
    "issue": {"no": 2, "name": 2, "cat": 3, "size": 1, "date": 4, "qty": 2, "by": 0.5},
    "stock": {"cat": 3, "size": 1, "qty": 3, "price": 1},
}
KIND_NAME = {"people": "人员名单", "std": "工装标准", "issue": "发放记录", "stock": "库存"}

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


# ---------- 通用 ----------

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


def find_header(rows, aliases):
    order = list(aliases)
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = len(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def kind_ok(kind, cols):
    if kind == "people":
        return ("no" in cols or "name" in cols) and ("dept" in cols or "post" in cols)
    if kind == "std":
        return all(r in cols for r in ("post", "cat", "qty"))
    if kind == "issue":
        return "cat" in cols and "date" in cols and ("no" in cols or "name" in cols)
    return "cat" in cols and "qty" in cols


def kind_score(kind, cols):
    w = KIND_W[kind]
    return sum(w.get(r, 0) for r in cols) + 0.5 * len(cols)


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
    for u in ("元", "套", "件", "双", "条", "顶", "个", "天", "月", "年"):
        s = s.replace(u, "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?", s)
    if not m:
        return None
    x = float(m.group(1)) * {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


def q2(x):
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def qty_txt(x):
    if x is None:
        return "—"
    return f"{x:,.0f}" if abs(x - round(x)) < 1e-9 else f"{x:,.2f}"


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def fmt_d(d):
    return "" if d is None else d.isoformat()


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


# ---------- 读表 ----------

def read_sheets(f, sheet=None):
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


def pick_kinds(sheets, want):
    """每种表挑一个最像的工作表，一张表只给一种用"""
    best, used = {}, set()
    cands = {}
    for kind in ("people", "std", "issue", "stock"):
        if kind not in want:
            continue
        lst = []
        for name, rows in sheets:
            hrow, cols = find_header(rows, KIND_ALIASES[kind])
            if hrow is None or not kind_ok(kind, cols):
                continue
            lst.append((kind_score(kind, cols), name, rows, hrow, cols))
        lst.sort(key=lambda x: -x[0])
        cands[kind] = lst
    for kind in ("people", "std", "issue", "stock"):
        for sc, name, rows, hrow, cols in cands.get(kind, []):
            if name in used:
                continue
            best[kind] = (name, rows, hrow, cols)
            used.add(name)
            break
    return best


def parse_people(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        no = str(g("no") or "").strip()
        name = str(g("name") or "").strip()
        if not no and not name:
            continue
        if no in ("合计", "小计", "总计") or name in ("合计", "小计", "总计"):
            continue
        out.append({
            "row": i + 1, "no": no, "name": name,
            "dept": str(g("dept") or "").strip(), "post": str(g("post") or "").strip(),
            "hire": parse_date(g("hire")), "hire_raw": str(g("hire") if g("hire") is not None else "").strip(),
            "size": str(g("size") or "").strip(), "newbie": False,
        })
    return out


def parse_std(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        post = str(g("post") or "").strip()
        cat = str(g("cat") or "").strip()
        qty = to_num(g("qty"))
        if not post and not cat:
            continue
        if post in ("合计", "小计", "总计"):
            continue
        raw_cycle = g("cycle")
        cycle = to_num(raw_cycle)
        if cycle is not None and isinstance(raw_cycle, str):
            t = raw_cycle.strip()
            if "月" in t:          # 12 个月 → 360 天
                cycle *= 30
            elif "年" in t:        # 2 年 → 730 天
                cycle *= 365
        if cycle is not None and cycle <= 0:
            cycle = None
        price = to_num(g("price"))
        if price is not None and price <= 0:
            price = None
        out.append({"row": i + 1, "post": post, "cat": cat, "qty": qty, "cycle": cycle, "price": price})
    return out


def parse_issue(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        no = str(g("no") or "").strip()
        name = str(g("name") or "").strip()
        cat = str(g("cat") or "").strip()
        if not no and not name and not cat:
            continue
        if name in ("合计", "小计", "总计"):
            continue
        qty = to_num(g("qty"))
        if qty is None and "qty" not in cols:
            qty = 1.0
        out.append({
            "row": i + 1, "no": no, "name": name, "cat": cat,
            "size": str(g("size") or "").strip(),
            "date": parse_date(g("date")),
            "date_raw": str(g("date") if g("date") is not None else "").strip(),
            "qty": qty, "by": str(g("by") or "").strip(), "person": None,
        })
    return out


def parse_stock(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        cat = str(g("cat") or "").strip()
        qty = to_num(g("qty"))
        if not cat:
            continue
        if cat in ("合计", "小计", "总计"):
            continue
        out.append({"row": i + 1, "cat": cat, "size": str(g("size") or "").strip(),
                    "qty": qty, "price": to_num(g("price"))})
    return out


# ---------- 计算 ----------

def find_std(post, stds):
    key = norm(post)
    hits = [s for s in stds if norm(s["post"]) == key]
    if not hits and key:
        hits = [s for s in stds if norm(s["post"]) and (norm(s["post"]) in key or key in norm(s["post"]))]
    return hits


def compute(people, stds, issues, stock, asof, new_days=NEW_DAYS, cycle_default=CYCLE_DEFAULT,
            exclude_new=False):
    probs = []

    def add(lv, who, row, what, fix):
        probs.append((lv, who or "（空）", row, what, fix))

    idx_no = {p["no"]: p for p in people if p["no"]}
    idx_name = {}
    for p in people:
        if p["name"]:
            idx_name.setdefault(norm(p["name"]), []).append(p)

    seen_no = {}
    for p in people:
        if p["no"]:
            seen_no.setdefault(p["no"], []).append(p)
            if not p["name"]:
                add("⚠", p["no"], p["row"], "缺姓名", "补上姓名，发放记录按工号或姓名对人都行")
        elif p["name"]:
            continue

    for p in people:
        if p["no"] and len(seen_no.get(p["no"], [])) > 1:
            rows_txt = "、".join(str(x["row"]) for x in seen_no[p["no"]])
            add("✘", p["no"], p["row"], f"工号「{p['no']}」重复（第 {rows_txt} 行）",
                "一个工号只能有一个人；先核对是不是把两个人写成同一个工号")
        if not p["post"]:
            add("✘", p["no"] or p["name"], p["row"], "缺岗位", "补上岗位：应发数量按岗位标准算")

    for iss in issues:
        p = None
        if iss["no"] and iss["no"] in idx_no:
            p = idx_no[iss["no"]]
        elif iss["name"]:
            cand = idx_name.get(norm(iss["name"]), [])
            if len(cand) == 1:
                p = cand[0]
            elif len(cand) > 1:
                add("✘", iss["name"], iss["row"], f"姓名「{iss['name']}」在人员名单里重名，认不出发给谁",
                    "发放记录里补上工号")
        iss["person"] = p
        if p is None:
            add("✘", iss["no"] or iss["name"], iss["row"], "人员名单里没有这个工号/姓名",
                "核对工号；新人的先把人加进人员名单，不然这条发放算不到任何人头上")
        if not iss["cat"]:
            add("✘", iss["no"] or iss["name"], iss["row"], "没写品类", "补上品类（和标准表里的品类写法一致）")
        if iss["qty"] is None:
            add("✘", iss["no"] or iss["name"], iss["row"], "数量没填或不是数字",
                "补上数量（只写数字，别写「1 套」）；整条记录只有 1 套的写 1")
        elif iss["qty"] <= 0:
            add("✘", iss["no"] or iss["name"], iss["row"], f"数量是 {iss['qty']:g}，不是正数",
                "核对数量：0 或负数的发放记录不参与计算")
        if iss["date"] is None:
            what = f"发放日认不出：{iss['date_raw']}" if iss["date_raw"] else "缺发放日"
            add("✘", iss["no"] or iss["name"], iss["row"], what,
                "改成 2026-11-20 这样（或 Excel 日期格式、2026年11月20日、20261120）")
        if not iss["size"]:
            add("⚠", iss["no"] or iss["name"], iss["row"], "尺码没填",
                "补上尺码；不补也能算数量和缺口，但发衣服前要先定尺码")

    rows, unmatched = [], []
    for p in people:
        p["newbie"] = bool(p["hire"] and 0 <= (asof - p["hire"]).days < new_days)
        if p["hire"] is None:
            add("⚠", p["no"] or p["name"], p["row"],
                f"入职日认不出：{p['hire_raw']}" if p["hire_raw"] else "缺入职日",
                "补上入职日期：判断是不是新人、要不要延后要用")
        sts = find_std(p["post"], stds)
        if not sts:
            add("✘", p["no"] or p["name"], p["row"], f"岗位「{p['post'] or '（空）'}」没有工装标准",
                "在标准表里加这个岗位：品类、年发放数量、更换周期、单价")
            rows.append({
                "key": p["no"] or p["name"], "no": p["no"], "name": p["name"], "dept": p["dept"],
                "post": p["post"], "cat": "", "need": None, "issued": None, "this_year": None,
                "gap": None, "over": None, "last": None, "days": None, "cycle": None,
                "due": False, "newbie": p["newbie"], "price": None,
                "size": p["size"], "unit": "套", "flags": ["岗位没标准"], "no_std": True,
            })
            continue
        for s in sts:
            mine = [i for i in issues if i["person"] is p and norm(i["cat"]) == norm(s["cat"])
                    and i["qty"] is not None and i["qty"] > 0]
            issued = sum(i["qty"] for i in mine)
            this_year = sum(i["qty"] for i in mine if i["date"] and i["date"].year == asof.year)
            last = max((i["date"] for i in mine if i["date"]), default=None)
            need = s["qty"] if s["qty"] is not None else 0.0
            gap = max(need - issued, 0)
            over = max(this_year - need, 0)
            days = (asof - last).days if last else None
            cycle = s["cycle"] or cycle_default
            due = bool(last and days > cycle)
            size = p["size"] or next((i["size"] for i in sorted(
                (x for x in mine if x["size"]), key=lambda x: x["date"] or date(1900, 1, 1), reverse=True)), "")
            flags = []
            if gap > 0:
                flags.append(f"缺 {qty_txt(gap)} 套")
            if over > 0:
                flags.append(f"超发 {qty_txt(over)} 套")
            if due:
                flags.append(f"到期该换（上次 {fmt_d(last)}，已 {days} 天）")
            if p["newbie"]:
                flags.append("新人待观察/可延后")
            if s["qty"] is None:
                add("✘", p["no"] or p["name"], p["row"], f"标准里「{s['cat']}」的年发放数量不是数字",
                    "补上每年应发几套（只写数字）")
            if over > 0:
                add("⚠", p["no"] or p["name"], p["row"],
                    f"{fmt_d(asof)[:4]} 年「{s['cat']}」发了 {qty_txt(this_year)} 套，标准 {qty_txt(need)} 套，超发 {qty_txt(over)} 套",
                    "核对是不是重复发放或换了尺码重发；确属多发的，登记回收或在下一年度扣减")
            if due:
                add("·", p["no"] or p["name"], p["row"],
                    f"「{s['cat']}」上次发放 {fmt_d(last)}，已 {days} 天，超过更换周期 {qty_txt(cycle)} 天",
                    "列入本轮换装：按新尺码发一套，旧的回收")
            if p["newbie"]:
                add("·", p["no"] or p["name"], p["row"],
                    f"入职 {fmt_d(p['hire'])}，不满 {new_days} 天",
                    "可以延后到转正或下一批统一发；要提前发的按缺发算")
            rows.append({
                "key": p["no"] or p["name"], "no": p["no"], "name": p["name"], "dept": p["dept"],
                "post": p["post"], "cat": s["cat"], "need": need, "issued": issued,
                "this_year": this_year, "gap": gap, "over": over, "last": last, "days": days,
                "cycle": cycle, "due": due, "newbie": p["newbie"], "price": s["price"],
                "size": size, "unit": "套", "flags": flags, "no_std": False,
            })

    # 按部门
    depts = {}
    for p in people:
        d = depts.setdefault(norm(p["dept"]) or "（没写部门）", {
            "dept": p["dept"] or "（没写部门）", "people": 0, "need": 0.0, "issued": 0.0,
            "gap": 0.0, "over": 0.0, "due": set(), "new": 0, "nostd": 0,
        })
        d["people"] += 1
        if p["newbie"]:
            d["new"] += 1
    for r in rows:
        if r["key"] not in {p["no"] or p["name"] for p in people}:
            continue
        d = depts.get(norm(r["dept"]) or "（没写部门）")
        if d is None:
            continue
        if r["no_std"]:
            d["nostd"] += 1
            continue
        d["need"] += r["need"] or 0
        d["issued"] += r["issued"] or 0
        d["gap"] += r["gap"] or 0
        d["over"] += r["over"] or 0
        if r["due"]:
            d["due"].add(r["key"])
    dept_rows = []
    for d in depts.values():
        net = max(d["need"] - d["issued"], 0)
        dept_rows.append([d["dept"], d["people"], d["need"], d["issued"], d["gap"], d["over"], net,
                          len(d["due"]), d["new"], d["nostd"]])
    dept_rows.sort(key=lambda r: (-r[6], r[0]))

    # 按品类（采购建议）；stock=None 表示没有库存表，库存缺口和预算都不算
    has_stock = stock is not None
    stock_map = {}
    for s in stock or []:
        k = norm(s["cat"])
        st = stock_map.setdefault(k, {"cat": s["cat"], "qty": 0.0, "price": None})
        st["qty"] += s["qty"] or 0
        if st["price"] is None and s["price"]:
            st["price"] = s["price"]
    cats = {}
    for r in rows:
        if r["no_std"]:
            continue
        c = cats.setdefault(norm(r["cat"]), {
            "cat": r["cat"], "posts": set(), "need": 0.0, "issued": 0.0, "gap": 0.0, "over": 0.0,
            "price": None, "new_gap": 0.0, "due": 0, "people": 0,
        })
        c["posts"].add(r["post"])
        c["people"] += 1
        c["need"] += r["need"] or 0
        c["issued"] += r["issued"] or 0
        c["gap"] += r["gap"] or 0
        c["over"] += r["over"] or 0
        if r["due"]:
            c["due"] += 1
        if r["newbie"] and (r["gap"] or 0) > 0:
            c["new_gap"] += r["gap"] or 0
        if c["price"] is None and r["price"]:
            c["price"] = r["price"]
    cat_rows = []
    for k, c in cats.items():
        net = max(c["need"] - c["issued"], 0)
        if exclude_new:
            net = max(net - c["new_gap"], 0)
        st = stock_map.get(k, {"qty": 0.0, "price": None})
        price = c["price"] if c["price"] is not None else st["price"]
        st_qty = st["qty"] if has_stock else None
        st_gap = max(net - st_qty, 0) if st_qty is not None else None
        budget = q2(st_gap * price) if (st_gap is not None and price is not None) else None
        cat_rows.append([c["cat"], "、".join(sorted(x for x in c["posts"] if x)), c["need"], c["issued"],
                         c["gap"], c["over"], net, st_qty, st_gap, price, budget, c["due"], c["people"]])
    cat_rows.sort(key=lambda r: (-(r[10] if r[10] is not None else -1), -r[6]))

    tot = {
        "people": len(people), "need": sum(r["need"] or 0 for r in rows if not r["no_std"]),
        "issued": sum(r["issued"] or 0 for r in rows if not r["no_std"]),
        "gap": sum(r["gap"] or 0 for r in rows if not r["no_std"]),
        "over": sum(r["over"] or 0 for r in rows if not r["no_std"]),
        "due": len({r["key"] for r in rows if r["due"]}),
        "new": sum(1 for p in people if p["newbie"]),
        "nostd": sum(1 for r in rows if r["no_std"]),
        "budget": (q2(sum(r[10] for r in cat_rows if r[10] is not None))
                   if any(r[10] is not None for r in cat_rows) else None),
    }
    tot["net"] = max(tot["need"] - tot["issued"], 0)

    order = {"✘": 0, "⚠": 1, "·": 2}
    # 异常清单按级别、行号排；同一条只留一次
    uniq, seen = [], set()
    for p in sorted(probs, key=lambda x: (order[x[0]], x[2], x[3])):
        k = (p[0], p[1], p[2], p[3])
        if k in seen:
            continue
        seen.add(k)
        uniq.append(p)
    probs = uniq

    return {"rows": rows, "probs": probs, "depts": dept_rows, "cats": cat_rows, "tot": tot}


# ---------- Excel ----------

def write_xlsx(out, res, asof, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    grey = PatternFill("solid", fgColor="EDEDED")

    wb = Workbook()

    def head_sheet(ws, head, widths, hrow=1):
        for j, h in enumerate(head, 1):
            c = ws.cell(hrow, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        ws.freeze_panes = ws.cell(hrow + 1, 2)
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w

    ws = wb.active
    ws.title = "明细"
    ws["A1"] = f"工装发放台账（基准日 {asof.isoformat()}）"
    ws["A1"].font = Font(bold=True, size=13)
    t = res["tot"]
    lines = [
        f"人员 {t['people']} 人：应发 {qty_txt(t['need'])} 套、累计已发 {qty_txt(t['issued'])} 套、"
        f"缺发 {qty_txt(t['gap'])} 套、超发 {qty_txt(t['over'])} 套、净缺口 {qty_txt(t['net'])} 套",
        f"到期该换 {t['due']} 人、新人待观察 {t['new']} 人、岗位没标准 {t['nostd']} 人；"
        + ("采购预算合计 " + money(t["budget"]) + " 元" if t["budget"] is not None else "没有库存表，采购预算算不出来"),
    ]
    if meta:
        lines += list(meta)
    for i, x in enumerate(lines, 2):
        ws.cell(i, 1, x)
    hrow = 2 + len(lines) + 1
    head = ["序号", "工号", "姓名", "部门", "岗位", "品类", "应发", "累计已发", "本年已发", "缺发",
            "超发", "最近发放日", "距今天数", "更换周期(天)", "到期该换", "新人", "尺码", "单价", "状态说明"]
    head_sheet(ws, head, [5, 10, 9, 12, 8, 14, 7, 9, 9, 7, 7, 12, 9, 11, 8, 6, 7, 9, 42], hrow)

    rows = sorted(res["rows"], key=lambda r: (r["no_std"], (r["dept"] or ""), (r["no"] or ""), (r["cat"] or "")))
    for i, r in enumerate(rows, hrow + 1):
        vals = [i - hrow, r["no"], r["name"], r["dept"], r["post"], r["cat"], r["need"], r["issued"],
                r["this_year"], r["gap"], r["over"], r["last"], r["days"], r["cycle"],
                "是" if r["due"] else "", "是" if r["newbie"] else "", r["size"], r["price"],
                "；".join(r["flags"]) if r["flags"] else "正常"]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j == 12:
                c.number_format = "yyyy-mm-dd"
            elif j in (7, 8, 9, 10, 11, 14):
                c.number_format = "#,##0.##"
            elif j == 18:
                c.number_format = "#,##0.00"
            if j in (1, 7, 8, 9, 10, 11, 13, 15, 16):
                c.alignment = Alignment(horizontal="center")
        if r["no_std"]:
            for j in range(1, len(head) + 1):
                ws.cell(i, j).fill = grey
        elif (r["gap"] or 0) > 0:
            ws.cell(i, 10).fill = red
        elif (r["over"] or 0) > 0:
            ws.cell(i, 11).fill = yellow
        if r["due"]:
            ws.cell(i, 15).fill = yellow
        if r["newbie"]:
            ws.cell(i, 16).fill = green

    # 待发放
    ws = wb.create_sheet("待发放")
    head = ["序号", "工号", "姓名", "部门", "岗位", "品类", "缺发数量", "尺码", "最近发放日", "说明"]
    head_sheet(ws, head, [5, 10, 9, 12, 8, 14, 9, 7, 12, 34])
    todo = [r for r in rows if (r["gap"] or 0) > 0]
    for i, r in enumerate(todo, 2):
        note = "新人，可延后" if r["newbie"] else (
            f"上次 {fmt_d(r['last'])}，已超更换周期" if r["due"] else "按标准补发")
        vals = [i - 1, r["no"], r["name"], r["dept"], r["post"], r["cat"], r["gap"], r["size"],
                r["last"], note]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j == 9:
                c.number_format = "yyyy-mm-dd"
            elif j == 7:
                c.number_format = "#,##0.##"
    if not todo:
        ws.cell(2, 1, "—")
        ws.cell(2, 2, "没有缺发的人")

    # 按部门
    ws = wb.create_sheet("按部门")
    head = ["部门", "人数", "应发", "已发", "缺发", "超发", "净缺口", "到期该换人数", "新人待观察", "岗位没标准"]
    head_sheet(ws, head, [16, 8, 9, 9, 9, 9, 9, 12, 11, 11])
    for i, r in enumerate(res["depts"], 2):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j > 1:
                c.number_format = "#,##0.##" if j != 2 and j not in (8, 9, 10) else "#,##0"
                c.alignment = Alignment(horizontal="center")

    # 采购建议
    ws = wb.create_sheet("采购建议")
    head = ["品类", "涉及岗位", "应发", "已发", "缺发", "超发", "净缺口", "现有库存", "库存缺口",
            "单价(元)", "采购预算(元)", "到期该换人数", "涉及人数"]
    head_sheet(ws, head, [16, 14, 8, 8, 8, 8, 8, 10, 10, 10, 13, 12, 10])
    for i, r in enumerate(res["cats"], 2):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j in (10, 11):
                c.number_format = "#,##0.00"
            elif j > 2:
                c.number_format = "#,##0.##"
            if j > 2:
                c.alignment = Alignment(horizontal="center")
        if (r[10] or 0) > 0:
            ws.cell(i, 11).fill = yellow
    if not res["cats"]:
        ws.cell(2, 1, "—")
    else:
        r = 2 + len(res["cats"]) + 1
        ws.cell(r, 1, "采购预算合计").font = Font(bold=True)
        c = ws.cell(r, 11, res["tot"]["budget"])
        c.number_format = "#,##0.00"
        c.font = Font(bold=True)

    # 异常清单
    ws = wb.create_sheet("异常清单")
    head = ["级别", "对象", "行号", "问题", "怎么改"]
    head_sheet(ws, head, [6, 14, 7, 56, 56])
    for i, (lv, who, rn, what, fix) in enumerate(res["probs"], 2):
        for j, v in enumerate([lv, who, rn, what, fix], 1):
            c = ws.cell(i, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=(j >= 4))
            if j in (1, 3):
                c.alignment = Alignment(horizontal="center", vertical="top")
        if lv == "✘":
            ws.cell(i, 1).fill = red
        elif lv == "⚠":
            ws.cell(i, 1).fill = yellow
    if not res["probs"]:
        ws.cell(2, 1, "—")
        ws.cell(2, 2, "没有异常")

    wb.save(str(out))


# ---------- 命令 ----------

def base_date(a):
    if getattr(a, "as_of", None):
        d = parse_date(a.as_of)
        if d is None:
            raise hk.UserError("--as-of 要写成 2026-12-05 这样")
        return d
    return date.today()


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = read_sheets(f, getattr(a, "sheet", None))
    want = {"people", "std"}
    if getattr(a, "issue", None):
        pass
    else:
        want.add("issue")
    want.add("stock")
    got = pick_kinds(sheets, want)

    if "people" not in got:
        raise hk.UserError("没认出人员名单：表头至少要有 姓名（或工号）+ 部门/岗位，表头放在前几行，别合并单元格")
    _, rows, hrow, cols = got["people"]
    people = parse_people(rows, hrow, cols)
    if not people:
        raise hk.UserError("人员名单的表头认出来了，但一个人也没读到：检查是不是从表头下面就开始空着")

    stds, stock, issues = [], [], []
    std_src = ""
    if "std" in got:
        name, srows, shrow, scols = got["std"]
        stds = parse_std(srows, shrow, scols)
        std_src = name
    if not stds:
        raise hk.UserError("没认出工装标准：表头要有 岗位、品类、年发放数量 三列（可以放在同一个 Excel 的另一张表里）")
    stock = None
    if "stock" in got:
        name, srows, shrow, scols = got["stock"]
        stock = parse_stock(srows, shrow, scols)
    if "issue" in got:
        name, irows, ihrow, icols = got["issue"]
        issues = parse_issue(irows, ihrow, icols)

    asof = base_date(a)
    res = compute(people, stds, issues, stock, asof,
                  new_days=getattr(a, "new_days", NEW_DAYS) or NEW_DAYS,
                  exclude_new=bool(getattr(a, "exclude_new", False)))
    return f, got, people, stds, issues, stock, asof, res, std_src


def cmd_ledger(a):
    f, got, people, stds, issues, stock, asof, res, std_src = load(a)
    out_dir = Path(a.out_dir).expanduser() if getattr(a, "out_dir", None) else Path.cwd()
    xls = hk.new_path(out_dir / "工装发放台账.xlsx")

    srcs = [f"{KIND_NAME[k]}「{got[k][0]}」" for k in ("people", "std", "issue", "stock") if k in got]
    meta = [f"数据来源：{f.name}（{'、'.join(srcs)}）；按 {asof.isoformat()} 算，表改过之后要重新跑。"]
    if "stock" not in got:
        meta.append("没有库存表：库存缺口和采购预算算不出来，只出需求和发放数。")
    write_xlsx(xls, res, asof, meta)

    t = res["tot"]
    bad = [p for p in res["probs"] if p[0] == "✘"]
    warn = [p for p in res["probs"] if p[0] == "⚠"]

    print(f"读表：{f.name}　人员 {len(people)} 人、标准 {len(stds)} 条、发放 {len(issues)} 条、"
          + (f"库存 {len(stock)} 条" if stock is not None else "没有库存表"))
    print(f"基准日 {asof.isoformat()}　部门 {len(res['depts'])} 个、品类 {len(res['cats'])} 个")

    print(f"\n一、发放情况：应发 {qty_txt(t['need'])} 套、累计已发 {qty_txt(t['issued'])} 套、"
          f"缺发 {qty_txt(t['gap'])} 套、超发 {qty_txt(t['over'])} 套、净缺口 {qty_txt(t['net'])} 套")
    print(f"    到期该换 {t['due']} 人、新人待观察 {t['new']} 人"
          + (f"、岗位没标准 {t['nostd']} 人" if t["nostd"] else "")
          + ("；采购预算合计 " + money(t["budget"]) + " 元" if t["budget"] is not None
             else "；采购预算算不出来（没有库存表）"))

    print("\n二、按部门（应发 / 已发 / 净缺口）")
    rows = [[r[0][:12], r[1], qty_txt(r[2]), qty_txt(r[3]), qty_txt(r[6]), r[7], r[8]]
            for r in res["depts"][:12]]
    if rows:
        print_table(["部门", "人数", "应发", "已发", "净缺口", "到期", "新人"], rows)
        if len(res["depts"]) > 12:
            print(f"  （还有 {len(res['depts']) - 12} 个部门，见「按部门」表）")
    else:
        print("  没有可汇总的部门。")

    print("\n三、采购建议（按品类，净缺口 = 应发 − 已发）")
    rows = [[r[0][:14], qty_txt(r[6]), qty_txt(r[7]), qty_txt(r[8]),
             money(r[9]) if r[9] is not None else "—", money(r[10]) if r[10] is not None else "—"]
            for r in res["cats"]]
    if rows:
        print_table(["品类", "净缺口", "库存", "库存缺口", "单价", "预算"], rows)
        print("  采购预算合计 " + (money(t["budget"]) + " 元" if t["budget"] is not None
                                    else "—（没有库存表，库存缺口算不出来）")
              + "（库存不够的才买，缺口 = 净缺口 − 现有库存）")
    else:
        print("  没有能算的品类。")

    todo = [r for r in res["rows"] if (r["gap"] or 0) > 0]
    print(f"\n四、待发放 {len(todo)} 人")
    if todo:
        show = sorted(todo, key=lambda r: (-(r["gap"] or 0), r["dept"]))[:10]
        rows = [[r["no"], r["name"][:8], r["dept"][:10], r["cat"][:12], qty_txt(r["gap"]),
                 r["size"] or "—", "新人" if r["newbie"] else ("到期" if r["due"] else "")]
                for r in show]
        print_table(["工号", "姓名", "部门", "品类", "缺发", "尺码", "备注"], rows)
        if len(todo) > 10:
            print(f"  （还有 {len(todo) - 10} 人，见「待发放」表）")

    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条" + ("（先跑 check 看怎么改）" if bad else ""))
    print("\n已生成：")
    print(f"  {xls}")
    print("    5 张表：明细（一人一品类一行）、待发放、按部门、采购建议、异常清单")
    print(f"    净缺口按「应发合计 − 已发合计」算，超发不能顶别人的缺，实际补发看「待发放」表")
    print("\n说明：应发按年标准算，已发按台账累计；同一人同一品类同一年发得比标准多才叫超发"
          "（跨年换新不算超发）。")
    return 0


def cmd_check(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = read_sheets(f, getattr(a, "sheet", None))
    got = pick_kinds(sheets, {"people", "std", "issue", "stock"})
    if "people" not in got:
        raise hk.UserError("没认出人员名单：表头至少要有 姓名（或工号）+ 部门/岗位")
    _, rows, hrow, cols = got["people"]
    people = parse_people(rows, hrow, cols)
    stds, stock, issues = [], [], []
    if "std" in got:
        _, srows, shrow, scols = got["std"]
        stds = parse_std(srows, shrow, scols)
    if "stock" in got:
        _, srows, shrow, scols = got["stock"]
        stock = parse_stock(srows, shrow, scols)
    if "issue" in got:
        _, irows, ihrow, icols = got["issue"]
        issues = parse_issue(irows, ihrow, icols)
    if not stds:
        raise hk.UserError("没认出工装标准：表头要有 岗位、品类、年发放数量 三列")

    asof = base_date(a)
    res = compute(people, stds, issues, stock, asof)
    bad = [p for p in res["probs"] if p[0] == "✘"]
    warn = [p for p in res["probs"] if p[0] == "⚠"]
    info = [p for p in res["probs"] if p[0] == "·"]

    print(f"工装台账数据检查：{f.name}　人员 {len(people)} 人、发放 {len(issues)} 条　基准日 {asof.isoformat()}")
    print("读到的表：" + "、".join(f"{KIND_NAME[k]}「{got[k][0]}」" for k in ("people", "std", "issue", "stock") if k in got))
    if "stock" not in got:
        print("  ⚠ 没有库存表：库存缺口和采购预算算不出来")
    print()

    def dump(items, tag, head):
        if not items:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items)}）")
        for i, (lv, who, rn, what, fix) in enumerate(items, 1):
            print(f"  {i}. {who}（第 {rn} 行）　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话应发、缺发和采购预算都会算错")
    print()
    dump(warn, "⚠", "留意：尺码、入职日或数量对不上")
    print()
    dump(info, "·", "看情况：到期该换、新人待观察")
    print(f"\n合计：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")

    ok, lines = selftest()
    print(f"\n内置自检：{sum(1 for x in lines if x[0])}/{len(lines)} 通过")
    for good, text in lines:
        if not good:
            print(f"  ✘ {text}")
    if bad or not ok:
        print("先把 ✘ 和自检失败处理掉，再跑 ledger；不然采购预算不可信。")
        return 2
    print("✘ 没有，自检全过；可以跑 ledger 出台账和采购建议。")
    return 0


# ---------- 内置自检 ----------

def _p(no, name, dept, post, hire=None, size=""):
    return {"row": 0, "no": no, "name": name, "dept": dept, "post": post, "hire": hire,
            "hire_raw": "" if hire else "", "size": size, "newbie": False}


def _s(post, cat, qty, cycle=None, price=None):
    return {"row": 0, "post": post, "cat": cat, "qty": qty, "cycle": cycle, "price": price}


def _i(no, name, cat, size, d, qty):
    return {"row": 0, "no": no, "name": name, "cat": cat, "size": size, "date": d,
            "date_raw": d.isoformat() if d else "", "qty": qty, "by": "", "person": None}


def _k(fn):
    try:
        return fn(), None
    except Exception as e:  # noqa: BLE001
        return None, f"{type(e).__name__}: {e}"


def selftest():
    out = []

    def chk(name, got, want):
        ok = got == want
        out.append((ok, f"{name}：得到 {got!r}，应为 {want!r}"))
        return ok

    asof = date(2026, 12, 31)
    # 100 人：一线 60（生产一部 25、生产二部 20、质检部 15）、管理 40
    people, issues = [], []
    for i in range(1, 61):
        dept = "生产一部" if i <= 25 else ("生产二部" if i <= 45 else "质检部")
        people.append(_p(f"E{i:03d}", f"一线{i}", dept, "一线", date(2024, 3, 1)))
    for i in range(61, 101):
        dept = "行政部" if i <= 75 else ("财务部" if i <= 90 else "销售部")
        people.append(_p(f"E{i:03d}", f"管理{i}", dept, "管理", date(2023, 5, 1)))
    for i, p in enumerate(people):
        if i < 60:
            cat = "一线工装"
            d = date(2025, 6, 1) if i < 20 else date(2026, 6, 1)
        else:
            cat = "管理工装"
            d = date(2026, 6, 1)
        issues.append(_i(p["no"], p["name"], cat, "L", d, 1))
    stds = [_s("一线", "一线工装", 2, 365, 150), _s("管理", "管理工装", 1, 365, 260)]
    stock = [{"row": 0, "cat": "一线工装", "size": "L", "qty": 40, "price": 150}]
    res, err = _k(lambda: compute(people, stds, list(issues), stock, asof))
    if err:
        out.append((False, f"100 人场景跑挂了：{err}"))
    else:
        t = res["tot"]
        chk("100 人一线应发", t["need"] - 40, 120)
        chk("一线缺发 60 套", next((r[4] for r in res["cats"] if r[0] == "一线工装"), None), 60)
        chk("一线超发 0 套", next((r[5] for r in res["cats"] if r[0] == "一线工装"), None), 0)
        chk("管理缺发 0 套", next((r[6] for r in res["cats"] if r[0] == "管理工装"), None), 0)
        chk("到期该换 20 人", t["due"], 20)
        cat = next(r for r in res["cats"] if r[0] == "一线工装")
        chk("库存 40 → 库存缺口 20 套", cat[8], 20)
        chk("单价 150 → 采购预算 3000.00 元", cat[10], 3000.0)
        chk("生产一部 25 人净缺口 25 套",
            next((r[6] for r in res["depts"] if r[0] == "生产一部"), None), 25)
        chk("总净缺口 60 套", t["net"], 60)

    # 超发：同一人同年 3 套，标准 2 套
    p1 = [_p("X01", "张三", "生产一部", "一线", date(2024, 1, 1))]
    iss = [_i("X01", "张三", "一线工装", "L", date(2026, 3, 1), 1),
           _i("X01", "张三", "一线工装", "L", date(2026, 6, 1), 1),
           _i("X01", "张三", "一线工装", "L", date(2026, 9, 1), 1)]
    r2, err = _k(lambda: compute(p1, [_s("一线", "一线工装", 2, 365, 150)], iss, [], asof))
    if err:
        out.append((False, f"超发场景跑挂了：{err}"))
    else:
        row = r2["rows"][0]
        chk("超发 3 套 − 标准 2 套 = 1 套", row["over"], 1)
        chk("超发的人缺发为 0", row["gap"], 0)

    # 新人：入职不满 90 天单列
    pa = [_p("N01", "李四", "行政部", "管理", date(2026, 12, 1))]
    pb = [_p("N02", "王五", "行政部", "管理", date(2026, 3, 1))]
    r3, err = _k(lambda: compute(pa + pb, [_s("管理", "管理工装", 1, 365, 260)], [], [], asof))
    if err:
        out.append((False, f"新人场景跑挂了：{err}"))
    else:
        chk("入职 30 天算新人", r3["rows"][0]["newbie"], True)
        chk("入职 300 天不算新人", r3["rows"][1]["newbie"], False)

    # 到期边界：超过 365 天才换
    pd = [_p("D01", "赵六", "生产一部", "一线", date(2024, 1, 1)),
          _p("D02", "钱七", "生产一部", "一线", date(2024, 1, 1))]
    i4 = [_i("D01", "赵六", "一线工装", "L", asof - timedelta(days=366), 1),
          _i("D02", "钱七", "一线工装", "L", asof - timedelta(days=365), 1)]
    r4, err = _k(lambda: compute(pd, [_s("一线", "一线工装", 2, 365, 150)], i4, [], asof))
    if err:
        out.append((False, f"到期场景跑挂了：{err}"))
    else:
        chk("366 天前发的到期该换", r4["rows"][0]["due"], True)
        chk("整 365 天还不算到期", r4["rows"][1]["due"], False)

    # 尺码缺失：列异常但不阻断计算
    i5 = [_i("Z01", "孙八", "一线工装", "", date(2026, 6, 1), 2)]
    i5[0]["size"] = ""
    r5, err = _k(lambda: compute([_p("Z01", "孙八", "质检部", "一线", date(2024, 1, 1))],
                                 [_s("一线", "一线工装", 2, 365, 150)], i5, [], asof))
    if err:
        out.append((False, f"尺码缺失场景跑挂了：{err}"))
    else:
        chk("尺码缺失仍算出已发 2 套", r5["rows"][0]["issued"], 2)
        chk("尺码缺失有异常提示", any("尺码" in p[3] for p in r5["probs"]), True)

    # 岗位没标准
    r6, err = _k(lambda: compute([_p("U01", "周九", "行政部", "保洁", date(2024, 1, 1))],
                                 [_s("一线", "一线工装", 2, 365, 150)], [], [], asof))
    if err:
        out.append((False, f"岗位没标准场景跑挂了：{err}"))
    else:
        chk("岗位没标准不影响其他人", r6["tot"]["nostd"], 1)
        chk("岗位没标准有 ✘ 提示", any(p[0] == "✘" and "没有工装标准" in p[3] for p in r6["probs"]), True)

    return all(x[0] for x in out), out


def cmd_selftest(a):
    ok, lines = selftest()
    print("工装台账内置自检（用代码里的小例子逐项断言，不读文件）")
    for good, text in lines:
        print(("  ✔ " if good else "  ✘ ") + text)
    print(f"\n{sum(1 for x in lines if x[0])}/{len(lines)} 通过")
    return 0 if ok else 2


# ---------- 示例数据 ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    asof = base_date(a)
    SUR = list("王李张刘陈杨黄赵吴周徐孙马朱胡郭何高林罗")
    GIV = ["伟", "芳", "强", "静", "磊"]
    depts = ([("生产一部", "一线", 25), ("生产二部", "一线", 20), ("质检部", "一线", 15)]
             + [("行政部", "管理", 15), ("财务部", "管理", 15), ("销售部", "管理", 10)])
    people, n = [], 1
    for dept, post, cnt in depts:
        for _ in range(cnt):
            name = SUR[(n - 1) % 20] + GIV[(n - 1) // 20]
            hire = asof - timedelta(days=35 if n == 1 else (60 if n == 2 else 400 + (n * 7) % 900))
            people.append({"no": f"E{n:03d}", "name": name, "dept": dept, "post": post,
                           "hire": hire, "size": ["M", "L", "XL", "XXL"][n % 4]})
            n += 1

    def this_year(off):
        d = asof - timedelta(days=off)
        return d if d.year == asof.year else date(asof.year, 1, 1)

    issues = []

    def add_issue(no, name, cat, size, d, qty):
        issues.append({"no": no, "name": name, "cat": cat, "size": size, "date": d, "qty": qty})

    # 一线 E001/E002 是新人，还没发；E003 今年发了 3 套（超发 1 套）；E004–E023 上次发放超过 365 天
    for i, p in enumerate(people, 1):
        if p["post"] == "一线":
            if i <= 2:
                continue
            if i == 3:
                for k in range(3):
                    add_issue(p["no"], p["name"], "一线工装", p["size"], this_year(40 + k * 10), 1)
            elif 4 <= i <= 23:
                add_issue(p["no"], p["name"], "一线工装", p["size"], asof - timedelta(days=400), 1)
            else:
                add_issue(p["no"], p["name"], "一线工装", p["size"], this_year(120), 1)
        else:
            add_issue(p["no"], p["name"], "管理工装", p["size"], this_year(90), 1)

    # 故意留的问题：E010 那条尺码空着；E999 不在人员名单里
    for x in issues:
        if x["no"] == "E010":
            x["size"] = ""
    add_issue("E999", "临时工赵四", "一线工装", "L", this_year(30), 1)

    stds = [("一线", "一线工装", 2, 365, 150), ("管理", "管理工装", 1, 365, 260)]
    stock = [("一线工装", "M", 10, 150), ("一线工装", "L", 15, 150), ("一线工装", "XL", 15, 150),
             ("管理工装", "L", 25, 260), ("管理工装", "XL", 25, 260)]

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "工装台账.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "工装台账.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    fill = PatternFill("solid", fgColor="DCE6F1")

    def sheet(title, head, rows, fmts=None, widths=None):
        ws = wb.create_sheet(title)
        for j, h in enumerate(head, 1):
            c = ws.cell(1, j, h)
            c.font = Font(bold=True)
            c.fill = fill
            c.alignment = Alignment(horizontal="center")
        for i, r in enumerate(rows, 2):
            for j, v in enumerate(r, 1):
                c = ws.cell(i, j, v)
                if fmts and j in fmts:
                    c.number_format = fmts[j]
        for j, w in enumerate(widths or [12] * len(head), 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        return ws

    wb.remove(wb.active)
    sheet("人员", ["工号", "姓名", "部门", "岗位", "入职日", "尺码"],
          [(p["no"], p["name"], p["dept"], p["post"], p["hire"], p["size"]) for p in people],
          {5: "yyyy-mm-dd"}, [10, 10, 12, 8, 12, 7])
    sheet("标准", ["岗位", "品类", "年发放数量", "更换周期(天)", "单价(元)"],
          stds, None, [10, 14, 12, 12, 10])
    sheet("发放记录", ["工号", "姓名", "品类", "尺码", "发放日", "数量", "经手人"],
          [(x["no"], x["name"], x["cat"], x["size"], x["date"], x["qty"],
            "刘敏" if x["no"] != "E999" else "何静") for x in issues],
          {5: "yyyy-mm-dd"}, [10, 12, 14, 7, 12, 7, 9])
    sheet("库存", ["品类", "尺码", "库存数量", "单价(元)"], stock, None, [14, 7, 10, 10])

    wb.save(str(out))

    print(f"已存：{out}（4 张表：人员、标准、发放记录、库存）")
    print(f"基准日 {asof.isoformat()}。这份示例是 100 人，按题面场景造的，跑 ledger 应该看到：")
    print("  一线 60 人 × 标准 2 套 = 应发 120 套；57 人各 1 套 + E003 3 套 = 已发 60 套 → 缺 60 套（E001、E002 是新人还没发）")
    print("  管理 40 人 × 标准 1 套 = 应发 40 套；已发 40 套 → 缺 0 套")
    print("  E004–E023 共 20 人上次发放超过 365 天 → 到期该换 20 人")
    print("  E003 今年发了 3 套、标准 2 套 → 超发 1 套")
    print("  一线工装库存 40 套、净缺口 60 套 → 库存缺口 20 套，单价 150 元 → 采购预算 3,000.00 元")
    print("  E001、E002 入职不满 90 天 → 新人待观察/可延后")
    print("  故意留的问题：E010 那条发放记录尺码空着；E999 不在人员名单里")
    print("\n接着跑：check 工装台账.xlsx　和　ledger 工装台账.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读人员/标准/发放/库存表，能写台账 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("本技能不需要 Word、不需要联网。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ui.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("ledger", help="出工装发放台账、待发放清单和采购建议")
    c.add_argument("file")
    c.add_argument("--sheet", help="只在某个工作表里找（默认整个工作簿自动认）")
    c.add_argument("--as-of", help="按哪天算（默认今天），试数据时用")
    c.add_argument("--new-days", type=int, default=NEW_DAYS, help="入职几天内算新人（默认 90）")
    c.add_argument("--exclude-new", action="store_true",
                   help="新人的缺口不算进采购（默认算，只是标「可延后」）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="查台账数据 + 跑内置自检")
    c.add_argument("file")
    c.add_argument("--sheet")
    c.add_argument("--as-of", help="按哪天算（默认今天）")
    c = s.add_parser("selftest", help="只跑内置自检，不读文件")
    c = s.add_parser("sample", help="造一份 100 人的示例台账（故意留问题）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--as-of", help="按哪天算（默认今天）")
    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "selftest": cmd_selftest,
                      "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
