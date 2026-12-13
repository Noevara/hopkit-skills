"""计件工资核算：读产量记录（日期、工号、姓名、产品、工序、合格数、返工数、报废数）和工序单价表
（工序、单价，可带返工扣款、报废扣款倍数），算计件金额、返工扣款、报废扣款、月保底补差和超产奖励，
按人按月汇总，出工资明细 Excel、按工序明细、异常清单和个人工资条。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
from datetime import date, datetime, timedelta
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("计件工资只按产量记录和单价表算：单价、扣款标准、保底和超产规则以公司制度和当地规定为准，"
            "脚本不替你定标准；保底工资请按用工所在地的月最低工资标准填写。")

D = Decimal
D0 = Decimal("0")
D2 = Decimal("0.01")

ALIASES = {
    "date": ("日期", "生产日期", "报工日期", "完工日期", "计件日期", "当天", "日"),
    "emp": ("工号", "员工编号", "员工号", "职工号", "员工工号", "人员编号", "编号"),
    "name": ("姓名", "员工姓名", "员工", "人员", "名字", "工人"),
    "prod": ("产品", "产品名称", "品名", "型号", "货品", "款式"),
    "step": ("工序", "工序名称", "工步", "工艺", "工种", "加工工序"),
    "ok": ("合格数", "合格件数", "合格数量", "合格", "完成数", "完成件数", "良品数", "计件数", "产量"),
    "rework": ("返工数", "返工件数", "返工数量", "返工", "返修数", "返修", "返修数量"),
    "scrap": ("报废数", "报废件数", "报废数量", "报废", "废品数", "废品", "不良数"),
    "note": ("备注", "说明"),
}
ROLE_ORDER = ["date", "emp", "name", "prod", "step", "ok", "rework", "scrap", "note"]
ROLE_NAME = {"date": "日期", "emp": "工号", "name": "姓名", "prod": "产品", "step": "工序",
             "ok": "合格数", "rework": "返工数", "scrap": "报废数", "note": "备注"}

RATE_ALIASES = {
    "step": ("工序", "工序名称", "工步", "工种", "加工工序"),
    "price": ("单价", "计件单价", "工序单价", "元/件", "单价元", "单位工价", "工价"),
    "rework_fee": ("返工扣款", "返工单价", "返工扣款单价", "返工每件扣款", "返工扣款元"),
    "scrap_mult": ("报废倍数", "报废扣款倍数", "报废系数", "废品倍数", "报废扣款系数"),
    "note": ("备注", "说明"),
}
RATE_ORDER = ["step", "price", "rework_fee", "scrap_mult", "note"]
RATE_NAME = {"step": "工序", "price": "单价", "rework_fee": "返工扣款", "scrap_mult": "报废倍数", "note": "备注"}

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


# ---------- 小工具 ----------

def q2(x):
    return Decimal(x).quantize(D2, rounding=ROUND_HALF_UP)


def dec(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, Decimal):
        return v
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "")
    s = s.replace("（", "(").replace("）", ")").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    s = s.replace("元", "").replace("件", "").replace("个", "")
    if not re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s):
        return None
    x = Decimal(s)
    return -x if neg else x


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


def find_header(rows, aliases, order, key_roles):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = sum(3 for r_ in key_roles if r_ in cols) + len(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet")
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
                out.append((name, rows[:50000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


def pick_sheet(sheets, aliases, order, key_roles, prefer=None):
    if prefer:
        for name, rows in sheets:
            if name == prefer:
                return name, rows
        raise hk.UserError(f"没有叫「{prefer}」的表；这个文件里有：{'、'.join(n for n, _ in sheets)}")
    best = None
    for name, rows in sheets:
        h, cols = find_header(rows, aliases, order, key_roles)
        sc = (sum(3 for r_ in key_roles if r_ in cols) + len(cols)) if h is not None else -1
        if best is None or sc > best[0]:
            best = (sc, name, rows)
    return best[1], best[2]


def month_of(d):
    return f"{d.year:04d}-{d.month:02d}"


def fmt(x):
    return "—" if x is None else f"{x:,.2f}"


# ---------- 读表 ----------

def load_rates(path, sheet=None):
    f = hk.need_file(path)
    name, rows = pick_sheet(open_book(f, sheet), RATE_ALIASES, RATE_ORDER, ["step", "price"])
    hrow, cols = find_header(rows, RATE_ALIASES, RATE_ORDER, ["step", "price"])
    if hrow is None or "step" not in cols or "price" not in cols:
        raise hk.UserError("单价表里没认到「工序」和「单价」两列：表头照着 sample 造的写")
    rates, problems = {}, []

    def g(r, role):
        i = cols.get(role)
        return r[i] if (i is not None and i < len(r)) else None

    for ri, r in enumerate(rows[hrow + 1:], start=hrow + 2):
        if all(v is None or str(v).strip() == "" for v in r):
            continue
        step = str(g(r, "step") or "").strip()
        if not step:
            problems.append((ri, "工序", "", "工序名是空的，这一行不算"))
            continue
        price = dec(g(r, "price"))
        if price is None:
            problems.append((ri, step, "单价", "单价没填或认不出，这一行不算"))
            continue
        if price < 0:
            problems.append((ri, step, "负的单价", "单价不能是负数，这一行不算"))
            continue
        if step in rates:
            problems.append((ri, step, "工序重复", "同一条工序写了两次，按第一条算，请删掉重复行"))
            continue
        rf = dec(g(r, "rework_fee"))
        sm = dec(g(r, "scrap_mult"))
        rates[step] = {"price": price,
                       "rework_fee": rf if (rf is not None and rf >= 0) else None,
                       "scrap_mult": sm if (sm is not None and sm >= 0) else None}
    if not rates:
        raise hk.UserError("单价表里一条有效单价都没有")
    return rates, problems, (name, hrow, cols)


def load_records(path, sheet=None):
    f = hk.need_file(path)
    name, rows = pick_sheet(open_book(f, sheet), ALIASES, ROLE_ORDER, ["step", "ok"])
    hrow, cols = find_header(rows, ALIASES, ROLE_ORDER, ["step", "ok"])
    if hrow is None or "step" not in cols or "ok" not in cols:
        raise hk.UserError("产量表里没认到「工序」和「合格数」两列：表头照着 sample 造的写")
    recs, bad_rows = [], []

    def g(r, role):
        i = cols.get(role)
        return r[i] if (i is not None and i < len(r)) else None

    for ri, r in enumerate(rows[hrow + 1:], start=hrow + 2):
        if all(v is None or str(v).strip() == "" for v in r):
            continue
        d = parse_date(g(r, "date"))
        step = str(g(r, "step") or "").strip()
        emp = str(g(r, "emp") or "").strip()
        name_ = str(g(r, "name") or "").strip()
        prod = str(g(r, "prod") or "").strip()
        ok = dec(g(r, "ok"))
        rw = dec(g(r, "rework"))
        sc = dec(g(r, "scrap"))
        if d is None:
            bad_rows.append((ri, str(g(r, "date") or "（空）"), "日期认不出", "写成 2026-11-03 这种；认不出的行不算"))
            continue
        if not step:
            bad_rows.append((ri, f"{d} {name_ or emp}", "工序空着", "补上工序名，空着算不了计件"))
            continue
        if not emp and not name_:
            bad_rows.append((ri, f"{d}", "没有工号和姓名", "至少填一个，不然没法归到人"))
            continue
        if ok is None:
            if str(g(r, "ok") or "").strip():
                bad_rows.append((ri, f"{d} {name_ or emp}", f"合格数「{g(r, 'ok')}」认不出",
                                 "写成数字；这一行按 0 件算"))
            ok = D0
        for label, v in (("合格数", ok), ("返工数", rw), ("报废数", sc)):
            if v is not None and v < 0:
                bad_rows.append((ri, f"{d} {name_ or emp}", f"{label}是负数", "改成正数；负数按 0 算"))
        ok = max(ok, D0)
        rw = max(rw or D0, D0)
        sc = max(sc or D0, D0)
        recs.append({"row": ri, "date": d, "emp": emp, "name": name_, "prod": prod,
                     "step": step, "ok": ok, "rework": rw, "scrap": sc})
    if not recs:
        raise hk.UserError("产量记录里一条有效数据都没有")
    return recs, bad_rows, (name, hrow, cols)


# ---------- 计算 ----------

def compute(recs, rates, opt):
    """按 (月份, 工号或姓名) 汇总。opt: floor, target, bounty, rework_fee, scrap_mult"""
    groups, anoms = {}, []
    for r in recs:
        rt = rates.get(r["step"])
        if rt is None:
            anoms.append({"row": r["row"], "date": r["date"], "emp": r["emp"], "name": r["name"],
                          "step": r["step"], "type": "工序不在单价表",
                          "fix": "在单价表里补这条工序的单价，或改用单价表里的写法；这一笔不计件"})
            continue
        key = (month_of(r["date"]), r["emp"] or ("name:" + r["name"]))
        g = groups.setdefault(key, {"month": month_of(r["date"]), "emp": r["emp"], "name": r["name"],
                                    "steps": {}})
        if not g["name"] and r["name"]:
            g["name"] = r["name"]
        st = g["steps"].setdefault((r["prod"], r["step"]), {"prod": r["prod"], "step": r["step"],
                                                           "price": rt["price"], "ok": D0,
                                                           "rework": D0, "scrap": D0})
        st["ok"] += r["ok"]
        st["rework"] += r["rework"]
        st["scrap"] += r["scrap"]

    out = []
    for g in groups.values():
        piece = D0
        rework_fee = D0
        scrap_fee = D0
        qty_ok = D0
        for st in g["steps"].values():
            rt = rates[st["step"]]
            piece += st["ok"] * st["price"]
            st["piece"] = q2(st["ok"] * st["price"])
            rf = rt["rework_fee"] if rt["rework_fee"] is not None else opt["rework_fee"]
            st["rework_fee"] = q2(st["rework"] * rf)
            sm = rt["scrap_mult"] if rt["scrap_mult"] is not None else opt["scrap_mult"]
            st["scrap_fee"] = q2(st["scrap"] * st["price"] * sm)
            rework_fee += st["rework_fee"]
            scrap_fee += st["scrap_fee"]
            qty_ok += st["ok"]
        piece = q2(piece)
        rework_fee = q2(rework_fee)
        scrap_fee = q2(scrap_fee)
        net = q2(piece - rework_fee - scrap_fee)
        floor = opt["floor"]
        diff = D0
        if floor > 0 and net < floor:
            diff = q2(floor - net)
        base = q2(max(net, floor)) if floor > 0 else net
        excess = max(qty_ok - opt["target"], D0) if opt["target"] > 0 else D0
        bounty = q2(excess * opt["bounty"])
        payable = q2(base + bounty)
        out.append({"month": g["month"], "emp": g["emp"], "name": g["name"],
                    "steps": sorted(g["steps"].values(), key=lambda s: (s["prod"], s["step"])),
                    "qty_ok": qty_ok, "piece": piece, "rework_fee": rework_fee, "scrap_fee": scrap_fee,
                    "net": net, "floor": floor, "diff": diff, "excess": excess, "bounty": bounty,
                    "payable": payable})
    out.sort(key=lambda p: (p["month"], -p["payable"], p["name"] or p["emp"]))
    return out, anoms


def validate(recs, rates, bad_rows, rate_problems, opt):
    issues = []
    for ri, role, what, fix in bad_rows:
        issues.append((ri, role, "", what, fix))
    for ri, step, what, fix in rate_problems:
        issues.append((ri, "单价表", step, what, fix))
    seen = {}
    for r in recs:
        if r["step"] not in rates:
            continue
        k = (r["date"], r["emp"] or r["name"], r["prod"], r["step"])
        seen.setdefault(k, []).append(r["row"])
    for (d, who, prod, step), rws in seen.items():
        if len(rws) > 1:
            issues.append((rws[0], f"{d} {who}", step,
                           f"同一天同一道工序报了 {len(rws)} 行",
                           "如果是一天多批就保留（会合并算），重复录的行请删掉"))
    if opt["floor"] <= 0:
        issues.append((0, "", "", "没设月保底工资",
                       "保底按用工所在地的月最低工资标准填 --floor；不设就填 0（本脚本不内置任何地区数值）"))
    for r in recs:
        if r["ok"] == 0 and r["rework"] == 0 and r["scrap"] == 0:
            issues.append((r["row"], f"{r['date']} {r['name'] or r['emp']}", r["step"],
                           "三个数量都是 0", "核对一下是不是漏填；不影响计算"))
    return issues


# ---------- 输出 Excel ----------

def write_xlsx(out, persons, anoms, issues, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")

    def table(sh, head, rows_, widths, money_cols=(), int_cols=(), warns=()):
        for j, h in enumerate(head, 1):
            c = sh.cell(1, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", wrap_text=True)
        sh.freeze_panes = "A2"
        for j, w in enumerate(widths, 1):
            sh.column_dimensions[get_column_letter(j)].width = w
        for r, vals in enumerate(rows_, 2):
            for j, v in enumerate(vals, 1):
                if isinstance(v, Decimal):
                    v = float(v)
                c = sh.cell(r, j, v)
                if j in money_cols:
                    c.number_format = "#,##0.00"
                elif j in int_cols:
                    c.number_format = "#,##0.###"
            if r - 2 in warns:
                for j in range(1, len(head) + 1):
                    sh.cell(r, j).fill = warns[r - 2]

    wb = Workbook()
    sh = wb.active
    sh.title = "工资汇总"
    head = ["月份", "工号", "姓名", "合格件数", "计件金额", "返工扣款", "报废扣款", "计件净额",
            "月保底", "保底补差", "超产件数", "超产奖励", "应发工资", "说明"]
    rows_, warns = [], {}
    for i, p in enumerate(persons):
        note = []
        if p["diff"] > 0:
            note.append(f"按保底补足 {fmt(p['diff'])} 元")
        if p["bounty"] > 0:
            note.append(f"超产 {p['excess']:g} 件，奖 {fmt(p['bounty'])} 元")
        if p["net"] < 0:
            note.append("扣款超过计件金额")
            warns[i] = red
        rows_.append([p["month"], p["emp"], p["name"], float(p["qty_ok"]), float(p["piece"]),
                      float(p["rework_fee"]), float(p["scrap_fee"]), float(p["net"]),
                      float(p["floor"]), float(p["diff"]), float(p["excess"]), float(p["bounty"]),
                      float(p["payable"]), "；".join(note) or "按计件金额发放"])
    table(sh, head, rows_, [9, 10, 10, 10, 11, 10, 10, 11, 9, 10, 9, 10, 11, 34],
          money_cols=(5, 6, 7, 8, 9, 10, 12, 13), int_cols=(4, 11), warns=warns)

    sh2 = wb.create_sheet("工序明细")
    head2 = ["月份", "工号", "姓名", "产品", "工序", "单价", "合格件数", "计件金额",
             "返工数", "返工扣款", "报废数", "报废扣款"]
    rows2 = []
    for p in persons:
        for s in p["steps"]:
            rows2.append([p["month"], p["emp"], p["name"], s["prod"], s["step"], float(s["price"]),
                          float(s["ok"]), float(s["piece"]), float(s["rework"]),
                          float(s["rework_fee"]), float(s["scrap"]), float(s["scrap_fee"])])
    table(sh2, head2, rows2, [9, 10, 10, 16, 12, 9, 10, 11, 9, 10, 9, 10],
          money_cols=(6, 8, 10, 12), int_cols=(7, 9, 11))

    sh3 = wb.create_sheet("异常清单")
    head3 = ["行号", "日期或对象", "工序", "问题", "怎么处理"]
    rows3 = [[a["row"], f"{a['date']} {a['name'] or a['emp']}", a["step"], a["type"], a["fix"]]
             for a in anoms]
    rows3 += [[i[0] or "", i[1], i[2], i[3], i[4]] for i in issues]
    table(sh3, head3, rows3, [7, 22, 14, 34, 48])

    sh4 = wb.create_sheet("工资条")
    r = 1
    c = sh4.cell(r, 1, "个人工资条（一人一段，可打印裁开）")
    c.font = Font(bold=True, size=12)
    sh4.column_dimensions["A"].width = 10
    sh4.column_dimensions["B"].width = 14
    sh4.column_dimensions["C"].width = 10
    sh4.column_dimensions["D"].width = 12
    sh4.column_dimensions["E"].width = 12
    sh4.column_dimensions["F"].width = 12
    r += 2
    for p in persons:
        sh4.cell(r, 1, "月份").font = Font(bold=True)
        sh4.cell(r, 2, p["month"])
        sh4.cell(r, 4, "工号 / 姓名").font = Font(bold=True)
        sh4.cell(r, 5, f"{p['emp']}  {p['name']}")
        r += 1
        for j, h in enumerate(["产品", "工序", "单价", "合格件数", "计件金额"], 1):
            cc = sh4.cell(r, j, h)
            cc.font = Font(bold=True)
            cc.fill = head_fill
        r += 1
        for s in p["steps"]:
            for j, v in enumerate([s["prod"], s["step"], float(s["price"]), float(s["ok"]),
                                   float(s["piece"])], 1):
                cc = sh4.cell(r, j, v)
                if j in (3, 5):
                    cc.number_format = "#,##0.00"
            r += 1
        lines = [("计件合计", p["piece"]), ("返工扣款", -p["rework_fee"]),
                 ("报废扣款", -p["scrap_fee"]), ("计件净额", p["net"])]
        if p["diff"] > 0:
            lines.append(("保底补差", p["diff"]))
        if p["bounty"] > 0:
            lines.append(("超产奖励", p["bounty"]))
        for label, v in lines:
            sh4.cell(r, 4, label)
            cc = sh4.cell(r, 5, float(v))
            cc.number_format = "#,##0.00"
            r += 1
        cc = sh4.cell(r, 4, "应发工资")
        cc.font = Font(bold=True)
        cc = sh4.cell(r, 5, float(p["payable"]))
        cc.font = Font(bold=True)
        cc.number_format = "#,##0.00"
        cc.fill = yellow
        r += 3

    ws = wb.create_sheet("说明")
    info = [("数据来源", meta["src"]), ("单价表", meta["rate_src"]),
            ("产量行数", meta["n_rows"]), ("单价工序数", meta["n_rates"]),
            ("月份", meta["months"] or "全部"),
            ("返工扣款", f"每件 {meta['rework_fee']} 元（单价表「返工扣款」列可按工序覆盖）"),
            ("报废扣款", f"单价 × {meta['scrap_mult']}（单价表「报废倍数」列可按工序覆盖）"),
            ("月保底", fmt_rows(meta["floor"])),
            ("超产奖励", f"超过 {meta['target']} 件后每件 {meta['bounty']} 元" if meta["target"] > 0 else "没开"),
            ("口径", "返工不计件、只扣款；报废不计件、按单价乘倍数扣；工序不在单价表的计入异常清单，不计件"),
            ("提醒", DISCLAIM)]
    for i, (k, v) in enumerate(info, 1):
        ws.cell(i, 1, k).font = Font(bold=True)
        ws.cell(i, 2, v)
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 90
    wb.save(str(out))


def fmt_rows(x):
    return "没开（0）" if x <= 0 else f"{x:,.2f} 元"


# ---------- 命令 ----------

def do_calc(a, quiet=False):
    rates, rate_problems, rmeta = load_rates(a.rates, a.rates_sheet)
    recs, bad_rows, meta = load_records(a.file, a.sheet)
    if a.month:
        if not re.fullmatch(r"\d{4}-\d{1,2}", a.month):
            raise hk.UserError("--month 写成 2026-11 这样")
        y, m = a.month.split("-")
        a.month = f"{int(y):04d}-{int(m):02d}"
        recs = [r for r in recs if month_of(r["date"]) == a.month]
        if not recs:
            raise hk.UserError(f"产量记录里没有 {a.month} 的数据")
    opt = {"floor": D(str(a.floor)), "target": D(str(a.target)), "bounty": D(str(a.bounty)),
           "rework_fee": D(str(a.rework_fee)), "scrap_mult": D(str(a.scrap_mult))}
    for k in ("floor", "target", "bounty", "rework_fee", "scrap_mult"):
        if opt[k] < 0:
            raise hk.UserError("--floor / --target / --bounty / --rework-fee / --scrap-mult 都不能是负数")
    persons, anoms = compute(recs, rates, opt)
    issues = validate(recs, rates, bad_rows, rate_problems, opt)
    months = sorted({p["month"] for p in persons})
    print(f"读到 {meta[0]}：{len(recs)} 行产量记录，跳过 {len(bad_rows)} 行有问题的")
    print(f"单价表 {rmeta[0]}：{len(rates)} 道工序")
    print(f"月份：{'、'.join(months)}{'（按 --month 过滤）' if a.month else ''}；人数：{len(persons)}")
    if not quiet:
        head = ["月份", "姓名", "合格件数", "计件", "返工扣", "报废扣", "净额", "补差", "超产奖", "应发"]
        print_table(head, [[p["month"], p["name"] or p["emp"], f"{p['qty_ok']:g}", fmt(p["piece"]),
                            fmt(p["rework_fee"]), fmt(p["scrap_fee"]), fmt(p["net"]), fmt(p["diff"]),
                            fmt(p["bounty"]), fmt(p["payable"])] for p in persons])
        tot = sum((p["payable"] for p in persons), D0)
        print(f"合计应发：{fmt(tot)} 元")
        if anoms:
            print(f"\n异常 {len(anoms)} 笔（不计件）：")
            for x in anoms[:10]:
                print(f"  第 {x['row']} 行 {x['date']} {x['name'] or x['emp']} {x['step']}：{x['type']}")
            if len(anoms) > 10:
                print(f"  ……还有 {len(anoms) - 10} 笔，见 Excel「异常清单」")
        if issues:
            print(f"数据检查有 {len(issues)} 条提示，详见 Excel「异常清单」")
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    outdir.mkdir(parents=True, exist_ok=True)
    out = hk.new_path(outdir / "计件工资.xlsx")
    write_xlsx(out, persons, anoms, issues,
               {"src": f"{meta[0]}（表头第 {meta[1] + 1} 行）", "rate_src": f"{rmeta[0]}（表头第 {rmeta[1] + 1} 行）",
                "n_rows": len(recs) + len(bad_rows), "n_rates": len(rates),
                "months": "、".join(months), "scrap_mult": f"{opt['scrap_mult']:g}",
                "rework_fee": f"{opt['rework_fee']:g}",
                "floor": opt["floor"], "target": opt["target"], "bounty": opt["bounty"]})
    print(f"\n出好了：{out}")
    print("  5 张表：工资汇总、工序明细、异常清单、工资条（一人一段，可打印裁开）、说明")
    return 0, out


def cmd_calc(a):
    do_calc(a)
    return 0


def print_table(head, rows):
    widths = [max(display_len(str(h)), *(display_len(str(r[i])) for r in rows)) if rows else display_len(str(h))
              for i, h in enumerate(head)]
    print("  " + "  ".join(pad(str(h), w) for h, w in zip(head, widths)))
    print("  " + "  ".join("-" * w for w in widths))
    for r in rows:
        print("  " + "  ".join(pad(str(v), w, right=True) for v, w in zip(r, widths)))


def display_len(s):
    return sum(2 if ord(ch) > 127 else 1 for ch in s)


def pad(s, n, right=False):
    gap = max(n - display_len(s), 0)
    return (" " * gap + s) if right else (s + " " * gap)


def cmd_check(a):
    """不带文件：跑内置小例子自检；带文件：额外查一遍数据"""
    fails = []

    def eq(label, got, want):
        if got != want:
            fails.append(f"{label}：算出 {got}，应为 {want}")

    rates = {"车缝": {"price": D("0.80"), "rework_fee": None, "scrap_mult": None},
             "锁边": {"price": D("0.30"), "rework_fee": None, "scrap_mult": None}}
    recs = [
        {"row": 2, "date": date(2026, 11, 3), "emp": "001", "name": "张三", "prod": "A",
         "step": "车缝", "ok": D("2000"), "rework": D("50"), "scrap": D("10")},
        {"row": 3, "date": date(2026, 11, 3), "emp": "001", "name": "张三", "prod": "A",
         "step": "锁边", "ok": D("1000"), "rework": D("0"), "scrap": D("0")},
        {"row": 4, "date": date(2026, 11, 4), "emp": "001", "name": "张三", "prod": "A",
         "step": "检验", "ok": D("500"), "rework": D("0"), "scrap": D("0")},
    ]
    opt = {"floor": D("2000"), "target": D("0"), "bounty": D("0"),
           "rework_fee": D("0.2"), "scrap_mult": D("2")}
    ps, anoms = compute(recs, rates, opt)
    p = ps[0]
    eq("计件金额", p["piece"], D("1900.00"))
    eq("返工扣款", p["rework_fee"], D("10.00"))
    eq("报废扣款", p["scrap_fee"], D("16.00"))
    eq("计件净额", p["net"], D("1874.00"))
    eq("保底补差（保底 2000）", p["diff"], D("126.00"))
    eq("应发工资（保底 2000）", p["payable"], D("2000.00"))
    eq("工序不在单价表的不计件", len(anoms), 1)
    eq("不计件的合格数没进计件", p["qty_ok"], D("3000"))
    # 不设保底：按净额 1874
    opt2 = dict(opt, floor=D("0"))
    p2 = compute(recs, rates, opt2)[0][0]
    eq("不设保底时应发", p2["payable"], D("1874.00"))
    eq("不设保底不补差", p2["diff"], D("0.00"))
    # 超产奖励：目标 2500 件，超出 500 件 × 0.5 元 = 250
    opt3 = dict(opt, target=D("2500"), bounty=D("0.5"))
    p3 = compute(recs, rates, opt3)[0][0]
    eq("超产件数", p3["excess"], D("500"))
    eq("超产奖励", p3["bounty"], D("250.00"))
    eq("保底＋超产应发", p3["payable"], D("2250.00"))
    # 返工、报废扣款都关掉
    opt4 = dict(opt, rework_fee=D("0"), scrap_mult=D("0"), floor=D("0"))
    p4 = compute(recs, rates, opt4)[0][0]
    eq("扣款关掉后净额", p4["net"], D("1900.00"))
    # 单价表按工序覆盖返工扣款：车缝每件 0.5
    rates5 = {"车缝": {"price": D("0.80"), "rework_fee": D("0.5"), "scrap_mult": None},
              "锁边": {"price": D("0.30"), "rework_fee": None, "scrap_mult": None}}
    p5 = compute(recs, rates5, opt)[0][0]
    eq("按工序覆盖返工扣款", p5["rework_fee"], D("25.00"))
    eq("覆盖后净额", p5["net"], D("1859.00"))
    # 金额舍入到分
    eq("金额四舍五入到分", q2(D("1") * D("0.005")), D("0.01"))

    if fails:
        print("✘ 自检没通过：")
        for f in fails:
            print("  -", f)
        return 2
    print("✔ 自检通过：车缝 2000×0.80＝1600、锁边 1000×0.30＝300，计件 1900；")
    print("  返工 50×0.2＝10、报废 10×0.80×2＝16，净额 1874；保底 2000 补差 126，应发 2000；")
    print("  目标 2500 件、每件 0.5 元 → 超产 500 件奖 250，应发 2250；工序不在单价表的不计件。")
    if not a.file:
        print("（要连数据一起查，再加：check 产量记录.xlsx --rates 工序单价.xlsx）")
        return 0
    if not a.rates:
        raise hk.UserError("带了产量记录就要用 --rates 指定工序单价表")
    rates, rate_problems, rmeta = load_rates(a.rates, a.rates_sheet)
    recs, bad_rows, meta = load_records(a.file, a.sheet)
    opt = {"floor": D(str(a.floor)), "target": D(str(a.target)), "bounty": D(str(a.bounty)),
           "rework_fee": D(str(a.rework_fee)), "scrap_mult": D(str(a.scrap_mult))}
    persons, anoms = compute(recs, rates, opt)
    issues = validate(recs, rates, bad_rows, rate_problems, opt)
    print(f"\n数据检查：{meta[0]} {len(recs)} 行有效、{len(bad_rows)} 行跳过；单价表 {len(rates)} 道工序；"
          f"异常 {len(anoms)} 笔")
    for x in anoms:
        print(f"  第 {x['row']} 行 {x['date']} {x['name'] or x['emp']} {x['step']}：{x['type']} → {x['fix']}")
    if not issues and not anoms:
        print("没发现问题。")
        return 0
    for i in issues[:40]:
        where = f"第 {i[0]} 行 " if i[0] else ""
        what = " ".join(x for x in (i[1], i[2]) if x)
        print(f"  {where}{what + '：' if what else ''}{i[3]}" + (f" → {i[4]}" if i[4] else ""))
    if len(issues) > 40:
        print(f"  ……还有 {len(issues) - 40} 条")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill

    outdir = Path(a.out).expanduser() if a.out else Path.cwd()
    if outdir.suffix.lower() == ".xlsx":
        outdir = outdir.parent
    outdir.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "产量记录"
    head = ["日期", "工号", "姓名", "产品", "工序", "合格数", "返工数", "报废数", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
    rows = [
        ("2026-11-03", "001", "张三", "A 款衬衫", "车缝", 1200, 30, 6, ""),
        ("2026-11-17", "001", "张三", "A 款衬衫", "车缝", 800, 20, 4, "下半月"),
        ("2026-11-03", "001", "张三", "A 款衬衫", "锁边", 600, 0, 0, ""),
        ("2026-11-17", "001", "张三", "A 款衬衫", "锁边", 400, 0, 0, ""),
        ("2026-11-04", "001", "张三", "A 款衬衫", "钉扣", 500, 10, 0, "单价表里没有钉扣"),
        ("2026-11-05", "002", "李四", "A 款衬衫", "车缝", 1800, 40, 8, ""),
        ("2026-11-12", "002", "李四", "B 款裙子", "锁边", 1500, 0, 5, ""),
        ("2026-11-20", "003", "王五", "B 款裙子", "裁剪", 3000, 0, 0, ""),
        ("2026-11-08", "003", "王五", "B 款裙子", "裁剪", -20, 0, 0, "故意填负数"),
        ("2026-11-09", "", "赵六", "B 款裙子", "锁边", 900, 15, 0, "没填工号"),
        ("2026-11-10", "004", "", "B 款裙子", "车缝", 700, 0, 0, "没填姓名"),
        ("11月11日", "004", "钱七", "B 款裙子", "车缝", 800, 0, 0, "日期认不出"),
    ]
    for r, vals in enumerate(rows, 2):
        for j, v in enumerate(vals, 1):
            ws.cell(r, j, v)
    for col, w in zip("ABCDEFGHI", [12, 8, 8, 14, 10, 9, 9, 9, 22]):
        ws.column_dimensions[col].width = w

    wb2 = Workbook()
    ws2 = wb2.active
    ws2.title = "工序单价"
    head2 = ["工序", "单价", "返工扣款", "报废倍数", "备注"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
    rates = [
        ("车缝", 0.80, "", "", "元/件"),
        ("锁边", 0.30, "", "", "元/件"),
        ("裁剪", 0.45, "", "", "元/件"),
        ("整烫", 0.25, 0.10, 3, "演示：这道工序返工每件扣 0.10、报废扣 3 倍"),
        ("包装", 0.15, "", "", "元/件"),
    ]
    for r, vals in enumerate(rates, 2):
        for j, v in enumerate(vals, 1):
            ws2.cell(r, j, v)
    for col, w in zip("ABCDE", [10, 9, 11, 11, 30]):
        ws2.column_dimensions[col].width = w

    p1 = hk.new_path(outdir / "产量记录.xlsx")
    wb.save(str(p1))
    p2 = hk.new_path(outdir / "工序单价.xlsx")
    wb2.save(str(p2))
    print(f"造好了：{p1}")
    print(f"        {p2}")
    print("张三就是手算例子：计件 1900、扣 26、净额 1874。产量记录里故意留了几处问题：钉扣不在单价表、负数、缺工号/姓名、日期写成「11月11日」。")
    print("\n接着跑：")
    print(f"  check {p1.name} --rates {p2.name}")
    print(f"  calc {p1.name} --rates {p2.name} --month 2026-11 --floor 2000 --target 3200 --bounty 0.1")
    print("  （--floor 2000 只是演示数，实际请按用工所在地的月最低工资标准填）")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读产量表、能写计件工资 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("工资条写在 Excel 里，不需要 Word；计算只用标准库的 Decimal，不装 numpy/pandas。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="pr.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def common(sub, need_file=True):
        if need_file:
            sub.add_argument("file")
            sub.add_argument("--sheet", help="Excel 里名字含「产量」「报工」「计件」的那张表")
            sub.add_argument("--rates", required=True, help="工序单价表文件（工序、单价）")
            sub.add_argument("--rates-sheet", help="单价表在哪个工作表")
        sub.add_argument("--month", help="只算这个月，如 2026-11")
        sub.add_argument("--floor", default="0", help="月保底工资（按当地标准填，默认 0 不启用）")
        sub.add_argument("--target", default="0", help="月目标件数，超过部分给超产奖励（默认 0 不启用）")
        sub.add_argument("--bounty", default="0", help="超产每件加多少元（默认 0）")
        sub.add_argument("--rework-fee", default="0.2", help="返工每件扣款（默认 0.2 元，0 表示不扣）")
        sub.add_argument("--scrap-mult", default="2", help="报废按单价乘几倍扣（默认 2）")

    c = s.add_parser("calc", help="算计件工资，出计件工资.xlsx")
    common(c)
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="自检：内置小例子断言算得对；带文件时再查一遍数据")
    c.add_argument("file", nargs="?", help="可选：要一起检查的产量记录")
    c.add_argument("--sheet")
    c.add_argument("--rates", help="带产量记录时必填：工序单价表")
    c.add_argument("--rates-sheet")
    common(c, need_file=False)
    c = s.add_parser("sample", help="造一份产量记录.xlsx 和工序单价.xlsx（故意留几处问题）")
    c.add_argument("--out", help="存到哪个目录或文件名")
    return hk.run(p, {"calc": cmd_calc, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
