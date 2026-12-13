"""食堂报餐统计：读报餐记录（日期、餐次、部门、姓名、份数、清真/特殊）和菜品用料（每份用量），
按日按餐次汇总份数、按用料算备餐采购量（可乘损耗系数）、按部门和个人算餐费（餐标减公司补贴），
标重复报餐；有就餐刷卡记录时再标未报餐就餐、报餐未就餐；出报餐汇总 Excel 和采购清单 Excel。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import random
import re
import sys
from collections import defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("报餐统计只按表里的报餐、用料和餐标算：备餐量是理论用量乘损耗系数，实际采购还要看库存和菜价；"
            "餐费扣款以公司餐补制度和财务核定为准。")

MEALS = ["早餐", "午餐", "晚餐", "夜宵"]
MEAL_ALIAS = {
    "早餐": ("早餐", "早饭", "早", "早点", "早上"),
    "午餐": ("午餐", "中餐", "午饭", "中饭", "午", "中午", "工作餐"),
    "晚餐": ("晚餐", "晚饭", "晚", "晚上"),
    "夜宵": ("夜宵", "宵夜", "夜餐", "夜班餐"),
}

ALIASES = {
    "date": ("日期", "报餐日期", "就餐日期", "用餐日期", "时间"),
    "meal": ("餐次", "餐别", "餐类", "用餐类型", "餐段"),
    "dept": ("部门", "所属部门", "科室", "班组", "单位"),
    "name": ("姓名", "报餐人", "员工", "员工姓名", "人员", "名字"),
    "qty": ("份数", "数量", "份", "报餐份数"),
    "special": ("清真", "是否清真", "特殊", "特殊要求", "饮食要求", "忌口", "特殊餐", "备注"),
}
MENU_ALIASES = {
    "date": ("日期",),
    "meal": ("餐次", "餐别"),
    "dish": ("菜品", "菜名", "菜式"),
    "item": ("用料", "原料", "食材", "材料", "物料"),
    "per": ("每份用量", "单份用量", "每份", "用量", "定量"),
    "unit": ("单位", "计量单位"),
    "loss": ("损耗系数", "损耗"),
}
PRICE_ALIASES = {
    "meal": ("餐次", "餐别"),
    "price": ("餐标", "标准", "餐费标准", "单价", "每份价格"),
    "sub": ("补贴", "公司补贴", "餐补", "每份补贴"),
}
SWIPE_ALIASES = {
    "date": ("日期", "就餐日期", "刷卡日期", "刷卡时间", "时间"),
    "meal": ("餐次", "餐别"),
    "dept": ("部门",),
    "name": ("姓名", "持卡人", "员工", "人员"),
}

YES = ("是", "y", "yes", "√", "✓", "1", "true", "有", "需要")
NO = ("否", "n", "no", "×", "0", "false", "无", "不", "")
EXCEL_EPOCH = date(1899, 12, 30)
DATE_RE = re.compile(r"(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})|(?<!\d)(\d{4})(\d{2})(\d{2})(?!\d)")


# ---------- 读表 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect(headers, aliases):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role, names in aliases.items():
        for i, h in enumerate(hs):
            if i not in used and h and h in names:
                found[role], _ = i, used.add(i)
                break
    for role, names in aliases.items():
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i not in used and h and any(a in h for a in names if len(a) > 1):
                found[role], _ = i, used.add(i)
                break
    return found


def find_header(rows, aliases, must):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect(r, aliases)
        sc = len(cols) + sum(5 for m in must if m in cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def open_book(f):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        text = hk.read_text(f)
        delim = "\t" if text[:4000].count("\t") > text[:4000].count(",") else ","
        return [("CSV", [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)])]
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    if suffix not in (".xlsx", ".xlsm"):
        raise hk.UserError(f"{f.name} 不是 .xlsx 或 .csv")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except ImportError:
        raise hk.UserError("没装 openpyxl：运行 pip install -r requirements.txt")
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        out = []
        for name in wb.sheetnames:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if rows:
                out.append((name, rows[:50000]))
        return out
    finally:
        wb.close()


def pick_sheet(book, aliases, must, prefer=()):
    """在所有工作表里找最像这类表的那一张"""
    best = (-1, None)
    for name, rows in book:
        hi, cols = find_header(rows, aliases, must)
        if hi is None or not all(m in cols for m in must):
            continue
        sc = len(cols) + (6 if any(p in name for p in prefer) else 0)
        if sc > best[0]:
            best = (sc, (name, rows, hi, cols))
    return best[1]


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
    m = DATE_RE.search(str(v))
    if not m:
        return None
    y, mo, d = (m.group(1), m.group(2), m.group(3)) if m.group(1) else (m.group(4), m.group(5), m.group(6))
    try:
        return date(int(y), int(mo), int(d))
    except ValueError:
        return None


def num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "")
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    return float(m.group()) if m else None


def meal_of(v):
    s = norm(v)
    if not s:
        return None
    for meal, names in MEAL_ALIAS.items():
        if s in names:
            return meal
    for meal, names in MEAL_ALIAS.items():
        if any(len(n) > 1 and n in s for n in names):
            return meal
    return None


def cell(row, cols, role):
    i = cols.get(role)
    if i is None or i >= len(row):
        return None
    v = row[i]
    return v.strip() if isinstance(v, str) else v


def special_of(v, header):
    s = str(v or "").strip()
    if not s:
        return ""
    if "清真" in header and s.lower() in YES:
        return "清真"
    if s.lower() in NO:
        return ""
    if s.lower() in YES:
        return "特殊"
    return s


# ---------- 计算 ----------

def compute(reports, menu, prices, subs, loss=1.0, swipes=None):
    """reports: [{date, meal, dept, name, qty, special, row}]；menu: [{date, meal, dish, item, per, unit, loss}]
    prices/subs: {餐次: 元}；swipes: None 或 [{date, meal, dept, name, row}]"""
    seen, valid, dups = {}, [], []
    for r in reports:
        k = (r["date"], r["meal"], r["name"])
        if k in seen:
            r["flag"] = f"重复报餐（同日同餐次已在第 {seen[k]['row']} 行报过，这条不计）"
            dups.append(r)
        else:
            seen[k] = r
            r["flag"] = ""
            valid.append(r)
    # 按日按餐次
    day_meal = defaultdict(lambda: {"qty": 0, "people": 0, "special": defaultdict(float), "dept": defaultdict(float)})
    for r in valid:
        d = day_meal[(r["date"], r["meal"])]
        d["qty"] += r["qty"]
        d["people"] += 1
        d["dept"][r["dept"]] += r["qty"]
        if r["special"]:
            d["special"][r["special"]] += r["qty"]
    # 备餐用料：有当天专用的用当天，没有就用不写日期的通用用料
    prep, miss_menu = [], []
    for (dt, meal), d in sorted(day_meal.items()):
        rows = [m for m in menu if m["meal"] == meal and m["date"] == dt] or \
               [m for m in menu if m["meal"] == meal and m["date"] is None]
        if not rows:
            miss_menu.append((dt, meal))
            continue
        for m in rows:
            lf = m.get("loss") or loss
            base = d["qty"] * m["per"]
            prep.append({"date": dt, "meal": meal, "dish": m.get("dish") or "", "item": m["item"], "unit": m["unit"],
                         "qty": d["qty"], "per": m["per"], "base": round(base, 4), "loss": lf,
                         "need": round(base * lf, 4)})
    buy = defaultdict(float)
    for p in prep:
        buy[(p["date"], p["item"], p["unit"])] += p["need"]
    # 餐费
    fee_p = defaultdict(lambda: {"dept": "", "qty": defaultdict(float), "total": 0.0, "sub": 0.0, "self": 0.0, "nop": 0.0})
    fee_d = defaultdict(lambda: {"qty": 0.0, "total": 0.0, "sub": 0.0, "self": 0.0, "people": set()})
    no_price = set()
    for r in valid:
        pr = prices.get(r["meal"])
        sb = min(subs.get(r["meal"], 0.0), pr) if pr is not None else 0.0
        p, dd = fee_p[(r["dept"], r["name"])], fee_d[r["dept"]]
        p["dept"] = r["dept"]
        p["qty"][r["meal"]] += r["qty"]
        dd["qty"] += r["qty"]
        dd["people"].add(r["name"])
        if pr is None:
            no_price.add(r["meal"])
            p["nop"] += r["qty"]
            continue
        for x in (p, dd):
            x["total"] += pr * r["qty"]
            x["sub"] += sb * r["qty"]
            x["self"] += (pr - sb) * r["qty"]
    # 刷卡比对
    no_order, no_show = [], []
    if swipes is not None:
        rep_keys = {(r["date"], r["meal"], r["name"]) for r in valid}
        sw_keys = set()
        for s in swipes:
            k = (s["date"], s["meal"], s["name"])
            if k in sw_keys:
                continue
            sw_keys.add(k)
            if k not in rep_keys:
                no_order.append(s)
        no_show = [r for r in valid if (r["date"], r["meal"], r["name"]) not in sw_keys]
    return {"valid": valid, "dups": dups, "day_meal": day_meal, "prep": prep, "buy": buy, "miss_menu": miss_menu,
            "fee_p": fee_p, "fee_d": fee_d, "no_price": no_price, "no_order": no_order, "no_show": no_show,
            "swiped": swipes is not None}


# ---------- 读入 ----------

def parse_kv(s, what):
    out = {}
    for part in re.split(r"[,，;；\s]+", s or ""):
        if not part:
            continue
        m = re.match(r"(.+?)[=:：](-?\d+(?:\.\d+)?)$", part)
        meal = meal_of(m.group(1)) if m else None
        if not m or not meal:
            raise hk.UserError(f"{what} 写成「午餐=15,晚餐=12」这样；认不出：{part}")
        out[meal] = float(m.group(2))
    return out


def load(path, swipe_path=None):
    f = hk.need_file(path, ".xlsx", ".xlsm", ".csv")
    book = open_book(f)
    issues = []
    got = pick_sheet(book, ALIASES, ("name", "meal"), ("报餐",))
    if not got:
        raise hk.UserError("没找到报餐表：要有「姓名」「餐次」两列（还要日期、部门、份数）。用 sample 看示例格式")
    sname, rows, hi, cols = got
    headers = [norm(h) for h in rows[hi]]
    sp_head = headers[cols["special"]] if "special" in cols else ""
    reports = []
    for i, r in enumerate(rows[hi + 1:], start=hi + 2):
        if not any(v not in (None, "") for v in r):
            continue
        name = str(cell(r, cols, "name") or "").strip()
        if not name:
            continue
        d = parse_date(cell(r, cols, "date"))
        meal = meal_of(cell(r, cols, "meal"))
        qv = cell(r, cols, "qty")
        q = num(qv) if qv not in (None, "") else 1.0
        if d is None:
            issues.append((sname, i, name, "日期认不出", f"「{cell(r, cols, 'date')}」写成 2026-12-07 这样，这行没算"))
            continue
        if meal is None:
            issues.append((sname, i, name, "餐次认不出", f"「{cell(r, cols, 'meal')}」写成 早餐/午餐/晚餐/夜宵，这行没算"))
            continue
        if q is None or q <= 0:
            issues.append((sname, i, name, "份数不对", f"「{qv}」不是正数，这行没算"))
            continue
        reports.append({"date": d, "meal": meal, "dept": str(cell(r, cols, "dept") or "未填部门").strip(),
                        "name": name, "qty": q, "special": special_of(cell(r, cols, "special"), sp_head), "row": i})
    menu = []
    got = pick_sheet([b for b in book if b[0] != sname], MENU_ALIASES, ("item", "per"), ("用料", "菜品"))
    if got:
        mname, mrows, mhi, mc = got
        for i, r in enumerate(mrows[mhi + 1:], start=mhi + 2):
            item = str(cell(r, mc, "item") or "").strip()
            if not item:
                continue
            per, meal = num(cell(r, mc, "per")), meal_of(cell(r, mc, "meal"))
            if per is None or per <= 0 or meal is None:
                issues.append((mname, i, item, "用料行不完整", "餐次和每份用量都要填，这行没算"))
                continue
            unit = str(cell(r, mc, "unit") or "").strip()
            if not unit:
                m = re.search(r"[a-zA-Z一-鿿]+$", str(cell(r, mc, "per")))
                unit = m.group() if m else ""
            lv = num(cell(r, mc, "loss"))
            menu.append({"date": parse_date(cell(r, mc, "date")), "meal": meal, "dish": cell(r, mc, "dish"),
                         "item": item, "per": per, "unit": unit, "loss": lv if lv and lv > 0 else None})
    prices, subs = {}, {}
    got = pick_sheet([b for b in book if b[0] != sname], PRICE_ALIASES, ("meal", "price"), ("餐标",))
    if got:
        _, prow, phi, pc = got
        for r in prow[phi + 1:]:
            meal, pr = meal_of(cell(r, pc, "meal")), num(cell(r, pc, "price"))
            if meal and pr is not None:
                prices[meal] = pr
                sv = num(cell(r, pc, "sub"))
                if sv is not None:
                    subs[meal] = sv
    swipes = None
    sbook = None
    if swipe_path:
        sbook = open_book(hk.need_file(swipe_path, ".xlsx", ".xlsm", ".csv"))
    else:
        sbook = [b for b in book if b[0] != sname and ("刷卡" in b[0] or "就餐" in b[0])]
    if sbook:
        got = pick_sheet(sbook, SWIPE_ALIASES, ("name", "meal", "date"), ("刷卡", "就餐"))
        if got:
            wname, wrows, whi, wc = got
            swipes = []
            for i, r in enumerate(wrows[whi + 1:], start=whi + 2):
                name = str(cell(r, wc, "name") or "").strip()
                d, meal = parse_date(cell(r, wc, "date")), meal_of(cell(r, wc, "meal"))
                if not name:
                    continue
                if d is None or meal is None:
                    issues.append((wname, i, name, "刷卡记录认不出", "日期或餐次认不出，这条没比对"))
                    continue
                swipes.append({"date": d, "meal": meal, "dept": str(cell(r, wc, "dept") or "").strip(),
                               "name": name, "row": i})
        elif swipe_path:
            raise hk.UserError("刷卡表要有「日期」「餐次」「姓名」三列")
    return {"sheet": sname, "cols": cols, "headers": rows[hi], "reports": reports, "menu": menu,
            "prices": prices, "subs": subs, "swipes": swipes, "issues": issues}


# ---------- 写 Excel ----------

def _wb():
    try:
        from openpyxl import Workbook
    except ImportError:
        raise hk.UserError("没装 openpyxl：运行 pip install -r requirements.txt")
    wb = Workbook()
    wb.remove(wb.active)
    return wb


def sheet(wb, title, header, rows, widths=None, fills=None):
    from openpyxl.styles import Alignment, Font, PatternFill
    ws = wb.create_sheet(title)
    ws.append(header)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="4472C4")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, r in enumerate(rows):
        ws.append(r)
        color = fills[i] if fills else None
        if color:
            for c in ws[ws.max_row]:
                c.fill = PatternFill("solid", fgColor=color)
    for i, h in enumerate(header):
        w = (widths or {}).get(i) or max(8, min(40, len(str(h)) * 2 + 2))
        ws.column_dimensions[ws.cell(1, i + 1).column_letter].width = w
    ws.freeze_panes = "A2"
    return ws


def r2(x):
    return round(x + 1e-9, 2)


COUNT_UNITS = ("个", "只", "枚", "盒", "瓶", "袋", "包", "根", "条", "块", "份", "听", "罐")


def buyq(need, unit):
    """按个数买的（鸡蛋、盒装奶）向上取整，按重量体积的保留两位"""
    if unit in COUNT_UNITS:
        return int(-(-round(need, 6) // 1))
    return r2(need)


def fmtq(x):
    return int(x) if float(x).is_integer() else r2(x)


def write_outputs(data, res, out_dir, loss):
    out_dir = Path(out_dir or ".")
    wb = _wb()
    sp_types = sorted({s for d in res["day_meal"].values() for s in d["special"]})
    rows = []
    for (dt, meal), d in sorted(res["day_meal"].items(), key=lambda x: (x[0][0], MEALS.index(x[0][1]))):
        rows.append([dt.isoformat(), meal, fmtq(d["qty"]), d["people"]] +
                    [fmtq(d["special"].get(s, 0)) for s in sp_types] +
                    ["、".join(f"{k} {fmtq(v)}" for k, v in sorted(d["dept"].items()))])
    sheet(wb, "按日餐次", ["日期", "餐次", "份数", "报餐人数"] + [f"{s}份数" for s in sp_types] + ["各部门份数"],
          rows, {0: 12, 3 + len(sp_types) + 1: 50})
    sheet(wb, "备餐用料", ["日期", "餐次", "菜品", "用料", "份数", "每份用量", "单位", "理论用量", "损耗系数", "备餐量"],
          [[p["date"].isoformat(), p["meal"], p["dish"], p["item"], fmtq(p["qty"]), p["per"], p["unit"],
            r2(p["base"]), p["loss"], r2(p["need"])] for p in res["prep"]], {0: 12})
    fp = sorted(res["fee_p"].items(), key=lambda x: (x[0][0], x[0][1]))
    meals = [m for m in MEALS if any(v["qty"].get(m) for _, v in fp)]
    sheet(wb, "按个人", ["部门", "姓名"] + [f"{m}份数" for m in meals] + ["合计份数", "餐费", "公司补贴", "个人扣款", "说明"],
          [[k[0], k[1]] + [fmtq(v["qty"].get(m, 0)) for m in meals] +
           [fmtq(sum(v["qty"].values())), r2(v["total"]), r2(v["sub"]), r2(v["self"]),
            f"{fmtq(v['nop'])} 份没有餐标，没算钱" if v["nop"] else ""] for k, v in fp])
    fd = sorted(res["fee_d"].items())
    tot = [sum(v[k] for _, v in fd) for k in ("qty", "total", "sub", "self")]
    sheet(wb, "按部门", ["部门", "报餐人数", "份数", "餐费", "公司补贴", "个人扣款"],
          [[k, len(v["people"]), fmtq(v["qty"]), r2(v["total"]), r2(v["sub"]), r2(v["self"])] for k, v in fd] +
          [["合计", len({n for (_, n) in res["fee_p"]}), fmtq(tot[0]), r2(tot[1]), r2(tot[2]), r2(tot[3])]])
    det = sorted(res["valid"] + res["dups"], key=lambda r: r["row"])
    sheet(wb, "明细", ["原表行", "日期", "餐次", "部门", "姓名", "份数", "清真/特殊", "标记"],
          [[r["row"], r["date"].isoformat(), r["meal"], r["dept"], r["name"], fmtq(r["qty"]), r["special"], r["flag"]]
           for r in det], {1: 12, 7: 50}, ["FFC7CE" if r["flag"] else None for r in det])
    ab = []
    for r in res["dups"]:
        ab.append(["重复报餐", r["date"].isoformat(), r["meal"], r["dept"], r["name"], f"报餐表第 {r['row']} 行",
                   "同一人同日同餐次报了两次，只算一次；确认是不是替别人报的，是的话改成那个人的名字"])
    for s in res["no_order"]:
        ab.append(["未报餐就餐", s["date"].isoformat(), s["meal"], s["dept"], s["name"], f"刷卡表第 {s['row']} 行",
                   "有刷卡没报餐：按食堂规定补登或按未报餐价格补扣，这里没算进份数和餐费"])
    for r in res["no_show"]:
        ab.append(["报餐未就餐", r["date"].isoformat(), r["meal"], r["dept"], r["name"], f"报餐表第 {r['row']} 行",
                   "报了餐没刷卡：可能浪费，照常计费；按规定提醒或扣减"])
    for dt, meal in res["miss_menu"]:
        ab.append(["没有用料", dt.isoformat(), meal, "", "", "", "这个餐次没在菜品用料表里找到用料，备餐量没算"])
    for meal in sorted(res["no_price"], key=MEALS.index):
        ab.append(["没有餐标", "", meal, "", "", "", f"{meal}没给餐标，餐费没算；在餐标表里补或用 --price 指定"])
    for sname, row, who, kind, how in data["issues"]:
        ab.append([kind, "", "", "", who, f"{sname} 第 {row} 行", how])
    sheet(wb, "异常", ["类型", "日期", "餐次", "部门", "姓名", "位置", "说明"], ab, {1: 12, 6: 60},
          ["FFC7CE" if a[0] in ("重复报餐", "未报餐就餐") else "FFEB9C" for a in ab])
    f1 = hk.new_path(out_dir / "报餐汇总.xlsx")
    wb.save(str(f1))
    wb2 = _wb()
    rows, last = [], None
    for (dt, item, unit), need in sorted(res["buy"].items()):
        rows.append([dt.isoformat(), item, unit, buyq(need, unit), ""])
    sheet(wb2, "采购清单", ["日期", "用料", "单位", f"采购量（损耗系数 {loss:g}，按个数的向上取整）", "实际采购/备注"], rows,
          {0: 12, 3: 26, 4: 24})
    agg = defaultdict(float)
    for (dt, item, unit), need in res["buy"].items():
        agg[(item, unit)] += need
    sheet(wb2, "期间合计", ["用料", "单位", "合计采购量"], [[k[0], k[1], buyq(v, k[1])] for k, v in sorted(agg.items())])
    f2 = hk.new_path(out_dir / "采购清单.xlsx")
    wb2.save(str(f2))
    return f1, f2


# ---------- 命令 ----------

def cmd_stat(a):
    data = load(a.file, a.swipe)
    if a.loss <= 0:
        raise hk.UserError("--loss 要大于 0，比如 1.05 表示多备 5%")
    prices, subs = dict(data["prices"]), dict(data["subs"])
    prices.update(parse_kv(a.price, "--price"))
    subs.update(parse_kv(a.subsidy, "--subsidy"))
    if not data["reports"]:
        raise hk.UserError("报餐表里没有能算的行：看看日期、餐次、姓名是不是都填了")
    res = compute(data["reports"], data["menu"], prices, subs, a.loss, data["swipes"])
    cols = data["cols"]
    print(f"读到：{a.file} 的「{data['sheet']}」表，{len(data['reports'])} 条报餐")
    print("认出：" + "、".join(f"{k}→{data['headers'][i]}" for k, i in cols.items()))
    print(f"用料 {len(data['menu'])} 行；餐标：" +
          ("、".join(f"{m} {prices[m]:g} 元（补 {subs.get(m, 0):g}）" for m in MEALS if m in prices) or "没有"))
    print(f"刷卡记录：{'%d 条' % len(data['swipes']) if data['swipes'] is not None else '没给，不比对未报餐就餐'}")
    print("\n一、按日按餐次")
    for (dt, meal), d in sorted(res["day_meal"].items(), key=lambda x: (x[0][0], MEALS.index(x[0][1]))):
        sp = "、".join(f"{k} {fmtq(v)}" for k, v in d["special"].items())
        print(f"  {dt} {meal}：{fmtq(d['qty'])} 份（{d['people']} 人）" + (f"，其中 {sp}" if sp else ""))
    print("\n二、采购清单（含损耗）")
    for (dt, item, unit), need in sorted(res["buy"].items()):
        print(f"  {dt} {item} {buyq(need, unit):g}{unit}")
    if res["miss_menu"]:
        print(f"  ！{len(res['miss_menu'])} 个餐次没找到用料，备餐量没算")
    print("\n三、按部门餐费")
    for k, v in sorted(res["fee_d"].items()):
        print(f"  {k}：{fmtq(v['qty'])} 份，餐费 {r2(v['total']):g}，补贴 {r2(v['sub']):g}，个人扣款 {r2(v['self']):g}")
    print("\n四、异常")
    print(f"  重复报餐 {len(res['dups'])} 条（只算一次）")
    if res["swiped"]:
        print(f"  未报餐就餐 {len(res['no_order'])} 条、报餐未就餐 {len(res['no_show'])} 条")
    if data["issues"]:
        print(f"  认不出没算的 {len(data['issues'])} 行（见「异常」表）")
    f1, f2 = write_outputs(data, res, a.out_dir, a.loss)
    print(f"\n已出：{f1}\n已出：{f2}")
    print(f"\n{DISCLAIM}")
    return 0


def cmd_check(a):
    """内置小例子：手算的结果和脚本算的必须一致"""
    d = date(2026, 12, 7)
    rep = [{"date": d, "meal": "午餐", "dept": "研发部", "name": n, "qty": 1, "special": "", "row": i}
           for i, n in enumerate(["张一", "张二", "张三"], start=2)]
    rep += [{"date": d, "meal": "午餐", "dept": "行政部", "name": "李一", "qty": 1, "special": "清真", "row": 5},
            {"date": d, "meal": "午餐", "dept": "行政部", "name": "李二", "qty": 1, "special": "", "row": 6},
            {"date": d, "meal": "午餐", "dept": "研发部", "name": "张一", "qty": 1, "special": "", "row": 7}]
    menu = [{"date": None, "meal": "午餐", "dish": "米饭", "item": "大米", "per": 0.15, "unit": "kg", "loss": None},
            {"date": None, "meal": "午餐", "dish": "鸡腿", "item": "鸡腿", "per": 0.2, "unit": "kg", "loss": None}]
    sw = [{"date": d, "meal": "午餐", "dept": "行政部", "name": "王五", "row": 2},
          {"date": d, "meal": "午餐", "dept": "研发部", "name": "张一", "row": 3}]
    res = compute(rep, menu, {"午餐": 15}, {"午餐": 10}, 1.0, sw)
    dm = res["day_meal"][(d, "午餐")]
    buy = {k[1]: v for k, v in res["buy"].items()}
    res2 = compute([dict(r) for r in rep], menu, {"午餐": 15}, {"午餐": 10}, 1.05, None)
    buy2 = {k[1]: v for k, v in res2["buy"].items()}
    cases = [
        ("午餐份数 = 5（重复那条不算）", dm["qty"], 5),
        ("清真份数 = 1", dm["special"]["清真"], 1),
        ("备餐 大米 = 5 × 0.15 = 0.75 kg", round(buy["大米"], 4), 0.75),
        ("备餐 鸡腿 = 5 × 0.2 = 1.0 kg", round(buy["鸡腿"], 4), 1.0),
        ("损耗 1.05：大米 = 0.7875 kg", round(buy2["大米"], 4), 0.7875),
        ("按个数的向上取整：23.1 个 → 24 个，0.75 kg 不动", (buyq(23.1, "个"), buyq(0.75, "kg")), (24, 0.75)),
        ("研发部 个人扣款 = 3 × (15 − 10) = 15 元", r2(res["fee_d"]["研发部"]["self"]), 15),
        ("行政部 个人扣款 = 2 × 5 = 10 元", r2(res["fee_d"]["行政部"]["self"]), 10),
        ("行政部 公司补贴 = 2 × 10 = 20 元", r2(res["fee_d"]["行政部"]["sub"]), 20),
        ("张一 个人扣款 = 5 元（重复报餐不重复扣）", r2(res["fee_p"][("研发部", "张一")]["self"]), 5),
        ("重复报餐 1 条，是第 7 行", [r["row"] for r in res["dups"]], [7]),
        ("未报餐就餐 1 条，是王五", [s["name"] for s in res["no_order"]], ["王五"]),
        ("报餐未就餐 4 人", len(res["no_show"]), 4),
    ]
    bad = 0
    for label, got, want in cases:
        ok = got == want
        bad += not ok
        print(f"{'✔' if ok else '✘'} {label}" + ("" if ok else f"：算出来是 {got}"))
    print(f"\n{len(cases) - bad}/{len(cases)} 项通过。" + ("算法正常。" if not bad else "算法有问题，别拿结果用。"))
    return 0 if not bad else 1


def cmd_sample(a):
    from openpyxl import Workbook
    rnd = random.Random(7)
    depts = {"研发部": ["张伟", "王芳", "李娜", "刘洋", "陈静", "杨帆"], "行政部": ["赵敏", "马丽", "孙浩"],
             "销售部": ["周杰", "吴磊", "郑爽", "冯雪"], "生产部": ["何军", "罗强", "高峰", "林涛", "谢军"]}
    halal = {"马丽", "高峰"}
    days = [date(2026, 12, 7) + timedelta(days=i) for i in range(3)]
    eaten = []
    wb = Workbook()
    ws = wb.active
    ws.title = "报餐"
    ws.append(["日期", "餐次", "部门", "姓名", "份数", "清真/特殊"])
    for d in days:
        for meal, p in (("早餐", 0.5), ("午餐", 0.95), ("晚餐", 0.35)):
            for dept, names in depts.items():
                for n in names:
                    if rnd.random() < p:
                        sp = "清真" if n in halal else ("素食" if n == "陈静" else "")
                        ws.append([d.isoformat(), meal, dept, n, 1, sp])
                        eaten.append([d.isoformat(), meal, dept, n])
    ws.append([days[0].isoformat(), "午餐", "研发部", "张伟", 1, ""])          # 重复报餐
    ws.append([days[1].isoformat(), "午餐", "销售部", "客户接待（周杰）", 2, "带客户"])  # 2 份
    ws.append(["12月9日", "午餐", "生产部", "何军", 1, ""])                     # 日期没年份
    ws.append([days[2].isoformat(), "加餐", "生产部", "罗强", 1, ""])           # 餐次认不出
    ws = wb.create_sheet("菜品用料")
    ws.append(["日期", "餐次", "菜品", "用料", "每份用量", "单位"])
    for r in [("", "早餐", "包子", "面粉", 0.08, "kg"), ("", "早餐", "鸡蛋", "鸡蛋", 1, "个"),
              ("", "早餐", "豆浆", "黄豆", 0.03, "kg"), ("", "午餐", "米饭", "大米", 0.15, "kg"),
              ("", "午餐", "红烧鸡腿", "鸡腿", 0.2, "kg"), ("", "午餐", "炒青菜", "青菜", 0.15, "kg"),
              ("", "午餐", "炒菜", "食用油", 0.02, "L"), ("", "晚餐", "米饭", "大米", 0.12, "kg"),
              ("", "晚餐", "番茄炒蛋", "鸡蛋", 2, "个"), ("", "晚餐", "番茄炒蛋", "番茄", 0.1, "kg"),
              (days[1].isoformat(), "午餐", "米饭", "大米", 0.15, "kg"),
              (days[1].isoformat(), "午餐", "红烧牛肉", "牛肉", 0.15, "kg"),
              (days[1].isoformat(), "午餐", "炒青菜", "青菜", 0.15, "kg")]:
        ws.append(list(r))
    ws = wb.create_sheet("餐标")
    ws.append(["餐次", "餐标", "公司补贴"])
    for r in [("早餐", 5, 5), ("午餐", 15, 10), ("晚餐", 12, 6)]:
        ws.append(list(r))
    ws = wb.create_sheet("刷卡记录")
    ws.append(["日期", "餐次", "部门", "姓名"])
    for r in eaten:
        if rnd.random() < 0.94:
            ws.append(r)
    ws.append([days[0].isoformat(), "午餐", "外包", "临时工小王"])        # 没报餐就吃
    ws.append([days[1].isoformat(), "晚餐", "研发部", "张伟"])
    for s in wb.worksheets:
        for c in "ABCDEF":
            s.column_dimensions[c].width = 12
    out = Path(a.out) if a.out else Path("报餐.xlsx")
    if out.is_dir():
        out = out / "报餐.xlsx"
    f = hk.new_path(out)
    wb.save(str(f))
    print(f"已造示例：{f}（4 张表：报餐、菜品用料、餐标、刷卡记录）")
    print("故意留了：1 条重复报餐、1 条日期没年份、1 条餐次认不出、1 条 2 份；第二天午餐用当天专用菜单；"
          "刷卡里有没报餐就吃的人。")
    print(f"下一步：python3 mo.py stat {f.name}")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读报餐表、能写汇总和采购清单 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="mo.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("stat", help="出报餐汇总 Excel 和采购清单")
    c.add_argument("file")
    c.add_argument("--swipe", help="单独的就餐刷卡记录文件（日期、餐次、姓名）")
    c.add_argument("--loss", type=float, default=1.0, help="损耗系数，默认 1.0；1.05 表示多备 5%%")
    c.add_argument("--price", help="餐标，如 早餐=5,午餐=15,晚餐=12（覆盖表里的）")
    c.add_argument("--subsidy", help="公司每份补贴，如 午餐=10（覆盖表里的）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    s.add_parser("check", help="自检：用内置小例子核对份数、备餐量、扣款和异常标记")
    c = s.add_parser("sample", help="造一份示例报餐表（报餐、菜品用料、餐标、刷卡记录）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"stat": cmd_stat, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
