"""工位分配：读人员名单（姓名、部门、岗位、是否需固定工位、指定同区）和工位表
（楼层、区域、工位号、类型、状态、预留部门），按「同部门尽量集中、同楼层优先、
指定同区必满足、需固定工位的人必须有工位」分配工位，算各楼层/区域占用率和部门分布，
另查已有分配记录里的一人多座、一席多人、无效工位、部门错位。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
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

EXCEL_EPOCH = date(1899, 12, 30)

# ---------- 表头 ----------

PEOPLE_ALIASES = {
    "name": ("姓名", "员工姓名", "员工", "名字", "人员", "人名", "新员工"),
    "dept": ("部门", "所属部门", "一级部门", "团队", "科室", "事业部", "部门名称"),
    "role": ("岗位", "职位", "职务", "职级", "岗位名称", "职种"),
    "fixed": ("是否需固定工位", "需固定工位", "固定工位", "是否需要工位", "工位需求",
              "是否占工位", "需要工位", "是否固定"),
    "area": ("指定同区", "指定区域", "指定工位区", "期望区域", "指定楼层区域",
             "同区", "指定座位区", "指定工区"),
    "note": ("备注", "说明", "特殊要求"),
}
PEOPLE_ORDER = ["name", "dept", "role", "fixed", "area", "note"]

SEAT_ALIASES = {
    "floor": ("楼层", "层", "楼层号", "所在楼层", "楼"),
    "area": ("区域", "工位区", "区", "片区", "区域名称", "工区"),
    "seat": ("工位号", "座位号", "工位编号", "座位编号", "编号", "工位"),
    "stype": ("类型", "工位类型", "座位类型", "规格", "工位规格"),
    "status": ("状态", "工位状态", "使用状态", "现状"),
    "owner": ("预留部门", "归属部门", "保留部门", "专属部门", "部门"),
}
SEAT_ORDER = ["floor", "area", "seat", "stype", "status", "owner"]

ASSIGN_ALIASES = {
    "name": ("姓名", "员工姓名", "员工", "名字", "人员", "人名"),
    "dept": ("部门", "所属部门", "团队", "科室"),
    "seat": ("工位号", "座位号", "工位编号", "座位编号", "工位", "编号"),
    "note": ("备注", "说明"),
}
ASSIGN_ORDER = ["name", "dept", "seat", "note"]

PEOPLE_NAME = {"name": "姓名", "dept": "部门", "role": "岗位", "fixed": "是否需固定工位",
               "area": "指定同区", "note": "备注"}
SEAT_NAME = {"floor": "楼层", "area": "区域", "seat": "工位号", "stype": "类型",
             "status": "状态", "owner": "预留部门"}

NO_FIXED = {"否", "不", "不需要", "无需", "不占", "不占用", "0", "no", "n", "false", "外勤"}
FREE_WORDS = {"", "可用", "空闲", "空", "空置", "未占用", "未占", "开放", "可分配", "正常", "-", "—"}
USED_WORDS = {"已占用", "占用", "已用", "在用", "使用中", "有人"}
BLOCK_WORDS = {"维修", "维修中", "停用", "不可用", "封存", "报废", "预留", "锁定"}

CN_NUM = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10,
          "十一": 11, "十二": 12, "十三": 13, "十四": 14, "十五": 15, "十六": 16, "十七": 17,
          "十八": 18, "十九": 19, "二十": 20}

PUNCT = re.compile(r"[\s　，。、；：？！“”‘’（）()《》〈〉【】\[\]{}<>·…—–_/\\|@#$%^&*+=~`'\",.!?;:-]+")


def clean_text(v):
    return re.sub(r"\s+", " ", str(v if v is not None else "")).strip()


def norm(h):
    s = unicodedata.normalize("NFKC", str(h or "")).lower().replace(" ", "")
    return re.sub(r"[（(][^）)]*[）)]", "", s).replace("：", "").replace(":", "")


def detect_columns(headers, aliases):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    order = [k for k in aliases]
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
    best = (-1, 0, {})
    for i, r in enumerate(rows[:20]):
        cols = detect_columns(r, aliases)
        if len(cols) > best[0]:
            best = (len(cols), i, cols)
    return best[1], best[2]


def open_book(f, sheet=None):
    f = hk.need_file(str(f), ".xlsx", ".xlsm", ".csv")
    if f.suffix.lower() == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return f, [("CSV", [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)])]
    if f.suffix.lower() == ".xls":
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
        return f, out
    finally:
        wb.close()


def pick_sheet(book, sheet, aliases, needed, what):
    """有多张表时，挑第一张能认出必填列的表"""
    if sheet:
        hit = [x for x in book if x[0] == sheet]
        if not hit:
            raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(x[0] for x in book)}")
        book = hit
    best = None
    for name, rows in book:
        hrow, cols = find_header(rows, aliases)
        if all(k in cols for k in needed):
            missing = [k for k in aliases if k not in cols]
            cand = (len(aliases) - len(missing), name, rows, hrow, cols)
            if best is None or cand[0] > best[0]:
                best = cand
    if best is None:
        raise hk.UserError(f"没认出{what}的表头：至少要能认出「" + "、".join(
            PEOPLE_NAME.get(k) or SEAT_NAME.get(k) or k for k in needed) + "」这几列")
    return best[1], best[2], best[3], best[4]


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "NA", "--"):
        return None
    s = s.replace("个", "").replace("人", "")
    m = re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s)
    return float(m.group(0)) if m else None


def norm_floor(v):
    s = clean_text(v)
    if not s:
        return "未填楼层"
    m = re.search(r"(\d+)", s)
    if m:
        return f"{int(m.group(1))}楼"
    m = re.search(r"([一二三四五六七八九十]+)\s*(?:楼|层)", s)
    if m and m.group(1) in CN_NUM:
        return f"{CN_NUM[m.group(1)]}楼"
    return s


def norm_area(v):
    s = unicodedata.normalize("NFKC", clean_text(v)).upper()
    if not s:
        return "全层"
    s = re.sub(r"^\d+\s*(?:楼|层|F)?\s*[-_]?\s*", "", s)
    s = s.replace(" ", "")
    if s in ("", "全层", "整层", "整楼"):
        return "全层"
    if re.fullmatch(r"[A-Z]", s):
        s += "区"
    return s


def parse_pref(v):
    """指定同区：返回 (楼层或 None, 区域或 None)；「3楼A区」「4F-C」「B区」「4楼」都认"""
    s = unicodedata.normalize("NFKC", clean_text(v))
    if not s:
        return None, None
    m = re.match(r"^\s*(\d+)\s*(?:楼|层|F)?\s*[-_]?\s*(.*)$", s, re.I)
    floor = f"{int(m.group(1))}楼" if m else None
    rest = m.group(2) if m else s
    area = norm_area(rest) if rest.strip() else "全层"
    return floor, area


def need_fixed(v):
    s = norm(v)
    if not s:
        return True
    return s not in NO_FIXED and "不" != s[:1]


def seat_state(v):
    s = norm(v)
    if s in FREE_WORDS or not s:
        return "free"
    if any(w in s for w in USED_WORDS):
        return "used"
    if any(w in s for w in BLOCK_WORDS):
        return "block"
    return "free"


def is_total_row(row):
    vals = [str(v).strip() for v in row if str(v if v is not None else "").strip()]
    return bool(vals) and re.match(r"^(合计|小计|总计|累计|本页合计|承前页|过次页)", vals[0])


# ---------- 读数据 ----------

def load_people(f, sheet=None):
    af, book = open_book(f, sheet)
    name, rows, hrow, cols = pick_sheet(book, sheet, PEOPLE_ALIASES, ["name"], "人员名单")
    people = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if is_total_row(row):
            continue

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        nm = clean_text(g("name"))
        if not nm:
            continue
        pf, pa = parse_pref(g("area"))
        people.append({
            "row": i + 1,
            "name": nm,
            "dept": clean_text(g("dept")) or "未填部门",
            "role": clean_text(g("role")),
            "fixed": need_fixed(g("fixed")),
            "pref_floor": pf,
            "pref_area": pa,
            "pref_raw": clean_text(g("area")),
            "note": clean_text(g("note")),
            "seat": None,
            "method": "",
        })
    if not people:
        raise hk.UserError(f"{af.name} 里没读到人员：确认表头下面有数据行")
    return af, name, cols, people


def load_seats(f, sheet=None):
    af, book = open_book(f, sheet)
    name, rows, hrow, cols = pick_sheet(book, sheet, SEAT_ALIASES, ["seat"], "工位表")
    seats, dup = [], []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if is_total_row(row):
            continue

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        sid = clean_text(g("seat"))
        if not sid:
            continue
        fl = norm_floor(g("floor"))
        ar = norm_area(g("area"))
        st = seat_state(g("status"))
        seats.append({
            "row": i + 1,
            "floor": fl,
            "area": ar,
            "seat": sid,
            "stype": clean_text(g("stype")) or "标准",
            "status": clean_text(g("status")) or "可用",
            "state": st,
            "owner": norm(g("owner")),
            "free": st == "free",
        })
    if not seats:
        raise hk.UserError(f"{af.name} 里没读到工位：确认表头下面有数据行")
    seen = {}
    for s in seats:
        k = s["seat"]
        if k in seen:
            dup.append((s, seen[k]))
        else:
            seen[k] = s
    return af, name, cols, seats, dup


def load_assignments(f, sheet=None):
    af, book = open_book(f, sheet)
    name, rows, hrow, cols = pick_sheet(book, sheet, ASSIGN_ALIASES, ["name", "seat"], "分配记录")
    recs = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if is_total_row(row):
            continue

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        nm = clean_text(g("name"))
        if not nm:
            continue
        recs.append({
            "row": i + 1,
            "name": nm,
            "dept": clean_text(g("dept")),
            "seat": clean_text(g("seat")),
            "note": clean_text(g("note")),
        })
    if not recs:
        raise hk.UserError(f"{af.name} 里没读到分配记录")
    return af, name, cols, recs


# ---------- 分配 ----------

def _area_order(seats):
    keys = sorted({(s["floor"], s["area"]) for s in seats}, key=lambda k: (_floor_num(k[0]), k[1]))
    return keys


def _floor_num(fl):
    m = re.search(r"(\d+)", fl)
    return int(m.group(1)) if m else 999


def _free_by_key(seats):
    out = {}
    for s in seats:
        if s["free"]:
            out.setdefault((s["floor"], s["area"]), []).append(s)
    return out


def assign(people, seats):
    free = [s for s in seats if s["free"]]
    order = _area_order(seats)

    def take(p, s, method):
        s["free"] = False
        p["seat"] = s
        p["method"] = method

    def dept_allowed(s, dept):
        return not s["owner"] or s["owner"] == norm(dept)

    depts = {}
    for p in people:
        depts.setdefault(p["dept"], []).append(p)
    dept_order = sorted(depts, key=lambda d: (-len(depts[d]), d))
    used_area = {d: set() for d in depts}

    unassigned = []
    for dept in dept_order:
        members = [p for p in depts[dept] if p["fixed"]]
        # 1) 指定同区优先
        rest = []
        for p in members:
            if p["pref_area"] is None:
                rest.append(p)
                continue
            s = None
            for key in order:
                fl, ar = key
                if p["pref_floor"] and fl != p["pref_floor"]:
                    continue
                if p["pref_area"] != "全层" and ar != p["pref_area"]:
                    continue
                cand = [x for x in _free_by_key(seats).get(key, []) if x["free"] and dept_allowed(x, dept)]
                if cand:
                    s = cand[0]
                    break
            if s is None:
                p["method"] = "指定同区无空位"
                unassigned.append((p, "指定同区「" + p["pref_raw"] + "」没有空工位"))
            else:
                take(p, s, "指定同区")
                used_area[dept].add((s["floor"], s["area"]))
        # 2) 其余按楼层、区域顺序整块填
        for p in rest:
            placed = False
            by = _free_by_key(seats)
            for key in order:
                cand = [x for x in by.get(key, []) if x["free"] and dept_allowed(x, dept)]
                if not cand:
                    continue
                take(p, cand[0], "部门集中" if key in used_area[dept] else "常规")
                used_area[dept].add(key)
                placed = True
                break
            if not placed:
                p["method"] = "工位不足"
                unassigned.append((p, "工位不足：没有可用工位了"))
    for p in people:
        if not p["fixed"]:
            unassigned.append((p, "不占固定工位（外勤等），未分配"))
    return unassigned


def dept_stats(people):
    out = {}
    for p in people:
        d = out.setdefault(p["dept"], {"total": 0, "fixed": 0, "assigned": 0, "floors": {},
                                       "areas": {}, "methods": {}})
        d["total"] += 1
        if p["fixed"]:
            d["fixed"] += 1
        if p["seat"]:
            d["assigned"] += 1
            fl, ar = p["seat"]["floor"], p["seat"]["area"]
            d["floors"][fl] = d["floors"].get(fl, 0) + 1
            d["areas"][(fl, ar)] = d["areas"].get((fl, ar), 0) + 1
            d["methods"][p["method"]] = d["methods"].get(p["method"], 0) + 1
    return out


def split_note(d):
    if len(d["floors"]) <= 1:
        fl = next(iter(d["floors"]), "—")
        return f"集中在{fl}" if fl != "—" else "未分配"
    parts = "、".join(f"{k} {v} 人" for k, v in sorted(d["floors"].items(), key=lambda x: _floor_num(x[0])))
    tail = f"（拆分 {d['assigned'] - max(d['floors'].values())} 人到其他楼层）"
    return "跨 " + str(len(d["floors"])) + " 个楼层：" + parts + tail


# ---------- 输出 ----------

def _head(ws, row, headers, widths):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for j, h in enumerate(headers, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def _title(ws, text, span):
    from openpyxl.styles import Font
    ws.cell(1, 1, text).font = Font(bold=True, size=12)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(2, span))


def _save(wb, path):
    from openpyxl.styles import Alignment
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str):
                    c.alignment = Alignment(vertical="center", wrap_text=False)
    wb.save(str(path))


def write_assign(out, people, seats, unassigned, dup):
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill
    wb = Workbook()

    # 1 分配明细
    ws = wb.active
    ws.title = "分配明细"
    heads = ["序号", "姓名", "部门", "岗位", "楼层", "区域", "工位号", "工位类型", "分配方式", "备注"]
    _title(ws, f"工位分配明细（{sum(1 for p in people if p['seat'])} 人已分配）", len(heads))
    _head(ws, 2, heads, [6, 10, 14, 14, 8, 10, 12, 10, 12, 28])
    ws.freeze_panes = "A3"
    i = 0
    for p in people:
        if not p["seat"]:
            continue
        i += 1
        s = p["seat"]
        ws.append([i, p["name"], p["dept"], p["role"], s["floor"], s["area"], s["seat"],
                   s["stype"], p["method"], p["note"]])
    if i == 0:
        ws.append(["—", "—", "—", "—", "—", "—", "—", "—", "—", "没有分配到任何工位"])

    # 2 未分配与特例
    ws = wb.create_sheet("未分配与特例")
    heads = ["序号", "姓名", "部门", "岗位", "是否需固定工位", "指定同区", "原因", "建议"]
    _title(ws, "未分配与不占固定工位（外勤等）名单", len(heads))
    _head(ws, 2, heads, [6, 10, 14, 14, 14, 14, 32, 30])
    ws.freeze_panes = "A3"
    for i, (p, why) in enumerate(unassigned, 1):
        if "不占固定工位" in why:
            fix = "不用分配；流动办公，按共享工位或临时座位安排"
        elif "指定同区" in why:
            fix = "该区域已满：改指定区域，或在该区加位后再跑"
        else:
            fix = "可用工位不够：加位、腾退停用工位，或让部分岗位改共享工位"
        ws.append([i, p["name"], p["dept"], p["role"], "是" if p["fixed"] else "否",
                   p["pref_raw"], why, fix])

    # 3 楼层区域占用
    ws = wb.create_sheet("楼层区域占用")
    heads = ["楼层", "区域", "工位数", "已分配", "空位", "占用率", "涉及部门"]
    _title(ws, "按楼层、区域的占用率和部门分布", len(heads))
    _head(ws, 2, heads, [8, 10, 10, 10, 8, 10, 40])
    ws.freeze_panes = "A3"
    stats = {}
    for s in seats:
        k = (s["floor"], s["area"])
        d = stats.setdefault(k, {"total": 0, "used": 0, "depts": {}})
        d["total"] += 1
        if not s["free"]:
            d["used"] += 1
    seat_dept = {}
    for p in people:
        if p["seat"]:
            seat_dept[p["seat"]["seat"]] = p["dept"]
    for s in seats:
        if not s["free"] and s["seat"] in seat_dept:
            k = (s["floor"], s["area"])
            d = seat_dept[s["seat"]]
            stats[k]["depts"][d] = stats[k]["depts"].get(d, 0) + 1
    tot = {"total": 0, "used": 0}
    for k in sorted(stats, key=lambda x: (_floor_num(x[0]), x[1])):
        d = stats[k]
        tot["total"] += d["total"]
        tot["used"] += d["used"]
        ds = "、".join(f"{a} {b}" for a, b in sorted(d["depts"].items(), key=lambda x: (-x[1], x[0]))) or "—"
        ws.append([k[0], k[1], d["total"], d["used"], d["total"] - d["used"],
                   round(d["used"] / d["total"], 4) if d["total"] else 0, ds])
        ws.cell(ws.max_row, 6).number_format = "0.0%"
    ws.append(["合计", "—", tot["total"], tot["used"], tot["total"] - tot["used"],
               round(tot["used"] / tot["total"], 4) if tot["total"] else 0, ""])
    ws.cell(ws.max_row, 6).number_format = "0.0%"
    from openpyxl.styles import Font
    for c in ws[ws.max_row]:
        c.font = Font(bold=True)

    # 4 部门分布
    ws = wb.create_sheet("部门分布")
    heads = ["部门", "人数", "需固定工位", "已分配", "未分配", "涉及楼层", "各楼层人数",
             "最大单区域占比", "集中情况"]
    _title(ws, "按部门看人数、楼层分布和集中度", len(heads))
    _head(ws, 2, heads, [16, 8, 12, 10, 10, 10, 26, 14, 40])
    ws.freeze_panes = "A3"
    ds = dept_stats(people)
    for dept in sorted(ds, key=lambda d: (-ds[d]["total"], d)):
        d = ds[dept]
        top = max(d["areas"].values()) if d["areas"] else 0
        ws.append([dept, d["total"], d["fixed"], d["assigned"], d["fixed"] - d["assigned"],
                   len(d["floors"]), "、".join(f"{k} {v} 人" for k, v in sorted(
                       d["floors"].items(), key=lambda x: _floor_num(x[0]))) or "—",
                   round(top / d["assigned"], 4) if d["assigned"] else 0, split_note(d)])
        ws.cell(ws.max_row, 8).number_format = "0.0%"

    # 5 调整建议
    ws = wb.create_sheet("调整建议")
    heads = ["序号", "类别", "内容"]
    _title(ws, "调整建议（按分配结果自动生成）", 3)
    _head(ws, 2, heads, [6, 14, 90])
    ws.freeze_panes = "A3"
    tips = []
    for dept in sorted(ds, key=lambda d: (-ds[d]["total"], d)):
        d = ds[dept]
        if len(d["floors"]) > 1:
            need = d["assigned"] - max(d["floors"].values())
            tips.append(("部门拆分", f"{dept} {d['fixed']} 人，一层放不下，{split_note(d)}；"
                                      f"若必须同层，要再腾 {need} 个工位或把部门拆成两个小组。"))
    for k in sorted(stats, key=lambda x: (_floor_num(x[0]), x[1])):
        d = stats[k]
        free = d["total"] - d["used"]
        if d["total"] and free / d["total"] >= 0.3:
            tips.append(("空位较多", f"{k[0]}{k[1]}：{d['total']} 个工位空 {free} 个"
                                      f"（占用率 {d['used'] / d['total']:.0%}），可留给新员工或改造成会议室。"))
        if d["total"] and d["used"] == d["total"]:
            tips.append(("满员", f"{k[0]}{k[1]}：{d['total']} 个工位已坐满，再加人要往别的区域安排。"))
    n_float = sum(1 for p in people if not p["fixed"])
    if n_float:
        tips.append(("外勤/共享", f"{n_float} 人不占固定工位，已单列；建议按共享工位或流动座位登记，"
                                  f"不要占固定编制。"))
    n_bad = sum(1 for p, w in unassigned if "指定同区" in w or "工位不足" in w)
    if n_bad:
        tips.append(("要加位", f"{n_bad} 人因工位不足或指定同区已满没有分到，先补位或改指定区域。"))
    if dup:
        tips.append(("工位表重复", f"工位表里有 {len(dup)} 个工位号重复（如 {dup[0][0]['seat']}），"
                                   f"先去重再分配，不然一个人可能被排到两个工位。"))
    for i, (cat, txt) in enumerate(tips, 1):
        ws.append([i, cat, txt])
    if not tips:
        ws.append([1, "无", "分配没有冲突，也没有明显偏空的区域。"])

    _save(wb, out)


def write_audit(out, recs, issues, seats, people):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "问题清单"
    heads = ["序号", "级别", "问题", "姓名", "部门", "工位号", "行号", "怎么改"]
    _title(ws, f"工位分配稽核（{len(recs)} 条分配记录，{len(issues)} 条问题）", len(heads))
    _head(ws, 2, heads, [6, 8, 18, 10, 14, 10, 8, 60])
    ws.freeze_panes = "A3"
    for i, (lv, kind, name, dept, seat, row, fix) in enumerate(issues, 1):
        ws.append([i, lv, kind, name, dept, seat, row, fix])

    ws = wb.create_sheet("工位占用")
    heads = ["工位号", "楼层", "区域", "工位类型", "状态", "使用人", "部门"]
    _title(ws, "工位表使用情况", len(heads))
    _head(ws, 2, heads, [12, 8, 10, 10, 10, 12, 16])
    ws.freeze_panes = "A3"
    by_seat = {}
    for r in recs:
        by_seat.setdefault(r["seat"], []).append(r)
    for s in seats:
        users = by_seat.get(s["seat"], [])
        ws.append([s["seat"], s["floor"], s["area"], s["stype"], s["status"],
                   "、".join(u["name"] for u in users) or "空",
                   "、".join(dict.fromkeys(u["dept"] for u in users)) or ""])
    _save(wb, out)


# ---------- 主命令 ----------

def cmd_assign(a):
    pf, pname, pcols, people = load_people(a.people, a.people_sheet)
    sf, sname, scols, seats, dup = load_seats(a.seats, a.seats_sheet)
    free_seats = sum(1 for s in seats if s["free"])
    unassigned = assign(people, seats)
    assigned = sum(1 for p in people if p["seat"])
    fixed = sum(1 for p in people if p["fixed"])
    empty = sum(1 for s in seats if s["free"])

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out = hk.new_path(out_dir / "工位分配.xlsx")
    write_assign(out, people, seats, unassigned, dup)

    print(f"读到：{pf.name}（工作表「{pname}」，{len(people)} 人）、"
          f"{sf.name}（工作表「{sname}」，{len(seats)} 个工位）")
    print(f"人员：需固定工位 {fixed} 人，不占固定工位 {len(people) - fixed} 人")
    print(f"工位：可用 {free_seats} 个，维修/停用 {sum(1 for s in seats if s['state'] == 'block')} 个，"
          f"已占用 {sum(1 for s in seats if s['state'] == 'used')} 个")
    print(f"\n分配结果：已分配 {assigned} 人，未分配 {len(unassigned)} 人，空工位 {empty} 个")

    ds = dept_stats(people)
    print("\n一、按楼层、区域的占用率")
    stats = {}
    for s in seats:
        k = (s["floor"], s["area"])
        d = stats.setdefault(k, {"total": 0, "used": 0})
        d["total"] += 1
        if not s["free"]:
            d["used"] += 1
    for k in sorted(stats, key=lambda x: (_floor_num(x[0]), x[1])):
        d = stats[k]
        print(f"  {k[0]}{k[1]}：{d['used']}/{d['total']}，占用率 "
              f"{(d['used'] / d['total']) if d['total'] else 0:.1%}，空 {d['total'] - d['used']} 个")

    print("\n二、按部门")
    for dept in sorted(ds, key=lambda d: (-ds[d]["total"], d)):
        d = ds[dept]
        print(f"  {dept}：{d['total']} 人（需固定 {d['fixed']}），已分配 {d['assigned']}，"
              f"{split_note(d)}")

    flags = [(p, w) for p, w in unassigned]
    if flags:
        print("\n三、未分配与特例")
        shown = 0
        for p, w in flags:
            if shown >= 10:
                print(f"  …… 还有 {len(flags) - shown} 人，见「未分配与特例」表")
                break
            print(f"  · {p['name']}（{p['dept']}）：{w}")
            shown += 1

    if dup:
        print(f"\n⚠ 工位表里有 {len(dup)} 个工位号重复："
              + "、".join(f"{x[0]['seat']}（第 {x[1]['row']}、{x[0]['row']} 行）" for x in dup[:5])
              + "；分配只用了其中一条，先去重再跑。")

    print(f"\n已生成：{out}")
    print("    5 张表：分配明细、未分配与特例、楼层区域占用、部门分布、调整建议")
    return 0


# ---------- 稽核 ----------

def audit(recs, seats=None, people=None):
    issues = []
    seat_map = {s["seat"]: s for s in seats} if seats else None
    pmap = {p["name"]: p for p in people} if people else None
    by_name, by_seat = {}, {}
    for r in recs:
        by_name.setdefault(r["name"], []).append(r)
        if r["seat"]:
            by_seat.setdefault(r["seat"], []).append(r)

    for name, lst in by_name.items():
        if len(lst) > 1:
            for r in lst[1:]:
                issues.append(("✘", "重复分配", name, r["dept"], r["seat"], r["row"],
                               f"{name} 有 {len(lst)} 条分配记录（" + "、".join(x["seat"] for x in lst)
                               + "），一人只能有一个固定工位，删掉多余的。"))
    for seat, lst in by_seat.items():
        if len(lst) > 1:
            for r in lst[1:]:
                issues.append(("✘", "一席多人", r["name"], r["dept"], seat, r["row"],
                               f"工位 {seat} 同时分给了 " + "、".join(x["name"] for x in lst)
                               + "，留一个人，其他人换位。"))
    if seat_map is not None:
        for r in recs:
            if r["seat"] and r["seat"] not in seat_map:
                issues.append(("✘", "无效工位", r["name"], r["dept"], r["seat"], r["row"],
                               f"工位表里没有 {r['seat']}：确认工位号写错、还是这个位子已经撤了。"))
            s = seat_map.get(r["seat"])
            dept = r["dept"] or (pmap[r["name"]]["dept"] if pmap and r["name"] in pmap else "")
            if s and s["owner"] and dept and s["owner"] != norm(dept):
                issues.append(("✘", "部门错位", r["name"], dept, r["seat"], r["row"],
                               f"{r['seat']} 是留给「{s['owner']}」的，{r['name']} 在「{dept}」，"
                               f"换到本部门的区域。"))
    if pmap:
        for name, p in pmap.items():
            lst = by_name.get(name, [])
            if p["fixed"] and not lst:
                issues.append(("✘", "漏分配", name, p["dept"], "", p["row"],
                               f"{name} 需要固定工位，但分配记录里没有，补上。"))
            if not p["fixed"] and lst:
                issues.append(("⚠", "无需固定工位却被分配", name, p["dept"], lst[0]["seat"], lst[0]["row"],
                               f"{name} 是外勤/共享工位，不占固定工位，除非确实要固定座位，否则收回。"))
            if p["pref_area"] and lst and seat_map and lst[0]["seat"] in seat_map:
                s = seat_map[lst[0]["seat"]]
                okf = not p["pref_floor"] or s["floor"] == p["pref_floor"]
                oka = p["pref_area"] == "全层" or s["area"] == p["pref_area"]
                if not (okf and oka):
                    issues.append(("⚠", "指定同区未满足", name, p["dept"], s["seat"], lst[0]["row"],
                                   f"{name} 指定「{p['pref_raw']}」，实际在 {s['floor']}{s['area']}，"
                                   f"按指定区域调整。"))
    return issues


def cmd_audit(a):
    af, name, cols, recs = load_assignments(a.file, a.sheet)
    seats = people = None
    sf = pf = None
    if a.seats:
        sf, sname, scols, seats, dup = load_seats(a.seats, a.seats_sheet)
        if dup:
            print(f"⚠ 工位表里有 {len(dup)} 个工位号重复")
    if a.people:
        pf, pname, pcols, people = load_people(a.people, a.people_sheet)
    issues = audit(recs, seats, people)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out = hk.new_path(out_dir / "工位稽核.xlsx")
    write_audit(out, recs, issues, seats or [], people)
    bad = [x for x in issues if x[0] == "✘"]
    warn = [x for x in issues if x[0] == "⚠"]
    print(f"稽核：{af.name}（工作表「{name}」）{len(recs)} 条分配记录")
    print(f"✘ {len(bad)} 条，⚠ {len(warn)} 条")
    for lv, kind, nm, dept, seat, row, fix in (bad + warn)[:20]:
        print(f"  {lv} {kind}：{nm}（{dept}，{seat or '无工位'}，第 {row} 行）")
        print(f"     怎么改：{fix}")
    if len(bad + warn) > 20:
        print(f"  …… 还有 {len(bad + warn) - 20} 条，见问题清单")
    print(f"\n已生成：{out}（问题清单、工位占用）")
    return 0


# ---------- 示例 ----------

SAMPLE_DESIGNATED = {"销售05": "4楼C区", "销售17": "4楼C区", "技术02": "4楼C区"}


def _sample_people():
    rows = []
    for dept, n in (("销售", 90), ("技术", 20), ("行政", 5), ("财务", 5)):
        for k in range(1, n + 1):
            nm = f"{dept}{k:02d}"
            role = {"销售": "销售代表", "技术": "工程师", "行政": "行政专员", "财务": "会计"}[dept]
            rows.append((nm, dept, role, "是", SAMPLE_DESIGNATED.get(nm, ""), ""))
    for k in range(1, 4):
        rows.append((f"外勤{k:02d}", "市场", "外勤", "否", "", "常在外面跑，不占固定工位"))
    return rows


def _sample_seats():
    out = []
    for fl, areas in (("3楼", (("A区", 40), ("B区", 40))),
                      ("4楼", (("A区", 20), ("B区", 15), ("C区", 15)))):
        for ar, n in areas:
            for k in range(1, n + 1):
                out.append({"floor": fl, "area": ar, "seat": f"{fl[0]}{ar[0]}-{k:02d}",
                            "stype": "标准", "status": "可用", "state": "free", "owner": "",
                            "free": True})
    return out


def _to_people(rows):
    out = []
    for nm, dept, role, fixed, pref, note in rows:
        fl, ar = parse_pref(pref) if pref else (None, None)
        out.append({"row": 0, "name": nm, "dept": dept, "role": role, "fixed": fixed != "否",
                    "pref_floor": fl, "pref_area": ar, "pref_raw": pref, "note": note,
                    "seat": None, "method": ""})
    return out


def _sample_records(people, seats):
    """先按规则排一遍得到基本正确的分配记录，再故意改坏几处用来试 audit"""
    assign(people, seats)
    recs = [[p["name"], p["dept"], p["seat"]["seat"], ""] for p in people if p["seat"]]
    by = {r[0]: r for r in recs}
    free = [s for s in seats if s["free"]]
    bad_seat = free[0]["seat"]
    free[0]["owner"] = norm("技术")
    float_seat = free[1]["seat"]
    recs.append(["销售01", "销售", "4A-01", "同一个人两个工位"])
    by["销售02"][2] = "3A-01"
    by["销售02"][3] = "和销售01撞位"
    by["技术02"][2] = "4A-02"
    by["技术02"][3] = "指定 4 楼 C 区，排到了 A 区"
    by["行政01"][2] = "9Z-99"
    by["行政01"][3] = "工位表里没有这个号"
    by["财务01"][2] = bad_seat
    by["财务01"][3] = f"{bad_seat} 是留给技术的"
    recs.append(["外勤01", "市场", float_seat, "外勤不占固定工位"])
    return [tuple(r) for r in recs], bad_seat


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_dir.mkdir(parents=True, exist_ok=True)
    pfile = hk.new_path(out_dir / "人员名单.xlsx")
    sfile = hk.new_path(out_dir / "工位表.xlsx")
    afile = hk.new_path(out_dir / "分配记录.xlsx")

    people_rows = _sample_people()
    seat_objs = _sample_seats()
    people = _to_people(people_rows)
    recs, bad_seat = _sample_records(people, seat_objs)
    seat_rows = [(s["floor"], s["area"], s["seat"], s["stype"], s["status"], s["owner"] or "")
                 for s in seat_objs]

    def fill(ws, title, heads, rows, widths):
        ws["A1"] = title
        ws["A1"].font = Font(bold=True, size=12)
        for j, h in enumerate(heads, 1):
            c = ws.cell(2, j, h)
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="DCE6F1")
            c.alignment = Alignment(horizontal="center")
        for i, r in enumerate(rows, 3):
            for j, v in enumerate(r, 1):
                ws.cell(i, j, v)
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = "A3"

    wb = Workbook()
    ws = wb.active
    ws.title = "人员名单"
    fill(ws, "示例人员名单（姓名、部门都是编的，只用来试分配）",
         ["姓名", "部门", "岗位", "是否需固定工位", "指定同区", "备注"], people_rows,
         [12, 10, 14, 16, 14, 30])
    wb.save(str(pfile))

    wb = Workbook()
    ws = wb.active
    ws.title = "工位表"
    fill(ws, "示例工位表：3 楼 80 个、4 楼 50 个，共 130 个",
         ["楼层", "区域", "工位号", "类型", "状态", "预留部门"], seat_rows,
         [8, 8, 12, 10, 10, 12])
    wb.save(str(sfile))

    wb = Workbook()
    ws = wb.active
    ws.title = "分配记录"
    fill(ws, "示例现有分配记录（在基本正确的分配上故意改坏几处）",
         ["姓名", "部门", "工位号", "备注"], recs, [12, 10, 12, 30])
    wb.save(str(afile))

    print(f"已存：{pfile}（{len(people_rows)} 人）、{sfile}（{len(seat_rows)} 个工位）、"
          f"{afile}（{len(recs)} 条分配记录）")
    print("这份示例按「120 人需要工位、130 个工位（3 楼 80、4 楼 50）」搭的：")
    print("  · 销售 90 人，3 楼只有 80 个位，会被拆到两层（3 楼 80、4 楼 10）")
    print("  · 销售05、销售17、技术02 指定 4 楼 C 区，一定排在 C 区")
    print("  · 外勤01～03 不占固定工位，单列不分配")
    print("  · 分配记录里留了 6 类问题，用来试 audit：销售01 两个工位、销售02 和销售01 撞位、")
    print("    技术02 指定 4 楼 C 区却排到 4 楼 A 区、行政01 的 9Z-99 工位表里没有、")
    print(f"    财务01 占了留给技术的 {bad_seat}、外勤01 被分了固定工位")
    print("\n接着跑：assign 人员名单.xlsx 工位表.xlsx　和　"
          "audit 分配记录.xlsx --seats 工位表.xlsx --people 人员名单.xlsx")
    return 0


# ---------- 自检 ----------

def _mk_people(spec):
    out = []
    for dept, n, fixed, pref in spec:
        for k in range(1, n + 1):
            fl, ar = parse_pref(pref) if pref else (None, None)
            out.append({"row": 0, "name": f"{dept}{k}", "dept": dept, "role": "", "fixed": fixed,
                        "pref_floor": fl, "pref_area": ar, "pref_raw": pref or "",
                        "note": "", "seat": None, "method": ""})
    return out


def _mk_seats(spec):
    out = []
    for fl, ar, n in spec:
        for k in range(1, n + 1):
            out.append({"row": 0, "floor": fl, "area": ar, "seat": f"{fl[0]}{ar[0]}-{k:02d}",
                        "stype": "标准", "status": "可用", "state": "free", "owner": "",
                        "free": True})
    return out


def selftest():
    checks = []

    def ok(cond, label):
        checks.append((bool(cond), label))

    # 1) 120 人 / 130 个工位
    people = _mk_people([("销售", 90, True, ""), ("技术", 20, True, ""),
                         ("行政", 5, True, ""), ("财务", 5, True, "")])
    for p in people:
        if p["name"] in ("销售5", "销售17"):
            p["pref_floor"], p["pref_area"] = "4楼", "C区"
            p["pref_raw"] = "4楼C区"
    seats = _mk_seats([("3楼", "A区", 40), ("3楼", "B区", 40),
                       ("4楼", "A区", 20), ("4楼", "B区", 15), ("4楼", "C区", 15)])
    un = assign(people, seats)
    assigned = [p for p in people if p["seat"]]
    used_seats = [p["seat"]["seat"] for p in assigned]
    ds = dept_stats(people)
    ok(len(assigned) == 120, "120 人全部分到工位")
    ok(sum(1 for s in seats if s["free"]) == 10, "130 个工位空 10 个")
    ok(len(set(used_seats)) == len(used_seats), "没有两个人共用一个工位")
    ok(len({p["name"] for p in assigned}) == len(assigned), "一个人只有一个工位")
    ok(all(p["seat"]["area"] == p["pref_area"] and p["seat"]["floor"] == p["pref_floor"]
           for p in people if p["pref_area"]), "指定同区全部满足")
    sd = ds["销售"]
    ok(len(sd["floors"]) == 2 and sd["floors"]["3楼"] == 80 and sd["floors"]["4楼"] == 10,
       "销售 90 人拆到两层：3 楼 80、4 楼 10")
    ok(sum(v["total"] for v in ds.values()) == 120, "部门分布人数合计 120")

    # 2) 工位不够：10 人 6 个位
    p2 = _mk_people([("测试", 10, True, "")])
    s2 = _mk_seats([("1楼", "A区", 6)])
    u2 = assign(p2, s2)
    ok(sum(1 for p in p2 if p["seat"]) == 6, "工位不够时先坐满 6 个")
    ok(len(u2) == 4 and all("工位不足" in w for p, w in u2), "剩下的 4 人明确标工位不足")

    # 3) 外勤不分配
    p3 = _mk_people([("销售", 3, True, ""), ("市场", 2, False, "")])
    s3 = _mk_seats([("2楼", "A区", 5)])
    u3 = assign(p3, s3)
    ok(sum(1 for p in p3 if p["seat"]) == 3, "外勤不占固定工位，不参与分配")
    ok(sum(1 for p, w in u3 if "不占固定工位" in w) == 2, "外勤单列 2 人")

    # 4) 指定同区满了要报，不硬塞到别处
    p4 = _mk_people([("设计", 1, True, "5楼D区")])
    s4 = _mk_seats([("5楼", "A区", 3)])
    u4 = assign(p4, s4)
    ok(not p4[0]["seat"] and u4 and "指定同区" in u4[0][1], "指定同区没有空位时明确报出来，不静默改区")

    # 5) 稽核：重复分配、一席多人、无效工位、部门错位
    s5 = _mk_seats([("3楼", "A区", 3)])
    s5[2]["owner"] = norm("技术")
    recs = [
        {"row": 3, "name": "甲", "dept": "销售", "seat": "3A-01", "note": ""},
        {"row": 4, "name": "甲", "dept": "销售", "seat": "3A-02", "note": ""},
        {"row": 5, "name": "乙", "dept": "销售", "seat": "3A-01", "note": ""},
        {"row": 6, "name": "丙", "dept": "技术", "seat": "3A-03", "note": ""},
        {"row": 7, "name": "丁", "dept": "财务", "seat": "3A-03", "note": ""},
        {"row": 8, "name": "戊", "dept": "销售", "seat": "9Z-99", "note": ""},
    ]
    issues = audit(recs, s5)
    kinds = [x[1] for x in issues]
    ok(kinds.count("重复分配") == 1, "稽核抓到 1 条重复分配")
    ok(kinds.count("一席多人") == 2, "稽核抓到 2 条一席多人（3A-01、3A-03）")
    ok(kinds.count("无效工位") == 1, "稽核抓到 1 条无效工位")
    ok("部门错位" in kinds, "稽核抓到预留部门不符（部门错位）")
    return checks


def cmd_check(a):
    print("工位分配自检")
    print("=" * 46)
    print("一、内置算例（手算核对）")
    checks = selftest()
    for okv, label in checks:
        print(f"  {'✔' if okv else '✘'} {label}")
    good = sum(1 for okv, _ in checks if okv)
    print(f"  {good}/{len(checks)} 项通过")
    if a.people and a.seats:
        pf, pname, pcols, people = load_people(a.people, a.people_sheet)
        sf, sname, scols, seats, dup = load_seats(a.seats, a.seats_sheet)
        un = assign(people, seats)
        print(f"\n二、试排：{pf.name}（{len(people)} 人）+ {sf.name}（{len(seats)} 个工位）")
        print(f"  已分配 {sum(1 for p in people if p['seat'])} 人，未分配 {len(un)} 人，"
              f"空工位 {sum(1 for s in seats if s['free'])} 个")
        print("  ✔ 数据能读、能排；要正式出表跑 assign。")
    else:
        print("\n没给人员名单和工位表：只跑了内置算例。要试排自己的数据："
              "check 人员名单.xlsx 工位表.xlsx")
    return 0 if good == len(checks) else 2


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
    print("CSV 用标准库读，Excel 用 openpyxl；本技能不需要 Word。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="sm.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("assign", help="分配工位：出 工位分配.xlsx（明细、未分配、占用率、部门分布、建议）")
    c.add_argument("people", help="人员名单（xlsx/csv）：姓名、部门、岗位、是否需固定工位、指定同区")
    c.add_argument("seats", help="工位表（xlsx/csv）：楼层、区域、工位号、类型、状态、预留部门")
    c.add_argument("--people-sheet", help="人员名单在第几张表")
    c.add_argument("--seats-sheet", help="工位表在第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("audit", help="稽核已有分配记录：重复分配、一席多人、无效工位、部门错位")
    c.add_argument("file", help="分配记录（xlsx/csv）：姓名、部门、工位号")
    c.add_argument("--seats", help="工位表（可选）：用来查无效工位和预留部门")
    c.add_argument("--people", help="人员名单（可选）：用来查漏分配、外勤被分配、指定同区")
    c.add_argument("--sheet", help="分配记录在第几张表")
    c.add_argument("--seats-sheet", help="工位表在第几张表")
    c.add_argument("--people-sheet", help="人员名单在第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造示例：人员名单.xlsx + 工位表.xlsx + 分配记录.xlsx")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="自检：内置算例断言 + 可选试排自己的名单")
    c.add_argument("people", nargs="?", help="人员名单（可选）")
    c.add_argument("seats", nargs="?", help="工位表（可选）")
    c.add_argument("--people-sheet", help="人员名单在第几张表")
    c.add_argument("--seats-sheet", help="工位表在第几张表")

    return hk.run(p, {"assign": cmd_assign, "audit": cmd_audit,
                      "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
