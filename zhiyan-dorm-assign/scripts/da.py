"""宿舍床位分配：读名单（姓名、性别、班级或部门、作息、指定同住）和宿舍表（楼栋、房号、性别、床位数、已住），
硬约束：同房同性别、不超床位（已住的先扣掉）、指定同住的人必须同房（放不下就报出来，不拆开）；
软约束：同班级/部门尽量集中、作息相近的住一起。贪心分配，标未分到的人和剩下的空床；
出《宿舍分配.xlsx》（分配表、按房间、未分配、空床、硬约束核对）和《入住通知.docx》。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
from datetime import date
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("分配结果是按表里的性别、班级、作息和指定同住自动排的初稿：特殊情况（身体原因、少数民族习惯、"
            "宿管要求）要人工调整；以宿管和学工/行政部门最后公布的为准。")

W_SAME_GROUP = 10   # 同班级/部门每多一个人
W_DIFF_GROUP = -5   # 房里每有一个别的班级/部门的人
W_SAME_SCHED = 3    # 作息相同每多一个人
W_DIFF_SCHED = -1   # 作息不同每多一个人

PERSON_ALIASES = {
    "id": ("学号", "工号", "编号", "员工编号", "学生编号", "身份证后四位", "证件号"),
    "name": ("姓名", "名字", "学生姓名", "员工姓名", "人员"),
    "sex": ("性别",),
    "group": ("班级", "部门", "班别", "专业班级", "所在班级", "所在部门", "车间", "小组", "院系", "专业", "组别"),
    "sched": ("作息", "作息习惯", "作息时间", "睡觉时间", "就寝时间", "班次", "早晚班", "作息类型"),
    "mate": ("指定同住", "同住", "想同住", "室友", "指定室友", "希望同住", "同住人", "结伴"),
    "note": ("备注", "说明", "特殊情况"),
}
PERSON_ORDER = ["id", "name", "sex", "group", "sched", "mate", "note"]

ROOM_ALIASES = {
    "bld": ("楼栋", "楼号", "宿舍楼", "楼", "公寓", "栋"),
    "room": ("房号", "房间号", "宿舍号", "寝室号", "房间", "宿舍", "寝室", "门牌号"),
    "sex": ("性别", "男女", "入住性别", "楼栋性别"),
    "beds": ("床位数", "床位", "床数", "几人间", "可住人数", "容量", "总床位"),
    "occ": ("已住", "已住人数", "已入住", "在住", "现住人数", "已占床位"),
    "note": ("备注", "说明"),
}
ROOM_ORDER = ["bld", "room", "sex", "beds", "occ", "note"]


# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect(headers, aliases, order):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in order:
        for i, h in enumerate(hs):
            if i not in used and h and h in aliases[role]:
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
        if role not in found and i not in used:
            found[role] = i
            used.add(i)
    return found


def best_header(rows, kind):
    al, od = (PERSON_ALIASES, PERSON_ORDER) if kind == "person" else (ROOM_ALIASES, ROOM_ORDER)
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect(r, al, od)
        if kind == "person":
            sc = len(cols) + (5 if "name" in cols else 0) + (4 if "sex" in cols else 0)
            sc -= 6 if ("beds" in detect(r, ROOM_ALIASES, ROOM_ORDER)) else 0
        else:
            sc = len(cols) + (5 if "beds" in cols else 0) + (3 if "room" in cols else 0)
        if sc > best[0]:
            best = (sc, i, cols)
    return best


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
        names = [sheet] if sheet else list(wb.sheetnames)
        if sheet and sheet not in wb.sheetnames:
            raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(wb.sheetnames)}")
        out = []
        for n in names:
            rows = [list(r) for r in wb[n].iter_rows(values_only=True)]
            if rows:
                out.append((n, rows[:20000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


def txt(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def to_int(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return int(v)
    m = re.search(r"\d+", str(v))
    return int(m.group()) if m else None


def sex_of(v):
    s = norm(v)
    if not s:
        return ""
    if s in ("男", "男生", "男性", "m", "male", "boy", "1") or (s.startswith("男") and "女" not in s):
        return "男"
    if s in ("女", "女生", "女性", "f", "female", "girl", "0", "2") or (s.startswith("女") and "男" not in s):
        return "女"
    if "男" in s and "女" not in s:
        return "男"
    if "女" in s and "男" not in s:
        return "女"
    return "?"


# ---------- 解析 ----------

def parse_people(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return txt(row[j]) if j is not None and j < len(row) else ""
        name = g("name")
        if not name:
            continue
        out.append({"row": i + 1, "id": g("id"), "name": name, "sex_raw": g("sex"), "sex": sex_of(g("sex")),
                    "group": g("group"), "sched": g("sched"), "mate_raw": g("mate"), "note": g("note")})
    return out


def parse_rooms(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None
        room = txt(g("room"))
        bld = txt(g("bld"))
        if not (room or bld):
            continue
        beds = to_int(g("beds"))
        occ = to_int(g("occ")) or 0
        out.append({"row": i + 1, "bld": bld, "room": room, "sex_raw": txt(g("sex")), "sex": sex_of(g("sex")),
                    "beds": beds, "occ": occ, "note": txt(g("note"))})
    return out


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    books = open_book(f, getattr(a, "sheet", None))
    if getattr(a, "rooms", None):
        rf = hk.need_file(a.rooms, ".xlsx", ".xlsm", ".csv")
        rbooks = open_book(rf)
    else:
        rf, rbooks = f, books
    pb = max(((best_header(rows, "person"), n, rows) for n, rows in books), key=lambda x: x[0][0])
    rb = max(((best_header(rows, "room"), n, rows) for n, rows in rbooks if not (rf == f and n == pb[1])),
             key=lambda x: x[0][0], default=None)
    (psc, ph, pcols), pname, prows = pb
    if "name" not in pcols or "sex" not in pcols:
        raise hk.UserError("名单里找不到「姓名」「性别」两列：表头要写这两个字，放在前 15 行")
    if rb is None:
        raise hk.UserError("没找到宿舍表：在同一个 Excel 里加一张「宿舍」表（楼栋、房号、性别、床位数、已住），"
                           "或用 --rooms 指定单独的文件")
    (rsc, rh, rcols), rname, rrows = rb
    if "beds" not in rcols or ("room" not in rcols and "bld" not in rcols):
        raise hk.UserError("宿舍表里找不到「房号」「床位数」：表头要写清楚")
    people = parse_people(prows, ph, pcols)
    rooms = parse_rooms(rrows, rh, rcols)
    if not people:
        raise hk.UserError("名单表头下面没有人")
    if not rooms:
        raise hk.UserError("宿舍表头下面没有房间")
    meta = {"file": f.name, "psheet": pname, "prow": ph + 1, "pcols": pcols,
            "rfile": rf.name, "rsheet": rname, "rrow": rh + 1, "rcols": rcols}
    return people, rooms, meta


# ---------- 分配 ----------

def make_units(people, issues):
    """按「指定同住」连成组（A 写 B、B 写 C 就是三人一组）；返回 [人下标列表]"""
    by_key = {}
    for i, p in enumerate(people):
        for k in {p["name"], p["id"]} - {""}:
            by_key.setdefault(k, []).append(i)
    parent = list(range(len(people)))

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x
    for i, p in enumerate(people):
        if not p["mate_raw"]:
            continue
        for t in re.split(r"[、,，;；/／\s]+", p["mate_raw"]):
            if not t or t in (p["name"], p["id"]):
                continue
            hit = by_key.get(t, [])
            if not hit:
                issues.append(("⚠", f"第 {p['row']} 行 {p['name']}", f"指定同住的「{t}」不在名单里",
                               "核对名字或学号/工号；这条同住要求先不算"))
                continue
            if len(hit) > 1:
                issues.append(("⚠", f"第 {p['row']} 行 {p['name']}", f"指定同住的「{t}」名单里有 {len(hit)} 个同名",
                               "改写成学号/工号；这条同住要求先不算"))
                continue
            a, b = find(i), find(hit[0])
            if a != b:
                parent[a] = b
    groups = {}
    for i in range(len(people)):
        groups.setdefault(find(i), []).append(i)
    return list(groups.values())


def assign(people, rooms):
    """返回 (分配结果 {人下标: 房间下标}, 未分配 [(人下标, 原因)], 提示 issues)"""
    issues = []
    rooms_ok = []
    for ri, r in enumerate(rooms):
        label = f"{r['bld']}{r['room']}"
        if r["sex"] not in ("男", "女"):
            issues.append(("✘", f"宿舍表第 {r['row']} 行 {label}", f"房间性别「{r['sex_raw'] or '空'}」认不出",
                           "填「男」或「女」；这间先不分人"))
            continue
        if not r["beds"] or r["beds"] <= 0:
            issues.append(("✘", f"宿舍表第 {r['row']} 行 {label}", "床位数没填或不是正数", "补床位数；这间先不分人"))
            continue
        if r["occ"] > r["beds"]:
            issues.append(("✘", f"宿舍表第 {r['row']} 行 {label}", f"已住 {r['occ']} 人超过床位数 {r['beds']}",
                           "核对已住人数；这间按没有空床算"))
        rooms_ok.append(ri)
    free = {ri: max(0, rooms[ri]["beds"] - rooms[ri]["occ"]) for ri in rooms_ok}
    members = {ri: [] for ri in rooms_ok}
    placed, unplaced = {}, []

    for i, p in enumerate(people):
        if p["sex"] not in ("男", "女"):
            issues.append(("✘", f"名单第 {p['row']} 行 {p['name']}", f"性别「{p['sex_raw'] or '空'}」认不出",
                           "填「男」或「女」；这个人先不分"))
    units = make_units(people, issues)
    final_units = []
    for u in units:
        sexes = {people[i]["sex"] for i in u}
        if len(u) > 1 and (len(sexes) > 1 or not sexes <= {"男", "女"}):
            names = "、".join(people[i]["name"] for i in u)
            issues.append(("✘", names, "指定同住的人性别不同（或性别认不出），同房同性别是硬约束",
                           "这几人拆开按单人分；确实要同住的请人工安排"))
            final_units += [[i] for i in u]
        else:
            final_units.append(u)

    def score(ri, u):
        s = 0
        for j in members[ri]:
            q = people[j]
            for i in u:
                p = people[i]
                if p["group"] and q["group"]:
                    s += W_SAME_GROUP if p["group"] == q["group"] else W_DIFF_GROUP
                if p["sched"] and q["sched"]:
                    s += W_SAME_SCHED if p["sched"] == q["sched"] else W_DIFF_SCHED
        return s

    # 班级/部门人数多的先排，组内先排多人的同住组，再按作息排，作息相近的挨着放
    gsize = {}
    for p in people:
        gsize[p["group"]] = gsize.get(p["group"], 0) + 1
    order = sorted(final_units, key=lambda u: (
        -(len(u) > 1), -len(u),
        -gsize.get(people[u[0]]["group"], 0), people[u[0]]["group"],
        people[u[0]]["sched"], people[u[0]]["row"]))
    # 两轮：第一轮单人只进「不会和别的班混」的房（软约束分 ≥ 0），会混的先放一放，
    # 等各班都进了自己的房再在第二轮补剩下的空床；同住组第一轮就放，保证整组有地方
    deferred = []
    for rnd in (1, 2):
        for u in (order if rnd == 1 else deferred):
            sx = people[u[0]]["sex"]
            if sx not in ("男", "女"):
                unplaced += [(i, "性别认不出") for i in u]
                continue
            cand = [ri for ri in rooms_ok if rooms[ri]["sex"] == sx and free[ri] >= len(u)]
            if not cand:
                if len(u) > 1:
                    most = max([free[ri] for ri in rooms_ok if rooms[ri]["sex"] == sx] or [0])
                    why = (f"指定同住 {len(u)} 人要同房，{sx}生房间最多只剩 {most} 张空床，放不下；"
                           f"不拆开，请人工调整")
                else:
                    why = f"{sx}生房间没有空床了"
                unplaced += [(i, why) for i in u]
                continue
            # 软约束分高的优先；分数一样就先把快满的房填满（少开一间），再按表格里的先后
            best = max(cand, key=lambda ri: (score(ri, u), -free[ri], -rooms_ok.index(ri)))
            if rnd == 1 and len(u) == 1 and score(best, u) < 0:
                deferred.append(u)
                continue
            for i in u:
                placed[i] = best
                members[best].append(i)
            free[best] -= len(u)
    return placed, unplaced, issues, rooms_ok, free, members, final_units


def verify(people, rooms, placed, units):
    """硬约束核对：混住、超员、同住拆开"""
    errs = []
    cnt = {}
    for i, ri in placed.items():
        cnt.setdefault(ri, []).append(i)
        if people[i]["sex"] != rooms[ri]["sex"]:
            errs.append(f"{people[i]['name']} 性别和房间 {rooms[ri]['bld']}{rooms[ri]['room']} 不符")
    for ri, ms in cnt.items():
        r = rooms[ri]
        if len(ms) + r["occ"] > r["beds"]:
            errs.append(f"{r['bld']}{r['room']} 超员：床位 {r['beds']}，已住 {r['occ']}，新分 {len(ms)}")
        if len({people[i]['sex'] for i in ms}) > 1:
            errs.append(f"{r['bld']}{r['room']} 男女混住")
    for u in units:
        if len(u) > 1:
            where = {placed.get(i) for i in u}
            if len(where) > 1:
                errs.append("指定同住被拆开：" + "、".join(people[i]["name"] for i in u))
    return errs


def run_assign(people, rooms):
    placed, unplaced, issues, rooms_ok, free, members, units = assign(people, rooms)
    errs = verify(people, rooms, placed, units)
    bed = {}
    for ri in rooms_ok:
        for k, i in enumerate(members[ri]):
            bed[i] = rooms[ri]["occ"] + k + 1
    return {"placed": placed, "unplaced": unplaced, "issues": issues, "rooms_ok": rooms_ok, "free": free,
            "members": members, "units": units, "errs": errs, "bed": bed}


# ---------- 输出 ----------

def room_label(r):
    return f"{r['bld']} {r['room']}".strip()


def write_xlsx(out, people, rooms, R):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    wb = Workbook()

    def sheet(ws, title, head, rows, widths, fills=None):
        ws["A1"] = title
        ws["A1"].font = Font(bold=True, size=13)
        for j, h in enumerate(head, 1):
            c = ws.cell(3, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for i, r in enumerate(rows):
            for j, v in enumerate(r, 1):
                c = ws.cell(4 + i, j, v)
                c.alignment = Alignment(vertical="top", wrap_text=isinstance(v, str) and len(v) > 16)
                if fills and fills[i]:
                    c.fill = fills[i]
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = "A4"

    mate_of = {}
    for u in R["units"]:
        if len(u) > 1:
            for i in u:
                mate_of[i] = "、".join(people[j]["name"] for j in u if j != i)
    why = dict(R["unplaced"])
    order = sorted(range(len(people)), key=lambda i: (
        i not in R["placed"],
        (R["rooms_ok"].index(R["placed"][i]), R["bed"][i]) if i in R["placed"] else (0, 0), people[i]["row"]))
    rows, fills = [], []
    for i in order:
        p = people[i]
        if i in R["placed"]:
            r = rooms[R["placed"][i]]
            rows.append([p["id"], p["name"], p["sex"] or p["sex_raw"], p["group"], p["sched"], mate_of.get(i, ""),
                         r["bld"], r["room"], f"{R['bed'][i]} 号床", "已分配"])
            fills.append(None)
        else:
            rows.append([p["id"], p["name"], p["sex"] or p["sex_raw"], p["group"], p["sched"], mate_of.get(i, ""),
                         "", "", "", "未分配：" + why.get(i, "")])
            fills.append(red)
    ws = wb.active
    ws.title = "分配表"
    sheet(ws, f"宿舍分配表（{len(R['placed'])} 人已分配，{len(R['unplaced'])} 人未分配）",
          ["学号/工号", "姓名", "性别", "班级/部门", "作息", "指定同住", "楼栋", "房号", "床位", "状态"],
          rows, [12, 10, 6, 14, 10, 14, 10, 8, 8, 40], fills)

    rows, fills = [], []
    for ri in R["rooms_ok"]:
        r = rooms[ri]
        ms = R["members"][ri]
        groups = {}
        for i in ms:
            groups[people[i]["group"] or "未填"] = groups.get(people[i]["group"] or "未填", 0) + 1
        scheds = {}
        for i in ms:
            scheds[people[i]["sched"] or "未填"] = scheds.get(people[i]["sched"] or "未填", 0) + 1
        left = R["free"][ri]
        rows.append([r["bld"], r["room"], r["sex"], r["beds"], r["occ"], len(ms), left,
                     "、".join(people[i]["name"] for i in ms),
                     "、".join(f"{k}{v}" for k, v in groups.items()),
                     "、".join(f"{k}{v}" for k, v in scheds.items())])
        fills.append(green if left == 0 else (yellow if left and ms else None))
    sheet(wb.create_sheet("按房间"), "按房间（已住 + 新分 ≤ 床位数；满员标绿，还有空床标黄）",
          ["楼栋", "房号", "性别", "床位数", "已住", "新分", "空床", "新分名单", "班级构成", "作息构成"],
          rows, [10, 8, 6, 8, 6, 6, 6, 36, 24, 20], fills)

    rows = [[people[i]["id"], people[i]["name"], people[i]["sex"] or people[i]["sex_raw"], people[i]["group"],
             mate_of.get(i, ""), w] for i, w in R["unplaced"]]
    if not rows:
        rows = [["—", "全部分到了", "", "", "", ""]]
    sheet(wb.create_sheet("未分配"), f"未分配（{len(R['unplaced'])} 人）",
          ["学号/工号", "姓名", "性别", "班级/部门", "指定同住", "原因"], rows, [12, 10, 6, 14, 14, 60],
          [red] * len(R["unplaced"]) or None)

    rows = []
    tot = {"男": 0, "女": 0}
    for ri in R["rooms_ok"]:
        if R["free"][ri] > 0:
            r = rooms[ri]
            tot[r["sex"]] += R["free"][ri]
            rows.append([r["bld"], r["room"], r["sex"], R["free"][ri],
                         "、".join(f"{k} 号床" for k in range(r["beds"] - R["free"][ri] + 1, r["beds"] + 1))])
    if not rows:
        rows = [["—", "没有空床", "", 0, ""]]
    sheet(wb.create_sheet("空床"), f"剩下的空床：男 {tot['男']} 张、女 {tot['女']} 张",
          ["楼栋", "房号", "性别", "空床数", "床位号"], rows, [10, 8, 6, 8, 40])

    rows = [["男女混住", "0 间" if not any("混住" in e or "不符" in e for e in R["errs"]) else "有", "同房同性别"],
            ["超员", "0 间" if not any("超员" in e for e in R["errs"]) else "有", "已住 + 新分 ≤ 床位数"],
            ["指定同住被拆开", "0 组" if not any("拆开" in e for e in R["errs"]) else "有",
             "放不下的整组列入未分配，不拆"]]
    rows += [["✘ " + e, "", ""] for e in R["errs"]]
    rows += [[f"{lv} {who}", what, fix] for lv, who, what, fix in R["issues"]]
    sheet(wb.create_sheet("硬约束核对"), "硬约束核对和数据提示", ["项目", "结果", "说明"], rows, [36, 40, 50],
          [red if (r[0].startswith("✘")) else None for r in rows])
    wb.save(str(out))


def write_docx(out, people, rooms, R, meta):
    from docx import Document
    from docx.shared import Pt
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name = "微软雅黑"
    st.font.size = Pt(10.5)
    try:
        from docx.oxml.ns import qn
        st.element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
    except (AttributeError, ImportError):
        pass
    doc.add_heading(meta["title"], 0)
    when = f"{meta['checkin']} 起" if meta["checkin"] else "按通知时间"
    doc.add_paragraph(f"以下同学/同事请{when}到对应宿舍入住。床位号以门口名单为准，入住时带好证件到宿管处登记、领钥匙。"
                      f"如有特殊情况需调整，请在入住前联系{meta['contact'] or '宿管或班主任/部门负责人'}，不要私自换床。")
    doc.add_heading("一、按班级/部门查", 1)
    groups = {}
    for i in sorted(R["placed"], key=lambda i: people[i]["row"]):
        groups.setdefault(people[i]["group"] or "未填班级/部门", []).append(i)
    for g, ids in groups.items():
        doc.add_heading(f"{g}（{len(ids)} 人）", 2)
        t = doc.add_table(rows=1, cols=4)
        t.style = "Table Grid"
        for k, h in enumerate(["姓名", "性别", "宿舍", "床位"]):
            t.rows[0].cells[k].text = h
        for i in ids:
            r = rooms[R["placed"][i]]
            c = t.add_row().cells
            for k, v in enumerate([people[i]["name"], people[i]["sex"], room_label(r), f"{R['bed'][i]} 号床"]):
                c[k].text = v
    doc.add_heading("二、按房间贴门口", 1)
    for ri in R["rooms_ok"]:
        ms = R["members"][ri]
        if not ms:
            continue
        r = rooms[ri]
        doc.add_heading(f"{room_label(r)}（{r['sex']}，{r['beds']} 人间，原已住 {r['occ']} 人）", 2)
        doc.add_paragraph("新入住：" + "；".join(f"{R['bed'][i]} 号床 {people[i]['name']}"
                                               f"（{people[i]['group'] or '—'}）" for i in ms))
    if R["unplaced"]:
        doc.add_heading("三、暂未分到床位", 1)
        doc.add_paragraph("以下人员暂时没有床位，宿管会另行安排，请留意通知：" +
                          "、".join(people[i]["name"] for i, _ in R["unplaced"]) + "。")
    doc.add_paragraph("")
    doc.add_paragraph(DISCLAIM)
    doc.add_paragraph(f"{meta['org'] or '宿舍管理办公室'}　{date.today().isoformat()}")
    doc.save(str(out))


def summary_print(people, rooms, R):
    for sx in ("男", "女"):
        n = sum(1 for p in people if p["sex"] == sx)
        got = sum(1 for i in R["placed"] if people[i]["sex"] == sx)
        beds = sum(R["free"][ri] + len(R["members"][ri]) for ri in R["rooms_ok"] if rooms[ri]["sex"] == sx)
        left = sum(R["free"][ri] for ri in R["rooms_ok"] if rooms[ri]["sex"] == sx)
        print(f"  {sx}：{n} 人，可用空床 {beds} 张 → 分到 {got} 人，未分到 {n - got} 人，剩空床 {left} 张")


# ---------- 命令 ----------

def cmd_assign(a):
    people, rooms, meta = load(a)
    R = run_assign(people, rooms)
    print(f"读到：名单 {meta['file']}「{meta['psheet']}」第 {meta['prow']} 行表头，{len(people)} 人；"
          f"宿舍 {meta['rfile']}「{meta['rsheet']}」第 {meta['rrow']} 行表头，{len(rooms)} 间")
    miss = [n for k, n in (("group", "班级/部门"), ("sched", "作息"), ("mate", "指定同住"))
            if k not in meta["pcols"]]
    if miss:
        print(f"名单里没有：{'、'.join(miss)}（这几项就不参与分配）")
    print("\n一、分配结果")
    summary_print(people, rooms, R)
    print("\n二、硬约束核对")
    if R["errs"]:
        for e in R["errs"]:
            print(f"  ✘ {e}")
    else:
        print("  ✔ 没有男女混住、没有超员、指定同住都在同一间")
    if R["unplaced"]:
        print("\n三、未分配")
        for i, w in R["unplaced"]:
            print(f"  · {people[i]['name']}（{people[i]['sex'] or '?'}，{people[i]['group'] or '—'}）：{w}")
    if R["issues"]:
        print("\n数据提示（详见 Excel「硬约束核对」）")
        for lv, who, what, fix in R["issues"][:12]:
            print(f"  {lv} {who}：{what}；{fix}")
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_dir.mkdir(parents=True, exist_ok=True)
    x = hk.new_path(out_dir / "宿舍分配.xlsx")
    w = hk.new_path(out_dir / "入住通知.docx")
    write_xlsx(x, people, rooms, R)
    write_docx(w, people, rooms, R, {"title": a.title or "宿舍入住通知", "checkin": a.checkin or "",
                                     "contact": a.contact or "", "org": a.org or ""})
    print(f"\n出好了：{x.name}（分配表、按房间、未分配、空床、硬约束核对）和 {w.name}")
    return 2 if R["errs"] else 0


def cmd_check(a):
    print("一、内置算例自检（硬约束必须全满足）")
    fails, stat = [], {"n": 0}

    def eq(what, got, want):
        stat["n"] += 1
        ok = got == want
        print(f"  {'✔' if ok else '✘'} {what}：{got}" + ("" if ok else f"（应为 {want}）"))
        if not ok:
            fails.append(what)

    def P(name, sex, group="", sched="", mate="", row=0):
        return {"row": row, "id": "", "name": name, "sex_raw": sex, "sex": sex_of(sex), "group": group,
                "sched": sched, "mate_raw": mate, "note": ""}

    def Rm(bld, room, sex, beds, occ=0, row=0):
        return {"row": row, "bld": bld, "room": room, "sex_raw": sex, "sex": sex_of(sex), "beds": beds,
                "occ": occ, "note": ""}

    # 场景 1：男 5 人（男1、男2 指定同住）、女 3 人；男生房 2 间各 4 床，女生房 1 间 2 床
    people = [P("男1", "男", "一班", "早睡", "男2", 2), P("男2", "男", "二班", "晚睡", "", 3),
              P("男3", "男", "一班", "早睡", "", 4), P("男4", "男", "二班", "晚睡", "", 5),
              P("男5", "男", "一班", "早睡", "", 6),
              P("女1", "女", "一班", "早睡", "", 7), P("女2", "女", "一班", "早睡", "", 8),
              P("女3", "女", "二班", "晚睡", "", 9)]
    rooms = [Rm("1栋", "101", "男", 4, 0, 2), Rm("1栋", "102", "男", 4, 0, 3), Rm("2栋", "201", "女", 2, 0, 4)]
    R = run_assign(people, rooms)
    men = [i for i, p in enumerate(people) if p["sex"] == "男"]
    eq("男生 5 人全部分到", sum(1 for i in men if i in R["placed"]), 5)
    eq("男1、男2 指定同住在同一间", R["placed"].get(0) == R["placed"].get(1) and 0 in R["placed"], True)
    eq("女生分到 2 人", sum(1 for i in R["placed"] if people[i]["sex"] == "女"), 2)
    eq("未分配清单只有 1 个女生", [people[i]["sex"] for i, _ in R["unplaced"]], ["女"])
    eq("未分到的是二班的女3（一班两人集中）", [people[i]["name"] for i, _ in R["unplaced"]], ["女3"])
    eq("硬约束核对：无超员、无混住、同住没拆开", R["errs"], [])
    over = [ri for ri in R["rooms_ok"] if len(R["members"][ri]) + rooms[ri]["occ"] > rooms[ri]["beds"]]
    mixed = [ri for ri in R["rooms_ok"] if any(people[i]["sex"] != rooms[ri]["sex"] for i in R["members"][ri])]
    eq("逐间数：超员房间", over, [])
    eq("逐间数：混住房间", mixed, [])
    eq("男生剩空床 3 张", sum(R["free"][ri] for ri in R["rooms_ok"] if rooms[ri]["sex"] == "男"), 3)

    # 场景 2：已住扣床位：4 人间已住 3，只能再放 1 人
    people2 = [P("甲", "男", "一班"), P("乙", "男", "一班")]
    rooms2 = [Rm("3栋", "301", "男", 4, 3)]
    R2 = run_assign(people2, rooms2)
    eq("已住 3 人的 4 人间只再分 1 人", (len(R2["placed"]), len(R2["unplaced"])), (1, 1))
    eq("新分的人排在 4 号床", list(R2["bed"].values()), [4])

    # 场景 3：同班集中：一班 4 人、二班 4 人，2 间 4 人间 → 每间只有一个班
    people3 = [P(f"一{i}", "女", "一班", "早睡") for i in range(4)] + \
              [P(f"二{i}", "女", "二班", "晚睡") for i in range(4)]
    people3 = [people3[k] for k in (0, 4, 1, 5, 2, 6, 3, 7)]  # 打乱
    rooms3 = [Rm("5栋", "501", "女", 4), Rm("5栋", "502", "女", 4)]
    R3 = run_assign(people3, rooms3)
    eq("同班集中：每间只有一个班", sorted(len({people3[i]["group"] for i in R3["members"][ri]})
                                          for ri in R3["rooms_ok"]), [1, 1])

    # 场景 4：指定同住性别不同 → 不同住，报出来；指定同住 3 人但只剩 2 床 → 整组未分配，不拆
    people4 = [P("A", "男", mate="B"), P("B", "女"), P("C", "男", mate="D"), P("D", "男", mate="E"), P("E", "男")]
    rooms4 = [Rm("6栋", "601", "男", 2), Rm("6栋", "602", "女", 2)]
    R4 = run_assign(people4, rooms4)
    eq("男女指定同住：报冲突", any("性别不同" in x[2] for x in R4["issues"]), True)
    eq("男女指定同住：拆开后各自分到", (0 in R4["placed"], 1 in R4["placed"]), (True, True))
    eq("三人同住放不下：整组未分配", sorted(people4[i]["name"] for i, _ in R4["unplaced"]), ["C", "D", "E"])
    eq("三人同住放不下：原因写清", "放不下" in R4["unplaced"][0][1], True)
    eq("场景 4 硬约束核对", R4["errs"], [])

    print("\n二、表和数据检查")
    if getattr(a, "file", None):
        people, rooms, meta = load(a)
        R = run_assign(people, rooms)
        print(f"  名单 {len(people)} 人、宿舍 {len(rooms)} 间")
        seen = {}
        for p in people:
            k = p["id"] or p["name"]
            if k in seen:
                print(f"  ⚠ 第 {p['row']} 行 {p['name']}：和第 {seen[k]} 行重复（{'学号/工号' if p['id'] else '同名'}），"
                      f"确认是不是录了两次")
            seen.setdefault(k, p["row"])
        for lv, who, what, fix in R["issues"]:
            print(f"  {lv} {who}：{what}；{fix}")
        for sx in ("男", "女"):
            n = sum(1 for p in people if p["sex"] == sx)
            beds = sum(max(0, r["beds"] - r["occ"]) for r in rooms if r["sex"] == sx and r["beds"])
            if n > beds:
                print(f"  ⚠ {sx}：{n} 人，空床只有 {beds} 张，至少 {n - beds} 人分不到")
        if not R["issues"]:
            print("  ✔ 性别、床位、指定同住都认得出")
    else:
        print("  （没给文件，只跑了算例；查具体名单：check 宿舍分配.xlsx 这类文件）")
    print()
    if fails:
        print(f"✘ 自检没通过：{len(fails)} 项对不上（{'、'.join(fails)}）")
        return 2
    print(f"✔ 自检通过：{stat['n']} 项算例都对，硬约束都满足")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "名单"
    head = ["学号", "姓名", "性别", "班级", "作息", "指定同住", "备注"]
    data = [
        ("2026001", "张浩", "男", "计科1班", "早睡", "李明", ""),
        ("2026002", "李明", "男", "计科1班", "早睡", "张浩", ""),
        ("2026003", "王磊", "男", "计科1班", "晚睡", "", ""),
        ("2026004", "赵强", "男", "计科1班", "早睡", "", ""),
        ("2026005", "孙涛", "男", "计科2班", "晚睡", "周杰", ""),
        ("2026006", "周杰", "男", "计科2班", "晚睡", "", ""),
        ("2026007", "吴昊", "男", "计科2班", "晚睡", "", ""),
        ("2026008", "郑凯", "男", "计科2班", "早睡", "", ""),
        ("2026009", "冯宇", "男", "软工1班", "早睡", "", ""),
        ("2026010", "陈宁", "男", "软工1班", "晚睡", "", ""),
        ("2026011", "刘洋", "男", "软工1班", "早睡", "", ""),
        ("2026012", "黄鹏", "男", "软工1班", "早睡", "林峰、何斌", "三人想住一起"),
        ("2026013", "林峰", "男", "软工1班", "早睡", "", ""),
        ("2026014", "何斌", "男", "软工1班", "早睡", "", ""),
        ("2026015", "王芳", "女", "计科1班", "早睡", "陈静", ""),
        ("2026016", "陈静", "女", "计科1班", "早睡", "", ""),
        ("2026017", "杨丽", "女", "计科1班", "晚睡", "", ""),
        ("2026018", "朱婷", "女", "计科2班", "晚睡", "", ""),
        ("2026019", "徐敏", "女", "计科2班", "晚睡", "", ""),
        ("2026020", "马丹", "女", "软工1班", "早睡", "", ""),
        ("2026021", "胡月", "女", "软工1班", "早睡", "", ""),
        ("2026022", "高雪", "女", "软工1班", "晚睡", "", ""),
        ("2026023", "罗兰", "女", "软工1班", "早睡", "刘洋", "填错了，指定了男生"),
        ("2026024", "宋佳", "女", "软工1班", "晚睡", "", ""),
    ]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
    for i, r in enumerate(data, 2):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for col, w in zip("ABCDEFG", [10, 8, 6, 10, 8, 14, 20]):
        ws.column_dimensions[col].width = w
    ws2 = wb.create_sheet("宿舍")
    head2 = ["楼栋", "房号", "性别", "床位数", "已住", "备注"]
    rooms = [("东1栋", "101", "男", 4, 0, ""), ("东1栋", "102", "男", 4, 0, ""),
             ("东1栋", "103", "男", 4, 1, "住着一位老生"), ("东1栋", "104", "男", 4, 2, "两位老生"),
             ("西2栋", "201", "女", 4, 0, ""), ("西2栋", "202", "女", 4, 1, ""),
             ("西2栋", "203", "女", 2, 0, "双人间")]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
    for i, r in enumerate(rooms, 2):
        for j, v in enumerate(r, 1):
            ws2.cell(i, j, v)
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "宿舍名单.xlsx")
    if out.suffix.lower() != ".xlsx":
        out = out.with_suffix(".xlsx")
    wb.save(str(out))
    print(f"造好了：{out.name}（「名单」24 人：男 14、女 10；「宿舍」7 间，男生空床 13 张、女生空床 9 张）")
    print("故意留的情况：张浩—李明、孙涛—周杰两对指定同住；黄鹏、林峰、何斌三人同住；"
          "罗兰指定同住填了男生（会报冲突）；女生 10 人只有 9 张空床（1 人分不到）；男生 14 人 13 张床（1 人分不到）。")
    print("接着跑：assign 宿舍名单.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读名单和宿舍表、能写分配表 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx  # noqa: F401
        print("python-docx：能写入住通知 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传名单，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="da.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("assign", help="分配床位，出分配表 Excel 和入住通知 Word")
    c.add_argument("file", help="名单（同一个 Excel 里再放一张宿舍表）")
    c.add_argument("--rooms", help="宿舍表在单独的文件里时指定它")
    c.add_argument("--sheet", help="名单在哪张表")
    c.add_argument("--title", help="通知标题（默认「宿舍入住通知」）")
    c.add_argument("--checkin", help="入住日期，写进通知，如 2026-09-01")
    c.add_argument("--contact", help="有问题联系谁，写进通知")
    c.add_argument("--org", help="落款单位")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="自检：内置算例断言硬约束都满足；给了文件再查名单和宿舍表")
    c.add_argument("file", nargs="?", help="要检查的名单（不给就只跑算例）")
    c.add_argument("--rooms")
    c.add_argument("--sheet")
    c = s.add_parser("sample", help="造一份 24 人、7 间宿舍的示例表（故意留同住冲突和床位不够）")
    c.add_argument("--out", help="存成哪个文件")
    return hk.run(p, {"assign": cmd_assign, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
