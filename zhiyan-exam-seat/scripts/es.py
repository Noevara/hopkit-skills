"""考场编排：读考生名单（学号、姓名、班级、科目/类别可选）和考场表（考场号、地点、容量、行数、列数），
按班级打散分考场（同考场同班尽量少），考场内座位蛇形排，尽力让同班不前后左右相邻；出考场安排 Excel
（按考场、按班级两种视图和座位图）、准考证 PDF（每页 4 张）、门贴 PDF（每考场一页带座位图）和监考签到表 Excel。
全部在本机做，不联网、不调模型。"""
from __future__ import annotations

import argparse
import math
import os
import random
import re
import sys
from pathlib import Path

import hk_route as hk

WIN = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts") + os.sep
LOCAL = os.path.join(os.environ.get("LOCALAPPDATA", ""), "Microsoft", "Windows", "Fonts") + os.sep
FONTS = {
    "bold": [("/System/Library/Fonts/Hiragino Sans GB.ttc", 2), ("/System/Library/Fonts/STHeiti Medium.ttc", 0),
             ("/System/Library/Fonts/PingFang.ttc", 0), ("/Library/Fonts/Arial Unicode.ttf", 0),
             (WIN + "msyhbd.ttc", 0), (WIN + "msyhbd.ttf", 0), (WIN + "simhei.ttf", 0),
             ("/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc", 2), ("/usr/share/fonts/noto-cjk/NotoSansCJK-Bold.ttc", 2),
             ("/usr/share/fonts/google-noto-cjk/NotoSansCJK-Bold.ttc", 2),
             ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", 2),
             ("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc", 0), ("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", 0),
             ("/usr/share/fonts/wqy-zenhei/wqy-zenhei.ttc", 0)],
    "regular": [("/System/Library/Fonts/Hiragino Sans GB.ttc", 0), ("/System/Library/Fonts/STHeiti Light.ttc", 0),
                ("/System/Library/Fonts/PingFang.ttc", 0), ("/Library/Fonts/Arial Unicode.ttf", 0),
                (WIN + "msyh.ttc", 0), (WIN + "msyh.ttf", 0), (WIN + "simhei.ttf", 0), (WIN + "simsun.ttc", 0),
                (LOCAL + "msyh.ttc", 0),
                ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", 2),
                ("/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc", 2),
                ("/usr/share/fonts/google-noto-cjk/NotoSansCJK-Regular.ttc", 2),
                ("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", 0), ("/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc", 0),
                ("/usr/share/fonts/wqy-microhei/wqy-microhei.ttc", 0)],
}
CUSTOM = {}
_cache = {}

S_ALIAS = {
    "id": ("学号", "考号", "学籍号", "学生编号", "编号", "学生号", "考生号"),
    "name": ("姓名", "学生姓名", "考生姓名", "名字"),
    "cls": ("班级", "班别", "行政班", "所在班级", "班"),
    "cat": ("科目", "类别", "考试科目", "选科", "科类", "组合", "考试类别", "选考组合"),
}
R_ALIAS = {
    "room": ("考场号", "考场", "考场编号", "试室", "试室号", "考场名称"),
    "place": ("地点", "考场地点", "教室", "位置", "所在教室", "考场位置"),
    "cap": ("容量", "人数", "座位数", "可容纳", "考场容量", "座位"),
    "rows": ("行数", "行", "排数", "排"),
    "cols": ("列数", "列"),
}
S_ORDER = ["id", "name", "cls", "cat"]
R_ORDER = ["room", "place", "cap", "rows", "cols"]
S_CN = {"id": "学号", "name": "姓名", "cls": "班级", "cat": "科目/类别"}
R_CN = {"room": "考场号", "place": "地点", "cap": "容量", "rows": "行数", "cols": "列数"}


# ---------- 字体 ----------

def set_font(path):
    if not path:
        return
    f = Path(path).expanduser()
    if not f.is_file():
        raise hk.UserError(f"字体文件不存在：{f}")
    for k in FONTS:
        CUSTOM[k] = (str(f), 0)


def font_path(kind="regular"):
    if CUSTOM.get(kind):
        return CUSTOM[kind]
    for p, i in FONTS[kind] + FONTS["regular"] + FONTS["bold"]:
        if os.path.exists(p):
            return p, i
    return None


def F(px, bold=False):
    from PIL import ImageFont
    kind = "bold" if bold else "regular"
    key = (kind, int(px))
    if key not in _cache:
        fp = font_path(kind)
        if not fp:
            raise hk.UserError("电脑上没找到中文字体，准考证和门贴画不出中文。用 --font 指定一个 .ttf / .ttc / .otf 中文字体文件"
                               "（Windows 一般在 C:\\Windows\\Fonts，比如 msyh.ttc；Linux 可装 fonts-noto-cjk）")
        try:
            _cache[key] = ImageFont.truetype(fp[0], key[1], index=fp[1])
        except OSError:
            _cache[key] = ImageFont.truetype(fp[0], key[1])
    return _cache[key]


# ---------- 读表 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s\u00a0]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "").replace("*", "")


def detect(headers, alias, order):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in order:
        for i, h in enumerate(hs):
            if i not in used and h and h in alias[role]:
                found[role] = i
                used.add(i)
                break
    cand = []
    for ri, role in enumerate(order):
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i in used or not h or "序号" in h or "备注" in h:
                continue
            hit = [a for a in alias[role] if len(a) >= 2 and a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role not in found and i not in used:
            found[role] = i
            used.add(i)
    return found


def read_rows(f, sheet=None):
    suf = f.suffix.lower()
    if suf == ".csv":
        text = hk.read_text(f)
        import csv
        delim = "\t" if text[:4000].count("\t") > text[:4000].count(",") else ","
        return [list(r) for r in csv.reader(text.splitlines(), delimiter=delim)], "CSV"
    if suf == ".xls":
        raise hk.UserError(f"{f.name} 是老的 .xls：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        import openpyxl
    except ImportError:
        raise hk.UserError("没装 openpyxl，读不了 Excel：运行 pip install -r requirements.txt")
    try:
        wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"{f.name} 打不开（{type(e).__name__}）：确认没加密、不是改了后缀的文件")
    return wb, None


def pick_table(f, alias, order, need, sheet=None):
    """返回 (表名, 表头行号, 列映射, 数据行)"""
    data, tag = read_rows(f, sheet)
    sheets = [(tag, data)] if tag else []
    if not tag:
        wb = data
        names = wb.sheetnames
        if sheet:
            if sheet not in names:
                raise hk.UserError(f"{f.name} 里没有叫「{sheet}」的表；有：{'、'.join(names)}")
            names = [sheet]
        sheets = [(n, [list(r) for r in wb[n].iter_rows(values_only=True)]) for n in names]
    best = None
    for name, rows in sheets:
        for i, r in enumerate(rows[:15]):
            cols = detect(r, alias, order)
            score = len(cols) + sum(3 for k in need if k in cols)
            if best is None or score > best[0]:
                best = (score, name, i, cols, rows)
    if not best or not all(k in best[3] for k in need):
        return None
    _, name, i, cols, rows = best
    return name, i, cols, rows


def cell(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).replace("\u3000", " ").strip()


def num(v):
    s = cell(v)
    m = re.search(r"\d+(?:\.\d+)?", s)
    return int(float(m.group())) if m else None


def load_students(path, sheet=None):
    f = hk.need_file(path, ".xlsx", ".xlsm", ".csv", ".xls")
    t = pick_table(f, S_ALIAS, S_ORDER, ["name"], sheet)
    if not t:
        raise hk.UserError(f"{f.name} 里没认出「姓名」列：表头写上 学号、姓名、班级，放在前几行，别合并单元格")
    name, hrow, cols, rows = t
    out = []
    for k, r in enumerate(rows[hrow + 1:], hrow + 2):
        g = {role: cell(r[i]) if i < len(r) else "" for role, i in cols.items()}
        if not any(g.values()):
            continue
        if any(x in g.get("name", "") + g.get("id", "") for x in ("合计", "总计", "小计")):
            continue
        out.append({"row": k, "id": g.get("id", ""), "name": g.get("name", ""), "cls": g.get("cls", ""),
                    "cat": g.get("cat", "")})
    if not out:
        raise hk.UserError(f"{f.name} 表头认出来了，但一个考生也没读到")
    return f, name, cols, out


def load_rooms(path, sheet=None):
    f = hk.need_file(path, ".xlsx", ".xlsm", ".csv", ".xls")
    t = pick_table(f, R_ALIAS, R_ORDER, ["room", "cap"], sheet)
    if not t:
        raise hk.UserError(f"{f.name} 里没认出「考场号」和「容量」列：表头写上 考场号、地点、容量、行数、列数")
    name, hrow, cols, rows = t
    out = []
    for k, r in enumerate(rows[hrow + 1:], hrow + 2):
        g = {role: (r[i] if i < len(r) else None) for role, i in cols.items()}
        room = cell(g.get("room"))
        if not room or any(x in room for x in ("合计", "总计")):
            continue
        out.append({"row": k, "room": room, "place": cell(g.get("place")), "cap": num(g.get("cap")),
                    "rows": num(g.get("rows")), "cols": num(g.get("cols"))})
    if not out:
        raise hk.UserError(f"{f.name} 表头认出来了，但一个考场也没读到")
    return f, name, cols, out


def nat_key(s):
    return [int(x) if x.isdigit() else x for x in re.split(r"(\d+)", str(s))]


# ---------- 检查 ----------

def grid_of(rm):
    """返回 (行, 列, 备注)"""
    cap, r, c = rm["cap"] or 0, rm["rows"], rm["cols"]
    if r and c:
        return r, c, ""
    if r and not c:
        return r, math.ceil(cap / r), f"没填列数，按容量算成 {math.ceil(cap / r)} 列"
    if c and not r:
        return math.ceil(cap / c), c, f"没填行数，按容量算成 {math.ceil(cap / c)} 行"
    c = 6 if cap >= 30 else max(1, math.ceil(math.sqrt(cap)))
    return math.ceil(cap / c), c, f"没填行列数，按 {math.ceil(cap / c)} 行 × {c} 列排"


def validate(studs, rooms, has_cat):
    iss = []

    def add(lv, where, what, fix):
        iss.append((lv, where, what, fix))

    seen = {}
    for s in studs:
        if not s["name"]:
            add("✘", f"名单第 {s['row']} 行", f"姓名是空的（学号 {s['id'] or '也空'}）", "补上姓名，或者删掉这一行")
        if not s["id"]:
            add("⚠", f"名单第 {s['row']} 行", f"{s['name'] or '这个人'}没有学号", "补上学号；没有学号准考证上只能空着，重名的人分不清")
        else:
            seen.setdefault(s["id"], []).append(s)
        if not s["cls"]:
            add("⚠", f"名单第 {s['row']} 行", f"{s['name'] or s['id']} 没填班级", "补上班级；没有班级就没法按班打散，会被当成一个「未填班级」班")
        if has_cat and not s["cat"]:
            add("⚠", f"名单第 {s['row']} 行", f"{s['name'] or s['id']} 没填科目/类别", "补上；没填的单独算一类「未填」")
    for k, v in seen.items():
        if len(v) > 1:
            add("✘", "名单第 " + "、".join(str(x["row"]) for x in v) + " 行",
                f"学号 {k} 重复：{'、'.join(x['name'] or '（无名）' for x in v)}", "一人一个学号；真是两个人就改掉其中一个")
    rseen = {}
    for rm in rooms:
        rseen.setdefault(rm["room"], []).append(rm)
        where = f"考场表第 {rm['row']} 行（{rm['room']}）"
        if not rm["cap"]:
            add("✘", where, "容量是空的或不是数字", "填上能坐几个人")
            continue
        r, c, note = grid_of(rm)
        if note:
            add("⚠", where, note, "填上实际的行数、列数，门贴座位图才和教室对得上")
        elif r * c < rm["cap"]:
            add("✘", where, f"容量 {rm['cap']} 人，但 {r} 行 × {c} 列只有 {r * c} 个座位", f"容量改成 {r * c}，或者把行列数改对")
        elif r * c > rm["cap"]:
            add("⚠", where, f"{r} 行 × {c} 列共 {r * c} 个座位，容量只填了 {rm['cap']}",
                f"只坐 {rm['cap']} 人，空出 {r * c - rm['cap']} 个座位用来隔开同班；要坐满就把容量改成 {r * c}")
        if not rm["place"]:
            add("⚠", where, "没填地点", "补上教学楼和教室号，门贴和准考证上要用")
    for k, v in rseen.items():
        if len(v) > 1:
            add("✘", "考场表第 " + "、".join(str(x["row"]) for x in v) + " 行", f"考场号 {k} 重复", "一个考场一行，考场号别重复")
    total = sum(min(rm["cap"] or 0, math.prod(grid_of(rm)[:2]) if rm["cap"] else 0) for rm in rooms)
    if total < len(studs):
        add("✘", "整体", f"考场总容量 {total} 人，考生 {len(studs)} 人，差 {len(studs) - total} 个座位",
            f"再加考场，或者把容量调大（至少再要 {len(studs) - total} 个座位）")
    elif has_cat:
        try:
            plan_rooms(studs, rooms)
        except hk.UserError as e:
            add("✘", "整体", str(e), "加考场，或者允许不同类别同考场：加 --mix")
    return iss


# ---------- 编排 ----------

def plan_rooms(studs, rooms, mix=False):
    """按类别给考场：返回 [(类别, [考场…])]；不同类别不混考场（--mix 可以混）"""
    rs = [r for r in sorted(rooms, key=lambda x: nat_key(x["room"])) if r["cap"]]
    cats = {}
    for s in studs:
        cats.setdefault(s["cat"] if not mix else "", []).append(s)
    plan, i = [], 0
    for cat, ss in cats.items():
        got, cap = [], 0
        while cap < len(ss) and i < len(rs):
            got.append(rs[i])
            cap += eff_cap(rs[i])
            i += 1
        if cap < len(ss):
            left = sum(len(v) for c, v in cats.items()) - sum(len(p[1]) for p in plan)
            raise hk.UserError(f"考场不够：「{cat or '全部'}」{len(ss)} 人只分到 {cap} 个座位（不同类别不混考场，"
                               f"还有 {left} 人要排）")
        plan.append((cat, got, ss))
    return plan


def eff_cap(rm):
    r, c, _ = grid_of(rm)
    return min(rm["cap"], r * c)


def quotas(n, rms):
    caps = [eff_cap(r) for r in rms]
    tot = sum(caps)
    q = [min(c, n * c // tot) for c in caps]
    rest = n - sum(q)
    order = sorted(range(len(rms)), key=lambda i: (-(n * caps[i] / tot - q[i]), i))
    while rest > 0:
        for i in order:
            if rest and q[i] < caps[i]:
                q[i] += 1
                rest -= 1
    return q


def deal(ss, rms, rng):
    """按班打散：大班先分，每人进「这个班还差最多」的考场"""
    q = quotas(len(ss), rms)
    left = list(q)
    by = {}
    for s in ss:
        by.setdefault(s["cls"] or "未填班级", []).append(s)
    for v in by.values():
        rng.shuffle(v)
    out = [[] for _ in rms]
    for cls, v in sorted(by.items(), key=lambda kv: (-len(kv[1]), nat_key(kv[0]))):
        n = len(v)
        got = [0] * len(rms)
        for s in v:
            cand = [i for i in range(len(rms)) if left[i] > 0]
            i = max(cand, key=lambda i: (n * q[i] / len(ss) - got[i], left[i], -i))
            out[i].append(s)
            got[i] += 1
            left[i] -= 1
    return out


def snake(rows, cols):
    """座位号顺序：第 1 列从前往后，第 2 列从后往前……返回 [(行, 列)]"""
    seq = []
    for c in range(cols):
        rr = range(rows) if c % 2 == 0 else range(rows - 1, -1, -1)
        seq += [(r, c) for r in rr]
    return seq


def nbrs(r, c, rows, cols):
    for dr, dc in ((-1, 0), (1, 0), (0, -1), (0, 1)):
        if 0 <= r + dr < rows and 0 <= c + dc < cols:
            yield r + dr, c + dc


def conflicts(grid, rows, cols):
    bad = []
    for r in range(rows):
        for c in range(cols):
            a = grid[r][c]
            if a is None:
                continue
            for rr, cc in ((r + 1, c), (r, c + 1)):
                if rr < rows and cc < cols and grid[rr][cc] is not None and grid[rr][cc]["cls"] == a["cls"]:
                    bad.append(((r, c), (rr, cc)))
    return bad


def seat_room(ss, rows, cols, cap, rng):
    seq = snake(rows, cols)
    usable = seq                      # 容量小于座位数时，空出来的座位正好用来隔开同班
    by = {}
    for s in ss:
        by.setdefault(s["cls"] or "未填班级", []).append(s)
    blanks = len(usable) - len(ss)
    grid = [[None] * cols for _ in range(rows)]
    used = set()
    for (r, c) in usable:
        near = {grid[a][b]["cls"] for a, b in nbrs(r, c, rows, cols) if grid[a][b] is not None}
        cand = [k for k, v in by.items() if v and k not in near]
        left_cells = len(usable) - len(used)
        if cand:
            k = max(cand, key=lambda k: (len(by[k]), nat_key(k)))
            # 剩下的格子正好够隔开时，留空位比硬塞更划算
            if blanks > 0 and len(by[k]) * 2 > left_cells + 1 and len(cand) == 1 and any(near):
                k = None
        else:
            k = None if blanks > 0 else max((k for k, v in by.items() if v), key=lambda k: len(by[k]))
        if k is None:
            if blanks <= 0:
                continue
            blanks -= 1
        else:
            grid[r][c] = by[k].pop()
        used.add((r, c))
    # 局部交换：每轮找能减少冲突的两两交换
    cells = list(usable)

    def local(r, c):
        a = grid[r][c]
        if a is None:
            return 0
        return sum(1 for x, y in nbrs(r, c, rows, cols) if grid[x][y] is not None and grid[x][y]["cls"] == a["cls"])

    for _ in range(30):
        bad = conflicts(grid, rows, cols)
        if not bad:
            break
        improved = False
        hot = list(dict.fromkeys(p for pair in bad for p in pair))
        rng.shuffle(hot)
        for (r, c) in hot:
            if local(r, c) == 0:
                continue
            for (x, y) in cells:
                if (x, y) == (r, c):
                    continue
                a, b = grid[r][c], grid[x][y]
                if b is not None and a["cls"] == b["cls"]:
                    continue
                before = local(r, c) + local(x, y)
                grid[r][c], grid[x][y] = b, a
                after = local(r, c) + local(x, y)
                if after < before:
                    improved = True
                    break
                grid[r][c], grid[x][y] = a, b
        if not improved:
            break
    # 座位号：蛇形顺序里有人的格子依次编号
    seats, no = [], 0
    for (r, c) in seq:
        if grid[r][c] is not None:
            no += 1
            seats.append((no, r, c, grid[r][c]))
    return grid, seats, conflicts(grid, rows, cols)


def room_digits(name, idx):
    m = re.findall(r"\d+", name)
    return int(m[-1]) if m else idx


def arrange(studs, rooms, seed, prefix, mix):
    rng = random.Random(seed)
    plan = plan_rooms(studs, rooms, mix)
    res = []
    for cat, rms, ss in plan:
        groups = deal(ss, rms, rng)
        for rm, g in zip(rms, groups):
            rows, cols, note = grid_of(rm)
            grid, seats, bad = seat_room(g, rows, cols, eff_cap(rm), rng)
            idx = room_digits(rm["room"], len(res) + 1)
            for no, r, c, s in seats:
                s.update(room=rm["room"], place=rm["place"], seat=no, r=r + 1, c=c + 1,
                         ticket=f"{prefix}{idx:02d}{no:02d}")
            res.append({"rm": rm, "cat": cat, "rows": rows, "cols": cols, "grid": grid, "seats": seats,
                        "bad": bad, "note": note})
    unused = [rm for rm in sorted(rooms, key=lambda x: nat_key(x["room"]))
              if rm["cap"] and all(rm is not x["rm"] for x in res)]
    return res, unused


def bound(room):
    """同班人数超过一半格子时，相邻在所难免"""
    cnt = {}
    for _, _, _, s in room["seats"]:
        cnt[s["cls"]] = cnt.get(s["cls"], 0) + 1
    cells = room["rows"] * room["cols"]
    return cnt, [k for k, v in cnt.items() if v > math.ceil(cells / 2)]


# ---------- Excel ----------

def xl_style():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="999999")
    return {"head": Font(bold=True), "fill": PatternFill("solid", fgColor="DDEBF7"),
            "box": Border(left=thin, right=thin, top=thin, bottom=thin),
            "mid": Alignment(horizontal="center", vertical="center", wrap_text=True),
            "title": Font(bold=True, size=14), "red": PatternFill("solid", fgColor="F8CBAD")}


def put_table(ws, r0, head, rows, st, widths=None):
    for j, h in enumerate(head, 1):
        c = ws.cell(r0, j, h)
        c.font, c.fill, c.border, c.alignment = st["head"], st["fill"], st["box"], st["mid"]
    for i, row in enumerate(rows, r0 + 1):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            c.border = st["box"]
    if widths:
        from openpyxl.utils import get_column_letter
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w


def arrange_xlsx(out, res, unused, studs, has_cat, title):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    st = xl_style()
    wb = Workbook()
    ws = wb.active
    ws.title = "考场汇总"
    ws["A1"] = f"{title} 考场安排"
    ws["A1"].font = st["title"]
    ws["A2"] = f"考生 {len(studs)} 人，用了 {len(res)} 个考场；同班前后左右相邻 {sum(len(x['bad']) for x in res)} 处"
    rows = []
    for x in res:
        cnt, _ = bound(x)
        top = sorted(cnt.items(), key=lambda kv: -kv[1])
        rows.append([x["rm"]["room"], x["rm"]["place"]] + ([x["cat"]] if has_cat else []) +
                    [x["rm"]["cap"], f"{x['rows']}×{x['cols']}", len(x["seats"]),
                     f"{x['seats'][0][3]['ticket']}–{x['seats'][-1][3]['ticket']}" if x["seats"] else "",
                     len(cnt), f"{top[0][0]} {top[0][1]} 人" if top else "", len(x["bad"]),
                     "、".join(f"{k} {v}" for k, v in sorted(cnt.items(), key=lambda kv: nat_key(kv[0])))])
    for rm in unused:
        rows.append([rm["room"], rm["place"]] + ([""] if has_cat else []) + [rm["cap"], "", 0, "", 0, "", 0, "（没用上）"])
    head = ["考场", "地点"] + (["类别"] if has_cat else []) + ["容量", "行×列", "人数", "准考证号", "班级数",
                                                         "同班最多", "同班相邻", "各班人数"]
    put_table(ws, 4, head, rows, st, [10, 18] + ([10] if has_cat else []) + [7, 8, 7, 22, 8, 14, 9, 60])

    ws = wb.create_sheet("按考场")
    head = ["考场", "地点"] + (["类别"] if has_cat else []) + ["座位号", "第几排", "第几列", "准考证号", "学号", "姓名", "班级"]
    rows = [[x["rm"]["room"], x["rm"]["place"]] + ([x["cat"]] if has_cat else []) +
            [no, r + 1, c + 1, s["ticket"], s["id"], s["name"], s["cls"]]
            for x in res for no, r, c, s in x["seats"]]
    put_table(ws, 1, head, rows, st, [10, 18] + ([10] if has_cat else []) + [7, 7, 7, 14, 14, 10, 10])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(head))}{len(rows) + 1}"

    ws = wb.create_sheet("按班级")
    head = ["班级", "学号", "姓名"] + (["类别"] if has_cat else []) + ["考场", "地点", "座位号", "准考证号"]
    allst = sorted((s for x in res for _, _, _, s in x["seats"]), key=lambda s: (nat_key(s["cls"]), nat_key(s["id"]), s["name"]))
    rows = [[s["cls"], s["id"], s["name"]] + ([s["cat"]] if has_cat else []) + [s["room"], s["place"], s["seat"], s["ticket"]]
            for s in allst]
    put_table(ws, 1, head, rows, st, [10, 14, 10] + ([10] if has_cat else []) + [10, 18, 7, 14])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(head))}{len(rows) + 1}"

    ws = wb.create_sheet("座位图")
    r0 = 1
    for x in res:
        ws.cell(r0, 1, f"{x['rm']['room']}　{x['rm']['place']}　{len(x['seats'])} 人（讲台在上方，座位号按列 S 形）").font = st["head"]
        r0 += 1
        ws.cell(r0, 1, "讲台").alignment = st["mid"]
        r0 += 1
        bad = {p for pair in x["bad"] for p in pair}
        seatno = {(r, c): no for no, r, c, _ in x["seats"]}
        for r in range(x["rows"]):
            for c in range(x["cols"]):
                s = x["grid"][r][c]
                cl = ws.cell(r0 + r, c + 1, f"{seatno[(r, c)]}号\n{s['name']}\n{s['cls']}" if s else "（空）")
                cl.border, cl.alignment = st["box"], st["mid"]
                if (r, c) in bad:
                    cl.fill = st["red"]
            ws.row_dimensions[r0 + r].height = 48
        r0 += x["rows"] + 2
    for j in range(1, 1 + max((x["cols"] for x in res), default=1)):
        ws.column_dimensions[get_column_letter(j)].width = 12

    ws = wb.create_sheet("相邻说明")
    rows = []
    for x in res:
        _, over = bound(x)
        for (a, b) in x["bad"]:
            s1, s2 = x["grid"][a[0]][a[1]], x["grid"][b[0]][b[1]]
            rows.append([x["rm"]["room"], s1["cls"], f"{s1['seat']}号 {s1['name']}", f"{s2['seat']}号 {s2['name']}",
                         "前后" if a[1] == b[1] else "左右",
                         "这个班人数超过座位一半，排不开" if s1["cls"] in over else "人太满、空座不够，尽力后仍相邻"])
    if not rows:
        ws["A1"] = "所有考场都做到了同班不前后左右相邻。"
    else:
        put_table(ws, 1, ["考场", "班级", "考生 1", "考生 2", "方向", "原因"], rows, st, [10, 10, 16, 16, 7, 36])
    wb.save(out)


def sign_xlsx(out, res, title, when):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment
    st = xl_style()
    wb = Workbook()
    wb.remove(wb.active)
    for x in res:
        name = re.sub(r"[\[\]:*?/\\]", "", x["rm"]["room"])[:28] or "考场"
        ws = wb.create_sheet(name)
        ws.merge_cells("A1:H1")
        ws["A1"] = f"{title} 监考签到表"
        ws["A1"].font, ws["A1"].alignment = st["title"], Alignment(horizontal="center")
        ws.merge_cells("A2:H2")
        ws["A2"] = (f"考场：{x['rm']['room']}　地点：{x['rm']['place'] or '　　'}　"
                    + (f"类别：{x['cat']}　" if x["cat"] else "") + f"考试时间：{when or '＿＿＿＿＿＿＿＿'}")
        rows = [[no, s["ticket"], s["id"], s["name"], s["cls"], "", "", ""] for no, _, _, s in x["seats"]]
        put_table(ws, 4, ["座位号", "准考证号", "学号", "姓名", "班级", "考生签到", "缺考 / 违纪", "备注"], rows, st,
                  [7, 13, 13, 10, 10, 14, 12, 12])
        for i in range(5, 5 + len(rows)):
            ws.row_dimensions[i].height = 22
        e = 6 + len(rows)
        ws.cell(e, 1, f"应考 {len(rows)} 人　实考 ＿＿ 人　缺考 ＿＿ 人（缺考座位号：＿＿＿＿＿＿＿＿）")
        ws.cell(e + 2, 1, "监考员签字：＿＿＿＿＿＿＿＿　＿＿＿＿＿＿＿＿　　交卷时间：＿＿＿＿＿＿")
        ws.print_title_rows = "4:4"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    wb.save(out)


# ---------- PDF（Pillow 画） ----------

A4 = (1240, 1754)   # 150 dpi
DPI = 150


def text_w(d, s, f):
    return d.textlength(s, font=f)


def fit(d, s, size, maxw, bold=False, min_size=14):
    while size > min_size and text_w(d, s, F(size, bold)) > maxw:
        size -= 1
    return F(size, bold)


def ticket(d, x0, y0, w, h, s, title, when, has_cat, notes):
    from PIL import ImageDraw  # noqa: F401
    d.rectangle([x0, y0, x0 + w, y0 + h], outline=(40, 40, 40), width=3)
    d.rectangle([x0 + 8, y0 + 8, x0 + w - 8, y0 + h - 8], outline=(150, 150, 150), width=1)
    f = fit(d, title, 34, w - 60, True)
    d.text((x0 + w / 2, y0 + 50), title, font=f, fill=(20, 20, 20), anchor="mm")
    d.text((x0 + w / 2, y0 + 92), "准 考 证", font=F(30, True), fill=(160, 30, 30), anchor="mm")
    d.line([x0 + 30, y0 + 120, x0 + w - 30, y0 + 120], fill=(180, 180, 180), width=1)
    pw, ph = 150, 190
    px, py = x0 + w - pw - 34, y0 + 140
    d.rectangle([px, py, px + pw, py + ph], outline=(160, 160, 160), width=1)
    d.text((px + pw / 2, py + ph / 2), "照片", font=F(22), fill=(170, 170, 170), anchor="mm")
    items = [("姓　　名", s["name"]), ("学　　号", s["id"]), ("班　　级", s["cls"])]
    if has_cat:
        items.append(("类　　别", s["cat"]))
    items += [("准考证号", s["ticket"]), ("考　　场", s["room"]), ("地　　点", s["place"])]
    y = y0 + 142
    lw = w - pw - 100
    step = 36 if has_cat else 40
    for k, v in items:
        d.text((x0 + 36, y), k + "：", font=F(22), fill=(90, 90, 90))
        big = k.startswith("姓") or k.startswith("准")
        f = fit(d, v or "", 28 if big else 24, lw - 130, big)
        d.text((x0 + 36 + 130, y - (3 if big else 0)), v or "", font=f, fill=(10, 10, 10))
        y += step
    # 座位号单独大字
    sy = py + ph + 18
    d.text((px + pw / 2, sy), "座位号", font=F(20), fill=(90, 90, 90), anchor="mt")
    d.text((px + pw / 2, sy + 28), f"{s['seat']:02d}", font=F(64, True), fill=(160, 30, 30), anchor="mt")
    y = max(y, sy + 100) + 6
    if when:
        f = fit(d, "考试时间：" + when, 22, w - 72)
        d.text((x0 + 36, y), "考试时间：" + when, font=f, fill=(30, 30, 30))
        y += 34
    d.line([x0 + 30, y, x0 + w - 30, y], fill=(200, 200, 200), width=1)
    y += 10
    for line in notes:
        if y > y0 + h - 34:
            break
        f = fit(d, line, 18, w - 72, min_size=12)
        d.text((x0 + 36, y), line, font=f, fill=(80, 80, 80))
        y += 26


NOTES = ["1. 凭准考证和学生证入场，按座位号就座，准考证放在桌面左上角。",
         "2. 开考 15 分钟后不得入场，考试结束前 30 分钟内不得交卷离场。",
         "3. 手机等电子设备关机后交到讲台，不得带入座位。",
         "4. 本证须妥善保管，遗失请找班主任补办。"]


def tickets_pdf(out, res, title, when, has_cat):
    from PIL import Image, ImageDraw
    allst = [s for x in res for _, _, _, s in x["seats"]]
    pages = []
    m, gap = 50, 30
    w = (A4[0] - 2 * m - gap) // 2
    h = (A4[1] - 2 * m - gap) // 2
    for i in range(0, len(allst), 4):
        pg = Image.new("RGB", A4, "white")
        d = ImageDraw.Draw(pg)
        for j, s in enumerate(allst[i:i + 4]):
            x0 = m + (j % 2) * (w + gap)
            y0 = m + (j // 2) * (h + gap)
            ticket(d, x0, y0, w, h, s, title, when, has_cat, NOTES)
        # 裁切线
        cx, cy = A4[0] // 2, A4[1] // 2
        for k in range(0, A4[1], 24):
            d.line([cx, k, cx, k + 10], fill=(200, 200, 200))
        for k in range(0, A4[0], 24):
            d.line([k, cy, k + 10, cy], fill=(200, 200, 200))
        d.text((A4[0] // 2, A4[1] - 22), f"第 {i // 4 + 1} 页 · 沿虚线裁开", font=F(16), fill=(150, 150, 150), anchor="mm")
        pages.append(pg)
    pages[0].save(out, "PDF", resolution=DPI, save_all=True, append_images=pages[1:])
    return len(pages)


def door_pdf(out, res, title, when):
    from PIL import Image, ImageDraw
    pages = []
    for x in res:
        pg = Image.new("RGB", A4, "white")
        d = ImageDraw.Draw(pg)
        W = A4[0]
        d.text((W / 2, 90), title, font=fit(d, title, 44, W - 160, True), fill=(30, 30, 30), anchor="mm")
        d.text((W / 2, 190), x["rm"]["room"] if "考场" in x["rm"]["room"] else f"第 {x['rm']['room']} 考场",
               font=fit(d, x["rm"]["room"], 110, W - 160, True), fill=(160, 30, 30), anchor="mm")
        info = "　".join(t for t in [x["rm"]["place"], x["cat"], f"{len(x['seats'])} 人"] if t)
        d.text((W / 2, 290), info, font=fit(d, info, 34, W - 160), fill=(30, 30, 30), anchor="mm")
        if x["seats"]:
            ids = sorted((s["ticket"] for _, _, _, s in x["seats"]))
            t2 = f"准考证号 {ids[0]} – {ids[-1]}" + (f"　{when}" if when else "")
            d.text((W / 2, 340), t2, font=fit(d, t2, 26, W - 160), fill=(80, 80, 80), anchor="mm")
        # 座位图
        top, left, right, bottom = 420, 70, W - 70, A4[1] - 90
        d.rectangle([W / 2 - 160, top, W / 2 + 160, top + 50], outline=(60, 60, 60), width=2)
        d.text((W / 2, top + 25), "讲　台", font=F(26, True), fill=(60, 60, 60), anchor="mm")
        gy = top + 80
        rows, cols = x["rows"], x["cols"]
        cw = (right - left) / cols
        ch = min(120, (bottom - gy) / rows)
        seatno = {(r, c): (no, s) for no, r, c, s in x["seats"]}
        for r in range(rows):
            for c in range(cols):
                x0, y0 = left + c * cw + 5, gy + r * ch + 5
                x1, y1 = x0 + cw - 10, y0 + ch - 10
                if (r, c) not in seatno:
                    d.rectangle([x0, y0, x1, y1], outline=(210, 210, 210), width=1)
                    d.text(((x0 + x1) / 2, (y0 + y1) / 2), "空", font=F(18), fill=(190, 190, 190), anchor="mm")
                    continue
                no, s = seatno[(r, c)]
                d.rectangle([x0, y0, x1, y1], outline=(60, 60, 60), width=2)
                d.text((x0 + 8, y0 + 6), f"{no}", font=F(int(min(28, ch * 0.28)), True), fill=(160, 30, 30))
                nf = fit(d, s["name"], int(min(28, ch * 0.26)), cw - 24, True, 10)
                d.text(((x0 + x1) / 2, y0 + (y1 - y0) * 0.55), s["name"], font=nf, fill=(10, 10, 10), anchor="mm")
                cf = fit(d, s["cls"], int(min(18, ch * 0.17)), cw - 24, False, 9)
                d.text(((x0 + x1) / 2, y1 - 8), s["cls"], font=cf, fill=(110, 110, 110), anchor="mb")
        d.text((W / 2, A4[1] - 50), "座位号按列 S 形：第 1 列从前往后，第 2 列从后往前……　请对号入座",
               font=F(20), fill=(120, 120, 120), anchor="mm")
        pages.append(pg)
    pages[0].save(out, "PDF", resolution=DPI, save_all=True, append_images=pages[1:])
    return len(pages)


# ---------- 命令 ----------

def load_all(a):
    fs, ssheet, scols, studs = load_students(a.students, a.sheet)
    rf, rsheet, rcols, rooms = load_rooms(a.rooms, a.rooms_sheet)
    has_cat = "cat" in scols and any(s["cat"] for s in studs)
    if has_cat:
        for s in studs:
            s["cat"] = s["cat"] or "未填"
    print(f"名单：{fs.name}（{ssheet}）{len(studs)} 人，认出 " + "、".join(S_CN[k] for k in S_ORDER if k in scols))
    print(f"考场：{rf.name}（{rsheet}）{len(rooms)} 个，认出 " + "、".join(R_CN[k] for k in R_ORDER if k in rcols))
    if "cls" not in scols:
        print("⚠ 没认出「班级」列：没法按班打散，所有人当成一个班。")
    return studs, rooms, has_cat


def print_issues(iss):
    for lv in ("✘", "⚠"):
        xs = [x for x in iss if x[0] == lv]
        if not xs:
            continue
        print(f"\n{'要改的' if lv == '✘' else '提醒'}（{len(xs)} 条）：")
        for _, where, what, fix in xs:
            print(f"  {lv} {where}：{what}\n      → {fix}")


def cmd_check(a):
    studs, rooms, has_cat = load_all(a)
    iss = validate(studs, rooms, has_cat)
    cap = sum(eff_cap(r) for r in rooms if r["cap"])
    ncls = len({s["cls"] for s in studs})
    print(f"\n汇总：考生 {len(studs)} 人、{ncls} 个班" + (f"、{len({s['cat'] for s in studs})} 个类别" if has_cat else "")
          + f"；考场 {len(rooms)} 个，可用座位 {cap} 个")
    if not iss:
        print("没发现问题，可以直接 arrange。")
        return 0
    print_issues(iss)
    nbad = sum(1 for x in iss if x[0] == "✘")
    print(f"\n✘ {nbad} 条，⚠ {len(iss) - nbad} 条。" + ("先改 ✘ 的再 arrange。" if nbad else "只有提醒，可以 arrange。"))
    return 0


def cmd_arrange(a):
    set_font(a.font)
    studs, rooms, has_cat = load_all(a)
    iss = validate(studs, rooms, has_cat and not a.mix)
    fatal = [x for x in iss if x[0] == "✘" and x[1] == "整体"]
    if fatal:
        raise hk.UserError(fatal[0][2] + "。" + fatal[0][3])
    if not a.no_pdf:
        F(20)                           # 先确认有中文字体，别排完了才报错
    if iss:
        nbad = sum(1 for x in iss if x[0] == "✘")
        print(f"名单 / 考场表有 {nbad} 处要改、{len(iss) - nbad} 处提醒（照样排，跑 check 看详情）")
    res, unused = arrange(studs, rooms, a.seed, a.prefix, a.mix)
    nb = sum(len(x["bad"]) for x in res)
    print(f"\n排好了：{len(studs)} 人进 {len(res)} 个考场" + (f"（{len(unused)} 个没用上：{'、'.join(r['room'] for r in unused)}）" if unused else "")
          + f"，随机种子 {a.seed}（同一份名单同一个种子，结果不变）")
    print(f"{'考场':<8}{'人数':>4}  {'班级数':>4}  {'同班最多':<10}  相邻")
    for x in res:
        cnt, _ = bound(x)
        top = max(cnt.items(), key=lambda kv: kv[1]) if cnt else ("", 0)
        print(f"{x['rm']['room']:<8}{len(x['seats']):>4}  {len(cnt):>6}  {top[0]} {top[1]} 人{'':<4}  {len(x['bad'])}"
              + (f"　（{x['note']}）" if x["note"] else ""))
    if nb:
        print(f"\n⚠ 有 {nb} 处同班前后左右相邻，没能完全排开：")
        for x in res:
            _, over = bound(x)
            for (p, q) in x["bad"]:
                s1, s2 = x["grid"][p[0]][p[1]], x["grid"][q[0]][q[1]]
                why = "这个班在这个考场人数超过座位一半" if s1["cls"] in over else "考场坐得太满、空座不够"
                print(f"  {x['rm']['room']} {s1['cls']}：{s1['seat']}号 {s1['name']} 和 {s2['seat']}号 {s2['name']}"
                      f"（{'前后' if p[1] == q[1] else '左右'}，{why}）")
        print("  想排开：换个 --seed 再试，或者加考场 / 把容量留出空座。")
    else:
        print("\n所有考场同班考生都没有前后左右相邻。")
    d = Path(a.out_dir or ".")
    xo = hk.new_path(d / "考场安排.xlsx")
    arrange_xlsx(xo, res, unused, studs, has_cat, a.title)
    so = hk.new_path(d / "监考签到表.xlsx")
    sign_xlsx(so, res, a.title, a.time)
    print(f"\n已存：{xo}（考场汇总、按考场、按班级、座位图、相邻说明）")
    print(f"已存：{so}（每个考场一张表）")
    if not a.no_pdf:
        to = hk.new_path(d / "准考证.pdf")
        n = tickets_pdf(to, res, a.title, a.time, has_cat)
        print(f"已存：{to}（{len(studs)} 张，每页 4 张共 {n} 页，A4 打印后沿虚线裁开）")
        do = hk.new_path(d / "门贴.pdf")
        n = door_pdf(do, res, a.title, a.time)
        print(f"已存：{do}（每考场一页共 {n} 页，带座位图）")
    return 0


CLASSES = ["高一(1)班", "高一(2)班", "高一(3)班", "高一(4)班", "高一(5)班", "高一(6)班"]
SURN = "王李张刘陈杨黄赵吴周徐孙马朱胡郭何林罗高郑梁谢宋唐许韩冯邓曹彭曾萧田董潘袁蔡蒋余于杜叶程魏苏吕丁任沈姚卢姜崔钟谭陆汪范金石廖贾夏韦付方白邹孟熊秦邱江尹薛闫段雷侯龙史陶黎贺顾毛郝龚邵万钱严覃武戴莫孔向汤"
GIVEN = ["子涵", "浩然", "雨桐", "梓萱", "宇轩", "欣怡", "一诺", "思远", "佳琪", "俊杰", "诗涵", "明哲", "若曦", "嘉怡",
         "博文", "可馨", "天佑", "雅静", "晨阳", "梦瑶", "泽宇", "心怡", "子墨", "语嫣", "皓轩", "静怡", "家豪", "思琪",
         "睿", "婷", "鹏", "洁", "磊", "倩", "杰", "颖", "强", "敏", "涛", "琳"]


def cmd_sample(a):
    from openpyxl import Workbook
    rng = random.Random(7)
    d = Path(a.out_dir or ".")
    wb = Workbook()
    ws = wb.active
    ws.title = "考生名单"
    ws.append(["学号", "姓名", "班级", "类别"])
    sizes = [32, 30, 31, 29, 28, 30]
    names, n = set(), 0
    rows = []
    for ci, (cls, k) in enumerate(zip(CLASSES, sizes), 1):
        for j in range(1, k + 1):
            while True:
                nm = rng.choice(SURN) + rng.choice(GIVEN)
                if nm not in names:
                    names.add(nm)
                    break
            cat = "物理类" if (ci <= 3 and j <= k * 0.8) or (ci > 3 and j <= k * 0.35) else "历史类"
            rows.append([f"2026{ci:02d}{j:02d}", nm, cls, cat])
            n += 1
    rows[45][0] = rows[44][0]          # 故意：学号重复
    for r in rows:
        ws.append(r)
    for col, w in zip("ABCD", (12, 10, 12, 10)):
        ws.column_dimensions[col].width = w
    so = hk.new_path(d / "考生名单.xlsx")
    wb.save(so)
    wb = Workbook()
    ws = wb.active
    ws.title = "考场表"
    ws.append(["考场号", "地点", "容量", "行数", "列数"])
    rooms = [("01", "博学楼 201", 30, 5, 6), ("02", "博学楼 202", 30, 5, 6), ("03", "博学楼 203", 30, 5, 6),
             ("04", "博学楼 204", 30, 5, 6), ("05", "博学楼 301", 30, 5, 6), ("06", "博学楼 302", 30, 6, 6),
             ("07", "博学楼 303", 30, 5, 6)]
    for r in rooms:
        ws.append(list(r))
    ro = hk.new_path(d / "考场表.xlsx")
    wb.save(ro)
    cats = {}
    for r in rows:
        cats[r[3]] = cats.get(r[3], 0) + 1
    print(f"已存：{so}（{len(rows)} 人，6 个班，" + "、".join(f"{k} {v} 人" for k, v in cats.items()) + "）")
    print(f"已存：{ro}（7 个考场，每个 30 人）")
    print("\n示例里故意留了 2 处问题，用来试 check：")
    print(f"  1. 学号 {rows[44][0]} 重复（{rows[44][1]}、{rows[45][1]}）")
    print("  2. 06 考场 6 行 × 6 列 36 个座位，容量只填了 30（会空出 6 个座位帮着隔开同班）")
    print("\n接着跑：check 考生名单.xlsx 考场表.xlsx　→　arrange 考生名单.xlsx 考场表.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读名单和考场表、能写考场安排和签到表 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import PIL
        print(f"Pillow {PIL.__version__}：能画准考证和门贴 PDF")
    except ImportError:
        ok = False
        print("Pillow 没装：运行 pip install -r requirements.txt（不装也能出 Excel，arrange 加 --no-pdf）")
    fp = font_path("regular")
    fb = font_path("bold")
    if fp:
        print(f"中文字体：{fp[0]}" + (f"（粗体 {fb[0]}）" if fb and fb[0] != fp[0] else ""))
    else:
        ok = False
        print("中文字体：没找到。准考证和门贴画不出中文；用 arrange --font 字体文件.ttc 指定，"
              "或者装一个中文字体（Linux：fonts-noto-cjk 或 fonts-wqy-microhei）")
    print("这个技能在本机运行：不联网、不用 Key、不上传名单，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺东西，先按上面的说明装。"))
    return 0 if ok else 2


def add_io(c):
    c.add_argument("students", help="考生名单 Excel / CSV（学号、姓名、班级、科目/类别）")
    c.add_argument("rooms", help="考场表 Excel / CSV（考场号、地点、容量、行数、列数）")
    c.add_argument("--sheet", help="名单在 Excel 的哪张表")
    c.add_argument("--rooms-sheet", help="考场表在 Excel 的哪张表")


def main(argv=None):
    p = argparse.ArgumentParser(prog="es.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("arrange", help="分考场、排座位，出考场安排、准考证、门贴、监考签到表")
    add_io(c)
    c.add_argument("--title", default="期末考试", help="考试名称，印在准考证和门贴上（默认「期末考试」）")
    c.add_argument("--time", help="考试时间，比如 \"2027年1月18日 8:30-10:30\"")
    c.add_argument("--prefix", default="", help="准考证号前缀，比如 2701；号码 = 前缀 + 考场两位 + 座位两位")
    c.add_argument("--seed", type=int, default=2026, help="随机种子（默认 2026），同一个种子结果不变")
    c.add_argument("--mix", action="store_true", help="不同科目/类别可以排进同一个考场")
    c.add_argument("--font", help="中文字体文件（.ttf / .ttc / .otf），找不到系统字体时用")
    c.add_argument("--no-pdf", action="store_true", help="只出 Excel，不画准考证和门贴")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="查名单和考场表：学号重复、姓名空、容量不够、行列数对不上")
    add_io(c)
    c = s.add_parser("sample", help="造一份示例考生名单（180 人、6 个班）和考场表（7 个考场）")
    c.add_argument("--out-dir")
    return hk.run(p, {"arrange": cmd_arrange, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
