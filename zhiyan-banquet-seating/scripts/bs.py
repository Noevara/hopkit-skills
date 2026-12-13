"""宴会座次安排：读宾客名单（姓名、单位/关系、身份、是否主桌、指定同桌、指定不同桌、忌口）和
桌数/每桌人数，按单位整组上桌、主桌优先、指定关系成组、冲突关系分开，分配桌号和座位，
标未安排、空座和约束冲突；出座次表 Excel、桌卡 Word 和签到表 Word。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import math
import re
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("座次表只按名单上的单位和「指定同桌/不同桌」排：主桌先排，单位尽量整组，"
            "排不下才拆桌；指定关系能挪就挪，挪不了的会列成冲突，不会悄悄违反。"
            "座位号是桌内序号，圆桌没有固定主位，实际以现场为准。")

ALIASES = {
    "name": ("姓名", "名字", "宾客姓名", "来宾姓名", "宾客", "来宾", "人员", "出席人"),
    "unit": ("单位", "关系", "所属单位", "公司", "部门", "与新人关系", "分组", "桌组", "单位关系"),
    "role": ("身份", "角色", "称谓", "身份关系", "类别", "备注身份"),
    "main": ("主桌", "是否主桌", "主桌人员", "上主桌", "主桌宾客", "主桌安排"),
    "same": ("指定同桌", "同桌", "须同桌", "要同桌", "同坐", "同桌安排", "指定同席"),
    "diff": ("指定不同桌", "不同桌", "须分开", "分开坐", "不同席", "避讳", "回避", "不要同桌"),
    "diet": ("忌口", "饮食禁忌", "饮食要求", "宗教饮食", "忌口备注", "餐饮禁忌"),
    "note": ("备注", "说明", "其他"),
}
ROLE_ORDER = ["name", "unit", "role", "main", "same", "diff", "diet", "note"]
ROLE_NAME = {
    "name": "姓名", "unit": "单位/关系", "role": "身份", "main": "主桌",
    "same": "指定同桌", "diff": "指定不同桌", "diet": "忌口", "note": "备注",
}

YES = ("是", "主", "主桌", "1", "y", "yes", "true", "√", "✔", "要", "对", "v")

ROLE_RANK = (("新人", 0), ("新郎", 0), ("新娘", 0), ("父亲", 1), ("母亲", 1), ("父母", 1),
             ("主宾", 2), ("证婚", 3), ("介绍人", 3), ("长辈", 4), ("贵宾", 5), ("嘉宾", 5))

PARAM_KEYS = {
    "tables": ("桌数", "桌数（桌）", "桌数(桌)", "宴会桌数", "共几桌"),
    "seats": ("每桌人数", "每桌座位", "每桌座位数", "座位数", "每桌坐几人", "每桌"),
}
PARAM_SHEETS = ("参数", "宴会参数", "设置", "桌数")


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers, aliases=None, order=None):
    aliases = aliases or ALIASES
    order = order or ROLE_ORDER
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


def score_guests(cols):
    return (5 if "name" in cols else 0) + (3 if "unit" in cols else 0) \
        + (2 if "main" in cols else 0) + (1 if "same" in cols else 0) + len(cols)


def find_header(rows, aliases=None, order=None, score=None):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = score(cols) if score else len(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def open_book(f, sheet=None):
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


# ---------- 解析 ----------

def yes(v):
    if v is None or isinstance(v, bool):
        return bool(v)
    return norm(v) in YES


def split_names(v):
    s = str(v or "").strip()
    if not s:
        return []
    parts = re.split(r"[、，,；;/\s]+", s)
    out = []
    for p in parts:
        p = p.strip()
        p = re.sub(r"^(与|和|跟|同)", "", p)
        p = re.sub(r"(同桌|一桌|同席)$", "", p)
        if p and p not in out:
            out.append(p)
    return out


def parse_guests(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        name = str(g("name") or "").strip()
        if not name or name in ("合计", "小计", "总计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        out.append({
            "id": len(out), "row": i + 1, "name": name,
            "unit": str(g("unit") or "").strip() or "未注明单位",
            "role": str(g("role") or "").strip(),
            "main": yes(g("main")),
            "same": split_names(g("same")),
            "diff": split_names(g("diff")),
            "diet": str(g("diet") or "").strip(),
            "note": str(g("note") or "").strip(),
        })
    return out


def read_params(books):
    """从「参数 / 宴会参数」表读桌数和每桌人数；读不到返回空"""
    res = {}
    for name, rows in books:
        if norm(name) not in [norm(x) for x in PARAM_SHEETS]:
            continue
        for r in rows:
            cells = [str(x).strip() if x is not None else "" for x in (r or [])]
            if len(cells) < 2:
                continue
            k = norm(cells[0])
            for key, names in PARAM_KEYS.items():
                if k in [norm(x) for x in names]:
                    try:
                        res[key] = int(float(cells[1]))
                    except ValueError:
                        pass
    return res


def resolve_refs(guests):
    """把「指定同桌/不同桌」里的姓名换成 id；返回改名提示"""
    by_name = {}
    dup = set()
    for g in guests:
        if g["name"] in by_name:
            dup.add(g["name"])
        by_name.setdefault(g["name"], g)
    issues = []
    for g in guests:
        g["same_ids"] = []
        g["diff_ids"] = []
        for n in g["same"]:
            if n in by_name and n != g["name"]:
                g["same_ids"].append(by_name[n]["id"])
            elif n not in by_name:
                issues.append(("⚠", g, f"指定同桌「{n}」不在名单里", "核对姓名；名字写错就改，确实没这个人就删掉"))
        for n in g["diff"]:
            if n in by_name and n != g["name"]:
                g["diff_ids"].append(by_name[n]["id"])
            elif n not in by_name:
                issues.append(("⚠", g, f"指定不同桌「{n}」不在名单里", "核对姓名；名字写错就改，确实没这个人就删掉"))
    if dup:
        issues.append(("⚠", None, "姓名重复：" + "、".join(sorted(dup)), "同名的人后面加部门或编号区分，不然约束会串"))
    return issues


def build_pairs(guests):
    by_id = {g["id"]: g for g in guests}
    same, diff, contra = set(), set(), set()
    for g in guests:
        for x in g["same_ids"]:
            same.add((min(g["id"], x), max(g["id"], x)))
        for x in g["diff_ids"]:
            diff.add((min(g["id"], x), max(g["id"], x)))
    for p in same & diff:
        contra.add(p)
    same -= contra
    diff -= contra
    return sorted(same), sorted(diff), sorted(contra, key=lambda p: p)


def role_rank(role):
    t = norm(role)
    for key, rank in ROLE_RANK:
        if key in t:
            return rank
    return 9


# ---------- 排座 ----------

def best_fit(tables, seats, size, start=0):
    cand = [(seats - len(tables[t]), t) for t in range(start, len(tables)) if seats - len(tables[t]) >= size]
    return min(cand)[1] if cand else None


def most_room(tables, seats, start=0):
    cand = [(seats - len(tables[t]), t) for t in range(start, len(tables)) if seats - len(tables[t]) > 0]
    return max(cand)[1] if cand else None


def tname(has_main, t):
    return "主桌" if has_main and t == 0 else f"第 {t + 1} 桌"


def plan_seats(guests, n_tables, seats, balance=True):
    tables = [[] for _ in range(n_tables)]
    loc = {}
    notes, conflicts = [], []
    by_id = {g["id"]: g for g in guests}
    has_main = any(g["main"] for g in guests)
    names = [tname(has_main, t) for t in range(n_tables)]
    start = 1 if has_main else 0

    # 1. 主桌（没人标主桌时，所有桌都按普通桌用）
    main = sorted([g for g in guests if g["main"]], key=lambda g: (role_rank(g["role"]), g["id"]))
    if len(main) > seats:
        over = main[seats:]
        conflicts.append({"kind": "主桌超员",
                          "what": f"主桌标了 {len(main)} 人，每桌只有 {seats} 座",
                          "fix": f"{'、'.join(g['name'] for g in over)} 没进主桌，已按普通宾客安排"})
        main = main[:seats]
    if has_main:
        tables[0] = list(main)
        for g in main:
            loc[g["id"]] = 0
    main_ids = {g["id"] for g in main}

    # 2. 其余按单位分组；超过一桌的先整桌坐满
    others = [g for g in guests if g["id"] not in main_ids]
    units = {}
    for g in others:
        units.setdefault(g["unit"], []).append(g)
    order = sorted(units.items(), key=lambda kv: (-len(kv[1]), kv[0]))
    blocks = []
    for unit, members in order:
        members = sorted(members, key=lambda g: (role_rank(g["role"]), g["id"]))
        while len(members) > seats:
            t = next((t for t in range(start, n_tables) if not tables[t]), None)
            if t is None:
                break
            chunk, members = members[:seats], members[seats:]
            tables[t] = chunk
            for g in chunk:
                loc[g["id"]] = t
            notes.append(f"「{unit}」{len(chunk) + len(members)} 人超过一桌，{names[t]}先坐满 {seats} 人")
        if members:
            blocks.append({"unit": unit, "members": members})

    # 3. 小组拼桌：能整组塞进剩余座位最少的桌，就整组放；放不下才拆
    blocks.sort(key=lambda b: (-len(b["members"]), b["unit"]))
    unarranged = []
    for b in blocks:
        m = list(b["members"])
        while m:
            t = best_fit(tables, seats, len(m), start)
            if t is not None:
                tables[t].extend(m)
                for g in m:
                    loc[g["id"]] = t
                m = []
            else:
                t = most_room(tables, seats, start)
                if t is None:
                    unarranged.extend(m)
                    notes.append(f"「{b['unit']}」剩下的 {len(m)} 人没座位：座位总数不够")
                    m = []
                    break
                k = seats - len(tables[t])
                chunk, m = m[:k], m[k:]
                tables[t].extend(chunk)
                for g in chunk:
                    loc[g["id"]] = t
                notes.append(f"「{b['unit']}」一桌放不下，{names[t]}拆坐 {k} 人")

    # 4. 约束修复
    same_pairs, diff_pairs, contra = build_pairs(guests)
    for a, b in contra:
        conflicts.append({"kind": "自相矛盾",
                          "what": f"{by_id[a]['name']} 与 {by_id[b]['name']} 同时标了同桌和不同桌",
                          "fix": "删掉其中一条；两条都要保留就先问清主家"})
    initial = set(violations(loc, same_pairs, diff_pairs))
    reserved = 0 if has_main else None
    moved = repair(tables, loc, by_id, same_pairs, diff_pairs, seats, n_tables, notes, names, reserved, start)

    # 5. 平衡空座
    balanced = 0
    if balance:
        balanced = spread(tables, loc, by_id, seats, n_tables, notes, start, reserved)

    # 6. 汇总
    viol = violations(loc, same_pairs, diff_pairs)
    for kind, a, b in viol:
        if a not in loc or b not in loc:
            continue
        conflicts.append({"kind": kind, "what": f"{by_id[a]['name']}（{names[loc[a]]}）与 "
                                                f"{by_id[b]['name']}（{names[loc[b]]}）"
                                                f"{'没能同桌' if kind == '同桌' else '仍在同一桌'}",
                          "fix": "座位已经占满，挪不动；调走同桌的其他人，或取消这条要求"})
    for g in unarranged:
        conflicts.append({"kind": "没座位", "what": f"{g['name']}（{g['unit']}）没安排",
                          "fix": "加桌、加座，或者减少宾客"})

    constraint_rows = []
    for kind, pairs in (("同桌", same_pairs), ("不同桌", diff_pairs)):
        for a, b in pairs:
            if a in loc and b in loc:
                ok = (loc[a] == loc[b]) if kind == "同桌" else (loc[a] != loc[b])
                status = ("满足" if (kind, a, b) not in initial else "已调整") if ok else "冲突"
                constraint_rows.append({"kind": kind, "a": by_id[a]["name"], "b": by_id[b]["name"],
                                        "ok": ok, "status": status,
                                        "tables": f"{names[loc[a]]} / {names[loc[b]]}",
                                        "note": "" if ok else "两人没能按要求分开/同桌"})
            else:
                constraint_rows.append({"kind": kind, "a": by_id[a]["name"], "b": by_id[b]["name"],
                                        "ok": False, "status": "冲突", "tables": "—",
                                        "note": "有一方没安排座位"})

    return {"tables": tables, "loc": loc, "unarranged": unarranged, "notes": notes,
            "conflicts": conflicts, "same_pairs": same_pairs, "diff_pairs": diff_pairs,
            "constraint_rows": constraint_rows, "moved": moved, "balanced": balanced,
            "violations": viol, "by_id": by_id, "has_main": has_main, "names": names, "start": start}


def violations(loc, same_pairs, diff_pairs):
    v = []
    for a, b in same_pairs:
        if a in loc and b in loc and loc[a] != loc[b]:
            v.append(("同桌", a, b))
    for a, b in diff_pairs:
        if a in loc and b in loc and loc[a] == loc[b]:
            v.append(("不同桌", a, b))
    return v


def can_move(g, t, tables, loc, seats, allow_main=False, reserved=0):
    if g["main"]:
        return False
    if reserved is not None and t == reserved and not allow_main:
        return False
    if len(tables[t]) >= seats:
        return False
    for x in g["same_ids"]:
        if x in loc and loc[x] != t:
            return False
    for x in g["diff_ids"]:
        if loc.get(x) == t:
            return False
    return True


def do_move(g, t, tables, loc):
    src = loc[g["id"]]
    tables[src].remove(g)
    tables[t].append(g)
    loc[g["id"]] = t


def do_swap(a, b, tables, loc):
    ta, tb = loc[a["id"]], loc[b["id"]]
    tables[ta].remove(a)
    tables[tb].remove(b)
    tables[tb].append(a)
    tables[ta].append(b)
    loc[a["id"]], loc[b["id"]] = tb, ta


def repair(tables, loc, by_id, same_pairs, diff_pairs, seats, n_tables, notes, names, reserved=0, start=0):
    """逐条处理没满足的同桌/不同桌：能挪就挪，能换就换；换不动留着报冲突"""
    moved = 0
    for _ in range(300):
        v = violations(loc, same_pairs, diff_pairs)
        if not v:
            break
        base = len(v)
        kind, a, b = v[0]
        ga, gb = by_id[a], by_id[b]
        cands = []
        if kind == "同桌":
            # 挪到对方那桌，或跟对方那桌的人换
            for g, t in ((ga, loc[b]), (gb, loc[a])):
                if can_move(g, t, tables, loc, seats, allow_main=(t == reserved), reserved=reserved):
                    cands.append(("move", g, t))
            for g, other_t in ((ga, loc[b]), (gb, loc[a])):
                if g["main"]:
                    continue
                for x in list(tables[other_t]):
                    if x["id"] == g["id"] or x["main"] or pure_table(tables, x):
                        continue
                    cands.append(("swap", g, x))
        else:
            # 不同桌：挪到任何一桌，只要不是对方那桌
            for g, avoid in ((ga, loc[b]), (gb, loc[a])):
                for t in range(start, n_tables):
                    if t == avoid or (reserved is not None and t == reserved):
                        continue
                    if can_move(g, t, tables, loc, seats, reserved=reserved):
                        cands.append(("move", g, t))
                if g["main"]:
                    continue
                for t in range(start, n_tables):
                    if t == avoid or (reserved is not None and t == reserved):
                        continue
                    for x in list(tables[t]):
                        if x["id"] == g["id"] or x["main"] or pure_table(tables, x):
                            continue
                        cands.append(("swap", g, x))
        improved = False
        for how, g, x in cands:
            if how == "move":
                src = loc[g["id"]]
                do_move(g, x, tables, loc)
                after = len(violations(loc, same_pairs, diff_pairs))
                if after < base:
                    other = by_id[b] if g is ga else by_id[a]
                    notes.append(f"为满足「{kind}」，{g['name']} 与 {other['name']} 调整到同一桌"
                                 if kind == "同桌" else
                                 f"为满足「{kind}」，{g['name']} 与 {other['name']} 分开到两桌")
                    moved += 1
                    improved = True
                    break
                do_move(g, src, tables, loc)
            else:
                do_swap(g, x, tables, loc)
                after = len(violations(loc, same_pairs, diff_pairs))
                if after < base:
                    notes.append(f"为满足「{kind}」，{g['name']} 与 {x['name']} 换桌")
                    moved += 1
                    improved = True
                    break
                do_swap(g, x, tables, loc)
        if not improved:
            break
    return moved


def unit_count(tables, t, unit):
    return sum(1 for g in tables[t] if g["unit"] == unit)


def pure_table(tables, g):
    t = None
    for i, tb in enumerate(tables):
        if g in tb:
            t = i
            break
    if t is None:
        return False
    return len(tables[t]) > 1 and unit_count(tables, t, g["unit"]) == len(tables[t])


def empty_sig(tables, seats):
    return tuple(sorted((seats - len(t) for t in tables), reverse=True))


def same_block(g, tables, loc, by_id):
    """同一桌上通过「指定同桌」连在一起的人，作为一个整体考虑"""
    t = loc[g["id"]]
    comp = {g["id"]}
    stack = [g["id"]]
    while stack:
        x = stack.pop()
        for y in by_id[x]["same_ids"]:
            if y not in comp and loc.get(y) == t:
                comp.add(y)
                stack.append(y)
    return [by_id[i] for i in comp]


def can_move_block(mem, t, tables, loc, seats, reserved=0):
    ids = {g["id"] for g in mem}
    if len(tables[t]) + len(mem) > seats:
        return False
    if reserved is not None and t == reserved:
        return False
    for g in mem:
        if g["main"]:
            return False
        for x in g["same_ids"]:
            if x in loc and x not in ids and loc[x] != t:
                return False
        for x in g["diff_ids"]:
            if loc.get(x) == t:
                return False
    return True


def spread(tables, loc, by_id, seats, n_tables, notes, start=0, reserved=0):
    """把满桌的人挪到空座多的桌，尽量让每桌空座 ≤1；只接受真正把空座摊匀的挪动"""
    moved = 0
    for _ in range(500):
        cur = empty_sig(tables, seats)
        if cur[0] <= 1:
            break
        hi = max(range(start, n_tables), key=lambda t: seats - len(tables[t]))
        best = None
        # 1) 整组搬：2–3 人的单位、或者同桌的人，从满桌整体挪过去
        for src in range(start, n_tables):
            if seats - len(tables[src]) != 0 or len(tables[src]) <= 1:
                continue
            groups = {}
            for g in tables[src]:
                groups.setdefault(g["unit"], []).append(g)
            blocks = list(groups.values())
            seen = {tuple(sorted(x["id"] for x in mem)) for mem in blocks}
            for g in tables[src]:
                if not g["same_ids"]:
                    continue
                comp = same_block(g, tables, loc, by_id)
                key = tuple(sorted(x["id"] for x in comp))
                if len(comp) > 1 and key not in seen:
                    seen.add(key)
                    blocks.append(comp)
            for mem in blocks:
                if not (2 <= len(mem) <= min(3, seats - len(tables[hi]))):
                    continue
                if len(mem) >= len(tables[src]):
                    continue
                if not can_move_block(mem, hi, tables, loc, seats, reserved):
                    continue
                for g in mem:
                    do_move(g, hi, tables, loc)
                sig = empty_sig(tables, seats)
                for g in mem:
                    do_move(g, src, tables, loc)
                if sig < cur and (best is None or sig < best[0]):
                    best = (sig, list(mem), hi)
        # 2) 单个挪：只挪「在本桌是该单位最后一人」的人，不把单位再拆开
        for src in range(start, n_tables):
            if seats - len(tables[src]) != 0 or len(tables[src]) <= 1:
                continue
            cands = [g for g in tables[src] if not g["main"] and not g["same_ids"]
                     and unit_count(tables, src, g["unit"]) == 1
                     and can_move(g, hi, tables, loc, seats, reserved=reserved)]
            cands.sort(key=lambda g: -g["id"])
            for g in cands:
                do_move(g, hi, tables, loc)
                sig = empty_sig(tables, seats)
                do_move(g, src, tables, loc)
                if sig < cur and (best is None or sig < best[0]):
                    best = (sig, [g], hi)
        if not best:
            break
        _, mem, hi = best
        for g in mem:
            do_move(g, hi, tables, loc)
        moved += len(mem)
    if moved:
        notes.append(f"为把空座摊匀，调座 {moved} 人（可用 --no-balance 关掉）")
    return moved


# ---------- 数据检查 ----------

def validate(guests, n_tables, seats, issues=None):
    out = list(issues or [])
    total = len(guests)
    cap = n_tables * seats
    if total > cap:
        out.append(("✘", None, f"宾客 {total} 人，{n_tables} 桌 × {seats} 座只有 {cap} 座，差 {total - cap} 座",
                    f"加 {math.ceil((total - cap) / seats)} 桌，或每桌加座"))
    main_n = sum(1 for g in guests if g["main"])
    if main_n > seats:
        out.append(("✘", None, f"主桌标了 {main_n} 人，每桌只有 {seats} 座", f"减 {main_n - seats} 人，或主桌换大桌"))
    elif 0 < seats - main_n and main_n > 0 and seats - main_n > 1:
        out.append(("⚠", None, f"主桌只标了 {main_n} 人，还空 {seats - main_n} 座",
                    "按规则主桌只坐标记的人；要补人就在名单里标主桌，或确认留空"))
    if main_n == 0:
        out.append(("·", None, "没有人标主桌", "名单里把双方父母、主宾的「主桌」列标成「是」"))
    return out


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,.]+%?", str(v))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def seat_rows(p):
    """每个座位一行；空座也列出来，方便现场对座"""
    out = []
    for t, members in enumerate(p["tables"]):
        main = t == 0
        if main:
            members = sorted(members, key=lambda g: (role_rank(g["role"]), g["id"]))
        else:
            members = sorted(members, key=lambda g: (g["unit"], role_rank(g["role"]), g["id"]))
        for seat, g in enumerate(members, 1):
            out.append({"t": t, "seat": seat, "g": g})
    return out


def table_units(tables, t):
    seen = {}
    for g in tables[t]:
        seen[g["unit"]] = seen.get(g["unit"], 0) + 1
    return seen


def write_xlsx(out, p, n_tables, seats, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    grey = PatternFill("solid", fgColor="EDEDED")

    wb = Workbook()
    ws = wb.active
    ws.title = "座次表"
    ws.append(["桌号", "桌名", "座位", "姓名", "单位/关系", "身份", "忌口", "备注"])
    rows = seat_rows(p)
    by_t = {}
    for r in rows:
        by_t.setdefault(r["t"], []).append(r)
    order = {t: 0 for t in range(n_tables)}
    for t in range(n_tables):
        taken = by_t.get(t, [])
        for seat in range(1, seats + 1):
            r = next((x for x in taken if x["seat"] == seat), None)
            if r:
                g = r["g"]
                ws.append([t + 1, p["names"][t], seat, g["name"], g["unit"], g["role"], g["diet"], g["note"]])
            else:
                ws.append([t + 1, p["names"][t], seat, "", "（空座）", "", "", ""])
                ws.cell(ws.max_row, 5).fill = grey
    for i in range(2, ws.max_row + 1):
        if ws.cell(i, 2).value == "主桌":
            ws.cell(i, 1).fill = yellow
    _style(ws, [7, 9, 7, 12, 16, 9, 16, 20])
    ws.freeze_panes = "A2"

    ws = wb.create_sheet("按桌汇总")
    ws.append(["桌号", "桌名", "人数", "空座", "主桌", "单位/关系构成", "忌口人数", "说明"])
    for t in range(n_tables):
        units = table_units(p["tables"], t)
        diet = sum(1 for g in p["tables"][t] if g["diet"])
        note = ""
        if len(p["tables"][t]) == 0:
            note = "空桌"
        elif seats - len(p["tables"][t]) > 1:
            note = f"空 {seats - len(p['tables'][t])} 座，座位分布不匀"
        ws.append([t + 1, p["names"][t], len(p["tables"][t]), seats - len(p["tables"][t]),
                   "是" if p["has_main"] and t == 0 else "", "；".join(f"{k} {v}" for k, v in sorted(units.items(), key=lambda kv: -kv[1])),
                   diet, note])
    ws.append([])
    ws.append(["合计", "", sum(len(x) for x in p["tables"]), n_tables * seats - sum(len(x) for x in p["tables"]),
               "", f"{len(p['unarranged'])} 人未安排", "", ""])
    _style(ws, [7, 9, 7, 7, 7, 50, 9, 28])

    ws = wb.create_sheet("约束核对")
    ws.append(["序号", "类型", "对象 A", "对象 B", "结果", "所在桌", "说明"])
    for i, r in enumerate(p["constraint_rows"], 1):
        ws.append([i, r["kind"], r["a"], r["b"], r["status"], r["tables"], r["note"]])
        if not r["ok"]:
            ws.cell(ws.max_row, 5).fill = red
        elif r["status"] == "已调整":
            ws.cell(ws.max_row, 5).fill = yellow
    if not p["constraint_rows"]:
        ws.append(["", "", "", "", "没有指定同桌/不同桌的要求", "", ""])
    _style(ws, [6, 9, 12, 12, 8, 22, 30])

    ws = wb.create_sheet("未安排与冲突")
    ws.append(["类型", "说明", "怎么处理"])
    for c in p["conflicts"]:
        ws.append([c["kind"], c["what"], c["fix"]])
        ws.cell(ws.max_row, 1).fill = red
    if not p["conflicts"]:
        ws.append(["—", "没有冲突：所有人都安排上了", ""])
    for g in p["unarranged"]:
        ws.append(["未安排", f"{g['name']}（{g['unit']}）", "加座或加桌后重新跑"])
    _style(ws, [12, 60, 44])

    ws = wb.create_sheet("口径与调整")
    ws.append(["项目", "内容"])
    for row in [
        ("参数", f"{n_tables} 桌 × {seats} 座 = {n_tables * seats} 座；来宾 {len(p['by_id'])} 人"),
        ("主桌", "名单里「主桌」标「是」的人进主桌，主桌优先坐满；不自动塞普通宾客"),
        ("单位分组", "同一单位/关系的人尽量坐一桌；超过一桌先按整桌坐满，剩下的和人数少的单位拼桌"),
        ("指定同桌", "排完桌后逐条核对，能挪就挪（必要时换桌），挪不动的列进冲突"),
        ("指定不同桌", "同上；两个人分到同一桌时优先挪其中一人"),
        ("空座", "算计每桌空座；空座多得离谱时会调座摊匀，可以用 --no-balance 关掉"),
        ("忌口", "不影响座位，只带进座次表和桌卡，方便上菜时单独安排"),
    ]:
        ws.append(list(row))
    _style(ws, [14, 100])

    ws = wb.create_sheet("调整记录")
    ws.append(["序号", "记录"])
    for i, n in enumerate(p["notes"], 1):
        ws.append([i, n])
    if not p["notes"]:
        ws.append(["", "没有拆桌或调座"])
    _style(ws, [6, 110])

    wb.save(str(out))


def _style(ws, widths):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center")


# ---------- Word ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(1.9)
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
        q.paragraph_format.line_spacing = 1.3
        q.paragraph_format.space_before, q.paragraph_format.space_after = Pt(before), Pt(after)
        if center:
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            self.run(q, text, size, font, bold, color)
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
        return t

    def page_break(self):
        from docx.enum.text import WD_BREAK
        self.d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    def save(self, out):
        self.d.save(str(out))


def write_cards(out, p, n_tables, seats):
    d = Doc()
    for t in range(n_tables):
        members = p["tables"][t]
        d.p(p["names"][t], 30, "黑体", True, center=True, before=24, after=4)
        d.p(f"{len(members)} 人 · 空 {seats - len(members)} 座", 12, center=True, color=(110, 110, 110), after=12)
        if members:
            rows = []
            if t == 0:
                members = sorted(members, key=lambda g: (role_rank(g["role"]), g["id"]))
            else:
                members = sorted(members, key=lambda g: (g["unit"], role_rank(g["role"]), g["id"]))
            for k, g in enumerate(members, 1):
                rows.append([k, g["name"], g["unit"], g["role"]])
            d.table(["座", "姓名", "单位/关系", "身份"], rows, [2.2, 5.6, 6.2, 3.6], size=12)
            diets = [f"{g['name']}（{g['diet']}）" for g in members if g["diet"]]
            if diets:
                d.p("本桌忌口：" + "、".join(diets), 10, color=(140, 60, 60), before=8)
        else:
            d.p("（本桌暂未安排）", 12, center=True, color=(120, 120, 120))
        if t < n_tables - 1:
            d.page_break()
    d.save(out)


def write_signin(out, p, n_tables, seats, meta):
    d = Doc()
    d.p("宴会签到表", 20, "黑体", True, center=True, after=2)
    d.p(f"{n_tables} 桌 × {seats} 座 · 来宾 {len(p['by_id'])} 人 · 未安排 {len(p['unarranged'])} 人",
        10.5, center=True, color=(110, 110, 110), after=2)
    d.p(meta, 9, center=True, color=(140, 140, 140), after=8)
    rows = []
    for r in seat_rows(p):
        g = r["g"]
        rows.append([len(rows) + 1, g["name"], g["unit"], r["t"] + 1, r["seat"], g["diet"], ""])
    for g in p["unarranged"]:
        rows.append([len(rows) + 1, g["name"], g["unit"], "未安排", "", g["diet"], ""])
    d.table(["序号", "姓名", "单位/关系", "桌号", "座位", "忌口", "签名"], rows,
            [1.4, 3.4, 5.4, 1.6, 1.6, 3.6, 3.4], size=9)
    d.p("签到后按桌号入座；忌口一栏给上菜和桌长看，主桌单独核对。", 9, color=(120, 120, 120), before=6)
    d.save(out)


# ---------- 命令 ----------

def pick_sheet(books):
    best = (-1, None, None, {})
    for name, rows in books:
        if norm(name) in [norm(x) for x in PARAM_SHEETS]:
            continue
        hrow, cols = find_header(rows, ALIASES, ROLE_ORDER, score_guests)
        sc = score_guests(cols)
        if sc > best[0]:
            best = (sc, name, hrow, cols)
    return best[1], best[2], best[3]


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    books = open_book(f, a.sheet)
    params = read_params(books)
    name, hrow, cols = pick_sheet(books)
    if hrow is None or "name" not in cols:
        raise hk.UserError("认不出宾客名单表头：至少要有「姓名」，建议加单位/关系、身份、主桌、指定同桌、指定不同桌、忌口")
    guests = parse_guests(dict(books)[name], hrow, cols)
    if not guests:
        raise hk.UserError("名单里一个人都没读到：表头下面是不是空的？")
    n_tables = a.tables or params.get("tables")
    seats = a.seats or params.get("seats") or 10
    if not n_tables:
        n_tables = max(1, math.ceil(len(guests) / seats))
        used_auto = True
    else:
        used_auto = False
    if n_tables < 1 or seats < 1:
        raise hk.UserError("桌数和每桌人数都要大于 0")
    if n_tables > 200 or seats > 100:
        raise hk.UserError("桌数或每桌人数大得离谱，检查一下参数")
    return f, name, cols, guests, n_tables, seats, params, used_auto


def cmd_seat(a):
    f, name, cols, guests, n_tables, seats, params, used_auto = load(a)
    issues = resolve_refs(guests)
    p = plan_seats(guests, n_tables, seats, balance=not a.no_balance)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "座次表.xlsx")
    cards = hk.new_path(out_dir / "桌卡.docx")
    sign = hk.new_path(out_dir / "签到表.docx")
    meta = (f"数据来源：{f.name}（工作表「{name}」）；{n_tables} 桌 × {seats} 座；"
            f"来宾 {len(guests)} 人；名单里的姓名和关系以主家确认为准。")
    write_xlsx(xls, p, n_tables, seats, meta)
    write_cards(cards, p, n_tables, seats)
    write_signin(sign, p, n_tables, seats, meta)

    print(f"读表：{f.name}（工作表「{name}」）　{len(guests)} 位来宾"
          + ("　桌数按人数自动算" if used_auto else ""))
    print(f"认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    print(f"安排：{n_tables} 桌 × {seats} 座 = {n_tables * seats} 座，来宾 {len(guests)} 人，"
          f"空座 {n_tables * seats - len(guests)} 个")

    if p["has_main"]:
        main = p["tables"][0]
        print(f"\n一、主桌 {len(main)} 人：" + "、".join(g["name"] for g in
                                                       sorted(main, key=lambda g: (role_rank(g["role"]), g["id"]))))
    else:
        print("\n一、主桌：名单里没有人标主桌，所有桌按普通桌排")
    rows = []
    for t in range(n_tables):
        units = table_units(p["tables"], t)
        rows.append([t + 1, p["names"][t], len(p["tables"][t]), seats - len(p["tables"][t]),
                     "；".join(f"{k}{v}" for k, v in sorted(units.items(), key=lambda kv: -kv[1]))[:34]])
    print("\n二、每桌人数")
    print_table(["桌", "桌名", "人数", "空座", "单位构成"], rows)

    print(f"\n三、约束核对（同桌 {len(p['same_pairs'])} 对、不同桌 {len(p['diff_pairs'])} 对）")
    bad = [r for r in p["constraint_rows"] if not r["ok"]]
    if not p["constraint_rows"]:
        print("  名单里没有指定同桌/不同桌的要求")
    else:
        print(f"  满足 {len(p['constraint_rows']) - len(bad)} 条"
              + (f"，冲突 {len(bad)} 条：{'; '.join(r['a'] + '↔' + r['b'] for r in bad)}" if bad else "，全部满足"))

    print("\n四、调整")
    if p["notes"]:
        for n in p["notes"][:10]:
            print(f"  · {n}")
        if len(p["notes"]) > 10:
            print(f"  （还有 {len(p['notes']) - 10} 条，见 Excel「调整记录」）")
    else:
        print("  没有拆桌，也没有调座")

    print("\n五、冲突")
    if p["conflicts"]:
        for c in p["conflicts"]:
            print(f"  ✘ {c['kind']}：{c['what']}")
            print(f"     处理：{c['fix']}")
    else:
        print("  没有冲突：所有人都安排上了，指定关系也满足")
    if p["unarranged"]:
        print(f"  另有 {len(p['unarranged'])} 人没安排：" + "、".join(g["name"] for g in p["unarranged"]))

    data_issues = validate(guests, n_tables, seats, issues)
    if data_issues:
        print("\n六、名单检查")
        for level, g, what, fix in data_issues:
            where = f"（第 {g['row']} 行）" if g else ""
            print(f"  {level} {what}{where}")
            print(f"     怎么改：{fix}")

    print("\n已生成：")
    print(f"  {xls}")
    print("    5 张表：座次表（每个座位一行，空座也列出来）、按桌汇总、约束核对、未安排与冲突、调整记录")
    print(f"  {cards}")
    print(f"    每桌一页：桌号大字、本桌名单、忌口提示")
    print(f"  {sign}")
    print(f"    签到表：{len(guests)} 人，按桌号和座位排，带签名栏")
    print("\n座位号只是桌内序号，圆桌没有固定主位；上菜前把桌卡按桌号摆好，忌口单独交代后厨。")
    return 0


def cmd_check(a):
    print("宴会座次自检")
    print("=" * 46)
    print("一、内置算例（手算核对）")
    ok, total = selftest()
    print(f"  {ok}/{total} 项通过")
    if a.file:
        f, name, cols, guests, n_tables, seats, params, used_auto = load(a)
        issues = resolve_refs(guests)
        issues = validate(guests, n_tables, seats, issues)
        bad = [x for x in issues if x[0] == "✘"]
        warn = [x for x in issues if x[0] == "⚠"]
        info = [x for x in issues if x[0] == "·"]
        print(f"\n二、名单检查：{f.name}（工作表「{name}」）　{len(guests)} 人")
        print(f"参数：{n_tables} 桌 × {seats} 座 = {n_tables * seats} 座"
              + ("（桌数自动算）" if used_auto else "（来自参数表或命令行）"))
        print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
        for level, g, what, fix in bad + warn + info:
            where = f"（第 {g['row']} 行）" if g else ""
            print(f"  {level} {what}{where}")
            print(f"     怎么改：{fix}")
        if not (bad or warn or info):
            print("  ✔ 没发现问题：姓名、单位、主桌和指定关系都对得上")
        # 试排一遍，看约束能不能满足
        p = plan_seats(guests, n_tables, seats, balance=True)
        print(f"\n三、试排：能坐下 {sum(len(t) for t in p['tables'])} 人，空座 "
              f"{n_tables * seats - sum(len(t) for t in p['tables'])} 个，未安排 {len(p['unarranged'])} 人，"
              f"约束冲突 {len(p['conflicts'])} 条")
        if p["conflicts"]:
            for c in p["conflicts"][:8]:
                print(f"  ✘ {c['kind']}：{c['what']}")
            print("     要正式出座次表就先处理这些冲突：seat 名单.xlsx")
        else:
            print("  ✔ 指定关系都能满足，可以跑 seat 出座次表、桌卡和签到表")
        if bad:
            print("\n✘ 的必须先改；⚠ 的看完再决定。")
    else:
        print("\n没给名单：只跑了内置算例。要查自己的名单：check 宴会名单.xlsx")
    return 0 if ok else 2


def _mk(name, unit, role="", main=False, same=None, diff=None, diet=""):
    return {"id": -1, "row": 0, "name": name, "unit": unit, "role": role, "main": main,
            "same": same or [], "diff": diff or [], "diet": diet, "note": ""}


def _wire(guests):
    for i, g in enumerate(guests):
        g["id"] = i
    by = {g["name"]: g for g in guests}
    for g in guests:
        g["same_ids"] = [by[n]["id"] for n in g["same"] if n in by and n != g["name"]]
        g["diff_ids"] = [by[n]["id"] for n in g["diff"] if n in by and n != g["name"]]
    return guests


def _case90(constraints=True):
    guests = [
        _mk("新郎", "新人", "新人", True), _mk("新娘", "新人", "新人", True),
        _mk("男方父亲", "男方家", "父母", True), _mk("男方母亲", "男方家", "父母", True),
        _mk("女方父亲", "女方家", "父母", True), _mk("女方母亲", "女方家", "父母", True),
        _mk("主宾甲", "主宾", "主宾", True), _mk("主宾乙", "主宾", "主宾", True),
        _mk("证婚人", "主宾", "证婚人", True), _mk("介绍人", "主宾", "介绍人", True),
    ]
    units = [("A组", 12), ("B组", 10), ("C组", 9), ("D组", 8), ("E组", 7), ("F组", 6),
             ("G组", 6), ("H组", 5), ("I组", 4), ("J组", 3), ("K组", 3), ("L组", 3),
             ("M组", 2), ("N组", 2)]
    for unit, n in units:
        for k in range(n):
            guests.append(_mk(f"{unit}{k + 1}", unit))
    by = {g["name"]: g for g in guests}
    if constraints:
        by["A组3"]["same"] = ["M组1"]
        by["M组1"]["same"] = ["A组3"]
        by["B组1"]["diff"] = ["B组2"]
        by["B组2"]["diff"] = ["B组1"]
        by["C组1"]["diet"] = "不吃辣"
        by["D组1"]["diet"] = "清真"
    return _wire(guests)


def _case95():
    guests = [_mk(f"主桌{k}", "主宾", "主宾", True) for k in range(1, 11)]
    for unit, n in (("A组", 12), ("B组", 10), ("C组", 9), ("D组", 9), ("E组", 9),
                    ("F组", 9), ("G组", 9), ("H组", 9), ("I组", 9)):
        for k in range(n):
            guests.append(_mk(f"{unit}{k + 1}", unit))
    return _wire(guests)


def selftest():
    checks = []

    def ck(name, cond, got=None, want=None):
        checks.append(bool(cond))
        print(f"  {'✔' if cond else '✘'} {name}" + ("" if cond else f"（{got!r}，应为 {want!r}）"))

    # 1. 90 人、10 桌 × 10 座：主桌 10、空座 10、全部安排、约束满足
    guests = _case90()
    p = plan_seats(guests, 10, 10)
    seated = sum(len(t) for t in p["tables"])
    ck("90 人全部安排上（90 / 90）", seated == 90 and not p["unarranged"], (seated, len(p["unarranged"])), (90, 0))
    ck("主桌正好 10 人", len(p["tables"][0]) == 10, len(p["tables"][0]), 10)
    ck("每桌不超过 10 人", all(len(t) <= 10 for t in p["tables"]), [len(t) for t in p["tables"]], "≤10")
    ck("空座合计 100 − 90 = 10", 100 - seated == 10, 100 - seated, 10)
    ck("同桌/不同桌全部满足", not [x for x in p["constraint_rows"] if not x["ok"]],
       [(x["a"], x["b"]) for x in p["constraint_rows"] if not x["ok"]], "无")
    pn = plan_seats(_case90(False), 10, 10)
    a_tables = {pn["loc"][g["id"]] for g in pn["by_id"].values() if g["unit"] == "A组"}
    ck("单位 A 12 人拆到 2 桌（10 + 2）", len(a_tables) == 2, len(a_tables), 2)
    by = {g["name"]: g for g in guests}
    ck("指定同桌的两人在同一桌", p["loc"][by["A组3"]["id"]] == p["loc"][by["M组1"]["id"]], None, "同桌")
    ck("指定不同桌的两人不在同一桌", p["loc"][by["B组1"]["id"]] != p["loc"][by["B组2"]["id"]], None, "分开")

    # 2. 95 人 → 空 5 座
    p95 = plan_seats(_case95(), 10, 10)
    seated95 = sum(len(t) for t in p95["tables"])
    ck("95 人全部安排上", seated95 == 95 and not p95["unarranged"], (seated95, len(p95["unarranged"])), (95, 0))
    ck("空座 100 − 95 = 5", 100 - seated95 == 5, 100 - seated95, 5)

    # 3. 同桌要求根本做不到：3 人两两要求同桌，每桌只有 2 座 → 必须报冲突
    g3 = _wire([_mk("甲", "甲组", same=["乙"]), _mk("乙", "乙组", same=["丙"]),
                _mk("丙", "丙组", same=["甲"]), _mk("丁", "丁组")])
    p3 = plan_seats(g3, 2, 2)
    ck("3 人两两同桌、每桌 2 座 → 列出冲突", len(p3["conflicts"]) >= 1, len(p3["conflicts"]), "≥1")
    ck("冲突不静默：4 个人都还在表上", sum(len(t) for t in p3["tables"]) + len(p3["unarranged"]) == 4,
       sum(len(t) for t in p3["tables"]) + len(p3["unarranged"]), 4)

    # 4. 座位不够：5 人、2 桌 × 2 座 → 1 人未安排
    p4 = plan_seats(_wire([_mk(f"宾客{k}", "甲组") for k in range(5)]), 2, 2)
    ck("5 人 / 4 座 → 1 人未安排", len(p4["unarranged"]) == 1, len(p4["unarranged"]), 1)

    # 5. 指定不同桌：2 人分开
    g5 = _wire([_mk("张三", "同事", diff=["李四"]), _mk("李四", "同事")])
    p5 = plan_seats(g5, 2, 2)
    ck("指定不同桌：两人分到两桌", p5["loc"][0] != p5["loc"][1], (p5["loc"][0], p5["loc"][1]), "不同桌")

    # 6. 主桌超员：3 人标主桌、每桌 2 座 → 主桌 2 人 + 冲突
    g6 = _wire([_mk("主1", "主家", "", True), _mk("主2", "主家", "", True),
                _mk("主3", "主家", "", True), _mk("客1", "宾客")])
    p6 = plan_seats(g6, 2, 2)
    ck("主桌超员：主桌留 2 人", len(p6["tables"][0]) == 2, len(p6["tables"][0]), 2)
    ck("主桌超员：报冲突", any(c["kind"] == "主桌超员" for c in p6["conflicts"]),
       [c["kind"] for c in p6["conflicts"]], "主桌超员")
    ck("主桌超员：4 人都安排上", sum(len(t) for t in p6["tables"]) == 4,
       sum(len(t) for t in p6["tables"]), 4)

    # 7. 忌口不影响座位：同样两个人，有没有忌口座位一样
    g7a = _wire([_mk("甲", "同事"), _mk("乙", "同事")])
    g7b = _wire([_mk("甲", "同事", diet="素食"), _mk("乙", "同事", diet="不吃辣")])
    ck("忌口不影响座位", plan_seats(g7a, 1, 4)["loc"] == plan_seats(g7b, 1, 4)["loc"], None, "相同")

    ok = sum(1 for x in checks if x)
    return ok, len(checks)


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    names = [
        "李伟", "王芳", "张敏", "刘洋", "陈杰", "杨静", "赵磊", "黄丽", "周强", "吴娟",
        "徐涛", "孙娜", "马超", "朱丹", "胡军", "郭燕", "何平", "高翔", "林峰", "罗琳",
        "郑浩", "梁爽", "谢婷", "宋健", "唐颖", "许鹏", "韩雪", "冯刚", "邓丽", "曹阳",
        "彭勇", "曾静", "肖楠", "田甜", "董亮", "袁媛", "潘伟", "蒋欣", "蔡明", "余娜",
        "杜鹏", "叶枫", "程琳", "苏航", "魏东", "吕静", "丁宁", "任杰", "沈冰", "姚远",
        "卢芳", "姜涛", "崔敏", "钟强", "谭雪", "陆峰", "汪洋", "范丽", "金鑫", "石磊",
        "廖静", "贾鹏", "夏雨", "韦娜", "付强", "方敏", "邹杰", "熊伟", "白露", "孟凡",
        "秦朗", "邱月", "侯亮", "江帆", "尹航", "薛冰", "闫峰", "段誉", "雷敏", "龙飞",
    ]
    guests = []
    rows = []

    def add(name, unit, role="", main="", same="", diff="", diet=""):
        rows.append([name, unit, role, main, same, diff, diet, ""])

    add("陈宇", "新人", "新郎", "是")
    add("林悦", "新人", "新娘", "是")
    add("陈国强", "男方家", "男方父亲", "是")
    add("王丽娟", "男方家", "男方母亲", "是")
    add("林志远", "女方家", "女方父亲", "是")
    add("赵慧敏", "女方家", "女方母亲", "是")
    add("周总", "主宾", "主宾", "是")
    add("吴总", "主宾", "主宾", "是")
    add("孙教授", "主宾", "证婚人", "是")
    add("郑阿姨", "主宾", "介绍人", "是", diet="不吃辣")
    units = [("销售部同事", 12), ("技术部同事", 10), ("财务部同事", 9), ("市场部同事", 8),
             ("行政部同事", 7), ("客户甲", 6), ("客户乙", 6), ("客户丙", 5),
             ("客户丁", 4), ("老同学", 3), ("大学室友", 3), ("邻居", 3),
             ("朋友甲", 2), ("朋友乙", 2)]
    idx = 0
    for unit, n in units:
        for _ in range(n):
            add(names[idx], unit)
            idx += 1
    # 指定关系：跨单位同桌一对、同单位分开一对
    def mark(name, col, value):
        for r in rows:
            if r[0] == name:
                r[col] = value
                return
    mark("金鑫", 4, "韦娜")
    mark("韦娜", 4, "金鑫")
    mark("马超", 5, "朱丹")
    mark("朱丹", 5, "马超")
    mark("刘洋", 6, "清真")
    mark("胡军", 6, "不吃海鲜")

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "宴会名单.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "宴会名单.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "宾客名单"
    ws["A1"] = "示例宾客名单（姓名和单位都是编的，只用来试 check / seat）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["姓名", "单位/关系", "身份", "主桌", "指定同桌", "指定不同桌", "忌口", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(rows, 3):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([10, 14, 10, 7, 12, 12, 14, 16], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"

    ws2 = wb.create_sheet("宴会参数")
    ws2.append(["参数", "值"])
    for c in ws2[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
    ws2.append(["桌数", 10])
    ws2.append(["每桌人数", 10])
    ws2.column_dimensions["A"].width = 14
    ws2.column_dimensions["B"].width = 10

    wb.save(str(out))

    print(f"已存：{out}（两张表：宾客名单、宴会参数）")
    print(f"共 {len(rows)} 位来宾：主桌 10 人，其余 80 人按 14 个单位分；10 桌 × 10 座 = 100 座，空 10 座")
    print("名单里放了两条关系，用来试约束：")
    print("  · 金鑫（客户丙）与 韦娜（客户丁）指定同桌（跨单位）")
    print("  · 马超 与 朱丹（都在技术部同事）指定不同桌")
    print("  · 另外两处忌口：清真、不吃海鲜，只带进桌卡，不影响座位")
    print(f"\n接着跑：check {out.name}　和　seat {out.name}")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    for mod, what in (("openpyxl", "读宾客名单、写座次表 Excel"), ("docx", "写桌卡和签到表 Word")):
        try:
            m = __import__(mod)
            print(f"{mod} {getattr(m, '__version__', '?')}：{what}")
        except ImportError:
            ok = False
            print(f"{mod} 没装：运行 pip install -r requirements.txt")
    print("在本机运行：不联网、不用 Key、不上传宾客名单，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="bs.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("seat", help="排座次，出座次表 Excel、桌卡和签到表")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--tables", type=int, help="桌数（默认读参数表，没有就按人数自动算）")
    c.add_argument("--seats", type=int, help="每桌人数（默认读参数表，没有就按 10 人）")
    c.add_argument("--no-balance", action="store_true", help="不为了摊匀空座调座，单位整组优先")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="内置算例自检 + 名单检查 + 试排")
    c.add_argument("file", nargs="?")
    c.add_argument("--sheet")
    c.add_argument("--tables", type=int)
    c.add_argument("--seats", type=int)

    c = s.add_parser("sample", help="造一份示例宾客名单")
    c.add_argument("--out", help="存到哪（默认当前目录 宴会名单.xlsx）")

    return hk.run(p, {"seat": cmd_seat, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
