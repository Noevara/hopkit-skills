"""知识图谱制作：把一张知识点表变成节点和关系（前置、包含），查环、查孤立点、算覆盖率、
按拓扑序分层、排学习路径，出节点 CSV、关系 CSV（Cytoscape / Gephi / neo4j 直接导入）、
图谱分析 Excel 和学习路径 Word。全部本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import math
import re
import sys
import unicodedata
from collections import defaultdict, deque
from pathlib import Path

import hk_route as hk

MAX_NODES = 5000
STAGES = ("打基础", "进阶", "冲刺")
LV_ORDER = {"错误": 0, "警告": 1, "提示": 2}

# 表头认这些（先精确匹配，再包含匹配；顺序不能乱：「前置知识点」要先被 prereq 认走）
ALIAS = {
    "prereq": ("前置", "前置知识", "前置知识点", "前置关系", "前置节点", "先修", "先修知识", "依赖"),
    "weight": ("权重", "考核权重", "分值", "占比", "权重值", "考核占比"),
    "status": ("状态", "掌握状态", "学习状态", "掌握程度"),
    "level": ("难度", "难易", "难度等级", "难易程度"),
    "module": ("模块", "章节", "所属模块", "所属章节", "单元", "篇章", "章"),
    "name": ("知识点", "知识项", "节点", "知识点名称", "知识单元", "知识内容", "节点名称"),
}
FIELD_ORDER = ("prereq", "weight", "status", "level", "module", "name")
FIELD_CN = {"name": "知识点", "module": "所属模块", "prereq": "前置知识点",
            "level": "难度", "status": "掌握状态", "weight": "考核权重"}

LEVEL_ALIAS = {"易": "易", "简单": "易", "容易": "易", "低": "易", "入门": "易", "基础": "易",
               "1": "易", "一": "易", "初级": "易",
               "中": "中", "中等": "中", "一般": "中", "适中": "中", "2": "中", "二": "中", "中级": "中",
               "难": "难", "较难": "难", "困难": "难", "高": "难", "3": "难", "三": "难", "高级": "难"}
LV_RANK = {"易": 1, "中": 2, "难": 3}

STATUS_ALIAS = {"未学": "未学", "没学": "未学", "未开始": "未学", "没开始": "未学", "未掌握": "未学",
                "0": "未学", "未": "未学", "新建": "未学", "还没学": "未学", "没学过": "未学",
                "未学习": "未学", "没学完": "未学", "未完成": "未学",
                "在学": "在学", "学习中": "在学", "学了": "在学", "学习": "在学", "进行中": "在学",
                "半会": "在学", "1": "在学", "复习中": "在学",
                "已掌握": "已掌握", "掌握": "已掌握", "已学": "已掌握", "已学会": "已掌握",
                "已完成": "已掌握", "学完": "已掌握", "会": "已掌握", "2": "已掌握"}
ST_RANK = {"在学": 0, "未学": 1, "已掌握": 2}
SPLIT = re.compile(r"[;；,，、|\n\r]+")
EMPTY = {"", "-", "—", "/", "无", "none", "None", "N/A", "na"}


# ---------- 小工具 ----------

def fmt(x, nd=0):
    try:
        return f"{float(x):,.{nd}f}"
    except (TypeError, ValueError):
        return str(x)


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = str(s)
    gap = max(0, n - dw(s))
    return (" " * gap + s) if right else (s + " " * gap)


def head_row(cols, widths):
    print("  ".join(pad(c, w) for c, w in zip(cols, widths)))
    print("  ".join("-" * w for w in widths))


def row_out(cells, widths, rights=None):
    rights = rights or [0] * len(cells)
    print("  ".join(pad(c, w, r) for c, w, r in zip(cells, widths, rights)))


def cell_text(v):
    if v is None:
        return ""
    if isinstance(v, float):
        if v.is_integer():
            return str(int(v))
        return ("%.6f" % v).rstrip("0").rstrip(".")
    return str(v).strip()


def key_of(s):
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", str(s or ""))).casefold()


def norm_head(s):
    t = unicodedata.normalize("NFKC", str(s or "")).strip().lower()
    t = re.sub(r"[（(].*?[）)]", "", t)
    t = re.sub(r"[\s\-_/·:：*]+", "", t)
    return t


# ---------- 读表 ----------

def read_grid(f):
    """返回 (rows, 工作表名)。.xlsx 取第一个有内容的表；.csv 认 utf-8-sig / gb18030。"""
    if f.suffix.lower() == ".csv":
        raw = f.read_bytes()
        text = None
        for enc in ("utf-8-sig", "gb18030", "utf-8"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                pass
        if text is None:
            text = raw.decode("utf-8", "replace")
        sample = text[:2000]
        delim = ","
        for d in ("\t", ";", "，"):
            if sample.count(d) > sample.count(delim):
                delim = d
        rows = [r for r in csv.reader(text.splitlines(), delimiter=delim)]
        rows = [[c.strip() for c in r] for r in rows]
        if not any(any(c for c in r) for r in rows):
            raise hk.UserError(f"{f.name} 是空文件，没有读到任何内容")
        return trim(rows), "(CSV)"

    from openpyxl import load_workbook
    wb = load_workbook(str(f), read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
            rows = trim(rows)
            if any(any(cell_text(c) for c in r) for r in rows):
                return rows, ws.title
    finally:
        wb.close()
    raise hk.UserError(f"{f.name} 里没有内容，每张表都是空的")


def trim(rows):
    out = []
    for r in rows:
        r = list(r)
        while r and cell_text(r[-1]) == "":
            r.pop()
        out.append(r)
    while out and not any(cell_text(c) for c in out[-1]):
        out.pop()
    return out


def map_fields(row):
    heads = [norm_head(c) for c in row]
    found, used = {}, set()
    for exact in (True, False):
        for f in FIELD_ORDER:
            if f in found:
                continue
            for j, h in enumerate(heads):
                if not h or j in used:
                    continue
                hit = (h in ALIAS[f]) if exact else any((a in h) for a in ALIAS[f])
                if hit:
                    found[f] = j
                    used.add(j)
                    break
    return found


def find_header(grid):
    """在前 12 行里找表头：必须认出「知识点」列。返回 (行下标, 列映射) 或 (None, {})。"""
    best = (None, {})
    for i, row in enumerate(grid[:12]):
        cols = map_fields(row)
        if "name" in cols:
            if len(cols) > len(best[1]):
                best = (i, cols)
            if len(cols) >= 3:
                break
    return best


def load_items(path):
    f = hk.need_file(str(path), ".xlsx", ".csv")
    grid, sheet = read_grid(f)
    if not grid:
        raise hk.UserError(f"{f.name} 是空表，先填几行知识点再跑")
    hi, cols = find_header(grid)
    if hi is None:
        seen = "、".join(x for x in (cell_text(c) for c in (grid[0] if grid else [])) if x) or "（空行）"
        raise hk.UserError(
            f"{f.name} 里找不到「知识点」列。表头第一行要写「知识点」（也认 知识项 / 节点），"
            f"其它列认：所属模块、前置知识点、难度、掌握状态、考核权重。\n"
            f"读到的第一行是：{seen}")
    if len(grid) <= hi + 1:
        raise hk.UserError(f"{f.name} 只有表头、没有数据行，先填知识点再跑")

    issues, items = [], []
    for r in range(hi + 1, len(grid)):
        row = grid[r]

        def get(k):
            j = cols.get(k)
            return cell_text(row[j]) if j is not None and j < len(row) else ""

        name = get("name")
        if not name:
            if any(cell_text(c) for c in row):
                issues.append(("提示", "空行", f"第 {r + 1} 行有内容但没有知识点名称，跳过"))
            continue
        raw_pre = get("prereq")
        pres, seen = [], set()
        for p in SPLIT.split(raw_pre):
            p = p.strip()
            if p in EMPTY:
                continue
            k = key_of(p)
            if k in seen:
                issues.append(("提示", "前置重复写", f"第 {r + 1} 行「{name}」的前置里「{p}」写了两次"))
                continue
            seen.add(k)
            pres.append(p)
        lv_raw, st_raw = get("level"), get("status")
        lv = norm_level(lv_raw)
        st = norm_status(st_raw)
        if lv_raw and lv is None:
            issues.append(("提示", "难度不认识", f"第 {r + 1} 行「{name}」的难度「{lv_raw}」认不出，按「中」算"))
            lv = "中"
        if st_raw and st is None:
            issues.append(("提示", "状态不认识", f"第 {r + 1} 行「{name}」的状态「{st_raw}」认不出，按「未学」算"))
            st = "未学"
        w = parse_weight(get("weight"), name, r + 1, issues)
        items.append({"name": name, "module": get("module").strip(), "prereqs": pres,
                      "level": lv or "中", "status": st or "未学", "weight": w, "row": r + 1})
    if not items:
        raise hk.UserError(f"{f.name} 表头下面一行数据都没有，先填知识点再跑")
    if len(items) > MAX_NODES:
        raise hk.UserError(f"这张表有 {len(items)} 个知识点，超过 {MAX_NODES} 个，先拆成几张表再做")
    return {"file": f, "sheet": sheet, "cols": cols, "items": items, "issues": issues,
            "header_row": hi + 1}


def norm_level(v):
    t = cell_text(v).strip()
    if not t:
        return ""
    return LEVEL_ALIAS.get(t) or LEVEL_ALIAS.get(t.lower())


def norm_status(v):
    t = cell_text(v).strip()
    if not t:
        return ""
    return STATUS_ALIAS.get(t) or STATUS_ALIAS.get(t.lower())


def parse_weight(v, name, row_no, issues):
    t = cell_text(v)
    if t in EMPTY:
        return 0.0
    pct = t.endswith("%") or t.endswith("％")
    t2 = t.replace("%", "").replace("％", "").replace(",", "").replace("，", "")
    try:
        x = float(t2)
    except ValueError:
        issues.append(("提示", "权重不是数字", f"第 {row_no} 行「{name}」的权重「{v}」不是数字，按 0 算"))
        return 0.0
    if x < 0:
        issues.append(("提示", "权重是负数", f"第 {row_no} 行「{name}」的权重是负数，按 0 算"))
        return 0.0
    return round(x / 100.0, 4) if pct else round(x, 4)


# ---------- 建图 ----------

def make_graph(d):
    """把表里的行变成节点和边，顺手记下问题。重的错误（重名）直接报，其余边丢掉并记问题。"""
    has_module = "module" in d["cols"]
    has_prereq = "prereq" in d["cols"]
    issues = list(d["issues"])

    mods = []
    for it in d["items"]:
        m = it["module"] if has_module else ""
        if m not in mods:
            mods.append(m)
    code_of, n = {}, 0
    if has_module:
        for m in mods:
            if m == "":
                code_of[m] = "M00"
            else:
                n += 1
                code_of[m] = f"M{n:02d}"
    else:
        code_of[""] = "K"

    nodes, by_key, dup = [], {}, []
    counters = defaultdict(int)
    for it in d["items"]:
        k = key_of(it["name"])
        if k in by_key:
            dup.append(f"第 {by_key[k]['row']} 行和第 {it['row']} 行都叫「{it['name']}」")
            issues.append(("错误", "重名节点",
                           f"「{it['name']}」出现了不止一次（第 {by_key[k]['row']} 行、第 {it['row']} 行），名字要唯一"))
            continue
        code = code_of[it["module"] if has_module else ""]
        counters[code] += 1
        nd = {"id": f"{code}-{counters[code]:03d}", "kind": "知识点", "name": it["name"],
              "module": it["module"] if has_module else "", "module_code": code,
              "level": it["level"], "status": it["status"], "weight": it["weight"],
              "prereqs": it["prereqs"], "row": it["row"]}
        nodes.append(nd)
        by_key[k] = nd

    if dup:
        raise hk.UserError("表里有重名的知识点，改表让名字唯一再跑：\n" + "\n".join("  · " + x for x in dup))

    module_nodes = []
    if has_module:
        for m in mods:
            module_nodes.append({"id": code_of[m], "kind": "模块", "name": m or "未分模块",
                                 "module": m, "module_code": code_of[m],
                                 "level": "", "status": "", "weight": 0.0,
                                 "prereqs": [], "row": 0})

    edges, seen = [], set()
    for nd in nodes:
        for raw in nd["prereqs"]:
            src = by_key.get(key_of(raw))
            if src is None:
                issues.append(("错误", "前置不存在",
                               f"第 {nd['row']} 行「{nd['name']}」的前置「{raw}」不在表里（要么改名，要么补上这个知识点）"))
                continue
            if src["id"] == nd["id"]:
                issues.append(("错误", "自环", f"第 {nd['row']} 行「{nd['name']}」把自己写成了前置"))
                continue
            ek = (src["id"], nd["id"], "前置")
            if ek in seen:
                issues.append(("警告", "重复边", f"「{src['name']}」→「{nd['name']}」这条前置关系重复了，只留一条"))
                continue
            seen.add(ek)
            edges.append({"source": src["id"], "target": nd["id"], "type": "前置"})
    if has_module:
        for nd in nodes:
            ek = (nd["module_code"], nd["id"], "包含")
            if ek not in seen:
                seen.add(ek)
                edges.append({"source": nd["module_code"], "target": nd["id"], "type": "包含"})

    g = analyze(module_nodes + nodes, edges, nodes, has_prereq)
    if not has_prereq:
        issues.append(("提示", "没有前置列",
                       "表里没有「前置知识点」列，只出包含关系（模块 → 知识点），学习路径排不出先后，"
                       "只按模块顺序和难度排"))
    for c in g["cycles"]:
        issues.append(("错误", "前置成环", f"{cycle_text(g, c)}（{len(c)} 个节点绕成一圈）"))
    for n in g["isolated"]:
        issues.append(("警告", "孤立点",
                       f"「{n['name']}」（{n['id']}，第 {n['row']} 行）既没有前置，也没有别的知识点拿它当前置"))
    g.update({"issues": issues, "has_module": has_module, "has_prereq": has_prereq,
              "file": d["file"], "sheet": d["sheet"], "cols": d["cols"],
              "header_row": d["header_row"], "module_nodes": module_nodes})
    return g


def analyze(all_nodes, edges, kp_nodes, has_prereq):
    """算入度/出度、找环、分层、找孤立点、算覆盖率。入度/出度只数「前置」关系。"""
    pre = [e for e in edges if e["type"] == "前置"]
    indeg = {n["id"]: 0 for n in all_nodes}
    outdeg = {n["id"]: 0 for n in all_nodes}
    adj = {n["id"]: [] for n in all_nodes}
    for e in pre:
        adj[e["source"]].append(e["target"])
        outdeg[e["source"]] += 1
        indeg[e["target"]] += 1

    cycles = find_cycles(kp_nodes, adj)
    in_cycle = {x for c in cycles for x in c}
    level, _ = topo_levels(kp_nodes, pre, in_cycle)

    isolated = []
    if has_prereq:
        for n in kp_nodes:
            if indeg[n["id"]] == 0 and outdeg[n["id"]] == 0:
                isolated.append(n)

    covered = [n for n in kp_nodes if indeg[n["id"]] or outdeg[n["id"]]]
    cover_rate = round(len(covered) / len(kp_nodes), 4) if kp_nodes else 0.0
    lv_count = defaultdict(int)
    for n in kp_nodes:
        if n["id"] in in_cycle or level.get(n["id"]) is None:
            lv_count["—"] += 1
        else:
            lv_count[level[n["id"]]] += 1

    return {"nodes": all_nodes, "kp": kp_nodes, "edges": edges, "pre_edges": pre,
            "indeg": indeg, "outdeg": outdeg, "level": level, "cycles": cycles,
            "in_cycle": in_cycle, "isolated": isolated, "covered": len(covered),
            "cover_rate": cover_rate, "level_count": dict(sorted(
                lv_count.items(), key=lambda kv: (isinstance(kv[0], str), kv[0])))}


def find_cycles(kp_nodes, adj):
    """DFS 找环，每个环一次；环按表里的先后顺序摆好（从最早出现的那个节点起）。"""
    row_of = {n["id"]: n["row"] for n in kp_nodes}
    color, cycles, seen = {}, [], set()
    for n in kp_nodes:
        s = n["id"]
        if color.get(s, 0):
            continue
        color[s] = 1
        path = [s]
        stack = [(s, iter(adj[s]))]
        while stack:
            u, it = stack[-1]
            v = next(it, None)
            if v is None:
                color[u] = 2
                stack.pop()
                path.pop()
                continue
            c = color.get(v, 0)
            if c == 1:
                cyc = path[path.index(v):]
                k = frozenset(cyc)
                if k not in seen:
                    seen.add(k)
                    i = min(range(len(cyc)), key=lambda j: row_of.get(cyc[j], 10 ** 9))
                    cycles.append(cyc[i:] + cyc[:i])
            elif c == 0:
                color[v] = 1
                path.append(v)
                stack.append((v, iter(adj[v])))
    return cycles


def topo_levels(all_nodes, pre_edges, in_cycle):
    """Kahn 拓扑：没有前置的是 L1，其余是「前置里最大的层级 + 1」。环上和环下游的给 None。"""
    ids = [n["id"] for n in all_nodes if n["id"] not in in_cycle]
    idset = set(ids)
    ins = {i: 0 for i in ids}
    outs = {i: [] for i in ids}
    for e in pre_edges:
        s, t = e["source"], e["target"]
        if s in idset and t in idset:
            outs[s].append(t)
            ins[t] += 1
    level = {i: 1 for i in ids}
    q = deque(sorted(i for i in ids if ins[i] == 0))
    order = []
    while q:
        u = q.popleft()
        order.append(u)
        for v in outs[u]:
            if level[u] + 1 > level[v]:
                level[v] = level[u] + 1
            ins[v] -= 1
            if ins[v] == 0:
                q.append(v)
    left = [i for i in ids if i not in set(order)]
    for i in left:
        level[i] = None
    return level, order


def name_of(g, nid):
    for n in g["nodes"]:
        if n["id"] == nid:
            return n["name"]
    return nid


def cycle_text(g, cyc):
    names = [name_of(g, x) for x in cyc]
    return " → ".join(names + [names[0]])


def grade(g):
    """把问题排好序，返回 [(级别, 类型, 说明)]。"""
    return sorted(g["issues"], key=lambda x: (LV_ORDER.get(x[0], 9), x[1], x[2]))


def print_issues(g, limit=20):
    rows = grade(g)
    if not rows:
        print("  ✔ 没查出问题：前置都在、没有环、没有孤立点。")
        return
    cnt = defaultdict(int)
    for lv, _, _ in rows:
        cnt[lv] += 1
    print("  共 {} 处（错误 {}、警告 {}、提示 {}）".format(
        len(rows), cnt.get("错误", 0), cnt.get("警告", 0), cnt.get("提示", 0)))
    for lv, kind, detail in rows[:limit]:
        mark = {"错误": "✘", "警告": "⚠", "提示": "·"}[lv]
        print(f"  {mark} {kind}：{detail}")
    if len(rows) > limit:
        print(f"  ……还有 {len(rows) - limit} 处，全在《图谱分析.xlsx》的「环和孤立点」页里。")


# ---------- 学习路径 ----------

def plan_path(g):
    """拓扑序 + 难度 + 掌握状态：层级小的先学，同层「在学」优先、难度低的先学；已掌握的跳过。"""
    kp = g["kp"]
    lv = g["level"]
    pend = [n for n in kp if n["status"] != "已掌握" and lv.get(n["id"]) is not None]
    pend.sort(key=lambda n: (lv[n["id"]], ST_RANK[n["status"]], LV_RANK[n["level"]],
                             -n["weight"], n["row"]))
    done = [n for n in kp if n["status"] == "已掌握"]
    stages = []
    if pend:
        third = max(1, math.ceil(len(pend) / 3.0))
        for i, n in enumerate(pend, 1):
            stages.append("打基础" if i <= third else ("进阶" if i <= 2 * third else "冲刺"))
    rows = []
    for i, (n, st) in enumerate(zip(pend, stages), 1):
        rows.append({"seq": i, "stage": st, "level": lv[n["id"]], "name": n["name"],
                     "module": n["module"] or "—", "level_name": n["level"], "status": n["status"],
                     "pre": g["indeg"][n["id"]], "id": n["id"], "weight": n["weight"]})
    stage_count = defaultdict(int)
    for st in stages:
        stage_count[st] += 1
    return {"rows": rows, "pending": len(pend), "done": len(done),
            "stage_count": dict(stage_count), "stage_total": len(pend)}


# ---------- 命令 ----------

def load_any(path):
    d = load_items(path)
    return make_graph(d)


def summarize(g):
    kp = g["kp"]
    mods = len([n for n in g["module_nodes"] if n["module"]])
    lv = [v for v in g["level"].values() if isinstance(v, int)]
    print(f"  认出列：{'、'.join(FIELD_CN[k] for k in FIELD_ORDER if k in g['cols'])}")
    print(f"  知识点 {len(kp)} 个，模块 {mods} 个，前置关系 {len(g['pre_edges'])} 条，"
          f"包含关系 {len(g['edges']) - len(g['pre_edges'])} 条")
    lv_text = f"层级 {max(lv)} 层" if lv else "层级算不出来（有前置成环）"
    print(f"  {lv_text}，覆盖率 {g['cover_rate'] * 100:.1f}%"
          f"（{g['covered']}/{len(kp)} 个知识点有前置或后继）")


def cmd_check(a):
    if not a.file and not (Path.cwd() / "知识点示例.xlsx").is_file():
        return self_test()
    a.file = resolve_file(a)
    g = load_any(a.file)
    print(f"检查 {Path(a.file).name}（工作表：{g['sheet']}）\n")
    summarize(g)
    print()
    print_issues(g, limit=50)
    print()
    errs = sum(1 for lv, _, _ in g["issues"] if lv == "错误")
    warns = sum(1 for lv, _, _ in g["issues"] if lv == "警告")
    tips = sum(1 for lv, _, _ in g["issues"] if lv == "提示")
    if errs:
        print(f"结论：{errs} 处错误要先改（前置不存在、成环、自环、重名都算错误），改完再 build。")
        return 2
    if warns:
        print(f"结论：没有错误，{warns} 处警告（孤立点、重复边）不影响出图，build 会照做。")
        return 0
    if tips:
        print(f"结论：没有错误和警告，{tips} 条提示只是名字没认出来、权重不是数字这类小事，可以直接 build。")
        return 0
    print("结论：表是干净的，直接 build。")
    return 0


def cmd_build(a):
    a.file = resolve_file(a)
    g = load_any(a.file)
    print("知识图谱制作（本机算，不联网、不上传）\n")
    print(f"【读表】{g['file'].name}")
    summarize(g)

    print("\n【校验】")
    print_issues(g)
    if g["cycles"]:
        lines = []
        for c in g["cycles"]:
            lines.append(f"  · {cycle_text(g, c)}（{len(c)} 个节点）")
        raise hk.UserError(
            f"前置关系里有 {len(g['cycles'])} 个环，环上节点绕成一圈，排不出先后顺序，学习路径先不出。\n"
            + "\n".join(lines)
            + "\n改法：环上至少有一条前置是写错的，把其中一个节点的这条前置删掉或换成别的"
              "（常见是「A 需要 B、B 又需要 A」的互指），改完重新 build。")

    d = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_n = hk.new_path(d / "知识图谱节点.csv")
    out_e = hk.new_path(d / "知识图谱关系.csv")
    out_x = hk.new_path(d / "图谱分析.xlsx")
    out_d = hk.new_path(d / "学习路径.docx")

    plan = plan_path(g)
    write_nodes_csv(out_n, g)
    write_edges_csv(out_e, g)
    write_xlsx(out_x, g, plan)
    docx_path(out_d, g, plan)

    print("\n【图谱】")
    print(f"  节点 {len(g['nodes'])} 个（知识点 {len(g['kp'])} + 模块 {len(g['module_nodes'])}），"
          f"关系 {len(g['edges'])} 条（前置 {len(g['pre_edges'])}、包含 {len(g['edges']) - len(g['pre_edges'])}）")
    dist = "、".join(f"L{k} {v} 个" for k, v in
                     sorted((k, v) for k, v in g["level_count"].items() if isinstance(k, int)))
    print("  层级分布：" + (dist or "—"))
    done = sum(1 for n in g["kp"] if n["status"] == "已掌握")
    print(f"  掌握进度：已掌握 {done}/{len(g['kp'])}（{done / len(g['kp']) * 100:.0f}%），"
          f"在学 {sum(1 for n in g['kp'] if n['status'] == '在学')}，"
          f"未学 {sum(1 for n in g['kp'] if n['status'] == '未学')}")

    print(f"\n【学习路径】未学 {plan['pending']} 个（已掌握 {plan['done']} 个跳过），"
          f"前 {min(a.top, len(plan['rows']))} 个：")
    if plan["rows"]:
        widths = [4, 8, 6, 26, 22, 6, 8, 6]
        head_row(["#", "阶段", "层级", "知识点", "模块", "难度", "状态", "前置"], widths)
        for r in plan["rows"][:a.top]:
            row_out([r["seq"], r["stage"], "L%d" % r["level"], r["name"], r["module"],
                     r["level_name"], r["status"], r["pre"]], widths, [1, 0, 0, 0, 0, 0, 0, 1])
        print("  阶段节点数：" + "、".join(f"{k} {v} 个" for k, v in
                                     ((s, plan["stage_count"].get(s, 0)) for s in STAGES)))
    else:
        print("  没有待学的节点（全部已掌握，或前置没写全）。")

    print(f"\n已存：{out_n}")
    print(f"已存：{out_e}")
    print(f"已存：{out_x}")
    print(f"已存：{out_d}")
    print("\n怎么用：节点/关系 CSV 直接拖进 Gephi（文件→导入表格），或 Cytoscape 的 File→Import→Network from Table；"
          "neo4j 用 LOAD CSV 读，source/target/type 三个列名就是它要的。")
    return 0


def write_nodes_csv(out, g):
    with open(out, "w", encoding="utf-8-sig", newline="") as fp:
        w = csv.writer(fp)
        w.writerow(["ID", "类型", "名称", "模块", "难度", "状态", "权重", "层级", "入度", "出度"])
        for n in g["module_nodes"]:
            w.writerow([n["id"], "模块", n["name"], n["module"], "", "", "",
                        0, 0, len([e for e in g["edges"]
                                   if e["source"] == n["id"] and e["type"] == "包含"])])
        for n in g["kp"]:
            lv = g["level"].get(n["id"])
            w.writerow([n["id"], "知识点", n["name"], n["module"], n["level"], n["status"],
                        num(n["weight"]), "" if lv is None else lv,
                        g["indeg"][n["id"]], g["outdeg"][n["id"]]])


def write_edges_csv(out, g):
    with open(out, "w", encoding="utf-8-sig", newline="") as fp:
        w = csv.writer(fp)
        w.writerow(["source", "target", "type"])
        for e in g["pre_edges"]:
            w.writerow([e["source"], e["target"], "前置"])
        for e in g["edges"]:
            if e["type"] == "包含":
                w.writerow([e["source"], e["target"], "包含"])


def num(x):
    try:
        x = float(x)
    except (TypeError, ValueError):
        return x
    return int(x) if x.is_integer() else round(x, 4)


def module_rows(g):
    """按模块统计：知识点数、权重、覆盖率、掌握率。"""
    out = []
    for m in g["module_nodes"]:
        kps = [n for n in g["kp"] if n["module_code"] == m["id"]]
        if not kps:
            continue
        wsum = sum(n["weight"] for n in kps)
        cov = sum(1 for n in kps if g["indeg"][n["id"]] or g["outdeg"][n["id"]])
        done = sum(1 for n in kps if n["status"] == "已掌握")
        ing = sum(1 for n in kps if n["status"] == "在学")
        lvs = [g["level"][n["id"]] for n in kps if isinstance(g["level"].get(n["id"]), int)]
        out.append({"module": m["name"], "code": m["id"], "n": len(kps), "weight": wsum,
                    "cover": cov, "cover_rate": round(cov / len(kps), 4),
                    "done": done, "doing": ing, "rate": round(done / len(kps), 4),
                    "max_level": max(lvs) if lvs else 0,
                    "avg_in": round(sum(g["indeg"][n["id"]] for n in kps) / len(kps), 2)})
    total = sum(r["weight"] for r in out) or 1.0
    for r in out:
        r["wshare"] = round(r["weight"] / total, 4)
    return out


def write_xlsx(out, g, plan):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    bold = Font(bold=True)
    fill = PatternFill("solid", fgColor="DCE6F1")
    warn = Font(color="C00000", bold=True)

    def head(ws, row, cols, widths):
        for j, (c, w) in enumerate(zip(cols, widths), 1):
            cell = ws.cell(row, j, c)
            cell.font = bold
            cell.fill = fill
            cell.alignment = Alignment(horizontal="center", wrap_text=True)
            ws.column_dimensions[get_column_letter(j)].width = w

    kp = g["kp"]
    done = sum(1 for n in kp if n["status"] == "已掌握")
    doing = sum(1 for n in kp if n["status"] == "在学")

    # 1 总览
    ws = wb.active
    ws.title = "总览"
    ws["A1"] = "知识图谱分析"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = f"数据来源：{g['file'].name}（工作表 {g['sheet']}），表头在第 {g['header_row']} 行"
    ws["A2"].font = Font(size=9, color="808080")
    rows = [
        ("知识点", len(kp)), ("模块", len([m for m in g['module_nodes'] if m['module']])),
        ("节点合计", len(g["nodes"])), ("前置关系", len(g["pre_edges"])),
        ("包含关系", len(g["edges"]) - len(g["pre_edges"])),
        ("层级数", max([v for v in g["level"].values() if isinstance(v, int)] or [0])),
        ("有前置或后继的知识点", g["covered"]), ("覆盖率", g["cover_rate"]),
        ("已掌握", done), ("在学", doing), ("未学", len(kp) - done - doing),
        ("已掌握比例", round(done / len(kp), 4) if kp else 0),
        ("环", len(g["cycles"])), ("孤立点", len(g["isolated"])),
        ("问题合计", len(g["issues"])),
    ]
    for i, (k, v) in enumerate(rows, 4):
        ws.cell(i, 1, k).font = bold
        c = ws.cell(i, 2, v)
        if k in ("覆盖率", "已掌握比例"):
            c.number_format = "0.0%"
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 14

    # 2 层级分布
    ws = wb.create_sheet("层级分布")
    head(ws, 1, ["层级", "节点数", "占比", "已掌握", "掌握率", "该层知识点"], [8, 10, 10, 10, 10, 90])
    cnt = defaultdict(int)
    for n in kp:
        lv = g["level"].get(n["id"])
        cnt[lv if isinstance(lv, int) else "—"] += 1
    i = 2
    for lv in sorted([k for k in cnt if isinstance(k, int)]) + (["—"] if "—" in cnt else []):
        ns = [n for n in kp if (g["level"].get(n["id"]) if isinstance(g["level"].get(n["id"]), int) else "—") == lv]
        dn = sum(1 for n in ns if n["status"] == "已掌握")
        for j, v in enumerate([f"L{lv}" if isinstance(lv, int) else "—（环/环下游）", len(ns),
                               round(len(ns) / len(kp), 4) if kp else 0, dn,
                               round(dn / len(ns), 4) if ns else 0,
                               "、".join(n["name"] for n in ns)], 1):
            c = ws.cell(i, j, v)
            if j in (3, 5):
                c.number_format = "0.0%"
            if j == 6:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        i += 1
    ws.cell(i + 1, 1, "口径：没有前置的是 L1，其余层级 = 前置里最大的层级 + 1（按拓扑序算）。")

    # 3 环和孤立点
    ws = wb.create_sheet("环和孤立点")
    head(ws, 1, ["类型", "级别", "说明", "涉及节点"], [14, 8, 70, 26])
    i = 2
    for c in g["cycles"]:
        ws.cell(i, 1, "前置成环")
        ws.cell(i, 2, "错误").font = warn
        ws.cell(i, 3, cycle_text(g, c))
        ws.cell(i, 4, "、".join(c))
        i += 1
    for n in g["isolated"]:
        ws.cell(i, 1, "孤立点")
        ws.cell(i, 2, "警告")
        ws.cell(i, 3, f"「{n['name']}」既没有前置，也没有别的知识点拿它当前置——挂不上图谱，"
                      f"要么补上前置，要么确认它是一个独立主题")
        ws.cell(i, 4, n["id"])
        i += 1
    for lv, kind, detail in grade(g):
        if kind in ("前置成环", "孤立点"):
            continue
        ws.cell(i, 1, kind)
        c = ws.cell(i, 2, lv)
        if lv == "错误":
            c.font = warn
        ws.cell(i, 3, detail)
        i += 1
    if i == 2:
        ws.cell(2, 1, "—")
        ws.cell(2, 3, "没有环，也没有孤立点。")
    ws.freeze_panes = "A2"

    # 4 模块覆盖
    ws = wb.create_sheet("模块覆盖")
    head(ws, 1, ["模块", "编号", "知识点", "权重合计", "权重占比", "有前置或后继", "覆盖率",
                 "平均入度", "最高层级"], [26, 8, 9, 11, 10, 14, 10, 10, 10])
    for i, r in enumerate(module_rows(g), 2):
        for j, v in enumerate([r["module"], r["code"], r["n"], num(r["weight"]), r["wshare"],
                               r["cover"], r["cover_rate"], r["avg_in"], r["max_level"]], 1):
            c = ws.cell(i, j, v)
            if j in (5, 7):
                c.number_format = "0.0%"
    ws.freeze_panes = "A2"

    # 5 掌握进度
    ws = wb.create_sheet("掌握进度")
    ws["A1"] = "掌握进度"
    ws["A1"].font = Font(bold=True, size=13)
    head(ws, 3, ["范围", "知识点", "已掌握", "在学", "未学", "已掌握比例"], [26, 10, 10, 10, 10, 12])
    i = 4
    for label, ns in ([("全部", kp)] + [(r["module"], [n for n in kp if n["module_code"] == r["code"]])
                                        for r in module_rows(g)]):
        dn = sum(1 for n in ns if n["status"] == "已掌握")
        dg = sum(1 for n in ns if n["status"] == "在学")
        for j, v in enumerate([label, len(ns), dn, dg, len(ns) - dn - dg,
                               round(dn / len(ns), 4) if ns else 0], 1):
            c = ws.cell(i, j, v)
            if j == 6:
                c.number_format = "0.0%"
        i += 1
    i += 1
    ws.cell(i, 1, "按难度").font = bold
    i += 1
    head(ws, i, ["难度", "知识点", "已掌握", "在学", "未学", "已掌握比例"], [26, 10, 10, 10, 10, 12])
    i += 1
    for lv in ("易", "中", "难"):
        ns = [n for n in kp if n["level"] == lv]
        if not ns:
            continue
        dn = sum(1 for n in ns if n["status"] == "已掌握")
        dg = sum(1 for n in ns if n["status"] == "在学")
        for j, v in enumerate([lv, len(ns), dn, dg, len(ns) - dn - dg, round(dn / len(ns), 4)], 1):
            c = ws.cell(i, j, v)
            if j == 6:
                c.number_format = "0.0%"
        i += 1
    ws.cell(i + 1, 1, "已掌握比例 = 已掌握 / 该范围内知识点数；考核权重不参与掌握率。")
    wb.save(str(out))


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

    def table(self, head, rows, widths, size=9.5):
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


def docx_path(out, g, plan):
    d = Doc()
    kp = g["kp"]
    done = sum(1 for n in kp if n["status"] == "已掌握")
    d.p("知识图谱与学习路径", 20, "黑体", True, center=True, after=2)
    d.p(f"{g['file'].name}　｜　知识点 {len(kp)} 个　｜　已掌握 {done} 个　｜　本机生成，不联网、不上传",
        9.5, color=(110, 110, 110), center=True, after=10)

    d.h("一、图谱概览")
    d.table(["项目", "数值", "说明"], [
        ["知识点", str(len(kp)), "表里每个不重名的知识点算一个节点"],
        ["模块", str(len([m for m in g['module_nodes'] if m['module']])), "所属模块算一个容器节点，用「包含」关系连到它的知识点"],
        ["前置关系", str(len(g["pre_edges"])), "A 是 B 的前置，就有一条 A → B 的边"],
        ["包含关系", str(len(g["edges"]) - len(g["pre_edges"])), "模块 → 知识点"],
        ["层级", str(max([v for v in g["level"].values() if isinstance(v, int)] or [0])), "按拓扑序分层，没有前置的是 L1"],
        ["覆盖率", f"{g['cover_rate'] * 100:.1f}%", f"{g['covered']}/{len(kp)} 个知识点至少有一条前置关系"],
        ["已掌握", f"{done}/{len(kp)}", f"已掌握比例 {done / len(kp) * 100:.1f}%"],
        ["校验问题", str(len(g["issues"])), "错误、警告、提示合计；环和孤立点明细见表"],
    ], [4.0, 4.4, 7.6])
    d.hint("入度 = 它有几个前置；出度 = 它被多少个知识点当前置。模块节点的入度按「包含」关系算。")

    d.h("二、层级分布")
    d.p("层级按拓扑序算：没有前置的是 L1，其余「前置里最大的层级 + 1」。同层之内没有先后要求，"
        "可以并行学；跨层必须从低往高学。", after=4)
    cnt = defaultdict(int)
    for n in kp:
        lv = g["level"].get(n["id"])
        cnt[lv if isinstance(lv, int) else "—"] += 1
    rows = []
    for lv in sorted([k for k in cnt if isinstance(k, int)]):
        ns = [n for n in kp if g["level"].get(n["id"]) == lv]
        rows.append([f"L{lv}", str(len(ns)), "、".join(n["name"] for n in ns)[:200]])
    if "—" in cnt:
        rows.append(["—", str(cnt["—"]), "环上或环下游的节点，层级算不出来"])
    d.table(["层级", "节点数", "这一层有哪些知识点"], rows, [2.0, 2.2, 11.8], 8.5)

    d.h("三、学习路径（前 20 个）")
    d.p(f"排法：先按层级从低到高；同一层里「在学」的排前面，其次按难度从易到难，再按考核权重从高到低。"
        f"已经标成「已掌握」的 {plan['done']} 个不再进路径，但它们的后继照常排。"
        f"待学 {plan['pending']} 个，下面列前 {min(20, len(plan['rows']))} 个。", after=4)
    if plan["rows"]:
        rows = [[str(r["seq"]), r["stage"], f"L{r['level']}", r["name"], r["module"],
                 r["level_name"], r["status"], str(r["pre"])] for r in plan["rows"][:20]]
        d.table(["序", "阶段", "层级", "知识点", "模块", "难度", "状态", "前置数"], rows,
                [1.0, 1.5, 1.1, 4.8, 3.2, 1.1, 1.4, 1.4], 8.5)
        d.hint("阶段按路径位置三等分：前 1/3 打基础、中间 1/3 进阶、后 1/3 冲刺；不是按周次或学期折算。")
        d.p("阶段小结：" + "、".join(f"{s} {plan['stage_count'].get(s, 0)} 个" for s in STAGES)
            + f"（共 {plan['stage_total']} 个待学节点）。", after=4)
    else:
        d.p("没有待学的节点：要么全部已掌握，要么表里没填前置、排不出先后。", bold=True)

    d.h("四、模块进度")
    rows = [[r["module"], str(r["n"]), f"{r['weight']:g}", f"{r['wshare'] * 100:.1f}%",
             f"{r['cover_rate'] * 100:.1f}%", f"{r['done']}/{r['n']}",
             f"{r['rate'] * 100:.0f}%", str(r["max_level"])] for r in module_rows(g)]
    d.table(["模块", "知识点", "权重合计", "权重占比", "覆盖率", "已掌握", "掌握率", "最高层"], rows,
            [4.4, 1.7, 2.0, 2.0, 1.8, 1.8, 1.6, 1.5], 8.5)
    d.hint("覆盖率 = 该模块里有前置或后继的知识点比例；覆盖率低的模块，前置关系多半没写全。")

    issues = grade(g)
    if issues:
        d.h("五、校验结果")
        rows = [[lv, k, t] for lv, k, t in issues[:40]]
        d.table(["级别", "类型", "说明"], rows, [1.6, 3.0, 11.4], 8.5)
        if len(issues) > 40:
            d.hint(f"只列了前 40 条，其余 {len(issues) - 40} 条见《图谱分析.xlsx》。")
    else:
        d.h("五、校验结果")
        d.p("没有查出问题：前置都在、没有环、没有孤立点。")

    d.h("六、怎么用这份路径")
    d.p("1. 路径只按表里的前置关系排。没写进「前置知识点」的关系，图谱不知道，所以表越全，路径越准。", after=3)
    d.p("2. 同一层可以并行学，跨层必须按顺序；时间紧的时候优先学「出度高」的节点——它是后面很多知识点的门槛。", after=3)
    d.p("3. 学完一个就把它改成「已掌握」，下次重跑路径会自动跳过，后面的节点前移。", after=3)
    d.p("4. 有环的时候不排路径：环上至少有一条前置写错了，先改表。常见是「A 需要 B、B 又需要 A」的互指。", after=3)
    d.p("5. 想改图的样子（布局、配色、节点大小），把两张 CSV 导进 Gephi 或 Cytoscape；"
        "要做汇报 PPT、画示意图，转到 hopkit-infographic / hopkit-report-ppt。", after=3)

    d.hint("节点表：知识图谱节点.csv（ID、类型、名称、模块、难度、状态、权重、层级、入度、出度）；"
           "关系表：知识图谱关系.csv（source、target、type，type 是「前置」或「包含」）。"
           "两个都是 UTF-8 带 BOM，Excel 和 Gephi 都不会乱码。")
    d.save(out)


# ---------- 自检 ----------

def self_test(final=True):
    """不带文件：拿几个手搭的图测引擎（分层、找环、孤立点、路径）。"""
    print("引擎自检（不读表，手搭几个小图测算法）\n")
    bad = 0

    def mk(names, pres, status=None):
        items = []
        for i, n in enumerate(names):
            items.append({"name": n, "module": "M", "prereqs": pres.get(n, []),
                          "level": "中", "status": (status or {}).get(n, "未学"), "weight": 1.0,
                          "row": i + 2})
        d = {"cols": {"name": 0, "module": 1, "prereq": 2}, "items": items, "issues": [],
             "file": Path("-"), "sheet": "-", "header_row": 1}
        return make_graph(d)

    g = mk(["A", "B", "C", "D"], {"B": ["A"], "C": ["A"], "D": ["B", "C"]})
    lv = g["level"]
    want = {"M01-001": 1, "M01-002": 2, "M01-003": 2, "M01-004": 3}
    for k, v in want.items():
        if lv.get(k) != v:
            print(f"  ✘ 分层不对：{k} 应是 L{v}，算得 {lv.get(k)}")
            bad += 1

    g = mk(["A", "B", "C"], {"B": ["A"], "C": ["B"], "A": ["C"]})
    if not g["cycles"] or len(g["cycles"][0]) != 3:
        print(f"  ✘ 找环不对：{g['cycles']}")
        bad += 1
    elif g["level"].get("M01-001") is not None:
        print("  ✘ 环上的节点不该有层级")
        bad += 1

    g = mk(["A", "B", "C"], {"B": ["A"]})
    iso = [n["name"] for n in g["isolated"]]
    if iso != ["C"]:
        print(f"  ✘ 孤立点不对：{iso}（应只认出 C）")
        bad += 1

    g = mk(["A", "B", "C", "D"], {"B": ["A"], "C": ["B"], "D": ["C"]})
    g["kp"][0]["status"] = "已掌握"
    p = plan_path(g)
    if [r["name"] for r in p["rows"]] != ["B", "C", "D"] or p["done"] != 1:
        print(f"  ✘ 路径不对：{[r['name'] for r in p['rows']]}")
        bad += 1

    g = mk(["A", "B"], {"B": ["A", "A"]})
    dup = [x for x in g["issues"] if x[1] == "重复边"]
    if len(dup) != 1:
        print(f"  ✘ 同一条前置写两遍没被认成重复边：{g['issues']}")
        bad += 1

    g = mk(["A", "B"], {"B": ["不存在的"]})
    miss = [x for x in g["issues"] if x[1] == "前置不存在"]
    if len(miss) != 1:
        print("  ✘ 前置不存在没被认出来")
        bad += 1

    try:
        mk(["A", "A"], {})
        print("  ✘ 重名节点应该直接报错")
        bad += 1
    except hk.UserError:
        pass

    if bad:
        print(f"\n结论：{bad} 项不对，先别用。")
        return 2
    print("  ✔ 分层、找环、孤立点、路径跳过已掌握、重复前置、前置不存在、重名 全部对得上")
    if final:
        print("结论：引擎正常，可以 check / build。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "知识点示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "知识点"
    ws["A1"] = "示例：数据分析入门的知识点表（40 多条，故意留了 3 处问题，见「填表说明」页）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["知识点", "所属模块", "前置知识点", "难度", "掌握状态", "考核权重"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(SAMPLE, 3):
        for j, v in enumerate(row, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([24, 18, 30, 8, 10, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"

    ws2 = wb.create_sheet("填表说明")
    for i, t in enumerate([
        "这张表是示例，数字和模块都是编的，只用来试 check / build。",
        "知识点：必填，名字要唯一；重名会被当成错误。",
        "所属模块：可空，空了归到「未分模块」；每个模块会生成一个容器节点，用「包含」关系连到它的知识点。",
        "前置知识点：多个用分号隔开，写的是别的知识点的名字；没写的按「没有前置」算。",
        "难度：易 / 中 / 难；掌握状态：未学 / 在学 / 已掌握；考核权重：数字，写 10% 也行（按 0.1 算）。",
        "",
        "刻意留的 3 处问题：",
        "1）第 23 行「大数据量取数」的前置写了「SQL 调优」，表里没有这个知识点。",
        "2）第 37 行「回归分析」的前置写了「模型评估指标」，而「模型评估指标」又前置「评分模型」、「评分模型」前置「回归分析」，绕成一个环。",
        "3）「数据伦理与合规」没有前置，也没有任何知识点拿它当前置，是个孤立点。",
        "",
        "先跑 check 看这三处怎么被分级报出来；build 会先报环并停下。",
        "把环上的一条前置删掉、把「SQL 调优」换成一个真实的知识点，再 build 就出全套产物。",
    ], 1):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 96
    wb.save(str(out))

    print(f"已存：{out}")
    print(f"{len(SAMPLE)} 个知识点，5 个模块，故意留了 3 处问题：")
    print("  · 前置不存在：「大数据量取数」的前置写了「SQL 调优」，表里没这个知识点")
    print("  · 前置成环：回归分析 → 评分模型 → 模型评估指标 → 回归分析")
    print("  · 孤立点：「数据伦理与合规」没有前置，也没人拿它当前置")
    print("\n接着跑：check 知识点示例.xlsx　（build 会先报环停下，这是故意的）")
    return 0


SAMPLE = [
    # 模块一 基础认知
    ("数据分析是什么", "模块一 基础认知", "", "易", "已掌握", 5),
    ("数据与信息的区别", "模块一 基础认知", "数据分析是什么", "易", "已掌握", 3),
    ("业务问题的拆解", "模块一 基础认知", "数据分析是什么", "中", "已掌握", 8),
    ("指标与口径", "模块一 基础认知", "业务问题的拆解", "中", "在学", 8),
    ("常见分析框架", "模块一 基础认知", "业务问题的拆解", "中", "未学", 5),
    ("描述性统计", "模块一 基础认知", "", "易", "在学", 6),
    ("数据分层思维", "模块一 基础认知", "数据与信息的区别", "中", "未学", 3),
    ("数据伦理与合规", "模块一 基础认知", "", "易", "未学", 2),
    ("分析报告的结构", "模块一 基础认知", "指标与口径", "中", "未学", 5),
    ("数据敏感度分级", "模块一 基础认知", "数据分层思维", "中", "未学", 2),
    # 模块二 数据处理
    ("Excel 基础操作", "模块二 数据处理", "", "易", "已掌握", 4),
    ("数据清洗", "模块二 数据处理", "Excel 基础操作", "易", "在学", 8),
    ("缺失值处理", "模块二 数据处理", "数据清洗", "中", "未学", 5),
    ("异常值识别", "模块二 数据处理", "数据清洗", "中", "未学", 5),
    ("数据去重与合并", "模块二 数据处理", "数据清洗", "易", "未学", 3),
    ("数据透视表", "模块二 数据处理", "Excel 基础操作", "易", "已掌握", 5),
    ("常用函数与查找", "模块二 数据处理", "Excel 基础操作", "易", "在学", 4),
    ("表格结构与命名规范", "模块二 数据处理", "Excel 基础操作", "易", "未学", 2),
    ("SQL 入门查询", "模块二 数据处理", "数据清洗", "中", "未学", 6),
    ("SQL 聚合与分组", "模块二 数据处理", "SQL 入门查询", "中", "未学", 6),
    ("SQL 多表关联", "模块二 数据处理", "SQL 聚合与分组", "难", "未学", 6),
    ("大数据量取数", "模块二 数据处理", "SQL 入门查询;SQL 调优", "难", "未学", 3),
    # 模块三 数据可视化
    ("图表选型", "模块三 数据可视化", "描述性统计", "易", "未学", 5),
    ("柱状图与条形图", "模块三 数据可视化", "图表选型", "易", "未学", 3),
    ("折线图与趋势", "模块三 数据可视化", "图表选型", "易", "未学", 3),
    ("饼图与占比表达", "模块三 数据可视化", "图表选型", "易", "未学", 2),
    ("散点图与相关性", "模块三 数据可视化", "图表选型;描述性统计", "中", "未学", 4),
    ("配色与可读性", "模块三 数据可视化", "图表选型", "易", "未学", 3),
    ("看板设计", "模块三 数据可视化", "数据透视表;配色与可读性", "难", "未学", 6),
    ("图表误用识别", "模块三 数据可视化", "饼图与占比表达", "中", "未学", 3),
    ("数据故事线", "模块三 数据可视化", "看板设计;分析报告的结构", "难", "未学", 6),
    # 模块四 统计与建模
    ("概率与分布", "模块四 统计与建模", "描述性统计", "中", "未学", 4),
    ("抽样与偏差", "模块四 统计与建模", "概率与分布", "中", "未学", 4),
    ("假设检验", "模块四 统计与建模", "抽样与偏差", "难", "未学", 6),
    ("相关与因果", "模块四 统计与建模", "散点图与相关性", "中", "未学", 5),
    ("回归分析", "模块四 统计与建模", "假设检验;相关与因果;模型评估指标", "难", "未学", 8),
    ("A/B 测试", "模块四 统计与建模", "假设检验", "难", "未学", 6),
    ("聚类分析", "模块四 统计与建模", "概率与分布", "难", "未学", 4),
    ("时间序列预测", "模块四 统计与建模", "折线图与趋势;回归分析", "难", "未学", 4),
    ("评分模型", "模块四 统计与建模", "回归分析", "难", "未学", 5),
    ("模型评估指标", "模块四 统计与建模", "评分模型;聚类分析", "难", "未学", 6),
    # 模块五 实战项目
    ("电商销售分析", "模块五 实战项目", "SQL 多表关联;数据故事线", "难", "未学", 8),
    ("用户留存分析", "模块五 实战项目", "假设检验;看板设计", "难", "未学", 6),
    ("渠道效果评估", "模块五 实战项目", "A/B 测试;图表选型", "中", "未学", 5),
    ("库存周转分析", "模块五 实战项目", "数据透视表;指标与口径", "中", "未学", 4),
    ("经营周报自动化", "模块五 实战项目", "SQL 聚合与分组;数据透视表", "中", "未学", 5),
    ("简历与作品集", "模块五 实战项目", "电商销售分析;用户留存分析", "中", "未学", 6),
    ("面试复盘", "模块五 实战项目", "简历与作品集", "中", "未学", 4),
    ("复盘方法论", "模块五 实战项目", "面试复盘", "中", "未学", 3),
]


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读知识点表、能写图谱分析 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写学习路径 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("图谱算法：都在本机，拓扑分层、DFS 找环、孤立点、覆盖率，不联网、不调模型")
    if ok:
        bad = self_test(final=False)
        if bad:
            print("结论：依赖都在，但算法自检没过，先别用。")
            return 2
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="kg.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("sample", help="造一份知识点示例表（40 多条，故意留 3 处问题）")
    c.add_argument("--out", help="存到哪（默认当前目录的 知识点示例.xlsx，同名不覆盖）")

    for name, help_text in (("check", "分级校验：前置不存在、环、孤立点、自环、重复边、重名"),
                            ("build", "出节点/关系 CSV、图谱分析 Excel、学习路径 Word")):
        c = s.add_parser(name, help=help_text)
        c.add_argument("file", nargs="?", default=None,
                       help="知识点表（.xlsx / .csv）；不填就找当前目录的 知识点示例.xlsx")
        c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")
        if name == "build":
            c.add_argument("--top", type=int, default=20, help="控制台里列路径的前几个（默认 20）")

    return hk.run(p, {"check": cmd_check, "build": cmd_build, "sample": cmd_sample}, argv)


def resolve_file(a):
    """没给文件就找当前目录的 知识点示例.xlsx；都没有就教用户怎么给。"""
    if a.file:
        return a.file
    cand = Path.cwd() / "知识点示例.xlsx"
    if cand.is_file():
        a.file = str(cand)
        return a.file
    raise hk.UserError("没给知识点表：在命令后面跟一个 .xlsx 或 .csv 的路径；"
                       "想先看效果，先跑 sample 造一份示例，再 check / build 知识点示例.xlsx。")


if __name__ == "__main__":
    sys.exit(main())
