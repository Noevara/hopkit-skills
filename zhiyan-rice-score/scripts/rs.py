"""需求优先级排序：读需求清单（编号、标题、提出人、触达、影响、信心、投入、依赖），
按 RICE（触达×影响×信心÷投入）或可选的 ICE（影响×信心×容易度）、WSJF（价值+紧迫+风险÷投入）
打分排序，合并重复提出的需求，查依赖缺失、循环依赖和顺序冲突，按类型和版本汇总投入，
出排序 Excel（排序、按版本、按类型、异常、评审清单）和柱状图、累计投入折线图。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import statistics
import sys
import unicodedata
from datetime import date, datetime
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("优先级只是排序工具：触达、影响、信心、投入由提需求和评审的人给，口径事先对齐；"
            "分数高不代表一定能做，还要看依赖、合规、交付窗口和团队产能，最终以评审会结论为准。")

ALIASES = {
    "no": ("编号", "需求编号", "需求id", "id", "需求号", "单号"),
    "title": ("标题", "需求标题", "需求名称", "名称", "需求"),
    "proposer": ("提出人", "提出者", "需求人", "业务方", "客户", "提出部门", "来源"),
    "type": ("类型", "需求类型", "类别", "分类"),
    "version": ("版本", "目标版本", "计划版本", "迭代", "发布版本", "版本号"),
    "reach": ("触达", "触达人数", "目标用户数", "用户数", "覆盖人数", "影响用户数", "触达用户",
              "影响人数", "受众人数"),
    "impact": ("影响", "影响程度", "影响分", "影响评分"),
    "conf": ("信心", "信心指数", "把握", "信心度", "置信度"),
    "effort": ("投入", "投入人天", "人力", "工作量", "估算人天", "人天", "工作量人天", "研发人天"),
    "dep": ("依赖", "前置需求", "依赖需求", "前置", "依赖项", "前置依赖", "关联需求"),
    "note": ("备注", "说明", "备注说明"),
    "ice_impact": ("影响(ice)", "ice影响", "影响ice", "ice_影响", "ice影响分"),
    "ice_conf": ("信心(ice)", "ice信心", "信心ice", "ice_信心", "ice信心分"),
    "ice_ease": ("容易度", "ice容易度", "容易(ice)", "ice容易", "实现容易度", "容易度(ice)"),
    "wsjf_value": ("价值", "业务价值", "用户价值", "价值分", "wsjf价值"),
    "wsjf_time": ("时间紧迫", "时间紧迫性", "紧迫度", "紧迫性", "wsjf紧迫"),
    "wsjf_risk": ("风险降低", "风险减少", "风险降低程度", "wsjf风险"),
}
ORDER = ["no", "title", "proposer", "type", "version", "reach", "impact", "conf", "effort", "dep",
         "note", "ice_impact", "ice_conf", "ice_ease", "wsjf_value", "wsjf_time", "wsjf_risk"]
COL_NAME = {
    "no": "编号", "title": "标题", "proposer": "提出人", "type": "类型", "version": "版本",
    "reach": "触达", "impact": "影响", "conf": "信心", "effort": "投入", "dep": "依赖",
    "note": "备注", "ice_impact": "影响(ICE)", "ice_conf": "信心(ICE)", "ice_ease": "容易度",
    "wsjf_value": "价值", "wsjf_time": "时间紧迫", "wsjf_risk": "风险降低",
}
RICE_ROLES = ("reach", "impact", "conf", "effort")
ICE_ROLES = ("ice_impact", "ice_conf", "ice_ease")
WSJF_ROLES = ("wsjf_value", "wsjf_time", "wsjf_risk", "effort")

IMPACT_MAP = {
    "3": 3.0, "3.0": 3.0, "巨大": 3.0, "极高": 3.0, "很高": 3.0, "很大": 3.0,
    "2": 2.0, "2.0": 2.0, "高": 2.0, "较高": 2.0, "大": 2.0,
    "1": 1.0, "1.0": 1.0, "中": 1.0, "一般": 1.0, "中等": 1.0,
    "0.5": 0.5, "低": 0.5, "较低": 0.5, "小": 0.5, "较小": 0.5,
}
IMPACT_SCALE = (3.0, 2.0, 1.0, 0.5)


# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = s.replace("（", "(").replace("）", ")").replace("：", ":")
    return s


def detect_columns(headers):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in ORDER:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in aliases_of(role):
                found[role] = i
                used.add(i)
                break
    cand = []
    for ri, role in enumerate(ORDER):
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if "ice" in h and not role.startswith("ice_"):
                continue  # 「影响(ICE)」不能被当成 RICE 的「影响」
            hit = [a for a in aliases_of(role) if a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def aliases_of(role):
    return tuple(norm(a) for a in ALIASES[role])


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r or [])
        sc = len(cols) + (6 if "no" in cols else 0) + (5 if "title" in cols else 0) \
            + (4 if "effort" in cols else 0) + (3 if "reach" in cols else 0)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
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
        for n in names:
            rows = [list(r) for r in wb[n].iter_rows(values_only=True)]
            if rows:
                out.append((n, rows[:20000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


# ---------- 数字和文本 ----------

def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "")
    s = s.replace("（", "(").replace("）", ")").replace("%", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    for suf in ("人天", "人日", "天", "个", "人", "万"):
        if s.endswith(suf) and suf != "万":
            s = s[:-len(suf)]
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?", s)
    if not m:
        return None
    x = float(m.group(1)) * {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


def cell_s(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, datetime):
        return v.date().isoformat()
    if isinstance(v, date):
        return v.isoformat()
    return str(v).strip()


def title_key(s):
    return re.sub(r"[\s，。、；：:;,\.!\?！？（）()【】\[\]—\-_/·\"'“”]+", "", str(s or "")).lower()


def split_deps(v):
    if v is None:
        return []
    t = str(v).strip()
    if not t or norm(t) in ("无", "na", "n/a", "none", "-", "—"):
        return []
    return [x.strip() for x in re.split(r"[,，、;；/／\s]+", t) if x.strip()]


def fmt_score(x):
    if x is None:
        return "—"
    return f"{x:,.1f}"


def pct(x):
    return "—" if x is None else f"{x * 100:.0f}%"


# ---------- 解析 ----------

def parse_impact(v):
    if v is None or str(v).strip() == "":
        return None, "没填影响"
    n = to_num(v)
    if n is not None:
        if any(abs(n - k) < 1e-9 for k in IMPACT_SCALE):
            return float(n), None
        return None, f"影响值 {n:g} 不在口径内（只能 3 / 2 / 1 / 0.5）"
    t = cell_s(v)
    m = IMPACT_MAP.get(norm(t))
    if m is not None:
        return m, None
    return None, f"影响「{t}」认不出（写 3/2/1/0.5，或 巨大/高/中/低）"


def parse_conf(v):
    if v is None or str(v).strip() == "":
        return None, "没填信心", None
    n = to_num(v)
    if n is None:
        return None, f"信心「{cell_s(v)}」不是数字", None
    if 0 < n <= 1:
        return n, None, None
    if 1 < n <= 100:
        return n / 100.0, None, f"信心填的是 {n:g}，按百分比换算成 {n / 100:g}"
    return None, f"信心 {n:g} 不对（写 0–1，或 1–100 当百分比）", None


def parse_rows(rows, hrow, cols):
    items, issues = [], []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if all(v is None or str(v).strip() == "" for v in row):
            continue

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        rn = i + 1
        no = cell_s(g("no"))
        title = cell_s(g("title"))
        if not no and not title:
            continue
        r = {"no": no, "title": title, "proposer": cell_s(g("proposer")), "type": cell_s(g("type")),
             "version": cell_s(g("version")), "reach": to_num(g("reach")), "effort": to_num(g("effort")),
             "dep_raw": cell_s(g("dep")), "deps": split_deps(g("dep")), "note": cell_s(g("note")),
             "row": rn, "flags": [], "issues": [], "proposers": [cell_s(g("proposer"))] if cell_s(g("proposer")) else [],
             "raw_n": 1, "score": None, "rank": None}
        impact, msg = parse_impact(g("impact")) if "impact" in cols else (None, None)
        r["impact"] = impact
        r["impact_raw"] = cell_s(g("impact")) if "impact" in cols else ""
        if msg:
            r["issues"].append(("✘", "影响", msg, "影响按 RICE 原始口径：3=巨大、2=高、1=中、0.5=低；"
                                              "填数字或文字都行，别写「较大」「一般般」这种"))
        conf, msg, info = parse_conf(g("conf")) if "conf" in cols else (None, None, None)
        r["conf"] = conf
        r["conf_raw"] = cell_s(g("conf")) if "conf" in cols else ""
        if msg:
            r["issues"].append(("✘", "信心", msg, "信心写 0–1（0.8）或 1–100 的百分比（80）；0 和超过 100 都不对"))
        elif info:
            r["flags"].append("信心按百分比换算")
        if "reach" in cols and g("reach") is not None and str(g("reach")).strip() != "" and r["reach"] is None:
            r["issues"].append(("✘", "触达", f"触达「{cell_s(g('reach'))}」不是数字", "触达写人数，只写数字"))
        if r["reach"] is not None and r["reach"] < 0:
            r["issues"].append(("✘", "触达", f"触达是负数（{r['reach']:g}）", "触达不能是负数"))
        if "effort" in cols and g("effort") is not None and str(g("effort")).strip() != "" and r["effort"] is None:
            r["issues"].append(("✘", "投入", f"投入「{cell_s(g('effort'))}」不是数字", "投入写人天，只写数字（10）"))
        if r["effort"] is not None and r["effort"] <= 0:
            r["issues"].append(("✘", "投入", f"投入是 {r['effort']:g} 人天", "投入要大于 0；没估出人天先补上再打分"))
        if not title:
            r["issues"].append(("⚠", "标题", "没填标题", "补上标题：重复提出、评审清单都靠标题认"))

        ice = {}
        for role in ICE_ROLES:
            if role not in cols:
                continue
            n = to_num(g(role))
            if n is None:
                ice = None
                break
            if not 1 <= n <= 10:
                r["issues"].append(("✘", "ICE", f"{COL_NAME[role]}是 {n:g}，ICE 各项要 1–10",
                                    "ICE 的影响、信心、容易度都用 1–10 分直接相乘"))
                ice = None
                break
            ice[role] = n
        r["ice"] = ice if ice and len(ice) == 3 else None

        wj = {}
        for role in ("wsjf_value", "wsjf_time", "wsjf_risk"):
            if role not in cols:
                continue
            n = to_num(g(role))
            if n is None or n < 0:
                wj = None
                break
            wj[role] = n
        r["wsjf"] = wj if wj and len(wj) == 3 else None
        items.append(r)
    return items, issues


# ---------- 合并重复 ----------

def merge_dups(items):
    issues = []
    by_key = {}
    out = []
    for r in items:
        key = title_key(r["title"]) if r["title"] else ""
        if key and key in by_key:
            first = by_key[key]
            first["raw_n"] += 1
            for p in r["proposers"]:
                if p and p not in first["proposers"]:
                    first["proposers"].append(p)
            if r["proposer"] and r["proposer"] not in first["proposers"]:
                first["proposers"].append(r["proposer"])
            if "重复提出已合并" not in first["flags"]:
                first["flags"].append("重复提出已合并")
            issues.append(("·", "重复提出", first["no"],
                           f"「{first['title']}」被 {first['raw_n']} 人提出（{'、'.join(first['proposers'])}），"
                           f"第 {first['row']} 行和第 {r['row']} 行已合并成一条",
                           "同一条需求只留一行；提出人写在一起，评审时一起通知；数值不一致的以第一条为准，"
                           "需要改就把合并后的那一行改对"))
            diff = ((r["reach"] or 0) != (first["reach"] or 0)
                    or r["impact"] != first["impact"] or r["conf"] != first["conf"]
                    or (r["effort"] or 0) != (first["effort"] or 0))
            if diff:
                first["flags"].append("重复数值不一致")
                issues.append(("⚠", "重复提出", first["no"],
                               f"「{first['title']}」重复行的触达/影响/信心/投入和第一条不一样（取第一条："
                               f"触达 {first['reach'] if first['reach'] is not None else '—'}、"
                               f"投入 {first['effort'] if first['effort'] is not None else '—'}）",
                               "确认哪组数字对，把合并后的那一行改成正确的数，再重新打分"))
            continue
        if key:
            by_key[key] = r
        out.append(r)

    # 编号重复（内容不同的两行用了同一个编号）
    seen = {}
    dedup = []
    for r in out:
        if r["no"] and r["no"] in seen:
            first = seen[r["no"]]
            first["raw_n"] += 1
            for p in r["proposers"]:
                if p not in first["proposers"]:
                    first["proposers"].append(p)
            first["flags"].append("编号重复已合并")
            issues.append(("✘", "编号重复", r["no"],
                           f"编号「{r['no']}」在第 {first['row']} 行和第 {r['row']} 行各出现一次，已合并成一条",
                           "编号是依赖关系的钥匙，必须唯一；两条不同的需求请换成不同编号"))
            continue
        if r["no"]:
            seen[r["no"]] = r
        dedup.append(r)
    return dedup, issues


# ---------- 打分和依赖 ----------

def score_all(items, method):
    for r in items:
        if r["reach"] is not None and r["impact"] is not None and r["conf"] is not None \
                and r["effort"] is not None and r["effort"] > 0:
            r["rice"] = r["reach"] * r["impact"] * r["conf"] / r["effort"]
        else:
            r["rice"] = None
        if r["ice"]:
            r["ice_score"] = r["ice"]["ice_impact"] * r["ice"]["ice_conf"] * r["ice"]["ice_ease"]
        else:
            r["ice_score"] = None
        if r["wsjf"] and r["effort"] is not None and r["effort"] > 0:
            r["wsjf_score"] = (r["wsjf"]["wsjf_value"] + r["wsjf"]["wsjf_time"] + r["wsjf"]["wsjf_risk"]) / r["effort"]
        else:
            r["wsjf_score"] = None
        r["score"] = {"rice": r["rice"], "ice": r["ice_score"], "wsjf": r["wsjf_score"]}[method]


def rank_rows(items):
    scored = [r for r in items if r["score"] is not None]
    scored.sort(key=lambda r: (-r["score"], r["effort"] if r["effort"] is not None else 1e18, r["no"]))
    for i, r in enumerate(scored, 1):
        r["rank"] = i
    return scored


def find_cycles(graph):
    color = {u: 0 for u in graph}
    cycles = []
    for start in graph:
        if color[start] != 0:
            continue
        color[start] = 1
        path = [start]
        stack = [(start, iter(graph.get(start, [])))]
        while stack:
            u, it = stack[-1]
            advanced = False
            for v in it:
                if v not in graph:
                    continue
                if color[v] == 0:
                    color[v] = 1
                    path.append(v)
                    stack.append((v, iter(graph.get(v, []))))
                    advanced = True
                    break
                if color[v] == 1:
                    i = path.index(v)
                    cyc = path[i:] + [v]
                    key = min(tuple(cyc[:-1][k:] + cyc[:-1][:k]) for k in range(len(cyc) - 1))
                    if key not in [c[0] for c in cycles]:
                        cycles.append((key, cyc))
            if not advanced:
                stack.pop()
                color[u] = 2
                path.pop()
    return [c[1] for c in cycles]


def check_deps(items, ranked):
    issues = []
    ids = {r["no"] for r in items if r["no"]}
    graph = {}
    for r in items:
        if not r["no"]:
            continue
        graph[r["no"]] = [d for d in r["deps"] if d and d != r["no"]]
        for d in r["deps"]:
            if not d:
                continue
            if d == r["no"]:
                issues.append(("✘", "依赖", r["no"], f"{r['no']} 依赖自己",
                               "把依赖列里的自己删掉；自己依赖自己排不出顺序"))
            elif d not in ids:
                issues.append(("✘", "依赖", r["no"],
                               f"{r['no']} 依赖「{d}」，但清单里没有这个编号",
                               "检查是不是编号写错（比如 R-1 / R1），或者把被依赖的需求补进清单"))
    cycles = find_cycles(graph)
    cyc_nodes = {x for c in cycles for x in c}
    for cyc in cycles:
        chain = " → ".join(cyc)
        issues.append(("✘", "循环依赖", cyc[0],
                       f"依赖成环：{chain}",
                       "环里的需求互相等着做不了：找出真正的先后，把其中一条的依赖改掉"))
    rank = {r["no"]: r["rank"] for r in ranked}
    for r in ranked:
        for d in r["deps"]:
            if r["no"] in cyc_nodes or d in cyc_nodes:
                continue  # 环里的已经单独报了，不再重复报顺序冲突
            if d in rank and rank[d] is not None and r["rank"] is not None and rank[d] > r["rank"]:
                issues.append(("⚠", "依赖顺序", r["no"],
                               f"{r['no']} 排第 {r['rank']}，但它依赖的 {d} 排第 {rank[d]}："
                               f"前置还没做，这一项先做不了",
                               f"要么把 {d} 提前，要么把 {r['no']} 往后挪；评审时按这个顺序过一遍"))
    return issues


def summarize_versions(items, capacity):
    vers = {}
    for r in items:
        key = r["version"] or "未排版本"
        v = vers.setdefault(key, {"version": key, "n": 0, "effort": 0.0, "score": 0.0, "scored": 0})
        v["n"] += 1
        if r["effort"]:
            v["effort"] += r["effort"]
        if r["score"] is not None:
            v["score"] += r["score"]
            v["scored"] += 1
    out = []
    for v in vers.values():
        v["avg"] = v["score"] / v["scored"] if v["scored"] else None
        v["capacity"] = capacity
        v["left"] = (capacity - v["effort"]) if capacity is not None else None
        v["status"] = ("超容量" if capacity is not None and v["effort"] > capacity
                       else ("可排" if capacity is not None else ""))
        out.append(v)
    out.sort(key=lambda x: (x["version"] == "未排版本", x["version"]))
    return out


def summarize_types(items):
    ts = {}
    for r in items:
        key = r["type"] or "未填类型"
        t = ts.setdefault(key, {"type": key, "n": 0, "effort": 0.0, "score": 0.0, "scored": 0})
        t["n"] += 1
        if r["effort"]:
            t["effort"] += r["effort"]
        if r["score"] is not None:
            t["score"] += r["score"]
            t["scored"] += 1
    out = list(ts.values())
    tot = sum(x["effort"] for x in out) or 0
    for t in out:
        t["share"] = t["effort"] / tot if tot else None
        t["avg"] = t["score"] / t["scored"] if t["scored"] else None
    out.sort(key=lambda x: -x["effort"])
    return out


def conclusion(r, bad_ids):
    if r["score"] is None:
        return "缺打分数据，先补齐再排"
    if r["no"] in bad_ids:
        return "有异常（依赖或数据），改完再排"
    if "快赢" in r["flags"]:
        return "快赢：分数高、投入低，优先排进版本"
    if any(i[0] == "✘" for i in r["issues"]):
        return "数据有问题，改完再排"
    if r["deps"]:
        return f"先确认前置：{'、'.join(r['deps'])}"
    if r["rank"] == 1:
        return "当前第一优先，先拆任务估算"
    return f"按分数排第 {r['rank']}，跟版本节奏排"


def build_bundle(items, issues, method, capacity):
    score_all(items, method)

    all_issues = list(issues)
    for r in items:
        for lv, typ, desc, fix in r["issues"]:
            all_issues.append((lv, typ, r["no"], desc, fix))
        if r["effort"] is None and method != "ice":
            all_issues.append(("⚠", "投入", r["no"], f"{r['no'] or '（没编号）'} 没填投入人天",
                               "补上投入：RICE 和 WSJF 都要拿投入做分母"))
        if r["reach"] is None and method == "rice":
            all_issues.append(("⚠", "触达", r["no"], f"{r['no'] or '（没编号）'} 没填触达人数",
                               "补上触达：RICE = 触达 × 影响 × 信心 ÷ 投入"))

    ranked = rank_rows(items)
    all_issues += check_deps(items, ranked)

    scored = [r for r in items if r["score"] is not None]
    if len(scored) >= 2:
        med_s = statistics.median(r["score"] for r in scored)
        med_e = statistics.median(r["effort"] for r in scored)
        for r in scored:
            if any(lv == "✘" for lv, _, _, _ in r["issues"]):
                continue  # 有数据错误的先别贴「快赢」，改完再评
            if r["score"] >= med_s and r["effort"] <= med_e:
                r["flags"].append("快赢")

    cum = 0.0
    tot_effort = sum(r["effort"] for r in scored if r["effort"])
    for r in ranked:
        cum += r["effort"] or 0
        r["cum_effort"] = cum
        r["cum_share"] = cum / tot_effort if tot_effort else None

    bad_ids = {no for lv, _, no, _, _ in all_issues if lv == "✘"}
    for r in items:
        r["rank"] = r.get("rank")
        r["conclusion"] = conclusion(r, bad_ids)
    # 未打分的排在最后显示
    items.sort(key=lambda r: (r["rank"] is None, r["rank"] or 9999, r["no"]))

    order = {"✘": 0, "⚠": 1, "·": 2}
    all_issues.sort(key=lambda x: (order.get(x[0], 3), x[2], x[1]))
    return {"items": items, "ranked": ranked, "issues": all_issues, "method": method,
            "versions": summarize_versions(items, capacity), "types": summarize_types(items),
            "n": len(items), "capacity": capacity, "tot_effort": tot_effort, "bad_ids": bad_ids,
            "cols": None}


def analyze_rows(rows, method="rice", capacity=None, preferred=None):
    hrow, cols = find_header(rows)
    if "no" not in cols or "title" not in cols:
        raise hk.UserError("没找到需求清单：至少要有「编号」和「标题」两列")
    missing = [COL_NAME[r] for r in RICE_ROLES if r not in cols]
    if method == "rice" and len(missing) == len(RICE_ROLES):
        raise hk.UserError("没找到打分列：触达、影响、信心、投入（RICE）——列名写哪个别名都行")
    items, issues = parse_rows(rows, hrow, cols)
    items, dup_issues = merge_dups(items)
    issues += dup_issues
    b = build_bundle(items, issues, method, capacity)
    b["cols"] = cols
    b["hrow"] = hrow
    b["missing_rice"] = missing
    return b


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,.]+", str(v))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def write_xlsx(out, b, meta, top=10):
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, LineChart, Reference
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    grey = PatternFill("solid", fgColor="EDEDED")

    method_name = {"rice": "RICE", "ice": "ICE", "wsjf": "WSJF"}[b["method"]]
    scored = b["ranked"]
    wb = Workbook()

    # 1. 排序
    ws = wb.active
    ws.title = "排序"
    ws["A1"] = f"需求优先级排序（按 {method_name}）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"共 {b['n']} 条需求（其中 {len(scored)} 条算出分数）："
        f"投入合计 {b['tot_effort']:g} 人天" + (f"，单版本容量 {b['capacity']:g} 人天" if b["capacity"] else ""),
        "RICE = 触达 × 影响 × 信心 ÷ 投入；影响口径 3=巨大、2=高、1=中、0.5=低（RICE 原始口径），"
        "信心 0–1，投入按人天。",
        "ICE = 影响(ICE) × 信心(ICE) × 容易度，三项各 1–10 直接相乘；WSJF =（价值 + 时间紧迫 + 风险降低）÷ 投入。",
        "排序不稳时先看数据：分数只反映表里的数，触达、影响、投入的口径要评审前对齐。",
    ]
    lines += list(meta)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["排名", "编号", "标题", "类型", "版本", "提出人", "触达", "影响", "信心", "投入(人天)",
            "RICE", "ICE", "WSJF", "累计投入", "累计占比", "标记", "结论"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font, c.fill = Font(bold=True), head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 3)
    for j, w in enumerate([6, 9, 30, 9, 8, 12, 8, 7, 7, 9, 8, 8, 8, 10, 9, 18, 34], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    for r, it in enumerate(b["items"], hrow + 1):
        vals = [it["rank"], it["no"], it["title"], it["type"], it["version"],
                "、".join(it["proposers"]), it["reach"],
                it["impact"] if it["impact"] is not None else it["impact_raw"],
                it["conf"] if it["conf"] is not None else it["conf_raw"], it["effort"],
                it["rice"], it["ice_score"], it["wsjf_score"],
                it.get("cum_effort"), it.get("cum_share"), "、".join(it["flags"]), it["conclusion"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (11, 12, 13):
                c.number_format = "#,##0.0"
            elif j == 7:
                c.number_format = "#,##0"
            elif j == 9:
                c.number_format = "0.00"
            elif j == 14:
                c.number_format = "#,##0.0"
            elif j == 15:
                c.number_format = "0.0%"
            if j in (1, 2, 4, 5, 8, 9, 10, 16):
                c.alignment = Alignment(horizontal="center")
        if it["score"] is None:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = grey
        elif "快赢" in it["flags"]:
            ws.cell(r, 16).fill = green
        if any(lv == "✘" for lv, _, _, _ in it["issues"]) or it["no"] in b.get("bad_ids", set()):
            ws.cell(r, 17).fill = red
        elif "重复提出已合并" in it["flags"]:
            ws.cell(r, 16).fill = yellow
    # 分数柱状图（前 15 条）
    nmax = min(15, len(scored))
    if nmax:
        ch = BarChart()
        ch.type = "bar"
        ch.title = f"{method_name} 分数前 15"
        ch.x_axis.title = "分数"
        col = {"rice": 11, "ice": 12, "wsjf": 13}[b["method"]]
        ch.add_data(Reference(ws, min_col=col, min_row=hrow, max_row=hrow + nmax), titles_from_data=True)
        ch.set_categories(Reference(ws, min_col=2, min_row=hrow + 1, max_row=hrow + nmax))
        ch.y_axis.scaling.orientation = "maxMin"
        ch.legend = None
        ch.height, ch.width = 10, 15
        ws.add_chart(ch, f"S{hrow}")
    # 累计投入折线（按排名）
    if len(scored) >= 2:
        ln = LineChart()
        ln.title = "按优先级累计投入（做到第几名要多少人天）"
        ln.y_axis.title = "累计人天"
        ln.add_data(Reference(ws, min_col=14, min_row=hrow, max_row=hrow + len(scored)), titles_from_data=True)
        ln.set_categories(Reference(ws, min_col=1, min_row=hrow + 1, max_row=hrow + len(scored)))
        ln.height, ln.width = 9, 15
        ws.add_chart(ln, f"S{hrow + 22}")

    # 2. 按版本
    ws = wb.create_sheet("按版本")
    ws["A1"] = "按版本汇总（版本和投入按清单里填的算）"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = ("容量用 --capacity 给定；没给就只汇总不判断超没超。超容量的版本要砍需求或顺延，"
                "别把版本排满到没有缓冲。")
    heads = ["版本", "需求数", "投入合计(人天)", "容量(人天)", "余量(人天)", "分数合计", "平均分", "状态"]
    for j, h in enumerate(heads, 1):
        c = ws.cell(4, j, h)
        c.font, c.fill = Font(bold=True), head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for j, w in enumerate([12, 8, 14, 11, 11, 11, 9, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    for i, v in enumerate(b["versions"], 5):
        vals = [v["version"], v["n"], round(v["effort"], 1), v["capacity"], v["left"],
                round(v["score"], 1), round(v["avg"], 1) if v["avg"] is not None else None, v["status"]]
        for j, x in enumerate(vals, 1):
            c = ws.cell(i, j, x)
            if j in (3, 4, 5):
                c.number_format = "#,##0.0"
            elif j in (6, 7):
                c.number_format = "#,##0.0"
        if v["status"] == "超容量":
            ws.cell(i, 8).fill = red
    if b["versions"]:
        bc = BarChart()
        bc.title = "各版本投入人天"
        bc.y_axis.title = "人天"
        bc.add_data(Reference(ws, min_col=3, min_row=4, max_row=4 + len(b["versions"])), titles_from_data=True)
        bc.set_categories(Reference(ws, min_col=1, min_row=5, max_row=4 + len(b["versions"])))
        bc.legend = None
        bc.height, bc.width = 8, 14
        ws.add_chart(bc, "J4")

    # 3. 按类型
    ws = wb.create_sheet("按类型")
    ws["A1"] = "按类型汇总"
    ws["A1"].font = Font(bold=True, size=13)
    heads = ["类型", "需求数", "投入合计(人天)", "投入占比", "分数合计", "平均分"]
    for j, h in enumerate(heads, 1):
        c = ws.cell(3, j, h)
        c.font, c.fill = Font(bold=True), head_fill
        c.alignment = Alignment(horizontal="center")
    for j, w in enumerate([12, 8, 14, 10, 11, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    for i, t in enumerate(b["types"], 4):
        vals = [t["type"], t["n"], round(t["effort"], 1), t["share"], round(t["score"], 1),
                round(t["avg"], 1) if t["avg"] is not None else None]
        for j, x in enumerate(vals, 1):
            c = ws.cell(i, j, x)
            if j == 3:
                c.number_format = "#,##0.0"
            elif j == 4:
                c.number_format = "0.0%"
            elif j in (5, 6):
                c.number_format = "#,##0.0"

    # 4. 异常
    ws = wb.create_sheet("异常")
    ws["A1"] = "异常与矛盾"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = "✘ 必须改（不改分数和排序就不可信）　⚠ 留意　· 提示"
    heads = ["级别", "类型", "编号", "说明", "怎么改"]
    for j, h in enumerate(heads, 1):
        c = ws.cell(4, j, h)
        c.font, c.fill = Font(bold=True), head_fill
        c.alignment = Alignment(horizontal="center")
    for j, w in enumerate([6, 12, 10, 66, 66], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    r = 5
    for lv, typ, no, desc, fix in b["issues"]:
        for j, v in enumerate([lv, typ, no, desc, fix], 1):
            c = ws.cell(r, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=(j >= 4))
        if lv == "✘":
            ws.cell(r, 1).fill = red
        elif lv == "⚠":
            ws.cell(r, 1).fill = yellow
        r += 1
    if not b["issues"]:
        ws.cell(5, 1, "没有发现异常。")

    # 5. 评审清单
    ws = wb.create_sheet("评审清单")
    ws["A1"] = "评审清单（按分数取前几条，过会时逐条给结论）"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = "结论只是按表里的数给的排序建议；上不上、什么时候上，评审会定。"
    heads = ["排名", "编号", "标题", "提出人", "版本", f"{method_name}", "投入(人天)", "依赖", "结论", "评审意见"]
    for j, h in enumerate(heads, 1):
        c = ws.cell(4, j, h)
        c.font, c.fill = Font(bold=True), head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for j, w in enumerate([6, 10, 32, 14, 8, 9, 10, 14, 38, 20], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    n = min(top, len(scored))
    for i, it in enumerate(scored[:n], 5):
        vals = [it["rank"], it["no"], it["title"], "、".join(it["proposers"]), it["version"],
                it["score"], it["effort"], "、".join(it["deps"]), it["conclusion"], ""]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j == 6:
                c.number_format = "#,##0.0"
            if j == 7:
                c.number_format = "#,##0.0"
            c.alignment = Alignment(vertical="top", wrap_text=(j in (3, 9)))

    wb.save(str(out))


# ---------- 命令 ----------

def build_opt(a):
    method = (getattr(a, "method", None) or "rice").lower()
    if method not in ("rice", "ice", "wsjf"):
        raise hk.UserError("--method 只能是 rice、ice、wsjf")
    cap = getattr(a, "capacity", None)
    if cap is not None and cap <= 0:
        raise hk.UserError("--capacity 要大于 0（人天）")
    return {"method": method, "capacity": float(cap) if cap is not None else None}


def load_bundle(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, getattr(a, "sheet", None))
    if len(sheets) > 1 and not getattr(a, "sheet", None):
        # 优先挑像需求清单的那张表（列最全、带编号和标题）
        def sheet_score(pair):
            _, cols = find_header(pair[1])
            return len(cols) + (10 if "no" in cols else 0) + (8 if "title" in cols else 0)
        sheets = [max(sheets, key=sheet_score)]
    name, rows = sheets[0]
    opt = build_opt(a)
    b = analyze_rows(rows, method=opt["method"], capacity=opt["capacity"])
    if not b["ranked"]:
        hint = {"rice": "检查触达、影响、信心、投入四列有没有、数值对不对",
                "ice": "要有 影响(ICE)、信心(ICE)、容易度 三列，取值 1–10",
                "wsjf": "要有 价值、时间紧迫、风险降低 三列和投入"}[opt["method"]]
        raise hk.UserError(f"{opt['method'].upper()} 一条都算不出来：{hint}")
    b["file"] = f
    b["sheet"] = name
    b["opt"] = opt
    return b


def cmd_score(a):
    b = load_bundle(a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "需求优先级.xlsx")
    meta = [f"数据来源：{b['file'].name}（工作表「{b['sheet']}」）；表改过之后要重新跑一次。"]
    write_xlsx(xls, b, meta, getattr(a, "top", 10))
    method_name = {"rice": "RICE", "ice": "ICE", "wsjf": "WSJF"}[b["method"]]

    print(f"读表：{b['file'].name}（工作表「{b['sheet']}」）　{b['n']} 条需求　按 {method_name} 排序")
    print("认出 " + str(len(b["cols"])) + " 列：" + "、".join(COL_NAME[r] for r in ORDER if r in b["cols"]))
    if b["missing_rice"]:
        print("  ⚠ 没找到 RICE 的列：" + "、".join(b["missing_rice"]))

    print(f"\n一、{method_name} 排序（前 10）")
    rows = []
    for it in b["ranked"][:10]:
        rows.append([it["rank"], it["no"], it["title"][:22], it["type"][:6], it["version"],
                     fmt_score(it["score"]), f"{it['effort']:g}" if it["effort"] is not None else "—",
                     "是" if "快赢" in it["flags"] else ""])
    if rows:
        print_table(["序", "编号", "标题", "类型", "版本", method_name, "投入", "快赢"], rows)
    else:
        print("  一条都算不出分数，先补数据。")

    print("\n二、按版本")
    rows = []
    if "version" not in b["cols"]:
        print("  清单里没有版本列，跳过版本汇总（要按版本排就在表里加一列「版本」）")
    for v in b["versions"]:
        rows.append([v["version"], v["n"], f"{v['effort']:g}",
                     f"{v['capacity']:g}" if v["capacity"] else "—",
                     f"{v['left']:g}" if v["left"] is not None else "—", v["status"] or "—"])
    if rows:
        print_table(["版本", "需求数", "投入(人天)", "容量", "余量", "状态"], rows)

    print("\n三、异常")
    bad = [i for i in b["issues"] if i[0] == "✘"]
    warn = [i for i in b["issues"] if i[0] == "⚠"]
    info = [i for i in b["issues"] if i[0] == "·"]
    for lv, typ, no, desc, _ in (bad + warn + info)[:10]:
        print(f"  {lv} {typ}｜{no or '—'}｜{desc}")
    if len(b["issues"]) > 10:
        print(f"  （还有 {len(b['issues']) - 10} 条，见 Excel「异常」）")
    print(f"  合计 ✘ {len(bad)} 条、⚠ {len(warn)} 条、· {len(info)} 条")

    print("\n已生成：")
    print(f"  {xls}")
    print(f"    5 张表：排序（带 {method_name} 分数柱状图、累计投入折线图）、按版本、按类型、异常、评审清单")
    print(f"\n口径：RICE 影响 3=巨大、2=高、1=中、0.5=低；信心 0–1；投入按人天。"
          f"同一需求被多人提出会合并成一条并标注；依赖指向不存在的编号、循环依赖都会列进异常。")
    return 0


# ---------- 自检 ----------

HDR = ["编号", "标题", "提出人", "类型", "版本", "触达", "影响", "信心", "投入", "依赖",
       "影响(ICE)", "信心(ICE)", "容易度", "价值", "时间紧迫", "风险降低"]


def _row(no, title, reach, impact, conf, effort, dep="", ice=None, wsjf=None, proposer="甲", typ="功能", ver="V1"):
    ice = ice or ("", "", "")
    wj = wsjf or ("", "", "")
    return [no, title, proposer, typ, ver, reach, impact, conf, effort, dep, ice[0], ice[1], ice[2],
            wj[0], wj[1], wj[2]]


def selftest():
    fails, lines = [], []

    def ok(cond, label, got):
        lines.append(("✔" if cond else "✘", label, got))
        if not cond:
            fails.append(label)

    def run(rows, method="rice", capacity=None):
        return analyze_rows([HDR] + rows, method=method, capacity=capacity)

    # 1. R1 = 1000 × 3 × 0.8 ÷ 10 = 240
    b = run([_row("R1", "一键导出对账单", 1000, 3, 0.8, 10),
             _row("R2", "移动端审批", 5000, 1, 1.0, 30)])
    m = {r["no"]: r for r in b["items"]}
    ok(abs(m["R1"]["rice"] - 240) < 1e-9, "RICE R1：1000 × 3 × 0.8 ÷ 10", fmt_score(m["R1"]["rice"]))

    # 2. R2 = 5000 × 1 × 1.0 ÷ 30 = 166.67
    ok(abs(m["R2"]["rice"] - 5000 / 30) < 1e-9, "RICE R2：5000 × 1 × 1.0 ÷ 30",
       f"{m['R2']['rice']:.4f}（显示 {fmt_score(m['R2']['rice'])}）")
    ok(fmt_score(m["R2"]["rice"]) == "166.7", "R2 显示一位小数", fmt_score(m["R2"]["rice"]))

    # 3. 排序 R1 在 R2 前
    ok(m["R1"]["rank"] == 1 and m["R2"]["rank"] == 2, "排序：R1（240）在 R2（166.7）前",
       f"R1 第 {m['R1']['rank']}、R2 第 {m['R2']['rank']}")

    # 4. 影响文字口径
    b4 = run([_row("A", "a", 100, "巨大", 1, 10), _row("B", "b", 100, "低", 1, 10)])
    m4 = {r["no"]: r for r in b4["items"]}
    ok(m4["A"]["impact"] == 3 and m4["B"]["impact"] == 0.5,
       "影响文字：巨大=3、低=0.5", f"巨大→{m4['A']['impact']:g}、低→{m4['B']['impact']:g}")

    # 5. 信心写 80 = 0.8，分数不变
    b5 = run([_row("A", "a", 1000, 3, 0.8, 10), _row("B", "b", 1000, 3, 80, 10)])
    m5 = {r["no"]: r for r in b5["items"]}
    ok(abs(m5["A"]["rice"] - m5["B"]["rice"]) < 1e-9,
       "信心 80 按 80% 换算，和 0.8 同分", f"{m5['A']['rice']:.1f} / {m5['B']['rice']:.1f}")

    # 6. ICE = 8 × 7 × 5
    b6 = run([_row("A", "a", 100, 1, 0.5, 10, ice=(8, 7, 5))], method="ice")
    ok(abs(b6["items"][0]["ice_score"] - 280) < 1e-9, "ICE：8 × 7 × 5",
       fmt_score(b6["items"][0]["ice_score"]))

    # 7. WSJF = (8 + 6 + 4) ÷ 3
    b7 = run([_row("A", "a", 100, 1, 0.5, 3, wsjf=(8, 6, 4))], method="wsjf")
    ok(abs(b7["items"][0]["wsjf_score"] - 6) < 1e-9, "WSJF：8 + 6 + 4 ÷ 3",
       fmt_score(b7["items"][0]["wsjf_score"]))

    # 8. 重复提出合并
    b8 = run([_row("R2", "移动端审批", 5000, 1, 1.0, 30, proposer="李强"),
              _row("R8", "移动端审批", 5000, 1, 1.0, 30, proposer="王芳")])
    ok(b8["n"] == 1 and b8["items"][0]["proposers"] == ["李强", "王芳"]
       and "重复提出已合并" in b8["items"][0]["flags"],
       "重复提出：两条同名合并成一条，提出人 李强、王芳", f"{b8['n']} 条 / {'、'.join(b8['items'][0]['proposers'])}")

    # 9. 依赖不存在
    b9 = run([_row("A", "a", 100, 1, 0.5, 10, dep="R99")])
    ok(any(i[1] == "依赖" and "R99" in i[3] for i in b9["issues"]), "依赖指向不存在的编号：列入异常",
       next((i[3] for i in b9["issues"] if i[1] == "依赖"), "无"))

    # 10. 循环依赖
    b10 = run([_row("A", "a", 100, 1, 0.5, 10, dep="B"), _row("B", "b", 100, 1, 0.5, 10, dep="A")])
    ok(any(i[1] == "循环依赖" for i in b10["issues"]), "循环依赖：A → B → A 列入异常",
       next((i[3] for i in b10["issues"] if i[1] == "循环依赖"), "无"))

    # 11. 投入 0：算不出分数 + 异常
    b11 = run([_row("A", "a", 100, 1, 0.5, 0)])
    ok(b11["items"][0]["rice"] is None and any("投入" in i[1] for i in b11["issues"]),
       "投入 0：RICE 算不出，列异常", fmt_score(b11["items"][0]["rice"]))

    # 12. 依赖顺序冲突
    b12 = run([_row("A", "a", 1000, 3, 1, 10, dep="B"), _row("B", "b", 100, 1, 0.5, 20)])
    ok(any(i[1] == "依赖顺序" for i in b12["issues"]), "依赖顺序冲突：A 排在 B 前却依赖 B",
       next((i[3] for i in b12["issues"] if i[1] == "依赖顺序"), "无"))

    # 13. 影响值不合口径
    b13 = run([_row("A", "a", 100, "较大", 0.8, 10)])
    ok(b13["items"][0]["rice"] is None and any(i[1] == "影响" for i in b13["issues"]),
       "影响「较大」：认不出，列异常", "有异常" if any(i[1] == "影响" for i in b13["issues"]) else "无")
    return fails, lines


def cmd_check(a):
    fails, lines = selftest()
    print("自检：内置小例子（不读文件，直接断言打分口径）")
    for lv, label, got in lines:
        print(f"  {lv} {label}　实际：{got}")
    print(f"  {len(lines) - len(fails)}/{len(lines)} 项通过")

    if getattr(a, "file", None):
        print()
        try:
            b = load_bundle(a)
        except hk.UserError as e:
            print(f"✘ {e}")
            return 2
        print(f"数据检查：{b['file'].name}（工作表「{b['sheet']}」）　{b['n']} 条需求")
        if not b["issues"]:
            print("  没有发现问题。")
        for lv, typ, no, desc, fix in b["issues"]:
            print(f"  {lv} {typ}｜{no or '—'}　{desc}")
            print(f"     怎么改：{fix}")
        bad = sum(1 for i in b["issues"] if i[0] == "✘")
        print(f"  合计 ✘ {bad} 条、⚠ {sum(1 for i in b['issues'] if i[0] == '⚠')} 条")
        if bad:
            print("  先把 ✘ 改掉再排序，不然分数和名次都不可信。")

    print()
    print("结论：" + ("全部通过，打分口径没问题。" if not fails else f"{len(fails)} 项不对，先别用这个结果。"))
    return 2 if fails else 0


# ---------- 示例数据 ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    base = [
        ("R1", "一键导出对账单", "张敏", "功能", "V2.1", 1000, 3, 0.8, 10, ""),
        ("R2", "移动端审批", "李强", "功能", "V2.2", 5000, 1, 1.0, 30, ""),
        ("R3", "批量导入客户", "王芳", "功能", "V2.1", 600, 2, 0.9, 6, ""),
        ("R4", "发票自动识别", "张敏", "功能", "V2.1", 2000, 3, 0.5, 15, "R3"),
        ("R5", "数据看板改版", "陈晨", "优化", "V2.2", 1500, 2, 0.7, 20, "R4"),
        ("R6", "登录页改版", "李强", "优化", "V2.1", 3000, 1, 0.9, 8, "R3"),
        ("R7", "接口性能优化", "赵磊", "技术债", "V2.1", 500, 2, 0.8, 12, ""),
        ("R8", "移动端审批", "王芳", "功能", "V2.2", 5000, 1, 1.0, 30, ""),
        ("R9", "客户标签", "陈晨", "功能", "V2.3", 1200, 1, 0.6, 5, ""),
        ("R10", "报表订阅", "张敏", "功能", "V2.3", 400, 2, 0.8, 4, ""),
        ("R11", "权限细化", "赵磊", "优化", "V2.2", 200, 2, 0.9, 18, "R7"),
        ("R12", "消息中心", "李强", "功能", "V2.3", 2500, 1, 0.7, 9, ""),
        ("R13", "老系统迁移", "赵磊", "技术债", "V3", 100, 3, 0.4, 40, ""),
        ("R14", "微信登录", "陈晨", "功能", "V2.1", 1800, 0.5, 1.0, 5, ""),
        ("R15", "帮助中心", "王芳", "优化", "V2.2", 900, 0.5, 0.8, 3, ""),
        ("R16", "库存预警", "张敏", "功能", "V2.3", 750, 2, 0.8, 7, "R12"),
        # 故意留的问题
        ("R17", "数据导出模板", "李强", "功能", "V2.1", 400, "较大", 0.7, 6, ""),
        ("R18", "审批流配置", "王芳", "功能", "V2.2", 500, 1, 0, 8, ""),
        ("R19", "客户合并", "陈晨", "功能", "V2.3", 300, 1, 0.8, 0, ""),
        ("R20", "定时任务监控", "赵磊", "技术债", "V3", 200, 1, 0.7, 6, "R99"),
        ("R21", "双因素认证", "赵磊", "功能", "V3", 300, 1, 0.5, 5, "R22"),
        ("R22", "安全审计日志", "陈晨", "技术债", "V3", 100, 1, 0.5, 4, "R21"),
    ]
    rows = []
    for no, title, who, typ, ver, reach, impact, conf, effort, dep in base:
        imp_n = impact if isinstance(impact, (int, float)) else 1
        eff = effort if isinstance(effort, (int, float)) else 10
        ice_i = max(1, min(10, int(imp_n * 3)))
        ice_c = max(1, min(10, int(conf * 10) if isinstance(conf, (int, float)) else 5))
        ice_e = max(1, min(10, 11 - int(eff / 5)))
        val = max(1, min(10, int(imp_n * 3)))
        time = max(1, min(10, 10 - int(eff / 5)))
        rows.append([no, title, who, typ, ver, reach, impact, conf, effort, dep,
                     ice_i, ice_c, ice_e, val, time, 5])

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "需求清单.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "需求清单.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "需求"
    ws["A1"] = "示例需求清单（编号、人名都是编的，只用来试 score / check）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["编号", "标题", "提出人", "类型", "版本", "触达", "影响", "信心", "投入", "依赖",
            "影响(ICE)", "信心(ICE)", "容易度", "价值", "时间紧迫", "风险降低"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, r in enumerate(rows, 3):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([7, 18, 9, 8, 7, 8, 8, 7, 7, 9, 9, 9, 8, 7, 9, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"
    wb.save(str(out))

    print(f"已存：{out}（工作表「需求」，{len(rows)} 条需求）")
    print("故意留了 7 处问题：")
    print("  1. R2 和 R8 是同一条需求，两个人各提了一遍（会合并）")
    print("  2. R17 影响写成「较大」，不在口径内（只能 3/2/1/0.5 或 巨大/高/中/低）")
    print("  3. R18 信心写成 0")
    print("  4. R19 投入写成 0 人天")
    print("  5. R20 依赖 R99，清单里没有这个编号")
    print("  6. R21 和 R22 互相依赖（循环依赖）")
    print("  7. R4、R6 分数比它们依赖的 R3 高（依赖顺序冲突）")
    print("\n接着跑：check 需求清单.xlsx　和　score 需求清单.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读需求清单、能写排序 Excel 和柱状图/折线图")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("图表用 openpyxl 自带的 BarChart / LineChart，不需要 matplotlib、numpy、pandas。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="rs.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("score", help="按 RICE（或 ICE/WSJF）打分排序，出优先级 Excel")
    c.add_argument("file")
    c.add_argument("--sheet", help="需求清单在哪个工作表（默认自动挑列最全的）")
    c.add_argument("--method", default="rice", help="打分方法：rice（默认）/ ice / wsjf")
    c.add_argument("--capacity", type=float, help="每个版本的人天容量，给了才判断超没超")
    c.add_argument("--top", type=int, default=10, help="评审清单取前几条，默认 10")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="自检：内置小例子断言打分口径；给文件时顺便查数据")
    c.add_argument("file", nargs="?", help="要检查的需求清单（可不填）")
    c.add_argument("--sheet")
    c.add_argument("--method", default="rice")
    c.add_argument("--capacity", type=float)
    c = s.add_parser("sample", help="造一份 22 条需求的示例清单，故意留 7 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"score": cmd_score, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
