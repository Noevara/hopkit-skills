"""抽奖分组：读名单（姓名、工号、部门，可选性别、权重、是否排除）和奖项表（奖项、名额、顺序），
按奖项顺序做可复核的随机抽签（种子写进记录，同一份名单 + 同一种子必然抽出同样结果），
或按人数 / 组数随机分组（可按部门、性别均衡，指定同组 / 分开）；出结果 Excel、公示页 HTML
（单文件离线）和抽签记录 JSON / Markdown，verify 用记录文件复核。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import hashlib
import html
import io
import json
import math
import random
import re
import secrets
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

import hk_route as hk

ALGO = "ld-1"
TOOL = "Hopkit 抽奖分组 ld.py"

ALIASES = {
    "no": ("工号", "员工编号", "员工号", "职工号", "人员编号", "学号", "编号"),
    "name": ("姓名", "员工姓名", "名字", "参与人", "参与者", "人员", "员工"),
    "dept": ("部门", "所属部门", "部门名称", "一级部门", "班级", "团队", "小组", "单位"),
    "sex": ("性别",),
    "weight": ("权重", "抽奖权重", "中奖权重", "签数", "份数", "票数"),
    "excl": ("是否排除", "排除", "不参与", "排除标记"),
}
ROLE_ORDER = ["no", "name", "dept", "sex", "weight", "excl"]
ROLE_NAME = {"no": "工号", "name": "姓名", "dept": "部门", "sex": "性别", "weight": "权重", "excl": "是否排除"}

P_ALIASES = {
    "prize": ("奖项", "奖项名称", "奖级", "奖项等级"),
    "count": ("名额", "数量", "人数", "中奖人数", "中奖名额", "个数"),
    "order": ("顺序", "抽奖顺序", "抽取顺序", "轮次", "序号"),
    "gift": ("奖品", "奖品名称", "奖品内容", "奖品说明"),
}
P_ORDER = ["prize", "count", "order", "gift"]

EXCLUDE_HEAD = ("合计", "小计", "总计")
YES = ("是", "y", "yes", "true", "1", "排除", "不参与", "√", "✓", "x", "×")
NO = ("", "否", "n", "no", "false", "0", "参与", "-", "—")
BAL_NAME = {"部门": "dept", "性别": "sex"}

ALGO_TEXT_DRAW = (
    "名单先按「工号（没有工号就用姓名）」排序成固定顺序，与表里的行序无关；"
    "随机数用 Python 标准库 random（梅森旋转），种子 = SHA-256(\"draw|\" + 种子文字) 转成整数；"
    "按奖项顺序逐个名额抽：每次在剩余候选人里按权重（没有权重列都算 1）做一次轮盘抽取，"
    "抽中的人移出候选；不允许重复中奖时，已中奖的人不进入后面奖项。"
    "名单哈希 = 每人「工号、姓名、部门、性别、权重、是否排除」一行、排序后整体做 SHA-256。"
    "同一份名单 + 同一种子 + 同样的奖项和规则，任何人重跑都会得到同样结果。")
ALGO_TEXT_GROUP = (
    "名单先按「工号（没有工号就用姓名）」排序成固定顺序；随机数种子 = SHA-256(\"group|\" + 种子文字)。"
    "有均衡要求时，先把第一个均衡项（如部门）的各值随机排序、组内成员随机打乱，再依次轮流发到各组，"
    "这样各组人数差 ≤1、该项每个值在各组的人数差 ≤1；然后随机两两交换做局部调整，"
    "直到同组 / 分开要求和其余均衡项（如性别）都满足或达到尝试上限。"
    "没有均衡要求时，直接随机打乱后轮流发。")


# ---------- 读表 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "").replace("*", "")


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
            if i in used or not h or any(t in h for t in EXCLUDE_HEAD):
                continue
            hit = [a for a in aliases[role] if len(a) > 1 and a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role not in found and i not in used:
            found[role] = i
            used.add(i)
    return found


def find_header(rows, aliases, order, key):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect(r, aliases, order)
        if key not in cols:
            continue
        sc = len(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def read_tables(f):
    """返回 [(表名, 行列表)]"""
    suf = f.suffix.lower()
    if suf in (".csv", ".txt", ".tsv"):
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return [("CSV", [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)])]
    if suf == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        out = []
        for name in wb.sheetnames:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)][:20000]
            if rows:
                out.append((name, rows))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


def cell(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return unicodedata.normalize("NFKC", str(v)).replace(" ", " ").strip()


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = cell(v).replace(",", "")
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return "bad"


def pick_sheet(tables, sheet, aliases, order, key):
    cands = [t for t in tables if not sheet or t[0] == sheet]
    if sheet and not cands:
        raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(t[0] for t in tables)}")
    best = None
    for name, rows in cands:
        hrow, cols = find_header(rows, aliases, order, key)
        if hrow is None:
            continue
        sc = len(cols) + (2 if "名单" in name or "奖项" in name else 0)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def load_roster(path, sheet=None):
    f = hk.need_file(path, ".xlsx", ".xlsm", ".csv", ".txt", ".tsv", ".xls")
    tables = read_tables(f)
    b = pick_sheet(tables, sheet, ALIASES, ROLE_ORDER, "name")
    if not b:
        raise hk.UserError("没认出「姓名」列：表头写上 姓名 / 员工姓名，放在前几行，别合并单元格")
    _, name, rows, hrow, cols = b
    people = []
    for ri in range(hrow + 1, len(rows)):
        r = rows[ri] or []

        def g(role):
            i = cols.get(role)
            return r[i] if i is not None and i < len(r) else None
        vals = [cell(x) for x in r]
        if not any(vals):
            continue
        if any(t in "".join(vals[:3]) for t in EXCLUDE_HEAD):
            continue
        nm = re.sub(r"\s+", "", cell(g("name")))
        no = cell(g("no"))
        wraw = g("weight")
        w = to_num(wraw) if "weight" in cols else 1.0
        if w is None:
            w = 1.0
        exr = cell(g("excl")).lower()
        if exr in YES:
            ex, exbad = True, False
        elif exr in NO:
            ex, exbad = False, False
        else:
            ex, exbad = False, True
        people.append({"row": ri + 1, "name": nm, "no": no, "dept": cell(g("dept")),
                       "sex": norm_sex(cell(g("sex"))), "w": w, "wraw": cell(wraw),
                       "excl": ex, "exraw": cell(g("excl")), "exbad": exbad})
    for p in people:
        p["key"] = p["no"] or p["name"]
    return f, tables, name, cols, people


def norm_sex(s):
    if s in ("男", "m", "M", "男性", "male"):
        return "男"
    if s in ("女", "f", "F", "女性", "female"):
        return "女"
    return s


def load_prizes(tables, sheet=None, quick=None):
    if quick:
        out = []
        for i, q in enumerate(quick, 1):
            m = re.fullmatch(r"\s*(.+?)\s*[=:：]\s*(\d+)\s*", q)
            if not m:
                raise hk.UserError(f"--prize 要写成 一等奖=1 这样：{q}")
            out.append({"row": 0, "name": m.group(1), "n": int(m.group(2)), "nraw": m.group(2),
                        "order": i, "gift": ""})
        return "命令行", out
    b = pick_sheet(tables, sheet, P_ALIASES, P_ORDER, "prize")
    if not b or "count" not in b[4]:
        return None, []
    _, name, rows, hrow, cols = b
    out = []
    for ri in range(hrow + 1, len(rows)):
        r = rows[ri] or []

        def g(role):
            i = cols.get(role)
            return r[i] if i is not None and i < len(r) else None
        nm = cell(g("prize"))
        if not nm or any(t in nm for t in EXCLUDE_HEAD):
            continue
        n = to_num(g("count"))
        o = to_num(g("order"))
        out.append({"row": ri + 1, "name": nm,
                    "n": int(n) if isinstance(n, float) and n.is_integer() and n > 0 else None,
                    "nraw": cell(g("count")),
                    "order": o if isinstance(o, float) else None, "gift": cell(g("gift"))})
    for i, p in enumerate(out):
        p["idx"] = i
    out.sort(key=lambda p: (p["order"] is None, p["order"] or 0, p.get("idx", 0)))
    return name, out


def load_exclude(path, people):
    if not path:
        return [], []
    f = hk.need_file(path, ".xlsx", ".xlsm", ".csv", ".txt", ".tsv")
    vals = []
    if f.suffix.lower() == ".txt":
        vals = [x.strip() for x in re.split(r"[\n,，、;；]", hk.read_text(f)) if x.strip()]
    else:
        for _, rows in read_tables(f):
            hrow, cols = find_header(rows, ALIASES, ROLE_ORDER, "name")
            start = 0 if hrow is None else hrow + 1
            for r in rows[start:]:
                r = r or []
                for role in ("no", "name"):
                    i = (cols or {}).get(role, 0 if role == "name" and hrow is None else None)
                    if i is not None and i < len(r) and cell(r[i]):
                        vals.append(cell(r[i]))
                        break
    by_no = {p["no"]: p for p in people if p["no"]}
    by_name = {}
    for p in people:
        by_name.setdefault(p["name"], []).append(p)
    keys, miss = [], []
    for v in vals:
        v2 = re.sub(r"\s+", "", v)
        if v in by_no:
            keys.append(by_no[v]["key"])
        elif v2 in by_name and len(by_name[v2]) == 1:
            keys.append(by_name[v2][0]["key"])
        elif v2 in by_name:
            miss.append(f"{v}（重名 {len(by_name[v2])} 人，写工号）")
        elif v not in ("姓名", "工号"):
            miss.append(v)
    return list(dict.fromkeys(keys)), miss


# ---------- 检查 ----------

def validate(people, prizes, cols, repeat=False, exclude=()):
    prob = []

    def add(lv, where, what, fix):
        prob.append((lv, where, what, fix))
    seen_no, seen_name = {}, {}
    for p in people:
        w = f"第 {p['row']} 行"
        if not p["name"]:
            add("✘", w, "姓名是空的", "补上姓名，或者整行删掉")
        if p["no"]:
            seen_no.setdefault(p["no"], []).append(p)
        if p["name"]:
            seen_name.setdefault(p["name"], []).append(p)
        if p["w"] == "bad":
            add("✘", f"{w} {p['name']}", f"权重「{p['wraw']}」不是数字", "改成 1、2、0.5 这样的数字；不加权就留空（按 1 算）")
        elif p["w"] <= 0:
            add("⚠", f"{w} {p['name']}", f"权重是 {p['wraw']}，这个人抽不中", "不想让他参与就在「是否排除」写 是；否则改成大于 0 的数")
        if p["exbad"]:
            add("⚠", f"{w} {p['name']}", f"「是否排除」写的是「{p['exraw']}」，认不出，按参与算", "写 是 / 否")
        if "sex" in cols and p["sex"] and p["sex"] not in ("男", "女"):
            add("⚠", f"{w} {p['name']}", f"性别写的是「{p['sex']}」", "写 男 / 女；按性别均衡分组时认不出的单算一类")
    for no, ps in seen_no.items():
        if len(ps) > 1:
            add("✘", "、".join(f"第 {p['row']} 行 {p['name']}" for p in ps), f"工号 {no} 重复",
                "一人一个工号；真是同一个人就删掉多余的行，否则同一个人会多一次机会")
    for nm, ps in seen_name.items():
        if len(ps) > 1:
            nos = [p["no"] for p in ps]
            if all(nos) and len(set(nos)) == len(nos):
                add("⚠", "、".join(f"第 {p['row']} 行" for p in ps), f"重名：{nm} 有 {len(ps)} 个（工号不同）",
                    "工号不同就当不同的人；公示时会带工号尾号区分，确认不是重复登记")
            elif not all(nos):
                add("✘", "、".join(f"第 {p['row']} 行" for p in ps), f"重名：{nm} 有 {len(ps)} 个，而且没有工号区分",
                    "补上工号，否则分不清是两个人还是重复登记")
    if "no" not in cols:
        add("⚠", "整张表", "没有「工号」列，按姓名区分人", "有重名的话一定要加工号列")
    if prizes is not None:
        names = {}
        for z in prizes:
            names.setdefault(z["name"], []).append(z)
            if z["n"] is None:
                add("✘", f"奖项「{z['name']}」", f"名额「{z['nraw']}」不是正整数", "名额写 1、3、10 这样的整数")
        for nm, zs in names.items():
            if len(zs) > 1:
                add("✘", f"奖项「{nm}」", f"奖项重名 {len(zs)} 次", "改成不同名字，比如 二等奖（第一轮）")
        orders = [z["order"] for z in prizes if z["order"] is not None]
        if len(orders) != len(set(orders)):
            add("⚠", "奖项表", "「顺序」有重复", "同顺序的按表里先后抽；想明确就写成 1、2、3")
        total = sum(z["n"] or 0 for z in prizes)
        ex = set(exclude)
        elig = [p for p in people if p["name"] and not p["excl"] and p["key"] not in ex
                and isinstance(p["w"], float) and p["w"] > 0]
        if not repeat and total > len(elig):
            add("✘", "奖项表", f"名额合计 {total} 个，能参与的只有 {len(elig)} 人（已去掉排除和权重≤0 的）",
                "减名额，或者加 --repeat 允许一人中多个奖")
        elif repeat and prizes and max((z["n"] or 0) for z in prizes) > len(elig):
            add("✘", "奖项表", f"单个奖项名额超过可参与人数 {len(elig)}", "减名额")
    return prob


def dump_prob(prob):
    for tag, title in (("✘", "必须改：不改会抽错或者抽不了"), ("⚠", "留意")):
        items = [p for p in prob if p[0] == tag]
        print(f"{tag} {title}（{len(items)}）")
        for i, (_, where, what, fix) in enumerate(items, 1):
            print(f"  {i}. {where}　{what}")
            print(f"     怎么改：{fix}")


# ---------- 核心 ----------

def canon(people):
    return sorted(people, key=lambda p: (p["key"], p["name"], p["dept"]))


def row_line(p):
    w = f"{p['w']:g}" if isinstance(p["w"], float) else p["wraw"]
    return f"{p['no']}\t{p['name']}\t{p['dept']}\t{p['sex']}\t{w}\t{int(p['excl'])}"


def list_hash(people):
    return hashlib.sha256("\n".join(sorted(row_line(p) for p in people)).encode("utf-8")).hexdigest()


def row_prints(people):
    return {p["key"]: hashlib.sha256(row_line(p).encode("utf-8")).hexdigest()[:12] for p in people}


def make_rng(seed, tag):
    return random.Random(int.from_bytes(hashlib.sha256(f"{tag}|{seed}".encode("utf-8")).digest(), "big"))


def need_clean(people):
    nos = [p["key"] for p in people]
    if len(nos) != len(set(nos)):
        dup = sorted({k for k in nos if nos.count(k) > 1})
        raise hk.UserError(f"名单里有重复的工号/姓名：{'、'.join(dup[:5])}；先跑 check 改掉再抽")
    bad = [p for p in people if p["w"] == "bad"]
    if bad:
        raise hk.UserError(f"第 {bad[0]['row']} 行权重「{bad[0]['wraw']}」不是数字；先跑 check 改掉再抽")
    if any(not p["name"] for p in people):
        raise hk.UserError("名单里有空姓名的行；先跑 check 改掉再抽")


def do_draw(people, prizes, seed, repeat, exclude):
    ex = set(exclude)
    pool = [p for p in canon(people) if not p["excl"] and p["key"] not in ex and p["w"] > 0]
    rng = make_rng(seed, "draw")
    won, res, short = set(), [], []
    for z in prizes:
        cand = [p for p in pool if repeat or p["key"] not in won]
        for k in range(1, z["n"] + 1):
            if not cand:
                short.append((z["name"], z["n"] - k + 1))
                break
            tot = sum(p["w"] for p in cand)
            r = rng.random() * tot
            acc, idx = 0.0, len(cand) - 1
            for i, p in enumerate(cand):
                acc += p["w"]
                if r < acc:
                    idx = i
                    break
            p = cand.pop(idx)
            won.add(p["key"])
            res.append({"奖项": z["name"], "序号": k, "工号": p["no"], "姓名": p["name"], "部门": p["dept"],
                        "key": p["key"]})
    return res, short, len(pool)


def group_sizes(n, size, groups):
    if groups:
        G = groups
    elif size:
        G = math.ceil(n / size)
    else:
        raise hk.UserError("分组要写 --size 每组几人 或 --groups 分几组")
    if G < 1 or G > n:
        raise hk.UserError(f"分 {G} 组不行：参与的有 {n} 人")
    return G


def parse_sets(items, people, what):
    by_no = {p["no"]: p for p in people if p["no"]}
    by_name = {}
    for p in people:
        by_name.setdefault(p["name"], []).append(p)
    out = []
    for s in items or []:
        ks = []
        for v in [x.strip() for x in re.split(r"[,，、;；/\s]+", s) if x.strip()]:
            if v in by_no:
                ks.append(by_no[v]["key"])
            elif v in by_name and len(by_name[v]) == 1:
                ks.append(by_name[v][0]["key"])
            elif v in by_name:
                raise hk.UserError(f"{what}里的「{v}」重名，写工号")
            else:
                raise hk.UserError(f"{what}里的「{v}」名单里没有")
        if len(set(ks)) < 2:
            raise hk.UserError(f"{what}「{s}」至少要两个人")
        out.append(list(dict.fromkeys(ks)))
    return out


def do_group(people, seed, G, balance, together, apart, exclude):
    ex = set(exclude)
    pool = [p for p in canon(people) if not p["excl"] and p["key"] not in ex]
    n = len(pool)
    rng = make_rng(seed, "group")
    if balance:
        a0 = balance[0]
        vals = sorted({p[a0] for p in pool})
        rng.shuffle(vals)
        seq = []
        for v in vals:
            mem = [p for p in pool if p[a0] == v]
            rng.shuffle(mem)
            seq += mem
    else:
        seq = list(pool)
        rng.shuffle(seq)
    grp = {p["key"]: i % G for i, p in enumerate(seq)}
    sizes = [sum(1 for v in grp.values() if v == g) for g in range(G)]
    for s in together:
        if len(s) > min(sizes):
            raise hk.UserError(f"同组要求有 {len(s)} 人，比最小的组（{min(sizes)} 人）还多")
    byk = {p["key"]: p for p in pool}
    for s in together + apart:
        for k in s:
            if k not in byk:
                raise hk.UserError(f"同组/分开要求里的 {k} 被排除了，不参与分组")
    cnt = {}
    for p in pool:
        for a in balance:
            cnt.setdefault((a, p[a]), [0] * G)[grp[p["key"]]] += 1
    member = {}
    for i, s in enumerate(together):
        for k in s:
            member.setdefault(k, []).append(("t", i))
    for i, s in enumerate(apart):
        for k in s:
            member.setdefault(k, []).append(("a", i))

    def spread(c):
        return max(0, max(c) - min(c) - 1)

    def ccost(kind, i):
        if kind == "t":
            return len({grp[k] for k in together[i]}) - 1
        gs = [grp[k] for k in apart[i]]
        return sum(gs.count(g) - 1 for g in set(gs))

    def total():
        c = sum(ccost("t", i) for i in range(len(together))) + sum(ccost("a", i) for i in range(len(apart)))
        b = sum(spread(v) for v in cnt.values())
        return c * 1000 + b * 10

    cost = total()
    keys = [p["key"] for p in seq]
    limit = 400 * n + 2000
    it = 0
    while cost > 0 and it < limit:
        it += 1
        x, y = rng.randrange(n), rng.randrange(n)
        kx, ky = keys[x], keys[y]
        gx, gy = grp[kx], grp[ky]
        if gx == gy:
            continue
        px, py = byk[kx], byk[ky]
        touched = set()
        for a in balance:
            if px[a] != py[a]:
                touched.add((a, px[a]))
                touched.add((a, py[a]))
        cons = set(member.get(kx, []) + member.get(ky, []))
        if not touched and not cons:
            continue
        before = sum(spread(cnt[t]) for t in touched) * 10 + sum(ccost(*c) for c in cons) * 1000

        def apply(src, dst, p):
            for a in balance:
                cnt[(a, p[a])][src] -= 1
                cnt[(a, p[a])][dst] += 1
        apply(gx, gy, px)
        apply(gy, gx, py)
        grp[kx], grp[ky] = gy, gx
        after = sum(spread(cnt[t]) for t in touched) * 10 + sum(ccost(*c) for c in cons) * 1000
        if after <= before:
            cost += after - before
        else:
            apply(gy, gx, px)
            apply(gx, gy, py)
            grp[kx], grp[ky] = gx, gy
    groups = [[] for _ in range(G)]
    for p in pool:
        groups[grp[p["key"]]].append(p)
    for g in groups:
        g.sort(key=lambda p: (p["dept"], p["key"]))
    return groups, pool, it


def group_report(groups, balance, together, apart, byk):
    """返回 [(项目, 结果, 说明)]"""
    out = []
    G = len(groups)
    sz = [len(g) for g in groups]
    out.append(("各组人数", "✔" if max(sz) - min(sz) <= 1 else "✘", f"{min(sz)}–{max(sz)} 人"))
    for a in balance:
        label = "部门" if a == "dept" else "性别"
        worst, bad = 0, []
        vals = sorted({p[a] for g in groups for p in g})
        for v in vals:
            c = [sum(1 for p in g if p[a] == v) for g in groups]
            d = max(c) - min(c)
            worst = max(worst, d)
            if d > 1:
                bad.append(f"{v or '（空）'} 差 {d}")
        out.append((f"按{label}均衡", "✔" if worst <= 1 else "✘",
                    f"每个{label}在各组人数最多差 {worst}" + ("；" + "、".join(bad) if bad else "")))
    where = {p["key"]: i for i, g in enumerate(groups) for p in g}
    for s in together:
        ok = len({where[k] for k in s}) == 1
        out.append(("同组：" + "、".join(byk[k]["name"] for k in s), "✔" if ok else "✘",
                    "在第 %s 组" % "、".join(str(x + 1) for x in sorted({where[k] for k in s}))))
    for s in apart:
        gs = [where[k] for k in s]
        ok = len(set(gs)) == len(gs)
        out.append(("分开：" + "、".join(byk[k]["name"] for k in s), "✔" if ok else "✘",
                    "分别在第 " + "、".join(str(x + 1) for x in gs) + " 组"))
    return out


# ---------- 输出 ----------

def mask_name(s):
    n = len(s)
    if n <= 1:
        return s
    if n == 2:
        return s[0] + "*"
    return s[0] + "*" * (n - 2) + s[-1]


def mask_no(s):
    if not s:
        return ""
    return "*" * max(len(s) - 3, 1) + s[-3:] if len(s) > 3 else "*" + s[-1:]


CSS = """
*{box-sizing:border-box}body{margin:0;font-family:"PingFang SC","Microsoft YaHei","Noto Sans CJK SC",sans-serif;
background:#f6f3ee;color:#222}.wrap{max-width:960px;margin:0 auto;padding:28px 20px 48px}
h1{margin:0 0 6px;font-size:30px;text-align:center;color:#a8261d;letter-spacing:2px}
.sub{text-align:center;color:#666;font-size:14px;margin-bottom:22px}
.card{background:#fff;border-radius:10px;padding:18px 20px;margin:16px 0;box-shadow:0 1px 4px rgba(0,0,0,.08)}
h2{margin:0 0 12px;font-size:20px;color:#a8261d;border-left:5px solid #d4a017;padding-left:10px}
h2 small{font-size:13px;color:#888;font-weight:normal;margin-left:8px}
.grid{display:flex;flex-wrap:wrap;gap:10px}
.p{min-width:120px;flex:0 0 auto;border:1px solid #eadfc8;background:#fffaf0;border-radius:8px;padding:8px 12px;text-align:center}
.p b{display:block;font-size:18px}.p span{font-size:12px;color:#777}
table{border-collapse:collapse;width:100%;font-size:13px}td,th{border:1px solid #e5e5e5;padding:6px 8px;text-align:left}
th{background:#f3ede2}.meta td:first-child{width:130px;color:#666;white-space:nowrap}
.mono{font-family:Menlo,Consolas,monospace;word-break:break-all}.note{font-size:12px;color:#777;line-height:1.7}
@media print{body{background:#fff}.card{box-shadow:none;border:1px solid #ddd;break-inside:avoid}}
"""


def page(title, sub, body):
    return ("<!DOCTYPE html>\n<html lang=\"zh-CN\"><head><meta charset=\"utf-8\">"
            "<meta name=\"viewport\" content=\"width=device-width,initial-scale=1\">"
            f"<title>{html.escape(title)}</title><style>{CSS}</style></head><body><div class=\"wrap\">"
            f"<h1>{html.escape(title)}</h1><div class=\"sub\">{html.escape(sub)}</div>{body}</div></body></html>\n")


def meta_table(rows):
    return "<table class=\"meta\">" + "".join(
        f"<tr><td>{html.escape(a)}</td><td class=\"{'mono' if m else ''}\">{html.escape(str(b))}</td></tr>"
        for a, b, m in rows) + "</table>"


def person_card(name, no, dept, mask):
    nm = mask_name(name) if mask else name
    tail = (f"工号 {mask_no(no)}" if mask else f"工号 {no}") if no else ""
    extra = " · ".join(x for x in (dept, tail) if x)
    return f"<div class=\"p\"><b>{html.escape(nm)}</b><span>{html.escape(extra)}</span></div>"


def xlsx_sheet(ws, head, rows, widths):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="F3EDE2")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(rows, 2):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"


def record_md(rec, lines):
    out = [f"# {rec['类型']}记录", "",
           f"- 时间：{rec['时间']}",
           f"- 种子：`{rec['种子']}`（{rec['种子来源']}）",
           f"- 名单文件：{rec['名单文件']}（{rec['名单人数']} 人，参与 {rec['参与人数']} 人）",
           f"- 名单哈希（SHA-256）：`{rec['名单哈希']}`",
           f"- 算法版本：{rec['算法版本']}　工具：{rec['工具']}", ""]
    out += lines
    out += ["", "## 算法说明", "", rec["算法说明"], "",
            "## 怎么复核", "",
            "拿这份记录的 .json 和当时的名单文件，运行 `verify 记录.json 名单.xlsx`：",
            "先比名单哈希（名单改过一个字都会对不上，并列出是哪几行），再用记录里的种子重抽一遍，"
            "结果和记录逐条比对。", ""]
    return "\n".join(out)


def out_dir(a):
    return Path(a.out_dir).expanduser() if getattr(a, "out_dir", None) else Path.cwd()


def get_seed(a):
    if a.seed:
        return str(a.seed).strip(), "现场指定"
    return secrets.token_hex(8), "自动生成"


def cmd_draw(a):
    f, tables, sheet, cols, people = load_roster(a.file, a.sheet)
    psrc = hk.need_file(a.prizes, ".xlsx", ".xlsm", ".csv") if a.prizes else None
    psheet, prizes = load_prizes(read_tables(psrc) if psrc else tables, None, a.prize)
    if not prizes:
        raise hk.UserError("没找到奖项：在名单 Excel 里加一张「奖项」表（奖项、名额、顺序），"
                           "或者 --prizes 奖项.xlsx，或者 --prize 一等奖=1 --prize 二等奖=3")
    excl, miss = load_exclude(a.exclude, people)
    need_clean(people)
    prob = validate(people, prizes, cols, a.repeat, excl)
    bad = [p for p in prob if p[0] == "✘"]
    if bad:
        dump_prob(bad)
        raise hk.UserError("名单或奖项有必须改的问题，先改掉再抽（check 可以单独看）")
    seed, src = get_seed(a)
    res, short, npool = do_draw(people, prizes, seed, a.repeat, excl)
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    title = a.title or "抽奖结果公示"
    rec = {"工具": TOOL, "算法版本": ALGO, "类型": "抽奖", "标题": title, "时间": now, "种子": seed, "种子来源": src,
           "名单文件": f.name, "名单工作表": sheet, "名单人数": len(people), "参与人数": npool,
           "名单哈希": list_hash(people),
           "规则": {"允许重复中奖": bool(a.repeat), "排除名单": excl, "名单里标了排除": sum(p["excl"] for p in people),
                  "按权重": "weight" in cols},
           "奖项": [{"奖项": z["name"], "名额": z["n"], "顺序": i + 1, "奖品": z["gift"]} for i, z in enumerate(prizes)],
           "结果": [{k: v for k, v in r.items() if k != "key"} | {"key": r["key"]} for r in res],
           "名额空缺": [{"奖项": s[0], "空缺": s[1]} for s in short],
           "逐行指纹": row_prints(people), "算法说明": ALGO_TEXT_DRAW}
    od = out_dir(a)
    stem = a.name or "抽奖"
    fx = hk.new_path(od / f"{stem}结果.xlsx")
    fh = hk.new_path(od / f"{stem}公示.html")
    fj = hk.new_path(od / f"{stem}记录.json")
    fm = hk.new_path(od / f"{stem}记录.md")

    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "中奖名单"
    xlsx_sheet(ws, ["奖项", "序号", "姓名", "工号", "部门", "奖品"],
               [[r["奖项"], r["序号"], r["姓名"], r["工号"], r["部门"],
                 next((z["gift"] for z in prizes if z["name"] == r["奖项"]), "")] for r in res],
               [14, 6, 12, 12, 16, 20])
    ws = wb.create_sheet("按奖项")
    xlsx_sheet(ws, ["顺序", "奖项", "名额", "抽中", "空缺", "中奖人"],
               [[i + 1, z["name"], z["n"], sum(1 for r in res if r["奖项"] == z["name"]),
                 z["n"] - sum(1 for r in res if r["奖项"] == z["name"]),
                 "、".join(r["姓名"] for r in res if r["奖项"] == z["name"])] for i, z in enumerate(prizes)],
               [6, 14, 6, 6, 6, 60])
    ws = wb.create_sheet("参与名单")
    wonmap = {}
    for r in res:
        wonmap.setdefault(r["key"], []).append(r["奖项"])
    ex = set(excl)
    rows = []
    for p in canon(people):
        st = "、".join(wonmap.get(p["key"], [])) or ("排除（名单标记）" if p["excl"] else
                                                   "排除（排除名单）" if p["key"] in ex else
                                                   "不参与（权重≤0）" if p["w"] <= 0 else "未中奖")
        rows.append([p["row"], p["name"], p["no"], p["dept"], p["sex"], p["w"], st])
    xlsx_sheet(ws, ["原表行", "姓名", "工号", "部门", "性别", "权重", "结果"], rows, [8, 12, 12, 16, 6, 8, 22])
    ws = wb.create_sheet("记录")
    xlsx_sheet(ws, ["项目", "内容"], [["时间", now], ["种子", seed], ["种子来源", src], ["名单文件", f.name],
                                    ["名单哈希", rec["名单哈希"]], ["参与人数", npool],
                                    ["允许重复中奖", "是" if a.repeat else "否"], ["算法版本", ALGO],
                                    ["算法说明", ALGO_TEXT_DRAW]], [14, 100])
    wb.save(str(fx))

    body = ""
    for i, z in enumerate(prizes):
        rs = [r for r in res if r["奖项"] == z["name"]]
        gift = f"　奖品：{z['gift']}" if z["gift"] else ""
        body += (f"<div class=\"card\"><h2>{html.escape(z['name'])}<small>名额 {z['n']}　抽中 {len(rs)}"
                 f"{html.escape(gift)}</small></h2><div class=\"grid\">"
                 + "".join(person_card(r["姓名"], r["工号"], r["部门"], a.mask) for r in rs) + "</div></div>")
    body += "<div class=\"card\"><h2>抽签记录</h2>" + meta_table([
        ("抽签时间", now, False), ("随机种子", seed, True), ("名单哈希", rec["名单哈希"], True),
        ("参与人数", f"{npool} 人（名单 {len(people)} 人）", False),
        ("规则", ("允许一人中多个奖" if a.repeat else "已中奖的不再参与后面的奖项")
         + (f"；排除 {len(excl) + rec['规则']['名单里标了排除']} 人" if excl or rec['规则']['名单里标了排除'] else ""), False),
    ]) + (f"<p class=\"note\">{html.escape(ALGO_TEXT_DRAW)}<br>复核方法：用记录文件和同一份名单运行 verify，"
          "名单哈希和抽签结果都对得上即为未改动。</p></div>")
    fh.write_text(page(title, f"{now} · 共 {len(res)} 人中奖", body), encoding="utf-8")
    fj.write_text(json.dumps(rec, ensure_ascii=False, indent=1), encoding="utf-8")
    lines = ["## 结果", "", "| 奖项 | 序号 | 姓名 | 工号 | 部门 |", "|---|---|---|---|---|"]
    lines += [f"| {r['奖项']} | {r['序号']} | {r['姓名']} | {r['工号']} | {r['部门']} |" for r in res]
    if short:
        lines += ["", "名额空缺：" + "、".join(f"{s[0]} 缺 {s[1]} 个" for s in short)]
    fm.write_text(record_md(rec, lines), encoding="utf-8")

    print(f"读表：{f.name}（工作表「{sheet}」）{len(people)} 人，参与 {npool} 人；奖项来自「{psheet}」")
    print("认出列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    if miss:
        print("⚠ 排除名单里这些对不上名单，没排除：" + "、".join(miss))
    print(f"种子：{seed}（{src}）　名单哈希：{rec['名单哈希'][:16]}…")
    print("规则：" + ("允许重复中奖" if a.repeat else "已中奖的不再参与后面的奖项"))
    for z in prizes:
        rs = [r for r in res if r["奖项"] == z["name"]]
        print(f"\n【{z['name']}】{len(rs)}/{z['n']}")
        for r in rs:
            print(f"  {r['序号']:>2}. {r['姓名']}　{r['工号']}　{r['部门']}")
    if short:
        print("\n⚠ 名额空缺：" + "、".join(f"{s[0]} 缺 {s[1]} 个" for s in short))
    for p in prob:
        if p[0] == "⚠":
            print(f"⚠ {p[1]}：{p[2]}")
    print(f"\n已生成：\n  {fx}\n  {fh}" + ("（姓名已打码）" if a.mask else "") + f"\n  {fj}\n  {fm}")
    print(f"复核：verify {fj.name} {f.name}")
    return 0


def cmd_group(a):
    f, tables, sheet, cols, people = load_roster(a.file, a.sheet)
    excl, miss = load_exclude(a.exclude, people)
    need_clean(people)
    if a.balance is None:
        bal = ["dept"] if "dept" in cols else []
    elif a.balance.strip() in ("", "无", "none", "不"):
        bal = []
    else:
        bal = []
        for x in re.split(r"[,，、/\s]+", a.balance.strip()):
            if x not in BAL_NAME:
                raise hk.UserError(f"--balance 只认 部门、性别：{x}")
            if BAL_NAME[x] not in cols:
                raise hk.UserError(f"名单里没有「{x}」列，没法按{x}均衡")
            bal.append(BAL_NAME[x])
        bal = list(dict.fromkeys(bal))
    ex = set(excl)
    n = sum(1 for p in people if not p["excl"] and p["key"] not in ex)
    G = group_sizes(n, a.size, a.groups)
    together = parse_sets(a.together, people, "同组要求")
    apart = parse_sets(a.apart, people, "分开要求")
    for s in apart:
        if len(s) > G:
            raise hk.UserError(f"分开要求有 {len(s)} 人，但只有 {G} 组")
    seed, src = get_seed(a)
    groups, pool, it = do_group(people, seed, G, bal, together, apart, excl)
    byk = {p["key"]: p for p in pool}
    rep = group_report(groups, bal, together, apart, byk)
    names = [x.strip() for x in re.split(r"[,，、]", a.names)] if a.names else []
    gname = [names[i] if i < len(names) and names[i] else f"第{i + 1}组" for i in range(G)]
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    title = a.title or "分组结果公示"
    rec = {"工具": TOOL, "算法版本": ALGO, "类型": "分组", "标题": title, "时间": now, "种子": seed, "种子来源": src,
           "名单文件": f.name, "名单工作表": sheet, "名单人数": len(people), "参与人数": len(pool),
           "名单哈希": list_hash(people),
           "规则": {"组数": G, "每组人数": a.size, "均衡": [k for k, v in BAL_NAME.items() if v in bal],
                  "同组": together, "分开": apart, "排除名单": excl, "组名": gname},
           "结果": [{"组": gname[i], "工号": p["no"], "姓名": p["name"], "部门": p["dept"], "性别": p["sex"],
                   "key": p["key"]} for i, g in enumerate(groups) for p in g],
           "核对": [{"项目": x[0], "结果": x[1], "说明": x[2]} for x in rep],
           "逐行指纹": row_prints(people), "算法说明": ALGO_TEXT_GROUP}
    od = out_dir(a)
    stem = a.name or "分组"
    fx = hk.new_path(od / f"{stem}结果.xlsx")
    fh = hk.new_path(od / f"{stem}公示.html")
    fj = hk.new_path(od / f"{stem}记录.json")
    fm = hk.new_path(od / f"{stem}记录.md")

    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "分组名单"
    xlsx_sheet(ws, ["组", "组内序号", "姓名", "工号", "部门", "性别"],
               [[gname[i], j + 1, p["name"], p["no"], p["dept"], p["sex"]]
                for i, g in enumerate(groups) for j, p in enumerate(g)], [10, 8, 12, 12, 16, 6])
    ws = wb.create_sheet("各组构成")
    depts = sorted({p["dept"] for p in pool})
    sexes = sorted({p["sex"] for p in pool}) if "sex" in cols else []
    xlsx_sheet(ws, ["组", "人数"] + [d or "（无部门）" for d in depts] + [s or "（性别空）" for s in sexes],
               [[gname[i], len(g)] + [sum(1 for p in g if p["dept"] == d) for d in depts]
                + [sum(1 for p in g if p["sex"] == s) for s in sexes] for i, g in enumerate(groups)],
               [10, 6] + [10] * (len(depts) + len(sexes)))
    ws = wb.create_sheet("核对")
    xlsx_sheet(ws, ["项目", "结果", "说明"], [list(x) for x in rep], [30, 6, 60])
    ws = wb.create_sheet("记录")
    xlsx_sheet(ws, ["项目", "内容"], [["时间", now], ["种子", seed], ["种子来源", src], ["名单文件", f.name],
                                    ["名单哈希", rec["名单哈希"]], ["参与人数", len(pool)], ["组数", G],
                                    ["算法版本", ALGO], ["算法说明", ALGO_TEXT_GROUP]], [14, 100])
    wb.save(str(fx))

    body = ""
    for i, g in enumerate(groups):
        body += (f"<div class=\"card\"><h2>{html.escape(gname[i])}<small>{len(g)} 人</small></h2><div class=\"grid\">"
                 + "".join(person_card(p["name"], p["no"], p["dept"], a.mask) for p in g) + "</div></div>")
    body += "<div class=\"card\"><h2>分组记录</h2>" + meta_table([
        ("分组时间", now, False), ("随机种子", seed, True), ("名单哈希", rec["名单哈希"], True),
        ("参与人数", f"{len(pool)} 人，分 {G} 组", False),
        ("均衡", "、".join(rec["规则"]["均衡"]) or "不均衡，纯随机", False),
    ] + [(x[0], f"{x[1]} {x[2]}", False) for x in rep]) + (
        f"<p class=\"note\">{html.escape(ALGO_TEXT_GROUP)}</p></div>")
    fh.write_text(page(title, f"{now} · {len(pool)} 人分 {G} 组", body), encoding="utf-8")
    fj.write_text(json.dumps(rec, ensure_ascii=False, indent=1), encoding="utf-8")
    lines = ["## 结果", ""]
    for i, g in enumerate(groups):
        lines.append(f"- **{gname[i]}**（{len(g)} 人）：" + "、".join(p["name"] for p in g))
    lines += ["", "## 核对", "", "| 项目 | 结果 | 说明 |", "|---|---|---|"]
    lines += [f"| {x[0]} | {x[1]} | {x[2]} |" for x in rep]
    fm.write_text(record_md(rec, lines), encoding="utf-8")

    print(f"读表：{f.name}（工作表「{sheet}」）{len(people)} 人，参与 {len(pool)} 人，分 {G} 组")
    if miss:
        print("⚠ 排除名单里这些对不上名单，没排除：" + "、".join(miss))
    print(f"种子：{seed}（{src}）　名单哈希：{rec['名单哈希'][:16]}…")
    for i, g in enumerate(groups):
        print(f"  {gname[i]}（{len(g)}）：" + "、".join(p["name"] for p in g))
    print("\n核对：")
    for x in rep:
        print(f"  {x[1]} {x[0]}：{x[2]}")
    if any(x[1] == "✘" for x in rep):
        print("  有要求没满足：同组 / 分开 / 均衡要求互相冲突时以同组 / 分开优先，换个种子或放宽要求再试。")
    print(f"\n已生成：\n  {fx}\n  {fh}" + ("（姓名已打码）" if a.mask else "") + f"\n  {fj}\n  {fm}")
    print(f"复核：verify {fj.name} {f.name}")
    return 0


def cmd_verify(a):
    rf = hk.need_file(a.record, ".json")
    try:
        rec = json.loads(hk.read_text(rf))
        kind, seed = rec["类型"], rec["种子"]
    except (ValueError, KeyError, TypeError):
        raise hk.UserError(f"{rf.name} 不是本工具出的抽签记录（.json）")
    if rec.get("算法版本") != ALGO:
        print(f"⚠ 记录的算法版本是 {rec.get('算法版本')}，当前是 {ALGO}，结果可能对不上")
    f, tables, sheet, cols, people = load_roster(a.file, a.sheet)
    ok = True
    h = list_hash(people)
    print(f"复核{kind}记录：{rf.name}（{rec['时间']}，种子 {seed}）")
    print(f"名单：{f.name}　{len(people)} 人（记录里 {rec['名单人数']} 人）")
    if h == rec["名单哈希"]:
        print(f"✔ 名单哈希一致：{h[:16]}…")
    else:
        ok = False
        print(f"✘ 名单哈希不一致：记录 {rec['名单哈希'][:16]}…，现在 {h[:16]}…")
        old, new = rec.get("逐行指纹", {}), row_prints(people)
        byk = {p["key"]: p for p in people}
        chg = [k for k in new if k in old and new[k] != old[k]]
        add = [k for k in new if k not in old]
        rem = [k for k in old if k not in new]
        for k in chg:
            print(f"   改过：{byk[k]['name']}（{k}，第 {byk[k]['row']} 行）")
        for k in add:
            print(f"   新增：{byk[k]['name']}（{k}，第 {byk[k]['row']} 行）")
        for k in rem:
            print(f"   少了：{k}")
    try:
        need_clean(people)
    except hk.UserError as e:
        print(f"✘ 现在的名单没法重抽：{e}")
        print("\n结论：✘ 和记录不一致。")
        return 1
    rule = rec["规则"]
    if kind == "抽奖":
        prizes = [{"name": z["奖项"], "n": z["名额"], "gift": z.get("奖品", "")} for z in rec["奖项"]]
        res, short, _ = do_draw(people, prizes, seed, rule["允许重复中奖"], rule["排除名单"])
        got = [(r["奖项"], r["序号"], r["key"]) for r in res]
        want = [(r["奖项"], r["序号"], r["key"]) for r in rec["结果"]]
    else:
        together = [list(s) for s in rule["同组"]]
        apart = [list(s) for s in rule["分开"]]
        bal = [BAL_NAME[x] for x in rule["均衡"]]
        try:
            groups, _, _ = do_group(people, seed, rule["组数"], bal, together, apart, rule["排除名单"])
        except hk.UserError as e:
            print(f"✘ 按记录的规则重新分组失败：{e}")
            print("\n结论：✘ 和记录不一致。")
            return 1
        names = rule["组名"]
        got = sorted((names[i], p["key"]) for i, g in enumerate(groups) for p in g)
        want = sorted((r["组"], r["key"]) for r in rec["结果"])
    if got == want:
        print(f"✔ 用记录里的种子重跑，{len(want)} 条结果逐条一致")
    else:
        ok = False
        diff = len(set(got) ^ set(want))
        print(f"✘ 用记录里的种子重跑，结果和记录不一样（{diff} 处不同）")
        for x in [w for w in want if w not in got][:8]:
            print(f"   记录里有、重跑没有：{' '.join(map(str, x))}")
        for x in [g for g in got if g not in want][:8]:
            print(f"   重跑有、记录里没有：{' '.join(map(str, x))}")
    print("\n结论：" + ("✔ 名单没改过，结果可以复现。" if ok else "✘ 和记录不一致：名单改过，或者记录被改过。"))
    return 0 if ok else 1


def cmd_check(a):
    f, tables, sheet, cols, people = load_roster(a.file, a.sheet)
    psrc = hk.need_file(a.prizes, ".xlsx", ".xlsm", ".csv") if a.prizes else None
    psheet, prizes = load_prizes(read_tables(psrc) if psrc else tables, None, a.prize)
    excl, miss = load_exclude(a.exclude, people)
    prob = validate(people, prizes if psheet else None, cols, a.repeat, excl)
    print(f"名单检查：{f.name}（工作表「{sheet}」）{len(people)} 人")
    print("认出列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    print(f"名单哈希（SHA-256）：{list_hash(people)}　抽之前可以先公布，抽完后记录里的哈希应该和它一样")
    nex = sum(p["excl"] for p in people)
    print(f"名单里标了排除 {nex} 人" + (f"，排除名单对上 {len(excl)} 人" if a.exclude else ""))
    if miss:
        prob.append(("⚠", "排除名单", "这些对不上名单：" + "、".join(miss), "核对姓名或改写工号"))
    if psheet:
        print(f"奖项（来自「{psheet}」）：" + "、".join(f"{z['name']}×{z['nraw']}" for z in prizes)
              + f"，合计 {sum(z['n'] or 0 for z in prizes)} 个名额")
    else:
        print("没找到奖项表：只查名单（抽奖前在 Excel 里加一张「奖项」表：奖项、名额、顺序）")
    if "dept" in cols:
        ds = {}
        for p in people:
            ds[p["dept"] or "（空）"] = ds.get(p["dept"] or "（空）", 0) + 1
        print("部门人数：" + "、".join(f"{k} {v}" for k, v in sorted(ds.items(), key=lambda x: -x[1])))
    print()
    dump_prob(prob)
    nb = sum(1 for p in prob if p[0] == "✘")
    print(f"\n合计：✘ {nb} 条，⚠ {len(prob) - nb} 条")
    print("先把 ✘ 改掉再抽。" if nb else "✘ 没有；可以 draw 抽奖或 group 分组。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    od = out_dir(a)
    out = hk.new_path(od / "抽奖名单.xlsx")
    depts = [("研发部", 12), ("销售部", 10), ("市场部", 8), ("财务部", 6), ("行政部", 4)]
    sur = "王李张刘陈杨黄赵吴周徐孙马朱胡郭何林罗高"
    giv = ["伟", "芳", "娜", "敏", "静", "强", "磊", "洋", "艳", "勇", "军", "杰", "娟", "涛", "明", "超",
           "秀英", "丽", "霞", "平", "刚", "桂英", "建华", "晓东", "雨萱", "子轩", "浩然", "欣怡", "梓涵", "宇航"]
    rows, k = [], 0
    for d, n in depts:
        for _ in range(n):
            k += 1
            nm = sur[(k * 7) % len(sur)] + giv[(k * 11) % len(giv)]
            sex = "女" if k % 3 == 0 or k % 5 == 0 else "男"
            w = 2 if k % 9 == 0 else 1
            rows.append([f"E{k:03d}", nm, d, sex, w, ""])
    rows[5][1] = rows[20][1]          # 一对重名（工号不同）
    rows[3][5] = "是"                  # 评委不参与
    rows[30][5] = "是"
    wb = Workbook()
    ws = wb.active
    ws.title = "名单"
    xlsx_sheet(ws, ["工号", "姓名", "部门", "性别", "权重", "是否排除"], rows, [10, 10, 10, 6, 6, 10])
    ws = wb.create_sheet("奖项")
    xlsx_sheet(ws, ["顺序", "奖项", "名额", "奖品"],
               [[1, "三等奖", 6, "保温杯"], [2, "二等奖", 3, "蓝牙耳机"], [3, "一等奖", 1, "平板电脑"],
                [4, "特等奖", 1, "年假两天"]], [6, 10, 6, 16])
    wb.save(str(out))
    print(f"已存：{out}")
    print(f"两张表：「名单」{len(rows)} 人（研发 12、销售 10、市场 8、财务 6、行政 4，有性别和权重列），"
          "「奖项」三等奖 6、二等奖 3、一等奖 1、特等奖 1，按顺序抽。")
    print("里面故意放了：一对重名（工号不同，check 会提醒）、2 人标了「是否排除=是」（评委）、"
          "几个人权重 2（老员工多一签）。")
    print("\n接着跑：check 抽奖名单.xlsx　→　draw 抽奖名单.xlsx　或　group 抽奖名单.xlsx --groups 5 --balance 部门,性别")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读名单 Excel、能写结果 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt（只用 CSV 名单也得装，结果要写 Excel）")
    r1, r2 = make_rng("doctor", "draw"), make_rng("doctor", "draw")
    same = [r1.random() for _ in range(5)] == [r2.random() for _ in range(5)]
    print("随机数自检：" + ("✔ 同种子两次结果一致" if same else "✘ 同种子结果不一致"))
    ok = ok and same
    print("公示页 HTML 单文件、CSS 内联，离线能打开；记录 JSON/Markdown 只用标准库。")
    print("这个技能在本机运行：不联网、不用 Key、不上传名单，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ld.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def common(c, out=True):
        c.add_argument("file", help="名单 Excel / CSV")
        c.add_argument("--sheet", help="名单在哪张表（不指定就自动找）")
        c.add_argument("--exclude", help="排除名单文件（txt 一行一个，或 Excel/CSV 里的工号、姓名）")
        if out:
            c.add_argument("--seed", help="随机种子（不写就自动生成，写进记录）")
            c.add_argument("--mask", action="store_true", help="公示页姓名打码，如 张*三")
            c.add_argument("--title", help="公示页标题")
            c.add_argument("--name", help="输出文件名前缀（默认 抽奖 / 分组）")
            c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("draw", help="按奖项顺序抽奖，出结果 Excel、公示 HTML、抽签记录")
    common(c)
    c.add_argument("--prizes", help="奖项表文件（不写就在名单 Excel 里找「奖项」表）")
    c.add_argument("--prize", action="append", help="直接写奖项，如 --prize 一等奖=1，可写多次，按先后抽")
    c.add_argument("--repeat", action="store_true", help="允许已中奖的人继续参与后面的奖项")
    c = s.add_parser("group", help="随机分组，可按部门/性别均衡、指定同组/分开")
    common(c)
    c.add_argument("--size", type=int, help="每组几人")
    c.add_argument("--groups", type=int, help="分几组")
    c.add_argument("--balance", help="按什么均衡：部门 / 性别 / 部门,性别 / 无（默认有部门列就按部门）")
    c.add_argument("--together", action="append", help="必须同组的人，如 \"张三,李四\"，可写多次")
    c.add_argument("--apart", action="append", help="必须分开的人，如 \"王五,赵六\"，可写多次")
    c.add_argument("--names", help="组名，逗号分隔，如 红队,蓝队,绿队")
    c = s.add_parser("verify", help="用抽签记录 JSON 和名单复核结果")
    c.add_argument("record", help="抽奖记录.json / 分组记录.json")
    c.add_argument("file", help="当时用的名单")
    c.add_argument("--sheet")
    c = s.add_parser("check", help="查名单：重名、重工号、空名、权重、名额超人数")
    common(c, out=False)
    c.add_argument("--prizes")
    c.add_argument("--prize", action="append")
    c.add_argument("--repeat", action="store_true")
    c = s.add_parser("sample", help="造一份 40 人示例名单和奖项表")
    c.add_argument("--out-dir")
    return hk.run(p, {"draw": cmd_draw, "group": cmd_group, "verify": cmd_verify,
                      "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
