"""均衡分班：读新生名单（学号、姓名、性别、总分、可选各科分、生源学校、双胞胎组号、需分开组号、
指定班级），按总分蛇形分配，再迭代交换，让各班平均分、标准差、分数段人数、男女比、同一生源学校分布
尽量均衡；硬约束：同组双胞胎同班、需分开组不同班、指定班级的固定。出分班名单 Excel（总名单、每班
一页、均衡对比表）和调整记录 Markdown。--seed 可复现。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import math
import random
import re
import sys
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path

import hk_route as hk

DISCLAIM = ("分班按名单里的分数和标记算，只保证各项指标尽量接近，不评价学生；"
            "最终名单请教务处复核后再公示，特殊情况（身体、家庭、走读住宿）按学校规定另行调整。")

HEAD_FILL = "DCE6F1"
RED = "FFC7CE"
YELLOW = "FFEB9C"
GREEN = "E2EFDA"
SUBJECTS = ("语文", "数学", "英语", "物理", "化学", "生物", "政治", "历史", "地理", "科学", "道德与法治", "体育")

ALIASES = {
    "no": ("学号", "考号", "准考证号", "编号", "报名号", "序号"),
    "name": ("姓名", "学生姓名", "名字", "学生"),
    "sex": ("性别",),
    "total": ("总分", "中考总分", "入学成绩", "成绩", "总成绩", "分数", "录取分"),
    "school": ("生源学校", "毕业学校", "原学校", "初中学校", "小学", "来源学校", "毕业院校", "生源"),
    "twin": ("双胞胎组号", "双胞胎", "同班组号", "同班组", "多胞胎组号", "需同班组号"),
    "apart": ("需分开组号", "分开组号", "需分开", "不同班组号", "分开组"),
    "fixed": ("指定班级", "指定班", "固定班级", "指定"),
}
ORDER = ["no", "name", "sex", "total", "school", "twin", "apart", "fixed"]
CN = {"no": "学号", "name": "姓名", "sex": "性别", "total": "总分", "school": "生源学校",
      "twin": "双胞胎组号", "apart": "需分开组号", "fixed": "指定班级"}
MALE = ("男", "m", "male", "男生", "1")
FEMALE = ("女", "f", "female", "女生", "2", "0")
FW = str.maketrans("０１２３４５６７８９．", "0123456789.")


# ---------- 读表 ----------

def norm(s):
    t = re.sub(r"[（(][^）)]*[）)]", "", str(s or ""))
    return re.sub(r"[\s　*：:]", "", t).lower()


def sval(v):
    if v is None:
        return ""
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


def match(row):
    hs = [norm(h) for h in (row or [])]
    found, used = {}, set()
    for k in ORDER:
        for j, h in enumerate(hs):
            if j not in used and h in ALIASES[k]:
                found[k] = j
                used.add(j)
                break
    for k in ORDER:
        if k in found:
            continue
        for j, h in enumerate(hs):
            if j not in used and h and any(a in h for a in ALIASES[k] if len(a) >= 2):
                found[k] = j
                used.add(j)
                break
    subj = {}
    for j, h in enumerate(hs):
        if j in used:
            continue
        for s in SUBJECTS:
            if h == s or h == s + "成绩" or h == s + "分":
                subj[s] = j
    return found, subj


def read_rows(f, sheet=None):
    if f.suffix.lower() == ".csv":
        text = hk.read_text(f)
        return [list(r) for r in csv.reader(io.StringIO(text))], f.name
    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。只认 .xlsx、.csv")
    names = wb.sheetnames
    if sheet:
        if sheet not in names:
            raise hk.UserError(f"{f.name} 里没有「{sheet}」这张表；现有：" + "、".join(names))
        names = [sheet]
    best = None
    for nm in names:
        rows = [list(r) for r in wb[nm].iter_rows(values_only=True)]
        for i, r in enumerate(rows[:10]):
            cols, _ = match(r)
            sc = len(cols) + (3 if "total" in cols else 0) + (2 if "name" in cols else 0)
            if best is None or sc > best[0]:
                best = (sc, nm, rows, i)
    wb.close()
    return best[2][best[3]:] if best else [], best[1] if best else ""


def to_num(v):
    if v is None or v == "":
        return None, True
    if isinstance(v, bool):
        return None, False
    if isinstance(v, (int, float)):
        return float(v), True
    s = str(v).strip().translate(FW).replace("分", "")
    try:
        return float(s), True
    except ValueError:
        return None, False


def sex_of(v):
    s = sval(v).lower()
    if s in MALE:
        return "男"
    if s in FEMALE:
        return "女"
    return None


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    rows, sheet = read_rows(f, getattr(a, "sheet", None))
    if not rows:
        raise hk.UserError(f"{f.name} 是空的")
    cols, subj = match(rows[0])
    for k in ("name", "total"):
        if k not in cols:
            raise hk.UserError(f"没认出「{CN[k]}」列：表头写 {' / '.join(ALIASES[k][:3])}，放在前几行，别合并单元格")
    stu, prob = [], []
    for i, r in enumerate(rows[1:], 2):
        def g(k, _r=r):
            j = cols.get(k)
            return _r[j] if j is not None and j < len(_r) else None
        if not any(sval(x) for x in r):
            continue
        name = sval(g("name"))
        if not name or any(w in name for w in ("合计", "平均", "总计")):
            continue
        tot, ok = to_num(g("total"))
        s = {"row": i, "no": sval(g("no")), "name": name, "sex_raw": sval(g("sex")), "sex": sex_of(g("sex")),
             "total": tot, "total_raw": sval(g("total")), "total_ok": ok, "school": sval(g("school")),
             "twin": sval(g("twin")), "apart": sval(g("apart")), "fixed_raw": sval(g("fixed")),
             "subj": {}, "subj_bad": []}
        for sb, j in subj.items():
            v, ok2 = to_num(r[j] if j < len(r) else None)
            s["subj"][sb] = v
            if not ok2:
                s["subj_bad"].append((sb, sval(r[j])))
        s["id"] = s["no"] or f"#{i}"
        stu.append(s)
    if not stu:
        raise hk.UserError("表头认出来了，但一个学生也没读到")
    return f, sheet, cols, list(subj), stu


def parse_fixed(v, n):
    if not v:
        return None, ""
    s = v.translate(FW)
    mt = re.search(r"(\d+)", s)
    if mt:
        k = int(mt.group(1))
    else:
        mt = re.search(r"([一二三四五六七八九十]+)", s)
        k = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}.get(mt.group(1)) if mt else None
    if k is None:
        return None, f"指定班级「{v}」认不出，写 3 或 3班"
    if not 1 <= k <= n:
        return None, f"指定班级「{v}」超出班数（共 {n} 个班）"
    return k - 1, ""


# ---------- 检查 ----------

def audit(stu, cols, n):
    bad, warn = [], []
    seen = {}
    for s in stu:
        tag = f"第 {s['row']} 行 {s['name']}"
        if s["no"]:
            if s["no"] in seen:
                bad.append(f"{tag}：学号 {s['no']} 和第 {seen[s['no']]} 行重复｜改成唯一学号，重复报名的删一行")
            seen.setdefault(s["no"], s["row"])
        elif "no" in cols:
            warn.append(f"{tag}：学号空着｜补上，不然分班名单对不上人")
        if "sex" in cols and s["sex"] is None:
            bad.append(f"{tag}：性别「{s['sex_raw']}」认不出｜只写 男 或 女")
        if not s["total_ok"]:
            bad.append(f"{tag}：总分「{s['total_raw']}」不是数字｜改成数字；缺考的写 0 并在备注说明")
        elif s["total"] is None:
            bad.append(f"{tag}：总分空着｜补上；没有成绩的会按全年级平均分参与分班")
        elif s["total"] < 0:
            bad.append(f"{tag}：总分 {s['total']:g} 是负数｜改正")
        for sb, raw in s["subj_bad"]:
            warn.append(f"{tag}：{sb}「{raw}」不是数字｜改成数字，不然该科不进对比表")
        if s["fixed_raw"]:
            k, msg = parse_fixed(s["fixed_raw"], n) if n else (0, "")
            if msg:
                bad.append(f"{tag}：{msg}")
    # 约束冲突
    twin = defaultdict(list)
    apart = defaultdict(list)
    for s in stu:
        for g in re.split(r"[,，;；、/\s]+", s["twin"]):
            if g:
                twin[g].append(s)
        for g in re.split(r"[,，;；、/\s]+", s["apart"]):
            if g:
                apart[g].append(s)
    for g, ms in twin.items():
        if len(ms) < 2:
            warn.append(f"双胞胎组 {g} 只有 {ms[0]['name']} 一个人｜组号写错了？同组的人填同一个号")
    for g, ms in apart.items():
        if len(ms) < 2:
            warn.append(f"需分开组 {g} 只有 {ms[0]['name']} 一个人｜同组的人填同一个号")
        if n and len(ms) > n:
            bad.append(f"需分开组 {g} 有 {len(ms)} 人，但只有 {n} 个班，不可能都分开")
    # 用并查集把双胞胎合成块，查块内的冲突
    blocks = twin_blocks(stu)
    for b in blocks:
        names = "、".join(s["name"] for s in b)
        ag = Counter(g for s in b for g in re.split(r"[,，;；、/\s]+", s["apart"]) if g)
        for g, c in ag.items():
            if c > 1:
                who = "、".join(s["name"] for s in b if g in re.split(r"[,，;；、/\s]+", s["apart"]))
                bad.append(f"约束冲突：{who} 既在同一双胞胎组（要同班），又在需分开组 {g}（要分开）｜两边只能留一个")
        if n:
            fx = {parse_fixed(s["fixed_raw"], n)[0] for s in b if s["fixed_raw"]} - {None}
            if len(fx) > 1:
                bad.append(f"约束冲突：双胞胎组 {names} 被指定到不同的班（{'、'.join(str(k + 1) + '班' for k in sorted(fx))}）｜改成同一个班")
    if n:
        for g, ms in apart.items():
            fx = [(parse_fixed(s["fixed_raw"], n)[0], s) for s in ms if s["fixed_raw"]]
            cnt = Counter(k for k, _ in fx if k is not None)
            for k, c in cnt.items():
                if c > 1:
                    bad.append(f"约束冲突：需分开组 {g} 里有 {c} 人都被指定到 {k + 1} 班｜改掉其中一个的指定班级")
        size = math.ceil(len(stu) / n)
        cnt = Counter(parse_fixed(s["fixed_raw"], n)[0] for s in stu if s["fixed_raw"])
        for k, c in cnt.items():
            if k is not None and c > size:
                bad.append(f"指定到 {k + 1} 班的有 {c} 人，超过每班上限 {size} 人｜减几个")
    return bad, warn


def twin_blocks(stu):
    parent = list(range(len(stu)))

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x
    first = {}
    for i, s in enumerate(stu):
        for g in re.split(r"[,，;；、/\s]+", s["twin"]):
            if not g:
                continue
            if g in first:
                parent[find(i)] = find(first[g])
            else:
                first[g] = i
    groups = defaultdict(list)
    for i, s in enumerate(stu):
        groups[find(i)].append(s)
    return [g for g in groups.values() if len(g) > 1]


# ---------- 分班 ----------

def bands_of(scores):
    """分数段：按全年级分位切 5 段（前 20%、20–40%…），各班每段人数尽量一样"""
    xs = sorted(scores, reverse=True)
    n = len(xs)
    cuts = [xs[min(n - 1, int(n * q))] for q in (0.2, 0.4, 0.6, 0.8)]
    return cuts


def band(v, cuts):
    for i, c in enumerate(cuts):
        if v > c or (v == c and i == len(cuts)):
            return i
    return len(cuts)


BAND_NAME = ("前 20%", "20–40%", "40–60%", "60–80%", "后 20%")


class Plan:
    def __init__(self, stu, n, seed, weights, subjects=()):
        self.stu, self.n, self.rng, self.w = stu, n, random.Random(seed), weights
        self.subj = list(subjects)
        vals = [s["total"] for s in stu if s["total"] is not None]
        self.avg_all = sum(vals) / len(vals) if vals else 0
        for s in stu:
            s["score"] = s["total"] if s["total"] is not None else self.avg_all
        self.cuts = bands_of([s["score"] for s in stu])
        for s in stu:
            s["band"] = band(s["score"], self.cuts)
        self.schools = Counter(s["school"] for s in stu if s["school"])
        self.size = math.ceil(len(stu) / n)
        self.log = []
        # 块：双胞胎合成一块，一起走
        idx = {id(s): i for i, s in enumerate(stu)}
        self.blocks = []
        inb = set()
        for b in twin_blocks(stu):
            self.blocks.append([idx[id(s)] for s in b])
            inb.update(idx[id(s)] for s in b)
        for i in range(len(stu)):
            if i not in inb:
                self.blocks.append([i])
        self.fixed = {}
        for bi, b in enumerate(self.blocks):
            for i in b:
                k, _ = parse_fixed(stu[i]["fixed_raw"], n)
                if k is not None:
                    self.fixed[bi] = k
        self.apart = defaultdict(list)
        for bi, b in enumerate(self.blocks):
            for i in b:
                for g in re.split(r"[,，;；、/\s]+", stu[i]["apart"]):
                    if g:
                        self.apart[g].append(bi)
        self.block_apart = defaultdict(set)
        for g, bs in self.apart.items():
            for b in bs:
                self.block_apart[b].add(g)

    # --- 蛇形初分 ---
    def snake(self):
        n = self.n
        cls = [None] * len(self.blocks)
        load = [0] * n
        # 先放指定班级
        for bi, k in self.fixed.items():
            cls[bi] = k
            load[k] += len(self.blocks[bi])
        free = [bi for bi in range(len(self.blocks)) if cls[bi] is None]
        # 同分随机打乱，再按块均分降序
        self.rng.shuffle(free)
        free.sort(key=lambda bi: -sum(self.stu[i]["score"] for i in self.blocks[bi]) / len(self.blocks[bi]))
        order, fwd = [], True
        pos = 0
        for bi in free:
            if pos % n == 0 and pos:
                fwd = not fwd
            k0 = pos % n
            k = k0 if fwd else n - 1 - k0
            # 跳过满员和违反分开约束的班
            tried = 0
            while tried < n and (load[k] + len(self.blocks[bi]) > self.size or self.apart_bad(bi, k, cls)):
                k = (k + 1) % n
                tried += 1
            if tried == n:
                k = min(range(n), key=lambda c: (self.apart_bad(bi, c, cls), load[c]))
            cls[bi] = k
            load[k] += len(self.blocks[bi])
            pos += 1
            order.append(bi)
        self.cls = cls
        return cls

    def apart_bad(self, bi, k, cls):
        for g in self.block_apart.get(bi, ()):
            for other in self.apart[g]:
                if other != bi and cls[other] == k:
                    return True
        return False

    # --- 目标函数 ---
    def stats(self, cls):
        n = self.n
        st = [{"n": 0, "sum": 0.0, "sq": 0.0, "m": 0, "band": [0] * 5, "sch": Counter(),
               "sub": [0.0] * len(self.subj), "subn": [0] * len(self.subj)} for _ in range(n)]
        for bi, k in enumerate(cls):
            for i in self.blocks[bi]:
                s = self.stu[i]
                d = st[k]
                d["n"] += 1
                d["sum"] += s["score"]
                d["sq"] += s["score"] ** 2
                d["m"] += s["sex"] == "男"
                d["band"][s["band"]] += 1
                if s["school"]:
                    d["sch"][s["school"]] += 1
                for j, sb in enumerate(self.subj):
                    v = s["subj"].get(sb)
                    if v is not None:
                        d["sub"][j] += v
                        d["subn"][j] += 1
        return st

    def cost(self, st):
        n, w = self.n, self.w
        means = [d["sum"] / d["n"] if d["n"] else 0 for d in st]
        sds = [math.sqrt(max(d["sq"] / d["n"] - (d["sum"] / d["n"]) ** 2, 0)) if d["n"] else 0 for d in st]
        c = w["mean"] * (max(means) - min(means)) * 4 + w["mean"] * sum((m - self.avg_all) ** 2 for m in means)
        msd = sum(sds) / n
        c += w["sd"] * ((max(sds) - min(sds)) + sum((x - msd) ** 2 for x in sds) / 2)   # 平方项让小改进也看得见
        c += w["size"] * (max(d["n"] for d in st) - min(d["n"] for d in st)) * 5
        c += w["sex"] * (max(d["m"] for d in st) - min(d["m"] for d in st)) * 2
        fem = [d["n"] - d["m"] for d in st]
        c += w["sex"] * (max(fem) - min(fem)) * 2
        for b in range(5):
            xs = [d["band"][b] for d in st]
            mb = sum(xs) / n
            c += w["band"] * ((max(xs) - min(xs)) + sum((x - mb) ** 2 for x in xs) / 4)
        for sch, tot in self.schools.items():
            if tot < 2:
                continue
            exp = tot / n
            c += w["school"] * sum((d["sch"][sch] - exp) ** 2 for d in st) / max(exp, 1)
        for j in range(len(self.subj)):                 # 各科均分：权重小，只在总分打平后起作用
            ms = [d["sub"][j] / d["subn"][j] for d in st if d["subn"][j]]
            if ms:
                c += w["subj"] * (max(ms) - min(ms))
        return c

    def legal(self, cls, bi, k):
        if bi in self.fixed and self.fixed[bi] != k:
            return False
        return not self.apart_bad(bi, k, cls)

    # --- 迭代交换 ---
    def improve(self, rounds):
        cls = self.cls
        st = self.stats(cls)
        cur = self.cost(st)
        start = cur
        movable = [bi for bi in range(len(self.blocks)) if bi not in self.fixed]
        stale = 0
        it = 0
        swaps = 0
        while it < rounds and stale < 15000:
            it += 1
            a = self.rng.choice(movable)
            if self.rng.random() < 0.1:              # 偶尔单独挪一块：双胞胎占了 2 个名额时靠它把人数拉平
                ka, kb = cls[a], self.rng.randrange(self.n)
                if ka == kb:
                    stale += 1
                    continue
                cls[a] = kb
                if not self.legal(cls, a, kb):
                    cls[a] = ka
                    stale += 1
                    continue
                st2 = self.stats(cls)
                c2 = self.cost(st2)
                if c2 < cur - 1e-9:
                    self.log.append(self.why(a, None, ka, kb, st, st2, cur, c2))
                    cur, st = c2, st2
                    swaps += 1
                    stale = 0
                else:
                    cls[a] = ka
                    stale += 1
                continue
            b = self.rng.choice(movable)
            ka, kb = cls[a], cls[b]
            if ka == kb:
                stale += 1
                continue
            cls[a], cls[b] = kb, ka
            if not (self.legal(cls, a, kb) and self.legal(cls, b, ka)):
                cls[a], cls[b] = ka, kb
                stale += 1
                continue
            st2 = self.stats(cls)
            c2 = self.cost(st2)
            if c2 < cur - 1e-9:
                self.log.append(self.why(a, b, ka, kb, st, st2, cur, c2))
                cur, st = c2, st2
                swaps += 1
                stale = 0
            else:
                cls[a], cls[b] = ka, kb
                stale += 1
        return start, cur, it, swaps

    def why(self, a, b, ka, kb, st, st2, c1, c2):
        def desc(st_):
            means = [d["sum"] / d["n"] for d in st_]
            ms = [d["m"] for d in st_]
            sch = sum(max(d["sch"][s] for d in st_) - min(d["sch"][s] for d in st_) for s in self.schools if self.schools[s] >= 2)
            bd = sum(max(d["band"][x] for d in st_) - min(d["band"][x] for d in st_) for x in range(5))
            return max(means) - min(means), max(ms) - min(ms), sch, bd
        m1, s1, h1, b1 = desc(st)
        m2, s2, h2, b2 = desc(st2)
        rs = []
        if m2 < m1 - 1e-6:
            rs.append(f"均分最大差 {m1:.2f}→{m2:.2f}")
        if s2 < s1:
            rs.append(f"男生人数差 {s1}→{s2}")
        if b2 < b1:
            rs.append(f"分数段差合计 {b1}→{b2}")
        if h2 < h1:
            rs.append(f"生源学校分布差 {h1}→{h2}")
        if not rs:
            rs.append("人数拉平" if b is None else "标准差、各项综合更均衡")
        A = [self.stu[i] for i in self.blocks[a]]
        B = [self.stu[i] for i in self.blocks[b]] if b is not None else []
        nm = lambda xs: "（只挪不换）" if not xs else "、".join(f"{s['name']}（{s['score']:g}，{s['sex'] or '?'}，{s['school'] or '—'}）" for s in xs)  # noqa: E731
        return (ka, kb, nm(A), nm(B), "；".join(rs), c1, c2)

    def result(self):
        out = [None] * len(self.stu)
        for bi, k in enumerate(self.cls):
            for i in self.blocks[bi]:
                out[i] = k
        return out

    def verify(self, res):
        ok = []
        for b in twin_blocks(self.stu):
            ks = {res[self.stu.index(s)] for s in b}
            ok.append(("双胞胎同班", "、".join(s["name"] for s in b), len(ks) == 1,
                       "、".join(f"{k + 1}班" for k in sorted(ks))))
        for g, bs in self.apart.items():
            mem = [i for bi in bs for i in self.blocks[bi] if g in re.split(r"[,，;；、/\s]+", self.stu[i]["apart"])]
            ks = [res[i] for i in mem]
            if len(mem) < 2:
                continue
            ok.append((f"需分开组 {g}", "、".join(self.stu[i]["name"] for i in mem), len(set(ks)) == len(ks),
                       "、".join(f"{k + 1}班" for k in ks)))
        for i, s in enumerate(self.stu):
            if s["fixed_raw"]:
                k, _ = parse_fixed(s["fixed_raw"], self.n)
                if k is not None:
                    ok.append(("指定班级", s["name"], res[i] == k, f"指定 {k + 1}班，分到 {res[i] + 1}班"))
        return ok


def class_table(stu, res, n, cuts, subjects):
    rows = []
    for k in range(n):
        ms = [s for s, r in zip(stu, res) if r == k]
        xs = [s["score"] for s in ms]
        mean = sum(xs) / len(xs) if xs else 0
        sd = math.sqrt(sum((x - mean) ** 2 for x in xs) / len(xs)) if xs else 0
        d = {"k": k, "n": len(ms), "mean": mean, "sd": sd, "max": max(xs) if xs else 0, "min": min(xs) if xs else 0,
             "m": sum(s["sex"] == "男" for s in ms), "f": sum(s["sex"] == "女" for s in ms),
             "band": [sum(s["band"] == b for s in ms) for b in range(5)],
             "sch": Counter(s["school"] for s in ms if s["school"]), "subj": {}}
        for sb in subjects:
            vs = [s["subj"].get(sb) for s in ms if s["subj"].get(sb) is not None]
            d["subj"][sb] = sum(vs) / len(vs) if vs else None
        rows.append(d)
    return rows


# ---------- 输出 ----------

def style_head(ws, head, widths, row=1):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def write_xlsx(out, stu, res, n, ct, subjects, cuts, seed, schools):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "总名单"
    head = ["学号", "姓名", "性别", "总分", "分数段", "生源学校", "双胞胎组号", "需分开组号", "指定班级", "分到班级"] + subjects
    style_head(ws, head, [12, 10, 6, 8, 9, 16, 10, 10, 9, 9] + [7] * len(subjects))
    order = sorted(range(len(stu)), key=lambda i: (res[i], -stu[i]["score"], stu[i]["no"]))
    for r, i in enumerate(order, 2):
        s = stu[i]
        vals = [s["no"], s["name"], s["sex"] or s["sex_raw"], s["total"], BAND_NAME[s["band"]], s["school"],
                s["twin"], s["apart"], s["fixed_raw"], f"{res[i] + 1}班"] + [s["subj"].get(sb) for sb in subjects]
        for j, v in enumerate(vals, 1):
            ws.cell(r, j, v)
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:{chr(64 + min(len(head), 26))}{len(stu) + 1}"

    for k in range(n):
        w = wb.create_sheet(f"{k + 1}班")
        mem = sorted([i for i in range(len(stu)) if res[i] == k], key=lambda i: (stu[i]["no"] or stu[i]["name"]))
        w["A1"] = f"{k + 1}班　{len(mem)} 人（男 {ct[k]['m']}、女 {ct[k]['f']}）　平均分 {ct[k]['mean']:.2f}"
        w["A1"].font = Font(bold=True, size=12)
        hd = ["序号", "学号", "姓名", "性别", "总分", "生源学校", "备注"]
        style_head(w, hd, [6, 12, 10, 6, 8, 16, 24], row=2)
        for r, i in enumerate(mem, 3):
            s = stu[i]
            note = "；".join(x for x in (f"双胞胎组 {s['twin']}" if s["twin"] else "",
                                         "指定本班" if s["fixed_raw"] else "") if x)
            for j, v in enumerate([r - 2, s["no"], s["name"], s["sex"] or s["sex_raw"], s["total"], s["school"], note], 1):
                w.cell(r, j, v)
        w.freeze_panes = "A3"

    w = wb.create_sheet("均衡对比")
    w["A1"] = f"各班均衡对比（{n} 个班，{len(stu)} 人，随机种子 {seed}）　红色 = 这一行里差距最大的两个班"
    w["A1"].font = Font(bold=True, size=12)
    hd = ["指标"] + [f"{k + 1}班" for k in range(n)] + ["最大差值"]
    style_head(w, hd, [22] + [10] * n + [10], row=2)
    lines = [("人数", [d["n"] for d in ct], 0), ("平均分", [round(d["mean"], 2) for d in ct], 2),
             ("标准差", [round(d["sd"], 2) for d in ct], 2), ("最高分", [d["max"] for d in ct], 1),
             ("最低分", [d["min"] for d in ct], 1), ("男", [d["m"] for d in ct], 0), ("女", [d["f"] for d in ct], 0)]
    for b in range(5):
        lab = f"分数段 {BAND_NAME[b]}" + (f"（≥{cuts[b]:g}）" if b < 4 else f"（<{cuts[3]:g}）")
        lines.append((lab, [d["band"][b] for d in ct], 0))
    for sb in subjects:
        lines.append((f"{sb}均分", [round(d["subj"][sb], 2) if d["subj"][sb] is not None else None for d in ct], 2))
    for sch, tot in schools.most_common():
        if tot >= 2:
            lines.append((f"生源：{sch}（{tot}）", [d["sch"][sch] for d in ct], 0))
    red = PatternFill("solid", fgColor=RED)
    for r, (lab, vs, nd) in enumerate(lines, 3):
        w.cell(r, 1, lab)
        nums = [v for v in vs if v is not None]
        for j, v in enumerate(vs, 2):
            w.cell(r, j, v)
        if nums:
            gap = round(max(nums) - min(nums), nd) if nd else max(nums) - min(nums)
            w.cell(r, n + 2, gap)
            if gap > 0:
                for j, v in enumerate(vs, 2):
                    if v in (max(nums), min(nums)):
                        w.cell(r, j).fill = red
                w.cell(r, n + 2).fill = PatternFill("solid", fgColor=YELLOW)
    w.cell(len(lines) + 4, 1, DISCLAIM)
    w.freeze_panes = "B3"
    wb.move_sheet("均衡对比", offset=-(n + 1))
    wb.save(str(out))


def write_md(out, f, stu, res, n, ct, plan, start, end, it, checks, seed, warn):
    L = [f"# 分班调整记录", "",
         f"- 名单：{f.name}，{len(stu)} 人，分 {n} 个班，每班最多 {plan.size} 人",
         f"- 随机种子：{seed}（同一份名单、同一个种子，结果完全一样）",
         f"- 时间：{datetime.now():%Y-%m-%d %H:%M}", ""]
    means = [d["mean"] for d in ct]
    ms = [d["m"] for d in ct]
    fs = [d["f"] for d in ct]
    allok = all(c[2] for c in checks)
    L += ["## 结果", "",
          f"- 平均分最大差 **{max(means) - min(means):.2f}** 分（{min(means):.2f}–{max(means):.2f}）",
          f"- 标准差最大差 {max(d['sd'] for d in ct) - min(d['sd'] for d in ct):.2f}",
          f"- 人数 {min(d['n'] for d in ct)}–{max(d['n'] for d in ct)}；男生 {min(ms)}–{max(ms)}，女生 {min(fs)}–{max(fs)}",
          f"- 约束：{'全部满足' if allok else '有没满足的，见下面'}（{sum(c[2] for c in checks)}/{len(checks)}）", ""]
    L += ["## 怎么分的", "",
          "1. 指定班级的学生先放进指定的班；双胞胎（同组号）绑成一块，一起分、一起换。",
          f"2. 其余按总分从高到低蛇形分配：1→{n} 班、{n}→1 班来回发，同分的按种子随机排；"
          "发到满员班或会和需分开的人撞班就顺延到下一个班。",
          f"3. 迭代交换：随机挑两个不同班的块对换（偶尔把一块单独挪到别的班，用来拉平人数），换完更均衡（平均分差、标准差差、人数、男女、5 个分数段、"
          f"生源学校分布的加权分数变小）且不违反约束才保留。共试了 {it} 次，保留 {len(plan.log)} 次，"
          f"综合不均衡分从 {start:.2f} 降到 {end:.2f}。", ""]
    L += ["## 约束检查", "", "| 约束 | 学生 | 满足 | 分到 |", "|---|---|---|---|"]
    for kind, who, ok, where in checks:
        L.append(f"| {kind} | {who} | {'✔' if ok else '✘'} | {where} |")
    if not checks:
        L.append("| — | 名单里没有双胞胎、需分开、指定班级 | — | — |")
    L.append("")
    L += ["## 交换记录", ""]
    if not plan.log:
        L.append("蛇形分完已经足够均衡，没有交换。")
    else:
        L += ["| # | 换出 | 换入 | 为什么 | 综合分 |", "|---|---|---|---|---|"]
        for i, (ka, kb, A, B, why, c1, c2) in enumerate(plan.log, 1):
            back = "—（只挪不换）" if B.startswith("（只挪") else f"{kb + 1}班 {B} → {ka + 1}班"
            L.append(f"| {i} | {ka + 1}班 {A} → {kb + 1}班 | {back} | {why} | {c1:.2f}→{c2:.2f} |")
    L.append("")
    if warn:
        L += ["## 名单里要留意的", ""] + [f"- {w.split('｜')[0]}" for w in warn] + [""]
    L += ["---", f"> {DISCLAIM}"]
    out.write_text("\n".join(L) + "\n", encoding="utf-8")


def cmd_split(a):
    if a.classes < 2:
        raise hk.UserError("--classes 至少 2 个班")
    f, sheet, cols, subjects, stu = load(a)
    n = a.classes
    if len(stu) < n:
        raise hk.UserError(f"只有 {len(stu)} 人，分不了 {n} 个班")
    bad, warn = audit(stu, cols, n)
    print(f"名单：{f.name}（{sheet}），{len(stu)} 人，分 {n} 个班，种子 {a.seed}")
    print("认出：" + "、".join(CN[k] for k in ORDER if k in cols) + (("；科目：" + "、".join(subjects)) if subjects else ""))
    if bad:
        print(f"\n✘ 名单有 {len(bad)} 处必须改的问题，先改再分班：")
        for b in bad[:20]:
            print("  " + b.replace("｜", "\n    怎么改："))
        raise hk.UserError("先跑 check 把 ✘ 改掉")
    if "sex" not in cols:
        print("提示：没有「性别」列，男女比不参与均衡。")
    if "school" not in cols:
        print("提示：没有「生源学校」列，生源分布不参与均衡。")
    weights = {"mean": a.w_mean, "sd": 6.0, "size": 10.0, "sex": a.w_sex, "band": 4.0, "school": a.w_school,
               "subj": 0.5}
    plan = Plan(stu, n, a.seed, weights, subjects)
    plan.snake()
    st0 = plan.stats(plan.cls)
    m0 = [d["sum"] / d["n"] for d in st0]
    start, end, it, swaps = plan.improve(a.rounds)
    res = plan.result()
    ct = class_table(stu, res, n, plan.cuts, subjects)
    checks = plan.verify(res)
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xl = hk.new_path(outdir / "分班名单.xlsx")
    write_xlsx(xl, stu, res, n, ct, subjects, plan.cuts, a.seed, plan.schools)
    mdf = hk.new_path(outdir / "分班调整记录.md")
    write_md(mdf, f, stu, res, n, ct, plan, start, end, it, checks, a.seed, warn)

    print(f"\n蛇形初分：均分差 {max(m0) - min(m0):.2f}；迭代 {it} 次，交换 {swaps} 次，综合分 {start:.2f} → {end:.2f}")
    print(f"\n{'班级':<6}{'人数':>5}{'均分':>9}{'标准差':>8}{'男':>4}{'女':>4}  分数段(前20%…后20%)")
    for d in ct:
        print(f"{d['k'] + 1:>2}班  {d['n']:>5}{d['mean']:>9.2f}{d['sd']:>8.2f}{d['m']:>4}{d['f']:>4}  "
              + " ".join(f"{x:>2}" for x in d["band"]))
    means = [d["mean"] for d in ct]
    print(f"\n均分最大差 {max(means) - min(means):.2f}；男生差 {max(d['m'] for d in ct) - min(d['m'] for d in ct)}，"
          f"女生差 {max(d['f'] for d in ct) - min(d['f'] for d in ct)}；"
          f"标准差最大差 {max(d['sd'] for d in ct) - min(d['sd'] for d in ct):.2f}")
    nok = sum(c[2] for c in checks)
    print(f"约束：{nok}/{len(checks)} 满足" + ("" if nok == len(checks) else "　✘ 有没满足的，见调整记录"))
    if warn:
        print(f"⚠ 名单里有 {len(warn)} 处提醒，跑 check 看详情")
    print(f"\n  {xl}\n  {mdf}")
    return 0


def cmd_check(a):
    f, sheet, cols, subjects, stu = load(a)
    n = a.classes
    bad, warn = audit(stu, cols, n)
    print(f"检查名单：{f.name}（{sheet}），{len(stu)} 人" + (f"，按 {n} 个班查" if n else "（没给 --classes，指定班级超班数查不了）"))
    print("认出：" + "、".join(CN[k] for k in ORDER if k in cols) + (("；科目：" + "、".join(subjects)) if subjects else ""))
    for k in ("no", "sex", "school"):
        if k not in cols:
            print(f"  ⚠ 没有「{CN[k]}」列")
    sx = Counter(s["sex"] for s in stu)
    tw = len(twin_blocks(stu))
    print(f"男 {sx['男']}、女 {sx['女']}；双胞胎组 {tw}；需分开 {len({g for s in stu for g in re.split(r'[,，;；、/\\s]+', s['apart']) if g})} 组；"
          f"指定班级 {sum(1 for s in stu if s['fixed_raw'])} 人")
    for tg, title, rows in (("✘", "必须改", bad), ("⚠", "留意", warn)):
        print(f"\n{tg} {title}（{len(rows)}）")
        for i, r in enumerate(rows[:40], 1):
            what, _, fix = r.partition("｜")
            print(f"  {i}. {what}" + (f"\n     怎么改：{fix}" if fix else ""))
        if len(rows) > 40:
            print(f"  ……还有 {len(rows) - 40} 条")
    print(f"\n合计：✘ {len(bad)}，⚠ {len(warn)}")
    print("先改 ✘ 再分班。" if bad else "✘ 没有，可以分班。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    rng = random.Random(20260901)
    n = a.n
    fam = list("王李张刘陈杨黄赵吴周徐孙马朱胡郭何高林罗郑梁谢宋唐许韩冯邓曹彭曾萧田董袁潘蒋蔡余杜叶程苏魏吕丁任沈姚卢")
    given_m = ["浩然", "子轩", "宇航", "俊杰", "博文", "天佑", "明哲", "思远", "一鸣", "嘉豪", "文涛", "泽宇", "晨阳", "梓睿", "皓轩"]
    given_f = ["欣怡", "梓涵", "雨桐", "诗琪", "佳怡", "思彤", "可馨", "语嫣", "若曦", "梦瑶", "静怡", "雅琳", "心悦", "紫萱", "晓彤"]
    schools = ["实验中学", "第一中学", "育才中学", "外国语学校", "新华中学", "城南中学", "光明中学", "其他"]
    sw = [18, 16, 14, 12, 12, 10, 10, 8]
    rows, names = [], set()
    for i in range(n):
        sex = "男" if rng.random() < 0.52 else "女"
        while True:
            nm = rng.choice(fam) + rng.choice(given_m if sex == "男" else given_f)
            if nm not in names:
                names.add(nm)
                break
        subj = [min(120, max(40, round(rng.gauss(92, 14)))), min(120, max(30, round(rng.gauss(88, 18)))),
                min(120, max(30, round(rng.gauss(90, 16)))), min(100, max(20, round(rng.gauss(70, 13)))),
                min(100, max(20, round(rng.gauss(72, 12))))]
        rows.append([f"2026{i + 1:04d}", nm, sex, sum(subj), *subj,
                     rng.choices(schools, sw)[0], "", "", ""])
    # 双胞胎 3 组
    for g, (i, j) in enumerate([(10, 11), (60, 61), (150, 151)], 1):
        if j < n:
            rows[j][1] = rows[i][1][0] + rows[j][1][1:]
            rows[j][9] = rows[i][9]
            rows[i][10] = rows[j][10] = f"T{g}"
    # 需分开 3 组（一组 3 人）
    for g, idx in enumerate([(20, 21), (80, 95, 120), (33, 140)], 1):
        for i in idx:
            if i < n:
                rows[i][11] = f"S{g}"
    # 指定班级 2 人
    if n > 40:
        rows[5][12] = "1班"
        rows[40][12] = "3"
    head = ["学号", "姓名", "性别", "总分", "语文", "数学", "英语", "物理", "化学", "生源学校",
            "双胞胎组号", "需分开组号", "指定班级"]
    wb = Workbook()
    ws = wb.active
    ws.title = "新生名单"
    ws.append(head)
    for r in rows:
        ws.append(r)
    out = hk.new_path(outdir / "新生名单.xlsx")
    wb.save(str(out))
    # 冲突版：拿来演示 check
    bad = [list(r) for r in rows]
    if n > 41:
        bad[11][11] = "T冲突"
        bad[10][11] = "T冲突"         # 双胞胎 T1 两人又要分开
        bad[41][0] = bad[40][0]        # 学号重复
        bad[42][2] = "M"               # 能认
        bad[43][2] = "未知"            # 认不出
        bad[44][3] = "缺考"            # 非数字
        bad[45][12] = "9班"            # 超班数
    wb2 = Workbook()
    w2 = wb2.active
    w2.title = "新生名单"
    w2.append(head)
    for r in bad:
        w2.append(r)
    out2 = hk.new_path(outdir / "新生名单_有问题.xlsx")
    wb2.save(str(out2))
    print(f"造了一份 {n} 人的新生名单（5 科 + 总分、8 所生源学校）：\n  {out}")
    print("  双胞胎 3 组（T1–T3，要同班）、需分开 3 组（S1–S3，其中 S2 是 3 个人）、指定班级 2 人（1班、3班）")
    print(f"另一份故意留了问题，演示 check：\n  {out2}")
    print("  双胞胎又被要求分开、学号重复、性别「未知」、总分「缺考」、指定到 9 班（只有 5 个班）")
    print(f"\n接着跑：\n  check {out.name} --classes 5\n  split {out.name} --classes 5 --seed 1\n  check {out2.name} --classes 5")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读新生名单、能写分班名单 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("分班算法只用标准库（random 带种子，可复现）；200 人 5 个班十秒左右算完，人多可以用 --rounds 调小。")
    print("这个技能在本机运行：不联网、不用 Key、不上传名单，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="cs.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("split", help="均衡分班，出分班名单 Excel 和调整记录")
    c.add_argument("file")
    c.add_argument("--classes", type=int, required=True, help="分几个班")
    c.add_argument("--seed", type=int, default=2026, help="随机种子（默认 2026），同种子结果一样")
    c.add_argument("--rounds", type=int, default=60000, help="最多试几次交换（默认 60000）")
    c.add_argument("--w-mean", type=float, default=3.0, help="平均分均衡的权重（默认 3）")
    c.add_argument("--w-sex", type=float, default=1.0, help="男女均衡的权重（默认 1）")
    c.add_argument("--w-school", type=float, default=0.5, help="生源学校均衡的权重（默认 0.5）")
    c.add_argument("--sheet")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="查名单：学号重复、性别、分数、约束冲突")
    c.add_argument("file")
    c.add_argument("--classes", type=int, help="分几个班（查指定班级是否超班数）")
    c.add_argument("--sheet")
    c = s.add_parser("sample", help="造一份示例新生名单（含双胞胎、需分开、指定班级）")
    c.add_argument("--n", type=int, default=200, help="多少人（默认 200）")
    c.add_argument("--out-dir")
    return hk.run(p, {"split": cmd_split, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
