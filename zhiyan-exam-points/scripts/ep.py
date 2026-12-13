"""考点分析：读一份或几份试卷的题目表，在本机算知识点分布（题数、分值、占比、平均难度）、
题型结构、难度结构（和常见 7:2:1 比）、覆盖缺口（未覆盖 / 只考 1 题 / 重点覆盖）和重复题，
按「分值 × 难度」排复习优先级，出《考点分析.xlsx》和《复习建议.docx》。全部本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import math
import re
import sys
import unicodedata
from collections import Counter, OrderedDict
from pathlib import Path

import hk_route as hk

MIX = (0.70, 0.20, 0.10)      # 常见试卷难度配比 易:中:难 = 7:2:1
MIX_TOL = 10.0                # 偏离超过 10 个百分点才提示
DUP_RATIO = 0.80              # 共有字符超过 80% 判高度相似
FUZZ_MIN = 10                 # 少于 10 个字符不做相似判定（短答案容易误判）
BASE_MIN = 6.0                # 复习时长：每题基础 6 分钟，再乘难度系数
TOP_N = 10
MAX_PAIRS = 120                # 明细最多列这么多组，多了只看统计
EMPTY_TOPIC = "（未填知识点）"

# 表头别名：先精确匹配，再前缀匹配；括号里的单位（元、分、%）会被去掉
ALIAS = {
    "no": ("题号", "序号", "编号", "题目编号", "题次", "题目序号"),
    "qtype": ("题型", "题目类型", "试题类型", "类型"),
    "topic": ("知识点", "考点", "考察点", "知识块", "模块", "章节", "内容"),
    "score": ("分值", "分数", "配分", "满分", "得分", "分值小计"),
    "diff": ("难度", "难易度", "难度系数", "难度值", "难度等级", "难易"),
    "text": ("题干", "题目", "试题", "题目内容", "试题内容", "题干内容"),
    "answer": ("答案要点", "答案", "参考答案", "解析", "答案与解析", "答案解析", "答案及解析"),
    "src": ("来源卷", "来源", "卷别", "试卷", "出处", "所属试卷", "卷名"),
}
NAME_OF = {"no": "题号", "qtype": "题型", "topic": "知识点", "score": "分值",
           "diff": "难度", "text": "题干", "answer": "答案要点", "src": "来源卷"}
SYL_ALIAS = ("知识点", "考点", "章节", "单元", "课题", "知识条目", "课程内容", "目录", "专题", "模块", "知识")

# 难度词 → 1–5：易=1、中=3、难=5，偏难/较难=4，偏易/较易=2
DIFF_WORDS = (
    ("中偏难", 4.0), ("中偏易", 2.0), ("偏难", 4.0), ("较难", 4.0),
    ("偏易", 2.0), ("较易", 2.0),
    ("容易", 1.0), ("简单", 1.0), ("基础", 1.0), ("低", 1.0),
    ("中等", 3.0), ("适中", 3.0), ("一般", 3.0), ("普通", 3.0),
    ("困难", 5.0), ("拔高", 5.0), ("压轴", 5.0), ("高", 5.0),
    ("易", 1.0), ("中", 3.0), ("难", 5.0),
)
BUCKETS = (("易", 0), ("中", 1), ("难", 2))


# ---------- 小工具 ----------

def _g(x):
    """数字转字符串：3.0 → 3，2.5 → 2.5。"""
    try:
        f = float(x)
    except (TypeError, ValueError):
        return str(x)
    if abs(f - round(f)) < 1e-9:
        return str(int(round(f)))
    return f"{f:.2f}".rstrip("0").rstrip(".")


def fmt(x, nd=0):
    try:
        return f"{float(x):,.{nd}f}"
    except (TypeError, ValueError):
        return str(x)


def pct(x, nd=1):
    return f"{x * 100:,.{nd}f}%"


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = str(s)
    gap = max(0, n - dw(s))
    return (" " * gap + s) if right else (s + " " * gap)


def head_row(cols, widths):
    print("  ".join(pad(c, w) for c, w in zip(cols, widths)))
    print("  ".join("-" * w for w in widths))


def row_out(cells, widths, rights):
    print("  ".join(pad(c, w, r) for c, w, r in zip(cells, widths, rights)))


def _txt(v):
    if v is None:
        return ""
    if isinstance(v, float):
        if v != v:  # NaN
            return ""
        if abs(v - round(v)) < 1e-9:
            return str(int(round(v)))
        return _g(v)
    return str(v).strip()


def _blank(v):
    return _txt(v) in ("", "-", "—", "–", "无", "/")


def _num(v):
    """宽容地读数字：去逗号、元、分、点；认不出抛 ValueError。"""
    s = unicodedata.normalize("NFKC", _txt(v))
    s = s.replace(",", "").replace("，", "").replace(" ", "").replace("　", "")
    s = s.replace("元", "").replace("¥", "").replace("￥", "")
    s = re.sub(r"(分|点|个)$", "", s)
    if s == "":
        return None
    return float(s)


def norm_header(v):
    s = _txt(v)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    s = unicodedata.normalize("NFKC", s)
    return re.sub(r"[\s:：*＊.。、]+", "", s)


def norm_text(s):
    """去标点、去空格、转小写，用来判重。"""
    s = unicodedata.normalize("NFKC", _txt(s)).lower()
    return re.sub(r"[\s\W_]+", "", s, flags=re.UNICODE)


def norm_topic(s):
    """知识点比对用的键：去空格、去括号里的补充说明、去尾部标点。"""
    s = unicodedata.normalize("NFKC", _txt(s))
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    s = re.sub(r"[\s　]+", "", s)
    return s.strip("的及与和、，。:：;；/／-—_ ")


def parse_diff(v):
    """返回 (1–5 的难度, 提示)。认不出返回 (None, 提示)。"""
    s = _txt(v)
    if not s:
        return None, "难度空，按「中」算"
    s2 = unicodedata.normalize("NFKC", s).strip()
    t = re.sub(r"(级|分|档|星)$", "", s2)
    try:
        f = float(t)
    except ValueError:
        f = None
    if f is not None:
        if f <= 0:
            return None, f"难度「{s}」小于 1，1–5 之外，按「中」算"
        if f > 5:
            return 5.0, f"难度「{s}」超过 5，按 5 算（1–5 或 易/中/难）"
        return float(f), ""
    for word, d in DIFF_WORDS:
        if word in s2:
            return d, ""
    return None, f"难度「{s}」认不出，按「中」算（写 易/中/难 或 1–5）"


def diff_bucket(d):
    return 0 if d < 2.5 else (1 if d < 3.5 else 2)


def diff_label(d):
    return BUCKETS[diff_bucket(d)][0]


def _sim(ca, cb, la, lb):
    """共有字符占比：交集 / 较长一方长度；太短或长度差太多不算。"""
    if la < FUZZ_MIN or lb < FUZZ_MIN:
        return 0.0
    if min(la, lb) / max(la, lb) < 0.5:
        return 0.0
    return sum((ca & cb).values()) / max(la, lb)


def _round5(x):
    return int(math.floor(x / 5.0 + 0.5) * 5)


def _mins(m):
    m = int(m)
    if m < 60:
        return f"{m} 分钟"
    h, r = divmod(m, 60)
    return f"{h} 小时" + (f" {r} 分钟" if r else "")


# ---------- 读表 ----------

def _sheets(f):
    """返回 [(工作表名, 二维列表)]。"""
    suf = f.suffix.lower()
    if suf == ".csv":
        raw = f.read_bytes()
        text = None
        for enc in ("utf-8-sig", "gb18030", "utf-16"):
            try:
                text = raw.decode(enc)
                break
            except (UnicodeDecodeError, UnicodeError):
                continue
        if text is None:
            text = raw.decode("utf-8", "replace")
        return [("", [list(r) for r in csv.reader(text.splitlines())])]
    if suf in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        try:
            wb = load_workbook(str(f), read_only=True, data_only=True)
        except Exception as e:  # noqa: BLE001
            raise hk.UserError(f"读不了 {f.name}：{e}。只支持 .xlsx 和 .csv")
        try:
            out = []
            for ws in wb.worksheets:
                rows = [list(r) for r in ws.iter_rows(values_only=True)]
                if any(any(not _blank(v) for v in r) for r in rows):
                    out.append((ws.title, rows))
            if not out:
                raise hk.UserError(f"{f.name} 是空的，里面没有数据")
            return out
        finally:
            wb.close()
    raise hk.UserError(f"{f.name} 是 {f.suffix} 文件，只认 .xlsx 和 .csv（.xls 请先另存为 .xlsx）")


def _match_header(cells):
    names = [norm_header(c) for c in cells]
    hit = {}
    for key, aliases in ALIAS.items():          # 先整串相等
        for j, c in enumerate(names):
            if c and c in aliases:
                hit.setdefault(key, j)
                break
    used = set(hit.values())
    for key, aliases in ALIAS.items():          # 再前缀，一列只认一个字段
        if key in hit:
            continue
        for j, c in enumerate(names):
            if j in used or not c:
                continue
            if any(len(a) >= 2 and c.startswith(a) for a in aliases):
                hit[key] = j
                used.add(j)
                break
    return hit


def find_header(rows):
    """在表头附近找一行，返回 (行下标, 列映射)；没有返回 (None, {})。"""
    best_i, best, best_n = None, {}, 0
    for i, r in enumerate(rows[:20]):
        hit = _match_header(r)
        if len(hit) > best_n and ("topic" in hit or "score" in hit):
            best_i, best, best_n = i, hit, len(hit)
    return best_i, best


def parse_file(f):
    """读一份题目表，返回 (行列表, 提示)。行级问题记在 row['issues']，结构性问题直接 hk.UserError。"""
    sheets = _sheets(f)
    got = None
    for title, rows in sheets:
        i, cols = find_header(rows)
        if i is not None and "topic" in cols and "score" in cols:
            got = (title, rows, i, cols)
            break
    if got is None:
        need = []
        for title, rows in sheets:
            i, cols = find_header(rows)
            if i is not None:
                need = [NAME_OF[k] for k in ("topic", "score") if k not in cols]
                break
        lack = ("缺「" + "」「".join(need) + "」列。") if need else "没找到表头。"
        raise hk.UserError(
            f"{f.name} 里没认出题目表：{lack}"
            "表头写「题号、题型、知识点、分值、难度、答案要点、来源卷」就行，括号里的单位会自动忽略。")

    title, rows, hrow, cols = got
    out, notes = [], []
    if title and title != sheets[0][0]:
        notes.append(f"用的是工作表「{title}」")
    for k, note in (("no", "没有「题号」列，重复题只能按内容判断"),
                    ("qtype", "没有「题型」列，题型结构会全部记在「未分类」"),
                    ("diff", "没有「难度」列，全部按「中」算，难度结构仅供参考"),
                    ("answer", "没有「答案要点」列，重复题只按题干判断"),
                    ("text", "没有「题干」列，重复题只按答案要点判断")):
        if k not in cols:
            notes.append(note)
    for ai, r in enumerate(rows[hrow + 1:], start=hrow + 2):
        if not any(not _blank(v) for v in r):
            continue

        def g(k):
            j = cols.get(k)
            return r[j] if j is not None and j < len(r) else None

        rec = {"row": ai, "file": f.name, "issues": []}
        rec["no"] = _txt(g("no"))
        rec["qtype"] = _txt(g("qtype")) or "未分类"
        rec["topic"] = _txt(g("topic"))
        rec["text"] = _txt(g("text"))
        rec["answer"] = _txt(g("answer"))
        rec["src"] = _txt(g("src")) or f.stem
        if not rec["no"] and "no" in cols:
            rec["issues"].append(("warn", "题号空，重复题只能按内容判断"))
        if _blank(g("qtype")) and "qtype" in cols:
            rec["issues"].append(("warn", "题型空，按「未分类」算"))
        if not rec["topic"]:
            rec["issues"].append(("warn", "知识点空 —— 这题不进知识点分布，务必补上"))
        # 分值
        raw = g("score")
        score = 0.0
        if _blank(raw):
            rec["issues"].append(("warn", "分值空，按 0 分算，占比会失真"))
        else:
            try:
                v = _num(raw)
                if v is None:
                    rec["issues"].append(("warn", "分值空，按 0 分算"))
                else:
                    score = float(v)
                    if score <= 0:
                        rec["issues"].append(("warn", f"分值 {_g(score)}，不是正数"))
                    elif score > 100:
                        rec["issues"].append(("warn", f"分值 {_g(score)} 超过 100，像是单位写错"))
            except ValueError:
                rec["issues"].append(("err", f"分值「{_txt(raw)}」不是数字"))
        rec["score"] = score
        # 难度
        d, note = parse_diff(g("diff"))
        if note and "diff" in cols:
            rec["issues"].append(("warn", note))
        rec["diff"] = 3.0 if d is None else d
        rec["diff_known"] = d is not None
        if not rec["answer"] and "answer" in cols:
            rec["issues"].append(("warn", "答案要点空，重复题只能靠题干判断"))
        out.append(rec)
    if not out:
        raise hk.UserError(f"{f.name} 的表头下面没有题目行，先填几行再分析")
    return out, notes


def read_syllabus(f):
    """读知识大纲表：一列知识点。认表头；认不出就按第一列当列表。"""
    sheets = _sheets(f)
    for title, rows in sheets:
        hit = None
        for i, r in enumerate(rows[:15]):
            for j, c in enumerate(r):
                t = norm_header(c)
                if t and any(t == a or (len(a) >= 2 and t.startswith(a)) for a in SYL_ALIAS):
                    hit = (i, j)
                    break
            if hit:
                break
        if not hit:
            continue
        i0, j0 = hit
        out = []
        for r in rows[i0 + 1:]:
            v = _txt(r[j0]) if j0 < len(r) else ""
            v = re.sub(r"^\s*[一二三四五六七八九十\d]+[、.．)）]\s*", "", v).strip()
            if v and norm_topic(v) and v not in out:
                out.append(v)
        if out:
            return out
    # 没表头：把第一列非空、非纯数字的当知识点
    for title, rows in sheets:
        out = []
        for r in rows:
            v = _txt(r[0]) if r else ""
            v = re.sub(r"^\s*[一二三四五六七八九十\d]+[、.．)）]\s*", "", v).strip()
            if v and not re.fullmatch(r"[\d.]+", v) and norm_topic(v) and v not in out:
                out.append(v)
        if out:
            return out
    raise hk.UserError(f"{f.name} 里没读到知识点，把大纲整理成一列「知识点」，一行一个")


# ---------- 判重 ----------

def find_dups(rows):
    """返回 (明细行, 组, 判为重复被剔除的下标集合, 剔除分值合计)。"""
    n = len(rows)
    norm = []
    for r in rows:
        t, a = norm_text(r["text"]), norm_text(r["answer"])
        norm.append((t, a, Counter(t), Counter(a)))
    parent = list(range(n))

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    def union(a, b):
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[max(ra, rb)] = min(ra, rb)

    fuzzy = n <= 1500
    pairs, id_only = [], []
    near_total = 0
    for i in range(n):
        ti, ai, ci, cai = norm[i]
        for j in range(i + 1, n):
            tj, aj, cj, caj = norm[j]
            same_no = bool(rows[i]["no"]) and rows[i]["src"] == rows[j]["src"] and rows[i]["no"] == rows[j]["no"]
            kind, sim, basis = "", 0.0, []
            if ti and ti == tj:
                kind, basis = "完全相同", ["题干"]
            elif ai and ai == aj:
                kind, basis = "完全相同", ["答案要点"]
            elif fuzzy:
                st = _sim(ci, cj, len(ti), len(tj))
                sa = _sim(cai, caj, len(ai), len(aj))
                s = max(st, sa)
                if s > DUP_RATIO:
                    kind, sim = "高度相似", round(s, 3)
                    basis = [k for k, v in (("题干", st), ("答案要点", sa)) if v > DUP_RATIO]
            if kind:
                p = {"i": i, "j": j, "kind": kind, "sim": 1.0 if kind == "完全相同" else sim,
                     "basis": "、".join(basis) or "内容", "same_no": same_no}
                if kind == "完全相同":
                    union(i, j)
                    pairs.append(p)
                else:                      # 高度相似太多时只统计，不逐个列
                    near_total += 1
                    if near_total <= MAX_PAIRS:
                        pairs.append(p)
            elif same_no:
                id_only.append({"i": i, "j": j})
    # 题号撞了、内容还不一样：单独列出来，不参与去重
    have = {(p["i"], p["j"]) for p in pairs}
    for p in id_only:
        if (p["i"], p["j"]) not in have:
            pairs.append({"i": p["i"], "j": p["j"], "kind": "同题号重复", "sim": 0.0,
                          "basis": "题号", "same_no": True})
    groups = {}
    for i in range(n):
        groups.setdefault(find(i), []).append(i)
    groups = [v for v in groups.values() if len(v) > 1]
    removed = {x for gp in groups for x in gp[1:]}   # 只扣完全相同的，高度相似留给人判断
    lost = round(sum(rows[i]["score"] for i in removed), 2)
    pairs.sort(key=lambda p: (p["j"], p["i"]))
    return pairs, groups, removed, lost, near_total


# ---------- 统计 ----------

def _ranges(nos):
    """把题号列表压成 1–3、5、7–9 这样，省地方也好读。"""
    out, i = [], 0
    while i < len(nos):
        j = i
        try:
            cur = int(float(nos[i]))
        except ValueError:
            out.append(nos[i])
            i += 1
            continue
        while j + 1 < len(nos):
            try:
                nxt = int(float(nos[j + 1]))
            except ValueError:
                break
            if nxt != cur + (j + 1 - i):
                break
            j += 1
        out.append(f"{cur}–{cur + (j - i)}" if j > i else str(cur))
        i = j + 1
    return "、".join(out)


def _nos_text(t, nsrc):
    parts = []
    for src, nos in t["bysrc"].items():
        parts.append(f"{src} {_ranges(nos)}" if nsrc > 1 else _ranges(nos))
    s = "；".join(parts)
    return s if len(s) <= 46 else s[:45] + "…"


def _topic_name(counter, key):
    if not key:
        return EMPTY_TOPIC
    if not counter:
        return key
    return counter.most_common(1)[0][0] or key


def agg(rows, syllabus=None, top_n=TOP_N):
    total_n = len(rows)
    total_score = round(sum(r["score"] for r in rows), 2)
    if total_score <= 0:
        raise hk.UserError("分值合计是 0，先给每题填上分值再分析")
    nsrc = len({r["src"] for r in rows})

    pairs, groups, removed, lost, near = find_dups(rows)
    nid = sum(1 for p in pairs if p["kind"] == "同题号重复")

    # 知识点
    topics = OrderedDict()
    for r in rows:
        k = norm_topic(r["topic"])
        t = topics.get(k)
        if t is None:
            t = topics[k] = {"key": k, "raw": Counter(), "n": 0, "score": 0.0, "diffw": 0.0,
                             "bysrc": OrderedDict(), "types": Counter(), "dedup": 0.0, "low": 0}
        t["raw"][r["topic"]] += 1
        t["n"] += 1
        t["score"] += r["score"]
        t["diffw"] += r["diff"]
        t["dedup"] += r["score"]
        t["types"][r["qtype"]] += 1
        if not r["diff_known"]:
            t["low"] += 1
        if r["no"]:
            t["bysrc"].setdefault(r["src"], []).append(r["no"])
    for i in sorted(removed):
        t = topics[norm_topic(rows[i]["topic"])]
        t["dedup"] -= rows[i]["score"]
    for t in topics.values():
        t["name"] = _topic_name(t["raw"], t["key"])
        t["empty"] = not t["key"]
        t["share"] = t["score"] / total_score
        t["avg"] = t["diffw"] / t["n"] if t["n"] else 0.0
        t["label"] = diff_label(t["avg"])
        t["coef"] = 1.0 + 0.25 * (t["avg"] - 1.0)
        t["prio"] = round(t["score"] / total_score * 100 * t["coef"], 1)
        t["minutes"] = 0 if t["empty"] else max(10, _round5(t["n"] * BASE_MIN * t["coef"]))
    tlist = sorted(topics.values(), key=lambda t: (-t["score"], -t["avg"], t["name"]))

    # 题型
    qtypes = OrderedDict()
    for r in rows:
        q = qtypes.setdefault(r["qtype"], {"name": r["qtype"], "n": 0, "score": 0.0, "diffw": 0.0,
                                           "topics": set()})
        q["n"] += 1
        q["score"] += r["score"]
        q["diffw"] += r["diff"]
        if r["topic"]:
            q["topics"].add(norm_topic(r["topic"]))
    for q in qtypes.values():
        q["share"] = q["score"] / total_score
        q["avg"] = q["diffw"] / q["n"] if q["n"] else 0.0
        q["mean"] = q["score"] / q["n"] if q["n"] else 0.0
    qlist = sorted(qtypes.values(), key=lambda q: (-q["score"], q["name"]))

    # 难度
    diff = []
    for label, bi in BUCKETS:
        d = {"name": label, "n": 0, "score": 0.0, "target": MIX[bi]}
        diff.append(d)
    for r in rows:
        d = diff[diff_bucket(r["diff"])]
        d["n"] += 1
        d["score"] += r["score"]
    for d in diff:
        d["share"] = d["score"] / total_score
        d["dev"] = round((d["share"] - d["target"]) * 100, 1)
        d["off"] = abs(d["dev"]) > MIX_TOL
    if max(d["n"] for d in diff) == total_n:
        diff_issue = "全部题目都是同一档难度，难度结构没区分度，建议调整"
    else:
        off = [d for d in diff if d["off"]]
        if not off:
            diff_issue = "和常见 7:2:1 接近，可以接受"
        else:
            diff_issue = "、".join(f"{d['name']}偏{'多' if d['dev'] > 0 else '少'} {abs(d['dev']):.1f} 个百分点"
                                   for d in off)

    # 覆盖
    syl = [s for s in (syllabus or []) if norm_topic(s)]
    syl_keys = OrderedDict((norm_topic(s), s) for s in syl)
    cover = []
    keys = list(OrderedDict.fromkeys(list(syl_keys.keys()) + list(topics.keys())))
    for k in keys:
        t = topics.get(k)
        in_syl = k in syl_keys if syl else None
        n = t["n"] if t else 0
        sc = t["score"] if t else 0.0
        share = sc / total_score if total_score else 0.0
        if k == "":
            status, why = "缺知识点", "这几题没写知识点，补上再排"
        elif n == 0:
            status, why = "未覆盖", "大纲里有、试卷没考，核对是不是整块漏了"
        elif share >= 0.15:
            status, why = "重点覆盖", f"占 {pct(share)}，是这张卷的主干"
        elif n == 1:
            status, why = "只考 1 题", "只出了一题，抽样不足，复习别只盯这一题"
        else:
            status, why = "一般覆盖", ""
        if syl and n and not in_syl:
            status, why = "大纲外", "题目里有、大纲没列，核对大纲是不是漏了"
        cover.append({"key": k, "name": (t["name"] if t else syl_keys.get(k, k)), "in_syl": in_syl,
                      "n": n, "score": sc, "share": share, "status": status, "why": why})
    order = {"未覆盖": 0, "缺知识点": 1, "只考 1 题": 2, "重点覆盖": 3, "一般覆盖": 4, "大纲外": 5}
    cover.sort(key=lambda c: (order.get(c["status"], 9), -c["share"], c["name"]))
    cov = Counter(c["status"] for c in cover)
    status_of = {c["key"]: c["status"] for c in cover}

    # 复习清单
    review = [t for t in tlist if not t["empty"] and t["score"] > 0]
    review.sort(key=lambda t: (-t["prio"], -t["score"], t["name"]))
    for i, t in enumerate(review, 1):
        t["rank"] = i
        st = status_of.get(t["key"], "")
        if st == "只考 1 题":
            t["todo"] = "只考了 1 题，按整块过，别只盯着这一题"
        elif t["low"] and t["low"] >= max(1, t["n"] // 2):
            t["todo"] = f"有 {t['low']} 题没写难度，平均难度按「中」估的，先补难度"
        elif t["avg"] >= 4:
            t["todo"] = "难度最高：先看例题，再做 2–3 道变式"
        elif t["avg"] >= 3:
            t["todo"] = "中等难度：过公式、适用条件和典型题"
        else:
            t["todo"] = "基础题为主：快速过一遍，别花太多时间"
    top = review[:max(1, min(top_n, len(review)))]

    top3 = tlist[:3]
    return {
        "rows": rows, "n": total_n, "score": total_score, "nsrc": nsrc,
        "valid": total_n - len(removed), "valid_score": round(total_score - lost, 2),
        "topics": tlist, "qtypes": qlist, "diff": diff, "diff_issue": diff_issue,
        "cover": cover, "cov": cov, "syl": syl, "review": review, "top": top,
        "pairs": pairs, "groups": groups, "removed": removed, "lost": lost,
        "near": near, "nid": nid,
        "avg": sum(r["diff"] for r in rows) / total_n,
        "top3_share": sum(t["score"] for t in top3) / total_score,
        "minutes": sum(t["minutes"] for t in review),
        "top_minutes": sum(t["minutes"] for t in top),
    }


# ---------- Excel ----------

def _head(ws, row, head, fill="DCE6F1"):
    from openpyxl.styles import Alignment, Font, PatternFill
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=fill)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _widths(ws, widths):
    from openpyxl.utils import get_column_letter
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def write_xlsx(out, res):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font

    wb = Workbook()
    ws = wb.active
    ws.title = "总览"
    ws["A1"] = (f"考点分析（{res['nsrc']} 份卷、{res['n']} 题、"
                f"{len([t for t in res['topics'] if not t['empty']])} 个知识点）")
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = "本机分析，不联网、不上传；只按表里的题目算，不猜命题意图"
    ws["A2"].font = Font(size=9, color="787878")
    _head(ws, 4, ["项目", "数值"], "E2EFDA")
    rows = [
        ("试卷份数", res["nsrc"]),
        ("题目数", res["n"]),
        ("去重后有效题数", res["valid"]),
        ("分值合计", res["score"]),
        ("平均难度（1–5）", round(res["avg"], 2)),
        ("知识点数", len([t for t in res["topics"] if not t["empty"]])),
        ("完全相同（已去重）", len(res["groups"])),
        ("高度相似（待核对，未去重）", res["near"]),
        ("重复题涉及分值", res["lost"]),
        ("未覆盖知识点", res["cov"].get("未覆盖", 0)),
        ("只考 1 题的知识点", res["cov"].get("只考 1 题", 0)),
        ("复习总时长（分钟）", res["minutes"]),
    ]
    for i, (k, v) in enumerate(rows, 5):
        ws.cell(i, 1, k)
        ws.cell(i, 2, v)
    r = 5 + len(rows) + 1
    ws.cell(r, 1, "结论").font = Font(bold=True, size=11)
    for i, line in enumerate(conclusions(res), 1):
        ws.cell(r + i, 1, f"{i}.")
        ws.cell(r + i, 2, line).alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=r + i, start_column=2, end_row=r + i, end_column=8)
    _widths(ws, [24, 16, 14, 12, 14, 14, 14, 14])

    # 知识点分布
    ws = wb.create_sheet("知识点分布")
    ws["A1"] = "知识点分布（按分值降序）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = "占比 = 该知识点分值 ÷ 全部分值；优先级 = 分值占比 × 难度系数（1 + 0.25 ×（平均难度 − 1））"
    ws["A2"].font = Font(size=9, color="787878")
    head = ["名次", "知识点", "题数", "分值", "分值占比", "平均难度", "难度水平",
            "主要题型", "涉及题号", "去重后分值", "优先级得分", "建议时长（分钟）"]
    _head(ws, 4, head)
    for i, t in enumerate(res["topics"], 5):
        types = "、".join(k for k, _ in t["types"].most_common(2))
        nos = _nos_text(t, res["nsrc"])
        vals = [i - 4, t["name"], t["n"], t["score"], t["share"],
                round(t["avg"], 2), t["label"], types, nos, round(t["dedup"], 2), t["prio"], t["minutes"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j == 5:
                c.number_format = "0.0%"
            elif j in (4, 10):
                c.number_format = "0.##"
            elif j == 6:
                c.number_format = "0.0"
            elif j == 11:
                c.number_format = "0.0"
        if t["empty"]:
            ws.cell(i, 2).font = Font(color="C00000", bold=True)
    r = 5 + len(res["topics"]) + 1
    ws.cell(r, 1, "合计").font = Font(bold=True)
    ws.cell(r, 3, sum(t["n"] for t in res["topics"])).font = Font(bold=True)
    ws.cell(r, 4, round(sum(t["score"] for t in res["topics"]), 2)).font = Font(bold=True)
    ws.cell(r, 5, 1.0).number_format = "0.0%"
    _widths(ws, [6, 22, 6, 8, 10, 10, 9, 16, 26, 11, 11, 14])
    ws.freeze_panes = "A5"

    # 题型结构
    ws = wb.create_sheet("题型结构")
    ws["A1"] = "题型结构"
    ws["A1"].font = Font(bold=True, size=12)
    _head(ws, 3, ["题型", "题数", "分值", "分值占比", "平均难度", "题均分值", "涉及知识点数"])
    for i, q in enumerate(res["qtypes"], 4):
        vals = [q["name"], q["n"], q["score"], q["share"], round(q["avg"], 2),
                round(q["mean"], 2), len(q["topics"])]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j == 4:
                c.number_format = "0.0%"
            elif j in (3, 6):
                c.number_format = "0.##"
            elif j == 5:
                c.number_format = "0.0"
    r = 4 + len(res["qtypes"]) + 1
    ws.cell(r, 1, "合计").font = Font(bold=True)
    ws.cell(r, 2, res["n"]).font = Font(bold=True)
    ws.cell(r, 3, res["score"]).font = Font(bold=True)
    _widths(ws, [14, 8, 10, 11, 10, 11, 13])
    ws.freeze_panes = "A4"

    # 难度结构
    ws = wb.create_sheet("难度结构")
    ws["A1"] = "难度结构（易 = 1–2，中 = 3，难 = 4–5；参照常见 7:2:1）"
    ws["A1"].font = Font(bold=True, size=12)
    _head(ws, 3, ["难度档", "题数", "分值", "分值占比", "常见配比", "偏离（百分点）", "提示"], "FCE4D6")
    for i, d in enumerate(res["diff"], 4):
        vals = [d["name"], d["n"], d["score"], d["share"], d["target"], d["dev"],
                "偏离超过 10 个百分点，核对" if d["off"] else ""]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j in (4, 5):
                c.number_format = "0.0%"
            elif j == 6:
                c.number_format = "0.0"
        if d["off"]:
            ws.cell(i, 7).font = Font(color="C00000", bold=True)
    r = 4 + len(res["diff"])
    ws.cell(r, 1, "合计").font = Font(bold=True)
    ws.cell(r, 2, res["n"]).font = Font(bold=True)
    ws.cell(r, 3, res["score"]).font = Font(bold=True)
    ws.cell(r + 2, 1, "结论").font = Font(bold=True)
    ws.cell(r + 2, 2, res["diff_issue"])
    ws.merge_cells(start_row=r + 2, start_column=2, end_row=r + 2, end_column=7)
    _widths(ws, [10, 8, 10, 11, 10, 15, 30])

    # 覆盖检查
    ws = wb.create_sheet("覆盖检查")
    ws["A1"] = "覆盖检查" + ("" if res["syl"] else "（没给大纲，按已出现的知识点自检；给 --syllabus 会更准）")
    ws["A1"].font = Font(bold=True, size=12)
    _head(ws, 3, ["知识点", "在大纲", "题数", "分值", "分值占比", "状态", "说明"], "E2EFDA")
    for i, c in enumerate(res["cover"], 4):
        in_syl = "" if c["in_syl"] is None else ("是" if c["in_syl"] else "否")
        vals = [c["name"], in_syl, c["n"], c["score"], c["share"], c["status"], c["why"]]
        for j, v in enumerate(vals, 1):
            cell = ws.cell(i, j, v)
            if j == 5:
                cell.number_format = "0.0%"
            elif j == 4:
                cell.number_format = "0.##"
        if c["status"] in ("未覆盖", "只考 1 题", "缺知识点"):
            ws.cell(i, 6).font = Font(color="C00000", bold=True)
        elif c["status"] == "重点覆盖":
            ws.cell(i, 6).font = Font(color="1F6F3F", bold=True)
    r = 4 + len(res["cover"]) + 1
    ws.cell(r, 1, f"未覆盖 {res['cov'].get('未覆盖', 0)} 个、只考 1 题 {res['cov'].get('只考 1 题', 0)} 个、"
                  f"重点覆盖 {res['cov'].get('重点覆盖', 0)} 个").font = Font(bold=True)
    _widths(ws, [24, 9, 7, 8, 10, 12, 40])
    ws.freeze_panes = "A4"

    # 重复题
    ws = wb.create_sheet("重复题")
    ws["A1"] = "重复题（去标点空格后题干或答案要点相同 → 完全相同；共有字符 > 80% → 高度相似；同卷同题号 → 题号重复）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["序号", "判定", "相似度", "来源卷A", "题号A", "知识点A", "分值A",
            "来源卷B", "题号B", "知识点B", "分值B", "判定依据", "处理建议"]
    _head(ws, 3, head, "FCE4D6")
    if res["pairs"]:
        for i, p in enumerate(res["pairs"], 4):
            a, b = res["rows"][p["i"]], res["rows"][p["j"]]
            if p["kind"] == "完全相同":
                tip = "两道是同一题，删掉一条或改成新题"
            elif p["kind"] == "高度相似":
                tip = "问法几乎一样，核对是不是同一题的变体"
            else:
                tip = "同一份卷题号撞了，改题号"
            vals = [i - 3, p["kind"], p["sim"], a["src"], a["no"], a["topic"] or EMPTY_TOPIC, a["score"],
                    b["src"], b["no"], b["topic"] or EMPTY_TOPIC, b["score"],
                    p["basis"] + (" + 同题号" if p["same_no"] and p["kind"] != "同题号重复" else ""), tip]
            for j, v in enumerate(vals, 1):
                c = ws.cell(i, j, v)
                if j == 3:
                    c.number_format = "0.0%"
        r = 4 + len(res["pairs"]) + 1
        more = res["near"] - sum(1 for p in res["pairs"] if p["kind"] == "高度相似")
        ws.cell(r, 1, f"完全相同 {len(res['groups'])} 组、{res['lost']:g} 分（按一条只算一次，去重后有效 "
                      f"{res['valid']} 题）；高度相似 {res['near']} 组待人工核对"
                      + (f"，明细只列了前 {MAX_PAIRS} 组" if more > 0 else "") + "。").font = Font(bold=True)
    else:
        ws.cell(4, 1, "没有发现重复题").font = Font(bold=True)
    _widths(ws, [6, 12, 9, 12, 8, 20, 8, 12, 8, 20, 8, 14, 30])
    ws.freeze_panes = "A4"

    # 复习清单
    ws = wb.create_sheet("复习清单")
    ws["A1"] = f"复习清单 Top {len(res['top'])}（按 分值占比 × 难度系数 排）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = f"全部知识点合计约 {res['minutes']} 分钟；前 {len(res['top'])} 项约 {res['top_minutes']} 分钟"
    ws["A2"].font = Font(size=9, color="787878")
    _head(ws, 4, ["顺序", "知识点", "题数", "分值", "分值占比", "平均难度", "优先级得分", "建议时长（分钟）", "怎么复习"])
    for i, t in enumerate(res["top"], 5):
        vals = [i - 4, t["name"], t["n"], t["score"], t["share"], round(t["avg"], 2),
                t["prio"], t["minutes"], t["todo"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j == 5:
                c.number_format = "0.0%"
            elif j == 6:
                c.number_format = "0.0"
    _widths(ws, [7, 24, 7, 8, 10, 10, 11, 14, 34])
    ws.freeze_panes = "A5"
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

    def bullet(self, text, size=10.5):
        from docx.shared import Cm
        q = self.p("· " + text, size)
        q.paragraph_format.left_indent = Cm(0.6)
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


def conclusions(res):
    """给 Excel 总览和 Word 共用的结论句。"""
    out = []
    d = res["score"] - 100
    if abs(d) < 0.01:
        out.append(f"试卷 {res['nsrc']} 份、题目 {res['n']} 题，分值合计 100 分，正好是百分制。")
    else:
        out.append(f"试卷 {res['nsrc']} 份、题目 {res['n']} 题，分值合计 {_g(res['score'])} 分，"
                   f"比 100 分{'多' if d > 0 else '少'} {_g(abs(d))} 分，先核对分值。")
    top3 = res["topics"][:3]
    if top3:
        names = "、".join(f"{t['name']}（{_g(t['score'])} 分）" for t in top3)
        out.append(f"知识点一共 {len([t for t in res['topics'] if not t['empty']])} 个，前 3 名"
                   f"{names}，合计占 {pct(res['top3_share'])}。")
    ds = "、".join(f"{d['name']} {pct(d['share'])}" for d in res["diff"])
    out.append(f"难度结构：{ds}；{res['diff_issue']}。")
    if res["pairs"]:
        seg = []
        if res["groups"]:
            seg.append(f"完全相同 {len(res['groups'])} 组（{res['lost']:g} 分），按一条只算一次，"
                       f"去重后有效 {res['valid']} 题")
        if res["near"]:
            seg.append(f"高度相似 {res['near']} 组，需要人工核对是不是同一题")
        out.append("重复题：" + "；".join(seg) + "。")
    else:
        out.append("没有发现重复题。")
    c = res["cov"]
    if res["syl"]:
        out.append(f"大纲 {len(res['syl'])} 个知识点：未覆盖 {c.get('未覆盖', 0)} 个、"
                   f"只考 1 题 {c.get('只考 1 题', 0)} 个、重点覆盖 {c.get('重点覆盖', 0)} 个"
                   + (f"、大纲外 {c.get('大纲外', 0)} 个" if c.get("大纲外") else "") + "。")
    else:
        out.append(f"没给大纲，按已出现的知识点自检：重点覆盖 {c.get('重点覆盖', 0)} 个、"
                   f"只考 1 题 {c.get('只考 1 题', 0)} 个、一般覆盖 {c.get('一般覆盖', 0)} 个。")
    if res["top"]:
        first = res["top"][:3]
        out.append("最先复习：" + "、".join(f"{t['name']}（{_g(t['score'])} 分，"
                                          f"平均难度 {t['avg']:.1f}）" for t in first) + "。")
    return out


def write_docx(out, res):
    d = Doc()
    d.p("考点分析与复习建议", 20, "黑体", True, center=True, after=2)
    d.p(f"试卷 {res['nsrc']} 份　｜　题目 {res['n']} 题　｜　分值合计 {_g(res['score'])} 分　｜　"
        f"本机分析，不联网、不上传", 9.5, color=(110, 110, 110), center=True, after=10)

    d.h("一、结论")
    for i, line in enumerate(conclusions(res), 1):
        d.p(f"{i}. {line}", 10.5)

    d.h(f"二、重点知识点（Top {len(res['top'])}）")
    rows = []
    for i, t in enumerate(res["top"], 1):
        rows.append([str(i), t["name"], str(t["n"]), _g(t["score"]), pct(t["share"]),
                     f"{t['avg']:.1f}（{t['label']}）", _g(t["prio"]), _g(t["minutes"])])
    d.table(["#", "知识点", "题数", "分值", "占比", "平均难度", "优先级", "建议分钟"],
            rows, [1.0, 4.6, 1.4, 1.4, 1.6, 2.4, 1.8, 2.0], 9)
    d.hint("优先级 = 分值占比 × 难度系数；难度系数 = 1 + 0.25 ×（平均难度 − 1），平均难度按 易=1、中=3、难=5 折算。"
           "分高又难的排前面，分低又易的排后面。")

    d.h("三、复习顺序")
    for i, t in enumerate(res["top"], 1):
        d.p(f"第 {i} 步：{t['name']} —— {t['n']} 题、{_g(t['score'])} 分"
            f"（占 {pct(t['share'])}），平均难度 {t['avg']:.1f}。{t['todo']}。", 10.5)
    rest = [t for t in res["review"] if t["rank"] > len(res["top"])]
    if rest:
        d.p(f"余下 {len(rest)} 个知识点（" + "、".join(t["name"] for t in rest[:8])
            + ("等" if len(rest) > 8 else "") + "）按同样的顺序过，分值低的先各花 10 分钟过一遍概念。", 10.5)
    else:
        d.p("知识点数量不多，上面这些过完就够了。", 10.5)

    d.h("四、时间安排")
    total = res["minutes"]
    d.p(f"全部知识点合计约 {_mins(total)}（{total} 分钟），前 {len(res['top'])} 项约 "
        f"{_mins(res['top_minutes'])}（{res['top_minutes']} 分钟）。按 25 分钟一段，大约 "
        f"{max(1, math.ceil(total / 25))} 段。", 10.5)
    d.p(f"第一轮（约 70%，{_mins(int(total * 0.7))}）：照「复习顺序」往下过，每段结束时合上书复述一遍要点，"
        "说不出来的地方记下来。", 10.5)
    d.p(f"第二轮（约 30%，{_mins(int(total * 0.3))}）：只做题、只改错，把第一轮记下来的和重复题一起过。", 10.5)
    if res["pairs"]:
        bits = []
        if res["groups"]:
            bits.append(f"完全相同 {len(res['groups'])} 组")
        if res["near"]:
            bits.append(f"高度相似 {res['near']} 组")
        if res["nid"]:
            bits.append(f"同题号重复 {res['nid']} 组")
        d.p("重复题：" + "、".join(bits) + "；别把同一道题当两道练，同题号撞车的先改数据。", 10.5)
    d.p("只剩一天的排法：上午过前 3 项（" + _mins(sum(t["minutes"] for t in res["top"][:3]))
        + "），下午过第 4–8 项，晚上只做错题和重复题。", 10.5)
    d.p("有一周的排法：每天 2 段（50 分钟），按清单往下推，最后一天整套重做一遍。", 10.5)

    d.h("五、统计口径")
    for line in [
        "知识点分布按分值降序；分值空按 0 分算，难度空按「中」算，题型空记「未分类」。",
        "难度换算：易=1、中=3、难=5，偏易/较易=2、偏难/较难=4；数字 1–5 直接取，超过 5 按 5 算。",
        "难度档：1–2 算易、3 算中、4–5 算难；和常见 7:2:1 比，某档偏离超过 10 个百分点才提示。",
        "重复判定：去标点空格后题干或答案要点完全相同 → 完全相同；共有字符占较长一方 > 80% → 高度相似；"
        "同一份卷题号相同 → 题号重复。",
        "覆盖状态：0 题 = 未覆盖，1 题 = 只考 1 题，分值占比 ≥ 15% = 重点覆盖，其余 = 一般覆盖；"
        "题目里有、大纲没列的标「大纲外」。",
        "复习时长＝题数 × 6 分钟 × 难度系数，不足 10 分钟按 10 分钟，向上凑到 5 的倍数。",
    ]:
        d.bullet(line, 10)

    d.h("六、说明")
    for line in [
        "只按你给的表分析；命题意图、学生答题数据表里没有，不猜。",
        "分析的是这几张卷考了什么，不等于下次一定考这些；大纲、课标、往年真题一起看更稳。",
        "题目表和答案要点不上传、不联网、不调模型。",
    ]:
        d.bullet(line, 10)
    d.save(out)


# ---------- 命令 ----------

def _outdir(a):
    return Path(a.out_dir).expanduser() if getattr(a, "out_dir", None) else Path.cwd()


def cmd_analyze(a):
    files = [hk.need_file(p, ".xlsx", ".xlsm", ".csv") for p in a.files]
    rows, notes = [], []
    for f in files:
        rs, ns = parse_file(f)
        rows.extend(rs)
        notes.extend(ns)
    errs = [f"第 {r['row']} 行：{t}" for r in rows for lv, t in r["issues"] if lv == "err"]
    if errs:
        raise hk.UserError("有 {} 处数据不能算，先改表：\n  ".format(len(errs)) + "\n  ".join(errs[:8]))
    syllabus = read_syllabus(hk.need_file(a.syllabus, ".xlsx", ".xlsm", ".csv")) if a.syllabus else None
    res = agg(rows, syllabus, a.top)

    d = _outdir(a)
    out_x = hk.new_path(d / "考点分析.xlsx")
    out_d = hk.new_path(d / "复习建议.docx")
    write_xlsx(out_x, res)
    write_docx(out_d, res)

    print(f"分析 {res['nsrc']} 份卷、{res['n']} 题、"
          f"{len([t for t in res['topics'] if not t['empty']])} 个知识点")
    for nt in dict.fromkeys(notes):
        print(f"  · {nt}")
    print(f"分值合计 {_g(res['score'])} 分" + ("" if abs(res["score"] - 100) < 0.01 else
                                               f"（不是 100 分，差 {_g(res['score'] - 100)} 分）"))
    print()
    print("知识点分布（按分值）")
    head_row(["知识点", "题", "分值", "占比", "难度"], [22, 4, 7, 8, 6])
    for t in res["topics"][:12]:
        row_out([t["name"], str(t["n"]), _g(t["score"]), pct(t["share"]), f"{t['avg']:.1f}"],
                [22, 4, 7, 8, 6], [False, True, True, True, True])
    if len(res["topics"]) > 12:
        print(f"  …… 另 {len(res['topics']) - 12} 个")
    print()
    print("难度结构：" + " / ".join(f"{d['name']} {_g(d['score'])} 分（{pct(d['share'])}）" for d in res["diff"]))
    print(f"  {res['diff_issue']}")
    c = res["cov"]
    print(f"覆盖：重点覆盖 {c.get('重点覆盖', 0)}、只考 1 题 {c.get('只考 1 题', 0)}、"
          f"未覆盖 {c.get('未覆盖', 0)}" + (f"、大纲外 {c.get('大纲外', 0)}" if c.get("大纲外") else ""))
    for x in [x for x in res["cover"] if x["status"] in ("未覆盖", "只考 1 题", "缺知识点", "大纲外")][:6]:
        print(f"  ⚠ {x['status']}：{x['name']} —— {x['why']}")
    if res["pairs"]:
        bits = []
        if res["groups"]:
            bits.append(f"完全相同 {len(res['groups'])} 组（{_g(res['lost'])} 分，按一条算）")
        if res["near"]:
            bits.append(f"高度相似 {res['near']} 组（人工核对）")
        if res["nid"]:
            bits.append(f"同题号重复 {res['nid']} 组")
        print("重复题：" + "、".join(bits) + f"；去重后有效 {res['valid']} 题")
        for p in res["pairs"][:5]:
            a1, b1 = res["rows"][p["i"]], res["rows"][p["j"]]
            print(f"  · {p['kind']}：{a1['src']} {a1['no']} ↔ {b1['src']} {b1['no']}"
                  + (f"（相似度 {p['sim']:.0%}）" if p["kind"] == "高度相似" else ""))
    else:
        print("重复题：没有")
    print()
    print(f"复习顺序（Top {len(res['top'])}，全部知识点约 {_mins(res['minutes'])}）：")
    for t in res["top"]:
        print(f"  {t['rank']}. {pad(t['name'], 20)} {pad(_g(t['score']) + ' 分', 8)} "
              f"难度 {t['avg']:.1f}  约 {t['minutes']} 分钟")
    print()
    print(f"已存：{out_x}")
    print(f"已存：{out_d}")
    return 0


def _selftest():
    """用内置的小样本自检统计引擎，改过脚本先跑一遍。"""
    bad = 0

    def ok(name, cond, detail=""):
        nonlocal bad
        if cond:
            print(f"  ✔ {name}")
        else:
            bad += 1
            print(f"  ✘ {name}　{detail}")

    def mk(no, qtype, topic, score, diff, text="", answer="", src="测试卷"):
        dch, _ = parse_diff(diff)
        return {"row": 0, "file": "", "no": no, "qtype": qtype, "topic": topic,
                "score": float(score), "diff": 3.0 if dch is None else dch,
                "diff_known": dch is not None, "text": text, "answer": answer, "src": src, "issues": []}

    print("参数校验：用内置算例检查统计引擎")
    # 1 解析
    ok("难度「易」= 1", parse_diff("易")[0] == 1.0)
    ok("难度「中偏难」= 4", parse_diff("中偏难")[0] == 4.0)
    ok("难度「5」= 5", parse_diff("5")[0] == 5.0)
    ok("难度「7」按 5 算并提示", parse_diff("7")[0] == 5.0 and "超过" in parse_diff("7")[1])
    ok("难度乱写返回提示", parse_diff("随便")[0] is None and "认不出" in parse_diff("随便")[1])
    ok("分值「2分」= 2", _num("2分") == 2.0)
    ok("分值「1,200」= 1200", _num("1,200") == 1200.0)

    # 2 分布
    rows = [mk("1", "单选", "甲", 10, "易"), mk("2", "单选", "甲", 10, "难"),
            mk("3", "填空", "乙", 5, "中"), mk("4", "简答", "丙", 5, "中")]
    r = agg(rows)
    t = {x["name"]: x for x in r["topics"]}
    ok("知识点 3 个", len(r["topics"]) == 3)
    ok("甲 2 题 20 分 66.7%", t["甲"]["n"] == 2 and t["甲"]["score"] == 20 and
       abs(t["甲"]["share"] - 2 / 3) < 1e-6)
    ok("甲平均难度 3.0", abs(t["甲"]["avg"] - 3.0) < 1e-9)
    ok("按分值降序", [x["name"] for x in r["topics"]][0] == "甲")
    ok("合计 30 分", r["score"] == 30)

    # 3 难度结构
    d = {x["name"]: x for x in r["diff"]}
    ok("难度按分值分档 10/10/10", d["易"]["score"] == 10 and d["中"]["score"] == 10 and d["难"]["score"] == 10)
    ok("偏离算得对（易 −36.7）", abs(d["易"]["dev"] - (-36.7)) < 0.05, str(d["易"]["dev"]))
    ok("偏离超 10 个百分点标记", d["易"]["off"] and d["难"]["off"] and d["中"]["off"])

    # 4 判重
    long_a = "先算括号里的值再按从左到右的顺序做乘除最后做加减"
    long_b = "先算括号里的值再按从左到右的顺序做乘除最后做加减"
    rows2 = rows + [mk("5", "简答", "甲", 10, "中", "", long_a), mk("6", "简答", "乙", 10, "中", "", long_b)]
    r2 = agg(rows2)
    ok("答案要点相同判重复", any(p["kind"] == "完全相同" for p in r2["pairs"]))
    ok("重复题剔除 1 题 10 分", r2["valid"] == len(rows2) - 1 and abs(r2["lost"] - 10) < 1e-9)
    rows3 = rows + [mk("7", "单选", "乙", 5, "中", "A 选项内容", "", "卷甲"),
                    mk("7", "单选", "丙", 5, "中", "B 选项完全不同", "", "卷甲")]
    r3 = agg(rows3)
    ok("同卷同题号判题号重复", any(p["kind"] == "同题号重复" for p in r3["pairs"]))
    ok("题号重复不参与去重", r3["valid"] == len(rows3))
    rows4 = [mk("1", "单选", "甲", 5, "易", "对，可以还原"),
             mk("2", "单选", "甲", 5, "易", "错，可以还原")]
    r4 = agg(rows4)
    ok("短答案不做相似判定（不误判）", not r4["pairs"])

    # 5 优先级与时长
    rows5 = [mk("1", "单选", "难甲", 10, "难"), mk("2", "单选", "难甲", 10, "难"),
             mk("3", "单选", "易乙", 20, "易")]
    r5 = agg(rows5)
    ok("同分值难的在前面", r5["top"][0]["name"] == "难甲")
    ok("时长按题数与难度估（2 题 × 6 分钟 × 2.0 = 25）", r5["top"][0]["minutes"] == 25, str(r5["top"][0]["minutes"]))

    # 6 覆盖
    r6 = agg([mk("1", "单选", "甲", 10, "易"), mk("2", "单选", "甲", 10, "易"),
              mk("3", "单选", "甲", 10, "易"), mk("4", "单选", "乙", 70, "易")],
             ["甲", "乙", "丙", "丁"])
    cov = {x["name"]: x["status"] for x in r6["cover"]}
    ok("大纲有、卷子没考 → 未覆盖", cov.get("丙") == "未覆盖")
    ok("占比高 → 重点覆盖", cov.get("乙") == "重点覆盖")
    r7 = agg([mk("1", "单选", "甲", 90, "易"), mk("2", "单选", "甲", 5, "易"), mk("3", "单选", "甲", 5, "易"),
              mk("4", "单选", "乙", 10, "易")])
    cov7 = {x["name"]: x["status"] for x in r7["cover"]}
    ok("只考 1 题且占比低 → 只考 1 题", cov7.get("乙") == "只考 1 题")

    # 7 表头识别
    i, cols = find_header([["考试题目表"], ["序号", "题型", "考点", "分值(分)", "难度", "答案与解析"]])
    ok("表头识别：序号/考点/分值(分)/难度",
       i == 1 and cols.get("no") == 0 and cols.get("topic") == 2 and cols.get("score") == 3 and
       cols.get("diff") == 4 and cols.get("answer") == 5)

    # 8 全覆盖的难度（全同档）
    r8 = agg([mk("1", "单选", "甲", 50, "易"), mk("2", "单选", "乙", 50, "易")])
    ok("全部同一档难度给提示", "同一档难度" in r8["diff_issue"])

    if bad:
        print(f"结论：{bad} 项不对，先别用。")
        return 2
    print("结论：引擎正常，可以 analyze。")
    return 0


def cmd_check(a):
    if not a.files:
        return _selftest()
    err_n = warn_n = 0
    for path in a.files:
        f = hk.need_file(path, ".xlsx", ".xlsm", ".csv")
        try:
            rows, notes = parse_file(f)
        except hk.UserError as e:
            print(f"✘ {f.name}：{e}")
            err_n += 1
            continue
        print(f"检查 {f.name}：{len(rows)} 题")
        for nt in notes:
            print(f"  · {nt}")
        for r in rows:
            where = f"第 {r['row']} 行（{r['src']} {('第 ' + r['no'] + ' 题') if r['no'] else ''}）"
            for lv, t in r["issues"]:
                if lv == "err":
                    err_n += 1
                    print(f"  ✘ {where}：{t}")
                else:
                    warn_n += 1
                    print(f"  ⚠ {where}：{t}")
        seen = OrderedDict()
        for r in rows:
            if r["no"]:
                seen.setdefault((r["src"], r["no"]), []).append(r["row"])
        for (src, no), rs in seen.items():
            if len(rs) > 1:
                warn_n += 1
                print(f"  ⚠ {src} 题号 {no} 出现 {len(rs)} 次（第 {'、'.join(map(str, rs))} 行）——"
                      "是重复录入，还是题号写重了？")
        pairs, groups, removed, lost, near = find_dups(rows)
        if pairs:
            warn_n += 1
            kinds = Counter(p["kind"] for p in pairs)
            if near > kinds.get("高度相似", 0):
                kinds["高度相似"] = near
            print(f"  ⚠ 重复题 {len(pairs)} 组（" + "、".join(f"{k} {v}" for k, v in kinds.items()) +
                  (f"）；完全相同的按一条算，去重后有效 {len(rows) - len(removed)} 题"
                   if removed else "）；都只是相似，需人工核对"))
        tot = round(sum(r["score"] for r in rows), 2)
        if abs(tot - 100) > 0.01:
            warn_n += 1
            print(f"  ⚠ 分值合计 {_g(tot)} 分，不是 100 分（差 {_g(tot - 100)} 分），核对是不是漏算或多算")
        print(f"  小结：{len(rows)} 题、{_g(tot)} 分")
        print()
    if err_n:
        print(f"结论：错误 {err_n} 处、提示 {warn_n} 处。先把错误改掉再 analyze。")
        return 2
    if warn_n:
        print(f"结论：没有错误，{warn_n} 处提示，改完再 analyze（提示不影响出表）。")
        return 0
    print("结论：表没问题，可以 analyze。")
    return 0


SAMPLE = [
    # (题型, 知识点, 分值, 难度, 题干, 答案要点)
    ("单选", "计算机组成与硬件", 1, "易", "CPU 主要由哪两部分组成", "运算器和控制器"),
    ("多选", "计算机组成与硬件", 2, "易", "下列属于计算机输入设备的有", "键盘、鼠标、扫描仪、手写板"),
    ("多选", "计算机组成与硬件", 2, "难", "关于存储器，下列说法正确的有", "RAM 断电丢失、ROM 断电保留、Cache 比内存快、硬盘属于外存"),
    ("判断", "计算机组成与硬件", 1, "易", "ROM 中的程序断电后会全部丢失", "错，ROM 断电后内容仍然保留"),
    ("判断", "计算机组成与硬件", 1, "易", "内存的容量通常比硬盘小得多", "对，内存以 GB 计，硬盘常以 TB 计"),
    ("单选", "操作系统", 1, "易", "Windows 中查看和管理文件的程序是", "资源管理器"),
    ("单选", "操作系统", 1, "易", "在 Windows 中彻底删除文件、不进回收站的快捷键是", "Shift+Delete"),
    ("单选", "操作系统", 1, "易", "下列文件扩展名中属于可执行程序的是", ".exe"),
    ("判断", "操作系统", 1, "易", "同一文件夹下可以存在两个完全同名的文件", "错，同一文件夹不能有同名文件"),
    ("填空", "操作系统", 1, "易", "Windows 中复制文件的快捷键是____", "Ctrl+C"),
    ("单选", "办公软件 Word", 1, "易", "Word 中把选中文字加粗的快捷键是", "Ctrl+B"),
    ("单选", "办公软件 Word", 1, "易", "Word 文档默认的扩展名是", ".docx"),
    ("单选", "办公软件 Word", 1, "易", "要在每页顶部重复出现同一行文字，应该使用", "页眉"),
    ("判断", "办公软件 Word", 1, "中", "Word 中页码只能加在页面底部", "错，页码可以放在页眉、页脚或页面任意位置"),
    ("单选", "办公软件 Excel", 1, "易", "Excel 中求一组数据平均值的函数是", "AVERAGE"),
    ("单选", "办公软件 Excel", 1, "中", "单元格里显示一串 #### 通常是因为", "列宽不够，把列拉宽即可"),
    ("单选", "办公软件 Excel", 1, "易", "Excel 工作簿默认的扩展名是", ".xlsx"),
    ("多选", "办公软件 Excel", 2, "中", "下列关于绝对引用的说法正确的有", "$A$1 行列都锁定、复制公式时引用不变、按 F4 可切换引用方式"),
    ("多选", "办公软件 Excel", 2, "难", "下列函数中能完成条件统计的有", "COUNTIF、SUMIF、COUNTIFS、SUMIFS"),
    ("判断", "办公软件 Excel", 1, "易", "Excel 中一个工作簿只能有一张工作表", "错，一个工作簿可以有多张工作表"),
    ("单选", "办公软件 PowerPoint", 1, "易", "PowerPoint 演示文稿默认的扩展名是", ".pptx"),
    ("单选", "办公软件 PowerPoint", 1, "易", "放映演示文稿时从第一张开始的快捷键是", "F5"),
    ("多选", "办公软件 PowerPoint", 2, "中", "下列关于幻灯片母版的描述正确的有", "统一版式、统一字体、统一背景、改了以后所有页同步变化"),
    ("单选", "计算机网络", 1, "易", "IP 地址 192.168.1.1 属于哪一类地址", "C 类私有地址"),
    ("单选", "计算机网络", 1, "易", "HTTP 协议默认使用的端口号是", "80"),
    ("单选", "计算机网络", 1, "易", "局域网的英文缩写是", "LAN"),
    ("判断", "计算机网络", 1, "易", "IPv4 地址由 32 位二进制数组成", "对，IPv4 是 32 位"),
    ("填空", "计算机网络", 1, "中", "把域名解析成 IP 地址的服务叫____", "DNS"),
    ("单选", "信息安全", 1, "易", "下列密码中最不容易被猜到的是", "大小写字母加数字和符号的 12 位密码"),
    ("单选", "信息安全", 1, "易", "收到自称银行、要求点链接改密码的短信，正确做法是", "不点链接，打官方客服电话核实"),
    ("判断", "信息安全", 1, "易", "在公共 WiFi 下登录网银是安全的", "错，公共 WiFi 可能被监听"),
    ("单选", "数据库基础", 1, "易", "关系数据库中用于查询数据的语句是", "SELECT"),
    ("简答", "数据库基础", 12, "中", "简述主键的作用，并举例说明", "主键唯一标识一行、不能重复不能为空，如学生表的学号"),
    ("单选", "算法与程序设计", 1, "易", "描述算法常用的图形工具是", "流程图"),
    ("判断", "算法与程序设计", 1, "易", "算法必须在有限步内结束", "对，有穷性是算法的基本特征"),
    ("单选", "多媒体技术", 1, "易", "下列文件格式中属于音频格式的是", ".mp3"),
    ("单选", "计算机组成与硬件", 1, "易", "计算机中运算器和控制器合称为", "中央处理器 CPU"),
    ("单选", "计算机组成与硬件", 1, "中", "下列设备中属于输出设备的是", "显示器"),
    ("多选", "计算机组成与硬件", 2, "易", "下列关于显示器的说法正确的有", "分辨率越高越清晰、尺寸按对角线量、液晶比 CRT 省电、刷新率越高越稳"),
    ("判断", "计算机组成与硬件", 1, "易", "缓存 Cache 的速度比内存快", "对，Cache 在 CPU 与内存之间"),
    ("判断", "计算机组成与硬件", 1, "易", "存储容量单位从小到大是 B、KB、MB、GB、TB", "对，按 1024 进制依次递增"),
    ("单选", "操作系统", 1, "易", "Windows 中在当前打开的窗口之间切换的快捷键是", "Alt+Tab"),
    ("单选", "操作系统", 1, "易", "在 Windows 中给选中的文件重命名，可以按", "F2"),
    ("判断", "操作系统", 1, "易", "回收站里的文件可以还原到原来的位置", "对，可以还原"),
    ("填空", "操作系统", 1, "易", "Windows 中撤销上一步操作的快捷键是____", "Ctrl+Z"),
    ("单选", "办公软件 Word", 1, "易", "给一段文字设置首行缩进两个字符，应该在", "段落对话框里设置首行缩进"),
    ("单选", "办公软件 Word", 1, "易", "Word 中查找文字的快捷键是", "Ctrl+F"),
    ("多选", "办公软件 Word", 2, "易", "Word 中可以用来强调文字的方式有", "加粗、倾斜、下划线、改变字体颜色"),
    ("填空", "办公软件 Word", 1, "易", "在 Word 里把光标移到文档开头，快捷键是____", "Ctrl+Home"),
    ("单选", "办公软件 Excel", 1, "易", "Excel 中统计满足条件的单元格个数的函数是", "COUNTIF"),
    ("单选", "办公软件 Excel", 1, "易", "Excel 中把两段文字连接起来的运算符是", "&"),
    ("单选", "办公软件 Excel", 1, "易", "Excel 中冻结首行的操作在哪个选项卡下", "视图选项卡下的冻结窗格"),
    ("多选", "办公软件 Excel", 2, "中", "关于 Excel 排序，下列说法正确的有", "可以按多列排序、可以按颜色排序、可以自定义序列、排序前建议选中整张表"),
    ("多选", "办公软件 Excel", 2, "中", "下列属于 Excel 常用图表类型的有", "柱形图、折线图、饼图、散点图"),
    ("判断", "办公软件 Excel", 1, "易", "Excel 中的公式必须以等号开头", "对，公式以 = 开头"),
    ("单选", "办公软件 PowerPoint", 1, "易", "让同一对象按顺序依次出现的动画是", "进入动画并设置开始方式为单击时"),
    ("单选", "办公软件 PowerPoint", 1, "易", "放映时切换到下一张幻灯片的常用键是", "空格键或 PageDown"),
    ("多选", "办公软件 PowerPoint", 2, "中", "制作演示文稿时常见的错误有", "一页塞太多字、字号太小、配色太杂、动画过多"),
    ("判断", "办公软件 PowerPoint", 1, "易", "幻灯片可以设置自动循环放映", "对，可以设置循环放映"),
    ("单选", "计算机网络", 1, "易", "www.example.com 中的 com 表示", "商业机构"),
    ("单选", "计算机网络", 1, "易", "电子邮件地址中 @ 前面的部分是", "用户名"),
    ("单选", "计算机网络", 1, "易", "下列属于浏览器的软件是", "Chrome"),
    ("判断", "计算机网络", 1, "易", "同一局域网内的两台电脑可以共享打印机", "对，可以共享"),
    ("填空", "计算机网络", 1, "易", "互联网上最基础的传输层协议之一是____", "TCP"),
    ("单选", "信息安全", 1, "易", "防止 U 盘传播病毒，最有效的做法是", "接入前先杀毒、关闭自动运行"),
    ("单选", "信息安全", 1, "易", "下列做法中符合个人信息保护要求的是", "不把身份证照片发到公开群聊"),
    ("判断", "信息安全", 1, "易", "定期备份重要数据是防范勒索病毒的常用手段", "对，备份能降低损失"),
    ("单选", "数据库基础", 1, "易", "数据库中一张二维表的一行称为", "一条记录"),
    ("单选", "数据库基础", 1, "易", "SQL 中删除表中数据的语句是", "DELETE"),
    ("简答", "数据库基础", 10, "难", "写出学生表按班级分组统计人数的 SQL 思路", "SELECT 班级, COUNT(*) FROM 学生 GROUP BY 班级"),
    ("单选", "算法与程序设计", 1, "易", "程序设计的三种基本结构是", "顺序、选择、循环"),
    ("单选", "算法与程序设计", 1, "易", "Python 中输出内容的函数是", "print()"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "试卷题目示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "题目表"
    ws["A1"] = "示例：两份试卷的题目表（数字和题目都是编的，只用来试 check / analyze）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["题号", "题型", "知识点", "分值", "难度", "题干", "答案要点", "来源卷"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")

    data = []
    for idx, row in enumerate(SAMPLE):
        src = "期中卷" if idx < 36 else "期末卷"
        no = idx + 1 if idx < 36 else idx - 35
        data.append([no] + list(row) + [src])
    # 故意留的第 3 处：期末卷第 23 题被复制了一遍（同卷同题号、内容相同）
    dup = next(r for r in data if r[7] == "期末卷" and r[0] == 23)
    data.append(list(dup))
    # 故意留的第 2 处：某题知识点空着
    data[41][2] = ""
    for i, row in enumerate(data, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j == 4:
                c.number_format = "0"
    for j, w in enumerate([6, 14, 22, 6, 6, 40, 46, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"

    ws2 = wb.create_sheet("填表说明")
    for i, t in enumerate([
        "这是示例表，故意留了 3 处问题，用 check 能看出来：",
        "  ① 分值合计不是 100（第 33 题简答写成 12 分，多算 2 分；又被复制了一行 1 分的题）",
        f"  ② 第 {3 + 41} 行的知识点是空的",
        "  ③ 期末卷的题号 23 出现了两次（同一题被复制了一遍）",
        "",
        "表头写「题号、题型、知识点、分值、难度、答案要点、来源卷」就能认出，括号里的单位会自动忽略。",
        "难度可以写 易/中/难，也可以写 1–5；偏易/较易记 2，偏难/较难记 4。",
        "分值空按 0 分算，难度空按「中」算，知识点空不进知识点分布。",
        "",
        "想用大纲核对覆盖情况，另建一张表，一列「知识点」，一行一个，analyze 时加 --syllabus。",
    ], 1):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 90
    wb.save(str(out))

    print(f"已存：{out}")
    print(f"共 {len(data)} 行、2 份卷，故意留了 3 处：")
    print("  · 分值合计 103 分，不是 100（简答多算了 2 分，还有一行重复题）")
    print(f"  · 第 {3 + 41} 行的知识点空着")
    print("  · 期末卷题号 23 出现两次（同一题被复制一遍）")
    print("\n接着跑：check 试卷题目示例.xlsx　和　analyze 试卷题目示例.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读题目表、能写考点分析 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写复习建议 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("题号和题型、知识点、分值、难度、答案要点、来源卷的列名都能自动识别；.xlsx 和 .csv 都能读")
    print("这个技能在本机运行：不联网、不用 Key、不上传题目和答案，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ep.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("analyze", help="主命令：算知识点分布、题型、难度、覆盖、重复题，出 Excel 和 Word")
    c.add_argument("files", nargs="+", help="试卷题目表（.xlsx / .csv，可以一次给几份）")
    c.add_argument("--syllabus", help="知识大纲表（一列知识点），用来查未覆盖的考点")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")
    c.add_argument("--top", type=int, default=TOP_N, help=f"复习清单取前几名（默认 {TOP_N}）")

    c = s.add_parser("check", help="不带参数自检引擎；带表逐行查分值、难度、知识点、题号、重复题")
    c.add_argument("files", nargs="*", help="要检查的题目表（.xlsx / .csv）")

    c = s.add_parser("sample", help="造一份两份试卷、73 行的示例表")
    c.add_argument("--out")

    return hk.run(p, {"analyze": cmd_analyze, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
