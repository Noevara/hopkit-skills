"""文献综述：本机整理文献表、按主题分组，核对综述正文的引用和表对不对得上。不联网、不调用模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

import hk_route as hk

COLS = ["编号", "作者", "年份", "题名", "期刊", "方法", "样本", "主要发现", "局限", "主题", "立场"]
MUST = ["编号", "作者", "年份", "题名", "主要发现", "主题"]
CITE = re.compile(r"[\[［]\s*(\d+(?:\s*[-–~,，、]\s*\d+)*)\s*[\]］]")
BIG = ["填补空白", "填补了", "尚无研究", "尚未有研究", "没有研究", "国内外均未", "首次", "首创", "众所周知", "学界一致认为", "普遍认为", "大量研究表明", "诸多学者"]
REF_HEAD = re.compile(r"^#*\s*(参考文献|References|Bibliography)\s*[:：]?\s*$", re.I)
SENT = re.compile(r"[^。！？!?]+[。！？!?]?")
WHO = re.compile(r"^\s*(?:[一-鿿]{2,4}(?:等人?|和[一-鿿]{2,4}|与[一-鿿]{2,4})?|[A-Z][A-Za-z\-]+(?:\s+(?:et al\.|and\s+[A-Z][A-Za-z\-]+))?)\s*(?:[（(]\s*(?:19|20)\d{2}|[\[［]\s*\d)")


def read_table(p):
    f = hk.need_file(p, ".csv", ".md", ".txt")
    t = hk.read_text(f)
    if f.suffix.lower() == ".csv":
        rows = list(csv.reader(io.StringIO(t)))
    else:
        rows = [[c.strip() for c in ln.strip().strip("|").split("|")] for ln in t.splitlines() if ln.strip().startswith("|")]
        rows = [r for r in rows if not all(re.fullmatch(r":?-{2,}:?", c) for c in r)]
    rows = [r for r in rows if any(c.strip() for c in r)]
    if not rows:
        raise hk.UserError(f"{f.name} 里没有表格")
    head = [c.strip().lstrip("﻿") for c in rows[0]]
    miss = [c for c in ("编号", "主题") if c not in head]
    if miss:
        raise hk.UserError(f"{f.name} 缺少这几列：{'、'.join(miss)}。先跑 template 看列名")
    out, seen = [], Counter()
    for r in rows[1:]:
        d = {h: (r[i].strip() if i < len(r) else "") for i, h in enumerate(head)}
        m = re.search(r"\d+", d.get("编号", ""))
        d["_n"] = int(m[0]) if m else None
        if d["_n"] is not None:
            seen[d["_n"]] += 1
        out.append(d)
    return out, [n for n, c in seen.items() if c > 1]


def themes(d):
    return [x.strip() for x in re.split(r"[;；、,，/]", d.get("主题", "")) if x.strip()] or ["（没填主题）"]


def year(d):
    m = re.search(r"(19|20)\d{2}", d.get("年份", ""))
    return int(m[0]) if m else None


def expand(s):
    out = []
    for part in re.split(r"[,，、]", s):
        r = [int(x) for x in re.findall(r"\d+", part)]
        out += list(range(r[0], r[1] + 1)) if len(r) == 2 and r[0] <= r[1] <= r[0] + 60 else r
    return out


def cmd_template(a):
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path("文献表.csv"))
    with out.open("w", encoding="utf-8-sig", newline="") as f:
        csv.writer(f).writerow(COLS)
    print(f"已写：{out}\n列：{'、'.join(COLS)}\n「主题」可以填几个，用分号隔开；「立场」填 支持 / 反对 / 混合 / 不涉及，说的是它对该主题主要结论的态度")


def cmd_group(a):
    rows, dup = read_table(a.table)
    g = defaultdict(list)
    for d in rows:
        for t in themes(d):
            g[t].append(d)
    ys = [y for y in map(year, rows) if y]
    L = ["# 文献分组", "", f"- 共 {len(rows)} 篇" + (f"，{min(ys)}—{max(ys)} 年" if ys else "")]
    if ys:
        L.append("- 按年份：" + "、".join(f"{y} 年 {n} 篇" for y, n in sorted(Counter(ys).items())))
    ms = Counter(d.get("方法") or "没填" for d in rows)
    L.append("- 按方法：" + "、".join(f"{k} {n} 篇" for k, n in ms.most_common()))
    if dup:
        L.append("- ⚠ 编号重复：" + "、".join(map(str, sorted(dup))))
    L.append("")
    for t, ds in sorted(g.items(), key=lambda x: -len(x[1])):
        st = Counter(d.get("立场", "") for d in ds)
        L += [f"## {t}（{len(ds)} 篇）", ""]
        for d in sorted(ds, key=lambda d: year(d) or 0):
            L.append(f"- [{d['_n'] if d['_n'] is not None else '?'}] {d.get('作者') or '【缺作者】'}（{d.get('年份') or '【缺年份】'}）"
                     f"{d.get('方法', '')}：{d.get('主要发现') or '【缺主要发现】'}")
        if st.get("支持") and st.get("反对"):
            L.append(f"- **有分歧**：支持 {st['支持']} 篇、反对 {st['反对']} 篇。写的时候要说清分歧在哪（样本、方法、定义），不能只写一边")
        if len(ds) == 1:
            L.append("- 只有 1 篇：不单独成节，并到相近主题，或者补文献")
        L.append("")
    lack = [(d["_n"], [c for c in MUST if not d.get(c)]) for d in rows if any(not d.get(c) for c in MUST)]
    if lack:
        L += ["## 还缺的", ""] + [f"- [{n if n is not None else '?'}] 缺：{'、'.join(c)}" for n, c in lack] + [""]
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path(a.table).expanduser().with_name("文献分组.md"))
    out.write_text("\n".join(L) + "\n", encoding="utf-8")
    print("\n".join(L) + f"\n\n已写：{out}")


def cmd_check(a):
    rows, _ = read_table(a.table)
    have = {d["_n"]: d for d in rows if d["_n"] is not None}
    t, body = hk.read_text(hk.need_file(a.file, ".docx", ".md", ".txt")), []
    for ln in t.splitlines():
        if REF_HEAD.match(ln.strip()):
            break
        body.append(ln)
    ps = [p.strip() for p in body if p.strip() and not p.strip().startswith("#")]
    used, must, better = [], [], []
    for i, p in enumerate(ps, 1):
        ns = [n for m in CITE.finditer(p) for n in expand(m[1])]
        used += ns
        bad = sorted({n for n in ns if n not in have})
        if bad:
            must.append(f"第 {i} 段引了 {'、'.join(f'[{n}]' for n in bad)}，文献表里没有")
        src = set(re.findall(r"\d+(?:\.\d+)?", " ".join(str(v).replace(",", "") for n in set(ns) if n in have for k, v in have[n].items() if k not in ("编号", "年份", "_n"))))
        plain = re.sub(r"(?<=\d),(?=\d{3})", "", CITE.sub("", p))
        for num in dict.fromkeys(re.findall(r"\d+(?:\.\d+)?", plain)):
            if re.fullmatch(r"(19|20)\d{2}", num) or len(num) == 1 or num in src:
                continue
            must.append(f"第 {i} 段的「{num}」在它引的文献的表里找不到，回原文核对")
        if not ns and len(p) > 60:
            better.append(f"第 {i} 段没有引用（{len(p)} 字）：是自己的归纳就留着，是别人的结论要补引用")
        ss = [s for s in SENT.findall(p) if s.strip()]
        w = sum(bool(WHO.match(s)) for s in ss)
        if w >= 3 and w * 2 >= len(ss):
            better.append(f"第 {i} 段 {len(ss)} 句里 {w} 句是「某人（年份）……」开头，像流水账：先说这几篇共同说明什么、分歧在哪，再引")
        if len(set(ns)) == 1 and len(ss) >= 5:
            better.append(f"第 {i} 段 {len(ss)} 句只靠 [{ns[0]}] 一篇")
        hit = [w for w in BIG if w in p]
        if hit:
            better.append(f"第 {i} 段有「{'、'.join(hit)}」：要有检索范围和文献支撑，没有就删")
    idle = sorted(set(have) - set(used))
    L = [f"# 综述自查：{Path(a.file).name}", "", f"- {len(ps)} 段，引了 {len(set(used) & set(have))} 篇，文献表共 {len(have)} 篇", ""]
    L += ["## 必须核对", ""] + ([f"- {x}" for x in must] or ["- 没有"]) + [""]
    L += ["## 建议改", ""] + ([f"- {x}" for x in better] or ["- 没有"]) + [""]
    L += ["## 文献表里有、正文没引", "", "- " + ("、".join(f"[{n}]" for n in idle) if idle else "没有"), ""]
    L.append("只核对了编号、数字和写法，没有核对文献是真是假、结论有没有转述错：这两件要回原文看。")
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path(a.file).expanduser().with_name(Path(a.file).stem + "-综述自查.md"))
    out.write_text("\n".join(L) + "\n", encoding="utf-8")
    print("\n".join(L) + f"\n\n已写：{out}")
    return 1 if must else 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="litreview.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    c = s.add_parser("template", help="出一张空文献表"); c.add_argument("--out")
    c = s.add_parser("group", help="按主题分组，看分歧和缺项"); c.add_argument("table"); c.add_argument("--out")
    c = s.add_parser("check", help="综述正文和文献表对一遍"); c.add_argument("file"); c.add_argument("table"); c.add_argument("--out")
    return hk.run(p, {"template": cmd_template, "group": cmd_group, "check": cmd_check}, argv)


if __name__ == "__main__":
    sys.exit(main())
