"""降重自查：本机比对新稿和自己的旧稿、文献，标出重复段、漏掉的引号和引用。不联网、不调用模型，不改稿件。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk

KINDS = (".docx", ".md", ".txt")
MIN_RUN = 13  # 连续这么多个字（不算标点空格）一样就算重复
REF_HEAD = re.compile(r"^#*\s*(参考文献|References|Bibliography)\s*[:：]?\s*$", re.I)
CITE = re.compile(r"[\[［]\s*\d+(?:\s*[-–~,，、]\s*\d+)*\s*[\]］]|[（(][^（）()]{1,40}[，,]\s*(?:19|20)\d{2}[a-z]?[）)]|et al\.|等[（(]\s*(?:19|20)\d{2}")
OPEN, CLOSE = "“「『", "”」』"


def is_word(c):
    return c.isalnum()


def norm(text):
    """只留字母、数字、汉字，同时记住每个字在原文里的位置"""
    chars, pos = [], []
    for i, c in enumerate(text):
        if is_word(c):
            chars.append(c.lower())
            pos.append(i)
    return "".join(chars), pos


def split_refs(text):
    body, refs, hit = [], [], False
    for ln in text.splitlines():
        if not hit and REF_HEAD.match(ln.strip()):
            hit = True
            continue
        (refs if hit else body).append(ln)
    return "\n".join(body), refs


def paragraphs(body):
    return [p.strip() for p in body.splitlines() if p.strip()]


def index_of(s, k):
    idx = {}
    for i in range(len(s) - k + 1):
        idx.setdefault(s[i:i + k], []).append(i)
    return idx


def runs(a, b, idx, k):
    """a 里和 b 相同的最长连续片段：[(起, 长, b里的起)]，互不重叠"""
    out, i = [], 0
    while i <= len(a) - k:
        best = (0, -1)
        for j in idx.get(a[i:i + k], [])[:200]:
            n = k
            while i + n < len(a) and j + n < len(b) and a[i + n] == b[j + n]:
                n += 1
            if n > best[0]:
                best = (n, j)
        if best[0]:
            out.append((i, best[0], best[1]))
            i += best[0]
        else:
            i += 1
    return out


def quoted(p, s, e):
    """片段是不是整个在一对引号里（中文引号按层数，英文直引号按奇偶）"""
    before = p[:s + 1]
    depth = sum(before.count(c) for c in OPEN) - sum(before.count(c) for c in CLOSE)
    if depth > 0 and not any(c in p[s:e] for c in CLOSE):
        return True
    return before.count('"') % 2 == 1 and '"' not in p[s + 1:e]


def cited(p, e):
    """片段所在的句子，到句号后的引用标记为止，有没有引用"""
    start = max(p.rfind(c, 0, max(e - 1, 0)) for c in "。！？")
    m = re.search(r"[。！？]", p[max(e - 1, 0):])
    end = max(e - 1, 0) + m.end() if m else len(p)
    tail = re.match(r"\s*[\[［][\d\s,，、–~-]+[\]］]", p[end:])
    return bool(CITE.search(p[start + 1:end])) or bool(tail)


def compare(new, olds, k=MIN_RUN):
    body, _ = split_refs(new)
    ps = paragraphs(body)
    src = []
    for name, t in olds:
        n, _ = norm(split_refs(t)[0])
        src.append((name, n, index_of(n, k)))
    rows, total, dup = [], 0, 0
    for pi, p in enumerate(ps, 1):
        s, pos = norm(p)
        total += len(s)
        mark = bytearray(len(s))
        for name, b, idx in src:
            for i, n, _ in runs(s, b, idx, k):
                if all(mark[i:i + n]):
                    continue
                for x in range(i, i + n):
                    mark[x] = 1
                st, en = pos[i], pos[i + n - 1] + 1
                rows.append({"p": pi, "len": n, "src": name, "text": p[st:en], "quote": quoted(p, st, en), "cite": cited(p, en)})
        dup += sum(mark)
    return rows, total, dup, len(ps)


def cite_numbers(text):
    out = set()
    for m in re.finditer(r"[\[［]\s*(\d+(?:\s*[-–~,，、]\s*\d+)*)\s*[\]］]", text):
        for part in re.split(r"[,，、]", m[1]):
            r = [int(x) for x in re.findall(r"\d+", part)]
            if len(r) == 2 and r[0] <= r[1] <= r[0] + 60:
                out.update(range(r[0], r[1] + 1))
            else:
                out.update(r)
    return {x for x in out if 0 < x < 1000}


def check_refs(text):
    body, refs = split_refs(text)
    have = {int(m[1]) for ln in refs for m in [re.match(r"\s*[\[［(（]?(\d{1,3})[\]］)）.、]", ln)] if m}
    used = cite_numbers(body)
    return have, used, bool(refs)


def what_to_do(r):
    if r["quote"] and r["cite"]:
        return "有引号有引用，核对原文和页码就行；引得太长的，想想能不能只引关键一句"
    if r["quote"]:
        return "有引号没引用，补出处"
    if r["cite"]:
        return "有引用没引号：照抄的加引号；不想照抄的，合上原文，用自己的话说清楚它的意思，再保留引用"
    return "没有引号也没有引用：是别人的，补引号和出处，或者读懂后重写并注出处；是自己发表过的，按期刊、学校的规定注明"


def report(f, rows, total, dup, n_par, refs):
    L = [f"# 重复段自查：{f.name}", "", f"- 正文 {n_par} 段、{total} 字（不算标点和参考文献）",
         f"- 和你给的这几份文件连续 {MIN_RUN} 字以上相同的共 {dup} 字", "- 这不是查重率：没有比对知网等数据库，学校的结果以学校的系统为准", ""]
    order = [("没引号没引用，先处理", lambda r: not r["quote"] and not r["cite"]),
             ("有引用没引号", lambda r: r["cite"] and not r["quote"]),
             ("有引号没引用", lambda r: r["quote"] and not r["cite"]),
             ("有引号有引用，核对即可", lambda r: r["quote"] and r["cite"])]
    for title, fn in order:
        xs = sorted((r for r in rows if fn(r)), key=lambda r: -r["len"])
        if not xs:
            continue
        L += [f"## {title}（{len(xs)} 处）", "", what_to_do(xs[0]), ""]
        for r in xs[:40]:
            t = r["text"] if len(r["text"]) <= 80 else r["text"][:50] + " …… " + r["text"][-25:]
            L.append(f"- 第 {r['p']} 段，{r['len']} 字，同「{r['src']}」：{t}")
        if len(xs) > 40:
            L.append(f"- （共 {len(xs)} 处，只列最长的 40 处）")
        L.append("")
    if not rows:
        L += ["没有找到连续相同的片段。没给的文件没比，换了词的改写也查不出来。", ""]
    have, used, has = refs
    L += ["## 引用和参考文献对不对得上", ""]
    if not has:
        L.append("- 没找到「参考文献」这一节，没核对")
    elif not have:
        L.append("- 参考文献没有编号（可能是作者—年份制，或 Word 自动编号读不到），没核对编号")
    else:
        miss, idle = sorted(used - have), sorted(have - used)
        L.append("- 正文引了、文献表里没有：" + ("、".join(f"[{x}]" for x in miss) if miss else "没有"))
        L.append("- 文献表里有、正文没引：" + ("、".join(f"[{x}]" for x in idle) if idle else "没有"))
    return "\n".join(L) + "\n"


def cmd_compare(a):
    f = hk.need_file(a.file, *KINDS)
    olds, seen = [], {f.resolve()}
    for x in a.old:
        p = Path(x).expanduser()
        fs = sorted(y for y in p.iterdir() if y.suffix.lower() in KINDS and not y.name.startswith(("~$", "."))) if p.is_dir() else [hk.need_file(x, *KINDS)]
        for y in fs:
            if y.resolve() not in seen:
                seen.add(y.resolve())
                olds.append((y.name, hk.read_text(y)))
    if not olds:
        raise hk.UserError("没有可以比的文件：给自己的旧稿或文献（docx、md、txt）。PDF 请先转成文字")
    empty = [n for n, t in olds if len(norm(t)[0]) < 50]
    text = hk.read_text(f)
    rows, total, dup, n = compare(text, olds)
    md = report(f, rows, total, dup, n, check_refs(text))
    md += "\n比过的文件：" + "、".join(x for x, _ in olds) + "\n"
    if empty:
        md += "⚠ 这几份几乎读不到文字，等于没比：" + "、".join(empty) + "\n"
    out = hk.new_path(Path(a.out).expanduser() if a.out else f.with_name(f.stem + "-重复段自查.md"))
    out.write_text(md, encoding="utf-8")
    print(md + f"\n报告：{out}")


def cmd_refs(a):
    f = hk.need_file(a.file, *KINDS)
    have, used, has = check_refs(hk.read_text(f))
    if not has or not have:
        print("没找到带编号的参考文献，没核对。")
        return 0
    print("正文引了、文献表里没有：" + ("、".join(map(str, sorted(used - have))) or "没有"))
    print("文献表里有、正文没引：" + ("、".join(map(str, sorted(have - used))) or "没有"))


def main(argv=None):
    p = argparse.ArgumentParser(prog="reduce.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    c = s.add_parser("compare", help="新稿和旧稿、文献比对"); c.add_argument("file"); c.add_argument("old", nargs="+"); c.add_argument("--out")
    c = s.add_parser("refs", help="正文引用和参考文献编号对不对得上"); c.add_argument("file")
    return hk.run(p, {"compare": cmd_compare, "refs": cmd_refs}, argv)


if __name__ == "__main__":
    sys.exit(main())
