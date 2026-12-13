"""作业查重·文档互比：本机把一批文件两两比，算重合比例，标出相同的段落，出网页报告。不联网、不调用模型，不改文件。"""
from __future__ import annotations

import argparse
import csv
import html
import sys
from pathlib import Path

import hk_route as hk

TEXT = (".docx", ".pdf", ".txt", ".md")
CODE = (".py", ".java", ".c", ".cpp", ".h", ".js", ".ts", ".m", ".r", ".sql")
KINDS = TEXT + CODE
OTHER = (".doc", ".wps", ".pages", ".ppt", ".pptx", ".xls", ".xlsx", ".caj", ".rtf")
K_CN, K_EN = 13, 40   # 连续这么多个字（中文）/ 字母（英文、代码）一样才算相同，不算标点空格
SAME = 0.8  # 重合这么多算几乎一样
LEVELS = ((0.5, "高", "#e5484d"), (0.2, "中", "#f59e0b"), (0.05, "低", "#9ca3af"))


def norm(text):
    """只留字母、数字、汉字，同时记住每个字在原文里的位置"""
    chars, pos = [], []
    for i, c in enumerate(text):
        if c.isalnum():
            chars.append(c.lower())
            pos.append(i)
    return "".join(chars), pos


def read_any(f):
    if f.suffix.lower() == ".pdf":
        try:
            from pypdf import PdfReader
            return "\n".join((pg.extract_text() or "") for pg in PdfReader(str(f)).pages)
        except Exception:
            return ""
    try:
        return hk.read_text(f)
    except Exception:
        return ""


def collect(paths, skip=()):
    files, other, seen = [], [], {Path(x).expanduser().resolve() for x in skip}
    for x in paths:
        p = Path(x).expanduser()
        if p.is_dir():
            ys = sorted(y for y in p.rglob("*") if y.is_file() and not y.name.startswith(("~$", ".")))
        elif p.is_file():
            ys = [p]
        else:
            raise hk.UserError(f"找不到：{x}")
        for y in ys:
            s = y.suffix.lower()
            if y.resolve() in seen:
                continue
            seen.add(y.resolve())
            if s in KINDS:
                files.append(y)
            elif s in OTHER:
                other.append(y)
    return files, other


def label(files):
    """报告里显示的名字：重名的带上上一级文件夹"""
    names = [f.stem for f in files]
    return [f"{f.parent.name}/{f.stem}" if names.count(f.stem) > 1 else f.stem for f in files]


class Doc:
    def __init__(self, f, name):
        self.f, self.name = f, name
        self.raw = read_any(f)
        self.s, self.pos = norm(self.raw)
        self.ascii = sum(c.isascii() for c in self.s)


def load(files):
    docs, bad = [], []
    for f, n in zip(files, label(files)):
        d = Doc(f, n)
        (docs if len(d.s) >= 50 else bad).append(d)
    return docs, bad


def pick_k(docs, k):
    if k:
        return k
    total = sum(len(d.s) for d in docs) or 1
    return K_EN if sum(d.ascii for d in docs) / total > 0.7 else K_CN


def grams(s, k):
    return {s[i:i + k] for i in range(len(s) - k + 1)}


def cover(docs, k, ignore):
    """cov[a][b] = a 里哪些字在 b 里也有（连续 k 字以上相同）"""
    owner = {}
    for di, d in enumerate(docs):
        for g in grams(d.s, k):
            if g not in ignore:
                owner.setdefault(g, []).append(di)
    cov = [dict() for _ in docs]
    for di, d in enumerate(docs):
        s, mine = d.s, cov[di]
        skip = bytearray(len(s))
        for i in range(len(s) - k + 1):
            g = s[i:i + k]
            if g in ignore:
                skip[i:i + k] = b"\x01" * k
                continue
            who = owner.get(g)
            if not who or len(who) == 1:
                continue
            for b in who:
                if b == di:
                    continue
                m = mine.get(b)
                if m is None:
                    m = mine[b] = bytearray(len(s))
                m[i:i + k] = b"\x01" * k
        d.base = max(len(s) - sum(skip), 1)
        if any(skip):
            keep = int.from_bytes(bytes(1 - v for v in skip), "big")
            for b, m in mine.items():
                mine[b] = bytearray((int.from_bytes(m, "big") & keep).to_bytes(len(s), "big"))
    return cov


def common_grams(docs, k, share):
    """大部分文件都有的句子，多半是题目、模板、格式要求"""
    if share >= 1 or len(docs) < 6:
        return set()
    cnt = {}
    for d in docs:
        for g in grams(d.s, k):
            cnt[g] = cnt.get(g, 0) + 1
    need = max(3, int(len(docs) * share + 0.999))
    return {g for g, c in cnt.items() if c >= need}


def common_texts(docs, k, common):
    """很多份都有的句子：[(份数, 原文)]，长的在前"""
    seen, out = set(), []
    for d in docs:
        m = bytearray(len(d.s))
        for i in range(len(d.s) - k + 1):
            if d.s[i:i + k] in common:
                m[i:i + k] = b"\x01" * k
        for ln, t in segments(d, m, k):
            key = norm(t)[0]
            if key in seen:
                continue
            seen.add(key)
            out.append((sum(key in x.s for x in docs), ln, t))
    return sorted(out, key=lambda x: -x[1])


def segments(d, mark, k):
    """相同的连续片段：[(长, 原文)]，长的在前"""
    out, i, n = [], 0, len(mark)
    while i < n:
        if not mark[i]:
            i += 1
            continue
        j = i
        while j < n and mark[j]:
            j += 1
        if j - i >= k:
            out.append((j - i, d.raw[d.pos[i]:d.pos[j - 1] + 1]))
        i = j
    return sorted(out, key=lambda x: -x[0])


def level(r):
    for lim, name, color in LEVELS:
        if r >= lim:
            return name, color
    return "", "#e5e7eb"


def pct(r):
    return f"{r * 100:.0f}%" if r >= 0.01 or r == 0 else "<1%"


def short(t, n=120):
    t = " ".join(t.split())
    return t if len(t) <= n else t[:n - 30] + " …… " + t[-25:]


def esc(t):
    return html.escape(t, quote=True)


CSS = """body{font:15px/1.6 -apple-system,"PingFang SC","Microsoft YaHei",sans-serif;margin:24px auto;max-width:1100px;padding:0 16px;color:#1f2937}
h1{font-size:22px}h2{font-size:18px;margin-top:28px;border-bottom:1px solid #e5e7eb;padding-bottom:4px}
table{border-collapse:collapse;margin:8px 0}td,th{border:1px solid #e5e7eb;padding:4px 8px;text-align:left;vertical-align:top}
th{background:#f9fafb}.note{background:#fff7ed;border-left:4px solid #f59e0b;padding:8px 12px;margin:12px 0}
.tag{display:inline-block;padding:0 6px;border-radius:4px;color:#fff;font-size:13px}.mx td{text-align:center;min-width:34px;font-size:13px}
.mx th{font-size:12px;max-width:90px;overflow:hidden;white-space:nowrap}mark{background:#fde68a}
.seg{margin:6px 0;padding:6px 10px;background:#f9fafb;border-radius:6px}.dim{color:#6b7280;font-size:13px}
.two{display:grid;grid-template-columns:1fr 1fr;gap:16px}.two pre{white-space:pre-wrap;font:inherit;background:#fafafa;padding:10px;border:1px solid #e5e7eb;border-radius:6px}"""

WARN = ("这不是学校的查重结果：只比了这里给的这些文件，没有知网、维普、万方等数据库。"
        "只查得出连续相同的文字，换了词、改了语序、翻译过来的查不出。"
        "相同也不一定是抄：题目、共同的参考资料、公式、固定说法都会相同，下结论前要看原文、听本人说明。")


def page(title, body):
    return f'<!doctype html><html lang="zh"><meta charset="utf-8"><title>{esc(title)}</title><style>{CSS}</style><body>{body}</body></html>'


def analyse(docs, k, ignore):
    cov = cover(docs, k, ignore)
    pairs = []
    for a in range(len(docs)):
        for b in range(a + 1, len(docs)):
            ma, mb = cov[a].get(b), cov[b].get(a)
            sa = sum(ma) if ma else 0
            sb = sum(mb) if mb else 0
            if sa or sb:
                ra, rb = sa / docs[a].base, sb / docs[b].base
                pairs.append({"a": a, "b": b, "ra": ra, "rb": rb, "na": sa, "nb": sb, "r": max(ra, rb)})
    pairs.sort(key=lambda p: (-p["r"], -max(p["na"], p["nb"])))
    each = []
    for a, d in enumerate(docs):
        u = 0
        for m in cov[a].values():
            u |= int.from_bytes(m, "big")
        each.append(bin(u).count("1") / d.base)
    return cov, pairs, each


def groups(n, pairs, line):
    up = list(range(n))

    def top(x):
        while up[x] != x:
            up[x] = up[up[x]]
            x = up[x]
        return x
    for p in pairs:
        if p["r"] >= line:
            up[top(p["a"])] = top(p["b"])
    g = {}
    for i in range(n):
        g.setdefault(top(i), []).append(i)
    return sorted((v for v in g.values() if len(v) > 1), key=len, reverse=True)


def cross_html(title, docs, bad, other, pairs, each, cov, k, line, ctexts, tmpl):
    n = len(docs)
    B = [f"<h1>{esc(title)}</h1>", f'<div class="note">{esc(WARN)}</div>',
         f"<p>比了 {n} 份文件、{n * (n - 1) // 2} 对；连续 {k} 个{'字母' if k >= K_EN else '字'}以上相同才算（不算标点空格）。"
         f"「重合比例」= 这份文件里有多少字在另一份里也有。</p>"]
    if tmpl:
        B.append(f'<p class="dim">题目 / 模板文件里的句子没算：{"、".join(map(esc, tmpl))}</p>')
    if ctexts:
        B.append(f'<div class="note">下面这些句子在很多份里都有，<b>没算进重合比例</b>。多半是题目、格式要求；'
                 f'如果是正文内容，可能是好几个人用了同一个来源，要单独看。</div>')
        B += [f'<div class="seg"><span class="dim">{c} 份都有，{ln} 字　</span>{esc(short(t, 200))}</div>' for c, ln, t in ctexts[:15]]
    gs = groups(n, pairs, SAME)
    part = [p for p in pairs if line <= p["r"] and not any(p["a"] in g and p["b"] in g for g in gs)]
    B.append("<h2>先看这些</h2>")
    if gs:
        B.append(f"<p><b>几乎一样（重合 {pct(SAME)} 以上）：</b></p><ul>" + "".join("<li>" + "、".join(esc(docs[i].name) for i in g) + "</li>" for g in gs) + "</ul>")
    if part:
        B.append(f"<p><b>大段相同（重合 {pct(line)} 以上）：</b></p><ul>" + "".join(
            f"<li>{esc(docs[p['a']].name)} ↔ {esc(docs[p['b']].name)}（{pct(p['ra'])} / {pct(p['rb'])}）</li>" for p in part) + "</ul>")
    if not gs and not part:
        B.append(f"<p>没有重合 {pct(line)} 以上的。</p>")
    B.append("<h2>两两重合，从高到低</h2><table><tr><th>#</th><th>文件 A</th><th>文件 B</th><th>A 里重合</th><th>B 里重合</th><th>程度</th></tr>")
    shown = [p for p in pairs if p["r"] >= 0.05][:60] or pairs[:10]
    for i, p in enumerate(shown, 1):
        nm, color = level(p["r"])
        tag = f'<span class="tag" style="background:{color}">{nm}</span>' if nm else ""
        link = f'<a href="#p{i}">{i}</a>' if i <= 30 else str(i)
        B.append(f"<tr><td>{link}</td><td>{esc(docs[p['a']].name)}</td><td>{esc(docs[p['b']].name)}</td>"
                 f"<td>{pct(p['ra'])}（{p['na']} 字）</td><td>{pct(p['rb'])}（{p['nb']} 字）</td><td>{tag}</td></tr>")
    B.append("</table>")
    if not pairs:
        B.append("<p>任何两份之间都没有找到连续相同的文字。</p>")
    if 2 < n <= 40:
        R = {}
        for p in pairs:
            R[(p["a"], p["b"])] = R[(p["b"], p["a"])] = p["r"]
        B.append('<h2>相似度矩阵</h2><table class="mx"><tr><th></th>' + "".join(f'<th title="{esc(d.name)}">{j + 1}</th>' for j, d in enumerate(docs)) + "</tr>")
        for i, d in enumerate(docs):
            row = [f'<th title="{esc(d.name)}">{i + 1}. {esc(d.name[:8])}</th>']
            for j in range(n):
                if i == j:
                    row.append('<td style="background:#f3f4f6">—</td>')
                else:
                    r = R.get((i, j), 0)
                    row.append(f'<td style="background:{level(r)[1] if r >= 0.05 else "#fff"};{"color:#fff" if r >= 0.2 else ""}">{pct(r) if r else ""}</td>')
            B.append("<tr>" + "".join(row) + "</tr>")
        B.append("</table>")
    B.append("<h2>每份文件</h2><table><tr><th>文件</th><th>字数</th><th>和别的文件重合</th><th>最像的一份</th></tr>")
    for i in sorted(range(n), key=lambda i: -each[i]):
        best = max(((p["ra"] if p["a"] == i else p["rb"], p["b"] if p["a"] == i else p["a"]) for p in pairs if i in (p["a"], p["b"])), default=None)
        B.append(f"<tr><td>{esc(docs[i].name)}</td><td>{docs[i].base}</td><td>{pct(each[i])}</td>"
                 f"<td>{esc(docs[best[1]].name) + '（' + pct(best[0]) + '）' if best else ''}</td></tr>")
    B.append("</table>")
    B.append("<h2>相同的段落（前 30 对，每对最多 20 段，长的在前）</h2>")
    for i, p in enumerate(shown[:30], 1):
        a, b = p["a"], p["b"]
        segs = segments(docs[a], cov[a].get(b, b""), k)
        B.append(f'<h3 id="p{i}">{i}. {esc(docs[a].name)} ↔ {esc(docs[b].name)}　<span class="dim">{len(segs)} 段相同</span></h3>')
        for ln, t in segs[:20]:
            B.append(f'<div class="seg"><span class="dim">{ln} 字　</span>{esc(short(t, 300))}</div>')
    if bad or other:
        B.append("<h2>没比的文件</h2><ul>")
        B += [f"<li>{esc(d.f.name)}：读不到文字（扫描版 PDF、图片、加密文件），没比</li>" for d in bad]
        B += [f"<li>{esc(f.name)}：这种格式读不了，另存为 docx 或 PDF 再比</li>" for f in other]
        B.append("</ul>")
    return page(title, "\n".join(B))


def cmd_cross(a):
    tmpl_files = collect(a.template)[0] if a.template else []
    files, other = collect(a.paths, skip=a.template or ())
    out_dir = Path(a.out).expanduser() if a.out else None
    if out_dir:
        files = [f for f in files if out_dir.resolve() not in f.resolve().parents]
    files = [f for f in files if not f.stem.startswith(("互比报告", "两份比对"))]
    docs, bad = load(files)
    if len(docs) < 2:
        raise hk.UserError(f"能读出文字的文件只有 {len(docs)} 份，至少要两份（docx、pdf、txt、md 或代码文件）。"
                           + (f" 读不了的：{'、'.join(f.name for f in other[:5])}，另存为 docx 再比" if other else ""))
    if len(docs) > 300:
        raise hk.UserError(f"一次 {len(docs)} 份太多了，拆成 300 份以内一批")
    k = pick_k(docs, a.min)
    ignore = set()
    for f in tmpl_files:
        ignore |= grams(norm(read_any(f))[0], k)
    common = common_grams(docs, k, a.common)
    ctexts = common_texts(docs, k, common) if common else []
    ignore |= common
    print(f"读到 {len(docs)} 份，比 {len(docs) * (len(docs) - 1) // 2} 对……", flush=True)
    cov, pairs, each = analyse(docs, k, ignore)
    first = Path(a.paths[0]).expanduser()
    title = f"互比报告：{first.name if first.is_dir() else first.parent.name or first.name}"
    d = out_dir or hk.new_path((first if first.is_dir() else first.parent).parent / f"互比结果-{first.name if first.is_dir() else first.stem}")
    d.mkdir(parents=True, exist_ok=True)
    rep = hk.new_path(d / "互比报告.html")
    rep.write_text(cross_html(title, docs, bad, other, pairs, each, cov, k, a.line, ctexts, [f.name for f in tmpl_files]), encoding="utf-8")
    tab = hk.new_path(d / "两两重合.csv")
    with open(tab, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh)
        w.writerow(["文件A", "文件B", "A里重合比例", "B里重合比例", "A里相同字数", "B里相同字数", "程度"])
        for p in pairs:
            w.writerow([docs[p["a"]].name, docs[p["b"]].name, f"{p['ra'] * 100:.1f}%", f"{p['rb'] * 100:.1f}%", p["na"], p["nb"], level(p["r"])[0]])
    gs = groups(len(docs), pairs, SAME)
    print(f"\n连续 {k} 个{'字母' if k >= K_EN else '字'}以上相同才算。重合最高的几对：")
    for p in pairs[:10]:
        print(f"  {level(p['r'])[0] or '  '} {docs[p['a']].name} ↔ {docs[p['b']].name}：{pct(p['ra'])} / {pct(p['rb'])}")
    if not pairs:
        print("  任何两份之间都没有连续相同的文字")
    if gs:
        print(f"\n几乎一样的（重合 {pct(SAME)} 以上）：")
        for g in gs:
            print("  " + "、".join(docs[i].name for i in g))
    if tmpl_files:
        print(f"\n题目 / 模板里的句子没算：{'、'.join(f.name for f in tmpl_files)}")
    if ctexts:
        print(f"\n{len(ctexts)} 段句子在 {pct(a.common)} 以上的文件里都有，没算进重合比例（多半是题目、格式要求；"
              "是正文的话可能几个人用了同一个来源，报告里单独列出来了，想算进去就加 --common 1）：")
        for c, ln, t in ctexts[:5]:
            print(f"  {c} 份都有：{short(t, 60)}")
    elif len(docs) < 6 and not tmpl_files:
        print("\n文件少于 6 份，没有自动去掉题目、模板；题目被抄进每份里的，用 --template 题目.docx 去掉")
    for x in bad:
        print(f"⚠ {x.f.name}：读不到文字（扫描版 PDF、图片），没比")
    for x in other[:10]:
        print(f"⚠ {x.name}：这种格式读不了，另存为 docx 或 PDF")
    print("\n" + WARN)
    print(f"\n报告：{rep}\n表格：{tab}")


def marked(d, mark, k):
    """原文里相同的地方加 <mark>"""
    keep = bytearray(len(d.s))
    i, n = 0, len(mark)
    while i < n:
        if not mark[i]:
            i += 1
            continue
        j = i
        while j < n and mark[j]:
            j += 1
        if j - i >= k:
            keep[i:j] = b"\x01" * (j - i)
        i = j
    on = bytearray(len(d.raw))
    for i, v in enumerate(keep):
        if v:
            on[d.pos[i]] = 1
    # 相同片段中间的标点、空格也标上
    for i in range(1, len(d.pos)):
        if keep[i] and keep[i - 1]:
            on[d.pos[i - 1]:d.pos[i]] = b"\x01" * (d.pos[i] - d.pos[i - 1])
    out, cur = [], 0
    for i, c in enumerate(d.raw):
        if on[i] != cur:
            out.append("<mark>" if on[i] else "</mark>")
            cur = on[i]
        out.append(esc(c))
    if cur:
        out.append("</mark>")
    return "".join(out)


def cmd_pair(a):
    fa, fb = hk.need_file(a.a, *KINDS), hk.need_file(a.b, *KINDS)
    docs, bad = load([fa, fb])
    if bad:
        raise hk.UserError(f"{bad[0].f.name} 读不到文字（扫描版 PDF、图片），比不了")
    k = pick_k(docs, a.min)
    ignore = set()
    for f in (collect(a.template)[0] if a.template else []):
        ignore |= grams(norm(read_any(f))[0], k)
    cov, pairs, _ = analyse(docs, k, ignore)
    A, Bd = docs
    p = pairs[0] if pairs else {"ra": 0, "rb": 0, "na": 0, "nb": 0}
    segs = segments(A, cov[0].get(1, b""), k)
    body = [f"<h1>两份比对：{esc(A.name)} ↔ {esc(Bd.name)}</h1>", f'<div class="note">{esc(WARN)}</div>',
            f"<p>{esc(A.name)} 里有 <b>{pct(p['ra'])}</b>（{p['na']} 字）在另一份里也有；{esc(Bd.name)} 里是 <b>{pct(p['rb'])}</b>（{p['nb']} 字）。"
            f"共 {len(segs)} 段连续 {k} 个{'字母' if k >= K_EN else '字'}以上相同，黄色标出。</p>",
            f'<div class="two"><div><h3>{esc(A.name)}</h3><pre>{marked(A, cov[0].get(1, b""), k)}</pre></div>'
            f'<div><h3>{esc(Bd.name)}</h3><pre>{marked(Bd, cov[1].get(0, b""), k)}</pre></div></div>']
    out = hk.new_path(Path(a.out).expanduser() if a.out else fa.with_name(f"两份比对-{fa.stem}-{fb.stem}.html"))
    out.write_text(page("两份比对", "\n".join(body)), encoding="utf-8")
    print(f"{A.name}：{pct(p['ra'])}（{p['na']} 字）在 {Bd.name} 里也有")
    print(f"{Bd.name}：{pct(p['rb'])}（{p['nb']} 字）在 {A.name} 里也有")
    print(f"共 {len(segs)} 段相同，最长的几段：")
    for ln, t in segs[:5]:
        print(f"  {ln} 字：{short(t, 80)}")
    print("\n" + WARN + f"\n\n比对网页：{out}")


def main(argv=None):
    p = argparse.ArgumentParser(prog="check.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    c = s.add_parser("cross", help="一批文件两两比")
    c.add_argument("paths", nargs="+")
    c.add_argument("--template", nargs="+", help="题目、模板文件，里面的句子不算")
    c.add_argument("--min", type=int, default=0, help="连续多少字相同才算（默认中文 13、英文 40）")
    c.add_argument("--line", type=float, default=0.3, help="重合多少算大段相同、列在最前面（默认 0.3）")
    c.add_argument("--common", type=float, default=0.6, help="多少比例的文件都有的句子当题目不算（默认 0.6，写 1 就都算）")
    c.add_argument("--out")
    c = s.add_parser("pair", help="两份文件左右对照，相同的标黄")
    c.add_argument("a"); c.add_argument("b")
    c.add_argument("--template", nargs="+"); c.add_argument("--min", type=int, default=0); c.add_argument("--out")
    return hk.run(p, {"cross": cmd_cross, "pair": cmd_pair}, argv)


if __name__ == "__main__":
    sys.exit(main())
