"""读书笔记·思维导图：把 Kindle 标注（My Clippings.txt）、微信读书导出的笔记、自己写的 Markdown 整理成按章节分好的读书笔记，出思维导图 PNG、XMind、OPML，把划线挑出来做成金句卡片；也能出空白的读书笔记模板。本机运行，不联网。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path
from xml.sax.saxutils import escape, quoteattr

import hk_route as hk

TEMPLATE = """# 《{book}》
作者：{author}
读完日期：

## 为什么读这本书
-

## 一句话总结
-

## 主要观点
- 观点一
  - 书里的例子或理由
- 观点二
  - 书里的例子或理由
- 观点三

## 金句
> 把打动你的原句抄在这里，一句一行，前面加 >

## 我的想法
- 同意什么、不同意什么，和自己的经历有什么关系

## 我要做的改变
- 读完打算具体做的一件事，什么时候开始
"""


# 模板里的提示文字，没改的不画进思维导图
PLACEHOLDER = {"观点一", "观点二", "观点三", "书里的例子或理由", "同意什么、不同意什么，和自己的经历有什么关系",
               "读完打算具体做的一件事，什么时候开始"}


# ---------- 导入 ----------

def norm(s):
    s = s.replace("﻿", "").replace("　", " ").strip()
    return re.sub(r"[ \t]+", " ", s)


def is_kindle(t):
    return "==========" in t and re.search(r"^- (?:您在|Your |La |Ihre |あなた)", t, re.M) is not None


def is_weread(t):
    return re.search(r"^◆", t, re.M) is not None or re.search(r"^>>", t, re.M) is not None


def parse_kindle(t):
    books = {}
    for chunk in t.split("=========="):
        lines = [x for x in (l.rstrip() for l in chunk.strip().splitlines())]
        if len(lines) < 2:
            continue
        head, meta = norm(lines[0]), lines[1]
        body = norm(" ".join(x.strip() for x in lines[2:] if x.strip()))
        if re.search(r"书签|Bookmark|Lesezeichen|ブックマーク", meta) or not body:
            continue
        m = re.match(r"^(.*?)\s*[(（]([^()（）]*)[)）]\s*$", head)
        title, author = (m[1].strip(), m[2].strip()) if m else (head, "")
        loc = re.search(r"(?:位置|location|Position|位置No\.)\s*#?\s*(\d+)(?:\s*-\s*(\d+))?", meta, re.I)
        page = re.search(r"(?:第\s*(\d+)\s*页|page\s*(\d+))", meta, re.I)
        a_ = int(loc[1]) if loc else (int(page[1] or page[2]) if page else 0)
        b_ = int(loc[2]) if loc and loc[2] else a_
        kind = "t" if re.search(r"笔记|Note|Notiz|メモ", meta) else "q"
        bk = books.setdefault(title, {"title": title, "author": author, "items": []})
        bk["items"].append({"k": kind, "text": body, "a": a_, "b": b_})
    out = []
    for bk in books.values():
        qs = [x for x in bk["items"] if x["k"] == "q"]
        keep = []
        for x in qs:
            dup = [y for y in keep if (x["text"] in y["text"] or y["text"] in x["text"]) and abs(x["a"] - y["a"]) <= 3]
            if dup:
                y = dup[0]
                if len(x["text"]) > len(y["text"]):
                    keep[keep.index(y)] = x
                continue
            keep.append(x)
        keep.sort(key=lambda x: x["a"])
        for n in (x for x in bk["items"] if x["k"] == "t"):
            host = [q for q in keep if q["a"] <= n["a"]]
            (host[-1] if host else keep[0] if keep else {"notes": []}).setdefault("notes", []).append(n["text"])
        bk["sections"] = [{"h": "", "items": keep}]
        bk["n_q"], bk["n_t"] = len(keep), sum(1 for x in bk["items"] if x["k"] == "t")
        out.append(bk)
    return out


def parse_weread(t):
    lines = [l.rstrip() for l in t.replace("﻿", "").splitlines()]
    title, author, secs = "", "", []
    i = 0
    head = [l.strip() for l in lines if l.strip()][:3]
    if head:
        m = re.match(r"^《(.+)》$", head[0])
        title = m[1] if m else head[0]
        if len(head) > 1 and not re.match(r"^(?:◆|>>|\d+\s*个笔记)", head[1]):
            author = head[1]
    cur = None

    def sec(h):
        nonlocal cur
        cur = {"h": h, "items": []}
        secs.append(cur)
        return cur
    while i < len(lines):
        s = lines[i].strip()
        i += 1
        if not s or re.fullmatch(r"\d+\s*个笔记", s) or s in (f"《{title}》", title, author):
            continue
        if s.startswith("◆"):
            h = s.lstrip("◆ ").strip()
            if re.search(r"发表想法$", h):
                thought, quote = [], ""
                while i < len(lines) and not lines[i].strip().startswith(("◆", ">>")):
                    x = lines[i].strip()
                    i += 1
                    if not x:
                        continue
                    if x.startswith("原文："):
                        quote = x[3:].strip()
                    else:
                        thought.append(x)
                (cur or sec("")).setdefault("items", []).append({"k": "q", "text": quote or "", "notes": [" ".join(thought)] if thought else []})
                continue
            if re.fullmatch(r"(?:点评|书评|我的书评)", h):
                sec("我的点评")
                continue
            sec(h)
            continue
        if s.startswith(">>"):
            (cur or sec("")).setdefault("items", []).append({"k": "q", "text": s[2:].strip()})
            continue
        if cur is not None:
            if cur["items"] and cur["h"] != "我的点评":
                cur["items"][-1]["text"] += s
            else:
                cur["items"].append({"k": "t", "text": s})
    secs = [x for x in secs if x["items"]]
    for x in secs:
        for it in x["items"]:
            if it["k"] == "q" and not it["text"] and it.get("notes"):
                it["k"], it["text"], it["notes"] = "t", it["notes"][0], []
    return [{"title": title or "这本书", "author": author, "sections": secs,
             "n_q": sum(1 for x in secs for y in x["items"] if y["k"] == "q"),
             "n_t": sum(len(y.get("notes", [])) + (y["k"] == "t") for x in secs for y in x["items"])}]


def to_md(bk, group=0):
    L = [f"# 《{bk['title']}》"]
    if bk.get("author"):
        L.append(f"作者：{bk['author']}")
    L.append("")
    secs = bk["sections"]
    if len(secs) == 1 and not secs[0]["h"]:
        items = secs[0]["items"]
        if group and len(items) > group:
            secs = [{"h": f"划线 {k + 1}～{min(k + group, len(items))}", "items": items[k:k + group]} for k in range(0, len(items), group)]
        else:
            secs = [{"h": "划线", "items": items}]
    for s in secs:
        L.append(f"## {s['h'] or '划线'}")
        for it in s["items"]:
            if it["k"] == "q":
                L.append(f"> {it['text']}")
                for n in it.get("notes", []):
                    L.append(f"- 想法：{n}")
            else:
                L.append(f"- {it['text']}")
        L.append("")
    L += ["## 我的总结", "- 一句话总结：", "- 我要做的改变：", ""]
    return "\n".join(L)


def safe(s):
    return re.sub(r"[\\/:*?\"<>|\s《》]+", "", s)[:24] or "读书笔记"


# ---------- Markdown → 树 ----------

def md_tree(text, cut, max_items, skip_empty=True):
    import chart_tree as T
    title, root, stack = None, None, []
    nodes = cutn = 0

    def mk(t, parent, depth):
        nonlocal nodes, cutn
        t = t.replace("|", "／").replace("｜", "／").strip()
        if cut and len(t) > cut:
            cutn += 1
            t = t[:cut].rstrip("，。、；：,.;: ") + "…"
        n = T.Node(t)
        n.depth = depth
        parent.kids.append(n)
        nodes += 1
        return n
    for raw in text.splitlines():
        if not raw.strip():
            continue
        s = raw.replace("\t", "    ")
        ind = len(s) - len(s.lstrip(" "))
        s = s.strip()
        m = re.match(r"^(#{1,6})\s+(.*)$", s)
        if m:
            h, t = len(m[1]), m[2].strip()
            if root is None:
                root = T.Node(t.replace("|", "／"))
                root.depth = 0
                stack = [(0, "h", root)]
                continue
            while len(stack) > 1 and (stack[-1][1] == "b" or stack[-1][0] >= h):
                stack.pop()
            n = mk(t, stack[-1][2], stack[-1][2].depth + 1)
            n.is_h = True
            stack.append((h, "h", n))
            continue
        if root is None:
            root = T.Node("读书笔记")
            root.depth = 0
            stack = [(0, "h", root)]
        if re.match(r"^(?:作者|读完日期|日期|译者|出版社)\s*[:：]", s):
            continue
        q = re.match(r"^>\s*(.*)$", s)
        if q:
            t = q[1].strip()
            if not t or t.startswith("把打动你的原句"):
                continue
            while stack[-1][1] in ("b", "q"):
                stack.pop()
            n = mk("「" + t + "」", stack[-1][2], stack[-1][2].depth + 1)
            stack.append((10 ** 6, "q", n))
            continue
        t = re.sub(r"^(?:[-*+•·]|\d{1,3}[.、)）])\s*", "", s)
        if skip_empty and (not t or t in PLACEHOLDER or re.fullmatch(r"(?:一句话总结|我要做的改变|想法)\s*[:：]?", t)):
            continue
        while stack[-1][1] == "b" and stack[-1][0] >= ind:
            stack.pop()
        if stack[-1][1] == "q" and not t.startswith("想法"):
            stack.pop()
        parent = stack[-1][2]
        n = mk(t, parent, parent.depth + 1)
        stack.append((ind, "b", n))
    if root is None:
        raise hk.UserError("笔记是空的")
    dropped = 0

    def prune(n):
        nonlocal dropped
        if max_items and len(n.kids) > max_items and n.depth >= 1:
            dropped += len(n.kids) - max_items
            n.kids = n.kids[:max_items] + [T.Node(f"……还有 {len(n.kids) - max_items} 条")]
            n.kids[-1].depth = n.depth + 1
        for k in n.kids:
            prune(k)
    prune(root)

    def empty(n):
        for k in n.kids:
            empty(k)
        n.kids = [k for k in n.kids if k.kids or not getattr(k, "is_h", False)]
        return n
    empty(root)
    for n in root.walk():
        for k in n.kids:
            k.depth = n.depth + 1
    return root, cutn, dropped


def opml(root, path):
    def o(n, ind):
        inner = "".join(o(k, ind + 1) for k in n.kids)
        pad = "  " * ind
        if n.kids:
            return f"{pad}<outline text={quoteattr(n.title)}>\n{inner}{pad}</outline>\n"
        return f"{pad}<outline text={quoteattr(n.title)}/>\n"
    x = ('<?xml version="1.0" encoding="UTF-8"?>\n<opml version="2.0">\n<head><title>' + escape(root.title) +
         "</title></head>\n<body>\n" + o(root, 1) + "</body>\n</opml>\n")
    Path(path).write_text(x, encoding="utf-8")


# ---------- 金句 ----------

def quotes(text):
    out = []
    for raw in text.splitlines():
        m = re.match(r"^\s*>\s*(.+)$", raw)
        if m:
            t = m[1].strip()
            if t and not t.startswith("把打动你的原句"):
                out.append(t)
    return out


def book_of(text):
    m = re.search(r"^#\s+《?(.+?)》?\s*$", text, re.M)
    a = re.search(r"^作者\s*[:：]\s*(.+)$", text, re.M)
    return (m[1].strip() if m else ""), (a[1].strip() if a else "")


# ---------- 命令 ----------

def read_src(a):
    if getattr(a, "text", None):
        return a.text.replace("\\n", "\n"), None
    if not a.file:
        raise hk.UserError("给一个笔记文件（Kindle 的 My Clippings.txt、微信读书导出的 txt、Markdown、Word），或者用 --text 粘贴")
    f = hk.need_file(a.file, ".txt", ".md", ".markdown", ".docx")
    if f.suffix.lower() == ".docx":
        import ig
        return ig.read_docx(f), f
    return hk.read_text(f), f


def pick_book(books, key, src):
    if key:
        hit = [b for b in books if key in b["title"] or key in b.get("author", "")]
        if not hit:
            raise hk.UserError(f"没有书名含「{key}」的书。跑 books {src} 看有哪些")
        return hit[0]
    if len(books) > 1:
        lst = "\n".join(f"  {b['title']}（{b['n_q']} 条划线）" for b in books[:30])
        raise hk.UserError(f"这个文件里有 {len(books)} 本书，用 --book 书名里的几个字 选一本，或者 import --all 每本出一份：\n{lst}")
    return books[0]


def to_notes(text, key=None, group=10, src="文件"):
    """原始文字 → (Markdown, 书名, 来源说明)；已经是 Markdown 的原样返回"""
    if is_kindle(text):
        bk = pick_book(parse_kindle(text), key, src)
        return to_md(bk, group), bk["title"], f"Kindle 标注：{bk['n_q']} 条划线、{bk['n_t']} 条笔记"
    if is_weread(text):
        bk = parse_weread(text)[0]
        return to_md(bk, 0), bk["title"], f"微信读书笔记：{len(bk['sections'])} 个章节、{bk['n_q']} 条划线、{bk['n_t']} 条想法"
    b, _ = book_of(text)
    return text, b or "读书笔记", "Markdown 笔记"


def cmd_template(a):
    book = (a.book or "书名").strip("《》")
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"读书笔记_{safe(book)}.md")
    out.write_text(TEMPLATE.format(book=book, author=a.author or ""), encoding="utf-8")
    print(f"读书笔记模板：{out}\n边读边填；写好后 mindmap {out.name} 出思维导图，cards {out.name} 把金句做成卡片")
    return 0


def cmd_books(a):
    text, f = read_src(a)
    if not is_kindle(text):
        raise hk.UserError("这不是 Kindle 的 My Clippings.txt（Kindle 连电脑后在 documents 文件夹里）")
    books = sorted(parse_kindle(text), key=lambda b: -b["n_q"])
    print(f"{len(books)} 本书：")
    for b in books:
        print(f"  {b['title']}" + (f"（{b['author']}）" if b["author"] else "") + f"：{b['n_q']} 条划线、{b['n_t']} 条笔记")
    print("\n导出一本：import My Clippings.txt --book 书名里的几个字")
    return 0


def cmd_import(a):
    text, f = read_src(a)
    src = f.name if f else "文件"
    base = Path(a.out).expanduser() if a.out else ((f.parent if f else Path.cwd()))
    if a.all and is_kindle(text):
        books = parse_kindle(text)
        base.mkdir(parents=True, exist_ok=True)
        for bk in books:
            out = hk.new_path(base / f"读书笔记_{safe(bk['title'])}.md")
            out.write_text(to_md(bk, a.group), encoding="utf-8")
            print(f"  {out.name}：{bk['n_q']} 条划线")
        print(f"{len(books)} 本书的笔记在：{base}")
        return 0
    if not (is_kindle(text) or is_weread(text)):
        raise hk.UserError("没认出格式：支持 Kindle 的 My Clippings.txt 和微信读书「导出笔记 → 复制」粘贴成的 txt；"
                           "自己写的 Markdown 不用导入，直接 mindmap / cards")
    md, book, info = to_notes(text, a.book, a.group, src)
    out = hk.new_path(base / f"读书笔记_{safe(book)}.md" if not a.out or base.suffix != ".md" else base)
    out.write_text(md, encoding="utf-8")
    print(f"《{book}》 {info}")
    print(f"读书笔记：{out}")
    print("可以在里面补上「我的总结」；接着 mindmap 出思维导图、cards 做金句卡片")
    return 0


def cmd_mindmap(a):
    import chart_tree as T
    import draw_util as U
    U.CUSTOM["font"] = a.font
    text, f = read_src(a)
    md, book, info = to_notes(text, a.book, a.group, f.name if f else "文件")
    root, n, dropped = md_tree(md, a.cut, a.max)
    if a.title:
        root.title = a.title
    if not root.kids:
        raise hk.UserError("笔记里没有章节和要点（模板还没填？）：用 ## 写章节，下面用 - 写要点、> 写划线")
    W, H = T.mind_layout(root, a.right)
    stem = f"{safe(book)}_思维导图"
    png = hk.new_path(Path(a.out).expanduser().with_suffix(".png") if a.out else (f.parent if f else Path.cwd()) / f"{stem}.png")
    T.mind_png(root, W, H, png)
    xm = hk.new_path(png.with_suffix(".xmind"))
    T.xmind(root, xm, a.right)
    om = hk.new_path(png.with_suffix(".opml"))
    opml(root, om)
    total = sum(1 for _ in root.walk()) - 1
    print(f"{info}")
    print(f"思维导图：{png}（{W}×{H} 像素，{len(root.kids)} 个分支、{total} 个节点）")
    print(f"XMind：{xm}（XMind 打开接着改）\nOPML：{om}（幕布、MindNode、飞书思维笔记等能导入）")
    if dropped:
        print(f"每个分支最多放 {a.max} 条，还有 {dropped} 条没放进图里（--max 0 全放；条数多时图会很长）")
    if n:
        print(f"有 {n} 条超过 {a.cut} 个字，截断了（--cut 0 不截断，--cut 60 放宽）")
    if H > 9000:
        print("⚠ 图很长：减小 --max，或者只留最重要的划线")
    return 0


def cmd_quotes(a):
    text, f = read_src(a)
    md, book, _ = to_notes(text, a.book, 0, f.name if f else "文件")
    qs = quotes(md)
    if not qs:
        raise hk.UserError("没找到划线（> 开头的行）")
    print(f"《{book}》共 {len(qs)} 条划线：")
    for i, q in enumerate(qs, 1):
        mark = "" if 8 <= len(q) <= 140 else ("（太短）" if len(q) < 8 else "（太长，卡片上字会很小）")
        print(f"{i:>3}. {q[:80]}{'…' if len(q) > 80 else ''}{mark}")
    print("\n挑几条做卡片：cards 文件 --pick 1,3,5-7")
    return 0


def parse_pick(s, n):
    out = []
    for part in re.split(r"[,，、\s]+", s.strip()):
        if not part:
            continue
        m = re.fullmatch(r"(\d+)\s*[-~～]\s*(\d+)", part)
        rng = range(int(m[1]), int(m[2]) + 1) if m else [int(part)] if part.isdigit() else None
        if rng is None:
            raise hk.UserError(f"--pick 写成 1,3,5-7，「{part}」看不懂")
        for i in rng:
            if not 1 <= i <= n:
                raise hk.UserError(f"只有 {n} 条划线，没有第 {i} 条")
            if i not in out:
                out.append(i)
    return out


def quote_card(ig, c, W, H, q, src, no, total):
    """一句一张：大字、左上角引号、下面写出处"""
    u, st = c.u, c.st
    img, d = ig.canvas(c, W, H, deco=True)
    x0 = 120 * u
    if st["panel"]:
        d.rounded_rectangle([56 * u, 140 * u, W - 56 * u, H - 140 * u], radius=48 * u, fill=st["panel"])
        x0 = 150 * u
    cw = W - 2 * x0
    room = H * 0.52
    size = 92 * u
    while True:
        ls = ig.wrap(c, [(q, "b")], size, cw)
        if len(ls) * size * 1.62 <= room or size <= 46 * u:
            break
        size *= 0.94
    lh = size * 1.62
    text_h = len(ls) * lh
    src_h = 120 * u if src else 0
    y = max(300 * u, (H - text_h - src_h) / 2 + 10 * u)
    qf = ig.font(c.bold, 230 * u)
    d.text((x0 - 10 * u, y - 40 * u), "\u201c", font=qf, fill=st["accent"], anchor="ls")
    f = c.f("b", size)
    for line, _, _ in ls:
        d.text((x0, y + size * 1.1), "".join(t for t, _, _ in line), font=f, fill=st["text"], anchor="ls")
        y += lh
    if src:
        y += 50 * u
        d.rounded_rectangle([x0, y, x0 + 90 * u, y + 10 * u], radius=5 * u, fill=st["accent"])
        y += 44 * u
        sf = ig.font(c.reg, 40 * u)
        d.text((x0, y + 40 * u), ig.short(src, 30), font=sf, fill=st["sub"], anchor="ls")
    if total > 1:
        f2 = ig.font(c.reg, 30 * u)
        d.text((W - x0, H - (190 if st["panel"] else 90) * u), f"{no} / {total}", font=f2, fill=st["sub"], anchor="rs")
    return img


def cmd_cards(a):
    import ig
    text, f = read_src(a)
    md, book, _ = to_notes(text, a.book, 0, f.name if f else "文件")
    _, author = book_of(md)
    qs = quotes(md)
    if not qs:
        raise hk.UserError("没找到划线（> 开头的行）。在笔记里用 > 开头抄下原句，或者用 --text 直接贴")
    if a.pick:
        idx = parse_pick(a.pick, len(qs))
    else:
        idx = [i for i, q in enumerate(qs, 1) if 8 <= len(q) <= 140][:a.max]
        if not idx:
            idx = list(range(1, min(len(qs), a.max) + 1))
    chosen = [qs[i - 1] for i in idx]
    tag = f"《{book}》" if book and book != "读书笔记" else ""
    src = (f"—— {tag}" + (f" {author}" if author else "")) if tag else (f"—— {author}" if author else "")
    sname, st = ig.get_style(a.style)
    zname, (W, H) = ig.get_size(a.size)
    c = ig.Ctx(W, st, 1.0, a.font_file, H=H)
    cover = not a.no_cover and len(chosen) > 1
    total = len(chosen) + cover
    imgs = []
    if cover:
        title = a.title or (f"{tag}里的 {len(chosen)} 句话" if tag else f"{len(chosen)} 句话")
        imgs.append(ig.draw_cover(c, W, H, title, None, "读书笔记", author, [], total))
    for k, q in enumerate(chosen, 1 + cover):
        imgs.append(quote_card(ig, c, W, H, q, src, k, total))
    out = ig.out_dir(a.out or ((f.parent if f else Path.cwd()) / f"{safe(book)}_金句卡片"))
    for k, im in enumerate(imgs, 1):
        ig.save_img(im, out / f"{k:02d}.png")
    ig.overview(imgs).save(out / "总览.png", optimize=True)
    print(f"✔ {len(imgs)} 张金句卡片（{zname if zname in ig.S.SIZES else '自定义'} {W}×{H}，{sname}风格）→ {out}")
    print("  总览.png：所有卡片的缩略图，先看这张")
    long_ = [i for i, q in zip(idx, chosen) if len(q) > 140]
    if long_:
        print(f"⚠ 第 {'、'.join(map(str, long_))} 条很长，卡片上字会比较小，可以只留最关键的一句")
    print(f"用了第 {'、'.join(map(str, idx))} 条划线（共 {len(qs)} 条）；换别的：quotes 看编号，再 --pick 1,3,5")
    print(f"风格：{'、'.join(ig.S.STYLES)}，--style 换；尺寸 --size 小红书 / 方形 / 公众号 / 竖屏")
    return 0


def doctor():
    import PIL
    print(f"Python {sys.version.split()[0]}，Pillow {PIL.__version__}")
    import draw_util as U
    try:
        p, _ = U.font_path("sans")
        print(f"中文字体：{p}")
    except hk.UserError as e:
        print(f"✘ {e}")
        return 1
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="rn.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("template", help="出空白的读书笔记模板（Markdown）")
    c.add_argument("--book")
    c.add_argument("--author")
    c.add_argument("--out")
    c = s.add_parser("books", help="列出 Kindle 标注文件里有哪些书")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")

    def src(c, book=True):
        c.add_argument("file", nargs="?")
        c.add_argument("--text")
        if book:
            c.add_argument("--book", help="Kindle 文件里有好几本书时，写书名里的几个字")
    c = s.add_parser("import", help="Kindle 标注、微信读书笔记 → 按章节整理的 Markdown 读书笔记")
    src(c)
    c.add_argument("--all", action="store_true", help="Kindle 文件里每本书各出一份")
    c.add_argument("--group", type=int, default=10, help="Kindle 没有章节，每几条划线分一组，默认 10，0 不分")
    c.add_argument("--out")
    c = s.add_parser("mindmap", help="读书笔记 → 思维导图 PNG + XMind + OPML")
    src(c)
    c.add_argument("--cut", type=int, default=36, help="每条最多几个字，默认 36，0 不截断")
    c.add_argument("--max", type=int, default=8, help="每个分支最多几条，默认 8，0 不限")
    c.add_argument("--group", type=int, default=10)
    c.add_argument("--right", action="store_true", help="分支都放右边")
    c.add_argument("--title", help="中心主题，默认书名")
    c.add_argument("--font", help="字体文件")
    c.add_argument("--out")
    c = s.add_parser("quotes", help="列出笔记里的划线和编号")
    src(c)
    c = s.add_parser("cards", help="把划线做成金句卡片图")
    src(c)
    c.add_argument("--pick", help="挑哪几条，比如 1,3,5-7；不写就挑前几条长短合适的")
    c.add_argument("--max", type=int, default=9, help="不写 --pick 时最多几张，默认 9")
    c.add_argument("--style", default="奶油")
    c.add_argument("--size", default="小红书")
    c.add_argument("--title", help="封面标题")
    c.add_argument("--no-cover", action="store_true")
    c.add_argument("--font-file")
    c.add_argument("--out")
    return hk.run(p, {"template": cmd_template, "books": cmd_books, "import": cmd_import, "mindmap": cmd_mindmap,
                      "quotes": cmd_quotes, "cards": cmd_cards}, argv)


if __name__ == "__main__":
    sys.exit(main())
