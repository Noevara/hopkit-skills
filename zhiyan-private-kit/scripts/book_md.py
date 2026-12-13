"""书稿用的 Markdown 子集：解析成块，供核对和三种导出共用。

支持：# ## ### 标题、段落、**粗体**、*斜体*、`代码`、[文字](链接)、- / 1. 列表（一层）、> 引用、
表格（| 表头 | + |---|）、单独一行的图片 ![图注](路径)、``` 代码块、--- 分隔线、脚注 [^1] 和 [^1]: 内容。
其余写法按普通文字处理。
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field

BASIS = "写作依据"
PH = re.compile(r"【待填写[^】]*】")
CAPTION = re.compile(r"^(图|表)\s*(\d+)\s*[-–—.．]\s*(\d+)")
_CAPTION_VERB = re.compile(r"^\s*(把|将|列出|列了|展示|显示|给出|表明|说明|比较|对比|汇总|总结|呈现|描述|反映|所示|中|里|和|与|及|是|为|可见|也|还|则|的|[，,、。])")


def is_caption(s: str):
    """图注/表注返回 CAPTION 的匹配；「表 1-1 把……排了一下。」这类正文句子返回 None。"""
    s = s.strip()
    m = CAPTION.match(s)
    if not m or len(s) > 80 or re.search(r"[。；！？]", s) or _CAPTION_VERB.match(s[m.end():]):
        return None
    return m


@dataclass
class Run:
    text: str
    bold: bool = False
    italic: bool = False
    code: bool = False
    note: str = ""  # 脚注引用：脚注编号（显示用），text 为空
    href: str = ""


@dataclass
class Block:
    kind: str  # h p caption ul ol quote table img code hr
    level: int = 0
    runs: list[Run] = field(default_factory=list)
    items: list[list[Run]] = field(default_factory=list)  # 列表项 / 引用里的段落
    rows: list[list[list[Run]]] = field(default_factory=list)  # 表格：第一行是表头
    src: str = ""
    alt: str = ""
    caption: str = ""  # 图片下方显示的图注
    text: str = ""  # 代码块原文


@dataclass
class Chapter:
    blocks: list[Block]
    notes: list[tuple[str, list[Run]]]  # [(显示编号, 内容)]，按正文里第一次引用的顺序


def strip_comments(md: str) -> str:
    return re.sub(r"<!--.*?-->", "", md, flags=re.S)


def split_chapter(md: str) -> tuple[str, str, str]:
    """章节文件 → (一级标题, 正文, 写作依据)。"""
    md = strip_comments(md).replace("\r\n", "\n")
    m = re.search(rf"^##\s*{BASIS}\s*$", md, flags=re.M)
    basis = md[m.end():].strip() if m else ""
    body = md[:m.start()] if m else md
    title = ""
    lines = body.strip().splitlines()
    if lines and re.match(r"^#\s+\S", lines[0]):
        title = lines[0][2:].strip()
        body = "\n".join(lines[1:])
    return title, body.strip(), basis


# ---------------------------------------------------------------- 行内

_INLINE = re.compile(
    r"(?P<code>`+)(?P<ctext>.+?)(?P=code)"
    r"|\[\^(?P<note>[^\]\s]+)\]"
    r"|!\[(?P<ialt>[^\]]*)\]\((?P<isrc>[^)\s]+)[^)]*\)"
    r"|\[(?P<ltext>[^\]]+)\]\((?P<lhref>[^)\s]+)[^)]*\)"
    r"|\*\*(?P<b1>.+?)\*\*|__(?P<b2>.+?)__"
    r"|(?<![*\w])\*(?![\s*])(?P<i1>.+?)(?<![\s*])\*(?![*\w])"
    r"|(?<![_\w])_(?![\s_])(?P<i2>.+?)(?<![\s_])_(?![_\w])"
)


def inline(s: str, bold: bool = False, italic: bool = False, href: str = "") -> list[Run]:
    out: list[Run] = []
    pos = 0
    for m in _INLINE.finditer(s):
        if m.start() > pos:
            out.append(Run(s[pos:m.start()], bold, italic, href=href))
        if m.group("code"):
            out.append(Run(m.group("ctext").strip(), bold, italic, code=True, href=href))
        elif m.group("note"):
            out.append(Run("", note=m.group("note")))
        elif m.group("isrc") is not None:
            out.append(Run(m.group("ialt"), bold, italic, href=href))  # 行内图片只留文字
        elif m.group("ltext"):
            out += inline(m.group("ltext"), bold, italic, m.group("lhref"))
        elif m.group("b1") or m.group("b2"):
            out += inline(m.group("b1") or m.group("b2"), True, italic, href)
        else:
            out += inline(m.group("i1") or m.group("i2"), bold, True, href)
        pos = m.end()
    if pos < len(s):
        out.append(Run(s[pos:], bold, italic, href=href))
    merged: list[Run] = []
    for r in out:
        if merged and not r.note and not merged[-1].note and (r.bold, r.italic, r.code, r.href) == (
                merged[-1].bold, merged[-1].italic, merged[-1].code, merged[-1].href):
            merged[-1].text += r.text
        elif r.text or r.note:
            merged.append(r)
    return merged


def plain(runs: list[Run]) -> str:
    return "".join(r.text for r in runs)


# ---------------------------------------------------------------- 块

_HEAD = re.compile(r"^(#{1,6})\s+(.*?)\s*#*\s*$")
_UL = re.compile(r"^\s{0,3}[-*+]\s+(.*)$")
_OL = re.compile(r"^\s{0,3}\d+[.)、]\s*(.*)$")
_IMG = re.compile(r"^!\[([^\]]*)\]\(\s*<?([^)>]+?)>?(?:\s+\"[^\"]*\")?\s*\)$")
_NOTE_DEF = re.compile(r"^\[\^([^\]\s]+)\]:\s*(.*)$")
_TABLE_SEP = re.compile(r"^\s*\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?\s*$")
_HR = re.compile(r"^\s{0,3}([-*_])(\s*\1){2,}\s*$")


def _cells(line: str) -> list[str]:
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|") and not s.endswith("\\|"):
        s = s[:-1]
    return [c.strip().replace("\\|", "|") for c in re.split(r"(?<!\\)\|", s)]


def parse(md: str) -> Chapter:
    """解析正文（不含一级标题和写作依据）。"""
    lines = strip_comments(md).replace("\r\n", "\n").split("\n")
    blocks: list[Block] = []
    note_defs: dict[str, str] = {}
    para: list[str] = []
    i = 0

    def flush():
        if para:
            text = " ".join(x.strip() for x in para)
            text = re.sub(r"(?<=[^\x00-\x7f]) (?=[^\x00-\x7f])", "", text)  # 中文断行不留空格
            kind = "caption" if is_caption(text) else "p"
            blocks.append(Block(kind, runs=inline(text)))
            para.clear()

    while i < len(lines):
        ln = lines[i]
        s = ln.strip()
        if not s:
            flush()
            i += 1
            continue
        if s.startswith("```") or s.startswith("~~~"):
            flush()
            fence = s[:3]
            buf = []
            i += 1
            while i < len(lines) and not lines[i].strip().startswith(fence):
                buf.append(lines[i])
                i += 1
            blocks.append(Block("code", text="\n".join(buf)))
            i += 1
            continue
        m = _NOTE_DEF.match(s)
        if m:
            flush()
            buf = [m.group(2)]
            i += 1
            while i < len(lines) and lines[i].startswith(("    ", "\t")) and lines[i].strip():
                buf.append(lines[i].strip())
                i += 1
            note_defs[m.group(1)] = " ".join(buf)
            continue
        m = _HEAD.match(s)
        if m:
            flush()
            blocks.append(Block("h", level=len(m.group(1)), runs=inline(m.group(2))))
            i += 1
            continue
        if _HR.match(s) and not para:
            blocks.append(Block("hr"))
            i += 1
            continue
        m = _IMG.match(s)
        if m:
            flush()
            blocks.append(Block("img", src=m.group(2).strip(), alt=m.group(1).strip()))
            i += 1
            continue
        if "|" in s and i + 1 < len(lines) and _TABLE_SEP.match(lines[i + 1]) and not para:
            rows = [_cells(s)]
            i += 2
            while i < len(lines) and "|" in lines[i] and lines[i].strip():
                rows.append(_cells(lines[i]))
                i += 1
            width = len(rows[0])
            rows = [(r + [""] * width)[:width] for r in rows]
            blocks.append(Block("table", rows=[[inline(c) for c in r] for r in rows]))
            continue
        if s.startswith(">"):
            flush()
            quote, cur = [], []
            while i < len(lines) and lines[i].strip().startswith(">"):
                t = re.sub(r"^\s*>\s?", "", lines[i]).strip()
                if t:
                    cur.append(t)
                elif cur:
                    quote.append(" ".join(cur))
                    cur = []
                i += 1
            if cur:
                quote.append(" ".join(cur))
            blocks.append(Block("quote", items=[inline(q) for q in quote]))
            continue
        lm = _UL.match(ln) or _OL.match(ln)
        if lm and not para:
            kind = "ul" if _UL.match(ln) else "ol"
            pat = _UL if kind == "ul" else _OL
            items = []
            while i < len(lines):
                cur = lines[i]
                m2 = pat.match(cur)
                if m2:
                    items.append(m2.group(1).strip())
                elif cur.strip() and cur.startswith((" ", "\t")) and items:
                    sub = _UL.match(cur) or _OL.match(cur.strip())
                    if sub and (_UL.match(cur.strip()) or _OL.match(cur.strip())):
                        items.append(sub.group(1).strip())  # 二级列表压成一层
                    else:
                        items[-1] += " " + cur.strip()
                else:
                    break
                i += 1
            blocks.append(Block(kind, items=[inline(t) for t in items]))
            continue
        para.append(ln)
        i += 1
    flush()

    for k, b in enumerate(blocks):
        if b.kind == "img":
            nxt = blocks[k + 1] if k + 1 < len(blocks) else None
            b.caption = "" if nxt and nxt.kind == "caption" else b.alt

    order: list[str] = []

    def walk(runs):
        for r in runs:
            if r.note and r.note not in order:
                order.append(r.note)

    for b in blocks:
        walk(b.runs)
        for it in b.items:
            walk(it)
        for row in b.rows:
            for c in row:
                walk(c)
    shown = {k: str(n) for n, k in enumerate(order, 1)}
    for b in blocks:
        for runs in [b.runs, *b.items, *(c for row in b.rows for c in row)]:
            for r in runs:
                if r.note:
                    r.note = shown.get(r.note, r.note)
    notes = [(shown[k], inline(note_defs[k])) for k in order if k in note_defs]
    return Chapter(blocks, notes)


def note_problems(md: str) -> tuple[list[str], list[str]]:
    """(引用了但没写内容的脚注, 写了内容但没引用的脚注)。"""
    body = strip_comments(md)
    defs = set(re.findall(r"^\[\^([^\]\s]+)\]:", body, flags=re.M))
    refs = set(re.findall(r"\[\^([^\]\s]+)\](?!:)", body))
    return sorted(refs - defs), sorted(defs - refs)


def image_paths(md: str) -> list[str]:
    return [m.group(2).strip() for ln in strip_comments(md).splitlines() if (m := _IMG.match(ln.strip()))]
