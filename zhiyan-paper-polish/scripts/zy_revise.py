"""Word 修订：把一段文字的改动写成「修订」（w:ins / w:del），没改的部分原样不动。源文件在 _shared/zy_revise.py。

  parse(p, fmt)            段落 → Para。普通格式的文字可以改；斜体、粗体、上下标、域（引用管理器、交叉引用）、
                           公式、超链接、脚注编号、图片等整块换成占位符 ⟦n⟧，写回时原样放回
  apply(para, new, rev)    按改后的文字（带同样的占位符）写修订；占位符少了、多了、换了顺序抛 Mismatch
  accept_all / reject_all  接受 / 拒绝全部修订（做干净版、自测）
  has_revisions            文档里已经有修订或格式修订
只用 lxml（python-docx 自带）。新元素用 makeelement 建，和 python-docx 的元素类型一致。
"""
from __future__ import annotations

import copy
import datetime as dt
import difflib
import re
from dataclasses import dataclass, field

from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
NS = {"w": W_NS, "m": M_NS}


def xp(root, expr: str) -> list:
    """python-docx 的元素自带的 xpath 不收 namespaces，统一走 lxml。"""
    return etree.XPath(expr, namespaces=NS)(root)


def w(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


TOKEN = re.compile(r"⟦(\d+)(?::[^⟦⟧]*)?⟧")
REVISION_XPATH = ".//w:ins | .//w:del | .//w:moveFrom | .//w:moveTo | .//w:rPrChange | .//w:pPrChange"
REVISIONS = {w("ins"), w("del"), w("moveFrom"), w("moveTo")}
ZERO_WIDTH = {w(t) for t in ("bookmarkStart", "bookmarkEnd", "proofErr", "commentRangeStart", "commentRangeEnd",
                             "permStart", "permEnd", "moveFromRangeStart", "moveFromRangeEnd",
                             "moveToRangeStart", "moveToRangeEnd")}
RUN_PLAIN = {w("rPr"), w("t"), w("lastRenderedPageBreak")}
TOGGLES = ("b", "i", "caps", "smallCaps", "strike", "dstrike", "vanish", "webHidden",
           "emboss", "imprint", "outline", "shadow")


class Unsupported(Exception):
    """这段没法安全地改（已有修订、域跨段等），原样跳过。"""


class Mismatch(Exception):
    """改后的文字和原段的占位符对不上。"""


# ---------------------------------------------------------------- 读段落

def _on(el) -> bool:
    v = el.get(w("val"))
    return v is None or v.lower() not in ("0", "false", "off", "none")


def formatted(rpr, style_fmt=None) -> bool:
    """这组字符格式算不算「带格式」：斜体、粗体、上下标、下划线、删除线、隐藏、突出显示、字符样式里带这些的。"""
    if rpr is None:
        return False
    for t in TOGGLES:
        e = rpr.find(w(t))
        if e is not None and _on(e):
            return True
    u = rpr.find(w("u"))
    if u is not None and (u.get(w("val")) or "single") != "none":
        return True
    va = rpr.find(w("vertAlign"))
    if va is not None and va.get(w("val")) not in (None, "baseline"):
        return True
    pos = rpr.find(w("position"))
    if pos is not None and pos.get(w("val")) not in (None, "0"):
        return True
    hl = rpr.find(w("highlight"))
    if hl is not None and hl.get(w("val")) != "none":
        return True
    rs = rpr.find(w("rStyle"))
    if rs is not None:
        return True if style_fmt is None else style_fmt(rs.get(w("val")))
    return False


def style_checker(styles_root):
    """字符样式（rStyle）是否带格式，沿 basedOn 往上查。styles_root 为 None 时一律算带格式（保守）。"""
    if styles_root is None:
        return None
    by_id = {s.get(w("styleId")): s for s in styles_root.iter(w("style"))}
    memo: dict[str, bool] = {}

    def check(sid, seen=()):
        if sid in memo:
            return memo[sid]
        s = by_id.get(sid)
        if s is None or sid in seen:
            return False
        res = formatted(s.find(w("rPr")))
        if not res:
            b = s.find(w("basedOn"))
            if b is not None:
                res = check(b.get(w("val")), seen + (sid,))
        memo[sid] = res
        return res
    return check


@dataclass
class Piece:
    """可以改的文字，来自一个普通格式的 w:r。"""
    r: object
    text: str


@dataclass
class Mark:
    """不占位置的标记：书签、批注范围、拼写标记、空的 run。"""
    el: object


@dataclass
class Atom:
    """整块保护的内容，模型看到的是 ⟦n:提示⟧。"""
    n: int
    els: list
    hint: str
    text: str


@dataclass
class Para:
    p: object
    items: list
    atoms: list
    flat: str          # 文字 + ⟦n⟧
    shown: str         # 文字 + ⟦n:提示⟧，发给模型
    text: str          # 看得见的文字（占位符换成原文），判断语言、标题用
    editable: int      # 可以改的字符数
    bases: list = field(default_factory=list)    # 每个文字块在 flat 里的起点
    anchors: list = field(default_factory=list)  # (起, 止, 段落直属的 w:r)，加批注定位用

    def chunks(self) -> list[list]:
        out = [[]]
        for it in self.items:
            if isinstance(it, Atom):
                out.append([])
            else:
                out[-1].append(it)
        return out

    def anchor_runs(self, start: int, end: int):
        """flat 里 [start, end) 范围内的第一个和最后一个 w:r；找不到就用整段的。"""
        hit = [el for s, e, el in self.anchors if s < end and e > start]
        if not hit:
            hit = [el for _, _, el in self.anchors]
        return (hit[0], hit[-1]) if hit else None


def _run_text(r) -> str:
    return "".join(t.text or "" for t in r.iter(w("t")))


def _fields(el) -> tuple[int, int]:
    fc = list(el.iter(w("fldChar")))
    return (sum(1 for f in fc if f.get(w("fldCharType")) == "begin"),
            sum(1 for f in fc if f.get(w("fldCharType")) == "end"))


def _hint(els) -> tuple[str, str]:
    """(给模型看的提示, 看得见的文字)。"""
    text = "".join(t.text or "" for e in els for t in e.iter(w("t")))
    tags = {x.tag for e in els for x in e.iter() if isinstance(x.tag, str)}
    if f"{{{M_NS}}}oMath" in tags or f"{{{M_NS}}}oMathPara" in tags:
        return "math", "".join(t.text or "" for e in els for t in e.iter(f"{{{M_NS}}}t")) or text
    if w("footnoteReference") in tags or w("endnoteReference") in tags:
        return "note", text
    if w("drawing") in tags or w("pict") in tags or w("object") in tags:
        return "image", text
    if text.strip():
        va = [v.get(w("val")) for e in els for v in e.iter(w("vertAlign"))]
        pre = "^" if "superscript" in va else "_" if "subscript" in va else ""
        h = text if len(text) <= 40 else text[:38] + "…"
        return pre + h.replace("⟦", "[").replace("⟧", "]"), text
    if w("tab") in tags:
        return "tab", "\t"
    if w("br") in tags or w("cr") in tags:
        return "line break", "\n"
    return "object", text


def parse(p, style_fmt=None) -> Para:
    """把一个 w:p 拆成文字、标记、占位符。抛 Unsupported 表示这段不要动。"""
    kinds = []
    depth = 0
    for el in p:
        tag = el.tag if isinstance(el.tag, str) else ""
        if tag == w("pPr"):
            continue
        if tag in REVISIONS:
            raise Unsupported("段落里已有修订")
        if not tag:
            kinds.append(("mark", el))
            continue
        b, e = _fields(el)
        if depth > 0 or b:
            kinds.append(("atom", el))
        elif tag == w("r"):
            if all(c.tag in RUN_PLAIN for c in el) and not formatted(el.find(w("rPr")), style_fmt):
                kinds.append(("text", el) if _run_text(el) else ("mark", el))
            elif all(c.tag in (w("rPr"), w("lastRenderedPageBreak")) for c in el):
                kinds.append(("mark", el))
            else:
                kinds.append(("atom", el))
        elif tag in ZERO_WIDTH:
            kinds.append(("mark", el))
        else:
            kinds.append(("atom", el))
        depth += b - e
        if depth < 0:
            raise Unsupported("域的结构不完整")
    if depth:
        raise Unsupported("域跨了段落")

    items: list = []
    cur: Atom | None = None
    pending: list = []
    for kind, el in kinds:
        if kind == "atom":
            if cur is not None:
                cur.els += pending + [el]
                pending = []
            else:
                cur = Atom(0, [el], "", "")
                items.append(cur)
        elif kind == "mark":
            if cur is not None:
                pending.append(el)
            else:
                items.append(Mark(el))
        else:
            items += [Mark(m) for m in pending]
            pending, cur = [], None
            items.append(Piece(el, _run_text(el)))
    items += [Mark(m) for m in pending]

    atoms = [it for it in items if isinstance(it, Atom)]
    flat, shown, text, editable = [], [], [], 0
    for n, a in enumerate(atoms, 1):
        a.n = n
        a.hint, a.text = _hint(a.els)
    pos, bases, anchors = 0, [0], []
    for it in items:
        if isinstance(it, Piece):
            if "⟦" in it.text or "⟧" in it.text:
                raise Unsupported("文字里本来就有 ⟦ ⟧")
            flat.append(it.text)
            shown.append(it.text)
            text.append(it.text)
            editable += len(it.text)
            anchors.append((pos, pos + len(it.text), it.r))
            pos += len(it.text)
        elif isinstance(it, Atom):
            tok = f"⟦{it.n}⟧"
            flat.append(tok)
            shown.append(f"⟦{it.n}:{it.hint}⟧")
            text.append(it.text)
            if len(it.els) == 1 and it.els[0].tag == w("r"):
                anchors.append((pos, pos + len(tok), it.els[0]))
            pos += len(tok)
            bases.append(pos)
    return Para(p, items, atoms, "".join(flat), "".join(shown), "".join(text), editable, bases, anchors)


# ---------------------------------------------------------------- 差异

_TOK = re.compile(r"\w+(?:['’\-]\w+)*|\s+|[^\w\s]")


def _offsets(toks: list[str]) -> list[int]:
    out = [0]
    for t in toks:
        out.append(out[-1] + len(t))
    return out


def diff_ops(a: str, b: str) -> list[tuple[str, int, int, int, int]]:
    """按词比较，返回 (equal|change, a起, a止, b起, b止)。两处改动之间只隔空格或一个标点的并成一处。"""
    ta, tb = _TOK.findall(a), _TOK.findall(b)
    oa, ob = _offsets(ta), _offsets(tb)
    ops = []
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, ta, tb, autojunk=False).get_opcodes():
        ops.append(["equal" if tag == "equal" else "change", oa[i1], oa[i2], ob[j1], ob[j2]])
    merged: list = []
    for op in ops:
        if merged and op[0] == "change" and merged[-1][0] == "change":
            merged[-1][2], merged[-1][4] = op[2], op[4]
            continue
        if (len(merged) >= 2 and op[0] == "change" and merged[-1][0] == "equal" and merged[-2][0] == "change"
                and re.fullmatch(r"\s*[^\w\s]?\s*", a[merged[-1][1]:merged[-1][2]])):
            merged.pop()
            merged[-1][2], merged[-1][4] = op[2], op[4]
            continue
        merged.append(op)
    return [tuple(x) for x in merged]


# ---------------------------------------------------------------- 写修订

@dataclass
class Rev:
    author: str = "AI 润色"
    next_id: int = 10000
    date: str = field(default_factory=lambda: dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"))
    count: int = 0

    @classmethod
    def for_doc(cls, *roots, author: str = "AI 润色") -> "Rev":
        """修订编号从文档里已有的最大 w:id 往后排，并且至少从 10000 起，避开之后新加的批注编号。"""
        top = 0
        for root in roots:
            if root is None:
                continue
            for v in xp(root, "//@w:id"):
                try:
                    top = max(top, int(v))
                except ValueError:
                    pass
        return cls(author=author, next_id=max(10000, top + 1))

    def wrap(self, maker, kind: str):
        self.next_id += 1
        self.count += 1
        return maker.makeelement(w(kind), {w("id"): str(self.next_id), w("author"): self.author, w("date"): self.date})


def _run(src_r, text: str, deleted: bool = False):
    r = src_r.makeelement(w("r"), dict(src_r.attrib))
    rpr = src_r.find(w("rPr"))
    if rpr is not None:
        r.append(copy.deepcopy(rpr))
    t = r.makeelement(w("delText" if deleted else "t"), {XML_SPACE: "preserve"})
    t.text = text
    r.append(t)
    return r


def _bare_run(maker, text: str, rpr=None):
    r = maker.makeelement(w("r"), {})
    if rpr is not None:
        r.append(copy.deepcopy(rpr))
    t = r.makeelement(w("t"), {XML_SPACE: "preserve"})
    t.text = text
    r.append(t)
    return r


def apply(para: Para, new: str, rev: Rev) -> bool:
    """按改后的文字（带 ⟦n⟧）改写段落，改动写成修订。返回有没有改。"""
    if "⟦" in TOKEN.sub("", new) or "⟧" in TOKEN.sub("", new):
        raise Mismatch("占位符写坏了")
    nums = [int(m.group(1)) for m in TOKEN.finditer(new)]
    if nums != list(range(1, len(para.atoms) + 1)):
        raise Mismatch("占位符少了、多了或换了顺序")
    new_chunks = TOKEN.split(new)[0::2]
    old_chunks = para.chunks()
    old_texts = ["".join(it.text for it in c if isinstance(it, Piece)) for c in old_chunks]
    if new_chunks == old_texts:
        return False

    p = para.p
    pieces = [it for it in para.items if isinstance(it, Piece)]
    fallback = pieces[0].r.find(w("rPr")) if pieces else None
    out, anchors = [], []
    for ci, chunk in enumerate(old_chunks):
        out += _emit(p, chunk, old_texts[ci], new_chunks[ci], rev, fallback, para.bases[ci], anchors)
        if ci < len(para.atoms):
            a = para.atoms[ci]
            out += a.els
            if len(a.els) == 1 and a.els[0].tag == w("r"):
                s = para.bases[ci] + len(old_texts[ci])
                anchors.append((s, para.bases[ci + 1], a.els[0]))
    for c in list(p):
        if c.tag != w("pPr"):
            p.remove(c)
    for el in out:
        p.append(el)
    para.anchors = anchors
    return True


def _emit(maker, chunk, a: str, b: str, rev: Rev, fallback, base: int, anchors: list) -> list:
    if a == b:
        out = []
        pos = 0
        for it in chunk:
            out.append(it.r if isinstance(it, Piece) else it.el)
            if isinstance(it, Piece):
                anchors.append((base + pos, base + pos + len(it.text), it.r))
                pos += len(it.text)
        return out
    segs, marks, pos = [], [], 0
    for it in chunk:
        if isinstance(it, Piece):
            segs.append((pos, pos + len(it.text), it))
            pos += len(it.text)
        else:
            marks.append((pos, it.el))
    out: list = []
    mi = 0

    def flush(upto: int, into: list):
        nonlocal mi
        while mi < len(marks) and marks[mi][0] <= upto:
            into.append(marks[mi][1])
            mi += 1

    def original(s: int, e: int, into: list, deleted: bool):
        cuts = sorted({s, e} | {x for x, _ in marks if s < x < e} | {x for ps, pe, _ in segs for x in (ps, pe) if s < x < e})
        for x, y in zip(cuts, cuts[1:]):
            flush(x, out)
            for ps, pe, pc in segs:
                if ps <= x and y <= pe:
                    whole = (x, y) == (ps, pe) and not deleted
                    r = pc.r if whole else _run(pc.r, pc.text[x - ps:y - ps], deleted)
                    into.append(r)
                    if not deleted:
                        anchors.append((base + x, base + y, r))
                    break

    def rpr_at(off: int):
        for ps, pe, pc in segs:
            if ps < off <= pe:
                return pc.r.find(w("rPr"))
        for ps, pe, pc in segs:
            if ps <= off < pe:
                return pc.r.find(w("rPr"))
        return fallback

    for tag, i1, i2, j1, j2 in diff_ops(a, b):
        if tag == "equal":
            original(i1, i2, out, False)
            continue
        flush(i1, out)
        if i2 > i1:
            d = rev.wrap(maker, "del")
            original(i1, i2, d, True)
            out.append(d)
        if j2 > j1:
            ins = rev.wrap(maker, "ins")
            ins.append(_bare_run(maker, b[j1:j2], rpr_at(i1)))
            out.append(ins)
    flush(len(a) + 1, out)
    return out


# ---------------------------------------------------------------- 接受 / 拒绝 / 检查

def _unwrap(el):
    for c in list(el):
        el.addprevious(c)
    el.getparent().remove(el)


def has_revisions(root) -> bool:
    return root is not None and bool(xp(root, REVISION_XPATH))


def accept_all(root):
    for el in xp(root, ".//w:del[not(parent::w:rPr)] | .//w:moveFrom"):
        el.getparent().remove(el)
    for el in xp(root, ".//w:ins[not(parent::w:rPr)] | .//w:moveTo"):
        _unwrap(el)
    for el in xp(root, ".//w:rPr/w:ins | .//w:rPr/w:del | .//w:rPrChange | .//w:pPrChange"
                         " | .//w:moveFromRangeStart | .//w:moveFromRangeEnd | .//w:moveToRangeStart | .//w:moveToRangeEnd"):
        el.getparent().remove(el)
    return root


def reject_all(root):
    for el in xp(root, ".//w:ins[not(parent::w:rPr)] | .//w:moveTo"):
        el.getparent().remove(el)
    for el in xp(root, ".//w:del[not(parent::w:rPr)] | .//w:moveFrom"):
        for t in el.iter(w("delText")):
            t.tag = w("t")
        for t in el.iter(w("delInstrText")):
            t.tag = w("instrText")
        _unwrap(el)
    for ch in xp(root, ".//w:rPrChange"):
        rpr = ch.getparent()
        old = ch.find(w("rPr"))
        for c in list(rpr):
            rpr.remove(c)
        for c in list(old) if old is not None else []:
            rpr.append(c)
    for el in xp(root, ".//w:rPr/w:ins | .//w:rPr/w:del | .//w:pPrChange"
                         " | .//w:moveFromRangeStart | .//w:moveFromRangeEnd | .//w:moveToRangeStart | .//w:moveToRangeEnd"):
        el.getparent().remove(el)
    return root


def canon(root) -> list:
    """比较用的规范形式：相邻、格式相同的 w:r 合并成一个，去掉命名空间声明的差异。
    「全部拒绝后和原文一样」「干净版和全部接受一样」都按这个比。"""
    out = []
    for p in root.iter(w("p")):
        row: list = []
        for el in p:
            if not isinstance(el.tag, str):
                continue
            if el.tag == w("r") and all(c.tag in RUN_PLAIN for c in el):
                rpr = el.find(w("rPr"))
                key = ("r", etree.tostring(rpr, method="c14n", exclusive=True) if rpr is not None else b"")
                text = _run_text(el)
                if row and isinstance(row[-1], list) and row[-1][0] == key:
                    row[-1][1] += text
                else:
                    row.append([key, text])
            else:
                row.append(etree.tostring(el, method="c14n", exclusive=True))
        out.append([tuple(x) if isinstance(x, list) else x for x in row])
    return out
