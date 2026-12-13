"""docx 底层工具：块遍历、文字提取（含列表编号和域结果）、样式解析、按字符位置拆分文字块。"""
from __future__ import annotations

import copy
import re

from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
V_NS = "urn:schemas-microsoft-com:vml"
NSMAP = {"w": W_NS, "m": M_NS, "r": R_NS, "wp": WP_NS, "a": A_NS, "v": V_NS}


class UserError(Exception):
    """给用户看的错误：说明哪里不对、怎么改。"""


def W(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


def Mt(tag: str) -> str:
    return f"{{{M_NS}}}{tag}"


def wval(el, default=None):
    if el is None:
        return default
    return el.get(W("val"), default)


_XP = {}


def xp(el, path):
    f = _XP.get(path)
    if f is None:
        f = _XP[path] = etree.XPath(path, namespaces=NSMAP)
    return f(el)


def make(tag: str, **attrs):
    """make("w:spacing", before="0") → 元素；属性名里的 _ 不转换。"""
    pre, name = tag.split(":")
    el = etree.Element(f"{{{NSMAP[pre]}}}{name}")
    for k, v in attrs.items():
        el.set(W(k) if pre == "w" else f"{{{NSMAP[pre]}}}{k}", str(v))
    return el


# ----------------------------------------------------------------------
# 块
# ----------------------------------------------------------------------

def is_toc_sdt(sdt) -> bool:
    g = xp(sdt, "./w:sdtPr/w:docPartObj/w:docPartGallery/@w:val")
    return bool(g) and "Table of Contents" in g[0]


def iter_blocks(container):
    """文档主体里的顶层块：段落、表格、目录内容控件；其他内容控件展开。"""
    for el in container.iterchildren():
        if el.tag in (W("p"), W("tbl")):
            yield el
        elif el.tag == W("sdt"):
            if is_toc_sdt(el):
                yield el
            else:
                c = el.find(W("sdtContent"))
                if c is not None:
                    yield from iter_blocks(c)


def label_blocks(body):
    """[(编号, 元素)]，段落 P1…，表格 T1…，目录控件也记为 P。"""
    out, np_, nt = [], 0, 0
    for el in iter_blocks(body):
        if el.tag == W("tbl"):
            nt += 1
            out.append((f"T{nt}", el))
        else:
            np_ += 1
            out.append((f"P{np_}", el))
    return out


def has_drawing(p) -> bool:
    return bool(xp(p, ".//w:drawing | .//w:pict[.//v:imagedata] | .//v:imagedata"))


def has_math(p) -> bool:
    return bool(xp(p, ".//m:oMath")) or has_ole_equation(p)


def has_ole_equation(p) -> bool:
    for o in xp(p, ".//w:object"):
        s = etree.tostring(o).decode("utf-8", "ignore")
        if "Equation" in s:
            return True
    return False


def ptext(p, tabs=True) -> str:
    """段落里看得见的普通文字（不含公式、文本框、域代码）。"""
    out = []
    for el in p.iter(W("t"), W("tab"), W("txbxContent"), W("br")):
        if el.tag == W("t"):
            if _in(el, (W("txbxContent"), W("del"))):
                continue
            out.append(el.text or "")
        elif el.tag == W("tab") and tabs and el.getparent().tag == W("r") and not _in(el, (W("txbxContent"),)):
            out.append("\t")
    return "".join(out)


def _in(el, tags) -> bool:
    a = el.getparent()
    while a is not None:
        if a.tag in tags:
            return True
        a = a.getparent()
    return False


def has_page_break(p) -> bool:
    return bool(xp(p, ".//w:br[@w:type='page']")) or bool(xp(p, "./w:pPr/w:pageBreakBefore[not(@w:val='0') and not(@w:val='false')]"))


def is_empty_para(p) -> bool:
    if p.tag != W("p"):
        return False
    if ptext(p).strip(" \t　\xa0"):
        return False
    if xp(p, ".//w:drawing | .//w:pict | .//w:object | .//m:oMath | .//w:fldChar | .//w:fldSimple | "
             ".//w:footnoteReference | .//w:endnoteReference | ./w:pPr/w:sectPr | .//w:bookmarkStart | .//w:sym"):
        return False
    return True


# ----------------------------------------------------------------------
# 样式解析
# ----------------------------------------------------------------------

class Styles:
    def __init__(self, styles_el):
        self.el = styles_el
        self.by_id = {}
        self.by_name = {}
        for s in styles_el.iterchildren(W("style")):
            sid = s.get(W("styleId"))
            self.by_id[sid] = s
            n = s.find(W("name"))
            if n is not None:
                self.by_name[wval(n, "").lower()] = s
        dd = styles_el.find(W("docDefaults"))
        self.ppr_default = dd.find(f"{W('pPrDefault')}/{W('pPr')}") if dd is not None else None
        self.rpr_default = dd.find(f"{W('rPrDefault')}/{W('rPr')}") if dd is not None else None
        self.default_para = next((s for s in styles_el.iterchildren(W("style"))
                                  if s.get(W("type")) == "paragraph" and s.get(W("default")) in ("1", "true")), None)

    def name(self, sid) -> str:
        s = self.by_id.get(sid)
        if s is None:
            return sid or ""
        n = s.find(W("name"))
        return wval(n, sid)

    def chain(self, sid):
        seen = set()
        while sid and sid in self.by_id and sid not in seen:
            seen.add(sid)
            s = self.by_id[sid]
            yield s
            b = s.find(W("basedOn"))
            sid = wval(b)

    def para_style_id(self, p):
        ps = p.find(f"{W('pPr')}/{W('pStyle')}")
        if ps is not None:
            return wval(ps)
        return self.default_para.get(W("styleId")) if self.default_para is not None else None

    def ppr_lookup(self, p, tag):
        """段落属性（直接格式 → 段落样式链 → 文档默认）。"""
        ppr = p.find(W("pPr"))
        if ppr is not None and ppr.find(W(tag)) is not None:
            return ppr.find(W(tag))
        for s in self.chain(self.para_style_id(p)):
            e = s.find(f"{W('pPr')}/{W(tag)}")
            if e is not None:
                return e
        if self.ppr_default is not None:
            return self.ppr_default.find(W(tag))
        return None

    def rpr_lookup(self, r, p, tag):
        rpr = r.find(W("rPr")) if r is not None else None
        if rpr is not None and rpr.find(W(tag)) is not None:
            return rpr.find(W(tag))
        if rpr is not None and rpr.find(W("rStyle")) is not None:
            for s in self.chain(wval(rpr.find(W("rStyle")))):
                e = s.find(f"{W('rPr')}/{W(tag)}")
                if e is not None:
                    return e
        for s in self.chain(self.para_style_id(p)):
            e = s.find(f"{W('rPr')}/{W(tag)}")
            if e is not None:
                return e
        if self.rpr_default is not None:
            return self.rpr_default.find(W(tag))
        return None

    def outline_level(self, p):
        e = self.ppr_lookup(p, "outlineLvl")
        if e is not None:
            v = int(wval(e, "9"))
            return v + 1 if v < 9 else None
        nm = self.name(self.para_style_id(p)).lower()
        m = re.fullmatch(r"heading (\d)", nm)
        return int(m.group(1)) if m else None


def on(el) -> bool:
    """布尔属性元素是否为真（<w:b/> 或 <w:b w:val="1"/>）。"""
    if el is None:
        return False
    return wval(el, "true") not in ("0", "false", "off")


def run_props(st: Styles, p):
    """段内各文字块的有效格式：[(字数, 粗体, 字号磅, 中文字体, 西文字体)]。"""
    out = []
    for r in p.iter(W("r")):
        t = "".join(x.text or "" for x in r.iter(W("t")))
        if not t.strip():
            continue
        b = on(st.rpr_lookup(r, p, "b"))
        sz = st.rpr_lookup(r, p, "sz")
        size = int(wval(sz, "21")) / 2 if sz is not None else 10.5
        f = st.rpr_lookup(r, p, "rFonts")
        out.append((len(t.strip()), b, size, f.get(W("eastAsia")) if f is not None else None,
                    f.get(W("ascii")) if f is not None else None))
    return out


# ----------------------------------------------------------------------
# 列表编号
# ----------------------------------------------------------------------

CN_DIGITS = "零一二三四五六七八九"


def cn_number(n: int) -> str:
    if n <= 0:
        return str(n)
    if n < 10:
        return CN_DIGITS[n]
    if n < 20:
        return "十" + (CN_DIGITS[n % 10] if n % 10 else "")
    if n < 100:
        return CN_DIGITS[n // 10] + "十" + (CN_DIGITS[n % 10] if n % 10 else "")
    return str(n)


def roman(n: int) -> str:
    vals = [(1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"), (50, "l"), (40, "xl"),
            (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")]
    s = ""
    for v, c in vals:
        while n >= v:
            s, n = s + c, n - v
    return s


def letters(n: int) -> str:
    return chr(ord("a") + (n - 1) % 26) * ((n - 1) // 26 + 1)


def fmt_number(n: int, fmt: str) -> str:
    if fmt in ("decimal", None, ""):
        return str(n)
    if fmt == "decimalZero":
        return f"{n:02d}"
    if fmt == "lowerRoman":
        return roman(n)
    if fmt == "upperRoman":
        return roman(n).upper()
    if fmt == "lowerLetter":
        return letters(n)
    if fmt == "upperLetter":
        return letters(n).upper()
    if fmt in ("chineseCounting", "chineseCountingThousand", "chineseLegalSimplified", "japaneseCounting",
               "taiwaneseCounting", "taiwaneseCountingThousand", "ideographDigital"):
        return cn_number(n)
    if fmt == "ideographTraditional":
        return "甲乙丙丁戊己庚辛壬癸"[(n - 1) % 10]
    if fmt == "decimalEnclosedCircle" or fmt == "decimalEnclosedCircleChinese":
        return chr(0x2460 + n - 1) if 1 <= n <= 20 else str(n)
    if fmt == "decimalFullWidth":
        return "".join(chr(ord(c) + 0xFEE0) for c in str(n))
    if fmt == "none":
        return ""
    return str(n)


class Numbering:
    """按 numbering.xml 推算每个编号段落显示的编号文字。"""

    def __init__(self, doc, styles: Styles):
        self.st = styles
        self.abstract, self.nums = {}, {}
        try:
            el = doc.part.numbering_part.element
        except Exception:  # 没有编号定义
            el = None
        if el is not None:
            for a in el.iterchildren(W("abstractNum")):
                lv = {}
                for l in a.iterchildren(W("lvl")):
                    i = int(l.get(W("ilvl")))
                    lv[i] = self._lvl(l)
                link = a.find(W("numStyleLink"))
                self.abstract[a.get(W("abstractNumId"))] = {"lvls": lv, "link": wval(link)}
            for n in el.iterchildren(W("num")):
                aid = wval(n.find(W("abstractNumId")))
                ov = {}
                for o in n.iterchildren(W("lvlOverride")):
                    i = int(o.get(W("ilvl")))
                    d = {}
                    so = o.find(W("startOverride"))
                    if so is not None:
                        d["start"] = int(wval(so, "1"))
                    l = o.find(W("lvl"))
                    if l is not None:
                        d.update(self._lvl(l))
                    ov[i] = d
                self.nums[n.get(W("numId"))] = {"aid": aid, "ov": ov}
        self.counters = {}

    @staticmethod
    def _lvl(l):
        g = lambda t, d=None: wval(l.find(W(t)), d)
        ps = l.find(W("pStyle"))
        return {"start": int(g("start", "1") or 1), "fmt": g("numFmt", "decimal"), "text": g("lvlText", ""),
                "restart": g("lvlRestart"), "lgl": l.find(W("isLgl")) is not None, "pstyle": wval(ps),
                "suff": g("suff", "tab")}

    def levels(self, num_id):
        n = self.nums.get(num_id)
        if not n:
            return None
        a = self.abstract.get(n["aid"])
        if a is None:
            return None
        lv = {i: dict(v) for i, v in a["lvls"].items()}
        if not lv and a["link"]:  # numStyleLink：编号定义在编号样式里
            for s in self.st.chain(a["link"]):
                np_ = s.find(f"{W('pPr')}/{W('numPr')}/{W('numId')}")
                if np_ is not None and wval(np_) != num_id:
                    return self.levels(wval(np_))
        for i, d in n["ov"].items():
            lv.setdefault(i, {"start": 1, "fmt": "decimal", "text": "", "restart": None, "lgl": False, "pstyle": None, "suff": "tab"})
            lv[i].update(d)
        return lv

    def num_pr(self, p):
        """段落的 (numId, ilvl)，直接格式优先，其次段落样式。"""
        np_ = p.find(f"{W('pPr')}/{W('numPr')}")
        if np_ is not None:
            nid = wval(np_.find(W("numId")))
            il = wval(np_.find(W("ilvl")))
            if nid is not None:
                if nid == "0":
                    return None
                if il is None:
                    il = self._style_ilvl(p, nid)
                return nid, int(il or 0)
        sid = self.st.para_style_id(p)
        for s in self.st.chain(sid):
            e = s.find(f"{W('pPr')}/{W('numPr')}")
            if e is not None:
                nid = wval(e.find(W("numId")))
                if not nid or nid == "0":
                    return None
                il = wval(e.find(W("ilvl")))
                if il is None:
                    il = self._style_ilvl(p, nid)
                return nid, int(il or 0)
        return None

    def _style_ilvl(self, p, nid):
        sid = self.st.para_style_id(p)
        lv = self.levels(nid) or {}
        for i, d in lv.items():
            if d.get("pstyle") == sid:
                return i
        return 0

    def label(self, p) -> str:
        """推进计数器并返回该段的编号文字（不含编号后的制表符）。"""
        pr = self.num_pr(p)
        if not pr:
            return ""
        nid, il = pr
        lv = self.levels(nid)
        if not lv or il not in lv:
            return ""
        key = self.nums[nid]["aid"] if False else nid
        c = self.counters.setdefault(key, {})
        for i in list(c):
            if i > il:
                r = lv.get(i, {}).get("restart")
                if r is None or int(r) > il:
                    c.pop(i)
        c[il] = c.get(il, lv[il]["start"] - 1) + 1
        for i in range(il):
            c.setdefault(i, lv.get(i, {"start": 1})["start"])
        d = lv[il]
        if d["fmt"] == "bullet":
            return d["text"]
        txt = d["text"]

        def rep(m):
            k = int(m.group(1)) - 1
            fmt = lv.get(k, {}).get("fmt", "decimal")
            if d["lgl"] and k < il:
                fmt = "decimal"
            return fmt_number(c.get(k, 1), fmt)
        return re.sub(r"%(\d)", rep, txt)


# ----------------------------------------------------------------------
# 全文文字（比对用）
# ----------------------------------------------------------------------

def stream(doc, styles: Styles, skip_toc=True):
    """按文档顺序返回 [(块编号, 文字)]：含列表编号、域结果、公式文字、脚注标记；跳过目录域与目录控件。"""
    body = doc.element.body
    num = Numbering(doc, styles)
    labels = {el: lab for lab, el in label_blocks(body)}
    out = []
    cur = ["?"]
    fld = []  # 栈：[阶段, 指令]
    toc_depth = [0]

    def emit(s):
        if s and not toc_depth[0] and not any(f[0] == "instr" for f in fld):
            out.append((cur[0], s))

    for ev, el in etree.iterwalk(body, events=("start", "end")):
        tag = el.tag
        if ev == "start":
            if el in labels:
                cur[0] = labels[el]
            if tag == W("sdt") and skip_toc and is_toc_sdt(el):
                toc_depth[0] += 1
            elif tag == W("p"):
                lab = num.label(el)
                if lab:
                    emit(lab)
            elif tag == W("fldChar"):
                t = el.get(W("fldCharType"))
                if t == "begin":
                    fld.append(["instr", ""])
                elif t == "separate" and fld:
                    fld[-1][0] = "result"
                    if skip_toc and fld[-1][1].strip().upper().startswith("TOC"):
                        toc_depth[0] += 1
                        fld[-1].append("toc")
                elif t == "end" and fld:
                    f = fld.pop()
                    if len(f) > 2:
                        toc_depth[0] -= 1
            elif tag == W("instrText") and fld:
                fld[-1][1] += el.text or ""
            elif tag == W("fldSimple") and skip_toc and (el.get(W("instr")) or "").strip().upper().startswith("TOC"):
                toc_depth[0] += 1
            elif tag == W("t") and not _in(el, (W("del"),)):
                emit(el.text or "")
            elif tag == Mt("t"):
                emit(el.text or "")
            elif tag in (W("footnoteReference"), W("endnoteReference")):
                emit("【注" + (el.get(W("id")) or "") + "】")
            elif tag == W("sym"):
                emit(el.get(W("char")) or "?")
            elif tag == W("noBreakHyphen"):
                emit("-")
            elif tag in (W("drawing"), W("pict"), W("object")):
                emit("【图】" if tag != W("object") else "【对象】")
        else:
            if tag == W("sdt") and skip_toc and is_toc_sdt(el):
                toc_depth[0] -= 1
            elif tag == W("fldSimple") and skip_toc and (el.get(W("instr")) or "").strip().upper().startswith("TOC"):
                toc_depth[0] -= 1
    return out


WS = re.compile(r"[\s　\xa0​﻿]+")


def squash(s: str) -> str:
    return WS.sub("", s)


# ----------------------------------------------------------------------
# 按字符位置操作文字块
# ----------------------------------------------------------------------

TRANSPARENT = {W("bookmarkStart"), W("bookmarkEnd"), W("proofErr"), W("permStart"), W("permEnd"), W("pPr")}
CONTENT = {W("t"), W("tab")}


def atomize(p):
    """把含多个内容子元素的文字块拆开，每块只含一个 w:t 或一个其他元素。"""
    for r in list(p.iterchildren(W("r"))):
        kids = [k for k in r if k.tag != W("rPr")]
        if len(kids) <= 1:
            continue
        rpr = r.find(W("rPr"))
        parent, idx = r.getparent(), r.getparent().index(r)
        parent.remove(r)
        for j, k in enumerate(kids):
            nr = etree.Element(W("r"))
            if rpr is not None:
                nr.append(copy.deepcopy(rpr))
            nr.append(k)
            parent.insert(idx + j, nr)


BARRIER = "￼"


def segments(p):
    """返回 (文字, [(run, 起, 止)])：只含域外、超链接外的普通文字块；其他内容记为占位符，匹配不会跨过它。"""
    text, spans = [], []
    depth = 0
    pos = 0
    for ch in p.iterchildren():
        if ch.tag in TRANSPARENT or ch.tag == etree.Comment:
            continue
        if ch.tag != W("r"):
            text.append(BARRIER)
            pos += 1
            continue
        kids = [k for k in ch if k.tag != W("rPr")]
        fc = ch.find(W("fldChar"))
        if fc is not None:
            t = fc.get(W("fldCharType"))
            depth += 1 if t == "begin" else (-1 if t == "end" else 0)
            text.append(BARRIER)
            pos += 1
            continue
        if depth > 0 or len(kids) != 1 or kids[0].tag not in CONTENT:
            if kids:
                text.append(BARRIER)
                pos += 1
            continue
        s = kids[0].text or "" if kids[0].tag == W("t") else "\t"
        text.append(s)
        spans.append((ch, pos, pos + len(s)))
        pos += len(s)
    return "".join(text), spans


def _split_run(r, at):
    """在 run 内第 at 个字符处拆成两块，返回后一块。"""
    t = r.find(W("t"))
    s = t.text or ""
    r2 = copy.deepcopy(r)
    t.text = s[:at]
    r2.find(W("t")).text = s[at:]
    for x in (t, r2.find(W("t"))):
        x.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    r.addnext(r2)
    return r2


def isolate(p, start, end):
    """让 [start, end) 恰好由若干完整文字块组成，返回这些块。调用前需 atomize。"""
    _, spans = segments(p)
    for r, a, b in spans:
        if a < start < b and r.find(W("t")) is not None:
            _split_run(r, start - a)
            break
    _, spans = segments(p)
    for r, a, b in spans:
        if a < end < b and r.find(W("t")) is not None:
            _split_run(r, end - a)
            break
    _, spans = segments(p)
    return [r for r, a, b in spans if a >= start and b <= end and b > a]


def new_run(text, rpr=None):
    r = etree.Element(W("r"))
    if rpr is not None:
        r.append(copy.deepcopy(rpr))
    if text == "\t":
        r.append(etree.Element(W("tab")))
    else:
        t = etree.SubElement(r, W("t"))
        t.text = text
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return r


def field_runs(instr, result, rpr=None):
    """复杂域：begin / instr / separate / 结果 / end。"""
    out = []
    for kind in ("begin", "instr", "separate", "result", "end"):
        r = etree.Element(W("r"))
        if rpr is not None:
            r.append(copy.deepcopy(rpr))
        if kind == "instr":
            it = etree.SubElement(r, W("instrText"))
            it.text = f" {instr} "
            it.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        elif kind == "result":
            t = etree.SubElement(r, W("t"))
            t.text = result
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        else:
            fc = etree.SubElement(r, W("fldChar"))
            fc.set(W("fldCharType"), kind)
        out.append(r)
    return out


def first_content_index(p):
    """pPr 之后第一个子元素的位置。"""
    return 1 if len(p) and p[0].tag == W("pPr") else 0


def get_ppr(p):
    ppr = p.find(W("pPr"))
    if ppr is None:
        ppr = etree.Element(W("pPr"))
        p.insert(0, ppr)
    return ppr


PPR_ORDER = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr", "suppressLineNumbers",
             "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE",
             "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
             "suppressOverlap", "jc", "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle",
             "rPr", "sectPr", "pPrChange"]
RPR_ORDER = ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss",
             "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz", "szCs",
             "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout",
             "specVanish", "oMath"]
SECT_ORDER = ["headerReference", "footerReference", "footnotePr", "endnotePr", "type", "pgSz", "pgMar", "paperSrc", "pgBorders",
              "lnNumType", "pgNumType", "cols", "formProt", "vAlign", "noEndnote", "titlePg", "textDirection", "bidi",
              "rtlGutter", "docGrid", "printerSettings", "sectPrChange"]


def put(parent, child, order):
    """按架构顺序插入子元素，同名的先删掉。"""
    name = etree.QName(child).localname
    for old in parent.findall(W(name)):
        parent.remove(old)
    rank = order.index(name) if name in order else len(order)
    for i, c in enumerate(parent):
        cn = etree.QName(c).localname
        if cn in order and order.index(cn) > rank:
            parent.insert(i, child)
            return child
    parent.append(child)
    return child
