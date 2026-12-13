"""docx 底层工具：命名空间、样式继承查找、段落文字提取。

取自 zhiyan-thesis-format 的 docxlib.py（只保留读取用到的部分）。
"""
from __future__ import annotations

from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
V_NS = "urn:schemas-microsoft-com:vml"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NSMAP = {"w": W_NS, "m": M_NS, "r": R_NS, "wp": WP_NS, "a": A_NS, "v": V_NS, "mc": MC_NS}


class UserError(Exception):
    """给用户看的错误：说明哪里不对、怎么改。"""


def W(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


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


def _in(el, tags) -> bool:
    a = el.getparent()
    while a is not None:
        if a.tag in tags:
            return True
        a = a.getparent()
    return False


def has_drawing(p) -> bool:
    return bool(xp(p, ".//w:drawing | .//w:pict[.//v:imagedata] | .//v:imagedata | .//w:object"))


def on(el) -> bool:
    """布尔属性元素是否为真（<w:b/> 或 <w:b w:val="1"/>）。"""
    if el is None:
        return False
    return wval(el, "true") not in ("0", "false", "off")


class Styles:
    def __init__(self, styles_el):
        self.el = styles_el
        self.by_id = {}
        if styles_el is None:
            self.ppr_default = self.rpr_default = self.default_para = None
            return
        for s in styles_el.iterchildren(W("style")):
            self.by_id[s.get(W("styleId"))] = s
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
            sid = wval(s.find(W("basedOn")))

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
        """文字块属性（直接格式 → 字符样式 → 段落样式链 → 文档默认）。"""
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
        """1 起的大纲级别；正文返回 None。"""
        e = self.ppr_lookup(p, "outlineLvl")
        if e is not None:
            try:
                v = int(wval(e, "9"))
            except ValueError:
                v = 9
            return v + 1 if v < 9 else None
        nm = self.name(self.para_style_id(p)).lower()
        for pre in ("heading ", "标题 "):
            if nm.startswith(pre) and nm[len(pre):].isdigit():
                return int(nm[len(pre):])
        return None


def run_text(r) -> str:
    out = []
    for el in r.iterchildren():
        if el.tag == W("t"):
            out.append(el.text or "")
        elif el.tag == W("tab"):
            out.append("\t")
        elif el.tag in (W("br"), W("cr")):
            out.append("\n")
        elif el.tag == W("noBreakHyphen"):
            out.append("-")
    return "".join(out)


def para_runs(p):
    """段落里看得见的文字块（含超链接、修订插入里的文字；不含删除的文字、文本框、Fallback）。"""
    for r in p.iter(W("r")):
        if _in(r, (W("del"), W("txbxContent"), f"{{{MC_NS}}}Fallback")):
            continue
        # 只要本段直接的文字块，不要嵌在文本框里的段落
        a = r.getparent()
        while a is not None and a is not p and a.tag != W("p"):
            a = a.getparent()
        if a is not p:
            continue
        yield r
