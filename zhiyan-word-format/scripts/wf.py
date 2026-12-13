"""Word排版·一键排版：正文字体字号、行距、首行缩进、标题级别、表格、图片、页码、目录一次统一。
只改格式不改字：排完逐字核对（去掉空白后一个字都不能差），图片、表格、脚注数量也对一遍。
不联网、不要 Key、免费。"""
from __future__ import annotations

import argparse
import copy
import re
import sys
from collections import Counter
from pathlib import Path

import wf_rules as R
import hk_route as hk

# ---------- XML 小工具 ----------
PPR = ("pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs "
       "suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd "
       "snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment "
       "textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange").split()
RPR = ("rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish "
       "webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang "
       "eastAsianLayout specVanish oMath").split()
SETTINGS_AFTER_UPDATE = ("hdrShapeDefaults footnotePr endnotePr compat docVars rsids mathPr attachedSchema themeFontLang "
                         "clrSchemeMapping doNotIncludeSubdocsInStats doNotAutoCompressPictures forceUpgrade captions "
                         "readModeInkLockDown smartTagType schemaLibrary shapeDefaults doNotEmbedSmartTags decimalSymbol "
                         "listSeparator").split()


def qn(tag):
    from docx.oxml.ns import qn as _qn
    return _qn(tag)


def local(el):
    t = el.tag
    return t.rsplit("}", 1)[-1] if isinstance(t, str) else ""


def mk(tag, **attrs):
    from docx.oxml import OxmlElement
    el = OxmlElement(tag)
    for k, v in attrs.items():
        el.set(qn("w:" + k), str(v))
    return el


def put(parent, el, order):
    """按 order 的顺序放 el（同名的先删掉）"""
    name = local(el)
    for old in parent.findall(qn("w:" + name)):
        parent.remove(old)
    after = set(order[order.index(name) + 1:]) if name in order else set()
    for i, ch in enumerate(parent):
        if local(ch) in after:
            parent.insert(i, el)
            return el
    parent.append(el)
    return el


def drop(parent, *names):
    n = 0
    if parent is None:
        return 0
    for name in names:
        for old in parent.findall(qn("w:" + name)):
            parent.remove(old)
            n += 1
    return n


def first(parent, name, create_order=None):
    if parent is None:
        return None
    el = parent.find(qn("w:" + name))
    if el is None and create_order is not None:
        el = put(parent, mk("w:" + name), create_order)
    return el


def ppr(p):
    el = p.find(qn("w:pPr"))
    if el is None:
        el = mk("w:pPr")
        p.insert(0, el)
    return el


def rpr_of(r):
    el = r.find(qn("w:rPr"))
    if el is None:
        el = mk("w:rPr")
        r.insert(0, el)
    return el


def pt(name_or_num):
    s = str(name_or_num).strip()
    if s in R.SIZES:
        return float(R.SIZES[s])
    m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*(pt|磅|号)?", s)
    if not m or m.group(2) == "号":
        raise hk.UserError(f"字号「{s}」看不懂：写 小四、五号、三号 这类，或 12、10.5（磅）")
    return float(m.group(1))


def size_name(v):
    for k, x in R.SIZES.items():
        if abs(x - v) < 0.01:
            return k
    return f"{v:g} 磅"


def parse_line(s):
    """行距：1.5 → (360, auto)；28磅 / 28pt → (560, exact)；最小 20磅 → atLeast"""
    s = str(s).strip().replace("倍", "")
    m = re.fullmatch(r"(最小|至少)?\s*(\d+(?:\.\d+)?)\s*(磅|pt)", s)
    if m:
        return int(round(float(m.group(2)) * 20)), ("atLeast" if m.group(1) else "exact")
    if s in ("单", "单倍"):
        s = "1"
    try:
        v = float(s)
    except ValueError:
        raise hk.UserError(f"行距「{s}」看不懂：写 1.5（倍）、2、或 28磅（固定值）")
    if not 0.5 <= v <= 5:
        raise hk.UserError("行距倍数在 0.5～5 之间")
    return int(round(v * 240)), "auto"


def line_label(line, rule):
    if line is None:
        return "单倍"
    if rule in (None, "auto"):
        v = line / 240
        return "单倍" if abs(v - 1) < 0.01 else f"{v:g} 倍"
    return f"{'固定' if rule == 'exact' else '最小'} {line / 20:g} 磅"


SPACE_RE = re.compile(r"[\s　    ​﻿]+")


def squash(s):
    return SPACE_RE.sub("", s)


# ---------- 读文档 ----------
def open_doc(path):
    f = Path(path).expanduser()
    if f.suffix.lower() in (".doc", ".wps", ".rtf", ".odt"):
        raise hk.UserError(f"{f.name} 不是 .docx：先用 Word 或 WPS 打开，「另存为」Word 文档（.docx），再排版")
    f = hk.need_file(path, ".docx")
    import docx
    try:
        return docx.Document(str(f)), f
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"打不开 {f.name}（{type(e).__name__}）：文件可能损坏或加了密码，用 Word 另存一份再试")


def own_runs(p):
    return p.xpath("./w:r | ./*/w:r | ./*/*/w:r")


def own_text(p):
    out = []
    for r in own_runs(p):
        for ch in r:
            n = local(ch)
            if n == "t":
                out.append(ch.text or "")
            elif n == "tab":
                out.append("\t")
            elif n in ("br", "cr"):
                out.append("\n")
    return "".join(out)


class Styles:
    """样式表：按 id 找样式、顺着 basedOn 往上找属性"""

    def __init__(self, doc):
        self.doc = doc
        self.root = doc.styles.element
        self.by_id = {}
        self.default_p = None
        for st in self.root.findall(qn("w:style")):
            sid = st.get(qn("w:styleId"))
            self.by_id[sid] = st
            if st.get(qn("w:type")) == "paragraph" and st.get(qn("w:default")) in ("1", "true"):
                self.default_p = sid

    def name(self, sid):
        st = self.by_id.get(sid)
        n = st.find(qn("w:name")) if st is not None else None
        return (n.get(qn("w:val")) if n is not None else sid or "").strip()

    def chain(self, sid):
        seen = []
        while sid and sid in self.by_id and sid not in seen:
            seen.append(sid)
            b = self.by_id[sid].find(qn("w:basedOn"))
            sid = b.get(qn("w:val")) if b is not None else None
        return [self.by_id[s] for s in seen]

    def p_style(self, p):
        ps = p.find(qn("w:pPr") + "/" + qn("w:pStyle"))
        return ps.get(qn("w:val")) if ps is not None else self.default_p

    def find_p(self, p, path):
        """段落自己的 pPr，没有就顺着样式找"""
        el = p.find(qn("w:pPr"))
        hit = el.find(path) if el is not None else None
        if hit is not None:
            return hit
        for st in self.chain(self.p_style(p)):
            pp = st.find(qn("w:pPr"))
            if pp is not None and pp.find(path) is not None:
                return pp.find(path)
        d = self.root.find(qn("w:docDefaults") + "/" + qn("w:pPrDefault") + "/" + qn("w:pPr"))
        return d.find(path) if d is not None else None

    def find_r(self, p, r, name):
        rp = r.find(qn("w:rPr")) if r is not None else None
        if rp is not None and rp.find(qn("w:" + name)) is not None:
            return rp.find(qn("w:" + name))
        if rp is not None and rp.find(qn("w:rStyle")) is not None:
            for st in self.chain(rp.find(qn("w:rStyle")).get(qn("w:val"))):
                x = st.find(qn("w:rPr"))
                if x is not None and x.find(qn("w:" + name)) is not None:
                    return x.find(qn("w:" + name))
        for st in self.chain(self.p_style(p)):
            x = st.find(qn("w:rPr"))
            if x is not None and x.find(qn("w:" + name)) is not None:
                return x.find(qn("w:" + name))
        d = self.root.find(qn("w:docDefaults") + "/" + qn("w:rPrDefault") + "/" + qn("w:rPr"))
        return d.find(qn("w:" + name)) if d is not None else None

    def heading_level(self, p):
        for st in self.chain(self.p_style(p)):
            n = self.name(st.get(qn("w:styleId"))).lower()
            m = re.fullmatch(r"(heading|标题)\s*([1-9])", n)
            if m:
                return int(m.group(2))
            if n in ("title", "标题"):
                return 0
        ol = self.find_p(p, qn("w:outlineLvl"))
        if ol is not None:
            v = int(ol.get(qn("w:val"), "9"))
            if v < 9:
                return v + 1
        return None

    def has_num(self, p):
        return self.find_p(p, qn("w:numPr")) is not None

    def num_lvl(self, p):
        """段落自动编号那一级的 (格式, 编号样子)，没有编号返回 None"""
        np_ = self.find_p(p, qn("w:numPr"))
        if np_ is None:
            return None
        nid, il = np_.find(qn("w:numId")), np_.find(qn("w:ilvl"))
        nid = nid.get(qn("w:val")) if nid is not None else None
        il = il.get(qn("w:val"), "0") if il is not None else "0"
        if not nid or nid == "0":
            return None
        if not hasattr(self, "_num"):
            self._num = {}
            try:
                root = self.doc.part.numbering_part.element
            except Exception:
                root = None
            if root is not None:
                absn = {a.get(qn("w:abstractNumId")): a for a in root.findall(qn("w:abstractNum"))}
                for n in root.findall(qn("w:num")):
                    ai = n.find(qn("w:abstractNumId"))
                    a = absn.get(ai.get(qn("w:val"))) if ai is not None else None
                    if a is None:
                        continue
                    for lv in a.findall(qn("w:lvl")):
                        fm, tx = lv.find(qn("w:numFmt")), lv.find(qn("w:lvlText"))
                        self._num[(n.get(qn("w:numId")), lv.get(qn("w:ilvl")))] = (
                            fm.get(qn("w:val")) if fm is not None else "decimal",
                            tx.get(qn("w:val")) if tx is not None else "")
        return self._num.get((nid, il))

    def num_prefix(self, p):
        """自动编号显示出来大概是什么样（「一、」「1.」「（一）」），用来认标题；项目符号返回空"""
        lv = self.num_lvl(p)
        if not lv or lv[0] in ("bullet", "none"):
            return ""
        fm, tx = lv
        one = "一" if fm.startswith(("chinese", "japanese", "ideograph", "taiwanese", "korean")) else "1"
        return re.sub(r"%\d", one, tx)


def font_label(sty, p, r):
    f = sty.find_r(p, r, "rFonts")
    if f is None:
        return "默认"
    ea = f.get(qn("w:eastAsia"))
    if ea:
        return ea
    if f.get(qn("w:eastAsiaTheme")):
        return "主题字体"
    return f.get(qn("w:ascii")) or f.get(qn("w:hAnsi")) or "默认"


def size_of(sty, p, r):
    s = sty.find_r(p, r, "sz")
    return int(s.get(qn("w:val"))) / 2 if s is not None else 10.5


def toc_paras(body):
    """目录（TOC 域、目录内容控件、目录样式）里的段落"""
    out = set()
    for sdt in body.iter(qn("w:sdt")):
        g = sdt.find(".//" + qn("w:docPartGallery"))
        if g is not None and "Contents" in (g.get(qn("w:val")) or ""):
            out.update(sdt.iter(qn("w:p")))
    stack = []
    for p in body.iter(qn("w:p")):
        inside = any(x["toc"] for x in stack)
        for el in p.iter(qn("w:fldChar"), qn("w:instrText")):
            if local(el) == "instrText":
                if stack:
                    stack[-1]["instr"] += el.text or ""
                    if stack[-1]["instr"].strip().upper().startswith("TOC"):
                        stack[-1]["toc"] = True
                        inside = True
                continue
            t = el.get(qn("w:fldCharType"))
            if t == "begin":
                stack.append({"instr": "", "toc": False})
            elif t == "end" and stack:
                if stack[-1]["toc"]:
                    inside = True
                stack.pop()
        if inside:
            out.add(p)
    return out


def place(p):
    el = p.getparent()
    while el is not None:
        n = local(el)
        if n == "txbxContent":
            return "box"
        if n in ("tc",):
            return "table"
        if n == "body":
            return "body"
        el = el.getparent()
    return "other"


def has_obj(p):
    return bool(p.xpath("./w:r/w:drawing | ./w:r/w:pict | ./w:r/w:object | ./*/w:r/w:drawing | ./*/w:r/w:pict"
                        " | ./w:r/*[local-name()='AlternateContent']"))


def has_math_para(p):
    return any(local(x) == "oMathPara" for x in p)


def soft_breaks(p):
    return [b for b in p.xpath("./w:r/w:br") if b.get(qn("w:type")) in (None, "textWrapping")]


def page_break(p):
    return bool(p.xpath("./w:r/w:br[@w:type='page'] | ./w:pPr/w:pageBreakBefore | ./w:pPr/w:sectPr"))


# ---------- 认段落 ----------
LEAD = " 　 \t"
SYMBOL_FONTS = ("wingdings", "symbol", "webdings", "segoe ui symbol", "segoe ui emoji", "marlett")


def classify(doc, sty, a):
    """每段是什么：title / h / body / item / list / caption / image / math / empty / keep / cell / toc"""
    body = doc.element.body
    tocs = toc_paras(body)
    items = []
    for p in body.iter(qn("w:p")):
        pl = place(p)
        if pl in ("box", "other"):
            continue
        it = {"p": p, "text": own_text(p), "level": None, "pat": None}
        s = it["text"].strip(LEAD + "\n")
        it["s"] = s
        if p in tocs:
            it["kind"] = "toc"
        elif pl == "table":
            it["kind"] = "cell"
        elif not squash(s):
            if has_obj(p):
                it["kind"] = "image"
            elif has_math_para(p):
                it["kind"] = "math"
            elif page_break(p) or p.find(qn("w:bookmarkStart")) is not None or p.xpath(".//w:fldChar"):
                it["kind"] = "keep"
            else:
                it["kind"] = "empty"
        elif has_math_para(p):
            it["kind"] = "math"
        else:
            lv = sty.heading_level(p)
            if lv and (re.search(r"https?:|www\.", s) or len(s) > R.HEAD_MAX * 2 or s[-1] in R.HEAD_END_BAD
                       or (sty.num_lvl(p) or ("",))[0] == "bullet"):
                lv, it["demote"] = None, True      # 套了标题样式或大纲级别，其实是正文、列表
            if lv == 0:
                it["kind"] = "title"
            elif lv:
                it["kind"], it["level"], it["styled"] = "h", lv, True
            elif re.match(R.CAPTION, s) and len(s) <= 60:
                it["kind"] = "caption"
            else:
                it["kind"] = "list" if sty.has_num(p) else "body"
                if a.preset == "合同" and re.match(R.CONTRACT_ITEM, s):
                    it["kind"] = "item"
                elif len(s) <= R.HEAD_MAX and s[-1] not in R.HEAD_END_BAD and "\n" not in s.strip():
                    pre = sty.num_prefix(p)
                    s2 = s if re.fullmatch(r"1[.．、)）]", pre) else pre + s   # 自动编号的「1.」多半是列表
                    for k, rx in R.PATTERNS:
                        if re.match(rx, s2):
                            it["pat"] = k
                            break
        items.append(it)
    styled = [x for x in items if x["kind"] == "h"]
    cand = Counter(x["pat"] for x in items if x["pat"])
    kinds = [k for k, _ in R.PATTERNS if cand.get(k, 0) >= 2 or (k in ("第X章", "第X节") and cand.get(k))]
    if any(k in kinds for k in ("第X章", "第X节", "一、")) and "1.1" in kinds:
        kinds = [k for k in kinds if k not in R.LIST_LIKE]
    if "1、" in kinds and "1." in kinds:
        kinds.remove("1、" if cand["1、"] < cand["1."] else "1.")
    use_pat = not a.no_detect and (len(styled) < 3 or a.detect)
    kinds = kinds[:a.max_level] if use_pat else []
    lv_of = {k: i + 1 for i, k in enumerate(kinds)}
    for x in items:
        if x["pat"] in lv_of:
            x["kind"], x["level"], x["styled"] = "h", lv_of[x["pat"]], False
    # 落款：最后一段是日期，前面一两段短的单位名、署名 → 右对齐
    tail = [x for x in items if x["kind"] not in ("toc", "cell", "empty", "keep", "image")]
    if tail and tail[-1]["kind"] == "body" and len(tail[-1]["s"]) <= 20 and re.search(R.DATE, tail[-1]["s"]):
        tail[-1]["kind"] = "sign"
        for x in tail[-3:-1][::-1]:
            if x["kind"] == "body" and len(x["s"]) <= 25 and x["s"][-1] not in R.HEAD_END_BAD:
                x["kind"] = "sign"
            else:
                break
        signs = [x for x in tail if x["kind"] == "sign"]
        signs[0]["sign1"] = True
    if not a.no_title:
        bodies = [x for x in items if x["kind"] not in ("toc", "cell", "empty", "keep")]
        if not any(x["kind"] == "title" for x in items) and len(bodies) >= 3:
            x = bodies[0]
            if x["kind"] in ("body",) and len(x["s"]) <= R.TITLE_MAX and x["s"][-1] not in R.HEAD_END_BAD:
                x["kind"] = "title"
    return items, kinds, styled


# ---------- 改格式 ----------
STYLE_ORDER = ("name aliases basedOn next link autoRedefine hidden uiPriority semiHidden unhideWhenUsed qFormat locked "
               "personal personalCompose personalReply rsid pPr rPr tblPr trPr tcPr tblStylePr").split()


def get_style(doc, name, outline=None):
    from docx.enum.style import WD_STYLE_TYPE
    try:
        st = doc.styles[name]
        new = False
    except KeyError:
        st = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        st.base_style = doc.styles.default(WD_STYLE_TYPE.PARAGRAPH)
        new = True
    el = st.element
    if new and outline is not None:
        put(el, mk("w:uiPriority", val=9), STYLE_ORDER)
        put(el, mk("w:qFormat"), STYLE_ORDER)
    if outline is not None:
        pp = first(el, "pPr", STYLE_ORDER)
        put(pp, mk("w:outlineLvl", val=outline), PPR)
    return st


def fonts_el(east, latin):
    return mk("w:rFonts", ascii=latin, hAnsi=latin, eastAsia=east, cs=latin)


def set_rfont(rp, east, latin, size=None, bold=None, black=False):
    put(rp, fonts_el(east, latin), RPR)
    if size:
        put(rp, mk("w:sz", val=int(round(size * 2))), RPR)
        put(rp, mk("w:szCs", val=int(round(size * 2))), RPR)
    if bold is not None:
        put(rp, mk("w:b", val=1 if bold else 0), RPR)
        put(rp, mk("w:bCs", val=1 if bold else 0), RPR)
    if black:
        put(rp, mk("w:color", val="000000"), RPR)


def fmt_para(p, line, rule, ind_chars=0, size=12.0, before=0, after=0, jc="both", style=None, keep_ind=False,
             keep_next=False, keep_jc=False):
    pp = ppr(p)
    if style is not None:
        put(pp, mk("w:pStyle", val=style), PPR)
    put(pp, mk("w:spacing", before=int(before * 20), after=int(after * 20), line=line, lineRule=rule), PPR)
    if not keep_ind:
        put(pp, mk("w:ind", left=0, leftChars=0, right=0, rightChars=0, firstLine=int(round(ind_chars * size * 20)),
                   firstLineChars=int(ind_chars * 100)), PPR)
    if not keep_jc:
        put(pp, mk("w:jc", val=jc), PPR)
    put(pp, mk("w:snapToGrid", val=0), PPR)
    drop(pp, "contextualSpacing")
    if keep_next:
        put(pp, mk("w:keepNext"), PPR)
    drop(pp.find(qn("w:rPr")), "rFonts", "sz", "szCs")


def clean_runs(p, heading=False, clear_color=False, size=None, east=None, latin=R.LATIN, bold=None):
    for r in own_runs(p):
        rp = r.find(qn("w:rPr"))
        if rp is None and not (size or east):
            continue
        rp = rpr_of(r)
        f = rp.find(qn("w:rFonts"))
        sym = f is not None and any(any(s in (v or "").lower() for s in SYMBOL_FONTS) for v in f.attrib.values())
        drop(rp, "sz", "szCs", "kern", "w", "spacing", "snapToGrid")
        if not sym:
            drop(rp, "rFonts")
        if heading:
            drop(rp, "b", "bCs", "color", "i", "iCs", "u", "highlight", "shd")
        if clear_color:
            drop(rp, "color", "highlight", "shd")
        if east and not sym:
            put(rp, fonts_el(east, latin), RPR)
        if size:
            put(rp, mk("w:sz", val=int(round(size * 2))), RPR)
            put(rp, mk("w:szCs", val=int(round(size * 2))), RPR)
        if bold is not None:
            put(rp, mk("w:b", val=1 if bold else 0), RPR)
        if not len(rp):
            r.remove(rp)


def strip_lead(p):
    n = 0
    for r in own_runs(p):
        for ch in list(r):
            nm = local(ch)
            if nm in ("rPr", "lastRenderedPageBreak"):
                continue
            if nm == "t":
                t = ch.text or ""
                s = t.lstrip(LEAD)
                n += len(t) - len(s)
                ch.text = s
                if s:
                    return n
                continue
            if nm == "tab":
                r.remove(ch)
                n += 1
                continue
            return n
    return n


def bold_prefix(p, n):
    """把段落开头 n 个字加粗（拆开跨界的那一段）"""
    got = 0
    for r in own_runs(p):
        ts = r.findall(qn("w:t"))
        text = "".join(t.text or "" for t in ts)
        if not text:
            continue
        if got + len(text) <= n or len(ts) != 1:
            put(rpr_of(r), mk("w:b"), RPR)
            got += len(text)
        else:
            k = n - got
            r2 = copy.deepcopy(r)
            ts[0].text = text[:k]
            r2.find(qn("w:t")).text = text[k:]
            for t in (ts[0], r2.find(qn("w:t"))):
                t.set(qn("xml:space"), "preserve")
            r.addnext(r2)
            put(rpr_of(r), mk("w:b"), RPR)
            got = n
        if got >= n:
            return


def split_breaks(p):
    """把段落里的手动换行（Shift+回车）拆成一段一段"""
    if p.find(qn("w:pPr") + "/" + qn("w:sectPr")) is not None:
        return 0
    brs = soft_breaks(p)
    for br in reversed(brs):
        r = br.getparent()
        kids = list(r)
        i = kids.index(br)
        r2 = copy.deepcopy(r)
        for ch in kids[i:]:
            r.remove(ch)
        for ch in list(r2)[:i + 1]:
            if local(ch) != "rPr":
                r2.remove(ch)
        np_ = mk("w:p")
        pp = p.find(qn("w:pPr"))
        if pp is not None:
            np_.append(copy.deepcopy(pp))
        if [c for c in r2 if local(c) != "rPr"]:
            np_.append(r2)
        for sib in list(r.itersiblings()):
            np_.append(sib)
        p.addnext(np_)
    return len(brs)


def setup(a):
    """预设 + 用户改的 → 一套参数"""
    if a.preset not in R.PRESETS:
        raise hk.UserError(f"没有「{a.preset}」这个预设：{'、'.join(R.PRESETS)}")
    P = dict(R.PRESETS[a.preset])
    o = {"font": a.font or P["font"], "size": pt(a.size or P["size"]), "h_font": a.h_font or P["h_font"],
         "indent": P["indent"] if a.indent is None else a.indent, "after": P["after"] if a.after is None else a.after}
    o["line"], o["rule"] = parse_line(a.line or P["line"])
    hs = [x.strip() for x in a.h_sizes.replace("，", ",").split(",")] if a.h_sizes else list(P["h"])
    while len(hs) < 3:
        hs.append(hs[-1])
    o["h"] = [pt(x) for x in hs[:3]]
    o["title"] = pt(a.title_size or P["title"])
    o["h1_align"] = "center" if a.h1_center else P["h1_align"]
    tsz = R.TABLE_SIZE_STEP.get(size_name(o["size"]))
    o["table"] = pt(a.table_size) if a.table_size else (float(R.SIZES[tsz]) if tsz else max(o["size"] - 1.5, 7.5))
    o["h_bold"] = o["h_font"] not in ("黑体", "SimHei")
    return o


def head_line(o, size):
    """标题行距：倍数照正文；固定值时按字号放大一些，免得大字被切"""
    if o["rule"] == "auto":
        return o["line"], "auto"
    return max(o["line"], int(size * 20 * 1.5)), o["rule"]


def apply(doc, sty, items, o, a, stat):
    from docx.enum.style import WD_STYLE_TYPE
    normal = doc.styles.default(WD_STYLE_TYPE.PARAGRAPH)
    nid = normal.style_id
    # 默认字体、正文样式
    dd = doc.styles.element.find(qn("w:docDefaults"))
    if dd is not None:
        rpd = first(first(dd, "rPrDefault", ["rPrDefault", "pPrDefault"]), "rPr", ["rPr"])
        set_rfont(rpd, o["font"], R.LATIN, o["size"])
    set_rfont(first(normal.element, "rPr", STYLE_ORDER), o["font"], R.LATIN, o["size"])
    hid = {}
    used = {sty.p_style(x["p"]) for x in items if x["kind"] == "h" and x.get("styled")}
    for lv in (1, 2, 3):
        st = get_style(doc, f"Heading {lv}", outline=lv - 1)
        hid[lv] = st.style_id
        el = st.element
        set_rfont(first(el, "rPr", STYLE_ORDER), o["h_font"], R.LATIN, o["h"][lv - 1], bold=o["h_bold"], black=True)
        rp = el.find(qn("w:rPr"))
        drop(rp, "i", "iCs", "u", "caps", "smallCaps")
        pp = first(el, "pPr", STYLE_ORDER)
        if hid[lv] not in used:
            drop(pp, "numPr")
        drop(pp, "pBdr")
        put(pp, mk("w:keepNext"), PPR)
    stat.update(h={1: 0, 2: 0, 3: 0}, body=0, cell=0, image=0, caption=0, list=0, title=0, empty=0, lead=0, item=0, sign=0, kept=0)
    for x in items:
        p, k = x["p"], x["kind"]
        if k in ("toc", "keep"):
            continue
        if k in ("title", "h", "body", "item", "list", "caption", "sign"):
            stat["lead"] += strip_lead(p)
        if x.get("demote"):
            npr = sty.find_p(p, qn("w:numPr"))
            pp = ppr(p)
            if npr is not None and pp.find(qn("w:numPr")) is None:
                put(pp, copy.deepcopy(npr), PPR)
            put(pp, mk("w:pStyle", val=nid), PPR)
            drop(pp, "outlineLvl")
            stat["demote"] = stat.get("demote", 0) + 1
        if k == "empty":
            par = p.getparent()
            if not a.keep_empty and len(par.findall(qn("w:p"))) > 1:
                par.remove(p)
                stat["empty"] += 1
            continue
        if k == "title":
            ln, rl = head_line(o, o["title"])
            fmt_para(p, ln, rl, 0, o["title"], before=0, after=12, jc="center", style=nid)
            clean_runs(p, heading=True, clear_color=True, size=o["title"], east=o["h_font"], bold=o["h_bold"])
            stat["title"] += 1
        elif k == "h":
            lv = x["level"]
            size = o["h"][min(lv, 3) - 1]
            ln, rl = head_line(o, size)
            before, after = {1: (12, 6), 2: (6, 3)}.get(lv, (6, 0))
            jc = o["h1_align"] if lv == 1 else "left"
            style = hid[lv] if lv <= 3 else None
            fmt_para(p, ln, rl, 0, size, before=before, after=after, jc=jc, style=style, keep_next=True)
            clean_runs(p, heading=True, clear_color=a.clear_color)
            if lv > 3:
                clean_runs(p, size=size, east=o["h_font"])
            stat["h"][min(lv, 3)] = stat["h"].get(min(lv, 3), 0) + 1
        elif k == "sign":
            jc = sty.find_p(p, qn("w:jc"))
            jv = jc.get(qn("w:val")) if jc is not None else None
            fmt_para(p, o["line"], o["rule"], 0, o["size"], jc="center" if jv == "center" else "right",
                     before=12 if x.get("sign1") else 0)
            clean_runs(p, clear_color=a.clear_color)
            stat["sign"] += 1
        elif k in ("body", "item"):
            st = nid if sty.p_style(p) != nid and not sty.has_num(p) else None
            jc = sty.find_p(p, qn("w:jc"))
            jv = jc.get(qn("w:val")) if jc is not None else None
            if jv in ("center", "right", "end") and len(x["s"]) <= 40:
                fmt_para(p, o["line"], o["rule"], 0, o["size"], after=o["after"], style=st, keep_jc=True)
                stat["kept"] += 1
            else:
                fmt_para(p, o["line"], o["rule"], o["indent"], o["size"], after=o["after"], style=st)
            clean_runs(p, clear_color=a.clear_color)
            if k == "item":
                m = re.match(R.CONTRACT_ITEM, own_text(p).lstrip(LEAD))
                bold_prefix(p, len(m.group(0)))
                stat["item"] += 1
            stat["body"] += 1
        elif k == "list":
            fmt_para(p, o["line"], o["rule"], size=o["size"], after=o["after"], keep_ind=True)
            clean_runs(p, clear_color=a.clear_color)
            stat["list"] += 1
        elif k == "caption":
            fmt_para(p, 240, "auto", 0, o["table"], before=3, after=6, jc="center")
            clean_runs(p, clear_color=a.clear_color, size=o["table"])
            stat["caption"] += 1
        elif k in ("image", "math"):
            fmt_para(p, 240, "auto", 0, o["size"], before=3, after=3, jc="center", keep_jc=(k == "math"))
            stat["image"] += 1
        elif k == "cell":
            fmt_para(p, 240, "auto", 0, o["table"], keep_jc=True)
            clean_runs(p, clear_color=a.clear_color, size=o["table"])
            stat["cell"] += 1


# ---------- 目录、页码、页边距 ----------
def run_el(text=None, east=None, size=None, bold=None):
    r = mk("w:r")
    if east or size:
        rp = mk("w:rPr")
        set_rfont(rp, east or "宋体", R.LATIN, size, bold)
        r.append(rp)
    if text is not None:
        t = mk("w:t")
        t.set(qn("xml:space"), "preserve")
        t.text = text
        r.append(t)
    return r


def field(instr, shown, east, size):
    a_ = run_el(east=east, size=size)
    a_.append(mk("w:fldChar", fldCharType="begin"))
    b = run_el(east=east, size=size)
    it = mk("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = f" {instr} "
    b.append(it)
    c = run_el(east=east, size=size)
    c.append(mk("w:fldChar", fldCharType="separate"))
    d = run_el(shown, east, size)
    e = run_el(east=east, size=size)
    e.append(mk("w:fldChar", fldCharType="end"))
    return [a_, b, c, d, e]


def has_page_field(el):
    return any("PAGE" in (x.text or "").upper() for x in el.iter(qn("w:instrText"))) or \
        any("PAGE" in (x.get(qn("w:instr")) or "").upper() for x in el.iter(qn("w:fldSimple")))


def add_page_numbers(doc, style, o):
    added, had, cover = 0, 0, False
    size = 9.0
    for i, sec in enumerate(doc.sections):
        ft = sec.footer
        if i > 0 and ft.is_linked_to_previous:
            continue
        if sec.different_first_page_header_footer and i == 0:
            cover = True
        if not ft.is_linked_to_previous and has_page_field(ft._element):
            had += 1
            continue
        ps = ft.paragraphs
        p = ps[0] if len(ps) == 1 and not ps[0].text.strip() and not has_obj(ps[0]._p) else ft.add_paragraph()
        pe = p._p
        fmt_para(pe, 240, "auto", 0, size, jc="center")
        if style == "横线":
            parts = [run_el("- ", o["font"], size)] + field("PAGE", "1", o["font"], size) + [run_el(" -", o["font"], size)]
        elif style == "第几页":
            parts = ([run_el("第 ", o["font"], size)] + field("PAGE", "1", o["font"], size) +
                     [run_el(" 页 共 ", o["font"], size)] + field("NUMPAGES", "1", o["font"], size) +
                     [run_el(" 页", o["font"], size)])
        else:
            parts = field("PAGE", "1", o["font"], size)
        for r in parts:
            pe.append(r)
        added += 1
    return added, had, cover


def insert_toc(doc, items, o):
    body = doc.element.body
    if toc_paras(body):
        return -1
    heads = [x for x in items if x["kind"] == "h" and x["level"] <= 3]
    if not heads:
        return 0
    th = get_style(doc, "TOC Heading")
    tids = [get_style(doc, f"toc {i}").style_id for i in (1, 2, 3)]
    ph = mk("w:p")
    fmt_para(ph, 240, "auto", 0, 16, before=0, after=12, jc="center", style=th.style_id)
    ph.append(run_el("目录", o["h_font"], 16, o["h_bold"]))
    paras = []
    for x in heads:
        p = mk("w:p")
        lv = x["level"]
        fmt_para(p, o["line"] if o["rule"] == "auto" else 360, "auto", 0, o["size"], jc="left", style=tids[lv - 1])
        put(ppr(p), mk("w:ind", left=int((lv - 1) * 2 * o["size"] * 20), leftChars=(lv - 1) * 200, firstLine=0,
                       firstLineChars=0), PPR)
        p.append(run_el(x["s"], o["font"], o["size"], lv == 1))
        paras.append(p)
    lead = field('TOC \\o "1-3" \\h \\z \\u', "", o["font"], o["size"])
    for r in reversed(lead[:3]):
        pp = paras[0].find(qn("w:pPr"))
        pp.addnext(r)
    paras[-1].append(lead[4])
    br = run_el()
    br.append(mk("w:br", type="page"))
    paras[-1].append(br)
    for el in reversed([ph] + paras):
        body.insert(0, el)
    put(doc.settings.element, mk("w:updateFields", val="true"), ["updateFields"] + SETTINGS_AFTER_UPDATE)
    return len(heads)


def set_margin(doc, s):
    from docx.shared import Cm
    v = [float(x) for x in re.split(r"[,，/ ]+", s.strip()) if x]
    if len(v) == 2:
        t = b = v[0]
        l_ = r = v[1]
    elif len(v) == 4:
        t, b, l_, r = v
    else:
        raise hk.UserError("--margin 写「上下,左右」或「上,下,左,右」，单位厘米，比如 2.54,3.17")
    for sec in doc.sections:
        sec.top_margin, sec.bottom_margin, sec.left_margin, sec.right_margin = Cm(t), Cm(b), Cm(l_), Cm(r)


# ---------- 核对 ----------
def body_text(doc):
    body = doc.element.body
    sty = Styles(doc)
    tocs = toc_paras(body)
    out = []
    for p in body.iter(qn("w:p")):
        if p in tocs or sty.name(sty.p_style(p)).lower() == "toc heading":
            continue
        out.append(own_text(p))
    return squash("".join(out))


def counts(doc):
    b = doc.element.body
    return {"图片": len(b.xpath(".//w:drawing | .//w:pict")), "表格": len(b.xpath(".//w:tbl")),
            "脚注": len(b.xpath(".//w:footnoteReference")), "尾注": len(b.xpath(".//w:endnoteReference")),
            "批注": len(b.xpath(".//w:commentReference")), "公式": len(b.xpath(".//*[local-name()='oMath']"))}


def compare(t1, c1, t2, c2):
    """返回 (没问题?, 说明)"""
    msgs = []
    ok = t1 == t2
    if not ok:
        i = next((k for k in range(min(len(t1), len(t2))) if t1[k] != t2[k]), min(len(t1), len(t2)))
        msgs.append(f"文字对不上：原来 {len(t1)} 字、现在 {len(t2)} 字，第 {i + 1} 个字开始不同"
                    f"\n    原来：…{t1[max(0, i - 15):i + 15]}…\n    现在：…{t2[max(0, i - 15):i + 15]}…")
    for k in c1:
        if c1[k] != c2[k]:
            ok = False
            msgs.append(f"{k}数量对不上：原来 {c1[k]}，现在 {c2[k]}")
    if ok:
        unit = {"图片": "张", "表格": "个", "脚注": "个", "尾注": "个", "批注": "条", "公式": "个"}
        extra = "、".join(f"{k} {v} {unit[k]}" for k, v in c1.items() if v)
        msgs.append(f"文字一字没改（去掉空白后 {len(t1)} 字，逐字一致）" + (f"；{extra} 都在" if extra else ""))
    return ok, msgs


# ---------- 命令 ----------
def describe(doc, sty, items, kinds):
    """看文档现在的格式，返回要提醒的事"""
    sec = doc.sections[0]
    W_, H_ = (sec.page_width or 0) / 360000, (sec.page_height or 0) / 360000
    paper = "A4" if abs(min(W_, H_) - 21) < 0.3 and abs(max(W_, H_) - 29.7) < 0.3 else f"{W_:.1f}×{H_:.1f} cm"
    ori = "横向" if W_ > H_ else "纵向"
    mg = f"上 {sec.top_margin / 360000:.2f}、下 {sec.bottom_margin / 360000:.2f}、左 {sec.left_margin / 360000:.2f}、右 {sec.right_margin / 360000:.2f} cm" \
        if sec.top_margin is not None else "默认"
    print(f"纸张：{paper} {ori}，页边距 {mg}" + (f"；{len(doc.sections)} 节" if len(doc.sections) > 1 else ""))
    kc = Counter(x["kind"] for x in items)
    hs = [x for x in items if x["kind"] == "h"]
    print(f"段落：正文 {kc['body'] + kc['item'] + kc['list']} 段、标题 {len(hs)} 个、表格 {len(doc.element.body.xpath('.//w:tbl'))} 个"
          f"（{kc['cell']} 格段落）、图片 {kc['image']} 处、图表题注 {kc['caption']} 个、空段 {kc['empty']} 个")
    tips = []
    fonts, lines, ind = Counter(), Counter(), Counter()
    for x in items:
        if x["kind"] not in ("body", "item", "list"):
            continue
        p = x["p"]
        for r in own_runs(p):
            n = len(squash("".join(t.text or "" for t in r.findall(qn("w:t")))))
            if n:
                fonts[(font_label(sty, p, r), size_of(sty, p, r))] += n
        sp = sty.find_p(p, qn("w:spacing"))
        ln = sp.get(qn("w:line")) if sp is not None else None
        lines[line_label(int(ln) if ln else None, sp.get(qn("w:lineRule")) if sp is not None else None)] += 1
        if x["text"][:1] in LEAD and x["text"].strip(LEAD):
            ind["用空格、Tab 顶出来"] += 1
        else:
            el = sty.find_p(p, qn("w:ind"))
            v = 0
            if el is not None:
                v = int(el.get(qn("w:firstLineChars")) or 0) or int(el.get(qn("w:firstLine")) or 0)
            ind["首行缩进" if v > 0 else "没缩进"] += 1
    tot = sum(fonts.values()) or 1
    if fonts:
        top = fonts.most_common(4)
        print("正文字体字号（按字数）：" + "、".join(f"{f} {size_name(s)} {n * 100 // tot}%" for (f, s), n in top)
              + ("…" if len(fonts) > 4 else ""))
        if len(fonts) > 1:
            tips.append(f"正文混了 {len(fonts)} 种字体字号")
    if lines:
        print("正文行距：" + "、".join(f"{k} {v} 段" for k, v in lines.most_common()))
        if len(lines) > 1:
            tips.append("行距不统一")
    if ind:
        print("首行缩进：" + "、".join(f"{k} {v} 段" for k, v in ind.most_common()))
        if ind.get("用空格、Tab 顶出来"):
            tips.append(f"{ind['用空格、Tab 顶出来']} 段用空格顶出缩进（换字号就歪）")
    styled = [x for x in hs if x.get("styled")]
    print(f"标题：用了标题样式 {len(styled)} 个，按编号认出来的 {len(hs) - len(styled)} 个"
          + (f"（编号：{'、'.join(f'{i + 1} 级「{k}」' for i, k in enumerate(kinds))}）" if kinds else ""))
    if hs and len(styled) < len(hs):
        tips.append(f"{len(hs) - len(styled)} 个标题没设标题样式（导航窗格、自动目录里看不到）")
    for x in hs[:40]:
        print(f"  {'  ' * (min(x['level'], 3) - 1)}{x['level']} 级  {x['s'][:30]}")
    if len(hs) > 40:
        print(f"  …共 {len(hs)} 个")
    tl = next((x for x in items if x["kind"] == "title"), None)
    if tl:
        print(f"大标题：{tl['s'][:30]}")
    nb = sum(len(soft_breaks(x["p"])) for x in items if x["kind"] in ("body", "item", "list"))
    if nb:
        np_ = sum(1 for x in items if x["kind"] in ("body", "item", "list") and soft_breaks(x["p"]))
        print(f"手动换行（Shift+回车）：{nb} 处，在 {np_} 段里")
        tips.append(f"{nb} 处手动换行，换行后的那行不会首行缩进（加 --split-breaks 拆成正常段落；诗歌、地址、落款别拆）")
    if kc["empty"]:
        tips.append(f"{kc['empty']} 个空段（靠回车空行拉开距离，换页就乱）")
    pages = any(has_page_field(s.footer._element) for s in doc.sections if not s.footer.is_linked_to_previous)
    print(f"页码：{'有' if pages else '没有'}；目录：{'有' if toc_paras(doc.element.body) else '没有'}")
    if not pages:
        tips.append("没有页码")
    return tips


def cmd_scan(a):
    doc, f = open_doc(a.file)
    sty = Styles(doc)
    a.preset = a.preset or "通用"
    items, kinds, styled = classify(doc, sty, a)
    print(f"文档：{f.name}")
    tips = describe(doc, sty, items, kinds)
    if tips:
        print("\n要处理的：")
        for t in tips:
            print(f"  △ {t}")
    else:
        print("\n格式基本统一。")
    print(f'\n排版：format "{f}"（默认「通用」：宋体小四、1.5 倍、首行缩进 2 字；--preset 换预设，--toc 加目录）')
    return 0


def cmd_format(a):
    doc, f = open_doc(a.file)
    t0, c0 = body_text(doc), counts(doc)
    o = setup(a)
    nb = 0
    sty = Styles(doc)
    if a.split_breaks:
        for p in list(doc.element.body.iter(qn("w:p"))):
            if place(p) == "body" and p not in toc_paras(doc.element.body) and sty.heading_level(p) is None:
                nb += split_breaks(p)
    sty = Styles(doc)
    items, kinds, styled = classify(doc, sty, a)
    stat = {}
    apply(doc, sty, items, o, a, stat)
    ntoc = insert_toc(doc, items, o) if a.toc else None
    pn = add_page_numbers(doc, a.page_num, o) if a.page_num != "不加" else None
    if a.margin:
        set_margin(doc, a.margin)
    t1, c1 = body_text(doc), counts(doc)
    ok, msgs = compare(t0, c0, t1, c1)
    if not ok:
        print("排完核对没通过，没有保存（这是本技能的问题，原文件没动）：")
        for m in msgs:
            print("  × " + m)
        return 1
    out = Path(a.out).expanduser() if a.out else hk.new_path(f.with_name(f"{f.stem}-排版.docx"))
    doc.save(str(out))
    import docx
    d2 = docx.Document(str(out))
    ok, msgs = compare(t0, c0, body_text(d2), counts(d2))
    P = R.PRESETS[a.preset]
    print(f"「{a.preset}」：正文 {o['font']} {size_name(o['size'])}、{line_label(o['line'], o['rule'])}行距、"
          f"首行缩进 {o['indent']:g} 字" + (f"、段后 {o['after']:g} 磅" if o["after"] else "")
          + f"；标题 {o['h_font']} {'/'.join(size_name(x) for x in o['h'])}；表格 {size_name(o['table'])}")
    h = stat["h"]
    print(f"标题：1 级 {h.get(1, 0)} 个、2 级 {h.get(2, 0)} 个、3 级 {h.get(3, 0)} 个"
          + (f"（按编号认：{'、'.join(f'{i + 1} 级「{k}」' for i, k in enumerate(kinds))}）" if kinds else "")
          + ("；大标题 1 个" if stat["title"] else ""))
    print(f"正文 {stat['body']} 段" + (f"（其中合同条款 {stat['item']} 条，「第×条」加黑）" if stat["item"] else "")
          + (f"、列表 {stat['list']} 段" if stat["list"] else "") + (f"、表格里 {stat['cell']} 段" if stat["cell"] else "")
          + (f"、图片 {stat['image']} 处" if stat["image"] else "") + (f"、题注 {stat['caption']} 个" if stat["caption"] else "")
          + (f"、落款 {stat['sign']} 段（右对齐）" if stat["sign"] else "")
          + (f"；{stat['kept']} 段原来居中或右对齐的短句保持原样" if stat["kept"] else ""))
    done = []
    if stat["empty"]:
        done.append(f"删了 {stat['empty']} 个空段")
    if stat.get("demote"):
        done.append(f"{stat['demote']} 段设了标题样式或大纲级别，其实是正文、列表，改回正文")
    if stat["lead"]:
        done.append(f"去掉段首空格 {stat['lead']} 个（改成首行缩进）")
    if nb:
        done.append(f"手动换行拆成段落 {nb} 处")
    if ntoc == -1:
        done.append("原来就有目录，没再加（打开后右键目录「更新域」）")
    elif ntoc == 0:
        done.append("没有标题，目录没加")
    elif ntoc:
        done.append(f"加了目录（{ntoc} 条）：Word 打开时问「是否更新域」点「是」就有页码；WPS 右键目录「更新域」")
    if pn:
        added, had, cover = pn
        if added:
            done.append(f"加了页码（{a.page_num}，页脚居中）" + ("；第一页设了「首页不同」，封面不显示页码" if cover else ""))
        elif had:
            done.append("原来就有页码，没动")
    if a.margin:
        done.append(f"页边距改成 {a.margin} 厘米")
    for d in done:
        print("· " + d)
    print(("核对：" if ok else "× 核对：") + "；".join(msgs))
    print(f"\n排好的：{out}（原文件没动）")
    if not ok:
        return 1
    return 0


def cmd_verify(a):
    d1, f1 = open_doc(a.old)
    d2, f2 = open_doc(a.new)
    ok, msgs = compare(body_text(d1), counts(d1), body_text(d2), counts(d2))
    print(f"{f1.name} → {f2.name}")
    for m in msgs:
        print(("  · " if ok else "  × ") + m)
    return 0 if ok else 1


def cmd_presets(a):
    for k, v in R.PRESETS.items():
        print(f"{k}：{v['desc']}")
    print("\n字号：" + "、".join(f"{k} {v:g}" for k, v in R.SIZES.items()) + "（磅）")
    print("单独改：--font 仿宋 --size 四号 --line 28磅 --indent 0 --h-font 楷体 --h-sizes 三号,四号,小四 --h1-center")
    return 0


def cmd_sample(a):
    import docx
    from docx.shared import Pt, RGBColor
    folder = Path(a.out or "Word排版示例").expanduser()
    folder.mkdir(parents=True, exist_ok=True)
    d = docx.Document()
    from docx.shared import Cm
    sec = d.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)

    def para(text, font="宋体", size=10.5, bold=False, color=None, spacing=None):
        p = d.add_paragraph()
        r = p.add_run(text)
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.name = font
        r._r.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        if color:
            r.font.color.rgb = RGBColor.from_string(color)
        if spacing:
            p.paragraph_format.line_spacing = spacing
        return p

    para("2026年社区读书节活动总结", "微软雅黑", 16, True)
    para("")
    para("　　为丰富居民文化生活，社区于11月举办了第三届读书节。活动为期两周，共开展六场主题活动，参与居民超过800人次，"
         "现将有关情况总结如下。", "宋体", 12)
    para("一、活动基本情况", "宋体", 12, True)
    para("    本届读书节以“书香满社区”为主题，分为亲子共读、好书交换、作家见面会三个板块。", "微软雅黑", 10.5, spacing=1.0)
    para("（一）亲子共读", "宋体", 12, True)
    p = para("共组织亲子家庭126组参加，志愿者讲读绘本32本。", "Calibri", 11)
    p.add_run().add_break()
    p.add_run("家长普遍反映孩子阅读兴趣明显提高，希望每月固定开展一次。")
    para("（二）好书交换", "宋体", 12, True)
    para("居民带来图书1,540册，成功交换1,102册，交换率71.6%。", "宋体", 12, color="C00000")
    para("")
    para("")
    para("二、存在的问题", "黑体", 14)
    para("1. 宣传时间偏短，部分上班族得知消息较晚。", "宋体", 12)
    para("2. 场地容量有限，作家见面会有居民站着听完。", "宋体", 12)
    para("三、下一步打算", "宋体", 12, True)
    para("\t明年计划把读书节延长到一个月，并与辖区学校联合开展“小小图书管理员”活动，具体安排见下表。", "宋体", 12)
    para("表1 2027年读书节安排", "宋体", 10.5)
    t = d.add_table(rows=3, cols=3)
    t.style = "Table Grid"
    for i, row in enumerate([("时间", "活动", "负责人"), ("4月", "亲子共读月", "王老师"), ("10月", "作家见面会", "社区办")]):
        for j, v in enumerate(row):
            t.cell(i, j).text = v
    para("")
    para("幸福里社区居委会", "宋体", 12)
    para("2026年12月1日", "宋体", 12)
    f = folder / "示例-读书节总结.docx"
    d.save(str(f))
    print(f"示例文档：{f}（字体字号混用、空格缩进、空行、手动换行、标题没设样式，故意弄乱的）")
    print(f'先看：scan "{f}"')
    print(f'再排：format "{f}" --toc --split-breaks')
    return 0


def doctor():
    import docx
    import lxml
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '')}，lxml {lxml.__version__}")
    print("只读写 .docx（.doc、.wps 先另存为 .docx）；字体用电脑上 Word / WPS 里的，不用装。")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def add_fmt(c):
    c.add_argument("--preset", default="通用", help="、".join(R.PRESETS))
    c.add_argument("--font", help="正文字体，比如 宋体、仿宋、微软雅黑")
    c.add_argument("--size", help="正文字号：小四、五号、四号，或 12（磅）")
    c.add_argument("--line", help="行距：1.5（倍）、2、28磅（固定值）")
    c.add_argument("--indent", type=float, help="首行缩进几个字，0 不缩进")
    c.add_argument("--after", type=float, help="段后空几磅")
    c.add_argument("--h-font", help="标题字体")
    c.add_argument("--h-sizes", help="1～3 级标题字号，逗号隔开：三号,四号,小四")
    c.add_argument("--title-size", help="大标题字号")
    c.add_argument("--table-size", help="表格字号，默认比正文小一号")
    c.add_argument("--h1-center", action="store_true", help="1 级标题居中")
    c.add_argument("--max-level", type=int, default=3, choices=[1, 2, 3], help="按编号认标题最多认几级")
    c.add_argument("--no-detect", action="store_true", help="不按编号认标题，只认已经设了标题样式的")
    c.add_argument("--detect", action="store_true", help="已经有标题样式也按编号再认一遍")
    c.add_argument("--no-title", action="store_true", help="第一段不当大标题")


def main(argv=None):
    p = argparse.ArgumentParser(prog="wf.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("scan", help="看文档现在的格式哪里不统一")
    c.add_argument("file")
    add_fmt(c)
    c = s.add_parser("format", help="一键排版，另存一份")
    c.add_argument("file")
    add_fmt(c)
    c.add_argument("--toc", action="store_true", help="在最前面加一页目录")
    c.add_argument("--page-num", default="数字", choices=["数字", "横线", "第几页", "不加"], help="页码样式，默认 数字")
    c.add_argument("--margin", help="页边距（厘米）：上下,左右 或 上,下,左,右")
    c.add_argument("--split-breaks", action="store_true", help="手动换行（Shift+回车）拆成段落")
    c.add_argument("--keep-empty", action="store_true", help="不删空段")
    c.add_argument("--clear-color", action="store_true", help="去掉正文里的文字颜色和底纹")
    c.add_argument("--out", help="另存到哪")
    c = s.add_parser("verify", help="逐字核对两份 Word 的文字一样不一样")
    c.add_argument("old")
    c.add_argument("new")
    s.add_parser("presets", help="看预设和字号")
    c = s.add_parser("sample", help="出一份故意弄乱的示例文档")
    c.add_argument("--out")
    return hk.run(p, {"scan": cmd_scan, "format": cmd_format, "verify": cmd_verify, "presets": cmd_presets,
                      "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
