"""按 GB/T 9704—2012 生成排好的公文 docx：页面与版心、22 行 × 28 字网格、各要素字体字号、署名与成文日期位置、页码、版记。"""
from __future__ import annotations

import re

from lxml import etree

from docxlib import PPR_ORDER, RPR_ORDER, SECT_ORDER, W, field_runs, make, new_run, put, wval
from gwparse import clean, width

# ----------------------------------------------------------------------
# 版面数值（缇，1 毫米 ≈ 56.7 缇；依据见 references/gbt9704.md）
# ----------------------------------------------------------------------

MM = 1440 / 25.4
PAGE_W, PAGE_H = 11906, 16838            # A4 210 × 297 mm
TOP, LEFT = round(37 * MM), round(28 * MM)  # 天头 37 mm，订口 28 mm
TEXT_W, TEXT_H = round(156 * MM), round(225 * MM)  # 版心 156 × 225 mm
RIGHT = PAGE_W - LEFT - TEXT_W           # 26 mm
BOTTOM = PAGE_H - TOP - TEXT_H           # 35 mm
LINES, CHARS = 22, 28
LINE = TEXT_H // LINES                   # 579 缇 ≈ 28.95 磅
CHAR = TEXT_W / CHARS                    # ≈ 315.9 缇 ≈ 15.79 磅
SZ_TITLE, SZ_BODY, SZ_SMALL = 44, 32, 28  # 2 号、3 号、4 号（半磅）
CHAR_SPACE = round((CHAR / 20 - SZ_BODY / 2) * 4096)
FOOTER = round(24.5 * MM)                # 页码一字线约在版心下边缘下 7 mm（LibreOffice 实测，见 references/gbt9704.md）
HEADER = round(15 * MM)
SMALL_CHAR = SZ_SMALL * 10               # 4 号字一个字宽 280 缇

FONT_PRESETS = {
    "标准": {"标题": "方正小标宋简体", "正文": "仿宋_GB2312", "一级标题": "黑体", "二级标题": "楷体_GB2312",
           "西文和数字": "Times New Roman", "页码": "宋体", "标题加粗": False},
    "替代": {"标题": "宋体", "正文": "仿宋", "一级标题": "黑体", "二级标题": "楷体",
           "西文和数字": "Times New Roman", "页码": "宋体", "标题加粗": True},
}


def ch(n):
    return round(n * CHAR)


# ----------------------------------------------------------------------
# 样式
# ----------------------------------------------------------------------

def rpr(cn=None, en=None, sz=None, bold=None):
    r = etree.Element(W("rPr"))
    if cn or en:
        f = make("w:rFonts")
        if en:
            for a in ("ascii", "hAnsi", "cs"):
                f.set(W(a), en)
        if cn:
            f.set(W("eastAsia"), cn)
        put(r, f, RPR_ORDER)
    if bold is not None:
        put(r, make("w:b", val="1" if bold else "0"), RPR_ORDER)
        put(r, make("w:bCs", val="1" if bold else "0"), RPR_ORDER)
    if sz:
        put(r, make("w:sz", val=str(sz)), RPR_ORDER)
        put(r, make("w:szCs", val=str(sz)), RPR_ORDER)
    return r


def ppr(jc="both", first=0.0, left=0.0, right=0.0, hanging=0.0, snap=True, line=LINE, outline=None,
        keep_next=False, unit=None, tabs=None):
    """缩进以字为单位（unit 为一个字的缇数，默认按版心网格 28 字算）。"""
    unit = unit or CHAR
    p = etree.Element(W("pPr"))
    if keep_next:
        put(p, make("w:keepNext"), PPR_ORDER)
    put(p, make("w:widowControl", val="0"), PPR_ORDER)
    if tabs:
        t = make("w:tabs")
        for kind, pos in tabs:
            t.append(make("w:tab", val=kind, pos=str(pos)))
        put(p, t, PPR_ORDER)
    if not snap:
        put(p, make("w:snapToGrid", val="0"), PPR_ORDER)
    put(p, make("w:spacing", before="0", after="0", line=str(line or 240), lineRule="exact" if line else "auto"), PPR_ORDER)
    ind = make("w:ind", left=str(round(left * unit)), right=str(round(right * unit)))
    if unit == CHAR:
        ind.set(W("leftChars"), str(round(left * 100)))
        ind.set(W("rightChars"), str(round(right * 100)))
    if hanging:
        ind.set(W("hanging"), str(round(hanging * unit)))
        if unit == CHAR:
            ind.set(W("hangingChars"), str(round(hanging * 100)))
    else:
        ind.set(W("firstLine"), str(round(first * unit)))
        if unit == CHAR:
            ind.set(W("firstLineChars"), str(round(first * 100)))
    put(p, ind, PPR_ORDER)
    put(p, make("w:jc", val=jc), PPR_ORDER)
    if outline is not None:
        put(p, make("w:outlineLvl", val=str(outline)), PPR_ORDER)
    return p


STYLE_NAMES = {"GwBody": "公文-正文", "GwTitle": "公文-标题", "GwH1": "公文-一级标题", "GwH2": "公文-二级标题",
               "GwRecipient": "公文-主送机关", "GwAttachNote": "公文-附件说明", "GwSign": "公文-署名",
               "GwDate": "公文-成文日期", "GwAttachHead": "公文-附件标识", "GwMark": "公文-份号密级",
               "GwDocNo": "公文-发文字号", "GwTable": "公文-表格", "GwFooter": "公文-页码", "GwRecord": "公文-版记",
               "GwBlank": "公文-空行", "GwCenter": "公文-居中"}


def add_style(styles_el, sid, p, r):
    old = styles_el.find(f"{W('style')}[@{W('styleId')}='{sid}']")
    if old is not None:
        styles_el.remove(old)
    s = make("w:style", type="paragraph", customStyle="1", styleId=sid)
    s.append(make("w:name", val=STYLE_NAMES[sid]))
    s.append(make("w:next", val="GwBody"))
    s.append(make("w:qFormat"))
    s.append(p)
    s.append(r)
    styles_el.append(s)


def build_styles(doc, F):
    st = doc.styles.element
    en = F["西文和数字"]
    # 文档默认：3 号仿宋（字符网格按默认字号计算，必须是 3 号）
    dd = st.find(W("docDefaults"))
    if dd is None:
        dd = make("w:docDefaults")
        st.insert(0, dd)
    rd = dd.find(W("rPrDefault"))
    if rd is None:
        rd = make("w:rPrDefault")
        dd.insert(0, rd)
    for c in list(rd):
        rd.remove(c)
    r0 = rpr(F["正文"], en, SZ_BODY)
    r0.append(make("w:lang", val="en-US", eastAsia="zh-CN", bidi="ar-SA"))
    rd.append(r0)
    pd = dd.find(W("pPrDefault"))
    if pd is None:
        pd = make("w:pPrDefault")
        rd.addnext(pd)
    for c in list(pd):
        pd.remove(c)
    p0 = make("w:pPr")
    p0.append(make("w:spacing", before="0", after="0", line="240", lineRule="auto"))
    pd.append(p0)
    body = lambda **kw: rpr(F["正文"], en, SZ_BODY, **kw)
    # 默认段落样式也写明 3 号：Word 按它计算「每行 28 字」的字符网格
    normal = next((x for x in st.iterchildren(W("style")) if x.get(W("type")) == "paragraph" and x.get(W("default")) in ("1", "true")), None)
    if normal is not None:
        for old in normal.findall(W("rPr")):
            normal.remove(old)
        normal.append(body())
    add_style(st, "GwBody", ppr(first=2), body(bold=False))
    add_style(st, "GwBlank", ppr(), body(bold=False))
    add_style(st, "GwTitle", ppr(jc="center", snap=False, keep_next=True),
              rpr(F["标题"], en, SZ_TITLE, bold=bool(F.get("标题加粗"))))
    add_style(st, "GwH1", ppr(first=2, outline=0, keep_next=True), rpr(F["一级标题"], en, SZ_BODY, bold=False))
    add_style(st, "GwH2", ppr(first=2, outline=1, keep_next=True), rpr(F["二级标题"], en, SZ_BODY, bold=False))
    add_style(st, "GwRecipient", ppr(), body(bold=False))
    add_style(st, "GwAttachNote", ppr(first=2), body(bold=False))
    add_style(st, "GwSign", ppr(jc="right"), body(bold=False))
    add_style(st, "GwDate", ppr(jc="right"), body(bold=False))
    add_style(st, "GwAttachHead", ppr(jc="left"), rpr(F["一级标题"], en, SZ_BODY, bold=False))
    add_style(st, "GwMark", ppr(jc="left"), rpr(F["一级标题"], en, SZ_BODY, bold=False))
    add_style(st, "GwDocNo", ppr(jc="center"), body(bold=False))
    add_style(st, "GwCenter", ppr(jc="center"), body(bold=False))
    add_style(st, "GwTable", ppr(jc="left", snap=False, line=0), body())
    add_style(st, "GwFooter", ppr(jc="right", snap=False, line=0, unit=SMALL_CHAR),
              rpr(F["页码"], F["页码"], SZ_SMALL, bold=False))
    add_style(st, "GwRecord", ppr(jc="left", snap=False, unit=SMALL_CHAR), rpr(F["正文"], en, SZ_SMALL, bold=False))


# ----------------------------------------------------------------------
# 段落
# ----------------------------------------------------------------------

def para(style, segs=(), p_over=None):
    """segs：[(文字, rPr 或 None)]；文字里的制表符单独成块。"""
    p = make("w:p")
    pp = p_over if p_over is not None else make("w:pPr")
    put(pp, make("w:pStyle", val=style), PPR_ORDER)
    p.append(pp)
    for text, rp in segs:
        for k, piece in enumerate(text.split("\t")):
            if k:
                p.append(new_run("\t", rp))
            if piece:
                p.append(new_run(piece, rp))
    return p


def ind_only(left=0.0, right=0.0, first=0.0, hanging=0.0, jc=None, unit=None):
    """只带缩进（和对齐）的段落属性，覆盖样式里的同名设置。"""
    p = ppr(first=first, left=left, right=right, hanging=hanging, unit=unit)
    keep = [p.find(W("ind"))] + ([p.find(W("jc"))] if jc else [])
    out = make("w:pPr")
    for k in keep:
        if jc and k.tag == W("jc"):
            k.set(W("val"), jc)
        put(out, k, PPR_ORDER)
    return out


class Log:
    def __init__(self):
        self.changes = []
        self.blank = 0

    def add(self, s):
        if s not in self.changes:
            self.changes.append(s)


# ----------------------------------------------------------------------
# 表格
# ----------------------------------------------------------------------

def _borders(sz="4"):
    b = make("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b.append(make(f"w:{side}", val="single", sz=sz, space="0", color="auto"))
    return b


TBL_ORDER = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize", "tblW", "jc",
             "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption",
             "tblDescription"]


def adopt_table(tbl, R):
    """初稿里的表格：去掉初稿专有的样式引用，统一为仿宋、单倍行距，宽度撑满版心，保留边框和合并单元格。"""
    tp = tbl.find(W("tblPr"))
    if tp is None:
        tp = make("w:tblPr")
        tbl.insert(0, tp)
    had_style = tp.find(W("tblStyle")) is not None
    for t in ("tblStyle", "tblInd", "tblpPr", "tblOverlap"):
        for e in tp.findall(W(t)):
            tp.remove(e)
    put(tp, make("w:tblW", w="5000", type="pct"), TBL_ORDER)
    put(tp, make("w:jc", val="center"), TBL_ORDER)
    if tp.find(W("tblBorders")) is None and had_style:
        put(tp, _borders(), TBL_ORDER)
    for h in list(tbl.iter(W("hyperlink"))):
        parent = h.getparent()
        idx = parent.index(h)
        for k, c in enumerate(list(h)):
            parent.insert(idx + k, c)
        parent.remove(h)
    for p in tbl.iter(W("p")):
        lab = p.attrib.pop("zylabel", "")
        pp = p.find(W("pPr"))
        if pp is None:
            pp = make("w:pPr")
            p.insert(0, pp)
        jc = pp.find(W("jc"))
        for t in ("pStyle", "numPr", "ind", "spacing", "rPr", "snapToGrid"):
            for e in pp.findall(W(t)):
                pp.remove(e)
        put(pp, make("w:pStyle", val="GwTable"), PPR_ORDER)
        if jc is not None and wval(jc) in ("center", "right", "end"):
            put(pp, jc, PPR_ORDER)
        if lab:
            pp.addnext(new_run(lab))
        for r in p.iter(W("r")):
            rp = r.find(W("rPr"))
            if rp is None:
                continue
            for t in ("rStyle", "rFonts", "sz", "szCs", "kern", "spacing", "w", "position", "lang", "eastAsianLayout",
                      "color", "highlight", "shd"):
                for e in rp.findall(W(t)):
                    rp.remove(e)
    return tbl


def md_table(rows):
    ncol = max(len(r) for r in rows)
    tbl = make("w:tbl")
    tp = make("w:tblPr")
    put(tp, make("w:tblW", w="5000", type="pct"), TBL_ORDER)
    put(tp, make("w:jc", val="center"), TBL_ORDER)
    put(tp, _borders(), TBL_ORDER)
    tbl.append(tp)
    g = make("w:tblGrid")
    for _ in range(ncol):
        g.append(make("w:gridCol", w=str(TEXT_W // ncol)))
    tbl.append(g)
    for r in rows:
        tr = make("w:tr")
        for c in range(ncol):
            tc = make("w:tc")
            tcp = make("w:tcPr")
            tcp.append(make("w:tcW", w=str(TEXT_W // ncol), type="dxa"))
            tc.append(tcp)
            tc.append(para("GwTable", [(r[c] if c < len(r) else "", None)]))
            tr.append(tc)
        tbl.append(tr)
    return tbl


def record_table(items, F, log):
    """版记：抄送、印发机关和印发日期，放在末页版心底部，首末条粗线、中间细线。"""
    tbl = make("w:tbl")
    tp = make("w:tblPr")
    put(tp, make("w:tblpPr", leftFromText="0", rightFromText="0", topFromText="0", bottomFromText="0",
                 vertAnchor="margin", horzAnchor="margin", tblpXSpec="center", tblpYSpec="bottom"), TBL_ORDER)
    put(tp, make("w:tblW", w=str(TEXT_W), type="dxa"), TBL_ORDER)
    b = make("w:tblBorders")
    b.append(make("w:top", val="single", sz="8", space="0", color="auto"))
    b.append(make("w:left", val="nil"))
    b.append(make("w:bottom", val="single", sz="8", space="0", color="auto"))
    b.append(make("w:right", val="nil"))
    b.append(make("w:insideH", val="single", sz="4", space="0", color="auto"))
    b.append(make("w:insideV", val="nil"))
    put(tp, b, TBL_ORDER)
    put(tp, make("w:tblLayout", type="fixed"), TBL_ORDER)
    cm = make("w:tblCellMar")
    cm.append(make("w:left", w="0", type="dxa"))
    cm.append(make("w:right", w="0", type="dxa"))
    put(tp, cm, TBL_ORDER)
    tbl.append(tp)
    g = make("w:tblGrid")
    half = TEXT_W // 2
    g.append(make("w:gridCol", w=str(half)))
    g.append(make("w:gridCol", w=str(TEXT_W - half)))
    tbl.append(g)
    for it in items:
        tr = make("w:tr")
        trp = make("w:trPr")
        trp.append(make("w:trHeight", val=str(LINE), hRule="atLeast"))
        tr.append(trp)
        t = it.text
        m = re.match(r"^(.*?)[\s　]*((?:\d{4}|【待填写】)\s*年.*印发)$", t) if it.role == "issuer" else None
        if it.role == "cc":
            c = t.find("：") if "：" in t else t.find(":")
            cols = [(t, ind_only(left=1 + width(t[:c + 1]), hanging=width(t[:c + 1]), right=1, unit=SMALL_CHAR), 2)]
        elif m and m.group(1).strip():
            cols = [(m.group(1), ind_only(left=1, unit=SMALL_CHAR), 1),
                    (m.group(2), ind_only(right=1, jc="right", unit=SMALL_CHAR), 1)]
        else:
            cols = [(t, ind_only(left=1, right=1, unit=SMALL_CHAR), 2)]
        for text, pp, span in cols:
            tc = make("w:tc")
            tcp = make("w:tcPr")
            tcp.append(make("w:tcW", w=str(half * span), type="dxa"))
            if span == 2:
                tcp.append(make("w:gridSpan", val="2"))
            tcp.append(make("w:vAlign", val="center"))
            tc.append(tcp)
            tc.append(para("GwRecord", [(text, None)], pp))
            tr.append(tc)
        tbl.append(tr)
    log.add("版记（抄送、印发机关和印发日期）放在末页版心最下方：4 号仿宋，首末条粗线、中间细线，左右各空一字")
    return tbl


# ----------------------------------------------------------------------
# 正文
# ----------------------------------------------------------------------

def sign_indents(name_w, date_w, seal):
    """署名和成文日期的右空字数（依据 GB/T 9704—2012 7.3.5）。"""
    if seal:
        rd = 4.0
        rn = max(0.0, rd + (date_w - name_w) / 2)
        return rn, rd
    rn = 2.0
    rd = rn + name_w - 2 - date_w
    if rd < 2:
        rd = 2.0
        rn = date_w + 4 - name_w
    return rn, rd


def keep_with_next(els):
    """署名、成文日期和正文最后一段排在同一页（GB/T 9704—2012 7.3.5.5：不让署名、日期单独落到下一页）。"""
    for el in els:
        if el.tag == W("p"):
            pp = el.find(W("pPr"))
            if pp.find(W("keepNext")) is None:
                put(pp, make("w:keepNext"), PPR_ORDER)


def heading_para(it, F):
    en = F["西文和数字"]
    full = it.head_len >= len(it.text)
    if it.level in (1, 2):
        style = "GwH1" if it.level == 1 else "GwH2"
        if full:
            return para(style, [(it.text, None)])
        font = F["一级标题"] if it.level == 1 else F["二级标题"]
        p = para("GwBody", [(it.text[:it.head_len], rpr(font, en)), (it.text[it.head_len:], None)])
        put(p.find(W("pPr")), make("w:outlineLvl", val=str(it.level - 1)), PPR_ORDER)
        return p
    return para("GwBody", [(it.text, None)])


def build_body(doc, D, R, keep_blocks, log):
    F = R["fonts"]
    en = F["西文和数字"]
    body = doc.element.body
    sect = body.find(W("sectPr"))
    out = []

    def blank(n=1):
        for _ in range(n):
            out.append(para("GwBlank"))
            log.blank += 1

    items = D.items
    roles = [it.role for it in items]
    pre = [it for it in items if it.role in ("mark", "head", "doc_number", "signer")]
    i = 0
    while i < len(items) and items[i].role in ("mark", "head", "doc_number", "signer"):
        it = items[i]
        if it.role == "mark":
            out.append(para("GwMark", [(it.text, None)]))
        elif it.role == "doc_number" and i + 1 < len(items) and items[i + 1].role == "signer":
            s = items[i + 1].text
            c = s.find("：") + 1 if "：" in s else s.find(":") + 1
            pp = ind_only(left=1, right=1, jc="left")
            put(pp, make("w:tabs"), PPR_ORDER).append(make("w:tab", val="right", pos=str(TEXT_W - ch(1))))
            out.append(para("GwBody", [(it.text, None), ("\t" + s[:c], None), (s[c:], rpr(F["二级标题"], en))], pp))
            log.add("上行文的发文字号居左空一字、签发人居右空一字排在同一行（签发人姓名用楷体）")
            i += 2
            continue
        elif it.role == "signer":
            s = it.text
            c = s.find("：") + 1 if "：" in s else s.find(":") + 1
            out.append(para("GwBody", [(s[:c], None), (s[c:], rpr(F["二级标题"], en))], ind_only(right=1, jc="right")))
        else:
            out.append(para("GwDocNo" if it.role == "doc_number" else "GwCenter", [(it.text, None)]))
        i += 1
    if keep_blocks or pre:
        blank(2)
        log.add("标题排在版头（发文字号）下空二行")
    in_attach = False
    prev = None
    record_buf = []

    def flush_record():
        if record_buf:
            out.append(record_table(list(record_buf), F, log))
            record_buf.clear()

    sig_items = [it for it in items if it.role == "signature"]
    date_item = next((it for it in items if it.role == "date"), None)
    name_w = max((width(clean(s.text)) for s in sig_items), default=0)
    date_w = width(clean(date_item.text)) if date_item else 0
    rn, rd = sign_indents(name_w, date_w, R["seal"]) if sig_items else ((0, 4.0 if R["seal"] else 2.0))

    for it in items[i:]:
        r = it.role
        if r not in ("cc", "issuer"):
            flush_record()
        if r == "title":
            if prev != "title" and in_attach is False and prev is not None and prev not in ("mark", "head", "doc_number", "signer"):
                blank(1)
            out.append(para("GwTitle", [(it.text, None)]))
        elif r == "recipient":
            blank(1)
            out.append(para("GwRecipient", [(it.text, None)]))
        elif r == "attach_note":
            blank(1)
            t = it.text
            c = t.find("：") + 1 if "：" in t else t.find(":") + 1
            m = re.match(r"^\s*\d{1,2}\s*[.．、]\s*", t[c:])
            lead = width(t[:c]) + (width(m.group(0)) if m else 0)
            out.append(para("GwAttachNote", [(t, None)], ind_only(left=2 + lead, hanging=lead)))
        elif r == "attach_note_cont":
            note = next(x for x in reversed(items[:items.index(it)]) if x.role == "attach_note")
            c = note.text.find("：") + 1 if "：" in note.text else note.text.find(":") + 1
            m = re.match(r"^\s*\d{1,2}\s*[.．、]\s*", it.text)
            lead = width(m.group(0)) if m else 0
            base = 2 + width(note.text[:c])
            out.append(para("GwAttachNote", [(it.text, None)], ind_only(left=base + lead, hanging=lead)))
        elif r == "signature":
            if prev != "signature":
                keep_with_next(out[-1:])
                blank(2 if R["seal"] else 1)
                keep_with_next(out[-(2 if R["seal"] else 1):])
            out.append(para("GwSign", [(it.text, None)], ind_only(right=rn, jc="right")))
            keep_with_next(out[-1:])
        elif r == "date":
            if prev not in ("signature",):
                keep_with_next(out[-1:])
                blank(2 if R["seal"] else 1)
                keep_with_next(out[-(2 if R["seal"] else 1):])
            out.append(para("GwDate", [(it.text, None)], ind_only(right=rd, jc="right")))
        elif r == "annot":
            out.append(para("GwBody", [(it.text, None)]))
        elif r in ("cc", "issuer"):
            record_buf.append(it)
        elif r == "attach_head":
            in_attach = True
            p = para("GwAttachHead", [(it.text, None)])
            put(p.find(W("pPr")), make("w:pageBreakBefore"), PPR_ORDER)
            out.append(p)
        elif r == "attach_title":
            blank(1)
            out.append(para("GwTitle", [(it.text, None)]))
            blank(1)
        elif r == "table":
            t = adopt_table(it.el, R) if it.el is not None else md_table(it.rows)
            out.append(t)
        elif r == "minutes":
            h = it.head_len
            out.append(para("GwBody", [(it.text[:h], rpr(F["一级标题"], en)), (it.text[h:], None)],
                            ind_only(left=2 + width(it.text[:h]), hanging=width(it.text[:h]))))
        elif it.level:
            out.append(heading_para(it, F))
        else:
            out.append(para("GwBody", [(it.text, None)]))
        prev = r
    flush_record()
    if out and out[-1].tag == W("tbl"):
        # 文末是表格时 Word 要求后面还有一个段落：做成 1 磅高，避免多出一页
        pp = make("w:pPr")
        put(pp, make("w:snapToGrid", val="0"), PPR_ORDER)
        put(pp, make("w:spacing", before="0", after="0", line="20", lineRule="exact"), PPR_ORDER)
        mark = make("w:rPr")
        put(mark, make("w:sz", val="2"), RPR_ORDER)
        put(mark, make("w:szCs", val="2"), RPR_ORDER)
        put(pp, mark, PPR_ORDER)
        p = para("GwBlank", [], pp)
        out.append(p)
    for el in out:
        sect.addprevious(el)
    if sig_items or date_item:
        log.add(("加盖印章版式：成文日期右空四字，发文机关署名以成文日期为准居中，署名上空二行留出盖章位置"
                 if R["seal"] else "不加盖印章版式：正文下空一行右空二字排发文机关署名，成文日期首字比署名右移二字"))
        log.add("正文最后一段、署名和成文日期设为「与下段同页」，署名和日期不会单独落到下一页")
    return roles


# ----------------------------------------------------------------------
# 页面、页码
# ----------------------------------------------------------------------

def build_section(doc, R):
    body = doc.element.body
    for s in list(body.iter(W("sectPr"))):
        if s.getparent() is not body:
            s.getparent().remove(s)
    sect = body.find(W("sectPr"))
    if sect is None:
        sect = make("w:sectPr")
        body.append(sect)
    for c in list(sect):
        if etree.QName(c).localname not in ("headerReference", "footerReference", "titlePg"):
            sect.remove(c)
    keep_hdr = R.get("keep_headers")
    for c in (sect.findall(W("footerReference")) + ([] if keep_hdr else sect.findall(W("headerReference")))):
        sect.remove(c)
    put(sect, make("w:pgSz", w=str(PAGE_W), h=str(PAGE_H)), SECT_ORDER)
    put(sect, make("w:pgMar", top=str(TOP), right=str(RIGHT), bottom=str(BOTTOM), left=str(LEFT), header=str(HEADER),
                   footer=str(FOOTER), gutter="0"), SECT_ORDER)
    put(sect, make("w:pgNumType", fmt="decimal", start="1"), SECT_ORDER)
    put(sect, make("w:cols", space="425"), SECT_ORDER)
    put(sect, make("w:docGrid", type="linesAndChars", linePitch=str(LINE), charSpace=str(CHAR_SPACE)), SECT_ORDER)
    sec = doc.sections[-1]
    doc.settings.odd_and_even_pages_header_footer = True
    F = R["fonts"]
    rp = rpr(F["页码"], F["页码"], SZ_SMALL)
    footers = [(sec.footer, True), (sec.even_page_footer, False)]
    if keep_hdr and sec.different_first_page_header_footer:
        footers.append((sec.first_page_footer, True))   # 模板首页页眉不同：首页也放单页码
    for ftr, odd in footers:
        ftr.is_linked_to_previous = False
        el = ftr._element
        for c in list(el):
            el.remove(c)
        pp = ind_only(right=1, jc="right", unit=SMALL_CHAR) if odd else ind_only(left=1, jc="left", unit=SMALL_CHAR)
        p = para("GwFooter", [], pp)
        p.append(new_run("— ", rp))
        for r in field_runs("PAGE", "1", rp):
            p.append(r)
        p.append(new_run(" —", rp))
        el.append(p)
    for hdr in (() if keep_hdr else (sec.header, sec.even_page_header)):
        hdr.is_linked_to_previous = False
        el = hdr._element
        for c in list(el):
            el.remove(c)
        el.append(para("GwFooter"))
    if not keep_hdr:
        sec.different_first_page_header_footer = False


def new_base():
    from docx import Document
    doc = Document()
    body = doc.element.body
    for c in list(body):
        if c.tag != W("sectPr"):
            body.remove(c)
    cp = doc.core_properties
    cp.author = ""
    cp.last_modified_by = ""
    cp.comments = ""
    return doc
