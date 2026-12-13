"""按识别结果和排版参数改写文档格式（只改格式，不改文字）。"""
from __future__ import annotations

from collections import OrderedDict

from lxml import etree

from docxlib import (PPR_ORDER, RPR_ORDER, W, Numbering, Styles, atomize, get_ppr, has_drawing, is_empty_para, isolate,
                     make, put, segments, squash, wval, xp)
from classify import KW_RE
import fmt_layout as L
import fmt_numbers as N
from fmt_styles import build_styles, strip_run

WS = " \t　\xa0"
PPR_STRIP = ["ind", "spacing", "jc", "tabs", "pageBreakBefore", "outlineLvl", "pBdr", "keepNext", "keepLines",
             "contextualSpacing", "snapToGrid", "widowControl", "shd", "textAlignment", "adjustRightInd", "wordWrap",
             "autoSpaceDE", "autoSpaceDN", "kinsoku", "overflowPunct", "topLinePunct", "framePr"]
TBLPR_ORDER = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize", "tblW", "jc",
               "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption",
               "tblDescription"]
TCPR_ORDER = ["cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap", "tcMar", "textDirection",
              "tcFitText", "vAlign", "hideMark"]
TRPR_ORDER = ["cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore", "wAfter", "cantSplit", "trHeight", "tblHeader",
              "tblCellSpacing", "jc", "hidden"]


class Log:
    def __init__(self):
        self.changes = OrderedDict()
        self.subs = []       # (块编号, 原文写法, 新写法)，均已去空白
        self.inserts = []    # 新增的文字
        self.excluded = set()
        self.todo = []       # (块编号, 说明)
        self.notes = []

    def count(self, what, n=1):
        self.changes[what] = self.changes.get(what, 0) + n

    def sub(self, bid, orig, new):
        self.subs.append((bid, orig, new))

    def insert(self, s):
        self.inserts.append(s)

    def note(self, s):
        if s not in self.notes:
            self.notes.append(s)

    def todo_add(self, bid, msg):
        self.todo.append((bid, msg))


# ----------------------------------------------------------------------
# 段落清理
# ----------------------------------------------------------------------

def set_style(p, sid):
    put(get_ppr(p), make("w:pStyle", val=sid), PPR_ORDER)


def clean_para(p, keep_bold=True):
    ppr = get_ppr(p)
    for t in PPR_STRIP:
        for e in ppr.findall(W(t)):
            ppr.remove(e)
    strip_run(ppr, keep_bold)
    for r in p.iter(W("r")):
        if not _in_txbx(r):
            strip_run(r, keep_bold)


def _in_txbx(el):
    a = el.getparent()
    while a is not None:
        if a.tag == W("txbxContent"):
            return True
        a = a.getparent()
    return False


def remove_page_breaks(p):
    n = 0
    for br in xp(p, ".//w:br[@w:type='page'] | .//w:lastRenderedPageBreak"):
        if br.tag == W("br"):
            n += 1
        br.getparent().remove(br)
    return n


def trim_leading(p):
    text, _ = segments(p)
    k = 0
    while k < len(text) and text[k] in WS:
        k += 1
    if k:
        for r in isolate(p, 0, k):
            r.getparent().remove(r)


def _rpr(r):
    rpr = r.find(W("rPr"))
    if rpr is None:
        rpr = make("w:rPr")
        r.insert(0, rpr)
    return rpr


def keyword_label(p, R):
    text, _ = segments(p)
    m = KW_RE.match(text)
    if not m:
        return
    for r in isolate(p, 0, m.end()):
        rpr = _rpr(r)
        if R["keywords"]["label_bold"]:
            put(rpr, make("w:b", val="1"), RPR_ORDER)
            put(rpr, make("w:bCs", val="1"), RPR_ORDER)
        if R["keywords"].get("label_font_cn"):
            f = make("w:rFonts", eastAsia=R["keywords"]["label_font_cn"])
            put(rpr, f, RPR_ORDER)


def spread_two_chars(p, R):
    text, _ = segments(p)
    if len(text) != 2 or not all("一" <= c <= "鿿" for c in text):
        return
    sz = R["title"].get("sz", 32)
    for r in isolate(p, 0, 1):
        put(_rpr(r), make("w:spacing", val=str(sz * 10)), RPR_ORDER)


# ----------------------------------------------------------------------
# 表格与图片
# ----------------------------------------------------------------------

def _border(tag, sz):
    return make(f"w:{tag}", val="single", sz=str(sz), space="0", color="auto")


def _none(tag):
    return make(f"w:{tag}", val="nil")


def three_line(tbl, hdr_rows, R, log):
    t = R["table"]
    tblPr = tbl.find(W("tblPr"))
    if tblPr is None:
        tblPr = make("w:tblPr")
        tbl.insert(0, tblPr)
    for e in tblPr.findall(W("tblInd")):
        tblPr.remove(e)
    put(tblPr, make("w:jc", val="center"), TBLPR_ORDER)
    if t["three_line"]:
        b = make("w:tblBorders")
        b.append(_border("top", t["outer"]))
        b.append(_none("left"))
        b.append(_border("bottom", t["outer"]))
        b.append(_none("right"))
        b.append(_none("insideH"))
        b.append(_none("insideV"))
        put(tblPr, b, TBLPR_ORDER)
        for tcpr in xp(tbl, "./w:tr/w:tc/w:tcPr"):
            for e in tcpr.findall(W("tcBorders")):
                tcpr.remove(e)
        rows = tbl.findall(W("tr"))
        hdr_rows = max(1, min(hdr_rows or 1, len(rows) - 1)) if len(rows) > 1 else 0
        for i in range(hdr_rows):
            for tc in rows[i].findall(W("tc")):
                tcpr = tc.find(W("tcPr"))
                span = int(wval(tcpr.find(W("gridSpan")), "1") or 1) if tcpr is not None else 1
                if i == hdr_rows - 1 or span > 1:
                    if tcpr is None:
                        tcpr = make("w:tcPr")
                        tc.insert(0, tcpr)
                    tb = make("w:tcBorders")
                    tb.append(_border("bottom", t["inner"]))
                    put(tcpr, tb, TCPR_ORDER)
            if t["repeat_header"]:
                trpr = rows[i].find(W("trPr"))
                if trpr is None:
                    trpr = make("w:trPr")
                    tcs = rows[i].find(W("tblPrEx"))
                    rows[i].insert(1 if tcs is not None else 0, trpr)
                put(trpr, make("w:tblHeader"), TRPR_ORDER)
    for p in tbl.iter(W("p")):
        clean_para(p, keep_bold=True)
        set_style(p, "ZyTableText")
        remove_page_breaks(p)
    log.count("数据表改为三线表" if t["three_line"] else "表格文字统一格式")


def shrink_images(p, limit, log, bid):
    n = 0
    for inline in xp(p, ".//wp:inline"):
        ext = inline.find("{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent")
        if ext is None:
            continue
        cx, cy = int(ext.get("cx")), int(ext.get("cy"))
        lim = limit * 635
        if cx <= lim + 20 * 635:
            continue
        k = lim / cx
        ext.set("cx", str(int(lim)))
        ext.set("cy", str(int(cy * k)))
        for a in xp(inline, ".//a:xfrm/a:ext"):
            a.set("cx", str(int(int(a.get("cx")) * k)))
            a.set("cy", str(int(int(a.get("cy")) * k)))
        n += 1
    if n:
        log.count("过宽的图片等比缩小到版心宽度", n)
    if xp(p, ".//wp:anchor"):
        log.todo_add(bid, "这里有浮动（四周环绕）的图片，位置和大小未调整，请在 Word 里检查")


def _latin(text):
    """英文关键词段（Key words: …）：字母远多于汉字。"""
    zh = sum(1 for c in text if "\u4e00" <= c <= "\u9fff")
    en = sum(1 for c in text if c.isascii() and c.isalpha())
    return en > 3 * zh


def format_footnotes(doc, sid, log):
    """脚注文字统一用脚注样式（只去掉字体、字号、段落格式等直接格式，文字不动）。"""
    for rel in doc.part.rels.values():
        if rel.is_external or not rel.reltype.endswith("/footnotes"):
            continue
        part = rel.target_part
        el = getattr(part, "_element", None)
        xml_part = el is not None
        if not xml_part:
            el = etree.fromstring(part.blob)
        n = 0
        for fn in el.findall(W("footnote")):
            if fn.get(W("type")) not in (None, "normal"):
                continue
            for p in fn.iter(W("p")):
                clean_para(p, keep_bold=True)
                set_style(p, sid)
                n += 1
        if not xml_part:
            part._blob = etree.tostring(el, xml_declaration=True, encoding="UTF-8", standalone=True)
        if n:
            log.count("脚注统一格式", n)
        return


# ----------------------------------------------------------------------
# 主流程
# ----------------------------------------------------------------------

def materialize_numpr(doc, S, skip_headings):
    """把样式带来的列表编号写到段落上，改样式后编号不丢。"""
    st = Styles(doc.styles.element)
    num = Numbering(doc, st)
    paras = []
    for b in S.blocks:
        if b.part == "cover" or b.role == "toc_old":
            continue
        if skip_headings and (b.role or "").startswith("heading"):
            continue
        paras += [b.el] if b.kind == "p" else list(b.el.iter(W("p"))) if b.role == "table_data" else []
    for p in paras:
        if p.find(f"{W('pPr')}/{W('numPr')}") is not None:
            continue
        pr = num.num_pr(p)
        if pr:
            np_ = make("w:numPr")
            np_.append(make("w:ilvl", val=str(pr[1])))
            np_.append(make("w:numId", val=pr[0]))
            put(get_ppr(p), np_, PPR_ORDER)


ROLE_STYLE = {"body": "ZyBody", "keywords": "ZyKeywords", "figure": "ZyFigure", "figure_caption": "ZyFigCaption",
              "table_caption": "ZyTabCaption", "table_note": "ZyTableNote", "equation": "ZyEquation",
              "equation_number": "ZyBody", "reference": "ZyRefEntry", "title_noToc": "ZyTitleNoToc"}
TITLE_STYLE = {"abstract_cn": "ZyTitleAbs", "abstract_en": "ZyTitleEn"}
ROLE_CN = {"body": "正文段落", "keywords": "关键词", "figure": "图片段落", "figure_caption": "图题", "table_caption": "表题",
           "table_note": "表注/图注", "equation": "公式", "reference": "参考文献条目", "title": "摘要/目录/参考文献/致谢等标题",
           "title_noToc": "摘要/目录/参考文献/致谢等标题", "heading1": "一级标题", "heading2": "二级标题",
           "heading3": "三级标题", "heading4": "四级标题"}


def format_document(doc, S, R):
    log = Log()
    log.todo = list(S.issues)
    if R["caption"]["separator"] != "keep":
        log.todo = [(i, m) for i, m in log.todo if "设置 caption.separator 可以统一" not in m]
    if R["toc"]["enabled"]:
        log.excluded = {b.id for b in S.blocks if b.role == "toc_old"}
    pg = R["page"]
    text_w = pg["w"] - pg["margin_left"] - pg["margin_right"] - pg["gutter"]
    land_w = pg["h"] - pg["margin_left"] - pg["margin_right"] - pg["gutter"]
    orient = L.original_orientation(S)
    orig_header = L.read_header_text(doc)
    log.orig_header = orig_header

    lvls = N.plan_heading_numbers(S, R, log)
    S.heading_auto = lvls is not None
    materialize_numpr(doc, S, S.heading_auto)
    sty = build_styles(doc, R, text_w)
    if lvls:
        numprs = N.make_heading_numbering(doc, lvls, sty)
        for lv, np_ in numprs.items():
            s = doc.styles.element.find(f"{W('style')}[@{W('styleId')}='{sty[f'heading{lv}']}']")
            put(s.find(W("pPr")), np_, PPR_ORDER)

    # 原有的分节符全部去掉（横竖向已记下），稍后重新分节
    body = doc.element.body
    for s in xp(body, "./w:p/w:pPr/w:sectPr | ./w:sdt//w:p/w:pPr/w:sectPr"):
        s.getparent().remove(s)

    # 封面末尾的分页空行
    cover = [b for b in S.blocks if b.part == "cover"]
    for b in reversed(cover):
        if b.kind == "p" and is_empty_para(b.el):
            b.el.getparent().remove(b.el)
            b.info["removed"] = True
            continue
        if b.kind == "p":
            for br in xp(b.el, "./w:r/w:br[@w:type='page']"):
                br.getparent().remove(br)
        break

    # 摘要里的正文段、关键词段：前置部分里跟在「摘要」「Abstract」标题后面的
    cur = None
    for b in S.blocks:
        if b.role in ("title", "title_noToc"):
            cur = b.info.get("title_kind") if b.part == "front" else None
        elif b.part != "front":
            cur = None
        elif cur in ("abstract_cn", "abstract_en"):
            b.info["abstract"] = "en" if cur == "abstract_en" else "cn"

    breaks = 0
    for b in S.blocks:
        if b.part == "cover" or b.info.get("removed") or b.role == "toc_old" or b.kind != "p":
            continue
        breaks += remove_page_breaks(b.el)
        role = b.role
        if role in ("empty", "keep"):
            continue
        atomize(b.el)
        heading = role.startswith("heading")
        strong = heading or role in ("title", "title_noToc", "figure_caption", "table_caption")
        clean_para(b.el, keep_bold=not strong)
        abs_ = b.info.get("abstract")
        if role == "title":
            set_style(b.el, TITLE_STYLE.get(b.info.get("title_kind"), "ZyTitle"))
        elif heading:
            set_style(b.el, sty[role])
        elif role == "body" and abs_:
            set_style(b.el, "ZyAbstractEn" if abs_ == "en" else "ZyAbstract")
        elif role == "keywords" and (abs_ == "en" or (not abs_ and _latin(b.text))):
            set_style(b.el, "ZyKeywordsEn")
        else:
            set_style(b.el, ROLE_STYLE.get(role, "ZyBody"))
        if role != "equation":
            trim_leading(b.el)
        if role == "body" and abs_:
            log.count("摘要正文统一格式")
        elif role in ROLE_CN:
            log.count(f"{ROLE_CN[role]}统一格式")
        if role in ("title", "title_noToc") and R["title"]["letter_spacing_two_chars"]:
            spread_two_chars(b.el, R)
        if role == "keywords":
            keyword_label(b.el, R)
        if heading and S.heading_auto:
            ppr = get_ppr(b.el)
            for e in ppr.findall(W("numPr")):
                ppr.remove(e)
            hm = b.info["hm"]
            if b.part != "body" or b.info.get("appendix_sub") or hm.get("unnumbered"):
                N.no_number(b.el)
            elif not N.strip_heading_prefix(b, log):
                log.todo_add(b.id, f"「{b.text[:16]}」的手写编号没能自动删除，可能出现重复编号，请检查")
        if role == "figure" and R["structure"]["shrink_wide_images"]:
            shrink_images(b.el, land_w if orient.get(b.id) else text_w, log, b.id)
    if breaks:
        log.count("删除手动分页符（改为分节控制换页）", breaks)
    if S.heading_auto:
        log.count("章节标题改为 Word 自动编号（多级列表）")

    targets = N.do_captions(doc, S, R, log, S.heading_auto)
    eq_labels = N.do_equations(S, R, log)
    for b in S.blocks:
        if b.info.get("numbered_layout"):
            put(get_ppr(b.el), make("w:jc", val="left"), PPR_ORDER)
    N.do_crossrefs(S, R, log, targets, eq_labels)

    for b in S.blocks:
        if b.kind == "tbl" and b.role == "table_data":
            three_line(b.el, b.info.get("header_rows", 1), R, log)

    # 空行
    if R["structure"]["remove_empty_paragraphs"]:
        live = [b for b in S.blocks if not b.info.get("removed")]
        n = 0
        for i, b in enumerate(live):
            if b.part == "cover" or b.kind != "p" or b.role == "toc_old" or not is_empty_para(b.el):
                continue
            prv = next((x for x in reversed(live[:i]) if not x.info.get("removed")), None)
            nxt = live[i + 1] if i + 1 < len(live) else None
            if prv is not None and nxt is not None and prv.kind == "tbl" and nxt.kind == "tbl":
                continue
            b.el.getparent().remove(b.el)
            b.info["removed"] = True
            n += 1
        if n:
            log.count("删除多余空行", n)

    if sty.get("footnote"):
        format_footnotes(doc, sty["footnote"], log)
    L.build_toc(S, R, sty, log)
    secs = L.build_sections(doc, S, R, orient)
    L.build_headers(doc, S, R, secs, orig_header, log)
    if R["structure"]["update_fields_on_open"]:
        L.set_update_fields(doc)
    log.sections = secs
    log.heading_auto = S.heading_auto
    return log
