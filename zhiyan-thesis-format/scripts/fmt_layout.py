"""目录、分节、页眉页脚、打开时更新域。"""
from __future__ import annotations

from docx.enum.section import WD_HEADER_FOOTER  # noqa: F401
from lxml import etree

from docxlib import PPR_ORDER, SECT_ORDER, W, field_runs, get_ppr, make, new_run, put, wval, xp
from classify import Block
from fmt_styles import TITLE_STYLE_NAME

SETTINGS_ORDER = (
    "writeProtection view zoom removePersonalInformation removeDateAndTime doNotDisplayPageBoundaries "
    "displayBackgroundShape printPostScriptOverText printFractionalCharacterWidth printFormsData embedTrueTypeFonts "
    "embedSystemFonts saveSubsetFonts saveFormsData mirrorMargins alignBordersAndEdges bordersDoNotSurroundHeader "
    "bordersDoNotSurroundFooter gutterAtTop hideSpellingErrors hideGrammaticalErrors activeWritingStyle proofState "
    "formsDesign attachedTemplate linkStyles stylePaneFormatFilter stylePaneSortMethod documentType mailMerge "
    "revisionView trackRevisions doNotTrackMoves doNotTrackFormatting documentProtection autoFormatOverride "
    "styleLockTheme styleLockQFSet defaultTabStop autoHyphenation consecutiveHyphenLimit hyphenationZone "
    "doNotHyphenateCaps showEnvelope summaryLength clickAndTypeStyle defaultTableStyle evenAndOddHeaders "
    "bookFoldRevPrinting bookFoldPrinting bookFoldPrintingSheets drawingGridHorizontalSpacing "
    "drawingGridVerticalSpacing displayHorizontalDrawingGridEvery displayVerticalDrawingGridEvery "
    "doNotUseMarginsForDrawingGridOrigin drawingGridHorizontalOrigin drawingGridVerticalOrigin doNotShadeFormData "
    "noPunctuationKerning characterSpacingControl printTwoOnOne strictFirstAndLastChars noLineBreaksAfter "
    "noLineBreaksBefore savePreviewPicture doNotValidateAgainstSchema saveInvalidXml ignoreMixedContent "
    "alwaysShowPlaceholderText doNotDemarcateInvalidXml saveXmlDataOnly useXSLTWhenSaving saveThroughXslt "
    "showXMLTags alwaysMergeEmptyNamespace updateFields hdrShapeDefaults footnotePr endnotePr compat docVars rsids "
    "mathPr attachedSchema themeFontLang clrSchemeMapping doNotIncludeSubdocsInStats doNotAutoCompressPictures "
    "forceUpgrade captions readModeInkLockDown smartTagType schemaLibrary shapeDefaults doNotEmbedSmartTags "
    "decimalSymbol listSeparator").split()


def set_update_fields(doc):
    put(doc.settings.element, make("w:updateFields", val="true"), SETTINGS_ORDER)


def _para(style, runs=()):
    p = make("w:p")
    ppr = make("w:pPr")
    ppr.append(make("w:pStyle", val=style))
    p.append(ppr)
    for r in runs:
        p.append(r)
    return p


# ----------------------------------------------------------------------
# 目录
# ----------------------------------------------------------------------

def build_toc(S, R, sty, log):
    """删掉旧目录，在「目录」标题后插入自动目录域；没有目录标题时补一个。"""
    if not R["toc"]["enabled"]:
        return
    blocks = [b for b in S.blocks if not b.info.get("removed")]
    old = [b for b in blocks if b.role == "toc_old"]
    title = next((b for b in blocks if b.role in ("title", "title_noToc") and b.info.get("title_kind") == "toc"), None)
    if title is None:
        anchor = old[0] if old else next(b for b in S.blocks if b.part == "body" and not b.info.get("removed"))
        tp = _para("ZyTitleNoToc", [new_run("目录")])
        anchor.el.addprevious(tp)
        log.insert("目录")
        if not old:
            log.note("原文没有目录，在正文前插入了「目录」标题和自动目录")
        # 补的「目录」标题也算前置部分的一个标题：另起一页、单独分节
        nb = Block("TOC", tp, "p", "目录")
        nb.role, nb.part = "title_noToc", "front"
        nb.info.update({"title_kind": "toc", "toc_title": True})
        S.blocks.insert(S.blocks.index(anchor), nb)
    else:
        tp = title.el
        get_ppr(tp).find(W("pStyle")).set(W("val"), "ZyTitleNoToc")
        title.info["toc_title"] = True
    for b in old:
        b.el.getparent().remove(b.el)
        b.info["removed"] = True
    if old:
        log.count("手写目录或旧目录替换为自动目录")
    lv_max = R["toc"]["levels"]
    entries = []
    for b in S.blocks:
        if b.info.get("removed") or b.info.get("toc_title"):
            continue
        if b.role == "title" and b.part != "cover":
            entries.append((1, b.text))
        elif (b.role or "").startswith("heading") and b.level <= lv_max:
            lab = b.info.get("auto_label")
            entries.append((b.level, f"{lab} {b.info['hm']['title']}" if lab else b.text))
    instr = f'TOC \\o "1-{lv_max}" \\h \\z \\u'
    begin, ins, sep, _res, end = field_runs(instr, "")
    paras = []
    if not entries:
        entries = [(1, "")]
    for i, (lv, text) in enumerate(entries):
        runs = [begin, ins, sep] if i == 0 else []
        runs.append(new_run(text))
        paras.append(_para(sty[f"toc{min(lv, 4)}"], runs))
    paras[-1].append(end)
    for p in reversed(paras):
        tp.addnext(p)
    S.toc_paras = paras


# ----------------------------------------------------------------------
# 分节
# ----------------------------------------------------------------------

def original_orientation(S):
    """每个块在原文里所在节是不是横向。"""
    out, pending = {}, []
    for b in S.blocks:
        pending.append(b.id)
        s = b.el.find(f"{W('pPr')}/{W('sectPr')}") if b.kind == "p" else None
        if s is not None:
            land = _is_land(s)
            for bid in pending:
                out[bid] = land
            pending = []
    last = S.blocks[0].el.getparent().find(W("sectPr"))
    for bid in pending:
        out[bid] = _is_land(last) if last is not None else False
    return out


def _is_land(s):
    sz = s.find(W("pgSz"))
    if sz is None:
        return False
    return sz.get(W("orient")) == "landscape" or int(sz.get(W("w"), "0")) > int(sz.get(W("h"), "1"))


def read_header_text(doc):
    for sec in doc.sections:
        try:
            t = "".join(p.text for p in sec.header.paragraphs).strip()
        except Exception:
            t = ""
        if t:
            return t
    return ""


def build_sections(doc, S, R, orient):
    """按 封面 / 前置各部分 / 各章 / 后置各部分 分节。返回每节的描述 [{part, kind, land}]。"""
    body = doc.element.body
    for s in xp(body, "./w:p/w:pPr/w:sectPr | ./w:sdt//w:p/w:pPr/w:sectPr"):
        s.getparent().remove(s)
    final = body.find(W("sectPr"))
    if final is not None:
        body.remove(final)
    live = [b for b in S.blocks if not b.info.get("removed") and b.el.getparent() is not None]
    toc_first = getattr(S, "toc_paras", None)
    st = R["structure"]
    starts = []  # (块, 节描述)
    prev = None
    for b in live:
        land = orient.get(b.id, False)
        kind = None
        if prev is None:
            kind = "cover" if b.part == "cover" else "part"
        elif b.part != prev.part:
            kind = "part"
        elif b.role in ("title", "title_noToc") and b.part in ("front", "back"):
            kind = "front_title" if b.part == "front" else "chapter"
        elif b.role == "heading1" and b.part == "body":
            kind = "chapter"
        elif land != orient.get(prev.id, False):
            kind = "orient"
        if kind:
            if b.role in ("title", "title_noToc"):
                title = b.text
            elif starts and starts[-1][1]["part"] == b.part:
                title = starts[-1][1]["title"]
            else:
                title = None
            starts.append((b, {"part": b.part, "kind": kind, "land": land, "title": title}))
        prev = b
    secs = []
    for i, (b, d) in enumerate(starts):
        if i + 1 < len(starts):
            nxt = starts[i + 1][0].el
            carrier = nxt.getprevious()
            while carrier is not None and carrier.tag not in (W("p"), W("tbl"), W("sdt")):
                carrier = carrier.getprevious()
            if carrier is None or carrier.tag != W("p") or carrier.find(f"{W('pPr')}/{W('sectPr')}") is not None:
                carrier = make("w:p")
                nxt.addprevious(carrier)
            sect = make("w:sectPr")
            put(get_ppr(carrier), sect, PPR_ORDER)
        else:
            last = body[-1] if len(body) else None
            if last is None or last.tag != W("p"):
                body.append(make("w:p"))
            sect = make("w:sectPr")
            body.append(sect)
        secs.append(d)
        _fill_sect(sect, d, i, secs, R, st)
    return secs


def _fill_sect(sect, d, i, secs, R, st):
    pg = R["page"]
    if d["kind"] == "cover":
        t = "nextPage"
    elif d["kind"] == "chapter":
        t = st["chapter_start"]
    elif d["kind"] == "front_title":
        t = st["front_title_start"]
    elif d["kind"] == "part":
        t = st["chapter_start"] if d["part"] in ("body", "back") else st["front_title_start"]
        if t == "continuous":
            t = "nextPage"
    else:
        t = "nextPage"
    put(sect, make("w:type", val=t), SECT_ORDER)
    w, h = pg["w"], pg["h"]
    sz = make("w:pgSz", w=str(h if d["land"] else w), h=str(w if d["land"] else h))
    if d["land"]:
        sz.set(W("orient"), "landscape")
    put(sect, sz, SECT_ORDER)
    put(sect, make("w:pgMar", top=str(pg["margin_top"]), right=str(pg["margin_right"]), bottom=str(pg["margin_bottom"]),
                   left=str(pg["margin_left"]), header=str(pg["header_distance"]), footer=str(pg["footer_distance"]),
                   gutter=str(pg["gutter"])), SECT_ORDER)
    first_of_part = all(s["part"] != d["part"] for s in secs[:-1])
    if d["part"] == "front":
        n = make("w:pgNumType", fmt=R["footer"]["front_style"])
        if first_of_part:
            n.set(W("start"), "1")
        put(sect, n, SECT_ORDER)
    elif d["part"] in ("body", "back"):
        n = make("w:pgNumType", fmt="decimal")
        if d["part"] == "body" and first_of_part:
            n.set(W("start"), "1")
        put(sect, n, SECT_ORDER)
    put(sect, make("w:cols", space="425"), SECT_ORDER)
    put(sect, make("w:docGrid", linePitch="312"), SECT_ORDER)


# ----------------------------------------------------------------------
# 页眉页脚
# ----------------------------------------------------------------------

def _fill(hf, style, runs_list):
    """清空页眉/页脚，写入一段。"""
    el = hf._element
    for c in list(el):
        el.remove(c)
    el.append(_para(style, runs_list))


def _footer_runs(R):
    fmt = R["footer"]["format"]
    a, b = fmt.split("{page}", 1)
    out = []
    if a:
        out.append(new_run(a))
    out += field_runs("PAGE", "1")
    if b:
        out.append(new_run(b))
    return out


CHAPTER_WORDS = {"章标题", "本章标题", "章名", "chapter"}


def build_headers(doc, S, R, secs, orig_header, log):
    """页眉：text 为主文字；text_right 有值时左右两段（右边可写「章标题」）；
    odd_pages=章标题 时奇数页显示本章（本部分）标题；even_text 与 text 不同时奇偶页分开；
    text（或 even_text）写「章标题」时，所有页（或偶数页）都显示本章（本部分）标题。"""
    hcfg = R["header"]
    on = hcfg["enabled"]
    text = hcfg["text"]
    if text in ("保持原文", "keep"):
        text = orig_header
    text = text if on else ""
    right = hcfg.get("text_right") if on else None
    even_text = hcfg.get("even_text")
    # text / even_text 写「章标题」：这些页显示本章（本部分）标题
    text_ch = on and (text or "").strip() in CHAPTER_WORDS
    odd_ch = hcfg["odd_pages"] == "chapter" and on
    chapter_mode = odd_ch or text_ch
    if odd_ch and not even_text:
        even_text = text
    even_ch = (even_text or "").strip() in CHAPTER_WORDS
    odd_even = on and (odd_ch or (even_text is not None and even_text != text))
    if odd_even:
        doc.settings.odd_and_even_pages_header_footer = True
    auto = getattr(S, "heading_auto", False)

    def chapter_runs(d):
        if d["part"] == "body":
            if auto:
                return field_runs("STYLEREF 1 \\n", "") + [new_run(" ")] + field_runs("STYLEREF 1", "")
            return field_runs("STYLEREF 1", "")
        if d["part"] == "back":
            return field_runs(f'STYLEREF "{TITLE_STYLE_NAME}"', "")
        # 前置部分：摘要、Abstract、目录各自一节，直接写本节标题
        return [new_run(d["title"])] if d.get("title") else ([new_run(text)] if text and not text_ch else [])

    def hdr(d, odd):
        if d["part"] == "front" and hcfg["start_from"] == "body":
            return "ZyHeaderEmpty", []
        if odd_even and not odd:
            if even_ch:
                return "ZyHeader", chapter_runs(d)
            return ("ZyHeader", [new_run(even_text)]) if even_text else ("ZyHeaderEmpty", [])
        main = chapter_runs(d) if chapter_mode else ([new_run(text)] if text else [])
        if right:
            r = chapter_runs(d) if right.strip() in CHAPTER_WORDS else [new_run(right)]
            return "ZyHeaderLR", main + [new_run("\t")] + r
        return ("ZyHeader" if main else "ZyHeaderEmpty"), main

    for sec, d in zip(doc.sections, secs):
        pairs = [(sec.header, sec.footer, True)]
        if odd_even:
            pairs.append((sec.even_page_header, sec.even_page_footer, False))
        for h, f, odd in pairs:
            h.is_linked_to_previous = False
            f.is_linked_to_previous = False
            if d["part"] == "cover":
                _fill(h, "ZyHeaderEmpty", [])
                _fill(f, "ZyFooter", [])
                continue
            style, runs = hdr(d, odd)
            _fill(h, style, runs)
            _fill(f, "ZyFooter", _footer_runs(R))
    log.count("分节并设置页眉页脚、页码（封面无页码，前置部分罗马数字，正文起阿拉伯数字）")
