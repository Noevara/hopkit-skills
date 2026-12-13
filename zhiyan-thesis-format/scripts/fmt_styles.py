"""排版用到的段落样式：新建「论文-xxx」样式，改写内置的标题 1–4 和目录 1–3 样式。"""
from __future__ import annotations

from lxml import etree

from docxlib import PPR_ORDER, RPR_ORDER, W, make, put, wval

FONT_KEYS = ("font_cn", "font_en", "sz")
STYLE_ORDER = ("name aliases basedOn next link autoRedefine hidden uiPriority semiHidden unhideWhenUsed qFormat locked "
               "personal personalCompose personalReply rsid pPr rPr tblPr trPr tcPr tblStylePr").split()
SYMBOL_FONTS = {"symbol", "wingdings", "wingdings 2", "wingdings 3", "webdings", "mt extra", "marlett"}

# 样式编号 → (显示名称, 参数段)
CUSTOM = {
    "ZyBody": ("论文-正文", "body"),
    "ZyAbstract": ("论文-摘要正文", "abstract"),
    "ZyAbstractEn": ("论文-英文摘要正文", "abstract_en"),
    "ZyTitle": ("论文-前后置标题", "title"),
    "ZyTitleNoToc": ("论文-标题不进目录", "title"),
    "ZyTitleAbs": ("论文-摘要标题", "title"),
    "ZyTitleEn": ("论文-英文摘要标题", "title"),
    "ZyKeywords": ("论文-关键词", "keywords"),
    "ZyKeywordsEn": ("论文-英文关键词", "keywords"),
    "ZyFigure": ("论文-图片", "figure"),
    "ZyFigCaption": ("论文-图题", "caption"),
    "ZyTabCaption": ("论文-表题", "caption"),
    "ZyTableText": ("论文-表格文字", "table"),
    "ZyTableNote": ("论文-表注", "table_note"),
    "ZyEquation": ("论文-公式", "equation"),
    "ZyRefEntry": ("论文-参考文献", "references"),
    "ZyHeader": ("论文-页眉", "header"),
    "ZyHeaderLR": ("论文-页眉左右", "header"),
    "ZyHeaderEmpty": ("论文-页眉无线", "header"),
    "ZyFooter": ("论文-页脚", "footer"),
}
TITLE_STYLE_NAME = CUSTOM["ZyTitle"][0]


def equation_left(R):
    return R["equation"].get("jc") == "left"


def spec_for(R, sec, inherit_all=False):
    """某一段的格式；字体和字号缺省时沿用正文。"""
    base = R["body"]
    d = dict(base) if inherit_all else {k: base[k] for k in FONT_KEYS if k in base}
    d.update(R[sec])
    return d


def tw_of_chars(n100, sz):
    """1/100 字符 → 缇（按字号算一个字宽）。"""
    return int(round(n100 / 100 * sz * 10))


def build_ppr(spec, *, outline=None, keep_next=False, keep_lines=False, tabs=None, bdr_bottom=None, numpr=None):
    ppr = etree.Element(W("pPr"))
    sz = spec.get("sz", 24)
    if keep_next:
        put(ppr, make("w:keepNext"), PPR_ORDER)
    if keep_lines:
        put(ppr, make("w:keepLines"), PPR_ORDER)
    put(ppr, make("w:widowControl"), PPR_ORDER)
    if numpr is not None:
        put(ppr, numpr, PPR_ORDER)
    if bdr_bottom:
        b = make("w:pBdr")
        b.append(make("w:bottom", val="single", sz=str(bdr_bottom), space="1", color="auto"))
        put(ppr, b, PPR_ORDER)
    if tabs:
        t = make("w:tabs")
        for kind, pos, leader in tabs:
            e = make("w:tab", val=kind, pos=str(pos))
            if leader:
                e.set(W("leader"), leader)
            t.append(e)
        put(ppr, t, PPR_ORDER)
    sp = make("w:spacing")
    for key, a in (("before", "before"), ("after", "after")):
        unit, v = spec.get(key, ("pt", 0))
        if unit == "lines":
            sp.set(W(a + "Lines"), str(v))
            sp.set(W(a), str(int(round(v / 100 * sz * 10 * 1.3))))
        else:
            sp.set(W(a), str(v))
    rule, line = spec.get("line", ("auto", 240))
    sp.set(W("line"), str(line))
    sp.set(W("lineRule"), rule)
    put(ppr, sp, PPR_ORDER)
    ind = make("w:ind", left="0", right="0")
    if "hanging" in spec:
        unit, v = spec["hanging"]
        t = tw_of_chars(v, sz) if unit == "chars" else v
        ind.set(W("left"), str(t))
        ind.set(W("hanging"), str(t))
        if unit == "chars":
            ind.set(W("leftChars"), str(v))
            ind.set(W("hangingChars"), str(v))
    else:
        unit, v = spec.get("first", ("chars", 0))
        if unit == "chars":
            ind.set(W("firstLineChars"), str(v))
            ind.set(W("firstLine"), str(tw_of_chars(v, sz)))
        else:
            ind.set(W("firstLineChars"), "0")
            ind.set(W("firstLine"), str(v))
    put(ppr, ind, PPR_ORDER)
    put(ppr, make("w:jc", val=spec.get("jc", "both")), PPR_ORDER)
    if outline is not None:
        put(ppr, make("w:outlineLvl", val=str(outline)), PPR_ORDER)
    return ppr


def build_rpr(spec):
    rpr = etree.Element(W("rPr"))
    f = make("w:rFonts")
    en, cn = spec.get("font_en", "Times New Roman"), spec.get("font_cn", "宋体")
    for a, v in (("ascii", en), ("hAnsi", en), ("eastAsia", cn), ("cs", en)):
        f.set(W(a), v)
    put(rpr, f, RPR_ORDER)
    b = "1" if spec.get("bold") else "0"
    put(rpr, make("w:b", val=b), RPR_ORDER)
    put(rpr, make("w:bCs", val=b), RPR_ORDER)
    i = "1" if spec.get("italic") else "0"
    put(rpr, make("w:i", val=i), RPR_ORDER)
    put(rpr, make("w:color", val="auto"), RPR_ORDER)
    put(rpr, make("w:sz", val=str(spec.get("sz", 24))), RPR_ORDER)
    put(rpr, make("w:szCs", val=str(spec.get("sz", 24))), RPR_ORDER)
    return rpr


def _style_el(styles_el, sid, name, ppr, rpr, *, next_id=None):
    old = styles_el.find(f"{W('style')}[@{W('styleId')}='{sid}']")
    if old is not None:
        styles_el.remove(old)
    s = make("w:style", type="paragraph", customStyle="1", styleId=sid)
    s.append(make("w:name", val=name))
    s.append(make("w:next", val=next_id or sid))
    s.append(make("w:qFormat"))
    s.append(ppr)
    s.append(rpr)
    styles_el.append(s)
    return s


def _builtin(styles_el, name, fallback_id):
    """按名称找内置样式（如 heading 1），没有就新建。只保留名称等基本信息，格式全部重写。"""
    s = None
    for e in styles_el.iterchildren(W("style")):
        n = e.find(W("name"))
        if n is not None and wval(n, "").lower() == name:
            s = e
            break
    if s is None:
        s = make("w:style", type="paragraph", styleId=fallback_id)
        s.append(make("w:name", val=name))
        styles_el.append(s)
    for tag in ("basedOn", "link", "pPr", "rPr", "tblPr", "trPr", "tcPr", "tblStylePr", "next", "qFormat",
                "semiHidden", "unhideWhenUsed"):
        for c in s.findall(W(tag)):
            s.remove(c)
    put(s, make("w:next", val="ZyBody"), STYLE_ORDER)
    put(s, make("w:qFormat"), STYLE_ORDER)
    return s


def build_styles(doc, R, text_w, heading_numpr=None):
    """建好所有样式，返回 {角色: 样式编号}。heading_numpr：{级别: numPr 元素}（自动编号时）。"""
    st = doc.styles.element
    title = spec_for(R, "title")
    title_abs = dict(title)
    title_abs.update(R["title_abstract"])
    title_en = dict(title_abs)
    title_en.update(R["title_en"])
    sty = {}

    def add(sid, spec, **kw):
        nxt = kw.pop("next_id", "ZyBody")
        _style_el(st, sid, CUSTOM[sid][0], build_ppr(spec, **kw), build_rpr(spec), next_id=nxt)

    body = spec_for(R, "body")
    add("ZyBody", body)
    abs_cn = dict(body)
    abs_cn.update(R["abstract"])
    add("ZyAbstract", abs_cn, next_id="ZyAbstract")
    abs_en = dict(abs_cn)
    abs_en.update(R["abstract_en"])
    add("ZyAbstractEn", abs_en, next_id="ZyAbstractEn")
    add("ZyTitle", title, outline=0, keep_next=True)
    add("ZyTitleNoToc", title, keep_next=True)
    add("ZyTitleAbs", title_abs, outline=0, keep_next=True)
    add("ZyTitleEn", title_en, outline=0, keep_next=True)
    # 关键词段在摘要里：在摘要正文格式上改关键词自己的项
    kw = dict(abs_cn)
    kw.update(R["keywords"])
    add("ZyKeywords", kw)
    kw_en = dict(abs_en)
    kw_en.update(R["keywords"])
    add("ZyKeywordsEn", kw_en)
    fig = spec_for(R, "figure")
    fig.setdefault("jc", "center")
    add("ZyFigure", fig, keep_next=True)
    cap = spec_for(R, "caption")
    add("ZyFigCaption", cap)
    tcap = dict(cap)
    for k, kk in (("table_space_before", "before"), ("table_space_after", "after")):
        if k in R["caption"]:
            tcap[kk] = R["caption"][k]
    add("ZyTabCaption", tcap, keep_next=True)
    add("ZyTableText", spec_for(R, "table"), next_id="ZyTableText")
    add("ZyTableNote", spec_for(R, "table_note"))
    eq = spec_for(R, "equation")
    if equation_left(R):
        # 公式左起缩进编排（如「左起空两个字」），编号仍右对齐
        eq["jc"] = "left"
        add("ZyEquation", eq, tabs=[("right", text_w, None)])
    else:
        eq["jc"] = "center"
        eq["first"] = ("chars", 0)
        add("ZyEquation", eq, tabs=[("center", text_w // 2, None), ("right", text_w, None)])
    add("ZyRefEntry", spec_for(R, "references"), next_id="ZyRefEntry")
    hd = spec_for(R, "header")
    add("ZyHeader", hd, bdr_bottom=6 if R["header"]["line_below"] else None)
    add("ZyHeaderEmpty", hd)
    lr = dict(hd)
    lr["jc"] = "left"
    add("ZyHeaderLR", lr, bdr_bottom=6 if R["header"]["line_below"] else None, tabs=[("right", text_w, None)])
    add("ZyFooter", spec_for(R, "footer"))

    for lv in range(1, 5):
        spec = spec_for(R, f"heading{lv}")
        s = _builtin(st, f"heading {lv}", f"Heading{lv}")
        np_ = None
        if heading_numpr and lv in heading_numpr:
            np_ = heading_numpr[lv]
        s.append(build_ppr(spec, outline=lv - 1, keep_next=True, keep_lines=True, numpr=np_))
        s.append(build_rpr(spec))
        sty[f"heading{lv}"] = s.get(W("styleId"))

    toc = spec_for(R, "toc")
    toc["jc"] = "left"
    step_unit, step = R["toc"]["indent_step"]
    for lv in range(1, 5):
        s = _builtin(st, f"toc {lv}", f"TOC{lv}")
        d = dict(toc)
        d["first"] = ("chars", 0)
        d["bold"] = bool(R["toc"]["heading1_bold"] and lv == 1)
        d.update(R[f"toc{lv}"])
        d.pop("hanging", None)
        ppr = build_ppr(d, tabs=[("right", text_w, "dot")])
        ind = ppr.find(W("ind"))
        if step_unit == "chars":
            ind.set(W("left"), str(tw_of_chars((lv - 1) * step, toc.get("sz", 24))))
            ind.set(W("leftChars"), str((lv - 1) * step))
        else:
            ind.set(W("left"), str((lv - 1) * step))
        s.append(ppr)
        s.append(build_rpr(d))
        sty[f"toc{lv}"] = s.get(W("styleId"))

    # 脚注：只在参数里写了 footnote 时改（字体字号默认沿用正文，单倍行距、不缩进）
    if R["footnote"]:
        s = _builtin(st, "footnote text", "FootnoteText")
        put(s, make("w:next", val=s.get(W("styleId"))), STYLE_ORDER)
        fn = spec_for(R, "footnote")
        s.append(build_ppr(fn))
        s.append(build_rpr(fn))
        sty["footnote"] = s.get(W("styleId"))
    return sty


def strip_run(r, keep_bold=True):
    """去掉文字块上的字体、字号等直接格式，保留粗斜体、上下标、下划线等。"""
    rpr = r.find(W("rPr"))
    if rpr is None:
        return
    f = rpr.find(W("rFonts"))
    if f is not None:
        fonts = {(f.get(W(a)) or "").lower() for a in ("ascii", "hAnsi")}
        if not fonts & SYMBOL_FONTS:
            rpr.remove(f)
    tags = ["sz", "szCs", "kern", "spacing", "w", "position", "snapToGrid", "lang", "eastAsianLayout"]
    if not keep_bold:
        tags += ["b", "bCs", "color", "caps"]
    for t in tags:
        for e in rpr.findall(W(t)):
            rpr.remove(e)
