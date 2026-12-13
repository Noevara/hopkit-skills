"""从学校模板 docx 读出各类段落的格式和页面设置，转成排版方案里的 format 改动。"""
from __future__ import annotations

from docx import Document

from classify import classify
from docxlib import W, Styles, UserError, on, wval
from fmtprofile import size_name

ROLE_TO_SECTION = {"body": "body", "heading1": "heading1", "heading2": "heading2", "heading3": "heading3",
                   "heading4": "heading4", "title": "title", "figure_caption": "caption", "table_note": "table_note",
                   "reference": "references"}
JC_CN = {"left": "左对齐", "start": "左对齐", "center": "居中", "right": "右对齐", "end": "右对齐", "both": "两端对齐",
         "distribute": "两端对齐"}


def _para_format(st: Styles, p):
    d = {}
    r = next((r for r in p.iter(W("r")) if "".join(t.text or "" for t in r.iter(W("t"))).strip()), None)
    f = st.rpr_lookup(r, p, "rFonts")
    if f is not None:
        # 有的模板字体名写成「宋体;SimSun」，Word 只认第一个
        cn = (f.get(W("eastAsia")) or "").split(";")[0].strip()
        en = (f.get(W("ascii")) or "").split(";")[0].strip()
        if cn:
            d["font_cn"] = cn
        # 西文字体是中文字体（模板没单独设西文字体）时不读，英文仍用 Times New Roman
        if en and en.isascii():
            d["font_en"] = en
    sz = st.rpr_lookup(r, p, "sz")
    if sz is not None:
        d["size"] = size_name(int(wval(sz, "21")))
    d["bold"] = on(st.rpr_lookup(r, p, "b"))
    jc = st.ppr_lookup(p, "jc")
    d["align"] = JC_CN.get(wval(jc, "left"), "左对齐") if jc is not None else "左对齐"
    sp = st.ppr_lookup(p, "spacing")
    if sp is not None:
        line, rule = sp.get(W("line")), sp.get(W("lineRule"), "auto")
        if line:
            d["line_spacing"] = round(int(line) / 240, 2) if rule == "auto" else \
                (f"{int(line) / 20:g}磅" if rule == "exact" else f"最小{int(line) / 20:g}磅")
        for k, a, al in (("space_before", "before", "beforeLines"), ("space_after", "after", "afterLines")):
            if sp.get(W(al)):
                d[k] = f"{int(sp.get(W(al))) / 100:g}行"
            elif sp.get(W(a)):
                d[k] = int(sp.get(W(a))) / 20
    ind = st.ppr_lookup(p, "ind")
    if ind is not None:
        if ind.get(W("firstLineChars")):
            d["first_indent"] = int(ind.get(W("firstLineChars"))) / 100
        elif ind.get(W("firstLine")):
            d["first_indent"] = f"{int(ind.get(W('firstLine'))) / 567:.2f}厘米"
        if ind.get(W("hangingChars")):
            d["hanging_indent"] = int(ind.get(W("hangingChars"))) / 100
    return d


def read_template(path):
    try:
        doc = Document(str(path))
    except Exception:
        raise UserError(f"学校模板「{path}」打不开。请确认是 .docx 格式（.doc 请先用 Word 另存为 .docx）。")
    st = Styles(doc.styles.element)
    out, notes = {}, []
    try:
        S = classify(doc)
        for role, sec in ROLE_TO_SECTION.items():
            b = next((b for b in S.blocks if b.role == role and b.kind == "p" and b.text), None)
            if b is not None:
                out[sec] = _para_format(st, b.el)
                notes.append(f"{sec} ← 模板 {b.id}「{b.text[:16]}」")
        caps = [b.info["cap"] for b in S.blocks if b.role in ("figure_caption", "table_caption") and b.info.get("cap")]
        seps = {c["sep"] for c in caps if c.get("chapter") is not None and c.get("sep")}
        if len(seps) == 1:
            out.setdefault("caption", {})["separator"] = seps.pop()
            word_gap = [b.text[len(b.info["cap"]["word"])] in " \u3000" for b in S.blocks
                        if b.role in ("figure_caption", "table_caption") and b.info.get("cap")
                        and not b.info["cap"].get("cont") and len(b.text) > len(b.info["cap"]["word"])
                        and b.text.startswith(b.info["cap"]["word"])]
            if word_gap and all(word_gap):
                out["caption"]["space_after_word"] = True
            notes.append(f"图表编号分隔符 ← 模板图表题「{out['caption']['separator']}」")
        eseps = {b.info["eq"]["sep"] for b in S.equations if b.info.get("eq") and b.info["eq"].get("chapter") is not None}
        if len(eseps) == 1:
            out["equation"] = {"separator": eseps.pop()}
            notes.append(f"公式编号分隔符 ← 模板公式编号「{out['equation']['separator']}」")
        body_sect = None
        for b in S.blocks[S.parts["body_start"]:]:
            s = b.el.find(f"{W('pPr')}/{W('sectPr')}") if b.kind == "p" else None
            if s is not None:
                body_sect = s
                break
        if body_sect is None:
            body_sect = doc.element.body.find(W("sectPr"))
    except UserError:
        notes.append("模板里没有识别出章节结构，只读取了页面设置")
        body_sect = doc.element.body.find(W("sectPr"))
    if body_sect is not None:
        pg = {}
        m = body_sect.find(W("pgMar"))
        if m is not None:
            for k, a in (("margin_top", "top"), ("margin_bottom", "bottom"), ("margin_left", "left"),
                         ("margin_right", "right"), ("header_distance", "header"), ("footer_distance", "footer"),
                         ("gutter", "gutter")):
                if m.get(W(a)) is not None:
                    pg[k] = round(abs(int(m.get(W(a)))) / 567, 2)
        s = body_sect.find(W("pgSz"))
        if s is not None and s.get(W("w")):
            w, h = sorted((int(s.get(W("w"))), int(s.get(W("h")))))
            pg["size"] = "A4" if abs(w - 11906) < 60 and abs(h - 16838) < 60 else f"{w / 567:.1f}x{h / 567:.1f}"
        if pg:
            out["page"] = pg
            notes.append("page ← 模板正文所在节的纸张和页边距")
        texts = []
        for sec in doc.sections:
            for h in (sec.header, sec.even_page_header):
                try:
                    t = "".join(p.text for p in h.paragraphs).strip()
                except Exception:
                    t = ""
                if t:
                    texts.append(t)
        if texts:
            out["header"] = {"text": max(set(texts), key=texts.count)}
            notes.append(f"页眉文字 ← 模板页眉「{out['header']['text']}」")
    return out, notes
