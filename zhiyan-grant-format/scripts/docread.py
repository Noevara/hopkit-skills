"""读 Word 申请书 / 模板：逐段文字、标题级别、加粗、蓝色文字、上标引用，页眉页脚、文件属性、批注和修订。"""
from __future__ import annotations

import re
import zipfile
from pathlib import Path

from docxlib import MC_NS, W, Styles, UserError, _in, has_drawing, on, para_runs, run_text, wval, xp


def is_blue(hexval: str | None) -> bool:
    """蓝色系文字（常见的模板填写说明颜色：0000FF、0070C0、4472C4、1F4E79、00B0F0 等）。"""
    if not hexval or not re.fullmatch(r"[0-9A-Fa-f]{6}", hexval):
        return False
    r, g, b = (int(hexval[i:i + 2], 16) for i in (0, 2, 4))
    return b >= 100 and b > r + 60 and b > g + 40


def _run_color(st: Styles, r, p) -> str | None:
    c = st.rpr_lookup(r, p, "color")
    v = wval(c)
    return None if v in (None, "auto") else v


def _read_para(st: Styles, p) -> dict | None:
    pieces = []  # (text, blue, bold, superscript)
    for r in para_runs(p):
        t = run_text(r)
        if not t:
            continue
        va = wval(st.rpr_lookup(r, p, "vertAlign"))
        pieces.append((t, is_blue(_run_color(st, r, p)), on(st.rpr_lookup(r, p, "b")), va == "superscript"))
    text = "".join(x[0] for x in pieces)
    drawing = has_drawing(p)
    if not text.strip() and not drawing:
        return None
    # 蓝色片段（相邻蓝色文字块合并）
    blue_segs, cur = [], []
    for t, blue, _, _ in pieces:
        if blue:
            cur.append(t)
        elif cur:
            blue_segs.append("".join(cur))
            cur = []
    if cur:
        blue_segs.append("".join(cur))
    blue_segs = [s.strip() for s in blue_segs if s.strip()]
    visible = [x for x in pieces if x[0].strip()]
    n_chars = sum(len(re.sub(r"\s", "", x[0])) for x in visible)
    n_blue = sum(len(re.sub(r"\s", "", x[0])) for x in visible if x[1])
    # 上标数字引用（如 ¹²、⁻）转成 [n] 方便核对
    cite = []
    for t, _, _, sup in pieces:
        if sup and re.fullmatch(r"\s*\[?\s*\d{1,3}(?:\s*[-–—,，、]\s*\d{1,3})*\s*\]?\s*", t):
            inner = t.strip().strip("[]")
            cite.append(f"[{inner}]")
        else:
            cite.append(t)
    sid = st.para_style_id(p)
    return {
        "text": text, "flat": re.sub(r"\s+", " ", text).strip(), "cite_text": "".join(cite),
        "level": st.outline_level(p), "style": st.name(sid) if sid else "",
        "bold": bool(visible) and all(x[2] for x in visible),
        "blue_chars": n_blue, "chars": n_chars, "blue_segs": blue_segs,
        "in_table": _in(p, (W("tbl"),)), "drawing": drawing,
    }


def read_docx(path: Path, what: str = "申请书") -> dict:
    try:
        import docx  # python-docx
    except ImportError as e:  # pragma: no cover
        raise UserError("缺少 python-docx。请用技能命令运行（会自动准备环境）") from e
    suf = path.suffix.lower()
    if suf == ".doc":
        raise UserError(f"{what}是旧版 .doc，请在 Word / WPS 里「另存为」.docx 后再运行")
    if suf == ".pdf":
        raise UserError(f"{what}不支持 PDF，请用 .docx（申报系统一般提供 Word 模板下载）")
    if suf != ".docx":
        raise UserError(f"{what}请用 .docx 文件（现在是 {suf or '无扩展名'}）")
    try:
        d = docx.Document(str(path))
    except Exception as e:
        raise UserError(f"无法读取{what} {path.name}：{e}。请确认是 Word 2007 及以后的 .docx，且没有加密") from e
    st = Styles(d.styles.element if d.styles is not None else None)

    paras = []
    for p in d.element.body.iter(W("p")):
        if _in(p, (f"{{{MC_NS}}}Fallback",)):
            continue
        info = _read_para(st, p)
        if info is None:
            continue
        info["i"] = len(paras) + 1
        paras.append(info)

    hf = []
    seen = set()
    for k, sec in enumerate(d.sections, 1):
        for label, part in (("页眉", sec.header), ("页脚", sec.footer), ("首页页眉", sec.first_page_header),
                            ("首页页脚", sec.first_page_footer), ("偶数页页眉", sec.even_page_header),
                            ("偶数页页脚", sec.even_page_footer)):
            try:
                if part.is_linked_to_previous:  # 第 1 节表示没有页眉页脚；后面的节与前一节相同
                    continue
                t = "\n".join(pp.text for pp in part.paragraphs).strip()
            except Exception:
                continue
            if t and (label, t) not in seen:
                seen.add((label, t))
                hf.append((label, t))

    cp = d.core_properties
    props = {"作者": cp.author or "", "最后修改者": cp.last_modified_by or "", "标题": cp.title or "",
             "主题": cp.subject or "", "备注": cp.comments or "", "单位": ""}
    comments, revisions = [], set()
    try:
        with zipfile.ZipFile(path) as z:
            names = set(z.namelist())
            if "docProps/app.xml" in names:
                m = re.search(r"<(?:\w+:)?Company>([^<]*)</", z.read("docProps/app.xml").decode("utf-8", "ignore"))
                if m:
                    props["单位"] = m.group(1).strip()
            if "word/comments.xml" in names:
                from lxml import etree
                root = etree.fromstring(z.read("word/comments.xml"))
                for c in root.iter(W("comment")):
                    txt = "".join(t.text or "" for t in c.iter(W("t"))).strip()
                    comments.append((c.get(W("author")) or "", txt))
    except zipfile.BadZipFile as e:
        raise UserError(f"{path.name} 不是有效的 .docx 文件") from e
    for el in xp(d.element.body, ".//w:ins | .//w:del"):
        revisions.add(el.get(W("author")) or "（未署名）")

    return {"paras": paras, "hf": hf, "props": props, "comments": comments, "revisions": sorted(revisions),
            "images": sum(1 for p in paras if p["drawing"]), "tables": len(d.tables)}
