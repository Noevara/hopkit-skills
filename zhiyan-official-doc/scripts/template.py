"""套用用户自己提供的单位红头模板：保留模板里的版头（发文机关标志、发文字号、红色分隔线），删掉其余内容。"""
from __future__ import annotations

from pathlib import Path

from docxlib import W, UserError, iter_blocks, ptext, xp

MARKERS = ("【正文】", "{{正文}}", "正文从这里开始", "【标题】", "{{标题}}")
WAS_TOP = 20


def _is_rule(el):
    """是不是分隔线：段落带边框，或者里面有画出来的线条。"""
    if el.tag != W("p"):
        return False
    if xp(el, "./w:pPr/w:pBdr/*[@w:val!='nil' and @w:val!='none']"):
        return True
    if xp(el, ".//v:line | .//v:shape[contains(@style,'line')] | .//a:prstGeom[@prst='line'] | "
              ".//a:prstGeom[@prst='straightConnector1']"):
        return True
    return False


def load_template(path: Path):
    """返回 (文档, 保留的版头块数, 版头文字列表, 说明)。"""
    from docx import Document
    if not path.exists():
        raise UserError(f"找不到红头模板「{path}」。")
    if path.suffix.lower() != ".docx":
        raise UserError("红头模板要是 .docx 文件。.doc 或 .wps 请先用 Word / WPS「另存为」.docx。")
    try:
        doc = Document(str(path))
    except Exception:
        raise UserError(f"红头模板「{path.name}」打不开，请用 Word 另存为一份新的 .docx 再试。")
    body = doc.element.body
    blocks = list(iter_blocks(body))
    cut, how = None, ""
    for i, b in enumerate(blocks):
        if b.tag == W("p") and any(m in ptext(b) for m in MARKERS):
            cut, how = i, "模板里的「【正文】」标记之前"
            break
    if cut is None:
        rules = [i for i, b in enumerate(blocks[:WAS_TOP]) if _is_rule(b)]
        if rules:
            cut, how = rules[-1] + 1, "模板里分隔线（含分隔线）之前"
    if cut is None:
        texts = [ptext(b).strip() for b in blocks if b.tag == W("p") and ptext(b).strip()]
        if len(texts) <= 4 and not any(t.startswith("关于") for t in texts):
            cut, how = len(blocks), "模板全部内容（模板里没有分隔线和【正文】标记）"
    if cut is None or cut == 0:
        raise UserError("在红头模板里没找到版头的结束位置。请用 Word 打开模板，在红色分隔线下面单独一行写上「【正文】」，"
                        "保存后再运行；「【正文】」及以下的内容会被换成你的公文。")
    keep = blocks[:cut]
    for b in blocks[cut:]:
        b.getparent().remove(b)
    # 去掉版头末尾的空段落（标题前的空行由排版统一加）
    while keep and keep[-1].tag == W("p") and not ptext(keep[-1]).strip() and not _is_rule(keep[-1]) \
            and not xp(keep[-1], ".//w:drawing | .//w:pict"):
        keep[-1].getparent().remove(keep[-1])
        keep.pop()
    # 内容控件里的块提到顶层，便于计数
    for b in keep:
        if b.getparent() is not body:
            sdt = b.getparent().getparent()
            if sdt.tag == W("sdt") and sdt.getparent() is body:
                sdt.addprevious(b)
    for s in list(body.iterchildren(W("sdt"))):
        body.remove(s)
    texts = [ptext(b).strip() for b in keep if b.tag == W("p") and ptext(b).strip()]
    return doc, len(keep), texts, f"保留了{how}的 {len(keep)} 段作为版头"
