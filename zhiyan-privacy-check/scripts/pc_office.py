"""Word / Excel / PPT 改写：按段落跨 run 替换（格式不变），脱敏和还原共用。需要 lxml。"""
from __future__ import annotations

import io
import posixpath
import re
import zipfile

from lxml import etree

from zy_privacy import ODR, S, W, A, DOCX_P, PPTX_P, XLSX_SI, segments, _xlsx_value

XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
_PRESERVE = {W + "t", W + "delText", W + "instrText", S + "t"}
_PARSER = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True)
_GENERIC_AUTHOR = re.compile(r"(?i)^(?:administrator|admin|user|owner|author|unknown|python-docx|python-pptx|openpyxl|"
                             r"microsoft(?: office)? user|windows user|microsoft office 用户|微软用户|用户|作者|未知|walkthrough|"
                             r"lenovo|dell|hp|asus|thinkpad|apple|mac|wps|kingsoft|\s*)$")
IMG_EXT = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".webp"}
# 只改这些属性（会显示出来或带外部地址的）；坐标、编号、样式类属性不碰
_TEXT_ATTRS = {"Target", "string", "descr", "title", "tooltip", "instr", "name", "alt", "caption", "displayName", "author"}


def generic_author(v: str) -> bool:
    return bool(_GENERIC_AUTHOR.match(v or ""))


def apply_spans(text: str, spans) -> str:
    out, pos = [], 0
    for s, e, r in spans:
        out += [text[pos:s], r]
        pos = e
    out.append(text[pos:])
    return "".join(out)


def rewrite_para(p, spec, spans_fn) -> int:
    """一个段落里按偏移替换，跨 run 的值放进第一个 run，其余 run 删掉对应文字。返回替换处数。"""
    segs = segments(p, spec)
    text = "".join(t for _, t in segs)
    if not text.strip():
        return 0
    spans = spans_fn(text)
    if not spans:
        return 0
    offs, pos = [], 0
    for el, t in segs:
        offs.append((pos, pos + len(t), el))
        pos += len(t)
    cur = [t for _, t in segs]
    for s, e, repl in reversed(spans):
        first = True
        for i, (a, b, el) in enumerate(offs):
            if el is None or b <= s or a >= e or (a == b):
                continue
            ls, le = max(s, a) - a, min(e, b) - a
            cur[i] = cur[i][:ls] + (repl if first else "") + cur[i][le:]
            first = False
        if first:  # 整段都落在分隔符上（极少见），放到后面最近的文字节点
            for i, (a, b, el) in enumerate(offs):
                if el is not None and a >= e:
                    cur[i] = repl + cur[i]
                    break
    for i, (el, t) in enumerate(segs):
        if el is not None and cur[i] != t:
            el.text = cur[i]
            if el.tag in _PRESERVE:
                el.set(XML_SPACE, "preserve")
    return len(spans)


def _local(tag) -> str:
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


class Ctx:
    """mode: redact（脱敏，清作者）| restore（还原）。"""

    def __init__(self, spans_fn, mode="redact", author_fn=None, cells=None, whole=None, drop_images=False):
        self.spans_fn = spans_fn
        self.mode = mode
        self.author_fn = author_fn or (lambda v: v)
        self.cells = cells or {}       # {(部件, 单元格): 代号}，整格换掉
        self.whole = whole or {}       # {单元格原值: 代号}，共享字符串整条换掉
        self.drop_images = drop_images
        self.count = 0
        self.notes: list[str] = []

    def text(self, s: str | None) -> str | None:
        if not s or not s.strip():
            return s
        spans = self.spans_fn(s)
        if not spans:
            return s
        self.count += len(spans)
        return apply_spans(s, spans)


def _inline(c, text):
    for ch in list(c):
        if _local(ch.tag) in ("v", "f", "is"):
            c.remove(ch)
    c.set("t", "inlineStr")
    is_ = etree.SubElement(c, S + "is")
    t = etree.SubElement(is_, S + "t")
    t.text = text
    t.set(XML_SPACE, "preserve")


def _sheet_cells(root, part, ctx: Ctx):
    for c in root.iter(S + "c"):
        ref, t = c.get("r"), c.get("t")
        if ctx.mode == "redact" and (part, ref) in ctx.cells:
            _inline(c, ctx.cells[(part, ref)])
            ctx.count += 1
            continue
        if t in ("s", "inlineStr", "b", "e"):
            continue
        v = c.find(S + "v")
        if v is None or not v.text:
            continue
        raw = _xlsx_value(v.text) if t != "str" else v.text
        new = ctx.text(raw)
        if new != raw:
            if t == "str" and c.find(S + "f") is None:
                v.text = new
            else:
                _inline(c, new)


def _authors(root, ctx: Ctx):
    for el in root.iter():
        if not isinstance(el.tag, str):
            continue
        ln = _local(el.tag)
        for k in list(el.attrib):
            lk = _local(k)
            v = el.get(k)
            if lk in ("author", "displayName") or (lk == "name" and ln in ("cmAuthor", "author")):
                el.set(k, ctx.author_fn(v))
            elif lk in ("initials", "userId", "providerId") and ln in ("comment", "cmAuthor", "author", "person", "presenceInfo"):
                el.set(k, "")
        if ln == "author" and el.tag.startswith(S) and el.text:
            el.text = ctx.author_fn(el.text.strip())


def _props(root, name, ctx: Ctx):
    clear = {"docProps/core.xml": ("creator", "lastModifiedBy"), "docProps/app.xml": ("Company", "Manager")}.get(name, ())
    for el in root:
        if _local(el.tag) in clear and el.text:
            el.text = ""


def _generic(root, ctx: Ctx, skip_v: bool):
    """段落之外的零散文字和属性（超链接地址、图表、批注线程、自定义属性、水印等）。"""
    for el in root.iter():
        if not isinstance(el.tag, str):
            continue
        if not (skip_v and el.tag == S + "v"):
            new = ctx.text(el.text)
            if new != el.text:
                el.text = new
                if el.tag in _PRESERVE:
                    el.set(XML_SPACE, "preserve")
        new = ctx.text(el.tail)
        if new != el.tail:
            el.tail = new
        for k, v in el.attrib.items():
            if _local(k) not in _TEXT_ATTRS or not v:
                continue
            new = ctx.text(v)
            if new != v:
                el.set(k, new)


def _rewrite_xml(data: bytes, name: str, ctx: Ctx) -> bytes:
    try:
        tree = etree.parse(io.BytesIO(data), _PARSER)
    except etree.XMLSyntaxError:
        ctx.notes.append(f"{name} 不是标准 XML，没有改")
        return data
    root = tree.getroot()
    before = ctx.count
    for p in root.iter(W + "p"):
        ctx.count += rewrite_para(p, DOCX_P, ctx.spans_fn)
    for p in root.iter(A + "p"):
        ctx.count += rewrite_para(p, PPTX_P, ctx.spans_fn)
    whole = ctx.whole

    def si_fn(text):
        if ctx.mode == "redact" and text.strip() in whole:
            return [(0, len(text), whole[text.strip()])]
        return ctx.spans_fn(text)
    for tag in ("si", "is", "text"):
        for el in root.iter(S + tag):
            ctx.count += rewrite_para(el, XLSX_SI, si_fn)
    is_sheet = bool(re.fullmatch(r"xl/worksheets/[^/]+\.xml", name))
    if is_sheet:
        _sheet_cells(root, name, ctx)
    if ctx.mode == "redact":
        _authors(root, ctx)
        _props(root, name, ctx)
    _generic(root, ctx, skip_v=is_sheet)
    changed = ctx.count != before or ctx.mode == "redact"
    if not changed:
        return data
    return etree.tostring(tree, xml_declaration=True, encoding="UTF-8", standalone=tree.docinfo.standalone)


def _blank_image(data: bytes, ext: str) -> bytes | None:
    try:
        from PIL import Image
        with Image.open(io.BytesIO(data)) as im:
            size, fmt = im.size, (im.format or ext.lstrip(".").upper())
        out = io.BytesIO()
        Image.new("RGB", size, "white").save(out, {"JPG": "JPEG", "TIF": "TIFF"}.get(fmt, fmt))
        return out.getvalue()
    except Exception:  # noqa: BLE001
        return None


def _drop_thumbnail(entries: dict, order: list):
    thumbs = [n for n in order if re.fullmatch(r"docProps/thumbnail\.\w+", n)]
    if not thumbs:
        return
    for n in thumbs:
        order.remove(n)
        entries.pop(n, None)
    for part in ("_rels/.rels", "[Content_Types].xml"):
        if part not in entries:
            continue
        root = etree.fromstring(entries[part][1], _PARSER)
        for el in list(root):
            v = el.get("Target") or el.get("PartName") or ""
            if any(v.lstrip("/") == t for t in thumbs):
                root.remove(el)
        entries[part] = (entries[part][0], etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True))


def rewrite_ooxml(data: bytes, ctx: Ctx) -> bytes:
    zin = zipfile.ZipFile(io.BytesIO(data))
    order = [i.filename for i in zin.infolist()]
    entries = {i.filename: (i, zin.read(i.filename)) for i in zin.infolist()}
    if ctx.mode == "redact":
        _drop_thumbnail(entries, order)
    for name in order:
        info, raw = entries[name]
        low = name.lower()
        ext = posixpath.splitext(low)[1]
        if name == "[Content_Types].xml":
            continue
        if ext in (".xml", ".rels"):
            entries[name] = (info, _rewrite_xml(raw, name, ctx))
        elif "/embeddings/" in low and ext in (".xlsx", ".docx", ".pptx", ".xlsm", ".docm", ".pptm"):
            try:
                sub = Ctx(ctx.spans_fn, ctx.mode, ctx.author_fn, drop_images=ctx.drop_images)
                entries[name] = (info, rewrite_ooxml(raw, sub))
                ctx.count += sub.count
            except Exception:  # noqa: BLE001
                ctx.notes.append(f"嵌入的文件 {posixpath.basename(name)} 没能处理")
        elif "/embeddings/" in low and ctx.mode == "redact":
            ctx.notes.append(f"嵌入的对象 {posixpath.basename(name)} 里的内容没法处理，请在 Office 里打开看一下或删掉")
        elif "/media/" in low and ctx.drop_images and ctx.mode == "redact":
            blank = _blank_image(raw, ext) if ext in IMG_EXT else None
            if blank:
                entries[name] = (info, blank)
            else:
                ctx.notes.append(f"图片 {posixpath.basename(name)}（{ext or '未知格式'}）没能换成空白，请自己看一下")
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for name in order:
            info, raw = entries[name]
            zi = zipfile.ZipInfo(name, date_time=info.date_time)
            zi.compress_type = zipfile.ZIP_STORED if info.compress_type == zipfile.ZIP_STORED else zipfile.ZIP_DEFLATED
            zi.external_attr = info.external_attr
            zout.writestr(zi, raw)
    return out.getvalue()


def has_tracked(data: bytes) -> bool:
    z = zipfile.ZipFile(io.BytesIO(data))
    for n in z.namelist():
        if re.fullmatch(r"word/(document|header\d*|footer\d*|footnotes|endnotes)\.xml", n):
            if re.search(rb"<w:(ins|del|moveFrom|moveTo)[\s>]", z.read(n)):
                return True
    return False


def all_text(data: bytes, depth: int = 0) -> str:
    """压缩包里所有 XML 的文字和属性（复查有没有残留原文用），嵌入的 Office 文件也拆开。"""
    import html
    out = []
    z = zipfile.ZipFile(io.BytesIO(data))
    for n in z.namelist():
        raw = z.read(n)
        ext = posixpath.splitext(n.lower())[1]
        if ext in (".xml", ".rels", ".vml"):
            s = raw.decode("utf-8", errors="replace")
            out.append(html.unescape(re.sub(r"<[^>]*?>", lambda m: " " + " ".join(re.findall(r'"([^"]*)"', m.group())) + " ", s)))
        elif depth < 2 and ext in (".xlsx", ".docx", ".pptx", ".xlsm", ".docm", ".pptm"):
            try:
                out.append(all_text(raw, depth + 1))
            except Exception:  # noqa: BLE001
                pass
    return "\n".join(out)


__all__ = ["Ctx", "rewrite_ooxml", "rewrite_para", "apply_spans", "has_tracked", "all_text", "generic_author", "ODR"]
