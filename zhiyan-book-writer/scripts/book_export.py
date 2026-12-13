"""书稿导出：Word（python-docx）、EPUB 3（标准库 zipfile）、PDF（本机 Chrome / Edge 打印）。正文共用 book_md 的解析结果。"""
from __future__ import annotations

import datetime as dt
import html
import json
import os
import re
import shutil
import subprocess
import tempfile
import uuid
import zipfile
from dataclasses import dataclass
from pathlib import Path

import book_md as bm
import zy_media as zm

HERE = Path(__file__).resolve().parent
SIZES = {"A4": (210, 297), "B5": (176, 250), "A5": (148, 210), "16开": (185, 260)}
IMG_TYPES = {".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".gif": "image/gif", ".svg": "image/svg+xml",
             ".webp": "image/webp"}
LATIN = "Times New Roman"
BODY_CN, HEAD_CN = "宋体", "黑体"


@dataclass
class ChapterIn:
    title: str
    body: str
    basis: str
    base_dir: Path  # 图片相对路径的起点
    label: str


def paper(size: str) -> tuple[int, int]:
    k = (size or "A4").upper().replace("16K", "16开")
    if k not in SIZES:
        raise zm.UserError(f"纸张「{size}」不认识，可以写：{'、'.join(SIZES)}")
    return SIZES[k]


def find_image(src: str, ch: ChapterIn) -> Path | None:
    if re.match(r"^[a-z]+://", src):
        return None
    for base in (ch.base_dir, ch.base_dir.parent):
        p = (base / src).resolve()
        if p.is_file():
            return p
    return None


def parsed(chapters: list[ChapterIn]) -> list[tuple[ChapterIn, bm.Chapter]]:
    return [(c, bm.parse(c.body)) for c in chapters]


def toc_entries(items) -> list[tuple[int, str, str]]:
    """[(级别, 文字, 锚点)]：章是 1，节（##）是 2。"""
    out = []
    for i, (c, doc) in enumerate(items, 1):
        out.append((1, c.title, f"ch{i:02d}"))
        k = 0
        for b in doc.blocks:
            if b.kind == "h" and b.level == 2:
                k += 1
                out.append((2, bm.plain(b.runs), f"ch{i:02d}-s{k}"))
    return out


def basis_list(chapters: list[ChapterIn], meta: dict) -> str:
    out = [f"# 依据清单：{meta['title']}", "", f"导出时间：{dt.datetime.now():%Y-%m-%d %H:%M}。每章「写作依据」汇总在这里，不进正文。"
           "交稿前请本人逐条核对，尤其是标了「本人口述」的。", ""]
    for c in chapters:
        out += [f"## {c.title}", ""]
        items = zm.bullet_items(c.basis)
        out += [f"- {it}" for it in items] if items else ["- （这一章没写依据）"]
        ph = zm.placeholders(c.body)
        if ph:
            out += ["", f"还有 {len(ph)} 处【待填写】：" + "；".join(dict.fromkeys(ph))]
        out.append("")
    return "\n".join(out)


# ---------------------------------------------------------------- HTML（EPUB 和 PDF 共用）

def runs_html(runs: list[bm.Run], note_href=None) -> str:
    out = []
    for r in runs:
        if r.note:
            href = note_href(r.note) if note_href else None
            out.append(f'<sup><a class="noteref" epub:type="noteref" href="{href}" id="ref-{r.note}">{r.note}</a></sup>'
                       if href else f"<sup>{html.escape(r.note)}</sup>")
            continue
        t = html.escape(r.text)
        t = bm.PH.sub(lambda m: f'<span class="todo">{m.group(0)}</span>', t)
        if r.code:
            t = f"<code>{t}</code>"
        if r.italic:
            t = f"<em>{t}</em>"
        if r.bold:
            t = f"<strong>{t}</strong>"
        if r.href and re.match(r"^(https?|mailto):", r.href):
            t = f'<a href="{html.escape(r.href, quote=True)}">{t}</a>'
        out.append(t)
    return "".join(out)


def blocks_html(c: ChapterIn, doc: bm.Chapter, i: int, img_url, note_href, warn: list[str]) -> str:
    out, k = [], 0
    for b in doc.blocks:
        if b.kind == "h":
            lv = min(max(b.level, 2), 4)
            if b.level == 2:
                k += 1
                out.append(f'<h2 id="ch{i:02d}-s{k}">{runs_html(b.runs, note_href)}</h2>')
            else:
                out.append(f"<h{lv}>{runs_html(b.runs, note_href)}</h{lv}>")
        elif b.kind == "p":
            out.append(f"<p>{runs_html(b.runs, note_href)}</p>")
        elif b.kind == "caption":
            out.append(f'<p class="caption">{runs_html(b.runs, note_href)}</p>')
        elif b.kind in ("ul", "ol"):
            out.append(f"<{b.kind}>" + "".join(f"<li>{runs_html(it, note_href)}</li>" for it in b.items) + f"</{b.kind}>")
        elif b.kind == "quote":
            out.append("<blockquote>" + "".join(f"<p>{runs_html(it, note_href)}</p>" for it in b.items) + "</blockquote>")
        elif b.kind == "table":
            head, *rows = b.rows
            out.append("<table><thead><tr>" + "".join(f"<th>{runs_html(x, note_href)}</th>" for x in head) + "</tr></thead><tbody>"
                       + "".join("<tr>" + "".join(f"<td>{runs_html(x, note_href)}</td>" for x in r) + "</tr>" for r in rows)
                       + "</tbody></table>")
        elif b.kind == "img":
            p = find_image(b.src, c)
            url = img_url(p) if p else None
            if not url:
                warn.append(f"{c.label}：找不到图片 {b.src}，没放进去")
                out.append(f'<p class="caption todo">【缺图：{html.escape(b.src)}】</p>')
                continue
            cap = f'<figcaption>{html.escape(b.caption)}</figcaption>' if b.caption else ""
            out.append(f'<figure><img src="{html.escape(url, quote=True)}" alt="{html.escape(b.alt, quote=True)}"/>{cap}</figure>')
        elif b.kind == "code":
            out.append(f"<pre><code>{html.escape(b.text)}</code></pre>")
        elif b.kind == "hr":
            out.append('<hr/>')
    if doc.notes:
        out.append('<section class="notes" epub:type="footnotes"><h4>注释</h4><ol>')
        for n, runs in doc.notes:
            out.append(f'<li id="note-{i:02d}-{n}" epub:type="footnote">{runs_html(runs)}</li>')
        out.append("</ol></section>")
    return "\n".join(out)


BOOK_CSS = """
body { font-family: "Songti SC", "STSong", "SimSun", "Noto Serif CJK SC", "Source Han Serif SC", serif; line-height: 1.75; }
h1, h2, h3, h4, .title { font-family: "PingFang SC", "Heiti SC", "Microsoft YaHei", "SimHei", "Noto Sans CJK SC", sans-serif; }
h1 { font-size: 1.6em; text-align: center; margin: 2em 0 1.5em; }
h2 { font-size: 1.25em; margin: 1.6em 0 .8em; }
h3 { font-size: 1.08em; margin: 1.2em 0 .6em; }
h4 { font-size: 1em; margin: 1em 0 .5em; }
p { text-indent: 2em; margin: 0 0 .4em; text-align: justify; }
li p, blockquote p, td p, .notes p { text-indent: 0; }
blockquote { margin: .8em 2em; color: #444; }
blockquote p { text-indent: 0; }
figure { margin: 1em 0; text-align: center; page-break-inside: avoid; break-inside: avoid; }
figure img { max-width: 100%; max-height: 70vh; }
figcaption, p.caption { text-indent: 0; text-align: center; font-size: .9em; margin: .3em 0 .8em; }
table { border-collapse: collapse; margin: .5em auto 1em; font-size: .9em; }
th, td { border: 1px solid #000; padding: .25em .6em; vertical-align: top; }
th { background: #f2f2f2; }
pre { font-family: Menlo, Consolas, monospace; font-size: .82em; background: #f6f6f6; padding: .6em .8em; white-space: pre-wrap; word-break: break-all; }
code { font-family: Menlo, Consolas, monospace; font-size: .9em; }
.todo { background: #ffef5c; }
.notes { margin-top: 2em; border-top: 1px solid #999; font-size: .85em; }
.notes h4 { display: none; }
sup a { text-decoration: none; }
nav ol { list-style: none; padding-left: 0; }
nav ol ol { padding-left: 2em; }
"""


# ---------------------------------------------------------------- EPUB

def _xhtml(title: str, body: str, lang: str) -> str:
    return (f'<?xml version="1.0" encoding="utf-8"?>\n<!DOCTYPE html>\n'
            f'<html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops" xml:lang="{lang}" lang="{lang}">\n'
            f'<head><meta charset="utf-8"/><title>{html.escape(title)}</title>'
            f'<link rel="stylesheet" type="text/css" href="../styles/book.css"/></head>\n<body>\n{body}\n</body>\n</html>\n')


def export_epub(chapters: list[ChapterIn], meta: dict, out: Path, cover: Path | None = None, **_) -> Path:
    items = parsed(chapters)
    lang = meta.get("lang", "zh-CN")
    images: dict[Path, str] = {}
    warn: list[str] = []

    def img_url(p: Path) -> str | None:
        if p.suffix.lower() not in IMG_TYPES:
            warn.append(f"{p.name} 的格式 EPUB 不支持，请换成 png 或 jpg")
            return None
        if p not in images:
            images[p] = f"img{len(images) + 1:03d}{p.suffix.lower()}"
        return f"../images/{images[p]}"

    files: list[tuple[str, str, str]] = []  # (id, 路径, 内容)
    for i, (c, doc) in enumerate(items, 1):
        body = f'<section epub:type="chapter" id="ch{i:02d}"><h1>{html.escape(c.title)}</h1>\n' + blocks_html(
            c, doc, i, img_url, lambda n, i=i: f"#note-{i:02d}-{n}", warn) + "\n</section>"
        files.append((f"ch{i:02d}", f"text/ch{i:02d}.xhtml", _xhtml(c.title, body, lang)))

    title, author = meta["title"], meta.get("author") or ""
    title_page = (f'<section epub:type="titlepage" class="titlepage"><h1 class="title">{html.escape(title)}</h1>'
                  + (f'<p style="text-align:center;text-indent:0">{html.escape(meta["subtitle"])}</p>' if meta.get("subtitle") else "")
                  + (f'<p style="text-align:center;text-indent:0;margin-top:3em">{html.escape(author)}</p>' if author else "")
                  + "</section>")
    files.insert(0, ("titlepage", "text/titlepage.xhtml", _xhtml(title, title_page, lang)))

    toc = toc_entries(items)
    nav, open_sub = ['<nav epub:type="toc" id="toc"><h1>目录</h1><ol>'], False
    for k, (lv, text, anchor) in enumerate(toc):
        ch = anchor.split("-")[0]
        href = f"ch{ch[2:]}.xhtml" + (f"#{anchor}" if lv == 2 else "")
        if lv == 1:
            if open_sub:
                nav.append("</ol></li>")
                open_sub = False
            elif k:
                nav.append("</li>")
            nav.append(f'<li><a href="{href}">{html.escape(text)}</a>')
        else:
            if not open_sub:
                nav.append("<ol>")
                open_sub = True
            nav.append(f'<li><a href="{href}">{html.escape(text)}</a></li>')
    nav.append("</ol></li></ol></nav>" if open_sub else ("</li></ol></nav>" if toc else "</ol></nav>"))
    landmarks = ('<nav epub:type="landmarks" hidden=""><ol><li><a epub:type="bodymatter" href="ch01.xhtml">正文</a></li></ol></nav>'
                 if items else "")
    files.insert(1, ("nav", "text/nav.xhtml", _xhtml("目录", "".join(nav) + landmarks, lang)))

    uid = "urn:uuid:" + str(uuid.uuid5(uuid.NAMESPACE_URL, "zhiyan-book:" + title + ":" + author))
    modified = dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    manifest = ['<item id="css" href="styles/book.css" media-type="text/css"/>',
                '<item id="ncx" href="toc.ncx" media-type="application/x-dtbncx+xml"/>']
    for fid, path, _ in files:
        prop = ' properties="nav"' if fid == "nav" else ""
        manifest.append(f'<item id="{fid}" href="{path}" media-type="application/xhtml+xml"{prop}/>')
    for p, name in images.items():
        manifest.append(f'<item id="{name.replace(".", "_")}" href="images/{name}" media-type="{IMG_TYPES[p.suffix.lower()]}"/>')
    cover_meta = ""
    if cover:
        if cover.suffix.lower() not in (".jpg", ".jpeg", ".png"):
            raise zm.UserError("封面图要用 jpg 或 png")
        manifest.append(f'<item id="cover-image" href="images/cover{cover.suffix.lower()}" '
                        f'media-type="{IMG_TYPES[cover.suffix.lower()]}" properties="cover-image"/>')
        cover_meta = '<meta name="cover" content="cover-image"/>'
        cover_page = (f'<section epub:type="cover" style="text-align:center"><img src="../images/cover{cover.suffix.lower()}" '
                      f'alt="封面" style="max-width:100%;max-height:100vh"/></section>')
        files.insert(0, ("cover", "text/cover.xhtml", _xhtml(title, cover_page, lang)))
        manifest.insert(2, '<item id="cover" href="text/cover.xhtml" media-type="application/xhtml+xml"/>')
    spine = "".join(f'<itemref idref="{fid}"/>' for fid, _, _ in files)
    opf = f"""<?xml version="1.0" encoding="utf-8"?>
<package xmlns="http://www.idpf.org/2007/opf" version="3.0" unique-identifier="bookid" xml:lang="{lang}">
<metadata xmlns:dc="http://purl.org/dc/elements/1.1/">
<dc:identifier id="bookid">{uid}</dc:identifier>
<dc:title>{html.escape(title)}</dc:title>
<dc:language>{lang}</dc:language>
{f'<dc:creator>{html.escape(author)}</dc:creator>' if author else ''}
<meta property="dcterms:modified">{modified}</meta>
{cover_meta}
</metadata>
<manifest>
{chr(10).join(manifest)}
</manifest>
<spine toc="ncx">{spine}</spine>
</package>
"""
    navpoints, order = [], 0
    for i, (c, _) in enumerate(items, 1):
        order += 1
        navpoints.append(f'<navPoint id="np{order}" playOrder="{order}"><navLabel><text>{html.escape(c.title)}</text></navLabel>'
                         f'<content src="text/ch{i:02d}.xhtml"/></navPoint>')
    ncx = f"""<?xml version="1.0" encoding="utf-8"?>
<ncx xmlns="http://www.daisy.org/z3986/2005/ncx/" version="2005-1">
<head><meta name="dtb:uid" content="{uid}"/><meta name="dtb:depth" content="1"/>
<meta name="dtb:totalPageCount" content="0"/><meta name="dtb:maxPageNumber" content="0"/></head>
<docTitle><text>{html.escape(title)}</text></docTitle>
<navMap>{''.join(navpoints)}</navMap>
</ncx>
"""
    container = ('<?xml version="1.0" encoding="utf-8"?>\n<container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container">'
                 '<rootfiles><rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/></rootfiles></container>\n')
    tmp = out.with_name(out.name + ".tmp")
    with zipfile.ZipFile(tmp, "w") as z:
        z.writestr(zipfile.ZipInfo("mimetype"), "application/epub+zip", compress_type=zipfile.ZIP_STORED)
        z.writestr("META-INF/container.xml", container, compress_type=zipfile.ZIP_DEFLATED)
        z.writestr("OEBPS/content.opf", opf, compress_type=zipfile.ZIP_DEFLATED)
        z.writestr("OEBPS/toc.ncx", ncx, compress_type=zipfile.ZIP_DEFLATED)
        z.writestr("OEBPS/styles/book.css", BOOK_CSS, compress_type=zipfile.ZIP_DEFLATED)
        for _, path, content in files:
            z.writestr(f"OEBPS/{path}", content, compress_type=zipfile.ZIP_DEFLATED)
        for p, name in images.items():
            z.write(p, f"OEBPS/images/{name}", compress_type=zipfile.ZIP_DEFLATED)
        if cover:
            z.write(cover, f"OEBPS/images/cover{cover.suffix.lower()}", compress_type=zipfile.ZIP_DEFLATED)
    os.replace(tmp, out)
    for w in dict.fromkeys(warn):
        print(f"  ⚠ EPUB：{w}")
    return out


# ---------------------------------------------------------------- PDF

def node_exe() -> str:
    exe = os.environ.get("ZHIYAN_NODE") or shutil.which("node")
    if not exe:
        raise zm.UserError("找不到 node（导出 PDF 要用 Node 18 以上），装好后重开终端；或者先只导出 docx、epub")
    return exe


def export_pdf(chapters: list[ChapterIn], meta: dict, out: Path, size: str = "A4", **_) -> Path:
    items = parsed(chapters)
    w, h = paper(size)
    small = w < 180
    warn: list[str] = []
    title = meta["title"]
    parts = [f'<section class="titlepage"><h1 class="title">{html.escape(title)}</h1>'
             + (f'<p class="sub">{html.escape(meta["subtitle"])}</p>' if meta.get("subtitle") else "")
             + (f'<p class="author">{html.escape(meta["author"])}</p>' if meta.get("author") else "") + "</section>"]
    toc = ['<section class="toc"><h1>目录</h1><ul>']
    for lv, text, anchor in toc_entries(items):
        toc.append(f'<li class="l{lv}"><a href="#{anchor}">{html.escape(text)}</a></li>')
    parts.append("".join(toc) + "</ul></section>")
    for i, (c, doc) in enumerate(items, 1):
        parts.append(f'<section class="chapter"><h1 id="ch{i:02d}">{html.escape(c.title)}</h1>\n'
                     + blocks_html(c, doc, i, lambda p: p.as_uri(), lambda n, i=i: f"#note-{i:02d}-{n}", warn) + "</section>")
    css = BOOK_CSS + f"""
@page {{ size: {w}mm {h}mm; margin: {18 if small else 25}mm {16 if small else 22}mm {20 if small else 25}mm; }}
html {{ font-size: {10 if small else 11}pt; }}
section.chapter > h1 {{ break-before: page; margin-top: 3em; }}
.titlepage {{ height: {h - 60}mm; display: flex; flex-direction: column; justify-content: center; text-align: center; }}
.titlepage .title {{ font-size: 2.2em; margin: 0 0 .6em; }}
.titlepage p {{ text-indent: 0; text-align: center; }}
.titlepage .author {{ margin-top: 4em; }}
.toc {{ break-before: page; }}
.toc ul {{ list-style: none; padding: 0; }}
.toc li.l1 {{ margin-top: .6em; font-weight: bold; }}
.toc li.l2 {{ padding-left: 2em; }}
.toc a {{ color: #000; text-decoration: none; }}
a {{ color: #000; }}
h2, h3 {{ break-after: avoid; }}
tr, figure, pre {{ break-inside: avoid; }}
"""
    doc_html = (f'<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8"><title>{html.escape(title)}</title>'
                f"<style>{css}</style></head><body>{''.join(parts)}</body></html>")
    head_t = (f'<div style="font-size:8px;width:100%;text-align:center;color:#666;font-family:sans-serif">'
              f'{html.escape(title)}</div>')
    foot_t = ('<div style="font-size:9px;width:100%;text-align:center;font-family:sans-serif">'
              '<span class="pageNumber"></span></div>')
    with tempfile.TemporaryDirectory(prefix="zy-book-") as td:
        hp = Path(td) / "book.html"
        hp.write_text(doc_html, encoding="utf-8")
        tmp_pdf = Path(td) / "book.pdf"
        job = {"pages": [{"html": str(hp), "pdf": str(tmp_pdf), "timeout": 600_000,
                          "pdfOptions": {"displayHeaderFooter": True, "headerTemplate": head_t, "footerTemplate": foot_t}}]}
        jf = Path(td) / "job.json"
        jf.write_text(json.dumps(job, ensure_ascii=False), encoding="utf-8")
        r = subprocess.run([node_exe(), str(HERE / "zy_render.mjs"), "render", str(jf)], capture_output=True, text=True,
                           encoding="utf-8", errors="replace", timeout=900)
        if r.returncode != 0:
            msg = (r.stderr or r.stdout).strip().removeprefix("错误：") or "生成 PDF 失败"
            raise zm.UserError(msg.replace("出图要打开本机浏览器", "导出 PDF 要打开本机浏览器").replace("出图", "导出 PDF"))
        res = json.loads(r.stdout)
        err = next((p.get("error") for p in res.get("pages", []) if p.get("error")), None)
        if err or not tmp_pdf.exists():
            raise zm.UserError(err or "浏览器没有生成 PDF")
        shutil.move(str(tmp_pdf), out)
    for x in dict.fromkeys(warn):
        print(f"  ⚠ PDF：{x}")
    return out


# ---------------------------------------------------------------- Word

def export_docx(chapters: list[ChapterIn], meta: dict, out: Path, size: str = "A4", **_) -> Path:
    from docx import Document
    from docx.enum.section import WD_SECTION
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_COLOR_INDEX, WD_LINE_SPACING
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Mm, Pt, RGBColor

    items = parsed(chapters)
    w, h = paper(size)
    small = w < 180
    body_pt = 10.5 if small else 12
    d = Document()
    sec = d.sections[0]
    sec.page_width, sec.page_height = Mm(w), Mm(h)
    m = (18, 16) if small else (25, 22)
    sec.top_margin = sec.bottom_margin = Mm(m[0])
    sec.left_margin = sec.right_margin = Mm(m[1])

    def fonts(run, cn, size=None, bold=None, italic=None, mono=False):
        if size:
            run.font.size = Pt(size)
        if bold is not None:
            run.font.bold = bold
        if italic is not None:
            run.font.italic = italic
        latin = "Consolas" if mono else LATIN
        run.font.name = latin
        rpr = run._element.get_or_add_rPr()
        rf = rpr.find(qn("w:rFonts"))
        if rf is None:
            rf = OxmlElement("w:rFonts")
            rpr.insert(0, rf)
        for k in ("w:ascii", "w:hAnsi", "w:cs"):
            rf.set(qn(k), latin)
        rf.set(qn("w:eastAsia"), cn)

    def style_fonts(name, cn, size, bold, before, after, color=True):
        st = d.styles[name]
        st.font.size = Pt(size)
        st.font.bold = bold
        st.font.name = LATIN
        if color:
            st.font.color.rgb = RGBColor(0, 0, 0)
        rpr = st.element.get_or_add_rPr()
        rf = rpr.find(qn("w:rFonts"))
        if rf is None:
            rf = OxmlElement("w:rFonts")
            rpr.insert(0, rf)
        for k in ("w:ascii", "w:hAnsi", "w:cs"):
            rf.set(qn(k), LATIN)
        rf.set(qn("w:eastAsia"), cn)
        for k in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
            if rf.get(qn(k)) is not None:
                del rf.attrib[qn(k)]
        pf = st.paragraph_format
        pf.space_before, pf.space_after = Pt(before), Pt(after)
        pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        pf.line_spacing = 1.5 if name == "Normal" else 1.2
        pf.keep_with_next = name != "Normal"

    style_fonts("Normal", BODY_CN, body_pt, False, 0, 0, color=False)
    style_fonts("Heading 1", HEAD_CN, body_pt + 6, True, 24, 18)
    style_fonts("Heading 2", HEAD_CN, body_pt + 2, True, 14, 8)
    style_fonts("Heading 3", HEAD_CN, body_pt + 1, True, 10, 6)
    style_fonts("Heading 4", HEAD_CN, body_pt, True, 8, 4)
    d.styles["Heading 1"].paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER

    def para(text_runs, indent=True, align=None, size=None, before=0, after=0, left=None, style=None):
        p = d.add_paragraph(style=style)
        pf = p.paragraph_format
        if indent:
            pf.first_line_indent = Pt((size or body_pt) * 2)
        if left is not None:
            pf.left_indent = left
        if align is not None:
            p.alignment = align
        pf.space_before, pf.space_after = Pt(before), Pt(after)
        add_runs(p, text_runs, size)
        return p

    def add_runs(p, runs, size=None, bold=None):
        for r in runs:
            if r.note:
                rr = p.add_run(f"[{r.note}]")
                fonts(rr, BODY_CN, size)
                rr.font.superscript = True
                continue
            pos = 0
            for mm in list(bm.PH.finditer(r.text)) + [None]:
                end = mm.start() if mm else len(r.text)
                for seg, hl in ((r.text[pos:end], False), ((mm.group(0) if mm else ""), True)):
                    if not seg:
                        continue
                    rr = p.add_run(seg)
                    fonts(rr, BODY_CN, size, bold if bold is not None else (r.bold or None), r.italic or None, mono=r.code)
                    if hl:
                        rr.font.highlight_color = WD_COLOR_INDEX.YELLOW
                if mm:
                    pos = mm.end()

    def page_break():
        d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    def borders(tbl):
        tblPr = tbl._element.tblPr
        b = OxmlElement("w:tblBorders")
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            e = OxmlElement(f"w:{side}")
            e.set(qn("w:val"), "single")
            e.set(qn("w:sz"), "4")
            e.set(qn("w:color"), "000000")
            b.append(e)
        tblPr.append(b)

    def page_number(section):
        p = section.footer.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for kind, txt in (("begin", None), (None, "PAGE"), ("end", None)):
            r = p.add_run()
            fonts(r, BODY_CN, 9)
            if kind:
                fc = OxmlElement("w:fldChar")
                fc.set(qn("w:fldCharType"), kind)
                r._element.append(fc)
            else:
                it = OxmlElement("w:instrText")
                it.set(qn("xml:space"), "preserve")
                it.text = txt
                r._element.append(it)

    # 书名页
    for _ in range(8):
        d.add_paragraph()
    t = para([bm.Run(meta["title"])], indent=False, align=WD_ALIGN_PARAGRAPH.CENTER, size=26)
    for r in t.runs:
        fonts(r, HEAD_CN, 26, True)
    if meta.get("subtitle"):
        para([bm.Run(meta["subtitle"])], indent=False, align=WD_ALIGN_PARAGRAPH.CENTER, size=body_pt + 2, before=12)
    if meta.get("author"):
        para([bm.Run(meta["author"])], indent=False, align=WD_ALIGN_PARAGRAPH.CENTER, size=body_pt + 2, before=60)

    # 目录（静态：章和节的列表；页码以导出的 PDF 为准）
    toc_sec = d.add_section(WD_SECTION.NEW_PAGE)
    p = para([bm.Run("目录")], indent=False, align=WD_ALIGN_PARAGRAPH.CENTER, size=body_pt + 6, after=18)
    for r in p.runs:
        fonts(r, HEAD_CN, body_pt + 6, True)
    for lv, text, _ in toc_entries(items):
        p = para([bm.Run(text)], indent=False, left=Pt(0 if lv == 1 else body_pt * 2), before=6 if lv == 1 else 0)
        if lv == 1:
            for r in p.runs:
                fonts(r, HEAD_CN, body_pt, True)

    body_sec = d.add_section(WD_SECTION.NEW_PAGE)
    for s in (toc_sec, body_sec):
        s.footer.is_linked_to_previous = False
    pg = body_sec._sectPr.find(qn("w:pgNumType"))
    if pg is None:
        pg = OxmlElement("w:pgNumType")
        body_sec._sectPr.append(pg)
    pg.set(qn("w:start"), "1")
    page_number(body_sec)

    max_w = Mm(w - 2 * m[1])
    warn: list[str] = []
    for i, (c, doc) in enumerate(items):
        if i:
            page_break()
        d.add_heading(c.title, level=1)
        for b in doc.blocks:
            if b.kind == "h":
                hp = d.add_heading("", level=min(max(b.level, 2), 4))
                add_runs(hp, b.runs)
            elif b.kind == "p":
                para(b.runs)
            elif b.kind == "caption":
                para(b.runs, indent=False, align=WD_ALIGN_PARAGRAPH.CENTER, size=body_pt - 1.5, before=3, after=6)
            elif b.kind in ("ul", "ol"):
                for k, it in enumerate(b.items, 1):
                    mark = "• " if b.kind == "ul" else f"{k}. "
                    p = para([bm.Run(mark)] + it, indent=False, left=Pt(body_pt * 2))
                    p.paragraph_format.first_line_indent = -Pt(body_pt * (1 if b.kind == "ul" else 1.5))
            elif b.kind == "quote":
                for it in b.items:
                    p = para(it, indent=False, left=Pt(body_pt * 2), size=body_pt - 1)
                    p.paragraph_format.right_indent = Pt(body_pt * 2)
            elif b.kind == "table":
                tbl = d.add_table(rows=len(b.rows), cols=len(b.rows[0]))
                tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                borders(tbl)
                for ri, row in enumerate(b.rows):
                    for ci, runs in enumerate(row):
                        cell = tbl.cell(ri, ci)
                        cp = cell.paragraphs[0]
                        cp.paragraph_format.line_spacing = 1.25
                        add_runs(cp, runs, body_pt - 1.5, True if ri == 0 else None)
                d.add_paragraph()
            elif b.kind == "img":
                path = find_image(b.src, c)
                if not path or path.suffix.lower() not in (".png", ".jpg", ".jpeg", ".gif", ".bmp"):
                    warn.append(f"{c.label}：图片 {b.src} 找不到或格式 Word 不支持（用 png / jpg）")
                    para([bm.Run(f"【待填写：缺图 {b.src}】")], indent=False, align=WD_ALIGN_PARAGRAPH.CENTER)
                    continue
                p = d.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                try:
                    pic = p.add_run().add_picture(str(path))
                    if pic.width > max_w:
                        pic.height = int(pic.height * max_w / pic.width)
                        pic.width = max_w
                    if pic.height > Mm(h * 0.55):
                        pic.width = int(pic.width * Mm(h * 0.55) / pic.height)
                        pic.height = Mm(h * 0.55)
                except Exception as e:  # noqa: BLE001  图片损坏或格式读不了
                    warn.append(f"{c.label}：图片 {b.src} 放不进去（{type(e).__name__}）")
                    continue
                if b.caption:
                    para([bm.Run(b.caption)], indent=False, align=WD_ALIGN_PARAGRAPH.CENTER, size=body_pt - 1.5, after=6)
            elif b.kind == "code":
                for ln in b.text.splitlines() or [""]:
                    p = d.add_paragraph()
                    p.paragraph_format.line_spacing = 1.0
                    p.paragraph_format.left_indent = Pt(body_pt)
                    r = p.add_run(ln or " ")
                    fonts(r, BODY_CN, body_pt - 2, mono=True)
            elif b.kind == "hr":
                para([bm.Run("* * *")], indent=False, align=WD_ALIGN_PARAGRAPH.CENTER)
        if doc.notes:
            p = para([bm.Run("注释")], indent=False, before=12, size=body_pt - 1)
            for r in p.runs:
                fonts(r, HEAD_CN, body_pt - 1, True)
            for n, runs in doc.notes:
                para([bm.Run(f"[{n}] ")] + runs, indent=False, size=body_pt - 1.5)

    d.core_properties.title = meta["title"]
    if meta.get("author"):
        d.core_properties.author = meta["author"]
    tmp = out.with_name(out.stem + ".tmp.docx")
    d.save(str(tmp))
    try:
        os.replace(tmp, out)
    except PermissionError:
        tmp.unlink(missing_ok=True)
        raise zm.UserError(f"{out.name} 正在 Word / WPS 里打开着，关掉后重新导出") from None
    for x in dict.fromkeys(warn):
        print(f"  ⚠ Word：{x}")
    return out
