"""文档转 Markdown：Word(.docx)、Excel(.xlsx)、PPT(.pptx)、PDF 统一转成 Markdown，
按样式认标题层级、保留列表和表格、图片留占位、PDF 按页加页码注释；另出目录（标题树 + 字数）
和转换检查表（每个文件的段落/表格/图片数、丢了什么、哪里乱码）。全部在本机做，不联网、不调模型。
"""
from __future__ import annotations

import argparse
import importlib
import importlib.util
import re
import struct
import sys
import tempfile
import zipfile
import zlib
from datetime import date, datetime, time as dtime
from pathlib import Path

import hk_route as hk

SUFFIX = {".docx": "Word", ".xlsx": "Excel", ".pptx": "PPT", ".pdf": "PDF"}
OLD = {".doc": "Word", ".xls": "Excel", ".ppt": "PPT"}
MAX_ROWS = 200
PIP = "pip install -r requirements.txt"
# 格式 → (导入名, pip 包名, 中文名)
LIB = {"Word": ("docx", "python-docx", "Word"), "Excel": ("openpyxl", "openpyxl", "Excel"),
       "PPT": ("pptx", "python-pptx", "PPT"), "PDF": ("pypdf", "pypdf", "PDF")}
BAD = re.compile("[\ufffd\u0000-\u0008\u000b\u000c\u000e-\u001f\ue000-\uf8ff]")
HEAD_RE = re.compile(r"^(?:heading|标题)\s*([1-6])$", re.I)


class Skip(Exception):
    """这个文件转不了：说清原因，接着处理下一个，不中断整批。"""


def has(mod: str) -> bool:
    return importlib.util.find_spec(mod) is not None


def load(mod: str, lib: str, what: str):
    if not has(mod):
        raise Skip(f"没装 {lib}，{what}转不了。先运行：pip install {lib}（或 {PIP}），再用 doctor 确认")
    return importlib.import_module(mod)


# ---------- 通用小工具 ----------

def _count(s: str) -> int:
    s = re.sub(r"<!--.*?-->", " ", s, flags=re.S)
    s = re.sub(r"[#*`|>_-]", "", s)
    return sum(1 for ch in s if not ch.isspace())


def _escape(t: str) -> str:
    """段首的 #、-、>、1. 会被当成 Markdown 语法，转义掉。"""
    return re.sub(r"^(\s*)([#>+-]|\d+\.)(\s)", lambda m: m.group(1) + "\\" + m.group(2) + m.group(3), t)


def _cell(t: str) -> str:
    return re.sub(r"\s+", " ", t).replace("|", "\\|").strip()


def _rows_md(rows: list[list[str]]) -> str:
    if not rows:
        return ""
    n = max(len(r) for r in rows) or 1
    rows = [r + [""] * (n - len(r)) for r in rows]
    out = ["| " + " | ".join(rows[0]) + " |", "| " + " | ".join(["---"] * n) + " |"]
    out += ["| " + " | ".join(r) + " |" for r in rows[1:]]
    return "\n".join(out)


def _garble(where: str, text: str) -> str:
    n = len(BAD.findall(text))
    return f"{where}：{n} 个无法识别的字符" if n else ""


def _blank(f: Path, fmt: str) -> dict:
    return {"file": f, "fmt": fmt, "paras": 0, "tables": 0, "images": 0, "chars": 0,
            "lost": [], "garble": []}


def _add(box: list, kind: str, text: str) -> None:
    """kind：h 标题、p 段落、li 列表项、table 表格、blank 空段落。连续空段落只留一个。"""
    if kind == "blank":
        if box and box[-1][0] != "blank":
            box.append(("blank", ""))
        return
    box.append((kind, text))


def _render(box: list) -> str:
    """标题、表格、列表前后留空行，列表项之间不留；空段落合并。"""
    out: list[str] = []
    prev = None
    for kind, text in box:
        if kind == "blank":
            if prev is not None and out and out[-1] != "":
                out.append("")
            continue
        gap = (prev is not None and out and out[-1] != "" and (
            kind in ("h", "table") or prev in ("h", "table") or (kind == "li") != (prev == "li")))
        if gap:
            out.append("")
        out.append(text)
        prev = kind
    while out and out[-1] == "":
        out.pop()
    return "\n".join(out)


# ---------- Word ----------

def _wrap(t: str, mark: str) -> str:
    core = t.strip()
    if not core:
        return t
    lead = t[: len(t) - len(t.lstrip())]
    tail = t[len(t.rstrip()):]
    return f"{lead}{mark}{core}{mark}{tail}"


def _runs(p) -> tuple[str, int]:
    parts = []
    for r in p.runs:
        t = r.text
        if not t:
            continue
        if r.bold and r.italic:
            parts.append(_wrap(t, "***"))
        elif r.bold:
            parts.append(_wrap(t, "**"))
        elif r.italic:
            parts.append(_wrap(t, "*"))
        else:
            parts.append(t)
    text = "".join(parts)
    full = p.text or ""
    if len(full.strip()) > len(text.strip()):
        text = full  # 超链接、域里的字不在 runs 里，退回整段文字（样式标记就没法带了）
    imgs = sum(1 for el in p._p.iter() if el.tag.endswith("}blip"))
    return text, imgs


def _heading_level(p) -> int:
    name = (p.style.name or "").strip() if p.style is not None else ""
    m = HEAD_RE.match(name)
    if m:
        return min(int(m.group(1)), 3)
    pPr = p._p.pPr
    if pPr is not None:
        from docx.oxml.ns import qn
        for el in pPr:
            if el.tag.endswith("}outlineLvl"):
                try:
                    v = int(el.get(qn("w:val")))
                except (TypeError, ValueError):
                    return 0
                return min(v + 1, 3) if 0 <= v <= 3 else 0
    return 0


def _numbering(doc) -> dict:
    """numId → {ilvl: (格式, 起始值)}"""
    from docx.oxml.ns import qn
    fmts: dict = {}
    try:
        root = doc.part.numbering_part.element
    except (NotImplementedError, KeyError, AttributeError):
        return fmts
    abs_map = {}
    for an in root.findall(qn("w:abstractNum")):
        aid = an.get(qn("w:abstractNumId"))
        lv = {}
        for l in an.findall(qn("w:lvl")):
            try:
                il = int(l.get(qn("w:ilvl")) or 0)
            except ValueError:
                il = 0
            nf = l.find(qn("w:numFmt"))
            st = l.find(qn("w:start"))
            fmt = nf.get(qn("w:val")) if nf is not None else "bullet"
            try:
                start = int(st.get(qn("w:val"))) if st is not None else 1
            except (TypeError, ValueError):
                start = 1
            lv[il] = (fmt, start)
        abs_map[aid] = lv
    for n in root.findall(qn("w:num")):
        ref = n.find(qn("w:abstractNumId"))
        if ref is not None:
            fmts[n.get(qn("w:numId"))] = abs_map.get(ref.get(qn("w:val")), {})
    return fmts


def _list_of(p, nfmt: dict):
    """返回 (numId, 级别, 有序没)；不是列表返回 None。"""
    pPr = p._p.pPr
    if pPr is not None and pPr.numPr is not None:
        numPr = pPr.numPr
        num_id = str(numPr.numId.val) if numPr.numId is not None else ""
        try:
            ilvl = int(numPr.ilvl.val) if numPr.ilvl is not None else 0
        except (TypeError, ValueError):
            ilvl = 0
        fmt, start = nfmt.get(num_id, {}).get(ilvl, ("bullet", 1))
        return num_id, ilvl, fmt not in ("bullet", "none"), start
    name = (p.style.name or "").lower() if p.style is not None else ""
    if name.startswith("list bullet"):
        return "style-" + name, 0, False, 1
    if name.startswith("list number"):
        return "style-" + name, 0, True, 1
    return None


def _merged(tbl) -> bool:
    from docx.oxml.ns import qn
    for row in tbl.rows:
        ids = [id(c._tc) for c in row.cells]
        if len(set(ids)) < len(ids):
            return True
        for c in row.cells:
            tcPr = c._tc.tcPr
            if tcPr is not None and tcPr.find(qn("w:vMerge")) is not None:
                return True
    return False


def _docx_table(tbl) -> str:
    rows = []
    for row in tbl.rows:
        seen, cells = set(), []
        for c in row.cells:
            if id(c._tc) in seen:
                continue
            seen.add(id(c._tc))
            parts = [x.text.strip() for x in c.paragraphs if x.text.strip()]
            cells.append(_cell(" ".join(parts)))
        rows.append(cells)
    return _rows_md(rows)


def _docx_hf(doc) -> list[str]:
    """页眉页脚里的文字，去重（后一节跟上一节一样就不重复出）。"""
    seen, out = set(), []
    for sec in doc.sections:
        for box, label in ((sec.header, "页眉"), (sec.footer, "页脚")):
            try:
                paras = [p.text.strip() for p in box.paragraphs if p.text.strip()]
            except (AttributeError, ValueError):
                paras = []
            text = " / ".join(paras)
            if text and text not in seen:
                seen.add(text)
                out.append(f"> {label}：{text}")
    return out


def _docx_footnotes(f: Path) -> list[str]:
    try:
        with zipfile.ZipFile(f) as z:
            if "word/footnotes.xml" not in z.namelist():
                return []
            xml = z.read("word/footnotes.xml").decode("utf-8", "replace")
    except (OSError, zipfile.BadZipFile, KeyError):
        return []
    out = []
    for m in re.finditer(r'<w:footnote[^>]*w:id="(-?\d+)"[^>]*>(.*?)</w:footnote>', xml, re.S):
        if m.group(1).startswith("-"):
            continue
        txt = "".join(re.findall(r"<w:t[^>]*>(.*?)</w:t>", m.group(2), re.S)).strip()
        if txt:
            out.append(txt)
    return out


def docx_md(f: Path, opts) -> tuple[str, dict]:
    docx = load("docx", "python-docx", "Word")
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    doc = docx.Document(str(f))
    st = _blank(f, "Word")
    nfmt = _numbering(doc)
    counters: dict = {}
    box: list[tuple[str, str]] = []
    headed = False

    for el in doc.element.body.iterchildren():
        tag = el.tag.rsplit("}", 1)[-1]
        if tag == "p":
            p = Paragraph(el, doc)
            text, imgs = _runs(p)
            lv = _heading_level(p)
            if lv and text.strip():
                headed = True
                _add(box, "h", "#" * lv + " " + text.strip())
                st["paras"] += 1
                continue
            li = _list_of(p, nfmt)
            marks = []
            for _ in range(imgs):
                st["images"] += 1
                marks.append(f"![图片](图片{st['images']})")
            body = _escape(text.strip())
            if li and body:
                num_id, ilvl, ordered, start = li
                key = (num_id, ilvl)
                counters[key] = counters.get(key, start - 1) + 1
                prefix = "  " * min(ilvl, 4) + (f"{counters[key]}. " if ordered else "- ")
                _add(box, "li", prefix + body)
            elif body or marks:
                _add(box, "img" if marks and not body else "p", " ".join([body] + marks).strip())
            else:
                _add(box, "blank", "")
            if body or marks:
                st["paras"] += 1
            st["garble"].append(_garble(f"「{text.strip()[:12]}」那段", text))
        elif tag == "tbl":
            tbl = Table(el, doc)
            md = _docx_table(tbl)
            if md:
                st["tables"] += 1
                if _merged(tbl):
                    st["lost"].append("合并单元格按文字平铺，跨行跨列关系会丢")
                _add(box, "table", md)
    if st["images"]:
        st["lost"].append(f"{st['images']} 张图片只留占位（图片1、图片2…），不含原图")
    if st["tables"]:
        st["lost"].append("表格按纯文本重画，单元格底色、合并样式、列宽不保留")

    hf = _docx_hf(doc)
    if hf:
        if getattr(opts, "header_footer", False):
            _add(box, "blank", "")
            for line in hf:
                _add(box, "p", line)
        else:
            st["lost"].append("有页眉页脚文字，默认没输出（加 --header-footer 输出）")
    fn = _docx_footnotes(f)
    if fn:
        if getattr(opts, "footnotes", False):
            _add(box, "h", "## 脚注")
            for i, t in enumerate(fn, 1):
                _add(box, "li", f"{i}. {t}")
        else:
            st["lost"].append(f"有 {len(fn)} 条脚注，默认没输出（加 --footnotes 输出）")

    if st["paras"] == 0 and st["tables"] == 0 and st["images"] == 0:
        raise Skip("这份 Word 里没有文字、表格和图片，像是空文档")
    if not headed and st["paras"] > 3:
        st["lost"].append("没认出标题样式（手动加粗的「假标题」认不出来），标题层级没转出来")
    st["lost"].append("字体、字号、颜色、页边距、分页、页码、批注、文本框、SmartArt 不保留")

    return _render(box), st


# ---------- Excel ----------

def _xcell(v) -> str:
    if v is None:
        return ""
    if isinstance(v, datetime):
        if v.time() == dtime(0, 0):
            return v.date().isoformat()
        return v.strftime("%Y-%m-%d %H:%M")
    if isinstance(v, date):
        return v.isoformat()
    if isinstance(v, float):
        if v.is_integer():
            return str(int(v))
        return f"{v:g}"
    return re.sub(r"\s+", " ", str(v)).strip()


def xlsx_md(f: Path, opts) -> tuple[str, dict]:
    openpyxl = load("openpyxl", "openpyxl", "Excel")
    wb = openpyxl.load_workbook(str(f), data_only=True)
    st = _blank(f, "Excel")
    out: list[str] = []
    for ws in wb.worksheets:
        rows = [[_xcell(v) for v in r] for r in ws.iter_rows(values_only=True)]
        while rows and not any(c for c in rows[-1]):
            rows.pop()
        while rows and not any(c for c in rows[0]):
            rows.pop(0)
        out.append(f"## {ws.title}")
        out.append("")
        if not rows:
            out += ["（这张表是空的）", ""]
            st["lost"].append(f"工作表「{ws.title}」是空的")
            continue
        st["tables"] += 1
        st["paras"] += len(rows)
        if len(rows) > MAX_ROWS:
            out.append(f"> 只转了前 {MAX_ROWS} 行，原表 {len(rows)} 行，后面 {len(rows) - MAX_ROWS} 行没转")
            st["lost"].append(f"工作表「{ws.title}」有 {len(rows)} 行，只转了前 {MAX_ROWS} 行")
            out.append("")
            rows = rows[:MAX_ROWS]
        if ws.max_column and ws.max_column > 20:
            st["lost"].append(f"工作表「{ws.title}」有 {ws.max_column} 列，列很宽时表格会很难读")
        out.append(_rows_md(rows))
        out.append("")
    if st["tables"] == 0:
        raise Skip("这个 Excel 里所有工作表都是空的")
    st["lost"].append("公式按 Excel 上次保存的计算值输出，没算过的公式是空")
    st["lost"].append("图表、图片、批注、条件格式、数据验证、隐藏行列不导出")
    st["lost"].append("前 200 行以后的合并表头、打印设置不保留")
    return "\n".join(out).strip(), st


# ---------- PPT ----------

def _pptx_table_md(tbl) -> str:
    rows = []
    for row in tbl.rows:
        rows.append([_cell(c.text or "") for c in row.cells])
    return _rows_md(rows)


def _pptx_shapes(shapes):
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    for sh in shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _pptx_shapes(sh.shapes)
        else:
            yield sh


def pptx_md(f: Path, opts) -> tuple[str, dict]:
    pptx = load("pptx", "python-pptx", "PPT")
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    prs = pptx.Presentation(str(f))
    st = _blank(f, "PPT")
    out: list[str] = []
    slides = list(prs.slides)
    for i, slide in enumerate(slides, 1):
        out.append(f"## 第 {i} 页")
        title_shape = slide.shapes.title if slide.shapes else None
        title = (title_shape.text_frame.text.strip() if title_shape is not None
                 and title_shape.has_text_frame else "")
        if title:
            out.append(f"### {_cell(title)}")
            out.append("")
            st["paras"] += 1
        wrote = False
        for sh in _pptx_shapes(slide.shapes):
            if title_shape is not None and sh.shape_id == title_shape.shape_id:
                continue
            if getattr(sh, "has_table", False) and sh.has_table:
                md = _pptx_table_md(sh.table)
                if md:
                    if out and out[-1] != "":
                        out.append("")
                    out += [md, ""]
                    st["tables"] += 1
                    wrote = True
                continue
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                st["images"] += 1
                out.append(f"![图片](图片{st['images']})")
                wrote = True
                continue
            if getattr(sh, "has_text_frame", False) and sh.has_text_frame:
                for p in sh.text_frame.paragraphs:
                    t = p.text.strip()
                    if not t:
                        continue
                    st["paras"] += 1
                    out.append("  " * min(p.level, 4) + "- " + _escape(t))
                    st["garble"].append(_garble(f"第 {i} 页", t))
                    wrote = True
        if getattr(slide, "has_notes_slide", False):
            try:
                note = slide.notes_slide.notes_text_frame.text.strip()
            except (AttributeError, ValueError):
                note = ""
            if note:
                out += ["", "> 备注：" + re.sub(r"\s*\n\s*", " ", note)]
                wrote = True
        if not wrote:
            out.append("（这一页没有可提取的文字）")
            st["lost"].append(f"第 {i} 页没有文字（可能整页是图或图表）")
        out.append("")
    if not slides:
        raise Skip("这个 PPT 一页都没有，像是空文件")
    st["lost"].append("动画、切换、母版、主题配色、图片裁切不保留")
    if st["images"]:
        st["lost"].append(f"{st['images']} 张图片只留占位，不含原图")
    st["lost"].append("一张幻灯片里有多栏文本框时按形状顺序排，左右栏的先后可能乱")
    st["lost"].append("图表、SmartArt、形状里的文字可能取不到")
    return "\n".join(out).strip(), st


# ---------- PDF ----------

def pdf_md(f: Path, opts) -> tuple[str, dict]:
    pypdf = load("pypdf", "pypdf", "PDF")
    try:
        reader = pypdf.PdfReader(str(f))
    except Exception as e:  # noqa: BLE001  损坏、加密、不认识的格式都在这
        raise Skip(f"打不开，文件可能损坏或不是真正的 PDF（{type(e).__name__}）") from None
    if reader.is_encrypted:
        try:
            ok = reader.decrypt("")
        except Exception:  # noqa: BLE001
            ok = 0
        if not ok:
            raise Skip("加密 PDF：先在 PDF 阅读器里去掉密码、另存一份不加密的，再来转")
    st = _blank(f, "PDF")
    try:
        pages = list(reader.pages)
    except Exception as e:  # noqa: BLE001
        raise Skip(f"页读不出来，文件可能损坏（{type(e).__name__}）") from None
    if not pages:
        raise Skip("PDF 里没有页，像是空文件")
    out: list[str] = []
    empty_pages, raw_chars = [], 0
    for i, page in enumerate(pages, 1):
        try:
            text = page.extract_text() or ""
        except Exception as e:  # noqa: BLE001
            text = ""
        lines = [re.sub(r"[ \t]+", " ", x).strip() for x in text.splitlines()]
        lines = [x for x in lines if x]
        raw_chars += sum(len(x) for x in lines)
        out.append(f"<!-- 第 {i} 页 -->")
        if lines:
            out.append(_escape("\n".join(lines)))
        else:
            empty_pages.append(i)
            out.append("（这一页提取不到文字）")
        out.append("")
        st["garble"].append(_garble(f"第 {i} 页", text))
    body = "\n".join(out).strip()
    if raw_chars < 10:
        raise Skip("提取不到文字，多半是扫描版 PDF（整页是图片），要先做 OCR 再转")
    chars = _count(body)
    st["paras"] = len(pages)
    if empty_pages:
        st["lost"].append("第 " + "、".join(str(x) for x in empty_pages[:10])
                          + " 页提取不到文字（扫描页或没有文字层），这几页是空的")
    st["lost"].append("PDF 只保留文本，表格和排版会丢（多栏会并成一段，表格读出来是散行）")
    st["lost"].append("图片、页眉页脚、页码、批注、表单、书签不导出")
    if chars < 200 and len(pages) > 1:
        st["lost"].append("整份只有几个字，文字层可能不完整，建议对照原 PDF 看一眼")
    return body, st


# ---------- 批量 ----------

def _convert(f: Path, opts) -> tuple[str, dict]:
    suf = f.suffix.lower()
    fmt = SUFFIX.get(suf)
    if fmt is None:
        if suf in OLD:
            raise Skip(f"老版 {suf} 不支持，用 Office 或 WPS 另存为 {suf}x 再来转")
        raise Skip(f"不认识的格式 {suf or '（没有扩展名）'}，只支持 .docx、.xlsx、.pptx、.pdf")
    fn = {"Word": docx_md, "Excel": xlsx_md, "PPT": pptx_md, "PDF": pdf_md}[fmt]
    try:
        return fn(f, opts)
    except Skip:
        raise
    except Exception as e:  # noqa: BLE001  损坏、不是真 OOXML 都在这，不抛 traceback
        raise Skip(f"打不开或转换失败，文件可能损坏（{type(e).__name__}）；先用 Office 打开确认一下") from None


def _collect(args: list[str]) -> list[Path]:
    files: list[Path] = []
    for a in args:
        p = Path(a).expanduser()
        if p.is_dir():
            found = sorted(x for x in p.rglob("*")
                           if x.is_file() and x.suffix.lower() in SUFFIX and not x.name.startswith(".")
                           and not x.stem.startswith("转换检查表"))
            if not found:
                raise hk.UserError(f"目录里没找到 Word、Excel、PPT、PDF 文件：{p}")
            files += found
        else:
            files.append(hk.need_file(a))
    seen, uniq = set(), []
    for f in files:
        key = str(f.resolve())
        if key not in seen:
            seen.add(key)
            uniq.append(f)
    return uniq


def _banner(files: list[Path]) -> list[str]:
    """缺依赖时一次说清楚，别每个文件报一遍。"""
    msgs = []
    for fmt, (mod, lib, cn) in LIB.items():
        if any(SUFFIX.get(f.suffix.lower()) == fmt for f in files) and not has(mod):
            msgs.append(f"没装 {lib}，{cn} 转不了：先运行 pip install {lib}（或 {PIP}）")
    return msgs


def cmd_convert(a):
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    files = _collect(a.files)
    out_dir.mkdir(parents=True, exist_ok=True)
    for m in _banner(files):
        print(f"✘ {m}")
    records = []
    for f in files:
        try:
            md, st = _convert(f, a)
            target = hk.new_path(out_dir / (f.stem + ".md"))
            target.write_text(md + "\n", encoding="utf-8")
            st["chars"] = _count(md)
            st["md"] = md
            st["out"] = target
            records.append(st)
            print(f"✔ {f.name} → {target.name}（段落 {st['paras']}、表格 {st['tables']}、"
                  f"图片 {st['images']}，{st['chars']:,} 字）")
            for note in st["lost"]:
                print(f"   丢了：{note}")
            for g in st["garble"]:
                if g:
                    print(f"   乱码：{g}")
        except Skip as e:
            st = _blank(f, SUFFIX.get(f.suffix.lower()) or "其他")
            st["error"] = str(e)
            st["lost"].append(str(e))
            records.append(st)
            print(f"✘ {f.name} 跳过：{e}")
    ok = [r for r in records if "error" not in r]
    if not ok:
        print("\n一个文件都没转成，先按上面的提示改，再跑一次 convert。")
        return 2
    toc = hk.new_path(out_dir / "目录.md")
    toc.write_text(_toc(ok), encoding="utf-8")
    print(f"\n已存：{toc.name}")
    table = hk.new_path(out_dir / "转换检查表.xlsx")
    _write_sheet(table, records)
    print(f"已存：{table.name}")
    print(f"共 {len(records)} 个文件：转成 {len(ok)}，跳过 {len(records) - len(ok)}。")
    return 0


def _toc(records: list[dict]) -> str:
    total = sum(r["chars"] for r in records)
    out = ["# 目录", "", f"共 {len(records)} 个文件，约 {total:,} 字。", ""]
    for r in records:
        out.append(f"## {r['out'].name}（{r['chars']:,} 字）")
        out.append("")
        heads = [(len(m.group(1)), m.group(2).strip()) for m in
                 (re.match(r"^(#{1,3})\s+(.+)$", x.strip()) for x in r["md"].splitlines()) if m]
        top = min((lv for lv, _ in heads), default=1)
        out += ["  " * (lv - top) + "- " + t for lv, t in heads] or ["- （没有标题）"]
        out.append("")
    return "\n".join(out).rstrip() + "\n"


def _write_sheet(path: Path, records: list[dict]) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    wb = Workbook()
    ws = wb.active
    ws.title = "转换检查"
    head = ["文件", "格式", "段落（PDF 为页数）", "表格", "图片", "字数", "结果", "丢了什么", "乱码位置"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center")
    for i, r in enumerate(records, 2):
        bad = r.get("error")
        vals = [r["file"].name, r["fmt"], r["paras"] if not bad else "—",
                r["tables"] if not bad else "—", r["images"] if not bad else "—",
                r["chars"] if not bad else "—",
                "跳过" if bad else "已转换",
                "；".join(r["lost"]) or "无",
                "；".join(g for g in r["garble"] if g) or "无"]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=j in (8, 9))
            if j == 7:
                c.font = Font(color="C00000" if bad else "1E7B34")
    for j, w in enumerate([26, 8, 16, 7, 7, 9, 10, 62, 40], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"
    wb.save(str(path))


def cmd_check(a):
    files = _collect(a.files)
    for m in _banner(files):
        print(f"✘ {m}")
    ok, names = 0, []
    for f in files:
        fmt = SUFFIX.get(f.suffix.lower()) or "其他"
        print(f"\n{f.name}　{fmt}")
        try:
            md, st = _convert(f, a)
        except Skip as e:
            print(f"  ✘ 跳过：{e}")
            continue
        except (OSError, ValueError, KeyError, zipfile.BadZipFile) as e:
            print(f"  ✘ 跳过：打不开，文件可能损坏（{type(e).__name__}）")
            continue
        ok += 1
        names.append(f.name)
        chars = _count(md)
        what = "页" if fmt == "PDF" else "段落"
        print(f"  ✔ 能转：{what} {st['paras']}、表格 {st['tables']}、图片 {st['images']}，约 {chars:,} 字")
        if st["paras"] == 0 and st["tables"] == 0:
            print("  ⚠ 没读到内容，转出来会是空的，先确认文件打开是不是正常")
        for note in st["lost"]:
            print(f"  · {note}")
        for g in st["garble"]:
            if g:
                print(f"  ⚠ 乱码：{g}")
    print(f"\n共 {len(files)} 个文件：能转 {ok}，跳过 {len(files) - ok}。"
          + ("接着跑：convert " + " ".join(names) if ok else ""))
    return 0 if ok else 2


# ---------- sample ----------

def _png(path: Path) -> None:
    """不依赖 Pillow，手写一张 16×16 的纯色 PNG，给示例文档当配图。"""
    w = h = 16
    raw = b"".join(b"\x00" + bytes([70, 130, 180] * w) for _ in range(h))

    def chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)

    blob = (b"\x89PNG\r\n\x1a\n"
            + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw))
            + chunk(b"IEND", b""))
    path.write_bytes(blob)


def cmd_sample(a):
    docx = load("docx", "python-docx", "Word")
    openpyxl = load("openpyxl", "openpyxl", "Excel")
    from docx.shared import Inches

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_dir.mkdir(parents=True, exist_ok=True)
    doc_path = hk.new_path(out_dir / "示例文档.docx")

    doc = docx.Document()
    doc.add_heading("示例文档：把 Word 转成 Markdown", level=1)
    doc.add_paragraph("这份文档是「文档转 Markdown」造的示例，用来试 check 和 convert。里面混了标题、"
                      "加粗、斜体、有序列表、无序列表、两张表格和一张图片。")
    doc.add_heading("一、文字样式", level=2)
    p = doc.add_paragraph("这一段有")
    p.add_run("加粗").bold = True
    p.add_run("的文字，也有")
    p.add_run("斜体").italic = True
    p.add_run("，还有")
    r = p.add_run("又粗又斜")
    r.bold = True
    r.italic = True
    p.add_run("；数字 3 个、金额 1,280 元都原样保留。")
    doc.add_heading("1.1 空段落", level=3)
    doc.add_paragraph("")
    doc.add_paragraph("")
    doc.add_paragraph("上面故意留了两个空段落，转换时会合并成一行空行。")
    doc.add_heading("二、列表", level=2)
    doc.add_paragraph("有序列表：")
    for t in ("先把 Word 跑 check，看能不能转", "再跑 convert，出 .md、目录和检查表", "打开 .md 对照原文看一眼"):
        doc.add_paragraph(t, style="List Number")
    doc.add_paragraph("无序列表：")
    for t in ("标题按样式认，Heading 1–3 和「标题 1–3」都行", "表格转成 Markdown 表格，带表头分隔行",
              "图片只写占位，原图不带走"):
        doc.add_paragraph(t, style="List Bullet")
    doc.add_heading("三、表格", level=2)
    doc.add_paragraph("表 1 是普通三列表格，表 2 的表头做了横向合并。")
    t1 = doc.add_table(rows=1, cols=3)
    t1.style = "Table Grid"
    for j, h in enumerate(("季度", "营收（万元）", "同比")):
        t1.rows[0].cells[j].text = h
    for row in (("2025Q3", "1,280", "+12%"), ("2025Q4", "1,460", "+18%"), ("2026Q1", "1,310", "+9%")):
        cells = t1.add_row().cells
        for j, v in enumerate(row):
            cells[j].text = v
    doc.add_paragraph("")
    t2 = doc.add_table(rows=1, cols=2)
    t2.style = "Table Grid"
    t2.cell(0, 0).merge(t2.cell(0, 1)).text = "合并表头：人员与工时"
    for a_, b_ in (("设计", "120 小时"), ("开发", "360 小时"), ("测试", "80 小时")):
        cells = t2.add_row().cells
        cells[0].text, cells[1].text = a_, b_
    doc.add_heading("四、图片", level=2)
    doc.add_paragraph("下面这张图转换后只会留一个占位：")
    with tempfile.TemporaryDirectory() as td:
        pic = Path(td) / "demo.png"
        _png(pic)
        doc.add_picture(str(pic), width=Inches(1.2))
    doc.add_heading("五、页眉页脚", level=2)
    doc.add_paragraph("文档设了页眉和页脚，默认不输出，convert 加 --header-footer 才输出。")
    sec = doc.sections[0]
    sec.header.paragraphs[0].text = "示例文档 · 内部参考"
    sec.footer.paragraphs[0].text = "文档转 Markdown 示例"
    doc.save(str(doc_path))
    print(f"已存：{doc_path}")

    xls_path = hk.new_path(out_dir / "示例表格.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "销售明细"
    for row in (("日期", "产品", "数量", "单价（元）", "金额（元）"),
                ("2026-01-05", "标准版", 12, 299, 3588),
                ("2026-01-18", "专业版", 5, 899, 4495),
                ("2026-02-02", "标准版", 20, 299, 5980),
                ("2026-02-14", "旗舰版", 2, 1999, 3998),
                ("2026-03-01", "专业版", 8, 899, 7192)):
        ws.append(row)
    ws2 = wb.create_sheet("参数")
    for row in (("参数", "值"), ("税率", 0.13), ("运费（元）", 12), ("备注", "示例数据，可以随便改")):
        ws2.append(row)
    for w, col in zip([12, 12, 8, 12, 12], "ABCDE"):
        ws.column_dimensions[col].width = w
    wb.save(str(xls_path))
    print(f"已存：{xls_path}")
    print("\n示例里故意留了几样容易出问题的东西：二级标题下两个空段落、表 2 的合并表头、"
          "只有占位的图片、页眉页脚。")
    print("接着跑：check 示例文档.docx 示例表格.xlsx　和　convert 示例文档.docx 示例表格.xlsx")
    return 0


# ---------- doctor ----------

def doctor():
    import platform
    print(f"Python {sys.version.split()[0]}（{platform.system()} {platform.machine()}）")
    ok, missing = [], []
    for fmt, (mod, lib, cn) in LIB.items():
        if not has(mod):
            missing.append(f"{cn}（pip install {lib}）")
            print(f"{mod:<9} 没装　转不了{cn}")
            continue
        try:
            m = importlib.import_module(mod)
            v = getattr(m, "__version__", "") or "?"
        except Exception:  # noqa: BLE001
            v = "?"
        ok.append(cn)
        print(f"{mod:<9} {str(v):<10} 能转{cn}")
    print("这个技能在本机运行：不联网、不用 Key、不上传文件，也不调模型。")
    if not ok:
        print(f"结论：依赖一个都没装，先运行 {PIP}。")
        return 2
    if missing:
        print(f"结论：{'、'.join(ok)} 能转；{'、'.join(missing)} 还没装，装好再转这类文件。")
        return 0
    print("结论：四种格式都能转，可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="dc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="造示例文档.docx 和示例表格.xlsx")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="检查这几个文件能不能转，会丢什么")
    c.add_argument("files", nargs="+", help="文件或目录，可以一次给多个")
    c.add_argument("--header-footer", action="store_true", help="Word 的页眉页脚也输出")
    c.add_argument("--footnotes", action="store_true", help="Word 的脚注也输出")
    c = s.add_parser("convert", help="转成 Markdown，另出目录和转换检查表")
    c.add_argument("files", nargs="+", help="文件或目录，可以一次给多个")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--header-footer", action="store_true", help="Word 的页眉页脚也输出")
    c.add_argument("--footnotes", action="store_true", help="Word 的脚注也输出")
    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "convert": cmd_convert}, argv)


if __name__ == "__main__":
    sys.exit(main())
