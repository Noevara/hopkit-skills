"""读取汇报材料：笔记、Word、Excel/CSV、PPT、图片，统一成带行号的文本。"""

from __future__ import annotations

import csv
import datetime as dt
import io
import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from urllib.parse import unquote

from zy_obsidian import CALLOUT as _CALLOUT, EMBED as _EMBED, WIKI as _WIKI, find_vault, obsidian_lines

TEXT_EXT = {".md", ".markdown", ".txt", ".json", ".tex", ".py", ".m", ".r", ".log"}
TABLE_EXT = {".csv", ".tsv", ".xlsx", ".xlsm"}
IMAGE_EXT = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".svg", ".webp"}
SKIP_DIRS = {"__pycache__", "node_modules", ".git", ".venv", "venv"}
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


@dataclass
class Doc:
    path: Path
    rel: str
    kind: str  # text / docx / pptx / table / image / pdf / other
    lines: list[str] = field(default_factory=list)
    meta: dict = field(default_factory=dict)
    tables: dict[str, list[list[str]]] = field(default_factory=dict)  # 表名 -> 行


def read_text_file(path: Path) -> str:
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "gb18030"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


def read_table_rows(path: Path) -> dict[str, list[list[str]]]:
    suffix = path.suffix.lower()
    if suffix in {".csv", ".tsv"}:
        text = read_text_file(path)
        delim = "\t" if suffix == ".tsv" else ","
        if suffix == ".csv":
            try:
                delim = csv.Sniffer().sniff(text[:4096], delimiters=",;\t").delimiter
            except csv.Error:
                pass
        rows = [[c.strip() for c in r] for r in csv.reader(io.StringIO(text), delimiter=delim)]
        return {path.stem: [r for r in rows if any(r)]}
    from openpyxl import load_workbook

    wb = load_workbook(path, read_only=True, data_only=True)
    out: dict[str, list[list[str]]] = {}
    for ws in wb.worksheets:
        rows = []
        for r in ws.iter_rows(values_only=True):
            cells = ["" if v is None else _fmt_cell(v) for v in r]
            if any(cells):
                rows.append(cells)
        if rows:
            out[ws.title] = rows
    wb.close()
    return out


def _fmt_cell(v) -> str:
    if isinstance(v, float):
        return f"{v:.10g}"
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime("%Y-%m-%d")
    return str(v).strip()


def _docx_paragraph_text(p) -> str:
    # 取 w:t（含修订插入的文字），不取 w:delText（修订删除的文字）
    return "".join(t.text or "" for t in p.iter(f"{W}t"))


def read_docx(path: Path) -> tuple[list[str], dict]:
    from docx import Document

    d = Document(str(path))
    body = d.element.body
    lines: list[str] = []
    for el in body.iterchildren():
        if el.tag == f"{W}p":
            lines.append(_docx_paragraph_text(el))
        elif el.tag == f"{W}tbl":
            for tr in el.iter(f"{W}tr"):
                cells = [" ".join(_docx_paragraph_text(p) for p in tc.iter(f"{W}p")).strip() for tc in tr.iter(f"{W}tc")]
                lines.append(" | ".join(cells))
    ins = len(list(body.iter(f"{W}ins")))
    dels = len(list(body.iter(f"{W}del")))
    meta = {}
    if ins or dels:
        authors = sorted({e.get(f"{W}author") for e in body.iter() if e.tag in (f"{W}ins", f"{W}del") and e.get(f"{W}author")})
        meta["修订"] = f"含未接受的修订：插入 {ins} 处、删除 {dels} 处" + (f"（修订人：{'、'.join(authors)}）" if authors else "")
    comments = _docx_comments(path)
    if comments:
        meta["批注"] = comments
    return lines, meta


def _docx_comments(path: Path) -> list[str]:
    try:
        with zipfile.ZipFile(path) as z:
            if "word/comments.xml" not in z.namelist():
                return []
            from lxml import etree

            root = etree.fromstring(z.read("word/comments.xml"))
    except Exception:
        return []
    out = []
    for c in root.iter(f"{W}comment"):
        text = "".join(t.text or "" for t in c.iter(f"{W}t")).strip()
        if text:
            out.append(f"{c.get(f'{W}author') or ''}：{text}")
    return out


def read_pptx(path: Path) -> list[str]:
    from pptx import Presentation

    lines = []
    for i, slide in enumerate(Presentation(str(path)).slides, 1):
        lines.append(f"--- 第 {i} 页 ---")
        for shape in slide.shapes:
            lines.extend(shape_texts(shape))
        if slide.has_notes_slide:
            note = slide.notes_slide.notes_text_frame.text.strip()
            if note:
                lines.append(f"（备注）{note}")
    return lines


def shape_texts(shape) -> list[str]:
    out = []
    if shape.shape_type == 6:  # 组合
        for s in shape.shapes:
            out.extend(shape_texts(s))
        return out
    if shape.has_text_frame:
        out.extend(p.text for p in shape.text_frame.paragraphs if p.text.strip())
    if getattr(shape, "has_table", False) and shape.has_table:
        for row in shape.table.rows:
            out.append(" | ".join(c.text.strip() for c in row.cells))
    return out


_MD_IMG = re.compile(r"!\[[^\]]*\]\(<?([^)>\s]+)>?(?:\s+\"[^\"]*\")?\)")
_VAULT_IMAGES: dict[Path, dict[str, list[Path]]] = {}


def _vault_images(vault: Path) -> dict[str, list[Path]]:
    if vault not in _VAULT_IMAGES:
        idx: dict[str, list[Path]] = {}
        for f in vault.rglob("*"):
            parts = f.relative_to(vault).parts
            if f.suffix.lower() in IMAGE_EXT and not any(x.startswith(".") for x in parts) and f.is_file():
                idx.setdefault(f.name.lower(), []).append(f)
        _VAULT_IMAGES[vault] = idx
    return _VAULT_IMAGES[vault]


def embedded_images(md: Path, text: str) -> list[Path]:
    """笔记里嵌的本地图片：![[图.png]] 按 Obsidian 的规则在笔记库里找，![](路径) 按笔记所在文件夹找。"""
    found: list[Path] = []
    vault = None
    for m in _EMBED.finditer(text):
        name = m.group(1).strip()
        if Path(name).suffix.lower() not in IMAGE_EXT:
            continue
        vault = vault or find_vault(md.parent) or md.parent
        cands = [vault / name, md.parent / name]
        hit = next((c for c in cands if c.is_file()), None)
        if not hit:
            same = _vault_images(vault).get(Path(name).name.lower(), [])
            hit = min(same, key=lambda f: len(f.parts)) if same else None
        if hit:
            found.append(hit)
    for m in _MD_IMG.finditer(text):
        ref = unquote(m.group(1))
        if re.match(r"^[a-z][a-z0-9+.-]*:", ref, re.I) or Path(ref).suffix.lower() not in IMAGE_EXT:
            continue
        f = md.parent / ref
        if f.is_file():
            found.append(f)
    return found


def load_doc(path: Path, root: Path) -> Doc:
    rel = path.relative_to(root).as_posix() if path.is_relative_to(root) else path.name
    suffix = path.suffix.lower()
    stat = path.stat()
    meta = {"大小": _size(stat.st_size), "修改时间": dt.datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M")}
    try:
        if suffix in {".md", ".markdown"}:
            text = read_text_file(path)
            if find_vault(path.parent) or _WIKI.search(text) or _CALLOUT.search(text):
                return Doc(path, rel, "text", obsidian_lines(text), meta)
            return Doc(path, rel, "text", text.splitlines(), meta)
        if suffix in TEXT_EXT:
            return Doc(path, rel, "text", read_text_file(path).splitlines(), meta)
        if suffix == ".docx":
            lines, extra = read_docx(path)
            meta.update(extra)
            return Doc(path, rel, "docx", lines, meta)
        if suffix == ".pptx":
            return Doc(path, rel, "pptx", read_pptx(path), meta)
        if suffix in TABLE_EXT:
            tables = read_table_rows(path)
            lines = []
            for name, rows in tables.items():
                if len(tables) > 1:
                    lines.append(f"[工作表 {name}]")
                lines.extend(",".join(r) for r in rows)
            return Doc(path, rel, "table", lines, meta, tables)
        if suffix in IMAGE_EXT:
            try:
                from PIL import Image

                with Image.open(path) as im:
                    meta["尺寸"] = f"{im.width}×{im.height}"
            except Exception:
                pass
            return Doc(path, rel, "image", [], meta)
        if suffix == ".pdf":
            return Doc(path, rel, "pdf", [], meta)
        if suffix == ".doc":
            meta["提示"] = "旧版 .doc 读不了，请在 Word 里另存为 .docx"
        return Doc(path, rel, "other", [], meta)
    except Exception as e:  # 单个文件读坏不影响其他文件
        meta["读取失败"] = str(e)[:200]
        return Doc(path, rel, "other", [], meta)


def _size(n: int) -> str:
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024 or unit == "GB":
            return f"{n:.0f} {unit}" if unit == "B" else f"{n:.1f} {unit}"
        n /= 1024
    return str(n)


def iter_files(paths: list[Path], skip: list[Path]) -> list[tuple[Path, Path]]:
    skip_resolved = [s.resolve() for s in skip]
    out = []
    for p in paths:
        p = p.resolve()
        if p.is_file():
            out.append((p, p.parent))
            continue
        for f in sorted(p.rglob("*")):
            if not f.is_file():
                continue
            parts = f.relative_to(p).parts
            if any(x.startswith(".") or x in SKIP_DIRS or x.startswith("~$") for x in parts):
                continue
            if any(f.resolve().is_relative_to(s) for s in skip_resolved):
                continue
            out.append((f, p))
    return out


def collect(paths: list[Path], skip: list[Path] | None = None) -> list[Doc]:
    files = iter_files(paths, skip or [])
    docs = [load_doc(f, root) for f, root in files]
    seen = {f.resolve() for f, _ in files}
    skip_resolved = [s.resolve() for s in skip or []]
    for (f, root), d in zip(list(files), list(docs)):
        if f.suffix.lower() not in {".md", ".markdown"} or d.kind != "text":
            continue
        for img in embedded_images(f, read_text_file(f)):
            r = img.resolve()
            if r in seen or any(r.is_relative_to(s) for s in skip_resolved):
                continue
            seen.add(r)
            extra = load_doc(img, root)
            extra.meta["嵌在"] = f"嵌在笔记「{d.rel}」里"
            docs.append(extra)
    return docs
