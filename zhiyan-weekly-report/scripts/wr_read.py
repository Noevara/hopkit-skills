"""读取工作材料：笔记、Word 草稿（含修订和批注）、Excel / CSV、聊天记录，切成带位置的小段，并找出文中的日期。"""

from __future__ import annotations

import csv
import datetime as dt
import io
import re
import unicodedata
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

from zy_obsidian import CALLOUT, WIKI, find_vault, obsidian_lines

TEXT_EXT = {".md", ".markdown", ".txt", ".text", ".log"}
TABLE_EXT = {".csv", ".tsv", ".xlsx", ".xlsm"}
IMAGE_EXT = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".svg", ".webp", ".heic"}
SKIP_DIRS = {"__pycache__", "node_modules", ".git", ".venv", "venv"}
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
MAX_ROWS_AS_UNITS = 60  # 表格不超过这么多行时，每行都编号；更多时只给摘要和带备注的行


class UserError(Exception):
    pass


@dataclass
class Unit:
    """一小段可引用的原文。"""
    loc: str  # 位置：第 3 行 / 第 5 段 / 表格第 4 行 / 摘要
    text: str
    kind: str = "正文"  # 正文 / 修订插入 / 修订删除 / 批注 / 表格摘要 / 表格行
    dates: list = field(default_factory=list)  # 这一段里出现的日期 [date]


@dataclass
class Doc:
    path: Path
    rel: str
    kind: str  # 笔记 / Word / 表格 / 聊天记录 / 图片 / PDF / 旧格式 / 其他
    mtime: dt.datetime
    units: list = field(default_factory=list)
    note: str = ""  # 读不了时的原因和处理办法
    revisions: dict = field(default_factory=dict)  # Word 修订统计
    title: str = ""
    readable: bool = True

    def all_dates(self) -> list:
        out = []
        for u in self.units:
            out.extend(u.dates)
        return out


# ---------------------------------------------------------------- 日期

_D_FULL = re.compile(r"(?<!\d)((?:19|20)\d{2})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*[日号]?(?!\d)")
_D_MD_CN = re.compile(r"(?<!\d)(\d{1,2})\s*月\s*(\d{1,2})\s*[日号]?(?![\d.])")
_D_MD_SLASH = re.compile(r"(?<![\d/.])(\d{1,2})/(\d{1,2})(?![\d/])")
_D_YM = re.compile(r"(?<!\d)((?:19|20)\d{2})\s*[-/.年]\s*(\d{1,2})\s*月?(?![\d\-/.月])")


def _mk(y, m, d):
    try:
        return dt.date(int(y), int(m), int(d))
    except ValueError:
        return None


def find_dates(text: str, year: int) -> list[tuple[int, int, dt.date]]:
    """文中的日期：[(起, 止, 日期)]。没写年份的按 year 算。"""
    s = unicodedata.normalize("NFKC", text or "")
    out, taken = [], []

    def free(a, b):
        return all(b <= x or a >= y for x, y in taken)

    for m in _D_FULL.finditer(s):
        d = _mk(m[1], m[2], m[3])
        if d:
            out.append((m.start(), m.end(), d))
            taken.append((m.start(), m.end()))
    for rx in (_D_MD_CN, _D_MD_SLASH):
        for m in rx.finditer(s):
            if not free(m.start(), m.end()):
                continue
            d = _mk(year, m[1], m[2])
            if d:
                out.append((m.start(), m.end(), d))
                taken.append((m.start(), m.end()))
    out.sort()
    return out


def dates_in(text: str, year: int) -> list[dt.date]:
    return [d for _, _, d in find_dates(text, year)]


# ---------------------------------------------------------------- 读文件

def read_text_file(path: Path) -> str:
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "gb18030"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


_CHAT_LINE = re.compile(r"^\s*(?:\[?(?:(?:19|20)\d{2}[-/.年]\d{1,2}[-/.月]\d{1,2}日?|\d{1,2}[-/月]\d{1,2}日?)?\s*\d{1,2}:\d{2}(?::\d{2})?\]?\s*)"
                        r"[^\s：:]{1,12}[：:]")
_CHAT_NAME = re.compile(r"^\s*[^\s：:]{1,12}[：:]\s*\S")


def looks_like_chat(lines: list[str], name: str) -> bool:
    if re.search(r"聊天|群聊|微信|QQ|对话|chat", name, re.I):
        return True
    body = [ln for ln in lines if ln.strip()]
    if len(body) < 3:
        return False
    hits = sum(1 for ln in body if _CHAT_LINE.match(ln))
    return hits >= max(3, len(body) // 3)


def read_text_units(path: Path, year: int) -> tuple[list[Unit], str]:
    text = read_text_file(path)
    lines = text.splitlines()
    if path.suffix.lower() in {".md", ".markdown"} and (
            find_vault(path.parent) or WIKI.search(text) or CALLOUT.search(text)):
        lines = obsidian_lines(text)
    units = []
    for i, ln in enumerate(lines, 1):
        t = ln.strip()
        if t:
            units.append(Unit(f"第 {i} 行", t, dates=dates_in(t, year)))
    # 日记类笔记（如 Obsidian 的「2026-11-20.md」）：文件名就是那天的日期
    named = [d for _, _, d in find_dates(path.stem, year) if _D_FULL.search(unicodedata.normalize("NFKC", path.stem))]
    if named and units and named[0] not in units[0].dates:
        units[0].dates.insert(0, named[0])
    kind = "聊天记录" if looks_like_chat(lines, path.name) else "笔记"
    return units, kind


def _p_text(p) -> str:
    # 现在的文字：w:t（含修订插入），不含 w:delText（修订删除的文字）
    return "".join(t.text or "" for t in p.iter(f"{W}t"))


def _rev_date(e) -> dt.date | None:
    v = e.get(f"{W}date") or ""
    m = re.match(r"(\d{4})-(\d{2})-(\d{2})", v)
    return _mk(*m.groups()) if m else None


def read_docx_units(path: Path, year: int) -> tuple[list[Unit], dict, str]:
    from docx import Document

    try:
        d = Document(str(path))
    except PermissionError:
        raise
    except Exception as e:  # noqa: BLE001
        raise ValueError(f"Word 文件打不开（{str(e)[:80]}）") from e
    body = d.element.body
    units: list[Unit] = []
    n_par = 0
    title = ""
    rev = {"插入": 0, "删除": 0, "修订人": set(), "日期": set()}
    n_tbl = 0
    for el in body.iterchildren():
        if el.tag == f"{W}p":
            text = _p_text(el).strip()
            ins = [e for e in el.iter(f"{W}ins")]
            dels = [e for e in el.iter(f"{W}del")]
            if not text and not dels:
                continue
            n_par += 1
            if text:
                if not title:
                    title = text
                units.append(Unit(f"第 {n_par} 段", text, dates=dates_in(text, year)))
            for kind, els, tag in (("修订插入", ins, "t"), ("修订删除", dels, "delText")):
                for e in els:
                    seg = "".join(t.text or "" for t in e.iter(f"{W}{tag}")).strip()
                    if not seg:
                        continue
                    who = e.get(f"{W}author") or ""
                    day = _rev_date(e)
                    rev["插入" if kind == "修订插入" else "删除"] += 1
                    if who:
                        rev["修订人"].add(who)
                    if day:
                        rev["日期"].add(day)
                    head = "（" + "，".join(x for x in (who, day.isoformat() if day else "") if x) + "）" if (who or day) else ""
                    units.append(Unit(f"第 {n_par} 段", f"{'插入' if kind == '修订插入' else '删除'}{head}：{seg}", kind,
                                      dates=([day] if day else []) + dates_in(seg, year)))
        elif el.tag == f"{W}tbl":
            n_tbl += 1
            for r, tr in enumerate(el.iter(f"{W}tr"), 1):
                cells = [" ".join(_p_text(p) for p in tc.iter(f"{W}p")).strip() for tc in tr.iter(f"{W}tc")]
                line = " | ".join(cells).strip(" |")
                if line:
                    units.append(Unit(f"表格 {n_tbl} 第 {r} 行", line, "表格行", dates=dates_in(line, year)))
    for c in _docx_comments(path):
        who, day, text = c
        units.append(Unit("批注", f"{who}{('（' + day.isoformat() + '）') if day else ''}：{text}", "批注",
                          dates=([day] if day else []) + dates_in(text, year)))
    info = {}
    if rev["插入"] or rev["删除"]:
        info = {"插入": rev["插入"], "删除": rev["删除"], "修订人": sorted(rev["修订人"]),
                "日期": sorted(x.isoformat() for x in rev["日期"])}
    return units, info, title


def _docx_comments(path: Path) -> list[tuple[str, dt.date | None, str]]:
    try:
        with zipfile.ZipFile(path) as z:
            if "word/comments.xml" not in z.namelist():
                return []
            from lxml import etree

            root = etree.fromstring(z.read("word/comments.xml"))
    except Exception:  # noqa: BLE001
        return []
    out = []
    for c in root.iter(f"{W}comment"):
        text = "".join(t.text or "" for t in c.iter(f"{W}t")).strip()
        if text:
            out.append((c.get(f"{W}author") or "", _rev_date(c), text))
    return out


def _fmt_cell(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float):
        return f"{v:.10g}"
    if isinstance(v, dt.datetime):
        return v.strftime("%Y-%m-%d") if (v.hour, v.minute) == (0, 0) else v.strftime("%Y-%m-%d %H:%M")
    if isinstance(v, dt.date):
        return v.strftime("%Y-%m-%d")
    return str(v).strip()


def read_table_sheets(path: Path) -> dict[str, list[list[str]]]:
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
        return {"": [r for r in rows if any(r)]}
    from openpyxl import load_workbook

    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except PermissionError:
        raise
    except Exception as e:  # noqa: BLE001
        raise ValueError(f"Excel 文件打不开（{str(e)[:80]}）") from e
    out = {}
    for ws in wb.worksheets:
        rows = []
        for r in ws.iter_rows(values_only=True):
            cells = [_fmt_cell(v) for v in r]
            while cells and not cells[-1]:
                cells.pop()
            if any(cells):
                rows.append(cells)
        if rows:
            out[ws.title] = rows
    wb.close()
    return out


_NUMCELL = re.compile(r"^-?\d+(?:\.\d+)?%?$")


def _num(s: str):
    s = s.replace(",", "")
    if not _NUMCELL.match(s):
        return None
    return float(s.rstrip("%"))


def _fmt_num(v: float) -> str:
    return str(int(v)) if v == int(v) else f"{v:.10g}"


def table_units(sheets: dict[str, list[list[str]]], year: int) -> list[Unit]:
    """表格：表头、行数、各列的取值范围（不分析、不解读），带备注的行，表格不大时每行都编号。"""
    units = []
    multi = len(sheets) > 1
    for name, rows in sheets.items():
        pre = f"工作表「{name}」" if (multi or name) and name else ""
        loc0 = f"{pre} " if pre else ""
        head, data = rows[0], rows[1:]
        width = max(len(r) for r in rows)
        units.append(Unit(f"{loc0}摘要".strip(), f"{pre}共 {len(data)} 行数据、{width} 列；列名：{'、'.join(h or '（空）' for h in head)}",
                          "表格摘要"))
        for j, h in enumerate(head):
            col = [r[j] for r in data if j < len(r) and r[j]]
            if not col:
                continue
            nums = [_num(c) for c in col]
            if all(v is not None for v in nums):
                ints = all(v == int(v) for v in nums)
                txt = f"列「{h}」：{len(col)} 个数值，最小 {_fmt_num(min(nums))}，最大 {_fmt_num(max(nums))}"
                if ints:
                    txt += f"，合计 {_fmt_num(sum(nums))}"
                units.append(Unit(f"{loc0}摘要".strip(), txt, "表格摘要"))
            else:
                vals = {}
                for c in col:
                    vals[c] = vals.get(c, 0) + 1
                if len(vals) <= 8 and len(col) > len(vals):
                    units.append(Unit(f"{loc0}摘要".strip(), f"列「{h}」各取值的行数：" +
                                      "，".join(f"{k} {v}" for k, v in vals.items()), "表格摘要"))
        note_cols = [j for j, h in enumerate(head) if re.search(r"备注|说明|注释|note|remark|comment", h or "", re.I)]
        small = len(data) <= MAX_ROWS_AS_UNITS
        for i, r in enumerate(data, 2):
            noted = any(j < len(r) and r[j] for j in note_cols)
            if small or noted:
                line = "，".join(f"{head[j] if j < len(head) and head[j] else f'第{j + 1}列'} {c}" for j, c in enumerate(r) if c)
                units.append(Unit(f"{loc0}表格第 {i} 行".strip(), line, "表格行", dates=dates_in(",".join(r), year)))
    return units


def load_doc(path: Path, root: Path, year: int) -> Doc:
    rel = path.relative_to(root).as_posix()
    suffix = path.suffix.lower()
    mtime = dt.datetime.fromtimestamp(path.stat().st_mtime)
    doc = Doc(path, rel, "其他", mtime)
    try:
        if suffix in TEXT_EXT:
            doc.units, doc.kind = read_text_units(path, year)
            doc.title = doc.units[0].text if doc.units else ""
        elif suffix == ".docx":
            doc.kind = "Word"
            doc.units, doc.revisions, doc.title = read_docx_units(path, year)
        elif suffix in TABLE_EXT:
            doc.kind = "表格"
            doc.units = table_units(read_table_sheets(path), year)
        elif suffix in IMAGE_EXT:
            doc.kind, doc.readable = "图片", False
            doc.note = "图片不读取内容。和周报有关的，请直接打开看，或把要写的内容记进笔记"
        elif suffix == ".pdf":
            doc.kind, doc.readable = "PDF", False
            doc.note = "PDF 不读取。要用里面的内容，请另存为 Word（.docx），或把要用的段落复制进 .txt"
        elif suffix in {".doc", ".xls", ".ppt", ".wps", ".et"}:
            doc.kind, doc.readable = "旧格式", False
            new = {".doc": ".docx", ".wps": ".docx", ".xls": ".xlsx", ".et": ".xlsx", ".ppt": ".pptx"}[suffix]
            doc.note = f"旧格式 {suffix} 读不了，请用 Word / WPS / Excel 打开后「另存为」{new}"
        elif suffix == ".pptx":
            doc.kind, doc.readable = "PPT", False
            doc.note = "PPT 不读取。要用里面的内容，请把要点复制进 .txt 或 .md"
        else:
            doc.readable = False
            doc.note = "这种文件读不了，和周报有关的内容请复制进 .txt 或 .md"
    except PermissionError:
        doc.readable = False
        doc.note = "文件打不开，可能正在 Word / WPS / Excel 里打开着，关掉后请 Codex 重新整理材料"
    except (ValueError, UnicodeError, zipfile.BadZipFile, KeyError) as e:
        doc.readable = False
        doc.note = f"读取失败：{str(e)[:120]}。可以用 Word / Excel 打开后另存一份再试"
    if doc.readable and not doc.units:
        doc.note = "文件是空的"
    return doc


def iter_files(root: Path, skip: list[Path]) -> list[Path]:
    out = []
    skip = [s.resolve() for s in skip]
    for f in sorted(root.rglob("*")):
        if not f.is_file():
            continue
        parts = f.relative_to(root).parts
        if any(x.startswith(".") or x in SKIP_DIRS or x.startswith("~$") for x in parts):
            continue
        if any(f.resolve().is_relative_to(s) for s in skip):
            continue
        if (f.parent / "素材.json").exists() and f.parent != root:  # 以前生成的结果文件夹
            continue
        out.append(f)
    return out
