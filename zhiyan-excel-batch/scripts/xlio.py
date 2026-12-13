"""读取 .xlsx / .xlsm / .csv：找表头、记下合并单元格和原行号，原文件只读。"""
from __future__ import annotations

import csv
import hashlib
import io
import math
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

from cells import UserError, is_blank, to_halfwidth

OLE_MAGIC = b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1"
SUPPORTED = (".xlsx", ".xlsm", ".csv")


@dataclass
class Sheet:
    """一个工作表（CSV 算一个工作表）的原始网格。"""
    file: Path
    name: str                    # 工作表名；CSV 为空字符串
    grid: list                   # grid[i] 是第 i+1 行的值列表
    merged: list                 # [(min_row, min_col, max_row, max_col)]，1 起算
    encoding: str = ""
    hidden: bool = False

    @property
    def label(self):
        return f"{self.file.name}" + (f" ／ 工作表「{self.name}」" if self.name else "")


@dataclass
class Row:
    rid: str                     # 全流程唯一编号：来源名#原行号
    file: str                    # 来源文件名
    sheet: str                   # 来源工作表
    rowno: int                   # 原文件里的行号
    vals: dict                   # 当前值：列名 → 值
    raw: dict                    # 原始值（读进来时的样子，只读）：原列名 → 值
    mfill: dict = field(default_factory=dict)   # 合并单元格里非左上角的格：原列名 → 左上角的值
    cmap: dict = field(default_factory=dict)    # 当前列名 → 原列名（合并时改了列名也能找回原文）


@dataclass
class Table:
    name: str
    columns: list
    rows: list
    file: Path | None = None
    sheet: str = ""
    header_row: int = 0
    encoding: str = ""
    origins: set = field(default_factory=set)   # 由哪些输入表合成
    title_rows: list = field(default_factory=list)
    header_notes: list = field(default_factory=list)


def md5(path: Path) -> str:
    h = hashlib.md5()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def _busy_hint(p: Path) -> str:
    return f"「{p.name}」被其他程序占用，读不了（多半是正在 Excel 或 WPS 里打开着）。请先关闭这个文件再试。"


def check_file(p: Path):
    if not p.exists():
        raise UserError(f"找不到文件「{p}」。请检查文件名和所在位置。")
    suf = p.suffix.lower()
    if suf == ".xls":
        raise UserError(f"「{p.name}」是旧版 .xls 格式，读不了。请用 Excel 或 WPS 打开它，「另存为」Excel 工作簿（.xlsx）后再试。")
    if suf == ".et":
        raise UserError(f"「{p.name}」是 WPS 表格格式。请在 WPS 里「另存为」Excel 工作簿（.xlsx）后再试。")
    if suf not in SUPPORTED:
        raise UserError(f"「{p.name}」不是表格文件。能处理的是 .xlsx、.xlsm 和 .csv。")
    if p.name.startswith("~$"):
        raise UserError(f"「{p.name}」是 Excel 打开文件时自动生成的临时文件，不是真正的表格，请选原文件。")
    try:
        size = p.stat().st_size
        with open(p, "rb") as fh:
            head = fh.read(8)
    except PermissionError:
        raise UserError(_busy_hint(p))
    if size == 0:
        raise UserError(f"「{p.name}」是空文件（0 字节），里面什么都没有。")
    if suf in (".xlsx", ".xlsm") and head == OLE_MAGIC:
        raise UserError(f"「{p.name}」设置了打开密码（或者其实是旧版 .xls 改了扩展名），读不了。"
                        "请在 Excel 里打开它，去掉密码（文件 → 信息 → 保护工作簿 → 用密码进行加密，清空密码）后另存为 .xlsx 再试。")


def lock_file(p: Path) -> bool:
    """同目录下有 ~$文件名：这个文件多半正在 Excel 里打开着。"""
    return (p.parent / ("~$" + p.name)).exists() or (p.parent / ("~$" + p.name[2:])).exists()


def _trim(grid):
    while grid and all(is_blank(v) for v in grid[-1]):
        grid.pop()
    width = 0
    for r in grid:
        for j in range(len(r) - 1, -1, -1):
            if not is_blank(r[j]):
                width = max(width, j + 1)
                break
    return [list(r[:width]) + [None] * (width - len(r[:width])) for r in grid]


def _norm(v):
    if isinstance(v, float) and (math.isnan(v) or math.isinf(v)):
        return None
    return v


def read_sheets(p: Path) -> list[Sheet]:
    check_file(p)
    if p.suffix.lower() == ".csv":
        return [_read_csv(p)]
    import openpyxl
    try:
        wb = openpyxl.load_workbook(p, data_only=True, read_only=False)
    except PermissionError:
        raise UserError(_busy_hint(p))
    except zipfile.BadZipFile:
        raise UserError(f"「{p.name}」打不开：文件损坏，或者不是真正的 Excel 文件（可能是改了扩展名）。"
                        "请用 Excel 或 WPS 打开确认，再「另存为」.xlsx 后重试。")
    except Exception as e:  # openpyxl 对各种异常文件的报错五花八门
        raise UserError(f"「{p.name}」打不开（{type(e).__name__}）。请用 Excel 或 WPS 打开确认能正常显示，再「另存为」.xlsx 后重试。")
    out = []
    for ws in wb.worksheets:
        grid = [[_norm(c) for c in r] for r in ws.iter_rows(values_only=True)]
        merged = [(m.min_row, m.min_col, m.max_row, m.max_col) for m in ws.merged_cells.ranges]
        out.append(Sheet(p, ws.title, _trim(grid), merged, hidden=ws.sheet_state != "visible"))
    wb.close()
    return out


def _read_csv(p: Path) -> Sheet:
    try:
        data = p.read_bytes()
    except PermissionError:
        raise UserError(_busy_hint(p))
    text, enc = None, ""
    if data.startswith(b"\xef\xbb\xbf"):
        text, enc = data[3:].decode("utf-8", errors="strict"), "UTF-8（带 BOM）"
    else:
        for e, label in (("utf-8", "UTF-8"), ("gb18030", "GBK / GB18030")):
            try:
                text, enc = data.decode(e), label
                break
            except UnicodeDecodeError:
                continue
    if text is None:
        raise UserError(f"「{p.name}」的文字编码认不出来（不是 UTF-8 也不是 GBK）。请用 Excel 打开它，另存为 .xlsx 再试。")
    sample = text[:4096]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",\t;")
        delim = dialect.delimiter
    except csv.Error:
        delim = ","
    rd = csv.reader(io.StringIO(text, newline=""), delimiter=delim)
    grid, starts = [], []
    line = 1
    for rec in rd:
        starts.append(line)
        line = rd.line_num + 1
        grid.append([None if v == "" else v for v in rec])
    # CSV 的「行号」按记事本里看到的行算（字段里换行时以起始行为准）
    sh = Sheet(p, "", _trim(grid), [], encoding=enc)
    sh.line_of = starts
    return sh


def _is_texty(v):
    if not isinstance(v, str):
        return False
    t = to_halfwidth(v).strip()
    return bool(t) and not t.replace(".", "", 1).replace("-", "", 1).isdigit()


def detect_header(grid) -> int | None:
    """找表头所在行（0 起算）。表头上面的标题行、填表说明会跳过。"""
    scan = grid[:30]
    if not scan:
        return None
    widths = [sum(not is_blank(v) for v in r) for r in scan]
    maxw = max(widths)
    if maxw == 0:
        return None
    need = max(2, math.ceil(0.6 * maxw)) if maxw > 1 else 1
    for i, r in enumerate(scan):
        ne = [v for v in r if not is_blank(v)]
        if len(ne) < need:
            continue
        texty = sum(_is_texty(v) for v in ne)
        if texty / len(ne) < 0.8:
            continue
        names = [str(v).strip() for v in ne]
        if len(set(names)) < 0.8 * len(names):
            continue
        return i
    return None


def clean_header(v) -> str:
    return "".join(to_halfwidth(str(v)).split()) if v is not None else ""


def to_table(sh: Sheet, name: str, header_row: int | None = None) -> Table:
    """header_row：1 起算的表头行号；不给时自动识别。"""
    if header_row is None:
        h = detect_header(sh.grid)
        if h is None:
            where = sh.label
            raise UserError(f"在 {where} 里没找到表头（第一行列名）。请确认表格第一张表里有列名一行，"
                            "或者告诉 Codex 表头在第几行。")
    else:
        h = header_row - 1
        if h < 0 or h >= len(sh.grid):
            raise UserError(f"{sh.label} 只有 {len(sh.grid)} 行，表头不可能在第 {header_row} 行。")
    line_of = getattr(sh, "line_of", None)
    rowno = (lambda i: line_of[i]) if line_of else (lambda i: i + 1)
    hdr = sh.grid[h]
    cols, notes, seen = [], [], {}
    for j, v in enumerate(hdr):
        c = clean_header(v)
        if not c:
            if all(is_blank(r[j]) for r in sh.grid[h + 1:]):
                cols.append(None)
                continue
            c = f"未命名列{j + 1}"
            notes.append(f"第 {j + 1} 列没有列名，暂时叫「{c}」")
        elif c != str(v):
            notes.append(f"列名「{str(v).strip()}」里有空格或换行，已按「{c}」读取")
        if c in seen:
            seen[c] += 1
            c2 = f"{c}_{seen[c]}"
            notes.append(f"列名「{c}」出现了不止一次，第 {j + 1} 列暂时叫「{c2}」")
            c = c2
        else:
            seen[c] = 1
        cols.append(c)
    # 合并单元格：数据区里非左上角的格，记下左上角的值
    mf = {}
    for r1, c1, r2, c2 in sh.merged:
        if r2 - 1 <= h:
            continue
        anchor = sh.grid[r1 - 1][c1 - 1] if r1 - 1 < len(sh.grid) and c1 - 1 < len(sh.grid[r1 - 1]) else None
        for r in range(max(r1, h + 2), r2 + 1):
            for c in range(c1, c2 + 1):
                if (r, c) != (r1, c1):
                    mf[(r, c)] = anchor
    rows = []
    for i in range(h + 1, len(sh.grid)):
        g = sh.grid[i]
        vals, fill = {}, {}
        for j, c in enumerate(cols):
            if c is None:
                continue
            vals[c] = g[j] if j < len(g) else None
            if (i + 1, j + 1) in mf:
                fill[c] = mf[(i + 1, j + 1)]
        rn = rowno(i)
        rows.append(Row(f"{name}#{rn}", sh.file.name, sh.name, rn, vals, dict(vals), fill, {c: c for c in vals}))
    cols = [c for c in cols if c is not None]
    t = Table(name, cols, rows, sh.file, sh.name, rowno(h), sh.encoding, {name})
    t.title_rows = [rowno(i) for i in range(h) if any(not is_blank(v) for v in sh.grid[i])]
    t.header_notes = notes
    return t


def collect_files(paths) -> tuple[list[Path], list[str]]:
    """展开文件夹（只看第一层），返回 (要读的文件, 跳过的说明)。"""
    files, skipped = [], []
    for raw in paths:
        p = Path(raw).expanduser().resolve()
        if p.is_dir():
            for q in sorted(p.iterdir()):
                if q.name.startswith((".", "~$")) or q.is_dir():
                    continue
                if q.suffix.lower() in SUPPORTED:
                    files.append(q)
                elif q.suffix.lower() in (".xls", ".et"):
                    skipped.append(f"「{q.name}」是旧格式，没有读取。请用 Excel 或 WPS「另存为」.xlsx 后再体检。")
        else:
            check_file(p)
            files.append(p)
    seen, uniq = set(), []
    for f in files:
        if f not in seen:
            seen.add(f)
            uniq.append(f)
    if not uniq:
        raise UserError("给的位置里没有能读的表格文件（.xlsx、.xlsm、.csv）。" + ("".join(skipped)))
    return uniq, skipped
