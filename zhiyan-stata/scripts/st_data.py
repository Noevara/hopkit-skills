"""读 Excel / CSV，认列（列名、#序号、模糊匹配），按分析剔除缺失。"""
from __future__ import annotations

import csv
import io
import math
import re
from pathlib import Path

import hk_route as hk

MISSING = {"", "na", "n/a", "nan", "null", "none", "-", "—", "缺失", "空", "#n/a", "#null!", "."}


def to_num(v):
    if v is None:
        return None
    if isinstance(v, bool):
        return float(v)
    if isinstance(v, (int, float)):
        return None if isinstance(v, float) and math.isnan(v) else float(v)
    s = str(v).strip().replace(",", "")
    if s.lower() in MISSING:
        return None
    if s.endswith("%"):
        try:
            return float(s[:-1]) / 100
        except ValueError:
            return None
    try:
        return float(s)
    except ValueError:
        return None


def is_missing(v):
    return v is None or (isinstance(v, float) and math.isnan(v)) or str(v).strip().lower() in MISSING


class Data:
    def __init__(self, path, names, rows):
        self.path, self.names, self.rows = path, names, rows

    def col(self, ref):
        if ref in self.names:
            return self.names.index(ref)
        m = re.fullmatch(r"#(\d+)", ref.strip())
        if m and 1 <= int(m[1]) <= len(self.names):
            return int(m[1]) - 1
        low = [n.lower().replace(" ", "") for n in self.names]
        r = ref.lower().replace(" ", "")
        if r in low:
            return low.index(r)
        hit = [i for i, n in enumerate(low) if r in n]
        if len(hit) == 1:
            return hit[0]
        if hit:
            raise hk.UserError(f"「{ref}」对得上好几列：{'、'.join(self.names[i] for i in hit[:6])}，写全列名或用 #序号")
        raise hk.UserError(f"没有「{ref}」这一列。列名有：{'、'.join(self.names[:30])}（vars 命令能看全部）")

    def name(self, ref):
        return self.names[self.col(ref)]

    def raw(self, ref):
        i = self.col(ref)
        return [r[i] if i < len(r) else None for r in self.rows]

    def kind(self, ref):
        vals = [v for v in self.raw(ref) if not is_missing(v)]
        if not vals:
            return "空"
        nums = [to_num(v) for v in vals]
        if sum(x is not None for x in nums) < 0.95 * len(vals):
            return "分类"
        u = {x for x in nums if x is not None}
        if len(u) <= 2 or (len(u) <= 7 and all(float(x).is_integer() for x in u) and len(vals) >= 4 * len(u)):
            return "分类或等级"
        return "数值"

    def frame(self, nums=(), cats=()):
        """按列表删除缺失：返回 (数值列 list[list[float]], 分类列 list[list[str]], 剔除数)"""
        ni = [self.col(c) for c in nums]
        ci = [self.col(c) for c in cats]
        N, C, drop = [[] for _ in ni], [[] for _ in ci], 0
        for r in self.rows:
            get = (lambda i: r[i] if i < len(r) else None)
            nv = [to_num(get(i)) for i in ni]
            cv = [get(i) for i in ci]
            if any(v is None for v in nv) or any(is_missing(v) for v in cv):
                drop += 1
                continue
            for k, v in enumerate(nv):
                N[k].append(v)
            for k, v in enumerate(cv):
                C[k].append(label(v))
        return N, C, drop


def label(v):
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def load(path, sheet=None):
    f = hk.need_file(path, ".xlsx", ".xlsm", ".csv", ".txt", ".tsv", ".sav", ".xls", ".dta")
    ext = f.suffix.lower()
    if ext == ".sav":
        raise hk.UserError("SPSS 的 .sav 先在 SPSS 里「文件 → 导出 → Excel」存成 xlsx 再来")
    if ext == ".dta":
        raise hk.UserError("Stata 的 .dta 先在 Stata 里存成 Excel：export excel using 数据.xlsx, firstrow(variables) nolabel，再拿 xlsx 来")
    if ext == ".xls":
        raise hk.UserError("老版 .xls 请用 Excel 或 WPS 另存为 .xlsx 再来")
    if ext in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        wb = load_workbook(f, read_only=True, data_only=True)
        if sheet and sheet not in wb.sheetnames:
            raise hk.UserError(f"没有工作表「{sheet}」，有：{'、'.join(wb.sheetnames)}")
        ws = wb[sheet] if sheet else wb.worksheets[0]
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
    else:
        raw = f.read_bytes()
        text = None
        for enc in ("utf-8-sig", "gb18030"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            raise hk.UserError("文件编码认不出，请另存为 UTF-8 的 CSV 或 xlsx")
        dialect = "excel-tab" if ext == ".tsv" or text[:2000].count("\t") > text[:2000].count(",") else "excel"
        rows = [list(r) for r in csv.reader(io.StringIO(text), dialect)]
    rows = [r for r in rows if any(not is_missing(v) for v in r)]
    if len(rows) < 3:
        raise hk.UserError("数据太少：第一行写变量名，下面每行一个人（一条记录）")
    head = rows[0]
    names, seen = [], set()
    for k, h in enumerate(head):
        n = str(h).strip() if not is_missing(h) else f"第{k + 1}列"
        while n in seen:
            n += "_2"
        seen.add(n)
        names.append(n)
    width = len(names)
    body = [(r + [None] * width)[:width] for r in rows[1:]]
    return Data(Path(f), names, body)
