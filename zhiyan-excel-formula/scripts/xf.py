"""Excel函数·公式：先看清表里有哪些列，再把写好的公式放进用户自己的表里逐行算一遍（本机计算，
不用打开 Excel），对不上的、报错的标出来；核对已有公式里的报错、整列不一致、VLOOKUP 近似匹配、
文本型数字；另存一份填好公式的表。免费，不联网。"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import logging
import re
import sys
import time
import zipfile
from pathlib import Path

import hk_route as hk

MAX_CELLS = 400_000
NEW = {
    "XLOOKUP": ("Excel 2021 / 365、WPS 2023 以后", "INDEX + MATCH"),
    "XMATCH": ("Excel 2021 / 365", "MATCH"),
    "FILTER": ("Excel 2021 / 365、WPS 2023 以后", "辅助列 + 筛选，或 INDEX + SMALL + IF 数组公式"),
    "UNIQUE": ("Excel 2021 / 365、WPS 2023 以后", "数据 → 删除重复项，或数据透视表"),
    "SORT": ("Excel 2021 / 365", "数据 → 排序"),
    "SORTBY": ("Excel 2021 / 365", "数据 → 排序"),
    "SEQUENCE": ("Excel 2021 / 365", "ROW() - 1 往下拉"),
    "LET": ("Excel 2021 / 365", "把中间结果放辅助列"),
    "LAMBDA": ("Excel 365", "辅助列"),
    "TEXTSPLIT": ("Excel 365", "数据 → 分列"),
    "TEXTBEFORE": ("Excel 365", "LEFT + FIND"),
    "TEXTAFTER": ("Excel 365", "MID + FIND"),
    "VSTACK": ("Excel 365", "复制粘贴合并"),
    "HSTACK": ("Excel 365", "复制粘贴合并"),
    "TAKE": ("Excel 365", "INDEX"),
    "DROP": ("Excel 365", "INDEX"),
    "CHOOSECOLS": ("Excel 365", "INDEX"),
    "TEXTJOIN": ("Excel 2019 以后", "& 连接"),
    "CONCAT": ("Excel 2019 以后", "CONCATENATE 或 &"),
    "IFS": ("Excel 2019 以后", "IF 套 IF"),
    "SWITCH": ("Excel 2019 以后", "IF 套 IF 或 CHOOSE"),
    "MAXIFS": ("Excel 2019 以后", "MAX(IF(…)) 数组公式"),
    "MINIFS": ("Excel 2019 以后", "MIN(IF(…)) 数组公式"),
}
FUNCS = {
    "SUM": "求和", "SUMIF": "按一个条件求和", "SUMIFS": "按多个条件求和（求和区域写在最前）", "SUMPRODUCT": "对应相乘再求和，也能做多条件计数求和",
    "COUNT": "数有几个数字", "COUNTA": "数有几个非空", "COUNTBLANK": "数空格子", "COUNTIF": "按一个条件计数", "COUNTIFS": "按多个条件计数",
    "AVERAGE": "平均", "AVERAGEIF": "按条件求平均", "AVERAGEIFS": "按多个条件求平均", "MAX": "最大", "MIN": "最小", "MAXIFS": "按条件取最大",
    "MINIFS": "按条件取最小", "MEDIAN": "中位数", "LARGE": "第 k 大", "SMALL": "第 k 小", "RANK": "排名", "RANK.EQ": "排名",
    "ROUND": "四舍五入", "ROUNDUP": "向上舍入", "ROUNDDOWN": "向下舍入", "INT": "取整（向下）", "MOD": "余数", "ABS": "绝对值",
    "VLOOKUP": "按第一列查找，返回同一行第 n 列（第 4 个参数写 FALSE 精确查找）", "HLOOKUP": "按第一行查找", "LOOKUP": "查找（要求升序，或 LOOKUP(1,0/(条件),结果) 的写法）",
    "XLOOKUP": "查找并返回对应值，查不到可以写默认值", "INDEX": "取区域里第几行第几列", "MATCH": "找位置（第 3 个参数写 0 精确）", "XMATCH": "找位置",
    "OFFSET": "按偏移取区域", "INDIRECT": "把文字当成引用", "CHOOSE": "按序号选一个", "ROW": "行号", "COLUMN": "列号",
    "IF": "如果…就…否则…", "IFS": "多个条件依次判断", "IFERROR": "出错时换成别的值", "IFNA": "#N/A 时换成别的值", "AND": "都满足", "OR": "满足一个",
    "NOT": "取反", "SWITCH": "按值对应", "ISBLANK": "是不是空", "ISNUMBER": "是不是数字", "ISTEXT": "是不是文本", "ISERROR": "是不是错误",
    "LEFT": "从左取几个字", "RIGHT": "从右取几个字", "MID": "从中间第几个字起取几个", "LEN": "字数", "FIND": "找字的位置（区分大小写）",
    "SEARCH": "找字的位置（不区分大小写、可用通配符）", "SUBSTITUTE": "替换文字", "REPLACE": "按位置替换", "TRIM": "去掉多余空格", "CLEAN": "去掉不可见字符",
    "TEXT": "数字、日期按格式变文字", "VALUE": "文本变数字", "CONCATENATE": "连接文字", "CONCAT": "连接文字", "TEXTJOIN": "用分隔符连接，可跳过空值",
    "UPPER": "大写", "LOWER": "小写", "REPT": "重复文字", "EXACT": "两段文字是否完全一样",
    "TODAY": "今天", "NOW": "现在", "DATE": "用年月日组成日期", "YEAR": "年", "MONTH": "月", "DAY": "日", "WEEKDAY": "星期几（第 2 参数写 2 时周一是 1）",
    "WEEKNUM": "第几周", "EDATE": "几个月后的同一天", "EOMONTH": "几个月后的月底", "DATEDIF": "两个日期差几年 / 月 / 天（Y / M / D）",
    "NETWORKDAYS": "两个日期之间的工作日", "WORKDAY": "几个工作日后", "DATEVALUE": "文字日期变日期", "DAYS": "相差天数", "HOUR": "小时", "MINUTE": "分钟",
    "FILTER": "按条件筛出多行", "UNIQUE": "去重", "SORT": "排序", "SORTBY": "按别的列排序", "SEQUENCE": "生成序号", "LET": "给中间结果起名字",
    "PMT": "每期还款额", "IPMT": "每期利息", "PPMT": "每期本金", "FV": "终值", "PV": "现值", "RATE": "利率", "NPV": "净现值", "IRR": "内部收益率",
    "STDEV": "标准差（样本）", "STDEV.S": "标准差（样本）", "VAR": "方差", "CORREL": "相关系数", "PERCENTILE": "百分位", "QUARTILE": "四分位",
    "HYPERLINK": "超链接", "N": "转成数字", "T": "转成文字", "NA": "返回 #N/A",
}
ERRS = {
    "#N/A": "查不到：查找值在被查区域里不存在；常见原因是前后有空格、一边是数字一边是文本型数字、VLOOKUP 的查找值不在区域第一列",
    "#DIV/0!": "除以 0 或除以空格子：用 IF(除数=0,\"\",…) 或 IFERROR 包一下",
    "#VALUE!": "类型不对：拿文字做了加减乘除，或者日期是文字格式",
    "#REF!": "引用失效：引用的行、列、表被删了，或者 INDEX / VLOOKUP 的列号超出区域",
    "#NAME?": "函数名或名称写错了，或者这个版本的 Excel / WPS 没有这个函数",
    "#NUM!": "数字不合理：比如 DATEDIF 开始日期晚于结束日期、负数开平方",
    "#NULL!": "区域写法不对（两个区域之间少了逗号）",
    "#SPILL!": "结果要往下或往右铺开，但下面 / 右边的格子不是空的",
    "#CALC!": "FILTER 等函数没有结果（可以给 FILTER 写第 3 个参数）",
}
DATE_FN = ("DATE", "EDATE", "EOMONTH", "TODAY", "NOW", "WORKDAY", "DATEVALUE")


def quiet():
    logging.disable(logging.CRITICAL)


class Book:
    """把整本表读成二维列表：values（缓存值）和 forms（公式原文）"""

    def __init__(self, path):
        self.path = hk.need_file(path, ".xlsx", ".xlsm", ".csv", ".xls", ".et", ".numbers")
        suf = self.path.suffix.lower()
        if suf in (".xls", ".et", ".numbers"):
            raise hk.UserError(f"{suf} 读不了：在 Excel / WPS 里另存为 .xlsx 再用")
        self.names = {}
        if suf == ".csv":
            rows = read_csv(self.path)
            self.sheets = {"Sheet1": rows}
            self.forms = {"Sheet1": [[v if isinstance(v, str) and v.startswith("=") else None for v in r] for r in rows]}
            self.order = ["Sheet1"]
            self.drawings = False
            return
        import openpyxl
        v = openpyxl.load_workbook(self.path, data_only=True, read_only=True)
        f = openpyxl.load_workbook(self.path, data_only=False, read_only=True)
        self.order = v.sheetnames
        self.sheets, self.forms = {}, {}
        for n in self.order:
            self.sheets[n] = [list(r) for r in v[n].iter_rows(values_only=True)]
            self.forms[n] = [[x if isinstance(x, str) and x.startswith("=") else (getattr(x, "text", None)) for x in r]
                             for r in f[n].iter_rows(values_only=True)]
            if sum(len(r) for r in self.sheets[n]) > MAX_CELLS * 3:
                raise hk.UserError(f"「{n}」太大（超过 {MAX_CELLS * 3:,} 个格子），先删掉用不到的行列，或者复制一部分出来试公式")
        try:
            for name, dn in f.defined_names.items():
                self.names[name.upper()] = dn.attr_text
        except AttributeError:
            pass
        v.close()
        f.close()
        with zipfile.ZipFile(self.path) as z:
            self.drawings = any(n.startswith(("xl/drawings/", "xl/charts/", "xl/pivotTables/")) for n in z.namelist())

    def sheet(self, name=None):
        if not name:
            return self.order[0]
        for n in self.order:
            if n == name or n.upper() == name.upper():
                return n
        raise hk.UserError(f"没有「{name}」这张表。有：{'、'.join(self.order)}")

    def size(self, sh):
        rows = self.sheets[sh]
        return len(rows), max((len(r) for r in rows), default=0)

    def cell(self, sh, r, c):
        rows = self.sheets[sh]
        if r - 1 < len(rows) and c - 1 < len(rows[r - 1]):
            return rows[r - 1][c - 1]
        return None

    def form(self, sh, r, c):
        rows = self.forms[sh]
        if r - 1 < len(rows) and c - 1 < len(rows[r - 1]):
            return rows[r - 1][c - 1]
        return None


def read_csv(p):
    raw = p.read_bytes()
    for enc in ("utf-8-sig", "gb18030"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise hk.UserError("CSV 的编码认不出来，另存为 UTF-8 或 xlsx 再试")
    out = []
    for r in csv.reader(text.splitlines()):
        out.append([num(x) for x in r])
    return out


def num(x):
    if x == "":
        return None
    if re.fullmatch(r"-?\d+", x) and not (len(x) > 1 and x.startswith("0")) and len(x) < 16:
        return int(x)
    if re.fullmatch(r"-?\d*\.\d+", x):
        return float(x)
    return x


def to_xl(v):
    import schedula as sh
    from openpyxl.utils.datetime import to_excel
    if v is None or v == "":
        return sh.EMPTY
    if isinstance(v, (dt.datetime, dt.date, dt.time)):
        return to_excel(v)
    if isinstance(v, dt.timedelta):
        return v.total_seconds() / 86400
    return v


def bounds(ref, book, sh):
    from openpyxl.utils.cell import range_boundaries
    nr, nc = book.size(sh)
    c0, r0, c1, r1 = range_boundaries(ref.replace("$", ""))
    c0, r0 = c0 or 1, r0 or 1
    c1, r1 = c1 or max(nc, 1), r1 or max(nr, 1)
    if (c1 - c0 + 1) * (r1 - r0 + 1) > MAX_CELLS:
        raise hk.UserError(f"引用 {ref} 太大（超过 {MAX_CELLS:,} 个格子）：把整列引用改成具体范围，比如 A2:A5000")
    return c0, r0, c1, r1


def split_ref(ref, default):
    if "!" in ref:
        s, r = ref.rsplit("!", 1)
        s = s.strip("'").replace("''", "'")
        if s.startswith("["):
            raise hk.UserError(f"公式引用了别的文件（{ref}），本机只能算同一个文件里的")
        return s, r
    return default, ref


def value_of(ref, book, sh, cache, warn):
    import numpy as np
    key = (sh, ref.replace("$", "").upper())
    if key in cache:
        return cache[key]
    s, r = split_ref(ref, sh)
    if not re.fullmatch(r"\$?[A-Z]{0,3}\$?\d*(:\$?[A-Z]{0,3}\$?\d*)?", r):
        if r.upper() in book.names:
            t = book.names[r.upper()].lstrip("=")
            out = value_of(t, book, sh, cache, warn)
            cache[key] = out
            return out
        raise hk.UserError(f"认不出 {ref}：是名称的话，表里没有定义这个名称")
    s = book.sheet(s)
    c0, r0, c1, r1 = bounds(r, book, s)
    arr = np.empty((r1 - r0 + 1, c1 - c0 + 1), object)
    nofill, tnum = 0, set()
    for i in range(r0, r1 + 1):
        for j in range(c0, c1 + 1):
            v = book.cell(s, i, j)
            if v is None and book.form(s, i, j):
                nofill += 1
            elif isinstance(v, str) and arr.size > 1 and re.fullmatch(r"\s*-?\d+(\.\d+)?\s*", v):
                tnum.add(j)
            arr[i - r0, j - c0] = to_xl(v)
    if tnum:
        from openpyxl.utils import get_column_letter as L
        warn.add(f"{s} 的 {'、'.join(L(j) for j in sorted(tnum))} 列有文本型数字：Excel 的 SUM、SUMIFS、AVERAGE 会跳过它们，本机这里把它们当数字算了，结果可能比 Excel 大；先把这列统一成数字（选中 → 分列 → 完成）")
    if nofill:
        warn.add(f"{s}!{r} 里有 {nofill} 个格子是公式但文件里没存结果（没在 Excel 里打开保存过），按空值算了：在 Excel 里打开、保存一次再试")
    cache[key] = arr
    return arr


def compile_formula(text):
    import formulas
    quiet()
    t = text.strip()
    if not t.startswith("="):
        t = "=" + t
    t = t.replace("，", ",").replace("（", "(").replace("）", ")").replace("“", '"').replace("”", '"').replace("；", ";")
    try:
        return t, formulas.Parser().ast(t)[1].compile()
    except Exception as e:
        raise hk.UserError(f"公式写法有问题：{type(e).__name__}：{str(e)[:120]}")


def plain(v):
    import numpy as np
    from formulas.tokens.operand import XlError
    if hasattr(v, "shape"):
        if v.size == 1:
            v = v.ravel()[0]
        else:
            flat = [plain(x) for x in np.asarray(v).ravel()[:6]]
            return f"〔{v.shape[0]}×{v.shape[1] if v.ndim > 1 else 1} 的结果：{'、'.join(map(str, flat))}{'…' if v.size > 6 else ''}〕"
    if isinstance(v, XlError):
        return str(v)
    if isinstance(v, np.generic):
        v = v.item()
    if isinstance(v, float) and v.is_integer() and abs(v) < 1e15:
        return int(v)
    if isinstance(v, float):
        return round(v, 10)
    if str(v) == "empty":
        return ""
    return v


def shift(ref, origin, target):
    from openpyxl.formula.translate import Translator
    if "!" in ref:
        s, r = ref.rsplit("!", 1)
        return s + "!" + Translator("=" + r, origin=origin).translate_formula(target)[1:]
    if not re.fullmatch(r"\$?[A-Z]{0,3}\$?\d*(:\$?[A-Z]{0,3}\$?\d*)?", ref):
        return ref
    return Translator("=" + ref, origin=origin).translate_formula(target)[1:]


def used_funcs(text):
    t = re.sub(r'"[^"]*"', '""', text.upper())
    return list(dict.fromkeys(re.findall(r"([A-Z][A-Z0-9\.]*)\s*\(", t)))


def version_notes(text):
    out = []
    for fn in used_funcs(text):
        if fn in NEW:
            where, alt = NEW[fn]
            out.append(f"{fn} 要 {where}；老版本没有会显示 #NAME?，可以换成 {alt}")
    return out


def top_args(text, fn):
    """找出公式里每个 fn( … ) 的顶层参数"""
    t = text
    out = []
    for m in re.finditer(rf"(?<![A-Z0-9_.]){fn}\s*\(", t.upper()):
        i, depth, q, start, args = m.end(), 1, False, m.end(), []
        while i < len(t) and depth:
            ch = t[i]
            if ch == '"':
                q = not q
            elif not q:
                if ch in "({":
                    depth += 1
                elif ch in ")}":
                    depth -= 1
                    if depth == 0:
                        args.append(t[start:i].strip())
                elif ch == "," and depth == 1:
                    args.append(t[start:i].strip())
                    start = i + 1
            i += 1
        out.append(args)
    return out


def lint(text):
    out = []
    for args in top_args(text, "VLOOKUP"):
        if len(args) == 3 or (len(args) == 4 and args[3].upper() in ("TRUE", "1")):
            out.append("VLOOKUP 第 4 个参数没写或写了 TRUE，是近似匹配：查姓名、工号这类要写 FALSE（或 0），否则会查到别人的")
        rng = args[1].replace(" ", "").rsplit("!", 1)[-1] if len(args) >= 2 else ""
        if re.fullmatch(r"[A-Z]+\d+:[A-Z]+\d+", rng.upper()):
            fix = re.sub(r"([A-Z]+)(\d+)", r"$\1$\2", rng.upper())
            out.append(f"VLOOKUP 的区域 {args[1]} 没加 $，往下拉会跟着移动：写成 {args[1][:len(args[1]) - len(rng)]}{fix}")
    for args in top_args(text, "MATCH"):
        if len(args) == 2:
            out.append("MATCH 没写第 3 个参数，默认是近似（要求升序）：精确查找写 0")
    if re.search(r"\b(INDIRECT|OFFSET)\s*\(", text.upper()):
        out.append("用了 INDIRECT / OFFSET：本机可能算不了，表大时会让 Excel 变慢；能用 INDEX 的尽量用 INDEX")
    return out


def cmd_look(a):
    book = Book(a.file)
    names = [book.sheet(a.sheet)] if a.sheet else book.order
    from openpyxl.utils import get_column_letter as L
    print(f"{book.path.name}：{len(book.order)} 张表（{'、'.join(book.order)}）")
    for s in names:
        nr, nc = book.size(s)
        rows = book.sheets[s]
        hr = header_row(rows)
        print(f"\n【{s}】{nr} 行 × {nc} 列；表头在第 {hr} 行，数据从第 {hr + 1} 行起")
        for c in range(1, min(nc, 60) + 1):
            head = book.cell(s, hr, c)
            col = [book.cell(s, r, c) for r in range(hr + 1, nr + 1)]
            filled = [v for v in col if v not in (None, "")]
            if not filled and head in (None, ""):
                continue
            kinds = {kind(v) for v in filled}
            k = "、".join(sorted(kinds)) or "空"
            fcount = sum(1 for r in range(hr + 1, nr + 1) if book.form(s, r, c))
            ex = "、".join(short(v) for v in filled[:3])
            notes = []
            ntext = sum(1 for v in filled if isinstance(v, str) and re.fullmatch(r"\s*-?\d+(\.\d+)?\s*", v) and len(v.strip()) < 15)
            if ntext and ntext < len(filled) or ntext and any(isinstance(v, (int, float)) for v in filled):
                notes.append(f"{ntext} 个数字存成了文本")
            elif ntext == len(filled) and filled:
                notes.append("数字都存成了文本（编号、身份证号这样是对的；要计算就得先转数字）")
            sp = sum(1 for v in filled if isinstance(v, str) and v != v.strip())
            if sp:
                notes.append(f"{sp} 个前后有空格")
            if fcount:
                notes.append(f"{fcount} 个公式")
            dup = len(filled) - len(set(map(str, filled)))
            if filled and dup == 0 and len(filled) > 5:
                notes.append("不重复")
            print(f"  {L(c)} 列 {short(head) if head not in (None, '') else '（无表头）'}：{k}，{len(filled)} 个；例：{ex}" + (f"；⚠ {'，'.join(notes)}" if notes and any('文本' in n or '空格' in n for n in notes) else (f"；{'，'.join(notes)}" if notes else "")))
        if nc > 60:
            print(f"  …还有 {nc - 60} 列没列出")
    if book.names:
        print("\n名称：" + "、".join(f"{k}={v}" for k, v in list(book.names.items())[:20]))
    return 0


def header_row(rows):
    for i, r in enumerate(rows[:10], 1):
        texts = [v for v in r if isinstance(v, str) and v.strip()]
        if len(texts) >= 2 and len(texts) >= sum(1 for v in r if v not in (None, "")) * 0.6:
            return i
    return 1


def kind(v):
    if isinstance(v, bool):
        return "是否"
    if isinstance(v, (dt.datetime, dt.date)):
        return "日期"
    if isinstance(v, dt.time):
        return "时间"
    if isinstance(v, (int, float)):
        return "数字"
    return "文本"


def short(v, n=14):
    if isinstance(v, dt.datetime):
        return v.strftime("%Y-%m-%d") if v.time() == dt.time() else v.strftime("%Y-%m-%d %H:%M")
    s = str(v)
    return s if len(s) <= n else s[:n] + "…"


def parse_cell(c):
    from openpyxl.utils.cell import coordinate_from_string, column_index_from_string
    try:
        col, row = coordinate_from_string(c.upper().replace("$", ""))
    except ValueError:
        raise hk.UserError(f"--cell 写成 F2 这样：公式放在哪一格（第一行数据那格）")
    return col, row, column_index_from_string(col)


def last_row(book, sh, start, cols):
    nr, _ = book.size(sh)
    end = start
    for r in range(start, nr + 1):
        if any(book.cell(sh, r, c) not in (None, "") for c in cols):
            end = r
    return end


def ref_texts(text, f):
    """compile 后的 inputs 去掉了 $，从公式原文找回带 $ 的写法；对不上返回 None"""
    from openpyxl.formula.tokenizer import Tokenizer
    raw = {}
    for t in Tokenizer(text).items:
        if t.type == "OPERAND" and t.subtype == "RANGE":
            raw.setdefault(t.value.replace("$", "").upper(), t.value)
    if any(k not in f.inputs for k in raw):
        return None
    out = []
    for ref in f.inputs:
        if ref in raw:
            out.append(raw[ref])
        elif re.fullmatch(r"[A-Z]{1,3}\d+|[A-Z]{1,3}:[A-Z]{1,3}|\d+:\d+|[A-Z]{1,3}\d+:[A-Z]{1,3}\d+", ref.rsplit("!", 1)[-1]) or "!" in ref:
            return None
        else:
            out.append(ref)
    return out


def run_rows(book, sh, text, f, cell, rows, warn, budget=60):
    from openpyxl.formula.translate import Translator
    col, row0, _ = parse_cell(cell)
    origin = f"{col}{row0}"
    refs = ref_texts(text, f)
    cache, out, t0 = {}, [], time.time()
    for r in rows:
        g, ins = f, refs
        if ins is None:
            g = compile_formula(Translator(text, origin=origin).translate_formula(f"{col}{r}"))[1]
            ins = list(g.inputs)
        else:
            ins = [shift(x, origin, f"{col}{r}") for x in ins]
        args = [value_of(x, book, sh, cache, warn) for x in ins]
        try:
            v = g(*args)
        except Exception as e:
            fn = [x for x in used_funcs(text) if x in str(e).upper()]
            raise hk.UserError(f"本机算不了这个公式（{'用了 ' + fn[0] + '，函数名写错了或本机不支持' if fn else type(e).__name__}）：核对函数名，或者在 Excel / WPS 里贴进去看结果")
        out.append((r, plain(v)))
        if time.time() - t0 > budget:
            warn.add(f"算了 {len(out)} 行用了 {budget} 秒，后面没算：表太大时只抽查一部分")
            break
    return out


def same_row_cols(f, origin_row):
    from openpyxl.utils.cell import column_index_from_string
    cols = []
    for ref in f.inputs:
        m = re.fullmatch(r"\$?([A-Z]{1,3})\$?(\d+)", ref)
        if m and int(m[2]) == origin_row and "!" not in ref:
            cols.append(column_index_from_string(m[1]))
    return list(dict.fromkeys(cols))


def pick_rows(first, last, n):
    if last - first + 1 <= n:
        return list(range(first, last + 1))
    step = (last - first) / (n - 1)
    return sorted({round(first + i * step) for i in range(n)})


def cmd_try(a):
    from openpyxl.utils import get_column_letter as L
    book = Book(a.file)
    sh = book.sheet(a.sheet)
    text, f = compile_formula(a.formula)
    col, row0, cidx = parse_cell(a.cell)
    near = same_row_cols(f, row0)
    hr = header_row(book.sheets[sh])
    end = a.to or last_row(book, sh, row0, [c for c in range(1, book.size(sh)[1] + 1) if c != cidx])
    rows = list(range(row0, end + 1)) if a.all else pick_rows(row0, end, a.n)
    warn = set()
    res = run_rows(book, sh, text, f, a.cell, rows, warn)
    is_date = any(x in DATE_FN for x in used_funcs(text)) or any(
        kind(book.cell(sh, row0, c)) == "日期" for c in near)
    exp = None
    if a.expect:
        from openpyxl.utils.cell import column_index_from_string
        exp = column_index_from_string(a.expect.upper())
    print(f"公式（放在 {sh}!{col}{row0}，往下拉到第 {end} 行）：{text}")
    print(f"{'全部' if a.all else '抽查'} {len(res)} 行：")
    heads = [short(book.cell(sh, hr, c) or L(c), 8) for c in near[:4]]
    print("  行  " + "  ".join(heads) + ("  →  结果" if heads else "结果") + (f"  （{a.expect.upper()} 列现有值）" if exp else ""))
    errs, diff = {}, 0
    for r, v in res:
        show = v
        if is_date and isinstance(v, (int, float)) and 20000 < v < 80000 and not isinstance(v, bool):
            from openpyxl.utils.datetime import from_excel
            show = f"{v}（日期 {from_excel(v):%Y-%m-%d}）"
        line = f"  {r:<4}" + "  ".join(short(book.cell(sh, r, c), 10) if book.cell(sh, r, c) not in (None, "") else "（空）" for c in near[:4])
        mark = ""
        if isinstance(v, str) and v.startswith("#"):
            errs.setdefault(v, []).append(r)
            mark = "  ✘"
        if exp:
            want = plain(to_xl(book.cell(sh, r, exp)))
            ok = same(v, want)
            if not ok:
                diff += 1
                mark += f"  ≠ {short(want) if want != '' else '（空）'}"
        print(f"{line}{'  →  ' if near else ''}{short(show, 40)}{mark}")
    total = len(res)
    if errs:
        print("\n报错：")
        for e, rs in errs.items():
            print(f"  {e} 有 {len(rs)} 行（第 {'、'.join(map(str, rs[:8]))}{'…' if len(rs) > 8 else ''} 行）：{ERRS.get(e, '')}")
    if exp:
        print(f"\n和 {a.expect.upper()} 列比：{total - diff}/{total} 行一样" + ("" if not diff else f"，{diff} 行不一样（看上面 ≠ 的行）"))
    for w in sorted(warn) + lint(text) + version_notes(text):
        print(f"⚠ {w}")
    print("结论：" + ("算出来没有报错" if not errs else f"有 {sum(len(v) for v in errs.values())} 行报错") +
          ("，和现有值一致" if exp and not diff else ("，和现有值有出入" if exp else "")) + "。本机按 Excel 的规则算，个别函数和 Excel 有细微差别，以 Excel 里的结果为准")
    return 0


def same(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)) and not isinstance(a, bool):
        return abs(a - b) <= 1e-6 * max(1, abs(b))
    return str(a).strip() == str(b).strip()


def cmd_write(a):
    import openpyxl
    from openpyxl.utils.cell import column_index_from_string
    from openpyxl.formula.translate import Translator
    book = Book(a.file)
    if book.path.suffix.lower() == ".csv":
        raise hk.UserError("CSV 存不了公式：先在 Excel 里另存为 .xlsx")
    sh = book.sheet(a.sheet)
    text, f = compile_formula(a.formula)
    col, row0, cidx = parse_cell(a.cell)
    near = same_row_cols(f, row0)
    end = a.to or last_row(book, sh, row0, [c for c in range(1, book.size(sh)[1] + 1) if c != cidx])
    keep = book.path.suffix.lower() == ".xlsm"
    wb = openpyxl.load_workbook(book.path, keep_vba=keep)
    ws = wb[sh]
    busy = [r for r in range(row0, end + 1) if ws.cell(r, cidx).value not in (None, "")]
    if busy and not a.force:
        raise hk.UserError(f"{col} 列第 {busy[0]} 行起有 {len(busy)} 个格子已经有内容，不覆盖：换一列，或者加 --force（只改另存的那份）")
    for r in range(row0, end + 1):
        ws.cell(r, cidx).value = Translator(text, origin=f"{col}{row0}").translate_formula(f"{col}{r}")
    if a.header and row0 > 1:
        ws.cell(row0 - 1, cidx).value = a.header
    wb.calculation.fullCalcOnLoad = True
    out = hk.new_path(book.path.with_name(f"{book.path.stem}_公式{book.path.suffix}"))
    wb.save(out)
    print(f"✔ {out}")
    print(f"  {sh}!{col}{row0}:{col}{end} 填了 {end - row0 + 1} 个公式；原文件没动。用 Excel / WPS 打开时会重新算")
    if book.drawings:
        print("  ⚠ 原表里有图表、图片或数据透视表，另存的这份可能丢掉它们：更稳的做法是把公式复制到原表里往下拉")
    for w in lint(text) + version_notes(text):
        print(f"  ⚠ {w}")
    return 0


def cmd_explain(a):
    text, f = compile_formula(a.formula)
    print(f"公式：{text}")
    fs = used_funcs(text)
    if fs:
        print("用到的函数：")
        for fn in fs:
            print(f"  {fn}：{FUNCS.get(fn, '（不在常用表里，查 Excel 帮助）')}")
    refs = list(f.inputs)
    if refs:
        print("引用：" + "、".join(refs))
        abs_ = [r for r in refs if "$" in text and r.replace("$", "")]
        del abs_
    if "$" in text:
        print("带 $ 的部分往下拉、往右拉时不动（$A$1 行列都锁，A$1 锁行，$A1 锁列）")
    for w in lint(text) + version_notes(text):
        print(f"⚠ {w}")
    if not f.inputs:
        try:
            print(f"结果：{plain(f())}")
        except Exception:
            pass
    return 0


def cmd_check(a):
    from openpyxl.formula.translate import Translator
    from openpyxl.utils import get_column_letter as L
    book = Book(a.file)
    names = [book.sheet(a.sheet)] if a.sheet else book.order
    nf = 0
    found = []
    for s in names:
        nr, nc = book.size(s)
        errs, cols = {}, {}
        astext = []
        for r in range(1, nr + 1):
            for c in range(1, nc + 1):
                fm = book.form(s, r, c)
                v = book.cell(s, r, c)
                if fm:
                    nf += 1
                    if isinstance(v, str) and v.startswith("#") and v.rstrip("!?").upper() in [e.rstrip("!?") for e in ERRS]:
                        errs.setdefault(v, []).append((f"{L(c)}{r}", fm))
                    try:
                        rel = Translator(fm, origin=f"{L(c)}{r}").translate_formula(f"{L(c)}1000000")
                    except Exception:
                        rel = fm
                    cols.setdefault(c, []).append((r, rel, fm))
                elif isinstance(v, str) and v.startswith("=") and len(v) > 1 and book.path.suffix.lower() != ".csv":
                    astext.append(f"{L(c)}{r}")
        for e, items in errs.items():
            found.append(f"【{s}】{e} {len(items)} 个（{'、'.join(x[0] for x in items[:6])}{'…' if len(items) > 6 else ''}）：{ERRS.get(e, '')}\n      例：{items[0][0]} {items[0][1]}")
        for c, items in cols.items():
            if len(items) < 5:
                continue
            cnt = {}
            for _, rel, _ in items:
                cnt[rel] = cnt.get(rel, 0) + 1
            main_rel, k = max(cnt.items(), key=lambda kv: kv[1])
            odd = [(r, fm) for r, rel, fm in items if rel != main_rel]
            if odd and k >= len(items) * 0.7:
                found.append(f"【{s}】{L(c)} 列 {len(items)} 个公式里 {len(odd)} 个和其他行写法不一样（第 {'、'.join(str(r) for r, _ in odd[:6])}{'…' if len(odd) > 6 else ''} 行），可能是手改过或拉漏了\n      例：{L(c)}{odd[0][0]} {odd[0][1]}")
        lints = {}
        for c, items in cols.items():
            for r, _, fm in items:
                for w in lint(fm) + version_notes(fm):
                    lints.setdefault(w, []).append(f"{L(c)}{r}")
        for w, cells in lints.items():
            found.append(f"【{s}】{w}（{'、'.join(cells[:6])}{'…' if len(cells) > 6 else ''}，共 {len(cells)} 个）")
        if astext:
            found.append(f"【{s}】{len(astext)} 个格子写的是公式但存成了文本，不会算（{'、'.join(astext[:6])}）：把单元格格式改成「常规」后重新回车")
        for c in range(1, nc + 1):
            vals = [book.cell(s, r, c) for r in range(2, nr + 1)]
            nums = sum(1 for v in vals if isinstance(v, (int, float)) and not isinstance(v, bool))
            tnum = sum(1 for v in vals if isinstance(v, str) and re.fullmatch(r"\s*-?\d+(\.\d+)?\s*", v) and len(v.strip()) < 15)
            if nums and tnum:
                found.append(f"【{s}】{L(c)} 列有 {nums} 个数字、{tnum} 个文本型数字混在一起：VLOOKUP、SUMIF 会对不上（选中这列 → 分列 → 完成，可以统一成数字）")
    print(f"{book.path.name}：查了 {len(names)} 张表、{nf} 个公式")
    if not nf and book.path.suffix.lower() != ".csv":
        print("  没有公式。")
    for t in found:
        print(f"  ⚠ {t}")
    if not found:
        print("  没发现问题。")
    if nf and all(book.cell(s, r, c) is None for s in names for r in range(1, book.size(s)[0] + 1) for c in range(1, book.size(s)[1] + 1) if book.form(s, r, c)):
        print("  注意：文件里没存公式结果（不是 Excel 保存的），报错查不出来：在 Excel 里打开保存一次再查")
    return 0


def cmd_funcs(a):
    groups = {
        "查找": ["VLOOKUP", "XLOOKUP", "INDEX", "MATCH", "LOOKUP"],
        "条件求和计数": ["SUMIFS", "COUNTIFS", "AVERAGEIFS", "MAXIFS", "SUMPRODUCT"],
        "判断": ["IF", "IFS", "IFERROR", "AND", "OR"],
        "文字": ["LEFT", "MID", "RIGHT", "TEXT", "SUBSTITUTE", "TRIM", "TEXTJOIN", "FIND"],
        "日期": ["DATEDIF", "EDATE", "EOMONTH", "NETWORKDAYS", "WEEKDAY", "TEXT", "TODAY"],
        "去重筛选排序（新版本）": ["UNIQUE", "FILTER", "SORT", "SORTBY"],
        "统计": ["RANK", "LARGE", "MEDIAN", "ROUND"],
    }
    kw = (a.keyword or "").upper()
    for g, fs in groups.items():
        hit = [fn for fn in fs if not kw or kw in fn or kw in g.upper() or a.keyword in FUNCS.get(fn, "")]
        if not hit:
            continue
        print(f"【{g}】")
        for fn in hit:
            v = f"（{NEW[fn][0]}）" if fn in NEW else ""
            print(f"  {fn}：{FUNCS.get(fn, '')}{v}")
    return 0


def doctor():
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    import openpyxl
    import formulas
    quiet()
    _, f = compile_formula("=SUMIFS({1,2,3},{1,2,3},\">1\")")
    print(f"Excel 组件：openpyxl {openpyxl.__version__}；公式计算：formulas {formulas.__version__}，试算 {plain(f())}")
    print("这个技能不联网、不用 Key，表格不上传。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="xf.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("look", help="看表：有哪些列、什么类型、有没有文本型数字和空格")
    c.add_argument("file")
    c.add_argument("--sheet")
    c = s.add_parser("try", help="把公式放进表里逐行算，看结果")
    c.add_argument("file")
    c.add_argument("--formula", required=True)
    c.add_argument("--cell", required=True, help="公式放在哪格（第一行数据），如 F2")
    c.add_argument("--sheet")
    c.add_argument("--n", type=int, default=12, help="抽查几行，默认 12")
    c.add_argument("--all", action="store_true", help="每一行都算")
    c.add_argument("--to", type=int, help="拉到第几行，不写按数据最后一行")
    c.add_argument("--expect", help="和哪一列的现有值比，如 G")
    c = s.add_parser("write", help="另存一份填好公式的表")
    c.add_argument("file")
    c.add_argument("--formula", required=True)
    c.add_argument("--cell", required=True)
    c.add_argument("--sheet")
    c.add_argument("--to", type=int)
    c.add_argument("--header", help="同时在上面一格写表头")
    c.add_argument("--force", action="store_true", help="这一列有内容也写（只改另存的那份）")
    c = s.add_parser("explain", help="解释公式：用了哪些函数、$ 是什么意思、有没有常见错误")
    c.add_argument("formula")
    c = s.add_parser("check", help="核对表里已有的公式")
    c.add_argument("file")
    c.add_argument("--sheet")
    c = s.add_parser("funcs", help="常用函数速查")
    c.add_argument("keyword", nargs="?")
    H = {"look": cmd_look, "try": cmd_try, "write": cmd_write, "explain": cmd_explain, "check": cmd_check, "funcs": cmd_funcs}
    return hk.run(p, H, argv)


if __name__ == "__main__":
    sys.exit(main())
