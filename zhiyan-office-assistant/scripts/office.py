"""办公助手：Word、Excel、PDF 的合并、拆分、转换。全部在本机，原文件不动、不覆盖。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
from pathlib import Path

import hk_route as hk


def out_path(a, default):
    return hk.new_path(Path(a.out).expanduser() if a.out else default)


def pages(spec, n):
    got = []
    for part in re.split(r"[,，]", spec):
        m = re.fullmatch(r"\s*(\d+)?\s*(-)?\s*(\d+)?\s*", part)
        if not m or not (m[1] or m[3]):
            raise hk.UserError(f"页码看不懂：{part}（写成 1-3,5,8- 这样）")
        lo = int(m[1]) if m[1] else 1
        hi = int(m[3]) if m[3] else (n if m[2] else lo)
        if not 1 <= lo <= hi <= n:
            raise hk.UserError(f"页码 {part} 超出范围，这份 PDF 共 {n} 页")
        got += range(lo, hi + 1)
    return got


def reader(f):
    import logging

    from pypdf import PdfReader
    from pypdf.errors import PyPdfError
    logging.getLogger("pypdf").setLevel(logging.CRITICAL)
    try:
        r = PdfReader(str(f))
        if r.is_encrypted and not r.decrypt(""):
            raise hk.UserError(f"{f.name} 有打开密码，请先用本人的密码解开另存一份")
        len(r.pages)
        return r
    except PyPdfError as e:
        raise hk.UserError(f"{f.name} 打不开，文件可能坏了（{type(e).__name__}）")


def cmd_info(a):
    f = hk.need_file(a.file, ".docx", ".xlsx", ".pdf", ".csv", ".md", ".txt")
    x = f.suffix.lower()
    if x == ".pdf":
        r = reader(f)
        txt = sum(len((p.extract_text() or "").strip()) for p in r.pages[:20])
        print(f"{f.name}：{len(r.pages)} 页，" + ("能取到文字" if txt > 50 else "取不到文字，多半是扫描件，要识别文字用 hopkit-ocr-word"))
    elif x == ".xlsx":
        from openpyxl import load_workbook
        wb = load_workbook(f)
        for ws in wb.worksheets:
            print(f"{ws.title}：{ws.max_row} 行 × {ws.max_column} 列；合并单元格 {len(ws.merged_cells.ranges)} 处")
    elif x == ".csv":
        rs = read_csv(f)
        print(f"{f.name}：{len(rs)} 行 × {max(map(len, rs), default=0)} 列")
    else:
        t = hk.read_text(f)
        print(f"{f.name}：约 {len(re.findall(r'[一-鿿]', t))} 个汉字，{len(t.splitlines())} 段")


def cmd_pdf_merge(a):
    from pypdf import PdfWriter
    if len(a.files) < 2:
        raise hk.UserError("合并至少要两个 PDF")
    w, fs = PdfWriter(), [hk.need_file(x, ".pdf") for x in a.files]
    n = []
    for f in fs:
        r = reader(f)
        n.append(len(r.pages))
        for p in r.pages:
            w.add_page(p)
    out = out_path(a, fs[0].with_name(fs[0].stem + "-合并.pdf"))
    with open(out, "wb") as h:
        w.write(h)
    k = len(reader(out).pages)
    if k != sum(n):
        raise hk.UserError(f"核对没过：应有 {sum(n)} 页，写出来 {k} 页")
    print(f"按顺序合并 {len(fs)} 个文件，" + " + ".join(map(str, n)) + f" = {k} 页\n已写：{out}")


def cmd_pdf_split(a):
    from pypdf import PdfWriter
    f = hk.need_file(a.file, ".pdf")
    r = reader(f)
    if a.pages:
        sel = [(a.pages.replace(",", "_").replace("，", "_"), pages(a.pages, len(r.pages)))]
    else:
        k = a.every
        if k < 1:
            raise hk.UserError("--every 至少是 1")
        sel = [(f"{i + 1}-{min(i + k, len(r.pages))}", range(i + 1, min(i + k, len(r.pages)) + 1)) for i in range(0, len(r.pages), k)]
    for name, ps in sel:
        w = PdfWriter()
        for i in ps:
            w.add_page(r.pages[i - 1])
        out = hk.new_path(f.with_name(f"{f.stem}-第{name}页.pdf"))
        with open(out, "wb") as h:
            w.write(h)
        print(f"已写：{out}（{len(list(ps))} 页）")


def cmd_pdf_text(a):
    f = hk.need_file(a.file, ".pdf")
    ts = [(p.extract_text() or "").strip() for p in reader(f).pages]
    if sum(map(len, ts)) < 20:
        raise hk.UserError("这份 PDF 取不到文字，多半是扫描件，识别文字用 hopkit-ocr-word")
    out = out_path(a, f.with_suffix(".txt"))
    out.write_text("\n\n".join(f"—— 第 {i} 页 ——\n{t}" for i, t in enumerate(ts, 1)) + "\n", encoding="utf-8")
    empty = [i for i, t in enumerate(ts, 1) if not t]
    print(f"已写：{out}" + (f"\n没有文字的页：{empty}" if empty else ""))


def numbered(d):
    """用到的段落样式（连同它的上级样式）里带自动编号"""
    from docx.oxml.ns import qn
    by = {s.element.get(qn("w:styleId")): s.element for s in d.styles}
    for el in {x.get(qn("w:val")) for x in d.element.body.iter(qn("w:pStyle"))}:
        seen = set()
        while el in by and el not in seen:
            seen.add(el)
            if by[el].find(f"{qn('w:pPr')}/{qn('w:numPr')}") is not None:
                return True
            up = by[el].find(qn("w:basedOn"))
            el = up.get(qn("w:val")) if up is not None else None
    return False


def cmd_docx_merge(a):
    import copy
    from docx import Document
    from docx.enum.text import WD_BREAK
    if len(a.files) < 2:
        raise hk.UserError("合并至少要两个 Word")
    fs = [hk.need_file(x, ".docx") for x in a.files]
    base = Document(str(fs[0]))
    rich, lost = [], set()
    ids = {s.name: s.style_id for s in base.styles}
    for f in fs[1:]:
        d = Document(str(f))
        if any(k in d.element.body.xml for k in ("<w:drawing", "<w:pict", "r:embed", "w:footnoteReference", "w:endnoteReference", "w:commentReference", "<w:object", "w:hyperlink", "<w:numPr")) or numbered(d):
            rich.append(f.name)
        base.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
        end = base.element.body.sectPr
        names = {s.style_id: s.name for s in d.styles}
        for el in d.element.body.iterchildren():
            if not el.tag.endswith("}sectPr"):
                new = copy.deepcopy(el)
                # 两个文件的样式编号可能不一样，按样式名对应过去
                for st in [x for x in new.iter() if x.tag.endswith(("}pStyle", "}rStyle", "}tblStyle"))]:
                    key = st.tag.split("}")[0] + "}val"
                    name = names.get(st.get(key), "")
                    if name in ids:
                        st.set(key, ids[name])
                    else:
                        lost.add(name or st.get(key))
                        st.getparent().remove(st)
                end.addprevious(new)
    if rich:
        raise hk.UserError("这些文件里有图片、脚注、超链接或自动编号，直接拼会丢内容，没有合并：" + "、".join(rich) + "。请在 Word 里用「插入 → 对象 → 文件中的文字」")
    out = out_path(a, fs[0].with_name(fs[0].stem + "-合并.docx"))
    base.save(str(out))
    print(f"按顺序合并 {len(fs)} 个文件，每个从新的一页开始；版式以第一个文件为准\n已写：{out}")
    if lost:
        print("⚠ 第一个文件里没有这些样式，用到的段落变成了正文样式：" + "、".join(sorted(lost)))


def cmd_docx_md(a):
    f = hk.need_file(a.file, ".docx")
    out = out_path(a, f.with_suffix(".md"))
    out.write_text(hk.read_text(f) + "\n", encoding="utf-8")
    print(f"已写：{out}（只有文字、标题层级和表格，图片不带）")


def cmd_md_docx(a):
    from zy_docx import md_to_docx
    f = hk.need_file(a.file, ".md", ".txt")
    out = out_path(a, f.with_suffix(".docx"))
    md_to_docx(hk.read_text(f), out, kind=a.kind)
    print(f"已写：{out}")


def cell(c):
    """纯数字转数字；0 开头的编号、身份证、银行卡这类长编号留成文字"""
    if re.fullmatch(r"-?(0|[1-9]\d{0,9})", c):
        return int(c)
    return float(c) if re.fullmatch(r"-?(0|[1-9]\d{0,13})\.\d{1,10}", c) else c


def read_csv(f):
    return list(csv.reader(io.StringIO(hk.read_text(f))))


def uncached(f):
    """没有算好的值的公式格：{表名: [格, …]}。没在 Excel 或 WPS 里存过的文件会这样，读出来是空的"""
    from openpyxl import load_workbook
    wf, wv = load_workbook(f), load_workbook(f, data_only=True)
    got = {}
    for ws in wf.worksheets:
        cs = [c.coordinate for r in ws.iter_rows() for c in r if c.data_type == "f" and wv[ws.title][c.coordinate].value is None]
        if cs:
            got[ws.title] = cs
    return got


def formula_warn(f):
    return [f"{f.name}/{n} 有 {len(cs)} 个公式格没有算好的值，写出来是空的：{'、'.join(cs[:5])}{' 等' if len(cs) > 5 else ''}。用 Excel 或 WPS 打开存一次再做"
            for n, cs in uncached(f).items()]


def cmd_xlsx_merge(a):
    from openpyxl import Workbook, load_workbook
    fs = [hk.need_file(x, ".xlsx", ".csv") for x in a.files]
    if len(fs) < 2:
        raise hk.UserError("合并至少要两个表")
    head, rows, warn = [], [], []
    for f in fs:
        if f.suffix.lower() == ".csv":
            tabs = [(f.name, [[cell(c) for c in r] for r in read_csv(f)])]
        else:
            warn += formula_warn(f)
            tabs = [(f"{f.name}/{ws.title}", [list(r) for r in ws.iter_rows(values_only=True)]) for ws in load_workbook(f, data_only=True).worksheets]
        for name, t in tabs:
            t = [r for r in t if any(c not in (None, "") for c in r)]
            if not t:
                continue
            # 有的行比表头长：多出来的列也留下，列名写「未命名N」
            w = max(max((i for i, c in enumerate(r, 1) if c not in (None, "")), default=0) for r in t)
            extra = w - len(t[0])
            t = [(r + [None] * w)[:max(w, 1)] for r in t]
            if extra > 0:
                warn.append(f"{name} 有的行比表头多 {extra} 列，多出来的放进了「未命名」列，请看看是不是逗号分错了")
            h = [str(c).strip() if c not in (None, "") else f"未命名{i}" for i, c in enumerate(t[0], 1)]
            if len(set(h)) < len(h):
                raise hk.UserError(f"{name} 的表头有重名的列，先改成不一样的名字")
            new = [c for c in h if c not in head]
            if head and (new or set(head) - set(h)):
                warn.append(f"{name} 的列和前面不一样" + (f"，多了 {new}" if new else "") + (f"，少了 {sorted(set(head) - set(h))}" if set(head) - set(h) else ""))
            head += new
            rows += [(name, dict(zip(h, r))) for r in t[1:]]
    wb = Workbook()
    ws = wb.active
    ws.append(["来源", *head])
    for name, r in rows:
        ws.append([name, *[r.get(c) for c in head]])
    out = out_path(a, fs[0].with_name(fs[0].stem + "-合并.xlsx"))
    wb.save(out)
    print(f"合并 {len(fs)} 个文件，{len(rows)} 行、{len(head)} 列，第一列写了来源\n已写：{out}")
    for w in warn:
        print("⚠", w)


def cmd_xlsx_csv(a):
    from openpyxl import load_workbook
    f = hk.need_file(a.file, ".xlsx")
    for ws in load_workbook(f, data_only=True).worksheets:
        out = hk.new_path(f.with_name(f"{f.stem}-{ws.title}.csv"))
        with open(out, "w", encoding="utf-8-sig", newline="") as h:
            csv.writer(h).writerows(["" if c is None else c for c in r] for r in ws.iter_rows(values_only=True))
        print(f"已写：{out}")
    for x in formula_warn(f):
        print("⚠", x)


def cmd_csv_xlsx(a):
    from openpyxl import Workbook
    f = hk.need_file(a.file, ".csv")
    wb = Workbook()
    for r in read_csv(f):
        wb.active.append([cell(c) for c in r])
    out = out_path(a, f.with_suffix(".xlsx"))
    wb.save(out)
    print(f"已写：{out}")


def main(argv=None):
    p = argparse.ArgumentParser(prog="office.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    H = {}

    def add(name, fn, help, many=False):
        c = s.add_parser(name, help=help)
        c.add_argument("files" if many else "file", nargs="+" if many else None)
        c.add_argument("--out")
        H[name] = fn
        return c
    add("info", cmd_info, "看文件概况")
    add("pdf-merge", cmd_pdf_merge, "合并 PDF", True)
    c = add("pdf-split", cmd_pdf_split, "拆 PDF"); c.add_argument("--pages"); c.add_argument("--every", type=int, default=1)
    add("pdf-text", cmd_pdf_text, "取出 PDF 文字")
    add("docx-merge", cmd_docx_merge, "合并 Word", True)
    add("docx-md", cmd_docx_md, "Word 转 Markdown")
    c = add("md-docx", cmd_md_docx, "Markdown 转 Word"); c.add_argument("--kind", choices=["resume", "letter", "essay"], default="essay")
    add("xlsx-merge", cmd_xlsx_merge, "合并表格（xlsx / csv）", True)
    add("xlsx-csv", cmd_xlsx_csv, "xlsx 转 csv")
    add("csv-xlsx", cmd_csv_xlsx, "csv 转 xlsx")
    return hk.run(p, H, argv)


if __name__ == "__main__":
    sys.exit(main())
