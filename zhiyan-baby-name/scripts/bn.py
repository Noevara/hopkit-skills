"""宝宝起名：按《诗经》《楚辞》、论语、唐诗宋词出候选名（每个名字带出处原句），核对读音（声调起伏、拗口、多音字）、
不好的谐音、首字母、生僻字（户口和银行系统打不打得出）、重名多、长辈名字避讳、字辈位置；出候选名单 Word、Excel。本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk
import name_rules as R
from name_corpus import CORPUS


def names_from(a):
    out = list(a.names or [])
    if a.file:
        f = hk.need_file(a.file, ".txt", ".md", ".docx", ".csv")
        for x in re.split(r"[\s,，、;；]+", hk.read_text(f)):
            x = x.strip("#|*-· ")
            if 2 <= len(x) <= 5 and re.fullmatch(r"[一-鿿]+", x):
                out.append(x)
    if not out:
        raise hk.UserError("写几个名字，比如 check 张明远 张思齐，或者 --file 名字.txt（一行一个）")
    return list(dict.fromkeys(out))


def row_of(full, a):
    info, issues = R.check(full, a.surname, a.gender, a.avoid or "", a.gen, a.gen_pos)
    src = R.source_of(info.get("名", "")) if info else None
    return full, info, issues, src


def show_row(i, full, info, issues, src):
    print(f"{i:>2}. {full}  {info.get('拼音', '')}（声调 {info.get('声调', '')}）")
    if src:
        print(f"    出处：{R.label(src[0])}「{src[1]}」")
    for lv, msg in issues:
        print(f"    {lv} {msg}")


def cmd_check(a):
    rows = [row_of(n, a) for n in names_from(a)]
    for i, r in enumerate(rows, 1):
        show_row(i, *r)
    bad = sum(1 for r in rows if any(x[0] == "✘" for x in r[2]))
    print(f"\n{len(rows)} 个名字，{bad} 个有要改的问题。")
    print("读音按普通话；方言里的谐音（比如家乡话）这里查不到，念给家里老人听一听。")
    save(rows, a, "名字核对")
    return 1 if bad else 0


def cmd_pick(a):
    if not a.surname:
        raise hk.UserError("写上姓：--surname 张")
    want = [x for x in re.split(r"[,，、\s]+", a.source or "") if x]
    res, total = R.pick(a.surname, a.gender, want, a.like or "", a.avoid or "", a.gen, a.gen_pos, a.single, a.n, a.seed)
    if not res:
        raise hk.UserError("没有合适的名字：放宽出处（去掉 --source）或少避开几个字")
    print(f"从 {total} 个组合里挑了 {len(res)} 个（出处、读音都过了一遍；--seed 换个数能换一批）：\n")
    rows = []
    for i, (sc, g, info, issues, src, sent) in enumerate(res, 1):
        rows.append((a.surname + g, info, issues, (src, sent)))
        show_row(i, *rows[-1])
    print("\n名字只是候选，字义和出处念给家人听听再定；八字、五行、笔画数理属于民俗，这里不算。")
    save(rows, a, f"{a.surname}姓候选名")
    return 0


def save(rows, a, stem):
    if a.xlsx is not None:
        out = hk.new_path(Path(a.xlsx).expanduser() if a.xlsx else Path(stem + ".xlsx"))
        to_xlsx(rows, out)
        print(f"Excel：{out}（最后一列留给家里人打分）")
    if a.word is not None:
        out = hk.new_path(Path(a.word).expanduser() if a.word else Path(stem + ".docx"))
        to_word(rows, out, stem)
        print(f"Word：{out}（一个名字一块：拼音、出处原句、读音提醒，打印出来全家一起挑）")


def to_xlsx(rows, path):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "候选名"
    ws.append(["序号", "名字", "拼音", "声调", "出处", "原句", "要改", "提醒", "家里人打分"])
    for i, (full, info, issues, src) in enumerate(rows, 1):
        ws.append([i, full, info.get("拼音", ""), info.get("声调", ""), R.label(src[0]) if src else "", src[1] if src else "",
                   "；".join(m for lv, m in issues if lv == "✘"), "；".join(m for lv, m in issues if lv != "✘"), None])
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="FCE4D6")
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(vertical="center", wrap_text=True)
    for col, w in zip("ABCDEFGHI", (6, 10, 18, 8, 26, 34, 30, 40, 12)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "C2"
    wb.save(path)


def _run(p, text, size, name="宋体", bold=False, color=None):
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor
    r = p.add_run(text)
    r.font.name = name
    r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), name)
    r.font.size = Pt(size)
    r.bold = bold
    if color:
        r.font.color.rgb = RGBColor.from_string(color)
    return r


def to_word(rows, path, title):
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Cm, Pt
    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.left_margin = s.right_margin = Cm(2.2)
    s.top_margin = s.bottom_margin = Cm(2)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _run(p, title, 20, "黑体", True)
    for i, (full, info, issues, src) in enumerate(rows, 1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.keep_with_next = True
        _run(p, f"{i}. ", 12, "黑体", False, "7F7F7F")
        _run(p, full, 22, "楷体", True)
        _run(p, f"　{info.get('拼音', '')}", 12, "Times New Roman", False, "595959")
        if src:
            q = doc.add_paragraph()
            q.paragraph_format.keep_with_next = bool(issues)
            q.paragraph_format.left_indent = Cm(0.8)
            _run(q, f"{R.label(src[0])}：", 11, "黑体", False, "8C4A2F")
            sent = src[1]
            g = info.get("名", "")
            k = 0
            for c in sent:
                hit = k < len(g) and c == g[k]
                if hit:
                    k += 1
                _run(q, c, 12, "楷体", hit, "C00000" if hit else None)
        for lv, msg in issues:
            q = doc.add_paragraph()
            q.paragraph_format.left_indent = Cm(0.8)
            q.paragraph_format.space_after = Pt(0)
            _run(q, f"{lv}　{msg}", 10, "宋体", False, "C00000" if lv == "✘" else "7F7F7F")
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(16)
    _run(p, "读音按普通话，方言谐音念给家里人听一听；上户口前在当地系统里试一下这几个字能不能打出来。", 9, "宋体", False, "7F7F7F")
    doc.save(path)


def cmd_sources(a):
    seen = {}
    for src, text in CORPUS:
        seen.setdefault(src.split("·")[0], 0)
        seen[src.split("·")[0]] += 1
    print("出处（--source 写下面的名字，或 唐诗、宋词）：")
    print("、".join(f"{k}（{v}）" for k, v in seen.items()))
    print(f"\n共 {len(CORPUS)} 段，都是常见名句；想从别的诗文里取字，把原句告诉 AI 助手，再用 check 核对读音。")
    return 0


def doctor():
    import docx
    import openpyxl
    import pypinyin
    print(f"Python {sys.version.split()[0]}，pypinyin {pypinyin.__version__}，python-docx {getattr(docx, '__version__', '?')}，openpyxl {openpyxl.__version__}")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="bn.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    for name, hp in (("check", "核对名字"), ("pick", "按出处出候选名")):
        c = s.add_parser(name, help=hp)
        if name == "check":
            c.add_argument("names", nargs="*")
            c.add_argument("--file")
        c.add_argument("--surname", help="姓（复姓或者想明确时写）")
        c.add_argument("--gender", choices=("男", "女"))
        c.add_argument("--avoid", help="要避开的字，比如长辈名字里的字")
        c.add_argument("--gen", help="字辈")
        c.add_argument("--gen-pos", type=int, choices=(1, 2), help="字辈放第几个字")
        if name == "pick":
            c.add_argument("--source", help="出处：诗经、楚辞、论语、周易、老子、唐诗、宋词，逗号分开")
            c.add_argument("--like", help="喜欢的字，优先")
            c.add_argument("--single", action="store_true", help="单字名")
            c.add_argument("--n", type=int, default=20)
            c.add_argument("--seed", type=int)
        c.add_argument("--xlsx", nargs="?", const="")
        c.add_argument("--word", nargs="?", const="")
    s.add_parser("sources", help="能选的出处")
    return hk.run(p, {"check": cmd_check, "pick": cmd_pick, "sources": cmd_sources}, argv)


if __name__ == "__main__":
    sys.exit(main())
