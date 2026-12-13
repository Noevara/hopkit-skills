"""权利要求书：核对编号、引用关系、多项从属、主题名称、一项一句话、「所述」的引用基础、不清楚的用语、项数和附加费；画引用关系树；排成 Word。
本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk
import cl_rules as R

SAMPLE = """权利要求书

1. 一种拖地机器人的拖布自清洁装置，包括基座、设置在所述基座上的清洗槽和刮条，其特征在于，所述清洗槽的底部设有排水口，所述刮条沿所述清洗槽的宽度方向设置，所述拖布在所述清洗槽内转动时与所述刮条接触，将所述拖布上的污水挤出并经所述排水口排出。

2. 根据权利要求1所述的拖地机器人的拖布自清洁装置，其特征在于，所述刮条的高度为3mm～8mm。

3. 根据权利要求1所述的拖地机器人的拖布自清洁装置，其特征在于，所述刮条由硅胶制成，所述刮条的数量为两条，两条所述刮条平行设置。

4. 根据权利要求1至3中任一项所述的拖地机器人的拖布自清洁装置，其特征在于，所述排水口处设有滤网，所述滤网可拆卸地安装在所述清洗槽上。

5. 根据权利要求4所述的拖地机器人的拖布自清洁装置，其特征在于，所述基座上还设有清水箱和喷水口，所述喷水口朝向所述清洗槽，所述清水箱通过水泵与所述喷水口连通。

6. 一种拖布自清洁方法，采用权利要求1至5中任一项所述的拖地机器人的拖布自清洁装置，其特征在于，包括以下步骤：
S1、拖地机器人回到所述基座，所述拖布位于所述清洗槽内；
S2、所述喷水口向所述清洗槽喷水，同时所述拖布转动，所述刮条挤出所述拖布上的污水；
S3、停止喷水，所述拖布继续转动30秒～60秒，将所述拖布甩干。
"""


def show(issues):
    for lv, msg, tip in issues:
        print(f"  {lv} {msg}" + (f"：{tip}" if tip else ""))


def load(f):
    f = hk.need_file(f, ".txt", ".md", ".docx")
    return f, R.parse(hk.read_text(f))


def print_tree(cs):
    for lv, c in R.tree(cs):
        tag = "独立" if not c.dep else ("多项从属，引用 " + ("或".join(map(str, c.refs))) if c.multi else f"从属，引用 {c.refs[0]}")
        print(f"  {'    ' * lv}{c.no}. {c.subject or c.text[:16]}（{tag}）")


def cmd_check(a):
    nbad = nall = 0
    for f in a.files:
        f, cs = load(f)
        issues = R.check(cs, utility=a.type == "实用新型")
        ind = sum(1 for c in cs if not c.dep)
        print(f"【{f.name}】共 {len(cs)} 项：独立 {ind} 项、从属 {len(cs) - ind} 项" +
              (f"、多项从属 {sum(1 for c in cs if c.multi)} 项" if any(c.multi for c in cs) else ""))
        print_tree(cs)
        print("")
        if not issues:
            print("  没发现问题。")
        show(issues)
        nbad += sum(1 for x in issues if x[0] == "✘")
        nall += len(issues)
        print("")
    print(f"{nbad} 个要改，{nall - nbad} 个提醒。机器只查格式和写法，保护范围合不合适、有没有新颖性和创造性要专利代理师判断。")
    return 1 if nbad else 0


def cmd_tree(a):
    f, cs = load(a.file)
    print(f"【{f.name}】引用关系（多项从属挂在引用的第一项下面）\n")
    print_tree(cs)
    return 0


def cmd_fee(a):
    n = a.count
    if a.file:
        _, cs = load(a.file)
        n = len(cs)
    if not n:
        raise hk.UserError("写项数（fee 12）或者给权利要求书文件（fee --file 文件）")
    extra = max(0, n - 10)
    print(f"权利要求 {n} 项：" + (f"超出 10 项的 {extra} 项，附加费约 {extra * R.FEE} 元（每项 {R.FEE} 元）" if extra else "不超过 10 项，没有权利要求附加费"))
    print("说明书超过 30 页另有说明书附加费；减缴后按比例收。费用以国家知识产权局现行收费标准为准。")
    return 0


def cmd_word(a):
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Pt, Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    f, cs = load(a.file)
    out = hk.new_path(Path(a.out).expanduser().with_suffix(".docx") if a.out else f.with_name(f.stem + "-权利要求书.docx"))
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.top_margin = sec.bottom_margin = Cm(2.5)
    sec.left_margin, sec.right_margin = Cm(2.5), Cm(1.5)
    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.font.size = Pt(12)
    st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")
    h = doc.add_paragraph()
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = h.add_run("权  利  要  求  书")
    r.font.size = Pt(16)
    r.bold = True
    for c in cs:
        for i, line in enumerate(c.text.splitlines()):
            p = doc.add_paragraph()
            pf = p.paragraph_format
            pf.line_spacing = 1.5
            pf.space_after = Pt(0)
            pf.first_line_indent = Pt(24)
            pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.add_run((f"{c.no}. " if i == 0 and c.no else "") + line.strip())
    doc.save(out)
    print(f"Word：{out}（宋体小四、1.5 倍行距，共 {len(cs)} 项）")
    print("提交时按国家知识产权局的权利要求书表格排版：每页写页码，用专利业务办理系统或者 CPC 客户端导入。")
    bad = [x for x in R.check(cs) if x[0] == "✘"]
    if bad:
        print("")
        show(bad)
        print(f"{len(bad)} 个要改，Word 已经按现在的内容出了")
    return 0


def cmd_sample(a):
    out = hk.new_path(Path(a.out).expanduser() / "权利要求书示例.txt" if a.out else Path("权利要求书示例.txt"))
    out.write_text(SAMPLE, encoding="utf-8")
    print(f"示例：{out}")
    print("格式：每一项以「1.」「2.」开头，一项一句话、最后一个句号；方法的步骤可以换行。示例是编的，不是真实专利。")
    return 0


def doctor():
    import docx
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="cl.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="权利要求书示例")
    c.add_argument("--out", help="放到哪个文件夹")
    c = s.add_parser("check", help="核对一份或几份权利要求书")
    c.add_argument("files", nargs="+")
    c.add_argument("--type", default="发明", help="发明 或 实用新型")
    c = s.add_parser("tree", help="画引用关系")
    c.add_argument("file")
    c = s.add_parser("fee", help="算权利要求附加费")
    c.add_argument("count", nargs="?", type=int, default=0)
    c.add_argument("--file")
    c = s.add_parser("word", help="排成 Word")
    c.add_argument("file")
    c.add_argument("--out")
    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "tree": cmd_tree, "fee": cmd_fee, "word": cmd_word}, argv)


if __name__ == "__main__":
    sys.exit(main())
