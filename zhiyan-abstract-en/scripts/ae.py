"""英文摘要：数词数、分出背景目的方法结果结论，核对字数上限、结构、时态、缩写、中文标点、中式英语、关键词，和中文摘要对数字；按字数排提纲；常用句型；排成 Word。
本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk
import ae_rules as R

EN = """Title: Effects of a Peer-Led Sleep Hygiene Program on Sleep Quality among Undergraduate Students

Abstract
Poor sleep quality is common among university students and is associated with lower academic performance. However, little is known about whether peer-led programs can improve sleep in this population. This study aimed to evaluate the effects of a six-week peer-led sleep hygiene program on sleep quality among undergraduate students. A randomized controlled trial was conducted at a university in eastern China between March and May 2025. A total of 186 students with a Pittsburgh Sleep Quality Index (PSQI) score above 5 were randomly assigned to the intervention group (n = 93) or the control group (n = 93). The intervention group attended six weekly sessions led by trained senior students, while the control group received a printed leaflet. Sleep quality was measured with the PSQI at baseline and after six weeks. After the program, the mean PSQI score decreased from 8.4 to 6.1 in the intervention group and from 8.3 to 7.9 in the control group (p < 0.001). The proportion of students with good sleep quality was 41.9% in the intervention group and 16.1% in the control group. These findings suggest that peer-led sleep hygiene education is a feasible and effective way to improve sleep quality among undergraduate students.

Keywords: sleep quality; sleep hygiene; peer education; undergraduate students; randomized controlled trial
"""

CN = """摘要：大学生睡眠质量差的情况普遍，并与学业表现下降有关，但同伴主导的干预能否改善睡眠还缺少证据。本研究评价为期 6 周的同伴主导睡眠卫生项目对本科生睡眠质量的影响。2025 年 3 月至 5 月在华东某高校开展随机对照试验，纳入匹兹堡睡眠质量指数（PSQI）大于 5 分的学生 186 名，随机分为干预组（93 名）和对照组（93 名）。干预组参加由经过培训的高年级学生主持的 6 次每周课程，对照组发放纸质宣传单。基线和 6 周后用 PSQI 评价睡眠质量。干预后，干预组 PSQI 平均分从 8.4 降到 6.1，对照组从 8.3 降到 7.9（p < 0.001）；睡眠质量良好的比例干预组为 41.9%，对照组为 16.1%。同伴主导的睡眠卫生教育可行、有效，可用于改善本科生睡眠质量。
关键词：睡眠质量；睡眠卫生；同伴教育；本科生；随机对照试验
"""


def show(issues):
    for lv, msg, tip in issues:
        print(f"  {lv} {msg}" + (f"：{tip}" if tip else ""))


def load(f):
    f = hk.need_file(f, ".txt", ".md", ".docx")
    return f, R.Abstract(hk.read_text(f), f.name)


def load_cn(f):
    if not f:
        return None
    f = hk.need_file(f, ".txt", ".md", ".docx")
    body, kws = R.cn_parts(hk.read_text(f))
    if not body:
        raise hk.UserError(f"{f.name} 里没读到中文摘要")
    return body, kws


def table(a):
    n = R.nwords(a.body)
    print(f"  {'部分':<6}{'词数':>6}{'占比':>8}")
    for k in R.MOVES:
        w = R.nwords(a.parts[k])
        print(f"  {k:<6}{w:>6}{(w / n * 100 if n else 0):>7.0f}%")
    print(f"  {'合计':<6}{n:>6}    句子 {len(R.sentences(a.body))} 句，平均每句 {n / max(len(R.sentences(a.body)), 1):.0f} 词")
    if not a.structured:
        print("  （一段式摘要按句子里的提示词估的，只作参考）")


def cmd_check(a):
    cn = load_cn(a.cn)
    nbad = nall = 0
    for f in a.files:
        f, ab = load(f)
        issues = R.check(ab, limit=a.limit, min_words=a.min, cn=cn, want_struct=a.structured)
        kind = "结构化摘要" if ab.structured else "一段式摘要"
        print(f"【{f.name}】{kind}，正文 {R.nwords(ab.body)} 词" + (f"（上限 {a.limit}）" if a.limit else "") +
              (f"，关键词 {len(ab.keywords)} 个" if ab.keywords else ""))
        table(ab)
        print("")
        if not issues:
            print("  没发现问题。")
        show(issues)
        nbad += sum(1 for x in issues if x[0] == "✘")
        nall += len(issues)
        print("")
    print(f"{nbad} 个要改，{nall - nbad} 个提醒。机器查不出意思译得对不对、专业术语用得准不准，交稿前请导师或者母语者看一遍。")
    return 1 if nbad else 0


def cmd_count(a):
    f, ab = load(a.file)
    print(f"【{f.name}】正文 {R.nwords(ab.body)} 词，{len(ab.body)} 个字符（含空格）" + (f"，标题 {R.nwords(ab.title)} 词" if ab.title else ""))
    table(ab)
    print("")
    for i, s in enumerate(R.sentences(ab.body), 1):
        n = R.nwords(s)
        print(f"  {i:>2}. {n:>3} 词{'  ← 太长' if n > 40 else ''}  {s[:60]}{'…' if len(s) > 60 else ''}")
    return 0


def cmd_outline(a):
    print(f"英文摘要提纲（约 {a.words} 词，{'结构化' if a.structured else '一段式'}）\n")
    for k, lab, w, tip in R.outline(a.words, a.structured):
        print(f"  {k}" + (f"（{lab}:）" if lab else "") + f" 约 {w} 词\n    {tip}")
    print("\n常用句型用 phrases 命令看；字数上限、要不要分小标题以期刊或学校要求为准。")
    return 0


def cmd_phrases(a):
    ks = [k for k in R.MOVES if not a.part or a.part in k or a.part.lower() in R.LABEL[k].lower()]
    if not ks:
        raise hk.UserError(f"部分写：{'、'.join(R.MOVES)}")
    for k in ks:
        print(f"{k}（{R.LABEL[k]}）：{R.TIPS[k]}")
        for p in R.PHRASES[k]:
            print(f"  {p}")
        print("")
    print("时态：背景、结论多用现在时；目的、方法、结果写已经做完的研究用过去时。")
    return 0


def cmd_word(a):
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    f, ab = load(a.file)
    cn = load_cn(a.cn)
    out = hk.new_path(Path(a.out).expanduser().with_suffix(".docx") if a.out else f.with_name(f.stem + "-摘要.docx"))
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.font.size = Pt(12)
    st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")

    def para(text="", bold=False, center=False, size=12, label="", font=None):
        p = doc.add_paragraph()
        p.paragraph_format.line_spacing = 1.5
        p.paragraph_format.space_after = Pt(6)
        if center:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        else:
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        if label:
            r = p.add_run(label)
            r.bold = True
            r.font.size = Pt(size)
            if font:
                r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        r = p.add_run(text)
        r.bold = bold
        r.font.size = Pt(size)
        if font:
            r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        return p

    if cn:
        para("摘  要", bold=True, center=True, size=16, font="黑体")
        for x in cn[0].splitlines():
            if x.strip():
                q = para(x.strip(), font="宋体")
                q.paragraph_format.first_line_indent = Pt(24)
        if cn[1]:
            para("；".join(cn[1]), label="关键词：", font="宋体")
        doc.add_page_break()
    if ab.title:
        para(ab.title, bold=True, center=True, size=14)
    para("Abstract", bold=True, center=True, size=16)
    if ab.structured:
        for k in R.MOVES:
            if ab.parts[k]:
                para(ab.parts[k], label=f"{R.LABEL[k]}: ")
    else:
        for x in ab.body.splitlines():
            if x.strip():
                para(x.strip())
    if ab.keywords:
        para("; ".join(ab.keywords), label="Keywords: ")
    doc.save(out)
    print(f"Word：{out}（{'中文摘要一页、' if cn else ''}英文摘要 Times New Roman 小四、1.5 倍行距，{'小标题加粗，' if ab.structured else ''}Keywords 加粗）")
    print("学校、期刊对字体字号有规定的，照规定改。")
    bad = [x for x in R.check(ab, cn=cn) if x[0] == "✘"]
    if bad:
        print("")
        show(bad)
        print(f"{len(bad)} 个要改，Word 已经按现在的内容出了")
    return 0


def cmd_sample(a):
    d = Path(a.out).expanduser() if a.out else Path(".")
    for name, txt in (("英文摘要示例.txt", EN), ("中文摘要示例.txt", CN)):
        out = hk.new_path(d / name)
        out.write_text(txt, encoding="utf-8")
        print(f"示例：{out}")
    print("英文摘要格式：可选「Title: 标题」，正文，最后一行「Keywords: a; b; c」；结构化摘要每段用 Objective: 这样的小标题开头。示例里的研究和数字是编的。")
    return 0


def doctor():
    import docx
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="ae.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="英文摘要和中文摘要示例")
    c.add_argument("--out", help="放到哪个文件夹")
    c = s.add_parser("check", help="核对一篇或几篇英文摘要")
    c.add_argument("files", nargs="+")
    c.add_argument("--limit", type=int, default=0, help="词数上限，比如 250")
    c.add_argument("--min", type=int, default=0, help="词数下限")
    c.add_argument("--cn", help="中文摘要文件，对照数字和关键词")
    c.add_argument("--structured", action="store_true", help="要求结构化摘要（分小标题）")
    c = s.add_parser("count", help="数词数：每部分、每句")
    c.add_argument("file")
    c = s.add_parser("outline", help="按词数排提纲")
    c.add_argument("--words", type=int, default=250)
    c.add_argument("--structured", action="store_true")
    c = s.add_parser("phrases", help="各部分常用句型")
    c.add_argument("part", nargs="?", default="")
    c = s.add_parser("word", help="排成 Word")
    c.add_argument("file")
    c.add_argument("--cn", help="中文摘要文件，放在英文摘要前面")
    c.add_argument("--out")
    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "count": cmd_count, "outline": cmd_outline,
                      "phrases": cmd_phrases, "word": cmd_word}, argv)


if __name__ == "__main__":
    sys.exit(main())
