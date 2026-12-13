"""读后感·观后感·心得体会：核对字数够不够、标题和书名号、复述情节占了多少、有没有联系实际、套话、引文、几篇雷同；
按字数要求排提纲；排成 Word。本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

import hk_route as hk
import rv_rules as R

SAMPLES = {
    "读后感": ("读后感示例.md", """在平凡里站直
——读《平凡的世界》有感

计算机学院 2024级 李明

寒假回家，在父亲的书架上翻到一套旧版的《平凡的世界》，书页已经发黄。父亲说这是他年轻时在工地上读完的。我原本只想随便翻翻，结果三个星期读完了三卷。

小说写的是二十世纪七八十年代陕北双水村孙家兄弟的故事。哥哥孙少安留在村里，办砖厂、几起几落；弟弟孙少平读完高中，到城里揽工，后来下了煤矿。书里没有惊天动地的大事，都是吃饭、干活、娶亲、还账这样的日子。

最让我放不下的是孙少平。他在县城读高中时，每顿只能吃最便宜的黑面馍，却会在别人都走了以后才去打饭，不让人看见。后来他在煤矿干最苦的活，下了班还在昏暗的灯下看书。我一开始不理解：日子都这么难了，看书有什么用？读到后面才明白，书对他不是为了换一份更好的工作，而是让他在最苦的地方，心里还有一块地方是亮的。

这让我想起自己。上学期我挂了一门数据结构，有一段时间很消沉，觉得自己不是学计算机的料，天天在宿舍打游戏。那时候我总觉得是环境不好、老师讲得快、题目太难。读了少平的故事，我才发觉，我缺的不是条件，而是在不顺的时候还肯往前走一步的那股劲。少平在矿井下都没有放弃读书，我在明亮的图书馆里却放弃了自己。

开学以后，我给自己定了个很小的目标：每天晚上在图书馆做两道数据结构的题，做不出来就去答疑。坚持了两个月，补考过了，更重要的是，我又觉得自己能学会东西了。

路遥写的是平凡的人，可这些人并不甘于平庸。我想，所谓「平凡的世界」，不是说日子注定普通，而是说每个人都在自己的那一小块地方，把腰挺直。我会把这本书放在宿舍的书桌上，想偷懒的时候就翻开看看。
"""),
    "心得体会": ("心得体会示例.md", """新员工入职培训心得体会

市场部 王芳

11月18日到22日，我参加了公司组织的为期五天的新员工入职培训，学习了公司的发展历程、产品体系、客户服务规范和安全制度，还到生产车间跟岗了一天。几天下来，最大的收获是明白了「把每一件小事做对」的分量。

第一，对公司和岗位有了完整的认识。以前我只知道市场部要做推广，培训时听了产品部的介绍，才知道一款产品从调研到上市要经过十几个环节，市场部的一句宣传语，背后是研发、生产、质检好几个部门几个月的工作。以后写文案，我会先去找产品同事问清楚，不凭想象写。

第二，在车间跟岗时体会到了规范的意义。带我的张师傅每次开机前都要对照检查表一项一项看，哪怕这台机器他已经用了八年。他说，出事往往就出在「我觉得没问题」的时候。这句话让我想到自己在实习时，因为没有核对客户名称，发错了一份报价单，被客户投诉。

对照这次培训的要求，我还有不少差距：对产品的技术参数不熟，回答客户问题时常常要现查；做事有时求快，检查不够细。

今后我打算做好三件事：一是用一个月时间把主要产品的参数和卖点整理成自己的笔记；二是对外发出的每一份材料，都对照清单检查一遍再发；三是每周找一位其他部门的同事聊一聊，了解他们的工作，让市场部的工作和大家配合得更顺。
"""),
}


def show(issues):
    for lv, msg, tip in issues:
        print(f"  {lv} {msg}" + (f"：{tip}" if tip else ""))


def load(f):
    f = hk.need_file(f, ".txt", ".md", ".docx")
    return f, R.Essay(hk.read_text(f), f.name)


def cmd_check(a):
    papers = [load(f) for f in a.files]
    nbad = nall = 0
    for f, e in papers:
        issues, roles = R.check(e, a.words, a.max, a.book, a.author)
        n = R.chars(e.body)
        print(f"【{f.name}】{e.kind}，正文 {n} 字，{len(e.paras)} 段" + (f"，标题「{e.title}」" if e.title else "") + (f"{e.sub}" if e.sub else ""))
        if n:
            share = {}
            for r, p in roles:
                share[r] = share.get(r, 0) + R.chars(p)
            print("  各部分：" + "，".join(f"{k} {v / n:.0%}" for k, v in sorted(share.items(), key=lambda x: -x[1])))
            if a.detail:
                for i, (r, p) in enumerate(roles, 1):
                    print(f"    第 {i} 段 {r}（{R.chars(p)} 字）：{p[:24]}…")
        if not issues:
            print("  没发现问题。")
        show(issues)
        nbad += sum(1 for x in issues if x[0] == "✘")
        nall += len(issues)
        print("")
    if len(papers) > 1:
        rows = []
        for i in range(len(papers)):
            for j in range(i + 1, len(papers)):
                s = R.similar(papers[i][1].body, papers[j][1].body)
                if s >= 0.3:
                    rows.append(("✘" if s >= 0.6 else "提醒", f"「{papers[i][0].name}」和「{papers[j][0].name}」有 {s:.0%} 的句子一样",
                                 "每篇写自己的感想和经历"))
        if rows:
            print("【几篇一起看】")
            show(rows)
            nbad += sum(1 for x in rows if x[0] == "✘")
            nall += len(rows)
            print("")
    print(f"{nbad} 个要改，{nall - nbad} 个提醒。各部分是按每段的写法估的，用 --detail 看每段算成了什么。")
    return 1 if nbad else 0


def cmd_outline(a):
    kind = R.KINDS.get(a.kind, a.kind)
    if kind not in ("读后感", "观后感", "心得体会"):
        raise hk.UserError("--kind 写 读后感、观后感、心得体会")
    if a.words < 200:
        raise hk.UserError("字数至少 200")
    parts = R.outline(kind, a.book or "", a.words, a.author or "")
    b = a.book and (a.book if a.book.startswith("《") or kind == "心得体会" else f"《{a.book}》")
    print(f"{kind}提纲（共约 {a.words} 字）" + (f"：{b}" if b else "") + "\n")
    for name, w, tip in parts:
        print(f"  {name}（约 {w} 字）\n    {tip}")
    if kind == "心得体会":
        print("\n标题可以写「××培训心得体会」或者用一句话做标题，加副标题。")
        print("原文、讲话内容少引多说自己的理解；举的例子要是自己岗位上的真事，今后怎么做写具体的事，别喊口号。")
    else:
        t = f"《{b.strip('《》')}》观后感" if kind == "观后感" and b else (f"读{b}有感" if b else ("《片名》观后感" if kind == "观后感" else "读《书名》有感"))
        print(f"\n标题：「{t}」，或者自己起一句话做标题，下一行写副标题「——{t}」。")
        print("复述情节加起来别超过三分之一；联系实际要写真事，没有就问自己读之前和读之后想法哪里变了。")
    return 0


def _run(p, text, size, name, bold=False):
    from docx.oxml.ns import qn
    from docx.shared import Pt
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), name)
    r.font.size = Pt(size)
    r.bold = bold
    return r


def cmd_word(a):
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Cm, Pt
    f, e = load(a.file)
    out = hk.new_path(Path(a.out).expanduser().with_suffix(".docx") if a.out else Path(f.stem + ".docx"))
    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.top_margin = s.bottom_margin = Cm(2.54)
    s.left_margin = s.right_margin = Cm(3.18)
    size = a.size

    def para(align=None, indent=False):
        q = doc.add_paragraph()
        pf = q.paragraph_format
        pf.line_spacing = 1.5
        pf.space_after = Pt(0)
        if indent:
            pf.first_line_indent = Pt(size * 2)
        if align is not None:
            pf.alignment = align
        return q

    paras = list(e.paras)
    _run(para(WD_ALIGN_PARAGRAPH.CENTER), e.title or e.kind, 16, "黑体", True)
    if e.sub:
        _run(para(WD_ALIGN_PARAGRAPH.CENTER), e.sub, size, "楷体")
    if e.byline:
        _run(para(WD_ALIGN_PARAGRAPH.CENTER), e.byline, size, "楷体")
    para()
    for x in paras:
        _run(para(WD_ALIGN_PARAGRAPH.JUSTIFY, True), x, size, "宋体")
    doc.save(out)
    print(f"Word：{out}（标题黑体三号居中，正文宋体{'小四' if size == 12 else f' {size} 磅'}、首行缩进两字、1.5 倍行距）")
    bad = [x for x in R.check(e)[0] if x[0] == "✘"]
    if bad:
        print("")
        show(bad)
        print(f"{len(bad)} 个要改，Word 已经按现在的内容出了")
    return 0


def cmd_sample(a):
    k = R.KINDS.get(a.kind, a.kind)
    if k not in SAMPLES:
        raise hk.UserError(f"示例有：{'、'.join(SAMPLES)}")
    name, txt = SAMPLES[k]
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path(name))
    out.write_text(txt, encoding="utf-8")
    print(f"示例：{out}")
    print("示例里的人和经历是编的，只看结构和写法；感想和经历要写你自己的。")
    return 0


def doctor():
    import docx
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="rv.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="示例：读后感、心得体会")
    c.add_argument("kind", nargs="?", default="读后感")
    c.add_argument("--out")
    c = s.add_parser("check", help="核对一篇或几篇")
    c.add_argument("files", nargs="+")
    c.add_argument("--words", type=int, help="要求至少多少字")
    c.add_argument("--max", type=int, help="最多多少字")
    c.add_argument("--book", help="书名或片名")
    c.add_argument("--author", help="作者")
    c.add_argument("--detail", action="store_true", help="列出每段算成了复述、感想还是联系实际")
    c = s.add_parser("outline", help="按字数排提纲")
    c.add_argument("--kind", default="读后感")
    c.add_argument("--book")
    c.add_argument("--author")
    c.add_argument("--words", type=int, default=1000)
    c = s.add_parser("word", help="排成 Word")
    c.add_argument("file")
    c.add_argument("--size", type=float, default=12, help="正文字号（磅），默认 12 即小四")
    c.add_argument("--out")
    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "outline": cmd_outline, "word": cmd_word}, argv)


if __name__ == "__main__":
    sys.exit(main())
