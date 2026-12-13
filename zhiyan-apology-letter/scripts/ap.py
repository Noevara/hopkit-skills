"""检讨书·道歉信·保证书：核对写没写清楚错在哪、原因、怎么改，推卸的话、套话、凑字数、几篇雷同；按字数排提纲；排成 Word。
本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

import hk_route as hk
import ap_rules as R

SAMPLES = {
    "检讨书": ("检讨书示例.md", """检讨书

尊敬的刘老师：

11月26日（周三）下午第二节数学课上，我在课桌下面玩手机，被您当场看到。按照班规，上课时间手机要放在讲台的收纳袋里，我违反了班规，也影响了同桌听课。

这件事的原因在我自己。那天我把手机偷偷留在身上，是想下课时看一眼游戏里的活动，心存侥幸，觉得只看一下不会被发现。上课时忍不住拿出来，一玩就是十几分钟，那节课讲的二次函数图像我几乎没听进去，晚上做作业时有三道题都不会。

这让我认识到，自己管不住手机，就不能把它带在身边。我向您和同桌说声对不起。

我会这样改正：
一、从明天起，每天早上进教室第一件事就是把手机放进讲台的收纳袋，放学再取，请班长帮我看着；
二、这周五之前，把那节课的笔记向同桌借来抄一遍，三道不会的题在周五答疑时问您；
三、周末在家写作业时，把手机交给妈妈保管。

请老师和同学们监督我。

此致
敬礼！

初二（3）班 张浩
2026年11月27日
"""),
    "道歉信": ("道歉信示例.md", """致歉信

尊敬的王女士：

您好！我是小店的店主陈静。您11月22日在我们店里订的生日蛋糕，约好25日下午5点送到，结果我们的配送员晚了一个半小时才到，蛋糕侧面的奶油还被压坏了。那天是您女儿的十岁生日，大家等了这么久，对不起，是我们没有做好。

问题出在我们店里：那天订单多，我没有提前安排第二位配送员，也没有在出发前检查蛋糕的包装是否牢固。延误之后，我们也没有第一时间打电话告诉您，让您一直在等。

我们已经把这单的全部费用 268 元退回到您的付款账户，您 26 日应该已经收到。另外，下个月您再订蛋糕，我们免费为您做一个同样大小的，并由我亲自送到。我们也改了做法：订单超过二十单的日子，一定安排两位配送员；每个蛋糕出门前，我和配送员一起检查包装并拍照。

再一次向您和孩子说声抱歉。

陈静
2026年11月27日
"""),
}


def show(issues):
    for lv, msg, tip in issues:
        print(f"  {lv} {msg}" + (f"：{tip}" if tip else ""))


def load(f):
    f = hk.need_file(f, ".txt", ".md", ".docx")
    return f, R.Letter(hk.read_text(f), f.name)


def cmd_check(a):
    papers = [load(f) for f in a.files]
    nbad = nall = 0
    for f, e in papers:
        issues = R.check(e, a.words, a.max)
        print(f"【{f.name}】{e.kind}，正文 {R.chars(e.body)} 字，{len(e.paras)} 段")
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
                                 "每个人写自己做了什么、自己的原因"))
        if rows:
            print("【几篇一起看】")
            show(rows)
            nbad += sum(1 for x in rows if x[0] == "✘")
            nall += len(rows)
            print("")
    print(f"{nbad} 个要改，{nall - nbad} 个提醒。")
    return 1 if nbad else 0


def cmd_outline(a):
    kind = R.KINDS.get(a.kind, a.kind)
    if kind not in ("检讨书", "道歉信", "保证书"):
        raise hk.UserError("--kind 写 检讨书、道歉信、保证书")
    if a.words < 100:
        raise hk.UserError("字数至少 100")
    print(f"{kind}提纲（共约 {a.words} 字）\n")
    for name, w, tip in R.outline(kind, a.words):
        print(f"  {name}（约 {w} 字）\n    {tip}")
    print("\n字数不够就多写经过的细节、真实的原因、具体的做法，别重复「我错了」、别堆「深刻认识到」这类套话。")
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
    size = a.size
    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.top_margin = s.bottom_margin = Cm(2.54)
    s.left_margin = s.right_margin = Cm(3.0)

    def para(align=None, indent=0, before=0):
        q = doc.add_paragraph()
        pf = q.paragraph_format
        pf.line_spacing = 1.5
        pf.space_after = Pt(0)
        pf.space_before = Pt(before)
        if indent:
            pf.first_line_indent = Pt(size * indent)
        if align is not None:
            pf.alignment = align
        return q

    _run(para(WD_ALIGN_PARAGRAPH.CENTER), e.title or e.kind, 22, "黑体", True)
    para()
    if e.call:
        _run(para(), e.call, size, "仿宋")
    for x in e.paras:
        _run(para(WD_ALIGN_PARAGRAPH.JUSTIFY, 2), x, size, "仿宋")
    if e.zhi or e.li:
        _run(para(indent=2, before=size), "此致", size, "仿宋")
        _run(para(), "敬礼！", size, "仿宋")
    first = True
    for x in e.tail:
        if R.role(x) in ("zhi", "li", "zhili"):
            continue
        _run(para(WD_ALIGN_PARAGRAPH.RIGHT, before=size if first else 0), x, size, "仿宋")
        first = False
    doc.save(out)
    print(f"Word：{out}（标题黑体二号居中，正文仿宋{'四号' if size == 14 else f' {size} 磅'}、首行缩进两字、1.5 倍行距，落款靠右）")
    bad = [x for x in R.check(e) if x[0] == "✘"]
    if bad:
        print("")
        show(bad)
        print(f"{len(bad)} 个要改，Word 已经按现在的内容出了")
    if e.kind == "检讨书":
        print("很多老师要求手写检讨书，先问清楚；手写就照着抄，字写工整。")
    return 0


def cmd_sample(a):
    k = R.KINDS.get(a.kind, a.kind)
    if k not in SAMPLES:
        raise hk.UserError(f"示例有：{'、'.join(SAMPLES)}")
    name, txt = SAMPLES[k]
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path(name))
    out.write_text(txt, encoding="utf-8")
    print(f"示例：{out}")
    print("示例里的人和事都是编的，只看结构和写法，要写你自己的事。")
    return 0


def doctor():
    import docx
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="ap.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="示例：检讨书、道歉信")
    c.add_argument("kind", nargs="?", default="检讨书")
    c.add_argument("--out")
    c = s.add_parser("check", help="核对一篇或几篇")
    c.add_argument("files", nargs="+")
    c.add_argument("--words", type=int, help="要求至少多少字")
    c.add_argument("--max", type=int, help="最多多少字")
    c = s.add_parser("outline", help="按字数排提纲")
    c.add_argument("--kind", default="检讨书")
    c.add_argument("--words", type=int, default=800)
    c = s.add_parser("word", help="排成 Word")
    c.add_argument("file")
    c.add_argument("--size", type=float, default=14, help="正文字号（磅），默认 14 即四号")
    c.add_argument("--out")
    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "outline": cmd_outline, "word": cmd_word}, argv)


if __name__ == "__main__":
    sys.exit(main())
