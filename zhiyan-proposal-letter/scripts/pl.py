"""倡议书·通知：核对标题、称呼、落款、日期和星期、放假天数和调休、停水停电通知的时间和范围、倡议事项、强制和处罚的说法；按字数排提纲；列出一段日子的星期和节假日；排成 Word。
本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import datetime as dt
import re
import sys
from pathlib import Path

import hk_route as hk
import pl_rules as R

SAMPLES = {
    "倡议书": ("倡议书示例.md", """「光盘行动」倡议书

全体同学：

上个月，学生会在一食堂做了一周统计：午饭时间每天倒掉的剩饭剩菜有 60 多公斤，差不多是 150 个人一顿的饭量。倒掉的多半是打多了吃不完的米饭，还有不合口味、只动了几筷子的菜。

粮食来得不容易，浪费也不只是倒掉一碗饭这么简单。为此，学生会向全体同学发出倡议：

一、按量打饭。米饭先打小份，不够再添，添饭不另收钱。
二、点菜前先看看今天的菜，拿不准的先要半份。
三、吃不完的打包带走，一食堂门口有免费打包盒。
四、每周三是「光盘日」，吃完拍一张空盘的照片发到班级群，给自己也给同学提个醒。

一粥一饭，当思来处不易。让我们从今天的午饭做起，吃多少打多少，把「光盘」变成习惯。

校学生会
2026 年 12 月 1 日
"""),
    "停水通知": ("停水通知示例.md", """关于 12 月 5 日停水的通知

各位业主、住户：

因小区二次供水水箱年度清洗消毒，12 月 5 日（星期六）8:00 至 18:00 将暂停供水，影响范围为 3 号楼、5 号楼、6 号楼全部住户。

请大家：
一、12 月 4 日晚上提前储好当天要用的水；
二、停水期间关好家里的水龙头，防止来水时跑水；
三、来水后先放几分钟水，等水变清再用。

如果清洗提前完成，我们会在业主群里通知提前来水。给大家带来不便，请多包涵。

联系电话：物业服务中心 0571-8888 6666（24 小时）

阳光花园物业服务中心
2026 年 12 月 1 日
"""),
    "放假通知": ("放假通知示例.md", """关于 2027 年元旦放假的通知

公司全体同事：

根据国务院办公厅关于 2027 年部分节假日安排的通知，结合公司实际，现将元旦放假安排通知如下：

一、2027 年 1 月 1 日（星期五）至 1 月 3 日（星期日）放假，共 3 天。1 月 4 日（星期一）正常上班。
二、放假前请关好办公室的电脑、空调和门窗，财务室、机房下班前由值班人员检查一遍。
三、假期值班安排见附件，值班同事手机保持畅通。

祝大家元旦快乐！

行政人事部
2026 年 12 月 1 日
"""),
}


def show(issues):
    for lv, msg, tip in issues:
        print(f"  {lv} {msg}" + (f"：{tip}" if tip else ""))


def load(f):
    f = hk.need_file(f, ".txt", ".md", ".docx")
    return f, R.Doc(hk.read_text(f), f.name)


def cmd_check(a):
    nbad = nall = 0
    for f in a.files:
        f, e = load(f)
        issues = R.check(e)
        sub = f"·{e.sub}" if e.sub else ""
        print(f"【{f.name}】{e.kind}{sub}，正文 {R.chars(e.body)} 字" + (f"，落款 {'、'.join(e.sign)} {e.date}" if e.sign or e.date else ""))
        if not issues:
            print("  没发现问题。")
        show(issues)
        nbad += sum(1 for x in issues if x[0] == "✘")
        nall += len(issues)
        print("")
    print(f"{nbad} 个要改，{nall - nbad} 个提醒。节假日按国务院办公厅公布的安排查，以当年通知为准。")
    return 1 if nbad else 0


def cmd_outline(a):
    kind = "倡议书" if "倡议" in a.kind else "通知"
    print(f"{kind}提纲（正文约 {a.words} 字）\n")
    for name, w, tip in R.outline(kind, a.words):
        print(f"  {name}" + (f"（约 {w} 字）" if w else "") + f"\n    {tip}")
    return 0


def _day(s):
    m = re.fullmatch(r"\s*(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?\s*", s or "")
    if not m:
        raise hk.UserError(f"日期写成 2027-01-01：{s}")
    try:
        return dt.date(int(m[1]), int(m[2]), int(m[3]))
    except ValueError:
        raise hk.UserError(f"没有这一天：{s}")


def cmd_dates(a):
    s = _day(a.start)
    e = _day(a.end) if a.end else s
    if e < s:
        raise hk.UserError("结束日期比开始日期早")
    if (e - s).days > 62:
        raise hk.UserError("一次最多列两个月")
    work = off = 0
    for i in range((e - s).days + 1):
        d = s + dt.timedelta(i)
        h = R.holiday(d)
        note = (h[0] + ("调休上班" if h[1] else "放假")) if h else ("周末" if d.weekday() >= 5 else "")
        is_off = (h and not h[1]) or (not h and d.weekday() >= 5)
        off += bool(is_off)
        work += not is_off
        print(f"  {d.month} 月 {d.day:>2} 日 星期{R.WEEK[d.weekday()]}  {note}")
    print(f"\n共 {(e - s).days + 1} 天，其中休息 {off} 天、上班 {work} 天。")
    if not R.has_year_table(s.year):
        print(f"{s.year} 年的放假安排还没有，上面只按周末算。")
    else:
        print("节假日按国务院办公厅公布的安排，以当年通知为准。")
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
    out = hk.new_path(Path(a.out).expanduser().with_suffix(".docx") if a.out else f.with_suffix(".docx"))
    size = a.size
    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.top_margin, s.bottom_margin = Cm(3.7), Cm(3.5)
    s.left_margin, s.right_margin = Cm(2.8), Cm(2.6)

    def para(align=None, indent=0, before=0):
        q = doc.add_paragraph()
        pf = q.paragraph_format
        pf.line_spacing = Pt(28)
        pf.space_after = Pt(0)
        pf.space_before = Pt(before)
        if indent:
            pf.first_line_indent = Pt(size * indent)
        if align is not None:
            pf.alignment = align
        return q

    _run(para(WD_ALIGN_PARAGRAPH.CENTER), e.title or e.kind, 22, "方正小标宋简体" if a.gov else "黑体", not a.gov)
    para()
    if e.call:
        _run(para(), e.call, size, "仿宋")
    for x in e.paras:
        sub = re.match(r"^([一二三四五六七八九十]+、)(.*)$", x)
        if sub and a.gov:
            q = para(WD_ALIGN_PARAGRAPH.JUSTIFY, 2)
            _run(q, sub[1], size, "黑体")
            _run(q, sub[2], size, "仿宋")
        else:
            _run(para(WD_ALIGN_PARAGRAPH.JUSTIFY, 2), x, size, "仿宋")
    first = True
    for x in e.tail:
        q = para(WD_ALIGN_PARAGRAPH.RIGHT, before=size * 2 if first else 0)
        q.paragraph_format.right_indent = Pt(size * 2)
        _run(q, x, size, "仿宋")
        first = False
    doc.save(out)
    print(f"Word：{out}（标题{'小标宋' if a.gov else '黑体'}二号居中，正文仿宋{'三号' if size == 16 else f' {size} 磅'}、首行缩进两字、行距 28 磅，落款靠右）")
    bad = [x for x in R.check(e) if x[0] == "✘"]
    if bad:
        print("")
        show(bad)
        print(f"{len(bad)} 个要改，Word 已经按现在的内容出了")
    print("要盖章的，打印后把章盖在落款单位和日期上（骑年盖月）。")
    return 0


def cmd_sample(a):
    k = {"倡议": "倡议书", "停水": "停水通知", "停电": "停水通知", "放假": "放假通知", "通知": "停水通知"}.get(a.kind, a.kind)
    if k not in SAMPLES:
        raise hk.UserError(f"示例有：{'、'.join(SAMPLES)}")
    name, txt = SAMPLES[k]
    out = hk.new_path(Path(a.out).expanduser() / name if a.out else Path(name))
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(txt, encoding="utf-8")
    print(f"示例：{out}")
    print("格式：第一行标题，第二行称呼（以冒号结尾），中间正文，最后两行落款单位和日期。示例里的单位、电话都是编的。")
    return 0


def doctor():
    import docx
    try:
        import importlib.metadata as md
        lv = md.version("lunar_python")
    except Exception:  # noqa: BLE001
        lv = "没装"
    y = dt.date.today().year
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}，lunar_python {lv}")
    print(f"放假安排：{y} 年{'有' if R.has_year_table(y) else '没有'}，{y + 1} 年{'有' if R.has_year_table(y + 1) else '还没有'}")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="pl.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="示例：倡议书、停水通知、放假通知")
    c.add_argument("kind", nargs="?", default="倡议书")
    c.add_argument("--out", help="放到哪个文件夹")
    c = s.add_parser("check", help="核对一篇或几篇")
    c.add_argument("files", nargs="+")
    c = s.add_parser("outline", help="按字数排提纲")
    c.add_argument("--kind", default="倡议书", help="倡议书 或 通知")
    c.add_argument("--words", type=int, default=600)
    c = s.add_parser("dates", help="列出一段日子的星期、节假日和调休")
    c.add_argument("start", help="2027-01-01")
    c.add_argument("end", nargs="?", help="2027-01-07")
    c = s.add_parser("word", help="排成 Word")
    c.add_argument("file")
    c.add_argument("--size", type=float, default=16, help="正文字号（磅），默认 16 即三号")
    c.add_argument("--gov", action="store_true", help="机关单位格式：标题小标宋、「一、」用黑体")
    c.add_argument("--out")
    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "outline": cmd_outline, "dates": cmd_dates, "word": cmd_word}, argv)


if __name__ == "__main__":
    sys.exit(main())
