"""辞职信·离职申请·感谢信：核对提前期和最后工作日、交接、落款日期、抱怨的话；算最后工作日；出交接清单 Excel、标准格式 Word。
本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import datetime as dt
import re
import sys
from pathlib import Path

import hk_route as hk
import rs_rules as R

SAMPLES = {
    "辞职信": ("辞职信示例.md", """辞职信

尊敬的张经理：

您好！我是市场部的李明，2023年7月入职，在市场推广岗位工作了三年多。经过慎重考虑，因个人职业发展的原因，我决定辞去目前的工作，特此书面提出辞职申请。

按照劳动合同的约定，我将提前三十天通知，最后工作日拟定为2027年1月8日。在此之前，我会站好最后一班岗，把手上的工作整理清楚：春季推广方案的文档和预算表、在谈的三家合作客户的联系人和进度、部门公众号的账号权限，都会列成交接清单，交接给王芳，并和她一起跟进一两周，确保工作不受影响。

这三年里，您手把手带我做了第一个完整的推广项目，部门的同事们也给了我很多帮助。在这里学到的做事方法，我会一直带着。真诚感谢公司和您这些年的信任和培养。

如有需要我配合的地方，请随时告诉我。祝部门的工作越来越好！

此致
敬礼！

市场部 李明
2026年12月8日
"""),
    "感谢信": ("感谢信示例.md", """感谢信

尊敬的市第一人民医院心内科全体医护人员：

我是12床患者陈建国的女儿。今年10月15日深夜，父亲突发胸痛被送到急诊，是心内科的刘主任连夜赶来，确诊急性心肌梗死，四十分钟内就做完了支架手术。后来医生告诉我们，再晚一点就危险了。

住院的十二天里，护士长周丽每天早上都会来病房，耐心地教父亲怎么吃药、怎么慢慢下床活动。父亲耳朵不好，护士小王每次都弯下腰凑到他耳边说话，一遍听不清就说两遍。出院那天，刘主任又把复查的时间和注意事项写在纸上交给我们。

现在父亲已经能每天下楼散步了。我们全家都记得那天夜里刘主任说的那句「别怕，我们都在」。在这里，向刘主任、周护士长、王护士和心内科的每一位医护人员说一声：谢谢你们！

此致
敬礼！

患者家属 陈晓梅
2026年11月30日
"""),
}

HANDOVER_ROWS = [
    ("手上的工作", "在做的项目、任务（做到哪一步、下一步做什么、截止日期）"),
    ("手上的工作", "定期要做的事（日报、周报、月度对账、例会）"),
    ("文件资料", "电脑和共享盘里的文件放在哪儿、文件夹说明"),
    ("文件资料", "合同、单据、纸质档案"),
    ("账号权限", "系统账号、公众号、店铺后台、邮箱（改密码或转给接手人）"),
    ("对外联系", "客户、供应商、合作方的联系人和进度，提前介绍给接手人"),
    ("钱和东西", "借款、备用金、没报的发票"),
    ("钱和东西", "电脑、门禁卡、工牌、钥匙、办公用品"),
    ("离职手续", "离职证明、社保公积金停缴月份、最后一个月工资和年假折算"),
]


def show(issues):
    for lv, msg, tip in issues:
        print(f"  {lv} {msg}" + (f"：{tip}" if tip else ""))


def load(f):
    f = hk.need_file(f, ".txt", ".md", ".docx")
    return f, R.Letter(hk.read_text(f), f.name)


def cmd_check(a):
    submit = R.need_date(a.submit, "--submit") if a.submit else None
    last = R.need_date(a.last, "--last") if a.last else None
    prob = True if a.probation else None
    nbad = nall = 0
    for f in a.files:
        f, e = load(f)
        issues, kind = R.check(e, submit, last, prob, dt.date.today())
        print(f"【{f.name}】{kind}，正文 {R.chars(e.body)} 字，{len(e.paras)} 段" +
              (f"，落款日期 {R.fmt(e.date)}" if e.date else ""))
        if kind == "辞职信":
            ld, _ = (last, "") if last else R.last_day(e)
            if ld:
                print(f"  最后工作日：{R.fmt(ld)}")
        if not issues:
            print("  没发现问题。")
        show(issues)
        nbad += sum(1 for x in issues if x[0] == "✘")
        nall += len(issues)
        print("")
    print(f"{nbad} 个要改，{nall - nbad} 个提醒。")
    return 1 if nbad else 0


def cmd_date(a):
    submit = R.need_date(a.submit, "--submit") if a.submit else dt.date.today()
    days = 3 if a.probation else 30
    need = submit + dt.timedelta(days=days)
    print(f"{submit.year}年{submit.month}月{submit.day}日递交，{'试用期提前 3 天' if a.probation else '正式员工提前 30 天'}书面通知：")
    print(f"  最早可以走：{R.fmt(need)}")
    if need.weekday() >= 5:
        back = need + dt.timedelta(days=7 - need.weekday())
        print(f"  这天是周末；想早点走就写前一个工作日并和公司商量好，不商量就写下周一 {R.fmt(back)}")
    if a.last:
        ld = R.need_date(a.last, "--last")
        gap = (ld - submit).days
        if gap < days:
            print(f"  你想 {R.fmt(ld)} 走，只提前了 {gap} 天，要部门负责人签字同意")
        else:
            print(f"  你想 {R.fmt(ld)} 走，提前了 {gap} 天，够了")
    print("说明：按《劳动合同法》第三十七条，试用期提前 3 天、转正后提前 30 天书面通知；劳动合同另有约定、或者公司同意早走的，按约定办。"
          "法定节假日不顺延，自己再核对。递交时留签收的复印件，或者用工作邮件发一份留痕。")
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


def to_word(e, path, size=14):
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Cm, Pt
    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.top_margin = s.bottom_margin = Cm(2.54)
    s.left_margin = s.right_margin = Cm(3.0)

    def para(align=None, indent=0, before=0):
        q = doc.add_paragraph()
        f = q.paragraph_format
        f.line_spacing = 1.5
        f.space_after = Pt(0)
        f.space_before = Pt(before)
        if indent:
            f.first_line_indent = Pt(size * indent)
        if align is not None:
            f.alignment = align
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
    doc.save(path)


def cmd_word(a):
    f, e = load(a.file)
    out = hk.new_path(Path(a.out).expanduser().with_suffix(".docx") if a.out else Path(f.stem + ".docx"))
    to_word(e, out, a.size)
    print(f"Word：{out}（标题黑体二号居中，正文仿宋{'四号' if a.size == 14 else f' {a.size} 磅'}、首行缩进两字，称呼顶格、此致空两格、敬礼顶格、落款靠右）")
    issues, _ = R.check(e, today=dt.date.today())
    bad = [x for x in issues if x[0] == "✘"]
    if bad:
        print("")
        show(bad)
        print(f"{len(bad)} 个要改，Word 已经按现在的内容出了")
    if e.kind == "辞职信":
        print("打印出来手写签名，复印一份请领导签收；或者同时用工作邮件发一份，留下递交日期的记录。")
    return 0


def cmd_handover(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    rows = []
    if a.file:
        f = hk.need_file(a.file, ".txt", ".md", ".docx")
        for x in hk.read_text(f).splitlines():
            x = re.sub(r"^\s*(?:[-*•]|\d+[.、)）])\s*", "", x).strip()
            if not x or x.startswith("#") or re.fullmatch(r"[|\-\s:]+", x):
                continue
            cells = [c.strip() for c in re.split(r"\s*[|｜]\s*", x.strip("|"))]
            rows.append((cells + ["", "", "", ""])[:4])
    out = hk.new_path(Path(a.out).expanduser().with_suffix(".xlsx") if a.out else Path("交接清单.xlsx"))
    wb = Workbook()
    ws = wb.active
    ws.title = "交接清单"
    head = ["序号", "类别", "事项", "现在的进度 / 存放位置", "接手人", "交接日期", "接手人确认"]
    thin = Side(style="thin", color="999999")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws.append([f"工作交接清单　交接人：{a.name or '　　　'}　接手人：{a.to or '　　　'}　最后工作日：{a.last or '　　　'}"])
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(head))
    ws["A1"].font = Font(bold=True, size=13)
    ws.append(head)
    for c in ws[2]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="E8EEF4")
    if rows:
        for i, (what, state, to, when) in enumerate(rows, 1):
            ws.append([i, "", what, state, to or a.to or "", when, ""])
    else:
        for i, (cat, what) in enumerate(HANDOVER_ROWS, 1):
            ws.append([i, cat, what, "", a.to or "", "", ""])
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.border = box
            c.alignment = Alignment(wrap_text=True, vertical="center")
    for col, w in zip("ABCDEFG", (6, 12, 40, 34, 10, 12, 12)):
        ws.column_dimensions[col].width = w
    n = ws.max_row + 2
    ws.cell(n, 1, "交接人签字：　　　　　　接手人签字：　　　　　　部门负责人签字：　　　　　　日期：")
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToHeight = 0
    wb.save(out)
    print(f"交接清单：{out}（{len(rows) if rows else len(HANDOVER_ROWS)} 项{'，按你列的事项' if rows else '，常见事项，删掉用不上的、补上你自己的'}）")
    print("交接时和接手人一项一项过，双方签字，各留一份。")
    return 0


def cmd_sample(a):
    k = {"辞职": "辞职信", "辞职申请": "辞职信", "离职申请": "辞职信", "感谢": "感谢信", "表扬信": "感谢信"}.get(a.kind, a.kind)
    if k not in SAMPLES:
        raise hk.UserError(f"示例有：{'、'.join(SAMPLES)}")
    name, txt = SAMPLES[k]
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path(name))
    out.write_text(txt, encoding="utf-8")
    print(f"示例：{out}")
    print("示例里的人和事都是编的，只看结构和写法，要写你自己的情况。")
    return 0


def doctor():
    import docx
    import openpyxl
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}，openpyxl {openpyxl.__version__}")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="rs.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="示例：辞职信、感谢信")
    c.add_argument("kind", nargs="?", default="辞职信")
    c.add_argument("--out")
    c = s.add_parser("check", help="核对辞职信、感谢信")
    c.add_argument("files", nargs="+")
    c.add_argument("--submit", help="递交日期（不写按落款日期）")
    c.add_argument("--last", help="最后工作日（不写按信里写的）")
    c.add_argument("--probation", action="store_true", help="还在试用期")
    c = s.add_parser("date", help="算最后工作日")
    c.add_argument("--submit", help="递交日期，不写就是今天")
    c.add_argument("--last", help="想哪天走，核对够不够")
    c.add_argument("--probation", action="store_true", help="还在试用期（提前 3 天）")
    c = s.add_parser("word", help="排成 Word")
    c.add_argument("file")
    c.add_argument("--size", type=float, default=14, help="正文字号（磅），默认 14 即四号")
    c.add_argument("--out")
    c = s.add_parser("handover", help="交接清单 Excel")
    c.add_argument("file", nargs="?", help="事项列表：一行一项，可以写「事项 | 进度/位置 | 接手人 | 日期」")
    c.add_argument("--name", help="交接人")
    c.add_argument("--to", help="接手人")
    c.add_argument("--last", help="最后工作日")
    c.add_argument("--out")
    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "date": cmd_date, "word": cmd_word, "handover": cmd_handover}, argv)


if __name__ == "__main__":
    sys.exit(main())
