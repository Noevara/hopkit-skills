"""入党申请书、思想汇报、转正申请书：核对格式（称呼、此致敬礼、落款日期）、指导思想等表述是不是旧模板、该写的部分、
几篇思想汇报重复多少；排入党时间线（积极分子、发展对象、预备期、每季度思想汇报），出 Word、Excel、日历提醒。本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import datetime as dt
import sys
import uuid
from pathlib import Path

import hk_route as hk
import party_rules as R

SAMPLES = {
    "申请书": ("入党申请书示例.md", """入党申请书

敬爱的党组织：

我志愿加入中国共产党，拥护党的纲领，遵守党的章程，履行党员义务，执行党的决定，严守党的纪律，保守党的秘密，对党忠诚，积极工作，为共产主义奋斗终身，随时准备为党和人民牺牲一切，永不叛党。

中国共产党是中国工人阶级的先锋队，同时是中国人民和中华民族的先锋队，是中国特色社会主义事业的领导核心，代表中国先进生产力的发展要求，代表中国先进文化的前进方向，代表中国最广大人民的根本利益。党的最高理想和最终目标是实现共产主义。中国共产党以马克思列宁主义、毛泽东思想、邓小平理论、“三个代表”重要思想、科学发展观、习近平新时代中国特色社会主义思想作为自己的行动指南。党的宗旨是全心全意为人民服务。

我对党的认识，最早来自身边的党员。2025年暑假，我在老家社区做了一个月的志愿者。那年七月连着下了几场大雨，社区的张书记带着几名党员挨家挨户转移独居老人，三天三夜几乎没有合眼。有位老人不愿意走，张书记就坐在他家门口一遍一遍地劝。那几天我跟着他们搬东西、送饭，第一次真切地感受到，“全心全意为人民服务”不是一句口号，而是关键时刻有人站出来、顶上去。

回到学校后，我开始认真读党章，参加学院的党课学习小组。读得越多，我越明白，党员不是一个光荣的称号就够了，而是一份责任：在学习上要走在前面，在同学需要帮助的时候要伸出手，在困难面前不退缩。这也是我下定决心申请入党的原因。

我叫李明，是计算机学院2024级的学生，现任班级学习委员。入学以来，我的专业成绩排在年级前百分之十五，参加过两次校级程序设计比赛，课余时间在学院的编程帮扶小组给低年级同学答疑。

对照党员的标准，我还有不少差距：政治理论学习不够系统，常常是想起来才读；有时做事急于求成，和同学沟通时不够耐心；参加社会实践的次数也还不多。

今后，我会从这几方面努力：一是系统学习党的理论，每个月至少读一本理论书籍并写读书笔记；二是学好专业知识，争取明年参加全国大学生程序设计竞赛；三是继续做好学习委员的工作，帮助成绩落后的同学；四是多参加志愿服务，在实践中锻炼自己。

如果党组织批准我的申请，我一定严格要求自己，做一名合格的共产党员；如果暂时还达不到要求，我也不会气馁，会继续努力，争取早日在思想上、进而在组织上入党。请党组织在实践中考验我！

此致
敬礼！

申请人：李明
2026年3月10日
"""),
    "思想汇报": ("思想汇报示例.md", """思想汇报

敬爱的党组织：

今年6月，我被确定为入党积极分子。这三个月里，我参加了学院组织的入党积极分子培训班，共听了6次党课，系统学习了党章的总纲和第一章“党员”，下面把这一阶段的学习和思考向党组织汇报。

第一，对党员义务有了更具体的认识。以前我以为党员义务就是一些原则性的要求。第3次党课上，老师结合学院一位老党员几十年坚持资助贫困学生的事，讲了党员要“密切联系群众”。那节课后我重新读了党章第三条，发现每一项义务都能落到日常的小事上：认真学习、帮助同学、实事求是地说话做事。

第二，在学习和工作中尝试做得更好。这学期我负责班级的学习帮扶，每周三晚上给四位同学讲数据结构，期中考试他们都及格了，其中一位从52分提高到了78分。看到他们进步，我比自己考高分还高兴，也更理解了“为人民服务”可以从身边做起。

第三，利用暑假看完了电视剧《觉醒年代》。陈独秀、李大钊那一代人在国家最困难的时候寻找出路，让我想到，我们今天能安心读书，是无数人奋斗换来的，我们这一代也应该担起自己的责任。

这段时间我也发现了自己的不足：理论学习还停留在“读过”，联系实际不够；有时为了赶作业，帮扶小组的课准备得比较仓促。今后我打算每周固定两个晚上学习理论，读完做笔记；帮扶课提前一天备好课，并请同学们给我提意见。

以上是我这一阶段的思想汇报，请党组织给予批评和帮助。

此致
敬礼！

汇报人：李明
2026年9月10日
"""),
    "转正": ("转正申请书示例.md", """转正申请书

敬爱的党组织：

我于2025年12月15日经党支部大会讨论通过，成为一名中共预备党员，预备期一年，到2026年12月15日预备期满。为了接受党组织的教育和监督，现郑重提出转正申请，申请转为中国共产党正式党员。

一年来，在党组织的关心和党员同志的帮助下，我在思想、学习和工作上都有了进步，现将预备期的情况汇报如下。

一、思想上。我按时参加支部的“三会一课”，一年参加组织生活会2次、党课8次，系统学习了党章和党的理论，每季度按时向党组织递交思想汇报。通过学习，我更加认识到，入党不是终点，而是更高要求的开始。

二、学习上。我的专业成绩保持在年级前百分之十，获得了一等奖学金；和两位同学合作完成的项目获得了校级创新创业大赛二等奖。在准备比赛的过程中，我学会了把困难拆开、一步一步解决，也学会了和团队一起承担压力。

三、工作上。我担任班级学习委员，组织了每周一次的学习帮扶，全年帮扶同学12人，班级挂科人数比上一年减少了一半。今年暑假，我带领6名同学到乡村小学开展了两周的支教，给孩子们上编程启蒙课。

对照党员标准，我还有不足：理论联系实际还不够，有时学了就放下，没能用来指导工作；批评与自我批评的勇气还不够，开组织生活会时说别人的问题比较委婉。今后我会继续加强理论学习，在工作中多主动承担任务，敢于指出问题、改正问题。

如果党组织批准我按期转为正式党员，我将以党员的标准严格要求自己；如果不能按期转正，我也愿意接受党组织的延长考察。恳请党组织审查，批准我按期转为中国共产党正式党员。

此致
敬礼！

申请人：李明
2026年12月8日
"""),
}


def fmt(d):
    return f"{d.year}年{d.month}月{d.day}日"


def show(issues):
    for lv, msg, tip in issues:
        print(f"{lv} {msg}" + (f"：{tip}" if tip else ""))
    return [x for x in issues if x[0] == "✘"]


def load(f):
    f = hk.need_file(f, ".txt", ".md", ".docx")
    return f, R.Paper(hk.read_text(f), f.name)


def cmd_check(a):
    prep = R.parse_date(a.prep_date) if a.prep_date else None
    papers = [load(f) for f in a.files]
    nbad = nall = 0
    for f, p in papers:
        n = R.han("".join(p.body()))
        sd = R.sign_date(p)
        print(f"【{f.name}】{R.KINDS[p.kind]}，正文约 {n} 字" + (f"，落款 {fmt(sd)}" if sd else ""))
        issues = R.check(p, prep_date=prep)
        if not issues:
            print("没发现问题。")
        bad = show(issues)
        nbad += len(bad)
        nall += len(issues)
        print("")
    if len(papers) > 1:
        rows = []
        for i in range(len(papers)):
            for j in range(i + 1, len(papers)):
                s = R.similar("".join(papers[i][1].body()), "".join(papers[j][1].body()))
                if s >= 0.3:
                    rows.append(("✘" if s >= 0.6 else "提醒", f"「{papers[i][0].name}」和「{papers[j][0].name}」有 {s:.0%} 的句子一样",
                                 "每篇写这段时间新学的、新做的、新想到的，别照抄上一篇"))
        reps = sorted((R.sign_date(p), f.name) for f, p in papers if p.kind == "汇报" and R.sign_date(p))
        for (d1, n1), (d2, n2) in zip(reps, reps[1:]):
            if d1 == d2:
                rows.append(("提醒", f"「{n1}」和「{n2}」落款是同一天", "按实际交的日期写"))
            elif (d2 - d1).days > 120:
                rows.append(("提醒", f"{fmt(d1)} 到 {fmt(d2)} 之间隔了 {(d2 - d1).days} 天没交思想汇报", "多数支部要求每季度至少一篇"))
        if rows:
            print("【几篇一起看】")
            bad = show(rows)
            nbad += len(bad)
            nall += len(rows)
            print("")
    print(f"{nbad} 个要改，{nall - nbad} 个提醒。")
    return 1 if nbad else 0


def cmd_plan(a):
    g = lambda s: R.parse_date(s) if s else None
    today = g(a.today) or dt.date.today()
    st, reps, issues = R.plan(g(a.apply), g(a.active), g(a.develop), g(a.prep), g(a.birth), a.every, today)
    print("入党时间线（带「估」的是按一般情况估的，实际以党支部通知为准）：\n")
    for d, name, note, est in st:
        mark = "✔" if d <= today else " "
        print(f" {mark} {fmt(d):<12}{'估 ' if est else '   '}{name}：{note}")
    last, nxt = R.where(st, today)
    print(f"\n今天 {fmt(today)}" + (f"，最近一步：{last[1]}" if last else "") + (f"；下一步：{nxt[1]}（{fmt(nxt[0])}）" if nxt else "；已经走完"))
    due = [r for r in reps if r[0] >= today][:3]
    print(f"\n思想汇报每 {a.every} 个月一篇，共 {len(reps)} 篇" + ("；接下来：" + "、".join(f"{fmt(d)}（{s}）" for d, _, s in due) if due else ""))
    if issues:
        print("")
        show(issues)
    if a.xlsx is not None:
        out = hk.new_path(Path(a.xlsx).expanduser() if a.xlsx else Path("入党时间线.xlsx"))
        plan_xlsx(st, reps, out, today)
        print(f"\n时间线表：{out}")
    if a.ics is not None:
        out = hk.new_path(Path(a.ics).expanduser() if a.ics else Path("思想汇报提醒.ics"))
        items = [(d, n, f"{s}阶段的思想汇报，写这段时间学了什么、做了什么、有什么不足") for d, n, s in reps if d >= today]
        items += [(d, n, note) for d, n, note, est in st if d >= today and not est]
        write_ics(out, items)
        print(f"日历提醒：{out}（{len(items)} 条，前一天上午提醒；双击导入手机或电脑日历）")
    return 1 if any(x[0] == "✘" for x in issues) else 0


def plan_xlsx(st, reps, path, today):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "时间线"
    ws.append(["日期", "环节", "说明", "是否估计", "状态"])
    for d, name, note, est in st:
        ws.append([d, name, note, "估计" if est else "", "已过" if d <= today else ""])
    w2 = wb.create_sheet("思想汇报")
    w2.append(["应交日期", "篇次", "当时身份", "实际交的日期", "主题"])
    for d, name, s in reps:
        w2.append([d, name, s, None, ""])
    for w, widths in ((ws, (14, 24, 60, 10, 8)), (w2, (14, 14, 14, 14, 40))):
        for c in w[1]:
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="F4DDDD")
        for row in w.iter_rows(min_row=2):
            row[0].number_format = "yyyy-mm-dd"
            for c in row:
                c.alignment = Alignment(vertical="center", wrap_text=True)
        for col, wd in zip("ABCDE", widths):
            w.column_dimensions[col].width = wd
        w.freeze_panes = "A2"
    for row in w2.iter_rows(min_row=2):
        row[3].number_format = "yyyy-mm-dd"
    wb.save(path)


def write_ics(path, items):
    now = dt.datetime.now(dt.timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//party-plan//CN", "CALSCALE:GREGORIAN", "METHOD:PUBLISH"]
    for d, what, note in items:
        lines += ["BEGIN:VEVENT", f"UID:{uuid.uuid4()}", f"DTSTAMP:{now}",
                  f"DTSTART;VALUE=DATE:{d:%Y%m%d}", f"DTEND;VALUE=DATE:{d + dt.timedelta(days=1):%Y%m%d}",
                  f"SUMMARY:{esc(what)}", f"DESCRIPTION:{esc(note)}",
                  "BEGIN:VALARM", "ACTION:DISPLAY", f"DESCRIPTION:{esc(what)}", "TRIGGER:-PT15H", "END:VALARM",
                  "END:VEVENT"]
    lines.append("END:VCALENDAR")
    path.write_bytes(b"".join(fold(x) for x in lines))


def fold(line):
    out, cur = [], b""
    for ch in line:
        b = ch.encode("utf-8")
        if len(cur) + len(b) > (75 if not out else 74):
            out.append(cur)
            cur = b""
        cur += b
    out.append(cur)
    return b"\r\n ".join(out) + b"\r\n"


def esc(s):
    return str(s).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")


# ---------- Word ----------

def _run(p, text, size, name, bold=False):
    from docx.oxml.ns import qn
    from docx.shared import Pt
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), name)
    r.font.size = Pt(size)
    r.bold = bold
    return r


def word(p, path, size=16):
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
    from docx.shared import Cm, Pt
    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.top_margin, s.bottom_margin, s.left_margin, s.right_margin = Cm(3.7), Cm(3.5), Cm(2.8), Cm(2.6)

    def para(align=None, indent=0.0, before=0):
        q = doc.add_paragraph()
        f = q.paragraph_format
        f.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        f.line_spacing = Pt(size * 1.8)
        f.space_after = Pt(0)
        f.space_before = Pt(before)
        if indent:
            f.first_line_indent = Pt(size * indent)
        if align:
            f.alignment = align
        return q

    title = p.title or R.KINDS[p.kind]
    _run(para(WD_ALIGN_PARAGRAPH.CENTER), title, 22, "黑体", True)
    para()
    for x in p.lines:
        r = R.role(x)
        if r == "call":
            _run(para(), x, size, "仿宋")
        elif r == "zhi":
            _run(para(indent=2, before=size), x, size, "仿宋")
        elif r == "zhili":
            _run(para(indent=2, before=size), "此致", size, "仿宋")
            _run(para(), "敬礼！", size, "仿宋")
        elif r == "li":
            _run(para(), x, size, "仿宋")
        elif r == "sign":
            _run(para(WD_ALIGN_PARAGRAPH.RIGHT, before=size if "：" in x or ":" in x else 0), x, size, "仿宋")
        else:
            _run(para(WD_ALIGN_PARAGRAPH.JUSTIFY, indent=2), x, size, "仿宋")
    doc.save(path)


def cmd_word(a):
    f, p = load(a.file)
    out = hk.new_path(Path(a.out).expanduser().with_suffix(".docx") if a.out else Path(f.stem + ".docx"))
    word(p, out)
    print(f"Word：{out}（标题黑体二号，正文仿宋三号，称呼顶格、此致空两格、敬礼顶格、落款靠右）")
    bad = [x for x in R.check(p) if x[0] == "✘"]
    if bad:
        print("")
        show(bad)
        print(f"{len(bad)} 个要改，Word 已经按现在的内容出了")
    print("很多支部要求手写入党申请书，用黑色钢笔或签字笔照着抄，先问清楚支部的要求。")
    return 0


def cmd_sample(a):
    k = {"入党申请书": "申请书", "汇报": "思想汇报", "转正申请书": "转正"}.get(a.kind, a.kind)
    if k not in SAMPLES:
        raise hk.UserError(f"示例有：{'、'.join(SAMPLES)}")
    name, txt = SAMPLES[k]
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path(name))
    out.write_text(txt, encoding="utf-8")
    print(f"示例：{out}")
    print("示例里的人和事都是编的，只看格式和写法，要写你自己的经历，不能照抄。")
    return 0


def doctor():
    import docx
    import openpyxl
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}，openpyxl {openpyxl.__version__}")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="party.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="示例：申请书、思想汇报、转正")
    c.add_argument("kind", nargs="?", default="申请书")
    c.add_argument("--out")
    c = s.add_parser("check", help="核对一篇或几篇")
    c.add_argument("files", nargs="+")
    c.add_argument("--prep-date", help="成为预备党员的日期（转正申请书用）")
    c = s.add_parser("plan", help="入党时间线")
    c.add_argument("--apply", required=True, help="递交入党申请书的日期")
    c.add_argument("--active", help="确定为积极分子的日期")
    c.add_argument("--develop", help="列为发展对象的日期")
    c.add_argument("--prep", help="成为预备党员的日期")
    c.add_argument("--birth", help="出生日期（核对满 18 岁）")
    c.add_argument("--every", type=int, default=3, help="思想汇报几个月一篇，默认 3")
    c.add_argument("--today", help=argparse.SUPPRESS)
    c.add_argument("--xlsx", nargs="?", const="")
    c.add_argument("--ics", nargs="?", const="")
    c = s.add_parser("word", help="排成标准格式的 Word")
    c.add_argument("file")
    c.add_argument("--out")
    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "plan": cmd_plan, "word": cmd_word}, argv)


if __name__ == "__main__":
    sys.exit(main())
