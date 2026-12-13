"""课题申报书（教育规划课题、社科课题、校级课题）：Markdown 或 Word 进来，核对题目、必备部分、字数、
进度和研究期限、经费合计和占比、活页匿名、成员分工、参考文献；出申报书 Word、匿名活页、经费预算 Excel。
本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import apply_parse as A
import hk_route as hk

SAMPLES = {
    "教育": ("课题申报书示例.md", """# 基于学习任务群的初中语文整本书阅读教学实践研究
类别：市级教育科学规划一般课题
学科：中学语文
申请人：
单位：
起止：2027-03 ~ 2028-12
申请经费：2 万元
字数限制：8000
活页：否
成员上限：8 人

## 一、问题的提出
《义务教育语文课程标准（2022 年版）》把“整本书阅读”列为拓展型学习任务群，要求每学年阅读两三部名著。但在实际教学中，整本书阅读常常变成“布置书目、期末考查”，学生读得浅、读不完，教师缺少可操作的课堂组织方式。……

## 二、核心概念界定
学习任务群：……
整本书阅读：……

## 三、国内外研究现状述评
国外的整本书阅读研究起步较早，……（Atwell，2007）。国内自 2017 年高中课标提出后，相关研究快速增加，王某（2020）提出了……。
已有研究多集中在高中，针对初中的系统研究较少；多数停留在理念层面，缺乏可推广的课型和评价工具。

## 四、研究价值
理论价值：……
实践价值：……

## 五、研究目标
1. 构建初中整本书阅读的任务群设计框架。
2. 形成导读课、推进课、分享课三类课型和配套评价量表。
3. 提升学生的阅读量和深度阅读能力。

## 六、研究内容
1. 初中生整本书阅读现状调查。
2. 基于学习任务群的整本书阅读任务设计。
3. 三类课型的实施策略。
4. 阅读过程性评价工具的开发。

## 七、研究思路与方法
本研究按“调查—设计—实践—反思—推广”的思路展开。
1. 问卷调查法：对 3 所学校七至九年级约 600 名学生发放阅读现状问卷，用 SPSS 做描述统计和差异分析。
2. 行动研究法：在 6 个实验班按“计划—实施—观察—反思”循环开展两轮教学实践，每轮一学期。
3. 案例研究法：每学期选取 2 部名著做完整课例，录像并整理教学设计和学生作品。
4. 访谈法：每轮结束后访谈教师 6 人、学生 18 人，访谈提纲见附件。

## 八、创新之处
……

## 九、预期研究成果
1. 研究报告 1 份（2028-12）。
2. 论文 2 篇，拟在省级以上期刊发表。
3. 《初中整本书阅读课例集》1 本（2028-06）。

## 十、研究进度安排
2027-03 ~ 2027-06 准备阶段：文献梳理，编制问卷，开题论证。
2027-07 ~ 2027-12 第一轮实践：设计任务群，开展第一轮课堂实践。
2028-01 ~ 2028-06 第二轮实践：修订方案，开展第二轮实践，整理课例。
2028-07 ~ 2028-12 总结阶段：数据分析，撰写研究报告，申请结题。

## 十一、经费预算
资料费 2000 元 购买名著、专业书籍
调研费 3000 元 问卷印刷 600 份及访谈交通
会议费 2000 元 开题、中期论证专家
专家咨询费 3000 元 专家指导 6 人次 × 500 元
出版 / 版面费 8000 元 课例集印刷
印刷费 2000 元 研究报告、学生作品集

## 十二、课题组成员
张某某 | 中学高级 | 统筹，撰写研究报告
李某某 | 中学一级 | 问卷调查和数据分析
王某某 | 中学一级 | 七年级课例实施

## 参考文献
[1] 中华人民共和国教育部. 义务教育语文课程标准（2022 年版）[S]. 北京：北京师范大学出版社，2022.
[2] 王某. 整本书阅读教学的价值与路径[J]. 语文建设，2020（5）：4-8.
"""),
    "社科": ("社科课题活页示例.md", """# 数字乡村建设对农户收入差距的影响研究
类别：省社科规划青年项目
起止：2027-07 ~ 2029-06
申请经费：8 万元
字数限制：7000
活页：是

## 一、选题依据
（一）研究背景
……
（二）国内外相关研究的学术史梳理及研究动态
……已有研究对数字乡村的收入效应缺乏分组考察。
（三）研究价值

## 二、研究内容
（一）研究对象
（二）框架思路
（三）重点难点
（四）主要目标

## 三、思路方法
……

## 四、创新之处

## 五、预期成果

## 六、研究基础

## 七、研究进度
2027-07 ~ 2027-12 理论框架与数据收集
2028-01 ~ 2028-12 实证分析
2029-01 ~ 2029-06 撰写研究报告，结题

## 八、参考文献
"""),
}


def load(a):
    f = hk.need_file(a.file, ".txt", ".md", ".docx")
    return f, A.parse(hk.read_text(f))


def caps_of(a):
    out = {}
    for s in a.cap or []:
        m = re.match(r"^(.+?)\s*[=＝:：]\s*(\d+(?:\.\d+)?)\s*%?$", s)
        if not m:
            raise hk.UserError(f"--cap「{s}」写成 设备费=30（单位是 %）")
        out[m[1].strip()] = float(m[2])
    return out


def show(issues):
    for lv, msg, tip in issues:
        print(f"{lv} {msg}" + (f"：{tip}" if tip else ""))
    return [x for x in issues if x[0] == "✘"]


def brief(d):
    print(f"《{d.title or '（没写题目）'}》" + (f"（{d.m('类别', '课题类别')}）" if d.m("类别", "课题类别") else ""))
    print(f"{len(d.sections)} 个部分：{'、'.join(A.norm_section(n)[1] for _, n, _ in d.sections)}")
    tot = A.body_wc(d)
    print(f"正文约 {tot} 字（不算参考文献、成员、经费、研究基础）" + (f"，限制 {d.m('字数限制', '字数')}" if d.m("字数限制", "字数") else ""))
    p = A.period(d)
    if p:
        print(f"研究期限 {p[0]:%Y-%m} ~ {p[1]:%Y-%m}")
    rows = A.budget(d)
    if rows:
        print(f"经费 {len(rows)} 项，合计 {sum(v for _, v, _ in rows):,.0f} 元")


def cmd_check(a):
    _, d = load(a)
    caps = caps_of(a)
    brief(d)
    issues = A.check(d, a.limit, caps)
    if not issues:
        print("没发现问题。")
        return 0
    print("")
    bad = show(issues)
    print(f"\n{len(bad)} 个要改，{len(issues) - len(bad)} 个提醒。")
    return 1 if bad else 0


def cmd_count(a):
    _, d = load(a)
    tot = 0
    for k, n, lines in d.sections:
        w = A.wc("\n".join(lines))
        mark = "（不算正文）" if k in A.BODY_SKIP else ""
        if not mark:
            tot += w
        print(f"  {n}：{w} 字{mark}")
    tn = len(re.sub(r"\s", "", d.title))
    print(f"正文合计 {tot} 字；标题 {tn} 字")
    lim = a.limit or (A.pmoney(d.m("字数限制", "字数"), "元") if d.m("字数限制", "字数") else None)
    if lim:
        lim = int(lim)
        print(f"限制 {lim} 字，" + (f"超了 {tot - lim} 字" if tot > lim else f"还能写 {lim - tot} 字"))
    print("字数按 Word「字数统计」的算法：汉字和中文标点各算 1，英文单词、数字算 1")
    return 0


# ---------- Word ----------

def _font(run, size, bold=False, name="宋体"):
    from docx.oxml.ns import qn
    from docx.shared import Pt
    run.font.name = name
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold


def _p(doc, text, size=12, bold=False, name="宋体", center=False, indent=True):
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt
    p = doc.add_paragraph()
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.line_spacing = 1.5
    pf.space_after = Pt(0)
    if indent and not center:
        pf.first_line_indent = Pt(size * 2)
    _font(p.add_run(text), size, bold, name)
    return p


def _table(doc, head, rows, widths=None):
    from docx.shared import Cm
    t = doc.add_table(rows=1, cols=len(head))
    t.style = "Table Grid"
    for j, h in enumerate(head):
        c = t.rows[0].cells[j]
        c.text = ""
        _font(c.paragraphs[0].add_run(h), 10.5, True, "黑体")
    for r in rows:
        cs = t.add_row().cells
        for j, v in enumerate(r):
            cs[j].text = ""
            _font(cs[j].paragraphs[0].add_run(str(v)), 10.5)
    if widths:
        t.autofit = False
        for j, w in enumerate(widths):
            t.columns[j].width = Cm(w)
            for c in t.columns[j].cells:
                c.width = Cm(w)
    return t


def mask(text, names):
    for n in sorted(names, key=len, reverse=True):
        if len(n) >= 2:
            text = text.replace(n, "×" * min(len(n), 3))
    for w in A.ANON:
        text = text.replace(w, "本课题组" if w in ("本人", "笔者所在") else "实验学校")
    return text


def word_doc(d, path, blind=False):
    from docx import Document
    from docx.shared import Cm
    doc = Document()
    s = doc.sections[0]
    s.left_margin = s.right_margin = Cm(2.6)
    s.top_margin = s.bottom_margin = Cm(2.5)
    names = []
    if blind:
        names = [x for x in (d.m("申请人", "负责人", "主持人"), d.m("单位", "工作单位", "所在单位")) if x]
        names += [m[0] for m in A.members(d)]
    _p(doc, d.title, 16, True, "黑体", True)
    if blind:
        _p(doc, "（活页）", 12, False, "宋体", True)
    else:
        info = [(k, d.meta[k]) for k in ("类别", "课题类别", "学科", "学科分类", "申请人", "负责人", "主持人", "职称", "单位",
                                          "工作单位", "起止", "起止时间", "研究期限", "申请经费") if d.meta.get(k)]
        if info:
            _table(doc, ["项目", "内容"], info, [3.5, 12.3])
    skip = {"课题组成员", "经费预算"} if blind else set()
    rows_b = A.budget(d)
    mem = A.members(d)
    ph = A.phases(d)
    for k, n, lines in d.sections:
        if k in skip:
            continue
        _p(doc, "", 6)
        _p(doc, n, 14, True, "黑体", indent=False)
        if k == "研究进度" and ph and len(ph) >= len([x for x in lines if x.strip()]) - 1:
            _table(doc, ["时间", "阶段任务"], [(f"{x[0]:%Y.%m}—{x[1]:%Y.%m}", x[2]) for x in ph], [4, 11.8])
            continue
        if k == "经费预算" and rows_b:
            tot = sum(v for _, v, _ in rows_b)
            _table(doc, ["科目", "金额（元）", "占比", "用途 / 计算依据"],
                   [(x[0], f"{x[1]:,.0f}", f"{x[1] / tot * 100:.1f}%", x[2]) for x in rows_b] + [("合计", f"{tot:,.0f}", "100%", "")],
                   [3.5, 2.8, 2, 7.5])
            continue
        if k == "课题组成员" and mem:
            w = max(len(m) for m in mem)
            head = ["姓名", "职称 / 职务", "分工"][:w] + [""] * max(0, w - 3)
            _table(doc, head, [m + [""] * (w - len(m)) for m in mem], [2.5, 3.5, 9.8] if w == 3 else None)
            continue
        for ln in lines:
            if not ln.strip():
                continue
            t = mask(ln, names) if blind else ln
            sub = re.match(r"^#{3,6}\s*(.*)$", t) or (re.match(r"^([（(][一二三四五六七八九十]+[)）].{0,20})$", t)
                                                      if not re.search(r"[。；]$", t) else None)
            if sub:
                _p(doc, sub[1] if t.startswith("#") else sub[0], 12, True, "黑体", indent=False)
            else:
                _p(doc, re.sub(r"^[-*•]\s+", "", t), 12, False, "宋体", indent=not re.match(r"^\[\d+\]", t))
    doc.save(path)


def cmd_word(a):
    f, d = load(a)
    base = Path(a.out).expanduser() if a.out else Path(f"{d.title[:20] or f.stem}-申报书")
    out = hk.new_path(base.with_suffix(".docx"))
    word_doc(d, out)
    print(f"申报书正文：{out}（宋体小四、1.5 倍行距；进度、经费、成员排成表格）")
    if a.blind or re.search(r"是|true|yes", d.m("活页"), re.I):
        bl = hk.new_path(out.with_name(out.stem + "-活页.docx"))
        word_doc(d, bl, True)
        print(f"活页（匿名）：{bl}（去掉了成员、经费和基本信息，姓名、单位换成 ×，「我校」「本人」换成中性说法；要人工再通读一遍）")
    issues = A.check(d)
    bad = [x for x in issues if x[0] == "✘"]
    if bad:
        print("")
        show(bad)
        print(f"{len(bad)} 个要改（{len(issues) - len(bad)} 个提醒，跑 check 看全部）")
    return 0


def cmd_budget(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    f, d = load(a)
    rows = A.budget(d)
    if not rows:
        raise hk.UserError("没读到经费：在「## 经费预算」下面一行一项，「资料费 3000 元 用途」，或者用表格")
    caps = caps_of(a)
    wb = Workbook()
    ws = wb.active
    ws.title = "经费预算"
    ws.append([f"{d.title} 经费预算"])
    ws.merge_cells("A1:E1")
    ws["A1"].font = Font(bold=True, size=14)
    ws["A1"].alignment = Alignment(horizontal="center")
    ask = A.pmoney(d.m("申请经费", "经费"), "万元") if d.m("申请经费", "经费") else None
    ws.append(["申请经费（元）", ask or "", "", "差额（元）", None])
    ws.append(["科目", "金额（元）", "占比", "上限", "用途 / 计算依据"])
    first = 4
    for i, (n, v, note) in enumerate(rows):
        r = first + i
        cap = next((c for k, c in caps.items() if k in n), None)
        ws.append([n, v, f"=IF($B${first + len(rows)}=0,0,B{r}/$B${first + len(rows)})", (cap / 100) if cap else "", note])
    last = first + len(rows) - 1
    tr = last + 1
    ws.append(["合计", f"=SUM(B{first}:B{last})", f"=SUM(C{first}:C{last})", "", ""])
    ws["E2"] = f'=IF(B2="","",B2-B{tr})'
    ws.append([])
    ws.append(["改金额后合计、占比、差额会自动更新；占比超过上限的会标红。"])
    thin = Side(style="thin", color="999999")
    for row in ws.iter_rows(min_row=3, max_row=tr, max_col=5):
        for c in row:
            c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for c in ws[3]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="D9E2F3")
    for c in ws[tr]:
        c.font = Font(bold=True)
    for r in range(2, tr + 1):
        ws[f"B{r}"].number_format = "#,##0.00"
        ws[f"C{r}"].number_format = "0.0%"
        ws[f"D{r}"].number_format = "0%"
    ws["E2"].number_format = "#,##0.00"
    from openpyxl.formatting.rule import FormulaRule
    ws.conditional_formatting.add(f"C{first}:C{last}", FormulaRule(formula=[f'AND(D{first}<>"",C{first}>D{first})'],
                                                                   fill=PatternFill("solid", fgColor="F8CBAD")))
    ws.conditional_formatting.add("E2", FormulaRule(formula=['AND(E2<>"",ABS(E2)>0.5)'], fill=PatternFill("solid", fgColor="F8CBAD")))
    for col, w in zip("ABCDE", (18, 14, 10, 11, 44)):
        ws.column_dimensions[col].width = w
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    out = hk.new_path((Path(a.out).expanduser() if a.out else Path(f"{d.title[:20] or f.stem}-经费预算")).with_suffix(".xlsx"))
    wb.save(out)
    tot = sum(v for _, v, _ in rows)
    print(f"经费预算表：{out}")
    for n, v, note in rows:
        cap = next((c for k, c in caps.items() if k in n), None)
        over = f"  ✘ 超过上限 {cap:g}%" if cap is not None and v / tot * 100 > cap + 0.01 else ""
        print(f"  {n}：{v:,.0f} 元，{v / tot * 100:.1f}%  {note}{over}")
    print(f"  合计：{tot:,.0f} 元")
    if ask:
        print(("和申请经费对得上" if abs(ask - tot) <= 0.5 else f"✘ 申请经费 {ask:,.0f} 元，差 {ask - tot:,.0f} 元"))
    print("科目和比例以当年申报通知、所在单位的经费管理办法为准")
    return 0


def cmd_sample(a):
    if a.kind not in SAMPLES:
        raise hk.UserError(f"示例有：{'、'.join(SAMPLES)}")
    name, txt = SAMPLES[a.kind]
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path(name))
    out.write_text(txt, encoding="utf-8")
    print(f"示例：{out}")
    print("格式：# 课题名称；开头写 类别、起止、申请经费、字数限制、活页（是 / 否）、成员上限；"
          "## 分段（一、问题的提出 …）；进度一行一个「2027-03 ~ 2027-06 阶段：任务」；经费一行一项「资料费 2000 元 用途」；"
          "成员一行一个「姓名 | 职称 | 分工」。")
    print("示例里的「……」是要你自己写的地方，引的文献是示意，要换成真实文献。")
    return 0


def doctor():
    import docx
    import openpyxl
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}，openpyxl {openpyxl.__version__}")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="apply.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="示例：教育、社科")
    c.add_argument("kind", nargs="?", default="教育")
    c.add_argument("--out")
    c = s.add_parser("check", help="核对")
    c.add_argument("file")
    c.add_argument("--limit", type=int, help="正文字数上限")
    c.add_argument("--cap", nargs="*", help="经费科目占比上限，如 设备费=30 劳务费=20")
    c = s.add_parser("count", help="各部分字数")
    c.add_argument("file")
    c.add_argument("--limit", type=int)
    c = s.add_parser("word", help="申报书 Word（活页另出一份）")
    c.add_argument("file")
    c.add_argument("--blind", action="store_true", help="另出匿名活页")
    c.add_argument("--out")
    c = s.add_parser("budget", help="经费预算 Excel（带公式）")
    c.add_argument("file")
    c.add_argument("--cap", nargs="*")
    c.add_argument("--out")
    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "count": cmd_count, "word": cmd_word, "budget": cmd_budget}, argv)


if __name__ == "__main__":
    sys.exit(main())
