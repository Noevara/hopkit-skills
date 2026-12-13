"""说课稿、教案、试讲稿：Markdown 风格文字进来，核对环节时间、字数和讲的时间、必备部分、目标写法，
出 Word（表格式教案、说课稿、试讲讲稿）和板书设计图。本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import os
import re
import sys
from pathlib import Path

import hk_route as hk
import lesson_parse as L

SAMPLES = {
    "教案": ("教案示例.md", """# 荷塘月色
学科：语文
年级：高一
课时：1 课时（45 分钟）
教材：统编版必修上册
执教：

## 教学目标
1. 学生能说出本文写景的顺序，找出写荷叶、荷花、月光的句子。
2. 学生能分析叠词、比喻、通感的表达效果，并仿写一句。
3. 学生能结合写作背景，体会作者“不宁静”的心情。

## 教学重点
品味叠词、比喻、通感等语言的表达效果。

## 教学难点
理解作者“颇不宁静”的复杂心情和情景交融的写法。

## 教学方法
朗读法、问题引导法、小组合作探究

## 教学准备
课件、朗读音频、学案

## 教学过程
### 导入新课（3 分钟）
教师：播放荷塘图片，问“看到荷塘你会想到哪些诗句？”
学生：说出“接天莲叶无穷碧”等诗句。
设计意图：联系旧知，激发兴趣。

### 整体感知（10 分钟）
教师：配乐范读，提问“作者的行踪是怎样的？心情有什么变化？”
学生：圈画表示行踪的词，梳理“不宁静—求宁静—得宁静—失宁静”。
设计意图：理清文章脉络。

### 精读品味（20 分钟）
教师：聚焦第 4、5 段，引导找出叠词、比喻和通感的句子。
学生：小组讨论“缕缕清香，仿佛远处高楼上渺茫的歌声似的”好在哪里，派代表发言。
设计意图：突破重点，学会品味语言。

### 拓展仿写（8 分钟）
教师：出示校园夜景图片。
学生：用通感手法仿写一句，同桌互评。
设计意图：学以致用。

### 课堂小结（2 分钟）
教师：和学生一起回顾本课的写景顺序和语言特点。
学生：齐读第 4 段。

### 布置作业（2 分钟）
教师：布置作业。

## 板书设计
荷塘月色
朱自清
不宁静 → 求宁静 → 得宁静 → 失宁静
荷塘月色：叠词 比喻 通感
情景交融

## 作业布置
1. 背诵第 4、5 段。
2. 用通感写一段 200 字左右的景物描写。

## 教学反思
"""),
    "说课": ("说课稿示例.md", """# 说课：《荷塘月色》
类型：说课
学科：语文
年级：高一
时长：15 分钟

## 说教材
《荷塘月色》选自统编版高中语文必修上册第七单元，这个单元的主题是“自然情怀”，要求学生在阅读写景抒情散文时，品味语言，体会作者的情感。本文是朱自清的代表作，语言优美，情景交融，是学习写景散文的典范。

## 说学情
高一学生已经学过不少写景的文章，对比喻、拟人这些修辞比较熟悉，但对通感接触得少；另外，学生对 1927 年的时代背景比较陌生，不容易理解作者“颇不宁静”的心情。

## 说教学目标
1. 学生能说出本文的写景顺序，找出写荷叶、荷花、月光的句子。
2. 学生能分析叠词、比喻、通感的表达效果，并仿写一句。
3. 学生能结合写作背景，体会作者的复杂心情。

## 说教学重难点
重点：品味叠词、比喻、通感等语言的表达效果。
难点：理解作者“颇不宁静”的复杂心情和情景交融的写法。

## 说教法学法
教法上，我采用朗读法和问题引导法；学法上，学生通过圈点批注和小组合作探究来学习。

## 说教学过程
### 导入新课
我会先展示几张荷塘的图片，请学生说说想到了哪些写荷的诗句，以此激发兴趣，自然引入课题。

### 整体感知
接着播放配乐朗读，请学生圈画表示作者行踪的词语，梳理出作者“不宁静—求宁静—得宁静—失宁静”的情感线索。这样设计是为了帮助学生理清文章的脉络。

### 精读品味
这是本课的重点环节。我会聚焦第 4、5 段，请学生找出叠词、比喻和通感的句子。以“缕缕清香，仿佛远处高楼上渺茫的歌声似的”为例，我会引导学生思考：香味是闻到的，歌声是听到的，作者为什么把它们放在一起？通过小组讨论和代表发言，学生会发现通感能把感觉写得更具体、更细腻，从而突破重点。

### 拓展仿写
然后我会出示校园夜景的图片，请学生用通感手法仿写一句，同桌互评，做到学以致用。

### 课堂小结与作业
最后师生一起回顾本课，作业是背诵第 4、5 段，并写一段 200 字左右的景物描写。

## 说板书设计
荷塘月色
不宁静 → 求宁静 → 得宁静 → 失宁静
叠词 比喻 通感
情景交融

我的板书简洁明了，体现了本文的情感线索和语言特点，便于学生理解和记忆。
"""),
    "试讲": ("试讲稿示例.md", """# 试讲：认识分数
类型：试讲
学科：数学
年级：三年级
时长：10 分钟

## 教学过程
### 导入（1 分钟）
上课！同学们好，请坐。同学们，老师这里有 4 个苹果，要平均分给 2 个小朋友，每人分几个呢？对，每人 2 个。那如果只有 1 个苹果，要平均分给 2 个小朋友呢？每人分多少？有的同学说“一半”，说得真好！那“一半”用一个数怎么表示呢？今天我们就来认识一个新朋友——分数。【板书：认识分数】

### 新授（5 分钟）
请同学们拿出一张圆形纸片，把它对折，再打开，你发现了什么？对，它被平均分为 2 份。其中的 1 份，就是这个圆的二分之一。【板书：½ 读作二分之一】
谁来说一说，二分之一里面，2 表示什么，1 表示什么？请你来。你说 2 表示平均分为 2 份，1 表示取了其中的 1 份，说得非常准确！
那么分数线表示什么呢？对，表示“平均分”。

### 练习（3 分钟）
接下来我们来做个小练习。请看大屏幕，哪些图形的涂色部分可以用二分之一表示？请同学们先独立思考，再和同桌说一说。好，谁来说？你选的是第一个和第三个，为什么第二个不行呢？对，因为它不是平均分的。

### 小结（1 分钟）
这节课你有什么收获？同学们都说得很好。今天我们认识了分数，知道了分数要“平均分”。课后请同学们找一找生活中的二分之一。下课！

## 板书设计
认识分数
½ 读作：二分之一
分母：平均分的份数
分子：取的份数
分数线：平均分
"""),
}

BOARD_STYLES = {"黑板": ("#2F4A3A", "#F5F3E8", "#F4D35E", "#7FA88A"), "白板": ("#FFFFFF", "#1F1F1F", "#C8102E", "#9BB7D4")}


def cmd_sample(a):
    if a.kind not in SAMPLES:
        raise hk.UserError(f"示例有：{'、'.join(SAMPLES)}")
    name, txt = SAMPLES[a.kind]
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path(name))
    out.write_text(txt, encoding="utf-8")
    print(f"示例：{out}")
    tips = {"教案": "# 课题；开头写 学科、年级、课时；## 分段（教学目标、教学重点、教学难点、教学过程、板书设计、作业布置）；"
                  "教学过程里 ### 环节名（几分钟），下面「教师：」「学生：」「设计意图：」各一行。",
            "说课": "开头写 类型：说课、时长；## 说教材、说学情、说教学目标、说教学重难点、说教法学法、说教学过程、说板书设计；"
                  "整篇是要说出口的话。",
            "试讲": "开头写 类型：试讲、时长；## 教学过程 下面 ### 环节（几分钟），写成上课时说的原话；"
                  "【板书：……】是写板书的提示，不算字数。"}
    print("格式：" + tips[a.kind])
    if a.kind != "教案":
        print(f"示例是缩写版，只够讲两三分钟；正式稿按每分钟 {L.CPM[a.kind]} 字写，15 分钟约 {15 * L.CPM[a.kind]} 字")
    return 0


def load(a):
    f = hk.need_file(a.file, ".txt", ".md", ".docx")
    return f, L.parse(hk.read_text(f), getattr(a, "kind", None))


def show(issues):
    for lv, msg, tip in issues:
        print(f"{lv} {msg}" + (f"：{tip}" if tip else ""))
    return [x for x in issues if x[0] == "✘"]


def brief(d, a):
    total, src = L.total_minutes(d, a.minutes)
    head = f"{d.kind}《{d.title or '（没写课题）'}》"
    meta = "，".join(f"{k} {v}" for k, v in d.meta.items() if k in ("学科", "年级", "课时", "时长") and v)
    print(head + (f"（{meta}）" if meta else ""))
    secs = [n for k, n, _ in d.sections]
    print(f"{len(secs)} 个部分：{'、'.join(secs)}")
    if d.steps:
        st = "、".join(f"{s.name}{f' {s.mins:g}分' if s.mins is not None else ''}" for s in d.steps)
        known = sum(s.mins for s in d.steps if s.mins is not None)
        print(f"教学过程 {len(d.steps)} 个环节：{st}" + (f"；合计 {known:g} 分钟，时长 {total:g} 分钟（{src}）" if known else ""))
    if d.kind in ("说课", "试讲"):
        n = L.spoken("\n".join(ln for _, _, l in d.sections for ln in l))
        print(f"讲的字数约 {n}，按每分钟 {L.CPM[d.kind]} 字约 {n / L.CPM[d.kind]:.1f} 分钟（限时 {total:g} 分钟）")


def cmd_check(a):
    _, d = load(a)
    brief(d, a)
    issues = L.check(d, a.minutes)
    if not issues:
        print("没发现问题。")
        return 0
    bad = show(issues)
    print(f"\n{len(bad)} 个要改，{len(issues) - len(bad)} 个提醒。")
    return 1 if bad else 0


def cmd_time(a):
    _, d = load(a)
    if d.kind == "教案" and not a.kind:
        d.kind = "说课"
    cpm = a.cpm or L.CPM[d.kind]
    total, src = L.total_minutes(d, a.minutes)
    print(f"按每分钟 {cpm} 字（{'正常语速' if cpm <= 230 else '偏快'}；{L.CPM['说课']} 字左右比较从容）")
    acc = 0
    allw = 0
    for key, name, lines in d.sections:
        if key == "教学过程" and d.steps:
            for s in d.steps:
                n = L.spoken("\n".join(s.raw))
                acc += n / cpm
                allw += n
                print(f"  {name} · {s.name:<10} {n:>5} 字  {n / cpm:>4.1f} 分钟  累计 {acc:>4.1f}"
                      + (f"（写的 {s.mins:g} 分钟）" if s.mins is not None else ""))
            continue
        n = L.spoken("\n".join(lines))
        acc += n / cpm
        allw += n
        print(f"  {name:<14} {n:>5} 字  {n / cpm:>4.1f} 分钟  累计 {acc:>4.1f}")
    print(f"合计 {allw} 字，约 {allw / cpm:.1f} 分钟；限时 {total:g} 分钟（{src}）")
    if allw / cpm > total:
        print(f"超了 {allw / cpm - total:.1f} 分钟，要删约 {int(allw - total * cpm)} 字")
    elif allw / cpm < total * .8:
        print(f"还差 {total - allw / cpm:.1f} 分钟，可以补约 {int(total * cpm - allw)} 字（多半补在教学过程）")
    return 0


# ---------- Word ----------

def _font(run, size=None, bold=None, name="宋体", color=None):
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor
    run.font.name = name
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), name)
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if color:
        run.font.color.rgb = RGBColor.from_string(color)


def _para(doc_or_cell, text, size=12, bold=False, align=None, name="宋体", space=None, color=None):
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt
    p = doc_or_cell.add_paragraph()
    if align == "c":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    parts = re.split(r"(【[^】]*】)", text)
    for s in parts:
        if not s:
            continue
        r = p.add_run(s)
        cue = s.startswith("【")
        _font(r, size, bold, name, "C00000" if cue else color)
    if space is not None:
        p.paragraph_format.line_spacing = space
    p.paragraph_format.space_after = Pt(2)
    return p


def _cell(c, text, size=10.5, bold=False, align=None):
    c.text = ""
    lines = text.split("\n") if text else [""]
    first = True
    for ln in lines:
        p = c.paragraphs[0] if first else c.add_paragraph()
        first = False
        if align == "c":
            from docx.enum.text import WD_ALIGN_PARAGRAPH
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(ln)
        _font(r, size, bold)


def _shade(c, hexcolor):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    tc = c._tc.get_or_add_tcPr()
    sh = OxmlElement("w:shd")
    sh.set(qn("w:val"), "clear")
    sh.set(qn("w:color"), "auto")
    sh.set(qn("w:fill"), hexcolor)
    tc.append(sh)


def _widths(t, ws):
    t.autofit = False
    for j, w in enumerate(ws):
        t.columns[j].width = w
        for c in t.columns[j].cells:
            c.width = w


def _gap(doc):
    from docx.shared import Pt
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(0)
    for r in p.runs:
        r.font.size = Pt(4)


def _clean(lines):
    return "\n".join(re.sub(r"^[-*•]\s+", "", x) for x in lines if x.strip() and not x.startswith("#")).strip()


def _new_doc(landscape=False):
    from docx import Document
    from docx.enum.section import WD_ORIENT
    from docx.shared import Cm
    doc = Document()
    sec = doc.sections[0]
    if landscape:
        sec.orientation = WD_ORIENT.LANDSCAPE
        sec.page_width, sec.page_height = sec.page_height, sec.page_width
    for side in ("left_margin", "right_margin"):
        setattr(sec, side, Cm(2))
    sec.top_margin = sec.bottom_margin = Cm(2)
    return doc


def lesson_table_doc(d, path):
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.shared import Cm
    doc = _new_doc()
    _para(doc, (d.title or "教案"), 18, True, "c", "黑体")
    _para(doc, "教　案", 12, False, "c")
    info = [("课题", d.title), ("学科", d.meta.get("学科", "")), ("年级", d.meta.get("年级", "")),
            ("课时", d.meta.get("课时", "") or d.meta.get("时长", "")), ("课型", d.meta.get("课型", "")),
            ("执教", d.meta.get("执教") or d.meta.get("授课人", "")), ("教材", d.meta.get("教材", "")),
            ("日期", d.meta.get("日期", ""))]
    t = doc.add_table(rows=4, cols=4)
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, (k, v) in enumerate(info):
        r, c = divmod(i, 2)
        _cell(t.cell(r, c * 2), k, 10.5, True, "c")
        _shade(t.cell(r, c * 2), "EDEDED")
        _cell(t.cell(r, c * 2 + 1), v or "")
    _widths(t, [Cm(2.6), Cm(5.9), Cm(2.6), Cm(5.9)])
    _gap(doc)
    zd, nd = L.split_kd(d)
    rows = [("教学目标", d.sec_text("教学目标")), ("教学重点", zd), ("教学难点", nd),
            ("学情分析", d.sec_text("学情分析")), ("教材分析", d.sec_text("教材分析")),
            ("教学方法", d.sec_text("教学方法")), ("教学准备", d.sec_text("教学准备"))]
    rows = [(k, v) for k, v in rows if v or k in ("教学目标", "教学重点", "教学难点")]
    t2 = doc.add_table(rows=len(rows), cols=2)
    t2.style = "Table Grid"
    for i, (k, v) in enumerate(rows):
        _cell(t2.cell(i, 0), k, 10.5, True, "c")
        _shade(t2.cell(i, 0), "EDEDED")
        _cell(t2.cell(i, 1), _clean(v.splitlines()))
    _widths(t2, [Cm(2.6), Cm(14.4)])
    _para(doc, "")
    _para(doc, "教学过程", 14, True, "c", "黑体")
    if d.steps:
        t3 = doc.add_table(rows=1, cols=5)
        t3.style = "Table Grid"
        widths = [Cm(2.3), Cm(1.8), Cm(5.2), Cm(4.4), Cm(3.3)]
        for j, h in enumerate(("教学环节", "时间", "教师活动", "学生活动", "设计意图")):
            _cell(t3.rows[0].cells[j], h, 10.5, True, "c")
            _shade(t3.rows[0].cells[j], "D9E2F3")
        for s in d.steps:
            cs = t3.add_row().cells
            _cell(cs[0], s.name, 10.5, True, "c")
            _cell(cs[1], f"{s.mins:g} 分钟" if s.mins is not None else "", 10, False, "c")
            _cell(cs[2], "\n".join(s.cols["教师"]))
            _cell(cs[3], "\n".join(s.cols["学生"]))
            _cell(cs[4], "\n".join(s.cols["意图"]), 10)
        _widths(t3, widths)
        _mark_header(t3.rows[0])
    else:
        _para(doc, d.sec_text("教学过程") or "（没写）")
    for key, label in (("板书设计", "板书设计"), ("作业布置", "作业布置"), ("教学反思", "教学反思")):
        txt = d.sec_text(key)
        _gap(doc)
        t4 = doc.add_table(rows=1, cols=2)
        t4.style = "Table Grid"
        _cell(t4.cell(0, 0), label, 10.5, True, "c")
        _shade(t4.cell(0, 0), "EDEDED")
        body = "\n".join(x for x in (d.sec(key) or []) if x.strip()) if key == "板书设计" else _clean(txt.splitlines())
        _cell(t4.cell(0, 1), body or ("\n\n\n" if key == "教学反思" else ""), 10.5, False, "c" if key == "板书设计" else None)
        _widths(t4, [Cm(2.6), Cm(14.4)])
    other = [(n, l) for k, n, l in d.sections if k is None]
    for n, lines in other:
        _para(doc, n, 12, True, None, "黑体")
        for ln in lines:
            if ln.strip():
                _para(doc, ln)
    doc.save(path)


def _mark_header(row):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    trpr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader")
    el.set(qn("w:val"), "true")
    trpr.append(el)


def script_doc(d, path, big=False, cpm=None):
    doc = _new_doc()
    cpm = cpm or L.CPM[d.kind]
    size = 18 if big else 12
    space = 1.6 if big else 1.4
    total, _ = L.total_minutes(d, None)
    _para(doc, f"{d.kind}稿：{d.title}" if d.kind != "教案" else d.title, 20 if big else 16, True, "c", "黑体")
    meta = "　".join(f"{k}：{v}" for k, v in d.meta.items() if k in ("学科", "年级", "教材", "时长", "执教", "授课人") and v)
    if meta:
        _para(doc, meta, 11, False, "c", color="595959")
    acc = 0.0
    for key, name, lines in d.sections:
        n = L.spoken("\n".join(lines))
        if key == "教学过程" and d.steps:
            _para(doc, name, size + 2, True, None, "黑体", space)
            body = []
            for ln in lines:
                if ln.startswith("#"):
                    nm, mins = L.minutes_of(re.sub(r"^#+\s*", "", ln))
                    s = next((x for x in d.steps if x.name == nm), None)
                    e = L.spoken("\n".join(s.raw)) / cpm if s else 0
                    acc += e
                    _para(doc, f"{nm}" + (f"（写 {mins:g} 分）" if mins is not None else "") + f"　约 {e:.1f} 分，到这里 {acc:.1f} 分",
                          size, True, None, "黑体", space, "1F4E79")
                elif ln.strip():
                    _para(doc, ln, size, False, None, "宋体", space)
            continue
        acc += n / cpm
        tag = f"　约 {n / cpm:.1f} 分，到这里 {acc:.1f} 分" if n else ""
        _para(doc, name + tag, size + 2, True, None, "黑体", space)
        for ln in lines:
            if ln.strip():
                _para(doc, ln, size, False, None, "宋体", space)
    _para(doc, "")
    _para(doc, f"全文约 {L.spoken(chr(10).join(x for _, _, l in d.sections for x in l))} 字，按每分钟 {cpm} 字约 {acc:.1f} 分钟；"
               f"限时 {total:g} 分钟。红色【】是动作和板书提示，不用念。", 10, False, None, color="7F7F7F")
    doc.save(path)


def cmd_word(a):
    f, d = load(a)
    stem = Path(a.out).stem if a.out else f"{d.title or f.stem}-{d.kind}"
    p = Path(a.out).expanduser() if a.out else Path(stem)
    out = hk.new_path(p.with_suffix(".docx"))
    if d.kind == "教案" and not a.script:
        lesson_table_doc(d, out)
        print(f"表格式教案：{out}（基本信息、目标重难点、教学过程五列表：环节、时间、教师活动、学生活动、设计意图）")
    else:
        script_doc(d, out, False, a.cpm)
        print(f"{d.kind}稿：{out}（每段标了大约讲几分钟、讲到这里累计几分钟）")
        if a.big:
            big = hk.new_path(out.with_name(out.stem + "-大字版.docx"))
            script_doc(d, big, True, a.cpm)
            print(f"大字版（背稿、对着练）：{big}")
    issues = L.check(d, a.minutes)
    if issues:
        print("")
        bad = show(issues)
        if bad:
            print(f"\n{len(bad)} 个要改，Word 已经按现在的内容出了")
    return 0


# ---------- 板书 ----------

def font_path(bold, custom):
    if custom:
        if not os.path.exists(custom):
            raise hk.UserError(f"字体文件不存在：{custom}")
        return custom, 0
    win = os.environ.get("WINDIR", r"C:\Windows") + "\\Fonts\\"
    cands = ([("/System/Library/Fonts/STHeiti Medium.ttc", 0), ("/System/Library/Fonts/Hiragino Sans GB.ttc", 2),
              (win + "msyhbd.ttc", 0), (win + "simhei.ttf", 0)] if bold else
             [("/System/Library/Fonts/Supplemental/Kaiti.ttc", 0), ("/System/Library/Fonts/STHeiti Light.ttc", 0),
              ("/System/Library/Fonts/Hiragino Sans GB.ttc", 0), (win + "simkai.ttf", 0), (win + "msyh.ttc", 0),
              (win + "simhei.ttf", 0)])
    cands += [("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", 2), ("/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc", 2),
              ("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", 0)]
    for p, i in cands:
        if os.path.exists(p):
            return p, i
    raise hk.UserError("电脑上没找到中文字体，用 --font 指定一个 .ttf / .ttc / .otf 字体文件")


def board_png(lines, path, style, custom=None):
    from PIL import Image, ImageDraw, ImageFont
    bg, fg, hi, line = BOARD_STYLES[style]
    lines = [x.rstrip() for x in lines]
    while lines and not lines[0].strip():
        lines.pop(0)
    while lines and not lines[-1].strip():
        lines.pop()
    if not lines:
        raise hk.UserError("没有板书内容：写在「## 板书设计」下面，一行一行写；第一行是课题")
    W = 2400
    m = 120
    title = lines[0].strip()
    body = lines[1:]
    tp, ti = font_path(True, custom)
    bp, bi = font_path(False, custom)
    size = 64
    while size > 30:
        fb = ImageFont.truetype(bp, size, index=bi)
        if all(fb.getlength(x.replace("\t", "    ")) <= W - 2 * m for x in body):
            break
        size -= 4
    fb = ImageFont.truetype(bp, size, index=bi)
    ft = ImageFont.truetype(tp, int(size * 1.5), index=ti)
    lh = size * 1.7
    H = int(m + size * 1.5 * 1.6 + 40 + max(1, len(body)) * lh + m)
    H = max(H, int(W * 0.42))
    img = Image.new("RGB", (W, H), bg)
    d = ImageDraw.Draw(img)
    if style == "黑板":
        d.rectangle([0, 0, W - 1, H - 1], outline="#6B4F2A", width=28)
        d.rectangle([28, H - 60, W - 28, H - 28], fill="#5A4022")
    else:
        d.rectangle([0, 0, W - 1, H - 1], outline="#B0B0B0", width=12)
    y = m + size * 1.5
    d.text((W / 2, y), title, font=ft, fill=hi, anchor="ms")
    y += 40 + size * 0.6
    d.line([(W / 2 - ft.getlength(title) / 2, y - size * 0.3), (W / 2 + ft.getlength(title) / 2, y - size * 0.3)],
           fill=line, width=4)
    indented = any(x.startswith((" ", "\t")) for x in body)
    for ln in body:
        y += lh
        if not ln.strip():
            continue
        s = ln.replace("\t", "    ")
        ind = len(s) - len(s.lstrip(" "))
        s = s.strip()
        key = re.match(r"^\*\*(.+)\*\*$", s) or re.match(r"^【(.+)】$", s)
        col = hi if key else fg
        s = key[1] if key else s
        if indented or len(body) > 6:
            d.text((m + 60 + ind / 4 * size, y), s, font=fb, fill=col, anchor="ls")
        else:
            d.text((W / 2, y), s, font=fb, fill=col, anchor="ms")
    img.save(path, dpi=(200, 200))
    return W, H


def cmd_board(a):
    f = hk.need_file(a.file, ".txt", ".md", ".docx")
    text = hk.read_text(f)
    d = None
    if re.search(r"^##\s", L.normalize(text), re.M):
        try:
            d = L.parse(text)
        except hk.UserError:
            d = None
    if d and d.sec("板书设计") is None and not any(k for k, _, _ in d.sections):
        d = None
    if d:
        lines = d.sec("板书设计")
        if not lines:
            raise hk.UserError("文件里没有「## 板书设计」这一段")
        lines = [x for x in lines if not re.match(r"^(我的)?(这样的)?板书", x)]
        if lines and d.title and lines[0].strip() != d.title and not a.no_title:
            lines = [d.title] + lines
    else:
        lines = text.splitlines()
    out = hk.new_path((Path(a.out).expanduser() if a.out else Path(f"{f.stem}-板书")).with_suffix(".png"))
    W, H = board_png(lines, out, a.style, a.font)
    print(f"板书设计图：{out}（{W}×{H}，{a.style}）；第一行当标题，**加粗** 或【】括起来的一行用强调色，缩进的往里排")
    return 0


def doctor():
    import docx
    import PIL
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}，Pillow {PIL.__version__}")
    for b in (True, False):
        try:
            print(f"{'标题' if b else '正文'}字体：{font_path(b, None)[0]}")
        except hk.UserError as e:
            print(e)
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="lesson.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="示例：教案、说课、试讲")
    c.add_argument("kind", nargs="?", default="教案")
    c.add_argument("--out")
    for name, hp in (("check", "核对"), ("time", "每段讲多久"), ("word", "出 Word")):
        c = s.add_parser(name, help=hp)
        c.add_argument("file")
        c.add_argument("--kind", choices=L.KINDS, help="不写就按文件开头「类型：」判断")
        c.add_argument("--minutes", type=float, help="限时 / 课时多少分钟")
        if name in ("time", "word"):
            c.add_argument("--cpm", type=int, help="每分钟多少字，默认说课 220、试讲 200")
        if name == "word":
            c.add_argument("--out")
            c.add_argument("--big", action="store_true", help="另出一份大字版讲稿")
            c.add_argument("--script", action="store_true", help="教案也出成文字稿（不出表格）")
    c = s.add_parser("board", help="板书设计图")
    c.add_argument("file")
    c.add_argument("--style", default="黑板", choices=list(BOARD_STYLES))
    c.add_argument("--font")
    c.add_argument("--out")
    c.add_argument("--no-title", action="store_true")
    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "time": cmd_time, "word": cmd_word, "board": cmd_board}, argv)


if __name__ == "__main__":
    sys.exit(main())
