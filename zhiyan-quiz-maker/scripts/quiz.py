"""出题·组卷：题库 md / Excel → 核对 → Word 试卷、答案解析、答题卡；A/B 卷打乱；从大题库抽题。本机运行，免费。"""
from __future__ import annotations

import argparse
import csv
import random
import re
import sys
from pathlib import Path

import hk_route as hk

CN = "一二三四五六七八九十"
KINDS = [("多选", "多选"), ("不定项", "多选"), ("单选", "单选"), ("选择", "单选"), ("判断", "判断"), ("是非", "判断"),
         ("填空", "填空")]
OBJ = ("单选", "多选", "判断")
TRUE, FALSE = {"对", "√", "正确", "T", "TRUE", "是", "✓", "Y"}, {"错", "×", "错误", "F", "FALSE", "否", "✗", "N", "X"}
BLANK = re.compile(r"_{3,}|＿{2,}|（\s*）|\(\s*\)")
OPT = re.compile(r"^([A-H])[\.．、:：)）]\s*(.*)$")
NOSHUF = re.compile(r"以上|都(对|不对|正确|错误|不是|是)|均(正确|错误|不)|全部|皆")


def kind_of(title):
    for k, v in KINDS:
        if k in title:
            return v
    return "主观"


def cn(i):
    return CN[i] if i < 10 else str(i + 1)


class Q:
    def __init__(self, kind, line):
        self.kind, self.line = kind, line
        self.stem, self.opts, self.answer, self.expl, self.score, self.img = [], [], "", "", None, []

    @property
    def text(self):
        return "\n".join(self.stem).strip()

    def blanks(self):
        return len(BLANK.findall(self.text))

    def answers(self):
        return [x.strip() for x in re.split(r"[；;|]", self.answer) if x.strip()]


class Sec:
    def __init__(self, title, line):
        self.title, self.line, self.kind = title, line, kind_of(title)
        m = re.search(r"每(小)?(题|空)\s*(\d+(?:\.\d+)?)\s*分", title)
        self.each = float(m[3]) if m else None
        self.per_blank = bool(m and m[2] == "空")
        self.name = re.sub(r"^[一二三四五六七八九十\d]+[、.．]\s*", "", re.sub(r"[（(].*?[)）]|每(小)?(题|空).*$", "", title)).strip() or title
        self.qs: list[Q] = []

    def qscore(self, q):
        if q.score is not None:
            return q.score
        if self.each is None:
            return None
        return self.each * max(1, q.blanks()) if self.per_blank else self.each


class Bank:
    def __init__(self):
        self.meta, self.secs = {}, []

    def all(self):
        return [q for s in self.secs for q in s.qs]

    def total(self):
        return sum(s.qscore(q) or 0 for s in self.secs for q in s.qs)


def fmt(x):
    return str(int(x)) if float(x).is_integer() else f"{x:g}"


# ---------------------------------------------------------------- 读题库


def parse_md(f):
    b, sec, q, field = Bank(), None, None, None
    for no, raw in enumerate(hk.read_text(f).splitlines(), 1):
        line = raw.rstrip()
        s = line.strip()
        if s.startswith("# "):
            b.meta["标题"] = re.sub(r"^#\s*(试卷[:：])?\s*", "", s)
            continue
        m = re.match(r"^(科目|时间|总分|年级|说明|学校)[:：]\s*(.+)$", s)
        if m and sec is None:
            b.meta[m[1]] = m[2].strip()
            continue
        if s.startswith("## "):
            sec = Sec(s[3:].strip(), no)
            b.secs.append(sec)
            q = field = None
            continue
        if sec is None:
            continue
        m = re.match(r"^(\d+)[\.．、]\s*(.*)$", s)
        if m and (q is None or field in ("答案", "解析") or q.answer):
            q = Q(sec.kind, no)
            sec.qs.append(q)
            field = None
            body = m[2]
            sm = re.search(r"[（(]\s*(\d+(?:\.\d+)?)\s*分\s*[)）]\s*$", body) or re.match(r"^[（(]\s*(\d+(?:\.\d+)?)\s*分\s*[)）]", body)
            if sm:
                q.score = float(sm[1])
                body = body.replace(sm[0], "").strip()
            q.stem.append(body)
            continue
        if q is None:
            continue
        m = re.match(r"^(答案|参考答案|评分要点|评分标准|解析|分值)[:：]\s*(.*)$", s)
        if m:
            key = {"参考答案": "答案", "评分要点": "解析", "评分标准": "解析"}.get(m[1], m[1])
            if key == "分值":
                try:
                    q.score = float(re.sub(r"分$", "", m[2].strip()))
                except ValueError:
                    raise hk.UserError(f"第 {no} 行分值写成数字：分值：5") from None
                continue
            if key == "答案":
                q.answer = (q.answer + "\n" + m[2]).strip() if q.answer else m[2].strip()
            else:
                q.expl = (q.expl + "\n" + m[2]).strip() if q.expl else m[2].strip()
            field = key
            continue
        mi = re.match(r"^!\[[^\]]*\]\(([^)]+)\)$", s)
        if mi and field is None:
            q.img.append((f.parent / mi[1]).expanduser())
            continue
        mo = OPT.match(s)
        if mo and field is None and q.kind in ("单选", "多选"):
            q.opts.append([mo[1], mo[2].strip()])
            continue
        if field == "答案":
            q.answer += "\n" + s if s else ""
        elif field == "解析":
            q.expl += "\n" + s if s else ""
        elif not q.opts:
            q.stem.append(line)
        elif s:
            q.opts[-1][1] += " " + s
    for s in b.secs:
        for q in s.qs:
            q.answer, q.expl = q.answer.strip(), q.expl.strip()
    return b


def parse_table(f):
    if f.suffix.lower() in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        ws = load_workbook(f, read_only=True, data_only=True).worksheets[0]
        rows = [["" if v is None else str(v).strip() for v in r] for r in ws.iter_rows(values_only=True)]
    else:
        rows = [[c.strip() for c in r] for r in csv.reader(hk.read_text(f).splitlines())]
    rows = [r for r in rows if any(r)]
    if len(rows) < 2:
        raise hk.UserError("表里没有题：第一行写表头（题型、题目、A、B、C、D、答案、解析、分值），下面一行一道题")
    head = [re.sub(r"\s", "", h) for h in rows[0]]

    def find(*names):
        for i, h in enumerate(head):
            if h in names:
                return i
        for i, h in enumerate(head):
            if any(n in h for n in names):
                return i
        return None
    ik, iq, ia, ie, isc = find("题型", "类型"), find("题目", "题干", "试题", "问题"), find("答案", "正确答案", "参考答案"), find("解析", "答案解析"), find("分值", "分数")
    if iq is None or ia is None:
        raise hk.UserError(f"表头要有「题目」和「答案」两列，现在是：{'、'.join(h for h in head if h)}")
    io = {}
    for i, h in enumerate(head):
        m = re.fullmatch(r"(选项)?([A-H])", h, re.I)
        if m:
            io[m[2].upper()] = i
    b, secs = Bank(), {}
    get = (lambda r, i: r[i] if i is not None and i < len(r) else "")
    for no, r in enumerate(rows[1:], 2):
        if not get(r, iq):
            continue
        opts = [[k, get(r, i)] for k, i in sorted(io.items()) if get(r, i)]
        t = get(r, ik) or ("单选" if opts else "主观")
        kd = kind_of(t)
        if kd == "主观" and opts:
            kd = "多选" if len(re.sub(r"[^A-H]", "", get(r, ia).upper())) > 1 else "单选"
        title = (t if t.endswith("题") else t + "题") if kd == "主观" else {"单选": "单选题", "多选": "多选题", "判断": "判断题", "填空": "填空题"}[kd]
        if title not in secs:
            secs[title] = Sec(title, no)
            b.secs.append(secs[title])
        q = Q(kd, no)
        q.stem, q.opts, q.answer, q.expl = [get(r, iq)], opts, get(r, ia), get(r, ie)
        if get(r, isc):
            try:
                q.score = float(get(r, isc))
            except ValueError:
                pass
        secs[title].qs.append(q)
    order = ["单选", "多选", "判断", "填空", "主观"]
    b.secs.sort(key=lambda s: order.index(s.kind))
    return b


def load(path):
    f = hk.need_file(path, ".md", ".txt", ".xlsx", ".xlsm", ".csv", ".docx")
    b = parse_table(f) if f.suffix.lower() in (".xlsx", ".xlsm", ".csv") else parse_md(f)
    if not b.all():
        raise hk.UserError("没读到题：大题用「## 一、单选题（每题 3 分）」开头，每道题「1. 题干」，下面写选项和「答案：」（template 命令有样例）")
    b.file = f
    return b


# ---------------------------------------------------------------- 核对


def norm_tf(a):
    a = a.strip().upper().rstrip("。.")
    return "对" if a in TRUE else "错" if a in FALSE else None


def check(b):
    err, warn = [], []
    seen = {}
    for si, s in enumerate(b.secs):
        if not s.qs:
            warn.append(f"「{s.title}」下面没有题")
        for qi, q in enumerate(s.qs, 1):
            at = f"{s.name}第 {qi} 题（第 {q.line} 行）"
            if not q.text and not q.img:
                err.append(f"{at}：没有题干")
            if not q.answer:
                (err if q.kind != "主观" else warn).append(f"{at}：没写答案" + ("" if q.kind != "主观" else "（主观题至少写参考答案或评分要点）"))
            if q.answer.strip("。. ") in ("略", "见课本", "见教材", "无", "同上"):
                warn.append(f"{at}：答案写的是「{q.answer}」，阅卷老师拿到没法用，写出参考答案或评分要点")
            if s.qscore(q) is None:
                err.append(f"{at}：没有分值（大题标题写「每题 N 分」，或题目后面写「（10 分）」）")
            for p in q.img:
                if not p.is_file():
                    err.append(f"{at}：找不到图片 {p}")
            if q.kind in ("单选", "多选"):
                letters = [o[0] for o in q.opts]
                if len(q.opts) < 2:
                    err.append(f"{at}：选择题至少两个选项（每个选项一行：A. ……）")
                elif letters != [chr(65 + i) for i in range(len(letters))]:
                    err.append(f"{at}：选项字母不连续：{''.join(letters)}")
                if len({o[1] for o in q.opts}) < len(q.opts):
                    err.append(f"{at}：有两个选项内容一样")
                if any(not o[1] for o in q.opts):
                    err.append(f"{at}：有空选项")
                ans = re.sub(r"[\s,，、]", "", q.answer.upper())
                if q.answer and (not re.fullmatch(r"[A-H]+", ans) or len(set(ans)) != len(ans)):
                    err.append(f"{at}：答案写选项字母（{q.answer}）")
                elif q.answer:
                    bad = [c for c in ans if c not in letters]
                    if bad:
                        err.append(f"{at}：答案 {''.join(bad)} 不在选项里")
                    if q.kind == "单选" and len(ans) != 1:
                        err.append(f"{at}：单选题答案只能有一个（{ans}），是多选就放到多选题里")
                    if q.kind == "多选" and len(ans) == 1:
                        warn.append(f"{at}：多选题只有一个答案 {ans}，确认是不是这样")
                    q.answer = "".join(sorted(ans))
                if re.search(r"[（(]\s*[A-H]\s*[)）]", q.text):
                    err.append(f"{at}：题干括号里写了答案字母，学生卷会露答案")
            elif q.kind == "判断":
                if q.answer and norm_tf(q.answer) is None:
                    err.append(f"{at}：判断题答案写「对」或「错」（{q.answer}）")
            elif q.kind == "填空":
                nb, na = q.blanks(), len(q.answers())
                if nb == 0:
                    err.append(f"{at}：题干里没有空（用 ____ 或（ ）表示要填的地方）")
                elif q.answer and na != nb:
                    (err if s.per_blank else warn).append(f"{at}：{nb} 个空，答案有 {na} 个（多个空的答案用「；」隔开）")
            if q.answer and q.kind != "主观" and q.answer.replace(" ", "") in q.text.replace(" ", "") and len(q.answer) > 3:
                warn.append(f"{at}：答案原样出现在题干里，看看是不是露了答案")
            key = re.sub(r"[\s\W_]", "", q.text)[:60]
            if key and len(key) >= 6:
                if key in seen:
                    warn.append(f"{at}：和{seen[key]}题干一样")
                else:
                    seen[key] = at.split("（")[0]
        if s.kind == "单选" and len(s.qs) >= 6:
            from collections import Counter
            c = Counter(q.answer for q in s.qs if len(q.answer) == 1)
            n = sum(c.values())
            k = max((len(q.opts) for q in s.qs), default=4)
            top, cnt = c.most_common(1)[0] if c else ("", 0)
            if n and cnt / n > 0.45:
                warn.append(f"{s.name}：{n} 题里 {cnt} 题答案是 {top}，太集中，学生能猜；可以用 paper --shuffle-opts 打乱选项")
            miss = [chr(65 + i) for i in range(k) if chr(65 + i) not in c]
            if n >= 8 and miss:
                warn.append(f"{s.name}：没有一题答案是 {'、'.join(miss)}")
        if s.kind == "判断" and len(s.qs) >= 6:
            t = sum(norm_tf(q.answer) == "对" for q in s.qs)
            if t in (0, len(s.qs)) or abs(t / len(s.qs) - 0.5) > 0.3:
                warn.append(f"{s.name}：{len(s.qs)} 题里 {t} 题是「对」，对错比例太偏")
        if s.each is not None and s.qs:
            others = {q.score for q in s.qs if q.score is not None and q.score != s.each}
            if others and not s.per_blank:
                warn.append(f"{s.name}：标题写每题 {fmt(s.each)} 分，但有题单独写了 {'、'.join(fmt(x) for x in others)} 分")
    tot = b.total()
    if "总分" in b.meta:
        try:
            want = float(re.sub(r"[^\d.]", "", b.meta["总分"]))
            if abs(want - tot) > 1e-6:
                err.append(f"各题分值加起来 {fmt(tot)} 分，和写的总分 {fmt(want)} 分对不上")
        except ValueError:
            pass
    if any("$" in q.text or "\\frac" in q.text for q in b.all()):
        warn.append("题里有 LaTeX 公式（$…$），Word 里会原样显示：改成文字写法（x²、√2、½），或出卷后在 Word 里用公式编辑器补")
    return err, warn


def summary(b):
    rows = []
    for i, s in enumerate(b.secs):
        sc = sum(s.qscore(q) or 0 for q in s.qs)
        rows.append(f"  {cn(i)}、{s.name}：{len(s.qs)} 题，{fmt(sc)} 分")
    return rows


def need_ok(b):
    err, warn = check(b)
    if err:
        print("✘ 题库有问题，先改：")
        for e in err:
            print("  " + e)
        raise hk.UserError(f"{len(err)} 处要改，改完再出卷（check 命令可以单独核对）")
    for w in warn:
        print("⚠ " + w)


# ---------------------------------------------------------------- 打乱


def shuffled(b, seed, qorder=True, opts=True):
    import copy
    rnd = random.Random(seed)
    nb = copy.deepcopy(b)
    for s in nb.secs:
        if qorder:
            rnd.shuffle(s.qs)
        if not opts:
            continue
        for q in s.qs:
            if q.kind not in ("单选", "多选") or any(NOSHUF.search(o[1]) for o in q.opts):
                continue
            idx = list(range(len(q.opts)))
            rnd.shuffle(idx)
            old = [o[0] for o in q.opts]
            q.opts = [[chr(65 + i), q.opts[j][1]] for i, j in enumerate(idx)]
            mp = {old[j]: chr(65 + i) for i, j in enumerate(idx)}
            q.answer = "".join(sorted(mp[c] for c in q.answer))
            if q.expl:
                q.expl = re.sub(r"(?<![A-Za-z])([A-H])(?=\s*(项|选项|[\.．、:：错对正不]))",
                                lambda m: mp.get(m[1], m[1]), q.expl)
    return nb


# ---------------------------------------------------------------- Word


def doc_base(title_font=16):
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    d = Document()
    s = d.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.left_margin = s.right_margin = Cm(2)
    s.top_margin = s.bottom_margin = Cm(2)
    st = d.styles["Normal"]
    st.font.name, st.font.size = "Times New Roman", Pt(10.5)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    st.paragraph_format.space_after = Pt(0)
    st.paragraph_format.line_spacing = 1.35
    footer(d)
    return d


def footer(d):
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    p = d.sections[0].footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    def field(code):
        r = p.add_run()
        for t, txt in (("begin", None), (None, code), ("separate", None), (None, None), ("end", None)):
            if t:
                e = OxmlElement("w:fldChar")
                e.set(qn("w:fldCharType"), t)
                r._r.append(e)
            elif txt:
                e = OxmlElement("w:instrText")
                e.set(qn("xml:space"), "preserve")
                e.text = txt
                r._r.append(e)
            else:
                e = OxmlElement("w:t")
                e.text = "1"
                r._r.append(e)
    p.add_run("第 ")
    field("PAGE")
    p.add_run(" 页 共 ")
    field("NUMPAGES")
    p.add_run(" 页")


def para(d, text="", bold=False, size=None, align=None, font=None, indent=None, before=0, after=0):
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Pt
    p = d.add_paragraph()
    if text:
        r = p.add_run(text)
        r.bold = bold
        if size:
            r.font.size = Pt(size)
        if font:
            r.font.name = font
            r._r.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
    if align == "c":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before, pf.space_after = Pt(before), Pt(after)
    if indent is not None:
        pf.left_indent = Pt(indent)
    return p


def width(s):
    import unicodedata
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in s)


def cell_border(c, sz=6, edges=("top", "left", "bottom", "right")):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    tcPr = c._tc.get_or_add_tcPr()
    b = OxmlElement("w:tcBorders")
    for e in edges:
        x = OxmlElement(f"w:{e}")
        for k, v in (("w:val", "single"), ("w:sz", str(sz)), ("w:space", "0"), ("w:color", "000000")):
            x.set(qn(k), v)
        b.append(x)
    tcPr.append(b)


def table(d, rows, widths=None, size=10.5, center=True, heights=None):
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Cm, Pt
    t = d.add_table(rows=len(rows), cols=len(rows[0]))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, r in enumerate(rows):
        for j, v in enumerate(r):
            c = t.cell(i, j)
            c.text = str(v)
            cell_border(c)
            p = c.paragraphs[0]
            if center:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for rr in p.runs:
                rr.font.size = Pt(size)
            if widths:
                c.width = Cm(widths[j])
        if heights:
            t.rows[i].height = Cm(heights[i] if isinstance(heights, list) else heights)
    return t


def head_block(d, b, a, sub=""):
    title = a.title or b.meta.get("标题") or b.file.stem
    para(d, title + sub, bold=True, size=16, align="c", font="黑体", after=4)
    info = []
    if a.time or b.meta.get("时间"):
        t = str(a.time or b.meta.get("时间"))
        info.append(f"考试时间：{t}{'' if re.search(r'[^\d]', t) else ' 分钟'}")
    info.append(f"满分：{fmt(b.total())} 分")
    para(d, "　　".join(info), align="c", size=10.5, after=4)
    return title


def write_paper(b, a, path, sub=""):
    from docx.shared import Cm, Pt
    d = doc_base()
    head_block(d, b, a, sub)
    if not a.no_info:
        para(d, "学校________________  班级____________  姓名____________  考号________________", align="c", after=6)
    if not a.no_score and len(b.secs) > 1:
        heads = ["题号"] + [cn(i) for i in range(len(b.secs))] + ["总分"]
        table(d, [heads, ["得分"] + [""] * (len(heads) - 1)], heights=[0.7, 0.9])
        para(d, after=2)
    if b.meta.get("说明"):
        para(d, "注意事项：" + b.meta["说明"], size=10, after=4)
    n = 0
    for si, s in enumerate(b.secs):
        sc = [s.qscore(q) or 0 for q in s.qs]
        tot = sum(sc)
        if s.each is not None and len(set(sc)) == 1 and not s.per_blank:
            desc = f"本大题共 {len(s.qs)} 小题，每小题 {fmt(s.each)} 分，共 {fmt(tot)} 分"
        elif s.per_blank:
            desc = f"本大题共 {len(s.qs)} 小题，每空 {fmt(s.each)} 分，共 {fmt(tot)} 分"
        else:
            desc = f"本大题共 {len(s.qs)} 小题，共 {fmt(tot)} 分"
        if s.kind == "单选":
            desc += "。在每小题给出的选项中，只有一项是符合题目要求的"
        elif s.kind == "多选":
            desc += "。在每小题给出的选项中，有多项符合题目要求"
        elif s.kind == "判断":
            desc += "。正确的打「√」，错误的打「×」"
        para(d, f"{cn(si)}、{s.name}（{desc}）", bold=True, font="黑体", before=8, after=4)
        for q, qs in zip(s.qs, sc):
            n += 1
            stem = re.sub(r"_{3,}|＿{2,}", "＿" * 8, q.text) if q.kind == "填空" else q.text
            if q.kind in OBJ and not re.search(r"[（(]\s{0,6}[)）]\s*[。？?]?$", stem):
                stem = stem.rstrip() + "（　　）"
            if s.kind == "主观" and (s.each is None or q.score is not None):
                stem = f"（{fmt(qs)} 分）" + stem
            lines = stem.split("\n")
            p = para(d, f"{n}．{lines[0]}", before=3)
            p.paragraph_format.first_line_indent = Pt(-14)
            p.paragraph_format.left_indent = Pt(14)
            for ln in lines[1:]:
                para(d, ln, indent=14)
            for img in q.img:
                pi = para(d, indent=14)
                pi.add_run().add_picture(str(img), width=Cm(8))
            if q.opts:
                opts_layout(d, q.opts)
            if s.kind == "主观" and not a.compact:
                k = a.space if a.space else max(3, min(14, int(qs // 2) + 2))
                for _ in range(k):
                    para(d, "")
    d.save(str(path))
    return path


def opts_layout(d, opts):
    from docx.shared import Cm, Pt
    w = max(width(f"{k}．{v}") for k, v in opts)
    per = 4 if w <= 16 and len(opts) == 4 else 2 if w <= 36 else 1
    if len(opts) not in (2, 4, 6, 8) and per == 2:
        per = 1 if w > 24 else 2
    for i in range(0, len(opts), per):
        grp = opts[i:i + per]
        p = para(d, indent=14)
        step = 17 / per
        for j in range(1, per):
            p.paragraph_format.tab_stops.add_tab_stop(Cm(step * j))
        p.add_run("\t".join(f"{k}．{v}" for k, v in grp))
    return per


def answer_text(q):
    if q.kind == "判断":
        return "√" if norm_tf(q.answer) == "对" else "×"
    return q.answer


def write_key(b, a, path, sub=""):
    from docx.shared import Pt
    d = doc_base()
    head_block(d, b, a, sub + " 参考答案及解析")
    n = 0
    for si, s in enumerate(b.secs):
        para(d, f"{cn(si)}、{s.name}", bold=True, font="黑体", before=8, after=4)
        nums = list(range(n + 1, n + len(s.qs) + 1))
        if s.kind in OBJ:
            for i in range(0, len(s.qs), 10):
                part = list(zip(nums[i:i + 10], s.qs[i:i + 10]))
                table(d, [["题号"] + [str(k) for k, _ in part], ["答案"] + [answer_text(q) for _, q in part]], size=10)
            para(d, after=2)
        for k, q in zip(nums, s.qs):
            if s.kind in OBJ and not q.expl:
                continue
            p = para(d, before=2)
            r = p.add_run(f"{k}．")
            r.bold = True
            if s.kind not in OBJ:
                p.add_run(("【答案】" if s.kind == "填空" else "【参考答案】") + ("；".join(q.answers()) if s.kind == "填空" else q.answer.split("\n")[0]))
                for ln in q.answer.split("\n")[1:] if s.kind != "填空" else []:
                    para(d, ln, indent=14)
                if q.expl:
                    para(d, ("【评分要点】" if s.kind == "主观" else "【解析】") + q.expl.replace("\n", "\n　　"), indent=14)
            else:
                p.add_run(f"【答案】{answer_text(q)}　【解析】{q.expl}")
        n = nums[-1] if nums else n
    d.save(str(path))
    return path


def write_card(b, a, path, sub=""):
    from docx.shared import Cm, Pt
    d = doc_base()
    head_block(d, b, a, sub + " 答题卡")
    table(d, [["学校", "", "班级", ""], ["姓名", "", "考号", ""]], widths=[2, 6, 2, 6], heights=0.8)
    para(d, "注意：选择题用 2B 铅笔把选中的字母涂黑或打钩；其他题用黑色签字笔在指定区域作答，超出区域无效。", size=9, before=4, after=6)
    n = 0
    for si, s in enumerate(b.secs):
        para(d, f"{cn(si)}、{s.name}", bold=True, font="黑体", before=6, after=3)
        nums = list(range(n + 1, n + len(s.qs) + 1))
        if s.kind in ("单选", "多选", "判断"):
            cells = []
            for k, q in zip(nums, s.qs):
                ch = ["√", "×"] if s.kind == "判断" else [o[0] for o in q.opts]
                cells.append(f"{k:>2} " + " ".join(f"[{c}]" for c in ch))
            cols = 3 if max(len(c) for c in cells) > 20 else 4
            rows = [cells[i:i + cols] + [""] * (cols - len(cells[i:i + cols])) for i in range(0, len(cells), cols)]
            t = table(d, rows, size=10, center=False, heights=0.75)
            for r in t.rows:
                for c in r.cells:
                    for p in c.paragraphs:
                        for rr in p.runs:
                            rr.font.name = "Courier New"
        elif s.kind == "填空":
            rows = []
            for k, q in zip(nums, s.qs):
                nb = max(1, q.blanks())
                rows.append([f"{k}．" + "　".join("________________" for _ in range(nb))])
            t = table(d, rows, size=10.5, center=False, heights=0.9)
        else:
            for k, q in zip(nums, s.qs):
                sc = s.qscore(q) or 0
                h = a.card_cm or max(3.0, min(16.0, sc * 0.7))
                t = table(d, [[f"{k}．（{fmt(sc)} 分）"]], size=10.5, center=False, heights=h)
                from docx.enum.table import WD_ALIGN_VERTICAL
                t.cell(0, 0).vertical_alignment = WD_ALIGN_VERTICAL.TOP
                para(d, after=2)
        n = nums[-1] if nums else n
    d.save(str(path))
    return path


# ---------------------------------------------------------------- 命令


TEMPLATE = """# 七年级数学第一单元测试
科目：数学
时间：90
总分：40
说明：答案写在答题卡上，写在试卷上无效。

## 一、单选题（每题 3 分）
1. 下列各数中，最小的数是
A. -2
B. 0
C. 1
D. -1
答案：A
解析：负数小于 0，-2 < -1，所以最小的是 -2。

2. 如果水位上升 3 m 记作 +3 m，那么水位下降 2 m 记作
A. +2 m
B. -2 m
C. +5 m
D. -5 m
答案：B
解析：上升记为正，下降记为负。

## 二、多选题（每题 4 分）
1. 下列各数中，是整数的有
A. -3
B. 0.5
C. 0
D. 7
答案：ACD

## 三、判断题（每题 2 分）
1. 0 既不是正数，也不是负数。
答案：对

2. 绝对值等于它本身的数只有正数。
答案：错
解析：0 的绝对值也等于它本身。

## 四、填空题（每空 2 分）
1. -5 的相反数是 ____，绝对值是 ____。
答案：5；5

## 五、解答题
1. （10 分）计算：(-3) + 7 - (-5)，写出过程。
答案：
原式 = -3 + 7 + 5 = 9
评分要点：去括号正确 4 分，计算正确 4 分，结果 2 分。

2. （12 分）在数轴上标出 -2、0、3.5，并用「<」连接；再求这三个数的和。
答案：-2 < 0 < 3.5；和为 1.5
评分要点：数轴画对 3 分，三个点各 2 分，连接正确 1 分，求和 2 分。
"""


def cmd_template(a):
    out = Path(a.out).expanduser() if a.out else Path.cwd()
    f = hk.new_path(out / "题库样例.md")
    f.write_text(TEMPLATE, encoding="utf-8")
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "题库"
    ws.append(["题型", "题目", "A", "B", "C", "D", "答案", "解析", "分值"])
    ws.append(["单选", "下列各数中，最小的数是", "-2", "0", "1", "-1", "A", "负数小于 0", 3])
    ws.append(["判断", "0 既不是正数，也不是负数。", "", "", "", "", "对", "", 2])
    ws.append(["填空", "-5 的相反数是 ____。", "", "", "", "", "5", "", 2])
    ws.append(["解答", "计算：(-3) + 7 - (-5)", "", "", "", "", "9", "去括号 4 分，计算 4 分，结果 2 分", 10])
    for col, w in zip("ABCDEFGHI", (8, 40, 12, 12, 12, 12, 8, 30, 6)):
        ws.column_dimensions[col].width = w
    g = hk.new_path(out / "题库样例.xlsx")
    wb.save(g)
    print(f"md 样例：{f}\nExcel 样例：{g}\n两种都能直接用 check、paper 命令。")
    return 0


def cmd_check(a):
    b = load(a.file)
    err, warn = check(b)
    print(f"{b.file.name}：{len(b.secs)} 个大题，{len(b.all())} 道题，合计 {fmt(b.total())} 分")
    print("\n".join(summary(b)))
    for e in err:
        print("✘ " + e)
    for w in warn:
        print("⚠ " + w)
    if err:
        print(f"\n{len(err)} 处要改。")
        return 1
    print("\n✔ 题库格式没问题。" + ("（⚠ 是建议，看情况改）" if warn else ""))
    print("注意：程序只核对格式和答案能不能对上，题目本身对不对、答案算得对不对要逐题再做一遍。")
    return 0


def outdir(a, b):
    return Path(a.out).expanduser() if a.out else b.file.parent


def cmd_paper(a):
    b = load(a.file)
    need_ok(b)
    out = outdir(a, b)
    stem = re.sub(r"[\\/:*?\"<>|]", "", a.title or b.meta.get("标题") or b.file.stem)[:40]
    vers = [("", b)]
    if a.ab:
        seed = a.seed if a.seed is not None else random.randrange(10 ** 6)
        vers = [("（A卷）", shuffled(b, seed, True, True)), ("（B卷）", shuffled(b, seed + 1, True, True))]
        print(f"A、B 卷：题目顺序和选项都打乱了（随机种子 {seed}，同样的种子能重出同样的卷）")
    elif a.shuffle_q or a.shuffle_opts:
        seed = a.seed if a.seed is not None else random.randrange(10 ** 6)
        vers = [("", shuffled(b, seed, a.shuffle_q, a.shuffle_opts))]
        print(f"已打乱{'题目顺序' if a.shuffle_q else ''}{'和' if a.shuffle_q and a.shuffle_opts else ''}{'选项' if a.shuffle_opts else ''}（随机种子 {seed}）")
    made = []
    for tag, vb in vers:
        t = tag.strip("（）")
        made.append(write_paper(vb, a, hk.new_path(out / f"{stem}{t and '_' + t}_试卷.docx"), tag))
        made.append(write_key(vb, a, hk.new_path(out / f"{stem}{t and '_' + t}_答案.docx"), tag))
        if a.card:
            made.append(write_card(vb, a, hk.new_path(out / f"{stem}{t and '_' + t}_答题卡.docx"), tag))
    print("\n".join(summary(b)) + f"\n  合计 {fmt(b.total())} 分")
    print("已生成：")
    for f in made:
        print(f"  {f}")
    return 0


def cmd_pick(a):
    b = load(a.file)
    err, _ = check(b)
    if err:
        print("⚠ 题库里有 {} 处格式问题，抽到的题出卷前会再核对".format(len(err)))
    want = {}
    for part in re.split(r"[,，\s]+", a.take.strip()):
        m = re.fullmatch(r"(.+?)[=＝:：](\d+)", part)
        if not m:
            raise hk.UserError(f"--take 写成「单选=10,判断=5,解答=3」（{part}）")
        want[m[1]] = int(m[2])
    rnd = random.Random(a.seed)
    lines = [f"# {a.title or b.meta.get('标题', b.file.stem)}"]
    for k in ("科目", "时间"):
        if k in b.meta:
            lines.append(f"{k}：{b.meta[k]}")
    lines.append("")
    for name, n in want.items():
        secs = [s for s in b.secs if name in s.title or name == s.kind]
        if not secs:
            raise hk.UserError(f"题库里没有「{name}」，有：{'、'.join(s.name for s in b.secs)}")
        pool = [(s, q) for s in secs for q in s.qs]
        if n > len(pool):
            raise hk.UserError(f"「{name}」只有 {len(pool)} 题，抽不出 {n} 题")
        got = rnd.sample(pool, n)
        got.sort(key=lambda x: pool.index(x))
        s0 = secs[0]
        lines.append(f"## {re.sub(r'^[一二三四五六七八九十]+[、.．]', '', s0.title).strip()}")
        for i, (s, q) in enumerate(got, 1):
            sc = "" if s0.each is not None and q.score is None else f"（{fmt(s.qscore(q) or 0)} 分）"
            st = q.text.split("\n")
            lines.append(f"{i}. {sc}{st[0]}" if sc and s0.kind == "主观" else f"{i}. {st[0]}{sc}")
            lines += st[1:]
            lines += [f"![]({p})" for p in q.img]
            lines += [f"{k}. {v}" for k, v in q.opts]
            lines.append("答案：" + q.answer)
            if q.expl:
                lines.append(("评分要点：" if q.kind == "主观" else "解析：") + q.expl)
            lines.append("")
    f = hk.new_path(outdir(a, b) / f"{b.file.stem}_抽题.md")
    f.write_text("\n".join(lines), encoding="utf-8")
    nb = parse_md(f)
    print(f"抽好了：{f}\n" + "\n".join(summary(nb)) + f"\n  合计 {fmt(nb.total())} 分（随机种子 {a.seed}）")
    print("下一步：check 看一遍，再 paper 出卷。")
    return 0


def doctor():
    import docx  # noqa: F401
    import openpyxl  # noqa: F401
    print(f"Python {sys.version.split()[0]}；Word、Excel 组件：有")
    print("这个技能不联网、不用 Key，题库不上传。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="quiz.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("template", help="生成题库样例（md 和 Excel）")
    c.add_argument("--out")
    c = s.add_parser("check", help="核对题库")
    c.add_argument("file")
    c = s.add_parser("paper", help="出 Word 试卷和答案")
    c.add_argument("file")
    c.add_argument("--title")
    c.add_argument("--time", help="考试时间（分钟）")
    c.add_argument("--card", action="store_true", help="同时出答题卡")
    c.add_argument("--ab", action="store_true", help="出 A、B 两套（题序和选项打乱）")
    c.add_argument("--shuffle-q", action="store_true", help="打乱每个大题里的题目顺序")
    c.add_argument("--shuffle-opts", action="store_true", help="打乱选项（答案跟着变）")
    c.add_argument("--seed", type=int)
    c.add_argument("--no-info", action="store_true", help="不要学校、班级、姓名那一行")
    c.add_argument("--no-score", action="store_true", help="不要得分栏")
    c.add_argument("--compact", action="store_true", help="主观题不留作答空行（练习题、讲义用）")
    c.add_argument("--space", type=int, help="主观题每题留几行（默认按分值）")
    c.add_argument("--card-cm", type=float, help="答题卡主观题每题框高（厘米）")
    c.add_argument("--out")
    c = s.add_parser("pick", help="从大题库按题型随机抽题")
    c.add_argument("file")
    c.add_argument("--take", required=True, help="单选=10,判断=5,解答=3")
    c.add_argument("--seed", type=int, default=1)
    c.add_argument("--title")
    c.add_argument("--out")
    return hk.run(p, {"template": cmd_template, "check": cmd_check, "paper": cmd_paper, "pick": cmd_pick}, argv)


if __name__ == "__main__":
    sys.exit(main())
