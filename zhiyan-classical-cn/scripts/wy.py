"""文言文·古文学习：按内置词典（18 个虚词、常考实词、古今异义、通假字、重点句）给文言文逐字注释，例句正好出自
这篇的直接标出本文的意思；出断句、解释加点词、翻译句子的练习 Word（带答案页）；没有标点的古文给断句提示；
查单个字的义项；内置陋室铭、爱莲说、桃花源记、陈太丘与友期行、论语六则。不联网。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk
from wy_data import GUJIN, PHRASE, SHICI, TEXTS, TONGJIA, XUCI

TEXT_EXT = (".md", ".txt", ".docx")
PUNCT = "，。？！；：、“”‘’「」『』《》（）,.?!;:\"'()…—"
SENT = re.compile(r"[^。？！；\n]+[。？！；]?[”’」]?")
CLAUSE = re.compile(r"[^，。？！；：“”‘’「」\n]+")


def han(s):
    return re.sub(r"[^一-鿿]", "", s)


def sentences(text):
    return [s.strip() for s in SENT.findall(text) if han(s)]


def clause_of(text, pos):
    for m in CLAUSE.finditer(text):
        if m.start() <= pos < m.end():
            return m.group(0).strip()
    return ""


def guess_xu(ch, text, pos):
    """少数位置能看出来的虚词用法。"""
    nxt = text[pos + 1:pos + 2]
    end = not nxt or nxt in PUNCT
    pre = text[max(0, pos - 6):pos]
    if ch == "之":
        if re.search(r"何[^，。？！]{0,4}$", pre) and text[pos + 1:pos + 2] == "有":
            return "宾语前置的标志（不译）"
        if text[pos - 1:pos] == "久":
            return "补足音节（不译）"
        if end:
            return "代词（他、它、这件事）"
    if ch == "乎" and end:
        return "语气词，吗、呢" if text[pos + 1:pos + 2] in "？?" else "语气词，吗、啊"
    if ch == "也" and end:
        c = clause_of(text, pos - 1)
        prev = text[max(0, pos - 30):pos]
        if "者" in prev[-20:] or re.search(r"者[，,]", prev):
            return "判断语气（……者，……也）"
        return "句末语气词（不译）" if c else ""
    if ch == "焉" and end:
        return "句末：于此（兼词）或语气词，看前面有没有地点"
    if ch == "者" and nxt in "，,":
        return "句中停顿，或「……的人／事物」"
    return ""


def annotate(text):
    flat = han(text)
    phrases = [(p, n) for p, n in PHRASE.items() if han(p) in flat]
    tong = [t for t in TONGJIA if han(t[0]) in flat]
    gujin = [(w, *v) for w, v in GUJIN.items() if w in flat and (len(w) > 1 or v[2] and han(v[2]) in flat)]
    xu, shi = [], []
    seen = set()
    for i, ch in enumerate(text):
        if ch in XUCI:
            clause = clause_of(text, i)
            sure = next((f"{u[0]}，{u[1]}" for u in XUCI[ch] if han(u[2]) == han(clause) or (han(clause) in han(u[2]) and len(han(clause)) >= 3)), "")
            xu.append((ch, clause, sure or guess_xu(ch, text, i)))
        elif ch in SHICI and ch not in seen:
            seen.add(ch)
            clause = clause_of(text, i)
            sure = next((m for m, e in SHICI[ch] if han(e) and (han(e) in flat and (han(clause) in han(e) or han(e) in han(clause)))), "")
            shi.append((ch, clause, sure))
    return {"phrases": phrases, "tong": tong, "gujin": gujin, "xu": xu, "shi": shi}


HEAD2 = ("不亦", "若夫", "且夫", "至若", "是以", "是故", "然则", "然而", "于是", "虽然", "所以")
HEAD1 = "夫盖故非虽苟今若"
PAIR = "以而之不无其所于为则"


def parallel(s, i, last):
    """在 i 处断开，前后两段对称的程度（0 表示不对称）。"""
    best = 0
    for d in range(8, 3, -1):
        if i - last < d or i + d > len(s):
            continue
        a, b = s[i - d:i], s[i:i + d]
        same = [k for k in range(d) if a[k] == b[k]]
        inner = [k for k in same if 0 < k < d - 1 and b[k] in PAIR]
        if a == b or a[-1] == b[-1] and a[-1] not in "者也矣乎焉哉" or not inner or (d == 4 and 1 not in inner) or len(same) < (1 if d == 4 else 2):
            continue
        best = max(best, len(same) / d)
    return best


def break_hint(raw):
    """没有标点的古文给断句提示：语气词后、「曰」后、句首发语词和关联词前、对称的四字句之间断开。"""
    s = han(raw)
    cut = set()
    last = 0
    for i, ch in enumerate(s):
        if i - last >= 4 and (s[i:i + 2] in HEAD2 or ch in HEAD1 and s[i + 1:i + 2] not in "也矣"):
            cut.add(i)
            last = i
        # 对称句式：静以修身／俭以养德、学而不思则罔／思而不学则殆
        sc = parallel(s, i, last)
        if i not in cut and sc and all(sc >= parallel(s, j, last) for j in range(i + 1, i + 4)):
            cut.add(i)
            last = i
        if i < len(s) - 1 and (ch in "也矣焉哉耳欤兮" or ch == "乎" and s[i + 1] != "其" or ch == "曰"):
            cut.add(i + 1)
            last = i + 1
    return "".join(("／" if i in cut and i else "") + ch for i, ch in enumerate(s))


# ---------- Word ----------

def _doc():
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.3)
    sec.top_margin = sec.bottom_margin = Cm(2.0)
    for name in ("Normal", "Title", "Heading 1", "Heading 2"):
        st = doc.styles[name]
        st.font.name = "Times New Roman"
        st.element.rPr.rFonts.set(qn("w:eastAsia"), "黑体" if name != "Normal" else "宋体")
    doc.styles["Normal"].font.size = Pt(11)
    doc.styles["Normal"].paragraph_format.line_spacing = 1.5
    doc.styles["Normal"].paragraph_format.space_after = Pt(2)
    t = doc.styles["Title"]
    t.font.size = Pt(20)
    t.font.color.rgb = RGBColor(0x1F, 0x1F, 0x1F)
    pPr = t.element.get_or_add_pPr()
    for b in pPr.findall(qn("w:pBdr")):
        pPr.remove(b)
    for name, size in (("Heading 1", 14), ("Heading 2", 12)):
        h = doc.styles[name]
        h.font.size = Pt(size)
        h.font.bold = True
        h.font.color.rgb = None
        h.paragraph_format.space_before = Pt(10)
        h.paragraph_format.space_after = Pt(4)
    return doc


def run(p, text, size=None, bold=False, color=None, dot=False):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor
    r = p.add_run(text)
    if size:
        r.font.size = Pt(size)
    r.bold = bold
    if color:
        r.font.color.rgb = RGBColor.from_string(color)
    if dot:
        em = OxmlElement("w:em")
        em.set(qn("w:val"), "dot")
        r._element.get_or_add_rPr().append(em)
    return r


def table(doc, head, rows, widths):
    from docx.shared import Cm, Pt, RGBColor
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    t = doc.add_table(rows=1, cols=len(head))
    t.style = "Table Grid"
    t.autofit = False
    for j, h in enumerate(head):
        c = t.rows[0].cells[j]
        c.text = ""
        r = c.paragraphs[0].add_run(h)
        r.bold = True
        r.font.size = Pt(10)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        sh = OxmlElement("w:shd")
        sh.set(qn("w:val"), "clear")
        sh.set(qn("w:fill"), "2E6B4F")
        c._tc.get_or_add_tcPr().append(sh)
    for row in rows:
        cells = t.add_row().cells
        for j, v in enumerate(row):
            cells[j].text = ""
            p = cells[j].paragraphs[0]
            p.paragraph_format.line_spacing = 1.2
            run(p, str(v), size=10)
    for row in t.rows:
        for j, w in enumerate(widths):
            row.cells[j].width = Cm(w)
    return t


def write_note(out, title, author, text, an):
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    doc = _doc()
    doc.add_heading(title or "文言文注释", 0)
    if author:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run(p, author, size=10, color="666666")
    for para in [x for x in text.split("\n") if x.strip()]:
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = None
        run(p, "　　" + para.strip(), size=12.5)
    if an["phrases"]:
        doc.add_heading("重点句", 1)
        for ph, n in an["phrases"]:
            p = doc.add_paragraph()
            run(p, ph + "：", bold=True)
            run(p, n)
    if an["tong"]:
        doc.add_heading("通假字", 1)
        table(doc, ["句子", "字", "通", "意思"], [(t[0], t[1], t[2], t[3]) for t in an["tong"]], [7, 1.6, 1.6, 6])
    if an["gujin"]:
        doc.add_heading("古今异义", 1)
        table(doc, ["词", "古义（本文）", "今义", "例句"], [(g[0], g[1], g[2], g[3]) for g in an["gujin"]], [2, 5, 4.5, 5])
    if an["xu"]:
        doc.add_heading("虚词", 1)
        rows, seen = [], set()
        for ch, clause, sure in an["xu"]:
            if (ch, clause) in seen:
                continue
            seen.add((ch, clause))
            rows.append((ch, clause, sure or "看下面的义项，按上下文选"))
        table(doc, ["字", "本文句子", "本文用法"], rows, [1.4, 7, 8])
        doc.add_paragraph()
        for ch in dict.fromkeys(x[0] for x in an["xu"]):
            p = doc.add_paragraph()
            run(p, f"{ch}：", bold=True, size=10)
            run(p, "；".join(f"{u[0]}，{u[1]}（{u[2]}）" for u in XUCI[ch]), size=9.5, color="444444")
    if an["shi"]:
        doc.add_heading("实词", 1)
        rows = [(ch, clause, sure or "没认定，常见义项：" + "；".join(f"{m}（{e}）" for m, e in SHICI[ch])) for ch, clause, sure in an["shi"]]
        table(doc, ["字", "本文句子", "本文意思（没认定的列出常见义项）"], rows, [1.4, 6, 9])
    p = doc.add_paragraph()
    p.paragraph_format.space_before = __import__("docx.shared", fromlist=["Pt"]).Pt(8)
    run(p, "注：按内置词典逐字对照，例句正好出自这篇的才直接给本文意思；其他的列出常见义项，按上下文选，以课本注释为准。", size=9, color="777777")
    doc.save(str(out))


def pick_words(an, n):
    """解释加点词：先挑本文能认定意思的实词，再挑虚词。"""
    words, used = [], set()
    for want in (True, False):
        for ch, clause, sure in an["shi"]:
            if bool(sure) == want and clause not in used and len(words) < n:
                words.append((ch, clause, sure))
                used.add(clause)
    return words


def write_drill(out, title, text, an, nwords, nsent, trans=None):
    from docx.enum.text import WD_BREAK
    from docx.shared import Pt
    doc = _doc()
    doc.add_heading(f"{title or '文言文'}·练习", 0)
    p = doc.add_paragraph()
    run(p, "姓名：________　班级：________　得分：________", size=10.5)
    doc.add_heading("一、给下面的文字断句（用「／」划开）", 1)
    raw = han(text)
    seg = raw if len(raw) <= 160 else han("".join(sentences(text)[:6]))
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 2.2
    run(p, "　".join(seg[i:i + 1] for i in range(len(seg))), size=13)
    words = pick_words(an, nwords)
    if words:
        doc.add_heading("二、解释加点的字", 1)
        for k, (ch, clause, _) in enumerate(words, 1):
            p = doc.add_paragraph()
            run(p, f"{k}. ")
            i = clause.find(ch)
            run(p, clause[:i])
            run(p, ch, dot=True, bold=True)
            run(p, clause[i + 1:])
            run(p, "　　" + ch + "：____________________")
    sents = [ph for ph, _ in an["phrases"] if len(han(ph)) >= 5][:nsent]
    if len(sents) < nsent:
        extra = [s for s in sentences(text) if 6 <= len(han(s)) <= 30 and s not in sents]
        sents += extra[:nsent - len(sents)]
    if sents:
        doc.add_heading("三、翻译句子", 1)
        for k, s in enumerate(sents, 1):
            p = doc.add_paragraph()
            run(p, f"{k}. {s}")
            for _ in range(2):
                doc.add_paragraph("_" * 62)
    doc.paragraphs[-1].add_run().add_break(WD_BREAK.PAGE)
    doc.add_heading("答案", 1)
    p = doc.add_paragraph()
    run(p, "一、", bold=True)
    run(p, text.replace("\n", " ") if len(raw) <= 160 else "".join(sentences(text)[:6]), size=10.5)
    if words:
        p = doc.add_paragraph()
        run(p, "二、", bold=True)
        for k, (ch, clause, sure) in enumerate(words, 1):
            p = doc.add_paragraph()
            run(p, f"{k}. {ch}：", size=10.5)
            run(p, sure or "；".join(m for m, _ in SHICI[ch]) + "（按上下文选一个）", size=10.5)
    if sents:
        p = doc.add_paragraph()
        run(p, "三、", bold=True)
        for k, s in enumerate(sents, 1):
            note = PHRASE.get(s, "")
            p = doc.add_paragraph()
            run(p, f"{k}. ", size=10.5)
            run(p, note.split("。")[0] + "。" if note else "对照课本注释或请老师核对。", size=10.5)
    if trans:
        doc.add_heading("参考译文", 2)
        for para in [x for x in trans.split("\n") if x.strip()]:
            p = doc.add_paragraph()
            run(p, para.strip(), size=10.5)
    doc.save(str(out))


# ---------- 命令 ----------

def get_text(a):
    if getattr(a, "title", None):
        t = a.title.strip()
        key = next((k for k in TEXTS if t in k or k in t), None)
        if not key:
            raise hk.UserError(f"内置的篇目：{'、'.join(TEXTS)}；别的文章用文件或 --text 贴原文")
        author, body = TEXTS[key]
        return key, author, body
    if getattr(a, "text", None):
        return None, None, a.text.replace("\\n", "\n")
    if getattr(a, "file", None):
        f = hk.need_file(a.file, *TEXT_EXT)
        return f.stem, None, hk.read_text(f)
    raise hk.UserError("给原文：--title 陋室铭（内置篇目）、文件（txt / md / Word），或者 --text 直接贴")


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s or "")[:16] or "文言文"


def cmd_texts(a):
    for k, (au, body) in TEXTS.items():
        print(f"{k}（{au}，{len(han(body))} 字）")
    return 0


def cmd_word(a):
    ch = a.char.strip()
    if len(ch) > 1 and ch in GUJIN:
        g = GUJIN[ch]
        print(f"{ch}：古义 {g[0]}；今义 {g[1]}（{g[2]}）")
        return 0
    found = False
    for c in ch:
        if c in XUCI:
            found = True
            print(f"【{c}】虚词")
            for u in XUCI[c]:
                print(f"  {u[0]}：{u[1]}　例：{u[2]}")
        if c in SHICI:
            found = True
            print(f"【{c}】实词")
            for m, e in SHICI[c]:
                print(f"  {m}　例：{e}")
        for t in TONGJIA:
            if t[1] == c or t[2] == c:
                found = True
                print(f"  通假：{t[0]}（{t[1]} 通 {t[2]}，{t[3]}）")
        if c in GUJIN:
            g = GUJIN[c]
            print(f"  古今异义：古义 {g[0]}；今义 {g[1]}（{g[2]}）")
    if not found:
        print(f"内置词典里没有「{ch}」；常考的 18 个虚词和 {len(SHICI)} 个实词才有，查不到的以字典和课本为准。")
    return 0


def cmd_note(a):
    title, author, text = get_text(a)
    an = annotate(text)
    print(f"{title or '原文'}：{len(han(text))} 字；重点句 {len(an['phrases'])}，通假字 {len(an['tong'])}，古今异义 {len(an['gujin'])}，"
          f"虚词 {len(an['xu'])} 处，实词 {len(an['shi'])} 个（能认定本文意思的 {sum(1 for x in an['shi'] if x[2])} 个）\n")
    for ph, n in an["phrases"][:5]:
        print(f"· {ph}：{n}")
    for t in an["tong"][:4]:
        print(f"· 通假：{t[0]}（{t[1]} 通 {t[2]}，{t[3]}）")
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"注释_{safe(title)}.docx")
    write_note(out, title, author, text, an)
    print(f"\n已存：{out}（原文、重点句、通假字、古今异义、虚词、实词）")
    return 0


def cmd_drill(a):
    title, author, text = get_text(a)
    an = annotate(text)
    trans = hk.read_text(hk.need_file(a.trans, *TEXT_EXT)) if a.trans else None
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"练习_{safe(title)}.docx")
    write_drill(out, title, text, an, a.words, a.sents, trans)
    print(f"已存：{out}（断句、解释加点的字 {min(a.words, len(an['shi']))} 个、翻译句子，最后一页是答案）")
    if not an["phrases"] and not trans:
        print("这篇不是内置篇目，翻译题没有参考答案；用 --trans 译文.txt 把课本译文附上。")
    return 0


def known_break(text):
    """输入是内置篇目里的一段：按课本标点断开。"""
    h = han(text)
    if len(h) < 8:
        return None
    for name, (_, body) in TEXTS.items():
        pos, marks = [], []
        for i, ch in enumerate(body):
            if re.match(r"[一-鿿]", ch):
                pos.append(i)
        flat = "".join(body[i] for i in pos)
        k = flat.find(h)
        if k < 0:
            continue
        out = []
        for j in range(k, k + len(h)):
            out.append(flat[j])
            if j + 1 < k + len(h) and pos[j + 1] - pos[j] > 1:
                out.append("／")
        return name, "".join(out)
    return None


def cmd_hint(a):
    _, _, text = get_text(a)
    known = known_break(text)
    if known:
        print(known[1])
        print(f"\n这段出自内置篇目《{known[0]}》，按课本标点断开。")
        return 0
    print(break_hint(text))
    print("\n按语气词（也、矣、焉、哉、乎）、「曰」和句首发语词（夫、盖、若夫）断开，只是提示；再看对话、对称句式和主语变化。")
    return 0


def doctor():
    import docx
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}")
    print(f"内置词典：虚词 {len(XUCI)} 个、实词 {len(SHICI)} 个、古今异义 {len(GUJIN)} 条、通假字 {len(TONGJIA)} 条、篇目 {len(TEXTS)} 篇")
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="wy.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def src(c):
        c.add_argument("file", nargs="?")
        c.add_argument("--title", help=f"内置篇目：{'、'.join(TEXTS)}")
        c.add_argument("--text", help="直接贴原文")

    c = s.add_parser("texts", help="列出内置篇目")
    c = s.add_parser("word", help="查一个字的义项")
    c.add_argument("char")
    c = s.add_parser("note", help="逐字注释，出 Word")
    src(c)
    c.add_argument("--out")
    c = s.add_parser("drill", help="出断句、解释、翻译练习 Word")
    src(c)
    c.add_argument("--words", type=int, default=8, help="解释加点字的个数")
    c.add_argument("--sents", type=int, default=4, help="翻译句子的个数")
    c.add_argument("--trans", help="课本译文文件，附在答案页")
    c.add_argument("--out")
    c = s.add_parser("hint", help="没有标点的古文给断句提示")
    src(c)
    return hk.run(p, {"texts": cmd_texts, "word": cmd_word, "note": cmd_note, "drill": cmd_drill, "hint": cmd_hint}, argv)


if __name__ == "__main__":
    sys.exit(main())
