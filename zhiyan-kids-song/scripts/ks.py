"""儿歌·口诀歌：内置口诀（乘法口诀、节气歌、声母歌、过马路、防溺水、防走失、防火用电、七步洗手、刷牙、垃圾分类、
认识时钟）带知识点和唱完问一问；把要记的知识点按句式（三字、四字、五字、七字、三三七）和韵脚出口诀骨架，给押韵字；
检查口诀：每句字数一样不一样、句尾押不押韵（十三辙）、按年龄查句子长短和句数、乘法口诀算得对不对、安全口诀里
说错的做法（下水救人、坐电梯逃生）、吓人的词、没填的【】；出能打印的 Word：大字、可加拼音、乘法表和节气表。不联网。"""
from __future__ import annotations

import argparse
import re
import sys
from collections import Counter
from pathlib import Path

import hk_route as hk
from ks_data import ALIAS, JIEQI, NUM, SONGS, times_table

TEXT_EXT = (".md", ".txt", ".docx")
ZHE = {"发花": "a ia ua", "梭坡": "o e uo", "乜斜": "ie ve", "一七": "i v er", "姑苏": "u", "怀来": "ai uai",
       "灰堆": "ei uei", "遥条": "ao iao", "油求": "ou iou", "言前": "an ian uan van", "人辰": "en in uen vn",
       "江阳": "ang iang uang", "中东": "eng ing ong iong ueng"}
OF = {f: z for z, fs in ZHE.items() for f in fs.split()}
CHARS = {"发花": "花家话下画芽沙妈怕大拿爬哈娃瓜虾", "梭坡": "歌河多我过火说错朵果窝躲和坐做", "乜斜": "夜月雪写叶街谢姐鞋些蝶",
         "一七": "你里气起米鸡雨绿去底地洗齐衣细", "姑苏": "路书树湖哭出读住舞图兔虎步扑", "怀来": "来爱海开外快摆在白才带排",
         "灰堆": "飞回美岁归北杯水谁对嘴腿追", "遥条": "笑桥好跑高早少找草要猫鸟跳叫", "油求": "手走游秋头楼友口狗球后就",
         "言前": "天年边见山安看圆船眼变线点边", "人辰": "心人春们真云门问亲今林新跟", "江阳": "光阳长上房江香亮床窗羊糖帮",
         "中东": "风中空星声行红冬东灯听重轻等虫"}
FORMS = {"三字": (3, 3), "四字": (4, 4), "五字": (5, 5), "七字": (7,), "三三七": (3, 3, 7)}
# 年龄：(每一小句最多几个字, 最多几行, 字号)
AGES = {"2-3": (5, 8, 28), "3-4": (7, 12, 26), "5-6": (7, 16, 22), "7-8": (9, 24, 18)}
NEG = re.compile(r"(?:不|别|莫|勿|没|不要|不能|不许|千万别)\S{0,2}$")
SAFETY = [
    (r"下水(?:去)?救|跳(?:下|进)(?:水|河)\S{0,2}救|(?:伸手|下去)拉(?:他|她|同伴)", "同伴落水不能自己下水或伸手拉，要大声呼救、找大人、打 110 或 120"),
    (r"(?:坐|乘|搭)电梯", "着火不能坐电梯，要走楼梯"),
    (r"湿手(?:去)?(?:摸|碰|按|插)", "湿手不能碰开关插座"),
    (r"跟(?:着)?陌生人(?:走|去)|(?:吃|拿|要)陌生人\S{0,2}(?:糖|东西)", "不跟陌生人走、不要陌生人的东西"),
    (r"红灯(?:快|赶紧|也)?(?:走|过|行|冲)|闯红灯", "红灯要停"),
    (r"(?:独自|自己|偷偷)(?:去)?(?:游泳|下河|玩水)", "不能独自下水"),
]
SCARY = re.compile(r"(?<!不)死|血|鬼|怪物|妖怪|吃掉|抓走|打死|砍")


def han(s):
    return len(re.findall(r"[一-鿿]", s)) + len(re.findall(r"[A-Za-z]+", s))


def segs(line):
    return [x for x in re.split(r"[，,。！？!?；;、：:\s　…—]+", line) if han(x)]


def pattern(line):
    return tuple(han(x) for x in segs(line))


def zhe_of(ch):
    from pypinyin import Style, pinyin
    f = pinyin(ch, style=Style.FINALS, strict=True, errors="ignore")
    return OF.get(f[-1][0]) if f and f[-1] else None


def last_han(line):
    m = re.findall(r"[一-鿿]", line)
    return m[-1] if m else None


def pick_age(s):
    if not s:
        return "3-4"
    s = str(s).replace("岁", "").replace("～", "-").replace("~", "-").strip()
    if s in AGES:
        return s
    m = re.match(r"\d+", s)
    if not m:
        raise hk.UserError("年龄写数字，如 4")
    n = int(m.group())
    return "2-3" if n <= 2 else "3-4" if n <= 4 else "5-6" if n <= 6 else "7-8"


def pick_song(s):
    s = (s or "").strip()
    if s in SONGS:
        return s
    for k, v in ALIAS.items():
        if k in s:
            return v
    for k in SONGS:
        if k in s or s in k:
            return k
    return None


def cn2int(s):
    m = re.fullmatch(r"([一二三四五六七八九])?(十)?([一二三四五六七八九])?", s)
    if not m or not s:
        return -1
    a, t, b = m.groups()
    if not t:
        return NUM.index(a) if a and not b else -1
    return (NUM.index(a) if a else 1) * 10 + (NUM.index(b) if b else 0)


# ---------- 内置口诀 ----------

def song_md(name, age):
    d = SONGS[name]
    out = [f"# {name}", "", f"> {d['kind']}；{d['form']}一句；{d['src']}。", "", "## 歌词", ""]
    out += d["lines"]
    out += ["", "## 知识点", "", d["note"], "", "## 唱完问一问", ""] + [f"- {q}" for q in d["qs"]]
    out += ["", "---", "", "边拍手边念：一拍一个字，句尾停一拍。要换成孩子熟悉的东西，改完跑 check 查字数和押韵。"]
    return "\n".join(out)


# ---------- 骨架 ----------

def guess_zhe(points):
    c = Counter(z for z in (zhe_of(last_han(p)) for p in points if last_han(p)) if z)
    return c.most_common(1)[0][0] if c else "中东"


def outline_md(title, points, form, zhe, age):
    n = FORMS[form]
    maxs, maxl, _ = AGES[age]
    lines = []
    for i, p in enumerate(points):
        rhyme = i % 2 == 1 or i == 0
        shape = "，".join(f"{k} 字" for k in n)
        lines.append(f"【{p}：{shape}{'，句尾押' + zhe + '辙' if rhyme else '，句尾随意'}】")
    if len(lines) % 2:
        lines.append(f"【收尾：{'，'.join(f'{k} 字' for k in n)}，句尾押{zhe}辙，比如用「{'」「'.join(CHARS[zhe][:3])}」结尾，把整首收住】")
    out = [f"# {title}", "", f"> {form}一句（{'＋'.join(map(str, n))} 字），双数句句尾押「{zhe}」辙；{age} 岁一小句不超过 {maxs} 字、全首不超过 {maxl} 行。", "",
           "## 歌词", ""] + lines
    out += ["", "## 押韵字（" + zhe + "辙，句尾挑一个）", "", "　".join(CHARS[zhe]), "",
            "## 知识点", ""] + [f"- {p}" for p in points]
    out += ["", "## 唱完问一问", "", "- 【问一个知识点】", "- 【问一个要做的动作】", "- 【问孩子自己的情况】", "",
            "---", "", "写法：一个知识点一句；动作写成孩子能做的（停、看、拉紧手）；最后两句收住。写完跑 check。"]
    return "\n".join(out)


# ---------- 检查 ----------

def lyric_lines(text):
    text = re.sub(r"<!--.*?-->", "", text, flags=re.S)
    m = re.search(r"## 歌词[^\n]*\n(.*?)(?:\n## |\n---|\Z)", text, re.S)
    body = m.group(1) if m else text
    out = []
    for l in body.split("\n"):
        if re.match(r"^\s*(?:#|>|\||-{3,}|\[[^\]]*\]\s*$)", l):
            continue
        l = re.sub(r"^\s*[-*]\s+", "", l).strip()
        if han(l):
            out.append(l)
    return out


def check_song(text, age, form=None):
    res = []
    lines = lyric_lines(text)
    if not lines:
        raise hk.UserError("没读到歌词")
    maxs, maxl, _ = AGES[age]
    allt = "\n".join(lines)
    ph = re.findall(r"【[^】]+】", allt)
    if ph:
        res.append(("✘", f"还有 {len(ph)} 处没填的【】：{'、'.join(list(dict.fromkeys(ph))[:3])}"))
        lines = [l for l in lines if not re.search(r"【[^】]+】", l)]
        if not lines:
            return res, [], None
    latin = sum(len(re.findall(r"[A-Za-z]+", l)) for l in lines)
    mul = [m for m in (re.fullmatch(r"([一二三四五六七八九])([一二三四五六七八九])(得)?([一二三四五六七八九十]{1,3})", x)
                       for l in lines for x in segs(l)) if m]
    table = len(mul) >= 3 and len(mul) >= sum(len(segs(l)) for l in lines) * 0.8
    pats = [pattern(l) for l in lines]
    main = (4,) if table else FORMS[form] if form else Counter(pats).most_common(1)[0][0]
    # 乘法表一行几句、字母歌带字母，字数不按整行比
    bad = [] if table or latin >= len(lines) else \
        [(l, p) for l, p in zip(lines, pats) if p != main and not (len(main) == 1 and sum(p) == main[0])]
    if bad:
        shape = "＋".join(map(str, main))
        lv = "⚠" if len(bad) > max(1, len(lines) // 6) else "·"
        res.append((lv, f"{len(bad)} 句字数和别的不一样（大多数是 {shape} 字）："
                        + "；".join(f"「{l}」{'＋'.join(map(str, p))} 字" for l, p in bad[:4]) + "；口诀字数一样才好拍手念"))
    longs = [l for l in lines if any(han(x) > maxs for x in segs(l))]
    if longs:
        res.append(("⚠", f"{len(longs)} 句一口气超过 {maxs} 个字，{age} 岁念着费劲：「{longs[0]}」"))
    if len(lines) > maxl:
        res.append(("·", f"{len(lines)} 行，{age} 岁一首最好不超过 {maxl} 行；拆成两首，或者先学前半首"))
    zh = None
    if not table and latin < len(lines) and len(lines) >= 3:
        ends = [(l, last_han(l), zhe_of(last_han(l)) if last_han(l) else None) for l in lines]
        even = [e for i, e in enumerate(ends) if i % 2 == 1]
        c_all = Counter(z for _, _, z in ends if z)
        c_even = Counter(z for _, _, z in even if z)
        if c_all:
            z_all, n_all = c_all.most_common(1)[0]
            z_even, n_even = c_even.most_common(1)[0] if c_even else (z_all, 0)
            every = n_all / len(ends) >= 0.9 or (n_all / len(ends) >= 0.7 and n_even < len(even) * 0.75)
            zh = z_all if every else z_even
            check = ends if every else even
            miss = [(l, ch) for l, ch, z in check if z != zh]
            rate = 1 - len(miss) / max(1, len(check))
            mode = "句句押" if every else "双数句押"
            if rate < 0.5:
                zh_hint, zh = zh, None
                res.append(("⚠", f"押韵太少：句尾字是「{'」「'.join(ch or '' for _, ch, _ in ends[:8])}」，没有一个辙占一半；"
                                 f"双数句的最后一个字换成同一个辙，比如{zh_hint}辙的「{'」「'.join(CHARS[zh_hint][:6])}」"))
            elif miss:
                res.append(("·" if len(miss) == 1 else "⚠", f"{mode}「{zh}」辙，有 {len(miss)} 句没押上："
                            + "；".join(f"「{l}」（{ch}）" for l, ch in miss[:4]) + f"；可以换成「{'」「'.join(CHARS[zh][:6])}」这类字"))
    flat = re.sub(r"\s+", "", allt)
    wrong = []
    for m in (mul if len(mul) >= 3 else []):
        a, b, de, p = m.groups()
        v = cn2int(p)
        if v < 0:
            continue
        real = NUM.index(a) * NUM.index(b)
        if v != real or (real < 10 and not de) or (real >= 10 and de):
            if v != real:
                wrong.append(f"「{m.group(0)}」应该是 {real}")
            elif real < 10:
                wrong.append(f"「{m.group(0)}」积是一位数要加「得」")
    if wrong:
        res.append(("⚠", "乘法口诀：" + "；".join(wrong[:4])))
    for pat, why in SAFETY:
        hits = [m.group(0) for m in re.finditer(pat, flat) if not NEG.search(flat[max(0, m.start() - 4):m.start()])]
        if hits:
            res.append(("⚠", f"做法说错了：「{'」「'.join(dict.fromkeys(hits))}」；{why}"))
    sc = list(dict.fromkeys(SCARY.findall(flat)))
    if sc:
        res.append(("·", f"有吓人的词「{'」「'.join(sc)}」：儿歌说要做什么，不用吓唬"))
    order = {"✘": 0, "⚠": 1}
    return sorted(res, key=lambda x: order.get(x[0], 2)), lines, (main, zh)


# ---------- Word ----------

def write_word(out, title, lines, age, note=None, qs=None, pinyin_on=False, special=None):
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
    size = AGES[age][2]
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.2)
    sec.top_margin = sec.bottom_margin = Cm(2)
    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "楷体")
    st.font.size = Pt(12)
    st.paragraph_format.space_after = Pt(2)

    def para(text="", size=12, bold=False, align=None, color=None, font=None, after=None):
        p = doc.add_paragraph()
        if align is not None:
            p.alignment = align
        if after is not None:
            p.paragraph_format.space_after = Pt(after)
        r = p.add_run(text)
        r.bold, r.font.size = bold, Pt(size)
        if color:
            r.font.color.rgb = RGBColor.from_string(color)
        if font:
            r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        return p

    def no_border(t):
        tblPr = t._tbl.tblPr
        b = OxmlElement("w:tblBorders")
        for e in ("top", "left", "bottom", "right", "insideH", "insideV"):
            x = OxmlElement(f"w:{e}")
            x.set(qn("w:val"), "nil")
            b.append(x)
        tblPr.append(b)

    def cell_text(c, text, sz, bold=False, color=None, font=None):
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(text)
        r.font.size, r.bold = Pt(sz), bold
        if color:
            r.font.color.rgb = RGBColor.from_string(color)
        if font:
            r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)

    para(title, size + 6, True, WD_ALIGN_PARAGRAPH.CENTER, font="黑体", after=10)
    if special == "乘法口诀":
        rows = times_table()
        t = doc.add_table(rows=9, cols=9)
        t.style = "Table Grid"
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.autofit = False
        tblPr = t._tbl.tblPr
        lay = OxmlElement("w:tblLayout")
        lay.set(qn("w:type"), "fixed")
        tblPr.append(lay)
        mar = OxmlElement("w:tblCellMar")
        for e in ("left", "right"):
            x = OxmlElement(f"w:{e}")
            x.set(qn("w:w"), "30")
            x.set(qn("w:type"), "dxa")
            mar.append(x)
        tblPr.append(mar)
        for col in t.columns:
            col.width = Cm(1.85)
        for i, row in enumerate(rows):
            for j in range(9):
                c = t.cell(i, j)
                c.width = Cm(1.85)
                if j < len(row):
                    cell_text(c, row[j], 9.5 if len(row[j]) > 4 else 10.5, font="楷体")
                    a, b = j + 1, i + 1
                    p = c.add_paragraph()
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    r = p.add_run(f"{a}×{b}={a * b}")
                    r.font.size = Pt(8)
                    r.font.color.rgb = RGBColor.from_string("888888")
                else:
                    tcPr = c._element.get_or_add_tcPr()
                    bd = OxmlElement("w:tcBorders")
                    for e in ("top", "bottom", "right") + (("left",) if j > len(row) else ()):
                        x = OxmlElement(f"w:{e}")
                        x.set(qn("w:val"), "nil")
                        bd.append(x)
                    tcPr.append(bd)
    elif pinyin_on:
        from pypinyin import Style, pinyin
        for l in lines:
            chars = [ch for ch in l if not ch.isspace()]
            t = doc.add_table(rows=2, cols=len(chars))
            no_border(t)
            t.alignment = WD_TABLE_ALIGNMENT.CENTER
            for j, ch in enumerate(chars):
                t.cell(0, j).width = t.cell(1, j).width = Cm(size * 0.045)
                py = pinyin(ch, style=Style.TONE, errors=lambda x: [""])[0][0] if re.match(r"[一-鿿]", ch) else ""
                cell_text(t.cell(0, j), py, max(9, size * 0.42), color="555555")
                cell_text(t.cell(1, j), ch, size)
            para("", 6, after=2)
    else:
        for l in lines:
            para(l, size, False, WD_ALIGN_PARAGRAPH.CENTER, after=size * 0.35)
    if special == "节气歌":
        para("", 6)
        para("二十四节气", 13, True, font="黑体")
        t = doc.add_table(rows=4, cols=6)
        t.style = "Table Grid"
        for k, (n, d) in enumerate(JIEQI):
            c = t.cell(k // 6, k % 6)
            cell_text(c, n, 13, True, font="楷体")
            p = c.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(d)
            r.font.size = Pt(8)
            r.font.color.rgb = RGBColor.from_string("888888")
    if note:
        para("", 6)
        para("给大人看：知识点", 12, True, font="黑体", color="2E6B4F")
        para(note, 11, font="宋体")
    if qs:
        para("唱完问一问", 12, True, font="黑体", color="2E6B4F")
        for i, q in enumerate(qs, 1):
            para(f"{i}. {q}", 12)
    para("边拍手边念：一拍一个字，句尾停一拍。　念会了 ☆ ☆ ☆", 10, color="888888", align=WD_ALIGN_PARAGRAPH.RIGHT)
    doc.save(str(out))


# ---------- 命令 ----------

SAMPLE = """# 防溺水歌

夏天到了天气热，
小朋友们要注意安全不要去河边玩水，
看见同伴掉进水，
赶快下水救上来。
游泳的时候要有大人，
不然会被水鬼抓走。
"""


def read_doc(a):
    if getattr(a, "text", None):
        return a.text.replace("\\n", "\n"), None
    if not getattr(a, "file", None):
        raise hk.UserError("给歌词文件（txt、md、Word），或者用 --text 直接贴（换行写 \\n）")
    f = hk.need_file(a.file, *TEXT_EXT)
    return hk.read_text(f), f


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s or "")[:16] or "儿歌"


def cmd_sample(a):
    out = Path(a.out).expanduser() if a.out else Path.cwd()
    out = hk.new_path(out / "示例儿歌.md" if out.is_dir() else out)
    out.write_text(SAMPLE, encoding="utf-8")
    print(f"已存：{out}\n故意写了字数不齐、不押韵、长句、做法说错（下水救人）、吓唬孩子；跑 check {out.name} --age 4 看看")
    return 0


def cmd_topics(a):
    by = {}
    for k, v in SONGS.items():
        by.setdefault(v["kind"], []).append(f"{k}（{v['form']}）")
    for k, v in by.items():
        print(f"【{k}】" + "、".join(v))
    print("\n句式：" + "、".join(FORMS) + "；韵脚按十三辙：" + "、".join(ZHE))
    print("别的知识点用 outline --points 出骨架。")
    return 0


def cmd_song(a):
    name = pick_song(a.topic)
    if not name:
        raise hk.UserError(f"没有内置的「{a.topic}」；内置的有：{'、'.join(SONGS)}。别的用 outline --points \"知识点1,知识点2\" 出骨架")
    md = song_md(name, pick_age(a.age))
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"儿歌_{safe(name)}.md")
    out.write_text(md + "\n", encoding="utf-8")
    print(md)
    print(f"\n已存：{out}（跑 word --topic {name} 出打印版）")
    return 0


def cmd_outline(a):
    if not a.points:
        raise hk.UserError("用 --points 写要记的知识点，逗号隔开，比如 --points \"饭前洗手,饭后漱口,不挑食\"")
    pts = [x.strip() for x in re.split(r"[,，;；、\n]+", a.points) if x.strip()]
    form = a.form or "七字"
    if form not in FORMS:
        raise hk.UserError(f"--form 写：{'、'.join(FORMS)}")
    zhe = (a.zhe or "").replace("辙", "") or guess_zhe(pts)
    if zhe not in ZHE:
        raise hk.UserError(f"--zhe 写十三辙之一：{'、'.join(ZHE)}")
    age = pick_age(a.age)
    title = a.title or (pts[0][:6] + "歌")
    md = outline_md(title, pts, form, zhe, age)
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"口诀骨架_{safe(title)}.md")
    out.write_text(md + "\n", encoding="utf-8")
    print(md)
    print(f"\n已存：{out}（把【】换成歌词，跑 check {out.name} --age {age.split('-')[0]}）")
    return 0


def cmd_check(a):
    text, f = read_doc(a)
    age = pick_age(a.age)
    form = a.form
    if form and form not in FORMS:
        raise hk.UserError(f"--form 写：{'、'.join(FORMS)}")
    res, lines, info = check_song(text, age, form)
    shape = f"，大多数句子 {'＋'.join(map(str, info[0]))} 字" if info else ""
    rh = f"，押「{info[1]}」辙" if info and info[1] else ""
    print(f"检查：{f.name if f else '贴的歌词'}（{len(lines)} 行{shape}{rh}，按 {age} 岁查）\n")
    for lv, m in res or [("✔", "没发现明显的问题")]:
        print(f"{lv} {m}")
    print("\n押韵按每行最后一个字的十三辙看，多音字可能认错；知识点对不对请再核一遍。")
    return 0


def cmd_word(a):
    age = pick_age(a.age)
    name = pick_song(a.topic) if a.topic else None
    if a.topic and not name:
        raise hk.UserError(f"没有内置的「{a.topic}」；内置的有：{'、'.join(SONGS)}")
    if name:
        d = SONGS[name]
        title, lines, note, qs = a.title or name, d["lines"], d["note"], d["qs"]
    else:
        text, f = read_doc(a)
        lines = lyric_lines(text)
        if not lines:
            raise hk.UserError("没读到歌词")
        ph = re.findall(r"【[^】]+】", "\n".join(lines))
        if ph:
            raise hk.UserError(f"还有没填的【】：{'、'.join(list(dict.fromkeys(ph))[:3])}")
        m = re.search(r"^#\s+(.+)$", text, re.M)
        title = a.title or (m.group(1).strip() if m else (f.stem if f else "儿歌"))
        nm = re.search(r"## 知识点[^\n]*\n(.*?)(?:\n## |\n---|\Z)", text, re.S)
        note = " ".join(re.sub(r"^\s*[-*]\s*", "", x) for x in nm.group(1).split("\n") if x.strip()) if nm else None
        qs = [re.sub(r"^\s*[-*]\s*", "", l) for l in re.findall(r"^\s*[-*]\s*.+[？?]\s*$", text, re.M)][:3] or None
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"{safe(title)}.docx")
    write_word(out, title, lines, age, note, qs, a.pinyin, name if name in ("乘法口诀", "节气歌") else None)
    print(f"已存：{out}（{AGES[age][2]} 号字{'、带拼音' if a.pinyin and name != '乘法口诀' else ''}，按 {age} 岁排）")
    if a.pinyin:
        print("拼音按词库自动标，多音字（如「得」「着」「长」）打印前看一眼。")
    return 0


def doctor():
    import docx
    import pypinyin
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}，拼音库 {pypinyin.__version__}")
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="ks.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="出一首写得有问题的儿歌")
    c.add_argument("--out")
    s.add_parser("topics", help="列出内置口诀")
    c = s.add_parser("song", help="出一首内置口诀")
    c.add_argument("--topic", required=True)
    c.add_argument("--age")
    c.add_argument("--out")
    c = s.add_parser("outline", help="把知识点出成口诀骨架")
    c.add_argument("--points", help="知识点，逗号隔开")
    c.add_argument("--form", help="三字、四字、五字、七字、三三七，默认七字")
    c.add_argument("--zhe", help="押哪个辙，不写就按知识点猜")
    c.add_argument("--age")
    c.add_argument("--title")
    c.add_argument("--out")
    c = s.add_parser("check", help="检查儿歌口诀")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--age")
    c.add_argument("--form")
    c = s.add_parser("word", help="出能打印的 Word")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--topic", help="内置口诀的名字")
    c.add_argument("--age")
    c.add_argument("--title")
    c.add_argument("--pinyin", action="store_true", help="字上面标拼音")
    c.add_argument("--out")
    return hk.run(p, {"sample": cmd_sample, "topics": cmd_topics, "song": cmd_song, "outline": cmd_outline,
                      "check": cmd_check, "word": cmd_word}, argv)


if __name__ == "__main__":
    sys.exit(main())
