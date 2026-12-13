"""听写：词表 → 听写纸、看拼音写词语、答案、批改、错题本、复习词表（本机免费）；出听写音频、识别听写纸照片（要 Key）。

词表格式（txt / md / docx）：
  # 第一课            以 # 开头（或【第一课】）是分组
  苹果 香蕉 橘子       一行几个，用空格、逗号、顿号隔开
  1. 银行             行首序号会去掉
  长（长大）           括号里是组词提示：音频念成「长，长大的长」
  乐 lè               词后面跟拼音就用这个拼音（不给就自动查）
  apple 苹果           英语单词后面跟中文意思
  ice cream, 冰淇淋    英语词组一行一个，或用逗号隔开
  // 注释              // 后面的不算
"""
from __future__ import annotations

import argparse
import hashlib
import json
import random
import re
import subprocess
import sys
import time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import hk_paid as pay
import hk_route as hk

OUT = "听写"
BOOK = "听写记录.json"
AUDIO_MODEL = "MiniMax/speech-2.6-turbo"
AUDIO_UNIT = 0.0002          # ¥/字，2026-12 Hopkit 标价
VOICES = {"女声": "female-yujie", "男声": "male-qn-jingying", "少女": "female-shaonv", "青年": "male-qn-qingse",
          "英文女声": "English_CalmWoman", "英文男声": "English_Trustworth_Man"}
SCAN_MODEL = "qwen3.8-omni-flash"
SCAN_UNIT = 0.02             # 每张估价；按 token 计费
RATE = 24000                 # 音频统一成 24k 单声道再拼
CN = re.compile(r"[㐀-鿿]")
LATIN = re.compile(r"^[A-Za-z][A-Za-z'’ .\-]*$")
PYTOK = re.compile(r"^[a-zA-Zāáǎàēéěèīíǐìōóǒòūúǔùǖǘǚǜü]+[1-5]?$")
HINT = re.compile(r"^(.+?)[（(]([^）)]*)[)）]$")
NUMS = "零一二三四五六七八九十"


# ---------------------------------------------------------------- 词表

def parse_list(path: Path) -> list[dict]:
    """[{group, word, py, hint}]：py 是用户写的拼音，hint 是组词提示或英文的中文意思"""
    items, group = [], "词表"
    for raw in hk.read_text(path).splitlines():
        line = raw.split("//", 1)[0].strip().strip("|").strip()
        if not line or set(line) <= set("-|: "):
            continue
        if line.startswith("#") or (line.startswith("【") and line.endswith("】")):
            group = line.lstrip("#").strip().strip("【】").strip() or group
            continue
        line = re.sub(r"^\d+\s*[.、)）]\s*", "", line)
        if re.search(r"[A-Za-z]{2,}", line) and not re.search(r"[āáǎàēéěèīíǐìōóǒòūúǔùǖǘǚǜü]", line) \
                and not re.match(r"^\S*" + CN.pattern, line):
            items += parse_en(line, group)
        else:
            items += parse_cn(line, group)
    return items


def parse_en(line: str, group: str) -> list[dict]:
    out = []
    for tok in re.split(r"[,，;；、\t|]+", line):
        tok = tok.strip()
        if not tok:
            continue
        m = re.match(r"^([A-Za-z][A-Za-z'’ .\-]*?[A-Za-z.])\s*[:：=\-]?\s*([^A-Za-z]*)$", tok)
        if m and m.group(2).strip():
            out.append({"group": group, "word": m.group(1).strip(), "py": "", "hint": m.group(2).strip()})
        elif CN.search(tok) and out and not out[-1]["hint"]:
            out[-1]["hint"] = tok           # apple, 苹果
        elif LATIN.match(tok):
            words = tok.split()
            if len(words) >= 4:              # 一行空格隔开一串单词
                out += [{"group": group, "word": w, "py": "", "hint": ""} for w in words]
            else:
                out.append({"group": group, "word": tok, "py": "", "hint": ""})
    return out


def parse_cn(line: str, group: str) -> list[dict]:
    out = []
    for tok in re.split(r"[\s,，、;；\t|]+", line):
        tok = tok.strip()
        if not tok:
            continue
        if PYTOK.match(tok) and out:          # 拼音跟在词后面
            out[-1]["py"] = (out[-1]["py"] + " " + tok).strip()
            continue
        m = HINT.match(tok)
        w, hint = (m.group(1), m.group(2).strip()) if m else (tok, "")
        out.append({"group": group, "word": w, "py": "", "hint": hint})
    return out


def is_en(items: list[dict]) -> bool:
    return bool(items) and sum(not CN.search(x["word"]) for x in items) > len(items) / 2


def pinyin_of(word: str) -> str:
    try:
        from pypinyin import Style, pinyin
    except ImportError:
        return ""
    return " ".join(x[0] for x in pinyin(word, style=Style.TONE, errors="ignore"))


def heteronyms(ch: str) -> list[str]:
    try:
        from pypinyin import Style, pinyin
    except ImportError:
        return []
    return list(dict.fromkeys(o for o in pinyin(ch, style=Style.TONE, heteronym=True)[0] if o))


def py_for(it: dict) -> str:
    """用户写的拼音优先；单字带组词提示（长（长大））的按组词里的读音"""
    w, h = it["word"], it["hint"]
    if it["py"]:
        return it["py"]
    if len(w) == 1 and h and w in h and CN.search(h):
        sy = pinyin_of(h).split()
        if len(sy) == len(h):
            return sy[h.index(w)]
    return pinyin_of(w)


def load_items(a) -> list[dict]:
    src = hk.need_file(a.list, ".txt", ".md", ".docx", ".csv")
    items = parse_list(src)
    if not items:
        raise hk.UserError(f"{src.name} 里没找到词：一行一个词，或一行几个用空格、逗号隔开")
    if getattr(a, "group", None):
        items = [x for x in items if a.group in x["group"]]
        if not items:
            raise hk.UserError(f"没有叫「{a.group}」的分组")
    if getattr(a, "count", 0):
        items = items[: a.count]
    return items


def shuffled(items: list[dict], seed: int) -> list[dict]:
    """组内打乱，组的先后不变（听写纸按组排，序号才对得上）"""
    seed = seed or random.randrange(1, 10000)
    rnd, out = random.Random(seed), []
    for g in dict.fromkeys(x["group"] for x in items):
        part = [x for x in items if x["group"] == g]
        rnd.shuffle(part)
        out += part
    print(f"打乱了顺序（--seed {seed} 能再出一份一样的顺序）")
    return out


def write_order(items: list[dict], f: Path, head: str) -> Path:
    """本次的顺序存成词表：grade 用它批改，new / audio 也能直接用"""
    f = hk.new_path(f)
    lines, g = [f"// {head}"], None
    for i, it in enumerate(items, 1):
        if it["group"] != g and len({x["group"] for x in items}) > 1:
            g = it["group"]
            lines.append(f"# {g}")
        lines.append(f"{i}. {it['word']}" + (f"（{it['hint']}）" if it["hint"] and not is_en(items) else "")
                     + (f" {it['hint']}" if it["hint"] and is_en(items) else "") + (f" {it['py']}" if it["py"] else ""))
    f.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return f


def title_of(a, items) -> str:
    return a.title or Path(a.list).stem


# ---------------------------------------------------------------- 听写纸

def base_doc():
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    doc = Document()
    s = doc.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.left_margin = s.right_margin = Cm(1.8)
    s.top_margin = s.bottom_margin = Cm(1.6)
    st = doc.styles["Normal"]
    st.font.name = "宋体"
    st.font.size = Pt(12)
    st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")
    return doc


def heading(doc, title: str, sub: str = ""):
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(title)
    r.bold, r.font.size = True, Pt(17)
    if sub:
        q = doc.add_paragraph()
        q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        q.add_run(sub).font.size = Pt(11)


def no_border(table):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    tbl_pr = table._tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{side}")
        e.set(qn("w:val"), "nil")
        b.append(e)
    tbl_pr.append(b)


def boxes(cell, n: int, size_cm: float):
    """田字格：每个字一个正方形，四周实线、中间虚线十字（2×2 个小格拼成）"""
    from docx.enum.table import WD_ROW_HEIGHT_RULE
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    half = size_cm / 2
    t = cell.add_table(rows=2, cols=2 * n)
    t.autofit = False
    pr = t._tbl.tblPr
    for tag, attrs in (("w:tblW", {"w:w": str(int(size_cm * n * 567)), "w:type": "dxa"}),
                       ("w:tblLayout", {"w:type": "fixed"}), ("w:tblInd", {"w:w": "0", "w:type": "dxa"})):
        e = OxmlElement(tag)
        for k, v in attrs.items():
            e.set(qn(k), v)
        pr.append(e)
    for gc in t._tbl.tblGrid.findall(qn("w:gridCol")):
        gc.set(qn("w:w"), str(int(half * 567)))
    for r, row in enumerate(t.rows):
        row.height, row.height_rule = Cm(half), WD_ROW_HEIGHT_RULE.EXACTLY
        for c, tc in enumerate(row.cells):
            tc.width = Cm(half)
            tc.paragraphs[0].paragraph_format.space_after = Pt(0)
            bd = OxmlElement("w:tcBorders")
            sides = {"top": "single" if r == 0 else "dashed", "bottom": "single" if r == 1 else "dashed",
                     "left": "single" if c % 2 == 0 else "dashed", "right": "single" if c % 2 == 1 else "dashed"}
            for side, val in sides.items():
                e = OxmlElement(f"w:{side}")
                e.set(qn("w:val"), val)
                e.set(qn("w:sz"), "8" if val == "single" else "4")
                e.set(qn("w:color"), "444444" if val == "single" else "AAAAAA")
                bd.append(e)
            tc._tc.get_or_add_tcPr().append(bd)
    return t


def write_paper(items: list[dict], title: str, out: Path, mode: str, cols: int, box: bool) -> Path:
    """mode：听 = 空白、拼音 = 看拼音写词语、意思 = 看中文写英文"""
    from docx.shared import Cm, Pt
    en = is_en(items)
    doc = base_doc()
    sub = {"听": "听写", "拼音": "看拼音，写词语", "意思": "看中文，写英文"}[mode]
    heading(doc, title, f"{sub}　　姓名：________　日期：________　得分：______")
    groups = list(dict.fromkeys(x["group"] for x in items))
    n = 0
    for g in groups:
        part = [x for x in items if x["group"] == g]
        if len(groups) > 1:
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(8)
            p.add_run(f"【{g}】").bold = True
        k = cols if not en else min(cols, 2)
        t = doc.add_table(rows=(len(part) + k - 1) // k, cols=k)
        no_border(t)
        for i, it in enumerate(part):
            n += 1
            cell = t.cell(i // k, i % k)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(6)
            if mode == "拼音":
                p.add_run(f"{n}. ").font.size = Pt(10)
                r = p.add_run(py_for(it))
                r.font.size = Pt(13)
                r.font.name = "Arial"
            elif mode == "意思":
                p.add_run(f"{n}. {it['hint'] or '（没写意思）'}").font.size = Pt(11)
            else:
                p.add_run(f"{n}.").font.size = Pt(10)
            if box and not en:
                boxes(cell, max(1, len(CN.findall(it["word"])) or len(it["word"])), 1.35)
                cell.add_paragraph().paragraph_format.space_after = Pt(2)
            else:
                q = cell.add_paragraph("＿" * (14 if en else 8))
                q.paragraph_format.space_after = Pt(10)
    doc.add_page_break()
    heading(doc, title + "（答案）")
    n = 0
    for g in groups:
        part = [x for x in items if x["group"] == g]
        if len(groups) > 1:
            doc.add_paragraph().add_run(f"【{g}】").bold = True
        k = 3 if not en else 2
        t = doc.add_table(rows=(len(part) + k - 1) // k, cols=k)
        no_border(t)
        for i, it in enumerate(part):
            n += 1
            extra = it["hint"] if en else py_for(it)
            t.cell(i // k, i % k).paragraphs[0].add_run(f"{n}. {it['word']}" + (f"  {extra}" if extra else ""))
    for s in doc.sections:
        s.left_margin = s.right_margin = Cm(1.8)
    f = hk.new_path(out / f"{title}_{ {'拼音': '看拼音写词语', '意思': '看中文写英文'}.get(mode, '听写纸')}.docx")
    doc.save(str(f))
    return f


# ---------------------------------------------------------------- 批改

def norm(s: str, en: bool) -> str:
    if en:
        return re.sub(r"[\s\-]+", " ", s.strip().lower().replace("’", "'")).strip(" .")
    return re.sub(r"[\s，,。.、；;：:！!？?“”‘’\"'（）()【】\[\]…—\-_□]", "", s)


def diff_text(a: str, b: str, en: bool) -> str:
    if not b:
        return "没写"
    import difflib
    unit = "个字母" if en else "个字"
    if not en and len(a) == len(b) and set(a) == set(b):
        return "字都对，顺序颠倒了"
    sm = difflib.SequenceMatcher(None, a, b)
    if not any(blk.size for blk in sm.get_matching_blocks()):
        return f"写成了「{b}」，一个{unit[1:]}都不对"
    out = []
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        pos = f"第 {i1 + 1} {unit}" if i2 - i1 == 1 else f"第 {i1 + 1}～{i2} {unit}"
        if op == "delete":
            out.append(f"漏了{pos}「{a[i1:i2]}」")
        elif op == "insert":
            out.append(f"多了「{b[j1:j2]}」")
        elif op == "replace":
            out.append(f"{pos}「{a[i1:i2]}」写成了「{b[j1:j2]}」")
    return "；".join(out) or "不一样"


def split_answers(text: str, n: int, en: bool) -> tuple[dict[int, str] | None, list[str]]:
    """带序号的按序号对（{序号: 写的}）；不带序号的按顺序（列表）"""
    hits = list(re.finditer(r"(?:^|(?<=\s))(\d{1,3})\s*[.、)）:：]\s*", text))
    if len(hits) >= max(2, n // 3):
        out = {}
        for i, m in enumerate(hits):
            end = hits[i + 1].start() if i + 1 < len(hits) else len(text)
            out.setdefault(int(m.group(1)), text[m.end():end].strip())
        return out, []
    lines = [x.strip() for x in text.splitlines() if x.strip() and not x.strip().startswith(("#", "//"))]
    if len(lines) < n:
        sep = r"[,，;；、\n]+" if en else r"[\s,，;；、]+"
        lines = [x.strip() for x in re.split(sep, "\n".join(lines)) if x.strip()]
        if en and len(lines) < n:
            lines = " ".join(lines).split()
    return None, lines


def book_path(root: Path) -> Path:
    return root / BOOK


def load_book(root: Path) -> dict:
    try:
        return json.loads(book_path(root).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def save_book(root: Path, book: dict) -> None:
    root.mkdir(parents=True, exist_ok=True)
    t = book_path(root).with_suffix(".tmp")
    t.write_text(json.dumps(book, ensure_ascii=False, indent=1), encoding="utf-8")
    t.replace(book_path(root))


def write_wrong_book(book: dict, out: Path) -> Path:
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "错题本"
    ws.append(["词", "拼音 / 意思", "听写了几次", "错了几次", "最近一次写成", "错在哪", "最近错的时间", "最近一次对了吗"])
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="EDEDED")
    rows = sorted(((w, r) for w, r in book.items() if r.get("wrong")),
                  key=lambda x: (-x[1]["wrong"], x[1].get("last_ok", False), x[0]))
    for w, r in rows:
        ws.append([w, r.get("py", ""), r.get("tested", 0), r["wrong"], r.get("got", ""), r.get("why", ""),
                   r.get("last_wrong", ""), "对" if r.get("last_ok") else "错"])
        if not r.get("last_ok"):
            ws.cell(ws.max_row, 8).font = Font(color="C00000", bold=True)
    for col, w in zip("ABCDEFGH", (12, 18, 10, 9, 14, 34, 17, 12)):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(vertical="center", wrap_text=c.column == 6)
    ws.freeze_panes = "A2"
    wb.save(str(out))
    return out


def do_grade(items: list[dict], text: str, root: Path, label: str, record: bool = True) -> int:
    en = is_en(items)
    numbered, seq = split_answers(text, len(items), en)
    got = [(numbered or {}).get(i + 1, "") if numbered is not None else (seq[i] if i < len(seq) else "")
           for i in range(len(items))]
    extra = [f"{k}. {v}" for k, v in (numbered or {}).items() if not 1 <= k <= len(items)] if numbered is not None \
        else seq[len(items):]
    book, now = load_book(root), time.strftime("%Y-%m-%d %H:%M")
    wrong = []
    for i, (it, g) in enumerate(zip(items, got), 1):
        a, b = norm(it["word"], en), norm(g, en)
        r = book.setdefault(it["word"], {"tested": 0, "wrong": 0})
        r["tested"] += 1
        r["py"] = it["hint"] if en else py_for(it)
        if a == b:
            r["last_ok"] = True
            continue
        why = diff_text(a, b, en)
        r.update(wrong=r["wrong"] + 1, last_ok=False, got=g, why=why, last_wrong=now)
        wrong.append((i, it, g, why))
    right = len(items) - len(wrong)
    if not record:
        print(f"{label}（预览，没记进错题本）：共 {len(items)} 个，对 {right} 个，错 {len(wrong)} 个")
        for i, it, g, why in wrong:
            print(f"  ✘ {i}. {it['word']}：{why}" + (f"，认出来是「{g}」" if g else ""))
        return 0
    save_book(root, book)
    print(f"{label}：共 {len(items)} 个，对 {right} 个，错 {len(wrong)} 个，正确率 {right / len(items) * 100:.0f}%")
    for i, it, g, why in wrong:
        print(f"  ✘ {i}. {it['word']}（{it['hint'] if en else py_for(it)}）：{why}" + (f"，写的是「{g}」" if g else ""))
    if extra:
        print(f"  另有 {len(extra)} 条对不上号（多写了，或者序号超出词表）：" + "、".join(extra[:6]))
    if not numbered and len(seq) != len(items):
        print(f"  提示：词表 {len(items)} 个，交上来 {len(seq)} 个，是按顺序一个个对的。漏写的话后面会整体错位，"
              "最好写成「1. 苹果」这样带序号。")
    try:
        xl = write_wrong_book(book, root / "错题本.xlsx")   # 每次按记录重新生成
    except PermissionError:
        xl = write_wrong_book(book, hk.new_path(root / "错题本.xlsx"))  # Excel 正开着它
    again = [w for w, r in book.items() if r.get("wrong", 0) >= 2 and not r.get("last_ok")]
    print(f"错题本（所有听写累计）：{xl}")
    if again:
        print(f"错过 2 次以上、最近还没写对的 {len(again)} 个：" + "、".join(again[:15])
              + "。`wrong` 命令能把错题出成新词表再听写一遍。")
    return 0


# ---------------------------------------------------------------- 音频

def speak_lines(items: list[dict], repeat: int, number: bool, say_hint: bool) -> list[str]:
    en, out = is_en(items), []
    for i, it in enumerate(items, 1):
        w = it["word"]
        if en:
            body = " ".join([f"{w}."] * repeat) + (f" {it['hint']}。" if say_hint and it["hint"] else "")
            out.append((f"Number {i}. " if number else "") + body)
        else:
            one = f"{w}，{it['hint']}的{w}。" if it["hint"] and len(w) == 1 and w in it["hint"] else f"{w}。"
            out.append((f"第{cn_num(i)}个，" if number else "") + one * repeat)
    return out


def cn_num(n: int) -> str:
    if n <= 10:
        return NUMS[n]
    if n < 20:
        return "十" + (NUMS[n % 10] if n % 10 else "")
    if n < 100:
        return NUMS[n // 10] + "十" + (NUMS[n % 10] if n % 10 else "")
    return str(n)


def cache_dir(root: Path) -> Path:
    return root / ".音频缓存"


def cache_file(root: Path, voice: str, text: str) -> Path:
    h = hashlib.sha1(f"{AUDIO_MODEL}|{voice}|{text}".encode()).hexdigest()[:16]
    return cache_dir(root) / f"{h}.mp3"


def pcm(ff: str, src: Path) -> bytes:
    r = subprocess.run([ff, "-hide_banner", "-loglevel", "error", "-i", str(src), "-f", "s16le", "-ac", "1",
                        "-ar", str(RATE), "-"], capture_output=True)
    if r.returncode:
        raise hk.UserError(f"音频解码失败：{r.stderr.decode('utf-8', 'replace')[:160]}")
    return r.stdout


def mmss(sec: float) -> str:
    return f"{int(sec // 60)}:{int(sec % 60):02d}"


# ---------------------------------------------------------------- 命令

def out_root(a) -> Path:
    return Path(a.out).expanduser() if getattr(a, "out", None) else Path(OUT)


def cmd_new(a):
    items = load_items(a)
    if a.shuffle:
        items = shuffled(items, a.seed)
    en = is_en(items)
    mode = a.mode or "听"
    if mode == "拼音" and en:
        raise hk.UserError("英语单词没有拼音版，用 --mode 意思（看中文写英文）")
    if mode == "意思" and not en:
        raise hk.UserError("看中文写英文只用于英语单词；生字用 --mode 拼音")
    if mode == "意思" and not any(x["hint"] for x in items):
        raise hk.UserError("词表里没写中文意思（写成 apple 苹果），出不了看中文写英文")
    title = title_of(a, items)
    d = out_root(a) / title
    f = write_paper(items, title, d, mode, a.cols, a.box)
    print(f"做好了：{f}（第 1 页给孩子写，第 2 页是答案，打印时只打第 1 页）")
    if a.shuffle:
        print(f"这次的顺序：{write_order(items, d / f'{title}_本次顺序.txt', '打乱后的顺序，批改时用这个文件')}")
    if mode == "拼音" and not en:
        auto = [x["word"] for x in items if not x["py"] and any(len(heteronyms(c)) > 1 for c in x["word"])]
        if auto:
            print(f"有多音字、拼音是自动查的，打印前核对一下：" + "、".join(f"{w} {pinyin_of(w)}" for w in auto[:12]))
    return 0


def cmd_check(a):
    items = load_items(a)
    en = is_en(items)
    groups: dict[str, int] = {}
    for x in items:
        groups[x["group"]] = groups.get(x["group"], 0) + 1
    print(f"共 {len(items)} 个{'单词' if en else '词'}，{len(groups)} 组："
          + "、".join(f"{g} {n} 个" for g, n in groups.items()))
    seen, dup = set(), []
    for x in items:
        k = norm(x["word"], en)
        (dup.append(x["word"]) if k in seen else seen.add(k))
    if dup:
        print(f"重复的：{'、'.join(dict.fromkeys(dup))}")
    if en:
        no_hint = [x["word"] for x in items if not x["hint"]]
        odd = [x["word"] for x in items if not LATIN.match(x["word"])]
        if no_hint:
            print(f"没写中文意思的 {len(no_hint)} 个（出「看中文写英文」要有意思）：" + "、".join(no_hint[:12]))
        if odd:
            print(f"有不是字母的：{'、'.join(odd[:10])}")
        return 0
    singles = [x for x in items if len(x["word"]) == 1 and not x["hint"] and len(heteronyms(x["word"])) > 1]
    if singles:
        print("单个的多音字，只念一个字孩子分不清是哪个音，建议写组词提示，如「长（长大）」："
              + "、".join(f"{x['word']}（{' / '.join(heteronyms(x['word']))}）" for x in singles[:12]))
    multi = [x for x in items if len(x["word"]) > 1 and any(len(heteronyms(c)) > 1 for c in x["word"])]
    if multi:
        print("含多音字的词，看拼音版用的是这些读音，核对一下：" + "、".join(f"{x['word']} {py_for(x)}" for x in multi[:15]))
    bad = [x for x in items if x["py"] and pinyin_of(x["word"]) and
           re.sub(r"\s", "", x["py"]) != re.sub(r"\s", "", pinyin_of(x["word"]))]
    for x in bad:
        print(f"  ⚠ 「{x['word']}」写的拼音是 {x['py']}，查出来是 {pinyin_of(x['word'])}，以你写的为准")
    noncn = [x["word"] for x in items if not CN.search(x["word"])]
    if noncn:
        print(f"不是汉字的：{'、'.join(noncn[:10])}（拼音要跟在词后面，用空格隔开）")
    long = [x["word"] for x in items if len(x["word"]) > 6]
    if long:
        print(f"超过 6 个字的：{'、'.join(long[:8])}（是不是两个词没隔开？）")
    return 0


def cmd_grade(a):
    items = load_items(a)
    if a.text:
        text = a.text
    elif a.what:
        text = hk.read_text(hk.need_file(a.what, ".txt", ".md", ".docx"))
    else:
        raise hk.UserError("把孩子写的给我：文件（txt / Word）或者 --text \"1. 苹果 2. 香蕉\"；照片先用 scan 识别")
    return do_grade(items, text, out_root(a), a.title or Path(a.list).stem)


def cmd_wrong(a):
    root = out_root(a)
    book = load_book(root)
    words = [(w, r) for w, r in book.items() if r.get("wrong", 0) >= a.min and (a.all or not r.get("last_ok"))]
    if not words:
        print(f"没有符合的错题（错 {a.min} 次以上{'' if a.all else '、最近还没写对'}）。" + ("" if book else "还没批改过。"))
        return 0
    words.sort(key=lambda x: -x[1]["wrong"])
    for en in (False, True):
        part = [(w, r) for w, r in words if bool(CN.search(w)) != en]
        if not part:
            continue
        f = hk.new_path(root / f"复习{'单词' if en else '词表'}_{time.strftime('%m%d')}.txt")
        f.write_text(f"// 错题复习：错 {a.min} 次以上{'' if a.all else '、最近还没写对'}，共 {len(part)} 个\n"
                     + "\n".join(f"{w} {r.get('py', '')}".strip() if en else w for w, r in part) + "\n",
                     encoding="utf-8")
        print(f"复习{'单词' if en else '词表'}：{f}（{len(part)} 个：{'、'.join(w for w, _ in part[:15])}）")
    print("拿它再出一份听写纸（new）或听写音频（audio）。")
    return 0


def cmd_audio(a):
    items = load_items(a)
    if a.shuffle:
        items = shuffled(items, a.seed)
    en = is_en(items)
    voice_name = a.voice or ("英文女声" if en else "女声")
    if voice_name not in VOICES:
        raise hk.UserError(f"没有「{voice_name}」，可选：{'、'.join(VOICES)}")
    voice = VOICES[voice_name]
    repeat = max(1, min(3, a.repeat))
    gap = max(1.0, min(20.0, a.gap))
    lines = speak_lines(items, repeat, not a.no_number, en and not a.no_hint)
    root = out_root(a)
    todo = [t for t in dict.fromkeys(lines) if not cache_file(root, voice, t).exists()]
    chars = sum(len(t) for t in todo)
    title = title_of(a, items)
    est_min = (sum(len(t) for t in lines) / 4 + len(lines) * gap + 3) / 60
    sample = "；".join(lines[:2]) + ("…" if len(lines) > 2 else "")
    if not todo:
        print("这些词都念过（有缓存），不用再调接口，不扣费。")
    elif not pay.quote(f"听写音频《{title}》：{len(items)} 个，每个念 {repeat} 遍，念完停 {gap:g} 秒写，"
                       f"{voice_name}，全长约 {mmss(est_min * 60)}",
                       chars * AUDIO_UNIT, f"要念的文字 {chars} 字（如：{sample}）",
                       a.yes, note=f"配音按字数计费，每千字约 ¥{AUDIO_UNIT * 1000:.2f}"
                       + (f"；{len(lines) - len(todo)} 句念过、用缓存不收钱" if len(todo) < len(lines) else "")):
        return 0
    ff = pay.ffmpeg()
    key = before = None
    if todo:
        key, before = pay.begin(chars * AUDIO_UNIT)
        cache_dir(root).mkdir(parents=True, exist_ok=True)
        done = [0]

        def one(t):
            data = pay.tts(AUDIO_MODEL, voice, t, key)
            cache_file(root, voice, t).write_bytes(data)
            done[0] += 1
            print(f"  [{done[0]}/{len(todo)}] {t[:24]}", flush=True)

        try:
            with ThreadPoolExecutor(4) as ex:
                list(ex.map(one, todo))
        except hk.UserError as e:
            n = sum(cache_file(root, voice, t).exists() for t in todo)
            raise hk.UserError(f"{e}。已经念好的 {n} 句存着了，重跑同一条命令只补没念的") from None
    silence = lambda s: b"\0\0" * int(RATE * s)  # noqa: E731
    buf, marks, t = bytearray(silence(2.5)), [], 2.5
    for it, line in zip(items, lines):
        marks.append(t)
        clip = pcm(ff, cache_file(root, voice, line))
        buf += clip + silence(gap)
        t += len(clip) / 2 / RATE + gap
    d = root / title
    d.mkdir(parents=True, exist_ok=True)
    mp3 = hk.new_path(d / f"{title}_听写音频.mp3")
    r = subprocess.run([ff, "-hide_banner", "-loglevel", "error", "-y", "-f", "s16le", "-ar", str(RATE), "-ac", "1",
                        "-i", "-", "-c:a", "libmp3lame", "-b:a", "64k", str(mp3)], input=bytes(buf), capture_output=True)
    if r.returncode or not mp3.exists():
        raise hk.UserError(f"拼音频失败：{r.stderr.decode('utf-8', 'replace')[:200]}")
    order = write_order(items, d / f"{title}_听写顺序.txt", f"《{title}》听写音频的顺序（批改用这个文件）")
    with order.open("a", encoding="utf-8") as fp:
        fp.write("// 每个词开始念的时间：" + "  ".join(f"{i}) {mmss(s)}" for i, s in enumerate(marks, 1)) + "\n")
    print(f"做好了：{mp3}（{len(items)} 个，{mmss(t)}）")
    print(f"顺序和时间点：{order}（批改用这个文件当词表）")
    print("请本人先听一遍：有没有念错音（多音字），停的时间够不够写。")
    if key:
        pay.finish(key, before)
    return 0


def cmd_scan(a):
    files = [hk.need_file(p, ".jpg", ".jpeg", ".png", ".webp", ".bmp") for p in a.files]
    items = load_items(a) if a.list else None
    cost = len(files) * SCAN_UNIT
    if not pay.quote(f"识别 {len(files)} 张听写纸照片上写的字" + ("，再按词表批改" if items else ""), cost,
                     f"{len(files)} 张照片（压缩到长边 2000 像素）", a.yes,
                     note=f"识图按用量计费，按每张约 ¥{SCAN_UNIT:.2f} 估"):
        return 0
    key, before = pay.begin(cost)
    prompt = ("这是孩子的听写纸（手写）。按序号照抄孩子写的内容，一行一条，写成「1. 内容」。"
              "照原样抄，写错的字、错别字、拼错的单词都原样保留，不要改正；认不出的字写「□」；没写的序号写「1. 」留空。"
              "印刷的标题、姓名栏、拼音提示不要抄。只输出抄写结果。")
    if items:
        prompt += f"这张纸一共 {len(items)} 题。"
    texts = []
    for i, f in enumerate(files, 1):
        print(f"  [{i}/{len(files)}] {f.name}", flush=True)
        txt, _ = pay.chat(SCAN_MODEL, [{"type": "text", "text": prompt}, pay.image_part(f)], key,
                          max_tokens=2000, temperature=0)
        texts.append(txt)
    pay.finish(key, before)
    root = out_root(a)
    root.mkdir(parents=True, exist_ok=True)
    out = hk.new_path(root / f"识别_{files[0].stem}.txt")
    out.write_text("\n".join(texts) + "\n", encoding="utf-8")
    print(f"识别结果：{out}")
    print("机器认手写字会认错（尤其是形近字、写得潦草的），请本人对着照片核对、改好这个文件。")
    if items:
        print("\n按识别结果先对一遍（核对、改好识别结果后用 grade 正式批改，才记进错题本）：")
        do_grade(items, "\n".join(texts), root, a.title or Path(a.list).stem, record=False)
    return 0


def doctor():
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    for mod, why in (("docx", "听写纸"), ("openpyxl", "错题本"), ("pypinyin", "拼音"),
                     ("PIL", "识别照片"), ("imageio_ffmpeg", "听写音频")):
        try:
            __import__(mod)
            print(f"  {mod}：有（{why}）")
        except ImportError:
            print(f"  {mod}：没有（{why}用不了）")
    print("Key：" + ("已配置" if pay.get_key() else "还没配（出听写音频、识别照片时才要）"))
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="dict.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def lst(c):
        c.add_argument("list", help="词表：txt / md / docx")
        c.add_argument("--group", help="只要这一组")
        c.add_argument("--count", type=int, default=0, help="只要前几个")
        c.add_argument("--title")
        c.add_argument("--out", help=f"放在哪个文件夹（默认「{OUT}」）")

    c = s.add_parser("new", help="出听写纸、看拼音写词语 + 答案")
    lst(c)
    c.add_argument("--mode", choices=["听", "拼音", "意思"], default="听")
    c.add_argument("--box", action="store_true", help="田字格，一个字一格")
    c.add_argument("--cols", type=int, default=4)
    c.add_argument("--shuffle", action="store_true")
    c.add_argument("--seed", type=int, default=0)
    c = s.add_parser("check", help="检查词表")
    lst(c)
    c = s.add_parser("grade", help="批改、记错题本")
    lst(c)
    c.add_argument("what", nargs="?", help="孩子写的：txt / md / docx")
    c.add_argument("--text")
    c = s.add_parser("wrong", help="错题出成复习词表")
    c.add_argument("--min", type=int, default=1, help="错几次以上")
    c.add_argument("--all", action="store_true", help="最近写对了的也要")
    c.add_argument("--out")
    c = s.add_parser("audio", help="出听写音频（要 Key）")
    lst(c)
    c.add_argument("--voice", help="、".join(VOICES))
    c.add_argument("--repeat", type=int, default=2)
    c.add_argument("--gap", type=float, default=6.0)
    c.add_argument("--no-number", action="store_true")
    c.add_argument("--no-hint", action="store_true", help="英语不念中文意思")
    c.add_argument("--shuffle", action="store_true")
    c.add_argument("--seed", type=int, default=0)
    c.add_argument("--yes", action="store_true")
    c = s.add_parser("scan", help="识别听写纸照片（要 Key）")
    c.add_argument("files", nargs="+")
    c.add_argument("--list", help="给词表就接着批改")
    c.add_argument("--group")
    c.add_argument("--count", type=int, default=0)
    c.add_argument("--title")
    c.add_argument("--out")
    c.add_argument("--yes", action="store_true")
    return hk.run(p, {"new": cmd_new, "check": cmd_check, "grade": cmd_grade, "wrong": cmd_wrong,
                      "audio": cmd_audio, "scan": cmd_scan}, argv)


if __name__ == "__main__":
    sys.exit(main())
