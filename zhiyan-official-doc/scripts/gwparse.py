"""读取初稿（.docx / .txt / .md），按公文要素识别每一段：标题、主送机关、正文、层次标题、附件说明、署名、成文日期、附注、附件、版记。"""
from __future__ import annotations

import copy
import re
from dataclasses import dataclass, field
from pathlib import Path

from docxlib import W, Mt, Numbering, Styles, UserError, _in, iter_blocks, label_blocks, xp

# ----------------------------------------------------------------------
# 正则
# ----------------------------------------------------------------------

DOC_TYPES = ["请示报告", "报告请示", "复函", "通知", "请示", "报告", "纪要", "函", "通报", "意见", "批复", "决定", "公告", "通告",
             "决议", "命令", "议案", "公报"]
TYPE_RE = re.compile(r"(" + "|".join(DOC_TYPES) + r")[。.！!]?$")
CN = "一二三四五六七八九十"
H_RE = {
    1: re.compile(rf"^[{CN}]{{1,3}}、"),
    2: re.compile(rf"^（[{CN}]{{1,3}}）(?![、.．])"),
    3: re.compile(r"^\d{1,2}[.．](?!\d)"),
    4: re.compile(r"^（\d{1,2}）(?![、.．])"),
}
# 不规范的写法：(级别, 正则, 说明)
H_BAD = [
    (2, re.compile(rf"^[（(][{CN}]{{1,3}}[）)][、.．，,]"), "「（一）」这类序号后面不再加标点"),
    (2, re.compile(rf"^\([{CN}]{{1,3}}\)|^（[{CN}]{{1,3}}\)|^\([{CN}]{{1,3}}）"), "序号用了半角括号，应为全角括号，如「（一）」"),
    (4, re.compile(r"^[（(]\d{1,2}[）)][、.．，,]"), "「（1）」这类序号后面不再加标点"),
    (4, re.compile(r"^\(\d{1,2}\)|^（\d{1,2}\)|^\(\d{1,2}）"), "序号用了半角括号，应为全角括号，如「（1）」"),
    (1, re.compile(rf"^[{CN}]{{1,3}}[.．，,]"), "汉字序号后应为顿号，如「一、」"),
    (3, re.compile(r"^\d{1,2}、"), "阿拉伯数字序号后应为下脚点，如「1.」"),
    (4, re.compile(r"^\d{1,2}[)）]"), "应写作带全角括号的「（1）」"),
    (4, re.compile(r"^[①②③④⑤⑥⑦⑧⑨⑩]"), "带圈数字不是 GB/T 9704 列出的层次序数"),
]
DATE_ANY = re.compile(r"^(?:[\d０-９]{2,4}|[〇○零一二三四五六七八九Ｏ]{2,4}|【待填写】)\s*年\s*(?:[\d０-９]{1,2}|[一二三四五六七八九十]{1,3}|【待填写】)\s*月"
                      r"\s*(?:[\d０-９]{1,2}|[一二三四五六七八九十]{1,3}|【待填写】)\s*日$")
DATE_LOOSE = re.compile(r"^\d{4}\s*[.\-/／．]\s*\d{1,2}\s*[.\-/／．]\s*\d{1,2}$")
DATE_PLACEHOLDER = re.compile(r"^(成文日期[:：]?)?【待填写】$")
MARK_RE = re.compile(r"^(\d{6}|(绝密|机密|秘密)(★.*)?|特急|加急|特提|平急)$")
DOCNO_RE = re.compile(r"(〔|\[|［|【|\(|（|﹝)\s*(\d{4}|【待填写】)\s*(〕|\]|］|】|\)|）|﹞).*号$|【待填写】号$|发文字号")
SIGNER_RE = re.compile(r"^签发人[:：]")
ATTACH_HEAD = re.compile(r"^附件\s*([0-9０-９]{1,2}|[一二三四五六七八九十]{1,2})?\s*$")
ATTACH_NOTE = re.compile(r"^附件\s*[0-9]{0,2}\s*[:：]")
ATTACH_CONT = re.compile(r"^\d{1,2}\s*[.．、]\s*\S")
CC_RE = re.compile(r"^抄送\s*[:：]")
ISSUER_RE = re.compile(r"印发$")
ANNOT_RE = re.compile(r"^[（(].*[）)]$")
MINUTES_RE = re.compile(r"^(出席|列席|请假|缺席)\s*[:：]")
ORG_END = re.compile(r"(大学|学院|学校|各单位|各部门|部门|处|办|办公室|委员会|研究院|研究生院|中心|所|厅|局|部|委|院系|各学院|各位)$")


@dataclass
class Item:
    kind: str          # p / tbl
    text: str
    pos: str           # 原文位置：第 N 段 / 第 N 行 / 表格 N
    role: str = "body"
    level: int = 0     # 结构层次 1-4
    head_len: int = 0  # 层次标题部分的字数（标题和正文同段时）
    bad: str = ""      # 层次序数写法问题
    el: object = None  # docx 表格元素（已复制）
    rows: list = field(default_factory=list)  # Markdown 表格
    region: str = "main"  # main / attach


@dataclass
class Draft:
    src: Path
    fmt: str            # docx / txt / md
    items: list
    orig_text: str = ""  # 比对用原文文字
    notes: list = field(default_factory=list)
    tables: int = 0
    doc: object = None


# ----------------------------------------------------------------------
# 读取
# ----------------------------------------------------------------------

def _decode(path: Path) -> str:
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "gb18030"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    raise UserError(f"「{path.name}」的文字编码无法识别。请用记事本或 VS Code 打开，另存为 UTF-8 编码再试。")


def _para_lines(p, label=""):
    """段落里看得见的文字，按软回车拆成多行；Word 自动编号写成文字放在开头。"""
    buf = [label]
    lines = []
    for el in p.iter():
        tag = el.tag
        if tag == W("t"):
            if not _in(el, (W("del"), W("txbxContent"))) and not _in(el, (W("instrText"),)):
                buf.append(el.text or "")
        elif tag == W("tab") and el.getparent().tag == W("r"):
            buf.append("\t")
        elif tag in (W("br"), W("cr")) and el.getparent().tag == W("r"):
            if el.get(W("type")) in (None, "textWrapping", "page"):
                lines.append("".join(buf))
                buf = []
        elif tag == W("sym"):
            buf.append(el.get(W("char")) or "?")
        elif tag == W("noBreakHyphen"):
            buf.append("-")
    lines.append("".join(buf))
    return lines


def _num_labels(doc, st):
    num = Numbering(doc, st)
    return {p: num.label(p) for p in doc.element.body.iter(W("p"))}


def read_docx(path: Path, strict=True) -> Draft:
    """strict：排版时为真，遇到图片、文本框、公式、脚注直接报错；只做检查时为假，忽略这些内容。"""
    from docx import Document
    if path.name.startswith("~$"):
        raise UserError(f"「{path.name}」是 Word 打开文档时产生的临时文件，请选择文件本身。")
    try:
        doc = Document(str(path))
    except Exception:
        raise UserError(f"「{path.name}」打不开。可能文件已损坏、设置了打开密码，或者不是真正的 Word 文件。"
                        "请用 Word 打开后另存为一份新的 .docx 再试。")
    body = doc.element.body
    if strict and xp(body, ".//w:ins | .//w:del | .//w:moveFrom | .//w:moveTo"):
        raise UserError("初稿里还有未处理的修订（修订模式下的增删痕迹）。请在 Word 里点「审阅 → 接受 → 接受所有修订」，保存后再运行。")
    n_img = len(xp(body, ".//w:drawing | .//w:pict | .//w:object"))
    if n_img and strict:
        raise UserError(f"初稿里有 {n_img} 处图片、文本框或嵌入对象。公文排版只处理文字和表格：请把图片移到单独的附件文件里，"
                        "或者把文本框里的文字复制成普通段落，再运行。")
    if strict and xp(body, ".//m:oMath | .//w:footnoteReference | .//w:endnoteReference"):
        raise UserError("初稿里有公式或脚注、尾注。公文一般不用这些；请改成正文文字（如在句末加括号说明）后再运行。")
    st = Styles(doc.styles.element)
    labels = _num_labels(doc, st)
    items, n_tbl = [], 0
    for lab, el in label_blocks(body):
        if el.tag == W("tbl"):
            n_tbl += 1
            t = copy.deepcopy(el)
            for p_new, p_old in zip(t.iter(W("p")), el.iter(W("p"))):
                lb = labels.get(p_old, "")
                if lb:
                    p_new.set("zylabel", lb)
            txt = "".join("".join(_para_lines(p, labels.get(p, ""))) for p in el.iter(W("p")))
            items.append(Item("tbl", txt, f"表格 {n_tbl}", role="table", el=t))
            continue
        if el.tag != W("p"):
            continue
        for ln in _para_lines(el, labels.get(el, "")):
            items.append(Item("p", ln, f"第 {lab[1:]} 段"))
    from docxlib import stream, squash
    orig = squash("".join(t for _, t in stream(doc, st)))
    d = Draft(path, "docx", items, orig_text=orig, tables=n_tbl, doc=doc)
    return d


MD_TABLE_SEP = re.compile(r"^\|?\s*:?-{3,}:?\s*(\|\s*:?-{3,}:?\s*)*\|?\s*$")


def read_text(path: Path, md: bool) -> Draft:
    text = _decode(path)
    items, notes, n_tbl = [], [], 0
    lines = text.splitlines()
    i = 0
    stripped = 0
    in_code = False
    while i < len(lines):
        ln = lines[i].rstrip()
        pos = f"第 {i + 1} 行"
        if md:
            if ln.strip().startswith("```"):
                in_code = not in_code
                stripped += 1
                i += 1
                continue
            if ln.strip().startswith("|") and not in_code:
                rows = []
                start = i
                while i < len(lines) and lines[i].strip().startswith("|"):
                    r = lines[i].strip()
                    if not MD_TABLE_SEP.match(r):
                        rows.append([c.strip() for c in r.strip("|").split("|")])
                    i += 1
                n_tbl += 1
                items.append(Item("tbl", "".join("".join(r) for r in rows), f"第 {start + 1} 行（表格）", role="table",
                                  rows=rows))
                continue
            new = re.sub(r"^\s{0,3}#{1,6}\s+", "", ln)
            new = re.sub(r"^\s{0,3}>\s?", "", new)
            new = re.sub(r"^\s{0,3}[-*+]\s+(?=\S)", "", new)
            new = new.replace("**", "").replace("__", "")
            if re.fullmatch(r"\s*([-*_]\s*){3,}", new):
                new = ""
            if new != ln:
                stripped += 1
            ln = new
        items.append(Item("p", ln, pos))
        i += 1
    if stripped:
        notes.append(f"去掉了 {stripped} 处 Markdown 标记（#、**、- 、> 等），文字不变")
    orig = re.sub(r"[\s　\xa0​﻿]+", "", "".join(it.text for it in items))
    return Draft(path, "md" if md else "txt", items, orig_text=orig, notes=notes, tables=n_tbl)


def read_draft(path: Path, strict=True) -> Draft:
    if not path.exists():
        raise UserError(f"找不到文件「{path}」。请检查文件名和路径（路径里有空格时要用英文引号括起来）。")
    suf = path.suffix.lower()
    if suf == ".doc":
        raise UserError("这是旧版 .doc 文件。请先用 Word 或 WPS 打开，「另存为」.docx 格式，再用新文件运行。")
    if suf == ".docx":
        return read_docx(path, strict)
    if suf in (".txt", ".md", ".markdown"):
        return read_text(path, suf != ".txt")
    raise UserError(f"「{path.name}」的格式不支持。初稿请用 .docx、.txt 或 .md。")


# ----------------------------------------------------------------------
# 识别
# ----------------------------------------------------------------------

def clean(s: str) -> str:
    return re.sub(r"[\s　\xa0]+", "", s)


def width(s: str) -> float:
    """按字宽计：汉字和全角符号 1，半角字符 0.5。"""
    return sum(0.5 if ord(c) < 0x2000 else 1 for c in s if c not in " \t")


def heading_level(t: str):
    for lv in (2, 4, 1, 3):
        m = H_RE[lv].match(t)
        if m:
            return lv, ""
    for lv, rx, why in H_BAD:
        if rx.match(t):
            return lv, why
    return 0, ""


def _head_len(t: str, lv: int):
    """层次标题和正文写在同一段时，标题部分到第一个句号（或冒号）为止。"""
    if lv not in (1, 2):
        return len(t)
    for sep in ("。", "："):
        k = t.find(sep)
        if 0 < k < len(t) - 1 and k <= 40:
            return k + 1
    return len(t)


def is_date(t):
    c = clean(t)
    return bool(DATE_ANY.match(c) or DATE_LOOSE.match(c) or DATE_PLACEHOLDER.match(c))


def doc_type_of(title: str):
    m = TYPE_RE.search(clean(title))
    return m.group(1) if m else None


def classify(d: Draft):
    items = [it for it in d.items if it.kind == "tbl" or clean(it.text)]
    for it in items:
        if it.kind == "p":
            it.text = it.text.strip(" \t　\xa0")
    d.items = items
    n = len(items)
    i = 0
    while i < n and items[i].kind == "p" and MARK_RE.match(clean(items[i].text)):
        items[i].role = "mark"
        i += 1
    # 标题
    ti = None
    for j in range(i, min(n, i + 6)):
        it = items[j]
        if it.kind != "p" or len(clean(it.text)) > 80:
            continue
        c = clean(it.text)
        if doc_type_of(c) and not DOCNO_RE.search(c) and not c.endswith("：") or c.startswith("关于"):
            ti = j
            break
    if ti is None and i < n and items[i].kind == "p" and len(clean(items[i].text)) <= 40 and "。" not in items[i].text:
        ti = i
    title_end = ti
    if ti is not None:
        for j in range(i, ti):
            c = clean(items[j].text)
            items[j].role = "signer" if SIGNER_RE.match(c) else ("doc_number" if DOCNO_RE.search(c) else "head")
        items[ti].role = "title"
        if not doc_type_of(items[ti].text) and ti + 1 < n and items[ti + 1].kind == "p":
            nx = clean(items[ti + 1].text)
            if doc_type_of(nx) and len(nx) <= 30 and not nx.endswith("："):
                items[ti + 1].role = "title"
                title_end = ti + 1
    k = (title_end + 1) if title_end is not None else i
    # 主送机关
    if k < n and items[k].kind == "p":
        c = clean(items[k].text)
        if len(c) <= 80 and "。" not in c and (c.endswith("：") or c.endswith(":") or (ORG_END.search(c) and len(c) <= 40)):
            items[k].role = "recipient"
            k += 1
    # 附件正文开始位置：成文日期之后单独一行的「附件1」
    dates = [j for j in range(k, n) if items[j].kind == "p" and is_date(items[j].text)]
    att = next((j for j in range(k, n) if items[j].kind == "p" and ATTACH_HEAD.match(clean(items[j].text))
                and any(x < j for x in dates)), None)
    before = [x for x in dates if att is None or x < att]
    date_idx = before[-1] if before else None
    main_end = att if att is not None else n
    # 版记（抄送、印发），可能在附件后，也可能写在正文末尾
    for j in range(k, n):
        it = items[j]
        if it.kind != "p":
            continue
        c = clean(it.text)
        if CC_RE.match(c):
            it.role = "cc"
        elif ISSUER_RE.search(c) and re.search(r"(\d{4}|【待填写】)年", c) and len(c) <= 60:
            it.role = "issuer"
    # 主体末尾：附注、成文日期、署名
    j = main_end - 1
    while j >= k and items[j].role in ("cc", "issuer"):
        j -= 1
    annots = []
    while j >= k and items[j].kind == "p" and ANNOT_RE.match(clean(items[j].text)) and date_idx is not None and j > date_idx:
        annots.append(j)
        j -= 1
    for a in annots:
        items[a].role = "annot"
    if date_idx is not None and date_idx < main_end:
        items[date_idx].role = "date"
        s = date_idx - 1
        sig = 0
        while s >= k and sig < 2 and items[s].kind == "p":
            c = clean(items[s].text)
            if len(c) > 30 or "。" in c or c.endswith("：") or heading_level(c)[0] or ATTACH_NOTE.match(c) \
                    or ATTACH_CONT.match(c) or items[s].role != "body":
                break
            items[s].role = "signature"
            sig += 1
            s -= 1
    # 附件说明
    body_end = next((j for j in range(k, main_end) if items[j].role in ("signature", "date")), main_end)
    j = k
    while j < body_end:
        it = items[j]
        if it.kind == "p" and it.role == "body" and ATTACH_NOTE.match(clean(it.text)):
            it.role = "attach_note"
            j += 1
            while j < body_end and items[j].kind == "p" and items[j].role == "body" and ATTACH_CONT.match(clean(items[j].text)):
                items[j].role = "attach_note_cont"
                j += 1
            continue
        j += 1
    # 附件
    if att is not None:
        expect_title = False
        for j in range(att, n):
            it = items[j]
            it.region = "attach"
            if it.role in ("cc", "issuer"):
                continue
            if it.kind == "p" and ATTACH_HEAD.match(clean(it.text)):
                it.role = "attach_head"
                expect_title = True
                continue
            if expect_title and it.kind == "p" and len(clean(it.text)) <= 60 and "。" not in it.text:
                it.role = "attach_title"
                expect_title = False
                continue
            expect_title = False
    # 层次标题、纪要出席人员
    for it in items:
        if it.kind != "p" or it.role != "body":
            continue
        c = it.text
        if MINUTES_RE.match(clean(c)):
            it.role = "minutes"
            it.head_len = c.find("：") + 1 if "：" in c else c.find(":") + 1
            continue
        lv, bad = heading_level(clean(c))
        if lv:
            it.level, it.bad = lv, bad
            it.head_len = _head_len(c, lv)
    return d


def guess_type(d: Draft):
    t = "".join(it.text for it in d.items if it.role == "title")
    ty = doc_type_of(t)
    if ty == "复函":
        return "函"
    return ty
