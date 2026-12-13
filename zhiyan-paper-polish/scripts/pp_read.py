"""读论文 Word：按段拆出要润色的部分，其余（参考文献、表格、目录、作者信息、页眉页脚、公式段）不动。

每段交给 zy_revise.parse 拆成文字和占位符；带格式的内容整块保护。
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path

import zy_revise as zr

CJK = re.compile(r"[㐀-鿿]")
LATIN_WORD = re.compile(r"[A-Za-z]{2,}")
WORD = re.compile(r"[A-Za-z]+(?:['’\-][A-Za-z]+)*|\d+(?:[.,]\d+)*")
REF_HEAD = re.compile(r"^(?:[\dIVX.\s]*)(references?|bibliography|works cited|literature cited|reference list|参考文献)\s*[:：]?$", re.I)
ABSTRACT = re.compile(r"^\s*(abstract|summary)\b", re.I)
KEYWORDS = re.compile(r"^\s*(key\s*words?|index terms|关键词)\s*[:：—-]", re.I)
FRONT_LINE = re.compile(r"@|^\s*(\*|†|‡|§)?\s*(corresponding author|correspondence|e-?mail|orcid|received|accepted|"
                        r"published|citation|copyright|©|doi)\b", re.I)
BACK_HEAD = re.compile(r"^(?:[\dIVX.\s]*|[A-Z][.:]\s*)(appendix|appendices|acknowledg(?:e)?ments?|supplementary|supporting information|"
                       r"author contributions|data availability|funding|conflicts? of interest|competing interests|abbreviations)\b",
                       re.I)
NAMED_HEAD = re.compile(
    r"^(?:[\dIVX]+(?:\.\d+)*\.?\s+|[A-Z]\.\s+)?(?:abstract|introduction|background|related work|methods?|materials and methods|"
    r"experimental(?: section| methods)?|results?|results and discussion|discussion|conclusions?|limitations|"
    r"summary|future work|methodology|theory|literature review)\s*[:：]?$", re.I)
NUM_HEAD = re.compile(r"^(?:\d+(?:\.\d+){0,3}\.?|[IVX]{1,5}\.|[A-Z]\.)\s+[A-Z]")
REF_STYLE = re.compile(r"bibliograph|reference|endnote|zotero|literatur", re.I)
TOC_STYLE = re.compile(r"^(toc|table of contents|目录)", re.I)
CAPTION = re.compile(r"^\s*(?:supplementa(?:ry|l)\s+|extended\s+data\s+)?(figure|fig\.?|table|scheme|algorithm|box)\s*"
                     r"S?\d+[A-Za-z]?\s*[.:|—–-]", re.I)
REVISION_MSG = ("论文里还有未处理的修订（修订模式下的增删痕迹）。请在 Word 里点「审阅 → 接受 → 接受所有修订」"
                "（WPS：「审阅 → 接受 → 接受对文档所做的所有修订」），保存后再运行。")


class UserError(Exception):
    pass


@dataclass
class Unit:
    """一段要润色的文字。"""
    pi: int            # 正文里第几个段落（从 0 起，只数 body 直属的 w:p）
    kind: str          # body / caption / title / abstract
    section: str       # 所在的节（最近的标题）
    no: int            # 节里第几段（从 1 起）
    para: zr.Para
    words: int

    @property
    def where(self) -> str:
        name = {"caption": "图表标题", "title": "论文标题"}.get(self.kind)
        if name:
            return name if self.kind == "title" else f"{name}（{snip(self.para.text, 24)}）"
        return f"{self.section or '正文开头'} 第 {self.no} 段"


@dataclass
class Skipped:
    pi: int
    reason: str
    text: str


@dataclass
class Paper:
    path: Path
    doc: object
    units: list[Unit]
    skipped: list[Skipped]
    tables: int
    footnotes: int
    words: int = 0
    stats: dict = field(default_factory=dict)


def snip(s: str, n: int = 40) -> str:
    s = re.sub(r"\s+", " ", s).strip()
    return s if len(s) <= n else s[:n] + "…"


def count_words(s: str) -> int:
    return len(WORD.findall(s))


def style_name(p) -> str:
    try:
        return p.style.name if p.style is not None else ""
    except (KeyError, AttributeError):
        return ""


def is_heading(text: str, style: str) -> bool:
    t = text.strip()
    if not t or len(t) > 150:
        return False
    st = style.lower()
    if st.startswith(("heading", "标题")) or re.match(r"^(title|subtitle)$", st):
        return True
    if NAMED_HEAD.match(t) or REF_HEAD.match(t) or BACK_HEAD.match(t) and len(t) <= 60:
        return True
    if NUM_HEAD.match(t) and len(t) <= 100 and not t.rstrip().endswith((".", ",", ";", ":")):
        return True
    letters = re.sub(r"[^A-Za-z]", "", t)
    return len(letters) >= 4 and letters.isupper() and len(t) <= 60


def front_like(s: str) -> bool:
    """没有摘要标记时，第一个标题之前的短行（作者、单位）：不以句号结尾、没有完整句子。"""
    return len(s) < 250 and not re.search(r"[a-z]{3,}[.!?](\s|$)", s)


def open_paper(path: Path):
    from docx import Document
    path = Path(path)
    if not path.exists():
        raise UserError(f"找不到文件「{path}」")
    suf = path.suffix.lower()
    if suf == ".doc":
        raise UserError("这是旧版 .doc 文件。请先用 Word 或 WPS 打开，「另存为」.docx 格式，再用新文件运行")
    if suf in (".tex", ".pdf", ".md", ".txt"):
        raise UserError(f"现在只支持 Word（.docx）。{suf} 请先转成 Word；LaTeX 稿会在后面的版本支持")
    if suf != ".docx":
        raise UserError(f"「{path.name}」不是 .docx 文件")
    if path.name.startswith("~$"):
        raise UserError(f"「{path.name}」是 Word 打开文档时产生的临时文件，请选择论文本身")
    try:
        doc = Document(str(path))
    except Exception:  # noqa: BLE001
        raise UserError(f"「{path.name}」打不开。可能文件已损坏、设置了打开密码，或者不是真正的 Word 文件。"
                        "请用 Word 打开后另存为一份新的 .docx 再试") from None
    roots = [doc.element.body] + [part.element for part in story_parts(doc)]
    if any(zr.has_revisions(r) for r in roots):
        raise UserError(REVISION_MSG)
    return doc


def story_parts(doc):
    """页眉页脚、脚注、尾注这些不送模型的部分（只用来查修订、排修订编号）。"""
    out = []
    for rel in doc.part.rels.values():
        if rel.is_external:
            continue
        part = rel.target_part
        if re.search(r"(header|footer|footnotes|endnotes)\d*\.xml$", str(part.partname)) and hasattr(part, "element"):
            out.append(part)
    return out


def count_notes(doc) -> int:
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    n = 0
    for rel in doc.part.rels.values():
        if rel.reltype in (RT.FOOTNOTES, RT.ENDNOTES):
            n += len(re.findall(rb'<w:(?:footnote|endnote) (?![^>]*w:type="(?:separator|continuationSeparator|continuationNotice)")',
                                rel.target_part.blob))
    return n


def read_paper(path: Path) -> Paper:
    from docx.text.paragraph import Paragraph
    doc = open_paper(path)
    fmt = zr.style_checker(doc.styles.element)
    body = doc.element.body
    paras, tables = [], 0
    for el in body.iterchildren():
        tag = el.tag.rsplit("}", 1)[-1]
        if tag == "p":
            paras.append(el)
        elif tag == "tbl":
            tables += 1

    texts = [Paragraph(p, doc).text for p in paras]
    styles_of = [style_name(Paragraph(p, doc)) for p in paras]
    nonempty = [t for t in texts if t.strip()]
    cjk = sum(len(CJK.findall(t)) for t in nonempty)
    latin = sum(len(LATIN_WORD.findall(t)) for t in nonempty)
    if not nonempty:
        raise UserError("这份 Word 里没有正文文字（可能整篇是图片或文本框）")
    if cjk > latin * 2:
        raise UserError("这篇看起来是中文论文。现在只支持英文论文，中文论文会在后面的版本支持")

    # 摘要之前除了标题都算作者、单位信息；没有摘要标记就只认第一段标题
    abstract_at = next((i for i, t in enumerate(texts) if ABSTRACT.match(t.strip())), None)
    title_at = next((i for i, t in enumerate(texts) if t.strip()), None)
    for i, (t, st) in enumerate(zip(texts, styles_of)):
        if st.lower() == "title" and t.strip():
            title_at = i
            break

    units, skipped = [], []
    section, no, in_refs = "", 0, False
    for i, (p, t, st) in enumerate(zip(paras, texts, styles_of)):
        s = t.strip()
        if not s:
            continue

        def skip(reason):
            skipped.append(Skipped(i, reason, s))

        head = is_heading(s, st)
        if REF_HEAD.match(s):
            in_refs, section, no = True, s, 0
            skip("参考文献")
            continue
        if in_refs:
            if head and BACK_HEAD.match(s):
                in_refs = False
            else:
                skip("参考文献")
                continue
        if REF_STYLE.search(st) or TOC_STYLE.match(st):
            skip("参考文献" if REF_STYLE.search(st) else "目录")
            continue
        kind = "body"
        if i == title_at:
            kind = "title"
        elif abstract_at is not None and i < abstract_at:
            skip("作者和单位信息")
            continue
        elif FRONT_LINE.search(s) and len(s) < 300 or abstract_at is None and not section and front_like(s):
            skip("作者和单位信息")
            continue
        elif KEYWORDS.match(s):
            skip("关键词")
            continue
        elif head:
            section, no = s, 0
            skip("标题")
            continue
        elif CAPTION.match(s):
            kind = "caption"
        elif i == abstract_at or ABSTRACT.match(section):
            kind = "abstract"
        if CJK.search(s) and len(CJK.findall(s)) > len(LATIN_WORD.findall(s)):
            skip("中文段落")
            continue
        try:
            para = zr.parse(p, fmt)
        except zr.Unsupported as e:
            skip(f"格式复杂，没法安全修改（{e}）")
            continue
        editable_words = count_words(" ".join(it.text for it in para.items if isinstance(it, zr.Piece)))
        if editable_words < 3:
            skip("几乎都是公式、引用或带格式的文字")
            continue
        no += 1
        units.append(Unit(i, kind, section, no, para, count_words(para.text)))
    if not units:
        raise UserError("没有找到可以润色的英文正文段落（参考文献、表格、作者信息不润色）")
    return Paper(Path(path), doc, units, skipped, tables, count_notes(doc), sum(u.words for u in units))
