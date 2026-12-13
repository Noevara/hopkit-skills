"""读 PDF：逐页文字、文字层检查、DOI / arXiv 号识别、章节识别和摘录。"""

from __future__ import annotations

import hashlib
import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

DOI_RE = re.compile(r"\b(10\.\d{4,9}/[^\s\"<>，。；（）]+)", re.I)
ARXIV_RE = re.compile(r"arXiv\s*:\s*(\d{4}\.\d{4,5})(v\d+)?", re.I)
ARXIV_NAME_RE = re.compile(r"(?<![\d.])(\d{4}\.\d{4,5})(v\d+)?(?![\d])")
CJK = re.compile(r"[㐀-鿿]")

CNKI_EXT = {".caj", ".kdh", ".nh", ".teb"}
IGNORED_EXT = {".doc", ".docx", ".txt", ".md", ".epub", ".djvu", ".html", ".htm", ".ppt", ".pptx", ".xls", ".xlsx"}


@dataclass
class Paper:
    path: Path
    rel: str
    md5: str
    pages: list[str] = field(default_factory=list)
    meta: dict = field(default_factory=dict)
    problem: str = ""  # 加密 / 扫描件 / 乱码 / 打不开
    doi: str = ""
    arxiv: str = ""

    @property
    def n_pages(self) -> int:
        return len(self.pages)

    @property
    def chars(self) -> int:
        return sum(len(p) for p in self.pages)


def md5(path: Path) -> str:
    h = hashlib.md5()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def scan_folder(folder: Path, skip: list[Path]) -> tuple[list[Path], list[tuple[str, str]]]:
    """返回 (PDF 列表, [(其他文件, 原因)])。"""
    pdfs, others = [], []
    skip = [s.resolve() for s in skip]
    for p in sorted(folder.rglob("*"), key=lambda x: str(x).lower()):
        if not p.is_file() or p.name.startswith((".", "~$")):
            continue
        if any(s == p.resolve() or s in p.resolve().parents for s in skip):
            continue
        ext = p.suffix.lower()
        rel = str(p.relative_to(folder))
        if ext == ".pdf":
            pdfs.append(p)
        elif ext in CNKI_EXT:
            others.append((rel, "知网 CAJ 格式读不了，请在知网下载页选「PDF 下载」重新下载"))
        elif ext in IGNORED_EXT:
            others.append((rel, "不是 PDF，没有处理"))
    return pdfs, others


def read_pdf(path: Path, folder: Path) -> Paper:
    import pypdfium2 as pdfium

    paper = Paper(path, str(path.relative_to(folder)), md5(path))
    try:
        doc = pdfium.PdfDocument(str(path))
    except pdfium.PdfiumError as e:
        msg = str(e).lower()
        paper.problem = "加密" if "password" in msg else "打不开"
        return paper
    try:
        paper.meta = {k: v for k, v in doc.get_metadata_dict().items() if v}
        for i in range(len(doc)):
            page = doc[i]
            tp = page.get_textpage()
            text = tp.get_text_range() or ""
            tp.close()
            page.close()
            paper.pages.append(clean(text))
    finally:
        doc.close()
    paper.problem = text_problem(paper.pages)
    head = "\n".join(paper.pages[:2])
    m = DOI_RE.search(head) or DOI_RE.search(paper.meta.get("Subject", "") + " " + paper.meta.get("Keywords", ""))
    if m:
        paper.doi = m.group(1).rstrip(".,;)]")
    m = ARXIV_RE.search(head) or ARXIV_NAME_RE.search(path.stem)
    if m:
        paper.arxiv = m.group(1)
    return paper


_KEEP_FULLWIDTH = set("，；：？！（）")


def clean(text: str) -> str:
    """统一换行、拆开 ﬁ 一类连字、全角字母数字转半角；中文标点保留全角。"""
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = "".join(c if c in _KEEP_FULLWIDTH or ord(c) < 0x80 else unicodedata.normalize("NFKC", c) for c in text)
    text = text.replace("\x02", "").replace("￾", "").replace("\x00", "")
    return re.sub(r"[ \t]+\n", "\n", text).strip()


def text_problem(pages: list[str]) -> str:
    if not pages:
        return "打不开"
    alnum = sum(1 for p in pages for c in p if c.isalnum())
    if alnum < 80 * len(pages) and alnum < 2000:
        return "扫描件"
    total = sum(len(p) for p in pages) or 1
    weird = sum(1 for p in pages for c in p if c == "�" or 0xE000 <= ord(c) <= 0xF8FF)
    if weird / total > 0.05:
        return "乱码"
    return ""


# ---------- 章节识别 ----------

KINDS = [
    ("results", r"(?:estimated|estimation|empirical|main|regression|baseline|econometric) (?:results|estimates|findings)"),
    ("abstract", r"abstract|摘\s*要|summary"),
    ("intro", r"introduction|引\s*言|前\s*言|问题的提出|绪\s*论"),
    ("lit", r"literature|related work|background|theoretical|hypothes[ie]s|文献综述|文献回顾|理论分析|理论基础|研究假设|理论框架"),
    ("data", r"data|sample|variables?|数据|样本|变量"),
    ("method", r"method|methodology|model|empirical strategy|identification|research design|econometric|estimation|approach|研究设计|研究方法|模型|实证策略|计量"),
    ("results", r"results?|findings|empirical analysis|analysis|estimates|robustness|heterogene|实证结果|实证分析|回归结果|结果|稳健性|异质性"),
    ("discussion", r"discussion|讨\s*论"),
    ("limitation", r"limitations?|future (?:research|work)|caveats|研究不足|局限|不足与展望|展望"),
    ("conclusion", r"conclu|concluding|policy implications?|implications|recommendations?|结\s*论|建\s*议|启\s*示|结\s*语"),
    ("refs", r"references|bibliography|works cited|参考文献"),
]
KIND_ZH = {"abstract": "摘要", "intro": "引言", "lit": "文献与假设", "data": "数据", "method": "方法", "results": "结果",
           "discussion": "讨论", "limitation": "局限", "conclusion": "结论", "refs": "参考文献"}
_NUMBERING = re.compile(
    r"^(?:(?:\d+(?:\.\d+)*\.?)|(?:[IVX]+\.?)|(?:[A-H]\.)|(?:[一二三四五六七八九十]+\s*[、.．])|"
    r"(?:[（(][一二三四五六七八九十]+[)）])|(?:第[一二三四五六七八九十\d]+[章节部分]))\s*")


@dataclass
class Heading:
    page: int  # 1 起
    line: int
    kind: str
    text: str
    level: int  # 编号层级：1 = 一级（"3" / "三、"），2 = 二级及以下


def headings(pages: list[str]) -> list[Heading]:
    out = []
    for pi, text in enumerate(pages, 1):
        for li, raw in enumerate(text.split("\n")):
            s = raw.strip()
            if not (2 <= len(s) <= 80) or s.endswith(("。", "，", ",", ";", "；")):
                continue
            m = _NUMBERING.match(s)
            body = s[m.end():] if m else s
            body = body.strip(" :：.")
            if not body:
                continue
            if CJK.search(body):
                if len(body) > 20:
                    continue
            else:
                if len(body.split()) > 9 or body.endswith("."):
                    continue
                # 不带编号的英文标题：要么全大写，要么只有这一两个词
                if not m and not (body.isupper() or len(body.split()) <= 3):
                    continue
                if not body[0].isupper():
                    continue
            for kind, rx in KINDS:
                if re.match(rf"(?:{rx})", body, re.I):
                    level = 2 if m and re.match(r"\d+\.\d+|[（(]", s) else 1
                    if not m and kind not in ("abstract", "refs", "intro", "conclusion", "limitation", "discussion") \
                            and not body.isupper():
                        break
                    out.append(Heading(pi, li, kind, s, level))
                    break
    return out


def refs_start(pages: list[str], hs: list[Heading]) -> tuple[int, int] | None:
    """参考文献从哪里开始：(页, 行)。只认第 2 页以后、全文 40% 以后的标题。"""
    n = len(pages)
    for h in hs:
        if h.kind == "refs" and h.page >= max(2, int(n * 0.4)):
            return h.page, h.line
    return None


CUES = re.compile(
    r"\b(this (?:paper|study|article|research)|we (?:examine|investigate|study|analy[sz]e|find|show|estimate|use|propose|document)|"
    r"our (?:results|findings|analysis|study)|the (?:results|findings) (?:show|suggest|indicate|reveal)|"
    r"limitations?|future research|aims? to|objective)\b|本文|本研究|研究发现|结果表明|研究表明|研究不足|局限",
    re.I)


def flatten(text: str) -> str:
    """把一页文字拼成一行：中文之间的换行直接去掉，其他换行变成空格。"""
    text = re.sub(r"(?<=[㐀-鿿，。；：？！、（）「」])\n(?=[㐀-鿿，。；：？！、（）「」])", "", text)
    return re.sub(r"\s+", " ", text)


_SENT_END = re.compile(r"(?<=[。！？])|(?<=[.!?])\s+(?=[A-Z0-9\"“‘(\[])")


def sentences(flat: str) -> list[tuple[int, int, str]]:
    """切句：中文按 。！？，英文按句末标点 + 空格 + 大写开头（小数点、缩写不切）。返回 (起, 止, 句子)。"""
    out, start = [], 0
    for m in _SENT_END.finditer(flat):
        end = m.start()
        if end > start:
            seg = flat[start:end]
            lead = len(seg) - len(seg.lstrip())
            if seg.strip():
                out.append((start + lead, end, seg.strip()))
        start = m.end()
    if flat[start:].strip():
        seg = flat[start:]
        lead = len(seg) - len(seg.lstrip())
        out.append((start + lead, len(flat), seg.strip()))
    return out


def excerpt(paper: Paper, budget: int = 14000) -> tuple[str, list[Heading]]:
    """摘录：首页、各章节开头、结论和局限、全文中「本文 / we find」一类的线索句。按页码标注，不重复。"""
    hs = headings(paper.pages)
    for scale in (1.0, 0.8, 0.65, 0.5, 0.4, 0.3):
        sel = _select(paper.pages, hs, scale)
        text = _render(paper.pages, hs, sel)
        if len(text) <= budget:
            break
    return text, hs


QUOTA = {"abstract": 2500, "intro": 1200, "lit": 600, "data": 1800, "method": 1800, "results": 1600,
         "discussion": 3000, "limitation": 3000, "conclusion": 4000}


def _select(pages: list[str], hs: list[Heading], scale: float) -> dict[int, set[int]]:
    lines = [p.split("\n") for p in pages]
    rs = refs_start(pages, hs)
    end = rs if rs else (len(pages), 0)  # 不含
    sel: dict[int, set[int]] = {}

    def take(p: int, l: int, quota: int, stop: tuple[int, int]) -> int:
        used = 0
        while (p, l) < stop and (p, l) < end and used < quota:
            if p > len(lines):
                break
            if l >= len(lines[p - 1]):
                p, l = p + 1, 0
                continue
            if l not in sel.setdefault(p, set()):
                sel[p].add(l)
                used += len(lines[p - 1][l]) + 1
            l += 1
        return used

    take(1, 0, int(4500 * max(scale, 0.6)), (2, 0))
    if len(pages) > 1 and len(pages[0]) < 1800:
        take(2, 0, int(3500 * max(scale, 0.6)), (3, 0))

    body = [h for h in hs if h.kind != "refs" and (h.page, h.line) < end]
    used = {k: 0 for k in QUOTA}
    for i, h in enumerate(body):
        left = int(QUOTA[h.kind] * scale) - used[h.kind]
        if left <= 150:
            continue
        nxt = next((n for n in body[i + 1:] if n.level == 1 or h.level == 2), None)
        stop = (nxt.page, nxt.line) if nxt else end
        used[h.kind] += take(h.page, h.line, left, stop)

    if not body:  # 没认出章节：取最后两页正文
        last = end[0] if end[1] == 0 else end[0] + 1
        for p in range(max(2, last - 2), last):
            take(p, 0, int(4000 * scale), end)

    # 线索句：按句子找，再落回到行
    cue_left = int(3000 * scale)
    for p in range(1, len(pages) + 1):
        if (p, 0) >= end or cue_left <= 0:
            break
        text = pages[p - 1]
        starts = [0]
        for ln in lines[p - 1][:-1]:
            starts.append(starts[-1] + len(ln) + 1)
        flat = text.replace("\n", " ")
        for a, b, sent in sentences(flat):
            if not (40 <= len(sent) <= 600) or not CUES.search(sent):
                continue
            l0 = max(i for i, s0 in enumerate(starts) if s0 <= a)
            l1 = max(i for i, s0 in enumerate(starts) if s0 < b)
            if (p, l1) >= end:
                continue
            new = [l for l in range(l0, l1 + 1) if l not in sel.setdefault(p, set())]
            if not new:
                continue
            sel[p].update(new)
            cue_left -= sum(len(lines[p - 1][l]) + 1 for l in new)
            if cue_left <= 0:
                break
    return sel


def _render(pages: list[str], hs: list[Heading], sel: dict[int, set[int]]) -> str:
    out = []
    for p in sorted(sel):
        idx = sorted(sel[p])
        if not idx:
            continue
        lines = pages[p - 1].split("\n")
        out.append(f"\n【第 {p} 页】")
        runs, start, prev = [], idx[0], idx[0]
        for i in idx[1:] + [None]:
            if i is not None and i == prev + 1:
                prev = i
                continue
            runs.append((start, prev))
            if i is not None:
                start = prev = i
        for a, b in runs:
            h = None
            for x in hs:
                if (x.page, x.line) <= (p, a):
                    h = x
            label = f"{KIND_ZH[h.kind]}：{h.text}" if h else "开头"
            if a > 0:
                out.append("……")
            out.append(f"〔{label}〕")
            out.append("\n".join(lines[a:b + 1]))
        if idx[-1] < len(lines) - 1:
            out.append("……")
    return "\n".join(out).strip() + "\n"
