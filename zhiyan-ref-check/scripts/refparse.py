"""读取文档、切分参考文献、识别正文引注。"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

CJK = re.compile(r"[一-鿿]")
DOI_RE = re.compile(r"(10\.\d{4,9}/[^\s\"<>，。；、]+)", re.I)
ARXIV_RE = re.compile(r"arxiv(?:\.org/abs/|[:：\s.]*)\s*(\d{4}\.\d{4,5})(?:v\d+)?", re.I)
YEAR_RE = re.compile(r"(?<![\d.])((?:19|20)\d{2})(?!\d|\.\d)")
PAGES_RE = re.compile(r"(?<![\d.])(\d{1,6})\s*[-–—~]\s*(\d{1,6})(?!\d|\.\d)")
VOL_ISSUE_RE = re.compile(r"(?<![\d.])(\d{1,4})\s*[(（]\s*([0-9A-Za-z\-–/]+)\s*[)）]")
TYPE_MARK_RE = re.compile(r"\[(?:J|C|M|D|R|S|P|N|A|G|Z|DB|CP|EB)(?:/OL)?\]")

REF_HEADING_RE = re.compile(
    r"^\s*(?:#+\s*)?(?:[0-9一二三四五六七八九十]+[.、\s]*)?"
    r"(参\s*考\s*文\s*献|主要参考文献|references?|bibliography|works cited|literature cited)\s*[:：]?\s*$",
    re.I,
)
AFTER_REFS_RE = re.compile(
    r"^\s*(?:#+\s*)?(?:附\s*录|致\s*谢|appendix|appendices|acknowledg|作者简介|攻读.*期间|"
    r"figure\s+captions?|figure\s+legends?|tables?\s*$|supplementary|supporting information|图\s*注|附\s*表)", re.I
)
SEPARATOR_RE = re.compile(r"^\s*([=\-_*~#])\1{5,}\s*$")
CHEM_RE = re.compile(r"(?:^|[,.;]\s*)([A-Z][A-Za-z.&\s]{1,60}?)\.?,?\s+((?:19|20)\d{2})\s*,\s*(\d{1,4})\s*"
                     r"(?:[(（]\s*\d+\s*[)）])?\s*,\s*([A-Za-z]?\d{1,6})")
LABEL_RE = re.compile(r"^\s*(?:[\[［【]\s*(\d{1,4})\s*[\]］】]|(\d{1,4})[.、．]\s+)\s*")

NAME_PARTICLES = {"van", "von", "de", "der", "den", "di", "da", "du", "le", "la", "del", "dos", "das"}


@dataclass
class Entry:
    idx: int
    label: str
    raw: str
    doi: str | None = None
    arxiv: str | None = None
    years: list[int] = field(default_factory=list)
    title_guess: str = ""
    first_author: str = ""
    pages: tuple[str, str] | None = None
    vol_issue: tuple[str, str] | None = None
    is_cjk: bool = False
    kind: str = "unknown"
    notitle: bool = False
    journal_guess: str = ""
    volume: str = ""
    first_page: str = ""
    incomplete: bool = False

    def analyze(self) -> "Entry":
        text = self.raw
        m = DOI_RE.search(text)
        if m:
            self.doi = m.group(1).rstrip(".,;)]）")
            if self.doi.lower().startswith("10.48550/arxiv."):
                self.arxiv = self.doi.split(".", 2)[-1]
        m = ARXIV_RE.search(text)
        if m and not self.arxiv:
            self.arxiv = m.group(1)
        self.years = [int(y) for y in YEAR_RE.findall(text)]
        self.title_guess = guess_title(text)
        self.first_author = guess_first_author(text)
        no_ids = DOI_RE.sub(" ", ARXIV_RE.sub(" ", text))
        pm = list(PAGES_RE.finditer(no_ids))
        if pm:
            self.pages = (pm[-1].group(1), pm[-1].group(2))
        vm = VOL_ISSUE_RE.search(no_ids)
        if vm and not YEAR_RE.fullmatch(vm.group(1)):
            self.vol_issue = (vm.group(1), vm.group(2))
        self.is_cjk = len(CJK.findall(text)) >= 4
        self.kind = guess_kind(text, self.arxiv, self.vol_issue is not None)
        cm = CHEM_RE.search(no_ids)
        if cm and not TYPE_MARK_RE.search(text) and not re.search(r"[\"“”《]", text):
            prefix = re.findall(r"(?<![A-Za-z])[a-z][a-z]{2,}", no_ids[: cm.start(1)])
            if not [w for w in prefix if w not in ("and", "et", "al")]:
                self.notitle, self.title_guess, self.kind = True, "", "journal"
                self.journal_guess, self.volume, self.first_page = cm.group(1).strip(), cm.group(3), cm.group(4)
        words = [w for w in re.findall(r"[A-Za-z]{3,}", text) if w.lower() not in ("and", "et", "al")]
        if not (self.doi or self.arxiv or self.notitle) and len(words) + len(CJK.findall(text)) // 2 < 3:
            self.incomplete = True
        return self


@dataclass
class Citation:
    kind: str  # "num" | "author_year"
    para: int
    text: str
    context: str
    nums: list[int] = field(default_factory=list)
    surname: str = ""
    year: int | None = None


# ---------- 读取 ----------


def read_paragraphs(path: Path) -> list[str]:
    suffix = path.suffix.lower()
    if suffix == ".docx":
        return _read_docx(path)
    if suffix == ".doc":
        raise ValueError("暂不支持 .doc 旧格式，请在 Word 里「另存为 .docx」后再试")
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "gb18030"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        raise ValueError(f"无法识别文件编码：{path.name}，请另存为 UTF-8")
    return [line.rstrip() for line in text.splitlines()]


def _read_docx(path: Path) -> list[str]:
    from docx import Document
    from docx.oxml.ns import qn

    doc = Document(str(path))
    paras = []
    for p in doc.element.body.iter(qn("w:p")):
        parts = []
        for r in p.iter(qn("w:r")):
            text = "".join(t.text or "" for t in r.iter(qn("w:t")))
            if not text:
                continue
            rpr = r.find(qn("w:rPr"))
            va = rpr.find(qn("w:vertAlign")) if rpr is not None else None
            if va is not None and va.get(qn("w:val")) == "superscript" and re.fullmatch(r"[\d,，\-–\s]+", text):
                text = f"[{text.strip()}]"
            parts.append(text)
        paras.append("".join(parts))
    return paras


# ---------- 切分 ----------


def split_document(paras: list[str]) -> tuple[list[str], list[str]]:
    heading = None
    for i, p in enumerate(paras):
        if REF_HEADING_RE.match(p.strip()):
            heading = i
    if heading is None:
        return paras, []
    body = paras[:heading]
    refs = []
    for p in paras[heading + 1 :]:
        if AFTER_REFS_RE.match(p.strip()):
            break
        if SEPARATOR_RE.match(p):
            if any(r.strip() for r in refs):
                break
            continue
        refs.append(p)
    return body, refs


def split_entries(ref_paras: list[str]) -> list[Entry]:
    lines = []
    for p in ref_paras:
        lines += [x.strip() for x in re.split(r"\s+(?=[\[［【]\d{1,4}[\]］】]\s)", p.strip()) if x.strip()]
    labeled = sum(1 for l in lines if LABEL_RE.match(l))
    entries: list[Entry] = []
    if labeled >= min(3, max(1, len(lines) // 2)):
        for l in lines:
            m = LABEL_RE.match(l)
            if m:
                label = m.group(1) or m.group(2)
                entries.append(Entry(len(entries) + 1, label, l[m.end() :].strip()))
            elif entries:
                entries[-1].raw += " " + l
    else:
        for l in lines:
            entries.append(Entry(len(entries) + 1, str(len(entries) + 1), l))
    return [e.analyze() for e in entries]


# ---------- 字段猜测 ----------


def guess_title(raw: str) -> str:
    m = re.search(r"《([^》]+)》", raw)
    if m:
        return m.group(1).strip()
    m = TYPE_MARK_RE.search(raw)
    if m:
        before = raw[: m.start()]
        a = re.search(r"[.．。]\s*", before)
        title = before[a.end() :] if a and a.end() < len(before) else before
        return title.strip(" .")
    m = re.search(r"\((?:\d{4}[a-z]?|n\.d\.)[^)]*\)\.?\s*(.+)", raw)
    if m:
        rest = m.group(1)
        if rest[:1] in "\"“":
            close = re.search(r"[\"”]", rest[1:])
            if close:
                after = rest[close.end() + 1 :]
                tail = re.split(r"(?<=[A-Za-z0-9)\]])[.?!]\s+", after, maxsplit=1)[0]
                return (rest[1 : close.end()] + " " + tail).strip(" .")
        return re.split(r"(?<=[A-Za-z0-9)\]?])[.?!]\s+", rest, maxsplit=1)[0].strip(" .")
    segs = [s.strip() for s in re.split(r"[.．。]\s+", raw) if s.strip()]
    if len(segs) >= 2:
        return max(segs[1:3], key=len)
    return raw.strip()


TYPE_KIND = {"J": "journal", "C": "conference", "M": "book", "G": "book", "D": "thesis", "R": "report",
             "S": "standard", "P": "patent", "N": "newspaper", "EB": "web", "DB": "web", "CP": "web"}


def guess_kind(raw: str, arxiv: str | None, has_vol_issue: bool) -> str:
    if arxiv:
        return "preprint"
    m = TYPE_MARK_RE.search(raw)
    if m:
        return TYPE_KIND.get(m.group(0)[1:].split("/")[0].rstrip("]"), "other")
    if re.search(r"\bIn\s+(?:Proc|.{0,40}Conference)|Proceedings|Conference|Workshop|Symposium|会议|NeurIPS|ICLR|ICML", raw, re.I):
        return "conference"
    if re.search(r"working paper|technical report|研究报告", raw, re.I):
        return "report"
    if re.search(r"dissertation|thesis|学位论文|博士论文|硕士论文", raw, re.I):
        return "thesis"
    if has_vol_issue or re.search(r"[,，]\s*\d{1,4}\s*[,，(（]\s*\d", raw):
        return "journal"
    if re.search(r"University Press|\bPress\b|Publishers?\b|出版社", raw):
        return "book"
    return "unknown"


def guess_first_author(raw: str) -> str:
    s = raw.strip()
    m = re.match(r"([一-鿿]{2,4})", s)
    if m:
        return m.group(1)
    m = re.match(r"((?:(?:van|von|de|der|den|di|da|du|le|la|del)\s+)*)([A-Z][A-Za-z'’\-À-ž]+)", s)
    if m:
        return (m.group(1) + m.group(2)).strip()
    return ""


# ---------- 文本归一 ----------


def fold(s: str) -> str:
    s = unicodedata.normalize("NFKD", s)
    s = "".join(c for c in s if not unicodedata.combining(c))
    return s.lower()


def tokens(s: str) -> list[str]:
    s = fold(s)
    out = []
    for w in re.findall(r"[a-z0-9]+|[一-鿿]", s):
        out.append(w)
    return out


# ---------- 正文引注 ----------

NUM_CIT_RE = re.compile(r"[\[［]\s*(\d{1,4}(?:\s*[-–—~,，、]\s*\d{1,4})*)\s*[\]］]")
PAREN_RE = re.compile(r"[(（]([^()（）]{3,240}?)[)）]")
LATIN_NAME = r"(?:(?:van|von|de|der|den|di|da|du|le|la|del)\s+)?[A-Z][A-Za-z'’\-À-ž]+"
PAREN_PART_RE = re.compile(
    rf"(?:^|\s|see\s|e\.g\.,?\s|如\s*)({LATIN_NAME})(?:\s+et\s+al\.?|\s*(?:&|and)\s*{LATIN_NAME}"
    rf"(?:\s*(?:&|and)\s*{LATIN_NAME})?)?\s*[,，]\s*((?:19|20)\d{{2}})[a-z]?\b"
)
CJK_PAREN_PART_RE = re.compile(r"^([一-鿿]{2,4})(?:等|和[一-鿿]{2,4})?\s*[,，]\s*((?:19|20)\d{2})")
NARRATIVE_RE = re.compile(
    rf"({LATIN_NAME})(?:\s+et\s+al\.?|\s+(?:and|&)\s+{LATIN_NAME})?\s*[(（]((?:19|20)\d{{2}})[a-z]?[)）]"
)
CJK_NARRATIVE_RE = re.compile(r"([一-鿿]{2,4})(?:等人?)?[(（]((?:19|20)\d{2})[a-z]?[)）]")
STOP_NAMES = {"table", "figure", "fig", "eq", "see", "appendix", "section", "chapter", "in", "the", "a", "an", "vol", "no"}


def _expand(spec: str) -> list[int]:
    nums: list[int] = []
    for part in re.split(r"[,，、]", spec):
        part = part.strip()
        m = re.fullmatch(r"(\d+)\s*[-–—~]\s*(\d+)", part)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            if a <= b <= a + 200:
                nums.extend(range(a, b + 1))
        elif part.isdigit():
            nums.append(int(part))
    return nums


def _context(p: str, start: int, end: int) -> str:
    a = max(0, start - 25)
    return ("…" if a else "") + p[a : end + 10].strip() + "…"


def find_citations(body: list[str]) -> list[Citation]:
    cites: list[Citation] = []
    for i, p in enumerate(body, start=1):
        if not p.strip():
            continue
        for m in NUM_CIT_RE.finditer(p):
            nums = _expand(m.group(1))
            if nums:
                cites.append(Citation("num", i, m.group(0), _context(p, m.start(), m.end()), nums=nums))
        seen_spans = []
        for m in PAREN_RE.finditer(p):
            inner = m.group(1)
            for part in re.split(r"[;；]", inner):
                part = part.strip()
                pm = PAREN_PART_RE.search(" " + part) or CJK_PAREN_PART_RE.search(part)
                if pm and fold(pm.group(1)) not in STOP_NAMES:
                    cites.append(Citation("author_year", i, f"({part})", _context(p, m.start(), m.end()),
                                          surname=pm.group(1), year=int(pm.group(2))))
                    seen_spans.append((m.start(), m.end()))
        for rx in (NARRATIVE_RE, CJK_NARRATIVE_RE):
            for m in rx.finditer(p):
                if any(a <= m.start(2) <= b for a, b in seen_spans):
                    continue
                if fold(m.group(1)) in STOP_NAMES:
                    continue
                cites.append(Citation("author_year", i, m.group(0), _context(p, m.start(), m.end()),
                                      surname=m.group(1), year=int(m.group(2))))
    return cites


# ---------- .bib / .ris ----------


def read_bib(path: Path) -> list[Entry]:
    text = path.read_text(encoding="utf-8", errors="replace")
    entries = []
    for m in re.finditer(r"@(\w+)\s*\{\s*([^,\s]+)\s*,", text):
        kind = m.group(1).lower()
        if kind in ("comment", "string", "preamble"):
            continue
        body, depth, i = [], 1, m.end()
        while i < len(text) and depth:
            c = text[i]
            depth += (c == "{") - (c == "}")
            body.append(c)
            i += 1
        fields = _bib_fields("".join(body)[:-1])
        entries.append(_entry_from_fields(len(entries) + 1, fields, kind))
    return entries


def _bib_fields(s: str) -> dict[str, str]:
    fields, i = {}, 0
    for m in re.finditer(r"(\w+)\s*=\s*", s):
        if m.start() < i:
            continue
        j = m.end()
        if j < len(s) and s[j] == "{":
            depth, k = 0, j
            while k < len(s):
                depth += (s[k] == "{") - (s[k] == "}")
                k += 1
                if depth == 0:
                    break
            val = s[j + 1 : k - 1]
        elif j < len(s) and s[j] == '"':
            k = s.index('"', j + 1) + 1
            val = s[j + 1 : k - 1]
        else:
            mm = re.match(r"[^,\n]+", s[j:])
            val = mm.group(0) if mm else ""
            k = j + len(val)
        fields[m.group(1).lower()] = re.sub(r"[{}]", "", re.sub(r"\s+", " ", val)).strip()
        i = k
    return fields


def read_ris(path: Path) -> list[Entry]:
    text = path.read_text(encoding="utf-8", errors="replace")
    entries, cur = [], {}
    tag_map = {"TI": "title", "T1": "title", "JO": "journal", "JF": "journal", "T2": "journal", "BT": "booktitle",
               "PY": "year", "Y1": "year", "DA": "year", "VL": "volume", "IS": "number", "SP": "sp", "EP": "ep",
               "DO": "doi", "PB": "publisher", "CY": "address"}
    for line in text.splitlines():
        m = re.match(r"^([A-Z][A-Z0-9])  - ?(.*)$", line)
        if not m:
            continue
        tag, val = m.group(1), m.group(2).strip()
        if tag == "ER":
            if "sp" in cur:
                cur["pages"] = cur.pop("sp") + ("-" + cur.pop("ep") if "ep" in cur else "")
            entries.append(_entry_from_fields(len(entries) + 1, cur, cur.get("_type", "")))
            cur = {}
        elif tag == "TY":
            cur["_type"] = val
        elif tag in ("AU", "A1"):
            cur["author"] = (cur["author"] + " and " if "author" in cur else "") + val
        elif tag in tag_map and tag_map[tag] not in cur:
            cur[tag_map[tag]] = val[:4] if tag_map[tag] == "year" else val
    return entries


def _entry_from_fields(idx: int, f: dict[str, str], kind: str) -> Entry:
    authors = [a.strip() for a in re.split(r"\s+and\s+", f.get("author", "")) if a.strip()]
    auth = ", ".join(authors[:3]) + (", et al" if len(authors) > 3 else "")
    venue = f.get("journal") or f.get("booktitle") or f.get("publisher") or ""
    year = f.get("year", "")
    vol = f.get("volume", "")
    num = f.get("number", "")
    pages = f.get("pages", "").replace("--", "-")
    parts = [auth + ".", f.get("title", "") + ".", venue + ",", year]
    if vol:
        parts.append(f", {vol}" + (f"({num})" if num else ""))
    if pages:
        parts.append(f": {pages}")
    raw = " ".join(p for p in parts if p.strip(" .,")) + "."
    if f.get("doi"):
        raw += f" DOI: {f['doi']}"
    if f.get("eprint") and "arxiv" in (f.get("archiveprefix", "") + f.get("journal", "")).lower():
        raw += f" arXiv:{f['eprint']}"
    e = Entry(idx, str(idx), re.sub(r"\s+", " ", raw).replace(" ,", ","))
    e.analyze()
    if f.get("title"):
        e.title_guess = f["title"]
    return e
