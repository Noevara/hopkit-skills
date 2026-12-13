"""把核验得到的数据库记录排成 GB/T 7714-2015 或 APA 7 格式。

每条结果是若干 (文字, 是否斜体) 片段，方便同时写 Word 和纯文本。
"""

from __future__ import annotations

import re
from datetime import date

from refparse import CJK, TYPE_MARK_RE, YEAR_RE

Seg = tuple[str, bool]

GBT_MARK = {"journal": "J", "conference": "C", "book": "M", "chapter": "M", "thesis": "D", "report": "R",
            "preprint": "EB/OL"}


def plain(segs: list[Seg]) -> str:
    return "".join(t for t, _ in segs)


def markdown(segs: list[Seg]) -> str:
    return "".join(f"*{t}*" if it and t.strip() else t for t, it in segs)


def _initials(given: str, sep: str, dotted: bool) -> str:
    parts = []
    for word in re.split(r"\s+", given.strip()):
        word = word.strip(".")
        if not word:
            continue
        sub = [p for p in re.split(r"[-‐]", word) if p]
        if dotted:
            parts.append("-".join(p[0].upper() + "." for p in sub))
        else:
            parts.append(" ".join(p[0].upper() for p in sub))
    return sep.join(parts)


def _is_cjk_name(a: dict) -> bool:
    return bool(CJK.search(a.get("name", "") + a.get("family", "")))


def _org(a: dict) -> bool:
    return not a.get("given")


def gbt_author(a: dict, upper: bool) -> str:
    if _is_cjk_name(a):
        return a["name"].replace(" ", "")
    fam = a["family"].upper() if upper else a["family"]
    if _org(a):
        return a["family"]
    return f"{fam} {_initials(a['given'], ' ', False)}".strip()


def gbt_authors(authors: list[dict], upper: bool) -> str:
    names = [gbt_author(a, upper) for a in authors[:3]]
    out = ", ".join(names)
    if len(authors) > 3:
        out += ", 等" if any(_is_cjk_name(a) for a in authors[:3]) else ", et al"
    return out


def apa_author(a: dict) -> str:
    if _is_cjk_name(a) or _org(a):
        return a["name"] if _is_cjk_name(a) else a["family"]
    return f"{a['family']}, {_initials(a['given'], ' ', True)}"


def apa_authors(authors: list[dict]) -> str:
    names = [apa_author(a) for a in authors]
    if len(names) == 1:
        return names[0]
    if len(names) <= 20:
        return ", ".join(names[:-1]) + ", & " + names[-1]
    return ", ".join(names[:19]) + ", . . . " + names[-1]


def _pages(rec: dict, dash: str) -> str:
    p = (rec.get("pages") or "").strip()
    if p:
        a, _, b = re.sub(r"\s*[-–—]\s*", "-", p).partition("-")
        return a if not b or a == b else f"{a}{dash}{b}"
    return rec.get("article_number") or ""


def _title(rec: dict) -> str:
    t = re.sub(r"[\U0001F000-\U0001FFFF\u2600-\u27BF\uFE0F]", "", rec["title"])
    return re.sub(r"\s+", " ", t).strip().rstrip(".")


def _end(s: str) -> str:
    s = s.rstrip()
    return s if s.endswith((".", "?", "!", "。", "？", "！")) else s + "."


def gbt(rec: dict, kind_hint: str, upper: bool = False, today: date | None = None) -> list[Seg]:
    kind = rec["type"] if rec["type"] in GBT_MARK else (kind_hint if kind_hint in GBT_MARK else "journal")
    if kind == "journal" and not rec["container"]:
        kind = "preprint" if rec.get("doi") or rec.get("arxiv") else "report"
    mark = GBT_MARK[kind]
    title = _title(rec)
    head = f"{gbt_authors(rec['authors'], upper)}. {title}[{mark}]"
    year = rec["year"] or ""
    pages = _pages(rec, "-")
    pub = rec.get("publisher") or ""
    place = rec.get("place") or ("[S.l.]" if pub else "")
    if kind == "journal":
        s = f"{head}. {rec['container']}, {year}"
        if rec["volume"]:
            s += f", {rec['volume']}" + (f"({rec['issue']})" if rec["issue"] else "")
        if pages:
            s += f": {pages}"
    elif kind == "conference":
        s = f"{head}//{rec['container'].rstrip('.')}. " + (f"{place}: {pub}, {year}" if pub else f"{year}")
        if pages:
            s += f": {pages}"
    elif kind == "chapter":
        s = f"{head}//{rec['container'].rstrip('.')}. {place or '[S.l.]'}: {pub or '[s.n.]'}, {year}"
        if pages:
            s += f": {pages}"
    elif kind == "preprint":
        url = f"https://arxiv.org/abs/{rec['arxiv']}" if rec.get("arxiv") else rec.get("url") or ""
        cited = (today or date.today()).isoformat()
        s = f"{head}. ({year})[{cited}]. {url}"
        return [(_end(s), False)]
    else:
        s = f"{head}. {place or '[S.l.]'}: {pub or '[s.n.]'}, {year}"
    s = _end(s)
    if rec.get("doi"):
        s += f" DOI: {rec['doi']}."
    return [(s, False)]


def apa(rec: dict, kind_hint: str) -> list[Seg]:
    kind = rec["type"] if rec["type"] in GBT_MARK else (kind_hint if kind_hint in GBT_MARK else "journal")
    if kind == "journal" and not rec["container"]:
        kind = "preprint" if rec.get("doi") or rec.get("arxiv") else "report"
    authors = apa_authors(rec["authors"])
    segs: list[Seg] = [(f"{_end(authors) if not authors.endswith('.') else authors} ({rec['year'] or 'n.d.'}). ", False)]
    title = _title(rec)
    pages = _pages(rec, "–")
    doi_url = f"https://doi.org/{rec['doi']}" if rec.get("doi") else ""
    pub = rec.get("publisher") or ""
    if kind == "journal":
        segs.append((_end(title) + " ", False))
        segs.append((rec["container"], True))
        if rec["volume"]:
            segs += [(", ", False), (rec["volume"], True)]
            if rec["issue"]:
                segs.append((f"({rec['issue']})", False))
        if rec.get("pages"):
            segs.append((f", {pages}", False))
        elif rec.get("article_number"):
            segs.append((f", Article {rec['article_number']}", False))
        segs.append((".", False))
    elif kind in ("conference", "chapter"):
        segs.append((_end(title) + " In ", False))
        segs.append((rec["container"].rstrip("."), True))
        if rec.get("pages"):
            segs.append((f" (pp. {pages})", False))
        segs.append((".", False))
        if pub:
            segs.append((f" {_end(pub)}", False))
    elif kind == "preprint":
        segs.append((title, True))
        if rec.get("arxiv"):
            segs.append((f" (arXiv:{rec['arxiv']}). arXiv.", False))
            doi_url = doi_url or f"https://doi.org/10.48550/arXiv.{rec['arxiv']}"
        else:
            segs.append((".", False))
            if rec.get("container"):
                segs.append((f" {_end(rec['container'])}", False))
    else:
        segs.append((_end(title), True))
        if pub:
            segs.append((f" {_end(pub)}", False))
    if doi_url:
        segs.append((f" {doi_url}", False))
    return segs


def sort_key_apa(rec: dict | None, raw: str) -> str:
    if rec and rec["authors"]:
        return (rec["authors"][0]["family"] + " " + str(rec["year"] or "")).lower()
    return raw.lower()


# ---------- 未能用数据库记录排版的条目：做格式检查 ----------


def lint_raw(raw: str, style: str) -> list[str]:
    issues = []
    is_cjk = len(CJK.findall(raw)) >= 4
    if not YEAR_RE.search(raw):
        issues.append("缺少出版年份")
    if style == "gbt":
        m = TYPE_MARK_RE.search(raw)
        if not m:
            issues.append("缺少文献类型标识，如 [J] [M] [C] [D] [R] [EB/OL]")
        elif m.group(0) == "[J]" and not re.search(r"\d+\s*[(（]\s*\d+|[,，]\s*\d+\s*[:：]", raw):
            issues.append("期刊文献缺少卷（期）或页码")
        if not is_cjk and re.search(r"[，。：；（）]", raw):
            issues.append("英文文献中混用了中文全角标点")
    if re.search(r"页码不详|待补|\?\?|XX", raw):
        issues.append("有未填写完整的项目")
    return issues
