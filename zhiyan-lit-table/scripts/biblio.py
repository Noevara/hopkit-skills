"""题录：按 DOI / arXiv 号 / 题名到 Crossref、arXiv 查询，导出 RIS（Zotero / EndNote 可导入）。"""

from __future__ import annotations

import json
import re
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
from concurrent.futures import ThreadPoolExecutor
from difflib import SequenceMatcher

from quote_check import canon

UA = "zhiyan-lit-table/1.0 (https://hopkit.ai)"
_STOP = {"and", "the", "for", "with", "from", "into", "its", "are", "how", "does", "what", "why", "via", "using"}
ATOM = "{http://www.w3.org/2005/Atom}"
ARXIV_NS = "{http://arxiv.org/schemas/atom}"


class Lookup:
    def __init__(self, cache: dict, offline: bool = False):
        self.cache = cache
        self.offline = offline
        self.lock = threading.Lock()
        self.arxiv_last = 0.0
        self.failed = 0

    def _get(self, url: str) -> bytes | None:
        with self.lock:
            if url in self.cache:
                v = self.cache[url]
                return v.encode("utf-8") if isinstance(v, str) else None
        if self.offline:
            return None
        if "arxiv.org" in url:
            with self.lock:
                wait = 3.1 - (time.time() - self.arxiv_last)
                if wait > 0:
                    time.sleep(wait)
                self.arxiv_last = time.time()
        for attempt in range(3):
            try:
                req = urllib.request.Request(url, headers={"User-Agent": UA})
                with urllib.request.urlopen(req, timeout=25) as r:
                    body = r.read()
                with self.lock:
                    self.cache[url] = body.decode("utf-8", "replace")
                return body
            except urllib.error.HTTPError as e:
                if e.code in (400, 404):
                    with self.lock:
                        self.cache[url] = None
                    return None
                time.sleep(2 * (attempt + 1))
            except Exception:
                time.sleep(2 * (attempt + 1))
        self.failed += 1
        return None

    # ---------- 各数据源 ----------

    def crossref_doi(self, doi: str) -> dict | None:
        body = self._get("https://api.crossref.org/works/" + urllib.parse.quote(doi, safe="/"))
        if not body:
            return None
        try:
            return _from_crossref(json.loads(body)["message"])
        except (KeyError, ValueError):
            return None

    def crossref_title(self, title: str) -> dict | None:
        q = urllib.parse.urlencode({"query.bibliographic": title, "rows": 3})
        body = self._get("https://api.crossref.org/works?" + q)
        if not body:
            return None
        try:
            items = json.loads(body)["message"]["items"]
        except (KeyError, ValueError):
            return None
        for it in items:
            rec = _from_crossref(it)
            if title_similar(rec["title"], title):
                return rec
        return None

    def arxiv_ids(self, ids: list[str]) -> dict[str, dict]:
        out = {}
        for i in range(0, len(ids), 50):
            chunk = ids[i:i + 50]
            body = self._get("https://export.arxiv.org/api/query?" + urllib.parse.urlencode(
                {"id_list": ",".join(chunk), "max_results": len(chunk)}))
            for rec in _from_arxiv(body):
                out[rec["arxiv"]] = rec
        return out

    def arxiv_title(self, title: str) -> dict | None:
        words = [w for w in re.findall(r"[A-Za-z0-9]+", title)
                 if len(w) >= 3 and w.lower() not in _STOP][:10]
        if len(words) < 3:
            return None
        q = " AND ".join(f"ti:{w}" for w in words)
        body = self._get("https://export.arxiv.org/api/query?" + urllib.parse.urlencode(
            {"search_query": q, "max_results": 3}))
        for rec in _from_arxiv(body):
            if title_similar(rec["title"], title):
                return rec
        return None

    def by_title(self, title: str) -> dict | None:
        if not title or len(canon(title)) < 15:
            return None
        return self.crossref_title(title) or (self.arxiv_title(title) if not re.search(r"[㐀-鿿]", title) else None)

    def by_head(self, head: str) -> dict | None:
        """没有 DOI、arXiv 号和元数据题名时：用首页开头一段去检索，题名必须出现在首页上才算。"""
        text = re.sub(r"\s+", " ", head)[:300]
        if len(canon(text)) < 20:
            return None
        q = urllib.parse.urlencode({"query.bibliographic": text, "rows": 5})
        body = self._get("https://api.crossref.org/works?" + q)
        if body:
            try:
                items = json.loads(body)["message"]["items"]
            except (KeyError, ValueError):
                items = []
            # 期刊首页常印着同期其他文章的题名：取首页上位置最靠前的那篇
            hits = []
            for it in items:
                rec = _from_crossref(it)
                pos = title_pos(rec["title"], head)
                if pos is not None:
                    hits.append((pos, rec))
            if hits:
                hits.sort(key=lambda x: x[0])
                if len({canon(r["title"]) for _, r in hits}) > 1:
                    hits[0][1]["note"] = "首页上有不止一个题名，已取最靠前的一个，请核对"
                return hits[0][1]
        if re.search(r"[㐀-鿿]", head[:200]):
            return None
        lines = [ln.strip() for ln in head.split("\n") if ln.strip()]
        lines = [ln for ln in lines[:8] if not _HEADER_LINE.search(ln)]
        for n in (2, 1, 3):
            if len(lines) < n:
                continue
            rec = self.arxiv_title(" ".join(lines[:n]))
            if rec and title_on_page(rec["title"], head):
                return rec
        return None

    def resolve(self, papers: list[dict]) -> dict[str, dict]:
        """papers: [{id, doi, arxiv, title_guess, head}] -> {id: 记录}。
        查到的记录题名必须出现在 PDF 首页 / 第 2 页上，否则不采用（防止文件名里的编号对应的是另一篇）。"""
        out: dict[str, dict] = {}
        ax = {p["arxiv"]: p for p in papers if p.get("arxiv")}
        if ax:
            for aid, rec in self.arxiv_ids(list(ax)).items():
                p = ax.get(aid)
                if p and title_on_page(rec["title"], p.get("head", "")):
                    out[p["id"]] = rec
        todo = [p for p in papers if p["id"] not in out]

        def one(p):
            head = p.get("head", "")
            if p.get("doi"):
                rec = self.crossref_doi(p["doi"])
                if rec and title_on_page(rec["title"], head):
                    return p["id"], rec
            if p.get("title_guess"):
                rec = self.by_title(p["title_guess"])
                if rec and title_on_page(rec["title"], head):
                    return p["id"], rec
            return p["id"], self.by_head(head)

        with ThreadPoolExecutor(3) as ex:
            for pid, rec in ex.map(one, todo):
                if rec:
                    out[pid] = rec

        # arXiv 上登记了正式发表的 DOI：题录改用正式版（年份、期刊、卷期页），保留 arXiv 号
        heads = {p["id"]: p.get("head", "") for p in papers}

        def published(item):
            pid, rec = item
            if rec.get("verified_by") != "arXiv" or not rec.get("doi"):
                return pid, None
            pub = self.crossref_doi(rec["doi"])
            head = heads.get(pid, "")
            if pub and title_on_page(pub["title"], head):
                pub["arxiv"] = rec.get("arxiv", "")
                if canon(pub["title"]) not in canon(head) and canon(rec["title"]) in canon(head):
                    pub["note"] = f"Crossref 登记的题名是「{pub['title']}」，与 PDF 不一致，已按 PDF 上的题名填写"
                    pub["title"] = rec["title"]
                return pid, pub
            return pid, None

        with ThreadPoolExecutor(3) as ex:
            for pid, pub in ex.map(published, list(out.items())):
                if pub:
                    out[pid] = pub
        return out


_HEADER_LINE = re.compile(r"\bvol\b|\bno\.|issn|doi|http|www\.|journal|proceedings|arxiv|©|copyright|^\d+$|page", re.I)


def title_on_page(title: str, head: str) -> bool:
    """题名是否印在首页上（忽略大小写、标点、换行）。"""
    return title_pos(title, head) is not None


def title_pos(title: str, head: str) -> int | None:
    ct, ch = canon(title), canon(head)
    if len(ct) < 8 or not ch:
        return None
    if ct in ch:
        return ch.find(ct)
    # 题名有副标题、特殊符号时允许少量出入
    k = min(len(ct), 24)
    i = ch.find(ct[:k])
    if i < 0:
        i = ch.find(ct[-k:])
        i = max(0, i - (len(ct) - k)) if i >= 0 else -1
    if i < 0:
        return None
    seg = ch[max(0, i - 10):i + len(ct) + 20]
    sm = SequenceMatcher(None, ct, seg, autojunk=False)
    return i if sum(b.size for b in sm.get_matching_blocks()) / len(ct) >= 0.92 else None


def _from_crossref(m: dict) -> dict:
    authors = []
    for a in m.get("author", []) or []:
        name = " ".join(x for x in (a.get("given"), a.get("family")) if x) or a.get("name", "")
        if name:
            authors.append(name)
    year = None
    for k in ("published-print", "published-online", "issued", "created"):
        dp = (m.get(k) or {}).get("date-parts") or [[None]]
        if dp and dp[0] and dp[0][0]:
            year = dp[0][0]
            break
    venue = (m.get("container-title") or [""])[0] or (m.get("publisher") or "")
    return {
        "title": re.sub(r"\s+", " ", (m.get("title") or [""])[0]).strip(),
        "authors": authors,
        "year": year,
        "venue": venue,
        "volume": m.get("volume", ""),
        "issue": m.get("issue", ""),
        "pages": m.get("page", ""),
        "doi": m.get("DOI", ""),
        "type": "journal" if m.get("type") == "journal-article" else m.get("type", ""),
        "verified_by": "Crossref",
    }


def _from_arxiv(body: bytes | None) -> list[dict]:
    if not body:
        return []
    try:
        root = ET.fromstring(body)
    except ET.ParseError:
        return []
    out = []
    for e in root.findall(f"{ATOM}entry"):
        idt = e.findtext(f"{ATOM}id") or ""
        m = re.search(r"(\d{4}\.\d{4,5})", idt)
        title = re.sub(r"\s+", " ", e.findtext(f"{ATOM}title") or "").strip()
        if not m or not title or title.lower() == "error":
            continue
        pub = e.findtext(f"{ATOM}published") or ""
        out.append({
            "title": title,
            "authors": [re.sub(r"\s+", " ", a.findtext(f"{ATOM}name") or "").strip() for a in e.findall(f"{ATOM}author")],
            "year": int(pub[:4]) if pub[:4].isdigit() else None,
            "venue": (e.findtext(f"{ARXIV_NS}journal_ref") or "").strip() or "arXiv",
            "volume": "", "issue": "", "pages": "",
            "doi": (e.findtext(f"{ARXIV_NS}doi") or "").strip(),
            "arxiv": m.group(1),
            "type": "preprint",
            "verified_by": "arXiv",
        })
    return out


def title_similar(a: str, b: str, threshold: float = 0.9) -> bool:
    ca, cb = canon(a), canon(b)
    if not ca or not cb:
        return False
    if ca == cb or (len(ca) > 20 and (ca in cb or cb in ca) and min(len(ca), len(cb)) / max(len(ca), len(cb)) > 0.6):
        return True
    return SequenceMatcher(None, ca, cb, autojunk=False).ratio() >= threshold


# ---------- RIS ----------

def ris(entries: list[dict]) -> str:
    """entries: 卡片里的 biblio。"""
    out = []
    for b in entries:
        ty = {"journal": "JOUR", "preprint": "UNPB", "thesis": "THES", "book": "BOOK", "conference": "CPAPER"}.get(
            b.get("type", ""), "JOUR")
        out.append(f"TY  - {ty}")
        for a in _authors(b.get("authors")):
            out.append(f"AU  - {a}")
        if b.get("title"):
            out.append(f"TI  - {b['title']}")
        if b.get("venue"):
            out.append(f"T2  - {b['venue']}")
        if b.get("year"):
            out.append(f"PY  - {b['year']}")
        for tag, key in (("VL", "volume"), ("IS", "issue")):
            if b.get(key):
                out.append(f"{tag}  - {b[key]}")
        if b.get("pages"):
            sp, _, ep = str(b["pages"]).partition("-")
            out.append(f"SP  - {sp}")
            if ep:
                out.append(f"EP  - {ep}")
        if b.get("doi"):
            out.append(f"DO  - {b['doi']}")
        if b.get("arxiv"):
            out.append(f"UR  - https://arxiv.org/abs/{b['arxiv']}")
        if b.get("note"):
            out.append(f"N1  - {b['note']}")
        out.append("ER  - ")
        out.append("")
    return "\n".join(out)


def _authors(a) -> list[str]:
    if not a:
        return []
    if isinstance(a, str):
        return [x.strip() for x in re.split(r"[;；、]|\band\b|,(?=\s*[A-Z][a-z]+\s+[A-Z])", a) if x.strip()]
    return [str(x).strip() for x in a if str(x).strip()]


def authors_list(a) -> list[str]:
    return _authors(a)


def short_cite(b: dict) -> str:
    """Biswas（2021）/ 张三等（2020）"""
    names = _authors(b.get("authors"))
    year = b.get("year") or "n.d."
    if not names:
        return f"佚名（{year}）"
    first = names[0]
    cjk = re.search(r"[㐀-鿿]", first)
    sur = first if cjk else first.split()[-1]
    if len(names) == 1:
        return f"{sur}（{year}）"
    if len(names) == 2 and not cjk:
        return f"{sur} & {names[1].split()[-1]}（{year}）"
    return f"{sur}{'等' if cjk else ' 等'}（{year}）"
