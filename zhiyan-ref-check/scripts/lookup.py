"""查询 Crossref / DataCite / Semantic Scholar / OpenAlex，并给每条文献打分、下结论。"""

from __future__ import annotations

import html
import http.client
import json
import os
import re
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import dataclass, field

from refparse import ARXIV_RE, CJK, DOI_RE, Entry, fold, tokens

UA = "zhiyan-ref-check/1.0 (https://hopkit.ai)"
S2_FIELDS = "title,year,authors,venue,publicationVenue,journal,externalIds,publicationTypes,url"

VERIFIED = "已核实"
MISMATCH = "信息不符"
NOT_FOUND = "查不到"
MANUAL = "需人工核对"
BAD_ID = "DOI/arXiv 号有误"
NET_FAIL = "未完成核验"


class NetworkDown(Exception):
    pass


class FetchFailed(Exception):
    pass


class RateLimited(FetchFailed):
    pass


# ---------- HTTP ----------


class Http:
    def __init__(self, cache: dict | None = None):
        self.cache = cache if cache is not None else {}
        self.lock = threading.Lock()
        self.s2_lock = threading.Lock()
        self.s2_last = 0.0
        self.crossref_sem = threading.Semaphore(3)
        self.datacite_sem = threading.Semaphore(3)
        self.openalex_sem = threading.Semaphore(2)
        self.failures = 0
        self.successes = 0
        self.s2_disabled = False
        self.openalex_disabled = False

    def get_json(self, url: str, *, data: dict | None = None, headers: dict | None = None, tries: int = 4):
        key = url + (json.dumps(data, sort_keys=True) if data else "")
        with self.lock:
            if key in self.cache:
                return self.cache[key]
        body = json.dumps(data).encode() if data is not None else None
        hdrs = {"User-Agent": UA, "Accept": "application/json", **(headers or {})}
        if body is not None:
            hdrs["Content-Type"] = "application/json"
        delay = 2.0
        for attempt in range(tries):
            try:
                req = urllib.request.Request(url, data=body, headers=hdrs)
                with urllib.request.urlopen(req, timeout=40) as resp:
                    result = json.loads(resp.read().decode("utf-8"))
                self.successes += 1
                break
            except urllib.error.HTTPError as e:
                if e.code in (400, 404, 410):
                    result = None
                    self.successes += 1
                    break
                if e.code in (429, 500, 502, 503, 504) and attempt < tries - 1:
                    retry = e.headers.get("Retry-After")
                    time.sleep(min(float(retry), 30) if retry and retry.isdigit() else delay)
                    delay *= 2
                    continue
                raise (RateLimited if e.code == 429 else FetchFailed)(f"HTTP {e.code}")
            except (urllib.error.URLError, TimeoutError, ConnectionError, OSError, json.JSONDecodeError,
                    http.client.HTTPException, UnicodeDecodeError) as e:
                if attempt < tries - 1:
                    time.sleep(delay)
                    delay *= 2
                    continue
                self.failures += 1
                if self.successes == 0 and self.failures >= 3:
                    raise NetworkDown()
                raise FetchFailed(str(e))
        with self.lock:
            self.cache[key] = result
        return result


# ---------- 数据源 → 统一记录 ----------


def _clean(s: str | None) -> str:
    if not s:
        return ""
    s = html.unescape(re.sub(r"<[^>]+>", "", s))
    return re.sub(r"\s+", " ", s).strip()


def _split_name(name: str) -> dict:
    name = name.strip()
    if CJK.search(name):
        return {"family": name[:1], "given": name[1:], "name": name}
    if "," in name:
        fam, giv = (x.strip() for x in name.split(",", 1))
        return {"family": fam, "given": giv, "name": f"{giv} {fam}".strip()}
    parts = name.split()
    if len(parts) == 1:
        return {"family": parts[0], "given": "", "name": name}
    i = len(parts) - 1
    while i > 1 and parts[i - 1].lower() in {"van", "von", "de", "der", "den", "di", "da", "du", "le", "la", "del"}:
        i -= 1
    return {"family": " ".join(parts[i:]), "given": " ".join(parts[:i]), "name": name}


def _record(**kw) -> dict:
    base = {"source": "", "title": "", "authors": [], "year": None, "years": [], "container": "", "volume": "",
            "issue": "", "pages": "", "article_number": "", "doi": "", "arxiv": "", "publisher": "", "place": "",
            "type": "other", "url": "", "related_dois": []}
    base.update(kw)
    return base


CROSSREF_TYPES = {
    "journal-article": "journal", "proceedings-article": "conference", "book": "book", "monograph": "book",
    "edited-book": "book", "reference-book": "book", "book-chapter": "chapter", "posted-content": "preprint",
    "report": "report", "dissertation": "thesis",
}


def _cr_year(item: dict, key: str) -> int | None:
    dp = (item.get(key) or {}).get("date-parts") or [[None]]
    return int(dp[0][0]) if dp and dp[0] and dp[0][0] else None


def from_crossref(item: dict) -> dict:
    title = _clean((item.get("title") or [""])[0])
    sub = item.get("subtitle") or []
    if sub and _clean(sub[0]).lower() not in title.lower():
        title = f"{title}: {_clean(sub[0])}"
    authors = []
    for a in item.get("author") or []:
        if a.get("family"):
            authors.append({"family": a["family"], "given": a.get("given", ""),
                            "name": f"{a.get('given', '')} {a['family']}".strip()})
        elif a.get("name"):
            authors.append({"family": a["name"], "given": "", "name": a["name"]})
    years = {y for k in ("issued", "published-print", "published-online", "published") if (y := _cr_year(item, k))}
    return _record(
        source="Crossref", title=title, authors=authors,
        year=_cr_year(item, "published-print") or _cr_year(item, "issued"), years=sorted(years),
        container=_clean((item.get("container-title") or [""])[0]),
        volume=item.get("volume", ""), issue=item.get("issue", ""),
        pages=(item.get("page") or "").replace("--", "-"), article_number=item.get("article-number", ""),
        doi=item.get("DOI", ""), publisher=item.get("publisher", ""), place=item.get("publisher-location", ""),
        type=CROSSREF_TYPES.get(item.get("type", ""), "other"),
        url=f"https://doi.org/{item['DOI']}" if item.get("DOI") else "",
    )


DATACITE_TYPES = {"Preprint": "preprint", "JournalArticle": "journal", "ConferencePaper": "conference", "Book": "book",
                  "BookChapter": "chapter", "Dissertation": "thesis", "Report": "report"}


def from_datacite(d: dict) -> dict:
    a = d.get("attributes") or {}
    titles = a.get("titles") or [{}]
    authors = []
    for c in a.get("creators") or []:
        if c.get("familyName"):
            authors.append({"family": c["familyName"], "given": c.get("givenName", ""),
                            "name": f"{c.get('givenName', '')} {c['familyName']}".strip()})
        elif c.get("name"):
            authors.append(_split_name(c["name"]) if c.get("nameType") == "Personal"
                           else {"family": c["name"], "given": "", "name": c["name"]})
    year = int(a["publicationYear"]) if str(a.get("publicationYear") or "").isdigit() else None
    doi = a.get("doi") or ""
    arxiv = doi.split("arxiv.", 1)[1] if doi.lower().startswith("10.48550/arxiv.") else ""
    pub = a.get("publisher")
    pub = pub.get("name", "") if isinstance(pub, dict) else (pub or "")
    kind = DATACITE_TYPES.get((a.get("types") or {}).get("resourceTypeGeneral", ""), "other")
    related = [r["relatedIdentifier"] for r in a.get("relatedIdentifiers") or []
               if r.get("relatedIdentifierType") == "DOI" and r.get("relatedIdentifier")
               and r.get("relationType") in ("IsVersionOf", "IsPreviousVersionOf", "IsIdenticalTo", "HasVersion")
               and not r["relatedIdentifier"].lower().startswith("10.48550/")]
    return _record(
        source="DataCite", title=_clean(titles[0].get("title")), authors=authors, year=year,
        years=[year] if year else [], container="arXiv" if arxiv else pub, doi="" if arxiv else doi, arxiv=arxiv,
        publisher=pub, type=kind, related_dois=related,
        url=f"https://arxiv.org/abs/{arxiv}" if arxiv else f"https://doi.org/{doi}",
    )


def from_s2(p: dict) -> dict:
    ext = p.get("externalIds") or {}
    journal = p.get("journal") or {}
    venue_obj = p.get("publicationVenue") or {}
    venue = venue_obj.get("name") or p.get("venue") or journal.get("name") or ""
    types = p.get("publicationTypes") or []
    jname = (journal.get("name") or "").lower()
    if (jname == "arxiv" or venue.lower() in ("arxiv.org", "arxiv")) and "Conference" not in types:
        kind, venue = "preprint", "arXiv"
    elif "Conference" in types or venue_obj.get("type") == "conference":
        kind = "conference"
    elif "JournalArticle" in types or venue_obj.get("type") == "journal":
        kind = "journal"
    elif "Book" in types:
        kind = "book"
    else:
        kind = "other"
    vol = journal.get("volume") or ""
    if vol.startswith("abs/"):
        vol = ""
    doi = ext.get("DOI", "") or ""
    if doi.lower().startswith("10.48550/"):
        doi = ""
    return _record(
        source="Semantic Scholar", title=_clean(p.get("title")),
        authors=[_split_name(a.get("name", "")) for a in p.get("authors") or [] if a.get("name")],
        year=p.get("year"), years=[p["year"]] if p.get("year") else [],
        container=venue, volume=vol, pages=(journal.get("pages") or "").strip(),
        doi=doi, arxiv=ext.get("ArXiv", "") or "", type=kind, url=p.get("url") or "",
    )


OPENALEX_TYPES = {"article": "journal", "preprint": "preprint", "book": "book", "book-chapter": "chapter",
                  "dissertation": "thesis", "report": "report", "review": "review"}


def from_openalex(w: dict) -> dict:
    src = ((w.get("primary_location") or {}).get("source") or {})
    b = w.get("biblio") or {}
    kind = OPENALEX_TYPES.get(w.get("type", ""), "other")
    if src.get("type") == "conference":
        kind = "conference"
    elif src.get("type") == "repository" and kind == "journal":
        kind = "preprint"
    return _record(
        source="OpenAlex", title=_clean(w.get("title") or w.get("display_name")),
        authors=[_split_name(a["author"]["display_name"]) for a in w.get("authorships") or []
                 if (a.get("author") or {}).get("display_name")],
        year=w.get("publication_year"), years=[w["publication_year"]] if w.get("publication_year") else [],
        container=src.get("display_name") or "", volume=b.get("volume") or "", issue=b.get("issue") or "",
        pages="-".join(x for x in (b.get("first_page"), b.get("last_page")) if x),
        doi=(w.get("doi") or "").replace("https://doi.org/", ""), publisher=src.get("host_organization_name") or "",
        type=kind, url=w.get("doi") or w.get("id", ""),
    )


class Sources:
    def __init__(self, http: Http):
        self.http = http
        self.mailto = os.environ.get("ZHIYAN_CONTACT_EMAIL", "")
        self.oa_key = os.environ.get("OPENALEX_API_KEY", "")
        self.s2_key = os.environ.get("S2_API_KEY", "")

    def _cr(self, url: str):
        if self.mailto:
            url += ("&" if "?" in url else "?") + "mailto=" + urllib.parse.quote(self.mailto)
        with self.http.crossref_sem:
            return self.http.get_json(url)

    def crossref_doi(self, doi: str) -> dict | None:
        r = self._cr("https://api.crossref.org/works/" + urllib.parse.quote(doi, safe="/"))
        return from_crossref(r["message"]) if r and r.get("message") else None

    def crossref_search(self, query: str, rows: int = 6) -> list[dict]:
        q = urllib.parse.quote(query[:400])
        r = self._cr(f"https://api.crossref.org/works?rows={rows}&query.bibliographic={q}")
        return [from_crossref(i) for i in ((r or {}).get("message") or {}).get("items") or []]

    def datacite_doi(self, doi: str) -> dict | None:
        with self.http.datacite_sem:
            r = self.http.get_json("https://api.datacite.org/dois/" + urllib.parse.quote(doi.lower(), safe="/"))
        return from_datacite(r["data"]) if r and r.get("data") else None

    def _s2(self, url: str):
        if self.http.s2_disabled:
            return None
        headers = {"x-api-key": self.s2_key} if self.s2_key else None
        with self.http.s2_lock:
            wait = 1.1 - (time.time() - self.http.s2_last)
            if wait > 0:
                time.sleep(wait)
            try:
                return self.http.get_json(url, headers=headers, tries=4 if self.s2_key else 1)
            except FetchFailed:
                self.http.s2_disabled = True
                return None
            finally:
                self.http.s2_last = time.time()

    def s2_doi(self, doi: str) -> dict | None:
        r = self._s2(f"https://api.semanticscholar.org/graph/v1/paper/DOI:{urllib.parse.quote(doi, safe='/')}"
                     f"?fields={S2_FIELDS}")
        return from_s2(r) if r else None

    def s2_match(self, title: str) -> dict | None:
        q = urllib.parse.quote(title[:300])
        r = self._s2(f"https://api.semanticscholar.org/graph/v1/paper/search/match?query={q}&fields={S2_FIELDS}")
        data = (r or {}).get("data") or []
        return from_s2(data[0]) if data else None

    def openalex_search(self, title: str) -> list[dict]:
        if self.http.openalex_disabled:
            return []
        q = urllib.parse.quote(title[:300])
        url = f"https://api.openalex.org/works?per_page=5&search={q}"
        if self.oa_key:
            url += "&api_key=" + urllib.parse.quote(self.oa_key)
        with self.http.openalex_sem:
            try:
                r = self.http.get_json(url, tries=2)
            except FetchFailed:
                self.http.openalex_disabled = True
                return []
        return [from_openalex(w) for w in (r or {}).get("results") or []]


# ---------- 打分 ----------


def _lcs(a: list[str], b: list[str]) -> int:
    if not a or not b:
        return 0
    prev = [0] * (len(b) + 1)
    for x in a:
        cur = [0]
        for j, y in enumerate(b, 1):
            cur.append(prev[j - 1] + 1 if x == y else max(prev[j], cur[j - 1]))
        prev = cur
    return prev[-1]


def title_score(cand_title: str, entry: Entry) -> float:
    """候选题名在原条目里能对上多少；原条目题名被截短时给 0.85（会标「题名不完全一致」）。"""
    ct = tokens(cand_title)
    if not ct:
        return 0.0
    cover = _lcs(ct, tokens(entry.raw)) / len(ct)
    est = tokens(entry.title_guess)
    if not est:
        return round(cover * (1.0 if len(ct) >= 4 else 0.7), 3)
    ratio = len(ct) / len(est)
    score = cover * (ratio if ratio < 0.8 else 1.0)
    if score < 0.9 and len(est) >= 4 and len(est) / len(ct) >= 0.5 and _lcs(est, ct) / len(est) >= 0.95:
        score = max(score, 0.85)
    return round(score, 3)


def author_ok(cand: dict, entry: Entry) -> bool | None:
    if not cand["authors"]:
        return None
    head = fold(entry.raw[:160])
    for a in cand["authors"][:3]:
        fam = fold(a["family"]).strip()
        if fam and (re.search(rf"(?<![a-z]){re.escape(fam)}(?![a-z])", head) or (CJK.search(fam) and fam in head)):
            return True
    fa = fold(entry.first_author)
    if fa and any(fa == fold(a["family"]) or fa in fold(a["name"]).split() for a in cand["authors"]):
        return True
    return False


def year_ok(cand: dict, entry: Entry) -> bool | None:
    if not entry.years or not cand["years"]:
        return None
    return any(y in entry.years for y in cand["years"])


def compat(cand: dict, entry: Entry) -> int:
    """条目类型与候选记录类型是否相容：2 吻合，1 可接受，0 排除（如专著匹配到书评）。"""
    k, t = entry.kind, cand["type"]
    if t == "review":
        return 0
    if k == "book":
        return 2 if t == "book" else 1 if t in ("other", "report") else 0
    if k in ("journal", "conference"):
        return 2 if t in ("journal", "conference") else 0 if t in ("book", "chapter") else 1
    if k == "preprint":
        return 2 if t == "preprint" else 1
    if k in ("report", "thesis"):
        return 2 if t == k else 1
    return 1


SOURCE_RANK = {"Crossref": 3, "DataCite": 2, "Semantic Scholar": 1, "OpenAlex": 0}


def rank(cand: dict, entry: Entry) -> tuple:
    s = title_score(cand["title"], entry)
    return (s >= 0.9, author_ok(cand, entry) is not False, year_ok(cand, entry) is not False, round(s, 2),
            compat(cand, entry), cand["type"] != "preprint" or entry.kind == "preprint", SOURCE_RANK[cand["source"]])


def good_enough(cand: dict, entry: Entry) -> bool:
    return (title_score(cand["title"], entry) >= 0.9 and year_ok(cand, entry) is not False
            and author_ok(cand, entry) is not False and compat(cand, entry) > 0)


# ---------- 核验 ----------


@dataclass
class Result:
    entry: Entry
    verdict: str
    notes: list[str] = field(default_factory=list)
    record: dict | None = None
    score: float = 0.0
    fmt_ok: bool = False
    published: dict | None = None


def _first_page(p: str) -> str:
    first = re.split(r"[-–—]", p or "")[0].strip()
    return first.split(":")[-1].lstrip("0") or first


def _year_issue(entry: Entry, rec: dict, s: float, a: bool | None) -> tuple[str | None, str | None, bool]:
    """返回 (问题, 提示, 能否用数据库记录排版)。"""
    if year_ok(rec, entry) is not False:
        return None, None, True
    diff = min(abs(x - y) for x in entry.years for y in rec["years"])
    cited = "、".join(str(y) for y in dict.fromkeys(entry.years))
    if rec["type"] == "preprint" and entry.kind != "preprint" and diff <= 1:
        return None, f"数据库找到的是预印本版本（{rec['year']} 年），与原条目年份相差 1 年，一般属正常", False
    if (s >= 0.9 and a is not False and entry.kind != "preprint"
            and (rec["type"] in ("preprint", "other") or rec["source"] == "OpenAlex")
            and min(rec["years"]) > max(entry.years) + 1):
        return None, (f"题名、作者与数据库记录一致，但数据库年份为 {rec['year']}（可能是转载、重复收录或数据库年份有误），"
                      f"原条目年份 {cited} 待人工确认"), False
    extra = "（可能是网络首发与正式出版的年份差异）" if diff == 1 else ""
    return f"年份：原条目 {cited}，数据库为 {rec['year']}{extra}", None, True


def _conclude(entry: Entry, rec: dict, s: float) -> Result:
    issues, notes = [], []
    a = author_ok(rec, entry)
    if s < 0.9:
        issues.append(f"题名与数据库记录不完全一致，数据库题名为《{rec['title']}》")
    issue, note, fmt_ok = _year_issue(entry, rec, s, a)
    if issue:
        issues.append(issue)
    if note:
        notes.append(note)
    if a is False:
        issues.append("作者：数据库记录的作者为 " + "、".join(x["name"] for x in rec["authors"][:3]))
    if rec["pages"] and entry.pages and "-" in rec["pages"] and _first_page(rec["pages"]) != entry.pages[0].lstrip("0"):
        issues.append(f"页码：原条目 {entry.pages[0]}-{entry.pages[1]}，数据库为 {rec['pages']}")
    if rec["volume"] and entry.vol_issue and rec["volume"] != entry.vol_issue[0]:
        issues.append(f"卷号：原条目 {entry.vol_issue[0]}，数据库为 {rec['volume']}")
    if rec["type"] == "preprint" and entry.kind not in ("preprint", "report", "unknown") and not note:
        notes.append("数据库只找到预印本版本，原条目中的期刊/会议信息未能核对")
        fmt_ok = False
    if s < 0.9 and (a is not True or year_ok(rec, entry) is False):
        fmt_ok = False
    if compat(rec, entry) == 0:
        fmt_ok = False
    return Result(entry, MISMATCH if issues else VERIFIED, issues + notes, rec, s, fmt_ok)


def _not_found(entry: Entry) -> Result:
    if entry.is_cjk:
        return Result(entry, MANUAL, ["中文文献：国际数据库收录有限，请到知网、万方检索核对；若都查不到，可能条目有误或是编造的"])
    return Result(entry, NOT_FOUND, ["Crossref、DataCite、Semantic Scholar、OpenAlex 均未找到匹配记录。查不到不等于是假的"
                                     "（部分书籍、报告、会议论文未被收录），请人工核对；人工也查不到的，不要引用"])


NOTITLE_NOTE = "原条目没有写文章题名（化学、材料类期刊常见写法），已按作者、年份、卷号、页码匹配到数据库记录，完整题名见「数据库题名」一栏"


def _notitle_match(c: dict, entry: Entry) -> bool:
    page = _first_page(c["pages"] or c["article_number"] or "")
    return (author_ok(c, entry) is True and year_ok(c, entry) is not False and page == entry.first_page.lstrip("0")
            and (not c["volume"] or c["volume"] == entry.volume))


def _search_notitle(entry: Entry, src: Sources) -> Result:
    for c in src.crossref_search(entry.raw):
        if _notitle_match(c, entry):
            res = _conclude(entry, c, 1.0)
            res.notes.append(NOTITLE_NOTE)
            return res
    return Result(entry, NOT_FOUND, ["原条目没有写文章题名，按作者、年份、卷号、页码在 Crossref 中没有找到对应文章。"
                                     "请核对这几项是否写对，或补上文章题名后重新运行；查不到不等于是假的，请人工核对"])


def _search(entry: Entry, src: Sources) -> Result:
    if entry.notitle:
        return _search_notitle(entry, src)
    query = re.sub(r"\s+", " ", DOI_RE.sub(" ", ARXIV_RE.sub(" ", entry.raw)))
    title = entry.title_guess or query[:200]
    cands = src.crossref_search(query)
    if not any(good_enough(c, entry) for c in cands):
        m = src.s2_match(title)
        if m:
            cands.append(m)
    if not any(good_enough(c, entry) for c in cands):
        cands += src.openalex_search(title)
    cands = [c for c in cands if compat(c, entry) > 0
             and not (author_ok(c, entry) is False and year_ok(c, entry) is False)]
    if not cands:
        return _not_found(entry)
    best = max(cands, key=lambda c: rank(c, entry))
    s = title_score(best["title"], entry)
    if s < 0.75 or (entry.is_cjk and (s < 0.9 or author_ok(best, entry) is not True)):
        return _not_found(entry)
    if best["doi"] and best["source"] != "Crossref":
        full = src.crossref_doi(best["doi"])
        if full and title_score(full["title"], entry) >= s - 0.05 and compat(full, entry) > 0:
            full["arxiv"] = best["arxiv"]
            best = full
    return _conclude(entry, best, s)


def _published_version(entry: Entry, pre: dict, src: Sources) -> dict | None:
    def ok(c: dict | None) -> bool:
        return bool(c) and c["type"] in ("journal", "conference") and bool(c["container"]) \
            and title_score(c["title"], entry) >= 0.9 and author_ok(c, entry) is True \
            and (c["year"] or 0) >= (pre["year"] or 0)
    for doi in pre["related_dois"][:2]:
        c = src.crossref_doi(doi)
        if ok(c):
            return c
    for c in src.crossref_search(f"{pre['title']} {' '.join(a['family'] for a in pre['authors'][:3])}", rows=4):
        if ok(c) and title_score(c["title"], entry) >= 0.95:
            return c
    return None


def _verify(entry: Entry, src: Sources) -> Result:
    pre_note = None
    if entry.incomplete:
        return Result(entry, NOT_FOUND, ["条目信息不完整（缺少题名、作者等关键信息），无法检索。请补全后重新运行"])
    if entry.arxiv:
        rec = src.datacite_doi(f"10.48550/arXiv.{entry.arxiv}")
        if rec:
            s = title_score(rec["title"], entry)
            if s >= 0.6:
                res = _conclude(entry, rec, s)
                pub = _published_version(entry, rec, src)
                if pub:
                    res.published = pub
                    res.notes.append(f"该预印本已正式发表于 {pub['container']}（{pub['year']}），建议改引正式版本")
                return res
            pre_note = f"arXiv:{entry.arxiv} 对应的是《{rec['title']}》，与条目题名不一致"
        else:
            pre_note = f"arXiv:{entry.arxiv} 不存在"
    elif entry.doi:
        rec = src.crossref_doi(entry.doi) or src.datacite_doi(entry.doi) or src.s2_doi(entry.doi)
        if rec:
            if entry.notitle and _notitle_match(rec, entry):
                res = _conclude(entry, rec, 1.0)
                res.notes.append(NOTITLE_NOTE)
                return res
            s = title_score(rec["title"], entry)
            if s >= 0.6:
                return _conclude(entry, rec, s)
            pre_note = f"DOI {entry.doi} 对应的是《{rec['title']}》，与条目题名不一致"
        else:
            pre_note = f"DOI {entry.doi} 在 Crossref、DataCite 中都不存在"

    res = _search(entry, src)
    if pre_note:
        if res.record:
            found = res.record.get("doi") or (f"arXiv:{res.record['arxiv']}" if res.record.get("arxiv") else "")
            res.notes.insert(0, f"{pre_note}；按题名找到的记录" + (f"编号为 {found}" if found else "见右侧"))
        else:
            res.notes.insert(0, f"{pre_note}，按题名也未找到，可能写错或是编造的")
        res.verdict = BAD_ID
    return res


def verify(entry: Entry, src: Sources) -> Result:
    try:
        return _verify(entry, src)
    except FetchFailed as e:
        return Result(entry, NET_FAIL, [f"网络请求失败（{e}），本条未能完成核验；稍后重新运行即可，已查过的条目有缓存"])
