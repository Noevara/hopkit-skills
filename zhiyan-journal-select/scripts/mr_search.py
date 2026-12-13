"""新意检索：用关键词查 OpenAlex 和 Semantic Scholar 的近几年文献（只发送关键词，不发送稿件内容）。"""

from __future__ import annotations

import html
import json
import os
import re
import time
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
from difflib import SequenceMatcher

UA = "zhiyan-mock-review/1.0 (https://hopkit.ai)"
LREF = re.compile(r"(?<![A-Za-z0-9\-])L\d+(?![\d\-])(?!\s*(?i:norm|regulari|loss|penalt|distance|cache|正则|范数|损失|惩罚|距离|椎|缓存))")
DOI_RE = re.compile(r"\b10\.\d{4,9}/[^\s\"'<>，。；、）)\]]+", re.I)


class NetworkDown(Exception):
    pass


class FetchFailed(Exception):
    pass


class Http:
    def __init__(self, cache: dict | None = None):
        self.cache = cache if cache is not None else {}
        self.failures = 0
        self.successes = 0

    def get_json(self, url: str, headers: dict | None = None, tries: int = 4):
        if url in self.cache:
            return self.cache[url]
        hdrs = {"User-Agent": UA, "Accept": "application/json", **(headers or {})}
        delay = 2.0
        for attempt in range(tries):
            try:
                with urllib.request.urlopen(urllib.request.Request(url, headers=hdrs), timeout=40) as resp:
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
                raise FetchFailed(f"HTTP {e.code}")
            except (urllib.error.URLError, TimeoutError, ConnectionError, OSError, json.JSONDecodeError) as e:
                if attempt < tries - 1:
                    time.sleep(delay)
                    delay *= 2
                    continue
                self.failures += 1
                if self.successes == 0 and self.failures >= 2:
                    raise NetworkDown()
                raise FetchFailed(str(e))
        self.cache[url] = result
        return result


def _clean(s) -> str:
    if not s:
        return ""
    s = html.unescape(re.sub(r"<[^>]+>", "", str(s)))
    return re.sub(r"\s+", " ", s).strip()


def norm_doi(s: str) -> str:
    s = (s or "").strip().lower()
    s = re.sub(r"^(?:https?://(?:dx\.)?doi\.org/|doi:\s*)", "", s)
    return s.rstrip(".,;")


def fold(s: str) -> str:
    s = unicodedata.normalize("NFKD", s or "")
    return "".join(c for c in s if not unicodedata.combining(c)).lower()


def title_key(t: str) -> str:
    return re.sub(r"[^0-9a-z㐀-鿿]+", "", fold(t))


def _family(name: str) -> str:
    name = name.strip()
    if re.search(r"[㐀-鿿]", name):
        return name[:1]
    if "," in name:
        return name.split(",", 1)[0].strip()
    parts = name.split()
    return parts[-1] if parts else ""


def _abstract_oa(inv: dict | None) -> str:
    if not inv:
        return ""
    pos = []
    for w, idx in inv.items():
        for i in idx:
            pos.append((i, w))
    return _clean(" ".join(w for _, w in sorted(pos)))


def from_openalex(w: dict) -> dict:
    src = ((w.get("primary_location") or {}).get("source") or {})
    kind = w.get("type") or ""
    if src.get("type") == "repository" or kind == "preprint":
        kind = "预印本"
    elif kind in ("article", "review", "letter"):
        kind = "综述" if kind == "review" else "期刊论文"
    else:
        kind = kind or "其他"
    authors = [a["author"]["display_name"] for a in w.get("authorships") or [] if (a.get("author") or {}).get("display_name")]
    return {"题目": _clean(w.get("title") or w.get("display_name")), "作者": authors, "年份": w.get("publication_year"),
            "来源": src.get("display_name") or "", "类型": kind, "DOI": norm_doi(w.get("doi") or ""),
            "链接": w.get("doi") or w.get("id") or "", "摘要": _abstract_oa(w.get("abstract_inverted_index")),
            "被引": w.get("cited_by_count") or 0, "数据库": ["OpenAlex"]}


def from_s2(p: dict) -> dict:
    ext = p.get("externalIds") or {}
    doi = norm_doi(ext.get("DOI") or "")
    if not doi and ext.get("ArXiv"):
        doi = f"10.48550/arxiv.{ext['ArXiv'].lower()}"
    venue = p.get("venue") or ((p.get("journal") or {}).get("name") or "")
    types = p.get("publicationTypes") or []
    kind = "预印本" if (venue.lower() in ("arxiv", "arxiv.org", "biorxiv", "medrxiv") or ext.get("ArXiv")) and \
        "JournalArticle" not in types else ("综述" if "Review" in types else "期刊论文" if "JournalArticle" in types else "其他")
    return {"题目": _clean(p.get("title")), "作者": [a.get("name", "") for a in p.get("authors") or [] if a.get("name")],
            "年份": p.get("year"), "来源": venue, "类型": kind, "DOI": doi,
            "链接": f"https://doi.org/{doi}" if doi else (p.get("url") or ""), "摘要": _clean(p.get("abstract")),
            "被引": p.get("citationCount") or 0, "数据库": ["Semantic Scholar"]}


class Searcher:
    def __init__(self, http: Http):
        self.http = http
        self.mailto = os.environ.get("ZHIYAN_CONTACT_EMAIL", "")
        self.oa_key = os.environ.get("OPENALEX_API_KEY", "")
        self.s2_key = os.environ.get("S2_API_KEY", "")
        self.s2_off = False
        self.s2_last = 0.0
        self.notes: list[str] = []

    def openalex(self, q: str, since: int, n: int) -> list[dict]:
        sel = "id,doi,title,display_name,publication_year,authorships,primary_location,type,abstract_inverted_index,cited_by_count"
        url = (f"https://api.openalex.org/works?search={urllib.parse.quote(q)}&per_page={n}&select={sel}"
               f"&filter=from_publication_date:{since}-01-01")
        if self.mailto:
            url += "&mailto=" + urllib.parse.quote(self.mailto)
        if self.oa_key:
            url += "&api_key=" + urllib.parse.quote(self.oa_key)
        try:
            r = self.http.get_json(url, tries=3)
        except FetchFailed as e:
            self.notes.append(f"OpenAlex 查询「{q}」失败（{e}）")
            return []
        return [from_openalex(w) for w in (r or {}).get("results") or []]

    def s2(self, q: str, since: int, n: int) -> list[dict]:
        if self.s2_off:
            return []
        fields = "title,year,externalIds,abstract,authors,venue,journal,publicationTypes,citationCount,url"
        url = (f"https://api.semanticscholar.org/graph/v1/paper/search?query={urllib.parse.quote(q)}"
               f"&year={since}-&limit={n}&fields={fields}")
        wait = 1.2 - (time.time() - self.s2_last)
        if wait > 0:
            time.sleep(wait)
        try:
            r = self.http.get_json(url, headers={"x-api-key": self.s2_key} if self.s2_key else None,
                                   tries=4 if self.s2_key else 2)
        except FetchFailed as e:
            self.s2_off = True
            self.notes.append(f"Semantic Scholar 暂时不可用（{e}），这次只用了 OpenAlex 的结果")
            return []
        finally:
            self.s2_last = time.time()
        return [from_s2(p) for p in (r or {}).get("data") or []]


def merge(store: dict, rec: dict, query: str) -> None:
    """store: key -> 记录；同一篇（DOI 或题目相同）合并来源和检索词。"""
    if not rec["题目"]:
        return
    key = rec["DOI"] or "t:" + title_key(rec["题目"])
    tk = title_key(rec["题目"])
    hit = store.get(key)
    if hit is None:
        hit = next((v for v in store.values() if title_key(v["题目"]) == tk), None)
    if hit is None:
        rec["检索词"] = [query]
        store[key] = rec
        return
    for k in ("DOI", "摘要", "来源"):
        if not hit.get(k) and rec.get(k):
            hit[k] = rec[k]
    hit["被引"] = max(hit.get("被引") or 0, rec.get("被引") or 0)
    hit["数据库"] = sorted(set(hit["数据库"]) | set(rec["数据库"]))
    if query not in hit["检索词"]:
        hit["检索词"].append(query)


def is_self(rec: dict, title: str) -> bool:
    a, b = title_key(rec["题目"]), title_key(title)
    if not a or not b or len(b) < 20:
        return False
    return SequenceMatcher(None, a, b).ratio() >= 0.85


def number(works: list[dict]) -> list[dict]:
    """按相关度（命中检索词数）、年份、被引排序后编 L1、L2…；已有编号的保持不变，疑似本稿的不编号。"""
    used = {w["编号"] for w in works if w.get("编号")}
    nxt = max([int(x[1:]) for x in used] + [0]) + 1
    fresh = sorted([w for w in works if not w.get("编号") and not w.get("本稿")],
                   key=lambda w: (-len(w["检索词"]), -(w.get("年份") or 0), -(w.get("被引") or 0)))
    for w in fresh:
        w["编号"] = f"L{nxt}"
        nxt += 1
    return sorted(works, key=lambda w: int(w["编号"][1:]) if w.get("编号") else 10 ** 6)


def ref_short(w: dict) -> str:
    au = w.get("作者") or []
    first = _family(au[0]) if au else ""
    who = f"{first} et al." if len(au) > 2 else " & ".join(_family(a) for a in au) if au else ""
    return f"{who} ({w.get('年份') or 'n.d.'})".strip()


def ref_full(w: dict) -> str:
    au = w.get("作者") or []
    who = ", ".join(au[:3]) + (" et al." if len(au) > 3 else "")
    parts = [who, f"({w.get('年份') or 'n.d.'})", w["题目"] + ".", w.get("来源") or ""]
    s = " ".join(p for p in parts if p).strip()
    if w.get("DOI"):
        s += f" https://doi.org/{w['DOI']}"
    return s


def families(w: dict) -> list[str]:
    return [fold(_family(a)) for a in w.get("作者") or []]


def render_md(data: dict) -> str:
    works = [w for w in data["works"] if not w.get("本稿")]
    selfs = [w for w in data["works"] if w.get("本稿")]
    out = ["# 检索结果", "",
           f"检索范围：{data['起始年份']} 年至今，OpenAlex 和 Semantic Scholar（含预印本）。只发送了关键词，没有发送稿件内容。", "",
           "检索词：" + "；".join(f"「{q}」" for q in data["queries"]), "",
           "意见和新意对比里提到的文献只能来自这里，「文献」字段写编号（L3）或 DOI。没检索到相近工作就如实写「未检索到」。", ""]
    if data.get("notes"):
        out += ["检索时的情况：" + "；".join(data["notes"]), ""]
    if selfs:
        out += ["疑似本稿自己（预印本或已发表版本），已排除：" + "；".join(f"{w['题目']}（{w.get('年份')}）" for w in selfs), ""]
    out += [f"共 {len(works)} 篇。", "", "---", ""]
    for w in works:
        au = w.get("作者") or []
        out.append(f"## {w['编号']}　{w['题目']}")
        out.append("")
        meta = [", ".join(au[:4]) + (" 等" if len(au) > 4 else ""), str(w.get("年份") or ""), w.get("来源") or "",
                w.get("类型") or "", f"被引 {w.get('被引') or 0}"]
        out.append("　".join(m for m in meta if m))
        out.append("")
        out.append(f"DOI：{w['DOI']}" if w.get("DOI") else f"链接：{w.get('链接') or '（无）'}")
        out.append(f"检索词：{'；'.join(w['检索词'])}")
        out.append("")
        ab = w.get("摘要") or ""
        out.append(("摘要：" + (ab[:1500] + "…" if len(ab) > 1500 else ab)) if ab else "摘要：（数据库里没有摘要，只能看题目判断）")
        out.append("")
    return "\n".join(out)
