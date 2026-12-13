"""选刊数据：OpenAlex 检索和期刊画像，Crossref / PubMed 的收稿、录用日期，期刊官网的 Aims & Scope。
只发送检索词、DOI、ISSN 和期刊名，不发送稿件内容。"""

from __future__ import annotations

import html
import os
import re
import statistics
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import date, datetime

import mr_search
from mr_search import FetchFailed, Http, NetworkDown, from_openalex, norm_doi  # noqa: F401

OA = "https://api.openalex.org"
BROWSER_UA = ("Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) "
              "Chrome/126.0 Safari/537.36")
WORK_SEL = "id,doi,title,display_name,publication_year,authorships,primary_location,type,abstract_inverted_index,cited_by_count"
SRC_SEL = ("id,display_name,issn_l,issn,host_organization_name,type,is_oa,is_in_doaj,apc_usd,summary_stats,"
           "counts_by_year,homepage_url,works_count,country_code")
ISSN_RE = re.compile(r"^\d{4}-?\d{3}[\dXx]$")
THIS_YEAR = date.today().year


class TimedHttp(Http):
    """总时限到了就不再发新请求（按没取到处理），数据源卡住时不会一直拖下去。"""

    def __init__(self, secs: float | None = None):
        super().__init__()
        self.until = time.monotonic() + secs if secs else None

    def late(self) -> bool:
        return self.until is not None and time.monotonic() > self.until

    def get_json(self, url: str, headers: dict | None = None, tries: int = 4):
        if url not in self.cache and self.late():
            raise FetchFailed("到了时限")
        return super().get_json(url, headers, tries)


def short_id(oa_id: str) -> str:
    return (oa_id or "").rstrip("/").rsplit("/", 1)[-1]


def oa_url(path: str, **params) -> str:
    if os.environ.get("ZHIYAN_CONTACT_EMAIL"):
        params["mailto"] = os.environ["ZHIYAN_CONTACT_EMAIL"]
    if os.environ.get("OPENALEX_API_KEY"):
        params["api_key"] = os.environ["OPENALEX_API_KEY"]
    return f"{OA}/{path}?" + urllib.parse.urlencode(params, safe=":,|", quote_via=urllib.parse.quote)


def get_text(http: Http, url: str, ua: str = BROWSER_UA, tries: int = 2, timeout: int = 30) -> str | None:
    """取网页或 XML 原文；404 / 403 返回 None。结果和 JSON 一样存进 http.cache。"""
    key = "text:" + url
    if key in http.cache:
        return http.cache[key]
    if isinstance(http, TimedHttp) and http.late():
        return None
    delay = 2.0
    text = None
    for attempt in range(tries):
        try:
            req = urllib.request.Request(url, headers={"User-Agent": ua, "Accept": "text/html,application/xml;q=0.9,*/*;q=0.8",
                                                       "Accept-Language": "en-US,en;q=0.9"})
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                raw = resp.read(3_000_000)
                enc = resp.headers.get_content_charset() or "utf-8"
            text = raw.decode(enc, "replace")
            break
        except urllib.error.HTTPError as e:
            if e.code in (429, 500, 502, 503, 504) and attempt < tries - 1:
                time.sleep(delay)
                delay *= 2
                continue
            text = None
            break
        except (urllib.error.URLError, TimeoutError, ConnectionError, OSError):
            if attempt < tries - 1:
                time.sleep(delay)
                continue
            text = None
    http.cache[key] = text
    return text


# ---------- 检索 ----------

def search_works(http: Http, q: str, since: int, n: int = 100) -> list[dict]:
    url = oa_url("works", search=q, per_page=n, select=WORK_SEL,
                 filter=f"from_publication_date:{since}-01-01,type:article|review")
    r = http.get_json(url, tries=3)
    out = []
    for w in (r or {}).get("results") or []:
        rec = from_openalex(w)
        src = ((w.get("primary_location") or {}).get("source") or {})
        rec["期刊ID"] = short_id(src.get("id") or "")
        rec["期刊类型"] = src.get("type") or ""
        out.append(rec)
    return out


def search_in_journal(http: Http, sid: str, q: str, since: int, n: int = 6) -> list[dict]:
    url = oa_url("works", search=q, per_page=n, select=WORK_SEL,
                 filter=f"primary_location.source.id:{sid},from_publication_date:{since}-01-01,type:article|review")
    r = http.get_json(url, tries=3)
    out = []
    for w in (r or {}).get("results") or []:
        rec = from_openalex(w)
        rec["期刊ID"] = sid
        out.append(rec)
    return out


def resolve_dois(http: Http, dois: list[str]) -> dict[str, dict]:
    """参考文献 DOI → {期刊ID, 期刊, 年份}；查不到的不返回。"""
    out = {}
    clean = [d for d in dict.fromkeys(dois) if d and not re.search(r"[,|\s]", d)]
    for i in range(0, len(clean), 40):
        part = clean[i:i + 40]
        url = oa_url("works", filter="doi:" + "|".join(part), per_page=50, select="doi,publication_year,primary_location")
        try:
            r = http.get_json(url, tries=3)
        except FetchFailed:
            continue
        for w in (r or {}).get("results") or []:
            src = ((w.get("primary_location") or {}).get("source") or {})
            if src.get("id"):
                out[norm_doi(w.get("doi") or "")] = {"期刊ID": short_id(src["id"]), "期刊": src.get("display_name") or "",
                                                     "期刊类型": src.get("type") or "", "年份": w.get("publication_year")}
    return out


def source_meta(http: Http, ids: list[str]) -> dict[str, dict]:
    out = {}
    ids = [i for i in dict.fromkeys(ids) if i]
    for i in range(0, len(ids), 40):
        url = oa_url("sources", filter="openalex_id:" + "|".join(ids[i:i + 40]), per_page=50, select=SRC_SEL)
        r = http.get_json(url, tries=3)
        for s in (r or {}).get("results") or []:
            out[short_id(s["id"])] = s
    return out


def find_sources(http: Http, name: str) -> list[dict]:
    name = name.strip()
    if ISSN_RE.match(name):
        issn = name.upper() if "-" in name else name[:4] + "-" + name[4:].upper()
        url = oa_url("sources", filter=f"issn:{issn}", select=SRC_SEL)
    else:
        url = oa_url("sources", search=name, per_page=8, select=SRC_SEL)
    r = http.get_json(url, tries=3)
    return (r or {}).get("results") or []


def _count(http: Http, flt: str) -> int | None:
    try:
        r = http.get_json(oa_url("works", filter=flt, per_page=1, select="id"), tries=3)
    except FetchFailed:
        return None
    return ((r or {}).get("meta") or {}).get("count")


def _group_types(http: Http, flt: str) -> dict[str, int]:
    try:
        r = http.get_json(oa_url("works", filter=flt, group_by="type"), tries=3)
    except FetchFailed:
        return {}
    return {g["key"].rsplit("/", 1)[-1]: g["count"] for g in (r or {}).get("group_by") or []}


# ---------- 审稿周期 ----------

_DATE_FMTS = ("%Y-%m-%d", "%d %B %Y", "%d %b %Y", "%B %d, %Y", "%b %d, %Y", "%d %B, %Y", "%Y/%m/%d", "%d/%m/%Y")


def parse_date(s: str) -> date | None:
    s = re.sub(r"\s+", " ", (s or "").strip().rstrip("."))
    s = re.sub(r"(\d)(st|nd|rd|th)\b", r"\1", s)
    for f in _DATE_FMTS:
        try:
            return datetime.strptime(s, f).date()
        except ValueError:
            continue
    return None


def _summary(pairs: list[tuple[date, date, date | None]], source: str) -> dict:
    acc = [(a - r).days for r, a, _ in pairs if 0 < (a - r).days < 1500]
    onl = [(o - a).days for _, a, o in pairs if o and 0 <= (o - a).days < 730]
    if len(acc) < 5:
        return {}
    q = statistics.quantiles(acc, n=4) if len(acc) >= 4 else [min(acc), 0, max(acc)]
    out = {"来源": source, "样本": len(acc), "收稿到录用中位天数": round(statistics.median(acc)),
           "收稿到录用四分位": [round(q[0]), round(q[2])]}
    if len(onl) >= 5:
        out["录用到上线中位天数"] = round(statistics.median(onl))
    return out


def crossref_times(http: Http, issns: list[str], since: int) -> dict:
    mail = os.environ.get("ZHIYAN_CONTACT_EMAIL", "")
    for issn in issns[:3]:
        url = (f"https://api.crossref.org/journals/{issn}/works?filter=type:journal-article,from-pub-date:{since}-01-01"
               f"&rows=200&sort=published&order=desc&select=DOI,assertion" + (f"&mailto={urllib.parse.quote(mail)}" if mail else ""))
        try:
            r = http.get_json(url, tries=2)
        except FetchFailed:
            continue
        pairs = []
        for w in ((r or {}).get("message") or {}).get("items") or []:
            a = {x.get("name"): x.get("value") for x in w.get("assertion") or []}
            rec, acc = parse_date(a.get("received", "")), parse_date(a.get("accepted", ""))
            onl = parse_date(a.get("first_online", "") or a.get("published", ""))
            if rec and acc:
                pairs.append((rec, acc, onl))
        s = _summary(pairs, "Crossref")
        if s:
            return s
    return {}


_PM_ART = re.compile(r"<PubmedArticle>.*?</PubmedArticle>", re.S)
_PM_HIST = re.compile(r'<PubMedPubDate PubStatus="(\w+)">(.*?)</PubMedPubDate>', re.S)
_PM_EDATE = re.compile(r'<ArticleDate DateType="Electronic">(.*?)</ArticleDate>', re.S)


def _pm_date(block: str) -> date | None:
    """不用 xml 解析器：有的 Python 环境里 pyexpat 装坏了。"""
    def tag(name):
        m = re.search(rf"<{name}>(\d+)</{name}>", block)
        return int(m.group(1)) if m else None
    try:
        return date(tag("Year"), tag("Month") or 1, tag("Day") or 1)
    except (TypeError, ValueError):
        return None


def pubmed_times(http: Http, issns: list[str], since: int) -> dict:
    if not issns:
        return {}
    term = "(" + " OR ".join(f"{i}[is]" for i in issns[:3]) + ")"
    url = ("https://eutils.ncbi.nlm.nih.gov/entrez/eutils/esearch.fcgi?db=pubmed&retmode=json&retmax=150&sort=pub_date"
           f"&datetype=pdat&mindate={since}&maxdate={THIS_YEAR}&term={urllib.parse.quote(term)}")
    try:
        r = http.get_json(url, tries=2)
    except FetchFailed:
        return {}
    ids = ((r or {}).get("esearchresult") or {}).get("idlist") or []
    if len(ids) < 5:
        return {}
    xml = get_text(http, "https://eutils.ncbi.nlm.nih.gov/entrez/eutils/efetch.fcgi?db=pubmed&retmode=xml&id=" + ",".join(ids),
                   ua=mr_search.UA)
    if not xml:
        return {}
    pairs = []
    for art in _PM_ART.findall(xml):
        hist = {k: _pm_date(v) for k, v in _PM_HIST.findall(art)}
        e = _PM_EDATE.search(art)
        onl = _pm_date(e.group(1)) if e else None
        if hist.get("received") and hist.get("accepted"):
            pairs.append((hist["received"], hist["accepted"], onl))
    return _summary(pairs, "PubMed")


# ---------- Aims & Scope ----------

_SCOPE_HEAD = re.compile(r"aims?\s*(?:and|&|&amp;)\s*scope|scope of the journal|journal scope|about (?:the|this) journal"
                         r"|期刊简介|办刊宗旨|征稿范围", re.I)
_BOILER = re.compile(r"browser version|compatibility mode|without styles|\bcookies?\b|javascript|sign up for|newsletter|"
                     r"privacy policy", re.I)
_LINK = re.compile(r"<a\b[^>]*href=[\"']([^\"'#]+)[\"'][^>]*>(.*?)</a>", re.I | re.S)


def html_text(page: str) -> str:
    page = re.sub(r"(?is)<(script|style|noscript|svg|nav|footer|header)\b.*?</\1>", " ", page)
    page = re.sub(r"(?i)<br\s*/?>|</(p|div|li|h[1-6]|section|tr)>", "\n", page)
    text = html.unescape(re.sub(r"<[^>]+>", " ", page))
    lines = [re.sub(r"[ \t\r\f\v]+", " ", ln).strip() for ln in text.split("\n")]
    return "\n".join(ln for ln in lines if ln)


def _scope_part(text: str) -> str:
    m = _SCOPE_HEAD.search(text)
    if not m:
        return ""
    part = text[m.start():m.start() + 6000]
    paras = [p for p in part.split("\n") if len(p) >= 40 and not _BOILER.search(p)]
    return "\n".join(paras) if sum(len(p) for p in paras) >= 300 else ""


def fetch_scope(http: Http, homepage: str) -> tuple[str, str, str]:
    """返回 (范围原文, 网址, 说明)。拿不到时原文为空，说明里写原因。"""
    if not homepage:
        return "", "", "OpenAlex 里没有期刊主页"
    page = get_text(http, homepage, tries=1, timeout=15)
    if not page:
        return "", homepage, "期刊主页打不开（多半是出版社网站拦截了程序访问）"
    seen, tries = {homepage}, [homepage]
    for href, label in _LINK.findall(page):
        lab = html_text(label).lower()
        if re.search(r"aims|scope|about the journal|journal information|期刊简介|办刊宗旨", lab + " " + href.lower()):
            u = urllib.parse.urljoin(homepage, html.unescape(href))
            if u.startswith("http") and u not in seen:
                seen.add(u)
                tries.append(u)
    for u in tries[:5]:
        pg = page if u == homepage else get_text(http, u, tries=1, timeout=15)
        if not pg:
            continue
        part = _scope_part(html_text(pg))
        if part:
            return part, u, ""
    return "", homepage, "主页上没找到 Aims & Scope 段落"


# ---------- 期刊画像 ----------

def fees(s: dict) -> str:
    apc = s.get("apc_usd")
    if s.get("is_oa"):
        return f"全 OA，录用后付 APC 约 ${apc:,}" if apc else "全 OA，APC 金额 OpenAlex 里没有，请查官网"
    return ("订阅 / 混合：走订阅模式一般不收版面费" + (f"；选 OA 约 ${apc:,}" if apc else "；OA 费用请查官网"))


def basic(s: dict) -> dict:
    by_year = {c["year"]: c["works_count"] for c in s.get("counts_by_year") or []}
    st = s.get("summary_stats") or {}
    return {"期刊": s.get("display_name") or "", "ISSN": s.get("issn") or [], "ISSN-L": s.get("issn_l") or "",
            "出版社": s.get("host_organization_name") or "", "类型": s.get("type") or "",
            "主页": s.get("homepage_url") or "", "全OA": bool(s.get("is_oa")), "DOAJ": bool(s.get("is_in_doaj")),
            "APC美元": s.get("apc_usd"), "费用": fees(s),
            "近两年篇均被引": round(st["2yr_mean_citedness"], 2) if st.get("2yr_mean_citedness") is not None else None,
            "h指数": st.get("h_index"), "年发文": {str(y): by_year[y] for y in sorted(by_year)[-6:]}}


def profile(http: Http, sid: str, meta: dict, queries: list[str], sim_since: int, store: dict) -> dict:
    p = basic(meta)
    y0 = THIS_YEAR - 2
    flt = f"primary_location.source.id:{sid},from_publication_date:{y0}-01-01"
    types = _group_types(http, flt)
    research = types.get("article", 0)
    reviews = types.get("review", 0)
    p["近三年研究论文"] = research
    p["近三年综述"] = reviews
    cn = _count(http, flt + ",type:article|review,authorships.institutions.country_code:CN")
    if cn is not None and research + reviews:
        p["中国机构作者占比"] = round(cn / (research + reviews), 3)
        p["近三年含中国机构作者的论文"] = cn
    p["近五年撤稿"] = _count(http, f"primary_location.source.id:{sid},from_publication_date:{THIS_YEAR - 5}-01-01,is_retracted:true")
    keys = []
    for q in queries:
        try:
            recs = search_in_journal(http, sid, q, sim_since)
        except FetchFailed:
            continue
        for r in recs:
            mr_search.merge(store, r, q)
            k = r["DOI"] or "t:" + mr_search.title_key(r["题目"])
            hit = store.get(k) or next((v for v in store.values() if mr_search.title_key(v["题目"]) == mr_search.title_key(r["题目"])), None)
            if hit is not None:
                hit.setdefault("期刊ID", sid)
                kk = hit["DOI"] or "t:" + mr_search.title_key(hit["题目"])
                if kk not in keys:
                    keys.append(kk)
    p["相近论文键"] = keys
    issns = [p["ISSN-L"]] + [i for i in p["ISSN"] if i != p["ISSN-L"]] if p["ISSN-L"] else p["ISSN"]
    since = THIS_YEAR - 2
    t = crossref_times(http, issns, since) or pubmed_times(http, issns, since)
    p["审稿周期"] = t
    return p


def flags(p: dict, settings: dict) -> list[str]:
    out = []
    last = str(THIS_YEAR - 1)
    yrs = p.get("年发文") or {}
    n_last, n_prev = yrs.get(last, 0), yrs.get(str(THIS_YEAR - 3), 0)
    if p.get("类型") == "conference":
        out.append("这是会议，不是期刊")
    elif p.get("类型") not in ("journal", ""):
        out.append(f"OpenAlex 里的类型是 {p.get('类型')}，不是期刊")
    if not n_last:
        out.append(f"{last} 年没有发文记录，可能已停刊、改名，或 OpenAlex 收录不全")
    elif n_prev and n_last >= 300 and n_last / n_prev >= 1.8:
        out.append(f"OpenAlex 记录的发文量增长很快：{THIS_YEAR - 3} 年 {n_prev} 篇，{last} 年 {n_last} 篇，请核实是否扩刊过快")
    total5 = sum(v for k, v in yrs.items() if int(k) >= THIS_YEAR - 5)
    rt = p.get("近五年撤稿") or 0
    if rt >= 10 and total5 and rt / total5 >= 0.003:
        out.append(f"近五年撤稿 {rt} 篇")
    if not p.get("出版社"):
        out.append("OpenAlex 里没有出版社信息，请核实是不是正规期刊（查 SCI / EI 收录和预警名单）")
    if p.get("全OA") and not p.get("DOAJ"):
        out.append("全 OA 期刊，OpenAlex 记录里不在 DOAJ 名录（记录可能滞后），请到 doaj.org 核实")
    r, a = p.get("近三年综述", 0), p.get("近三年研究论文", 0)
    if r + a >= 20 and r >= a:
        out.append(f"近三年以综述为主（综述 {r} 篇，研究论文 {a} 篇），研究论文可能不是主要收稿方向")
    c = settings.get("约束") or {}
    pub = (p.get("出版社") or "").lower()
    for ex in c.get("排除出版社") or []:
        if ex.strip() and ex.strip().lower() in pub:
            out.append(f"出版社 {p.get('出版社')} 在你要排除的名单里")
    if p.get("全OA"):
        if c.get("OA") == "不接受":
            out.append("全 OA 期刊（录用后要付 APC），和「不接受 OA」的要求不符")
        bud = c.get("APC预算美元")
        if bud is not None and p.get("APC美元") and p["APC美元"] > bud:
            out.append(f"APC ${p['APC美元']:,} 超过预算 ${bud:,}")
    elif c.get("OA") == "只要OA":
        out.append("不是全 OA 期刊；要 OA 只能付费选 OA")
    return out
