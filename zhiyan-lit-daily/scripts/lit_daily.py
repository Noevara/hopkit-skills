#!/usr/bin/env python3
"""zhiyan-lit-daily：每日文献追踪。

子命令：
  doctor                          检查环境、密钥、余额、设置和定时任务（不扣费）
  init --kw 中文关键词 --terms "english phrase; ..."   建「文献追踪/设置.json」
  set [--terms ...] [--max 20] [--cap 3] ...          改设置（只改给了的项）
  preview [--days N]              只查新文献、按关键词打分列出来，不调用模型、不花钱
  run [--days N]                  查新文献，模型写中文摘要卡片，写今日进展、当天文件夹、素材库
  week [--date 日期]              汇总最近 7 天推送过的（不调用模型）
  schedule [--at 08:00 | --off]   每天定时跑：装上、改时间、关掉；不带参数看状态
  daily                           定时任务跑的：今天没跑成功过才跑，错过了开机后补跑，一天最多一次
"""
from __future__ import annotations

import argparse
import datetime as dt
import gzip
import html
import json
import os
import random
import re
import shlex
import shutil
import subprocess
import sys
import time
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path
from xml.etree import ElementTree as ET

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import zhiyan_cost  # noqa: E402
import zy_spend  # noqa: E402

UA = "zhiyan-lit-daily/1.0"
CODEX_HOME = Path(os.environ.get("CODEX_HOME") or Path.home() / ".codex")
ENV_HOME = Path(os.environ.get("ZHIYAN_ENV_HOME") or CODEX_HOME / "zhiyan-env")
# 放在文献文件夹外面：文件夹可能在 macOS 受保护的「文稿」「桌面」里，日志打不开时定时任务根本起不来
STATE = ENV_HOME / "lit_daily.json"
LOG = ENV_HOME / "lit_daily.log"
DEFAULT_DIR = Path.home() / "文献追踪"
SETTINGS = "设置.json"
RECORDS = "记录.json"
DIGEST = "今日进展.md"
LIBRARY = "素材库.xlsx"

DEFAULT_MODEL = "deepseek-v4-flash"
DEFAULT_DEEP_MODEL = "deepseek-v4-pro"     # 精读要看全文，用强一点的；单篇约 ¥0.1～0.2
PRICES = {"deepseek-v4-flash": (1.8, 7.2), "deepseek-v4-pro": (8.1, 24.3), "qwen3.8-flash": (0.72, 2.43),
          "glm-5.3-flash": (0.544, 1.9)}
DEEP_DIR = "精读"                          # 精读卡存哪
DEEP_LIB = "精读库.xlsx"
FULLTEXT = "全文"                          # 从开放获取地址下回来的 PDF 放这
DEEP_MAX_CHARS = 60000                     # 全文最多发多少字符，超了掐掉中间
DEEP_MIN_CHARS = 1500                      # 抽出来的字太少，多半是扫描件
DEEP_OUT_TOKENS = 1200
DEEP_SYS_TOKENS = 900
DEEP_PICKS = 3                             # 每天挑几篇「最值得精读」
DEFAULT_MAX = 20
DEFAULT_CAP = 3.0
MAX_LIMIT = 50
CAP_LIMIT = 10.0
FIRST_DAYS = 7          # 第一次跑看最近几天
CATCHUP_MAX = 30        # 关机很久后补跑，最多往回看 30 天
OPENALEX_OVERLAP = 5    # OpenAlex 收录比发表晚几天：每次多往回看几天，靠「推过的不再推」去重
BATCH = 5               # 一次请求写几篇
ABS_MAX = 2500          # 摘要最多发多少字符
NO_ABS_LIST = 10        # 没有摘要的最多列几篇
OTHERS_LIST = 10        # 排在名额外的最多列几篇
SEEN_DAYS = 400
QUEUE_DAYS = 7
SYS_TOKENS = 700
OUT_PER_PAPER = 450
FORMAT_TRIES = 3
TIMEOUT = 180
MAX_BYTES = 8_000_000
OPENALEX = "https://api.openalex.org/works"
ARXIV = "https://export.arxiv.org/api/query"
ARXIV_PAGES = 3        # 补跑很多天时最多翻 3 页（300 篇）
CST = dt.timezone(dt.timedelta(hours=8))

NO_NET_MSG = ("现在在 Codex 沙箱里，不能联网。请马上对同一条命令申请在沙箱外运行（提权），"
              "理由写「要联网查新论文（把检索词发给 OpenAlex 和 arXiv）、调用模型服务写中文摘要」："
              "Codex 会弹出确认，本人点同意就行，不用先停下来用文字问。")


class UserError(Exception):
    pass


class FetchError(Exception):
    retry_after: int | None = None
    body = ""
    headers: dict = {}


class NoNetwork(Exception):
    pass


class Stop(Exception):
    """密钥、余额问题：后面的批次不用再试了。"""


def setup_stdout() -> None:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8", line_buffering=True)
        except (AttributeError, ValueError):
            pass


def today() -> dt.date:
    return dt.date.today()


def stamp_now() -> str:
    return dt.datetime.now().strftime("%Y-%m-%d %H:%M")


def sandbox_no_net() -> bool:
    return bool(os.environ.get("CODEX_SANDBOX") and os.environ.get("CODEX_SANDBOX_NETWORK_DISABLED"))


def write_atomic(p: Path, text: str) -> None:
    """定时任务可能正好在本人读文件的时候写：先写临时文件再换，不留下半个文件。"""
    tmp = p.with_name(p.name + ".tmp")
    tmp.write_text(text, encoding="utf-8")
    os.replace(tmp, p)


def clean(s: str | None, limit: int = 0) -> str:
    if not s:
        return ""
    s = html.unescape(re.sub(r"<[^>]+>", " ", s)).replace("\xa0", " ")
    s = re.sub(r"\s+", " ", s).strip()
    if limit and len(s) > limit:
        s = s[:limit].rstrip() + "…"
    return s


def canon(s: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFKC", s or "").lower() if c.isalnum() and c != "_")


def money(x: float) -> str:
    return f"¥{x:.2f}" if x >= 0.01 or x == 0 else f"¥{x:.3f}"


# ---------------------------------------------------------------- 联网

def _why(e: BaseException | None) -> str:
    s = str(getattr(e, "reason", e))
    if isinstance(e, TimeoutError) or "timed out" in s:
        return "超时"
    if "CERTIFICATE" in s.upper():
        return "证书校验失败（多半是网络不稳或代理、杀毒软件拦了加密连接）"
    if "nodename" in s or "getaddrinfo" in s or "Name or service" in s:
        return "连不上（域名解析失败，网络可能还没好）"
    if "refused" in s.lower():
        return "连不上（被拒绝）"
    return f"连不上（{s[:60]}）"


def http_get(url: str, timeout: int = 40) -> bytes:
    """系统代理不通时再试一次直连。"""
    if sandbox_no_net():
        raise NoNetwork(NO_NET_MSG)
    req = urllib.request.Request(url, headers={"User-Agent": UA, "Accept-Encoding": "gzip", "Accept": "*/*"})
    last: BaseException | None = None
    has_proxy = bool(urllib.request.getproxies())
    for direct in (False, True) if has_proxy else (False,):
        opener = urllib.request.build_opener(urllib.request.ProxyHandler({})) if direct else urllib.request.build_opener()
        try:
            with opener.open(req, timeout=timeout) as r:
                data = r.read(MAX_BYTES + 1)
                if len(data) > MAX_BYTES:
                    raise FetchError("返回的内容太大")
                if (r.headers.get("Content-Encoding") or "").lower() == "gzip":
                    data = gzip.decompress(data)
                return data
        except urllib.error.HTTPError as e:
            err = FetchError(f"HTTP {e.code}")
            ra = (e.headers.get("Retry-After") or "").strip()
            err.retry_after = int(ra) if ra.isdigit() else None
            err.headers = {k.lower(): v for k, v in e.headers.items()}
            try:
                err.body = e.read(4096).decode("utf-8", "replace")
            except Exception:
                err.body = ""
            raise err from None
        except (urllib.error.URLError, TimeoutError, OSError) as e:
            last = e
    raise FetchError(_why(last)) from None


# ---------------------------------------------------------------- 文献来源

def norm_doi(s: str | None) -> str:
    s = (s or "").strip().lower()
    s = re.sub(r"^(https?://(dx\.)?doi\.org/|doi:\s*)", "", s)
    return s if s.startswith("10.") else ""


def arxiv_id(s: str | None) -> str:
    s = (s or "").strip()
    m = re.search(r"10\.48550/arxiv\.(.+)$", s, re.I) or re.search(r"arxiv\.org/(?:abs|pdf)/([^\s?#]+?)(?:v\d+)?(?:\.pdf)?$", s)
    return re.sub(r"v\d+$", "", m.group(1)).lower() if m else ""


def paper_keys(it: dict) -> list[str]:
    keys = []
    if it.get("doi"):
        keys.append("doi:" + it["doi"])
    if it.get("arxiv"):
        keys.append("arxiv:" + it["arxiv"])
    t = canon(it.get("title"))
    if len(t) >= 12:
        keys.append("t:" + t[:160])
    return keys


def _grams(title: str) -> set[str]:
    s = canon(title)
    return {s[i:i + 2] for i in range(len(s) - 1)} if len(s) > 1 else {s}


def _similar(a: set[str], b: set[str]) -> bool:
    return bool(a and b) and len(a & b) / len(a | b) >= 0.7


def query_terms(cfg: dict) -> list[str]:
    # 逗号、竖线、引号是 OpenAlex 过滤语法里的符号，留着查询会坏
    terms = [re.sub(r'[,|"()]', " ", t) for t in cfg.get("检索词") or []]
    return list(dict.fromkeys(re.sub(r"\s+", " ", t).strip() for t in terms if t.strip()))[:20]


def openalex_abstract(inv: dict | None) -> str:
    pos = {i: w for w, idx in (inv or {}).items() for i in idx}
    return " ".join(pos[i] for i in sorted(pos))


def authors_of(names: list[str]) -> str:
    names = [n for n in names if n]
    return "、".join(names[:3]) + (" 等" if len(names) > 3 else "")


OPENALEX_BUSY_TRIES = 5
OPENALEX_BUSY_MAX_WAIT = 60


def openalex_quota_gone(e: FetchError) -> bool:
    """429 有两种：搜索集群忙（说明里写 temporarily，让等几十秒）；同一网络当天的免费额度用完（剩余额度为 0，要等重置）。"""
    body = (e.body or "").lower()
    if "temporarily" in body or "elevated load" in body:
        return False
    h = e.headers or {}
    for k in ("x-ratelimit-remaining", "x-ratelimit-remaining-usd"):
        try:
            if float(h[k]) <= 0:
                return True
        except (KeyError, ValueError):
            pass
    return e.retry_after is None or e.retry_after > 600


def openalex_quota_msg(e: FetchError) -> str:
    try:
        hours = max(1, round(int((e.headers or {})["x-ratelimit-reset"]) / 3600))
        when = f"约 {hours} 小时后恢复"
    except (KeyError, ValueError):
        when = "明天恢复"
    return f"OpenAlex 今天的免费额度用完了（同一个网络的人共用，{when}）"


def openalex_get(url: str) -> bytes:
    """集群忙就按它说的时间等一等再查（每次最多等 1 分钟），额度用完直接报。"""
    for attempt in range(OPENALEX_BUSY_TRIES):
        try:
            return http_get(url)
        except FetchError as e:
            if "429" not in str(e):
                raise
            if openalex_quota_gone(e):
                raise FetchError(openalex_quota_msg(e)) from None
            wait = e.retry_after or 20
            if wait > OPENALEX_BUSY_MAX_WAIT or attempt == OPENALEX_BUSY_TRIES - 1:
                raise FetchError("OpenAlex 现在太忙（临时限流，不是额度用完），过几分钟再试") from None
            print(f"OpenAlex 现在忙，等 {wait} 秒再查（第 {attempt + 1} 次）……", file=sys.stderr, flush=True)
            time.sleep(wait + random.uniform(0, 3))
    raise AssertionError


def fetch_openalex(terms: list[str], since: dt.date, until: dt.date) -> list[dict]:
    """标题和摘要里有检索词的期刊论文、综述、预印本；不要撤稿，不要未来日期。按相关度取前 100 篇。"""
    query = "|".join(f'"{t}"' for t in terms)
    flt = (f"title_and_abstract.search:{query},from_publication_date:{since},to_publication_date:{until},"
           "type:article|review|preprint,is_retracted:false")
    url = OPENALEX + "?" + urllib.parse.urlencode({
        "filter": flt, "sort": "relevance_score:desc", "per-page": 100,
        "select": "id,doi,title,publication_date,primary_location,abstract_inverted_index,authorships,type,best_oa_location"})
    try:
        rows = json.loads(openalex_get(url)).get("results") or []
    except ValueError:
        raise FetchError("OpenAlex 返回的内容读不了") from None
    out = []
    for w in rows:
        title = clean(w.get("title"))
        if not title:
            continue
        loc = w.get("primary_location") or {}
        src = loc.get("source") or {}
        doi = norm_doi(w.get("doi"))
        ax = arxiv_id(doi) or arxiv_id(loc.get("landing_page_url"))
        names = [((a.get("author") or {}).get("display_name") or "") for a in w.get("authorships") or []]
        oa = w.get("best_oa_location") or {}
        out.append({"title": title, "abstract": clean(openalex_abstract(w.get("abstract_inverted_index"))),
                    "pdf": ax and f"https://arxiv.org/pdf/{ax}" or (oa.get("pdf_url") or ""),
                    "date": (w.get("publication_date") or "")[:10], "venue": src.get("display_name") or ("arXiv" if ax else ""),
                    "authors": authors_of(names), "au": [n for n in names if n][:30], "doi": "" if ax else doi, "arxiv": ax,
                    "url": (f"https://doi.org/{doi}" if doi and not ax else f"https://arxiv.org/abs/{ax}" if ax
                            else loc.get("landing_page_url") or w.get("id") or ""),
                    "type": {"review": "综述", "preprint": "预印本"}.get(w.get("type"), "论文"), "source": "OpenAlex"})
    return out


ATOM = "{http://www.w3.org/2005/Atom}"
ARXIV_NS = "{http://arxiv.org/schemas/atom}"


def fetch_arxiv(terms: list[str], since: dt.date, cats: list[str]) -> list[dict]:
    """按提交时间倒序一页 100 篇往回翻，日期在本机过滤（arXiv 的短语查询和日期范围合在一起会查不到）。"""
    q = " OR ".join(f'all:"{t}"' if " " in t else f"all:{t}" for t in terms)
    out: list[dict] = []
    for page in range(ARXIV_PAGES):
        if page:
            time.sleep(3)  # arXiv 要求两次请求间隔 3 秒
        items, oldest = _arxiv_page(q, page * 100, since, cats)
        out += items
        if not oldest or oldest < since.isoformat():
            break
    return out


def _arxiv_page(q: str, start: int, since: dt.date, cats: list[str]) -> tuple[list[dict], str]:
    url = ARXIV + "?" + urllib.parse.urlencode({"search_query": q, "sortBy": "submittedDate", "sortOrder": "descending",
                                               "start": start, "max_results": 100})
    data = None
    for attempt in range(3):
        try:
            data = http_get(url, timeout=60)
            break
        except FetchError as e:
            if not re.search(r"429|503", str(e)) or attempt == 2:
                raise
            time.sleep(5 * (attempt + 1))
    try:
        root = ET.fromstring(data)
    except ET.ParseError:
        raise FetchError("arXiv 返回的内容读不了") from None
    want = {c.strip().lower() for c in cats if c.strip()}
    out = []
    oldest = ""
    for e in root.iter(ATOM + "entry"):
        title = clean(e.findtext(ATOM + "title"))
        ax = arxiv_id(e.findtext(ATOM + "id"))
        date = (e.findtext(ATOM + "published") or "")[:10]
        if date:
            oldest = date if not oldest else min(oldest, date)
        if not title or not ax or not date or date < since.isoformat():
            continue
        mycats = {(c.get("term") or "").lower() for c in e.findall(ATOM + "category")}
        if want and not any(c == w or c.startswith(w + ".") for c in mycats for w in want):
            continue
        names = [clean(a.findtext(ATOM + "name")) for a in e.findall(ATOM + "author")]
        jref = clean(e.findtext(ARXIV_NS + "journal_ref"))
        out.append({"title": title, "abstract": clean(e.findtext(ATOM + "summary")), "date": date,
                    "venue": "arXiv" + (f"（已发表：{jref}）" if jref else ""), "authors": authors_of(names),
                    "au": [n for n in names if n][:30],
                    "doi": norm_doi(e.findtext(ARXIV_NS + "doi")), "arxiv": ax, "url": f"https://arxiv.org/abs/{ax}",
                    "pdf": f"https://arxiv.org/pdf/{ax}",
                    "type": "预印本", "source": "arXiv"})
    return out, oldest


def merge(items: list[dict]) -> list[dict]:
    """同一篇（DOI、arXiv 编号相同，或标题几乎一样）合成一条：摘要取长的，期刊版优先。"""
    out: list[dict] = []
    index: dict[str, dict] = {}
    for it in items:
        it["grams"] = _grams(it["title"])
        it["nums"] = re.findall(r"\d+|\b[IVX]+\b", it["title"])  # Part I / Part II、v2 / v3 不是同一篇
        hit = next((index[k] for k in paper_keys(it) if k in index), None)
        if hit is None:
            hit = next((o for o in out if o["nums"] == it["nums"] and _similar(o["grams"], it["grams"])), None)
        if hit is None:
            out.append(it)
            hit = it
        else:
            if len(it["abstract"]) > len(hit["abstract"]):
                hit["abstract"] = it["abstract"]
            for k in ("doi", "arxiv", "authors", "au"):
                hit[k] = hit.get(k) or it.get(k)
            if hit["type"] == "预印本" and it["type"] != "预印本":
                hit.update(venue=it["venue"], type=it["type"], url=it["url"], date=it["date"])
        for k in paper_keys(hit):
            index[k] = hit
    for it in out:
        it.pop("grams", None)
        it.pop("nums", None)
    return out


def kw_pattern(k: str) -> re.Pattern:
    if re.fullmatch(r"[\x00-\x7f]+", k):
        # 按词匹配，复数也算：solar cell 能命中 solar cells
        # 空格和连字符互通：retrieval augmented generation 能命中 Retrieval-Augmented Generation
        body = r"[\s\-\u2010-\u2013]+".join(re.escape(w) for w in re.split(r"[\s\-]+", k.strip()))
        return re.compile(r"(?<![A-Za-z0-9])" + body + r"(?:s|es)?(?![A-Za-z0-9])", re.I)
    return re.compile(re.escape(unicodedata.normalize("NFKC", k)), re.I)


def score(it: dict, cfg: dict) -> None:
    t = unicodedata.normalize("NFKC", it["title"])
    s = unicodedata.normalize("NFKC", it["abstract"])
    pats = [(k, kw_pattern(k)) for k in query_terms(cfg)]
    in_t = [k for k, p in pats if p.search(t)]
    in_s = [k for k, p in pats if k not in in_t and p.search(s)]
    pts = 3 * len(in_t) + len(in_s)
    venue = it.get("venue", "").lower()
    if any(j.strip() and j.strip().lower() in venue for j in cfg.get("期刊") or []):
        pts += 3
        it["fav"] = True
    if it["type"] == "综述":
        pts += 1
    it["score"], it["hits"] = pts, in_t + in_s


def excluded(it: dict, cfg: dict) -> bool:
    text = unicodedata.normalize("NFKC", it["title"] + " " + it["abstract"])
    return any(kw_pattern(w).search(text) for w in cfg.get("排除词") or [] if w.strip())


# ---------------------------------------------------------------- 文件夹、设置、记录

def load_state() -> dict:
    try:
        d = json.loads(STATE.read_text(encoding="utf-8"))
        return d if isinstance(d, dict) else {}
    except (OSError, ValueError):
        return {}


def save_state(**kw) -> None:
    d = {**load_state(), **kw}
    STATE.parent.mkdir(parents=True, exist_ok=True)
    write_atomic(STATE, json.dumps(d, ensure_ascii=False, indent=1))


def find_dir(a, create: bool = False) -> Path:
    d = Path(a.dir).expanduser() if getattr(a, "dir", None) else Path(load_state().get("dir") or DEFAULT_DIR)
    d = d.resolve()
    if create:
        d.mkdir(parents=True, exist_ok=True)
    elif not (d / SETTINGS).exists():
        raise UserError(f"{d} 里还没有 {SETTINGS}：先用 init 建（要给关键词和英文检索词）")
    try:
        os.listdir(d)
    except PermissionError:
        raise UserError(f"系统不让读 {d}。macOS：系统设置 → 隐私与安全性 → 文件和文件夹（或完全磁盘访问权限），"
                        "允许 node 和 python；或者 init --dir 换一个不在「文稿」「桌面」里的文件夹") from None
    return d


def split_list(s: str | list | None) -> list[str]:
    if isinstance(s, list):
        raw = s
    else:
        raw = re.split(r"[;；\n]|(?<![\w.])[,，、](?![\w.])|[，、]", s or "")
    return list(dict.fromkeys(x.strip() for x in raw if isinstance(x, str) and x.strip()))


def load_settings(d: Path) -> dict:
    try:
        cfg = json.loads((d / SETTINGS).read_text(encoding="utf-8"))
    except ValueError as e:
        raise UserError(f"{d / SETTINGS} 不是合法的 JSON（{e}），改好或用 init --force 重建") from None
    if not isinstance(cfg, dict):
        raise UserError(f"{d / SETTINGS} 格式不对，用 init --force 重建")
    for k in ("检索词", "排除词", "期刊", "arXiv分类"):
        cfg[k] = split_list(cfg.get(k))
    cfg["每天最多"] = max(1, min(int(cfg.get("每天最多") or DEFAULT_MAX), MAX_LIMIT))
    cfg["每天花费上限"] = max(0.1, min(float(cfg.get("每天花费上限") or DEFAULT_CAP), CAP_LIMIT))
    cfg["模型"] = cfg.get("模型") or DEFAULT_MODEL
    cfg["精读模型"] = cfg.get("精读模型") or DEFAULT_DEEP_MODEL
    cfg["自动精读"] = "开" if str(cfg.get("自动精读") or "").strip() in ("开", "on", "auto", "是", "1", "true") else "关"
    src = [s for s in cfg.get("来源") or ["OpenAlex", "arXiv"] if s in ("OpenAlex", "arXiv")]
    cfg["来源"] = src or ["OpenAlex", "arXiv"]
    if not query_terms(cfg):
        raise UserError(f"{d / SETTINGS} 里没有「检索词」：用 set --terms 填英文检索词")
    return cfg


def save_settings(d: Path, cfg: dict) -> None:
    write_atomic(d / SETTINGS, json.dumps(cfg, ensure_ascii=False, indent=1) + "\n")


def load_records(d: Path) -> dict:
    try:
        r = json.loads((d / RECORDS).read_text(encoding="utf-8"))
        if not isinstance(r, dict):
            r = {}
    except (OSError, ValueError):
        r = {}
    for k, v in (("seen", {}), ("spent", {}), ("pushed", []), ("pending_rows", []), ("runs", []),
                 ("deep", []), ("picks", [])):
        r.setdefault(k, v)
    return r


def save_records(d: Path, r: dict) -> None:
    t = today()
    cut = (t - dt.timedelta(days=SEEN_DAYS)).isoformat()
    r["seen"] = {k: v for k, v in r["seen"].items() if v >= cut}
    r["spent"] = {k: v for k, v in r["spent"].items() if k >= (t - dt.timedelta(days=60)).isoformat()}
    r["pushed"] = [p for p in r["pushed"] if p.get("push", "") >= (t - dt.timedelta(days=60)).isoformat()]
    r["runs"] = r["runs"][-100:]
    write_atomic(d / RECORDS, json.dumps(r, ensure_ascii=False, indent=0))


def seen_before(it: dict, rec: dict) -> bool:
    return any(k in rec["seen"] for k in paper_keys(it))


def mark_seen(it: dict, rec: dict, day: str) -> None:
    for k in paper_keys(it):
        rec["seen"][k] = day


def window(rec: dict, days: int | None) -> tuple[dt.date, str]:
    """从上次成功跑的那天开始查（错过几天就补几天，最多 30 天）。"""
    t = today()
    if days:
        return t - dt.timedelta(days=max(1, min(days, CATCHUP_MAX))), f"最近 {days} 天（手动指定）"
    last = rec.get("last_run")
    if not last:
        return t - dt.timedelta(days=FIRST_DAYS), f"第一次，看最近 {FIRST_DAYS} 天"
    since = max(dt.date.fromisoformat(last) - dt.timedelta(days=1), t - dt.timedelta(days=CATCHUP_MAX))
    gap = (t - dt.date.fromisoformat(last)).days
    return since, ("上次之后的新文献" if gap <= 1 else f"上次跑是 {last}，补上中间 {gap} 天的")


def gather(cfg: dict, rec: dict, days: int | None) -> dict:
    """查各来源、合并、去掉推过的和排除词命中的，按分数排好。"""
    since, why = window(rec, days)
    t = today()
    terms = query_terms(cfg)
    items, errors = [], []
    if "OpenAlex" in cfg["来源"]:
        try:
            items += fetch_openalex(terms, since - dt.timedelta(days=OPENALEX_OVERLAP), t)
        except FetchError as e:
            errors.append(f"OpenAlex：{e}")
    if "arXiv" in cfg["来源"]:
        try:
            items += fetch_arxiv(terms, since, cfg["arXiv分类"])
        except FetchError as e:
            errors.append(f"arXiv：{e}")
    if errors and len(errors) == len(cfg["来源"]):
        raise FetchError("；".join(errors))
    found = merge(items)
    fresh = [it for it in found if not seen_before(it, rec) and not excluded(it, cfg)]
    for it in fresh:
        score(it, cfg)
    fresh = [it for it in fresh if it["hits"] or it.get("fav")]
    fresh.sort(key=lambda it: it["date"] or "", reverse=True)
    fresh.sort(key=lambda it: it["score"], reverse=True)
    return {"since": since, "why": why, "found": len(found), "fresh": fresh, "errors": errors}


def split_pick(fresh: list[dict], cfg: dict) -> tuple[list[dict], list[dict], list[dict]]:
    """(要写摘要的, 没有摘要只列标题的, 排在名额外的)。"""
    with_abs = [it for it in fresh if len(it["abstract"]) >= 200]
    no_abs = [it for it in fresh if len(it["abstract"]) < 200]
    n = cfg["每天最多"]
    return with_abs[:n], no_abs[:NO_ABS_LIST], with_abs[n:]


# ---------------------------------------------------------------- 模型写卡片

SYSTEM = """You help a Chinese researcher keep up with new papers in their field. For each paper you get its title, venue and abstract.
Write a short card in Simplified Chinese, based ONLY on the abstract given. Never add facts, numbers, datasets or conclusions that are not in the abstract.
If the abstract does not say something (for example the data or sample), write "摘要未说明". Keep technical terms, gene / material / model names and abbreviations in their original form.

The researcher's field: {field}
Their search keywords: {terms}

Reply with exactly one JSON object and nothing else:
{{"papers": [{{"id": "P1",
  "title_zh": "中文标题（意译，简洁）",
  "question": "研究了什么问题（1 句）",
  "method": "用了什么方法（1 句）",
  "data": "数据、样本或实验对象（1 句；没说就写 摘要未说明）",
  "finding": "主要结论（1–2 句，保留摘要里的关键数字）",
  "relevance": "高 | 中 | 低（和上面的研究方向有多相关）",
  "why": "为什么这样判断（1 句）",
  "use": "对这位研究者可能的用处：可以引用的地方、可以借鉴的方法或数据，或者为什么可以先不看（1 句）",
  "quote": "从摘要里原样抄一句最能代表结论的英文句子，一个字都不要改"}}]}}
One entry per paper, same ids, same order. Each Chinese field at most 80 characters."""

FORMAT_AGAIN = ("\n\nIMPORTANT: your previous reply could not be parsed. Reply with exactly one JSON object in the format above "
                "and nothing else: no explanation, no markdown fence, no text before or after it.")
FIELDS = ("title_zh", "question", "method", "data", "finding", "relevance", "why", "use", "quote")

FAKE = None  # 测试用：函数 (payload: dict, system: str) -> dict | str，替代真实调用


def load_fake() -> None:
    global FAKE
    p = os.environ.get("ZHIYAN_LITDAILY_FAKE")
    if not p:
        return
    import importlib.util
    spec = importlib.util.spec_from_file_location("ld_fake", p)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    FAKE = mod.respond


def prices(model: str) -> tuple[float, float, str]:
    """(输入, 输出) ¥/百万 tokens 和来源。"""
    if FAKE is None:
        try:
            req = urllib.request.Request(zy_spend.origin() + "/api/pricing", headers={"User-Agent": UA, "Accept": "application/json"})
            with urllib.request.urlopen(req, timeout=10) as r:
                d = json.loads(r.read().decode("utf-8"))
            g = float((d.get("group_ratio") or {}).get("default", 1))
            for m in d.get("data") or []:
                if m.get("model_name") == model:
                    mm = re.search(r"p\s*\*\s*([\d.]+)\s*\+\s*c\s*\*\s*([\d.]+)", m.get("billing_expr") or "")
                    if mm:
                        return float(mm[1]) * g, float(mm[2]) * g, "平台标价"
        except Exception:  # noqa: BLE001
            pass
    if model in PRICES:
        return (*PRICES[model], "参考价")
    return (*PRICES[DEFAULT_MODEL], f"查不到 {model} 的价格，按 {DEFAULT_MODEL} 估")


def tokens_of(s: str) -> int:
    return max(1, len(s) // 4)


def batch_payload(batch: list[dict]) -> dict:
    return {"papers": [{"id": f"P{i}", "title": it["title"], "venue": it.get("venue") or "", "type": it["type"],
                        "abstract": it["abstract"][:ABS_MAX]} for i, it in enumerate(batch, 1)]}


def batch_tokens(batch: list[dict]) -> tuple[int, int]:
    """(输入, 最多输出) 的估计，偏高一点：上限宁可早停。"""
    tin = SYS_TOKENS + sum(tokens_of(it["title"]) + tokens_of(it["abstract"][:ABS_MAX]) + 30 for it in batch)
    return int(tin * 1.2), OUT_PER_PAPER * len(batch)


def cost_of(tin: int, tout: int, pin: float, pout: float) -> float:
    return tin / 1e6 * pin + tout / 1e6 * pout


def parse_reply(text: str, n: int) -> list[dict]:
    t = re.sub(r"^```(?:json)?\s*|\s*```$", "", (text or "").strip())
    a, b = t.find("{"), t.rfind("}")
    if a < 0 or b < a:
        raise ValueError("没有 JSON")
    d = json.loads(t[a:b + 1])
    rows = d.get("papers")
    if not isinstance(rows, list):
        raise ValueError("缺少 papers")
    by_id = {str(r.get("id")): r for r in rows if isinstance(r, dict)}
    out = []
    for i in range(1, n + 1):
        r = by_id.get(f"P{i}")
        if r is None and len(rows) == n and isinstance(rows[i - 1], dict):
            r = rows[i - 1]
        if r is None:
            raise ValueError(f"少了 P{i}")
        out.append({k: clean(str(r.get(k) or "")) for k in FIELDS})
    return out


def _post_text(model: str, payload: dict, system: str, key: str, max_tokens: int | None = None) -> tuple[str, dict]:
    if FAKE is not None:
        try:
            r = FAKE(payload, system)
        except Exception as e:  # noqa: BLE001  假模型按真实调用的方式报错
            if re.search(r"401|余额|402|403", str(e)):
                raise Stop(str(e)) from None
            raise zy_spend.SpendError(str(e)) from None
        text = r if isinstance(r, str) else json.dumps(r, ensure_ascii=False)
        return text, {"prompt_tokens": tokens_of(system + json.dumps(payload)), "completion_tokens": tokens_of(text)}
    body = {"model": model, "temperature": 0.2,
            "max_tokens": max_tokens or OUT_PER_PAPER * len(payload.get("papers") or []) + 300,
            "response_format": {"type": "json_object"},
            "messages": [{"role": "system", "content": system},
                         {"role": "user", "content": json.dumps(payload, ensure_ascii=False)}]}
    if model.startswith("deepseek"):
        body["thinking"] = {"type": "disabled"}
    elif model.startswith(("claude-", "gpt-")):
        body["reasoning_effort"] = "low"
    r = zy_spend._post("/chat/completions", body, key, TIMEOUT)
    msg = ((r.get("choices") or [{}])[0].get("message") or {})
    text = msg.get("content") or ""
    if isinstance(text, list):
        text = "".join(x.get("text", "") for x in text if isinstance(x, dict))
    return text, r.get("usage") or {}


def call_model(model: str, batch: list[dict], system: str, key: str, used: dict) -> list[dict]:
    """网络出错等一会再试（共 3 次）；回复格式不对马上重试并提醒只回 JSON（共 3 次）。用量累加进 used（失败的也扣了费）。"""
    payload = batch_payload(batch)
    err: Exception | None = None
    bad = 0
    waits = iter((5, 15))
    while True:
        try:
            text, u = _post_text(model, payload, system + (FORMAT_AGAIN if bad else ""), key)
            used["in"] += int(u.get("prompt_tokens") or 0)
            used["out"] += int(u.get("completion_tokens") or 0)
            used["calls"] += 1
            return parse_reply(text, len(batch))
        except zy_spend.SpendError as e:
            err = e
            if re.search(r"401|余额|402|403", str(e)):
                raise Stop(str(e)) from None
            wait = next(waits, None)
            if wait is None or (e.status == zy_spend.TIMEOUT and wait > 5):
                break
            time.sleep(wait)
        except ValueError as e:
            err = ValueError(f"模型回复的格式不对（{e}）")
            bad += 1
            if bad >= FORMAT_TRIES:
                break
    raise RuntimeError(str(err) if err else "调用失败")


NUM = re.compile(r"\d+(?:[.,]\d+)?")
NUM_UNIT = {"万": 1e4, "亿": 1e8, "千": 1e3, "K": 1e3, "M": 1e6, "B": 1e9}
NUM_SCALED = re.compile(r"(\d+(?:[.,]\d+)?)\s*(万|亿|千|[KMB](?![A-Za-z]))?")


def num_tokens(s: str) -> list[tuple[float, str]]:
    """把「4.5M」「450 万」「36 million」里的数字换成同一个量级再比：卡片写 450 万、原文写 4.5M 不算对不上。"""
    out = []
    for m in NUM_SCALED.finditer(s or ""):
        try:
            v = float(m.group(1).replace(",", ""))
        except ValueError:
            continue
        out.append((round(v * NUM_UNIT.get(m.group(2) or "", 1), 6), m.group(0).strip()))
    return out


def odd_numbers(body: str, src: str) -> list[str]:
    """卡片里有、原文里没有的数字（个位数 1～9 不算，常是「三条」「5 年」这类普通说法）。"""
    have = {v for v, _ in num_tokens(src)}
    return [tok for v, tok in dict.fromkeys(num_tokens(body)) if v not in have and not re.fullmatch(r"[1-9]", tok)]


def check_card(card: dict, it: dict) -> list[str]:
    """程序核对：引的原句要在摘要里逐字找到；卡片里的数字要在摘要或标题里出现。"""
    notes = []
    src = canon(it["abstract"] + " " + it["title"])
    q = card.get("quote") or ""
    if q and (len(canon(q)) < 20 or canon(q) not in src):
        card["quote"] = ""
        notes.append("模型引的原句在摘要里找不到，已删掉")
    text = " ".join(card.get(k, "") for k in ("title_zh", "question", "method", "data", "finding"))
    odd = odd_numbers(text, it["abstract"] + " " + it["title"])
    if odd:
        notes.append(f"卡片里的数字 {'、'.join(odd[:4])} 在摘要里没找到，以原文为准")
    if card.get("relevance") not in ("高", "中", "低"):
        card["relevance"] = "中" if "中" in card.get("relevance", "") else ("高" if "高" in card.get("relevance", "") else "低")
    return notes


def write_cards(picked: list[dict], cfg: dict, key: str, spent_before: float) -> dict:
    """分批写卡片。每批开始前按偏高的估计看会不会超过当天上限，会超就停，剩下的只列标题。"""
    model = cfg["模型"]
    pin, pout, price_src = prices(model)
    system = SYSTEM.format(field=cfg.get("方向") or "、".join(cfg.get("关键词") or []) or "（未填）",
                           terms="; ".join(query_terms(cfg)))
    used = {"in": 0, "out": 0, "calls": 0}
    cap = cfg["每天花费上限"]
    done, failed, capped, stop = [], [], [], ""
    batches = [picked[i:i + BATCH] for i in range(0, len(picked), BATCH)]
    for bi, batch in enumerate(batches):
        if stop:
            capped += batch
            continue
        so_far = cost_of(used["in"], used["out"], pin, pout)
        tin, tout = batch_tokens(batch)
        if spent_before + so_far + cost_of(tin, tout, pin, pout) > cap:
            capped += [x for b in batches[bi:] for x in b]
            break
        try:
            cards = call_model(model, batch, system, key, used)
        except Stop as e:
            stop = str(e)
            capped += batch
            continue
        except RuntimeError as e:
            for it in batch:
                it["error"] = str(e)
            failed += batch
            continue
        for it, card in zip(batch, cards):
            it["card"] = card
            it["notes"] = check_card(card, it)
            done.append(it)
    return {"done": done, "failed": failed, "capped": capped, "stop": stop, "used": used, "model": model,
            "cost": cost_of(used["in"], used["out"], pin, pout), "price_src": price_src, "pin": pin, "pout": pout}


# ---------------------------------------------------------------- 全文精读

DEEP_SYSTEM = """You help a Chinese researcher decide whether a paper is worth reading in full. You get the title and the full text of one paper (possibly truncated in the middle).
Write a card in Simplified Chinese based ONLY on the text given. Never invent numbers, datasets, methods or limitations that are not in the text. If the text does not say something, write "全文未说明". Keep technical terms, gene / material / model names and abbreviations as in the original.

The researcher's field: {field}
Their search keywords: {terms}

Reply with exactly one JSON object and nothing else:
{{"title_zh": "中文标题（意译，简洁）",
  "contribution": "核心贡献（1–2 句，这篇到底做了什么新东西）",
  "design": "研究设计和关键方法（2–3 句：做了什么、怎么做的）",
  "data": "数据、样本、实验规模（1–2 句；没说就写 全文未说明）",
  "result": "主要结果（2 句，保留全文里的关键数字）",
  "limits": "局限和结论的边界条件（1–2 句；作者自己说的优先）",
  "repro": "可复现性：代码、数据是否公开，能不能照着重做（1 句）",
  "use": "对这位研究者下一步最具体的一条：能借的方法、能引的地方、能接着做的实验（1–2 句）",
  "relevance": "高 | 中 | 低（和上面的研究方向有多相关）",
  "read": "值得精读 | 可略读 | 不必读",
  "quote": "从全文里原样抄一句最能代表结论的英文句子，一个字都不要改"}}
Every Chinese field at most 120 characters, except use at most 160."""

DEEP_FIELDS = ("title_zh", "contribution", "design", "data", "result", "limits", "repro", "use",
               "relevance", "read", "quote")
PDF_MAX = 40_000_000
DEEP_HEAD = ["精读日期", "结论", "相关度", "中文标题", "原标题", "期刊 / 来源", "核心贡献", "设计与方法", "数据与规模",
             "主要结果", "局限与边界", "可复现性", "可用下一步", "原文原句", "程序核对", "DOI", "链接", "全文文件"]
DEEP_WIDTHS = [11, 9, 7, 30, 40, 20, 34, 40, 26, 40, 34, 26, 40, 40, 18, 22, 30, 26]


def pdf_text(path: Path) -> str:
    """把 PDF 里的字抽出来。手机拍的、扫描的 PDF 抽不出字，交给调用方判断。"""
    try:
        from pypdf import PdfReader
    except ImportError:
        raise UserError("读 PDF 要用 pypdf：技能第一次运行时会自动装依赖；已经装过就再运行一次安装命令。") from None
    try:
        rd = PdfReader(str(path))
        if getattr(rd, "is_encrypted", False):
            try:
                rd.decrypt("")
            except Exception:  # noqa: BLE001
                pass
        parts = []
        for pg in rd.pages:
            try:
                parts.append(pg.extract_text() or "")
            except Exception:  # noqa: BLE001  个别页坏掉不影响别的页
                parts.append("")
    except Exception as e:  # noqa: BLE001
        raise FetchError(f"打不开 {path.name}（{type(e).__name__}）") from None
    return "\n".join(parts)


def trim_text(t: str, limit: int = DEEP_MAX_CHARS) -> tuple[str, bool]:
    """清一下空白；超长就留开头和结尾（开头是摘要和方法，结尾是结果和讨论），中间掐掉。"""
    t = re.sub(r"[ \t ]+", " ", t or "")
    t = re.sub(r"\n{3,}", "\n\n", t).strip()
    if len(t) <= limit:
        return t, False
    head = int(limit * 0.7)
    tail = limit - head
    return t[:head] + "\n\n……（中间省略）……\n\n" + t[-tail:], True


def slug_of(s: str, n: int = 28) -> str:
    s = re.sub(r'[\\/:*?"<>|\n\r\t]+', " ", s or "")
    s = re.sub(r"\s+", " ", s).strip()
    return (s[:n].strip() or "论文")


def download_pdf(url: str, dest: Path) -> Path:
    """从开放获取地址拿 PDF（arXiv、PMC、机构库）。只认公开的、不用登录的地址。"""
    if sandbox_no_net():
        raise NoNetwork(NO_NET_MSG)
    dest.parent.mkdir(parents=True, exist_ok=True)
    req = urllib.request.Request(url, headers={"User-Agent": UA, "Accept": "application/pdf,*/*"})
    has_proxy = bool(urllib.request.getproxies())
    last: BaseException | None = None
    for direct in (False, True) if has_proxy else (False,):
        opener = urllib.request.build_opener(urllib.request.ProxyHandler({})) if direct else urllib.request.build_opener()
        try:
            with opener.open(req, timeout=120) as r:
                data = r.read(PDF_MAX + 1)
                break
        except (urllib.error.URLError, TimeoutError, OSError) as e:
            last = e
    else:
        raise FetchError(_why(last)) from None
    if len(data) > PDF_MAX:
        raise FetchError("PDF 太大（超过 40MB）")
    if not data.startswith(b"%PDF"):
        raise FetchError("这个地址给的不是 PDF（可能要先登录）")
    tmp = dest.with_suffix(".part")
    tmp.write_bytes(data)
    os.replace(tmp, dest)
    return dest


def deep_tokens(text: str) -> tuple[int, int]:
    return int(DEEP_SYS_TOKENS + tokens_of(text) * 1.1), DEEP_OUT_TOKENS


def parse_deep(text: str) -> dict:
    t = re.sub(r"^```(?:json)?\s*|\s*```$", "", (text or "").strip())
    a, b = t.find("{"), t.rfind("}")
    if a < 0 or b < a:
        raise ValueError("没有 JSON")
    d = json.loads(t[a:b + 1])
    card = d.get("card") if isinstance(d.get("card"), dict) else d
    return {k: clean(str(card.get(k) or ""), 400) for k in DEEP_FIELDS}


def check_deep(card: dict, text: str, title: str) -> list[str]:
    """程序核对：引的原句要在全文里逐字找得到；卡片里的数字要在全文里出现。"""
    notes = []
    src = canon(text + " " + title)
    q = card.get("quote") or ""
    if q and (len(canon(q)) < 20 or canon(q) not in src):
        card["quote"] = ""
        notes.append("模型引的原句在全文里找不到，已删掉")
    body = " ".join(card.get(k, "") for k in ("contribution", "design", "data", "result", "limits", "use"))
    odd = odd_numbers(body, text + " " + title)
    if odd:
        notes.append(f"卡片里的数字 {'、'.join(odd[:4])} 在全文里没找到，以原文为准")
    if card.get("relevance") not in ("高", "中", "低"):
        card["relevance"] = "中" if "中" in card.get("relevance", "") else ("高" if "高" in card.get("relevance", "") else "低")
    if card.get("read") not in ("值得精读", "可略读", "不必读"):
        r = card.get("read", "")
        card["read"] = "值得精读" if "值得" in r or "精读" in r else ("不必读" if "不必" in r or "不看" in r else "可略读")
    return notes


def call_deep(model: str, payload: dict, system: str, key: str, used: dict) -> dict:
    err: Exception | None = None
    bad = 0
    waits = iter((5, 15))
    while True:
        try:
            text, u = _post_text(model, payload, system + (FORMAT_AGAIN if bad else ""), key, max_tokens=DEEP_OUT_TOKENS + 200)
            used["in"] += int(u.get("prompt_tokens") or 0)
            used["out"] += int(u.get("completion_tokens") or 0)
            used["calls"] += 1
            return parse_deep(text)
        except zy_spend.SpendError as e:
            err = e
            if re.search(r"401|余额|402|403", str(e)):
                raise Stop(str(e)) from None
            wait = next(waits, None)
            if wait is None or (e.status == zy_spend.TIMEOUT and wait > 5):
                break
            time.sleep(wait)
        except ValueError as e:
            err = ValueError(f"模型回复的格式不对（{e}）")
            bad += 1
            if bad >= FORMAT_TRIES:
                break
    raise RuntimeError(str(err) if err else "调用失败")


def deep_md(day: str, src: dict, card: dict, notes: list[str], file_used: str, truncated: bool) -> str:
    L = [f"# 精读卡：{card['title_zh'] or src['title']}", "",
         f"*{src['title']}*", "",
         f"- 文献：{src.get('venue') or src.get('source') or ''}"
         + (f" · {src['date']}" if src.get("date") else "")
         + (f" · {src['authors']}" if src.get("authors") else ""),
         f"- 链接：{src.get('url') or '无'}" + (f"（DOI {src['doi']}）" if src.get("doi") else ""),
         f"- 全文：{file_used}" + ("（内容太长，只发了开头和结尾给模型）" if truncated else ""), "",
         f"- **核心贡献**：{card['contribution']}",
         f"- **设计与方法**：{card['design']}",
         f"- **数据与规模**：{card['data']}",
         f"- **主要结果**：{card['result']}",
         f"- **局限与边界**：{card['limits']}",
         f"- **可复现性**：{card['repro']}",
         f"- **能借到你课题里的下一步**：{card['use']}",
         f"- **结论**：{card['read']}（相关度 {card['relevance']}）"]
    if card.get("quote"):
        L.append(f"- **原文原句**：“{card['quote']}”")
    for x in notes:
        L.append(f"- ⚠ {x}")
    L += ["", "---", "",
          "这张卡按全文写，程序核对了引的原句和数字。引用、下结论前仍请打开原文核对。", ""]
    return "\n".join(L)


def deep_row(day: str, src: dict, card: dict, notes: list[str], file_used: str) -> list:
    return [day, card["read"], card["relevance"], card["title_zh"], src["title"], src.get("venue") or "",
            card["contribution"], card["design"], card["data"], card["result"], card["limits"], card["repro"],
            card["use"], card.get("quote") or "", "；".join(notes) or "通过", src.get("doi") or "",
            src.get("url") or "", file_used]


def deep_sources_from_pdfs(paths: list[str]) -> list[dict]:
    """--pdf 给的：文件或文件夹（文件夹取里面一层所有 PDF）。"""
    out = []
    for raw in paths:
        p = Path(raw).expanduser()
        if p.is_dir():
            files = sorted(x for x in p.iterdir() if x.suffix.lower() == ".pdf")
        elif p.is_file():
            files = [p]
        else:
            raise UserError(f"找不到 {raw}")
        for f in files:
            out.append({"title": f.stem, "path": f, "url": "", "doi": "", "venue": "", "date": "", "authors": ""})
    return out


def deep_sources_from_picks(rec: dict, picks: list[str]) -> list[dict]:
    """--pick 给的：上次 run 推的文献，编号从今日进展里的顺序算（1 起）；hi 是全部高相关的。"""
    items = rec.get("picks") or []
    if not items:
        raise UserError("还没有推送过文献：先 run 一次，或者用 --pdf 直接给 PDF。")
    want: list[int] = []
    for x in picks:
        x = str(x).strip().lower()
        if x in ("hi", "高", "high"):
            want += [i for i, it in enumerate(items, 1) if it.get("relevance") == "高"]
        elif re.fullmatch(r"\d+", x):
            want.append(int(x))
        else:
            raise UserError(f"--pick 只能是序号或 hi，收到「{x}」")
    if not want:
        raise UserError("这批里没有高相关的文献，用序号挑，或者 --pdf 直接给 PDF。")
    out = []
    for n in dict.fromkeys(want):
        if not 1 <= n <= len(items):
            raise UserError(f"--pick {n} 超出范围：上次推了 {len(items)} 篇")
        it = items[n - 1]
        out.append({"title": it["title"], "url": it.get("url") or "", "doi": it.get("doi") or "",
                    "venue": it.get("venue") or "", "date": it.get("date") or "", "authors": it.get("authors") or "",
                    "pdf": it.get("pdf") or "", "relevance": it.get("relevance") or ""})
    return out


def resolve_source(src: dict, d: Path, key_needed: bool) -> Path:
    """有本地文件就用；没有就从开放获取地址下到 全文/。"""
    if src.get("path"):
        return Path(src["path"])
    if not src.get("pdf"):
        raise UserError(f"《{src['title'][:40]}》没有开放获取的 PDF，没法精读：把 PDF 放进文件夹，用 --pdf 给路径")
    dest = d / FULLTEXT / f"{slug_of(src['title'], 60)}.pdf"
    if dest.exists() and dest.stat().st_size > 1024:
        return dest
    return download_pdf(src["pdf"], dest)


def run_deep(d: Path, cfg: dict, rec: dict, sources: list[dict], key: str, model: str | None = None,
             cap: float | None = None, quiet: bool = False) -> dict:
    """逐篇精读：能下的下全文、抽字、调模型写卡、核对、存文件。超上限就停。"""
    day = today().isoformat()
    model = model or cfg.get("精读模型") or DEFAULT_DEEP_MODEL
    cap = float(cfg["每天花费上限"] if cap is None else cap)
    spent = float(rec["spent"].get(day) or 0)
    pin, pout, price_src = prices(model)
    system = DEEP_SYSTEM.format(field=cfg.get("方向") or "、".join(cfg.get("关键词") or []) or "（未填）",
                                terms="; ".join(query_terms(cfg)))
    used = {"in": 0, "out": 0, "calls": 0}
    done, skipped, capped, failed = [], [], [], []
    tout = d / DEEP_DIR
    for i, src in enumerate(sources, 1):
        if capped:
            capped.append(src)
            continue
        try:
            path = resolve_source(src, d, True)
            text = pdf_text(path)
        except NoNetwork:
            raise
        except (UserError, FetchError) as e:
            skipped.append((src, str(e)))
            continue
        text, truncated = trim_text(text)
        if len(text) < DEEP_MIN_CHARS:
            skipped.append((src, f"抽出来的字太少（{len(text)} 字），多半是扫描件，先把 PDF 用别的工具转出文字再读"))
            continue
        tin, tmax = deep_tokens(text)
        est = cost_of(tin, tmax, pin, pout)
        if spent + cost_of(used["in"], used["out"], pin, pout) + est > cap:
            capped.append(src)
            continue
        payload = {"paper": {"title": src["title"], "venue": src.get("venue") or "", "date": src.get("date") or "",
                             "text": text}}
        try:
            card = call_deep(model, payload, system, key, used)
        except Stop as e:
            capped += [src] + sources[i:]
            failed.append((src, f"余额不足，停下了：{e}"))
            break
        except RuntimeError as e:
            failed.append((src, str(e)))
            continue
        notes = check_deep(card, text, src["title"])
        tout.mkdir(exist_ok=True)
        card_p = unique(tout / f"{day}-{i:02d}-{slug_of(card['title_zh'] or src['title'])}.md")
        try:
            file_used = str(path.relative_to(d))
        except ValueError:
            file_used = str(path)
        write_atomic(card_p, deep_md(day, src, card, notes, file_used, truncated))
        done.append({"src": src, "card": card, "notes": notes, "file": card_p.name, "full": file_used, "day": day})
        if not quiet:
            print(f"  ✓ {i}. {card['title_zh'] or src['title']} → {card_p.name}（{card['read']}）")
    calc = cost_of(used["in"], used["out"], pin, pout)
    if done:
        try:
            append_xlsx(d / DEEP_LIB, [deep_row(x["day"], x["src"], x["card"], x["notes"], x["full"]) for x in done],
                        DEEP_HEAD, DEEP_WIDTHS)
            lib_note = ""
        except PermissionError:
            lib_note = f"⚠ {DEEP_LIB} 在 Excel 里开着，这次的精读没写进表，下次 run 时不会自动补，请关掉文件后重跑 deep。"
        if FAKE is None:  # 测试模式没有真花钱，不记账
            rec["spent"][day] = round(spent + calc, 4)
        rec["deep"].append({"at": stamp_now(), "n": len(done), "model": model, "cost": round(calc, 4)})
        if lib_note:
            print(lib_note)
    return {"done": done, "skipped": skipped, "capped": capped, "failed": failed, "used": used,
            "cost": calc, "model": model, "price_src": price_src, "pin": pin, "pout": pout, "cap": cap}


# ---------------------------------------------------------------- 写文件

REL_ORDER = {"高": 0, "中": 1, "低": 2}
XLSX_HEAD = ["推送日期", "相关度", "中文标题", "原标题", "作者", "期刊 / 来源", "发表日期", "类型", "研究问题", "方法",
             "数据", "主要结论", "可能的用处", "相关度依据", "摘要原句", "程序核对", "DOI", "链接"]


def unique(p: Path) -> Path:
    if not p.exists():
        return p
    for i in range(2, 100):
        q = p.with_name(f"{p.stem}_{i}{p.suffix}")
        if not q.exists():
            return q
    return p


def meta_line(it: dict) -> str:
    bits = [it.get("venue") or it["source"], it.get("date") or "日期不详", it["type"]]
    if it.get("authors"):
        bits.insert(0, it["authors"])
    return " · ".join(bits)


def card_md(n: int, it: dict) -> list[str]:
    c = it["card"]
    L = [f"### {n}. 【{c['relevance']}】{c['title_zh'] or it['title']}", "",
         f"*{it['title']}*", "", f"- {meta_line(it)}", f"- 链接：{it['url'] or '无'}" + (f"（DOI {it['doi']}）" if it.get("doi") else ""),
         f"- **问题**：{c['question']}", f"- **方法**：{c['method']}", f"- **数据**：{c['data']}",
         f"- **结论**：{c['finding']}", f"- **对你的用处**：{c['use']}", f"- **相关度**：{c['relevance']}。{c['why']}"]
    if c.get("quote"):
        L.append(f"- **摘要原句**：“{c['quote']}”")
    for x in it.get("notes") or []:
        L.append(f"- ⚠ {x}")
    return L + [""]


def title_md(it: dict, extra: str = "") -> str:
    return f"- {it['title']}（{meta_line(it)}）{extra} {it['url']}".rstrip()


def order_done(done: list[dict]) -> list[dict]:
    """今日进展和 --pick 的序号共用这个顺序：先按相关度，同相关度按检索词得分。"""
    return sorted(done, key=lambda it: (REL_ORDER.get(it["card"]["relevance"], 3), -it.get("score", 0)))


def deep_picks(done: list[dict], n: int = DEEP_PICKS) -> list[dict]:
    """从今天写好的卡片里挑最值得精读的：高相关优先，不够就用得分高的补。"""
    ordered = order_done(done)
    if not ordered:
        return []
    hi = [it for it in ordered if it["card"]["relevance"] == "高"]
    pick = (hi or ordered)[:n]
    out = []
    for it in pick:
        c = it["card"]
        out.append({"n": len(out) + 1, "title": it["title"], "title_zh": c.get("title_zh") or it["title"],
                    "venue": it.get("venue") or "", "date": it.get("date") or "", "url": it.get("url") or "",
                    "doi": it.get("doi") or "", "authors": it.get("authors") or "", "pdf": it.get("pdf") or "",
                    "relevance": c["relevance"], "why": c.get("use") or c.get("finding") or ""})
    return out


def digest_md(day: str, cfg: dict, g: dict, res: dict, no_abs: list[dict], others: list[dict], cost_s: str,
              files: dict, picks: list[dict] | None = None, deep_res: dict | None = None) -> str:
    done = order_done(res["done"])
    hi = sum(1 for it in done if it["card"]["relevance"] == "高")
    L = [f"# 每日文献追踪 {day}", "",
         f"- 检索词：{'; '.join(query_terms(cfg))}",
         f"- 范围：{g['since']} 以来（{g['why']}），来源 {' + '.join(cfg['来源'])}；查到 {g['found']} 篇，没推过、命中检索词的 {len(g['fresh'])} 篇",
         f"- 今天写了 {len(done)} 篇摘要（高相关 {hi} 篇），每天最多 {cfg['每天最多']} 篇；模型 {res.get('model') or cfg['模型']}，费用 {cost_s}", ""]
    for e in g["errors"]:
        L.append(f"⚠ {e}（这个来源今天没查到，下次会接着补）")
    if res.get("stop"):
        L.append(f"⚠ 中途停下：{res['stop']}。没写的 {len(res['capped'])} 篇下次补写，不会漏。")
    elif res.get("capped"):
        L.append(f"⚠ 到了每天的花费上限 {money(cfg['每天花费上限'])}，还有 {len(res['capped'])} 篇没写，下次补写；"
                 "要多写可以 set --cap 调高上限。")
    if res.get("failed"):
        L.append(f"⚠ {len(res['failed'])} 篇调用模型失败（{res['failed'][0].get('error', '')}），下次会重写。")
    if g["errors"] or res.get("stop") or res.get("capped") or res.get("failed"):
        L.append("")
    if not g["fresh"]:
        L += ["今天没有新文献：查到的都推过了，或者没有命中检索词的。没有调用模型，没有花钱。", ""]
    if picks:
        L += [f"## 今天最值得精读的（{len(picks)} 篇）", ""]
        for p in picks:
            L.append(f"{p['n']}. **{p['title_zh']}**（{p.get('venue') or '来源不详'} · {p.get('date') or '日期不详'}，"
                     f"相关度 {p['relevance']}）：{p['why']}")
            if p.get("pdf"):
                L.append(f"   - 有开放获取全文，可以直接读：`deep --pick {p['n']}`（约 ¥0.1～0.2 一篇）")
            if p.get("url"):
                L.append(f"   - {p['url']}")
        L += ["", "序号和下面「今天的新文献」一致；想读自己有 PDF 的，用 `deep --pdf 文件夹路径`。", ""]
    if deep_res and deep_res.get("done"):
        L += ["## 今天已经精读的（按全文）", ""]
        for x in deep_res["done"]:
            c = x["card"]
            L.append(f"- **{c['title_zh'] or x['src']['title']}**：{c['read']}。{c['contribution']}（{DEEP_DIR}/{x['file']}）")
        L.append("")
    if done:
        L += ["## 今天的新文献", ""]
        for n, it in enumerate(done, 1):
            L += card_md(n, it)
    if no_abs:
        L += ["## 没有摘要的（只列标题，没花钱）", ""] + [title_md(it) for it in no_abs] + [""]
    if others:
        L += [f"## 名额外的（命中检索词但排在 {cfg['每天最多']} 篇之后，只列标题）", ""]
        L += [title_md(it, f"命中：{'、'.join(it['hits'])}" if it.get("hits") else "") for it in others[:OTHERS_LIST]]
        if len(others) > OTHERS_LIST:
            L.append(f"- 还有 {len(others) - OTHERS_LIST} 篇没列。")
        L.append("")
    L += ["---", "",
          "摘要卡片只根据论文摘要写，引用、下结论前请打开原文核对。"
          + (f"当天的文件在 {files['folder']}：{files['md']}" + (f"、{files['ris']}（导入 Zotero / EndNote）" if files.get("ris") else "")
             + f"；所有推送过的都记在 {LIBRARY}。" if files.get("folder") else ""), ""]
    return "\n".join(L)


def ris_text(items: list[dict]) -> str:
    out = []
    for it in items:
        c = it.get("card") or {}
        ty = "JOUR" if it["type"] != "预印本" else "UNPB"
        rows = [("TY", ty), ("TI", it["title"])] + [("AU", a) for a in it.get("au") or []]
        if it.get("venue"):
            rows.append(("JO" if ty == "JOUR" else "PB", it["venue"]))
        if it.get("date"):
            rows += [("PY", it["date"][:4]), ("DA", it["date"].replace("-", "/"))]
        if it.get("doi"):
            rows.append(("DO", it["doi"]))
        if it.get("url"):
            rows.append(("UR", it["url"]))
        if it.get("abstract"):
            rows.append(("AB", it["abstract"]))
        if c:
            rows.append(("N1", f"【每日文献追踪 {it.get('push', '')}】相关度 {c['relevance']}；{c['finding'].rstrip('。；; ')}；用处：{c['use']}"))
        rows.append(("KW", "每日文献追踪"))
        out.append("\n".join(f"{k}  - {v}" for k, v in rows) + "\nER  - \n")
    return "\n".join(out)


def xlsx_row(it: dict) -> list:
    c = it["card"]
    return [it["push"], c["relevance"], c["title_zh"], it["title"], it.get("authors") or "", it.get("venue") or "",
            it.get("date") or "", it["type"], c["question"], c["method"], c["data"], c["finding"], c["use"], c["why"],
            c.get("quote") or "", "；".join(it.get("notes") or []) or "通过", it.get("doi") or "", it.get("url") or ""]


def append_xlsx(path: Path, rows: list[list], head: list[str] = None, widths: list[int] = None) -> None:
    """素材库是累计的：已有就接着往下写。文件在 Excel 里开着（Windows 会锁）时抛 PermissionError，下次再补。"""
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    head = head or XLSX_HEAD
    if path.exists():
        wb = load_workbook(path)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "素材库"
        ws.append(head)
        for cell in ws[1]:
            cell.font = Font(bold=True)
            cell.fill = PatternFill("solid", fgColor="E8F0E8")
        widths = widths or [11, 7, 30, 40, 18, 20, 11, 7, 30, 30, 24, 40, 36, 24, 40, 18, 22, 30]
        for i, w in enumerate(widths):
            ws.column_dimensions[chr(65 + i)].width = w
        ws.freeze_panes = "A2"
    for r in rows:
        ws.append(r)
        for cell in ws[ws.max_row]:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    ws.auto_filter.ref = f"A1:{chr(64 + len(head))}{ws.max_row}"
    tmp = path.with_name(path.stem + ".tmp.xlsx")
    wb.save(tmp)
    os.replace(tmp, path)


def week_md(rec: dict, end: dt.date) -> tuple[str, int]:
    start = end - dt.timedelta(days=6)
    items = [p for p in rec["pushed"] if start.isoformat() <= p.get("push", "") <= end.isoformat()]
    items.sort(key=lambda p: (REL_ORDER.get(p.get("relevance"), 3), p.get("push", "")))
    hi = [p for p in items if p.get("relevance") == "高"]
    L = [f"# 每周文献汇总 {start} ～ {end}", "",
         f"这 7 天推送了 {len(items)} 篇，高相关 {hi and len(hi) or 0} 篇。按相关度排，详细卡片在各天的进展文件和 {LIBRARY} 里。", ""]
    for rel in ("高", "中", "低"):
        part = [p for p in items if p.get("relevance") == rel]
        if not part:
            continue
        L += [f"## {rel}相关（{len(part)} 篇）", ""]
        for p in part:
            L.append(f"- **{p.get('title_zh') or p['title']}**（{p.get('venue') or ''}，{p.get('push')} 推送）：{p.get('finding', '')} {p.get('url', '')}")
        L.append("")
    if not items:
        L.append("这 7 天没有推送。")
    return "\n".join(L) + "\n", len(items)


# ---------------------------------------------------------------- run

def item_lite(it: dict) -> dict:
    return {k: it.get(k) for k in ("title", "abstract", "date", "venue", "authors", "au", "doi", "arxiv", "url",
                                   "pdf", "type", "source")}


def take_queue(rec: dict, cfg: dict) -> list[dict]:
    """上次因为花费上限、余额、调用失败没写成的，这次排在前面补写（7 天内的）。"""
    cut = (today() - dt.timedelta(days=QUEUE_DAYS)).isoformat()
    out = []
    for it in rec.get("queue") or []:
        if it.get("queued", "") >= cut and not seen_before(it, rec) and not excluded(it, cfg):
            score(it, cfg)
            it["score"] += 100  # 补写的先写
            out.append(it)
    return out


def resolve_key_or_fail() -> str:
    key = zy_spend.resolve_key()
    if not key:
        raise UserError("没有找到 API 密钥。请先让 Codex、Claude Code、OpenCode 或 WorkBuddy 接入，或设置环境变量 ZHIYAN_API_KEY。")
    return key


def cmd_run(a) -> int:
    load_fake()
    d = find_dir(a)
    cfg = load_settings(d)
    rec = load_records(d)
    day = today().isoformat()
    spent_today = float(rec["spent"].get(day) or 0)
    cap = cfg["每天花费上限"]
    print(f"文献文件夹：{d}")
    print(f"检索词：{'; '.join(query_terms(cfg))}")
    g = gather(cfg, rec, a.days)
    queue = take_queue(rec, cfg)
    if queue:
        keys = {k for it in queue for k in paper_keys(it)}
        g["fresh"] = queue + [it for it in g["fresh"] if not any(k in keys for k in paper_keys(it))]
    print(f"范围：{g['since']} 以来（{g['why']}）；查到 {g['found']} 篇，没推过、命中检索词的 {len(g['fresh'])} 篇"
          + (f"（含上次没写完的 {len(queue)} 篇）" if queue else ""))
    for e in g["errors"]:
        print(f"⚠ {e}")
    picked, no_abs, others = split_pick(g["fresh"], cfg)
    digest = d / DIGEST

    if not g["fresh"] and rec.get("last_run") == day and digest.exists():
        print("今天已经推过，之后没有新的。没有调用模型，今日进展.md 没动。")
        return 0

    res = {"done": [], "failed": [], "capped": [], "stop": "", "used": {"in": 0, "out": 0, "calls": 0}, "cost": 0.0,
           "model": cfg["模型"]}
    cost_s = "¥0（没有要写摘要的新文献，没有调用模型）"
    if picked and spent_today >= cap:
        res["capped"] = picked
        cost_s = f"¥0（今天已经花了 {money(spent_today)}，到了上限 {money(cap)}）"
    elif picked:
        key = resolve_key_or_fail() if FAKE is None else "fake"
        before = zhiyan_cost.account(zy_spend.BASE_URL, key) if FAKE is None else None
        pin, pout, src = prices(cfg["模型"])
        est = sum(cost_of(*batch_tokens(picked[i:i + BATCH]), pin, pout) for i in range(0, len(picked), BATCH))
        print(f"要写摘要的 {len(picked)} 篇，预计最多约 {money(est)}（模型 {cfg['模型']}，{src}）；"
              f"今天已花 {money(spent_today)}，上限 {money(cap)}。论文的标题和摘要会发给模型服务。")
        if before is not None:
            where = "这个密钥剩余额度" if before["scope"] == "key" else "账户余额"
            print(f"{where}约 {money(before['balance'])}" + ("，可能不够，建议先充值" if before["balance"] < est else ""))
        res = write_cards(picked, cfg, key, spent_today)
        calc = res["cost"]
        actual = None
        if FAKE is None and res["used"]["calls"]:
            actual = zhiyan_cost.spent(zy_spend.BASE_URL, key, before)
            if actual is not None and (actual <= 0 or actual < calc * 0.6):
                actual = None  # 平台记账有延迟，或者同一个密钥别的对话也在花
        cost = actual if actual is not None else calc
        rec["spent"][day] = round(spent_today + cost, 4)
        if FAKE is not None:
            cost_s = "测试模式，没有调用模型"
        elif not res["used"]["calls"]:
            cost_s = "¥0（没有调用模型）"
        elif actual is not None:
            cost_s = f"{money(actual)}（这个密钥的余额变化）"
        else:
            cost_s = f"约 {money(calc)}（按用量估算，以控制台扣费记录为准）"

    for it in res["done"]:
        it["push"] = day
    picks = deep_picks(res["done"])
    rec["picks"] = picks
    deep_res = None
    if picks and cfg.get("自动精读") == "开":
        auto = [p for p in picks if p.get("pdf")]
        if auto:
            try:
                k2 = resolve_key_or_fail() if FAKE is None else "fake"
                print(f"自动精读最值得的 {len(auto)} 篇（{cfg.get('精读模型') or DEFAULT_DEEP_MODEL}）……")
                deep_res = run_deep(d, cfg, rec, auto, k2)
                print(f"自动精读：写好 {len(deep_res['done'])} 篇，费用约 {money(deep_res['cost'])}，在 {DEEP_DIR}/。")
            except (UserError, NoNetwork) as e:
                print(f"⚠ 自动精读跳过了：{e}（不影响摘要卡片）")
        else:
            print("自动精读：今天选中的文献没有开放获取的 PDF，跳过；要看全文用 deep --pdf。")
    folder = d / day
    files: dict = {}
    listed = res["done"] + no_abs
    if listed or others:
        folder.mkdir(exist_ok=True)
        md_p = unique(folder / f"进展-{day}.md")
        files = {"folder": f"{day}/", "md": md_p.name}
        if listed:
            ris_p = unique(folder / f"文献-{day}.ris")
            for it in no_abs:
                it["push"] = day
            ris_p.write_text(ris_text(listed), encoding="utf-8")
            files["ris"] = ris_p.name
        text = digest_md(day, cfg, g, res, no_abs, others, cost_s, files, picks, deep_res)
        write_atomic(md_p, text)
    else:
        text = digest_md(day, cfg, g, res, no_abs, others, cost_s, files, picks, deep_res)
    write_atomic(digest, text)

    # 素材库：Excel 开着写不进去时留到下次
    ordered = order_done(res["done"])
    rows = rec["pending_rows"] + [xlsx_row(it) for it in ordered]
    lib_note = ""
    if rows:
        try:
            append_xlsx(d / LIBRARY, rows)
            rec["pending_rows"] = []
        except PermissionError:
            rec["pending_rows"] = rows
            lib_note = f"⚠ {LIBRARY} 在 Excel 里开着，这次的 {len(rows)} 行没写进去，关掉后下次会补上。"

    for it in res["done"] + no_abs + others:
        mark_seen(it, rec, day)
    for it in res["done"]:
        c = it["card"]
        rec["pushed"].append({"push": day, "relevance": c["relevance"], "title_zh": c["title_zh"], "title": it["title"],
                              "venue": it.get("venue") or "", "finding": c["finding"], "url": it.get("url") or ""})
    left = res["capped"] + res["failed"]
    old_q = {k: it.get("queued") for it in rec.get("queue") or [] for k in paper_keys(it)}
    rec["queue"] = [{**item_lite(it), "queued": next((old_q[k] for k in paper_keys(it) if k in old_q), day)} for it in left]
    if not g["errors"]:
        rec["last_run"] = day
    elif not rec.get("last_run"):
        rec["last_run"] = None
    rec["runs"].append({"at": stamp_now(), "found": g["found"], "fresh": len(g["fresh"]), "cards": len(res["done"]),
                        "cost": rec["spent"].get(day, 0), "errors": g["errors"]})
    if today().weekday() == 0:
        end = today() - dt.timedelta(days=1)
        wk = d / f"每周汇总-{end.isocalendar()[0]}-第{end.isocalendar()[1]:02d}周.md"
        if not wk.exists():
            text_w, n_w = week_md(rec, end)
            if n_w:
                write_atomic(wk, text_w)
                print(f"上周汇总：{wk.name}")
    save_records(d, rec)

    hi = sum(1 for it in res["done"] if it["card"]["relevance"] == "高")
    print(f"写好了：{digest}（摘要 {len(res['done'])} 篇，高相关 {hi} 篇；没摘要只列标题 {len(no_abs)} 篇；名额外 {len(others)} 篇）")
    print(f"费用：{cost_s}；今天累计 {money(rec['spent'].get(day, 0))}，上限 {money(cap)}。")
    if lib_note:
        print(lib_note)
    rs = save_summary(a, g, res, no_abs, others, cost_s)
    if res["stop"]:
        print(f"⚠ 中途停下：{res['stop']}。没写的 {len(res['capped'])} 篇下次补写。")
        return 2
    if res["failed"]:
        print(f"⚠ {len(res['failed'])} 篇调用模型失败，下次会重写。")
        return 3
    if g["errors"] and not g["fresh"]:
        return 3
    return rs


def save_summary(a, g, res, no_abs, others, cost_s) -> int:
    if getattr(a, "summary_json", None):
        Path(a.summary_json).write_text(json.dumps({
            "found": g["found"], "fresh": len(g["fresh"]), "cards": len(res["done"]), "no_abstract": len(no_abs),
            "others": len(others), "capped": len(res["capped"]), "failed": len(res["failed"]), "stop": res["stop"],
            "calls": res["used"]["calls"], "cost": round(res["cost"], 5), "cost_s": cost_s, "errors": g["errors"],
            "relevance": [it["card"]["relevance"] for it in res["done"]],
        }, ensure_ascii=False), encoding="utf-8")
    return 0


# ---------------------------------------------------------------- init / set / preview / week

def apply_settings(cfg: dict, a) -> list[str]:
    changed = []
    for attr, key in (("kw", "关键词"), ("terms", "检索词"), ("exclude", "排除词"), ("journals", "期刊"), ("cats", "arXiv分类")):
        v = getattr(a, attr, None)
        if v is not None:
            cfg[key] = split_list(v) if attr != "terms" else [t.strip() for t in re.split(r"[;；\n]", v) if t.strip()]
            changed.append(key)
    if getattr(a, "field", None) is not None:
        cfg["方向"] = a.field.strip()
        changed.append("方向")
    if getattr(a, "max", None) is not None:
        if not 1 <= a.max <= MAX_LIMIT:
            raise UserError(f"每天最多写几篇：1～{MAX_LIMIT}")
        cfg["每天最多"] = a.max
        changed.append("每天最多")
    if getattr(a, "cap", None) is not None:
        if not 0.1 <= a.cap <= CAP_LIMIT:
            raise UserError(f"每天花费上限：¥0.1～¥{CAP_LIMIT:.0f}")
        cfg["每天花费上限"] = a.cap
        changed.append("每天花费上限")
    if getattr(a, "model", None):
        cfg["模型"] = a.model
        changed.append("模型")
    if getattr(a, "deep_model", None):
        cfg["精读模型"] = a.deep_model.strip()
        changed.append("精读模型")
    if getattr(a, "deep", None) is not None:
        v = str(a.deep).strip().lower()
        if v in ("on", "开", "auto", "是", "1", "true"):
            cfg["自动精读"] = "开"
        elif v in ("off", "关", "no", "否", "0", "false"):
            cfg["自动精读"] = "关"
        else:
            raise UserError("--deep 只能是 on（每天自动精读高相关的）或 off")
        changed.append("自动精读")
    if getattr(a, "sources", None):
        s = [x for x in split_list(a.sources.replace("openalex", "OpenAlex").replace("arxiv", "arXiv")) if x in ("OpenAlex", "arXiv")]
        if not s:
            raise UserError("来源只能是 OpenAlex、arXiv，或两个都要")
        cfg["来源"] = s
        changed.append("来源")
    return changed


def print_settings(d: Path, cfg: dict) -> None:
    print(f"  文件夹：{d}")
    print(f"  关键词：{'、'.join(cfg.get('关键词') or []) or '（没填）'}")
    print(f"  检索词（英文，实际拿去查的）：{'; '.join(query_terms(cfg))}")
    if cfg.get("方向"):
        print(f"  研究方向：{cfg['方向']}")
    for k in ("排除词", "期刊", "arXiv分类"):
        if cfg.get(k):
            print(f"  {k}：{'、'.join(cfg[k])}")
    print(f"  来源：{' + '.join(cfg['来源'])}；每天最多 {cfg['每天最多']} 篇，花费上限 {money(cfg['每天花费上限'])}；模型 {cfg['模型']}")
    print(f"  全文精读：{'每天自动读推送里最值得的几篇' if cfg.get('自动精读') == '开' else '不自动读，需要时用 deep'}；"
          f"精读模型 {cfg.get('精读模型') or DEFAULT_DEEP_MODEL}")


def cmd_init(a) -> int:
    d = find_dir(a, create=True)
    p = d / SETTINGS
    if p.exists() and not a.force:
        raise UserError(f"{p} 已经有了：改设置用 set；要从头来加 --force（推送记录和素材库不动）")
    if not a.terms:
        raise UserError("要给英文检索词 --terms：OpenAlex 和 arXiv 只认英文。请把本人的中文关键词翻成 3～8 个英文短语，"
                        "用分号隔开，先给本人确认")
    cfg = {"关键词": [], "检索词": [], "方向": "", "排除词": [], "期刊": [], "arXiv分类": [],
           "来源": ["OpenAlex", "arXiv"], "每天最多": DEFAULT_MAX, "每天花费上限": DEFAULT_CAP, "模型": DEFAULT_MODEL,
           "精读模型": DEFAULT_DEEP_MODEL, "自动精读": "关"}
    apply_settings(cfg, a)
    save_settings(d, cfg)
    cfg = load_settings(d)
    save_state(dir=str(d))
    print(f"建好了：{p}")
    print_settings(d, cfg)
    print("下一步：preview 看看查到的文献对不对（不花钱）；对了再 run 试一次，满意后 schedule --at 08:00 每天定时。")
    return 0


def cmd_set(a) -> int:
    d = find_dir(a)
    cfg = json.loads((d / SETTINGS).read_text(encoding="utf-8"))
    changed = apply_settings(cfg, a)
    if not changed:
        print("没有要改的。当前设置：")
        print_settings(d, load_settings(d))
        return 0
    save_settings(d, cfg)
    cfg = load_settings(d)
    print(f"改好了：{'、'.join(changed)}")
    print_settings(d, cfg)
    if "检索词" in changed:
        print("换了检索词：下次只推之前没推过的；想马上看效果用 preview（不花钱）。")
    return 0


def cmd_preview(a) -> int:
    d = find_dir(a)
    cfg = load_settings(d)
    rec = load_records(d)
    g = gather(cfg, rec, a.days)
    picked, no_abs, others = split_pick(g["fresh"], cfg)
    print(f"范围：{g['since']} 以来（{g['why']}）；查到 {g['found']} 篇，没推过、命中检索词的 {len(g['fresh'])} 篇")
    for e in g["errors"]:
        print(f"⚠ {e}")
    print(f"run 会给前 {len(picked)} 篇写中文摘要，没有摘要的 {len(no_abs)} 篇只列标题，名额外 {len(others)} 篇只列标题：")
    for n, it in enumerate(picked, 1):
        print(f"  {n:>2}. [{it['score']}分] {it['title'][:110]}（{it.get('venue') or it['source']}，{it['date']}）"
              + (f" 命中：{'、'.join(it['hits'])}" if it["hits"] else ""))
    if picked:
        pin, pout, src = prices(cfg["模型"])
        est = sum(cost_of(*batch_tokens(picked[i:i + BATCH]), pin, pout) for i in range(0, len(picked), BATCH))
        print(f"写这些摘要预计最多约 {money(est)}（模型 {cfg['模型']}，{src}；上限 {money(cfg['每天花费上限'])}）。")
    if len(g["fresh"]) == 0:
        print("一篇都没有：检索词可能太窄或拼法不常用，换几个更常见的英文说法试试（set --terms）。")
    elif len(picked) and sum(1 for it in picked if len(it["hits"]) == 1 and it["score"] <= 1) > len(picked) / 2:
        print("提示：一大半只是摘要里提到一次检索词，可能不太相关；检索词可以更具体一点，或者加 --exclude 排除词。")
    print("只查了文献列表，没有调用模型，没有花钱，也没有记成已推送。")
    return 0


def cmd_week(a) -> int:
    d = find_dir(a)
    rec = load_records(d)
    end = dt.date.fromisoformat(a.date) if a.date else today()
    text, n = week_md(rec, end)
    p = d / f"每周汇总-{end.isocalendar()[0]}-第{end.isocalendar()[1]:02d}周.md"
    write_atomic(p, text)
    print(f"写好了：{p}（{n} 篇，没有调用模型）")
    return 0


def cmd_deep(a) -> int:
    load_fake()
    d = find_dir(a)
    cfg = load_settings(d)
    rec = load_records(d)
    sources: list[dict] = []
    if a.pdf:
        sources += deep_sources_from_pdfs(a.pdf)
    if a.pick:
        sources += deep_sources_from_picks(rec, a.pick)
    if not sources:
        raise UserError("要精读哪几篇：--pdf 给 PDF 文件或文件夹，或者 --pick 给上次推的文献序号（1 起，hi 表示全部高相关）")
    if a.max:
        sources = sources[:a.max]
    model = a.model or cfg.get("精读模型") or DEFAULT_DEEP_MODEL
    pin, pout, price_src = prices(model)
    per = cost_of(*deep_tokens("x" * DEEP_MAX_CHARS), pin, pout)
    day = today().isoformat()
    spent = float(rec["spent"].get(day) or 0)
    print(f"文献文件夹：{d}")
    print(f"要精读 {len(sources)} 篇，模型 {model}（{price_src}）：每篇按满长估计最多约 {money(per)}，"
          f"总共最多约 {money(per * len(sources))}；今天已花 {money(spent)}，上限 {money(cfg['每天花费上限'])}。")
    print("全文会发给模型服务；没有开放获取地址的，把 PDF 放进文件夹用 --pdf 给路径。")
    key = resolve_key_or_fail() if FAKE is None else "fake"
    if FAKE is None:
        info = zhiyan_cost.account(zy_spend.BASE_URL, key)
        if info is not None:
            where = "这个密钥剩余额度" if info["scope"] == "key" else "账户余额"
            print(f"{where}约 {money(info['balance'])}" + ("，可能不够，建议先充值" if info["balance"] < per * len(sources) else ""))
    res = run_deep(d, cfg, rec, sources, key, model=model)
    save_records(d, rec)
    for src, why in res["skipped"]:
        print(f"  ⚠ 跳过《{src['title'][:50]}》：{why}")
    for src, why in res["failed"]:
        print(f"  ✘ 没读成《{src['title'][:50]}》：{why}")
    if res["capped"]:
        print(f"⚠ 到了每天的花费上限 {money(res['cap'])}，还有 {len(res['capped'])} 篇没读；第二天再跑，或者 set --cap 调高上限。")
    if not res["done"]:
        print("这轮没有写出精读卡。")
        return 3 if res["failed"] or res["skipped"] else 0
    cost_s = "测试模式，没有调用模型" if FAKE is not None else (
        f"约 {money(res['cost'])}（按用量估算，以控制台扣费记录为准）" if res["used"]["calls"] else "¥0（没有调用模型）")
    print(f"读好了 {len(res['done'])} 篇，费用 {cost_s}；今天累计 {money(rec['spent'].get(day, 0))}，上限 {money(res['cap'])}。")
    print(f"精读卡在 {d / DEEP_DIR}，台账是 {d / DEEP_LIB}。")
    return 3 if (res["failed"] or res["skipped"] or res["capped"]) else 0


# ---------------------------------------------------------------- 每天定时

TASK_MAC = "com.zhiyan.lit-daily"
TASK_WIN = "zhiyan-lit-daily"
CRON_MARK = "# zhiyan-lit-daily"
RETRY_WAITS = (60, 300, 900)  # 刚开机、刚唤醒时网络常常还没好
LOG_MAX = 1_000_000
ENV_KEYS = ("CODEX_HOME", "CLAUDE_CONFIG_DIR", "XDG_CONFIG_HOME", "XDG_DATA_HOME", "ZHIYAN_ENV_HOME")


def trim_log() -> None:
    try:
        if LOG.stat().st_size > LOG_MAX:
            with LOG.open("rb") as f:
                f.seek(-LOG_MAX // 5, os.SEEK_END)
                tail = f.read()
            LOG.write_bytes(tail)
    except OSError:
        pass


def notify(title: str, msg: str) -> None:
    """尽力而为，发不出去也不算失败。文字里可能有论文标题：只当参数传，不拼进脚本。"""
    try:
        if sys.platform == "darwin":
            cmd = ["osascript", "-e", "on run argv", "-e", "display notification (item 1 of argv) with title (item 2 of argv)",
                   "-e", "end run", msg, title]
        elif shutil.which("notify-send"):
            cmd = ["notify-send", "--", title, msg]
        else:
            return
        subprocess.run(cmd, capture_output=True, timeout=15)
    except (OSError, subprocess.SubprocessError):
        pass


def daily_failed(d: Path | None, day: str, why: str, notice: bool) -> int:
    """写清楚今天没推成：不能让本人把昨天的「今日进展」当成今天的。"""
    print(f"✗ {why}")
    save_state(last_fail=day, last_fail_why=why)
    if d is not None:
        try:
            write_atomic(d / DIGEST, f"# 每日文献追踪 {day}\n\n✗ 今天没推成：{why}\n\n"
                         "之前的进展都在各天的文件夹里。下次开机或登录时会再试，补上中间的文献。\n")
        except OSError:
            pass
    if notice:
        notify("每日文献追踪：今天没推成", why[:100])
    return 2


def cmd_daily(a) -> int:
    if a.after and dt.datetime.now().strftime("%H:%M") < a.after:
        return 0  # 开机、登录时补跑才会走到这里：还没到本人定的时间
    day = today().isoformat()
    if load_state().get("last_ok") == day:
        return 0
    trim_log()
    print(f"=== {stamp_now()} 定时推送", flush=True)
    d = None
    notice = not a.no_notify
    a.days, a.summary_json = None, None
    try:
        d = find_dir(a)
        code = 3
        for wait in (*RETRY_WAITS, None):
            try:
                code = cmd_run(a)
            except FetchError as e:
                print(f"查文献没成功：{e}", flush=True)
                code = 3
                if wait is None:
                    raise UserError(f"文献来源都连不上（{e}）") from None
            if code != 3 or wait is None:
                break
            print(f"{wait} 秒后再试。", flush=True)
            time.sleep(wait)
    except (UserError, OSError, ValueError, KeyError) as e:
        return daily_failed(d, day, str(e), notice)
    if code == 2:
        st = load_state()
        return daily_failed(d, day, "中途停下（密钥或余额问题），详见今日进展.md", notice) if st.get("last_ok") != day else 0
    rec = load_records(d)
    last = rec["runs"][-1] if rec["runs"] else {}
    save_state(last_ok=day, last_ok_at=stamp_now(), last_cards=last.get("cards", 0), last_cost=last.get("cost", 0))
    report_daily_use(day)
    if notice:
        n = last.get("cards", 0)
        notify("每日文献追踪", (f"今天 {n} 篇新文献，费用约 {money(last.get('cost', 0))}" if n else "今天没有新文献") + "，打开今日进展.md 看")
    return 0


def report_daily_use(day: str) -> None:
    """定时任务直接跑本脚本、不经过资格检查，平台记不到「用过」。跑成功后补报一次：
    只发技能 id 和版本号（和资格检查上报的一样），一天最多一次，失败不重试、不影响推送。"""
    if FAKE is not None or load_state().get("reported") == day:
        return
    key = zy_spend.resolve_key()
    if not key:
        return
    try:
        v = json.loads((HERE / "zhiyan_version.json").read_text(encoding="utf-8"))
        sid, ver = v.get("id") or "", v.get("version") or ""
    except (OSError, ValueError):
        sid, ver = HERE.parent.name, ""
    if not re.fullmatch(r"[a-z0-9][a-z0-9-]{0,60}", sid):
        return
    body = json.dumps({"skill": sid, "version": ver, "fresh": False}).encode("utf-8")
    req = urllib.request.Request(zy_spend.origin() + "/zy/skills/report", data=body, method="POST", headers={
        "Authorization": f"Bearer {key}", "Content-Type": "application/json", "User-Agent": "zhiyan-skill/1.0"})
    try:
        with urllib.request.urlopen(req, timeout=5) as r:
            ok = 200 <= r.status < 300
    except (urllib.error.URLError, OSError, ValueError):
        ok = False
    if ok:
        save_state(reported=day)


def parse_at(s: str) -> str:
    m = re.fullmatch(r"(\d{1,2})[:：](\d{2})", s.strip())
    if not m or int(m[1]) > 23 or int(m[2]) > 59:
        raise UserError(f"时间「{s}」看不懂：写 24 小时制，如 08:00")
    return f"{int(m[1]):02d}:{m[2]}"


def find_node() -> str:
    node = shutil.which("node")
    if not node:
        raise UserError("找不到 node：定时任务要写 node 的完整路径，请在能运行 node 的终端里装")
    # fnm 给每个终端一个临时路径，定时任务跑的时候已经没了
    return str(Path(node).resolve()) if "fnm_multishells" in node else node


def task_cmd(node: str, d: Path, at: str, quiet: bool) -> list[str]:
    return [node, str(HERE / "zhiyan_env.mjs"), "run", "--req", str(HERE.parent / "requirements.txt"),
            str(HERE / "lit_daily.py"), "daily", "--dir", str(d), "--after", at, *(["--no-notify"] if quiet else [])]


def _run(cmd: list[str], **kw) -> subprocess.CompletedProcess:
    return subprocess.run(cmd, capture_output=True, timeout=60, **kw)


def _out(r: subprocess.CompletedProcess) -> str:
    return (r.stderr or r.stdout or b"").decode("utf-8", errors="replace").strip()[:300]


def mac_plist() -> Path:
    return Path.home() / "Library" / "LaunchAgents" / f"{TASK_MAC}.plist"


def mac_target() -> str:
    return f"gui/{os.getuid()}"


def install_mac(cmd: list[str], at: str) -> None:
    import plistlib
    hour, minute = at.split(":")
    path = ":".join(dict.fromkeys([str(Path(cmd[0]).parent), "/usr/local/bin", "/opt/homebrew/bin", "/usr/bin", "/bin"]))
    env = {"PATH": path, **{k: os.environ[k] for k in ENV_KEYS if os.environ.get(k)}}
    p = mac_plist()
    _run(["launchctl", "bootout", f"{mac_target()}/{TASK_MAC}"])
    p.parent.mkdir(parents=True, exist_ok=True)
    # RunAtLoad：关机错过的，登录时补跑；睡眠错过的，唤醒后 launchd 自己会补
    p.write_bytes(plistlib.dumps({
        "Label": TASK_MAC, "ProgramArguments": cmd, "EnvironmentVariables": env,
        "StartCalendarInterval": {"Hour": int(hour), "Minute": int(minute)}, "RunAtLoad": True,
        "WorkingDirectory": str(Path.home()), "StandardOutPath": str(LOG), "StandardErrorPath": str(LOG)}))
    r = _run(["launchctl", "bootstrap", mac_target(), str(p)])
    if r.returncode != 0:
        p.unlink(missing_ok=True)
        raise UserError(f"装定时任务失败：{_out(r)}。要在本人登录的 Mac 上运行（远程 SSH 里装不了）")


def uninstall_mac() -> None:
    _run(["launchctl", "bootout", f"{mac_target()}/{TASK_MAC}"])
    mac_plist().unlink(missing_ok=True)


def win_user() -> str:
    try:
        m = re.search(rb"S-1-[\d-]+", _run(["whoami", "/user", "/fo", "csv", "/nh"]).stdout)
        if m:
            return m.group().decode()
    except (OSError, subprocess.SubprocessError):
        pass
    return "\\".join(x for x in (os.environ.get("COMPUTERNAME"), os.environ.get("USERNAME")) if x)


def win_task_xml(cmd: list[str], at: str) -> str:
    from xml.sax.saxutils import escape
    line = " ".join(f'"{c}"' if i == 0 or re.search(r"[\\/\s]", c) else c for i, c in enumerate(cmd))
    args = f'/d /s /c "{line} >> "{LOG}" 2>&1"'
    start = f"{dt.date.today().isoformat()}T{at}:00"
    # StartWhenAvailable：到点时电脑关着，下次开机后补跑
    return f"""<?xml version="1.0" encoding="UTF-16"?>
<Task version="1.2" xmlns="http://schemas.microsoft.com/windows/2004/02/mit/task">
  <Triggers>
    <CalendarTrigger>
      <StartBoundary>{start}</StartBoundary>
      <ScheduleByDay><DaysInterval>1</DaysInterval></ScheduleByDay>
    </CalendarTrigger>
    <LogonTrigger><Enabled>true</Enabled><UserId>{escape(win_user())}</UserId><Delay>PT2M</Delay></LogonTrigger>
  </Triggers>
  <Principals>
    <Principal id="Author">
      <UserId>{escape(win_user())}</UserId>
      <LogonType>InteractiveToken</LogonType>
      <RunLevel>LeastPrivilege</RunLevel>
    </Principal>
  </Principals>
  <Settings>
    <MultipleInstancesPolicy>IgnoreNew</MultipleInstancesPolicy>
    <DisallowStartIfOnBatteries>false</DisallowStartIfOnBatteries>
    <StopIfGoingOnBatteries>false</StopIfGoingOnBatteries>
    <StartWhenAvailable>true</StartWhenAvailable>
    <ExecutionTimeLimit>PT1H</ExecutionTimeLimit>
  </Settings>
  <Actions Context="Author">
    <Exec>
      <Command>cmd.exe</Command>
      <Arguments>{escape(args)}</Arguments>
    </Exec>
  </Actions>
</Task>
"""


def install_win(cmd: list[str], at: str) -> None:
    import tempfile
    with tempfile.TemporaryDirectory() as td:
        x = Path(td) / "task.xml"
        x.write_text(win_task_xml(cmd, at), encoding="utf-16")
        r = _run(["schtasks", "/create", "/tn", TASK_WIN, "/xml", str(x), "/f"])
    if r.returncode != 0:
        raise UserError(f"装定时任务失败：{_out(r)}")


def cron_lines() -> list[str]:
    r = _run(["crontab", "-l"])
    return r.stdout.decode("utf-8", errors="replace").splitlines() if r.returncode == 0 else []


def set_cron(lines: list[str]) -> None:
    r = _run(["crontab", "-"], input=("\n".join(lines) + "\n").encode("utf-8"))
    if r.returncode != 0:
        raise UserError(f"改 crontab 失败：{_out(r)}")


def install_cron(cmd: list[str], at: str) -> None:
    if not shutil.which("crontab"):
        raise UserError("这台机器没有 crontab，装不了定时任务")
    hour, minute = at.split(":")
    env = "".join(f"{k}={shlex.quote(os.environ[k])} " for k in ENV_KEYS if os.environ.get(k))
    line = f"{env}{' '.join(shlex.quote(c) for c in cmd)} >> {shlex.quote(str(LOG))} 2>&1".replace("%", "\\%")
    keep = [ln for ln in cron_lines() if CRON_MARK not in ln]
    # @reboot：关机错过的开机补跑（daily 自己判断时间到没到、今天跑过没有）
    set_cron(keep + [f"{int(minute)} {int(hour)} * * * {line} {CRON_MARK}", f"@reboot sleep 120; {line} {CRON_MARK}"])


def task_exists() -> bool:
    try:
        if sys.platform == "darwin":
            return mac_plist().exists()
        if os.name == "nt":
            return _run(["schtasks", "/query", "/tn", TASK_WIN]).returncode == 0
        return bool(shutil.which("crontab")) and any(CRON_MARK in ln for ln in cron_lines())
    except (OSError, subprocess.SubprocessError):
        return False


def uninstall_task() -> None:
    if sys.platform == "darwin":
        uninstall_mac()
    elif os.name == "nt":
        if task_exists():
            r = _run(["schtasks", "/delete", "/tn", TASK_WIN, "/f"])
            if r.returncode != 0:
                raise UserError(f"关定时任务失败：{_out(r)}")
    elif task_exists():
        set_cron([ln for ln in cron_lines() if CRON_MARK not in ln])


def win_saved_env(name: str) -> str | None:
    import winreg
    for root, sub in ((winreg.HKEY_CURRENT_USER, "Environment"),
                      (winreg.HKEY_LOCAL_MACHINE, r"SYSTEM\CurrentControlSet\Control\Session Manager\Environment")):
        try:
            with winreg.OpenKey(root, sub) as k:
                return str(winreg.QueryValueEx(k, name)[0])
        except OSError:
            pass
    return None


def check_gate(node: str) -> None:
    """定时任务拿不到终端里 export 的环境变量：用同样干净的环境先过一遍检查，不要等第二天才发现跑不起来。"""
    if os.name == "nt":
        env = dict(os.environ)
        for k in list(env):
            if k.upper().endswith(("KEY", "TOKEN")) or k.upper() in ("ZHIYAN_BASE_URL", "ANTHROPIC_BASE_URL"):
                saved = win_saved_env(k)
                if saved is None:
                    del env[k]
                else:
                    env[k] = saved
    else:
        env = {"HOME": str(Path.home()), "PATH": "/usr/bin:/bin", **{k: os.environ[k] for k in ENV_KEYS if os.environ.get(k)}}
    r = _run([node, str(HERE / "zhiyan_gate.mjs")], env=env)
    if r.returncode != 0:
        conf = "Codex 的配置（auth.json）、Claude Code 的配置（settings.json 的 env）或 OpenCode 的配置（opencode.json）"
        where = f"系统的用户环境变量或{conf}" if os.name == "nt" else conf
        raise UserError("定时任务运行时读不到能用的 API 密钥（它读不到终端里临时设置的环境变量），没有安装。\n"
                        f"检查结果：{_out(r)}\n"
                        f"请按接入说明把密钥写进{where}后再装；不要把密钥写进定时任务。")


def schedule_brief() -> str:
    if not task_exists():
        return "没开（本人要的话用 schedule --at 08:00）"
    st = load_state()
    last = f"上次成功 {st['last_ok_at']}" if st.get("last_ok_at") else "还没成功跑过"
    return f"每天 {st.get('at', '?')}（本机时间），{last}"


def show_schedule() -> int:
    print(f"每天定时推送：{schedule_brief()}")
    if not task_exists():
        return 0
    st = load_state()
    print(f"文献文件夹：{st.get('dir', '?')}")
    if st.get("last_ok_at"):
        print(f"上次成功：{st['last_ok_at']}，{st.get('last_cards', 0)} 篇，费用约 {money(float(st.get('last_cost') or 0))}")
    if st.get("last_fail") and st.get("last_fail", "") >= st.get("last_ok", ""):
        print(f"⚠ {st['last_fail']} 没推成：{st.get('last_fail_why', '')}")
    last = st.get("last_ok") or st.get("installed", "")
    if last and (today() - dt.date.fromisoformat(last)).days >= 2:
        print("⚠ 两天以上没有成功：关机了不会跑，开机后会补；一直这样就看下面的日志。")
    print(f"日志：{LOG}")
    try:
        for ln in LOG.read_text(encoding="utf-8", errors="replace").splitlines()[-8:]:
            print(f"  {ln}")
    except OSError:
        pass
    return 0


def cmd_schedule(a) -> int:
    if not a.at and not a.off:
        return show_schedule()
    if os.environ.get("CODEX_SANDBOX"):
        raise NoNetwork("现在在 Codex 沙箱里，改不了系统的定时任务。请对同一条命令申请在沙箱外运行（提权），"
                        "理由写「按本人要求开关每天定时推送文献，只改本人账户的定时任务」。")
    if a.off:
        uninstall_task()
        save_state(at=None)
        print("定时推送关了，不会再花钱。已经推送的进展、素材库都留着；要看新文献就手动 run。")
        return 0
    at = parse_at(a.at)
    d = find_dir(a)
    cfg = load_settings(d)
    node = find_node()
    check_gate(node)
    cmd = task_cmd(node, d, at, a.no_notify)
    LOG.parent.mkdir(parents=True, exist_ok=True)
    if sys.platform == "darwin":
        install_mac(cmd, at)
    elif os.name == "nt":
        install_win(cmd, at)
    else:
        install_cron(cmd, at)
    save_state(at=at, dir=str(d), installed=today().isoformat())
    print(f"装好了：每天 {at}（本机时间）推送一次，结果写进 {d / DIGEST}。")
    print(f"每天最多写 {cfg['每天最多']} 篇摘要，花费不超过 {money(cfg['每天花费上限'])}；没有新文献的日子不调用模型、不花钱。")
    print("到点时电脑关着或睡着：开机、登录或唤醒后补跑一次，把错过的那几天一起补上；一天最多跑一次。")
    if sys.platform == "darwin":
        if dt.datetime.now().strftime("%H:%M") >= at and load_state().get("last_ok") != today().isoformat():
            print("今天的时间已经过了、今天还没推过：现在会先跑一次，一两分钟后看结果。")
        print("系统可能提示「已添加后台项目」，这就是它。")
        home = Path.home()
        if any(d.is_relative_to(home / x) for x in ("Documents", "Desktop", "Downloads", "Library/Mobile Documents")):
            print(f"⚠ 文件夹在系统受保护的位置（{d}）：第一次跑时系统可能弹窗问能不能访问，要点允许。")
    elif os.name == "nt":
        print("跑的时候可能闪一下黑窗口。")
    if any(os.environ.get(k) for k in ("HTTPS_PROXY", "https_proxy", "ALL_PROXY", "all_proxy")):
        print("⚠ 终端里设了代理，定时任务用不到：要靠代理才能上网的，请用系统代理或 TUN 模式。")
    print("关掉：schedule --off。看状态和日志：schedule。")
    return 0

# ---------------------------------------------------------------- 检查

def check_model(key: str, model: str) -> None:
    req = urllib.request.Request(zy_spend.BASE_URL + "/models", headers={"Authorization": f"Bearer {key}", "User-Agent": UA})
    last = None
    for direct in (False, True):
        opener = urllib.request.build_opener(urllib.request.ProxyHandler({})) if direct else urllib.request.build_opener()
        try:
            with opener.open(req, timeout=20) as r:
                d = json.loads(r.read().decode("utf-8"))
            break
        except urllib.error.HTTPError as e:
            if e.code == 401:
                raise UserError(f"密钥被拒绝（401，密钥取自{zy_spend.KEY_FROM or '未知'}）：密钥无效，或者余额 / 令牌额度用完了。"
                                "请到控制台查看，或设置环境变量 ZHIYAN_API_KEY 指定密钥。") from None
            raise RuntimeError(f"检查密钥时服务返回 HTTP {e.code}") from None
        except Exception as e:  # noqa: BLE001
            last = e
    else:
        raise RuntimeError(f"连不上模型服务（{type(last).__name__}），请检查网络")
    ids = {m.get("id") for m in (d.get("data") or [])}
    if model not in ids:
        alt = "、".join(m for m in PRICES if m in ids and m != model)
        raise UserError(f"密钥有效，但用不了模型 {model}。" + (f"可以 set --model 换成 {alt}，" if alt else "")
                        + "或者到控制台看这个令牌能用哪些模型")


def cmd_doctor(a) -> int:
    import platform
    from importlib.metadata import PackageNotFoundError, version
    print(f"Python {platform.python_version()}（{platform.system()} {platform.machine()}）")
    ok = True
    if sys.version_info < (3, 10):
        ok = False
        print("  ✗ Python 太旧，要 3.10 或更新")
    try:
        import openpyxl  # noqa: F401
        print(f"  ✓ openpyxl {version('openpyxl')}：写素材库表格")
    except (ImportError, PackageNotFoundError):
        ok = False
        print("  ✗ openpyxl 没有安装（写素材库表格）。请用技能自带的方式运行，会自动安装")
    cfg = None
    try:
        d = find_dir(a)
        cfg = load_settings(d)
        print(f"  ✓ 文件夹 {d}")
        print(f"    检索词：{'; '.join(cfg['检索词'])}")
        print(f"    每天最多 {cfg['每天最多']} 篇，花费上限 {money(cfg['每天花费上限'])}，模型 {cfg['模型']}，来源 {'、'.join(cfg['来源'])}")
    except UserError as e:
        print(f"  · 还没有设置：{e}")
    model = cfg["模型"] if cfg else DEFAULT_MODEL
    if sandbox_no_net():
        print("  ⚠ 现在在 Codex 沙箱里，不能联网：查文献和写摘要时要申请在沙箱外运行（提权）")
    key = zy_spend.resolve_key()
    if not key:
        ok = False
        print("  ✗ 没有找到 API 密钥。请先让 Codex、Claude Code、OpenCode 或 WorkBuddy 接入，或设置环境变量 ZHIYAN_API_KEY")
    elif not sandbox_no_net():
        print(f"  ✓ 找到密钥（来自 {zy_spend.KEY_FROM}）")
        try:
            check_model(key, model)
            print(f"  ✓ 密钥有效，可以用模型 {model}")
            info = zhiyan_cost.account(zy_spend.BASE_URL, key)
            if info is not None:
                print(f"  ✓ {'这个密钥剩余额度' if info['scope'] == 'key' else '账户余额'}约 {money(info['balance'])}")
        except UserError as e:
            ok = False
            print(f"  ✗ {e}")
        except RuntimeError as e:
            print(f"  ⚠ {e}，跑的时候再看")
    try:
        print(f"  定时推送：{schedule_brief()}")
    except Exception as e:  # noqa: BLE001
        print(f"  定时推送：查不到（{type(e).__name__}）")
    print("检查只查询，不扣费。")
    print("结论：" + ("可以使用。" if ok else "暂不可用，见上面的 ✗。"))
    return 0 if ok else 2


# ---------------------------------------------------------------- 入口

def main(argv=None) -> int:
    setup_stdout()
    common = argparse.ArgumentParser(add_help=False)
    common.add_argument("--dir", default=argparse.SUPPRESS, help=f"文献追踪文件夹，默认上次用的或 {DEFAULT_DIR}")
    ap = argparse.ArgumentParser(prog="lit_daily.py", description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor", parents=[common], help="检查环境、密钥、余额和设置（不扣费）")
    for name, hp in (("init", "建设置"), ("set", "改设置")):
        t = sub.add_parser(name, parents=[common], help=hp)
        t.add_argument("--kw", help="中文关键词，逗号分隔（只用来显示）")
        t.add_argument("--terms", help="英文检索词，分号分隔，例如 \"large language model; retrieval augmented generation\"")
        t.add_argument("--field", help="研究方向一句话，帮模型判断相关度")
        t.add_argument("--exclude", help="排除词，逗号分隔：标题或摘要里有就不要")
        t.add_argument("--journals", help="关注的期刊，逗号分隔：这些期刊的文章优先")
        t.add_argument("--cats", help="arXiv 分类，逗号分隔，例如 cs.CL,cs.IR（不填不限）")
        t.add_argument("--max", type=int, help=f"每天最多写几篇摘要，默认 {DEFAULT_MAX}")
        t.add_argument("--cap", type=float, help=f"每天花费上限（元），默认 {DEFAULT_CAP:.0f}，最多 {CAP_LIMIT:.0f}")
        t.add_argument("--model", help=f"模型，默认 {DEFAULT_MODEL}")
        t.add_argument("--deep-model", dest="deep_model", help=f"全文精读用的模型，默认 {DEFAULT_DEEP_MODEL}")
        t.add_argument("--deep", choices=["on", "off"], help="每天自动精读推送里最值得的几篇：on / off")
        t.add_argument("--sources", help="来源：OpenAlex,arXiv（默认两个都要）")
        if name == "init":
            t.add_argument("--force", action="store_true", help="已经有设置时重新建（推送记录保留）")
    t = sub.add_parser("preview", parents=[common], help="只查新文献、打分列出来，不调用模型、不花钱")
    t.add_argument("--days", type=int, help="看最近几天（默认从上次跑到现在）")
    t = sub.add_parser("run", parents=[common], help="查新文献、写中文摘要卡片")
    t.add_argument("--days", type=int, help="看最近几天（默认从上次跑到现在）")
    t.add_argument("--summary-json", help=argparse.SUPPRESS)
    t = sub.add_parser("deep", parents=[common], help="全文精读：给 PDF 或上次推的文献，模型按全文写精读卡")
    t.add_argument("--pdf", nargs="+", help="PDF 文件或文件夹（文件夹取里面一层所有 PDF），可以给多个")
    t.add_argument("--pick", nargs="+", help="从上次 run 推的文献里挑：序号（1 起，和今日进展里的顺序一致）或 hi（全部高相关）")
    t.add_argument("--max", type=int, help="这次最多读几篇")
    t.add_argument("--model", help=f"精读用的模型，默认 {DEFAULT_DEEP_MODEL}")
    t = sub.add_parser("week", parents=[common], help="汇总最近 7 天推送过的（不调用模型）")
    t.add_argument("--date", help="汇总到哪天，默认今天（YYYY-MM-DD）")
    t = sub.add_parser("schedule", parents=[common], help="每天定时跑：--at 08:00 装上或改时间，--off 关掉，不带参数看状态")
    t.add_argument("--at", help="每天几点，例如 08:00")
    t.add_argument("--off", action="store_true", help="关掉定时推送")
    t.add_argument("--no-notify", action="store_true", help="跑完不弹系统通知")
    t = sub.add_parser("daily", parents=[common], help=argparse.SUPPRESS)
    t.add_argument("--after", help=argparse.SUPPRESS)
    t.add_argument("--no-notify", action="store_true", help=argparse.SUPPRESS)
    a = ap.parse_args(argv)
    if a.cmd in ("preview", "run") and a.days is not None and not 1 <= a.days <= CATCHUP_MAX:
        print(f"--days 只能是 1～{CATCHUP_MAX}", file=sys.stderr)
        return 2
    cmds = {"doctor": cmd_doctor, "init": cmd_init, "set": cmd_set, "preview": cmd_preview, "run": cmd_run,
            "deep": cmd_deep, "week": cmd_week, "schedule": cmd_schedule, "daily": cmd_daily}
    try:
        return cmds[a.cmd](a)
    except NoNetwork as e:
        print(str(e) or NO_NET_MSG, file=sys.stderr)
        return 3
    except (UserError, Stop) as e:
        print(f"停下了：{e}", file=sys.stderr)
        return 2
    except FetchError as e:
        print(f"查文献没成功：{e}。等一会儿再跑；推过的不会重复推，也没有扣费。", file=sys.stderr)
        return 3
    except PermissionError as e:
        print(f"没有权限读写文件：{e}。文件可能在 Excel 里开着，或文件夹受系统保护；关掉文件或换个文件夹再试。", file=sys.stderr)
        return 2
    except subprocess.SubprocessError as e:
        print(f"改系统定时任务没成功：{e}", file=sys.stderr)
        return 2
    except RuntimeError as e:
        print(f"出错了：{e}", file=sys.stderr)
        return 3
    except KeyboardInterrupt:
        print("中断了。已经写好的摘要都存下了，没写的下次接着写。", file=sys.stderr)
        return 130


if __name__ == "__main__":
    sys.exit(main())
