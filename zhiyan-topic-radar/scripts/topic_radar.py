#!/usr/bin/env python3
"""zhiyan-topic-radar：选题雷达（纯标准库）。

子命令：
  doctor                         检查 IP 档案、信源配置
  init [--preset 预设,...]        建「选题雷达/信源.json」
  add "地址" ["地址"...] [--name 名称]  试抓一次 RSS（或 arxiv:分类、openalex），能读才加进信源
  fetch [--days N] [--top N]     抓近几天的动态，去重、打分，写「选题雷达/候选-日期.md」
  pick R03 [R07 ...] --title "选题" [--platform]   把选中的候选建成内容包（brief.md、素材/、draft.md 骨架）
  schedule [--at 08:30 | --off]  每天定时抓取：装上、改时间、关掉；不带参数看状态
  daily                          定时任务跑的：今天没抓过才抓，写「选题雷达/今日选题.md」，只有之前没列过的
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
import threading
import time
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor
from email.utils import parsedate_to_datetime
from pathlib import Path
from xml.etree import ElementTree as ET

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import zy_check as ck  # noqa: E402
import zy_media as zm  # noqa: E402

UA = "Mozilla/5.0 (compatible; zhiyan-topic-radar/1.0 (https://hopkit.ai))"
RADAR_DIR = "选题雷达"
CONFIG = "信源.json"
SRC_DIR = ck.SRC_DIR
CST = dt.timezone(dt.timedelta(hours=8))
MAX_BYTES = 8_000_000
AIHOT = "https://aihot.news/api/v1"
OPENALEX = "https://api.openalex.org/works"
OPENALEX_WIDEN = (30, 90, 180)  # 近期太少时依次放宽：冷门方向两周可能一篇都没有
OPENALEX_MIN = 5
OPENALEX_TRIES = 3
OPENALEX_WAIT_MAX = 30
NO_NET_MSG = ("现在在 Codex 沙箱里，不能联网，什么都没抓到。请马上对同一条命令申请在沙箱外运行（提权），"
              "理由写「要联网读取信源（下载公开的 RSS、论文列表和选中的文章网页，查论文时会把关键词发给 OpenAlex，不上传别的内容）」："
              "Codex 会弹出确认，本人点同意就行，不用先停下来用文字问。不要拿以前的候选文件代替：那是旧的。")


def _news(name: str, url: str) -> dict:
    return {"名称": name, "类型": "rss", "地址": url, "只留命中": True}


PRESETS: dict[str, list[dict]] = {
    "学术动态": [
        {"名称": "论文检索（OpenAlex）", "类型": "openalex"},
    ],
    # 综合新闻什么都有：只留命中关键词的。这几个都在国内直连实测过，要带日期（新华网的 RSS 没日期，还混着旧闻）
    "中文新闻": [
        _news("中新网 国内", "https://www.chinanews.com.cn/rss/china.xml"),
        _news("中新网 社会", "https://www.chinanews.com.cn/rss/society.xml"),
        _news("中新网 财经", "https://www.chinanews.com.cn/rss/finance.xml"),
        _news("中新网 教育", "https://www.chinanews.com.cn/rss/edu.xml"),
        _news("中新网 健康", "https://www.chinanews.com.cn/rss/health.xml"),
        _news("中新网 文化", "https://www.chinanews.com.cn/rss/culture.xml"),
        _news("36氪", "https://www.36kr.com/feed"),
        _news("IT之家", "https://www.ithome.com/rss/"),
    ],
    "AI热点": [
        {"名称": "AIHOT AI 日报", "类型": "aihot"},
        {"名称": "量子位", "类型": "rss", "地址": "https://www.qbitai.com/feed"},
    ],
    "AI论文": [
        {"名称": "arXiv AI / NLP / ML", "类型": "arxiv", "查询": "cat:cs.CL OR cat:cs.AI OR cat:cs.LG", "条数": 100},
    ],
    "科研综合": [
        {"名称": "Nature", "类型": "rss", "地址": "https://www.nature.com/nature.rss"},
        {"名称": "Science 新闻", "类型": "rss", "地址": "https://www.science.org/rss/news_current.xml"},
    ],
    "科研生涯": [
        {"名称": "Nature Careers", "类型": "rss", "地址": "https://www.nature.com/subjects/careers.rss", "天数": 14},
    ],
    "科技数码": [
        {"名称": "少数派", "类型": "rss", "地址": "https://sspai.com/feed"},
        {"名称": "IT之家", "类型": "rss", "地址": "https://www.ithome.com/rss/"},
    ],
    # 行业预设：2026-11-02 关掉代理在国内直连实测过，都带日期、近几天有更新。FT中文网、经济学人、BBC 中文直连打不开，
    # 法院网、法制网、检察院、丁香园、医脉通没有能用的 RSS，都没放
    "财经": [
        {"名称": "中新网 财经", "类型": "rss", "地址": "https://www.chinanews.com.cn/rss/finance.xml"},
        {"名称": "经济观察网", "类型": "rss", "地址": "https://www.eeo.com.cn/rss.xml"},
        _news("36氪", "https://www.36kr.com/feed"),
        {"名称": "Nature 经济学", "类型": "rss", "地址": "https://www.nature.com/subjects/economics.rss", "天数": 14},
    ],
    "医疗": [
        {"名称": "中新网 健康", "类型": "rss", "地址": "https://www.chinanews.com.cn/rss/health.xml"},
        {"名称": "NEJM", "类型": "rss", "地址": "https://www.nejm.org/action/showFeed?type=etoc&feed=rss&jc=nejm", "天数": 10},
        {"名称": "The Lancet", "类型": "rss", "地址": "https://www.thelancet.com/rssfeed/lancet_current.xml", "天数": 10},
        {"名称": "JAMA 在线优先", "类型": "rss", "地址": "https://jamanetwork.com/rss/site_3/onlineFirst_67.xml", "天数": 10},
        {"名称": "Nature Medicine", "类型": "rss", "地址": "https://www.nature.com/nm.rss", "天数": 14},
        {"名称": "STAT 医药新闻", "类型": "rss", "地址": "https://www.statnews.com/feed/"},
    ],
    "法律": [
        {"名称": "中新网 法治", "类型": "rss", "地址": "https://www.chinanews.com.cn/rss/fz.xml"},
        _news("中新网 国内", "https://www.chinanews.com.cn/rss/china.xml"),
        _news("中新网 社会", "https://www.chinanews.com.cn/rss/society.xml"),
        {"名称": "Nature 法律", "类型": "rss", "地址": "https://www.nature.com/subjects/law.rss", "天数": 14},
    ],
    "教育": [
        {"名称": "中新网 教育", "类型": "rss", "地址": "https://www.chinanews.com.cn/rss/edu.xml"},
        {"名称": "EdSurge 教育科技", "类型": "rss", "地址": "https://www.edsurge.com/articles_rss", "天数": 10},
        {"名称": "The 74 基础教育", "类型": "rss", "地址": "https://www.the74million.org/feed/"},
        {"名称": "Nature 教育", "类型": "rss", "地址": "https://www.nature.com/subjects/education.rss", "天数": 14},
    ],
    "互联网": [
        {"名称": "36氪", "类型": "rss", "地址": "https://www.36kr.com/feed"},
        {"名称": "钛媒体", "类型": "rss", "地址": "https://www.tmtpost.com/rss.xml"},
        {"名称": "人人都是产品经理", "类型": "rss", "地址": "https://www.woshipm.com/feed"},
        {"名称": "雷峰网", "类型": "rss", "地址": "https://www.leiphone.com/feed"},
        {"名称": "199IT 数据报告", "类型": "rss", "地址": "https://www.199it.com/feed"},
    ],
}
DEFAULT_PRESETS = ["学术动态", "中文新闻"]


def sandbox_no_net() -> bool:
    """在 Codex 沙箱里、沙箱不让联网。提权到沙箱外运行的命令仍带着 CODEX_SANDBOX_NETWORK_DISABLED，
    但没有 CODEX_SANDBOX，那时是能联网的，不能拦。"""
    return bool(os.environ.get("CODEX_SANDBOX") and os.environ.get("CODEX_SANDBOX_NETWORK_DISABLED"))


class FetchError(Exception):
    retry_after: int | None = None  # 网站要求等几秒（HTTP 429 的 Retry-After）


class NoNetwork(Exception):
    pass


def setup_stdout() -> None:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass


def now() -> dt.datetime:
    return dt.datetime.now(CST)


# ---------------------------------------------------------------- 联网

def _why(e: BaseException) -> str:
    s = str(getattr(e, "reason", e))
    if isinstance(e, TimeoutError) or "timed out" in s:
        return "超时"
    if "CERTIFICATE" in s.upper():
        return "证书校验失败（多半是网络不稳或代理、杀毒软件拦了加密连接；过一会再试，或换个网络）"
    if "nodename" in s or "getaddrinfo" in s or "Name or service" in s:
        return "连不上（域名解析失败）"
    if "refused" in s.lower():
        return "连不上（被拒绝）"
    return f"连不上（{s[:60]}）"


def http_get(url: str, timeout: int = 25) -> tuple[bytes, str]:
    """返回（内容，Content-Type）。系统代理不通时再试一次直连。"""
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
                    raise FetchError("内容太大（超过 8 MB），不像是 RSS")
                if (r.headers.get("Content-Encoding") or "").lower() == "gzip":
                    data = gzip.decompress(data)
                return data, r.headers.get("Content-Type") or ""
        except urllib.error.HTTPError as e:
            hint = {403: "，网站拒绝程序访问（有的期刊网站要真人点开）", 404: "，地址不对或已失效",
                    410: "，这个 RSS 已停用", 429: "，访问太频繁，过一会再试"}.get(e.code, "")
            err = FetchError(f"HTTP {e.code}{hint}")
            ra = (e.headers.get("Retry-After") or "").strip()
            err.retry_after = int(ra) if ra.isdigit() else None
            raise err from None
        except (urllib.error.URLError, TimeoutError, OSError) as e:
            last = e
    raise FetchError(_why(last)) from None


def curl_get(url: str, timeout: int = 25) -> tuple[bytes, str] | None:
    """有的网站（如 nature.com）把 Python 当机器人，给一张「请开启 JavaScript」的网页；
    系统自带的 curl（macOS、Windows 10 以上都有）不会被拦。没有 curl 或也失败时返回 None。"""
    import shutil
    import subprocess
    exe = shutil.which("curl")
    if not exe:
        return None
    # Windows 自带的 curl 有的没编进 zlib，不认 --compressed（退出码 2 或 4）：去掉再试一次
    for extra in (["--compressed"], []):
        try:
            r = subprocess.run([exe, "-sL", *extra, "--max-time", str(timeout), "-A", UA,
                                "-w", "\n%{content_type}", url], capture_output=True, timeout=timeout + 5)
        except (OSError, subprocess.SubprocessError):
            return None
        if r.returncode not in (2, 4):
            break
    if r.returncode != 0 or not r.stdout:
        return None
    body, _, ctype = r.stdout.rpartition(b"\n")
    return body, ctype.decode("latin-1")


def looks_html(data: bytes) -> bool:
    return data[:600].lstrip().lower().startswith((b"<!doctype html", b"<html"))


def get_feed(url: str, timeout: int = 25) -> list[dict]:
    data, _ = http_get(url, timeout)
    if looks_html(data):
        alt = curl_get(url, timeout)
        if alt and not looks_html(alt[0]):
            data = alt[0]
    return parse_feed(data)


def decode(data: bytes, ctype: str = "") -> str:
    m = re.search(r"charset=([\w-]+)", ctype, re.I) or re.search(rb'<meta[^>]+charset=["\']?([\w-]+)', data[:3000], re.I)
    encs = []
    if m:
        cs = m.group(1)
        encs.append(cs.decode() if isinstance(cs, bytes) else cs)
    encs += ["utf-8", "gb18030"]
    for enc in encs:
        try:
            return data.decode(enc)
        except (UnicodeDecodeError, LookupError):
            continue
    return data.decode("utf-8", errors="replace")


# ---------------------------------------------------------------- 解析

def clean(s: str | None, limit: int = 0) -> str:
    if not s:
        return ""
    s = re.sub(r"<(script|style)\b.*?</\1>", "", s, flags=re.S | re.I)
    s = html.unescape(re.sub(r"<[^>]+>", " ", s)).replace("\xa0", " ")
    s = re.sub(r"\s+", " ", s).strip()
    if limit and len(s) > limit:
        s = s[:limit].rstrip() + "…"
    return s


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


def _xml_root(data: bytes) -> ET.Element:
    try:
        return ET.fromstring(data)
    except ET.ParseError:
        pass
    # 有的 RSS 直接用了 HTML 实体（&nbsp; 之类），XML 不认
    text = decode(data)
    text = re.sub(r"^<\?xml[^>]*\?>", "", text.lstrip("﻿").lstrip())
    keep = {"amp", "lt", "gt", "quot", "apos"}

    def fix(m: re.Match) -> str:
        name = m.group(1)
        if name in keep or name.startswith("#"):
            return m.group(0)
        u = html.unescape(m.group(0))
        return u if u != m.group(0) else "&amp;" + name + ";"
    text = re.sub(r"&(#?\w+);", fix, text)
    text = re.sub(r"&(?!#?\w+;)", "&amp;", text)
    try:
        return ET.fromstring(text.encode("utf-8"))
    except ET.ParseError as e:
        raise FetchError(f"读不懂这个 RSS（{e}）") from None


def parse_date(s: str | None) -> dt.datetime | None:
    s = (s or "").strip()
    if not s:
        return None
    try:
        d = parsedate_to_datetime(s)
    except (TypeError, ValueError, IndexError):
        d = None
    if d is None:
        try:
            d = dt.datetime.fromisoformat(s.replace("Z", "+00:00"))
        except ValueError:
            m = re.match(r"(\d{4})-(\d{2})-(\d{2})", s)
            if not m:
                return None
            d = dt.datetime(int(m[1]), int(m[2]), int(m[3]))
    if d.tzinfo is None:
        d = d.replace(tzinfo=CST)
    return d.astimezone(CST)


def feed_title(data: bytes) -> str:
    """频道名，加信源时当默认名称。"""
    try:
        root = _xml_root(data)
    except FetchError:
        return ""
    for el in root.iter():
        if _local(el.tag) in ("channel", "feed"):
            for c in el:
                if _local(c.tag) == "title":
                    t = clean("".join(c.itertext()))
                    t = re.sub(r"^(ScienceDirect Publication|Wiley|tandf|AAAS)\s*[:：]\s*", "", t)
                    t = re.sub(r"\s*[:：\-–|]?\s*(Table of Contents|Current Issue|Latest Issue|Most Recent|"
                               r"Advance Articles|Early View|ASAP)\s*$", "", t, flags=re.I).strip()
                    if t.lower() in ("latest results", "search results", "rss", "feed", "articles"):
                        return ""  # 太笼统，用域名
                    if len(t) > 50 and re.search(r"[:：]", t):
                        t = re.split(r"\s*[:：]\s*", t)[0]
                    return t if len(t) <= 50 else t[:50].rsplit(" ", 1)[0] + "…"
    return ""


def parse_feed(data: bytes) -> list[dict]:
    if looks_html(data):
        raise FetchError("这是网页，不是 RSS")
    root = _xml_root(data)
    out = []
    for el in root.iter():
        if _local(el.tag) not in ("item", "entry"):
            continue
        f: dict[str, str] = {}
        link = ""
        for c in el:
            name = _local(c.tag)
            if name == "link":
                href = c.get("href")
                if href and c.get("rel", "alternate") == "alternate" and not link:
                    link = href
                elif (c.text or "").strip() and not link:
                    link = c.text.strip()
                continue
            txt = "".join(c.itertext()).strip()
            if txt and name not in f:
                f[name] = txt
        link = link or el.get("{http://www.w3.org/1999/02/22-rdf-syntax-ns#}about") or f.get("guid", "")
        title = clean(f.get("title"))
        if not title:
            continue
        summary = clean(f.get("description") or f.get("summary") or f.get("encoded") or f.get("content") or "")
        summary = re.sub(r"^arXiv:\S+\s+Announce Type:\s*\S+\s*Abstract:\s*", "", summary)
        date = parse_date(f.get("pubDate") or f.get("published") or f.get("updated") or f.get("date")
                          or f.get("publicationDate") or f.get("issued"))
        out.append({"title": title, "summary": summary, "url": link.strip(), "date": date})
    if not out and _local(root.tag) not in ("rss", "feed", "RDF"):
        raise FetchError("这不是 RSS")
    return out


# ---------------------------------------------------------------- 信源

_arxiv_lock = threading.Lock()
_arxiv_last = [0.0]


def fetch_rss(src: dict) -> list[dict]:
    url = src.get("地址") or ""
    if not url.startswith(("http://", "https://")):
        raise FetchError("「地址」要以 http:// 或 https:// 开头")
    return get_feed(url)


def fetch_arxiv(src: dict) -> list[dict]:
    q = (src.get("查询") or "").strip()
    if not q:
        raise FetchError("arxiv 信源要写「查询」，如 cat:cs.CL")
    n = max(10, min(int(src.get("条数") or 100), 200))
    url = ("https://export.arxiv.org/api/query?" + urllib.parse.urlencode(
        {"search_query": q, "sortBy": "submittedDate", "sortOrder": "descending", "max_results": n}))
    with _arxiv_lock:  # arXiv 要求两次请求间隔 3 秒
        wait = 3 - (time.time() - _arxiv_last[0])
        if wait > 0:
            time.sleep(wait)
        try:
            data, _ = http_get(url, timeout=40)
        finally:
            _arxiv_last[0] = time.time()
    items = parse_feed(data)
    for it in items:
        it["url"] = norm_arxiv(it["url"])
    return items


def norm_arxiv(u: str) -> str:
    m = re.search(r"arxiv\.org/(?:abs|pdf)/([^\s?#]+?)(?:v\d+)?(?:\.pdf)?$", u)
    return f"https://arxiv.org/abs/{m.group(1)}" if m else u


def _openalex_terms(src: dict, kws: list[str]) -> list[str]:
    raw = src.get("词") or kws
    if isinstance(raw, str):
        raw = re.split(r"[,，、;；\n]", raw)
    # 逗号、竖线、引号是 OpenAlex 过滤语法里的符号，留着查询会坏
    terms = [re.sub(r'[,|"]', " ", t).strip() for t in raw if isinstance(t, str)]
    return list(dict.fromkeys(t for t in terms if t))[:30]


def _openalex_abstract(inv: dict | None) -> str:
    """OpenAlex 的摘要是「词 → 位置」的倒排表，拼回原文。"""
    pos = {i: w for w, idx in (inv or {}).items() for i in idx}
    return " ".join(pos[i] for i in sorted(pos))


def _openalex_items(data: bytes) -> list[dict]:
    try:
        rows = json.loads(data).get("results") or []
    except ValueError:
        raise FetchError("OpenAlex 返回的内容读不了，过一会再试") from None
    out = []
    for w in rows:
        title = clean(w.get("title"))
        if not title:
            continue
        loc = (w.get("primary_location") or {}).get("source") or {}
        out.append({"title": title, "summary": clean(_openalex_abstract(w.get("abstract_inverted_index"))),
                    "url": w.get("doi") or w.get("id") or "", "date": parse_date(w.get("publication_date")),
                    "origin": loc.get("display_name") or ""})
    return out


def _openalex_get(url: str) -> bytes:
    """429 有两种：搜索集群忙，让等十几秒；额度用完，要等到明天。前一种等一等重试。"""
    for attempt in range(OPENALEX_TRIES):
        try:
            return http_get(url, timeout=40)[0]
        except FetchError as e:
            if "429" not in str(e):
                raise
            wait = e.retry_after
            if wait is None or wait > OPENALEX_WAIT_MAX:
                raise FetchError("OpenAlex 的免费额度多半用完了（同一个网络的人共用，明天恢复）") from None
            if attempt == OPENALEX_TRIES - 1:
                raise FetchError("OpenAlex 现在太忙，限制了访问（同一个网络的人共用），过一两分钟再试") from None
            time.sleep(wait + random.uniform(0, 3))  # 同一个班一起跑时错开
    raise AssertionError


def fetch_openalex(src: dict, days: int, kws: list[str]) -> list[dict]:
    """按关键词搜论文标题（全文搜索会混进不相关的），只要期刊论文、综述，不要未来日期和撤稿。"""
    terms = _openalex_terms(src, kws)
    if not terms:
        raise FetchError("还没有关键词：先填 信源.json 的「关键词」，论文检索按它们搜标题")
    today = now().date()
    query = "|".join(f'"{t}"' for t in terms)
    items: list[dict] = []
    for win in [days] + [w for w in OPENALEX_WIDEN if w > days]:
        flt = (f"title.search:{query},from_publication_date:{today - dt.timedelta(days=win)},"
               f"to_publication_date:{today},type:article|review,is_retracted:false,"
               "primary_location.source.type:journal")
        url = OPENALEX + "?" + urllib.parse.urlencode({
            "filter": flt, "sort": "publication_date:desc", "per-page": 50,
            "select": "id,doi,title,publication_date,primary_location,abstract_inverted_index"})
        try:
            data = _openalex_get(url)
        except FetchError:
            if items:  # 放宽时才失败：已经查到的照用
                break
            raise
        items = _openalex_items(data)
        src["_实际天数"] = win
        if len(items) >= OPENALEX_MIN:
            break
    return items


def fetch_aihot(src: dict, days: int) -> list[dict]:
    items, errs = [], []
    today = now().date()
    for i in range(days):
        d = (today - dt.timedelta(days=i)).isoformat()
        try:
            rep = json.loads(http_get(f"{AIHOT}/dailies/{d}")[0]).get("report") or {}
        except (FetchError, ValueError) as e:
            errs.append(f"{d} 日报：{e}")
            continue
        lead = (rep.get("lead") or {}).get("title")
        for sec in rep.get("sections") or []:
            for it in sec.get("items") or []:
                items.append(_aihot_item(it, d, sec.get("label", ""), lead=it.get("title") == lead))
        for it in rep.get("flashes") or []:
            items.append(_aihot_item(it, d, "快讯"))
    try:
        hot = json.loads(http_get(f"{AIHOT}/hot-topics")[0]).get("items") or []
        for h in hot:
            it = _aihot_item(h, (h.get("latestAt") or "")[:10] or today.isoformat(), "热点")
            it["heat"] = int(h.get("sourceCount") or 0)
            it["hot_rank"] = h.get("rank")
            items.append(it)
    except (FetchError, ValueError) as e:
        errs.append(f"热点榜：{e}")
    if not items and errs:
        raise FetchError("；".join(errs))
    return items


def _aihot_item(it: dict, date: str, label: str, lead: bool = False) -> dict:
    links = it.get("links") or {}
    return {"title": clean(it.get("title")), "summary": clean(it.get("summary")),
            "url": links.get("original") or links.get("aihot") or "",
            "origin": (it.get("source") or {}).get("name", ""), "date": parse_date(date),
            "label": label, "lead": lead, "heat": 0}


def run_source(src: dict, days: int, kws: list[str] | None = None) -> tuple[list[dict], str | None]:
    kind = (src.get("类型") or "rss").lower()
    try:
        if kind == "aihot":
            items = fetch_aihot(src, min(days, 7))
        elif kind == "arxiv":
            items = fetch_arxiv(src)
        elif kind == "openalex":
            items = fetch_openalex(src, days, kws or [])
        elif kind == "rss":
            items = fetch_rss(src)
        else:
            raise FetchError(f"不认识的类型「{kind}」，可以写 rss / arxiv / aihot / openalex")
    except FetchError as e:
        return [], str(e)
    for it in items:
        it["source"] = src.get("名称") or src.get("地址") or kind
        it.setdefault("heat", 0)
        it["must_hit"] = bool(src.get("只留命中"))
    return items, None


# ---------------------------------------------------------------- 配置

def radar_dir(ws: Path) -> Path:
    return ws / RADAR_DIR


def load_config(ws: Path) -> dict:
    p = radar_dir(ws) / CONFIG
    if not p.exists():
        raise zm.UserError(f"还没有信源配置：先运行 init（会建 {p}）")
    try:
        cfg = json.loads(p.read_text(encoding="utf-8"))
    except ValueError as e:
        raise zm.UserError(f"{p.name} 格式不对（{e}）。常见原因：少了逗号、多了逗号、引号是中文引号") from None
    if not isinstance(cfg.get("信源"), list) or not cfg["信源"]:
        raise zm.UserError(f"{p.name} 里「信源」是空的：用 init --preset 或 add 加信源")
    return cfg


def save_config(ws: Path, cfg: dict) -> Path:
    p = radar_dir(ws) / CONFIG
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(cfg, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return p


def kw_list(cfg: dict, key: str) -> list[str]:
    v = cfg.get(key) or []
    if isinstance(v, str):
        v = re.split(r"[,，、;；\n]", v)
    return [k.strip() for k in v if isinstance(k, str) and k.strip() and "待填写" not in k]


# ---------------------------------------------------------------- 去重、打分

_TRACK = re.compile(r"^(utm_\w+|spm|from|source|ref|share\w*|fbclid|gclid)$", re.I)


def norm_url(u: str) -> str:
    u = norm_arxiv((u or "").strip())
    try:
        p = urllib.parse.urlsplit(u)
    except ValueError:
        return u
    if not p.netloc:
        return u
    host = p.netloc.lower().removeprefix("www.")
    q = urllib.parse.urlencode([(k, v) for k, v in urllib.parse.parse_qsl(p.query) if not _TRACK.match(k)])
    return f"{host}{p.path.rstrip('/')}" + (f"?{q}" if q else "")


def _grams(title: str) -> set[str]:
    s = zm.canon(title)
    return {s[i:i + 2] for i in range(len(s) - 1)} if len(s) > 1 else {s}


def _similar(a: set[str], b: set[str]) -> bool:
    if not a or not b:
        return False
    return len(a & b) / len(a | b) >= 0.6


def dedupe(items: list[dict]) -> list[dict]:
    """同一链接、或标题几乎一样的合成一条，记下另有哪些来源。"""
    out: list[dict] = []
    by_url: dict[str, dict] = {}
    for it in items:
        it["key"] = norm_url(it["url"])
        it["grams"] = _grams(it["title"])
        hit = by_url.get(it["key"]) if it["key"] else None
        if hit is None:
            hit = next((o for o in out if _similar(o["grams"], it["grams"])), None)
        if hit is None:
            it["also"] = []
            out.append(it)
            if it["key"]:
                by_url[it["key"]] = it
            continue
        name = it.get("origin") or it["source"]
        if name not in hit["also"] and name != (hit.get("origin") or hit["source"]):
            hit["also"].append(name)
        hit["heat"] = max(hit["heat"], it["heat"])
        hit["lead"] = hit.get("lead") or it.get("lead")
        if it.get("hot_rank") and not hit.get("hot_rank"):
            hit["hot_rank"] = it["hot_rank"]
        if len(it["summary"]) > len(hit["summary"]):
            hit["summary"] = it["summary"]
        if it["date"] and (not hit["date"] or it["date"] > hit["date"]):
            hit["date"] = it["date"]
    return out


def kw_pattern(k: str) -> re.Pattern:
    if re.fullmatch(r"[\x00-\x7f]+", k):
        # 按词匹配，复数也算：perovskite 能命中 perovskites，solar cell 能命中 solar cells
        return re.compile(r"(?<![A-Za-z0-9])" + re.escape(k) + r"(?:s|es)?(?![A-Za-z0-9])", re.I)
    return re.compile(re.escape(unicodedata.normalize("NFKC", k)), re.I)


def score(it: dict, kws: list[tuple[str, re.Pattern]], today: dt.date) -> None:
    t = unicodedata.normalize("NFKC", it["title"])
    s = unicodedata.normalize("NFKC", it["summary"])
    in_t = [k for k, p in kws if p.search(t)]
    in_s = [k for k, p in kws if k not in in_t and p.search(s)]
    pts, why = min(3 * len(in_t) + len(in_s), 12), []
    if in_t or in_s:
        why.append("命中：" + "、".join(in_t + in_s))
    # 热度最多 5 分，比不过一个标题命中：先看和本人相不相关，再看热不热
    heat = min(it["heat"], 6) // 2
    if it["heat"] >= 2:
        why.append(f"热点榜 {it['heat']} 个来源")
    if it.get("lead"):
        heat += 1
        why.append("AI 日报头条")
    if it["also"]:
        heat += min(len(it["also"]), 2)
        why.append(f"另有 {len(it['also'])} 个来源也报了")
    pts += min(heat, 5)
    if it["date"]:
        age = (today - it["date"].date()).days
        if age <= 1:
            pts += 2
        elif age <= 3:
            pts += 1
    it["score"], it["hits"], it["why"] = pts, in_t + in_s, why


SEEN = ".没写日期的条目.json"


def load_seen(ws: Path) -> dict[str, str]:
    try:
        d = json.loads((radar_dir(ws) / SEEN).read_text(encoding="utf-8"))
        return d if isinstance(d, dict) else {}
    except (OSError, ValueError):
        return {}


def save_seen(ws: Path, seen: dict[str, str], today: dt.date) -> None:
    cut = (today - dt.timedelta(days=90)).isoformat()
    seen = {k: v for k, v in seen.items() if v >= cut}
    try:
        (radar_dir(ws) / SEEN).write_text(json.dumps(seen, ensure_ascii=False), encoding="utf-8")
    except OSError:
        pass


def written_urls(ws: Path) -> set[str]:
    lib = ws / zm.LIBRARY_DIR
    urls: set[str] = set()
    if not lib.is_dir():
        return urls
    for brief in lib.glob("*/brief.md"):
        try:
            txt = brief.read_text(encoding="utf-8")
        except OSError:
            continue
        urls |= {norm_url(u) for u in re.findall(r"https?://[^\s)）>\]]+", txt)}
    return urls


# ---------------------------------------------------------------- doctor

def cmd_doctor(a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    try:
        ws = zm.find_workspace(a.workspace)
    except zm.UserError as e:
        print(f"  ✗ {e}")
        print("结论：先建 IP 档案（选题要按档案里的定位和人群打分）。")
        return 2
    print(f"  ✓ IP 档案：{zm.profile_dir(ws)}")
    p = radar_dir(ws) / CONFIG
    ok = True
    if not p.exists():
        print(f"  · 信源配置：还没有，运行 init 建（{p}）")
        ok = False
    else:
        try:
            cfg = load_config(ws)
            kws = kw_list(cfg, "关键词")
            print(f"  ✓ 信源配置：{p}（{len(cfg['信源'])} 个信源）")
            for s in cfg["信源"]:
                print(f"      - {s.get('名称', '?')}（{s.get('类型', 'rss')}）")
            print(f"  {'✓' if kws else '⚠'} 关键词：{'、'.join(kws) if kws else '还没填，打分只看热度和新旧'}")
        except zm.UserError as e:
            print(f"  ✗ {e}")
            ok = False
    files = sorted(radar_dir(ws).glob("候选-*.md"))
    if files:
        print(f"  · 上次的候选：{files[-1].name}")
    if sandbox_no_net():
        print("  · 现在在 Codex 沙箱里、不能联网：fetch / add / pick 要申请在沙箱外运行（提权），本人同意即可")
    print(f"  · 每天定时抓取：{schedule_brief()}")
    print("联网下载公开的 RSS、论文列表和本人选中的文章网页；查论文时会把关键词发给 OpenAlex，不上传别的内容。程序本身不调用模型、不花钱。")
    print("结论：" + ("可以 fetch。" if ok else "先 init，填好关键词再 fetch。"))
    return 0


# ---------------------------------------------------------------- init / add

def cmd_init(a) -> int:
    ws = zm.find_workspace(a.workspace)
    p = radar_dir(ws) / CONFIG
    if p.exists() and not a.force:
        print(f"已有 {p}，没有覆盖。要加信源用 add，要重建加 --force。")
        return 0
    names = [n.strip() for n in re.split(r"[,，、\s]+", a.preset or "") if n.strip()] or DEFAULT_PRESETS
    bad = [n for n in names if n not in PRESETS]
    if bad:
        raise zm.UserError(f"没有预设「{'、'.join(bad)}」，可以选：{'、'.join(PRESETS)}")
    sources, seen = [], {}
    for s in (dict(x) for n in names for x in PRESETS[n]):
        k = s.get("地址") or s["类型"]
        if k not in seen:
            seen[k] = s
            sources.append(s)
        elif not s.get("只留命中"):  # 行业预设里全要的，比综合新闻里「只留命中」的优先
            seen[k].pop("只留命中", None)
            seen[k]["名称"] = s["名称"]
    cfg = {
        "说明": "关键词：和本人定位、人群相关的词，中英文都写（标题命中 3 分、摘要命中 1 分）。"
                "排除词：标题或摘要里有就不要。天数：只看最近几天；期刊更新慢的可以在单个信源里写「天数」。",
        "关键词": [],
        "排除词": [],
        "天数": 5,
        "信源": sources,
    }
    save_config(ws, cfg)
    zm.remember_workspace(ws)
    print(f"建好了：{p}")
    print(f"预设：{'、'.join(names)}（{len(sources)} 个信源）")
    for s in sources:
        print(f"  - {s['名称']}（{s['类型']}）")
    print("下一步：按本人的专业和方向填「关键词」（中英文 8–20 个，要写学科术语）和「排除词」；常看的期刊 RSS 用 add 加；然后 fetch。")
    return 0


def discover_feed(page: str, base: str) -> str | None:
    for m in re.finditer(r"<link\b[^>]*>", page, re.I):
        tag = m.group(0)
        if re.search(r'type=["\']application/(rss|atom)\+xml', tag, re.I):
            h = re.search(r'href=["\']([^"\']+)', tag, re.I)
            if h:
                return urllib.parse.urljoin(base, html.unescape(h.group(1)))
    return None


def cmd_add(a) -> int:
    ws = zm.find_workspace(a.workspace)
    cfg = load_config(ws)
    if a.name and len(a.url) > 1:
        raise zm.UserError("--name 只能给一个信源起名：一次加多个时先不写 --name，加好后在 信源.json 里改")
    rc = []
    for i, raw in enumerate(a.url):
        if i:
            print()
        rc.append(add_one(ws, cfg, raw.strip(), a.name, a.days))
    if len(a.url) > 1:
        print(f"\n加了 {rc.count(0)} 个" + (f"，原来就有 {rc.count(1)} 个" if 1 in rc else "")
              + (f"，没加 {rc.count(2)} 个" if 2 in rc else "") + "。")
    return 2 if all(r == 2 for r in rc) else 0


def add_openalex(ws: Path, cfg: dict, name: str | None, days: int | None) -> int:
    if any((s.get("类型") or "").lower() == "openalex" for s in cfg["信源"]):
        print("已经有了：论文检索（OpenAlex）")
        return 1
    src = {"名称": name or "论文检索（OpenAlex）", "类型": "openalex"}
    if days:
        src["天数"] = days
    try:  # 试查用副本：实际放宽到几天只在这次抓取里有效，不写进配置
        items = fetch_openalex(dict(src), int(days or cfg.get("天数") or 5), kw_list(cfg, "关键词"))
    except FetchError as e:
        print(f"✗ 没加：{e}")
        return 2
    cfg["信源"].append(src)
    save_config(ws, cfg)
    print(f"✓ 加好了：{src['名称']}，按现在的关键词查到 {len(items)} 篇")
    if items:
        print(f"  例：{items[0]['title'][:60]}")
    return 0


def add_one(ws: Path, cfg: dict, raw: str, name: str | None, days: int | None) -> int:
    if raw.lower() == "openalex":
        return add_openalex(ws, cfg, name, days)
    if re.match(r"^(arxiv:|cat:)", raw, re.I):
        q = raw.split(":", 1)[1] if raw.lower().startswith("arxiv:") else raw
        # 「cond-mat.mtrl-sci OR physics.app-ph」→ 每个分类前补 cat:
        q = " ".join(w if w.upper() in ("OR", "AND", "ANDNOT") or ":" in w or w.startswith("(") else f"cat:{w}"
                     for w in q.split())
        src = {"名称": name or "arXiv " + "、".join(w.removeprefix("cat:") for w in q.split() if w.upper() not in ("OR", "AND", "ANDNOT")), "类型": "arxiv", "查询": q, "条数": 100}
    else:
        src = {"名称": name or "", "类型": "rss", "地址": raw}
    if days:
        src["天数"] = days
    key = src.get("地址") or src.get("查询")
    if any((s.get("地址") or s.get("查询")) == key for s in cfg["信源"]):
        print(f"已经有了：{key}")
        return 1
    try:
        items = fetch_arxiv(src) if src["类型"] == "arxiv" else None
        if items is None:
            data, ctype = http_get(raw)
            if looks_html(data) and (alt := curl_get(raw)):
                data, ctype = alt  # 网站把程序当机器人时，curl 拿到的才是真的 RSS 或网页
            try:
                items = parse_feed(data)
            except FetchError as e:
                if "网页" in str(e) and re.search(r"(\.rss|\.xml|\.atom|/feed|/rss|showFeed)", raw, re.I):
                    # 本来就是 RSS 地址却拿到网页：多半地址写错了，别去网页里另找（会找到全站的 RSS）
                    raise FetchError("这个地址打开是网页，不是 RSS：多半是地址写错了。"
                                     "请到期刊目录页找 RSS 图标复制链接，或直接 add 期刊首页让程序找") from None
                feed = discover_feed(decode(data, ctype), raw) if "网页" in str(e) else None
                if not feed:
                    raise FetchError(f"{e}；这个网页里也没找到 RSS 地址。期刊一般在目录页有「RSS」图标，复制那个链接") from None
                print(f"这是网页，找到了它的 RSS：{feed}")
                src["地址"] = feed
                data = http_get(feed)[0]
                if looks_html(data) and (alt := curl_get(feed)):
                    data = alt[0]
                items = parse_feed(data)
    except FetchError as e:
        print(f"✗ 没加：{e}")
        return 2
    if not items:
        print("✗ 没加：读到了，但里面一条都没有")
        return 2
    if not src["名称"]:
        src["名称"] = (src["类型"] == "rss" and feed_title(data)) or urllib.parse.urlsplit(src["地址"]).netloc.removeprefix("www.")
    dates = sorted((i["date"] for i in items if i["date"]), reverse=True)
    age = (now() - dates[0]).days if dates else 0
    slow = dates and age > int(src.get("天数") or cfg.get("天数") or 5)
    if slow:  # 更新慢的期刊（月刊等）：天数放宽到能看到最新一期
        src["天数"] = min(max(age + 7, 14), 60)
    cfg["信源"].append(src)
    save_config(ws, cfg)
    print(f"✓ 加好了：{src['名称']}，读到 {len(items)} 条，最新一条 {dates[0].date() if dates else '没写日期'}")
    print(f"  例：{items[0]['title'][:60]}")
    if not dates:
        print("  · 这个 RSS 没写日期：第一次 fetch 会全列出来，以后只列新出现的")
    elif slow:
        print(f"  · 最新一条是 {age} 天前的，这个信源更新慢：已给它设「天数」{src['天数']}，fetch 时看近 {src['天数']} 天")
    if not name and src["类型"] == "rss":
        print("  · 名称取自 RSS，想改就改 信源.json 里的「名称」" if "." not in src["名称"]
              else "  · RSS 里没写像样的名称，先用了网址：建议在 信源.json 里把「名称」改成期刊名")
    return 0


# ---------------------------------------------------------------- fetch

def cmd_fetch(a) -> int:
    ws = zm.find_workspace(a.workspace)
    cfg = load_config(ws)
    days_all = max(1, min(int(a.days or cfg.get("天数") or 5), 30))
    kws = [(k, kw_pattern(k)) for k in kw_list(cfg, "关键词")]
    excl = [kw_pattern(k) for k in kw_list(cfg, "排除词")]
    srcs = cfg["信源"]
    t0 = time.time()
    if sandbox_no_net():
        raise NoNetwork(NO_NET_MSG)
    with ThreadPoolExecutor(max_workers=6) as ex:
        results = list(ex.map(lambda s: run_source(s, int(s.get("天数") or days_all), [k for k, _ in kws]), srcs))
    today = now().date()
    raw, status, widened = [], [], []
    seen = load_seen(ws)
    for s, (items, err) in zip(srcs, results):
        days = int(s.get("天数") or days_all)
        if s.get("_实际天数", 0) > days:  # 论文检索近期太少，自动放宽过
            days = s["_实际天数"]
            widened.append((s.get("名称") or "?", days))
        cut = today - dt.timedelta(days=days)
        for it in items:  # 没写日期的（如 ScienceDirect），按第一次见到的日子算
            if not it["date"] and (k := norm_url(it["url"]) or it["title"]):
                first = seen.setdefault(k, today.isoformat())
                it["date"] = parse_date(first)
                it["undated"] = True
        keep = [it for it in items if it["title"] and (not it["date"] or it["date"].date() >= cut)]
        status.append((s.get("名称") or "?", err, len(items), len(keep), days))
        raw += keep
    save_seen(ws, seen, today)
    n_ok = sum(1 for _, e, *_ in status if not e)
    if n_ok == 0:
        print("✗ 所有信源都没读到：")
        for name, err, *_ in status:
            print(f"  - {name}：{err}")
        a.failed = "；".join(f"{name}：{err}" for name, err, *_ in status)
        if os.environ.get("CODEX_SANDBOX") or os.environ.get("CODEX_SANDBOX_NETWORK_DISABLED"):
            print(NO_NET_MSG)
        else:
            print("请检查网络；用了代理的，确认代理能打开这些网站。")
        return 2

    items = dedupe(raw)
    done = written_urls(ws)
    n_done = sum(1 for it in items if it["key"] and it["key"] in done)
    items = [it for it in items if not (it["key"] and it["key"] in done)]
    n_excl = 0
    if excl:
        before = len(items)
        items = [it for it in items if not any(p.search(it["title"]) or p.search(it["summary"]) for p in excl)]
        n_excl = before - len(items)
    rd = radar_dir(ws)
    stamp = today.isoformat()
    before = listed_before(rd, stamp)
    for it in items:
        score(it, kws, today)
        it["new"] = it["key"] not in before and zm.canon(it["title"]) not in before
    n_off = 0
    if kws:  # 综合新闻什么都有，没命中关键词的不是本人的方向
        n_all = len(items)
        items = [it for it in items if it["hits"] or not it["must_hit"]]
        n_off = n_all - len(items)
    rank = lambda x: (-x["score"], -(x["date"].timestamp() if x["date"] else 0))  # noqa: E731
    items.sort(key=rank)
    daily = getattr(a, "daily", False)
    top, per = [], {}
    cap = max(5, a.top // 3)
    # 定时抓取先给没列过的留位子：不然几天前的高分条目占满名额，新的一直上不来
    for it in sorted(items, key=lambda x: not x["new"]) if daily else items:
        if per.get(it["source"], 0) >= cap:
            continue
        per[it["source"]] = per.get(it["source"], 0) + 1
        top.append(it)
        if len(top) >= a.top:
            break
    top.sort(key=rank)
    for i, it in enumerate(top, 1):
        it["id"] = f"R{i:02d}"

    md_p, js_p = rd / f"候选-{stamp}.md", rd / f"候选-{stamp}.json"
    uses_aihot = any((s.get("类型") or "").lower() == "aihot" for s in srcs)
    md = [f"# 选题雷达 {stamp}", "",
          f"- 抓取时间：{now().strftime('%Y-%m-%d %H:%M')}（北京时间），近 {days_all} 天（个别信源按自己设的天数）",
          f"- 关键词：{'、'.join(k for k, _ in kws) if kws else '没填（只按热度和新旧排）'}",
          f"- 信源 {len(srcs)} 个，读到 {n_ok} 个；抓到 {len(raw)} 条 → 去重后 {len(items) + n_done + n_excl + n_off} 条"
          f" → 去掉已写过的 {n_done} 条、含排除词的 {n_excl} 条、没命中关键词的新闻 {n_off} 条 → 列出前 {len(top)} 条",
          "- 分数：标题命中关键词 3 分、摘要命中 1 分（最多 12）；上热点榜、多家都报了最多加 5 分；1 天内 +2、3 天内 +1",
          "- 这些只是线索：写之前打开链接看原文，数字和说法以原文为准。"]
    if uses_aihot:
        md.append("- AI 日报数据来自 AIHOT（aihot.news），写稿引用时注明原始出处。")
    for name, d in widened:
        md.append(f"- {name}：近期太少，自动放宽到近 {d} 天。")
    if before:
        md.append(f"- 标「新」的 {sum(1 for it in top if it['new'])} 条是最近的候选文件里没列过的。")
    md += ["", "## 信源", ""]
    for name, err, n, k, d in status:
        md.append(f"- {name}：" + (f"✗ {err}" if err else f"{n} 条，近 {d} 天 {k} 条"))
    md += ["", "## 候选", ""]
    for it in top:
        src = it["source"] + (f" · {it['origin']}" if it.get("origin") else "")
        date = (it["date"].strftime("%m-%d") + (" 首次见到，信源没写日期" if it.get("undated") else "")) if it["date"] else "日期不详"
        mark = "新 · " if before and it["new"] else ""
        md += [f"### {it['id']} · {it['score']} 分 · {mark}{it['title']}", "",
               f"- 来源：{src}（{date}）" + (f"；{'；'.join(it['why'])}" if it["why"] else ""),
               f"- 链接：{it['url'] or '无'}",
               f"- 摘要：{clean(it['summary'], 220) or '（没有摘要）'}", ""]
    rd.mkdir(parents=True, exist_ok=True)
    write_atomic(md_p, "\n".join(md) + "\n")
    write_atomic(js_p, json.dumps({
        "date": stamp, "first": not before,
        "sources": [{"name": name, "error": err} for name, err, *_ in status],
        "items": [{k: (v.isoformat() if isinstance(v, dt.datetime) else v) for k, v in it.items() if k not in ("grams", "key")}
                  for it in top]}, ensure_ascii=False, indent=1))
    if daily:  # 定时任务不改「上次用的文件夹」：本人可能已经换到别的工作区
        return 0
    zm.remember_workspace(ws)

    print(f"信源 {len(srcs)} 个，读到 {n_ok} 个（{time.time() - t0:.0f} 秒）：")
    for name, err, n, k, d in status:
        print(f"  {'✗' if err else '✓'} {name}：" + (err or f"{n} 条，近 {d} 天 {k} 条"))
    print(f"抓到 {len(raw)} 条，去重后 {len(items) + n_done + n_excl + n_off} 条；"
          f"已写过 {n_done} 条、含排除词 {n_excl} 条、没命中关键词的新闻 {n_off} 条，不列。")
    for name, d in widened:
        print(f"· {name}：近期太少，自动放宽到近 {d} 天。")
    if not kws:
        print("⚠ 没填关键词，只按热度和新旧排：先按 IP 档案填 信源.json 的「关键词」再 fetch，排得更准。")
    hit = sum(1 for it in top if it["hits"])
    if kws and hit < 5:
        print(f"⚠ 前 {len(top)} 条只有 {hit} 条命中关键词：关键词可以补英文和同义词，或加本人领域的期刊 RSS（add）。")
    print(f"候选（{md_p}，摘要和链接在文件里）：")
    for it in top[:a.top]:
        print(f"  {it['id']} {it['score']:>2} 分  {it['title'][:48]}  〔{it['source']}〕")
    print("下一步：读候选文件，按 IP 档案挑 3–5 个、各给一个角度，和本人商量定一个，再 pick。")
    return 0


def write_atomic(p: Path, text: str) -> None:
    """定时任务可能正好在本人读文件的时候写：先写临时文件再换，不留下半个文件。"""
    tmp = p.with_name(p.name + ".tmp")
    tmp.write_text(text, encoding="utf-8")
    os.replace(tmp, p)


def listed_before(rd: Path, stamp: str, days: int = 14) -> set[str]:
    """更早的候选文件里列过的链接和标题；同一天重新抓不算，「新」的标记不会变。"""
    seen: set[str] = set()
    files = [f for f in sorted(rd.glob("候选-*.json")) if f.stem.removeprefix("候选-") < stamp]
    for f in files[-days:]:
        try:
            items = json.loads(f.read_text(encoding="utf-8"))["items"]
        except (OSError, ValueError, KeyError):
            continue
        for it in items:
            seen.add(zm.canon(it.get("title") or ""))
            if it.get("url"):
                seen.add(norm_url(it["url"]))
    seen.discard("")
    return seen


# ---------------------------------------------------------------- 每天定时

TASK_MAC = "com.zhiyan.topic-radar"
TASK_WIN = "zhiyan-topic-radar"
CRON_MARK = "# zhiyan-topic-radar"
DIGEST = "今日选题.md"
DIGEST_TOP = 10
DIGEST_PER_SOURCE = 6  # 一个信源最多占 6 条，别的信源没那么多时才补满
RETRY_WAITS = (60, 300, 900)  # 刚开机、刚唤醒时网络常常还没好
LOG_MAX = 1_000_000
# 放在工作区外面：工作区可能在 macOS 受保护的「文稿」「桌面」里，日志打不开时任务根本起不来
STATE = zm.POINTER.parent / "topic_radar_schedule.json"
LOG = zm.POINTER.parent / "topic_radar_daily.log"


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
    """尽力而为，发不出去也不算失败。标题来自外部 RSS：只当参数传，不拼进脚本。"""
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


def digest_pick(fresh: list[dict]) -> list[dict]:
    """按分数取前 10 条；一个信源先占满名额的，把位子留给别的信源，保持原来的分数顺序。"""
    per: dict[str, int] = {}
    keep = []
    for i, it in enumerate(fresh):
        name = it.get("source") or ""
        if per.get(name, 0) < DIGEST_PER_SOURCE and len(keep) < DIGEST_TOP:
            per[name] = per.get(name, 0) + 1
            keep.append(i)
    rest = [i for i in range(len(fresh)) if i not in keep]
    return [fresh[i] for i in sorted(keep + rest[:DIGEST_TOP - len(keep)])]


def write_digest(ws: Path, js_p: Path) -> tuple[int, str]:
    data = json.loads(js_p.read_text(encoding="utf-8"))
    first = data.get("first")
    fresh = [it for it in data["items"] if it.get("new", True)]
    top = digest_pick(fresh)
    bad = [s for s in data.get("sources") or [] if s.get("error")]
    md_name = js_p.with_suffix(".md").name
    md = [f"# 今日选题 {data['date']}", ""]
    if first:
        md.append(f"第一次抓取，挑了 {len(top)} 条（按分数，一个信源最多 {DIGEST_PER_SOURCE} 条）。")
    elif fresh:
        md.append(f"之前没列过的 {len(fresh)} 条，这里挑了 {len(top)} 条（按分数，一个信源最多 {DIGEST_PER_SOURCE} 条）。")
    else:
        md.append("今天没有新内容：信源读到的都已经列过了。")
    md.append(f"全部候选和打分依据在 {md_name}。这些只是线索，写之前打开链接看原文。")
    for s in bad:
        md += ["", f"⚠ {s['name']} 没读到：{s['error']}"]
    md.append("")
    for it in top:
        date = (it.get("date") or "")[5:10] or "日期不详"
        md += [f"## {it['id']} · {it['score']} 分 · {it['title']}", "",
               f"- 来源：{it['source']}（{date}）" + (f"；{'；'.join(it['why'])}" if it.get("why") else ""),
               f"- 链接：{it.get('url') or '无'}",
               f"- 摘要：{clean(it.get('summary'), 120) or '（没有摘要）'}", ""]
    md += ["---", "", f"想写哪条，跟 Codex 说「用 {md_name} 的 R03 建内容包」。编号只在这一天的候选文件里有效。"]
    write_atomic(radar_dir(ws) / DIGEST, "\n".join(md) + "\n")
    return len(fresh), (top[0]["title"] if top else "")


def daily_failed(ws: Path | None, stamp: str, why: str, notice: bool) -> int:
    """写清楚今天没抓到：不能让本人把昨天的「今日选题」当成今天的。旧候选一个不动。"""
    print(f"✗ {why}")
    save_state(last_fail=stamp, last_fail_why=why)
    if ws is not None:
        try:
            files = sorted(radar_dir(ws).glob("候选-*.md"))
            write_atomic(radar_dir(ws) / DIGEST, f"# 今日选题 {stamp}\n\n✗ 今天没抓到：{why}\n\n"
                         + (f"最新的候选还是 {files[-1].name}。" if files else "") + "下次开机或登录时会再试。\n")
        except OSError:
            pass
    if notice:
        notify("选题雷达：今天没抓到", why[:100])
    return 2


def cmd_daily(a) -> int:
    if a.after and dt.datetime.now().strftime("%H:%M") < a.after:
        return 0  # 开机、登录时补跑才会走到这里：还没到本人定的时间
    stamp = now().date().isoformat()
    if load_state().get("last_ok") == stamp:
        return 0
    trim_log()
    print(f"=== {now().strftime('%Y-%m-%d %H:%M')} 定时抓取", flush=True)
    ws = None
    notice = not a.no_notify
    try:
        ws = zm.find_workspace(a.workspace)
        rd = radar_dir(ws)
        try:
            os.listdir(rd)
        except FileNotFoundError:
            pass
        except PermissionError:
            raise zm.UserError(f"系统不让定时任务读 {ws}。macOS：系统设置 → 隐私与安全性 → 文件和文件夹（或完全磁盘访问权限），"
                               "允许 node 和 python；或者把工作区移出「文稿」「桌面」后重新 schedule") from None
        js_p = rd / f"候选-{stamp}.json"
        if js_p.exists():  # 本人今天手动抓过：不重抓，不然本人手里的编号就变了
            print(f"今天已经有 {js_p.name}，不重抓。")
        else:
            a.daily, a.days, a.top, a.failed = True, None, 30, ""
            for wait in (*RETRY_WAITS, None):
                if cmd_fetch(a) == 0:
                    break
                if wait is None:
                    raise zm.UserError(f"所有信源都没读到（{a.failed}）")
                print(f"{wait} 秒后再试。", flush=True)
                time.sleep(wait)
        n, best = write_digest(ws, js_p)
    except (zm.UserError, OSError, ValueError, KeyError) as e:
        return daily_failed(ws, stamp, str(e), notice)
    save_state(last_ok=stamp, last_ok_at=now().strftime("%Y-%m-%d %H:%M"), last_new=n)
    print(f"写好了：{radar_dir(ws) / DIGEST}（新增 {n} 条）")
    if notice:
        notify("选题雷达", f"今天新增 {n} 条" + (f"，最高分：{best[:60]}" if best else ""))
    return 0


def parse_at(s: str) -> str:
    m = re.fullmatch(r"(\d{1,2})[:：](\d{2})", s.strip())
    if not m or int(m[1]) > 23 or int(m[2]) > 59:
        raise zm.UserError(f"时间「{s}」看不懂：写 24 小时制，如 08:30")
    return f"{int(m[1]):02d}:{m[2]}"


def find_node() -> str:
    node = shutil.which("node")
    if not node:
        raise zm.UserError("找不到 node：定时任务要写 node 的完整路径，请在能运行 node 的终端里装")
    # fnm 给每个终端一个临时路径，定时任务跑的时候已经没了
    return str(Path(node).resolve()) if "fnm_multishells" in node else node


def task_cmd(node: str, ws: Path, at: str, quiet: bool) -> list[str]:
    return [node, str(HERE / "zhiyan_env.mjs"), "run", "--req", str(HERE.parent / "requirements.txt"),
            str(HERE / "topic_radar.py"), "--workspace", str(ws), "daily", "--after", at,
            *(["--no-notify"] if quiet else [])]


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
    env = {"PATH": path, **{k: os.environ[k] for k in ("CODEX_HOME", "CLAUDE_CONFIG_DIR", "XDG_CONFIG_HOME", "XDG_DATA_HOME", "ZHIYAN_ENV_HOME") if os.environ.get(k)}}
    p = mac_plist()
    _run(["launchctl", "bootout", f"{mac_target()}/{TASK_MAC}"])
    p.parent.mkdir(parents=True, exist_ok=True)
    # RunAtLoad：关机错过的第二天登录时补跑；睡眠错过的唤醒后 launchd 自己会补
    p.write_bytes(plistlib.dumps({
        "Label": TASK_MAC, "ProgramArguments": cmd, "EnvironmentVariables": env,
        "StartCalendarInterval": {"Hour": int(hour), "Minute": int(minute)}, "RunAtLoad": True,
        "WorkingDirectory": str(Path.home()), "StandardOutPath": str(LOG), "StandardErrorPath": str(LOG)}))
    r = _run(["launchctl", "bootstrap", mac_target(), str(p)])
    if r.returncode != 0:
        p.unlink(missing_ok=True)
        raise zm.UserError(f"装定时任务失败：{_out(r)}。要在本人登录的 Mac 上运行（远程 SSH 里装不了）")


def uninstall_mac() -> None:
    _run(["launchctl", "bootout", f"{mac_target()}/{TASK_MAC}"])
    mac_plist().unlink(missing_ok=True)


def win_user() -> str:
    # 工作组机器的 SSH 等会话里 USERDOMAIN 是 WORKGROUP，拼出的账户名 schtasks 认不出；SID 总是准的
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
    user = win_user()
    start = f"{dt.date.today().isoformat()}T{at}:00"
    return f"""<?xml version="1.0" encoding="UTF-16"?>
<Task version="1.2" xmlns="http://schemas.microsoft.com/windows/2004/02/mit/task">
  <Triggers>
    <CalendarTrigger>
      <StartBoundary>{start}</StartBoundary>
      <ScheduleByDay><DaysInterval>1</DaysInterval></ScheduleByDay>
    </CalendarTrigger>
  </Triggers>
  <Principals>
    <Principal id="Author">
      <UserId>{escape(user)}</UserId>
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
    with tempfile.TemporaryDirectory() as d:
        x = Path(d) / "task.xml"
        x.write_text(win_task_xml(cmd, at), encoding="utf-16")
        r = _run(["schtasks", "/create", "/tn", TASK_WIN, "/xml", str(x), "/f"])
    if r.returncode != 0:
        raise zm.UserError(f"装定时任务失败：{_out(r)}")


def cron_lines() -> list[str]:
    r = _run(["crontab", "-l"])
    return r.stdout.decode("utf-8", errors="replace").splitlines() if r.returncode == 0 else []


def set_cron(lines: list[str]) -> None:
    r = _run(["crontab", "-"], input=("\n".join(lines) + "\n").encode("utf-8"))
    if r.returncode != 0:
        raise zm.UserError(f"改 crontab 失败：{_out(r)}")


def install_cron(cmd: list[str], at: str) -> None:
    if not shutil.which("crontab"):
        raise zm.UserError("这台机器没有 crontab，装不了定时任务")
    hour, minute = at.split(":")
    env = "".join(f"{k}={shlex.quote(os.environ[k])} " for k in ("CODEX_HOME", "CLAUDE_CONFIG_DIR", "XDG_CONFIG_HOME", "XDG_DATA_HOME", "ZHIYAN_ENV_HOME") if os.environ.get(k))
    line = f"{env}{' '.join(shlex.quote(c) for c in cmd)} >> {shlex.quote(str(LOG))} 2>&1".replace("%", "\\%")
    set_cron([ln for ln in cron_lines() if CRON_MARK not in ln] + [f"{int(minute)} {int(hour)} * * * {line} {CRON_MARK}"])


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
                raise zm.UserError(f"关定时任务失败：{_out(r)}")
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
    """定时任务拿不到终端里 export 的环境变量：用同样干净的环境先过一遍使用资格检查，不要等第二天才发现跑不起来。"""
    if os.name == "nt":
        # 计划任务只读得到注册表里存着的用户 / 系统环境变量：终端里临时设的密钥换成存着的值，没存就去掉
        env = dict(os.environ)
        for k in list(env):
            if k.upper().endswith(("KEY", "TOKEN")) or k.upper() in ("ZHIYAN_BASE_URL", "ANTHROPIC_BASE_URL"):
                saved = win_saved_env(k)
                if saved is None:
                    del env[k]
                else:
                    env[k] = saved
    else:
        env = {"HOME": str(Path.home()), "PATH": "/usr/bin:/bin",
               **{k: os.environ[k] for k in ("CODEX_HOME", "CLAUDE_CONFIG_DIR", "XDG_CONFIG_HOME", "XDG_DATA_HOME", "ZHIYAN_ENV_HOME") if os.environ.get(k)}}
    r = _run([node, str(HERE / "zhiyan_gate.mjs")], env=env)
    if r.returncode != 0:
        conf = "Codex 的配置（auth.json）、Claude Code 的配置（settings.json 的 env）或 OpenCode 的配置（opencode.json）"
        where = f"系统的用户环境变量或{conf}" if os.name == "nt" else conf
        raise zm.UserError("定时任务运行时读不到能用的 API 密钥（它读不到终端里临时设置的环境变量），没有安装。\n"
                           f"检查结果：{_out(r)}\n"
                           f"请按接入说明把密钥写进{where}后再装；不要把密钥写进定时任务。")


def schedule_brief() -> str:
    if not task_exists():
        return "没开（本人要的话用 schedule --at 08:30）"
    st = load_state()
    last = f"上次成功 {st['last_ok_at']}" if st.get("last_ok_at") else "还没成功跑过"
    return f"每天 {st.get('at', '?')}（本机时间），{last}"


def show_schedule() -> int:
    print(f"每天定时抓取：{schedule_brief()}")
    if not task_exists():
        return 0
    st = load_state()
    print(f"工作区：{st.get('workspace', '?')}")
    if st.get("last_ok_at"):
        print(f"上次成功：{st['last_ok_at']}，新增 {st.get('last_new', 0)} 条")
    if st.get("last_fail") and st.get("last_fail", "") >= st.get("last_ok", ""):
        print(f"⚠ {st['last_fail']} 没抓到：{st.get('last_fail_why', '')}")
    last = st.get("last_ok") or st.get("installed", "")
    if last and (now().date() - dt.date.fromisoformat(last)).days >= 2:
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
                        "理由写「按本人要求开关每天定时抓取选题，只改本人账户的定时任务」。")
    if a.off:
        uninstall_task()
        save_state(at=None)
        print("定时抓取关了。已经抓到的候选文件都留着；要抓就手动 fetch。")
        return 0
    at = parse_at(a.at)
    ws = zm.find_workspace(a.workspace).resolve()
    cfg = load_config(ws)
    node = find_node()
    check_gate(node)
    cmd = task_cmd(node, ws, at, a.no_notify)
    LOG.parent.mkdir(parents=True, exist_ok=True)
    if sys.platform == "darwin":
        install_mac(cmd, at)
    elif os.name == "nt":
        install_win(cmd, at)
    else:
        install_cron(cmd, at)
    save_state(at=at, workspace=str(ws), installed=now().date().isoformat())
    zm.remember_workspace(ws)
    print(f"装好了：每天 {at}（本机时间）抓一次，结果写进 {radar_dir(ws) / DIGEST}。")
    print("只下载公开的 RSS 和论文列表，不调用模型、不花钱。今天已经抓过就不重抓，本人手里的编号不会变。")
    if sys.platform == "darwin":
        if dt.datetime.now().strftime("%H:%M") >= at:
            print("今天的时间已经过了：现在会先跑一次，一两分钟后看结果。")
        print("Mac 睡着时错过的，唤醒后补跑；关机错过的，下次登录补跑。系统可能提示「已添加后台项目」，这就是它。")
        home = Path.home()
        if any(ws.is_relative_to(home / x) for x in ("Documents", "Desktop", "Downloads", "Library/Mobile Documents")):
            print(f"⚠ 工作区在系统受保护的文件夹里（{ws}）：第一次跑时系统可能弹窗问能不能访问，要点允许。")
    elif os.name == "nt":
        print("电脑关着错过的，下次开机补跑；跑的时候可能闪一下黑窗口。")
    else:
        print("电脑关着错过的不补跑（cron 不补），下一天照常。")
    if any(os.environ.get(k) for k in ("HTTPS_PROXY", "https_proxy", "ALL_PROXY", "all_proxy")):
        print("⚠ 终端里设了代理，定时任务用不到：信源要靠代理才能读的，请用系统代理或 TUN 模式。")
    if not kw_list(cfg, "关键词"):
        print("⚠ 还没填关键词：先按 IP 档案填，不然只按热度和新旧排。")
    print("关掉：schedule --off。看状态和日志：schedule。")
    return 0


# ---------------------------------------------------------------- pick

def page_text(data: bytes, ctype: str) -> str:
    s = decode(data, ctype)
    s = re.sub(r"<!--.*?-->", "", s, flags=re.S)
    s = re.sub(r"<(script|style|noscript|svg|nav|header|footer|aside|form|button|iframe)\b.*?</\1>", "", s, flags=re.S | re.I)
    for pat in (r'id="js_content"[^>]*>(.*)', r"<article\b[^>]*>(.*)</article>", r"<main\b[^>]*>(.*)</main>", r"<body\b[^>]*>(.*)</body>"):
        m = re.search(pat, s, flags=re.S | re.I)
        if m:
            s = m.group(1)
            break
    s = zm._BLOCK_TAGS.sub("\n", s)
    s = html.unescape(re.sub(r"<[^>]+>", "", s)).replace("\xa0", " ")
    lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in s.splitlines()]
    out = []
    for ln in lines:
        if TAIL.match(ln) and zm.char_count("".join(out)) > 300:
            break  # 正文后面的「相关文章」「推荐阅读」不要
        # 分享按钮、导航、图片署名之类的短行不要：中文 8 字以上、英文 6 个词以上才留
        if JUNK.search(ln):
            continue
        if len(CJK.findall(ln)) >= 8 or len(re.findall(r"[A-Za-z]+", ln)) >= 6:
            out.append(ln)
    return "\n\n".join(out)


CJK = re.compile(r"[\u4e00-\u9fff]")


def size_label(text: str) -> str:
    """中文按字、英文按词报长度。"""
    if not text.strip():
        return "0 字"
    if zm.cjk_ratio(text) < 0.2:
        return f"约 {len(re.findall(r'[A-Za-z]+', text))} 个英文词"
    return f"{zm.char_count(text)} 字"


JUNK = re.compile(r"(browser does not support|enable JavaScript|JavaScript is (disabled|required)|accept (all )?cookies|"
                  r"浏览器不支持|请开启 ?JavaScript|扫码(关注|分享)|长按识别二维码|点击(上方|下方)?蓝字|"
                  r"^首页 ?>|^广告声明|^下载.{0,8}APP|^感谢.{0,60}线索投递|^(本文)?来源[:：].{0,30}$|^责任编辑)", re.I)
TAIL = re.compile(r"^(Related Articles?|Related|Latest on:?|Read more|More from|You may also like|Recommended|"
                  r"相关(文章|阅读|推荐)|推荐阅读|延伸阅读|热门(文章|推荐)|猜你喜欢|往期(回顾|推荐))\s*[:：]?$"
                  r"|^(版权所有|未经授权|本文为.{0,10}原创|All rights reserved)", re.I)


def latest_candidates(ws: Path, given: str | None) -> Path:
    if given:
        p = Path(given).expanduser()
        if not p.exists():
            raise zm.UserError(f"找不到候选文件：{given}")
        return p.with_suffix(".json")
    files = sorted(radar_dir(ws).glob("候选-*.json"))
    if not files:
        raise zm.UserError("还没有候选：先 fetch")
    return files[-1]


def cmd_pick(a) -> int:
    ws = zm.find_workspace(a.workspace)
    cand = latest_candidates(ws, a.candidates)
    data = json.loads(cand.read_text(encoding="utf-8"))
    by_id = {it["id"]: it for it in data["items"]}
    ids = [i.strip().upper() for x in a.ids for i in re.split(r"[,，\s]+", x) if i.strip()]
    ids = [f"R{int(i.lstrip('R')):02d}" if re.fullmatch(r"R?\d+", i) else i for i in ids]
    miss = [i for i in ids if i not in by_id]
    if not ids or miss:
        raise zm.UserError(f"{cand.name} 里没有 {'、'.join(miss) or '这些编号'}（有 R01–R{len(by_id):02d}）")
    picked = [by_id[i] for i in ids]
    platform = ck.norm_platform(a.platform)
    topic = (a.title or picked[0]["title"]).strip()
    lib = ws / zm.LIBRARY_DIR
    lib.mkdir(exist_ok=True)
    pack = zm.unique(lib / f"{now().date().isoformat()}-{zm.safe_name(topic, 20)}")
    (pack / SRC_DIR).mkdir(parents=True)

    rows, notes, n = [], [], 0
    for it in picked:
        n += 1
        name = zm.safe_name(it["title"], 20)
        src = it["source"] + (f"（原始出处：{it['origin']}）" if it.get("origin") else "")
        date = ((it.get("date") or "")[:10] + (" 首次见到，信源没写日期" if it.get("undated") else "")) or "日期不详"
        body = [f"<!-- 选题雷达 {it['id']}：{it['source']}，{date}，{it['url']} -->", "", f"# {it['title']}", "",
                f"- 来源：{src}", f"- 日期：{date}", f"- 链接：{it['url'] or '无'}", "", "## 摘要", "",
                it["summary"] or "（信源没有给摘要）"]
        if it.get("also"):
            body += ["", f"另有这些来源也报了：{'、'.join(it['also'])}"]
        f1 = pack / SRC_DIR / f"{n:02d}-{name}.md"
        f1.write_text("\n".join(body) + "\n", encoding="utf-8")
        rows.append((f1.name, f"{it['id']} 的标题、来源和摘要，{size_label(it['summary'])}" if it["summary"]
                     else f"{it['id']} 的标题和来源，信源没给摘要"))
        url = it.get("url") or ""
        if "arxiv.org/abs/" in url:
            notes.append(f"{it['id']} 是 arXiv 论文，素材里只有摘要；要用到方法或数字细节，请本人看论文 PDF，把要用的段落复制进 素材/")
            continue
        if a.no_fetch or not url:
            notes.append(f"{it['id']} 没有抓原文：需要细节请本人打开 {url or '原文'}，把要用的部分复制进 素材/")
            continue
        try:
            raw, ctype = http_get(url)
            text = page_text(raw, ctype)
            if zm.char_count(text) < 300 and (alt := curl_get(url)):
                text = page_text(*alt)
        except FetchError as e:
            text, why = "", str(e)
        else:
            why = "网页里没读到正文（可能要登录或靠脚本加载）"
        if zm.char_count(text) < 300:
            notes.append(f"{it['id']} 原文没抓到（{why}）：请本人打开 {url}，把要用的部分复制进 素材/")
            continue
        n += 1
        f2 = pack / SRC_DIR / f"{n:02d}-原文-{name}.md"
        f2.write_text(f"<!-- 网页原文：{url}，抓取于 {now().strftime('%Y-%m-%d %H:%M')}。"
                      f"这是别人写的：写稿时用自己的话讲，引用要注明出处 -->\n\n{text}\n", encoding="utf-8")
        rows.append((f2.name, f"网页原文，{size_label(text)}"))
        short = (len(re.findall(r"[A-Za-z]+", text)) < 400) if zm.cjk_ratio(text) < 0.2 else (zm.char_count(text) < 800)
        if short:
            notes.append(f"{it['id']} 的网页原文只有 {size_label(text).removeprefix('约 ')}，可能只是导语、视频或活动页：要细节请本人打开 {url} 看完，"
                         "把要用的部分复制进 素材/；别把这几段当成全文")

    prof_md = zm.profile_dir(ws) / "profile.md"
    prof = zm.sections(zm.strip_comments(prof_md.read_text(encoding="utf-8"))) if prof_md.exists() else {}
    reader = zm.find_section(prof, "讲给谁") or ""
    reader = next((ln.split("：", 1)[1].strip() for ln in reader.splitlines() if "目标人群" in ln and "：" in ln), "")
    brief = [f"# {topic}", "", f"- 平台：{platform}", f"- 目标读者：{reader or '【待填写】'}",
             "- 想讲清楚的一件事：【待填写：一句话】", "- 角度和结构：【待填写：和本人商量后写】", "",
             "## 选题来源", ""]
    brief += [f"- {it['id']}：{it['title']}（{it['source']}，{(it.get('date') or '')[:10] + (' 首次见到' if it.get('undated') else '') or '日期不详'}）{it['url']}"
              for it in picked]
    brief += [f"- 选题雷达：{RADAR_DIR}/{cand.with_suffix('.md').name}", "", "## 素材", ""]
    brief += [f"- {SRC_DIR}/{d}（{o}）" for d, o in rows]
    if notes:
        brief += ["", "## 还要本人补的", ""] + [f"- {x}" for x in notes]
    (pack / "brief.md").write_text("\n".join(brief) + "\n", encoding="utf-8")
    lim = ck.PLATFORMS[platform]
    (pack / "draft.md").write_text(
        f"# 【待填写：标题，{lim['title'][0]}–{lim['title'][1]} 字】\n\n【待填写：正文】\n\n"
        f"## 写作依据\n\n- 【待填写：每条经历、观点、数字写在哪里有依据，如「27 岁辞职读博：档案」「数据：素材 02」「周末去看了展：本人口述」】\n",
        encoding="utf-8")
    zm.remember_workspace(ws)
    print(f"内容包：{pack}（文件夹名可能比标题短，以这里为准）")
    print(f"选题：{topic}（平台：{platform}）；候选来自 {cand.with_suffix('.md').name}")
    for d, o in rows:
        print(f"  素材/{d}：{o}")
    for x in notes:
        print(f"  · {x}")
    print("下一步：用 zhiyan-style-writer 写稿（内容包已建好，跳过它的 new，从读档案和素材开始）。")
    return 0


# ---------------------------------------------------------------- main

def main(argv=None) -> int:
    setup_stdout()
    ap = argparse.ArgumentParser(prog="topic_radar", description="选题雷达")
    ap.add_argument("--workspace", help="放 IP档案 的文件夹（第一次用、档案不在默认位置时写）")
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor")
    p = sub.add_parser("init")
    p.add_argument("--preset", help=f"预设，逗号分隔：{'、'.join(PRESETS)}；不写为 {'、'.join(DEFAULT_PRESETS)}")
    p.add_argument("--force", action="store_true")
    p = sub.add_parser("add")
    p.add_argument("url", nargs="+", help="RSS 地址、期刊目录页、arxiv:分类（如 arxiv:cond-mat.mtrl-sci）或 openalex（按关键词查论文）；可以一次给几个")
    p.add_argument("--name")
    p.add_argument("--days", type=int, help="这个信源看最近几天（期刊更新慢的写 14）")
    p = sub.add_parser("fetch")
    p.add_argument("--days", type=int)
    p.add_argument("--top", type=int, default=30)
    p = sub.add_parser("pick")
    p.add_argument("ids", nargs="+", help="候选编号，如 R03；几条合成一篇就写几个")
    p.add_argument("--title", help="选题（用中文写本人要讲的事，不写就用第一条的标题）")
    p.add_argument("--platform", default="通用")
    p.add_argument("--no-fetch", action="store_true", help="不抓原文网页")
    p.add_argument("--candidates", help="用哪一天的候选文件，不写为最新的")
    p = sub.add_parser("schedule", help="每天定时抓取；不带参数看状态")
    g = p.add_mutually_exclusive_group()
    g.add_argument("--at", help="每天几点（本机时间，24 小时制），如 08:30；已经装了就是改时间")
    g.add_argument("--off", action="store_true", help="关掉")
    p.add_argument("--no-notify", action="store_true", help="抓完不弹系统通知")
    p = sub.add_parser("daily", help="定时任务跑的：今天没抓过才抓，写 今日选题.md")
    p.add_argument("--after", help=argparse.SUPPRESS)
    p.add_argument("--no-notify", action="store_true")
    for sp in sub.choices.values():
        sp.add_argument("--workspace", default=argparse.SUPPRESS)
    a = ap.parse_args(argv)
    a.workspace = getattr(a, "workspace", None)
    if getattr(a, "top", 30) < 1:
        a.top = 30
    try:
        return {"doctor": cmd_doctor, "init": cmd_init, "add": cmd_add, "fetch": cmd_fetch, "pick": cmd_pick,
                "schedule": cmd_schedule, "daily": cmd_daily}[a.cmd](a)
    except NoNetwork as e:
        print(f"✗ {e}")
        return 3
    except zm.UserError as e:
        print(f"✗ {e}")
        return 2
    except subprocess.SubprocessError as e:
        print(f"✗ 系统命令没跑成：{e}")
        return 2


if __name__ == "__main__":
    sys.exit(main())
