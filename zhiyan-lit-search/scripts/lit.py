"""文献检索·找文献：按关键词查 OpenAlex（免费公开接口，不用 Key），按年份、是否开放获取、
被引次数、类型筛选，去重后排好，终端列出来，出 Excel 表和 BibTeX；查单篇详情（作者、期刊、
摘要、被引、开放获取链接）。中文摘要转到 hopkit-lit-daily（收费，先报价）。"""
from __future__ import annotations

import argparse
import json
import random
import re
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

import hk_route as hk

API = "https://api.openalex.org/works"
UA = "hopkit-lit-search/1.0 (mailto:hi@hopkit.ai)"
TRY, MAX_WAIT = 4, 45
KINDS = {"article": "期刊论文", "review": "综述", "preprint": "预印本", "book-chapter": "书章",
         "dissertation": "学位论文", "book": "书", "report": "报告", "paratext": "前言后记"}


class NetError(Exception):
    pass


# ---------- 网络 ----------

def get(url):
    """一次请求；429 返回 (None, 说明)，其他错抛 NetError"""
    req = urllib.request.Request(url, headers={"User-Agent": UA, "Accept": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=40) as r:
            return json.loads(r.read().decode("utf-8")), None
    except urllib.error.HTTPError as e:
        body = e.read().decode("utf-8", "replace")[:300]
        if e.code == 429:
            return None, ("busy" if "temporarily" in body.lower() or "load" in body.lower() else "quota")
        if e.code == 404:
            return None, "notfound"
        raise NetError(f"OpenAlex 返回 HTTP {e.code}：{body[:120]}") from None
    except urllib.error.URLError as e:
        raise NetError(f"连不上 OpenAlex（{e.reason}）；检查网络，或者过一会儿再试") from None
    except (TimeoutError, json.JSONDecodeError) as e:
        raise NetError(f"OpenAlex 没正常返回（{type(e).__name__}）") from None


def fetch(params):
    url = API + "?" + urllib.parse.urlencode(params)
    for i in range(TRY):
        data, why = get(url)
        if data is not None:
            return data
        if why == "notfound":
            raise NetError("没找到这篇文献，检查 DOI 或 OpenAlex 编号")
        if why == "quota":
            raise NetError("OpenAlex 今天的免费额度用完了（同一个网络共用，明天恢复）；也可以明天再查，或者先把关键词记下来")
        wait = 15 + i * 10
        if i == TRY - 1:
            raise NetError("OpenAlex 现在太忙（临时限流，不是额度用完），过几分钟再试")
        print(f"OpenAlex 现在忙，等 {wait} 秒再查（第 {i + 1} 次）……", file=sys.stderr, flush=True)
        time.sleep(wait + random.uniform(0, 3))
    raise AssertionError


# ---------- 解析 ----------

def abstract(inv):
    if not inv:
        return ""
    pos = {i: w for w, idx in inv.items() for i in idx}
    return " ".join(pos[i] for i in sorted(pos))


def authors(rows):
    names = [((a.get("author") or {}).get("display_name") or "") for a in rows or []]
    names = [n for n in names if n]
    return "、".join(names[:3]) + (" 等" if len(names) > 3 else ""), names


def work(w):
    loc = w.get("primary_location") or {}
    src = (loc.get("source") or {}) or {}
    oa = w.get("open_access") or {}
    best = (w.get("best_oa_location") or {}) or {}
    au, au_all = authors(w.get("authorships"))
    doi = (w.get("doi") or "").replace("https://doi.org/", "")
    return {
        "id": (w.get("id") or "").rsplit("/", 1)[-1],
        "doi": doi, "title": (w.get("title") or "").strip(),
        "year": w.get("publication_year"), "date": w.get("publication_date") or "",
        "venue": (src.get("display_name") or "").strip(),
        "type": KINDS.get(w.get("type"), w.get("type") or ""),
        "cited": w.get("cited_by_count") or 0,
        "authors": au, "authors_all": au_all,
        "oa": bool(oa.get("is_oa")), "oa_url": best.get("pdf_url") or best.get("landing_page_url") or oa.get("oa_url") or "",
        "abstract": abstract(w.get("abstract_inverted_index")),
    }


def dedup(rows):
    seen, out = set(), []
    for r in rows:
        k = r["doi"].lower() or re.sub(r"\W+", "", r["title"].lower())[:60]
        if k and k in seen:
            continue
        seen.add(k)
        out.append(r)
    return out


def show(r, i=None):
    head = f"{i}. " if i else ""
    print(f"{head}{r['title']}")
    line = [str(r["year"]) if r["year"] else "年份不明", r["venue"] or "来源不明", r["type"]]
    if r["cited"]:
        line.append(f"被引 {r['cited']}")
    line.append("开放获取" if r["oa"] else "要订阅")
    print("   " + "　".join(x for x in line if x))
    if r["authors"]:
        print(f"   {r['authors']}{'　DOI ' + r['doi'] if r['doi'] else ''}")
    return r


# ---------- 命令 ----------

def cmd_search(a):
    q = " ".join(a.keywords).strip()
    if not q:
        raise hk.UserError("写检索词，比如：lit.py search \"attention span\" \"short video\" --year 2020-2025")
    # 标题和摘要里出现这些词才算（全文 search 会把高被引的无关论文顶上来）；一个词一个短语，AND
    phrase = " ".join(f'"{w.strip()}"' for w in a.keywords if w.strip())
    params = {"per-page": max(1, min(a.limit, 100))}
    flt = [f"title_and_abstract.search:{phrase}"]
    if a.year:
        m = re.fullmatch(r"(\d{4})\s*[-–~]\s*(\d{4})", a.year.strip())
        if m:
            flt += [f"from_publication_date:{m.group(1)}-01-01", f"to_publication_date:{m.group(2)}-12-31"]
        elif re.fullmatch(r"\d{4}", a.year.strip()):
            flt += [f"from_publication_date:{a.year.strip()}-01-01", f"to_publication_date:{a.year.strip()}-12-31"]
        else:
            raise hk.UserError("--year 写 2020 或 2020-2025")
    if a.oa:
        flt.append("is_oa:true")
    if a.type:
        t = {"论文": "article", "综述": "review", "预印本": "preprint", "学位论文": "dissertation"}.get(a.type, a.type)
        flt.append(f"type:{t}")
    params["filter"] = ",".join(flt)
    params["sort"] = "published_date:desc" if a.sort == "date" else "relevance_score:desc"
    params["select"] = ("id,doi,title,publication_year,publication_date,primary_location,abstract_inverted_index,"
                        "authorships,cited_by_count,type,open_access,best_oa_location")
    if a.sort == "cited":
        # 直接按被引排会被「高被引但只是沾边」的论文占满：先取相关的前 100 篇，再按被引排
        params["per-page"] = 100
    data = fetch(params)
    rows = dedup([work(w) for w in data.get("results") or [] if w.get("title")])
    total = (data.get("meta") or {}).get("count", len(rows))
    if a.sort == "cited":
        rows.sort(key=lambda r: r["cited"], reverse=True)
        rows = rows[:a.limit]
    print(f"「{q}」共 {total} 篇" + (f"（取前 {len(rows)} 篇）" if total else "") + "\n")
    for i, r in enumerate(rows, 1):
        show(r, i)
        print()
    if not rows:
        print("没查到。中文关键词换成英文再试；检索词太窄就去掉一两个，或者放宽年份。")
        return 0
    out = Path(a.out).expanduser() if a.out else Path.cwd() / f"文献检索_{safe(q)}.xlsx"
    out = hk.new_path(out)
    write_xlsx(out, q, rows, total)
    print(f"已存：{out}（{len(rows)} 篇）")
    js = out.with_suffix(".json")
    js.write_text(json.dumps({"query": q, "total": total, "rows": rows}, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"已存：{js}（跑 bib 出 BibTeX，detail 查单篇）")
    if any(not r["abstract"] for r in rows):
        print("· 部分文献 OpenAlex 没有摘要；要中文摘要转到 hopkit-lit-daily（收费，先报价）")
    return 0


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "_", s or "")[:30] or "文献"


def write_xlsx(out, q, rows, total):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "文献"
    head = ["#", "标题", "作者", "年份", "期刊／来源", "类型", "被引", "开放获取", "DOI", "链接", "摘要"]
    ws.append(head)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2E6B4F")
        c.alignment = Alignment(horizontal="center", vertical="center")
    for i, r in enumerate(rows, 1):
        ws.append([i, r["title"], r["authors"], r["year"], r["venue"], r["type"], r["cited"],
                   "是" if r["oa"] else "否", r["doi"], r["oa_url"], r["abstract"][:1200]])
    for col, w in zip("ABCDEFGHIJK", [5, 52, 24, 7, 26, 10, 7, 9, 30, 40, 70]):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "B2"
    # 第二页：怎么用这批结果
    ws2 = wb.create_sheet("说明")
    for line in [f"检索词：{q}", f"OpenAlex 共 {total} 篇，这张表 {len(rows)} 篇（按 {'被引' if True else ''} 排序后去重）",
                 "开放获取=是 的可以点链接直接看全文；要订阅的用学校／单位图书馆。",
                 "中文摘要：hopkit-lit-daily（收费）；批量读 PDF 做文献表：hopkit-lit-table。",
                 "引用格式：跑 bib 命令出 BibTeX，或者用 hopkit-cite-format。"]:
        ws2.append([line])
    ws2.column_dimensions["A"].width = 100
    wb.save(str(out))


def cmd_detail(a):
    key = a.key.strip()
    if re.search(r"^10\.\d{4,9}/", key):
        data = fetch({"filter": f"doi:{key}", "per-page": 1})
        rows = data.get("results") or []
        if not rows:
            raise hk.UserError(f"OpenAlex 里没找到 DOI {key}")
        w = rows[0]
    elif re.match(r"^W\d+$", key, re.I):
        w, why = get(f"{API}/{key.upper()}?select=id,doi,title,publication_year,publication_date,"
                     "primary_location,abstract_inverted_index,authorships,cited_by_count,type,"
                     "open_access,best_oa_location")
        if w is None:
            raise hk.UserError("没找到这篇文献，检查编号")
    else:
        raise hk.UserError("给 DOI（10.xxxx/…）或者 OpenAlex 编号（W…）")
    r = work(w)
    show(r)
    print(f"\n作者：{'、'.join(r['authors_all'][:10])}{' 等' if len(r['authors_all']) > 10 else ''}")
    print(f"发表日期：{r['date'] or r['year']}")
    if r["oa_url"]:
        print(f"全文／页面：{r['oa_url']}")
    print("\n摘要：\n" + (r["abstract"] or "（OpenAlex 没有这篇的摘要）"))
    print("\n中文摘要、做成卡片：hopkit-lit-daily（收费，先报价）")
    return 0


def cmd_bib(a):
    f = hk.need_file(a.json, ".json")
    d = json.loads(f.read_text(encoding="utf-8"))
    rows = d.get("rows") or []
    if not rows:
        raise hk.UserError("这个 json 里没有文献；用 search 出的 json")
    out = Path(a.out).expanduser() if a.out else f.with_suffix(".bib")
    out = hk.new_path(out)
    keys, lines = set(), []
    for r in rows:
        first = (r["authors_all"][0].split()[-1] if r["authors_all"] else "anon")
        first = re.sub(r"[^A-Za-z一-鿿]", "", first) or "anon"
        base = f"{first}{r['year'] or 'nd'}"
        k, n = base, 1
        while k in keys:
            n += 1
            k = f"{base}{chr(96 + n)}"
        keys.add(k)
        typ = "article" if r["type"] in ("期刊论文", "综述") else "misc"
        lines += [f"@{typ}{{{k},",
                  f"  title = {{{r['title']}}},",
                  f"  author = {{{' and '.join(r['authors_all'])}}}," if r["authors_all"] else None,
                  f"  journal = {{{r['venue']}}}," if r["venue"] else None,
                  f"  year = {{{r['year']}}}," if r["year"] else None,
                  f"  doi = {{{r['doi']}}}," if r["doi"] else None,
                  f"  url = {{{r['oa_url']}}}," if r["oa_url"] else None, "}", ""]
    out.write_text("\n".join(x for x in lines if x is not None), encoding="utf-8")
    print(f"已存：{out}（{len(rows)} 条）")
    return 0


SAMPLE = {
    "query": "short video attention (示例，不是真实检索)", "total": 3,
    "rows": [
        {"id": "W1", "doi": "10.1000/example1", "title": "Short-form video use and sustained attention in young adults",
         "year": 2024, "date": "2024-05-01", "venue": "示例期刊", "type": "期刊论文", "cited": 12,
         "authors": "Smith J、李 明", "authors_all": ["Smith J", "李 明"], "oa": True,
         "oa_url": "（示例，不联网）", "abstract": "这是一段示例摘要。"},
    ],
}


def cmd_sample(a):
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "文献检索_示例.json")
    out.write_text(json.dumps(SAMPLE, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"已存：{out}\n跑 bib {out.name} 看 BibTeX 长什么样（示例数据，不联网）。")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    try:
        get(API + "?search=test&per-page=1&select=id")
        print("OpenAlex：连得上（免费公开接口，不用注册、不用 Key）")
    except NetError as e:
        print(f"OpenAlex：连不上——{e}")
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：可以出 Excel")
    except ImportError:
        print("openpyxl 没装：只能看终端结果，出不了 Excel")
    print("\n结论：联网就能用；中文摘要要调模型，转 hopkit-lit-daily（收费）。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="lit.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("search", help="按关键词查文献，出 Excel")
    c.add_argument("keywords", nargs="+")
    c.add_argument("--year", help="年份：2020 或 2020-2025")
    c.add_argument("--oa", action="store_true", help="只要开放获取、能直接看全文的")
    c.add_argument("--type", help="论文、综述、预印本、学位论文")
    c.add_argument("--sort", choices=["relevance", "cited", "date"], default="relevance")
    c.add_argument("--limit", type=int, default=20)
    c.add_argument("--out")
    c = s.add_parser("detail", help="查单篇详情")
    c.add_argument("key", help="DOI 或 OpenAlex 编号 W…")
    c = s.add_parser("bib", help="从检索结果的 json 出 BibTeX")
    c.add_argument("json")
    c.add_argument("--out")
    c = s.add_parser("sample", help="出一份示例 json（不联网）")
    c.add_argument("--out")
    return hk.run(p, {"search": cmd_search, "detail": cmd_detail, "bib": cmd_bib,
                      "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
