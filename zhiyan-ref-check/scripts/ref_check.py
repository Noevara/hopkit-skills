"""参考文献核验与格式化：命令行入口。

用法：
  python ref_check.py 论文.docx
  python ref_check.py 文献列表.txt --style gbt
  python ref_check.py 正文.docx --refs 文献.bib
  python ref_check.py --zotero 分类名            核验本机 Zotero 里这个分类的题录，列出 Zotero 里该补、该改的
  python ref_check.py 论文.docx --zotero 分类名  核验论文的参考文献，并和 Zotero 分类对照（引了没收、收了没引）
"""

from __future__ import annotations

import argparse
import json
import sys
import re
import threading
import unicodedata
from concurrent.futures import ThreadPoolExecutor
from difflib import SequenceMatcher
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import zy_privacy as zp  # noqa: E402
import zy_zotero as zz  # noqa: E402

from crosscheck import crosscheck  # noqa: E402
from lookup import MISMATCH, NOT_FOUND, VERIFIED, Http, NetworkDown, Sources, verify  # noqa: E402
from refparse import find_citations, read_bib, read_paragraphs, read_ris, split_document, split_entries  # noqa: E402
from report import ORDER_OF, write_all  # noqa: E402

SUPPORTED = {".docx", ".md", ".txt", ".markdown", ".bib", ".ris"}


def fail(msg: str, code: int = 1):
    print(f"[文献核验] {msg}", file=sys.stderr)
    sys.exit(code)


def load_entries(path: Path):
    suffix = path.suffix.lower()
    if suffix == ".bib":
        return read_bib(path), [], True
    if suffix == ".ris":
        return read_ris(path), [], True
    paras = read_paragraphs(path)
    body, refs = split_document(paras)
    if not refs:
        return split_entries(paras), [], False
    return split_entries(refs), body, True


# ---------------------------------------------------------------- Zotero

def zotero_items(args):
    try:
        with zz.open_from_args(args) as lib:
            items, desc, info = zz.select_from_args(lib, args)
            print(f"[文献核验] {zz.where(lib)}", file=sys.stderr)
    except zz.ZoteroError as e:
        fail(str(e))
    if not items:
        fail(f"Zotero 里{desc or '选中的范围'}没有文献")
    loose = [it for it in items if it.type == "attachment"]
    items = [it for it in items if it.type != "attachment"]
    label = info.get("collection", "").split("/")[-1] or "_".join(args.zotero_tag or []) or "文献"
    return items, loose, desc, label


def _canon(t: str) -> str:
    t = unicodedata.normalize("NFKC", t or "").lower()
    return "".join(ch for ch in t if ch.isalnum())


def _doi(d: str) -> str:
    return re.sub(r"^(https?://(dx\.)?doi\.org/|doi:\s*)", "", (d or "").strip().lower())


def same_title(a: str, b: str) -> bool:
    ca, cb = _canon(a), _canon(b)
    if len(ca) < 6 or len(cb) < 6:
        return False
    if ca == cb or (min(len(ca), len(cb)) > 15 and (ca in cb or cb in ca)):
        return True
    return SequenceMatcher(None, ca, cb, autojunk=False).ratio() >= 0.9


def match_zotero(results, items) -> tuple[dict, list]:
    """论文的每条参考文献对应 Zotero 里哪一条（DOI 一样，或题名一样）。返回（标签 → 条目，没被引的条目）。"""
    hit, used = {}, set()
    for r in results:
        e, rec = r.entry, r.record or {}
        dois = {_doi(x) for x in (e.doi, rec.get("doi")) if x}
        titles = [t for t in (e.title_guess, rec.get("title")) if t]
        for it in items:
            if (dois and _doi(it.f("DOI")) in dois) or any(same_title(t, it.title) for t in titles):
                hit[e.label] = it
                used.add(it.key)
                break
    return hit, [it for it in items if it.key not in used]


def zotero_fixes(results, items) -> list[dict]:
    """数据库核实过的，和 Zotero 里写的不一样或 Zotero 没写的：DOI、年份。"""
    out = []
    for r, it in zip(results, items):
        rec = r.record or {}
        if r.verdict not in (VERIFIED, MISMATCH) or not rec:
            continue
        if rec.get("doi") and not it.f("DOI"):
            out.append({"no": r.entry.label, "key": it.key, "title": it.title, "field": "DOI", "now": "",
                        "suggest": rec["doi"], "how": f"在 Zotero 右侧「信息」的 DOI 一栏填 {rec['doi']}"})
        y = str(rec.get("year") or "")
        if y and it.year and y != it.year and r.verdict == MISMATCH:
            out.append({"no": r.entry.label, "key": it.key, "title": it.title, "field": "年份", "now": it.year,
                        "suggest": y, "how": f"数据库里是 {y} 年；核对 PDF 后在「日期」里改"})
        if not it.year and y:
            out.append({"no": r.entry.label, "key": it.key, "title": it.title, "field": "年份", "now": "",
                        "suggest": y, "how": f"在「日期」里写 {y}"})
    return out


def zotero_md(desc, results, items, loose, fixes, paper_hit=None, uncited=None, paper_results=None) -> str:
    L = [f"# 和 Zotero 对照：{desc}", ""]
    if paper_results is not None:
        miss = [r for r in paper_results if r.entry.label not in paper_hit]
        L += [f"论文的参考文献 {len(paper_results)} 条，在这个分类里找到 {len(paper_hit)} 条；"
              f"论文引了、分类里没有的 {len(miss)} 条；分类里有、论文没引的 {len(uncited)} 篇。", ""]
        if miss:
            L += ["## 论文引了，Zotero 这个分类里没有", "", "可能收在别的分类里，或者还没加进 Zotero。", ""]
            L += [f"- [{r.entry.label}] {r.entry.raw[:100]}" for r in miss]
            L.append("")
        if uncited:
            L += ["## Zotero 这个分类里有，论文没引", "", "只是提醒：读过没引很正常；如果本来想引，看看是不是漏了。", ""]
            L += [f"- {it.author_text[:30]}（{it.year or '无年份'}）{it.title[:80]}" for it in uncited]
            L.append("")
        return "\n".join(L)
    bad = [(r, it) for r, it in zip(results, items) if r.verdict != VERIFIED]
    L += [f"共 {len(items)} 条题录，核实 {sum(1 for r in results if r.verdict == VERIFIED)} 条。"
          "下面是建议你在 Zotero 里改的地方（只列出来，没有改你的 Zotero）。", ""]
    if fixes:
        L += ["## 可以补上或改正的", "", "| 编号 | 题名 | 项目 | Zotero 里现在 | 数据库里 | 怎么改 |", "|---|---|---|---|---|---|"]
        L += [f"| {f['no']} | {zz.cell(f['title'])[:40]} | {f['field']} | {f['now'] or '（空）'} | {f['suggest']} | {zz.cell(f['how'])} |"
              for f in fixes]
        L.append("")
    if bad:
        L += ["## 没核实的", ""]
        for r, it in bad:
            L.append(f"- [{r.entry.label}] {r.verdict}：{it.title[:60]}" + (f"——{r.notes[0]}" if r.notes else ""))
        L.append("")
    if loose:
        L += ["## 没有题录的独立 PDF（没核验）", "", "在 Zotero 里右键这个 PDF →「获取 PDF 元数据」，再跑一次。", ""]
        L += [f"- {it.title[:80]}" for it in loose]
    return "\n".join(L)


def main() -> None:
    ap = argparse.ArgumentParser(description="参考文献核验与格式化")
    ap.add_argument("input", nargs="?", help="论文或文献列表：.docx / .md / .txt / .bib / .ris")
    ap.add_argument("--input", dest="input_opt", help=argparse.SUPPRESS)
    ap.add_argument("--refs", help="文献表单独放在另一个文件时，用这个参数指定（.bib/.ris/.txt/.docx）")
    ap.add_argument("--out", help="结果输出目录，默认在输入文件旁边新建「文献核验结果_文件名」")
    ap.add_argument("--style", choices=["gbt", "apa", "both"], default="both", help="输出格式，默认两种都出")
    ap.add_argument("--upper-surname", action="store_true", help="GB/T 7714 中外文作者姓氏全大写")
    ap.add_argument("--no-cache", action="store_true", help="不使用上次的查询缓存，全部重新查询")
    zp.add_args(ap, full=False)
    zz.add_args(ap)
    args = ap.parse_args()

    raw_in = args.input or args.input_opt
    zot, zot_only = None, False
    if zz.wants(args):
        zot = zotero_items(args)
    if not raw_in and zot:
        items, loose, desc, label = zot
        if not items:
            fail(f"Zotero 里{desc}只有没题录的独立 PDF，没法核验")
        out = Path(args.out).expanduser().resolve() if args.out else Path.cwd() / f"文献核验结果_Zotero_{zz.safe(label, 30)}"
        out.mkdir(parents=True, exist_ok=True)
        raw_in = str(out / "Zotero题录.bib")
        Path(raw_in).write_text(zz.to_bib(items), encoding="utf-8")
        args.out = str(out)
        zot_only = True
    if not raw_in:
        fail("请告诉我要核验哪个文件，例如：ref_check.py 论文.docx；或用 --zotero 分类名 核验 Zotero 里的题录")
    src_path = Path(raw_in).expanduser().resolve()
    if not src_path.exists():
        fail(f"找不到文件：{src_path}。请确认路径是否正确")
    if src_path.suffix.lower() == ".doc":
        fail("暂不支持 .doc 旧格式，请在 Word 里「另存为 .docx」后再试")
    if src_path.suffix.lower() == ".pdf":
        fail("暂不支持 PDF。请提供 Word（.docx）原稿，或把参考文献列表复制到 .txt 文件里再试")
    if src_path.suffix.lower() not in SUPPORTED:
        fail(f"不支持的文件类型 {src_path.suffix}，支持：.docx .md .txt .bib .ris")
    if not zot_only:
        zp.require(args, [src_path, Path(args.refs).expanduser() if args.refs else None], mode="marks")

    try:
        entries, body, found_heading = load_entries(src_path)
        if args.refs:
            ref_path = Path(args.refs).expanduser().resolve()
            if not ref_path.exists():
                fail(f"找不到文献表文件：{ref_path}")
            body = read_paragraphs(src_path) if src_path.suffix.lower() not in (".bib", ".ris") else []
            if found_heading and body:
                body = split_document(body)[0]
            entries = load_entries(ref_path)[0]
            found_heading = True
    except ValueError as e:
        fail(str(e))
    except Exception as e:  # docx 损坏等
        fail(f"读取文件失败（{e}）。如果是 Word 文件，请确认能正常打开，并另存为 .docx 后再试")

    if not entries:
        fail("没有识别到参考文献条目。请确认文档里有「参考文献」或「References」标题，"
             "或者把文献列表单独存成 .txt（每条一行）再试")
    if not found_heading and src_path.suffix.lower() in (".docx", ".md", ".txt", ".markdown"):
        print("[文献核验] 没有找到「参考文献」标题，已把整个文件当作文献列表（每段一条）", file=sys.stderr)

    out = Path(args.out).expanduser().resolve() if args.out else src_path.parent / f"文献核验结果_{src_path.stem}"
    out.mkdir(parents=True, exist_ok=True)

    cache_file = out / ".api_cache.json"
    cache = {}
    if cache_file.exists() and not args.no_cache:
        try:
            cache = json.loads(cache_file.read_text(encoding="utf-8"))
        except Exception:
            cache = {}
    http = Http(cache)
    src = Sources(http)

    total = len(entries)
    done = [0]
    lock = threading.Lock()
    print(f"[文献核验] 共 {total} 条文献，开始逐条查询数据库（每条几秒，请稍候）…", file=sys.stderr)

    def work(e):
        r = verify(e, src)
        with lock:
            done[0] += 1
            print(f"[文献核验] {done[0]}/{total}　[{e.label}] {r.verdict}", file=sys.stderr)
        return r

    try:
        with ThreadPoolExecutor(4) as ex:
            results = list(ex.map(work, entries))
    except NetworkDown:
        fail("连不上学术数据库（Crossref 等）。请检查网络；如果是在 Codex 里运行，请确认 ~/.codex/config.toml 中"
             "设置了 sandbox_mode = \"workspace-write\"，并在 [sandbox_workspace_write] 下设置 network_access = true，"
             "或者在 Codex 弹出联网请求时选择允许", 2)
    finally:
        try:
            cache_file.write_text(json.dumps(http.cache, ensure_ascii=False), encoding="utf-8")
        except Exception:
            pass

    seen = {}
    for r in results:
        rec = r.record or {}
        key = (rec.get("doi") or "").lower() or (rec.get("arxiv") or "")
        if not key or r.verdict not in (VERIFIED, MISMATCH):
            continue
        if key in seen:
            r.notes.append(f"与 [{seen[key]}] 是同一篇文献，文献表中重复，请删去其中一条并统一正文引注")
        else:
            seen[key] = r.entry.label

    if http.s2_disabled or http.openalex_disabled:
        for r in results:
            if r.verdict == NOT_FOUND and not r.entry.incomplete:
                r.notes.append("本次运行时部分备用数据库（Semantic Scholar / OpenAlex）限流未查全，过一段时间重新运行可能查到")
    cites = find_citations(body) if body else []
    has_body = bool(body) and bool(cites)
    findings, _ = crosscheck(cites, entries) if has_body else ([], set())
    styles = ["gbt", "apa"] if args.style == "both" else [args.style]
    files = write_all(out, src_path.name, results, findings, has_body, styles, args.upper_surname)

    counts = {k: sum(1 for r in results if r.verdict == k) for k in ORDER_OF}
    print(f"核验完成：共 {total} 条，" + "，".join(f"{k} {v} 条" for k, v in counts.items() if v))
    for r in results:
        if r.verdict != VERIFIED:
            note = r.notes[0] if r.notes else ""
            print(f"  [{r.entry.label}] {r.verdict}：{note[:90]}{'…' if len(note) > 90 else ''}")
    dup = [r for r in results if any("文献表中重复" in n for n in r.notes)]
    if dup:
        print("重复条目：" + "，".join(f"[{r.entry.label}]" for r in dup))
    if has_body:
        miss = [f for f in findings if f.kind.startswith("正文引了")]
        unc = [f for f in findings if f.kind.startswith("文献表里有")]
        order = [f for f in findings if f.kind == "编号顺序"]
        print(f"引注对应：正文引了但文献表没有 {len(miss)} 处，文献表有但正文没引 {len(unc)} 条"
              + ("，编号不是按首次出现顺序" if order else ""))
        for f in miss + unc:
            print(f"  {f.kind}：{f.cite}")
    elif body:
        print("引注对应：正文里没有识别到引注标记，未做对应检查")
    else:
        print("引注对应：输入只有文献列表，未做对应检查")
    if http.s2_disabled or http.openalex_disabled:
        print("提示：部分备用数据库暂时限流，已跳过；稍后重跑可能多查到几条")
    if zot:
        items, loose, desc, _ = zot
        if zot_only:
            fixes = zotero_fixes(results, items) if len(results) == len(items) else []
            md = zotero_md(desc, results, items, loose, fixes)
            keys = [{"no": r.entry.label, "key": it.key, "library_id": it.library, "verdict": r.verdict}
                    for r, it in zip(results, items)]
            print(f"Zotero：可以补上或改正的 {len(fixes)} 处（DOI、年份）" + (f"；没有题录的独立 PDF {len(loose)} 个，没核验" if loose else ""))
        else:
            hit, uncited = match_zotero(results, items)
            fixes = []
            md = zotero_md(desc, results, items, loose, fixes, hit, uncited, results)
            keys = [{"no": lb, "key": it.key, "library_id": it.library} for lb, it in hit.items()]
            print(f"和 Zotero {desc}对照：找到 {len(hit)} 条，论文引了分类里没有 {len(results) - len(hit)} 条，"
                  f"分类里有论文没引 {len(uncited)} 篇")
        (out / "和Zotero对照.md").write_text(md, encoding="utf-8")
        (out / "Zotero对照.json").write_text(json.dumps({"scope": desc, "items": keys, "fixes": fixes},
                                                       ensure_ascii=False, indent=1), encoding="utf-8")
        files += [out / "和Zotero对照.md"]
    print(f"结果目录：{out}")
    for f in files:
        print(f"  {f.name}")


if __name__ == "__main__":
    main()
