"""文献素材表：一批 PDF → 每篇一张带原文页码的素材卡 → 逐句核对 → Excel 素材表。

  extract  读 PDF、查题录、生成摘录和空白卡片（--zotero 分类：直接用本机 Zotero 里这个分类的 PDF 和题录）
  find     在原文里按关键词找句子（带页码）
  page     看原文某一页
  claim    登记要在证据矩阵里比较的观点（C1、C2…）
  check    核对卡片：摘录是否逐字在标注的页、数字有没有出处、题录是否对得上首页、证据是否指向摘录
  build    生成文献素材表.xlsx（含证据矩阵）、参考文献.ris、素材表摘要.md
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import report  # noqa: E402
import zy_privacy as zp  # noqa: E402
import zy_zotero as zz  # noqa: E402
from biblio import Lookup, short_cite, title_on_page  # noqa: E402
from cards import bib_en, bib_zh, blank_card, check_card, is_blank, load_card  # noqa: E402
from pdftext import excerpt, headings, read_pdf, flatten, refs_start, scan_folder, sentences  # noqa: E402

SETTINGS = "设置.json"
TODO = "待读清单.md"
DB_SOURCES = ("", "Crossref", "arXiv", "Zotero")
CHECKED = ("Crossref", "arXiv", "Zotero")
ZOTERO_TYPE = {"journalArticle": "journal", "magazineArticle": "journal", "preprint": "preprint", "thesis": "thesis",
               "conferencePaper": "conference", "book": "book", "bookSection": "book"}

PROBLEM = {"加密": "PDF 有打开密码", "打不开": "PDF 打不开", "扫描件": "扫描版 PDF，没有文字层", "乱码": "PDF 文字层是乱码"}
ADVICE = {
    "加密": "请用能打开它的软件另存为不加密的 PDF，再放回文件夹",
    "打不开": "文件损坏或没下载完整，请重新下载",
    "扫描件": "请先用 WPS、Acrobat 等软件的「OCR 文字识别」转成可选中文字的 PDF，再放回文件夹",
    "乱码": "没法逐字核对。请到出版社网站或知网重新下载 PDF",
}


class UserError(Exception):
    pass


def _cmd(*parts):
    sk = str(HERE.parent)
    tail = " ".join(f'"{p}"' for p in parts)
    return f'node "{sk}/scripts/zhiyan_env.mjs" run --req "{sk}/requirements.txt" "{sk}/scripts/lit_table.py" {tail}'


def nkey(pid: str):
    m = re.match(r"([A-Za-z]*)(\d+)", pid)
    return (m.group(1), int(m.group(2))) if m else (pid, 0)


# ---------- 结果目录 ----------

class Workspace:
    def __init__(self, out: Path):
        self.out = out
        self.cache = out / ".cache"
        self.cards_dir = out / "卡片"
        self.ex_dir = out / "摘录"
        path = out / SETTINGS
        if path.exists():
            try:
                self.settings = json.loads(path.read_text(encoding="utf-8-sig"))
            except json.JSONDecodeError as e:
                raise UserError(f"{path} 的 JSON 格式有误：第 {e.lineno} 行第 {e.colno} 列附近")
        else:
            self.settings = {}

    @classmethod
    def open(cls, out: str) -> "Workspace":
        p = Path(out).expanduser().resolve()
        if not (p / SETTINGS).exists():
            raise UserError(f"{p} 不是素材表的结果目录（里面没有 {SETTINGS}）。请先运行 extract：\n  {_cmd('extract', '<PDF文件夹>')}")
        return cls(p)

    @property
    def folder(self) -> Path:
        return Path(self.settings["PDF文件夹"])

    def papers(self) -> list[dict]:
        return [p for p in self.settings.get("文献", []) if p.get("状态") == "正常"]

    def paper(self, pid: str) -> dict:
        pid = pid.upper()
        for p in self.settings.get("文献", []):
            if p["编号"] == pid:
                return p
        ids = "、".join(p["编号"] for p in self.papers())
        raise UserError(f"没有编号为 {pid} 的文献。现有：{ids}")

    def save(self):
        self.settings["更新时间"] = time.strftime("%Y-%m-%d %H:%M:%S")
        (self.out / SETTINGS).write_text(json.dumps(self.settings, ensure_ascii=False, indent=2), encoding="utf-8")

    def pages(self, p: dict) -> list[str]:
        f = self.cache / "text" / f"{p['编号']}.json"
        if f.exists():
            d = json.loads(f.read_text(encoding="utf-8"))
            if d.get("md5") == p["md5"]:
                return d["pages"]
        paper = read_pdf(self.folder / p["文件"], self.folder)
        self._save_pages(p["编号"], paper)
        return paper.pages

    def _save_pages(self, pid: str, paper):
        d = self.cache / "text"
        d.mkdir(parents=True, exist_ok=True)
        (d / f"{pid}.json").write_text(json.dumps({"md5": paper.md5, "pages": paper.pages}, ensure_ascii=False),
                                       encoding="utf-8")

    def claims(self) -> dict:
        return dict(self.settings.get("观点") or {})

    def card_path(self, pid: str) -> Path:
        return self.cards_dir / f"{pid}.json"

    def load_lookup_cache(self) -> dict:
        f = self.cache / "lookup.json"
        if f.exists():
            try:
                return json.loads(f.read_text(encoding="utf-8"))
            except json.JSONDecodeError:
                pass
        return {}

    def save_lookup_cache(self, c: dict):
        self.cache.mkdir(parents=True, exist_ok=True)
        (self.cache / "lookup.json").write_text(json.dumps(c, ensure_ascii=False), encoding="utf-8")


# ---------- extract ----------

def from_zotero(a) -> Path:
    """--zotero：把分类里的 PDF 复制到一个文件夹（连同 清单.json），返回这个文件夹。"""
    try:
        with zz.open_from_args(a) as lib:
            items, desc, info = zz.select_from_args(lib, a)
            if not items:
                raise UserError(f"Zotero 里{desc or '选中的范围'}没有文献")
            label = info.get("collection", "").split("/")[-1] or "_".join(a.zotero_tag or []) \
                or (Path(a.zotero_export).stem if lib.export else "") or "文献"
            folder = Path(a.folder or f"Zotero_{zz.safe(label, 30)}").expanduser().resolve()
            print(zz.where(lib))
            print(f"正在从 Zotero 复制{desc}的 PDF 到「{folder}」……", flush=True)
            rows, _, _ = zz.pick(lib, items, folder, desc, info, tool="lit_table extract --zotero")
    except zz.ZoteroError as e:
        raise UserError(str(e))
    n = sum(1 for r in rows if r["files"])
    print(f"{desc}共 {len(rows)} 篇，有 PDF 的 {n} 篇。PDF 是复制出来的，Zotero 里的原文件没动。")
    return folder


def zotero_rec(row: dict) -> dict:
    r = row.get("record") or {}
    return {"title": r.get("title", ""), "authors": r.get("authors") or [], "year": r.get("year"),
            "venue": r.get("venue", ""), "volume": r.get("volume", ""), "issue": r.get("issue", ""),
            "pages": r.get("pages", ""), "doi": r.get("doi", ""),
            "type": ZOTERO_TYPE.get(r.get("zotero_type", ""), ""), "verified_by": "Zotero"}


def cmd_extract(a):
    if zz.wants(a):
        a.folder = str(from_zotero(a))
    elif not a.folder:
        raise UserError("请写 PDF 文件夹，或用 --zotero 分类名 直接取 Zotero 里的文献（Zotero 不在这台电脑上时，"
                        "用 --zotero-export 交 Zotero 导出的 Zotero RDF 文件夹）")
    folder = Path(a.folder).expanduser().resolve()
    if not folder.is_dir():
        raise UserError(f"找不到文件夹：{folder}")
    zp.require(a, [folder], mode="marks")
    out = Path(a.out).expanduser().resolve() if a.out else folder.parent / f"文献素材表_{folder.name}"
    out.mkdir(parents=True, exist_ok=True)
    ws = Workspace(out)
    s = ws.settings
    if s.get("PDF文件夹") and Path(s["PDF文件夹"]) != folder:
        raise UserError(f"这个结果目录对应的是另一个文件夹：{s['PDF文件夹']}。请用 --out 换一个结果目录")
    s["PDF文件夹"] = str(folder)
    s.setdefault("创建时间", time.strftime("%Y-%m-%d %H:%M:%S"))
    if a.topic:
        s["研究主题"] = a.topic.strip()
    s.setdefault("研究主题", "")
    known = {p["md5"]: p for p in s.get("文献", [])}
    papers_list = s.setdefault("文献", [])

    pdfs, others = scan_folder(folder, [out])
    manifest = zz.read_manifest(folder)
    zrows = {}
    if manifest:
        others = [(rel, why) for rel, why in others if not zz.is_aux(rel)]
        for r in manifest["items"]:
            for f in r.get("files", []):
                zrows[f["file"]] = r
    problems = [{"文件": rel, "原因": why, "怎么办": ""} for rel, why in others]
    if manifest:
        for r in manifest["items"]:
            if not r.get("files"):
                problems.append({"文件": f"Zotero 第 {r['no']} 篇《{r['title'][:40]}》", "原因": f"没有 PDF（{r['status']}）",
                                 "怎么办": r.get("fix", "")})
        s["Zotero"] = {k: manifest.get(k) for k in ("scope", "collection", "collection_key", "library",
                                                     "library_id", "group_id", "zotero_dir", "export")}
    if not pdfs:
        raise UserError(f"{folder} 里没有 PDF 文件" + ("（" + "；".join(f"{r}：{w}" for r, w in others[:5]) + "）" if others else ""))
    print(f"找到 {len(pdfs)} 个 PDF，正在读取……", flush=True)

    seen_md5: dict[str, str] = {}
    present = set()
    new, todo_lookup, loaded = [], [], []
    next_no = max([nkey(p["编号"])[1] for p in papers_list] + [len(manifest["items"]) if manifest else 0]) + 1
    width = max(2, len(str(len(manifest["items"]) if manifest else next_no + len(pdfs))))
    for path in pdfs:
        rel = str(path.relative_to(folder))
        paper = read_pdf(path, folder)
        if paper.md5 in seen_md5:
            problems.append({"文件": rel, "原因": f"与 {seen_md5[paper.md5]} 是同一个文件", "怎么办": "已跳过，可以删掉这个副本"})
            continue
        if paper.problem:
            problems.append({"文件": rel, "原因": PROBLEM.get(paper.problem, paper.problem), "怎么办": ADVICE.get(paper.problem, "")})
            continue
        if paper.md5 in known:
            p = known[paper.md5]
            p["文件"], p["状态"] = rel, "正常"
        else:
            # 从 Zotero 复制来的：编号跟文件名前面的序号一致（01_….pdf 是 P01）
            zr = zrows.get(rel)
            if zr and zr["no"] not in {nkey(x["编号"])[1] for x in papers_list}:
                pid = f"P{zr['no']:0{width}d}"
            else:
                pid = f"P{next_no:0{width}d}"
                next_no += 1
            p = {"编号": pid, "文件": rel, "md5": paper.md5, "状态": "正常"}
            papers_list.append(p)
            new.append(p["编号"])
        p["页数"], p["字符数"] = paper.n_pages, paper.chars
        zr = zrows.get(rel)
        if zr:
            att = next((f.get("attachment_key") for f in zr.get("files", []) if f.get("file") == rel), "")
            p["Zotero"] = {"key": zr["key"], "library_id": zr.get("library_id"), **({"att": att} if att else {})}
        else:
            p.pop("Zotero", None)
        seen_md5[paper.md5] = p["编号"]
        present.add(p["编号"])
        ws._save_pages(p["编号"], paper)
        loaded.append((p, paper))
        card, _ = load_card(ws.card_path(p["编号"]))
        # 成功的查询有缓存，重跑只会补查上次没连上的；首页来源是用户自己填的，不再查
        if card is None or ((card.get("题录") or {}).get("题录来源") or "") in DB_SOURCES:
            todo_lookup.append((p, paper))
    for p in papers_list:
        if p["编号"] not in present and p.get("状态") == "正常":
            p["状态"] = "文件不在了"

    # 题录
    recs = {}
    if todo_lookup:
        cache = ws.load_lookup_cache()
        lk = Lookup(cache, offline=a.offline)
        if not a.offline:
            print(f"正在到 Crossref、arXiv 查 {len(todo_lookup)} 篇的题录……", flush=True)
        zr_of = {p["编号"]: zrows.get(p["文件"]) for p, _ in todo_lookup}
        zrec = {k: (v.get("record") or {}) for k, v in zr_of.items() if v}
        recs = lk.resolve([{"id": p["编号"], "doi": paper.doi or zrec.get(p["编号"], {}).get("doi", ""), "arxiv": paper.arxiv,
                            "title_guess": paper.meta.get("Title", "") or zrec.get(p["编号"], {}).get("title", ""),
                            "head": "\n".join(paper.pages[:2])[:4000]}
                           for p, paper in todo_lookup])
        ws.save_lookup_cache(cache)
        if lk.failed:
            print(f"注意：有 {lk.failed} 次查询没连上数据库。请检查网络后重新运行 extract，只会补查没查到的；已填写的卡片内容不受影响。")
        # 数据库里没查到的（中文文献多是这样）：用 Zotero 里的题录，题名要印在 PDF 首页上才用
        for p, paper in todo_lookup:
            zr = zr_of.get(p["编号"])
            if p["编号"] in recs or not zr:
                continue
            rec = zotero_rec(zr)
            if rec["title"] and title_on_page(rec["title"], "\n".join(paper.pages[:2])):
                recs[p["编号"]] = rec

    # 摘录和空白卡
    ws.cards_dir.mkdir(exist_ok=True)
    ws.ex_dir.mkdir(exist_ok=True)
    titles: dict[str, str] = {}
    for p, paper in loaded:
        pid = p["编号"]
        cp = ws.card_path(pid)
        rec = recs.get(pid)
        if rec is None:
            card, _ = load_card(cp)
            b = (card or {}).get("题录") or {}
            if b.get("题录来源") and b.get("题录来源") != "首页":
                rec = bib_en(card)
        if not cp.exists():
            cp.write_text(json.dumps(blank_card(pid, p["文件"], rec), ensure_ascii=False, indent=2), encoding="utf-8")
        else:
            card, _ = load_card(cp)
            old = (card or {}).get("题录") or {}
            src = old.get("题录来源", "")
            if card and rec and (src in CHECKED or (not src and not old.get("题名"))) \
                    and bib_zh(rec) != old:
                card["题录"] = bib_zh(rec)
                cp.write_text(json.dumps(card, ensure_ascii=False, indent=2), encoding="utf-8")
        text, hs = excerpt(paper, a.budget)
        (ws.ex_dir / f"{pid}.md").write_text(_excerpt_doc(p, paper, rec, text, hs, zrows.get(p["文件"])), encoding="utf-8")
    for p in ws.papers():
        card, _ = load_card(ws.card_path(p["编号"]))
        t = ((card or {}).get("题录") or {}).get("题名", "")
        if t:
            from quote_check import canon
            k = canon(t)
            if k in titles:
                problems.append({"文件": p["文件"], "原因": f"可能与 {titles[k]} 是同一篇文章（题名相同，文件不同）",
                                 "怎么办": "如果是同一篇的不同版本，保留正式发表的那个，删掉另一个后重新运行 extract"})
            else:
                titles[k] = p["编号"]
    s["未处理"] = problems
    ws.save()
    write_todo(ws)

    ok = ws.papers()
    srcs = [((load_card(ws.card_path(p["编号"]))[0] or {}).get("题录") or {}).get("题录来源") for p in ok]
    found = sum(1 for x in srcs if x in ("Crossref", "arXiv"))
    from_z = sum(1 for x in srcs if x == "Zotero")
    print(f"\n结果目录：{out}")
    print(f"可以整理的 PDF：{len(ok)} 篇（本次新增 {len(new)} 篇）；题录已从数据库核实 {found} 篇"
          + (f"，用 Zotero 里的题录 {from_z} 篇" if from_z else "")
          + f"，其余 {len(ok) - found - from_z} 篇需照首页填写")
    if problems:
        print(f"没有处理的文件 {len(problems)} 个：")
        for pr in problems:
            print(f"  - {pr['文件']}：{pr['原因']}" + (f"。{pr['怎么办']}" if pr["怎么办"] else ""))
    if not s["研究主题"]:
        print("\n还没有填研究主题。请先问清用户的研究问题，再用 --topic 重新运行 extract（已读过的不会重复读取）。")
    print(f"\n下一步：逐篇读「摘录/编号.md」，填写「卡片/编号.json」，每填完几篇运行一次 check。")
    print(f"  {_cmd('check', out)}")


def _excerpt_doc(p, paper, rec, text, hs, zrow=None) -> str:
    pid = p["编号"]
    lines = [f"# {pid} 摘录", "", f"- 文件：{p['文件']}（共 {paper.n_pages} 页）"]
    if rec:
        b = rec
        how = "取自用户的 Zotero 文献库，题名已和首页对上" if b["verified_by"] == "Zotero" else f"{b['verified_by']} 已核实"
        lines.append(f"- 题录（{how}）：{short_cite(b)} {b['title']}. {b.get('venue', '')}"
                     + (f". DOI: {b['doi']}" if b.get("doi") else "") + (f"。{b['note']}" if b.get("note") else ""))
    else:
        lines.append("- 题录：数据库里没查到，请照下面第 1 页的内容填写题名、作者、年份、来源，「题录来源」写「首页」")
        if zrow and (zrow.get("record") or {}).get("title"):
            lines.append(f"  （Zotero 里这篇的题名是「{zrow['record']['title'][:80]}」，和 PDF 首页对不上，以首页为准）")
    marks = (zrow or {}).get("annotations") or []
    if marks:
        lines.append("- 用户在 Zotero 里做的高亮和批注（他自己挑的重点，整理时优先看；摘录仍要从原文逐字复制、核对页码）：")
        lines += [f"  - {m}" for m in marks]
    rs = refs_start(paper.pages, hs)
    toc = [h for h in hs if h.level == 1 or h.kind in ("limitation", "conclusion")]
    if toc:
        lines.append("- 识别到的章节：" + "；".join(f"第 {h.page} 页 {h.text}" for h in toc[:30]))
    if rs:
        title = paper.pages[rs[0] - 1].split("\n")[rs[1]].strip()
        lines.append(f"- 参考文献从第 {rs[0]} 页的「{title}」开始，摘录不要取这之后的内容")
    if paper.n_pages >= 60:
        lines.append("- 页数较多（可能是学位论文或书），下面只摘了开头、各章开头和结论；需要细节请用 find / page")
    lines += [
        "",
        "以下是自动摘取的片段，不是全文，「……」表示中间有省略。填卡片时，摘录要从这里（或 find / page 的输出）逐字复制，"
        "页码以【第 n 页】为准。片段里找不到的信息，用 find 按关键词查原文，或用 page 看整页。",
        "",
        "---",
        text,
    ]
    return "\n".join(lines)


def write_todo(ws: Workspace, results: dict | None = None):
    rows = ["# 待读清单", "", f"研究主题：{ws.settings.get('研究主题') or '（未填写）'}", "",
            "| 编号 | 文件 | 页数 | 题录 | 卡片 |", "|---|---|---|---|---|"]
    for p in sorted(ws.papers(), key=lambda x: nkey(x["编号"])):
        card, err = load_card(ws.card_path(p["编号"]))
        b = bib_en(card) if card else {}
        cite = short_cite(b) if b.get("title") else "（待填）"
        src = b.get("verified_by") or "未核实"
        if results and p["编号"] in results:
            st = results[p["编号"]].summary()
        else:
            st = "格式有误" if err else ("待填写" if is_blank(card) else "已填写，未核对")
        rows.append(f"| {p['编号']} | {p['文件']} | {p.get('页数', '')} | {cite}（{src}） | {st} |")
    gone = [p for p in ws.settings.get("文献", []) if p.get("状态") != "正常"]
    if gone:
        rows += ["", "PDF 已不在文件夹里（卡片保留，但不计入素材表）：" + "、".join(p["编号"] for p in gone)]
    (ws.out / TODO).write_text("\n".join(rows) + "\n", encoding="utf-8")


# ---------- find / page ----------

def cmd_find(a):
    ws = Workspace.open(a.out)
    targets = ws.papers() if a.id.lower() == "all" else [ws.paper(a.id)]
    words = [w.lower() for w in a.words]
    total = 0
    for p in sorted(targets, key=lambda x: nkey(x["编号"])):
        pages = ws.pages(p)
        hits = []
        for i, text in enumerate(pages, 1):
            for _, _, sent in sentences(flatten(text)):
                low = sent.lower()
                if all(w in low for w in words) and len(sent) >= 8:
                    hits.append((i, sent[:600]))
        if not hits:
            continue
        print(f"\n== {p['编号']}（{p['文件']}）：{len(hits)} 处" + ("，只列前 15 处" if len(hits) > 15 else ""))
        for i, sent in hits[:15]:
            print(f"【第 {i} 页】{sent}")
        total += len(hits)
        if total >= 60:
            print("\n结果太多，请多加一个关键词缩小范围")
            break
    if not total:
        print("原文里没有同时包含这些词的句子。可以换个说法、减少关键词，或用 page 直接看某一页")


def cmd_page(a):
    ws = Workspace.open(a.out)
    p = ws.paper(a.id)
    pages = ws.pages(p)
    m = re.fullmatch(r"(\d+)(?:\s*[-–~]\s*(\d+))?", a.page.strip())
    if not m:
        raise UserError("页码写成 5 或 5-6 这样")
    lo, hi = int(m[1]), int(m[2] or m[1])
    if lo < 1 or hi > len(pages) or lo > hi:
        raise UserError(f"{p['编号']} 共 {len(pages)} 页，页码超出范围")
    if hi - lo > 2:
        raise UserError("一次最多看 3 页")
    for i in range(lo, hi + 1):
        print(f"【第 {i} 页】\n{pages[i - 1]}\n")


# ---------- check / build ----------

def cmd_claim(a):
    ws = Workspace.open(a.out)
    claims = ws.claims()
    changed = False
    for cid in a.remove or []:
        cid = cid.upper()
        if cid not in claims:
            raise UserError(f"没有编号为 {cid} 的观点。现有：{'、'.join(claims) or '无'}")
        del claims[cid]
        changed = True
    for cid, text in a.edit or []:
        cid = cid.upper()
        if cid not in claims:
            raise UserError(f"没有编号为 {cid} 的观点。现有：{'、'.join(claims) or '无'}")
        claims[cid] = text.strip()
        changed = True
    used = [int(c[1:]) for c in claims if re.fullmatch(r"C\d+", c)] + [int(c[1:]) for c in ws.settings.get("观点编号", [])]
    n = max(used, default=0)
    for text in a.add or []:
        text = text.strip()
        if not text:
            continue
        if text in claims.values():
            print(f"已经有这个观点了：{text}")
            continue
        n += 1
        claims[f"C{n}"] = text
        changed = True
    if changed:
        # 删掉的编号不再复用，免得卡片里的旧编号指到新观点上
        ws.settings["观点编号"] = sorted({*ws.settings.get("观点编号", []), *claims}, key=nkey)
        ws.settings["观点"] = claims
        ws.save()
    if not claims:
        print("还没有登记观点。用 --add 登记要比较的观点，例如：")
        print(f"  {_cmd('claim', ws.out)} --add \"移动金融使用提高农村家庭创业概率\"")
        return
    print("观点清单：")
    for c, t in claims.items():
        print(f"  {c}：{t}")
    if changed:
        print(f"\n下一步：在相关卡片的「证据」里标注每篇对这些观点的方向和出处，再运行 check。")


def run_checks(ws: Workspace, only: list[str] | None = None) -> tuple[dict, dict]:
    cards, results = {}, {}
    topic = ws.settings.get("研究主题", "")
    for p in ws.papers():
        pid = p["编号"]
        if only and pid not in only:
            continue
        card, err = load_card(ws.card_path(pid))
        pages = ws.pages(p)
        rs = refs_start(pages, headings(pages))
        cards[pid] = card if card else {"编号": pid, "文件": p["文件"]}
        if card is not None and not card.get("文件"):
            card["文件"] = p["文件"]
        results[pid] = check_card(card, err, pid, pages, rs, topic, ws.claims())
    return cards, results


def cmd_check(a):
    ws = Workspace.open(a.out)
    only = [x.upper() for x in a.ids] if a.ids else None
    if only:
        for x in only:
            ws.paper(x)
    cards, results = run_checks(ws, only)
    write_todo(ws, results if not only else None)
    blank = [p for p, r in results.items() if not r.filled]
    good = [p for p, r in results.items() if r.ok and not r.warnings]
    for pid in sorted(results, key=nkey):
        r = results[pid]
        if not r.filled or (r.ok and not r.warnings):
            continue
        b = bib_en(cards[pid])
        print(f"\n{pid}" + (f" {short_cite(b)}" if b.get("title") else "") + f"：{r.summary()}")
        for e in r.errors:
            print(f"  要改：{e}")
        for w in r.warnings:
            print(f"  提醒：{w}")
    nq = sum(len(r.quotes) for r in results.values())
    print(f"\n核对了 {len(results) - len(blank)} 张卡片、{nq} 句摘录：{len(good)} 张全部通过，"
          f"{sum(1 for r in results.values() if r.filled and r.errors)} 张要改，"
          f"{sum(1 for r in results.values() if r.ok and r.warnings)} 张有提醒" + (f"；还有 {len(blank)} 张没填：{'、'.join(sorted(blank, key=nkey))}" if blank else ""))
    claims = ws.claims()
    if claims and not only:
        ev = report.evidence_items(cards, results, claims)
        print("\n证据矩阵：")
        for c, t in claims.items():
            print(f"  {c} {t}：{report.evidence_tally(ev[c])}")
            for f in report.evidence_flags(ev[c]):
                print(f"    ⚠ {f}")
    if all(r.ok for r in results.values()):
        print(f"全部卡片已通过，可以生成素材表：\n  {_cmd('build', ws.out)}")


def cmd_build(a):
    ws = Workspace.open(a.out)
    cards, results = run_checks(ws)
    filled = sorted([p for p, r in results.items() if r.filled], key=nkey)
    if not filled:
        raise UserError("还没有填写任何卡片，请先填写「卡片」文件夹里的 JSON")
    seed = ws.settings.get("创建时间", "")
    spot = report.spot_sample(filled, seed, ws.settings.get("抽查", []))
    ws.settings["抽查"] = spot
    ws.save()
    problems = list(ws.settings.get("未处理", []))
    for p in ws.settings.get("文献", []):
        if p.get("状态") != "正常":
            problems.append({"文件": p["文件"], "原因": "PDF 已不在文件夹里", "怎么办": f"卡片 {p['编号']} 保留在「卡片」文件夹，但没有计入素材表"})
    claims = ws.claims()
    path, reasons = report.write_excel(ws.out, ws.folder, ws.settings, cards, results, spot, problems, claims)
    n_ris = report.write_ris(ws.out, cards)
    md = report.summary_md(ws.settings, cards, results, reasons, problems, n_ris, claims)
    (ws.out / report.SUMMARY).write_text(md, encoding="utf-8")
    write_todo(ws, results)
    zn = report.zotero_notes(ws.out, ws.settings, cards, results, claims)
    ob_dir = None
    if a.obsidian:
        import zy_obsidian
        ob_dir = str(zy_obsidian.target(a.obsidian, ws.out.name))
        ws.settings["Obsidian"] = ob_dir
        ws.save()
    elif ws.settings.get("Obsidian") and not a.no_obsidian:
        ob_dir = ws.settings["Obsidian"]
    print(md)
    print(f"已生成：\n  {path}\n  {ws.out / report.RIS}\n  {ws.out / report.SUMMARY}")
    if ob_dir:
        notes = report.obsidian_notes(Path(ob_dir), ws.out, ws.folder, ws.settings, cards, results, claims)
        print("\n" + notes.report())
        if not a.obsidian:
            print("  （上次指定过这个笔记文件夹，这次照样更新了；不想更新加 --no-obsidian）")
    if zn and zn["notes"]:
        print(f"\n这 {len(zn['notes'])} 篇的卡片可以作为笔记写回 Zotero（挂在对应文献下面）"
              + (f"；没通过核对的 {len(zn['skipped'])} 篇不写" if zn["skipped"] else "")
              + f"。要写的话先出改动清单：zotero_tool.py plan --cards \"{ws.out}\"")


def main(argv=None):
    ap = argparse.ArgumentParser(prog="lit_table.py", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    e = sub.add_parser("extract", help="读 PDF、查题录、生成摘录和空白卡片")
    e.add_argument("folder", nargs="?", help="放 PDF 的文件夹（含子文件夹）；用 --zotero 时是复制 PDF 的去处，"
                   "默认在当前目录建「Zotero_分类名」")
    e.add_argument("--out", help="结果目录，默认在 PDF 文件夹旁边新建「文献素材表_文件夹名」")
    e.add_argument("--topic", help="你的研究问题或主题，用于判断分类层和「与我的关系」")
    e.add_argument("--offline", action="store_true", help="不联网查题录")
    e.add_argument("--budget", type=int, default=14000, help="每篇摘录的最大字符数，默认 14000")
    zp.add_args(e, full=False)
    zz.add_args(e)
    f = sub.add_parser("find", help="在原文里按关键词找句子")
    f.add_argument("out", help="结果目录")
    f.add_argument("id", help="文献编号，如 P03；all 表示所有文献")
    f.add_argument("words", nargs="+", help="关键词，多个词表示同时包含")
    g = sub.add_parser("page", help="看原文某一页（最多 3 页）")
    g.add_argument("out")
    g.add_argument("id")
    g.add_argument("page", help="页码，如 5 或 5-6")
    m = sub.add_parser("claim", help="登记要在证据矩阵里比较的观点")
    m.add_argument("out", help="结果目录")
    m.add_argument("--add", action="append", metavar="观点", help="新增一个观点，自动编号 C1、C2…，可写多次")
    m.add_argument("--edit", nargs=2, action="append", metavar=("编号", "观点"), help="改写某个观点的文字")
    m.add_argument("--remove", action="append", metavar="编号", help="删掉某个观点（编号不再复用）")
    c = sub.add_parser("check", help="核对卡片")
    c.add_argument("out", help="结果目录")
    c.add_argument("ids", nargs="*", help="只核对这几篇，如 P01 P02；不写则全部核对")
    b = sub.add_parser("build", help="生成文献素材表.xlsx、参考文献.ris、素材表摘要.md")
    b.add_argument("out", help="结果目录")
    b.add_argument("--obsidian", metavar="笔记文件夹", help="同时把核对通过的卡片写成 Obsidian 笔记（每篇一篇加一篇总览）；"
                   "给笔记库根目录时在里面建「文献素材表_…」子文件夹。记住这个文件夹，以后 build 自动更新")
    b.add_argument("--no-obsidian", action="store_true", help="这次不更新 Obsidian 笔记")
    a = ap.parse_args(argv)
    try:
        {"extract": cmd_extract, "find": cmd_find, "page": cmd_page, "claim": cmd_claim, "check": cmd_check,
         "build": cmd_build}[a.cmd](a)
    except UserError as err:
        print(f"出错了：{err}", file=sys.stderr)
        return 2
    except PermissionError as err:
        name = Path(err.filename or "").name
        print(f"出错了：没法写入 {err.filename}。" + ("如果这个文件正在 Excel / WPS 里打开，请先关掉再运行。" if name.endswith(".xlsx") else ""),
              file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
