"""EndNote 文献库助手（只读 EndNote 个人图书馆，不改库）。

  list [--library 库]
        列出组集、组（智能组单独标出）、标签，每项几篇、本机有 PDF 的几篇；未归档和回收站各几篇
  pick [组名] [--set 组集] [--tag 标签 ...] [--unfiled] [--library 库] [--all-pdf] [--out 文件夹] [--obsidian 笔记文件夹]
        把一个组（或整个组集、带某标签的、未归档的）文献 PDF 复制出来，改名成「01_作者_年份_题名.pdf」，
        同时出 清单.xlsx、清单.md、清单.json、题录.ris、题录.bib、我的高亮和笔记.md；
        没有 PDF 的逐条写明原因和在 EndNote 里怎么补；加 --obsidian 时每篇再写一篇 Obsidian 读书笔记
  check [组名] [--set 组集] [--tag 标签 ...] [--all] [--library 库]
        体检：重复记录、中文文献语种空着或写成 English、几位作者挤在一行、缺年份或期刊、题录不全、
        没有 PDF、扫描件、失效的附件链接、不在任何组；出 体检报告.xlsx、体检报告.md、体检.json，只报告，不改
  doctor
        查依赖、找 EndNote 库（不联网、不扣费）

--library 可以是 xxx.enl、xxx.Data 文件夹，或别人发来的 xxx.enlx 压缩包；不写时在「文稿 / 桌面 / 下载」里找。
退出码 0 完成，1 出错（看提示）。EndNote 开着也能用：先把库复制一份再读，原库不动。
"""
from __future__ import annotations

import argparse
import datetime as _dt
import json
import re
import sys
import unicodedata
from collections import Counter
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import zy_endnote as en  # noqa: E402
import zy_zotero as zz  # noqa: E402
from zy_endnote import EndNoteError, EndNoteLibrary  # noqa: E402
from zy_zotero import CJK, Item, ZoteroError  # noqa: E402

UserError = EndNoteError
where = en.where
_cell = zz.cell


def short_title(t: str, cjk: int = 40, latin: int = 70) -> str:
    """表格里放的短题名：中文按字数截，英文在词边界截，截了加「…」。"""
    t = (t or "").strip()
    if CJK.search(t):
        return t if len(t) <= cjk else t[:cjk] + "…"
    if len(t) <= latin:
        return t
    cut = t[:latin].rsplit(" ", 1)[0].rstrip(" ,:;-–—")
    return (cut or t[:latin]) + "…"


def open_lib(a) -> EndNoteLibrary:
    return EndNoteLibrary(getattr(a, "library", None))


def select(lib: EndNoteLibrary, a, allow_all=False):
    return en.select(lib, getattr(a, "group", None), getattr(a, "set", None), getattr(a, "tag", None),
                     getattr(a, "all", False), allow_all, getattr(a, "unfiled", False))


def _count(lib: EndNoteLibrary, ids) -> str:
    n, p = lib.counts(ids)
    return f"{n} 篇，本机有 PDF 的 {p} 篇"


# ---------------------------------------------------------------- list

def cmd_list(a) -> int:
    with open_lib(a) as lib:
        print(where(lib))

        def show(g, indent="  "):
            if g.kind == "smart":
                print(f"{indent}{g.name}〔智能组〕（{_count(lib, g.members)}；成员是 EndNote 上次算好存下的）")
            else:
                print(f"{indent}{g.name}（{_count(lib, g.members)}）")

        in_set = set()
        for s in lib.sets:
            print()
            if not s.groups:
                print(f"组集「{s.name}」（空）")
                continue
            print(f"组集「{s.name}」（{len(s.groups)} 个组，合计 {_count(lib, lib.set_members(s))}）")
            for gid in s.groups:
                show(lib.groups[gid])
                in_set.add(gid)
        loose = [g for g in lib.ordered_groups() if g.id not in in_set]
        if loose:
            print()
            print("不在组集里的组" if lib.sets else "组")
            for g in loose:
                show(g)
        if not lib.groups:
            print("\n（这个库里没有建组）")
        if lib.tags:
            print()
            print("标签")
            for t in lib.tags.values():
                print(f"  {t.name}（{_count(lib, lib.tagged([t]))}）")
        print()
        un = lib.unfiled()
        if lib.groups:
            print(f"未归档（不在任何组里）：{len(un)} 篇")
        if lib.trash:
            print(f"回收站：{len(lib.trash)} 篇（不算进上面的数）")
    return 0


# ---------------------------------------------------------------- pick

def _label(info: dict, a, desc: str) -> str:
    return info.get("group") or info.get("group_set") or "_".join(a.tag or []) \
        or ("未归档" if getattr(a, "unfiled", False) else "") or "文献"


def cmd_pick(a) -> int:
    with open_lib(a) as lib:
        items, desc, info = select(lib, a)
        if not items:
            raise UserError(f"{desc or '选中的范围'}里没有文献。")
        label = _label(info, a, desc)
        out = Path(a.out or f"EndNote_{zz.safe(label, 30)}").expanduser()
        rows, removed, has_hl = en.pick(lib, items, out, desc, info, a.all_pdf)
        write_pick_xlsx(out / "清单.xlsx", rows, desc)
        summary = pick_md(rows, desc, out, has_hl, info)
        (out / "清单.md").write_text(summary, encoding="utf-8")
        print(where(lib))
        print(summary)
        if removed:
            print(f"\n（上次复制出来、这次不在范围里的 {removed} 个文件已删掉；EndNote 里的原文件没动）")
        if a.obsidian:
            import zy_obsidian as ob
            notes = reading_notes(lib, items, rows, out, ob.target(a.obsidian, out.name), desc, label)
            print("\n" + notes.report())
    return 0


def pick_md(rows: list[dict], desc: str, out: Path, has_hl: bool, info: dict | None = None) -> str:
    ok = [r for r in rows if r["files"] and r["status"] == "有"]
    warn = [r for r in rows if r["files"] and r["status"] != "有"]
    bad = [r for r in rows if not r["files"]]
    L = [f"# {desc}：{len(rows)} 篇", "",
         f"复制出 {sum(len(r['files']) for r in rows)} 个 PDF 到「{out}」，能直接读的 {len(ok)} 篇；"
         f"有 PDF 但读不了字的 {len(warn)} 篇；没有 PDF 的 {len(bad)} 篇。", ""]
    if info and info.get("note"):
        L += [f"注意：{info['note']}。", ""]
    L += ["文件夹里还有：清单.xlsx（每篇的题录、文件名、状态）、题录.ris 和 题录.bib（可导入 EndNote、Zotero、知网研学）"
          + ("、我的高亮和笔记.md" if has_hl else "") + "。", ""]
    if warn or bad:
        L += ["## 要你补的", "", "| 编号 | 题名 | 情况 | 怎么补 |", "|---|---|---|---|"]
        L += [f"| {r['no']:02d} | {_cell(short_title(r['title']))} | {r['status']} | {_cell(r['fix'])} |"
              for r in rows if r in warn or r in bad] + [""]
        L.append("在 EndNote 里补好、存盘以后再跑一次同样的命令，清单会更新，已复制的不会重复。")
    more = [r for r in rows if r.get("more_pdfs")]
    if more:
        L += ["", f"有 {len(more)} 篇不止一个 PDF（附录、补充材料等），只复制了主文；要全部复制加 --all-pdf。"]
    broken = [r for r in rows if r.get("broken_links")]
    if broken:
        L += ["", f"有 {len(broken)} 篇除了能用的 PDF，附件栏里还有失效的链接（文件已经不在原位置），不影响这次取文献；"
              "想清理的话在 EndNote 里用「个人图书馆 → 移除失效的附件链接...」。"]
    return "\n".join(L)


def reading_notes(lib: EndNoteLibrary, items: list[Item], rows: list[dict], out: Path, folder: Path, desc: str,
                  label: str):
    """每篇一篇 Obsidian 读书笔记（题录、摘要、PDF 里的高亮批注、研究笔记和注释），外加一篇清单。"""
    import zy_obsidian as ob
    notes = ob.Notes(folder)
    rec = [r["record"] for r in rows]
    cites = [ob.cite(x["authors"], x["year"]) for x in rec]
    names = ob.unique([ob.safe_name(f"{c} {r['title'] or '无题名'}", 70) for c, r in zip(cites, rows)])
    index = ob.safe_name(f"文献清单｜{label}", 60)
    for it, r, x, c, name in zip(items, rows, rec, cites, names):
        main = r["files"][0] if r["files"] else None
        main_pdf = out / main["file"] if main else None

        def page_link(att_key: str, page, text: str = "") -> str:
            return notes.pdf(main_pdf if main and att_key == main["attachment_key"] else None, page, text)

        fm = {"title": r["title"], "authors": x["authors"], "year": x["year"] or "", "journal": x["venue"],
              "doi": x["doi"], "url": x["url"], "EndNote 组": r["collections"], "PDF": r["status"],
              "tags": ["文献"] + [t for t in (ob.tag(t) for t in r["tags"] + r.get("keywords", [])) if t],
              "aliases": [c]}
        L = [f"# {ob.one_line(r['title']) or '（无题名）'}", ""]
        meta = "，".join(str(v) for v in (r["authors"], r["year"], r["source"],
                                          f"DOI {r['doi']}" if r["doi"] else "") if v)
        if meta:
            L += [meta, ""]
        links = [page_link(main["attachment_key"], None)] if main else []
        if r["url"] and not main:
            links.append(f"[网页]({r['url']})")
        L += [" · ".join(links) if links else "", "", f"清单：{notes.link(index)}", ""]
        if not r["files"] or r["status"] != "有":
            L += [f"> [!warning] PDF：{r['status']}", f"> {r['fix']}", ""]
        if x["abstract"]:
            L += ["## 摘要", "", x["abstract"].strip(), ""]
        ann = [(att, y) for att in it.attachments for y in att.annotations if y.text or y.comment]
        if ann:
            L += ["## 我在 EndNote 里的高亮和批注", ""]
            for att, y in ann:
                page = y.page_index + 1 if y.page_index is not None else None
                ptxt = en.page_text(y)
                where_ = page_link(att.key, page, ptxt) if page else ptxt
                if y.text:
                    L += ob.quote(ob.one_line(y.text) + (f"（{where_}）" if where_ else ""))
                if y.comment:
                    L.append(("" if y.text or not where_ else f"{where_} ") + f"**批注**：{ob.one_line(y.comment)}")
                L.append("")
        if it.notes:
            L += ["## EndNote 里的笔记", ""]
            for n in it.notes:
                head, _, body = n.partition("\n")
                L += [f"### {head.strip('【】')}", ""]
                L += [("\\" + ln if ln.startswith("#") else ln) for ln in body.splitlines()] + [""]
        L.append("*从 EndNote 取出（只读），再取一次会按 EndNote 里的最新内容更新上面这些；自己的想法写在「我的笔记」下面。*")
        notes.write(name, fm, "\n".join(L))
    L = [f"# 文献清单：{desc}", "", f"共 {len(rows)} 篇。PDF 复制在「{out}」，详见 [清单.xlsx]({(out / '清单.xlsx').resolve().as_uri()})。", ""]
    for r, c, name in zip(rows, cites, names):
        tail = "" if r["files"] and r["status"] == "有" else f"（{r['status']}）"
        L.append(f"- {notes.link(name, c)} {ob.one_line(r['title'])}{tail}")
    notes.write(index, {"tags": ["文献清单"]}, "\n".join(L))
    notes.save()
    return notes


# ---------------------------------------------------------------- check

def norm_title(t: str) -> str:
    t = unicodedata.normalize("NFKC", t or "").lower()
    return "".join(ch for ch in t if ch.isalnum())


def norm_doi(d: str) -> str:
    d = (d or "").strip().lower()
    return re.sub(r"^(https?://(dx\.)?doi\.org/|doi:\s*)", "", d)


_CRAM = re.compile(r"[;；，、]|\s和\s|\sand\s")
EDIT = "在 EndNote 里双击这条（或「参考文献 → 编辑参考文献」）"
BATCH_LANG = "几条一起改：选中它们，用「个人图书馆 → 更改/移动/拷贝字段...」，字段选「语种」，内容填 {v}"
WEB_TYPES = {"webpage", "blogPost", "forumPost"}


def _lang_value(lib: EndNoteLibrary, items: list[Item]) -> str:
    """这个库里中文文献「语种」最常见的写法（Chinese / zh-CN / 中文……），没有就用 Chinese。"""
    c = Counter(it.f("language") for it in items if CJK.search(it.title) and it.f("language")
                and not it.f("language").lower().startswith("en") and it.f("language").lower() not in ("english",))
    return c.most_common(1)[0][0] if c else "Chinese"


def check_items(lib: EndNoteLibrary, items: list[Item]) -> list[dict]:
    finds = []

    def add(level, it, problem, fix, kind, **extra):
        finds.append({"level": level, "key": it.key, "endnote_id": it.id, "title": it.title or "（无题名）",
                      "year": it.year, "problem": problem, "fix": fix, "kind": kind, **extra})

    # 重复：DOI 一样，或题名（去掉标点、空格、大小写）一样
    parent = {it.key: it.key for it in items}

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    for keyf in (lambda it: norm_doi(it.f("DOI")), lambda it: norm_title(it.title) if len(norm_title(it.title)) >= 8 else ""):
        seen = {}
        for it in items:
            k = keyf(it)
            if not k:
                continue
            if k in seen:
                parent[find(it.key)] = find(seen[k])
            else:
                seen[k] = it.key
    dgroups: dict[str, list[Item]] = {}
    for it in items:
        dgroups.setdefault(find(it.key), []).append(it)
    for g in dgroups.values():
        if len(g) > 1:
            for it in g:
                others = "；".join(f"{short_title(x.title, 30, 60)}（{x.year or '无年份'}，记录号 {x.id}）" for x in g if x is not it)
                add("要改", it, f"重复记录（和 {len(g) - 1} 条重复：{others}）",
                    "留信息全的那条（有 PDF、有摘要），多余的选中后用「参考文献 → 将参考文献移到回收站」；"
                    "要合并的高亮笔记先拷过去。「个人图书馆 → 查找重复项」也能找，但它要作者、年份、题名完全一样才算，"
                    "标点或作者写法不同的它找不出来", "duplicate", dups=[x.key for x in g])

    lang_v = _lang_value(lib, items)
    unfiled = set(lib.unfiled()) if lib.groups else set()
    for it in items:
        tid = int(it.raw.get("reference_type") or 0)
        zh_type = it.f("endnoteType")
        # PDF
        state, pdfs = en.pdf_state(lib, it)
        if state == "有":
            prob = zz.text_problem(pdfs[0].file)
            if prob:
                add("要改", it, f"PDF 是{prob}" if prob != "打不开" else "PDF 打不开", en.fix_text(lib, prob), "pdf")
            dead = en.broken_links(it)
            if dead:
                add("提醒", it, f"附件栏里有 {len(dead)} 个失效的链接（文件已不在：{dead[0].title}）",
                    "能用的 PDF 还在，不影响取文献。想清理的话用「个人图书馆 → 移除失效的附件链接...」", "pdf")
        elif it.type in WEB_TYPES:
            add("提醒", it, f"{zh_type}，没有 PDF（网页类文献常这样）",
                "要 AI 读网页内容的话，在浏览器里把网页「打印 → 存储为 PDF」，再" + en.ATTACH.replace("在 EndNote 里选中这条，用", "用"),
                "pdf")
        else:
            add("要改" if state != "其他格式" else "提醒", it, f"没有能用的 PDF：{state}", en.fix_text(lib, state), "pdf")
        # 作者
        for c in it.authors:
            name = c.last if c.single else f"{c.last}, {c.first}"
            if _CRAM.search(name) or (c.single and CJK.search(name) and len(re.findall(r"[^\s,]+", name)) >= 3
                                      and re.search(r"\s", name)):
                add("要改", it, f"几位作者挤在一行：「{name}」",
                    EDIT + "，在「作者」栏里每位作者单独一行（按回车分开）；中文名整个写一行，如「张伟」。"
                    "不拆的话参考文献里会变成一个人，三位以上也不会缩成「等」", "author")
                break
        if not it.authors and it.type not in WEB_TYPES:
            add("要改", it, "没有作者", EDIT + "，在「作者」栏补上，每位作者一行", "author")
        # 年份、期刊
        if not it.year:
            add("要改", it, "没有年份", EDIT + "，在「年」栏写上发表年份，如 2021", "meta")
        src = en.SOURCE_LABEL.get(tid)
        if src and not str(it.raw.get(src[0]) or "").strip():
            add("要改", it, f"{zh_type}没写「{src[1]}」", EDIT + f"，在「{src[1]}」栏写上", "meta")
        # 语种
        lang = it.f("language").lower()
        if CJK.search(it.title):
            if lang.startswith("en") or lang in ("english", "英文", "英语"):
                add("要改", it, f"中文文献的「语种」写成了「{it.f('language')}」",
                    EDIT + f"，把「语种」改成 {lang_v}；不改的话按国标（GB/T 7714）排参考文献时，三位以上作者会印成 et al 而不是「等」。"
                    + BATCH_LANG.format(v=lang_v), "lang")
            elif not lang:
                add("提醒", it, "中文文献的「语种」空着",
                    EDIT + f"，在「语种」栏写 {lang_v}；国标样式靠它决定写「等」还是 et al。" + BATCH_LANG.format(v=lang_v),
                    "lang")
        # 题录不全（期刊文献）
        if tid in (0, 28):
            miss = [lab for k, lab in (("volume", "卷"), ("pages", "页码")) if not str(it.raw.get(k) or "").strip()]
            if not str(it.raw.get("abstract") or "").strip():
                miss.append("摘要")
            if miss:
                add("提醒", it, "期刊文献缺" + "、".join(miss),
                    EDIT + "，补上" + "、".join(f"「{m}」" for m in miss) + "栏；卷、页码国标参考文献要用，"
                    "摘要给 AI 做素材表时用。有 DOI 的可以选中后点「参考文献 → 查找参考文献更新」自动补", "meta")
            if not it.f("DOI") and not CJK.search(it.title):
                add("提醒", it, "英文期刊文献没有 DOI",
                    EDIT + "，在「DOI」栏补上（到期刊网页或 Crossref 查）；核对参考文献、导出时有 DOI 更稳", "meta")
        # 分组
        if it.id in unfiled:
            add("提醒", it, "不在任何组里（在左栏「未归档」里）",
                "选中后用「组 → 添加参考文献到」放进相应的组；以后按组取文献、体检时才会带上它", "group")
    return finds


KIND_NAME = {"duplicate": "重复记录", "pdf": "PDF", "author": "作者", "meta": "题录信息", "lang": "语种",
             "group": "分组"}


def cmd_check(a) -> int:
    with open_lib(a) as lib:
        items, desc, info = select(lib, a, allow_all=True)
        if not items:
            raise UserError(f"{desc or '选中的范围'}里没有文献。")
        finds = check_items(lib, items)
        extra = check_notes(lib, items, info)
        out = Path(a.out or "EndNote_体检").expanduser()
        out.mkdir(parents=True, exist_ok=True)
        (out / "体检.json").write_text(json.dumps(
            {"tool": "endnote_tool check", "generated": _dt.datetime.now().isoformat(timespec="seconds"),
             "source": "endnote", "endnote_library": str(lib.source), "scope": desc, **info,
             "items": len(items), "trash": len(lib.trash), "notes": extra, "finds": finds},
            ensure_ascii=False, indent=1), encoding="utf-8")
        write_check_xlsx(out / "体检报告.xlsx", finds, desc, len(items), extra)
        md = check_md(finds, desc, len(items), extra)
        (out / "体检报告.md").write_text(md, encoding="utf-8")
        print(where(lib))
        print(md)
        print(f"\n报告在「{out}」：体检报告.xlsx、体检报告.md。只查了，没有改你的 EndNote 库。")
    return 0


def check_notes(lib: EndNoteLibrary, items: list[Item], info: dict) -> list[str]:
    """不算问题、但值得说一句的。"""
    out = []
    if info.get("note"):
        out.append(info["note"])
    comma = [it for it in items if any(not c.single and c.first and CJK.search(c.last + c.first) for c in it.authors)]
    whole = [it for it in items if any(c.single and CJK.search(c.last) and not _CRAM.search(c.last) for c in it.authors)]
    if comma and whole:
        out.append(f"中文作者有两种写法：{len(comma)} 篇写成「张, 伟」，{len(whole)} 篇写成「张伟」。国标样式一般都能排对；"
                   "如果排出来的参考文献里姓和名之间多了空格或逗号，把「张, 伟」这种统一改成「张伟」")
    if lib.trash:
        out.append(f"回收站里还有 {len(lib.trash)} 篇，没算进体检；确定不要了可以在 EndNote 里清空回收站")
    return out


def check_md(finds: list[dict], desc: str, n: int, extra: list[str] | None = None) -> str:
    bad = {f["key"] for f in finds if f["level"] == "要改"}
    L = [f"# EndNote 体检：{desc}，共 {n} 篇", ""]
    if not finds:
        L.append("没查出问题。")
    else:
        L.append(f"有要改的 {len(bad)} 篇。按类数：" + "，".join(
            f"{KIND_NAME[k]} {sum(1 for f in finds if f['kind'] == k)} 处" for k in KIND_NAME
            if any(f["kind"] == k for f in finds)) + "。")
    if extra:
        L += [""] + [f"- {x}。" for x in extra]
    for lvl in ("要改", "提醒"):
        fs = [f for f in finds if f["level"] == lvl]
        if not fs:
            continue
        L += ["", f"## {lvl}（{len(fs)} 处）", "", "| 记录号 | 题名 | 年份 | 问题 | 怎么改 |", "|---|---|---|---|---|"]
        for f in fs[:200]:
            L.append(f"| {f['endnote_id']} | {_cell(short_title(f['title']))} | {f['year']} | {_cell(f['problem'])} | {_cell(f['fix'])} |")
        if len(fs) > 200:
            L.append(f"\n（还有 {len(fs) - 200} 处，见 体检报告.xlsx）")
    if finds:
        L += ["", "在 EndNote 左上角的搜索框里输入题名的前几个字，就能找到对应的那条。"]
    return "\n".join(L)


# ---------------------------------------------------------------- Excel

def _sheet(ws, head: list[str], rows: list[list], widths: list[int]):
    from openpyxl.styles import Alignment, Font, PatternFill
    ws.append(head)
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="E8EEF4")
    for r in rows:
        ws.append([str(x) if isinstance(x, (list, dict)) else x for x in r])
    for i, w in enumerate(widths):
        ws.column_dimensions[chr(65 + i)].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"


def write_pick_xlsx(path: Path, rows: list[dict], desc: str):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "文献"
    _sheet(ws, ["编号", "文件名", "题名", "作者", "年份", "来源", "DOI", "所在组", "标签", "关键词", "文献类型",
                "PDF 情况", "怎么补", "高亮批注数", "笔记数", "EndNote 记录号"],
           [[r["no"], "\n".join(f["file"] for f in r["files"]), r["title"], r["authors"], r["year"],
             r["source"], r["doi"], "；".join(r["collections"]), "；".join(r["tags"]), "；".join(r.get("keywords", [])),
             r.get("endnote_type", ""), r["status"], r["fix"], r["highlights"], r["notes"], r["key"]] for r in rows],
           [6, 36, 40, 24, 7, 24, 22, 20, 14, 20, 10, 14, 50, 8, 8, 10])
    ws2 = wb.create_sheet("说明")
    for line in (f"范围：{desc}", f"生成时间：{_dt.datetime.now():%Y-%m-%d %H:%M}",
                 "PDF 是从 EndNote 库里复制出来的副本，改它不影响 EndNote 里的原文件。",
                 "「怎么补」照着在 EndNote 里做完、存盘，再跑一次同样的命令，清单会更新。"):
        ws2.append([line])
    ws2.column_dimensions["A"].width = 80
    wb.save(path)


def write_check_xlsx(path: Path, finds: list[dict], desc: str, n: int, extra: list[str] | None = None):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "体检"
    _sheet(ws, ["级别", "类别", "记录号", "题名", "年份", "问题", "怎么改"],
           [[f["level"], KIND_NAME.get(f["kind"], ""), f["endnote_id"], f["title"], f["year"], f["problem"], f["fix"]]
            for f in finds],
           [8, 10, 8, 44, 7, 40, 60])
    ws2 = wb.create_sheet("说明")
    for line in (f"范围：{desc}，共 {n} 篇", f"生成时间：{_dt.datetime.now():%Y-%m-%d %H:%M}",
                 "只查了，没有改 EndNote 库。按「怎么改」在 EndNote 里改完、存盘，再跑一次体检。", *(extra or [])):
        ws2.append([line])
    ws2.column_dimensions["A"].width = 80
    wb.save(path)


# ---------------------------------------------------------------- doctor

def cmd_doctor(a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    for mod in ("openpyxl", "pypdfium2"):
        try:
            __import__(mod)
            print(f"✓ {mod}")
        except ImportError:
            ok = False
            print(f"✗ 没装 {mod}")
    if not a.library:
        hits = en.distinct_libraries(en.find_libraries())
        if len(hits) > 1:
            print(f"✓ 找到 {len(hits)} 个 EndNote 库：")
            for h in hits[:30]:
                print(f"  - {en._lib_label(h)}")
            print("  用的时候加 --library \"路径\" 指定一个")
            return 0 if ok else 1
    try:
        with open_lib(a) as lib:
            print(f"✓ {where(lib)}")
            print(f"  组集 {len(lib.sets)} 个，组 {len(lib.groups)} 个（智能组 "
                  f"{sum(1 for g in lib.groups.values() if g.kind == 'smart')} 个），标签 {len(lib.tags)} 个")
            if lib.data_dir is None:
                print("  ✗ 旁边没有 .Data 文件夹，PDF 读不到")
    except ZoteroError as e:
        ok = False
        print(f"✗ {e}")
    return 0 if ok else 1


# ---------------------------------------------------------------- main

def main(argv=None) -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass
    common = argparse.ArgumentParser(add_help=False)
    common.add_argument("--library", metavar="库",
                        help="EndNote 库：xxx.enl、xxx.Data 文件夹或 xxx.enlx 压缩包（不写时在文稿、桌面、下载里找）")
    ap = argparse.ArgumentParser(description="EndNote 文献库助手", formatter_class=argparse.RawDescriptionHelpFormatter,
                                 epilog=__doc__)
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("list", parents=[common], help="列出组集、组、标签")
    for name in ("pick", "check"):
        p = sub.add_parser(name, parents=[common], help="复制 PDF 和题录" if name == "pick" else "体检")
        p.add_argument("group", nargs="?", help="组名（也可以写组集名，取整个组集）")
        p.add_argument("--set", metavar="组集", help="组集名：只写组集取整个组集；和组名一起写时在这个组集里找组")
        p.add_argument("--tag", action="append", help="只要带这个标签的，可以写几个（都要带）")
        p.add_argument("--unfiled", action="store_true", help="取「未归档」（不在任何组里）的文献")
        p.add_argument("--out", help="输出文件夹")
        if name == "pick":
            p.add_argument("--all-pdf", action="store_true", help="一篇有几个 PDF 时全部复制（默认只复制主文）")
            p.add_argument("--obsidian", metavar="笔记文件夹",
                           help="同时每篇写一篇 Obsidian 读书笔记（题录、摘要、高亮批注和笔记）；给笔记库根目录时在里面建子文件夹")
        else:
            p.add_argument("--all", action="store_true", help="查整个库")
    sub.add_parser("doctor", parents=[common])
    a = ap.parse_args(argv)
    try:
        return {"list": cmd_list, "pick": cmd_pick, "check": cmd_check, "doctor": cmd_doctor}[a.cmd](a)
    except ZoteroError as e:
        print(f"✗ {e}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
