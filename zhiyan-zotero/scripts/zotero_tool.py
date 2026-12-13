"""Zotero 文献库助手（只读本机 Zotero，不改文献库）。

  list [--library 文库]
        列出分类（含群组文库），每个分类有几篇、本机有 PDF 的几篇
  pick [分类] [--tag 标签 ...] [--library 文库] [--no-sub] [--all-pdf] [--out 文件夹] [--obsidian 笔记文件夹]
        把一个分类（默认连同子分类）里的文献 PDF 复制出来，改名成「01_作者_年份_题名.pdf」，
        同时出 清单.xlsx、清单.md、清单.json、题录.ris、题录.bib、我的高亮和笔记.md；
        没有 PDF 的逐条写明原因和怎么补；只有网页快照的把正文存成文字放进「网页快照」；
        加 --obsidian 时每篇再写一篇 Obsidian 读书笔记
  check [分类] [--all] [--tag 标签 ...] [--library 文库]
        体检：重复条目、没有 PDF、CAJ、扫描件、中文作者挤在一格、缺年份或期刊、中文文献语言写成英文；
        出 体检报告.xlsx、体检报告.md、体检.json，只报告，不改
  plan [--cards 素材表结果] [--check 体检文件夹] [--ref-check 核验结果] [--suggest 建议.json] [--out 文件夹]
        写回 Zotero 的改动清单：素材卡写成笔记、拆开挤在一格的作者、语言改 zh-CN、补 DOI 和年份、加标签、放进子分类；
        出 改动清单.xlsx、改动清单.json，不联网，不改
  apply 改动清单 [--confirm]
        按改动清单里「执行」写「是」的，走 Zotero 网络接口改（要 API Key，见 ~/.zhiyan/zotero_key.txt）；
        不加 --confirm 只报要改几项；改之前先备份
  restore 备份.json [--confirm]
        按备份撤回 apply 的改动
  doctor
        查依赖、找 Zotero 数据目录（不联网、不扣费）

通用参数：--zotero-dir 数据目录（找不到时用）、--base-dir 链接附件的基础目录（用 ZotFile 等插件时）。
退出码 0 完成，1 出错（看提示）。Zotero 开着也能用：先把数据库复制一份再读，原库不动。
"""
from __future__ import annotations

import argparse
import datetime as _dt
import json
import re
import sys
import unicodedata
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import zotero_web as zw  # noqa: E402
import zy_zotero as zz  # noqa: E402
from zy_zotero import CJK, Item, Library, ZoteroError  # noqa: E402

UserError = ZoteroError


# ---------------------------------------------------------------- 公共

def open_lib(a) -> Library:
    return zz.open_from_args(a)


where = zz.where
first_author, safe, file_name, md5, text_problem = zz.first_author, zz.safe, zz.file_name, zz.md5, zz.text_problem
FIX, pdf_state, _cell = zz.FIX, zz.pdf_state, zz.cell


def select(lib: Library, a, allow_all=False) -> tuple[list[Item], str, dict]:
    name, tags, all_ = getattr(a, "collection", None), getattr(a, "tag", None), getattr(a, "all", False)
    if lib.export and not name and not all_:
        root = zz.export_root(lib)
        if root and not tags:
            name = root.path
        elif not root:
            return zz.select(lib, None, tags, None, False, True, True)
    return zz.select(lib, name, tags, getattr(a, "library", None), getattr(a, "no_sub", False), all_, allow_all)


# ---------------------------------------------------------------- list

def cmd_list(a) -> int:
    with open_lib(a) as lib:
        print(where(lib))
        libs = [lib.library_id(a.library)] if a.library else list(lib.libraries)
        for lid in libs:
            print()
            print(lib.libraries[lid] if lid == next(iter(lib.libraries)) else f"群组「{lib.libraries[lid]}」")
            roots = lib.roots(lid)
            if not roots:
                print("  （没有分类）")

            def show(c, depth):
                n, p = lib.counts(c.id)
                extra = ""
                if c.children:
                    items = [i for i in lib.items(lib.top_item_ids(lib.descendants(c.id))) if i.type != "note"]
                    extra = f"；连同子分类共 {len(items)} 篇"
                print(f"{'  ' * depth}{c.name}（{n} 篇，本机有 PDF 的 {p} 篇{extra}）")
                for ch in c.children:
                    show(lib.collections[ch], depth + 1)

            for c in roots:
                show(c, 1)
            in_col = set(lib.top_item_ids([c.id for c in lib.collections.values() if c.library == lid]))
            loose = [i for i in lib.all_item_ids(lid) if i not in in_col]
            if loose:
                print(f"  （没放进任何分类的文献：{len(loose)} 篇）")
    return 0


# ---------------------------------------------------------------- pick

def cmd_pick(a) -> int:
    with open_lib(a) as lib:
        items, desc, info = select(lib, a)
        if not items:
            raise UserError(f"{desc or '选中的范围'}里没有文献。")
        label = info.get("collection", "").split("/")[-1] or "_".join(a.tag or []) \
            or (Path(a.zotero_export).stem if lib.export else "") or "文献"
        out = Path(a.out or f"Zotero_{safe(label, 30)}").expanduser()
        rows, removed, has_hl = zz.pick(lib, items, out, desc, info, a.all_pdf)
        write_pick_xlsx(out / "清单.xlsx", rows, desc)
        summary = pick_md(rows, desc, out, has_hl)
        (out / "清单.md").write_text(summary, encoding="utf-8")
        print(where(lib))
        print(summary)
        if removed:
            print(f"\n（上次复制出来、这次不在范围里的 {removed} 个文件已删掉；Zotero 里的原文件没动）")
        if a.obsidian:
            import zy_obsidian as ob
            notes = reading_notes(lib, items, rows, out, ob.target(a.obsidian, out.name), desc, label)
            print("\n" + notes.report())
    return 0


def reading_notes(lib: Library, items: list[Item], rows: list[dict], out: Path, folder: Path, desc: str, label: str):
    """每篇一篇 Obsidian 读书笔记（题录、Zotero 链接、摘要、我的高亮批注和笔记），外加一篇清单。"""
    import zy_obsidian as ob
    notes = ob.Notes(folder)
    rec = [r["record"] for r in rows]
    cites = [ob.cite(x["authors"], x["year"]) for x in rec]
    names = ob.unique([ob.safe_name(f"{c} {r['title'] or '无题名'}", 70) for c, r in zip(cites, rows)])
    index = ob.safe_name(f"文献清单｜{label}", 60)
    for it, r, x, c, name in zip(items, rows, rec, cites, names):
        gid = None if lib.export else lib.group_ids.get(it.library)
        zlink = "" if lib.export else ob.zotero_item(it.key, gid)
        main = r["files"][0] if r["files"] else None
        main_pdf = out / main["file"] if main else None

        def page_link(att_key: str, page, text: str = "") -> str:
            z = None if lib.export else (att_key, gid)
            return notes.pdf(main_pdf if main and att_key == main["attachment_key"] else None, page, text, zotero=z)

        fm = {"title": r["title"], "authors": x["authors"], "year": x["year"] or "", "journal": x["venue"],
              "doi": x["doi"], "url": x["url"], "zotero": zlink, "分类": r["collections"],
              "PDF": r["status"],
              "tags": ["文献"] + [t for t in (ob.tag(t) for t in r["tags"]) if t], "aliases": [c]}
        L = [f"# {ob.one_line(r['title']) or '（无题名）'}", ""]
        meta = "，".join(str(v) for v in (r["authors"], r["year"], r["source"],
                                          f"DOI {r['doi']}" if r["doi"] else "") if v)
        if meta:
            L += [meta, ""]
        links = ([f"[在 Zotero 里打开]({zlink})"] if zlink else []) + ([page_link(main["attachment_key"], None)] if main else [])
        if r["snapshot"]:
            links.append(notes.pdf(out / r["snapshot"], text="网页快照"))
        L += [" · ".join(links) if links else "", "", f"清单：{notes.link(index)}", ""]
        if not r["files"] or r["status"] != "有":
            L += [f"> [!warning] PDF：{r['status']}", f"> {r['fix']}", ""]
        if x["abstract"]:
            L += ["## 摘要", "", x["abstract"].strip(), ""]
        ann = [(att, y) for att in it.attachments for y in att.annotations if y.text or y.comment]
        if ann:
            L += ["## 我在 Zotero 里的高亮和批注", ""]
            for att, y in ann:
                page = y.page_index + 1 if y.page_index is not None else None
                ptxt = f"第 {y.page_label} 页" if y.page_label else (f"第 {page} 页" if page else "")
                where_ = page_link(att.key, page, ptxt) if page else ptxt
                if y.text:
                    L += ob.quote(ob.one_line(y.text) + (f"（{where_}）" if where_ else ""))
                if y.comment:
                    L.append(("" if y.text or not where_ else f"{where_} ") + f"**批注**：{ob.one_line(y.comment)}")
                L.append("")
        if it.notes:
            L += ["## Zotero 里的笔记", ""]
            for k, n in enumerate(it.notes, 1):
                if len(it.notes) > 1:
                    L += [f"### 笔记 {k}", ""]
                L += [("\\" + ln if ln.startswith("#") else ln) for ln in n.splitlines()] + [""]
        L.append("*从 Zotero 取出（只读），再取一次会按 Zotero 里的最新内容更新上面这些；自己的想法写在「我的笔记」下面。*")
        notes.write(name, fm, "\n".join(L))
    L = [f"# 文献清单：{desc}", "", f"共 {len(rows)} 篇。PDF 复制在「{out}」，详见 [清单.xlsx]({(out / '清单.xlsx').resolve().as_uri()})。", ""]
    for r, c, name in zip(rows, cites, names):
        tail = "" if r["files"] and r["status"] == "有" else f"（{r['status']}）"
        L.append(f"- {notes.link(name, c)} {ob.one_line(r['title'])}{tail}")
    notes.write(index, {"tags": ["文献清单"]}, "\n".join(L))
    notes.save()
    return notes


def pick_md(rows: list[dict], desc: str, out: Path, has_hl: bool) -> str:
    ok = [r for r in rows if r["files"] and r["status"] == "有"]
    warn = [r for r in rows if r["files"] and r["status"] != "有"]
    bad = [r for r in rows if not r["files"]]
    L = [f"# {desc}：{len(rows)} 篇", "",
         f"复制出 {sum(len(r['files']) for r in rows)} 个 PDF 到「{out}」，能直接读的 {len(ok)} 篇；"
         f"有 PDF 但读不了字的 {len(warn)} 篇；没有 PDF 的 {len(bad)} 篇。", ""]
    L += ["文件夹里还有：清单.xlsx（每篇的题录、文件名、状态）、题录.ris 和 题录.bib（可导入 Zotero、EndNote、知网研学）"
          + ("、我的高亮和笔记.md" if has_hl else "") + "。", ""]
    if warn or bad:
        L += ["## 要你补的", ""] + zz.todo_table(rows) + [""]
        L.append("补好以后再跑一次同样的命令，清单会更新，已复制的不会重复。")
    more = [r for r in rows if r.get("more_pdfs")]
    if more:
        L += ["", f"有 {len(more)} 篇不止一个 PDF（附录、补充材料等），只复制了主文；要全部复制加 --all-pdf。"]
    return "\n".join(L)



# ---------------------------------------------------------------- check

def norm_title(t: str) -> str:
    t = unicodedata.normalize("NFKC", t or "").lower()
    return "".join(ch for ch in t if ch.isalnum())


def norm_doi(d: str) -> str:
    d = (d or "").strip().lower()
    return re.sub(r"^(https?://(dx\.)?doi\.org/|doi:\s*)", "", d)


_SPLIT = re.compile(r"[,，;；、/]|\s和\s|\sand\s")


def check_items(lib: Library, items: list[Item]) -> list[dict]:
    finds = []

    def add(level, it, problem, fix, kind, **extra):
        finds.append({"level": level, "key": it.key, "library_id": it.library, "title": it.title or "（无题名）",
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
    groups: dict[str, list[Item]] = {}
    for it in items:
        groups.setdefault(find(it.key), []).append(it)
    for g in groups.values():
        if len(g) > 1:
            for it in g:
                others = "；".join(f"{x.title[:30]}（{x.year or '无年份'}）" for x in g if x is not it)
                add("要改", it, f"重复条目（和 {len(g) - 1} 条重复：{others}）",
                    "在 Zotero 左栏「重复条目」里选中这几条，点「合并」，保留信息全的那条；附件和笔记会合到一起", "duplicate",
                    dups=[x.key for x in g])

    for it in items:
        state, pdfs = pdf_state(lib, it)
        if state == "有":
            prob = text_problem(pdfs[0].file)
            if prob:
                add("要改", it, f"PDF 是{prob}" if prob != "打不开" else "PDF 打不开", FIX[prob], "pdf")
        else:
            add("要改" if state != "其他格式" else "提醒", it, f"没有能用的 PDF：{state}", FIX[state], "pdf")
        if it.type == "attachment":
            add("提醒", it, "独立的 PDF，没有题录（没有作者、年份、期刊）",
                "在 Zotero 里右键这个 PDF →「获取 PDF 元数据」；获取不到的右键「从此文件创建父条目」手动填", "meta")
            continue
        # 中文作者挤在一个名字里
        for c in it.creators:
            name = (c.last + c.first).strip()
            if CJK.search(name) and (_SPLIT.search(c.last) or _SPLIT.search(c.first)):
                add("要改", it, f"几位作者挤在一个名字里：「{c.display}」",
                    "在 Zotero 右侧「信息」里把这个作者拆成几行，每位作者一行；不拆的话参考文献里会变成一个人", "author")
                break
        if not it.authors:
            add("要改", it, "没有作者", "在 Zotero 右侧「信息」里补上作者", "author")
        if not it.year:
            add("要改", it, "没有年份（日期一栏是空的或写法认不出）", "在 Zotero 右侧「信息」的「日期」里写上发表年份，如 2021 或 2021-05", "meta")
        if it.type == "journalArticle" and not it.f("publicationTitle"):
            add("要改", it, "期刊论文没写期刊名", "在 Zotero 右侧「信息」的「出版物」里写上期刊名", "meta")
        lang = it.f("language").lower()
        if CJK.search(it.title):
            if lang.startswith("en") or lang in ("english", "英文", "英语"):
                add("要改", it, f"中文文献的语言写成了「{it.f('language')}」",
                    "把「语言」改成 zh-CN；不改的话按国标排参考文献时，三位以上作者会写成 et al 而不是「等」", "lang")
            elif not lang:
                add("提醒", it, "中文文献没写语言",
                    "在「语言」里写 zh-CN；按国标排参考文献时靠它决定写「等」还是 et al", "lang")
        if it.type == "journalArticle" and not it.f("DOI") and not CJK.search(it.title):
            add("提醒", it, "英文期刊论文没有 DOI",
                "在 Zotero 里右键「从 DOI 等标识符更新」或手动补 DOI；核对参考文献、导出时有 DOI 更稳", "meta")
    return finds


def cmd_check(a) -> int:
    with open_lib(a) as lib:
        items, desc, info = select(lib, a, allow_all=True)
        if not items:
            raise UserError(f"{desc or '选中的范围'}里没有文献。")
        finds = check_items(lib, items)
        out = Path(a.out or "Zotero_体检").expanduser()
        out.mkdir(parents=True, exist_ok=True)
        (out / "体检.json").write_text(json.dumps(
            {"tool": "zotero_tool check", "generated": _dt.datetime.now().isoformat(timespec="seconds"),
             "zotero_dir": str(lib.dir), "scope": desc, **info, **({"export": True} if lib.export else {}),
             "items": len(items), "finds": finds},
            ensure_ascii=False, indent=1), encoding="utf-8")
        write_check_xlsx(out / "体检报告.xlsx", finds, desc, len(items))
        md = check_md(finds, desc, len(items))
        (out / "体检报告.md").write_text(md, encoding="utf-8")
        print(where(lib))
        print(md)
        print(f"\n报告在「{out}」：体检报告.xlsx、体检报告.md。只查了，没有改你的 Zotero。")
    return 0


KIND_NAME = {"duplicate": "重复条目", "pdf": "PDF", "author": "作者", "meta": "题录信息", "lang": "语言"}


def check_md(finds: list[dict], desc: str, n: int) -> str:
    bad = {f["key"] for f in finds if f["level"] == "要改"}
    L = [f"# Zotero 体检：{desc}，共 {n} 篇", ""]
    if not finds:
        return "\n".join(L + ["没查出问题。"])
    L.append(f"有要改的 {len(bad)} 篇。按类数：" + "，".join(
        f"{KIND_NAME[k]} {sum(1 for f in finds if f['kind'] == k)} 处" for k in KIND_NAME if any(f["kind"] == k for f in finds)) + "。")
    for lvl in ("要改", "提醒"):
        fs = [f for f in finds if f["level"] == lvl]
        if not fs:
            continue
        L += ["", f"## {lvl}（{len(fs)} 处）", "", "| 题名 | 年份 | 问题 | 怎么改 |", "|---|---|---|---|"]
        for f in fs[:200]:
            L.append(f"| {_cell(f['title'])[:40]} | {f['year']} | {_cell(f['problem'])} | {_cell(f['fix'])} |")
        if len(fs) > 200:
            L.append(f"\n（还有 {len(fs) - 200} 处，见 体检报告.xlsx）")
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
    _sheet(ws, ["编号", "文件名", "题名", "作者", "年份", "来源", "DOI", "所在分类", "标签", "PDF 情况", "怎么补",
                "高亮批注数", "笔记数", "Zotero 条目编号"],
           [[r["no"], "\n".join(f["file"] for f in r["files"]) or r["snapshot"], r["title"], r["authors"], r["year"],
             r["source"], r["doi"], "；".join(r["collections"]), "；".join(r["tags"]), r["status"], r["fix"],
             r["highlights"], r["notes"], r["key"]] for r in rows],
           [6, 36, 40, 24, 7, 24, 22, 20, 16, 14, 50, 8, 8, 12])
    ws2 = wb.create_sheet("说明")
    for line in (f"范围：{desc}", f"生成时间：{_dt.datetime.now():%Y-%m-%d %H:%M}",
                 "PDF 是从 Zotero 里复制出来的副本，改它不影响 Zotero 里的原文件。",
                 "「怎么补」照着做完，再跑一次同样的命令，清单会更新。"):
        ws2.append([line])
    ws2.column_dimensions["A"].width = 80
    wb.save(path)


def write_check_xlsx(path: Path, finds: list[dict], desc: str, n: int):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "体检"
    _sheet(ws, ["级别", "类别", "题名", "年份", "问题", "怎么改", "Zotero 条目编号"],
           [[f["level"], KIND_NAME.get(f["kind"], ""), f["title"], f["year"], f["problem"], f["fix"], f["key"]] for f in finds],
           [8, 10, 44, 7, 40, 60, 12])
    ws2 = wb.create_sheet("说明")
    for line in (f"范围：{desc}，共 {n} 篇", f"生成时间：{_dt.datetime.now():%Y-%m-%d %H:%M}",
                 "只查了，没有改 Zotero。按「怎么改」在 Zotero 里改完，再跑一次体检。"):
        ws2.append([line])
    ws2.column_dimensions["A"].width = 80
    wb.save(path)


# ---------------------------------------------------------------- 写回

def cmd_plan(a) -> int:
    if getattr(a, "zotero_export", None):
        raise UserError(zw.EXPORT_MSG)
    if not (a.cards or a.check or a.ref_check or a.suggest):
        raise UserError("要写回什么？加 --cards 素材表结果文件夹、--check 体检文件夹、--ref-check 参考文献核验结果文件夹、"
                        "--suggest 建议.json 之一（可以几个一起）。")
    with open_lib(a) as lib:
        p = zw.Planner(lib)
        srcs = []
        for opt, fn in ((a.cards, p.cards), (a.check, p.check), (a.ref_check, p.ref_check), (a.suggest, p.suggest)):
            if opt:
                srcs.append(fn(Path(opt).expanduser()))
        n_bad = p.finish()
        out = Path(a.out or "Zotero_写回").expanduser()
        zw.write_plan(out, p.rows, srcs, lib)
        md = zw.plan_md(p.rows, out, n_bad)
        (out / "改动清单.md").write_text(md, encoding="utf-8")
        print(where(lib))
        print(md)
    return 0


def cmd_apply(a) -> int:
    print(zw.apply(Path(a.plan), a.confirm))
    return 0


def cmd_restore(a) -> int:
    print(zw.restore(Path(a.backup), a.confirm))
    return 0


# ---------------------------------------------------------------- doctor

def cmd_doctor(a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    for mod, name in (("openpyxl", "openpyxl"), ("pypdfium2", "pypdfium2")):
        try:
            __import__(mod)
            print(f"✓ {name}")
        except ImportError:
            ok = False
            print(f"✗ 没装 {name}")
    try:
        with open_lib(a) as lib:
            print(f"✓ {where(lib)}")
            n = len(lib.all_item_ids())
            print(f"  文库 {len(lib.libraries)} 个，分类 {len(lib.collections)} 个，文献 {n} 篇")
            if lib.prefs.get("baseAttachmentPath"):
                print(f"  链接附件的基础目录：{lib.prefs['baseAttachmentPath']}")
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
    common.add_argument("--zotero-dir", help="Zotero 数据目录（里面有 zotero.sqlite）")
    common.add_argument("--base-dir", help="链接附件的基础目录（ZotFile 等插件用）")
    common.add_argument("--zotero-export", metavar="导出包",
                        help="不读本机 Zotero，读 Zotero 导出的 Zotero RDF 文件夹（或压成的 zip）")
    ap = argparse.ArgumentParser(description="Zotero 文献库助手", formatter_class=argparse.RawDescriptionHelpFormatter,
                                 epilog=__doc__)
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("list", parents=[common], help="列出分类")
    p.add_argument("--library", help="只看这个文库（群组名）")
    for name in ("pick", "check"):
        p = sub.add_parser(name, parents=[common], help="复制 PDF 和题录" if name == "pick" else "体检")
        p.add_argument("collection", nargs="?", help="分类名，或「父分类/子分类」")
        p.add_argument("--tag", action="append", help="只要带这个标签的，可以写几个（都要带）")
        p.add_argument("--library", help="文库（群组名）")
        p.add_argument("--no-sub", action="store_true", help="不含子分类")
        p.add_argument("--out", help="输出文件夹")
        if name == "pick":
            p.add_argument("--all-pdf", action="store_true", help="一篇有几个 PDF 时全部复制（默认只复制主文）")
            p.add_argument("--obsidian", metavar="笔记文件夹",
                           help="同时每篇写一篇 Obsidian 读书笔记（题录、Zotero 链接、摘要、高亮批注和笔记）；"
                                "给笔记库根目录时在里面建子文件夹")
        else:
            p.add_argument("--all", action="store_true", help="查整个文库")
    p = sub.add_parser("plan", parents=[common], help="写回 Zotero 的改动清单（不改）")
    p.add_argument("--cards", metavar="素材表结果", help="文献素材表 build 的结果文件夹（里面有 写回Zotero.json）")
    p.add_argument("--check", metavar="体检文件夹", help="check 的结果文件夹（体检.json）")
    p.add_argument("--ref-check", metavar="核验结果", help="参考文献核验 --zotero 的结果文件夹（Zotero对照.json）")
    p.add_argument("--suggest", metavar="建议.json", help="按研究主题建议的标签和子分类")
    p.add_argument("--out", help="输出文件夹（默认 Zotero_写回）")
    p = sub.add_parser("apply", help="按改动清单写回 Zotero")
    p.add_argument("plan", help="改动清单所在文件夹（或 改动清单.xlsx）")
    p.add_argument("--confirm", action="store_true", help="用户确认过改动清单后才加")
    p = sub.add_parser("restore", help="按备份撤回")
    p.add_argument("backup", help="apply 生成的 备份_时间.json")
    p.add_argument("--confirm", action="store_true", help="用户确认后才加")
    sub.add_parser("doctor", parents=[common])
    a = ap.parse_args(argv)
    try:
        return {"list": cmd_list, "pick": cmd_pick, "check": cmd_check, "doctor": cmd_doctor, "plan": cmd_plan,
                "apply": cmd_apply, "restore": cmd_restore}[a.cmd](a)
    except ZoteroError as e:
        print(f"✗ {e}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
