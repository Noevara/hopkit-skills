"""投稿前模拟审稿：读稿件、扫一致性线索、检索近几年相近工作，三位审稿人填写意见后程序核对，生成审稿意见和修改任务表。

  extract  读稿件，按段编号，导出图页，扫一致性线索，生成审稿.json 框架
  search   用关键词检索 OpenAlex 和 Semantic Scholar 的近几年文献（只发送关键词）
  find     按关键词在稿件里找段落（也能证明「稿件里没有这个词」）
  zoom     把图页的一部分放大成高清图（小字、坐标轴数字看不清时用）
  check    核对：原文逐字存在、数字有出处、文献来自检索结果、线索和必查清单都有结论
  build    生成模拟审稿意见.docx、修改任务表.xlsx、新意对比.md、审稿意见.txt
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

import mr_clues  # noqa: E402
import zy_privacy as zp  # noqa: E402
import mr_report as report  # noqa: E402
import mr_search  # noqa: E402
from mr_check import CHECKLIST, MS_TYPES, SEVERITY, Ctx, check_review, load_json  # noqa: E402
from mr_read import (MS_SUFFIX, REGION_NAMES, UserError, caption_of, check_suffix, docx_images, is_cjk_text,  # noqa: E402
                     md5_of, parse_region, read_manuscript, render_pages, render_region)

SETTINGS = "设置.json"
REVIEW = "审稿.json"
SEARCH_MD = "检索结果.md"
CLUES_MD = "一致性线索.md"
FIG_EXT = (".png", ".jpg", ".jpeg")


def _cmd(*parts):
    sk = str(HERE.parent)
    tail = " ".join(f'"{p}"' for p in parts)
    return f'node "{sk}/scripts/zhiyan_env.mjs" run --req "{sk}/requirements.txt" "{sk}/scripts/mock_review.py" {tail}'


class Workspace:
    def __init__(self, out: Path):
        self.out = out
        self.cache = out / ".cache"
        self.figdir = out / "原文" / "图"
        path = out / SETTINGS
        if path.exists():
            d, err = load_json(path)
            if d is None:
                raise UserError(f"{path} {err}")
            self.settings = d
        else:
            self.settings = {}

    @classmethod
    def open(cls, out: str) -> "Workspace":
        p = Path(out).expanduser().resolve()
        if not (p / SETTINGS).exists():
            raise UserError(f"{p} 不是模拟审稿的结果目录（里面没有 {SETTINGS}）。请先运行 extract：\n  "
                            f"{_cmd('extract', '<稿件>', '--journal', '<目标期刊>')}")
        return cls(p)

    def save(self):
        self.settings["更新时间"] = time.strftime("%Y-%m-%d %H:%M:%S")
        (self.out / SETTINGS).write_text(json.dumps(self.settings, ensure_ascii=False, indent=2), encoding="utf-8")

    def _load(self, name: str) -> dict:
        p = self.cache / name
        if not p.exists():
            raise UserError(f"结果目录里缺 .cache/{name}，请重新运行 extract")
        return json.loads(p.read_text(encoding="utf-8"))

    def manuscript(self) -> tuple[list[dict], str, dict]:
        d = self._load("manuscript.json")
        return d["units"], d["title"], d.get("pdf_info") or {}

    def clues(self) -> list[dict]:
        return self._load("clues.json")["clues"]

    def search(self) -> dict:
        p = self.cache / "search.json"
        return json.loads(p.read_text(encoding="utf-8")) if p.exists() else {}

    def figs(self) -> set[str]:
        if not self.figdir.exists():
            return set()
        return {p.name for p in self.figdir.iterdir() if p.suffix.lower() in FIG_EXT}

    @property
    def zh(self) -> bool:
        return self.settings.get("审稿语言") == "中文"


# ---------- extract ----------

def cmd_extract(a):
    mpath = Path(a.manuscript).expanduser().resolve()
    check_suffix(mpath, MS_SUFFIX, "稿件")
    fig_pdf = Path(a.pdf).expanduser().resolve() if a.pdf else None
    if fig_pdf:
        check_suffix(fig_pdf, {".pdf"}, "看图用的 PDF")
    if a.type and a.type not in MS_TYPES:
        raise UserError(f"--type 只能是 {' / '.join(MS_TYPES)}")
    zp.require(a, [mpath, fig_pdf], mode="marks")

    units, title, pdf_info = read_manuscript(mpath)
    body = [u["文本"] for u in units if u["类别"] == "正文"]
    cjk = is_cjk_text(body)
    n = sum(len(t) for t in body)
    if n < (600 if cjk else 1500):
        raise UserError(f"稿件「{mpath.name}」只读到 {n} 个字符的正文，不像完整稿件。"
                        "如果是扫描版 PDF，请改用 Word 或带文字层的 PDF")
    lang = a.lang or ("中文" if cjk else "英文")

    out = Path(a.out).expanduser().resolve() if a.out else mpath.parent / f"模拟审稿_{mpath.stem}"
    out.mkdir(parents=True, exist_ok=True)
    ws = Workspace(out)
    s = ws.settings
    if s.get("稿件") and Path(s["稿件"]) != mpath:
        raise UserError(f"这个结果目录对应的是另一份稿件：{s['稿件']}。请用 --out 换一个结果目录")
    changed = bool(s.get("稿件md5")) and s["稿件md5"] != md5_of(mpath)
    s.update({"稿件": str(mpath), "稿件格式": mpath.suffix.lower(), "稿件md5": md5_of(mpath), "审稿语言": lang})
    if a.journal:
        s["期刊"] = a.journal
    if a.type:
        s["稿件类型"] = a.type
    if a.concern:
        s["作者担心"] = a.concern
    if fig_pdf:
        s["看图PDF"] = str(fig_pdf)
    s.setdefault("创建时间", time.strftime("%Y-%m-%d %H:%M:%S"))

    clues = mr_clues.scan(units, caption_of)
    ws.cache.mkdir(parents=True, exist_ok=True)
    (ws.cache / "manuscript.json").write_text(
        json.dumps({"units": units, "title": title, "pdf_info": pdf_info}, ensure_ascii=False), encoding="utf-8")
    (ws.cache / "clues.json").write_text(json.dumps({"clues": clues}, ensure_ascii=False), encoding="utf-8")
    ws.save()

    figs, fig_note = export_figures(ws, mpath, pdf_info, fig_pdf)
    write_raw(ws, units, mpath, pdf_info, figs)
    (out / CLUES_MD).write_text(mr_clues.render(clues), encoding="utf-8")
    rp = out / REVIEW
    fresh = not rp.exists()
    if fresh:
        rp.write_text(json.dumps(blank_review(title, s), ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"结果目录：{out}")
    nh = sum(1 for u in units if u["标题"])
    ncap = sum(1 for u in units if u["类别"] in ("图注", "表注"))
    print(f"稿件：{mpath.name}，{len(units)} 段，认出 {nh} 个章节标题、{ncap} 个图注表注；审稿语言：{lang}"
          + (f"\n题目：{title[:120]}" if title else ""))
    if pdf_info.get("跳过的页"):
        print(f"PDF 共 {pdf_info['总页数']} 页，跳过了封面、参考文献等 {len(pdf_info['跳过的页'])} 页")
    print(f"一致性线索：{len(clues)} 条（{CLUES_MD}），每条都要核实，写进意见或写明排除理由")
    print(fig_note)
    if nh == 0:
        print("注意：没认出章节标题，意见里的位置只能写段号")
    if not s.get("期刊"):
        print("注意：没写目标期刊（--journal）。审稿标准和格式要求按期刊定，请问用户投哪本期刊后重新运行 extract 补上")
    if changed:
        print("注意：稿件内容变了，段号和线索编号已重新编排。请运行 check，按提示改审稿.json 里的段号和线索编号")
    if not fresh:
        print(f"{REVIEW} 已经存在，保留原内容没有覆盖")
    print("\n提醒用户：")
    print("  1. 只审自己的稿件。替期刊审别人的稿件时把稿件交给 AI 处理，违反同行评审的保密要求。")
    print("  2. 审稿过程中稿件内容会发送给 Codex 使用的模型服务；新意检索只发送关键词，不发送稿件内容。")
    print("     未发表的稿件是否可以这样处理，请用户自己判断。")
    print(f"\n下一步：读「原文/稿件.md」「原文/图表.md」和「{CLUES_MD}」，从摘要和核心结论里提 3～6 组英文关键词检索：\n  "
          f"{_cmd('search', out, '--q', '<关键词1>', '--q', '<关键词2>')}")


def export_figures(ws: Workspace, mpath: Path, pdf_info: dict, fig_pdf: Path | None) -> tuple[list[dict], str]:
    """返回 [{文件, 页?, 图注?, 图中文字?, 来源?, 说明?}] 和一句说明。"""
    if ws.figdir.exists():
        for p in ws.figdir.iterdir():
            if p.suffix.lower() in FIG_EXT:
                p.unlink()
    src_pdf, info = None, pdf_info
    if mpath.suffix.lower() == ".pdf":
        src_pdf = mpath
    elif fig_pdf:
        src_pdf = fig_pdf
        _, _, info = read_manuscript(fig_pdf)
    if src_pdf:
        pages = info.get("图页") or []
        if not pages:
            return [], "PDF 里没找到图页，看图核对只能跳过；如果稿件有图，请告诉用户图可能是单独的文件，让用户提供"
        names = render_pages(src_pdf, [p["页"] for p in pages], ws.figdir)
        figs = [{**p, "文件": n} for p, n in zip(pages, names)]
        return figs, (f"图页：{len(figs)} 页，已渲染到「原文/图/」（{'、'.join(f['文件'] for f in figs)}）。"
                      f"必查清单的「图表核对」要逐张打开看")
    if mpath.suffix.lower() == ".docx":
        imgs = docx_images(mpath, ws.figdir)
        ok = [x for x in imgs if x["文件"]]
        bad = [x for x in imgs if not x["文件"]]
        note = f"Word 里的图片：导出 {len(ok)} 张到「原文/图/」"
        if bad:
            note += f"；{len(bad)} 张导不出来（{bad[0]['说明']}）。用 --pdf 给一份导出的 PDF 就能逐页看图"
        if not imgs:
            note = "Word 里没有嵌入图片。如果图在单独的文件里，用 --pdf 给一份含图的 PDF 再运行 extract"
        return ok, note
    return [], "稿件不是 PDF 或 Word，没有图可看。要做看图核对，用 --pdf 给一份编译好的 PDF 再运行 extract"


def blank_review(title: str, s: dict) -> dict:
    op = {"编号": "", "要点": "", "说明": "", "建议": "", "严重程度": "", "工作类型": "",
          "原文": [{"段": "", "原文": ""}], "图": "", "看图": [], "线索": [], "文献": []}
    return {
        "稿件信息": {"题目": title, "期刊": s.get("期刊", ""), "稿件类型": s.get("稿件类型", ""), "学科": ""},
        "审稿人": [{"编号": f"R{i}", "方向": "", "关注": "", "总体评价": "", "意见": [{**op, "编号": f"R{i}-1"}]}
                for i in (1, 2, 3)],
        "线索处理": [],
        "必查清单": [{"项目": name, "结论": "", "意见": [], "依据": "", **({"看图": []} if name == "图表核对" else {})}
                 for name in CHECKLIST],
        "新意对比": {"相近工作": [], "总结": ""},
        "编辑信": {"修改程度": "", "正文": "", "共识问题": []},
    }


def write_raw(ws: Workspace, units, mpath: Path, pdf_info: dict, figs: list[dict]):
    d = ws.out / "原文"
    d.mkdir(exist_ok=True)
    lines = [f"# 稿件（{mpath.name}）", "",
             f"共 {len(units)} 段。【第 n 段｜章节｜第 p 页】是段号、所在章节和 PDF 页码；标题段标「标题」，图注表注单独标出。",
             "审稿.json 里的「原文」从这里逐字复制（可以只取一段里连续的一部分），「段」写对应段号。", "", "---", ""]
    for u in units:
        tag = [u["类别"] if u["类别"] != "正文" else (u["章节"] or "开头")]
        if u.get("页"):
            tag.append(f"第 {u['页']} 页")
        lines += [f"【第 {u['段']} 段｜{'｜'.join(tag)}】{u['文本']}", ""]
    (d / "稿件.md").write_text("\n".join(lines), encoding="utf-8")

    lines = ["# 图表", "", "## 图注和表注", ""]
    caps = [u for u in units if u["类别"] in ("图注", "表注")]
    if not caps:
        lines.append("（没认出图注表注）")
    for u in caps:
        lines += [f"【第 {u['段']} 段｜{u['类别']}】{u['文本']}", ""]
    lines += ["", "## 要看的图", ""]
    if not figs:
        lines.append("（没有导出图片）")
    for f in figs:
        if f.get("页"):
            label = "、".join(f.get("图注") or [])
            if label and f.get("按顺序推断"):
                label += "，按图注顺序推断，以图上的标题为准"
            head = f"### {f['文件']}" + (f"（{label}）" if label else "")
            lines += [head, ""]
            if f.get("图中文字"):
                txt = " / ".join(f["图中文字"])
                lines += [f"图中能读出的文字：{txt[:1500]}{'…' if len(txt) > 1500 else ''}", ""]
        else:
            lines += [f"### {f['文件']}（Word 内 {f.get('来源', '')}）", ""]
    lines += ["", "看图时对照图注和正文：面板字母是否都有、坐标轴和单位、误差棒和 n 是否说明、图上数字和正文是否一致、"
              "配色和比例尺、图之间是否有重复使用的面板。",
              "整页图里的小字、坐标轴刻度看不清时，用 zoom 把一部分放大再看（如 `zoom 结果目录 31 右上`）。"]
    (d / "图表.md").write_text("\n".join(lines), encoding="utf-8")


# ---------- search ----------

def cmd_search(a):
    ws = Workspace.open(a.out)
    qs = [q.strip() for q in a.q if q.strip()]
    if not qs:
        raise UserError("请用 --q 写检索词，每组一个 --q，如 --q \"spatial transcriptomics glioblastoma\"")
    _, title, _ = ws.manuscript()
    old = ws.search()
    since = old.get("起始年份") or (time.localtime().tm_year - a.years)
    done = set(old.get("queries", []))
    todo = [q for q in qs if q not in done]
    if not todo:
        print("这些检索词都查过了，结果在「检索结果.md」")
        return
    store = {}
    for w in old.get("works", []):
        store[w["DOI"] or "t:" + mr_search.title_key(w["题目"])] = w
    http = mr_search.Http()
    sr = mr_search.Searcher(http)
    added = 0
    for q in todo:
        before = len(store)
        try:
            recs = sr.openalex(q, since, a.n) + sr.s2(q, since, a.n)
        except mr_search.NetworkDown:
            raise UserError("连不上 OpenAlex 和 Semantic Scholar，请检查网络后再运行 search。"
                            "没有检索结果就不能判断新意，不要跳过这一步")
        for r in recs:
            mr_search.merge(store, r, q)
        added += len(store) - before
        print(f"「{q}」：{len(recs)} 条结果，新增 {len(store) - before} 篇")
    works = list(store.values())
    for w in works:
        if mr_search.is_self(w, title):
            w["本稿"] = True
    works = mr_search.number(works)
    data = {"works": works, "queries": old.get("queries", []) + todo, "起始年份": since,
            "notes": old.get("notes", []) + sr.notes}
    (ws.cache / "search.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    (ws.out / SEARCH_MD).write_text(mr_search.render_md(data), encoding="utf-8")
    real = [w for w in works if not w.get("本稿")]
    print(f"\n共 {len(real)} 篇（{since} 年至今），写在「{SEARCH_MD}」")
    for n in sr.notes:
        print(f"注意：{n}")
    if any(w.get("本稿") for w in works):
        print("有一篇像是本稿自己（预印本或已发表版本），已排除，不算相近工作")
    if added == 0:
        print("这次没检索到新文献，换更具体的说法（方法名 + 对象 + 数据类型）再查一组")
    print(f"\n下一步：读「{SEARCH_MD}」找相近工作；三位审稿人按 SKILL.md 填写 {REVIEW}，然后：\n  {_cmd('check', ws.out)}")


# ---------- find ----------

def _matcher(word: str):
    if re.search(r"[㐀-鿿]", word):
        return lambda t: word.lower() in t.lower()
    flags = 0 if any(c.isupper() for c in word) else re.I
    left = r"(?<![A-Za-z0-9])" if word[:1].isalnum() else ""
    right = r"(?![A-Za-z0-9])" if len(word) <= 3 and word[-1:].isalnum() else ""
    rx = re.compile(left + re.escape(word) + right, flags)
    return lambda t: bool(rx.search(t))


def cmd_find(a):
    ws = Workspace.open(a.out)
    if not a.words:
        raise UserError("请写关键词")
    tests = [_matcher(w) for w in a.words]
    units, _, _ = ws.manuscript()
    hits = 0
    for u in units:
        if all(t(u["文本"]) for t in tests):
            tag = "｜".join(x for x in (u["类别"] if u["类别"] != "正文" else u.get("章节") or "",
                                        f"第 {u['页']} 页" if u.get("页") else "") if x)
            print(f"【第 {u['段']} 段" + (f"｜{tag}" if tag else "") + f"】{u['文本'][:600]}")
            hits += 1
            if hits >= 40:
                print("\n结果太多，请多加一个关键词缩小范围")
                return
    words = "」「".join(a.words)
    if not hits:
        print(f"稿件里没有同时包含「{words}」的段落（英文按整词查找，写了大写就区分大小写）。"
              f"如果要以此作为依据（比如「稿件没有报告某项检验」），可以写进说明里")
    else:
        print(f"\n共 {hits} 段")


def cmd_zoom(a):
    ws = Workspace.open(a.out)
    region = parse_region(a.region)
    tag = a.region.strip() if a.region.strip() in REGION_NAMES else "-".join(f"{v:g}" for v in region)
    src = a.target.strip()
    m = re.fullmatch(r"(?:第\s*)?(\d+)(?:\s*页)?(?:\.png)?", src)
    ws.figdir.mkdir(parents=True, exist_ok=True)
    pdf = ws.settings.get("看图PDF") or (ws.settings.get("稿件") if ws.settings.get("稿件格式") == ".pdf" else "")
    if m and pdf:
        if not Path(pdf).exists():
            raise UserError(f"找不到 PDF：{pdf}")
        n = int(m.group(1))
        out = render_region(Path(pdf), n, region, ws.figdir / f"第{n}页_{tag}.png")
    else:
        from PIL import Image
        p = ws.figdir / src
        if not p.exists():
            raise UserError(f"原文/图/ 里没有 {src}。写页码（如 31）或 原文/图/ 里的文件名")
        im = Image.open(p)
        w, h = im.size
        box = (int(region[0] * w), int(region[1] * h), int(region[2] * w), int(region[3] * h))
        part = im.crop(box)
        k = max(1.0, min(4.0, 2000 / max(1, part.width)))
        part = part.resize((int(part.width * k), int(part.height * k)), Image.LANCZOS)
        out = ws.figdir / f"{p.stem}_{tag}.png"
        part.convert("RGB").save(out, optimize=True)
    print(f"已放大：原文/图/{out.name}（用 Read 打开看；从这张图读出的数字，「看图」写这个文件名）")


# ---------- check / build ----------

def run_check(ws: Workspace):
    units, title, _ = ws.manuscript()
    search = ws.search()
    ctx = Ctx(units, ws.clues(), search, ws.figs(), title, ws.zh)
    rv, err = load_json(ws.out / REVIEW)
    return check_review(rv, err, ctx), search, title


def _stale(ws: Workspace) -> list[str]:
    p = Path(ws.settings.get("稿件", ""))
    if p.exists() and md5_of(p) != ws.settings.get("稿件md5"):
        return [f"稿件「{p.name}」在 extract 之后改过了。意见是按改之前的稿件核对的；要按新稿件审，重新运行 extract"
                f"（审稿.json 会保留），再 check 按提示改段号"]
    return []


def cmd_check(a):
    ws = Workspace.open(a.out)
    for w in _stale(ws):
        print(f"提醒：{w}")
    res, search, _ = run_check(ws)
    if not res.filled:
        print(f"{REVIEW} 还没有填。请按 SKILL.md 先做新意检索（search），再由三位审稿人逐条填写意见，然后运行 check。")
        return
    for e in res.errors:
        print(f"要改：{e}")
    for w in res.warnings:
        print(f"提醒：{w}")
    ops = list(res.by_id.values())
    cnt = {s: sum(1 for o in ops if o["严重程度"] == s) for s in SEVERITY}
    print(f"\n{len(res.reviewers)} 位审稿人共 {len(ops)} 条意见（" + "、".join(f"{k} {v}" for k, v in cnt.items()) + "）；"
          f"一致性线索 {len(res.clue_rows)}/{len(ws.clues())} 条已处理；引用检索文献 {len(res.cited)} 篇")
    if res.ok:
        print(f"全部通过。先把编辑信结论、各审稿人的必改项列给用户看，再生成结果：\n  {_cmd('build', ws.out)}")
    else:
        print(f"还有 {len(res.errors)} 处要改")


def cmd_build(a):
    ws = Workspace.open(a.out)
    res, search, title = run_check(ws)
    if not res.filled:
        raise UserError(f"{REVIEW} 还没有填")
    if not res.ok:
        raise UserError(f"还有 {len(res.errors)} 处要改，先运行 check 按提示改好：\n  {_cmd('check', ws.out)}")
    data = report.collect(res, ws.settings, title)
    paths = [report.write_docx(ws.out, data), report.write_excel(ws.out, data),
             report.write_novelty(ws.out, data, search), report.write_txt(ws.out, data)]
    for w in _stale(ws):
        print(f"提醒：{w}")
    ops = [o for r in data["reviewers"] for o in r["意见"]]
    must = [o for o in ops if o["严重程度"] == "必改"]
    print(f"编辑意见：{res.editor.get('修改程度')}（修改工作量，不是录用预测）；{len(ops)} 条意见，必改 {len(must)} 条：")
    for o in must:
        print(f"  {o['编号']}　{o['要点']}")
    print("已生成：\n" + "\n".join(f"  {p}" for p in paths))
    print("想演练回复：把「审稿意见.txt」和稿件交给「审稿意见处理」技能。")


def main(argv=None):
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    ap = argparse.ArgumentParser(prog="mock_review.py", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    e = sub.add_parser("extract", help="读稿件，导出图页，扫一致性线索，生成审稿.json")
    e.add_argument("manuscript", help="稿件（.pdf / .docx / .tex / .md / .txt）")
    e.add_argument("--journal", help="目标期刊")
    e.add_argument("--type", help=f"稿件类型：{' / '.join(MS_TYPES)}")
    e.add_argument("--concern", help="作者最担心的问题，审稿人会重点看")
    e.add_argument("--lang", choices=("中文", "英文"), help="审稿语言，默认跟稿件一致")
    e.add_argument("--pdf", help="稿件不是 PDF 时，另给一份含图的 PDF 用来看图")
    e.add_argument("--out", help="结果目录，默认在稿件旁边新建「模拟审稿_稿件名」")
    zp.add_args(e, full=False)
    s = sub.add_parser("search", help="检索近几年相近工作")
    s.add_argument("out", help="结果目录")
    s.add_argument("--q", action="append", default=[], help="检索词，可写多个 --q")
    s.add_argument("--years", type=int, default=3, help="查最近几年，默认 3（以第一次检索时为准）")
    s.add_argument("--n", type=int, default=15, help="每个数据库每组检索词取几条，默认 15")
    f = sub.add_parser("find", help="按关键词在稿件里找段落")
    f.add_argument("out", help="结果目录")
    f.add_argument("words", nargs="*", help="关键词，多个词表示同时包含")
    z = sub.add_parser("zoom", help="把图页的一部分放大成高清图，看清小字和数字")
    z.add_argument("out", help="结果目录")
    z.add_argument("target", help="PDF 页码（如 31）或 原文/图/ 里的文件名")
    z.add_argument("region", help=f"{' / '.join(REGION_NAMES)}，或 x0,y0,x1,y1（0～1，从左上角算）")
    c = sub.add_parser("check", help="核对审稿.json")
    c.add_argument("out", help="结果目录")
    b = sub.add_parser("build", help="生成审稿意见、修改任务表、新意对比")
    b.add_argument("out", help="结果目录")
    a = ap.parse_args(argv)
    try:
        {"extract": cmd_extract, "search": cmd_search, "find": cmd_find, "zoom": cmd_zoom, "check": cmd_check,
         "build": cmd_build}[a.cmd](a)
    except UserError as err:
        print(f"出错了：{err}", file=sys.stderr)
        return 2
    except PermissionError as err:
        name = Path(err.filename or "").name
        print(f"出错了：没法写入 {err.filename}。" + ("如果这个文件正在 Excel / WPS / Word 里打开，请先关掉再运行。"
                                                 if name.endswith((".xlsx", ".docx")) else ""), file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
