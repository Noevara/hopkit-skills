"""开题、答辩 PPT 共用的命令行：extract / stats / figure / template / build / check。

各技能共用。源文件在 _shared/deck_cli.py，打包时复制进技能的 scripts/，不要在技能里单独改。
两个技能的入口脚本只提供 Skill（称呼、默认值、内容检查），其余都在这里。
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import shutil
import subprocess
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Callable

import zy_privacy as zp

import datatools as dtl
import deck_build as build_mod
import deck_numcheck as numcheck
import deck_render as render
import deck_template as tpl
import mr_read
import quote_check as qc
from materials import Doc, collect, read_docx
from zy_tmp import work_tmp

CHART_MARK = "<!-- 以下为图表计算，每次生成 PPT 时自动更新 -->"
KIND_LABEL = {"text": "文本", "docx": "Word", "pptx": "PPT", "table": "表格", "image": "图片", "pdf": "PDF", "other": "其他"}
STRUCTURED = {".docx", ".pdf", ".tex"}
CACHE_DIR = ".原文缓存"
MAX_FIG_PAGES = 80


@dataclass
class Skill:
    profile: build_mod.Profile
    out_prefix: str  # 默认输出目录的前缀，如「开题PPT」
    qa_file: str  # 问答预演的文件名
    qa_title: str
    lint: Callable[[list[dict], dict, list[str]], None]  # (页面, 内容, warnings)


def fail(skill: Skill, msg: str, code: int = 1):
    print(f"[{skill.out_prefix}] {msg}", file=sys.stderr)
    sys.exit(code)


def _unique(path: Path) -> Path:
    if not path.exists():
        return path
    for i in range(2, 100):
        p = path.with_name(f"{path.stem}_{i}{path.suffix}")
        if not p.exists():
            return p
    return path


# ---------- 读材料（Word、PDF、LaTeX 带结构，PDF 也能读） ----------

def _cached_read(path: Path, cache: Path | None) -> tuple[list[dict], str, dict]:
    key = None
    if cache is not None:
        key = cache / f"{mr_read.md5_of(path)}.json"
        if key.exists():
            try:
                d = json.loads(key.read_text(encoding="utf-8"))
                return d["units"], d["title"], d["pdf"]
            except (ValueError, KeyError):
                pass
    units, title, info = mr_read.read_manuscript(path)
    if key is not None:
        cache.mkdir(parents=True, exist_ok=True)
        key.write_text(json.dumps({"units": units, "title": title, "pdf": info}, ensure_ascii=False), encoding="utf-8")
    return units, title, info


def load_docs(roots: list[Path], skip: list[Path], cache: Path | None) -> tuple[list[Doc], dict]:
    """返回 (文档, {相对路径: (段落, 题目, PDF 信息)})。Word、PDF、LaTeX 的「行号」就是段落编号。"""
    docs = collect(roots, skip=skip)
    structure = {}
    for d in docs:
        suf = d.path.suffix.lower()
        if suf not in STRUCTURED:
            continue
        try:
            units, title, info = _cached_read(d.path, cache)
        except Exception as e:  # noqa: BLE001  单个文件读坏不影响其他文件
            msg = str(e) if isinstance(e, mr_read.UserError) else f"{type(e).__name__}: {str(e)[:120]}"
            d.meta["读取失败"] = msg
            if suf == ".pdf":
                d.meta["提示"] = "PDF 里读不到文字，可能是扫描版。请提供 Word 版，或自己打开查看"
            continue
        d.lines = [re.sub(r"\s+", " ", u["文本"]).strip() for u in units]
        d.kind = {".pdf": "pdf", ".docx": "docx"}.get(suf, "text")
        d.meta.pop("读取失败", None)
        structure[d.rel] = (units, title, info)
    return docs, structure


def _record_doc(out: Path) -> list[Doc]:
    rec = out / "计算记录.md"
    if not rec.exists():
        return []
    return [Doc(rec, "计算记录.md", "text", rec.read_text(encoding="utf-8").splitlines())]


# ---------- extract ----------

def default_out(skill: Skill, first: Path) -> Path:
    first = first.resolve()
    if first.is_dir():
        return first.parent / f"{skill.out_prefix}_{first.name}"
    return first.parent / f"{skill.out_prefix}_{first.stem}"


def _export_figures(d: Doc, info: dict, out: Path, no_figures: bool) -> list[str]:
    """把 Word 里的图、PDF 里有图的页导出成图片，放到「论文图片」下。"""
    if no_figures:
        return []
    fig = out / "论文图片" / d.path.stem
    suf = d.path.suffix.lower()
    rows = []
    try:
        if suf == ".docx":
            for it in mr_read.docx_images(d.path, fig):
                if it.get("文件"):
                    rows.append(f"- `论文图片/{d.path.stem}/{it['文件']}`")
                else:
                    rows.append(f"- {it['来源']}：{it.get('说明', '导不出来')}")
        elif suf == ".pdf":
            pages = (info.get("图页") or [])[:MAX_FIG_PAGES]
            names = mr_read.render_pages(d.path, [p["页"] for p in pages], fig) if pages else []
            for p, n in zip(pages, names):
                cap = "；".join(p.get("图注") or [])
                rows.append(f"- `论文图片/{d.path.stem}/{n}`" + (f"（{cap}）" if cap else "") + ("（整页都是图）" if p.get("整页图") else ""))
    except Exception as e:  # noqa: BLE001
        rows.append(f"- 图片导出失败（{type(e).__name__}），需要时请自己截图放进输出目录")
    return rows


def _structure_section(d: Doc, units: list[dict], info: dict, figs: list[str]) -> list[str]:
    out = []
    heads = [u for u in units if u.get("标题")]
    caps = [u for u in units if u.get("类别") in ("图注", "表注")]
    if info.get("总页数"):
        out.append(f"PDF 共 {info['总页数']} 页。")
    if heads:
        out += ["", "**章节**（行号对应下面的内容）", "", "| 行 | 章节 |", "|---|---|"]
        out += [f"| {u['段']} | {re.sub(r'[|]', '／', u['文本'])[:70]} |" for u in heads]
    if caps:
        out += ["", "**图注、表注**", "", "| 行 | 所在章节 | 内容 |", "|---|---|---|"]
        for u in caps:
            out.append(f"| {u['段']} | {u.get('章节', '')[:24].replace('|', '／')} | {re.sub(r'[|]', '／', u['文本'])[:70]} |")
    if figs:
        out += ["", "**导出的图片**（请打开查看，确认是哪张图；要用的图写进 image 页）", ""] + figs
    return out


def cmd_extract(skill: Skill, args):
    paths = [Path(p).expanduser() for p in args.paths]
    for p in paths:
        if not p.exists():
            fail(skill, f"找不到：{p}")
    zp.require(args, paths)
    out = Path(args.out).expanduser() if args.out else default_out(skill, paths[0])
    out.mkdir(parents=True, exist_ok=True)
    docs, structure = load_docs(paths, [out], out / CACHE_DIR)
    if not docs:
        fail(skill, "没有找到任何材料文件")
    counts: dict[str, int] = {}
    for d in docs:
        counts[d.kind] = counts.get(d.kind, 0) + 1
    lines = [
        "# 材料摘录", "",
        f"材料位置：{'、'.join(str(p.resolve()) for p in paths)}",
        f"生成时间：{dt.datetime.now().strftime('%Y-%m-%d %H:%M')}",
        "共 {} 个文件（{}）".format(len(docs), "、".join(f"{KIND_LABEL.get(k, k)} {v}" for k, v in counts.items())),
        "", "## 文件清单", "", "| 文件 | 类型 | 修改时间 | 大小 | 提示 |", "|---|---|---|---|---|",
    ]
    for d in docs:
        tips = [v if isinstance(v, str) else f"{k} {len(v)} 条" for k, v in d.meta.items() if k not in ("大小", "修改时间")]
        lines.append(f"| {d.rel} | {KIND_LABEL.get(d.kind, d.kind)} | {d.meta['修改时间']} | {d.meta['大小']} | {'；'.join(tips)} |")
    lines += ["", "## 各文件内容（带行号）", ""]
    fig_count = 0
    for d in docs:
        lines += [f"### {d.rel}", ""]
        if d.rel in structure:
            units, _, info = structure[d.rel]
            figs = _export_figures(d, info, out, args.no_figures)
            fig_count += sum(1 for x in figs if x.startswith("- `"))
            lines += _structure_section(d, units, info, figs)
            lines.append("")
            if d.path.suffix.lower() == ".docx":
                try:
                    _, extra = read_docx(d.path)
                    for k in ("修订", "批注"):
                        if k in extra:
                            v = extra[k]
                            lines.append(f"> {k}：" + (v if isinstance(v, str) else "；".join(v)))
                except Exception:  # noqa: BLE001
                    pass
        if d.kind == "table":
            lines += _table_section(d)
        elif d.kind == "image":
            lines.append(f"图片{'，' + d.meta['尺寸'] if '尺寸' in d.meta else ''}。需要放进 PPT 时用 image 页，请直接查看图片内容。")
        elif d.lines:
            body = d.lines[: args.max_lines]
            lines.append("```text")
            lines += [f"{i}: {t}" for i, t in enumerate(body, 1)]
            lines.append("```")
            if len(d.lines) > args.max_lines:
                lines.append(f"（共 {len(d.lines)} 行，只摘录前 {args.max_lines} 行；需要后面的内容，加 --max-lines 重新运行）")
        else:
            lines.append("（没有可读取的文字）" + (f"：{d.meta['读取失败']}" if "读取失败" in d.meta else ""))
        lines.append("")
    target = out / "材料摘录.md"
    target.write_text("\n".join(lines), encoding="utf-8")
    print(f"已读取 {len(docs)} 个文件，摘录写在：{target}")
    print(f"输出目录：{out}")
    if fig_count:
        print(f"导出了 {fig_count} 张图片：{out / '论文图片'}")
    for d in docs:
        note = f"（{d.meta['读取失败']}）" if "读取失败" in d.meta else ""
        print(f"  [{KIND_LABEL.get(d.kind, d.kind)}] {d.rel}{note}")


def _table_section(d: Doc) -> list[str]:
    out = []
    for name, rows in d.tables.items():
        if len(d.tables) > 1:
            out.append(f"**工作表 {name}**")
        if not rows:
            continue
        t = dtl.Table(d.path, rows[0], [r + [""] * (len(rows[0]) - len(r)) for r in rows[1:]], name)
        out.append(f"- {len(t.rows)} 行数据；列：{'、'.join(t.header)}")
        _, dropped = dtl.split_excluded(t, keep_all=False)
        if dropped:
            out.append(f"- **备注里注明要剔除的行**：{'；'.join(f'{k}（{why}）' for k, why in dropped)}。统计时默认不计入")
        out.append("- 均值、标准差、组间差异请用 stats 命令计算，不要心算")
        shown = rows if len(rows) <= 61 else rows[:31]
        out.append("```text")
        out += [f"{i}: {','.join(r)}" for i, r in enumerate(shown, 1)]
        out.append("```")
        if len(rows) > len(shown):
            out.append(f"（共 {len(rows) - 1} 行，只摘录前 30 行）")
    return out


# ---------- stats ----------

def _append_manual(out: Path, block: str) -> Path:
    rec = out / "计算记录.md"
    if not rec.exists():
        return dtl.append_record(out, block)
    text = rec.read_text(encoding="utf-8")
    head, mark, tail = text.partition(CHART_MARK)
    rec.write_text(head.rstrip("\n") + "\n\n" + block + (("\n" + mark + tail) if mark else ""), encoding="utf-8")
    return rec


def _write_chart_blocks(out: Path, blocks: list[str]):
    rec = out / "计算记录.md"
    if not rec.exists() and not blocks:
        return
    head = rec.read_text(encoding="utf-8").partition(CHART_MARK)[0].rstrip("\n") if rec.exists() else \
        "# 计算记录\n\nPPT 里用到的统计数字都在这里留底，可以对照原始数据复查。"
    body = head + "\n"
    if blocks:
        body += "\n" + CHART_MARK + "\n\n" + "\n".join(blocks)
    rec.write_text(body, encoding="utf-8")


def cmd_stats(skill: Skill, args):
    path = Path(args.data).expanduser().resolve()
    try:
        t = dtl.load_table(path, args.sheet)
        rows, dropped = dtl.split_excluded(t, args.keep_all)
        out = Path(args.out).expanduser().resolve()
        blocks = []
        for v in args.value:
            st = dtl.group_stats(t, rows, v, args.group)
            dec = dtl.decimals_of([r[t.col(v)] for r in t.rows])
            blocks.append(dtl.stats_markdown(t, path.name, v, args.group, st, dropped, args.baseline, dec))
    except dtl.DataError as e:
        fail(skill, str(e))
    rec = None
    for b in blocks:
        rec = _append_manual(out, b)
        print(b)
    print(f"已记入：{rec}")


# ---------- figure：从 PDF 里截一张图 ----------

def cmd_figure(skill: Skill, args):
    pdf = Path(args.pdf).expanduser().resolve()
    if not pdf.exists():
        fail(skill, f"找不到：{pdf}")
    if pdf.suffix.lower() != ".pdf":
        fail(skill, "figure 只能从 PDF 里截图。Word 里的图 extract 时已经导出到「论文图片」")
    out = Path(args.out).expanduser().resolve()
    target = _unique(out / "论文图片" / pdf.stem / f"{args.name or f'第{args.page}页截图'}.png")
    target.parent.mkdir(parents=True, exist_ok=True)
    try:
        region = mr_read.parse_region(args.region) if args.region else (0, 0, 1, 1)
        mr_read.render_region(pdf, args.page, region, target)
    except (mr_read.UserError, ValueError, IndexError) as e:
        fail(skill, f"截图没有成功：{e}。--region 可以写 {'、'.join(mr_read.REGION_NAMES)}，或 x0,y0,x1,y1（0～1，从左上角算）")
    print(f"已截图：{target}")
    print("请打开确认截得完整，再写进 image 页")


# ---------- template ----------

def cmd_template(skill: Skill, args):
    path = Path(args.template).expanduser().resolve()
    try:
        prs = tpl.open_template(path)
        md, _ = tpl.describe(prs, path)
    except tpl.TemplateError as e:
        fail(skill, str(e))
    out = Path(args.out).expanduser().resolve()
    out.mkdir(parents=True, exist_ok=True)
    (out / "模板说明.md").write_text(md, encoding="utf-8")
    print(f"模板说明：{out / '模板说明.md'}")
    n = _template_preview(path, out / "模板预览", len(prs.slides))
    if n:
        print(f"样页预览：{out / '模板预览'}（{n} 张，请打开看，再决定封面、内容页借用哪一页）")
    elif len(prs.slides):
        print("本机没有 LibreOffice，没有生成样页预览图。请按「模板说明.md」里的形状编号和文字判断；拿不准时问用户封面、内容页是第几页")
    if not len(prs.slides):
        print("这个模板没有样页，只有版式：template 写文件路径即可，自动按「标题幻灯片」「仅标题」等版式生成")


def find_soffice() -> str | None:
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    for p in ("/Applications/LibreOffice.app/Contents/MacOS/soffice",
              r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        if Path(p).exists():
            return p
    return None


def _template_preview(path: Path, outdir: Path, n_slides: int) -> int:
    if not n_slides:
        return 0
    soffice = find_soffice()
    if not soffice:
        return 0
    with work_tmp() as tmp:
        try:
            r = subprocess.run([soffice, "--headless", f"-env:UserInstallation={Path(tmp, 'profile').as_uri()}",
                                "--convert-to", "pdf", "--outdir", str(tmp), str(path)],
                               capture_output=True, text=True, timeout=180)
        except (subprocess.TimeoutExpired, OSError):
            return 0
        made = Path(tmp) / (path.stem + ".pdf")
        if r.returncode != 0 or not made.exists():
            return 0
        try:
            return len(mr_read.render_pages(made, list(range(1, min(n_slides, 40) + 1)), outdir, width=960))
        except Exception:  # noqa: BLE001
            return 0


# ---------- 核对：引文、参考文献、问答 ----------

def _source_of(docs: list[Doc]) -> qc.Source:
    units = [(f"{d.rel} 第 {i} 行", ln) for d in docs for i, ln in enumerate(d.lines, 1) if ln.strip()]
    return qc.Source(units, "行")


def _where(units: list) -> str:
    return "；".join(str(u) for u in units[:2]) + (f" 等 {len(units)} 处" if len(units) > 2 else "")


def check_quotes(items: list[dict], src: qc.Source) -> list[dict]:
    out = []
    for it in items:
        m = src.locate(it["text"])
        out.append({**it, "status": m.status, "where": _where(m.units), "original": m.original, "note": m.note})
    return out


_REF_HEAD = re.compile(r"^\s*[\[［(（]?\d+[\]］)）.、]\s*")
_REF_SPLIT = re.compile(r"[.,，。;；:：?？!！\[\]［］()（）]\s*")


def check_refs(items: list[dict], src: qc.Source) -> list[dict]:
    """整条找到最好；格式不同时退一步，看题名（最长的一段）在不在材料里。"""
    out = []
    for it in items:
        text = _REF_HEAD.sub("", it["text"]).strip()
        m = src.locate(text)
        row = {**it, "status": "", "where": ""}
        if m.status in (qc.EXACT, qc.NEAR):
            row.update(status="整条一致" if m.status == qc.EXACT else "整条近似", where=_where(m.units))
        else:
            parts = sorted((p for p in _REF_SPLIT.split(text) if p.strip()), key=lambda p: -len(qc.canon(p)))
            head = parts[0] if parts else ""
            if len(qc.canon(head)) >= 8 and qc.canon(head) in src.canon:
                t = src.locate(head) if len(qc.canon(head)) >= (10 if qc._CJK.search(head) else 30) else None
                row.update(status="题名一致，作者、年份、卷期请自己核对", where=_where(t.units) if t else "")
            else:
                row.update(status="未找到")
        out.append(row)
    return out


def _cell(s: str, n: int = 50) -> str:
    s = re.sub(r"\s+", " ", str(s)).replace("|", "／")
    return s if len(s) <= n else s[:n - 1] + "…"


def _quote_md(rows: list[dict]) -> list[str]:
    bad = [x for x in rows if x["status"] != qc.EXACT]
    out = [f"共 {len(rows)} 段：{len(rows) - len(bad)} 段和材料逐字一致，**{len(bad)} 段需要你确认**。引文出错是硬伤，请对照原书原刊。", ""]
    out += ["| 页 | 引文 | 出处 | 结论 | 材料里的位置 | 说明 |", "|---|---|---|---|---|---|"]
    for x in sorted(rows, key=lambda a: a["status"] == qc.EXACT):
        note = x["note"] + (f"。原文：{_cell(x['original'], 60)}" if x["original"] and x["status"] != qc.EXACT else "")
        out.append(f"| {x['page']} | {_cell(x['text'])} | {_cell(x.get('from', ''), 24)} | {x['status']} | {_cell(x['where'], 40)} | {_cell(note, 90)} |")
    return out


def _ref_md(rows: list[dict]) -> list[str]:
    bad = [x for x in rows if x["status"] == "未找到"]
    out = [f"共 {len(rows)} 条，**{len(bad)} 条在材料里没找到**：这些很可能是记错或编出来的，必须查到原文才能放上去。", ""]
    out += ["| 页 | 文献 | 结论 | 材料里的位置 |", "|---|---|---|---|"]
    for x in sorted(rows, key=lambda a: a["status"] != "未找到"):
        out.append(f"| {x['page']} | {_cell(x['text'], 70)} | {x['status']} | {_cell(x['where'], 40)} |")
    return out


def qa_markdown(skill: Skill, spec: dict, src: qc.Source, corpus: numcheck.Corpus) -> tuple[str, int]:
    """问答预演：答案只能来自材料；每个答案摘一句原文（quote）逐字核对，答案里的数字也核对。"""
    items = render.as_list(spec.get("qa"))
    out = [f"# {skill.qa_title}", "", "答案都来自你的材料，每条列了出处，方便当场翻到。说话时请换成自己的话。", ""]
    problems = 0
    gaps = []
    done = []
    for i, it in enumerate(items, 1):
        if not isinstance(it, dict) or not it.get("q"):
            raise render.SpecError(f'qa 第 {i} 条要写成 {{"q": 问题, "a": 答案, "from": 章节, "quote": 原文一句}}，材料里没答案的写 "gap"')
        if it.get("gap") or not it.get("a"):
            gaps.append(it)
        else:
            done.append(it)
    for i, it in enumerate(done, 1):
        out += [f"## {i}. {it['q']}", "", str(it["a"]), ""]
        if it.get("from"):
            out.append(f"- 出处：{it['from']}")
        if it.get("quote"):
            m = src.locate(str(it["quote"]))
            ok = m.status in (qc.EXACT, qc.NEAR)
            if not ok:
                problems += 1
            out.append(f"- 原文：「{it['quote']}」——{m.status}" + (f"（{_where(m.units)}）" if m.units else ""))
        else:
            problems += 1
            out.append("- 原文：**没有摘原文，这条答案没法核对**")
        lost = []
        for s, pct in numcheck.numbers_in(str(it["a"])):
            if not corpus.find(s, pct, [])[0]:
                lost.append(s + ("%" if pct else ""))
        if lost:
            problems += 1
            out.append(f"- **答案里的数字没在材料里找到：{'、'.join(lost)}**")
        out.append("")
    if gaps:
        out += ["## 材料里没有答案，需要你和导师准备", ""]
        for it in gaps:
            out.append(f"- {it['q']}" + (f"（{it['gap']}）" if isinstance(it.get("gap"), str) else ""))
        out.append("")
    return "\n".join(out), problems


# ---------- build ----------

def _hex(v) -> str | None:
    s = str(v or "").strip().lstrip("#").upper()
    return s if re.fullmatch(r"[0-9A-F]{6}", s) else None


def _apply_look(spec: dict, skill: Skill, ctx, template_path: Path | None):
    """主色、字体：内容文件里写的优先，其次模板的主题，最后是默认。"""
    primary, accent = None, None
    if template_path is not None:
        prs = tpl.open_template(template_path)
        info = tpl.theme_info(prs)
        conf = spec.get("template") if isinstance(spec.get("template"), dict) else {}
        src = tpl.resolve(prs, conf.get("content"), "content")
        primary, accent = tpl.pick_colors(info, dark=bool(src) and tpl._lum(tpl.page_bg(src)) < 0.45)
        k = 0.0  # 主色上要压白字：太亮就加深一点
        while primary and k < 0.6 and tpl.contrast(render.blend(primary, "000000", k), "FFFFFF") < 3.2:
            k += 0.05
        if primary and k:
            primary = render.blend(primary, "000000", k)
        fonts = info["fonts"]
        ea, latin = fonts.get("minor_ea") or fonts.get("major_ea"), fonts.get("minor_latin") or fonts.get("major_latin")
        if ea and not ea.startswith("+"):
            ctx.font_ea = ea
        if latin and not latin.startswith("+"):
            ctx.font_latin = latin
    colors = spec.get("colors") if isinstance(spec.get("colors"), dict) else {}
    primary = _hex(colors.get("primary")) or primary
    accent = _hex(colors.get("accent")) or accent
    if primary or accent:
        th = dict(ctx.theme)
        if primary:
            th.update(primary=primary, tint=render.blend(primary, "FFFFFF", 0.9), soft=render.blend(primary, "FFFFFF", 0.7))
        if accent:
            th["accent"] = accent
        ctx.theme = th
    if spec.get("font"):
        ctx.font_ea = str(spec["font"])


def _template_path(spec: dict, out: Path) -> Path | None:
    t = spec.get("template")
    if not t:
        return None
    f = t.get("file") if isinstance(t, dict) else t
    if not f:
        raise render.SpecError('template 要写模板文件路径：{"template": {"file": "校徽模板.pptx", ...}}')
    p = Path(str(f)).expanduser()
    return p if p.is_absolute() else (out / p).resolve()


def cmd_build(skill: Skill, args):
    prof = skill.profile
    spec_path = Path(args.spec).expanduser().resolve()
    if not spec_path.exists():
        fail(skill, f"找不到内容文件：{spec_path}")
    try:
        spec = json.loads(spec_path.read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as e:
        fail(skill, f"内容文件不是合法的 JSON（第 {e.lineno} 行第 {e.colno} 列附近）：{e.msg}")
    out = spec_path.parent
    roots = [(out / Path(m).expanduser()).resolve() for m in render.as_list(spec.get("materials"))]
    for r in roots:
        if not r.exists():
            fail(skill, f"内容文件里 materials 指向的材料不存在：{r}")
    if not roots:
        fail(skill, "内容文件里要写 materials（材料文件夹或论文文件），否则没法核对数字和引文")
    has_date = bool(spec.get("date"))
    date = spec.get("date") or dt.date.today().isoformat()
    spec["date"] = date
    footer = " · ".join(str(x) for x in [spec.get("author", ""), prof.kind, date] if x)
    ctx = render.Ctx(spec_dir=out, roots=roots, out_dir=out, theme=prof.theme, kind=prof.kind, footer=footer,
                     show_sources=bool(spec.get("show_sources")), inline_math=True)
    if not has_date:
        ctx.manual.append("封面日期没写，用的是今天，请改成实际汇报的日期")
    try:
        tpath = _template_path(spec, out)
        _apply_look(spec, skill, ctx, tpath)
        prs = build_mod.build(spec, ctx, prof, tpath)
        skill.lint(build_mod.check_slides(spec), spec, ctx.warnings)
        _write_chart_blocks(out, ctx.chart_blocks)
        docs, _ = load_docs(roots, [out], out / CACHE_DIR)
        docs += _record_doc(out)
        src = _source_of(docs)
        qa_text, qa_bad = (qa_markdown(skill, spec, src, numcheck.Corpus(docs)) if spec.get("qa") else ("", 0))
    except (render.SpecError, dtl.DataError, tpl.TemplateError) as e:
        fail(skill, str(e))
    name = str(spec.get("output") or f"{prof.kind}_{date}.pptx")
    if not name.lower().endswith(".pptx"):
        name += ".pptx"
    target = _unique(out / name)
    prs.save(str(target))
    shutil.rmtree(out / ".公式缓存", ignore_errors=True)

    hits = numcheck.check(target, docs)
    quotes = check_quotes(ctx.quote_items, src)
    refs = check_refs(ctx.ref_items, src)
    manual = ctx.manual + [
        "用 PowerPoint 或 WPS 从头翻一遍：错字、文字压图、图表坐标轴单位",
        "每页「备注」里有讲稿和依据文件，上场前对着计时讲一遍",
    ]
    md = numcheck.checklist_markdown(target.name, hits, ctx.chart_notes, ctx.warnings, list(dict.fromkeys(manual)),
                                     dt.datetime.now().strftime("%Y-%m-%d %H:%M"))
    if quotes:
        md += "\n## 六、引文核对\n\n" + "\n".join(_quote_md(quotes)) + "\n"
    if refs:
        md += f"\n## {'七' if quotes else '六'}、参考文献核对\n\n" + "\n".join(_ref_md(refs)) + "\n"
    check_path = out / f"核对清单_{target.stem}.md"
    check_path.write_text(md, encoding="utf-8")
    script_path = out / f"讲稿_{target.stem}.md"
    minutes = float(spec["minutes"]) if spec.get("minutes") else None
    script_path.write_text(build_mod.script_markdown(ctx, prof, minutes, target.name), encoding="utf-8")
    if qa_text:
        (out / skill.qa_file).write_text(qa_text, encoding="utf-8")

    missing = [h for h in hits if h.status == "未找到"]
    print(f"已生成：{target}（{len(prs.slides)} 页）")
    print(f"核对清单：{check_path}")
    total = sum(x["seconds"] for x in ctx.script)
    print(f"讲稿：{script_path}（讲完约 {total / 60:.1f} 分钟" + (f"，规定 {minutes:g} 分钟）" if minutes else "）"))
    if qa_text:
        print(f"问答预演：{out / skill.qa_file}" + (f"（{qa_bad} 条要改：没有依据或数字对不上）" if qa_bad else ""))
    print(f"数字核对：共 {len(hits)} 处，{len(missing)} 处没在材料里找到")
    for h in missing:
        print(f"  第 {h.page} 页「{h.number}」：{h.context}")
    if quotes:
        bad = [x for x in quotes if x["status"] != qc.EXACT]
        print(f"引文核对：共 {len(quotes)} 段，{len(bad)} 段和材料不一致")
        for x in bad:
            print(f"  第 {x['page']} 页（{x['status']}）：{_cell(x['text'], 40)}")
    if refs:
        bad = [x for x in refs if x["status"] == "未找到"]
        print(f"参考文献核对：共 {len(refs)} 条，{len(bad)} 条没在材料里找到")
        for x in bad:
            print(f"  第 {x['page']} 页：{_cell(x['text'], 60)}")
    for w in ctx.warnings:
        print(f"  提醒：{w}")


# ---------- check ----------

def cmd_check(skill: Skill, args):
    pptx = Path(args.pptx).expanduser().resolve()
    if not pptx.exists():
        fail(skill, f"找不到：{pptx}")
    roots = [Path(m).expanduser().resolve() for m in args.materials]
    for r in roots:
        if not r.exists():
            fail(skill, f"找不到材料：{r}")
    docs, _ = load_docs(roots, [pptx.parent], pptx.parent / CACHE_DIR)
    docs += _record_doc(pptx.parent)
    hits = numcheck.check(pptx, docs)
    quotes = []
    for page, text, _ in numcheck.slide_items(pptx):
        for q in re.findall(r"「([^「」]{10,})」", text):
            quotes.append({"page": page, "text": q})
    quotes = check_quotes(quotes, _source_of(docs))
    md = numcheck.checklist_markdown(pptx.name, hits, [], [], ["复核只检查数字和「」里的引文，图表来源和排版请看首次生成时的核对清单"],
                                     dt.datetime.now().strftime("%Y-%m-%d %H:%M"))
    if quotes:
        md += "\n## 六、引文核对\n\n" + "\n".join(_quote_md(quotes)) + "\n"
    target = _unique(pptx.parent / f"核对清单_{pptx.stem}_复核.md")
    target.write_text(md, encoding="utf-8")
    missing = [h for h in hits if h.status == "未找到"]
    print(f"核对清单：{target}")
    print(f"数字核对：共 {len(hits)} 处，{len(missing)} 处没在材料里找到")
    for h in missing:
        print(f"  第 {h.page} 页「{h.number}」：{h.context}")
    if quotes:
        bad = [x for x in quotes if x["status"] != qc.EXACT]
        print(f"引文核对：共 {len(quotes)} 段，{len(bad)} 段和材料不一致")


# ---------- 入口 ----------

def main(skill: Skill, description: str):
    ap = argparse.ArgumentParser(description=description)
    sub = ap.add_subparsers(dest="cmd")

    p = sub.add_parser("extract", help="读材料（Word、PDF、LaTeX、Markdown、表格），生成带行号的「材料摘录.md」，并导出论文里的图")
    p.add_argument("paths", nargs="+", help="论文文件或材料文件夹")
    p.add_argument("--out", help=f"输出目录，默认在材料旁边新建「{skill.out_prefix}_名称」")
    p.add_argument("--max-lines", type=int, default=3000, help="每个文件最多摘录多少行（段），默认 3000")
    p.add_argument("--no-figures", action="store_true", help="不导出图片")
    zp.add_args(p)

    p = sub.add_parser("stats", help="计算均值、标准差、组间差异，并写入「计算记录.md」")
    p.add_argument("data", help="CSV 或 Excel 文件")
    p.add_argument("--value", action="append", required=True, help="数值列名，可写多次")
    p.add_argument("--group", help="分组列名")
    p.add_argument("--baseline", help="基准组（如对照组），会算出各组与它的差值和相对变化")
    p.add_argument("--sheet", help="Excel 工作表名，默认第一个")
    p.add_argument("--keep-all", action="store_true", help="不按备注剔除，所有行都计入")
    p.add_argument("--out", required=True, help="输出目录（和 build 用同一个）")

    p = sub.add_parser("figure", help="从 PDF 里截一张图，存到「论文图片」")
    p.add_argument("pdf")
    p.add_argument("--page", type=int, required=True, help="PDF 第几页")
    p.add_argument("--region", help="截哪一块：上、下、左上、上三分之一……或 x0,y0,x1,y1（0～1），不写就是整页")
    p.add_argument("--name", help="图片文件名，如 图3-2")
    p.add_argument("--out", required=True, help="输出目录")

    p = sub.add_parser("template", help="读学校 / 课题组的 PPT 模板，生成「模板说明.md」和样页预览图")
    p.add_argument("template", help=".pptx 或 .potx 模板")
    p.add_argument("--out", required=True, help="输出目录")

    p = sub.add_parser("build", help="按内容 JSON 生成 PPT、核对清单、讲稿")
    p.add_argument("spec", help="内容 JSON，放在输出目录里")

    p = sub.add_parser("check", help="PPT 改过之后重新核对数字和引文")
    p.add_argument("pptx")
    p.add_argument("--materials", nargs="+", required=True, help="论文文件或材料文件夹")

    args = ap.parse_args()
    handlers = {"extract": cmd_extract, "stats": cmd_stats, "figure": cmd_figure, "template": cmd_template,
                "build": cmd_build, "check": cmd_check}
    if args.cmd not in handlers:
        ap.print_help()
        return
    try:
        handlers[args.cmd](skill, args)
    except mr_read.UserError as e:
        fail(skill, str(e))
