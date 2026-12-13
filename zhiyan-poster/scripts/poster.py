"""学术会议海报：命令行入口。

用法：
  python poster.py extract 课题文件夹/ [--out 输出目录]
  python poster.py stats 数据.csv --value "PCE(%)" --group 组别 [--baseline 对照] --out 输出目录
  python poster.py sizes
  python poster.py build 输出目录/海报内容.json [--pdf]
  python poster.py check 海报.pptx --materials 课题文件夹/ [--size A0 --orientation 竖版]
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import shutil
import subprocess
import sys
from dataclasses import dataclass
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import zy_privacy as zp  # noqa: E402
from zy_tmp import work_tmp  # noqa: E402

import datatools as dtl  # noqa: E402
import numcheck  # noqa: E402
from materials import Doc, collect  # noqa: E402

CHART_MARK = "<!-- 以下为图表计算，每次生成海报时自动更新 -->"
RECORD_HEAD = "# 计算记录\n\n海报里用到的统计数字都在这里留底，可以对照原始数据复查。\n"


def fail(msg: str, code: int = 1):
    print(f"[海报] {msg}", file=sys.stderr)
    sys.exit(code)


def default_out(first: Path) -> Path:
    first = first.resolve()
    base = first if first.is_dir() else first.parent
    return base.parent / f"海报_{base.name}"


# ---------- extract ----------

KIND_LABEL = {"text": "文本", "docx": "Word", "pptx": "PPT", "table": "表格", "image": "图片", "pdf": "PDF", "other": "其他"}


def cmd_extract(args):
    paths = [Path(p).expanduser() for p in args.paths]
    for p in paths:
        if not p.exists():
            fail(f"找不到：{p}")
    zp.require(args, paths)
    out = Path(args.out).expanduser() if args.out else default_out(paths[0])
    docs = collect(paths, skip=[out])
    if not docs:
        fail("文件夹里没有找到任何材料文件")
    out.mkdir(parents=True, exist_ok=True)
    counts: dict[str, int] = {}
    for d in docs:
        counts[d.kind] = counts.get(d.kind, 0) + 1
    lines = [
        "# 材料摘录",
        "",
        f"材料位置：{'、'.join(str(p.resolve()) for p in paths)}",
        f"生成时间：{dt.datetime.now().strftime('%Y-%m-%d %H:%M')}",
        "共 {} 个文件（{}）".format(len(docs), "、".join(f"{KIND_LABEL[k]} {v}" for k, v in counts.items())),
        "",
        "## 文件清单",
        "",
        "| 文件 | 类型 | 修改时间 | 大小 | 提示 |",
        "|---|---|---|---|---|",
    ]
    for d in docs:
        tips = [v if isinstance(v, str) else f"{k} {len(v)} 条" for k, v in d.meta.items() if k not in ("大小", "修改时间")]
        lines.append(f"| {d.rel} | {KIND_LABEL[d.kind]} | {d.meta['修改时间']} | {d.meta['大小']} | {'；'.join(tips)} |")
    lines += ["", "## 各文件内容（带行号）", ""]
    for d in docs:
        lines.append(f"### {d.rel}")
        lines.append("")
        if d.kind == "table":
            lines += table_section(d)
        elif d.kind == "image":
            lines.append(image_tip(d))
        elif d.kind == "pdf":
            lines.append("PDF 未自动解析。如果内容和海报有关，请直接阅读这份 PDF。")
        elif d.lines:
            for k in ("修订", "批注"):
                if k in d.meta:
                    v = d.meta[k]
                    lines.append(f"> {k}：" + (v if isinstance(v, str) else "；".join(v)))
            body = d.lines[: args.max_lines]
            lines.append("```text")
            lines += [f"{i}: {t}" for i, t in enumerate(body, 1)]
            lines.append("```")
            if len(d.lines) > args.max_lines:
                lines.append(f"（共 {len(d.lines)} 行，只摘录前 {args.max_lines} 行）")
        else:
            lines.append("（没有可读取的文字）" + (f"：{d.meta['读取失败']}" if "读取失败" in d.meta else ""))
        lines.append("")
    target = out / "材料摘录.md"
    target.write_text("\n".join(lines), encoding="utf-8")
    print(f"已读取 {len(docs)} 个文件，摘录写在：{target}")
    print(f"输出目录：{out}")
    for d in docs:
        print(f"  [{KIND_LABEL[d.kind]}] {d.rel}" + (f"（{d.meta['尺寸']}）" if d.kind == "image" and "尺寸" in d.meta else ""))


def image_tip(d: Doc) -> str:
    size = d.meta.get("尺寸")
    tip = f"图片{'，' + size + ' 像素' if size else ''}。需要放进海报时用 image 区块，请直接打开看内容是否完整（有没有画完、单位和图例是否齐全）。"
    if size:
        pw = int(size.split("×")[0])
        tip += f"按印刷要求（≥150 dpi），这张图最多印 {pw / 150 * 2.54:.1f} cm 宽；A0 海报一栏约 25 cm 宽。"
    return tip


def table_section(d: Doc) -> list[str]:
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
            out.append(f"- **备注里注明要剔除的行**：{'；'.join(f'{k}（{why}）' for k, why in dropped)}。统计时默认不计入，海报上要说明")
        out.append("- 均值、标准差、组间差异请用 stats 命令计算，不要心算")
        shown = rows if len(rows) <= 61 else rows[:31]
        out.append("```text")
        out += [f"{i}: {','.join(r)}" for i, r in enumerate(shown, 1)]
        out.append("```")
        if len(rows) > len(shown):
            out.append(f"（共 {len(rows) - 1} 行，只摘录前 30 行）")
    return out


# ---------- stats ----------

def cmd_stats(args):
    path = Path(args.data).expanduser().resolve()
    try:
        t = dtl.load_table(path, args.sheet)
        rows, dropped = dtl.split_excluded(t, args.keep_all)
        out = Path(args.out).expanduser().resolve()
        rel = path.name
        for root in [Path(r).expanduser().resolve() for r in (args.root or [])] or [path.parent]:
            if path.is_relative_to(root):
                rel = path.relative_to(root).as_posix()
        blocks = []
        for v in args.value:
            st = dtl.group_stats(t, rows, v, args.group)
            dec = dtl.decimals_of([r[t.col(v)] for r in t.rows])
            blocks.append(dtl.stats_markdown(t, rel, v, args.group, st, dropped, args.baseline, dec))
    except dtl.DataError as e:
        fail(str(e))
    out.mkdir(parents=True, exist_ok=True)
    rec = None
    for b in blocks:
        rec = _append_manual(out, b)
        print(b)
    print(f"已记入：{rec}")


def _append_manual(out: Path, block: str) -> Path:
    rec = out / "计算记录.md"
    text = rec.read_text(encoding="utf-8") if rec.exists() else RECORD_HEAD
    head, mark, tail = text.partition(CHART_MARK)
    rec.write_text(head.rstrip("\n") + "\n\n" + block + (("\n" + mark + tail) if mark else ""), encoding="utf-8")
    return rec


def _write_chart_blocks(out: Path, blocks: list[str]):
    rec = out / "计算记录.md"
    head = rec.read_text(encoding="utf-8").partition(CHART_MARK)[0].rstrip("\n") if rec.exists() else RECORD_HEAD.rstrip("\n")
    body = head + "\n"
    if blocks:
        body += "\n" + CHART_MARK + "\n\n" + "\n".join(blocks)
    rec.write_text(body, encoding="utf-8")


# ---------- sizes ----------

def cmd_sizes(args):
    import render_poster as rp

    def pad(s, n):  # 中文按两个字符宽对齐
        return s + " " * max(n - sum(2 if ord(c) > 0x2E80 else 1 for c in s), 1)

    rows = rp.sizes_table()
    print("预置海报尺寸（size 写名称，orientation 写 竖版 / 横版）：\n")
    widths = (16, 22, 18, 30)
    print("".join(pad(h, w) for h, w in zip(("名称", "页面尺寸", "英寸", "默认字号"), widths)) + "说明")
    for r in rows:
        print("".join(pad(v, w) for v, w in zip(r[:4], widths)) + r[4])
    print("\n自定义尺寸：\"size\": {\"width_cm\": 宽, \"height_cm\": 高}（或 width_in / height_in）。")
    print(f"PowerPoint 页面最长边上限 {rp.PPT_MAX_CM} cm（56 英寸）。更大的海报按比例缩小设计，"
          "加 \"print_scale\": 2 之类的放大倍数，打印时让打印店按比例放大。")
    print("字号按海报面积自动换算：A0 正文约 32 pt、标题约 96 pt；内容放不下时正文最小缩到 A0 的 24 pt。")


# ---------- 数字核对 ----------

@dataclass
class PHit:
    where: str
    number: str
    context: str
    status: str
    found: str


def _record_doc(out: Path) -> list[Doc]:
    rec = out / "计算记录.md"
    if not rec.exists():
        return []
    return [Doc(rec, "计算记录.md", "text", rec.read_text(encoding="utf-8").splitlines())]


def poster_numbers(pptx: Path, docs: list[Doc]) -> list[PHit]:
    import printcheck as pc
    from pptx import Presentation

    prs = Presentation(str(pptx))
    meta = pc.poster_meta(prs)
    W, H = pc.cm(prs.slide_width), pc.cm(prs.slide_height)
    ncols = int(meta.get("columns") or 0)
    corpus = numcheck.Corpus(docs)
    rels = [d.rel for d in docs]
    hits: list[PHit] = []
    seen = set()
    for slide in prs.slides:
        notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        prefer = [r for r in rels if r in notes or Path(r).name in notes]
        for sh in pc.iter_shapes(slide.shapes):
            if sh.name.startswith(numcheck.SKIP_SHAPE_PREFIX):
                continue
            texts = []
            if sh.has_text_frame:
                texts += [p.text.strip() for p in sh.text_frame.paragraphs if p.text.strip()]
            if getattr(sh, "has_table", False) and sh.has_table:
                texts += [c.text.strip() for row in sh.table.rows for c in row.cells if c.text.strip()]
            if not texts:
                continue
            where = pc.locate(sh, W, H, ncols)
            for text in texts:
                for s, pct in numcheck.numbers_in(text):
                    key = (where, s, text)
                    if key in seen:
                        continue
                    seen.add(key)
                    status, locs = corpus.find(s, pct, prefer)
                    ctx_txt = text if len(text) <= 60 else text[:58] + "…"
                    hits.append(PHit(where, s + ("%" if pct else ""), ctx_txt, status or "未找到",
                                     numcheck._loc_text(locs, prefer) if locs else ""))
    return hits


def _cell(s: str) -> str:
    return s.replace("|", "／").replace("\n", " ")


def checklist(pptx_name: str, hits: list[PHit], rep, chart_notes, warnings, manual, cols_text: str = "") -> str:
    import printcheck as pc

    missing = [h for h in hits if h.status == "未找到"]
    found = [h for h in hits if h.status != "未找到"]
    must = [i for i in rep.issues if i.level == pc.MUST]
    should = [i for i in rep.issues if i.level == pc.SHOULD]
    info = [i for i in rep.issues if i.level == pc.INFO]
    L = [
        f"# 核对清单 · {pptx_name}",
        "",
        f"生成时间：{dt.datetime.now().strftime('%Y-%m-%d %H:%M')}",
        "",
        f"- 尺寸：{rep.size_text}{cols_text}",
        f"- 数字核对：共 {len(hits)} 处，**{len(missing)} 处没在材料里找到**",
        f"- 印刷检查：**必须处理 {len(must)} 项**，建议处理 {len(should)} 项",
        f"- 总字数：约 {rep.words} 字（海报一般 500～1000 字）",
        "",
        "## 一、需要你确认的数字",
        "",
    ]
    if missing:
        L += ["| 位置 | 数字 | 所在句子 | 怎么处理 |", "|---|---|---|---|"]
        for h in missing:
            L.append(f"| {_cell(h.where)} | {h.number} | {_cell(h.context)} | 材料里没有这个数。自己算的先用 stats 算出来；说不清来源的请删掉或改正 |")
    else:
        L.append("没有。海报上的数字都能在材料里找到出处。")
    L += ["", "## 二、已找到出处的数字", "",
          "「一致」只说明材料里出现过这个数，请顺手点开位置，确认说的是同一件事。"
          "（0～10 的整数、年份、日期、样品编号、作者单位、参考文献不逐个核对。）", ""]
    if found:
        L += ["| 位置 | 数字 | 所在句子 | 结论 | 出处 |", "|---|---|---|---|---|"]
        for h in found:
            L.append(f"| {_cell(h.where)} | {h.number} | {_cell(h.context)} | {h.status} | {_cell(h.found)} |")
    else:
        L.append("无。")
    L += ["", "## 三、印刷检查", "", "### 必须处理", ""]
    if must:
        L += ["| 项目 | 位置 | 情况 | 怎么处理 |", "|---|---|---|---|"]
        L += [f"| {i.item} | {_cell(i.where)} | {_cell(i.detail)} | {_cell(i.fix)} |" for i in must]
    else:
        L.append("没有。")
    L += ["", "### 建议处理", ""]
    if should:
        L += ["| 项目 | 位置 | 情况 | 怎么处理 |", "|---|---|---|---|"]
        L += [f"| {i.item} | {_cell(i.where)} | {_cell(i.detail)} | {_cell(i.fix)} |" for i in should]
    else:
        L.append("没有。")
    L += ["", "### 图片打印分辨率", "", "实际分辨率 = 图片像素 ÷ 打印尺寸（英寸）。≥150 dpi 清楚；100～150 dpi 近看会糊；<100 dpi 必须换图或缩小。", ""]
    if rep.images:
        L += ["| 位置 | 像素 | 打印尺寸 | 实际分辨率 | 结论 |", "|---|---|---|---|---|"]
        L += [f"| {_cell(a)} | {b} | {c} | {d} | {e} |" for a, b, c, d, e in rep.images]
    else:
        L.append("海报上没有图片（数据图是原生图表，矢量绘制，不存在分辨率问题）。")
    L += ["", "### 其他", ""]
    L += [f"- {i.item}：{i.detail}" + (f"。{i.fix}" if i.fix else "") for i in info]
    L += ["", "## 四、图表数据来源", ""]
    L += [f"- {n}" for n in chart_notes] if chart_notes else ["本次没有生成数据图表（复核模式不重新读取图表来源，见首次生成的核对清单）。"]
    L += ["", "## 五、排版提醒", ""]
    L += [f"- {w}" for w in warnings] if warnings else ["没有发现放不下或明显空着的栏。"]
    L += ["", "## 六、还需要你自己看一眼的", ""]
    L += [f"- [ ] {m}" for m in manual]
    return "\n".join(L) + "\n"


# ---------- build ----------

def _unique(path: Path) -> Path:
    if not path.exists():
        return path
    for i in range(2, 100):
        p = path.with_name(f"{path.stem}_{i}{path.suffix}")
        if not p.exists():
            return p
    return path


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


PDF_MANUAL = "在 PowerPoint 或 WPS 里打开海报，「文件 → 导出 → PDF」（或「另存为 PDF」），选「高质量打印 / 标准（联机发布和打印）」，导出后打开 PDF 确认字体和图片都正常"


def export_pdf(pptx: Path) -> tuple[Path | None, str]:
    soffice = find_soffice()
    if not soffice:
        return None, "本机没有找到 LibreOffice，没有自动导出 PDF。请自己导出：" + PDF_MANUAL
    with work_tmp() as tmp:
        try:
            r = subprocess.run([soffice, "--headless", f"-env:UserInstallation={Path(tmp, 'profile').as_uri()}",
                                "--convert-to", "pdf", "--outdir", tmp, str(pptx)],
                               capture_output=True, text=True, timeout=300)
        except (subprocess.TimeoutExpired, OSError) as e:
            return None, f"LibreOffice 导出 PDF 没有成功（{type(e).__name__}）。请自己导出：" + PDF_MANUAL
        made = tmp / (pptx.stem + ".pdf")
        if r.returncode != 0 or not made.exists():
            return None, "LibreOffice 导出 PDF 没有成功。请自己导出：" + PDF_MANUAL
        target = _unique(pptx.with_suffix(".pdf"))
        shutil.move(str(made), target)
    return target, ("PDF 由 LibreOffice 导出，电脑上没有的字体会被替换，版式可能和 PowerPoint 里略有差别。"
                    "交给打印店前请打开 PDF 从头看一遍；不满意就" + PDF_MANUAL)


def cmd_build(args):
    import printcheck as pc
    import render_poster as rp

    spec_path = Path(args.spec).expanduser().resolve()
    if not spec_path.exists():
        fail(f"找不到内容文件：{spec_path}")
    try:
        spec = json.loads(spec_path.read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as e:
        fail(f"内容文件不是合法的 JSON（第 {e.lineno} 行第 {e.colno} 列附近）：{e.msg}")
    if not isinstance(spec, dict):
        fail("内容文件最外层要是 { ... }")
    out = spec_path.parent
    roots = [(spec_path.parent / Path(m).expanduser()).resolve() for m in rp.as_list(spec.get("materials"))]
    if not roots:
        fail("内容文件里没有 materials（材料文件夹路径），数字核对需要它")
    for r in roots:
        if not r.exists():
            fail(f"内容文件里 materials 指向的材料不存在：{r}")
    try:
        ctx = rp.make_ctx(spec, out, roots)
        prs = rp.build(spec, ctx)
    except (rp.SpecError, dtl.DataError) as e:
        fail(str(e))
    _write_chart_blocks(out, ctx.chart_blocks)
    date = spec.get("date") or dt.date.today().isoformat()
    name = spec.get("output") or f"海报_{ctx.size.label}_{date}.pptx"
    if not name.lower().endswith(".pptx"):
        name += ".pptx"
    target = _unique(out / name)
    prs.save(str(target))

    docs = collect(roots, skip=[out]) + _record_doc(out)
    hits = poster_numbers(target, docs)
    rep = pc.check(target)
    manual = list(dict.fromkeys(ctx.manual + [
        "打开 PowerPoint 或 WPS，把显示比例调到 100% 逐栏看一遍：错字、文字压图、图表坐标轴单位",
        "打印前先用 A4 纸按比例缩印一张，站远一点看标题和图是否清楚",
        "确认海报尺寸、方向和会议通知一致，交给打印店时说明尺寸和是否需要覆膜",
    ]))
    pdf_msg = ""
    pdf_path = None
    if args.pdf:
        pdf_path, pdf_msg = export_pdf(target)
        if pdf_path:
            manual.append(pdf_msg)
    cols_text = f"，{ctx.columns} 栏"
    md = checklist(target.name, hits, rep, ctx.chart_notes, ctx.warnings, manual, cols_text)
    check_path = out / f"核对清单_{target.stem}.md"
    check_path.write_text(md, encoding="utf-8")
    missing = [h for h in hits if h.status == "未找到"]
    print(f"已生成：{target}（{rep.size_text}，{ctx.columns} 栏）")
    if pdf_path:
        print(f"PDF：{pdf_path}")
    elif args.pdf:
        print(pdf_msg)
    print(f"核对清单：{check_path}")
    print(f"数字核对：共 {len(hits)} 处，{len(missing)} 处没在材料里找到")
    for h in missing:
        print(f"  {h.where}「{h.number}」：{h.context}")
    _print_print_issues(rep)
    for w in ctx.warnings:
        print(f"  排版提醒：{w}")


def _print_print_issues(rep):
    import printcheck as pc

    print(f"印刷检查：必须处理 {rep.count(pc.MUST)} 项，建议处理 {rep.count(pc.SHOULD)} 项；总字数约 {rep.words}")
    for i in rep.issues:
        if i.level in (pc.MUST, pc.SHOULD):
            print(f"  [{i.level}] {i.item} · {i.where}：{i.detail}")


# ---------- check ----------

def cmd_check(args):
    import printcheck as pc
    import render_poster as rp

    pptx = Path(args.pptx).expanduser().resolve()
    if not pptx.exists():
        fail(f"找不到：{pptx}")
    if pptx.suffix.lower() != ".pptx":
        fail("只能复核 .pptx 文件（PDF 请在 PowerPoint / WPS 里对照检查）")
    roots = [Path(m).expanduser().resolve() for m in args.materials]
    for r in roots:
        if not r.exists():
            fail(f"找不到材料：{r}")
    required = None
    label = ""
    if args.size:
        try:
            sz = rp.resolve_size(args.size if not args.size.strip().startswith("{") else json.loads(args.size),
                                 args.orientation, 1)
        except (rp.SpecError, json.JSONDecodeError) as e:
            fail(str(e))
        required, label = (sz.print_w, sz.print_h), sz.label
    try:
        rep = pc.check(pptx, required=required, required_label=label)
    except Exception as e:  # 文件损坏或不是 PowerPoint 文件
        fail(f"打不开这个 PPT：{e}")
    docs = collect(roots, skip=[pptx.parent]) + _record_doc(pptx.parent)
    hits = poster_numbers(pptx, docs)
    manual = ["复核模式只检查数字和印刷项，图表数据来源请看首次生成时的核对清单"]
    md = checklist(pptx.name, hits, rep, [], [], manual)
    target = _unique(pptx.parent / f"核对清单_{pptx.stem}_复核.md")
    target.write_text(md, encoding="utf-8")
    missing = [h for h in hits if h.status == "未找到"]
    print(f"核对清单：{target}")
    print(f"数字核对：共 {len(hits)} 处，{len(missing)} 处没在材料里找到")
    for h in missing:
        print(f"  {h.where}「{h.number}」：{h.context}")
    _print_print_issues(rep)


def main():
    ap = argparse.ArgumentParser(description="学术会议海报：读材料 → 算统计 → 生成单页可编辑海报 → 核对数字和印刷")
    sub = ap.add_subparsers(dest="cmd")

    p = sub.add_parser("extract", help="读取课题文件夹里的材料，生成带行号的「材料摘录.md」")
    p.add_argument("paths", nargs="+", help="材料文件夹或文件")
    p.add_argument("--out", help="输出目录，默认在材料文件夹旁边新建「海报_文件夹名」")
    p.add_argument("--max-lines", type=int, default=400, help="每个文件最多摘录多少行，默认 400")
    zp.add_args(p)

    p = sub.add_parser("stats", help="计算均值、标准差、组间差异，并写入「计算记录.md」")
    p.add_argument("data", help="CSV 或 Excel 文件")
    p.add_argument("--value", action="append", required=True, help="数值列名，可写多次")
    p.add_argument("--group", help="分组列名")
    p.add_argument("--baseline", help="基准组（如对照组），会算出各组与它的差值和相对变化")
    p.add_argument("--sheet", help="Excel 工作表名，默认第一个")
    p.add_argument("--keep-all", action="store_true", help="不按备注剔除，所有行都计入")
    p.add_argument("--root", action="append", help=argparse.SUPPRESS)
    p.add_argument("--out", required=True, help="输出目录（和 build 用同一个）")

    sub.add_parser("sizes", help="列出预置海报尺寸和对应字号")

    p = sub.add_parser("build", help="按海报内容 JSON 生成单页海报 PPT 和核对清单")
    p.add_argument("spec", help="海报内容.json，放在输出目录里")
    p.add_argument("--pdf", action="store_true", help="同时导出 PDF（需要本机装有 LibreOffice）")

    p = sub.add_parser("check", help="海报改过之后重新核对数字和印刷项")
    p.add_argument("pptx")
    p.add_argument("--materials", nargs="+", required=True, help="材料文件夹")
    p.add_argument("--size", help="会议要求的尺寸，如 A0，用来核对页面尺寸")
    p.add_argument("--orientation", help="会议要求的方向：竖版 / 横版")

    args = ap.parse_args()
    handlers = {"extract": cmd_extract, "stats": cmd_stats, "sizes": cmd_sizes, "build": cmd_build, "check": cmd_check}
    if args.cmd not in handlers:
        ap.print_help()
        return
    handlers[args.cmd](args)


if __name__ == "__main__":
    main()
