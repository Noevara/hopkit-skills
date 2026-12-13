"""HTML 研究报告与看板：命令行入口。

用法：
  python html_report.py extract 课题文件夹/ [--out 输出目录]
  python html_report.py stats 数据.csv --value "PCE(%)" --group 组别 [--baseline 对照] --out 输出目录
  python html_report.py build 输出目录/报告内容.json [--public] [--private 词 ...] [--allow 内容 ...]
  python html_report.py check 报告.html --materials 课题文件夹/ [--private 词 ...]
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import zy_privacy as zp  # noqa: E402

import datatools as dtl  # noqa: E402
import numcheck  # noqa: E402
import privacy  # noqa: E402
from materials import Doc, collect  # noqa: E402

CHART_MARK = "<!-- 以下为图表计算，每次生成网页时自动更新 -->"
TAG = "[HTML报告]"
RECORD_HEAD = "# 计算记录\n\n网页里用到的统计数字都在这里留底，可以对照原始数据复查。"


def fail(msg: str, code: int = 1):
    print(f"{TAG} {msg}", file=sys.stderr)
    sys.exit(code)


def default_out(first: Path) -> Path:
    first = first.resolve()
    base = first if first.is_dir() else first.parent
    return base.parent / f"HTML报告_{base.name}"


def _skip(out: Path, roots: list[Path], extra: list[Path] | None = None) -> list[Path]:
    """读材料时跳过输出目录；材料就在输出目录里时，只跳过生成的文件。"""
    out = out.resolve()
    if not any(r.resolve().is_relative_to(out) for r in roots):
        return [out]
    made = [out / "计算记录.md", out / "材料摘录.md", *out.glob("核对清单_*.md"), *out.glob("*.html")]
    return made + list(extra or [])


# ---------- extract ----------

KIND_LABEL = {"text": "文本", "docx": "Word", "pptx": "PPT", "table": "表格", "image": "图片", "pdf": "PDF", "other": "其他"}


def cmd_extract(args):
    paths = [Path(p).expanduser() for p in args.paths]
    for p in paths:
        if not p.exists():
            fail(f"找不到：{p}")
    zp.require(args, paths)
    out = Path(args.out).expanduser() if args.out else default_out(paths[0])
    docs = collect(paths, skip=_skip(out, paths))
    if not docs:
        fail("文件夹里没有找到任何材料文件")
    out.mkdir(parents=True, exist_ok=True)
    counts: dict[str, int] = {}
    for d in docs:
        counts[d.kind] = counts.get(d.kind, 0) + 1
    now = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    lines = [
        "# 材料摘录",
        "",
        f"材料位置：{'、'.join(str(p.resolve()) for p in paths)}",
        f"生成时间：{now}",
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
            lines.append(f"图片{'，' + d.meta['尺寸'] if '尺寸' in d.meta else ''}。需要放进网页时用 image 区块。请直接查看图片内容，确认是否完整（比如有没有画完、单位是否齐全）。")
        elif d.kind == "pdf":
            lines.append("PDF 未自动解析。如果内容和报告有关，请直接阅读这份 PDF。")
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
        print(f"  [{KIND_LABEL[d.kind]}] {d.rel}")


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
            out.append(f"- **备注里注明要剔除的行**：{'；'.join(f'{k}（{why}）' for k, why in dropped)}。统计时默认不计入，报告里要说明")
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
    rec = None
    for b in blocks:
        rec = _append_manual(out, b)
        print(b)
    print(f"已记入：{rec}")


def _append_manual(out: Path, block: str) -> Path:
    rec = out / "计算记录.md"
    if not rec.exists():
        out.mkdir(parents=True, exist_ok=True)
        rec.write_text(RECORD_HEAD + "\n\n" + block, encoding="utf-8")
        return rec
    text = rec.read_text(encoding="utf-8")
    head, mark, tail = text.partition(CHART_MARK)
    rec.write_text(head.rstrip("\n") + "\n\n" + block + (("\n" + mark + tail) if mark else ""), encoding="utf-8")
    return rec


def _write_chart_blocks(out: Path, blocks: list[str]):
    rec = out / "计算记录.md"
    head = rec.read_text(encoding="utf-8").partition(CHART_MARK)[0].rstrip("\n") if rec.exists() else RECORD_HEAD
    body = head + "\n"
    if blocks:
        body += "\n" + CHART_MARK + "\n\n" + "\n".join(blocks)
    rec.write_text(body, encoding="utf-8")


# ---------- build / check ----------

def _unique(path: Path) -> Path:
    if not path.exists():
        return path
    for i in range(2, 1000):
        p = path.with_name(f"{path.stem}_{i}{path.suffix}")
        if not p.exists():
            return p
    return path


def _record_doc(out: Path) -> list[Doc]:
    rec = out / "计算记录.md"
    if not rec.exists():
        return []
    return [Doc(rec, "计算记录.md", "text", rec.read_text(encoding="utf-8").splitlines())]


def _print_missing(hits):
    missing = [h for h in hits if h.status == "未找到"]
    print(f"数字核对：共 {len(hits)} 处，{len(missing)} 处没在材料里找到")
    for h in missing:
        print(f"  「{h.area}」{h.number}：{h.context}")


def _print_privacy(phits):
    if phits:
        print(f"隐私扫描：发现 {len(phits)} 处需要处理（公开前必须改掉）")
        for line in privacy.terminal_lines(phits):
            print(line)
    else:
        print("隐私扫描：没有发现需要处理的个人信息")


def cmd_build(args):
    import render_html as rh

    spec_path = Path(args.spec).expanduser().resolve()
    if not spec_path.exists():
        fail(f"找不到内容文件：{spec_path}")
    try:
        spec = json.loads(spec_path.read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as e:
        fail(f"内容文件不是合法的 JSON（第 {e.lineno} 行第 {e.colno} 列附近）：{e.msg}。检查字符串是否用英文双引号、最后一项后面是否多了逗号")
    if not isinstance(spec, dict):
        fail("内容文件最外层应该是 { ... }，格式见 references/spec_format.md")
    out = spec_path.parent
    roots = [(out / Path(m).expanduser()).resolve() for m in rh.as_list(spec.get("materials"))]
    if not roots:
        fail("内容文件里要写 materials（材料文件夹路径），数字核对要用到")
    for r in roots:
        if not r.exists():
            fail(f"内容文件里 materials 指向的材料不存在：{r}")
    kind = rh.normalize_kind(spec.get("kind"))
    if kind not in rh.THEMES:
        fail(f"kind 只能是：{'、'.join(rh.THEMES)}")
    date = str(spec.get("date") or dt.date.today().isoformat())
    try:
        dt.date.fromisoformat(date)
    except ValueError:
        fail(f"date 要写成 YYYY-MM-DD，比如 2026-09-29（现在是「{date}」）")
    ctx = rh.Ctx(spec_dir=out, roots=roots, kind=kind, date=date, show_sources=spec.get("show_sources", True) is not False)
    generated = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    try:
        html_text = rh.build(spec, ctx, generated)
    except (rh.SpecError, dtl.DataError) as e:
        fail(str(e))

    words = privacy.split_words(args.private)
    phits = privacy.scan_html(html_text, words, args.allow)
    name = str(spec.get("output") or f"{kind}_{date}")
    name = re.sub(r'[\\/:*?"<>|]', "_", name)
    if not name.lower().endswith(".html"):
        name += ".html"
    target = _unique(out / name)
    if args.public and phits:
        print(f"{TAG} 隐私扫描发现 {len(phits)} 处需要处理，按 --public（公开发布）的要求，这次没有生成网页：", file=sys.stderr)
        for line in privacy.terminal_lines(phits):
            print(line, file=sys.stderr)
        print("改好报告内容 JSON 后重新运行。确认某一处可以公开（比如课题组公开邮箱），加 --allow 这段内容。", file=sys.stderr)
        sys.exit(2)

    _write_chart_blocks(out, ctx.chart_blocks)
    target.write_text(html_text, encoding="utf-8")
    size_mb = target.stat().st_size / 1024 / 1024
    if size_mb > 10:
        ctx.warnings.append(f"网页文件有 {size_mb:.1f} MB，发微信或邮件可能受限，建议压缩里面的图片")

    docs = collect(roots, skip=_skip(out, roots, [spec_path])) + _record_doc(out) + ctx.extra_docs
    hits = numcheck.check(html_text, docs)
    manual = ctx.manual + ["用浏览器打开从头看一遍：错字、图表坐标轴和单位；再发到手机上打开看一眼"]
    if ctx.images:
        manual.append("图片是原样嵌入的，手机照片可能带拍摄地点等信息；公开前确认图片里没有不该出现的内容（人脸、门牌、白板上的字）")
    manual.append("放到网上或发给组外的人之前，确认里面的未发表数据、图片和合作方信息已经得到导师或合作方同意")
    if not args.public:
        manual.append("这次没有加 --public。要公开发布时加 --public 重新生成：有隐私命中会拒绝生成")
    md = numcheck.checklist_markdown(target.name, hits, privacy.markdown(phits, words, args.public), len(phits),
                                     ctx.chart_notes, ctx.warnings, manual, generated)
    check_path = out / f"核对清单_{target.stem}.md"
    check_path.write_text(md, encoding="utf-8")
    print(f"已生成：{target}（{len(spec.get('sections') or [])} 节，{size_mb * 1024:.0f} KB）")
    print(f"核对清单：{check_path}")
    _print_missing(hits)
    _print_privacy(phits)
    for w in ctx.warnings:
        print(f"  提醒：{w}")


def cmd_check(args):
    page = Path(args.html).expanduser().resolve()
    if not page.exists():
        fail(f"找不到：{page}")
    html_text = page.read_text(encoding="utf-8", errors="replace")
    roots = [Path(m).expanduser().resolve() for m in args.materials]
    for r in roots:
        if not r.exists():
            fail(f"找不到材料：{r}")
    docs = collect(roots, skip=_skip(page.parent, roots)) + _record_doc(page.parent)
    hits = numcheck.check(html_text, docs)
    words = privacy.split_words(args.private)
    phits = privacy.scan_html(html_text, words, args.allow)
    md = numcheck.checklist_markdown(page.name, hits, privacy.markdown(phits, words, True), len(phits), [], [],
                                     ["复核只检查数字和隐私，图表来源请看首次生成时的核对清单",
                                      "直接改网页容易漏改（比如图表和正文对不上），更稳妥的做法是改报告内容 JSON 后重新 build"],
                                     dt.datetime.now().strftime("%Y-%m-%d %H:%M"))
    target = _unique(page.parent / f"核对清单_{page.stem}_复核.md")
    target.write_text(md, encoding="utf-8")
    print(f"核对清单：{target}")
    _print_missing(hits)
    _print_privacy(phits)


def main():
    ap = argparse.ArgumentParser(description="HTML 研究报告与看板：读材料 → 算统计 → 生成单文件网页 → 核对数字和隐私")
    sub = ap.add_subparsers(dest="cmd")

    p = sub.add_parser("extract", help="读取课题文件夹里的材料，生成带行号的「材料摘录.md」")
    p.add_argument("paths", nargs="+", help="材料文件夹或文件")
    p.add_argument("--out", help="输出目录，默认在材料文件夹旁边新建「HTML报告_文件夹名」")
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

    for name, helptext in (("build", "按报告内容 JSON 生成单文件网页和核对清单"), ("check", "网页改过之后重新核对数字和隐私")):
        p = sub.add_parser(name, help=helptext)
        if name == "build":
            p.add_argument("spec", help="报告内容.json，放在输出目录里")
            p.add_argument("--public", action="store_true", help="要公开发布：隐私扫描有命中时拒绝生成")
        else:
            p.add_argument("html", help="要复核的 .html 文件")
            p.add_argument("--materials", nargs="+", required=True, help="材料文件夹")
        p.add_argument("--private", nargs="+", action="extend", default=[], metavar="词",
                       help="不能公开的人名、合作单位、未公开数据代号等，可写多个")
        p.add_argument("--allow", nargs="+", action="extend", default=[], metavar="内容",
                       help="确认可以公开的内容（如课题组公开邮箱），扫描时放行")

    args = ap.parse_args()
    handlers = {"extract": cmd_extract, "stats": cmd_stats, "build": cmd_build, "check": cmd_check}
    if args.cmd not in handlers:
        ap.print_help()
        return
    handlers[args.cmd](args)


if __name__ == "__main__":
    main()
