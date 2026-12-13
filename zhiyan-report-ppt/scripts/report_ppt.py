"""导师汇报 PPT：命令行入口。

用法：
  python report_ppt.py extract 课题文件夹/ [--out 输出目录]
  python report_ppt.py stats 数据.csv --value "PCE(%)" --group 组别 [--baseline 对照] --out 输出目录
  python report_ppt.py build 输出目录/汇报内容.json
  python report_ppt.py check 汇报.pptx --materials 课题文件夹/
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import zy_privacy as zp  # noqa: E402

import datatools as dtl  # noqa: E402
import numcheck  # noqa: E402
from materials import Doc, collect  # noqa: E402

CHART_MARK = "<!-- 以下为图表计算，每次生成 PPT 时自动更新 -->"


def fail(msg: str, code: int = 1):
    print(f"[汇报PPT] {msg}", file=sys.stderr)
    sys.exit(code)


def default_out(first: Path) -> Path:
    first = first.resolve()
    base = first if first.is_dir() else first.parent
    return base.parent / f"汇报PPT_{base.name}"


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
            lines.append(f"图片{'，' + d.meta['尺寸'] if '尺寸' in d.meta else ''}。需要放进 PPT 时用 image 页。请直接查看图片内容，确认是否完整（比如有没有画完、单位是否齐全）。")
        elif d.kind == "pdf":
            lines.append("PDF 未自动解析。如果内容和汇报有关，请直接阅读这份 PDF。")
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
            out.append(f"- **备注里注明要剔除的行**：{'；'.join(f'{k}（{why}）' for k, why in dropped)}。统计时默认不计入，汇报时要说明")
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
        return dtl.append_record(out, block)
    text = rec.read_text(encoding="utf-8")
    head, mark, tail = text.partition(CHART_MARK)
    rec.write_text(head.rstrip("\n") + "\n\n" + block + (("\n" + mark + tail) if mark else ""), encoding="utf-8")
    return rec


def _write_chart_blocks(out: Path, blocks: list[str]):
    rec = out / "计算记录.md"
    head = rec.read_text(encoding="utf-8").partition(CHART_MARK)[0].rstrip("\n") if rec.exists() else \
        "# 计算记录\n\n汇报里用到的统计数字都在这里留底，可以对照原始数据复查。"
    body = head + "\n"
    if blocks:
        body += "\n" + CHART_MARK + "\n\n" + "\n".join(blocks)
    rec.write_text(body, encoding="utf-8")


# ---------- build ----------

def _unique(path: Path) -> Path:
    if not path.exists():
        return path
    for i in range(2, 100):
        p = path.with_name(f"{path.stem}_{i}{path.suffix}")
        if not p.exists():
            return p
    return path


def _record_doc(out: Path) -> list[Doc]:
    rec = out / "计算记录.md"
    if not rec.exists():
        return []
    return [Doc(rec, "计算记录.md", "text", rec.read_text(encoding="utf-8").splitlines())]


def cmd_build(args):
    import deck_render as render

    spec_path = Path(args.spec).expanduser().resolve()
    if not spec_path.exists():
        fail(f"找不到内容文件：{spec_path}")
    try:
        spec = json.loads(spec_path.read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as e:
        fail(f"内容文件不是合法的 JSON（第 {e.lineno} 行第 {e.colno} 列附近）：{e.msg}")
    out = spec_path.parent
    roots = [(spec_path.parent / Path(m).expanduser()).resolve() for m in render.as_list(spec.get("materials"))]
    for r in roots:
        if not r.exists():
            fail(f"内容文件里 materials 指向的材料不存在：{r}")
    raw_kind = str(spec.get("kind", "组会汇报"))
    if raw_kind in ("开题", "开题报告", "开题答辩"):
        fail("开题报告请用 zhiyan-proposal-ppt 生成，这个技能只做组会汇报和中期报告")
    if raw_kind in ("答辩", "毕业答辩", "预答辩"):
        fail("毕业答辩、预答辩请用 zhiyan-defense-ppt 生成，这个技能只做组会汇报和中期报告")
    kind = render.KIND_ALIASES.get(spec.get("kind", "组会汇报"), spec.get("kind", "组会汇报"))
    if kind not in render.THEMES:
        fail(f"kind 只能是：{'、'.join(render.THEMES)}")
    date = spec.get("date") or dt.date.today().isoformat()
    spec["date"] = date
    footer = " · ".join(x for x in [spec.get("author", ""), kind, date] if x)
    ctx = render.Ctx(spec_dir=out, roots=roots, out_dir=out, theme=render.THEMES[kind], kind=kind, footer=footer,
                     show_sources=bool(spec.get("show_sources")))
    if spec.get("font"):
        ctx.font_ea = spec["font"]
    try:
        prs = render.build(spec, ctx)
    except (render.SpecError, dtl.DataError) as e:
        fail(str(e))
    _write_chart_blocks(out, ctx.chart_blocks)
    name = spec.get("output") or f"{kind}_{date}.pptx"
    if not name.lower().endswith(".pptx"):
        name += ".pptx"
    target = _unique(out / name)
    prs.save(str(target))

    docs = collect(roots, skip=[out]) + _record_doc(out)
    hits = numcheck.check(target, docs)
    manual = ctx.manual + [
        "用 PowerPoint 或 WPS 从头翻一遍：错字、文字压图、图表坐标轴单位",
        "每页「备注」里有讲述要点和依据文件，汇报前过一遍，被追问时能马上找到材料",
    ]
    md = numcheck.checklist_markdown(target.name, hits, ctx.chart_notes, ctx.warnings, manual,
                                     dt.datetime.now().strftime("%Y-%m-%d %H:%M"))
    check_path = out / f"核对清单_{target.stem}.md"
    check_path.write_text(md, encoding="utf-8")
    missing = [h for h in hits if h.status == "未找到"]
    print(f"已生成：{target}（{len(prs.slides)} 页）")
    print(f"核对清单：{check_path}")
    print(f"数字核对：共 {len(hits)} 处，{len(missing)} 处没在材料里找到")
    for h in missing:
        print(f"  第 {h.page} 页「{h.number}」：{h.context}")
    for w in ctx.warnings:
        print(f"  排版提醒：{w}")


def cmd_check(args):
    pptx = Path(args.pptx).expanduser().resolve()
    if not pptx.exists():
        fail(f"找不到：{pptx}")
    roots = [Path(m).expanduser().resolve() for m in args.materials]
    docs = collect(roots, skip=[pptx.parent]) + _record_doc(pptx.parent)
    hits = numcheck.check(pptx, docs)
    md = numcheck.checklist_markdown(pptx.name, hits, [], [], ["重新核对模式只检查数字，图表来源和排版请看首次生成时的核对清单"],
                                     dt.datetime.now().strftime("%Y-%m-%d %H:%M"))
    target = _unique(pptx.parent / f"核对清单_{pptx.stem}_复核.md")
    target.write_text(md, encoding="utf-8")
    missing = [h for h in hits if h.status == "未找到"]
    print(f"核对清单：{target}")
    print(f"数字核对：共 {len(hits)} 处，{len(missing)} 处没在材料里找到")
    for h in missing:
        print(f"  第 {h.page} 页「{h.number}」：{h.context}")


def main():
    ap = argparse.ArgumentParser(description="导师汇报 PPT：读材料 → 算统计 → 生成可编辑 PPT → 核对数字")
    sub = ap.add_subparsers(dest="cmd")

    p = sub.add_parser("extract", help="读取课题文件夹里的材料，生成带行号的「材料摘录.md」")
    p.add_argument("paths", nargs="+", help="材料文件夹或文件")
    p.add_argument("--out", help="输出目录，默认在材料文件夹旁边新建「汇报PPT_文件夹名」")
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

    p = sub.add_parser("build", help="按汇报内容 JSON 生成 PPT 和核对清单")
    p.add_argument("spec", help="汇报内容.json，放在输出目录里")

    p = sub.add_parser("check", help="PPT 改过之后重新核对数字")
    p.add_argument("pptx")
    p.add_argument("--materials", nargs="+", required=True, help="材料文件夹")

    args = ap.parse_args()
    handlers = {"extract": cmd_extract, "stats": cmd_stats, "build": cmd_build, "check": cmd_check}
    if args.cmd not in handlers:
        ap.print_help()
        return
    handlers[args.cmd](args)


if __name__ == "__main__":
    main()
