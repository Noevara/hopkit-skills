"""课件与教案：老师给课程信息和已有材料 → Codex 写教学内容文件（JSON）→ 程序核对后生成
教学大纲、教案、课件 PPT、习题和答案（Word / PowerPoint，都可以再编辑）。

  doctor   检查运行环境
  read     读取已有的讲义、旧课件、旧教案（.pptx / .docx / .md / .txt / .pdf），整理成 素材.md 给 Codex 看
  build    核对教学内容文件，没有必须改的问题时生成全部文件
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import zy_privacy as zp  # noqa: E402
from zy_tmp import work_tmp  # noqa: E402

from tch_math import Renderer, math_plain  # noqa: E402
from tch_spec import ASK, FAIL, PLACEHOLDER, WARN, Course, Finding, Report, SpecError, all_texts, check, load  # noqa: E402

CHECKLIST = "核对清单.md"
READ_EXT = {".pptx", ".docx", ".md", ".markdown", ".txt", ".pdf", ".tex"}


class UserError(Exception):
    pass


def unique(path: Path) -> Path:
    if not path.exists():
        return path
    i = 2
    while True:
        p = path.with_name(f"{path.stem}_{i}{path.suffix}")
        if not p.exists():
            return p
        i += 1


def safe_name(s: str, n=24) -> str:
    s = re.sub(r"\$[^$]*\$", "", s)
    s = re.sub(r'[\\/:*?"<>|\s]+', "", s)
    return s[:n] or "未命名"


# ---------------------------------------------------------------- doctor

def cmd_doctor(a) -> int:
    import platform
    from importlib.metadata import PackageNotFoundError, version
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    for mod, pkg, use in (("pptx", "python-pptx", "读旧课件、生成课件 PPT"), ("docx", "python-docx", "读旧教案、生成 Word"),
                          ("matplotlib", "matplotlib", "把公式排成图片（不用装 LaTeX）"), ("PIL", "pillow", "处理图片")):
        try:
            __import__(mod)
            print(f"  ✓ {pkg} {version(pkg)}：{use}")
        except (ImportError, PackageNotFoundError):
            ok = False
            print(f"  ✗ {pkg} 没有安装（{use}）。请让 Codex 用技能自带的方式运行，会自动安装")
    try:
        __import__("pypdf")
        print(f"  ✓ pypdf {version('pypdf')}：读 PDF 讲义")
    except (ImportError, PackageNotFoundError):
        print("  ⚠ pypdf 没有安装：PDF 讲义读不了，其他不受影响")
    if ok:
        with work_tmp() as d:
            try:
                img = Renderer(d).render(r"F=ma=\frac{\mathrm{d}\vec{p}}{\mathrm{d}t}", 20)
                print(f"  ✓ 公式排版正常（测试公式 {img.w_px}×{img.h_px} 像素）")
            except Exception as e:  # noqa: BLE001
                ok = False
                print(f"  ✗ 公式排版出错：{e}")
    print("结论：" + ("可以使用。" if ok else "运行环境不完整，见上面的 ✗。"))
    return 0 if ok else 2


# ---------------------------------------------------------------- read

def _read_text(p: Path) -> str:
    raw = p.read_bytes()
    for enc in ("utf-8-sig", "gb18030", "utf-16"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    raise UserError(f"「{p.name}」的文字编码认不出来。请另存为 UTF-8 后再试")


def _pptx_lines(p: Path) -> list[str]:
    from pptx import Presentation

    def texts(shape):
        out = []
        if shape.name.startswith(("zy-skip-footer", "zy-skip-page")):
            return out
        if shape.shape_type == 6:
            for s in shape.shapes:
                out += texts(s)
            return out
        if shape.has_text_frame:
            out += [x.text.strip() for x in shape.text_frame.paragraphs if x.text.strip()]
        if getattr(shape, "has_table", False) and shape.has_table:
            out += [" | ".join(c.text.strip() for c in r.cells) for r in shape.table.rows]
        if shape.shape_type == 13:
            out.append("〔图片〕")
        return out

    lines = []
    for i, s in enumerate(Presentation(str(p)).slides, 1):
        lines += ["", f"### 第 {i} 页"]
        lines += texts_of(s, texts)
        if s.has_notes_slide:
            n = s.notes_slide.notes_text_frame.text.strip()
            if n:
                lines.append(f"> 备注：{n}")
    return lines


def texts_of(slide, fn):
    out = []
    for sh in slide.shapes:
        out += fn(sh)
    return out


def _docx_lines(p: Path) -> list[str]:
    from docx import Document
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    doc = Document(str(p))
    out = []
    for el in doc.element.body.iterchildren():
        tag = el.tag.rsplit("}", 1)[-1]
        if tag == "p":
            para = Paragraph(el, doc)
            t = para.text.strip()
            if el.findall(".//{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath"):
                t += "　〔这一段有 Word 公式，文字可能不全，请对照原文〕"
            if para.style is not None and para.style.name.lower().startswith(("heading", "标题")) and t:
                t = "#### " + t
            out.append(t)
        elif tag == "tbl":
            out.append("")
            for row in Table(el, doc).rows:
                cells = list(dict.fromkeys(c.text.strip().replace("\n", " ") for c in row.cells))
                out.append("| " + " | ".join(cells) + " |")
            out.append("")
    return out


def _pdf_lines(p: Path) -> list[str]:
    try:
        from pypdf import PdfReader
    except ImportError:
        raise UserError(f"读 PDF 需要 pypdf，没有安装。可以先把「{p.name}」另存为 Word 或复制文字到 .txt 再读") from None
    out = []
    for i, page in enumerate(PdfReader(str(p)).pages, 1):
        out += ["", f"### 第 {i} 页", *(page.extract_text() or "").splitlines()]
    return out


def cmd_read(a) -> int:
    files = []
    for f in a.files:
        p = Path(f).expanduser().resolve()
        if p.is_dir():
            files += sorted(x for x in p.rglob("*") if x.suffix.lower() in READ_EXT and not x.name.startswith(("~$", ".")))
        elif p.exists():
            files.append(p)
        else:
            raise UserError(f"找不到「{f}」")
    if not files:
        raise UserError("没有找到能读的文件（支持 .pptx .docx .md .txt .pdf）")
    zp.require(a, files)
    out = Path(a.out).expanduser().resolve() if a.out else files[0].parent / "教学材料"
    out.mkdir(parents=True, exist_ok=True)
    L = ["# 已有教学材料", "", "> 由 teaching.py read 整理，原文件没有改动。写教学内容文件时参考，公式、数字以原文件为准。", ""]
    skipped = []
    for p in files:
        ext = p.suffix.lower()
        try:
            if ext == ".pptx":
                body = _pptx_lines(p)
            elif ext == ".docx":
                body = _docx_lines(p)
            elif ext == ".pdf":
                body = _pdf_lines(p)
            elif ext in (".doc", ".ppt"):
                skipped.append(f"{p.name}：旧格式，请另存为 {'.docx' if ext == '.doc' else '.pptx'}")
                continue
            else:
                body = _read_text(p).splitlines()
        except UserError as e:
            skipped.append(f"{p.name}：{e}")
            continue
        except Exception as e:  # noqa: BLE001
            skipped.append(f"{p.name}：打不开（{type(e).__name__}），可能正在打开着或文件损坏")
            continue
        L += [f"## {p.name}", ""] + body + [""]
        print(f"  ✓ {p.name}：{sum(1 for x in body if x.strip())} 行")
    for s in skipped:
        print(f"  ✗ {s}")
    dst = out / "素材.md"
    dst.write_text(re.sub(r"\n{3,}", "\n\n", "\n".join(L)), encoding="utf-8")
    print(f"已整理：{dst}")
    return 0


# ---------------------------------------------------------------- build

def _cell(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "").replace("|", "｜")).strip() or "—"


def render_checklist(c: Course, R: Report, made: list[Path], warns: list[str], manual: list[str], out: Path) -> str:
    fails = [f for f in R.findings if f.level == FAIL]
    if fails:
        verdict = f"**结论：还不能用**——有 {len(fails)} 处必须改，没有生成文件。按下表「怎么改」改好内容文件后重新生成。"
    else:
        verdict = "**结论：已生成**。" + ("用之前请看下表的「建议改」和「需人工确认」。" if R.findings or warns else "")
    L = ["# 课件与教案核对清单", "", verdict, "", f"- 内容文件：{c.path}",
         f"- 课程：{c.course}；{len(c.lessons)} 讲，{len(c.exercises)} 道习题，{R.formulas} 处公式"]
    if made:
        L.append(f"- 生成的文件（在 {out}）：" + "、".join(p.name for p in made))
    L += ["", "## 要处理的问题", ""]
    rows = [(f.level, f.kind, f.where, f.what, f.fix) for f in R.findings]
    rows += [(WARN, "排版", "课件", w, "按提示精简或拆页") for w in warns]
    if rows:
        L += ["| 级别 | 问题 | 位置 | 说明 | 怎么改 |", "|---|---|---|---|---|"]
        order = {FAIL: 0, WARN: 1, ASK: 2}
        for r in sorted(rows, key=lambda r: order[r[0]]):
            L.append("| " + " | ".join(_cell(x) for x in r) + " |")
    else:
        L.append("没有发现问题。")
    if R.timing:
        L += ["", "## 课堂时间分配", "", "| 讲 | 环节 | 分钟 | 累计 |", "|---|---|---|---|"]
        L += [f"| {t['讲']} | {_cell(t['环节'])} | {t['分钟']} | {t['累计']} |" for t in R.timing]
    if R.coverage:
        L += ["", "## 教学目标落实情况", "", "| 位置 | 目标 | 在哪里教 | 用什么检验 |", "|---|---|---|---|"]
        L += [f"| {x['位置']} | {_cell(x['目标'])} | {_cell(x['教学'])} | {_cell(x['考核'])} |" for x in R.coverage]
    L += ["", "## 计算题答案复算", ""]
    if R.calc:
        L += ["| 位置 | 算式 | 程序算出 | 答案里写的 | 结论 |", "|---|---|---|---|---|"]
        L += [f"| {_cell(x['位置'])} | `{x['算式']}` | {x['复算']} | {_cell(x['答案'])} | {x['结论']} |" for x in R.calc]
    else:
        L.append("没有写 check 的题，程序没有复算。")
    L += ["", "## 请老师自己看一遍", ""]
    items = list(dict.fromkeys(manual)) + [
        "程序只核对了格式、时间、编号、写了 check 的计算结果，**不能保证内容科学、表述严谨**。定义、定理、公式、单位请逐页看一遍",
        "课件里单独成行的公式是图片，要改的话改内容文件重新生成；行内公式是普通文字，可以直接在 PPT 里改",
        "讲稿在每页 PPT 的备注里，上课前用演示者视图看一遍",
        "教案里的「授课时间」「教学反思」等黄色【待…】要自己填",
    ]
    L += [f"- {x}" for x in items]
    L.append("")
    return "\n".join(L)


def cmd_build(a) -> int:
    sp = Path(a.spec).expanduser().resolve()
    if not sp.exists():
        raise UserError(f"找不到内容文件「{sp}」")
    if sp.suffix.lower() != ".json":
        raise UserError(f"内容文件要是 .json，「{sp.name}」不是")
    c = load(sp)
    out = Path(a.out).expanduser().resolve() if a.out else sp.parent
    out.mkdir(parents=True, exist_ok=True)
    from tch_ppt import THEMES, Ctx, build_lesson, plan_pages
    if c.theme not in THEMES:
        raise UserError(f"theme（配色）只能是 {'、'.join(THEMES)}，现在是「{c.theme}」")
    with work_tmp() as tmp:
        renderer = Renderer(tmp)
        R = check(c, renderer)
        fails = [f for f in R.findings if f.level == FAIL]
        made: list[Path] = []
        warns: list[str] = []
        manual: list[str] = []
        if not fails:
            from tch_docx import Writer, build_exercises, build_plans, build_syllabus
            W = Writer(renderer)
            pages: dict[str, dict[int, list[int]]] = {}
            ppt_names: dict[str, str] = {}
            for L in c.lessons:
                pg: dict[int, list[int]] = {}
                for n, pl in enumerate(plan_pages(L), 2):
                    pg.setdefault(pl.stage, []).append(n)
                pages[L.id] = pg
                if not any(s.slides for s in L.process):
                    continue
                footer = " · ".join(x for x in [c.course, f"第 {L.no} 讲" if len(c.lessons) > 1 else "", c.teacher] if x)
                ctx = Ctx(course=c, lesson=L, theme=THEMES[c.theme], renderer=renderer, footer=footer)
                prs = build_lesson(ctx)
                name = f"课件_{L.no:02d}_{safe_name(L.title)}.pptx" if len(c.lessons) > 1 else f"课件_{safe_name(L.title)}.pptx"
                p = unique(out / name)
                prs.save(str(p))
                made.append(p)
                ppt_names[L.id] = p.stem
                warns += [f"{p.name}：{w}" for w in ctx.warnings]
                manual += [f"{p.name}：{m}" for m in ctx.manual]
            if c.syllabus:
                p = unique(out / "教学大纲.docx")
                build_syllabus(c, W, p)
                made.append(p)
            if c.lessons:
                p = unique(out / "教案.docx")
                build_plans(c, W, p, pages, ppt_names)
                made.append(p)
            if c.exercises:
                p = unique(out / "习题.docx")
                build_exercises(c, W, p, with_answers=False)
                made.append(p)
                p = unique(out / "习题_答案与解析.docx")
                build_exercises(c, W, p, with_answers=True)
                made.append(p)
    cl = out / CHECKLIST
    cl.write_text(render_checklist(c, R, made, warns, manual, out), encoding="utf-8")
    nw = sum(f.level == WARN for f in R.findings) + len(warns)
    na = sum(f.level == ASK for f in R.findings)
    print(f"核对了 {len(c.lessons)} 讲、{len(c.exercises)} 道习题、{R.formulas} 处公式、{len(R.calc)} 处计算：")
    print(f"  ✗ 必须改 {len(fails)}，⚠ 建议改 {nw}，需人工确认 {na}")
    for f in fails[:10]:
        print(f"  ✗ {f.where}：{f.what}")
    if len(fails) > 10:
        print(f"  …… 还有 {len(fails) - 10} 处，见核对清单")
    print(f"核对清单：{cl}")
    if fails:
        print("结果：有必须改的问题，没有生成文件。请按核对清单改好内容文件，再重新生成。")
        return 3
    for p in made:
        print(f"已生成：{p}")
    left = sum(len(PLACEHOLDER.findall(t or "")) for _, t in all_texts(c))
    print("结果：生成完成。" + (f"还有 {left} 处【待…】要补。" if left else "")
          + ("请看核对清单里的「建议改」和「需人工确认」。" if nw or na else ""))
    return 0


def main(argv=None) -> int:
    sys.stdout.reconfigure(line_buffering=True)
    ap = argparse.ArgumentParser(prog="teaching.py", description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor", help="检查运行环境")
    r = sub.add_parser("read", help="读取已有的讲义、旧课件、旧教案")
    r.add_argument("files", nargs="+", help="文件或文件夹（.pptx .docx .md .txt .pdf）")
    r.add_argument("--out", help="结果文件夹，默认在第一个文件旁边新建「教学材料」")
    zp.add_args(r)
    b = sub.add_parser("build", help="核对教学内容文件，生成大纲、教案、课件、习题")
    b.add_argument("spec", help="教学内容文件（.json）")
    b.add_argument("--out", help="生成到哪个文件夹，默认和内容文件放在一起")
    a = ap.parse_args(argv)
    try:
        return {"doctor": cmd_doctor, "read": cmd_read, "build": cmd_build}[a.cmd](a)
    except (UserError, SpecError) as err:
        print(f"出错了：{err}", file=sys.stderr)
        return 2
    except PermissionError as err:
        name = Path(err.filename or "").name
        print(f"出错了：没法读写「{name or err.filename}」。这个文件可能正在 Word / WPS / PowerPoint 里打开着，关掉后再试一次。",
              file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
