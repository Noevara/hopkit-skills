"""党政机关公文排版与检查（依据 GB/T 9704—2012《党政机关公文格式》、《党政机关公文处理工作条例》）。

  doctor                                   检查运行环境和本机公文字体
  format <初稿> [--type 文种] [--template 红头模板.docx] [--out 目录] [--fonts 标准|替代] [--no-seal] [--plan 排版方案.json]
                                           排版初稿（.docx / .txt / .md），生成排好的 docx 和《公文格式检查清单》
  check  <公文.docx> [--type 文种] [--out 目录]
                                           只检查一份已有的 docx，不改文件，生成检查清单
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import zy_privacy as zp  # noqa: E402

from docxlib import W, UserError  # noqa: E402

TYPES = ["通知", "请示", "报告", "函", "纪要"]
PLAN_NOTE = ("这是本次排版用的方案。可以改「字体」里的字体名（例如本单位用「方正小标宋_GBK」），"
             "或把「加盖印章」改成 false，保存后告诉 Codex 按这个方案重新排版。")


def unique(path: Path) -> Path:
    if not path.exists():
        return path
    i = 2
    while True:
        p = path.with_name(f"{path.stem}_{i}{path.suffix}")
        if not p.exists():
            return p
        i += 1


def out_dir(src: Path, given, prefix):
    od = Path(given).expanduser().resolve() if given else src.parent / f"{prefix}_{src.stem}"
    if od == src.parent:
        raise UserError("结果不能直接放在初稿所在的文件夹里（避免和初稿混在一起）。请用 --out 换一个文件夹，或者不写 --out。")
    return od


def font_rows(F):
    import fonts
    rows, missing = [], []
    for use in ("标题", "正文", "一级标题", "二级标题", "西文和数字", "页码"):
        name = F[use]
        path = fonts.installed(name)
        if path:
            rows.append((use, name, "已安装", fonts.location_note(path)))
        else:
            missing.append(name)
            fb = fonts.FALLBACK.get(name, "")
            rows.append((use, name, "未安装", f"本机打开时 Word 会用其他字体代替显示；可换成「{fb}」" if fb else "本机打开时会用其他字体代替显示"))
    if F.get("标题加粗"):
        rows.append(("标题加粗", "是", "—", "没有小标宋时用宋体加粗代替，正式印发前建议换回小标宋"))
    return rows, sorted(set(missing))


# ----------------------------------------------------------------------
# doctor
# ----------------------------------------------------------------------

def cmd_doctor(a):
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    try:
        import docx  # noqa: F401
        import lxml  # noqa: F401
        from importlib.metadata import version
        print(f"python-docx {version('python-docx')}：可用")
    except Exception:
        print("python-docx：没有安装。请用技能自带的命令运行（node <技能目录>/scripts/zhiyan_env.mjs run --req ...），会自动安装。")
        return 2
    import fonts
    print("\n公文字体：")
    n_miss = 0
    for name in ("方正小标宋简体", "仿宋_GB2312", "楷体_GB2312", "黑体", "仿宋", "楷体", "宋体", "Times New Roman"):
        p = fonts.installed(name)
        if p:
            print(f"  ✓ {name}：{fonts.location_note(p)}")
        else:
            n_miss += 1
            fb = fonts.FALLBACK.get(name)
            print(f"  ✗ {name}：没有安装" + (f"（可用「{fb}」代替）" if fb else ""))
    std = [fonts.installed(n) for n in ("方正小标宋简体", "仿宋_GB2312", "楷体_GB2312")]
    print()
    if all(std):
        print("结论：国标字体齐全，直接用默认的「标准」字体方案。")
    else:
        print("结论：本机缺少部分国标字体。排出来的文件里仍写国标字体名（换到单位电脑上打开就是标准效果），"
              "本机打开时 Word 会临时用别的字体显示。")
        print("  想在本机看到接近的效果：format 时加 --fonts 替代（标题宋体加粗、正文仿宋、二级标题楷体）。")
        print("  想装国标字体：方正小标宋简体要从方正字库官网获取授权；仿宋_GB2312、楷体_GB2312 一般单位电脑自带，"
              "可向单位信息中心索取，不要从来路不明的网站下载。")
    print("其他软件：不需要 LibreOffice 或 Word 也能排版；打开、打印排好的文件用 Word 或 WPS。")
    return 0


# ----------------------------------------------------------------------
# format
# ----------------------------------------------------------------------

def load_plan(path: Path):
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        raise UserError(f"找不到排版方案「{path}」。")
    except json.JSONDecodeError as e:
        raise UserError(f"排版方案「{path.name}」第 {e.lineno} 行格式有误（常见原因：少了逗号或引号，或用了中文引号）。"
                        "请改正后再运行，或删掉这个文件重新生成。")
    if not isinstance(data, dict):
        raise UserError(f"排版方案「{path.name}」内容不对，请删掉后重新生成。")
    return data


def resolve_settings(a, od):
    from gwbuild import FONT_PRESETS
    plan_path = Path(a.plan).expanduser().resolve() if a.plan else None
    plan = load_plan(plan_path) if plan_path else {}
    preset = a.fonts or plan.get("字体方案") or "标准"
    if preset not in FONT_PRESETS:
        raise UserError(f"字体方案「{preset}」不存在，只能是「标准」或「替代」。")
    F = dict(FONT_PRESETS[preset])
    custom = {} if a.fonts else (plan.get("字体") or {})
    for k, v in custom.items():
        if k not in F:
            raise UserError(f"排版方案「字体」里的「{k}」不认识，只能是：{'、'.join(F)}。")
        if k == "标题加粗":
            F[k] = bool(v)
        elif not isinstance(v, str) or not v.strip():
            raise UserError(f"排版方案「字体」里「{k}」的字体名是空的。")
        else:
            F[k] = v.strip()
    seal = plan.get("加盖印章", True)
    if a.no_seal:
        seal = False
    R = {"fonts": F, "seal": bool(seal), "preset": preset}
    plan_out = {"说明": PLAN_NOTE, "字体方案": preset, "字体": F, "加盖印章": bool(seal)}
    return R, plan_out


def base_changes(R, doc_type):
    F = R["fonts"]
    return [
        "纸张 A4；上白边（天头）37 mm、左白边（订口）28 mm，版心 156 mm × 225 mm（右白边 26 mm、下白边 35 mm）",
        f"正文 3 号{F['正文']}，每页 22 行、每行 28 字（文档网格，行距固定值 28.95 磅），首行缩进二字",
        f"标题 2 号{F['标题']}{'加粗' if F.get('标题加粗') else ''}，居中，多行时不加标点",
        f"结构层次：「一、」{F['一级标题']}，「（一）」{F['二级标题']}，「1.」「（1）」{F['正文']}；标题和正文写在同一段的，只把标题部分换字体",
        "主送机关：标题下空一行、顶格；附件说明：正文下空一行、左空二字，多个附件时序号对齐（回行与名称首字对齐）",
        f"数字和西文用 {F['西文和数字']}；成文日期保持阿拉伯数字原样",
        f"页码 4 号半角{F['页码']}「— 1 —」，单页码居右空一字、双页码居左空一字（奇偶页不同）",
        "附件另起一页，「附件」标识用黑体、顶格，附件标题 2 号小标宋居中" if doc_type != "纪要" else "纪要按普通公文格式排版（纪要标志请用本单位模板）",
    ]


def keep_template_headers(tdoc):
    """模板页眉里有内容（有的单位把红头放在页眉里）：返回 True，排版时保留页眉。"""
    sect = tdoc.element.body.find(W("sectPr"))
    if sect is None:
        return False
    for ref in sect.findall(W("headerReference")):
        part = tdoc.part.related_parts.get(ref.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"))
        if part is None:
            continue
        el = part.element
        txt = "".join(t.text or "" for t in el.iter(W("t"))).strip()
        if txt or list(el.iter(W("drawing"))) or list(el.iter(W("pict"))):
            return True
    return False


def cmd_format(a):
    from docx import Document

    from gwbuild import Log, build_body, build_section, build_styles, new_base
    from gwparse import classify, guess_type, read_docx, read_draft
    from gwrules import run_checks
    from template import load_template
    from textcheck import compare, layout_checks, out_text, write_checklist

    src = Path(a.draft).expanduser().resolve()
    if src.exists():
        zp.require(a, [src])
    D = classify(read_draft(src))
    if not D.items:
        raise UserError(f"「{src.name}」里没有文字。")
    doc_type = a.type or guess_type(D)
    od = out_dir(src, a.out, "公文排版")
    R, plan_out = resolve_settings(a, od)
    K, tnote, tpl, keep_hdr = 0, "", None, False
    if a.template:
        tpl = Path(a.template).expanduser().resolve()
        if tpl == src:
            raise UserError("红头模板和初稿是同一个文件。--template 要指定本单位的红头模板。")
        doc, K, _texts, tnote = load_template(tpl)
        keep_hdr = keep_template_headers(doc)
    else:
        doc = new_base()
    R["keep_headers"] = keep_hdr
    log = Log()
    build_styles(doc, R["fonts"])
    build_body(doc, D, R, K, log)
    build_section(doc, R)
    od.mkdir(parents=True, exist_ok=True)
    out = unique(od / f"{src.stem}_排版.docx")
    doc.save(str(out))
    plan_file = od / "排版方案.json"
    plan_file.write_text(json.dumps(plan_out, ensure_ascii=False, indent=2), encoding="utf-8")

    # 文字比对、版式自查
    new_doc = Document(str(out))
    diffs = compare(D.orig_text, out_text(new_doc, K))
    n_out_tbl = len(new_doc.element.body.findall(W("tbl"))) - sum(
        1 for b in list(new_doc.element.body.iterchildren())[:K] if b.tag == W("tbl"))
    n_rec = 1 if any(it.role in ("cc", "issuer") for it in D.items) else 0
    extra = []
    if n_out_tbl != D.tables + n_rec:
        diffs.append(("表格数量", f"初稿 {D.tables} 个表格", f"排好的文件 {n_out_tbl - n_rec} 个"))
    D2 = classify(read_docx(out, strict=False))
    findings = run_checks(D, doc_type, has_template=bool(tpl))
    self_check = layout_checks(new_doc, D2, fonts=R["fonts"])
    for f in self_check:
        f.item = "版式自查：" + f.item
    findings += self_check
    changes = base_changes(R, doc_type) + log.changes
    changes.append("初稿里的空行、空格缩进、手动居中全部去掉，按规范重新留空行和缩进（空格不算文字，不影响比对）")
    if tnote:
        changes.insert(0, f"套用红头模板「{tpl.name}」：{tnote}" + ("；模板页眉里的内容原样保留" if keep_hdr else ""))
    else:
        changes.insert(0, "没有加红头（发文机关标志和分隔线）；标题从版心第一行开始")
    extra += D.notes
    rows, missing = font_rows(R["fonts"])
    manual = manual_items(D, R, tpl, missing, keep_hdr)
    rep = unique(od / "公文格式检查清单.md")
    write_checklist(rep, D=D, doc_type=doc_type, out_name=out.name, diffs=diffs, changes=changes, findings=findings,
                    font_rows=rows, manual=manual, mode="format", extra_notes=extra)
    from gwrules import ASK, FAIL, WARN
    nf, nw = sum(f.level == FAIL for f in findings), sum(f.level == WARN for f in findings)
    na = sum(f.level == ASK for f in findings) + len(manual)
    print(f"排好的公文：{out}")
    print(f"检查清单：{rep}")
    print(f"排版方案：{plan_file}（改字体或盖章版式后用 --plan 指定它重新排版）")
    if missing:
        print(f"提示：本机没有 {'、'.join(missing)}，本机打开时会用其他字体代替显示，换到装有这些字体的电脑上就是标准效果。")
    if diffs:
        print(f"文字比对：发现 {len(diffs)} 处不一致！请先看检查清单的「文字比对」一节，核对之前不要使用这份文件。")
    else:
        print("文字比对：一致（只改了格式，一字未改）。")
    print(f"结果：文种 {doc_type or '未识别'}；✗ 必须改 {nf} 项，⚠ 建议改 {nw} 项，需人工确认 {na} 项；"
          f"文字比对{'有差异' if diffs else '一致'}")
    return 3 if diffs else 0


def manual_items(D, R, tpl, missing, keep_hdr):
    m = []
    if R["seal"]:
        m.append("印章：按「加盖印章」版式排的，署名上方空了二行留出盖章位置。印章由本单位加盖，应端正、居中下压发文机关署名和成文日期，"
                 "印章顶端上距正文一行之内（GB/T 9704—2012 7.3.5.1）。不盖章的公文请告诉 Codex「不盖章」，重新排一次")
    else:
        m.append("印章：按「不加盖印章」版式排的。如果要盖章，告诉 Codex「要盖章」，重新排一次，署名和日期的位置会不同")
    if tpl:
        m.append(f"红头：用的是你提供的模板「{tpl.name}」。请确认它是本单位现行的正式模板，并且你有权以该机关名义发文")
        if keep_hdr:
            m.append("红头模板的页眉里有内容，已原样保留；请确认它只出现在应出现的页上")
    else:
        m.append("红头：这份文件没有红头。需要红头时，向本单位办公室要正式的红头模板，交给 Codex 套用；"
                 "不要自己仿制红头或印章")
    m.append("发文字号、签发人、密级和保密期限、紧急程度：由本单位按规定确定，排版不替你决定，请核对")
    m.append("分页：如果最后一页剩下的空白放不下印章和成文日期，可以适当调整行距、字距（GB/T 9704—2012 7.3.5.5），"
             "不要让署名、日期单独落到下一页")
    if any(it.role in ("cc", "issuer") for it in D.items):
        m.append("版记：抄送、印发机关和印发日期应在公文最后一页的最下方，请打开后确认版记和正文、附件的先后位置正确")
    m.append("打印：单页码在右、双页码在左，是按双面打印设计的；单面打印也不影响使用")
    if missing:
        m.append(f"字体：本机没有 {'、'.join(missing)}，在本机打开看到的是替代字体；正式印发前在装有这些字体的电脑上打开核对一遍")
    return m


# ----------------------------------------------------------------------
# check
# ----------------------------------------------------------------------

def cmd_check(a):
    from gwparse import classify, guess_type, read_docx
    from gwrules import ASK, FAIL, WARN, run_checks
    from textcheck import layout_checks, write_checklist

    src = Path(a.docx).expanduser().resolve()
    if not src.exists():
        raise UserError(f"找不到文件「{src}」。请检查文件名和路径。")
    if src.suffix.lower() != ".docx":
        raise UserError("check 只检查 .docx 文件。.txt / .md 初稿请直接用 format 排版，排版时会一起检查。")
    D = classify(read_docx(src, strict=False))
    doc_type = a.type or guess_type(D)
    findings = run_checks(D, doc_type) + layout_checks(D.doc, D)
    od = out_dir(src, a.out, "公文检查")
    import fonts as _f  # noqa: F401
    used = _used_fonts(D.doc)
    rows = [(u, f, "已安装" if _f.installed(f) else "未安装", "") for u, f in used]
    manual = ["发文字号、签发人、密级和保密期限、紧急程度：由本单位按规定确定，请核对",
              "印章位置、红头是否使用本单位正式模板：请人工确认",
              "分页、版记位置：请用 Word 或 WPS 打开后翻看确认"]
    od.mkdir(parents=True, exist_ok=True)
    rep = unique(od / "公文格式检查清单.md")
    write_checklist(rep, D=D, doc_type=doc_type, out_name="", diffs=[], changes=[], findings=findings, font_rows=rows,
                    manual=manual, mode="check")
    nf, nw = sum(f.level == FAIL for f in findings), sum(f.level == WARN for f in findings)
    na = sum(f.level == ASK for f in findings) + len(manual)
    print(f"检查清单：{rep}")
    print("原文件没有改动。要按国标重新排版，用 format 命令。")
    print(f"结果：文种 {doc_type or '未识别'}；✗ 必须改 {nf} 项，⚠ 建议改 {nw} 项，需人工确认 {na} 项")
    return 0


def _used_fonts(doc):
    from docxlib import Styles, label_blocks
    from textcheck import _font, _runs
    st = Styles(doc.styles.element)
    seen = {}
    for lab, el in label_blocks(doc.element.body):
        for p in ([el] if el.tag == W("p") else el.iter(W("p"))):
            for r, t in _runs(p):
                f = _font(st, r, p)
                seen[f] = seen.get(f, 0) + len(t.strip())
    return [("正文中用到（按字数排序）", f) for f, _ in sorted(seen.items(), key=lambda x: -x[1])][:8]


def main(argv=None):
    ap = argparse.ArgumentParser(prog="official_doc.py", description="按 GB/T 9704—2012 排版和检查党政机关公文（通知、请示、报告、函、纪要）")
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("doctor", help="检查运行环境和本机公文字体")
    p = sub.add_parser("format", help="排版初稿，生成排好的 docx 和检查清单")
    p.add_argument("draft", help="初稿：.docx、.txt 或 .md")
    p.add_argument("--type", choices=TYPES, help="文种；不写则从标题末尾识别")
    p.add_argument("--template", help="本单位的红头模板（.docx），只保留其中的版头")
    p.add_argument("--out", help="结果放在哪个文件夹；默认是初稿旁边的「公文排版_<文件名>」")
    p.add_argument("--fonts", choices=["标准", "替代"], help="字体方案：标准（国标字体，默认）或 替代（本机缺国标字体时用）")
    p.add_argument("--no-seal", action="store_true", help="按不加盖印章的版式排署名和成文日期")
    p.add_argument("--plan", help="上次生成的 排版方案.json（改过字体名或盖章版式后用）")
    zp.add_args(p)
    p = sub.add_parser("check", help="只检查一份已有的 docx（不改文件）")
    p.add_argument("docx")
    p.add_argument("--type", choices=TYPES, help="文种；不写则从标题末尾识别")
    p.add_argument("--out", help="检查清单放在哪个文件夹；默认是文件旁边的「公文检查_<文件名>」")
    a = ap.parse_args(argv)
    try:
        return {"doctor": cmd_doctor, "format": cmd_format, "check": cmd_check}[a.cmd](a) or 0
    except UserError as e:
        print(f"错误：{e}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
