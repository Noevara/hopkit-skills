"""学位论文 Word 排版。

  inspect <论文.docx> [--school 校名] [--template 学校模板.docx]
                                                  识别结构，生成 结构概览.md 和 排版方案.json
  schools [校名]                                   列出格式库里收录的学校；给校名时显示这所学校的详情
  format  <排版方案.json>                          按方案排版，生成排版后的 docx、修改清单，并自动比对文字
  check   <原文.docx> <排版后.docx>                  单独比对两份文档的文字是否一致
"""
from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import json
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import zy_privacy as zp  # noqa: E402

from docx import Document  # noqa: E402

from classify import Structure, apply_overrides, classify  # noqa: E402
from docxlib import W, UserError, has_drawing, xp  # noqa: E402
import fmtprofile  # noqa: E402

ROLE_CN = {"title": "前置/后置标题", "title_noToc": "标题（不进目录）", "heading1": "一级标题", "heading2": "二级标题",
           "heading3": "三级标题", "heading4": "四级标题", "body": "正文", "keywords": "关键词", "figure": "图片",
           "figure_caption": "图题", "table_caption": "表题", "table_note": "表注/图注", "equation": "公式",
           "equation_number": "公式编号（并入上一行公式）", "reference": "参考文献条目", "toc_old": "旧目录（替换为自动目录）",
           "keep": "不改动", "empty": "空段落", "table_data": "数据表（三线表）", "table_other": "其他表格（不改边框）",
           "table_figure": "放图片的表格（不改动）", "table_equation": "放公式的表格（不改动）"}
PART_CN = {"cover": "封面与声明（不改动、无页码）", "front": "前置部分（罗马数字页码）", "body": "正文（阿拉伯数字页码）",
           "back": "后置部分（页码接正文）"}
TYPE_CN = {"zhang": "第X章", "jie": "第X节", "D1": "1", "D2": "1.1", "D3": "1.1.1", "D4": "1.1.1.1", "CN_DUN": "一、",
           "CN_PAREN": "（一）", "AR_DOT": "1.", "AR_PAREN": "（1）"}


def md5(path: Path) -> str:
    return hashlib.md5(path.read_bytes()).hexdigest()


def open_doc(path: Path):
    if not path.exists():
        raise UserError(f"找不到文件「{path}」。")
    if path.suffix.lower() == ".doc":
        raise UserError("这是旧版 .doc 文件。请先用 Word 或 WPS 打开，「另存为」.docx 格式，再用新文件运行。")
    if path.suffix.lower() != ".docx":
        raise UserError(f"「{path.name}」不是 .docx 文件。")
    if path.name.startswith("~$"):
        raise UserError(f"「{path.name}」是 Word 打开文档时产生的临时文件，请选择论文本身。")
    try:
        doc = Document(str(path))
    except Exception:
        raise UserError(f"「{path.name}」打不开。可能文件已损坏、设置了打开密码，或者不是真正的 Word 文件。"
                        "请用 Word 打开后另存为一份新的 .docx 再试。")
    body = doc.element.body
    if xp(body, ".//w:ins | .//w:del | .//w:moveFrom | .//w:moveTo | .//w:rPrChange | .//w:pPrChange"):
        raise UserError("论文里还有未处理的修订（修订模式下的增删痕迹）。请在 Word 里点「审阅 → 接受 → 接受所有修订」"
                        "（WPS：「审阅 → 接受 → 接受对文档所做的所有修订」），保存后再运行。")
    return doc


def out_dir_for(src: Path) -> Path:
    d = src.parent / f"排版_{src.stem}"
    d.mkdir(exist_ok=True)
    return d


def unique(path: Path) -> Path:
    if not path.exists():
        return path
    i = 2
    while True:
        p = path.with_name(f"{path.stem}_{i}{path.suffix}")
        if not p.exists():
            return p
        i += 1


# ----------------------------------------------------------------------
# inspect
# ----------------------------------------------------------------------

def section_widths(doc, S: Structure):
    """每个块所在节的版心宽度（缇）：按原文的分节计算。"""
    out, pending = {}, []
    for b in S.blocks:
        pending.append(b.id)
        s = b.el.find(f"{W('pPr')}/{W('sectPr')}") if b.kind == "p" else None
        if s is not None:
            w = _text_width(s)
            for bid in pending:
                out[bid] = w
            pending = []
    last = doc.element.body.find(W("sectPr"))
    for bid in pending:
        out[bid] = _text_width(last) if last is not None else 9000
    return out


def _text_width(sect):
    sz, mar = sect.find(W("pgSz")), sect.find(W("pgMar"))
    w = int(sz.get(W("w"), "11906")) if sz is not None else 11906
    l = int(mar.get(W("left"), "1800")) if mar is not None else 1800
    r = int(mar.get(W("right"), "1800")) if mar is not None else 1800
    return w - l - r


def landscape_blocks(doc, S):
    out, pending = set(), []
    for b in S.blocks:
        pending.append(b.id)
        s = b.el.find(f"{W('pPr')}/{W('sectPr')}") if b.kind == "p" else None
        if s is not None:
            sz = s.find(W("pgSz"))
            if sz is not None and (sz.get(W("orient")) == "landscape" or int(sz.get(W("w"), "0")) > int(sz.get(W("h"), "1"))):
                out.update(pending)
            pending = []
    return out


def image_issues(doc, S, R):
    """按目标版心检查图片是否过宽（横向页按横向版心算）。"""
    pg = R["page"]
    portrait = pg["w"] - pg["margin_left"] - pg["margin_right"] - pg["gutter"]
    land = pg["h"] - pg["margin_top"] - pg["margin_bottom"]
    lb = landscape_blocks(doc, S)
    out = []
    for b in S.blocks:
        if b.kind != "p" or not has_drawing(b.el):
            continue
        limit = land if b.id in lb else portrait
        for ext in xp(b.el, ".//wp:inline/wp:extent"):
            cx = int(ext.get("cx")) / 635  # EMU → 缇
            if cx > limit + 20:
                out.append((b.id, cx, limit))
    return out


def cmd_inspect(a):
    src = Path(a.docx).expanduser().resolve()
    if src.exists():
        zp.require(a, [src], mode="marks")
    doc = open_doc(src)
    S = classify(doc)
    od = out_dir_for(src)
    profile, school = "通用版", None
    if a.school:
        profile, school = fmtprofile.find_school(a.school)
        if school is None:
            raise UserError(f"格式库里没有「{a.school}」。已收录的学校：{'、'.join(fmtprofile.schools())}。"
                            "其他学校请提供学校的格式要求（文字）或 Word 模板，去掉 --school 再运行。")
    fmt_over, tnotes = {}, []
    if a.template:
        from template import read_template
        fmt_over, tnotes = read_template(Path(a.template).expanduser().resolve())
        if school is not None:
            # 格式库来自学校的规范原文，和模板矛盾时以规范为准：库里写了的项不用模板读出的值
            for sec in list(fmt_over):
                lib = school.get(sec)
                if not isinstance(lib, dict) or not isinstance(fmt_over[sec], dict):
                    continue
                dropped = [k for k in fmt_over[sec] if k in lib and not k.startswith("_")]
                for k in dropped:
                    fmt_over[sec].pop(k)
                if dropped:
                    tnotes.append(f"{sec}：{'、'.join(dropped)} 以格式库（{profile}规范原文）为准，没用模板里的值")
                if not [k for k in fmt_over[sec] if not k.startswith("_")]:
                    fmt_over.pop(sec)
    R = fmtprofile.resolve(fmtprofile.deep_merge(fmtprofile.load_raw(profile, od), fmt_over))
    imgs = image_issues(doc, S, R)

    spec_path = od / "排版方案.json"
    if spec_path.exists():
        spec_path = od / "排版方案_草稿.json"
    spec = {
        "说明": f"排版方案。format 里只写与{profile if school is not None else '通用版'}不同的项（写法见技能说明 references/spec_format.md）；"
              "roles 用来纠正识别错的段落，例如 {\"P57\": \"heading2\"}；tables 可写 {\"T3\": \"keep\"}。",
        "input": _rel(src, spec_path.parent),
        "input_md5": md5(src),
        "profile": profile,
        "format": fmt_over,
        "roles": {},
        "tables": {},
    }
    if tnotes:
        spec["_模板读取记录"] = tnotes
    spec_path.write_text(json.dumps(spec, ensure_ascii=False, indent=2), encoding="utf-8")
    ov = od / "结构概览.md"
    ov.write_text(overview_md(src, doc, S, imgs, R), encoding="utf-8")
    print(f"结构概览：{ov}")
    print(f"排版方案：{spec_path}")
    print(f"识别结果：{_summary(S)}")
    if school is not None:
        print(school_brief(profile, school))
    if S.issues or imgs:
        print(f"需要人工确认 {len(S.issues) + len(imgs)} 处，详见结构概览.md 的「需要确认」一节。")


def _rel(p: Path, base: Path) -> str:
    try:
        return str(p.relative_to(base))
    except ValueError:
        import os
        return os.path.relpath(p, base)


def _summary(S):
    c = {}
    for b in S.blocks:
        c[b.role] = c.get(b.role, 0) + 1
    lv = sorted({int(r[7:]) for r in c if (r or "").startswith("heading")})
    hs = "、".join(f"{k} 级 {c[f'heading{k}']} 个（{TYPE_CN.get(S.heading_types.get(k), '无编号')}）" for k in lv) or "未识别到"
    return (f"标题 {hs}；图 {c.get('figure_caption', 0)} 个图题；表 {c.get('table_caption', 0)} 个表题；"
            f"公式 {c.get('equation', 0)} 个；参考文献 {c.get('reference', 0)} 条")


def overview_md(src, doc, S: Structure, imgs, R):
    L = [f"# 结构概览：{src.name}", "",
         f"生成时间：{dt.datetime.now():%Y-%m-%d %H:%M}", "",
         "这份概览列出程序对论文结构的识别结果。排版只改格式，不改任何文字。"
         "识别错的地方，在排版方案.json 的 roles 里按编号改正（P 开头是段落，T 开头是表格）。", ""]
    raw = R["raw"]
    if raw.get("名称") and raw.get("名称") != "通用版":
        L += ["## 学校格式", "", "```", school_brief(raw["名称"], raw), "```", ""]
    L += ["## 一、分区", "", "| 分区 | 范围 | 说明 |", "|---|---|---|"]
    rng = {}
    for b in S.blocks:
        rng.setdefault(b.part, [b.id, b.id])[1] = b.id
    for part in ("cover", "front", "body", "back"):
        if part in rng:
            L.append(f"| {PART_CN[part].split('（')[0]} | {rng[part][0]} – {rng[part][1]} | {PART_CN[part].split('（')[1][:-1]} |")
    L.append("")
    L += ["## 二、标题层级", ""]
    for k in sorted(S.heading_types):
        L.append(f"- {k} 级：{TYPE_CN.get(S.heading_types[k], '?')}")
    if S.numbering_ok:
        L.append("- 标题编号连续，排版时改成 Word 自动编号（以后增删章节，编号会自动更新）。")
    else:
        L.append("- 标题编号有不连续或无法识别的地方，排版时保留原来手写的编号，不改成自动编号。")
    L += ["", "| 编号 | 级别 | 标题 |", "|---|---|---|"]
    for b in S.blocks:
        if b.role == "title":
            L.append(f"| {b.id} | {'前置' if b.info.get('title_part') == 'front' else '后置'}标题 | {b.text} |")
        elif (b.role or "").startswith("heading"):
            L.append(f"| {b.id} | {b.level} 级 | {'　' * (b.level - 1)}{b.text} |")
    L += ["", "## 三、图、表、公式", "", "| 编号 | 类型 | 内容 |", "|---|---|---|"]
    for b in S.blocks:
        if b.role in ("figure_caption", "table_caption"):
            L.append(f"| {b.id} | {ROLE_CN[b.role]} | {b.text} |")
        elif b.role == "equation":
            L.append(f"| {b.id} | 公式 | 编号 {('(' + b.info['eq_num'] + ')') if b.info.get('eq_num') else '无'} |")
        elif b.kind == "tbl" and b.part != "cover":
            rows = len(xp(b.el, "./w:tr"))
            L.append(f"| {b.id} | {ROLE_CN.get(b.role, b.role)} | {rows} 行"
                     f"{'，表头 %d 行' % b.info['header_rows'] if b.info.get('header_rows') else ''} |")
    L += ["", "## 四、需要确认", ""]
    if not S.issues and not imgs:
        L.append("没有发现需要人工确认的问题。")
    order = {b.id: i for i, b in enumerate(S.blocks)}
    items = [(order[i], i, m) for i, m in S.issues]
    for bid, cx, lim in imgs:
        items.append((order[bid], bid, f"图片宽 {cx / 567:.1f} 厘米，超过版心 {lim / 567:.1f} 厘米，排版时会等比缩小到版心宽度"))
    for _, bid, m in sorted(items):
        L.append(f"- **{bid}**：{m}")
    L += ["", "## 五、逐段识别结果", "", "| 编号 | 分区 | 识别为 | 开头文字 |", "|---|---|---|---|"]
    for b in S.blocks:
        if b.role == "empty":
            continue
        t = b.text[:30].replace("|", "｜").replace("\t", " ")
        if b.kind == "p" and has_drawing(b.el) and not t:
            t = "（图片）"
        if b.role == "equation" and not t:
            t = "（公式）"
        if b.kind == "tbl":
            t = "（表格）"
        L.append(f"| {b.id} | {PART_CN[b.part].split('（')[0]} | {ROLE_CN.get(b.role, b.role)} | {t} |")
    L.append("")
    return "\n".join(L)


# ----------------------------------------------------------------------
# format / check
# ----------------------------------------------------------------------

def load_spec(path: Path):
    try:
        spec = json.loads(path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        raise UserError(f"找不到排版方案「{path}」。请先运行 inspect。")
    except json.JSONDecodeError as e:
        raise UserError(f"排版方案「{path.name}」不是合法的 JSON：第 {e.lineno} 行第 {e.colno} 列附近有错误"
                        "（常见原因：少了逗号、多了逗号、引号不是英文引号）。")
    for k in ("input",):
        if k not in spec:
            raise UserError(f"排版方案里缺少「{k}」。请重新运行 inspect 生成方案。")
    for k in ("format", "roles", "tables"):
        if k in spec and not isinstance(spec[k], dict):
            raise UserError(f"排版方案里的「{k}」应该是 {{ }} 括起来的一组设置。")
    return spec


def cmd_format(a):
    from formatter import format_document
    from textcheck import compare_docs, write_report

    sp = Path(a.spec).expanduser().resolve()
    spec = load_spec(sp)
    src = (sp.parent / spec["input"]).resolve()
    if not src.exists():
        raise UserError(f"排版方案里的 input 指向「{src}」，但这个文件不存在。")
    if spec.get("input_md5") and md5(src) != spec["input_md5"]:
        raise UserError("论文在生成排版方案之后被修改过，段落编号可能已经变了。请重新运行 inspect，"
                        "再把旧方案里 format、roles 的改动抄到新方案里。")
    raw = fmtprofile.deep_merge(fmtprofile.load_raw(spec.get("profile") or "通用版", sp.parent), spec.get("format") or {})
    R = fmtprofile.resolve(raw)
    doc = open_doc(src)
    S = classify(doc)
    apply_overrides(S, spec.get("roles"), spec.get("tables"))
    orig = Document(str(src))
    log = format_document(doc, S, R)
    od = sp.parent
    out = unique(od / f"{src.stem}_排版后.docx")
    doc.save(str(out))
    res = compare_docs(orig, Document(str(out)), log)
    rep = unique(od / f"修改清单_{dt.date.today():%Y%m%d}.md")
    rep.write_text(write_report(src, out, S, R, log, res), encoding="utf-8")
    _history(od, src, out, rep, res)
    print(f"排版后：{out}")
    print(f"修改清单：{rep}")
    if res["ok"]:
        print("文字比对：一致（除修改清单里列出的编号写法调整外，正文文字一字未改）。")
    else:
        print("文字比对：发现差异！详见修改清单的「文字比对」一节。请不要使用这份排版结果，把修改清单发给老师或技术支持。")
        return 3
    if log.todo:
        print(f"需要人工处理 {len(log.todo)} 处，见修改清单的「需要你处理」一节。")
    print("打开后请先更新目录和编号：Word 打开时如提示「更新域」点「是」；WPS 右键目录选「更新目录」。")
    return 0


def _history(od, src, out, rep, res):
    h = od / "运行历史.md"
    line = f"| {dt.datetime.now():%Y-%m-%d %H:%M} | {src.name} | {out.name} | {rep.name} | {'一致' if res['ok'] else '有差异'} |\n"
    if not h.exists():
        h.write_text("# 运行历史\n\n| 时间 | 原文 | 排版结果 | 修改清单 | 文字比对 |\n|---|---|---|---|---|\n", encoding="utf-8")
    with h.open("a", encoding="utf-8") as f:
        f.write(line)


def cmd_check(a):
    from textcheck import compare_docs
    p1, p2 = Path(a.original).expanduser().resolve(), Path(a.formatted).expanduser().resolve()
    res = compare_docs(open_doc(p1), open_doc(p2), None)
    if res["ok"]:
        print("文字一致：两份文档的正文文字（不计空格、空行和目录）完全相同。")
        for k, v in res["counts"].items():
            print(f"  {k}：{v[0]} / {v[1]}")
        return 0
    print("发现差异：")
    for d in res["diffs"][:30]:
        print("  " + d)
    for k, v in res["counts"].items():
        if v[0] != v[1]:
            print(f"  {k}数量不同：原文 {v[0]}，排版后 {v[1]}")
    return 3


def school_brief(name, d):
    """格式库里一所学校的要点：版本、提醒、学院差异、规范没写的项。"""
    L = [f"学校格式：{name}（格式库，{d.get('层次', '本科')}，{d.get('版本') or '版本未注明'}）"]
    if d.get("提醒"):
        L.append(f"  提醒：{d['提醒']}")
    if d.get("学院差异"):
        L.append(f"  学院差异：{d['学院差异']}")
    if d.get("规范未写明"):
        L.append(f"  学校规范没写的项：{'、'.join(d['规范未写明'])}")
    return "\n".join(L)


def cmd_schools(a):
    lib = fmtprofile.schools()
    if a.name:
        n, d = fmtprofile.find_school(a.name)
        if d is None:
            print(f"格式库里没有「{a.name}」。已收录：{'、'.join(lib)}。"
                  "其他学校请提供学校的格式要求（文字）或 Word 模板；都没有就按通用版排。")
            return 1
        print(school_brief(n, d))
        for s in d.get("来源") or []:
            print(f"  来源：{s.get('标题')}（{s.get('发布方')}）{s.get('网址')}")
        fmt = {k: v for k, v in d.items() if k not in fmtprofile.META_KEYS and not k.startswith("_")}
        print("  和通用版不同的格式：")
        for sec, v in fmt.items():
            items = "，".join(f"{k}={x}" for k, x in v.items() if not k.startswith("_"))
            if items:
                print(f"    {sec}（{fmtprofile.SECTION_CN.get(sec, sec)}）：{items}")
        return 0
    print(f"格式库收录 {len(lib)} 所学校（{next(iter(lib.values()), {}).get('层次', '本科')}）：")
    for n, d in lib.items():
        ab = "、".join(d.get("简称") or [])
        tail = "  ⚠ " + d["提醒"] if d.get("提醒") else ""
        print(f"- {n}{'（' + ab + '）' if ab else ''}：{d.get('版本', '')}{tail}")
    return 0


def main(argv=None):
    ap = argparse.ArgumentParser(prog="thesis_format.py", description="学位论文 Word 排版")
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("inspect", help="识别论文结构，生成结构概览和排版方案")
    p.add_argument("docx")
    p.add_argument("--template", help="学校提供的 Word 模板（.docx），从中读取格式")
    p.add_argument("--school", help="用格式库里这所学校的格式（校名或简称，如 武汉大学、武大）")
    zp.add_args(p, full=False)
    p = sub.add_parser("format", help="按排版方案排版")
    p.add_argument("spec")
    p = sub.add_parser("check", help="比对两份文档的文字")
    p.add_argument("original")
    p.add_argument("formatted")
    p = sub.add_parser("schools", help="列出格式库里收录的学校")
    p.add_argument("name", nargs="?")
    a = ap.parse_args(argv)
    try:
        rc = {"inspect": cmd_inspect, "format": cmd_format, "check": cmd_check, "schools": cmd_schools}[a.cmd](a)
        return rc or 0
    except UserError as e:
        print(f"错误：{e}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
