"""编辑部审稿：读稿（按段编号）、核对模型写的审阅（结构和原文）、去掉对不上的原文、生成 Word 文件。

子命令：
  read   <文件> --out <目录> --as 稿件|修回|第一轮   把稿件读成按段编号的 JSON
  check  <目录>                                     核对 审阅.json 和/或 复审.json，输出 JSON：结构错误、原文对不上的位置
  locate <目录>                                     段号写错、原文只在另一段出现时，改到那一段（有歧义的不动）
  prune  <目录>                                     去掉对不上的原文，结构有错的条目整条去掉，输出删了什么
  build  <目录> --stem <稿件名>                     生成 Word 文件

模型的输出（审阅.json、复审.json）由服务端调模型写好，放在目录里；这里只做确定性的检查和排版。
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

CONCLUSIONS = ("接收", "小修", "大修", "拒稿")
DESK = ("送审", "退回补材料", "直接拒稿")
CONFLICT_ITEMS = ("作者与审稿人同单位或近三年合作", "稿件与已发表工作高度重复", "作者或审稿人与编委有直接关系")
CONFLICT_STATUS = ("未发现", "有疑点", "需编辑确认")
CHECKS = ("新意与贡献", "核心论点", "方法", "数据与可复现性", "图表", "写作与引用")
LEVELS = ("必改", "建议", "小问题")
STATUS = ("已解决", "部分解决", "未解决", "作者未回应")
SECOND = ("接收", "再小修", "再大修", "拒稿")

WS_RE = re.compile(r"\s+")


def norm(s: str) -> str:
    """原文比对：去掉所有空白，全角半角标点不换算（要逐字一致）。"""
    return WS_RE.sub("", s or "")


# ---- 读稿 ----

def _docx_lines(path: Path) -> list[tuple[str, bool]]:
    from docx import Document  # 延迟导入：只有读 docx 才需要

    doc = Document(str(path))
    out = []
    for p in doc.paragraphs:
        t = p.text.strip()
        if not t:
            continue
        style = (p.style.name or "") if p.style is not None else ""
        out.append((t, style.lower().startswith("heading") or style.startswith("标题")))
    return out


def _text_lines(path: Path) -> list[tuple[str, bool]]:
    out = []
    raw = path.read_text(encoding="utf-8", errors="replace")
    for ln in raw.splitlines():
        t = ln.strip()
        if not t:
            continue
        heading = bool(re.match(r"^#{1,6}\s", t))
        out.append((re.sub(r"^#{1,6}\s*", "", t) if heading else t, heading))
    return out


def read_manuscript(path: Path) -> dict:
    ext = path.suffix.lower()
    if ext == ".docx":
        lines = _docx_lines(path)
    elif ext in (".md", ".txt", ".tex"):
        lines = _text_lines(path)
    else:
        raise SystemExit(f"不支持的格式：{ext}（请用 .docx、.tex、.md 或 .txt）")
    paras = [{"段": i, "文": t, "标题": h} for i, (t, h) in enumerate(lines, 1)]
    return {"来源": path.name, "段": paras, "字数": sum(len(p["文"]) for p in paras)}


def cmd_read(a) -> dict:
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    data = read_manuscript(Path(a.file))
    if not data["段"]:
        raise SystemExit("文件里没有读到正文")
    name = {"稿件": "稿件.json", "修回": "修回.json", "第一轮": "第一轮.json"}[a.as_]
    (out / name).write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    return {"段数": len(data["段"]), "字数": data["字数"], "文件": name}


# ---- 核对 ----

def _load(ws: Path, name: str):
    p = ws / name
    if not p.is_file():
        return None
    return json.loads(p.read_text(encoding="utf-8"))


def _paras(doc: dict | None) -> dict[int, str]:
    return {p["段"]: p["文"] for p in (doc or {}).get("段", [])}


def _str(v) -> bool:
    return isinstance(v, str) and bool(v.strip())


def _quotes(v) -> list[str]:
    """原文的文字（不管是字符串还是 {段, 文}），去掉空的。"""
    return [t for _, t in _pairs(None, v)]


def _pairs(default_para, v) -> list[tuple]:
    """原文 → [(段号, 文字)]。每条原文可以是字符串（用这一条的段落），也可以是 {"段": n, "文": "…"}（自己的段号）。"""
    if isinstance(v, (str, dict)):
        v = [v]
    out = []
    for x in v or []:
        if isinstance(x, dict):
            t = x.get("文")
            n = x.get("段", default_para)
        else:
            t, n = x, default_para
        if isinstance(t, str) and t.strip():
            out.append((n, t))
    return out


def check_review(ws: Path) -> tuple[list[str], list[dict]]:
    """返回（结构错误, 原文对不上的位置）。结构错误要重写；原文对不上的可以重写，也可以去掉原文。
    首轮只有审阅.json；复审只有复审.json（编号指第一轮意见的段号），两者可以分开用。"""
    rev = _load(ws, "审阅.json")
    rv = _load(ws, "复审.json")
    if rev is None and rv is None:
        return ["没有审阅.json，也没有复审.json"], []
    errs: list[str] = []
    bad: list[dict] = []
    if rev is not None:
        e, b = check_first(ws, rev)
        errs += e
        bad += b
    if rv is not None:
        e, b = check_second(ws, rv, rev)
        errs += e
        bad += b
    return errs, bad


def _quote_problems(where: str, default_para, quotes, src: dict) -> list[dict]:
    out = []
    for n, t in _pairs(default_para, quotes):
        if n is None or n not in src:
            out.append({"位置": where, "原因": "段落号不存在", "段": n, "原文": t})
        elif norm(t) not in norm(src[n]):
            out.append({"位置": where, "原因": "原文对不上", "段": n, "原文": t})
    return out


def check_first(ws: Path, rev: dict) -> tuple[list[str], list[dict]]:
    ms = _paras(_load(ws, "稿件.json"))
    errs: list[str] = []
    bad: list[dict] = []

    init = rev.get("初筛") or {}
    if init.get("结论") not in DESK:
        errs.append("初筛.结论 须是 送审 / 退回补材料 / 直接拒稿 之一")
    if not _str(init.get("理由")):
        errs.append("初筛.理由 为空")

    items = rev.get("利益冲突") or []
    got = [x.get("项目") for x in items if isinstance(x, dict)]
    if sorted(got) != sorted(CONFLICT_ITEMS):
        errs.append("利益冲突 须逐项列出三项（同单位或合作、重复发表、与编委关系）")
    for x in items:
        if isinstance(x, dict) and x.get("结论") not in CONFLICT_STATUS:
            errs.append("利益冲突.结论 须是 未发现 / 有疑点 / 需编辑确认 之一")

    if not (rev.get("审稿人画像") and all(isinstance(x, dict) and _str(x.get("方向")) for x in rev["审稿人画像"])):
        errs.append("审稿人画像 须至少一位，每位要有方向")

    for i, x in enumerate(rev.get("通读") or [], 1):
        if not isinstance(x, dict):
            errs.append(f"通读 第 {i} 项格式有误")
            continue
        if x.get("检查项") not in CHECKS:
            errs.append(f"通读 第 {i} 项的检查项不在六类之内")
        if not _str(x.get("判断")):
            errs.append(f"通读 第 {i} 项的判断为空")
        bad += _quote_problems(f"通读 {i}", x.get("段落"), x.get("原文"), ms)

    rec = rev.get("建议") or {}
    if rec.get("结论") not in CONCLUSIONS:
        errs.append("建议.结论 须是 接收 / 小修 / 大修 / 拒稿 之一")
    if not _str(rec.get("依据")):
        errs.append("建议.依据 为空")
    if not _str(rev.get("给编辑")):
        errs.append("给编辑 为空")

    for i, x in enumerate(rev.get("给作者") or [], 1):
        if not isinstance(x, dict):
            errs.append(f"给作者 第 {i} 条格式有误")
            continue
        if x.get("级别") not in LEVELS:
            errs.append(f"给作者 第 {i} 条的级别须是 必改 / 建议 / 小问题 之一")
        if not _str(x.get("要点")) or not _str(x.get("理由")):
            errs.append(f"给作者 第 {i} 条缺要点或理由")
        bad += _quote_problems(f"给作者 {i}", x.get("段落"), x.get("原文"), ms)

    for i, x in enumerate(rev.get("保密项") or [], 1):
        if not isinstance(x, dict) or not _str(x.get("说明")):
            errs.append(f"保密项 第 {i} 条缺说明")
    return errs, bad


def _second_valid(ws: Path, rev: dict | None) -> set:
    first = _paras(_load(ws, "第一轮.json"))
    if first:
        return set(first)
    return set(range(1, len((rev or {}).get("给作者") or []) + 1))


def check_second(ws: Path, rv: dict, rev: dict | None) -> tuple[list[str], list[dict]]:
    errs: list[str] = []
    bad: list[dict] = []
    rev_paras = _paras(_load(ws, "修回.json"))
    valid = _second_valid(ws, rev)
    if not (rv.get("复审") or []):
        errs.append("复审 为空")
    for i, x in enumerate(rv.get("复审") or [], 1):
        if not isinstance(x, dict):
            errs.append(f"复审 第 {i} 条格式有误")
            continue
        k = x.get("编号")
        if not isinstance(k, int) or k not in valid:
            errs.append(f"复审 第 {i} 条的编号不在第一轮意见范围内")
        if x.get("状态") not in STATUS:
            errs.append(f"复审 第 {i} 条的状态不在四类之内")
        if not _str(x.get("说明")):
            errs.append(f"复审 第 {i} 条说明为空")
        if rev_paras:
            bad += _quote_problems(f"复审 {i}", x.get("修回段落"), x.get("原文"), rev_paras)
    rc = rv.get("复审建议") or {}
    if rc.get("结论") not in SECOND:
        errs.append("复审建议.结论 须是 接收 / 再小修 / 再大修 / 拒稿 之一")
    for i, x in enumerate(rv.get("新问题") or [], 1):
        if not isinstance(x, dict) or not _str(x.get("要点")):
            errs.append(f"新问题 第 {i} 条缺要点")
    return errs, bad


def cmd_check(a) -> dict:
    errs, bad = check_review(Path(a.dir))
    return {"ok": not errs and not bad, "结构错误": errs, "原文对不上": bad}


def _locate_list(items: list, paras: dict, default_key: str) -> int:
    """每条原文：不在它标的段落里、但在全文只出现在一个段落的，把段号改过去。有歧义的不动。"""
    moved = 0
    for x in items:
        if not isinstance(x, dict):
            continue
        d = x.get(default_key)
        pairs = _pairs(d, x.get("原文"))
        if not pairs:
            continue
        new = []
        for n, t in pairs:
            if n in paras and norm(t) in norm(paras[n]):
                new.append((n, t))
                continue
            homes = [k for k, v in paras.items() if norm(t) in norm(v)]
            if len(homes) == 1:
                new.append((homes[0], t))
                moved += 1
            else:
                new.append((n, t))
        x["原文"] = [{"段": n, "文": t} for n, t in new]
    return moved


def cmd_locate(a) -> dict:
    """模型常把段号数错（75 段的稿件里写成邻近的段）。原文只在全文中的一个段出现时，改成那个段。"""
    ws = Path(a.dir)
    moved = 0
    rev = _load(ws, "审阅.json")
    if rev is not None:
        ms = _paras(_load(ws, "稿件.json"))
        for key in ("通读", "给作者"):
            moved += _locate_list(rev.get(key) or [], ms, "段落")
        (ws / "审阅.json").write_text(json.dumps(rev, ensure_ascii=False, indent=1), encoding="utf-8")
    rv = _load(ws, "复审.json")
    if rv is not None:
        rp = _paras(_load(ws, "修回.json"))
        moved += _locate_list(rv.get("复审") or [], rp, "修回段落")
        (ws / "复审.json").write_text(json.dumps(rv, ensure_ascii=False, indent=1), encoding="utf-8")
    return {"改到正确段落": moved}


def cmd_prune(a) -> dict:
    ws = Path(a.dir)
    dropped: list[str] = []
    rev = _load(ws, "审阅.json")
    if rev is not None:
        dropped += _prune_first(ws, rev)
    rv = _load(ws, "复审.json")
    if rv is not None:
        dropped += _prune_second(ws, rv, rev)
    return {"删去": dropped}


def _keep_pairs(src: dict, default_para, quotes) -> list[dict]:
    """只留能在对应段落里逐字找到的原文。"""
    return [{"段": n, "文": t} for n, t in _pairs(default_para, quotes)
            if n in src and norm(t) in norm(src[n])]


def _prune_first(ws: Path, rev: dict) -> list[str]:
    ms = _paras(_load(ws, "稿件.json"))
    dropped: list[str] = []
    for x in rev.get("通读") or []:
        if isinstance(x, dict):
            x["原文"] = _keep_pairs(ms, x.get("段落"), x.get("原文"))
    keep = []
    for i, x in enumerate(rev.get("给作者") or [], 1):
        if not isinstance(x, dict) or x.get("级别") not in LEVELS or not _str(x.get("要点")) or not _str(x.get("理由")):
            dropped.append(f"给作者第{i}条")
            continue
        x["原文"] = _keep_pairs(ms, x.get("段落"), x.get("原文"))
        keep.append(x)
    rev["给作者"] = keep
    (ws / "审阅.json").write_text(json.dumps(rev, ensure_ascii=False, indent=1), encoding="utf-8")
    return dropped


def _prune_second(ws: Path, rv: dict, rev: dict | None) -> list[str]:
    rev_paras = _paras(_load(ws, "修回.json"))
    valid = _second_valid(ws, rev)
    dropped: list[str] = []
    kept = []
    for i, x in enumerate(rv.get("复审") or [], 1):
        if (not isinstance(x, dict) or x.get("状态") not in STATUS or not _str(x.get("说明"))
                or not isinstance(x.get("编号"), int) or x["编号"] not in valid):
            dropped.append(f"复审第{i}条")
            continue
        para = x.get("修回段落")
        if para is not None and para not in rev_paras:
            x["修回段落"] = para = None
        x["原文"] = _keep_pairs(rev_paras, para, x.get("原文"))
        kept.append(x)
    rv["复审"] = kept
    rv["新问题"] = [x for x in (rv.get("新问题") or []) if isinstance(x, dict) and _str(x.get("要点"))]
    (ws / "复审.json").write_text(json.dumps(rv, ensure_ascii=False, indent=1), encoding="utf-8")
    return dropped


# ---- Word ----

def _docx():
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Pt

    doc = Document()
    st = doc.styles["Normal"]
    st.font.size = Pt(10.5)
    st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "Microsoft YaHei")
    return doc, WD_ALIGN_PARAGRAPH


def _table(doc, head: list[str], rows: list[list[str]]):
    t = doc.add_table(rows=1, cols=len(head))
    t.style = "Table Grid"
    for c, h in zip(t.rows[0].cells, head):
        c.text = h
        for r in c.paragraphs[0].runs:
            r.bold = True
    for row in rows:
        cells = t.add_row().cells
        for c, v in zip(cells, row):
            c.text = v
    doc.add_paragraph()


def _meta(doc, title: str, stem: str, note: str):
    doc.add_heading(title, level=1)
    doc.add_paragraph(f"稿件：{stem}")
    doc.add_paragraph(note)


def build_initial(ws: Path, rev: dict, stem: str):
    doc, _ = _docx()
    _meta(doc, "初筛意见", stem, "仅供编辑部内部使用。结论是建议，是否送审由编辑决定。")
    init = rev["初筛"]
    doc.add_heading("一、初筛结论", level=2)
    _table(doc, ["项目", "内容"], [["刊物范围", init.get("范围", "")], ["基本门槛", init.get("门槛", "")],
                                   ["建议", init.get("结论", "")], ["理由", init.get("理由", "")]])
    doc.add_heading("二、利益冲突检查", level=2)
    _table(doc, ["检查项", "结论", "说明"], [[x["项目"], x["结论"], x.get("说明", "")] for x in rev["利益冲突"]])
    doc.add_heading("三、审稿人方向", level=2)
    _table(doc, ["方向", "需要的专长"], [[x["方向"], x.get("需要的专长", "")] for x in rev["审稿人画像"]])
    doc.add_paragraph("审稿人姓名由编辑选定，本文件不写具体人选。")
    doc.save(ws / "初筛意见.docx")


def build_report(ws: Path, rev: dict, stem: str):
    doc, _ = _docx()
    _meta(doc, "给编辑的审稿报告", stem, "仅供编辑。保密项不要转给作者。")
    rec = rev["建议"]
    doc.add_heading("一、建议", level=2)
    doc.add_paragraph(f"建议：{rec['结论']}")
    doc.add_paragraph(f"依据：{rec['依据']}")
    if rec.get("上调条件"):
        doc.add_paragraph(f"如作者能做到：{rec['上调条件']}，建议可以上调一档。")
    doc.add_heading("二、结论", level=2)
    for para in re.split(r"\n+", rev["给编辑"].strip()):
        if para.strip():
            doc.add_paragraph(para.strip())
    doc.add_heading("三、通读要点", level=2)
    _table(doc, ["检查项", "判断", "段落"], [[x["检查项"], x["判断"], f"第 {x['段落']} 段" if x.get("段落") else "—"]
                                           for x in rev.get("通读") or [] if isinstance(x, dict)])
    doc.add_heading("四、保密项（仅供编辑）", level=2)
    for x in rev.get("保密项") or []:
        doc.add_paragraph(f"{x.get('类别', '')}：{x['说明']}", style="List Bullet")
    if not rev.get("保密项"):
        doc.add_paragraph("无。")
    doc.save(ws / "给编辑的审稿报告.docx")


def build_author(ws: Path, rev: dict, stem: str):
    doc, _ = _docx()
    _meta(doc, "审稿意见", stem, "请按级别逐条修改，并在回复中逐条说明。")
    for level in LEVELS:
        group = [x for x in rev.get("给作者") or [] if x.get("级别") == level]
        if not group:
            continue
        doc.add_heading(f"{level}（{len(group)} 条）", level=2)
        for i, x in enumerate(group, 1):
            p = doc.add_paragraph()
            p.add_run(f"{level} {i}　").bold = True
            p.add_run(x["要点"])
            doc.add_paragraph(f"理由：{x['理由']}")
            if x.get("段落"):
                doc.add_paragraph(f"位置：第 {x['段落']} 段")
            for q in _quotes(x.get("原文")):
                doc.add_paragraph(q, style="Intense Quote")
    doc.save(ws / "审稿意见.docx")


def build_second(ws: Path, rv: dict, stem: str):
    doc, _ = _docx()
    _meta(doc, "复审意见", stem, "逐条核对作者的回应。状态是程序和审稿人依据修回稿给出的判断，请编辑复核。")
    first = _paras(_load(ws, "第一轮.json"))
    doc.add_heading("一、逐条状态", level=2)
    rows = []
    for x in rv.get("复审") or []:
        ref = first.get(x["编号"], "")
        rows.append([f"第 {x['编号']} 段", ref, x["状态"], x["说明"], f"第 {x['修回段落']} 段" if x.get("修回段落") else "—"])
    _table(doc, ["第一轮意见", "意见内容", "状态", "说明", "修回位置"], rows)
    doc.add_heading("二、复审建议", level=2)
    doc.add_paragraph(f"建议：{rv['复审建议']['结论']}")
    doc.add_paragraph(f"依据：{rv['复审建议']['依据']}")
    if rv.get("新问题"):
        doc.add_heading("三、修回稿中的新问题", level=2)
        for x in rv["新问题"]:
            pos = f"（第 {x['段落']} 段）" if x.get("段落") else ""
            doc.add_paragraph(x["要点"] + pos, style="List Bullet")
    doc.save(ws / "复审意见.docx")


def cmd_build(a) -> dict:
    ws = Path(a.dir)
    rev = _load(ws, "审阅.json")
    stem = a.stem or "稿件"
    files: list[str] = []
    if rev is not None:
        build_initial(ws, rev, stem)
        build_report(ws, rev, stem)
        build_author(ws, rev, stem)
        files += ["初筛意见.docx", "给编辑的审稿报告.docx", "审稿意见.docx"]
    rv = _load(ws, "复审.json")
    if rv is not None:
        build_second(ws, rv, stem)
        files.append("复审意见.docx")
    if not files:
        raise SystemExit("没有可生成的内容")
    return {"文件": files}


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(prog="editor_review")
    sub = ap.add_subparsers(dest="cmd", required=True)
    r = sub.add_parser("read")
    r.add_argument("file")
    r.add_argument("--out", required=True)
    r.add_argument("--as", dest="as_", choices=("稿件", "修回", "第一轮"), default="稿件")
    c = sub.add_parser("check")
    c.add_argument("dir")
    p = sub.add_parser("prune")
    p.add_argument("dir")
    lo = sub.add_parser("locate")
    lo.add_argument("dir")
    b = sub.add_parser("build")
    b.add_argument("dir")
    b.add_argument("--stem", default="")
    a = ap.parse_args(argv)
    fn = {"read": cmd_read, "check": cmd_check, "locate": cmd_locate, "prune": cmd_prune, "build": cmd_build}[a.cmd]
    print(json.dumps(fn(a), ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
