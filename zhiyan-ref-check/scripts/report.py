"""输出：核验报告 Excel、格式化后的文献表 Word、核验摘要 Markdown、核验数据 JSON。"""

from __future__ import annotations

import json
import urllib.parse
from dataclasses import asdict
from datetime import date
from pathlib import Path

from crosscheck import MISSING, ORDER, UNCITED, Finding
from formatters import apa, gbt, lint_raw, markdown, plain, sort_key_apa
from lookup import BAD_ID, MANUAL, MISMATCH, NET_FAIL, NOT_FOUND, VERIFIED, Result

FILL = {VERIFIED: "C6EFCE", MISMATCH: "FFEB9C", MANUAL: "DDEBF7", NOT_FOUND: "F8CBAD", BAD_ID: "FFC7CE",
        NET_FAIL: "D9D9D9"}
ORDER_OF = [BAD_ID, NOT_FOUND, MISMATCH, MANUAL, NET_FAIL, VERIFIED]

VERDICT_HELP = {
    VERIFIED: "在学术数据库里找到了这篇文献，题名、作者、年份都对得上",
    MISMATCH: "找到了这篇文献，但年份、作者、卷号、页码或题名有出入，请按「说明」一栏逐项改正",
    NOT_FOUND: "几个数据库都没找到。查不到不等于是假的（不少书籍、报告、会议论文没有被收录），请人工检索；人工也查不到的，不要引用",
    MANUAL: "中文文献，国际数据库收录有限，请点「核对链接」到知网检索确认",
    BAD_ID: "条目里写的 DOI 或 arXiv 号不存在，或对应的是另一篇文章，可能写错或是编造的",
    NET_FAIL: "网络问题导致本条没查完，重新运行一次即可",
}


def check_link(r: Result) -> str:
    rec = r.record or {}
    if rec.get("doi"):
        return f"https://doi.org/{rec['doi']}"
    if rec.get("arxiv"):
        return f"https://arxiv.org/abs/{rec['arxiv']}"
    if rec.get("url"):
        return rec["url"]
    q = urllib.parse.quote(r.entry.title_guess or r.entry.raw[:120])
    if r.entry.is_cjk:
        return f"https://kns.cnki.net/kns8s/defaultresult/index?kw={q}"
    return f"https://xueshu.baidu.com/s?wd={q}"


def formatted(r: Result, style: str, upper: bool, today: date) -> tuple[list, str]:
    """返回 (片段, 排版依据)。"""
    use_db = r.fmt_ok and r.record and r.record.get("authors") and r.verdict in (VERIFIED, MISMATCH)
    if use_db:
        segs = gbt(r.record, r.entry.kind, upper, today) if style == "gbt" else apa(r.record, r.entry.kind)
        return segs, ("数据库记录（已按数据库改正）" if r.verdict == MISMATCH else "数据库记录")
    return [(r.entry.raw, False)], "保留原文（未能用数据库记录排版，请人工调整格式）"


# ---------- Excel ----------


def write_excel(path: Path, results: list[Result], findings: list[Finding], has_body: bool,
                upper: bool, today: date) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    head_font = Font(bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", fgColor="1B5C95")
    wrap = Alignment(wrap_text=True, vertical="top")

    def sheet(ws, headers, widths, rows, fills=None):
        ws.append(headers)
        for c in ws[1]:
            c.font, c.fill, c.alignment = head_font, head_fill, Alignment(vertical="center", wrap_text=True)
        for i, row in enumerate(rows):
            ws.append(row)
            for c in ws[ws.max_row]:
                c.alignment = wrap
            if fills and fills[i]:
                for c in ws[ws.max_row]:
                    c.fill = PatternFill("solid", fgColor=fills[i])
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "B2"
        if rows:
            ws.auto_filter.ref = ws.dimensions

    ws = wb.active
    ws.title = "核验结果"
    rows, fills = [], []
    for r in results:
        rec = r.record or {}
        ident = rec.get("doi") or (f"arXiv:{rec['arxiv']}" if rec.get("arxiv") else "")
        rows.append([
            r.entry.label, r.entry.raw, r.verdict, "\n".join(r.notes), rec.get("title", ""),
            "、".join(a["name"] for a in rec.get("authors", [])[:3]) + (" 等" if len(rec.get("authors", [])) > 3 else ""),
            rec.get("year") or "", rec.get("container") or rec.get("publisher") or "", ident,
            rec.get("source", ""), r.score if rec else "", check_link(r), "",
        ])
        fills.append(None)
    sheet(ws, ["序号", "原条目", "核验结论", "说明", "数据库题名", "数据库作者", "数据库年份", "期刊/会议/出版社",
               "DOI / arXiv", "数据来源", "题名匹配度", "核对链接", "人工核对结果（请填写）"],
          [6, 60, 12, 48, 44, 26, 9, 30, 26, 14, 9, 34, 22], rows, fills)
    for i, r in enumerate(results, start=2):
        ws.cell(i, 3).fill = PatternFill("solid", fgColor=FILL[r.verdict])
        ws.cell(i, 3).font = Font(bold=True)
        link = ws.cell(i, 12)
        link.hyperlink, link.font = link.value, Font(color="0563C1", underline="single")

    ws2 = wb.create_sheet("引注对应")
    if has_body:
        rows2 = [[f.kind, f.cite, f.where, f.context, f.advice] for f in findings] or [["未发现问题", "", "", "", ""]]
    else:
        rows2 = [["未检查", "", "", "输入里只有文献列表，没有正文，因此不做引注对应检查", "上传完整论文（Word 或 Markdown）即可检查"]]
    sheet(ws2, ["问题类型", "引注", "位置", "上下文", "建议"], [22, 26, 10, 60, 50], rows2,
          [{MISSING: "FFC7CE", UNCITED: "FFEB9C", ORDER: "DDEBF7"}.get(r[0]) for r in rows2])

    ws3 = wb.create_sheet("格式化结果")
    rows3, fills3 = [], []
    for r in results:
        g, basis = formatted(r, "gbt", upper, today)
        a, _ = formatted(r, "apa", upper, today)
        lint = [] if basis.startswith("数据库") else lint_raw(r.entry.raw, "gbt")
        rows3.append([r.entry.label, f"[{r.entry.label}] {plain(g)}", plain(a), basis, "；".join(lint)])
        fills3.append(None if basis.startswith("数据库") else "FFF2CC")
    sheet(ws3, ["序号", "GB/T 7714-2015", "APA 7", "排版依据", "原文格式问题"], [6, 70, 70, 26, 34], rows3, fills3)

    ws4 = wb.create_sheet("使用说明")
    notes = [
        ["核验结论", "含义"],
        *[[k, VERDICT_HELP[k]] for k in ORDER_OF],
        ["", ""],
        ["数据从哪来", "Crossref、DataCite（arXiv 预印本）、OpenAlex，以及 Semantic Scholar（网络允许时）。核验时间："
                     + today.isoformat()],
        ["查不到不等于假", "部分书籍、技术报告、会议论文、中文文献没有被这些数据库收录。请点「核对链接」人工检索，"
                     "并把结果填在「人工核对结果」一栏；人工也查不到的，不要引用"],
        ["中文文献", "知网没有公开接口，中文文献只做格式检查，请到知网、万方人工核对"],
        ["格式化结果", "能用数据库记录排版的，按数据库信息排版（「信息不符」的条目已按数据库改正）；其余保留原文并标黄，"
                    "请人工调整。APA 要求文章题名只首字母大写，本工具保留数据库原有大小写，请按需调整"],
        ["预印本引用日期", "GB/T 7714 中 [EB/OL] 条目的引用日期默认填核验当天，可改成你实际查阅的日期"],
        ["原文件", "本工具不修改你的原文件，所有结果都写在本文件夹里"],
    ]
    for row in notes:
        ws4.append(row)
    ws4["A1"].font = ws4["B1"].font = Font(bold=True)
    for i, k in enumerate(ORDER_OF, start=2):
        ws4.cell(i, 1).fill = PatternFill("solid", fgColor=FILL[k])
    ws4.column_dimensions["A"].width = 18
    ws4.column_dimensions["B"].width = 110
    for row in ws4.iter_rows():
        for c in row:
            c.alignment = wrap
    wb.save(path)


# ---------- Word ----------


def write_docx(path: Path, results: list[Result], style: str, upper: bool, today: date) -> None:
    from docx import Document
    from docx.enum.text import WD_COLOR_INDEX
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt

    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(10.5)
    normal.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")

    items = []
    for r in results:
        segs, basis = formatted(r, style, upper, today)
        items.append((r, segs, basis))
    if style == "apa":
        items.sort(key=lambda x: sort_key_apa(x[0].record if x[2].startswith("数据库") else None, x[0].entry.raw))

    h = doc.add_paragraph()
    run = h.add_run("参考文献" if style == "gbt" else "References")
    run.bold, run.font.size = True, Pt(14)
    run.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "黑体")

    for r, segs, basis in items:
        p = doc.add_paragraph()
        fmt = p.paragraph_format
        fmt.space_after = Pt(3)
        fmt.line_spacing = 1.25
        if style == "gbt":
            fmt.left_indent, fmt.first_line_indent = Cm(0.9), Cm(-0.9)
            p.add_run(f"[{r.entry.label}]\t")
            fmt.tab_stops.add_tab_stop(Cm(0.9))
        else:
            fmt.left_indent, fmt.first_line_indent = Cm(1.27), Cm(-1.27)
        for text, italic in segs:
            run = p.add_run(text)
            run.italic = italic
            if not basis.startswith("数据库"):
                run.font.highlight_color = WD_COLOR_INDEX.YELLOW

    note = doc.add_paragraph()
    note.paragraph_format.space_before = Pt(12)
    run = note.add_run("说明：标黄的条目未能用数据库记录自动排版，保留了原文，请人工调整格式；"
                       "其余条目按 Crossref 等数据库记录排版。详见同目录下的「核验报告.xlsx」。")
    run.font.size = Pt(9)
    doc.save(path)


# ---------- 摘要 ----------


def summary_md(src_name: str, results: list[Result], findings: list[Finding], has_body: bool, today: date) -> str:
    counts = {k: sum(1 for r in results if r.verdict == k) for k in ORDER_OF}
    lines = [f"# 参考文献核验摘要：{src_name}", "", f"核验日期：{today.isoformat()}　共 {len(results)} 条", "",
             "| 结论 | 条数 | 含义 |", "|---|---|---|"]
    for k in ORDER_OF:
        if counts[k]:
            lines.append(f"| {k} | {counts[k]} | {VERDICT_HELP[k]} |")
    problems = [r for r in results if r.verdict != VERIFIED]
    if problems:
        lines += ["", "## 需要处理的条目", ""]
        for k in ORDER_OF[:-1]:
            for r in (x for x in problems if x.verdict == k):
                lines.append(f"- **[{r.entry.label}] {k}**：{r.entry.raw[:80]}{'…' if len(r.entry.raw) > 80 else ''}")
                for n in r.notes:
                    lines.append(f"  - {n}")
    tips = [r for r in results if r.verdict == VERIFIED and r.notes]
    if tips:
        lines += ["", "## 已核实，但有提示", ""]
        for r in tips:
            lines.append(f"- [{r.entry.label}] " + "；".join(r.notes))
    lines += ["", "## 正文引注与文献表对应", ""]
    if not has_body:
        lines.append("输入里只有文献列表，没有正文，未做此项检查。")
    elif not findings:
        lines.append("未发现问题：正文引用的文献都在文献表里，文献表里的文献正文都引用了。")
    else:
        for kind in (MISSING, UNCITED, ORDER):
            fs = [f for f in findings if f.kind == kind]
            if fs:
                lines.append(f"**{kind}（{len(fs)} 处）**" if kind != ORDER else f"**{kind}**")
                lines += [f"- {f.cite}　{f.where}　{f.context}" for f in fs]
                lines.append("")
    lines += ["", "---", "查不到不等于是假的：部分书籍、报告、会议论文和中文文献没有被国际数据库收录，请人工检索核对；"
              "人工也查不到的，不要引用。本工具不修改原文件。"]
    return "\n".join(lines) + "\n"


def write_json(path: Path, results: list[Result], findings: list[Finding]) -> None:
    data = {
        "results": [{"label": r.entry.label, "raw": r.entry.raw, "kind": r.entry.kind, "verdict": r.verdict,
                     "notes": r.notes, "score": r.score, "record": r.record, "published": r.published,
                     "formatted_from_database": bool(r.fmt_ok)} for r in results],
        "crosscheck": [asdict(f) for f in findings],
    }
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def write_all(out: Path, src_name: str, results: list[Result], findings: list[Finding], has_body: bool,
              styles: list[str], upper: bool) -> list[Path]:
    today = date.today()
    files = [out / "核验报告.xlsx"]
    write_excel(files[0], results, findings, has_body, upper, today)
    for st in styles:
        f = out / ("参考文献_GBT7714.docx" if st == "gbt" else "参考文献_APA7.docx")
        write_docx(f, results, st, upper, today)
        files.append(f)
    f = out / "核验摘要.md"
    f.write_text(summary_md(src_name, results, findings, has_body, today), encoding="utf-8")
    files.append(f)
    write_json(out / "核验数据.json", results, findings)
    return files


__all__ = ["write_all", "VERDICT_HELP", "ORDER_OF", "markdown"]
