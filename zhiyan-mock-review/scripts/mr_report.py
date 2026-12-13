"""生成结果：模拟审稿意见.docx、修改任务表.xlsx、新意对比.md、审稿意见.txt。"""

from __future__ import annotations

import math
import re
import shutil
import time
import unicodedata
from pathlib import Path

from mr_search import LREF, ref_full, ref_short
from quote_check import canon

DOCX = "模拟审稿意见.docx"
XLSX = "修改任务表.xlsx"
NOVELTY = "新意对比.md"
TXT = "审稿意见.txt"
SEV_FILL = {"必改": "FFC7CE", "建议": "FFEB9C", "小问题": "E2EFDA"}
STATUS = "未开始,进行中,已完成,不改（写明理由）"
DISCLAIMER_ZH = "本文件是投稿前模拟审稿的结果，只用来提前发现问题，不代表真实审稿结论，也不预测能否录用。"
DISCLAIMER_EN = ("Simulated pre-submission review for self-checking only. It does not represent the journal's decision "
                 "or predict acceptance.")


def _major(o: dict) -> bool:
    return o["严重程度"] == "必改"


def collect(res, settings: dict, title: str) -> dict:
    zh = settings.get("审稿语言") == "中文"
    info = dict(res.info)
    info["题目"] = info.get("题目") or title
    info["期刊"] = info.get("期刊") or settings.get("期刊", "")
    cons_of = {}
    for k, c in enumerate(res.editor.get("共识问题", []), 1):
        for oid in c["涉及"]:
            cons_of.setdefault(oid, []).append(f"共识 {k}")
    reviewers = []
    for i, r in enumerate(res.reviewers, 1):
        ops = sorted(r["意见"], key=lambda o: (not _major(o), o["严重程度"] == "小问题"))
        reviewers.append({**r, "序号": i, "意见": ops})
    return {"zh": zh, "info": info, "reviewers": reviewers, "editor": res.editor, "checklist": res.checklist,
            "clues": res.clue_rows, "novelty": res.novelty, "cited": res.cited, "cons_of": cons_of,
            "settings": settings}


def _loc_zh(o: dict, sep: str = "；") -> str:
    parts, secs = [], set()
    for q in o["原文"]:
        s = f"第 {q['段']} 段"
        if q.get("页"):
            s += f"（PDF 第 {q['页']} 页）"
        sec = q.get("章节") or ""
        if sec and sec not in secs:
            secs.add(sec)
            s += "，" + (sec if len(sec) <= 40 else sec[:39] + "…")
        parts.append(s)
    if o["图"]:
        parts.append(o["图"])
    return sep.join(dict.fromkeys(parts))


def _loc_en(o: dict) -> str:
    secs = [q["章节"] for q in o["原文"] if q.get("章节")]
    parts = list(dict.fromkeys(secs))
    if o["图"]:
        parts.append(o["图"])
    return "; ".join(parts)


def _cite(text: str, works: dict) -> str:
    """把 L3 这类检索编号换成「作者 et al. (年份)」，给不带文献列表的输出用。"""
    return LREF.sub(lambda m: ref_short(works[m.group(0)]) if m.group(0) in works else m.group(0), text)


def _text_of(o: dict, zh: bool, works: dict) -> str:
    body = _cite(o["说明"].rstrip(), works)
    if o["建议"]:
        body = body + ("" if zh else " ") + _cite(o["建议"], works)
    quotes = [q["原文"] for q in o["原文"]][:2]
    if quotes:
        qs = ("；" if zh else "; ").join(f"「{q}」" if zh else f"\"{q}\"" for q in quotes)
        loc = _loc_zh(o) if zh else _loc_en(o)
        body += f"（原文：{qs}{'，' + loc if loc else ''}）" if zh else f" (Manuscript: {qs}{'; ' + loc if loc else ''})"
    elif o["图"]:
        body += f"（{o['图']}）" if zh else f" ({o['图']})"
    return re.sub(r"\s*\n\s*", " ", body)


# ---------- 审稿意见.txt ----------

def write_txt(out: Path, data: dict) -> Path:
    zh = data["zh"]
    info, ed = data["info"], data["editor"]
    works = {w["编号"]: w for w in data["cited"]}
    lines = []
    level = ed.get("修改程度", "")
    if zh:
        lines += [f"审稿结论：{level}（模拟审稿：{DISCLAIMER_ZH}）"]
        if info.get("题目"):
            lines.append(f"题目：{info['题目']}")
        if info.get("期刊"):
            lines.append(f"期刊：{info['期刊']}")
        lines += ["", "编辑", ""]
    else:
        lv = {"大修": "Major revision", "小修": "Minor revision"}.get(level, level)
        lines += [f"Decision: {lv} ({DISCLAIMER_EN})"]
        if info.get("题目"):
            lines.append(f"Title: {info['题目']}")
        if info.get("期刊"):
            lines.append(f"Journal: {info['期刊']}")
        lines += ["", "Editor", ""]
    for para in [p for p in re.split(r"\n\s*\n|\n", ed.get("正文", "")) if p.strip()]:
        lines += [_cite(para.strip(), works), ""]
    for r in data["reviewers"]:
        lines += [f"审稿人 {r['序号']}" if zh else f"Reviewer {r['序号']}", ""]
        if r["总体评价"]:
            lines += [r["总体评价"], ""]
        n = 0
        for major in (True, False):
            ops = [o for o in r["意见"] if _major(o) == major]
            if not ops:
                continue
            lines += [("主要问题" if major else "次要问题") if zh else ("Major comments" if major else "Minor comments"), ""]
            for o in ops:
                n += 1
                lines += [f"{n}. {_text_of(o, zh, works)}", ""]
    path = out / TXT
    path.write_text("\n".join(lines).rstrip() + "\n", encoding="utf-8")
    return path


# ---------- 新意对比.md ----------

def write_novelty(out: Path, data: dict, search: dict) -> Path:
    nv = data["novelty"]
    s = data["settings"]
    lines = ["# 新意对比", "", f"稿件：{data['info'].get('题目') or ''}", "",
             f"检索范围：{search.get('起始年份', '')} 年至今的 OpenAlex 和 Semantic Scholar（含预印本）。"
             f"检索词：{'；'.join('「' + q + '」' for q in search.get('queries', []))}。", "",
             "> 两个数据库收录有限，会漏掉部分工作（尤其是会议论文、中文期刊和刚上线的预印本）。这里的对比只是线索，"
             "投稿前请再用 Google Scholar、PubMed、知网等自己查一遍，特别是你所在小领域最近半年的工作。", "",
             "## 结论", "", nv.get("总结", ""), ""]
    if nv.get("相近工作"):
        lines += ["## 相近工作", ""]
        for x in nv["相近工作"]:
            w = x["work"]
            lines += [f"### {x['文献']}　{w['题目']}", "", ref_full(w), "",
                      f"- **已有工作做到了什么**：{x['已有工作做到了什么']}", f"- **本稿的增量**：{x['本稿的增量']}", ""]
    rest = [w for w in data["cited"] if w["编号"] not in {x["文献"] for x in nv.get("相近工作", [])}]
    if rest:
        lines += ["## 意见里还引用了", ""] + [f"- {w['编号']}　{ref_full(w)}" for w in rest] + [""]
    lines += [f"完整检索结果见「检索结果.md」。生成时间：{time.strftime('%Y-%m-%d %H:%M')}", ""]
    path = out / NOVELTY
    path.write_text("\n".join(lines), encoding="utf-8")
    return path


# ---------- Word ----------

def _set_cjk(doc):
    from docx.oxml.ns import qn
    from docx.shared import Pt

    for name in ("Normal", "Heading 1", "Heading 2", "Heading 3"):
        st = doc.styles[name]
        if name == "Normal":
            st.font.size = Pt(10.5)
            st.font.name = "Times New Roman"
        rpr = st.element.get_or_add_rPr()
        fonts = rpr.find(qn("w:rFonts"))
        if fonts is None:
            fonts = rpr.makeelement(qn("w:rFonts"), {})
            rpr.append(fonts)
        fonts.set(qn("w:eastAsia"), "宋体" if name == "Normal" else "黑体")


def _shade(cell, color: str):
    from docx.oxml.ns import qn

    tcpr = cell._tc.get_or_add_tcPr()
    shd = tcpr.makeelement(qn("w:shd"), {qn("w:val"): "clear", qn("w:color"): "auto", qn("w:fill"): color})
    tcpr.append(shd)


def _table(doc, heads, rows, widths=None, fills=None):
    from docx.shared import Cm, Pt

    t = doc.add_table(rows=1, cols=len(heads))
    t.style = "Table Grid"
    for i, h in enumerate(heads):
        c = t.rows[0].cells[i]
        c.text = ""
        run = c.paragraphs[0].add_run(h)
        run.bold = True
        run.font.size = Pt(9)
        _shade(c, "D9E2F3")
    for k, r in enumerate(rows):
        cells = t.add_row().cells
        for i, v in enumerate(r):
            cells[i].text = ""
            run = cells[i].paragraphs[0].add_run(str(v or ""))
            run.font.size = Pt(9)
            if fills and fills[k] and fills[k][0] == i:
                _shade(cells[i], fills[k][1])
    if widths:
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Cm(w)
    return t


def write_docx(out: Path, data: dict) -> Path:
    from docx import Document
    from docx.enum.text import WD_COLOR_INDEX
    from docx.shared import Pt, RGBColor

    zh = data["zh"]
    info, ed = data["info"], data["editor"]
    doc = Document()
    _set_cjk(doc)
    doc.add_heading("投稿前模拟审稿意见", level=0)
    p = doc.add_paragraph()
    r = p.add_run(DISCLAIMER_ZH + "审稿人和编辑都是模拟的；意见里的每段原文、每个数字和每篇文献都经过程序核对，"
                  "但判断是否成立仍需作者自己读一遍。")
    r.italic = True
    r.font.color.rgb = RGBColor(0x80, 0x80, 0x80)
    for k, v in (("题目", info.get("题目")), ("目标期刊", info.get("期刊")), ("稿件类型", info.get("稿件类型")),
                 ("学科", info.get("学科")), ("生成时间", time.strftime("%Y-%m-%d %H:%M"))):
        if v:
            p = doc.add_paragraph()
            p.add_run(f"{k}：").bold = True
            p.add_run(str(v))
    n_all = sum(len(r["意见"]) for r in data["reviewers"])
    n_must = sum(1 for r in data["reviewers"] for o in r["意见"] if _major(o))
    p = doc.add_paragraph()
    p.add_run("概况：").bold = True
    p.add_run(f"{len(data['reviewers'])} 位审稿人共 {n_all} 条意见，其中必改 {n_must} 条；"
              f"编辑意见：{ed.get('修改程度', '')}（指修改工作量，不是录用预测）。修改任务逐条列在「修改任务表.xlsx」。")

    doc.add_heading("编辑信" if zh else "Editor's letter", level=1)
    for para in [x for x in re.split(r"\n+", ed.get("正文", "")) if x.strip()]:
        doc.add_paragraph(para.strip())
    if ed.get("共识问题"):
        doc.add_heading("多位审稿人共同提出的问题", level=2)
        for k, c in enumerate(ed["共识问题"], 1):
            p = doc.add_paragraph()
            p.add_run(f"{k}. {c['标题']}").bold = True
            doc.add_paragraph(c["说明"])
            p = doc.add_paragraph()
            run = p.add_run("涉及意见：" + "、".join(c["涉及"]))
            run.font.size = Pt(9)
            run.font.color.rgb = RGBColor(0x60, 0x60, 0x60)

    for r in data["reviewers"]:
        doc.add_heading(f"审稿人 {r['序号']}（{r['方向']}）" if zh else f"Reviewer {r['序号']} ({r['方向']})", level=1)
        if r["关注"]:
            p = doc.add_paragraph()
            run = p.add_run(f"侧重：{r['关注']}")
            run.font.color.rgb = RGBColor(0x60, 0x60, 0x60)
        if r["总体评价"]:
            doc.add_paragraph(r["总体评价"])
        n = 0
        for major in (True, False):
            ops = [o for o in r["意见"] if _major(o) == major]
            if not ops:
                continue
            doc.add_heading(("主要问题" if major else "次要问题") if zh else ("Major comments" if major else "Minor comments"),
                            level=2)
            for o in ops:
                n += 1
                p = doc.add_paragraph()
                p.add_run(f"{n}. {o['要点']}").bold = True
                p.add_run(f"　[{o['编号']}]").font.color.rgb = RGBColor(0x80, 0x80, 0x80)
                doc.add_paragraph(o["说明"])
                if o["建议"]:
                    p = doc.add_paragraph()
                    p.add_run("建议：" if zh else "Suggestion: ").bold = True
                    p.add_run(o["建议"])
                for q in o["原文"]:
                    p = doc.add_paragraph(style="Quote") if "Quote" in [s.name for s in doc.styles] else doc.add_paragraph()
                    run = p.add_run(f"第 {q['段']} 段" + (f"（{q['章节']}）" if q.get("章节") else "") + "：")
                    run.font.size = Pt(9)
                    run = p.add_run(q["原文"])
                    run.italic = True
                    run.font.size = Pt(9.5)
                meta = [o["严重程度"], o["工作类型"]]
                if o["图"]:
                    meta.append(o["图"])
                if o["线索"]:
                    meta.append("一致性线索 " + "、".join(o["线索"]))
                if o["文献"]:
                    ws = {w["编号"]: w for w in data["cited"]}
                    meta.append("文献 " + "；".join(f"{x} {ref_short(ws[x])}" for x in o["文献"] if x in ws))
                if o["编号"] in data["cons_of"]:
                    meta.append("、".join(data["cons_of"][o["编号"]]))
                p = doc.add_paragraph()
                run = p.add_run(" · ".join(meta))
                run.font.size = Pt(9)
                run.font.color.rgb = RGBColor(0x60, 0x60, 0x60)
                if o["严重程度"] == "必改":
                    run.font.highlight_color = WD_COLOR_INDEX.YELLOW

    doc.add_heading("附：审稿过程记录", level=1)
    doc.add_heading("必查清单", level=2)
    _table(doc, ["项目", "结论", "意见", "依据"],
           [[c["项目"], c["结论"], "、".join(c["意见"]), c["依据"]] for c in data["checklist"]], [4, 2, 2.5, 8])
    if data["clues"]:
        doc.add_heading("一致性线索处理", level=2)
        doc.add_paragraph("程序扫出的内部不一致线索，逐条核实后的结论。")
        _table(doc, ["编号", "类型", "线索", "结论", "去向或理由"],
               [[c["编号"], c["类型"], c["摘要"][:200], c["结论"], c["去向"] if c["结论"] == "采纳" else c["理由"]]
                for c in data["clues"]], [1.2, 2, 7, 1.3, 5],
               [(3, "FFC7CE") if c["结论"] == "采纳" else None for c in data["clues"]])
    doc.add_heading("新意检索", level=2)
    doc.add_paragraph(data["novelty"].get("总结", ""))
    if data["cited"]:
        doc.add_heading("引用的检索文献", level=2)
        for w in data["cited"]:
            doc.add_paragraph(f"{w['编号']}　{ref_full(w)}")
    path = out / DOCX
    doc.save(str(path))
    return path


# ---------- Excel ----------

def _lines(s: str, col_width: float) -> int:
    n = 0
    for line in str(s).split("\n"):
        w = sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in line)
        n += max(1, math.ceil(w / max(8, col_width)))
    return n


def _read_manual(path: Path) -> dict:
    from openpyxl import load_workbook

    out = {}
    try:
        wb = load_workbook(path, read_only=True)
    except Exception:
        return out
    try:
        if "修改任务" in wb.sheetnames:
            rows = list(wb["修改任务"].iter_rows(values_only=True))
            h = [str(x or "") for x in rows[0]] if rows else []
            for r in rows[1:]:
                d = dict(zip(h, r))
                key = canon(str(d.get("要点") or ""))[:40]
                vals = {k: d.get(k) or "" for k in ("状态", "负责人", "备注")}
                if key and any(vals.values()):
                    out[key] = vals
    finally:
        wb.close()
    return out


def write_excel(out: Path, data: dict) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation

    path = out / XLSX
    manual = {}
    if path.exists():
        manual = _read_manual(path)
        bak = out / ".cache" / "旧版"
        bak.mkdir(parents=True, exist_ok=True)
        shutil.copy2(path, bak / f"修改任务表_{time.strftime('%Y%m%d_%H%M%S')}.xlsx")
    wb = Workbook()
    head_font, head_fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1B5C95")
    wrap = Alignment(wrap_text=True, vertical="top")

    def header(ws, heads, widths):
        ws.append(heads)
        for c in ws[1]:
            c.font, c.fill = head_font, head_fill
            c.alignment = Alignment(vertical="center", wrap_text=True)
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.row_dimensions[1].height = 30
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_title_rows = "1:1"

    def put(ws, vals, widths):
        ws.append(vals)
        row = ws.max_row
        for c in ws[row]:
            c.alignment = wrap
        h = max(_lines(str(v or ""), w) for v, w in zip(vals, widths)) * 15.5 + 4
        ws.row_dimensions[row].height = min(409, max(18, h))
        return row

    ws = wb.active
    ws.title = "修改任务"
    heads = ["编号", "审稿人", "要点", "严重程度", "工作类型", "重投前必须完成", "位置", "稿件原文", "建议怎么改", "共识问题",
             "状态", "负责人", "备注"]
    widths = [8, 16, 36, 9, 11, 10, 22, 44, 50, 10, 12, 10, 24]
    header(ws, heads, widths)
    order = {"必改": 0, "建议": 1, "小问题": 2}
    rows = sorted(((r, o) for r in data["reviewers"] for o in r["意见"]),
                  key=lambda x: (order.get(x[1]["严重程度"], 3), x[0]["序号"]))
    works = {w["编号"]: w for w in data["cited"]}
    for r, o in rows:
        m = manual.get(canon(o["要点"])[:40], {})
        row = put(ws, [o["编号"], f"审稿人 {r['序号']}（{r['方向']}）", o["要点"], o["严重程度"], o["工作类型"],
                       "是" if _major(o) else "否", _loc_zh(o, "\n"), "\n".join(f"「{q['原文']}」" for q in o["原文"]),
                       _cite(o["建议"], works), "、".join(data["cons_of"].get(o["编号"], [])),
                       m.get("状态") or "未开始", m.get("负责人", ""), m.get("备注", "")], widths)
        ws.cell(row, 4).fill = PatternFill("solid", fgColor=SEV_FILL.get(o["严重程度"], "FFFFFF"))
    if ws.max_row >= 2:
        dv = DataValidation(type="list", formula1=f'"{STATUS}"', allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"K2:K{ws.max_row}")
    ws.freeze_panes = "D2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(heads))}{ws.max_row}"

    ws2 = wb.create_sheet("一致性线索")
    h2, w2 = ["编号", "类型", "线索", "结论", "写进了哪条意见", "排除理由"], [7, 12, 70, 8, 14, 50]
    header(ws2, h2, w2)
    for c in data["clues"]:
        row = put(ws2, [c["编号"], c["类型"], c["摘要"], c["结论"], c["去向"], c["理由"] if c["结论"] == "排除" else ""], w2)
        if c["结论"] == "采纳":
            ws2.cell(row, 4).fill = PatternFill("solid", fgColor="FFC7CE")

    ws3 = wb.create_sheet("必查清单")
    h3, w3 = ["项目", "结论", "相关意见", "依据"], [30, 12, 16, 80]
    header(ws3, h3, w3)
    for c in data["checklist"]:
        put(ws3, [c["项目"], c["结论"], "、".join(c["意见"]), c["依据"]], w3)

    ws4 = wb.create_sheet("说明")
    ws4.column_dimensions["A"].width = 110
    ws4.page_setup.orientation = "landscape"
    ws4.page_setup.fitToWidth, ws4.page_setup.fitToHeight = 1, 0
    ws4.sheet_properties.pageSetUpPr.fitToPage = True
    n_must = sum(1 for _, o in rows if _major(o))
    work = {}
    for _, o in rows:
        work[o["工作类型"]] = work.get(o["工作类型"], 0) + 1
    lines = [("修改任务表 · 使用说明", True), (DISCLAIMER_ZH, False),
             (f"稿件：{data['info'].get('题目') or ''}", False),
             (f"共 {len(rows)} 条意见，必改 {n_must} 条；工作类型：" + "、".join(f"{k} {v} 条" for k, v in work.items()), False),
             (f"生成时间：{time.strftime('%Y-%m-%d %H:%M')}", False), ("", False),
             ("「修改任务」：每条意见一行，按严重程度排序。「重投前必须完成」为「是」的是必改项，投稿前都要处理。"
              "「状态」「负责人」「备注」由你填，用来跟踪修改进度；重新生成时会保留。", False),
             ("「一致性线索」：程序扫出的稿件内部不一致，以及核实后的结论（采纳的已写进意见，排除的写了理由）。", False),
             ("「必查清单」：每位审稿人都要过的检查项和结论。", False), ("", False),
             ("意见里引用的稿件原文都经程序逐字核对，数字都能在稿件里找到，文献都来自检索结果。"
              "但意见是否成立、改法是否合适，需要你和导师判断。", False),
             ("想演练回复：把「审稿意见.txt」和稿件交给「审稿意见处理」技能。", False)]
    for text, bold in lines:
        ws4.append([text])
        c = ws4.cell(ws4.max_row, 1)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        if bold:
            c.font = Font(bold=True, size=12)
    wb.move_sheet("说明", offset=-(len(wb.sheetnames) - 1))
    wb.active = 1
    wb.save(path)
    return path
