"""生成结果：检索结果.md、模拟评审意见.docx、修改清单.xlsx、新意对比.md、评审意见.txt。
申请人姓名、单位、成员、导师只用于本机匿名检查，不写进任何结果文件。"""

from __future__ import annotations

import math
import re
import shutil
import time
import unicodedata
from pathlib import Path

from mr_search import LREF
import ns_import
from ns_import import project_short, render_search, work_full, work_short  # noqa: F401
from ns_check import PREF
from quote_check import canon

DOCX = "模拟评审意见.docx"
XLSX = "修改清单.xlsx"
NOVELTY = "新意对比.md"
TXT = "评审意见.txt"
SEV_FILL = {"必改": "FFC7CE", "建议": "FFEB9C", "小问题": "E2EFDA", "必须改": "FFC7CE", "请确认": "FFEB9C"}
STATUS = "未开始,进行中,已完成,不改（写明理由）"
DISCLAIMER = ("本文件是课题论证活页提交前的模拟评审，只用来提前发现问题，不代表真实评审意见，也不预测能否立项。"
              "专家是模拟的，意见是否成立、怎么改，请申请人自己判断；活页和申请书由申请人本人撰写。")
INFO_KEYS = ("课题名称", "项目类别", "研究类型", "学科")


def _major(o: dict) -> bool:
    return o["严重程度"] == "必改"


# ---------- 汇总 ----------

def collect(res, settings: dict, title: str, ctx) -> dict:
    info = {k: res.info.get(k) or settings.get(k) or "" for k in INFO_KEYS}
    info["课题名称"] = info["课题名称"] or title
    cons_of = {}
    for k, c in enumerate(res.summary.get("共识问题", []), 1):
        for oid in c["涉及"]:
            cons_of.setdefault(oid, []).append(f"共识 {k}")
    experts = []
    for i, r in enumerate(res.experts, 1):
        ops = sorted(r["意见"], key=lambda o: (not _major(o), o["严重程度"] == "小问题"))
        experts.append({**r, "序号": i, "意见": ops})
    sheet = ctx.sheet
    return {"info": info, "experts": experts, "summary": res.summary, "checklist": res.checklist,
            "novelty": res.novelty, "cited": res.cited, "projects": res.projects, "fmt": res.fmt,
            "cons_of": cons_of, "first": list(res.summary.get("优先修改", [])),
            "sheet": {"字数": sheet.total, "参考文献": sheet.refs,
                      "部分": {k: v["字数"] for k, v in sheet.parts.items()}}}


def item_title(data: dict, oid: str) -> str:
    for r in data["experts"]:
        for o in r["意见"]:
            if o["编号"] == oid:
                return o["要点"]
    f = next((f for f in data["fmt"] if f["编号"] == oid), None)
    return f"【活页格式·{f['类别']}】{f['说明']}" if f else oid


def _loc(o: dict, sep: str = "；") -> str:
    parts = []
    for q in o["原文"]:
        s = f"第 {q['段']} 段"
        if q.get("部分"):
            s += f"（{q['部分']}）"
        if q.get("页"):
            s += f"，PDF 第 {q['页']} 页"
        parts.append(s)
    return sep.join(dict.fromkeys(parts))


_CJK_EDGE = re.compile(r"[㐀-鿿，。；：、！？（）「」《》“”]")


def _sub_ids(rx: re.Pattern, text: str, table: dict, fmt) -> str:
    """把编号换成可读引用；编号两边是中文时，原来为隔开编号留的空格一并去掉。"""
    out, pos = [], 0
    for m in rx.finditer(text):
        if m.group(0) not in table:
            continue
        a, b = m.start(), m.end()
        if a > 0 and text[a - 1] == " " and (a < 2 or _CJK_EDGE.match(text[a - 2])):
            a -= 1
        if b < len(text) and text[b] == " " and (b + 1 >= len(text) or _CJK_EDGE.match(text[b + 1])):
            b += 1
        out += [text[pos:a], fmt(table[m.group(0)])]
        pos = b
    return "".join(out) + text[pos:]


def _cite(text: str, data: dict) -> str:
    works = {w["编号"]: w for w in data["cited"]}
    projs = {p["编号"]: p for p in data["projects"]}
    text = _sub_ids(LREF, text, works, work_short)
    return _sub_ids(PREF, text, projs, lambda p: "同类项目" + project_short(p))


# ---------- 评审意见.txt ----------

def write_txt(out: Path, data: dict) -> Path:
    info, sm = data["info"], data["summary"]
    lines = [f"模拟评审意见（{DISCLAIMER}）"]
    for k in INFO_KEYS:
        if info.get(k):
            lines.append(f"{k}：{info[k]}")
    lines += ["", "综合意见", ""]
    for para in [p for p in re.split(r"\n+", sm.get("正文", "")) if p.strip()]:
        lines += [_cite(para.strip(), data), ""]
    if data["first"]:
        lines += ["提交前优先修改", ""]
        lines += [f"{k}. {item_title(data, oid)}" for k, oid in enumerate(data["first"], 1)] + [""]
    for r in data["experts"]:
        lines += [f"评审专家 {r['序号']}（{r['方向']}）", ""]
        if r["总体评价"]:
            lines += [r["总体评价"], ""]
        n = 0
        for major in (True, False):
            ops = [o for o in r["意见"] if _major(o) == major]
            if not ops:
                continue
            lines += ["主要问题和建议" if major else "其他意见", ""]
            for o in ops:
                n += 1
                body = f"{o['要点']}。{_cite(o['说明'], data)}"
                if o["建议"]:
                    body += f"建议：{_cite(o['建议'], data)}"
                if o["原文"]:
                    body += "（原文：" + "；".join(f"「{q['原文']}」，{_loc({'原文': [q]})}" for q in o["原文"]) + "）"
                lines += [f"{n}. " + re.sub(r"\s*\n\s*", " ", body), ""]
    must = [f for f in data["fmt"] if f["级别"] == "必须改"]
    if must:
        lines += ["活页格式检查（必须改）", ""] + [f"{f['编号']}【{f['类别']}】{f['说明']}" for f in must] + [""]
    path = out / TXT
    path.write_text("\n".join(lines).rstrip() + "\n", encoding="utf-8")
    return path


# ---------- 新意对比.md ----------

def write_novelty(out: Path, data: dict, search: dict) -> Path:
    nv = data["novelty"]
    imports = search.get("imports", [])
    src = []
    if any(x["类型"] == "文献" for x in imports):
        src.append("知网导出的文献（" + "、".join(f"「{x['文件']}」" for x in imports if x["类型"] == "文献") + "）")
    if any(x["类型"] == "项目" for x in imports):
        src.append("国家社科基金项目数据库的同类项目清单")
    if search.get("queries"):
        src.append(f"{search.get('起始年份', '')} 年至今的 OpenAlex 和 Semantic Scholar（检索词："
                   + "；".join("「" + q + "」" for q in search["queries"]) + "）")
    lines = ["# 新意对比", "", f"课题名称：{data['info'].get('课题名称') or ''}", "",
             "对比依据：" + ("；".join(src) if src else "（没有）") + "。", "",
             "> 对比只覆盖导入和检索到的范围：知网导出的是申请人自己勾选的文献，同类项目清单取决于查询用的关键词。"
             "这里的结论只是线索，提到的文献请读原文核实后再决定是否引用。文中的 L、P 编号见下面各节和「检索结果.md」。", "",
             "## 结论", "", nv.get("总结", ""), ""]
    if nv.get("同类项目"):
        lines += ["## 已立项的同类项目", ""]
        for x in nv["同类项目"]:
            p = x["project"]
            lines += [f"### {ns_import.project_line(p)}", "",
                      f"- **已立项项目关注什么**：{x['已立项项目关注什么']}",
                      f"- **本课题的区别**：{x['本课题的区别']}", ""]
    if nv.get("相近文献"):
        lines += ["## 相近研究", ""]
        for x in nv["相近文献"]:
            w = x["work"]
            lines += [f"### {x['文献']}　{w['题目']}", "", work_full(w), "",
                      f"- **已有研究做到了什么**：{x['已有研究做到了什么']}",
                      f"- **本课题的增量**：{x['本课题的增量']}", ""]
    shown = {x["文献"] for x in nv.get("相近文献", [])}
    rest = [w for w in data["cited"] if w["编号"] not in shown]
    if rest:
        lines += ["## 意见里还提到了", ""] + [f"- {w['编号']}　{work_full(w)}" for w in rest] + [""]
    shown_p = {x["项目"] for x in nv.get("同类项目", [])}
    rest_p = [p for p in data["projects"] if p["编号"] not in shown_p]
    if rest_p:
        lines += ["## 意见里还提到的同类项目", ""] + [f"- {ns_import.project_line(p)}" for p in rest_p] + [""]
    lines += [f"完整的导入和检索结果见「检索结果.md」。生成时间：{time.strftime('%Y-%m-%d %H:%M')}", ""]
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
    tcpr.append(tcpr.makeelement(qn("w:shd"), {qn("w:val"): "clear", qn("w:color"): "auto", qn("w:fill"): color}))


def _table(doc, heads, rows, widths):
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
    for r in rows:
        cells = t.add_row().cells
        for i, v in enumerate(r):
            cells[i].text = ""
            cells[i].paragraphs[0].add_run(str(v or "")).font.size = Pt(9)
    for row in t.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = Cm(w)
    return t


def write_docx(out: Path, data: dict) -> Path:
    from docx import Document
    from docx.enum.text import WD_COLOR_INDEX
    from docx.shared import Pt, RGBColor

    info, sm = data["info"], data["summary"]
    works = {w["编号"]: w for w in data["cited"]}
    projs = {p["编号"]: p for p in data["projects"]}
    doc = Document()
    _set_cjk(doc)
    doc.add_heading("课题论证活页模拟评审意见", level=0)
    p = doc.add_paragraph()
    r = p.add_run(DISCLAIMER + "意见里引用的活页原文、数字、文献和同类项目都经过程序核对。")
    r.italic = True
    r.font.color.rgb = RGBColor(0x80, 0x80, 0x80)
    for k in INFO_KEYS:
        if info.get(k):
            p = doc.add_paragraph()
            p.add_run(f"{k}：").bold = True
            p.add_run(str(info[k]))
    n_all = sum(len(r["意见"]) for r in data["experts"])
    n_must = sum(1 for r in data["experts"] for o in r["意见"] if _major(o))
    n_fmt = sum(1 for f in data["fmt"] if f["级别"] == "必须改")
    p = doc.add_paragraph()
    p.add_run("概况：").bold = True
    p.add_run(f"{len(data['experts'])} 位专家共 {n_all} 条意见，其中必改 {n_must} 条；活页格式检查必须改 {n_fmt} 条。"
              f"论证约 {data['sheet']['字数']} 字。修改任务逐条列在「修改清单.xlsx」。")

    doc.add_heading("综合意见", level=1)
    for para in [x for x in re.split(r"\n+", sm.get("正文", "")) if x.strip()]:
        doc.add_paragraph(_cite(para.strip(), data))
    if data["first"]:
        doc.add_heading("提交前优先修改", level=2)
        for oid in data["first"]:
            doc.add_paragraph(f"{oid}　{item_title(data, oid)}", style="List Number")
    if sm.get("共识问题"):
        doc.add_heading("多位专家共同提出的问题", level=2)
        for k, c in enumerate(sm["共识问题"], 1):
            doc.add_paragraph().add_run(f"{k}. {c['标题']}").bold = True
            doc.add_paragraph(_cite(c["说明"], data))
            run = doc.add_paragraph().add_run("涉及意见：" + "、".join(c["涉及"]))
            run.font.size = Pt(9)
            run.font.color.rgb = RGBColor(0x60, 0x60, 0x60)

    must = [f for f in data["fmt"] if f["级别"] == "必须改"]
    if must:
        doc.add_heading("活页格式检查：必须改", level=1)
        doc.add_paragraph("以下是程序按申报公告和活页说明查出的硬性问题（字数、六部分、课题名称、匿名），"
                          "不改可能在形式审查或匿名评审中出问题。全部检查结果见「活页格式检查.md」。")
        for f in must:
            doc.add_paragraph(f"{f['编号']}【{f['类别']}】{f['说明']}", style="List Bullet")

    for r in data["experts"]:
        doc.add_heading(f"评审专家 {r['序号']}（{r['方向']}）", level=1)
        run = doc.add_paragraph().add_run(f"角色：{r['角色']}")
        run.font.color.rgb = RGBColor(0x60, 0x60, 0x60)
        if r["总体评价"]:
            doc.add_paragraph(r["总体评价"])
        n = 0
        for major in (True, False):
            ops = [o for o in r["意见"] if _major(o) == major]
            if not ops:
                continue
            doc.add_heading("主要问题和建议" if major else "其他意见", level=2)
            for o in ops:
                n += 1
                p = doc.add_paragraph()
                p.add_run(f"{n}. {o['要点']}").bold = True
                p.add_run(f"　[{o['编号']}]").font.color.rgb = RGBColor(0x80, 0x80, 0x80)
                doc.add_paragraph(_cite(o["说明"], data))
                if o["建议"]:
                    p = doc.add_paragraph()
                    p.add_run("建议：").bold = True
                    p.add_run(_cite(o["建议"], data))
                for q in o["原文"]:
                    p = doc.add_paragraph(style="Quote")
                    run = p.add_run(f"第 {q['段']} 段" + (f"（{q['部分']}）" if q.get("部分") else "") + "：")
                    run.font.size = Pt(9)
                    run = p.add_run(q["原文"])
                    run.italic = True
                    run.font.size = Pt(9.5)
                meta = [o["严重程度"], o["涉及部分"]]
                if o["文献"]:
                    meta.append("文献 " + "；".join(f"{x} {work_short(works[x])}" for x in o["文献"] if x in works))
                if o["同类项目"]:
                    meta.append("同类项目 " + "；".join(f"{x} {project_short(projs[x])}" for x in o["同类项目"] if x in projs))
                if o["编号"] in data["cons_of"]:
                    meta.append("、".join(data["cons_of"][o["编号"]]))
                if o["编号"] in data["first"]:
                    meta.append("优先修改")
                run = doc.add_paragraph().add_run(" · ".join(meta))
                run.font.size = Pt(9)
                run.font.color.rgb = RGBColor(0x60, 0x60, 0x60)
                if _major(o):
                    run.font.highlight_color = WD_COLOR_INDEX.YELLOW

    doc.add_heading("附：评审过程记录", level=1)
    doc.add_heading("必查清单", level=2)
    _table(doc, ["项目", "结论", "意见", "依据"],
           [[c["项目"], c["结论"], "、".join(c["意见"]), _cite(c["依据"], data)] for c in data["checklist"]],
           [4, 2, 2.5, 8])
    doc.add_heading("新意对比", level=2)
    doc.add_paragraph(_cite(data["novelty"].get("总结", ""), data))
    if data["projects"]:
        doc.add_heading("提到的国家社科基金同类项目", level=2)
        for pj in data["projects"]:
            doc.add_paragraph(ns_import.project_line(pj))
    if data["cited"]:
        doc.add_heading("提到的文献（请读原文核实后再决定是否引用）", level=2)
        for w in data["cited"]:
            doc.add_paragraph(f"{w['编号']}　{work_full(w)}")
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
        for name, col in (("修改清单", "要点"), ("活页格式", "说明")):
            if name not in wb.sheetnames:
                continue
            rows = list(wb[name].iter_rows(values_only=True))
            h = [str(x or "") for x in rows[0]] if rows else []
            for r in rows[1:]:
                d = dict(zip(h, r))
                key = canon(str(d.get(col) or ""))[:40]
                vals = {k: d.get(k) or "" for k in ("状态", "备注")}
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
        shutil.copy2(path, bak / f"修改清单_{time.strftime('%Y%m%d_%H%M%S')}.xlsx")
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

    def status_list(ws, col: str):
        if ws.max_row >= 2:
            dv = DataValidation(type="list", formula1=f'"{STATUS}"', allow_blank=True)
            ws.add_data_validation(dv)
            dv.add(f"{col}2:{col}{ws.max_row}")

    first = set(data["first"])
    ws = wb.active
    ws.title = "修改清单"
    heads = ["编号", "专家", "要点", "严重程度", "涉及部分", "优先修改", "位置", "活页原文", "建议怎么改", "共识问题", "状态", "备注"]
    widths = [8, 18, 36, 9, 10, 9, 22, 44, 50, 10, 12, 26]
    header(ws, heads, widths)
    order = {"必改": 0, "建议": 1, "小问题": 2}
    rows = sorted(((r, o) for r in data["experts"] for o in r["意见"]),
                  key=lambda x: (x[1]["编号"] not in first, order.get(x[1]["严重程度"], 3), x[0]["序号"]))
    for r, o in rows:
        m = manual.get(canon(o["要点"])[:40], {})
        row = put(ws, [o["编号"], f"专家 {r['序号']}（{r['角色']}）", o["要点"], o["严重程度"], o["涉及部分"],
                       "是" if o["编号"] in first else "", _loc(o, "\n"),
                       "\n".join(f"「{q['原文']}」" for q in o["原文"]), _cite(o["建议"], data),
                       "、".join(data["cons_of"].get(o["编号"], [])), m.get("状态") or "未开始", m.get("备注", "")], widths)
        ws.cell(row, 4).fill = PatternFill("solid", fgColor=SEV_FILL.get(o["严重程度"], "FFFFFF"))
    status_list(ws, "K")
    ws.freeze_panes = "D2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(heads))}{ws.max_row}"

    ws2 = wb.create_sheet("活页格式")
    h2, w2 = ["编号", "级别", "类别", "说明", "段", "优先修改", "状态", "备注"], [7, 9, 9, 80, 10, 9, 12, 26]
    header(ws2, h2, w2)
    for f in data["fmt"]:
        m = manual.get(canon(f["说明"])[:40], {})
        row = put(ws2, [f["编号"], f["级别"], f["类别"], f["说明"], "、".join(str(x) for x in f["段"]),
                        "是" if f["编号"] in first else "", m.get("状态") or "未开始", m.get("备注", "")], w2)
        ws2.cell(row, 2).fill = PatternFill("solid", fgColor=SEV_FILL.get(f["级别"], "FFFFFF"))
    status_list(ws2, "G")
    ws2.freeze_panes = "D2"

    ws3 = wb.create_sheet("必查清单")
    h3, w3 = ["项目", "结论", "相关意见", "依据"], [30, 12, 16, 80]
    header(ws3, h3, w3)
    for c in data["checklist"]:
        put(ws3, [c["项目"], c["结论"], "、".join(c["意见"]), _cite(c["依据"], data)], w3)

    ws4 = wb.create_sheet("说明")
    ws4.column_dimensions["A"].width = 110
    n_must = sum(1 for _, o in rows if _major(o))
    n_fmt = sum(1 for f in data["fmt"] if f["级别"] == "必须改")
    parts = {}
    for _, o in rows:
        parts[o["涉及部分"]] = parts.get(o["涉及部分"], 0) + 1
    lines = [("修改清单 · 使用说明", True), (DISCLAIMER, False),
             (f"课题名称：{data['info'].get('课题名称') or ''}", False),
             (f"共 {len(rows)} 条意见，必改 {n_must} 条；涉及部分：" + "、".join(f"{k} {v} 条" for k, v in parts.items()), False),
             (f"活页格式检查：必须改 {n_fmt} 条，请确认 {len(data['fmt']) - n_fmt} 条；论证约 {data['sheet']['字数']} 字（上限 7000）",
              False),
             (f"生成时间：{time.strftime('%Y-%m-%d %H:%M')}", False), ("", False),
             ("「修改清单」：每条专家意见一行，「优先修改」的排在最前，其余按严重程度排。「状态」「备注」由你填，重新生成时会保留。", False),
             ("「活页格式」：程序查出的字数、六部分、课题名称、匿名问题（F 编号），「必须改」的提交前一定要改。", False),
             ("「必查清单」：三位专家都要过的检查项和结论。", False), ("", False),
             ("修改由申请人本人完成。申报公告要求如实填写材料；活页不能出现任何可能透露申请人身份的信息。", False)]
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
