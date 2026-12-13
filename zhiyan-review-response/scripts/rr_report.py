"""生成结果：审稿意见处理表.xlsx、回复信.docx、稿件_批注版.docx、修改清单.md。"""

from __future__ import annotations

import math
import re
import shutil
import time
import unicodedata
from pathlib import Path

from quote_check import canon
from rr_check import TODO_PH, TYPES, WHOLE
from rr_read import marker_of

XLSX = "审稿意见处理表.xlsx"
LETTER = "回复信.docx"
ANNOTATED = "稿件_批注版.docx"
CHECKLIST = "修改清单.md"
TYPE_FILL = {"必改": "FFC7CE", "可商榷": "FFEB9C", "审稿人误解": "DDEBF7", "需作者判断": "E4DFEC"}
STATUS = "未开始,修改中,已完成,等实验,待作者决定,不修改"
DONE = "未开始,进行中,已完成,不做了"
PH_ANY = re.compile(r"(【[^】]*】)")


def collect(resp: dict, res, meta: dict, title: str, zh: bool) -> dict:
    info = dict(resp.get("稿件信息") or {})
    for k, v in (("稿件编号", meta.get("稿件编号")), ("题目", meta.get("题目") or title), ("期刊", meta.get("期刊"))):
        if not str(info.get(k) or "").strip() and v:
            info[k] = v
    items = []
    for it in res.items:
        r = res.by_id[it["编号"]]
        items.append({**it, "修改位置": r.places, "依据": r.basis, "待补充": r.todos})
    return {"zh": zh, "info": info, "items": items, "provided": resp.get("作者提供的新数据") or []}


def _pkey(p):
    return (0, p["段"]) if isinstance(p["段"], int) else (1, WHOLE.index(p["段"]) if p["段"] in WHOLE else 9)


def by_position(data: dict) -> list[dict]:
    rows = [{**p, "编号": it["编号"], "类型": it["类型"]} for it in data["items"] for p in it["修改位置"]]
    return sorted(rows, key=_pkey)


def _uniq(ts: list[str]) -> str:
    return " ".join(dict.fromkeys(ts))


def todo_rows(data: dict) -> list[dict]:
    rows = []
    for it in data["items"]:
        if it["新实验或新数据"]:
            rows.append({"编号": it["编号"], "内容": it["新实验或新数据"], "出现在": "新实验或新数据"})
        ts = TODO_PH.findall(it["回应草稿"])
        if ts:
            rows.append({"编号": it["编号"], "内容": _uniq(ts), "出现在": "回应草稿"})
        for p in it["修改位置"]:
            ts = TODO_PH.findall(p["改法"])
            if ts:
                rows.append({"编号": it["编号"], "内容": _uniq(ts), "出现在": f"修改位置（{_place_zh(p)}）"})
    return rows


def _place_zh(p: dict) -> str:
    return p["段"] if isinstance(p["段"], str) else f"第 {p['段']} 段" + (f"，{p['章节']}" if p["章节"] else "")


# ---------- Excel ----------

def _lines(s: str, col_width: float) -> int:
    n = 0
    for line in str(s).split("\n"):
        w = sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in line)
        n += max(1, math.ceil(w / max(8, col_width)))
    return n


MANUAL = {"意见矩阵": (("编号",), ("状态", "负责人", "我的备注")),
          "待补充": (("编号", "待补充内容"), ("完成情况", "备注")),
          "需要你决定": (("编号",), ("我的决定", "说明"))}


def _mkey(vals) -> str:
    return "|".join(canon(str(v or ""))[:40] for v in vals)


def _read_manual(path: Path) -> dict:
    from openpyxl import load_workbook

    out = {}
    try:
        wb = load_workbook(path, read_only=True)
    except Exception:
        return out
    try:
        for sheet, (keys, cols) in MANUAL.items():
            if sheet not in wb.sheetnames:
                continue
            rows = list(wb[sheet].iter_rows(values_only=True))
            if not rows:
                continue
            h = [str(x or "") for x in rows[0]]
            m = {}
            for r in rows[1:]:
                d = dict(zip(h, r))
                if not d.get(keys[0]):
                    continue
                vals = {k: d.get(k) or "" for k in cols}
                if any(vals.values()):
                    m[_mkey([d.get(k) for k in keys])] = vals
            out[sheet] = m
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
        shutil.copy2(path, bak / f"审稿意见处理表_{time.strftime('%Y%m%d_%H%M%S')}.xlsx")
    wb = Workbook()
    head_font = Font(bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", fgColor="1B5C95")
    wrap = Alignment(wrap_text=True, vertical="top")
    fill = lambda c: PatternFill("solid", fgColor=c)  # noqa: E731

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

    def mk(sheet, *keys):
        return manual.get(sheet, {}).get(_mkey(keys), {})

    def validation(ws, col, choices):
        if ws.max_row < 2:
            return
        dv = DataValidation(type="list", formula1=f'"{choices}"', allow_blank=True)
        dv.error = "请从下拉框里选"
        ws.add_data_validation(dv)
        dv.add(f"{col}2:{col}{ws.max_row}")

    # 意见矩阵
    ws = wb.active
    ws.title = "意见矩阵"
    heads = ["编号", "审稿人", "意见原文", "意见要点", "类型", "新实验或新数据", "修改位置", "依据", "回应思路", "回应草稿",
             "待作者决定", "状态", "负责人", "我的备注"]
    widths = [8, 12, 50, 28, 10, 22, 30, 30, 30, 50, 22, 10, 10, 20]
    header(ws, heads, widths)
    for it in data["items"]:
        m = mk("意见矩阵", it["编号"])
        places = "\n".join(f"{_place_zh(p)}：{p['改法']}" for p in it["修改位置"])
        basis = "\n".join(f"{b['来源']}：「{b['原文']}」" + (f"（{b['说明']}）" if b["说明"] else "") if b["原文"]
                          else f"{b['来源']}：{b['说明']}" for b in it["依据"])
        default = "等实验" if it["新实验或新数据"] else "待作者决定" if it["待作者决定"] else "未开始"
        row = put(ws, [it["编号"], it["审稿人"], it["意见原文"], it["意见要点"], it["类型"], it["新实验或新数据"], places,
                       basis, it["回应思路"], it["回应草稿"], it["待作者决定"], m.get("状态") or default,
                       m.get("负责人", ""), m.get("我的备注", "")], widths)
        ws.cell(row, 5).fill = fill(TYPE_FILL.get(it["类型"], "FFFFFF"))
        if it["新实验或新数据"]:
            ws.cell(row, 6).fill = fill("FFEB9C")
    validation(ws, "L", STATUS)
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(heads))}{ws.max_row}"

    # 按稿件位置
    ws2 = wb.create_sheet("按稿件位置")
    heads2 = ["段", "章节", "要改的原文", "改法", "来自意见", "类型"]
    widths2 = [10, 22, 56, 50, 10, 10]
    header(ws2, heads2, widths2)
    for p in by_position(data):
        row = put(ws2, [p["段"], p["章节"], p["原文"], p["改法"], p["编号"], p["类型"]], widths2)
        ws2.cell(row, 6).fill = fill(TYPE_FILL.get(p["类型"], "FFFFFF"))
    ws2.freeze_panes = "C2"

    # 待补充
    ws3 = wb.create_sheet("待补充")
    heads3 = ["编号", "待补充内容", "出现在", "完成情况", "备注"]
    widths3 = [8, 60, 26, 10, 30]
    header(ws3, heads3, widths3)
    for t in todo_rows(data):
        m = mk("待补充", t["编号"], t["内容"])
        put(ws3, [t["编号"], t["内容"], t["出现在"], m.get("完成情况", ""), m.get("备注", "")], widths3)
    validation(ws3, "D", DONE)

    # 需要你决定
    ws4 = wb.create_sheet("需要你决定")
    heads4 = ["编号", "意见要点", "需要你决定的事", "回应思路", "回应草稿", "我的决定", "说明"]
    widths4 = [8, 30, 36, 30, 50, 20, 26]
    header(ws4, heads4, widths4)
    for it in data["items"]:
        if it["待作者决定"]:
            m = mk("需要你决定", it["编号"])
            put(ws4, [it["编号"], it["意见要点"], it["待作者决定"], it["回应思路"], it["回应草稿"],
                      m.get("我的决定", ""), m.get("说明", "")], widths4)

    # 说明
    ws5 = wb.create_sheet("说明")
    ws5.column_dimensions["A"].width = 110
    info = data["info"]
    cnt = "、".join(f"{t} {sum(1 for it in data['items'] if it['类型'] == t)} 条" for t in TYPES
                   if any(it["类型"] == t for it in data["items"]))
    lines = [("审稿意见处理表 · 使用说明", True),
             (f"稿件：{info.get('题目') or ''}" + (f"（{info['稿件编号']}）" if info.get("稿件编号") else ""), False),
             (f"共 {len(data['items'])} 条意见：{cnt}", False),
             (f"生成时间：{time.strftime('%Y-%m-%d %H:%M')}", False),
             ("", False),
             ("各张表", True),
             ("「意见矩阵」：每条意见一行。类型颜色：红＝必改，黄＝可商榷，蓝＝审稿人误解，紫＝需作者判断。"
              "「状态」「负责人」「我的备注」由你填，用来跟踪修改进度。", False),
             ("「按稿件位置」：按稿件从前往后排列所有要改的地方，改稿时照着这张表从头改到尾，不用来回翻意见。", False),
             ("「待补充」：要补的实验、数据和参数，以及回应草稿里所有【待补充】占位。新实验真正做完后再填，不做的在「完成情况」里选「不做了」，并改写对应回应。", False),
             ("「需要你决定」：AI 不替你做决定的事（比如要不要引用审稿人推荐的文献、要不要补某个实验）。", False),
             ("", False),
             ("注意", True),
             ("修改位置和依据里的「原文」都由程序逐字核对过，确实出现在稿件标注的那一段；回应草稿里的数字都能在稿件、审稿意见或你提供的新数据里找到。"
              "程序不能判断回应是否有说服力、类型分得对不对，请逐条读一遍。", False),
             ("回应草稿是初稿。语气、措辞和最终立场由你决定；回复信里黄色高亮的【】都要处理完再提交。", False),
             ("重新生成这张表时，「状态」「负责人」「我的备注」「完成情况」「备注」「我的决定」「说明」里你填的内容会保留，旧表备份在结果目录的 .cache/旧版 里。", False)]
    for text, bold in lines:
        ws5.append([text])
        c = ws5.cell(ws5.max_row, 1)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        if bold:
            c.font = Font(bold=True, size=12 if text.startswith("审稿意见处理表") else 11)
    wb.move_sheet("说明", offset=-(len(wb.sheetnames) - 1))
    wb.active = 1
    wb.save(path)
    return path


# ---------- 回复信 ----------

def _section_en(p: dict) -> str:
    if p["段"] == "全文":
        return "throughout the manuscript"
    if p["段"] == "补充材料":
        return "Supporting Information"
    if p["段"] == "图表文件":
        return "figure files"
    sec = p["章节"]
    if not sec:
        return "title page"
    m = re.match(r"^((?:\d+(?:\.\d+)*|[IVX]+)\.?)\s+(.+)$", sec)
    num, name = (m.group(1).rstrip("."), m.group(2)) if m else ("", sec)
    if name.isupper():
        name = name.capitalize()
    return f"Section {num} ({name})" if num else name


def _section_zh(p: dict) -> str:
    if p["段"] in WHOLE:
        return {"全文": "全文", "补充材料": "补充材料", "图表文件": "图片文件"}[p["段"]]
    return p["章节"] or "文章开头"


def _add_text(par, text: str, italic=False, bold=False):
    from docx.enum.text import WD_COLOR_INDEX

    for part in PH_ANY.split(text):
        if not part:
            continue
        run = par.add_run(part)
        run.italic, run.bold = italic, bold
        if PH_ANY.fullmatch(part):
            run.font.highlight_color = WD_COLOR_INDEX.YELLOW


def write_letter(out: Path, data: dict) -> Path:
    from docx import Document
    from docx.shared import Pt

    zh = data["zh"]
    info = data["info"]
    doc = Document()
    st = doc.styles["Normal"]
    st.font.size = Pt(11)
    doc.add_heading("审稿意见答复" if zh else "Response to Reviewers", level=1)
    rows = [("稿件编号" if zh else "Manuscript ID", info.get("稿件编号")),
            ("题目" if zh else "Title", info.get("题目")),
            ("期刊" if zh else "Journal", info.get("期刊"))]
    for k, v in rows:
        p = doc.add_paragraph()
        p.add_run(f"{k}{'：' if zh else ': '}").bold = True
        _add_text(p, str(v or "【待补充】"))
    author = info.get("通讯作者") or "【待补充：通讯作者姓名】"
    if zh:
        opening = ["尊敬的【待补充：编辑姓名】：",
                   "感谢您和各位审稿专家对本文的审阅和宝贵意见。我们逐条研究了全部意见，对稿件做了相应修改。"
                   "下面逐条答复：审稿意见用斜体列出，其后是我们的答复和修改位置；修改稿中改动之处已【待补充：标黄 / 修订模式】标出。"]
    else:
        opening = ["Dear 【待补充：editor's name】,",
                   "Thank you for handling our manuscript and for the constructive comments from you and the reviewers. "
                   "We have carefully considered every comment and revised the manuscript accordingly. "
                   "Below we respond point by point: reviewer comments are shown in italics, followed by our response and "
                   "the location of the changes. All changes are 【待补充：highlighted / tracked】 in the revised manuscript."]
    for t in opening:
        _add_text(doc.add_paragraph(), t)

    order: list[str] = []
    for it in data["items"]:
        if it["审稿人"] not in order:
            order.append(it["审稿人"])
    for who in order:
        doc.add_heading(who or ("编辑" if zh else "Editor"), level=2)
        for it in [x for x in data["items"] if x["审稿人"] == who]:
            p = doc.add_paragraph()
            p.add_run(f"{'意见' if zh else 'Comment'} {it['编号']}").bold = True
            for k, para in enumerate(it["意见原文"].split("\n\n")):
                mk = marker_of(para)[0] if k == 0 else ""
                _add_text(doc.add_paragraph(), para[len(mk):].lstrip() if mk else para, italic=True)
            p = doc.add_paragraph()
            p.add_run("答复：" if zh else "Response: ").bold = True
            _add_text(p, it["回应草稿"])
            if it["待作者决定"]:
                _add_text(doc.add_paragraph(), f"【待作者决定：{it['待作者决定']}】")
            if it["修改位置"]:
                seen, locs = set(), []
                for pl in it["修改位置"]:
                    s = _section_zh(pl) if zh else _section_en(pl)
                    if s in seen:
                        continue
                    seen.add(s)
                    if pl["段"] in WHOLE:
                        locs.append(s)
                    else:
                        locs.append(f"{s}（第【待补充】页，第【待补充】行）" if zh else
                                    f"{s}, page 【待补充】, lines 【待补充】")
                p = doc.add_paragraph()
                p.add_run("修改位置：" if zh else "Changes in the manuscript: ").bold = True
                _add_text(p, ("；" if zh else "; ").join(locs))
    closing = ["再次感谢编辑和审稿专家的帮助。", "此致", f"{author}（代表全体作者）"] if zh else \
        ["We thank the editor and the reviewers again for their time and helpful suggestions.", "Sincerely,",
         f"{author}, on behalf of all authors"]
    doc.add_paragraph()
    for t in closing:
        _add_text(doc.add_paragraph(), t)
    path = out / LETTER
    doc.save(str(path))
    return path


# ---------- 批注版稿件 ----------

def write_annotated(out: Path, src: Path, data: dict) -> Path:
    from docx import Document

    doc = Document(str(src))
    paras = doc.paragraphs
    first = next((p for p in paras if p.text.strip() and p.runs), None)
    for it in data["items"]:
        for pl in it["修改位置"]:
            text = f"{it['编号']}（{it['类型']}）：{pl['改法']}"
            if pl["段"] in WHOLE:
                target, text = first, f"[{pl['段']}] " + text
            else:
                i = pl.get("位置")
                target = paras[i] if i is not None and i < len(paras) else None
            if target is None or not target.runs:
                continue
            doc.add_comment(target.runs, text=text, author="审稿回复", initials="RR")
    path = out / ANNOTATED
    doc.save(str(path))
    return path


# ---------- 修改清单 ----------

def _cell(s: str) -> str:
    return str(s or "").replace("|", "｜").replace("\n", " ")


def checklist_md(data: dict, settings: dict) -> str:
    items = data["items"]
    info = data["info"]
    out = ["# 审稿回复 · 修改清单", ""]
    if info.get("题目"):
        out.append(f"稿件：{info['题目']}" + (f"（{info['稿件编号']}）" if info.get("稿件编号") else ""))
    cnt = "、".join(f"{t} {sum(1 for it in items if it['类型'] == t)} 条" for t in TYPES if any(it["类型"] == t for it in items))
    out += [f"共 {len(items)} 条意见：{cnt}", ""]

    dec = [it for it in items if it["待作者决定"]]
    if dec:
        out += ["## 1. 需要你先决定", ""]
        out += [f"- **{it['编号']}**（{it['类型']}）：{it['待作者决定']}" for it in dec]
        out.append("")
    todos = todo_rows(data)
    if todos:
        out += ["## 2. 要补的实验、数据和参数", "",
                "这些只有你能提供。真正做完、拿到结果后再填进【待补充】；决定不做的，要改写对应的回应，说明原因。", ""]
        out += [f"- {t['编号']}｜{t['出现在']}：{t['内容']}" for t in todos]
        out.append("")
    if data["provided"]:
        out += ["## 你提供的新数据（请核对）", ""]
        out += [f"- {p.get('编号', '')}：{p.get('内容', '')}" for p in data["provided"] if isinstance(p, dict)]
        out.append("")
    out += ["## 3. 按稿件顺序改", "", "| 段 | 章节 | 改法 | 来自 |", "|---|---|---|---|"]
    out += [f"| {_cell(p['段'])} | {_cell(p['章节'])} | {_cell(p['改法'])} | {p['编号']} |" for p in by_position(data)]
    out += ["", "## 4. 每条意见一览", "", "| 编号 | 类型 | 意见要点 | 回应思路 |", "|---|---|---|---|"]
    out += [f"| {it['编号']} | {it['类型']} | {_cell(it['意见要点'])} | {_cell(it['回应思路'])} |" for it in items]
    ext = [(it["编号"], b) for it in items for b in it["依据"] if not b["来源"].startswith(("稿件", "审稿意见"))]
    out += ["", "## 提醒", ""]
    if ext:
        out.append("- 下面这些依据来自稿件以外，程序核对不了，请自己翻原文确认：" +
                   "；".join(f"{i} {b['来源']}" for i, b in ext))
    out += ["- 新实验、新数据只在真正做完后填写；回复信里的每个数字都要和修改后的稿件一致。",
            "- 回复信里的页码、行号等稿件改完再填。黄色高亮的【】全部处理完再提交。",
            "- 回应草稿是初稿，立场和语气由你决定；英文表达可以自己再润色。",
            "- 「审稿人误解」的条目：即使审稿人读错了，也说明原文不够清楚，尽量在稿件里补一句，回应时语气保持礼貌。"]
    return "\n".join(out) + "\n"
