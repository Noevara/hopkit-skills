"""输出：文献素材表 Excel（含证据矩阵）、参考文献 RIS、素材表摘要 Markdown。"""

from __future__ import annotations

import html
import json
import math
import os
import random
import re
import shutil
import time
import unicodedata
from pathlib import Path

from biblio import authors_list, ris, short_cite
from cards import CAUSAL_DESIGNS, DIRECTIONS, FIELDS, LAYERS, bib_en, card_pages, evidence_filled
from quote_check import EXACT, fmt_units

XLSX = "文献素材表.xlsx"
RIS = "参考文献.ris"
SUMMARY = "素材表摘要.md"
ZOTERO_NOTES = "写回Zotero.json"
NOTE_TITLE = "素材卡"

LAYER_FILL = {"核心": "FCE4D6", "方法": "DDEBF7", "背景": "EDEDED"}
OK_FILL, BAD_FILL, GRAY_FILL, WARN_FILL = "C6EFCE", "FFC7CE", "D9D9D9", "FFEB9C"
SPOT_CHOICES = "准确,概括有出入,摘录不支持概括,页码不对"
MANUAL_COLS = ["抽查结果", "抽查备注", "我的批注"]

DIR_FILL = {"支持": "C6EFCE", "部分支持": "FFEB9C", "无显著关系": "D9D9D9", "反对": "FFC7CE"}
AGAINST = ("无显著关系", "反对")

LAYER_HELP = {
    "核心": "和你的研究问题直接相关，写综述、找研究空白时要精读的文献",
    "方法": "研究问题不同，但方法、数据或变量设计值得借鉴",
    "背景": "提供背景、政策、现状数据，写引言和研究意义时引用",
}


def spot_sample(ids: list[str], seed: str, keep: list[str]) -> list[str]:
    """随机抽查 10%，至少 3 篇。已抽过的保留，篇数不够再补。"""
    n = min(len(ids), max(3, math.ceil(len(ids) * 0.1)))
    chosen = [i for i in keep if i in ids][:n]
    rest = [i for i in ids if i not in chosen]
    random.Random(seed).shuffle(rest)
    chosen += rest[:n - len(chosen)]
    return sorted(chosen)


# ---------- 证据矩阵 ----------

def evidence_items(cards: dict, results: dict, claims: dict) -> dict:
    """每个观点下有哪些文献：{观点编号: [{编号, 方向, 设计, 分析单位, 地区, 说明, 页, 摘录}]}。
    只收格式完整、出处能对上摘录的条目；格式问题由 check 报出。"""
    out = {c: [] for c in claims}
    for pid in sorted(cards):
        card, r = cards[pid] or {}, results[pid]
        if not r.filled or not evidence_filled(card) or not isinstance(card.get("证据"), dict):
            continue
        ev = card["证据"]
        qmap = {(q.field, q.idx): q for q in r.quotes}
        seen = set()
        for it in ev.get("观点") or []:
            if not isinstance(it, dict):
                continue
            cid, d = str(it.get("编号", "")).strip(), str(it.get("方向", "")).strip()
            m = re.fullmatch(r"(\S+?)\s*(\d+)", str(it.get("出处", "")).strip())
            q = qmap.get((m.group(1), int(m.group(2)))) if m else None
            if cid not in out or cid in seen or d not in DIRECTIONS or not q:
                continue
            seen.add(cid)
            out[cid].append({"编号": pid, "方向": d, "设计": str(ev.get("设计", "")).strip(),
                             "分析单位": str(ev.get("分析单位", "")).strip(), "地区": str(ev.get("地区", "")).strip(),
                             "说明": str(it.get("说明", "")).strip(), "页": q.page, "摘录": q.text})
    return out


def evidence_flags(items: list[dict]) -> list[str]:
    """一个观点的证据够不够、一不一致。"""
    if not items:
        return ["还没有文献标注支持或反驳这个观点"]
    flags = []
    pids = [i["编号"] for i in items]
    if len(pids) == 1:
        flags.append(f"只有 {pids[0]} 一篇，证据单薄")
    pro = [i for i in items if i["方向"] in ("支持", "部分支持")]
    con = [i for i in items if i["方向"] in AGAINST]
    if pro and not any(i["设计"] in CAUSAL_DESIGNS for i in pro):
        designs = "、".join(dict.fromkeys(i["设计"] for i in pro if i["设计"]))
        flags.append(f"支持它的都是{designs}，没有实验或因果识别的证据，写作时宜说「相关」「关联」，不说「导致」「促进」")
    if pro and con:
        flags.append(f"结论不一致：{'、'.join(i['编号'] for i in pro)} 支持，"
                     + "，".join(f"{i['编号']} {i['方向']}" for i in con)
                     + "。写综述时请比较它们的样本、设计和测量有什么不同")
    return flags


def evidence_tally(items: list[dict]) -> str:
    n = {d: [i["编号"] for i in items if i["方向"] == d] for d in DIRECTIONS}
    causal = [i["编号"] for i in items if i["方向"] in ("支持", "部分支持") and i["设计"] in CAUSAL_DESIGNS]
    parts = [f"{d} {len(v)} 篇（{'、'.join(v)}）" for d, v in n.items() if v]
    return "，".join(parts) + (f"；支持的文献中因果证据 {len(causal)} 篇" if n["支持"] or n["部分支持"] else "") if parts else "无"


def _width(s: str) -> int:
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in s)


def _lines(s: str, col_width: float, size: float = 11) -> int:
    """估算换行后的行数。英文是比例字体，平均比列宽单位窄一些；宁可估高，不要截断。"""
    per = max(8, col_width * 11 / size)
    n = 0
    for line in str(s).split("\n"):
        cjk = sum(1 for c in line if unicodedata.east_asian_width(c) in "WF")
        n += max(1, math.ceil((cjk * 2 + (len(line) - cjk) / 1.2) / per))
    return n


def _height(s: str, col_width: float, size: float = 11) -> float:
    return _lines(s, col_width, size) * size * 1.45


def _field_cell(card: dict, f: str, width: float):
    """概括 + 原文摘录（灰色小字，带页码）。"""
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont

    v = card.get(f) or {}
    summ = str(v.get("概括", "")).strip()
    plain = [summ]
    height = _height(summ, width, 10.5)
    rich = CellRichText()
    rich.append(TextBlock(InlineFont(sz=10.5), summ))
    for q in v.get("原文") or []:
        if not isinstance(q, dict) or not str(q.get("摘录", "")).strip():
            continue
        t = f"\n「{str(q['摘录']).strip()}」（第 {q.get('页', '?')} 页）"
        plain.append(t)
        height += _height(t.strip(), width, 9)
        rich.append(TextBlock(InlineFont(sz=9, color="767171"), t))
    return rich, "\n".join(plain), height


def write_excel(out: Path, folder: Path, settings: dict, cards: dict, results: dict, spot: list[str],
                problems: list[dict], claims: dict | None = None):
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation

    path = out / XLSX
    manual_main, manual_spot = {}, {}
    if path.exists():
        manual_main, manual_spot = _read_manual(path)
        bak = out / ".cache" / "旧版"
        bak.mkdir(parents=True, exist_ok=True)
        shutil.copy2(path, bak / f"文献素材表_{time.strftime('%Y%m%d_%H%M%S')}.xlsx")

    wb = Workbook()
    head_font = Font(bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", fgColor="1B5C95")
    wrap = Alignment(wrap_text=True, vertical="top")

    def header(ws, headers, widths):
        ws.append(headers)
        for c in ws[1]:
            c.font, c.fill = head_font, head_fill
            c.alignment = Alignment(vertical="center", wrap_text=True)
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.row_dimensions[1].height = 30
        # 打印：横向、缩到一页宽、每页重复表头
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_title_rows = "1:1"

    def pdf_link(cell, rel: str):
        try:
            target = os.path.relpath(folder / rel, out).replace(os.sep, "/")
        except ValueError:  # Windows 上 PDF 和结果目录不在同一个盘，算不出相对路径，改用完整路径
            target = str(folder / rel)
        cell.value = rel
        cell.hyperlink = target
        cell.font = Font(color="0563C1", underline="single")

    order = {k: i for i, k in enumerate(LAYERS)}
    ids = sorted(cards, key=lambda i: (order.get(str((cards[i] or {}).get("分类层", "")).strip(), 9), i))
    reasons = {}
    for pid in spot:
        reasons[pid] = "随机抽查"
    for pid in ids:
        r = results[pid]
        if r.filled and (r.errors or r.warnings) and pid not in reasons:
            reasons[pid] = "必查：有未解决的提示"

    # ---------- 素材表 ----------
    ws = wb.active
    ws.title = "素材表"
    topic = settings.get("研究主题", "")
    rel_head = "与我的关系（AI 草稿，请改写）"
    heads = ["编号", "分类层", "文献", "题名", *FIELDS, rel_head, "引文核对", "抽查", *MANUAL_COLS, "PDF 文件"]
    widths = [7, 8, 16, 30, 34, 34, 30, 42, 30, 32, 13, 9, 11, 18, 18, 22]
    header(ws, heads, widths)
    for pid in ids:
        card, r = cards[pid] or {}, results[pid]
        b = bib_en(card)
        row = ws.max_row + 1
        heights = []
        vals = [pid, card.get("分类层", ""), short_cite(b) if b.get("title") else "", b.get("title", "")]
        for col, v in enumerate(vals, 1):
            ws.cell(row, col, v)
        for j, f in enumerate(FIELDS):
            if not r.filled or not isinstance(card.get(f), dict):
                continue
            rich, _, h = _field_cell(card, f, widths[4 + j])
            ws.cell(row, 5 + j).value = rich
            heights.append(h)
        relation = str(card.get("与我的关系", "")).strip()
        ws.cell(row, 10, relation)
        heights.append(_height(relation, widths[9]))
        ws.cell(row, 11, r.summary())
        ws.cell(row, 12, reasons.get(pid, "").replace("：有未解决的提示", ""))
        for k, col in zip(MANUAL_COLS, (13, 14, 15)):
            ws.cell(row, col, manual_main.get(pid, {}).get(k, ""))
        pdf_link(ws.cell(row, 16), card.get("文件", ""))
        for c in ws[row]:
            c.alignment = wrap
        layer = str(card.get("分类层", "")).strip()
        if layer in LAYER_FILL:
            ws.cell(row, 2).fill = PatternFill("solid", fgColor=LAYER_FILL[layer])
        ws.cell(row, 11).fill = PatternFill("solid", fgColor=(
            GRAY_FILL if not r.filled else BAD_FILL if r.errors else WARN_FILL if r.warnings else OK_FILL))
        heights.append(_height(vals[3], widths[3]))
        ws.row_dimensions[row].height = min(409, max(30, max(heights) * 1.05 + 6))
    ws.freeze_panes = "E2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(heads))}{ws.max_row}"
    _validation(ws, DataValidation, "B", ",".join(LAYERS))
    _validation(ws, DataValidation, "M", SPOT_CHOICES)

    # ---------- 证据矩阵 ----------
    claims = claims or {}
    ev = evidence_items(cards, results, claims) if claims else {}
    ev_ids = [pid for pid in ids if results[pid].filled and evidence_filled(cards[pid] or {})]
    if claims and ev_ids:
        _evidence_sheet(wb.create_sheet("证据矩阵"), header, cards, claims, ev, ev_ids, wrap, PatternFill, Font,
                        get_column_letter)

    # ---------- 抽查表 ----------
    ws2 = wb.create_sheet("抽查表")
    heads2 = ["编号", "文献", "抽查原因", "PDF 文件", "字段", "概括", "原文摘录", "页码", "程序核对", "抽查结果", "抽查备注"]
    widths2 = [7, 16, 14, 22, 11, 40, 60, 7, 12, 14, 24]
    header(ws2, heads2, widths2)
    for pid in sorted(reasons, key=lambda p: (reasons[p] != "随机抽查", p)):
        card, r = cards[pid] or {}, results[pid]
        if not r.filled:
            continue
        b = bib_en(card)
        qmap = {(q.field, q.idx): q for q in r.quotes}
        for f in FIELDS:
            v = card.get(f) or {}
            if not isinstance(v, dict):
                continue
            quotes = [q for q in v.get("原文") or [] if isinstance(q, dict) and str(q.get("摘录", "")).strip()]
            rows = quotes or [{"页": "", "摘录": "（原文未写明）" if v.get("原文未写明") else ""}]
            for i, q in enumerate(rows, 1):
                qr = qmap.get((f, i))
                row = ws2.max_row + 1
                key = (pid, f, i)
                vals = [pid, short_cite(b) if b.get("title") else "", reasons[pid], None, f,
                        str(v.get("概括", "")).strip(), str(q.get("摘录", "")).strip(), str(q.get("页", "")),
                        qr.status if qr else "", manual_spot.get(key, {}).get("抽查结果", ""),
                        manual_spot.get(key, {}).get("抽查备注", "")]
                for col, val in enumerate(vals, 1):
                    if val is not None:
                        ws2.cell(row, col, val)
                pdf_link(ws2.cell(row, 4), card.get("文件", ""))
                for c in ws2[row]:
                    c.alignment = wrap
                if qr:
                    ws2.cell(row, 9).fill = PatternFill("solid", fgColor=OK_FILL if qr.status == EXACT else BAD_FILL)
                ws2.row_dimensions[row].height = min(409, max(18, max(
                    _height(vals[5], widths2[5]), _height(vals[6], widths2[6])) + 4))
    ws2.freeze_panes = "F2"
    _validation(ws2, DataValidation, "J", SPOT_CHOICES)

    # ---------- 原文摘录 ----------
    ws3 = wb.create_sheet("原文摘录")
    heads3 = ["编号", "文献", "字段", "序号", "原文摘录", "标注页码", "程序核对", "实际所在页", "说明"]
    widths3 = [7, 16, 11, 6, 70, 9, 11, 10, 50]
    header(ws3, heads3, widths3)
    for pid in sorted(cards):
        card, r = cards[pid] or {}, results[pid]
        b = bib_en(card)
        for q in r.quotes:
            row = ws3.max_row + 1
            vals = [pid, short_cite(b) if b.get("title") else "", q.field, q.idx, q.text, str(q.page), q.status,
                    fmt_units(q.found) if q.found else "", q.note + (f"　原文：「{q.original}」" if q.status != EXACT and q.original else "")]
            for col, val in enumerate(vals, 1):
                ws3.cell(row, col, val)
            for c in ws3[row]:
                c.alignment = wrap
            ws3.cell(row, 7).fill = PatternFill("solid", fgColor=OK_FILL if q.status == EXACT else BAD_FILL)
            ws3.row_dimensions[row].height = min(409, max(18, max(_height(q.text, 70), _height(vals[8], 50)) + 4))
    ws3.freeze_panes = "E2"
    if ws3.max_row > 1:
        ws3.auto_filter.ref = f"A1:I{ws3.max_row}"

    # ---------- 题录 ----------
    ws4 = wb.create_sheet("题录")
    heads4 = ["编号", "作者", "年份", "题名", "来源", "卷", "期", "页码", "DOI", "arXiv", "题录来源", "备注", "PDF 文件"]
    widths4 = [7, 30, 7, 50, 30, 6, 6, 10, 26, 12, 11, 30, 22]
    header(ws4, heads4, widths4)
    for pid in sorted(cards):
        card = cards[pid] or {}
        b = bib_en(card)
        row = ws4.max_row + 1
        vals = [pid, "; ".join(authors_list(b.get("authors"))), b.get("year", ""), b.get("title", ""),
                b.get("venue", ""), b.get("volume", ""), b.get("issue", ""), b.get("pages", ""), b.get("doi", ""),
                b.get("arxiv", ""), b.get("verified_by", "") or "未核实", b.get("note", "")]
        for col, val in enumerate(vals, 1):
            ws4.cell(row, col, val)
        if b.get("doi"):
            ws4.cell(row, 9).hyperlink = f"https://doi.org/{b['doi']}"
            ws4.cell(row, 9).font = Font(color="0563C1", underline="single")
        if b.get("arxiv"):
            ws4.cell(row, 10).hyperlink = f"https://arxiv.org/abs/{b['arxiv']}"
            ws4.cell(row, 10).font = Font(color="0563C1", underline="single")
        pdf_link(ws4.cell(row, 13), card.get("文件", ""))
        for c in ws4[row]:
            c.alignment = wrap
        if not b.get("verified_by") or b.get("verified_by") == "首页":
            ws4.cell(row, 11).fill = PatternFill("solid", fgColor=WARN_FILL)
    ws4.freeze_panes = "B2"

    # ---------- 未处理文件 ----------
    if problems:
        ws5 = wb.create_sheet("未处理文件")
        header(ws5, ["文件", "原因", "怎么办"], [40, 24, 70])
        for p in problems:
            ws5.append([p["文件"], p["原因"], p.get("怎么办", "")])
            for c in ws5[ws5.max_row]:
                c.alignment = wrap

    # ---------- 说明 ----------
    ws6 = wb.create_sheet("说明")
    ws6.column_dimensions["A"].width = 110
    lines = [
        ("文献素材表 · 使用说明", True),
        (f"研究主题：{topic or '（未填写）'}", False),
        (f"PDF 文件夹：{folder}", False),
        (f"生成时间：{time.strftime('%Y-%m-%d %H:%M')}", False),
        ("", False),
        ("每一格怎么看", True),
        ("「研究问题」到「局限」五列：上面黑字是概括，下面灰字是原文摘录和页码。概括由 AI 根据摘录写成，摘录是从 PDF 里逐字复制的。", False),
        ("「引文核对」：程序已逐条核对每句摘录是否一字不差地出现在标注的那一页，以及概括里的数字能否在原文里找到。绿色＝全部一致；黄色＝有提醒；红色＝还有要改的地方。", False),
        ("「与我的关系」：AI 按你的研究主题写的草稿，只是起点，请用自己的话改写。", False),
        ("", False),
        ("分类层", True),
        *[(f"{k}层：{v}", False) for k, v in LAYER_HELP.items()],
        ("分类是 AI 的初步判断，可以在「分类层」一列的下拉框里改。", False),
        ("", False),
        ("人工抽查（必做）", True),
        ("程序只能证明「这句话确实在原文这一页」，不能证明「概括准确」「这句话代表作者的观点（而不是作者在转述别人）」。所以需要人工抽查。", False),
        ("「抽查表」列出了随机抽到的 10%（至少 3 篇），以及程序还有提示、需要你看一眼的文献。点「PDF 文件」一列打开原文，翻到标注的页码，对照概括和摘录，在「抽查结果」一列选：准确 / 概括有出入 / 摘录不支持概括 / 页码不对。", False),
        ("抽查发现问题较多时，说明这一批卡片质量不稳定，请让 AI 重新整理有问题的文献，不要直接用于写作。", False),
        ("", False),
        *([("证据矩阵", True),
           ("「证据矩阵」每行一篇文献、每列一个你登记的观点。格子里是这篇对这个观点的方向（支持 / 部分支持 / 无显著关系 / 反对）、一句说明和所依据的原文摘录；绿色支持，黄色部分支持，灰色无显著关系，红色反对。", False),
           ("第 2 行「小结」统计每个观点有几篇、其中几篇是实验或因果识别，并提示证据单薄、只有相关证据、结论不一致的地方。方向和设计是 AI 按卡片标注的，请结合原文自己判断；矩阵只统计已整理的文献，不等于这个领域的全部证据。", False),
           ("", False)] if claims and ev_ids else []),
        ("其他", True),
        ("「题录」：题录来源为 Crossref / arXiv 的，已与数据库核对；写「Zotero」的，取自你 Zotero 文献库里的题录（题名已和 PDF 首页对上）；写「首页」或「未核实」的，是照 PDF 首页填写的，请自己核对一遍。", False),
        (f"「{RIS}」可以直接导入 Zotero（文件 → 导入）或 EndNote（File → Import）。", False),
        ("重新生成这张表时，「抽查结果」「抽查备注」「我的批注」三列里你填的内容会保留，旧表备份在结果目录的 .cache/旧版 里。", False),
    ]
    for text, bold in lines:
        ws6.append([text])
        c = ws6.cell(ws6.max_row, 1)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        if bold:
            c.font = Font(bold=True, size=12 if text.startswith("文献素材表") else 11)
    wb.save(path)
    return path, reasons


def _evidence_sheet(ws, header, cards, claims, ev, ev_ids, wrap, PatternFill, Font, get_column_letter):
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont

    cw = 34
    heads = ["编号", "文献", "研究设计", "分析单位", "地区", *[f"{c}：{t}" for c, t in claims.items()]]
    widths = [7, 16, 11, 12, 12, *[cw] * len(claims)]
    header(ws, heads, widths)
    ws.row_dimensions[1].height = max(30, max(_height(h, cw, 11) for h in heads[5:]) + 6)
    # 小结行
    ws.cell(2, 1, "小结")
    ws.cell(2, 2, "每个观点有几篇、证据够不够")
    h2 = [30]
    for j, c in enumerate(claims, 6):
        text = evidence_tally(ev[c])
        flags = evidence_flags(ev[c])
        if flags:
            text += "\n" + "\n".join(f"⚠ {f}" for f in flags)
        cell = ws.cell(2, j, text)
        if flags:
            cell.fill = PatternFill("solid", fgColor=WARN_FILL)
        h2.append(_height(text, cw, 11))
    for cell in ws[2]:
        cell.alignment = wrap
    for col in (1, 2):
        ws.cell(2, col).font = Font(bold=True)
    ws.row_dimensions[2].height = min(409, max(h2) * 1.05 + 6)
    by_pid = {c: {i["编号"]: i for i in ev[c]} for c in claims}
    for pid in ev_ids:
        card = cards[pid] or {}
        e = card.get("证据") or {}
        b = bib_en(card)
        row = ws.max_row + 1
        vals = [pid, short_cite(b) if b.get("title") else "", str(e.get("设计", "")).strip(),
                str(e.get("分析单位", "")).strip(), str(e.get("地区", "")).strip()]
        for col, v in enumerate(vals, 1):
            ws.cell(row, col, v)
        heights = [30]
        for j, c in enumerate(claims, 6):
            it = by_pid[c].get(pid)
            if not it:
                continue
            head = it["方向"] + (f"：{it['说明']}" if it["说明"] else "")
            quote = f"\n「{it['摘录']}」（第 {it['页']} 页）"
            rich = CellRichText()
            rich.append(TextBlock(InlineFont(sz=10.5, b=True), head))
            rich.append(TextBlock(InlineFont(sz=9, color="767171"), quote))
            cell = ws.cell(row, j)
            cell.value = rich
            cell.fill = PatternFill("solid", fgColor=DIR_FILL[it["方向"]])
            heights.append(_height(head, cw, 10.5) + _height(quote.strip(), cw, 9))
        for cell in ws[row]:
            cell.alignment = wrap
        layer = str(card.get("分类层", "")).strip()
        if layer in LAYER_FILL:
            ws.cell(row, 1).fill = PatternFill("solid", fgColor=LAYER_FILL[layer])
        ws.row_dimensions[row].height = min(409, max(heights) * 1.05 + 6)
    ws.freeze_panes = "F3"


def _validation(ws, DataValidation, col: str, choices: str):
    if ws.max_row < 2:
        return
    dv = DataValidation(type="list", formula1=f'"{choices}"', allow_blank=True)
    dv.error = "请从下拉框里选"
    ws.add_data_validation(dv)
    dv.add(f"{col}2:{col}{ws.max_row}")


def _read_manual(path: Path) -> tuple[dict, dict]:
    from openpyxl import load_workbook

    main, spot = {}, {}
    try:
        wb = load_workbook(path, read_only=True)
    except Exception:
        return main, spot
    try:
        if "素材表" in wb.sheetnames:
            rows = list(wb["素材表"].iter_rows(values_only=True))
            if rows:
                h = list(rows[0])
                for r in rows[1:]:
                    d = dict(zip(h, r))
                    if d.get("编号"):
                        main[d["编号"]] = {k: d.get(k) or "" for k in MANUAL_COLS}
        if "抽查表" in wb.sheetnames:
            rows = list(wb["抽查表"].iter_rows(values_only=True))
            if rows:
                h = list(rows[0])
                seen: dict = {}
                for r in rows[1:]:
                    d = dict(zip(h, r))
                    k = (d.get("编号"), d.get("字段"))
                    seen[k] = seen.get(k, 0) + 1
                    spot[(*k, seen[k])] = {"抽查结果": d.get("抽查结果") or "", "抽查备注": d.get("抽查备注") or ""}
    finally:
        wb.close()
    return main, spot


def zotero_notes(out: Path, settings: dict, cards: dict, results: dict, claims: dict | None = None) -> dict | None:
    """从本机 Zotero 取的文献：核对通过的卡片写成 Zotero 笔记的 HTML，存进 写回Zotero.json，
    由 Zotero 文献库的 plan 列进改动清单。不是从本机 Zotero 取的（含导出包）不写。"""
    z = settings.get("Zotero") or {}
    path = out / ZOTERO_NOTES
    papers = {p["编号"]: p for p in settings.get("文献", []) if p.get("状态") == "正常" and p.get("Zotero")}
    if not papers or z.get("export"):
        path.unlink(missing_ok=True)
        return None
    topic = settings.get("研究主题", "")
    title = NOTE_TITLE + (f"｜{topic}" if topic else "")
    ev = evidence_items(cards, results, claims) if claims else {}
    notes, skipped = [], []
    for pid in sorted(papers):
        r, card = results.get(pid), cards.get(pid) or {}
        zk = papers[pid]["Zotero"]
        if not r or not r.filled:
            continue
        b = bib_en(card)
        row = {"编号": pid, "key": zk["key"], "library_id": zk.get("library_id"), "题名": b.get("title", "")}
        if not r.ok:
            skipped.append({**row, "原因": f"卡片还有 {len(r.errors)} 处没通过核对"})
            continue
        mine = [(c, claims[c], x) for c in ev for x in ev[c] if x["编号"] == pid] if claims else []
        notes.append({**row, "title": title, "html": card_html(card, title, mine)})
    data = {"tool": "lit_table build", "generated": time.strftime("%Y-%m-%dT%H:%M:%S"), "研究主题": topic,
            "Zotero": z, "notes": notes, "skipped": skipped}
    path.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    return data


def card_html(card: dict, title: str, evidence: list) -> str:
    """素材卡 → Zotero 笔记（第一行是笔记标题，再跑一次时按标题找到这条笔记更新）。"""
    e = lambda x: html.escape(str(x or "").strip())  # noqa: E731
    L = [f"<h1>{e(title)}</h1>"]
    layer, why = card.get("分类层"), card.get("分类理由")
    if str(layer or "").strip():
        L.append(f"<p><b>分类层：</b>{e(layer)}" + (f"。{e(why)}" if str(why or "").strip() else "") + "</p>")
    for f in FIELDS:
        v = card.get(f) if isinstance(card.get(f), dict) else {}
        if not str(v.get("概括", "")).strip():
            continue
        L += [f"<h2>{e(f)}</h2>", f"<p>{e(v['概括'])}</p>"]
        for q in v.get("原文") or []:
            if isinstance(q, dict) and str(q.get("摘录", "")).strip():
                page = f"（第 {e(q.get('页'))} 页）" if str(q.get("页", "")).strip() else ""
                L.append(f"<blockquote><p>{e(q['摘录'])}{page}</p></blockquote>")
    if str(card.get("与我的关系", "")).strip():
        L += ["<h2>与我的关系</h2>", f"<p>{e(card['与我的关系'])}</p>"]
    if evidence:
        L.append("<h2>证据</h2><ul>")
        for cid, text, x in evidence:
            extra = "，".join(y for y in (x["设计"], x["分析单位"], x["地区"]) if y)
            L.append(f"<li>{e(cid)} {e(text)}：<b>{e(x['方向'])}</b>" + (f"（{e(extra)}）" if extra else "")
                     + (f"。{e(x['说明'])}" if x["说明"] else "") + "</li>")
        L.append("</ul>")
    L.append(f"<p><i>文献素材表整理，摘录已逐字核对原文和页码（{time.strftime('%Y-%m-%d')}）。</i></p>")
    return "\n".join(L)


def obsidian_notes(folder: Path, out: Path, pdf_dir: Path, settings: dict, cards: dict, results: dict,
                   claims: dict | None = None):
    """核对通过的卡片写成 Obsidian 笔记（每篇一篇，外加一篇总览）。返回 zy_obsidian.Notes。"""
    import zy_obsidian as ob
    notes = ob.Notes(folder)
    topic = settings.get("研究主题", "")
    z = settings.get("Zotero") or {}
    gid = None if z.get("export") else z.get("group_id")
    papers = {p["编号"]: p for p in settings.get("文献", []) if p.get("状态") == "正常"}
    ev = evidence_items(cards, results, claims) if claims else {}
    ok = [pid for pid in sorted(papers) if results.get(pid) and results[pid].ok]
    skipped = [pid for pid in sorted(papers) if results.get(pid) and results[pid].filled and not results[pid].ok]
    bibs = {pid: bib_en(cards[pid] or {}) for pid in ok}
    cites = {pid: ob.cite(authors_list(bibs[pid].get("authors")), bibs[pid].get("year")) for pid in ok}
    names = dict(zip(ok, ob.unique([ob.safe_name(f"{cites[pid]} {bibs[pid].get('title') or papers[pid]['文件']}", 70)
                                    for pid in ok])))
    index = ob.safe_name(f"文献素材表总览｜{topic or out.name}", 60)
    today = time.strftime("%Y-%m-%d")

    for pid in ok:
        card, b, p = cards[pid] or {}, bibs[pid], papers[pid]
        zk = p.get("Zotero") if not z.get("export") else None
        pdf = pdf_dir / p["文件"]
        ztuple = (zk.get("att"), gid) if zk else None
        layer = str(card.get("分类层", "")).strip()
        fm = {"title": b.get("title", ""), "authors": authors_list(b.get("authors")), "year": b.get("year") or "",
              "journal": b.get("venue", ""), "doi": b.get("doi", ""), "arxiv": b.get("arxiv", ""),
              "分类层": layer, "研究主题": topic, "编号": pid,
              "zotero": ob.zotero_item(zk["key"], gid) if zk else "",
              "tags": ["文献卡片"] + ([ob.tag(f"分类层/{layer}")] if layer in LAYERS else []),
              "aliases": [cites[pid]]}
        L = [f"# {cites[pid]} {ob.one_line(b.get('title'))}", ""]
        meta = "，".join(str(x) for x in (b.get("venue"), b.get("year"),
                                          f"DOI {b['doi']}" if b.get("doi") else "") if x)
        if meta:
            L.append(meta)
        links = [notes.pdf(pdf, zotero=ztuple)] + ([f"[在 Zotero 里打开]({fm['zotero']})"] if zk else [])
        L += [" · ".join(links), "", f"汇总：{notes.link(index)}", ""]
        if (card.get("题录") or {}).get("题录来源") in ("首页", "", None):
            L += ["> [!warning] 题录照 PDF 首页填写，没经过数据库核实，引用前请核对。", ""]
        if layer:
            why = ob.one_line(card.get("分类理由"))
            L += [f"**分类层**：{layer}" + (f"。{why}" if why else ""), ""]
        for f in FIELDS:
            v = card.get(f) if isinstance(card.get(f), dict) else {}
            if not str(v.get("概括", "")).strip():
                continue
            L += [f"## {f}", "", ob.one_line(v["概括"]), ""]
            for q in v.get("原文") or []:
                if isinstance(q, dict) and str(q.get("摘录", "")).strip():
                    pg = str(q.get("页", "")).strip()
                    L += ob.quote(ob.one_line(q["摘录"]) + (f"（{notes.pdf(pdf, pg, zotero=ztuple)}）" if pg else ""))
                    L.append("")
        mine = [(c, claims[c], x) for c in ev for x in ev[c] if x["编号"] == pid] if claims else []
        if mine:
            L += ["## 证据", ""]
            for cid, text, x in mine:
                extra = "，".join(y for y in (x["设计"], x["分析单位"], x["地区"]) if y)
                L.append(f"- {cid} {ob.one_line(text)}：**{x['方向']}**" + (f"（{extra}）" if extra else "")
                         + (f"。{ob.one_line(x['说明'])}" if x["说明"] else ""))
            L.append("")
        L.append(f"*文献素材表整理，摘录已逐字核对原文和页码（{today}）。卡片内容要改，改「卡片」里的 JSON 再生成一次。*")
        rel = ob.one_line(card.get("与我的关系"))
        notes.write(names[pid], fm, "\n".join(L),
                    mine=f"**与我的关系**（AI 草稿，请改成自己的话）：{rel}" if rel else "")

    # 总览
    n_quotes = sum(len(results[pid].quotes) for pid in ok)
    L = ["# 文献素材表总览", ""] + ([f"研究主题：{topic}", ""] if topic else []) + [
         f"核对通过的 {len(ok)} 篇，摘录 {n_quotes} 句都已逐字核对原文和页码。"
         f"Excel：[文献素材表.xlsx]({(out / XLSX).resolve().as_uri()})", ""]
    def layer_of(pid):
        x = str((cards[pid] or {}).get("分类层", "")).strip()
        return x if x in LAYERS else ""

    for layer in LAYERS + [""]:
        ids = [pid for pid in ok if layer_of(pid) == layer]
        if not ids:
            continue
        L += [f"## {layer or '未分类'}（{len(ids)} 篇）", ""] + ([f"{LAYER_HELP[layer]}。", ""] if layer else [])
        for pid in ids:
            concl = ob.one_line(((cards[pid] or {}).get("核心结论") or {}).get("概括", ""))
            L.append(f"- {notes.link(names[pid], cites[pid])} {ob.one_line(bibs[pid].get('title'))}"
                     + (f"：{concl}" if concl else ""))
        L.append("")
    if claims:
        L += ["## 证据矩阵", "", "方向和研究设计是卡片里标注的，只统计这里整理过的文献，不等于这个领域的全部证据。", ""]
        for cid, text in claims.items():
            items = [x for x in ev.get(cid, []) if x["编号"] in names]
            def named(t):
                return re.sub(r"\bP\d+\b", lambda m: cites.get(m[0], m[0]), t)
            L += [f"### {cid} {ob.one_line(text)}", "", named(evidence_tally(items)), ""]
            L += [f"> [!note] {named(flag)}" for flag in evidence_flags(items)]
            if evidence_flags(items):
                L.append("")
            for x in items:
                extra = "，".join(y for y in (x["设计"], x["分析单位"], x["地区"]) if y)
                L.append(f"- **{x['方向']}** {notes.link(names[x['编号']], cites[x['编号']])}"
                         + (f"（{extra}）" if extra else "") + (f"：{ob.one_line(x['说明'])}" if x["说明"] else ""))
            L.append("")
    if skipped:
        L += ["## 还没通过核对、没写成笔记的", "", "、".join(skipped) + "。改好卡片、核对通过后再生成一次就会补上。", ""]
    notes.write(index, {"研究主题": topic, "tags": ["文献素材表"]}, "\n".join(L))
    notes.save()
    return notes


def write_ris(out: Path, cards: dict) -> int:
    entries = []
    for pid in sorted(cards):
        card = cards[pid] or {}
        b = bib_en(card)
        if not b.get("title"):
            continue
        if not b.get("verified_by") or b.get("verified_by") == "首页":
            b["note"] = "；".join(x for x in (b.get("note", ""), "题录照 PDF 首页填写，未经数据库核实") if x)
        entries.append(b)
    (out / RIS).write_text(ris(entries), encoding="utf-8")
    return len(entries)


def summary_md(settings: dict, cards: dict, results: dict, reasons: dict, problems: list[dict],
               n_ris: int, claims: dict | None = None) -> str:
    total = len(cards)
    filled = [p for p in cards if results[p].filled]
    bad = [p for p in filled if results[p].errors]
    warn = [p for p in filled if not results[p].errors and results[p].warnings]
    layers = {k: [p for p in filled if str((cards[p] or {}).get("分类层", "")).strip() == k] for k in LAYERS}
    nq = sum(len(results[p].quotes) for p in filled)
    nq_ok = sum(1 for p in filled for q in results[p].quotes if q.status == EXACT)
    out = [
        "# 文献素材表摘要", "",
        f"- 研究主题：{settings.get('研究主题') or '（未填写）'}",
        f"- 文献：{total} 篇已读取，{len(filled)} 篇已整理成卡片" + (f"，{total - len(filled)} 篇还没填写" if total > len(filled) else ""),
        f"- 分类：" + "，".join(f"{k}层 {len(v)} 篇" for k, v in layers.items()),
        f"- 原文摘录：{nq} 句，逐字核对一致 {nq_ok} 句",
        f"- 核对结果：{len(filled) - len(bad) - len(warn)} 篇全部通过，{len(warn)} 篇有提醒，{len(bad)} 篇还有要改的地方",
        f"- 参考文献：{n_ris} 条写入 {RIS}",
        "",
    ]
    if bad:
        out += ["## 还有要改的地方", ""]
        for p in bad:
            out.append(f"- **{p}**：")
            out += [f"  - {e}" for e in results[p].errors]
        out.append("")
    if warn:
        out += ["## 提醒", ""]
        for p in warn:
            out.append(f"- **{p}**：")
            out += [f"  - {w}" for w in results[p].warnings]
        out.append("")
    if claims:
        ev = evidence_items(cards, results, claims)
        marked = [p for p in filled if evidence_filled(cards[p] or {})]
        out += ["## 证据矩阵", "",
                f"{len(claims)} 个观点，{len(marked)} 篇文献标注了证据（见 {XLSX} 的「证据矩阵」）。"
                "方向和设计是按卡片标注统计的，请结合原文判断；矩阵只覆盖已整理的文献。", ""]
        for c, t in claims.items():
            out.append(f"- **{c} {t}**：{evidence_tally(ev[c])}")
            out += [f"  - ⚠ {f}" for f in evidence_flags(ev[c])]
        out.append("")
    spot = [p for p, r in reasons.items() if r == "随机抽查"]
    must = [p for p, r in reasons.items() if r != "随机抽查"]
    flagged = [p for p in sorted(set(warn) | set(bad)) if p in spot]
    out += ["## 请人工抽查", "",
            f"打开 {XLSX} 的「抽查表」，对照 PDF 原文核对以下文献的概括和摘录：", "",
            f"- 随机抽到：{'、'.join(sorted(spot)) or '无'}"
            + (f"（其中 {'、'.join(flagged)} 有提醒，抽查时一并看）" if flagged else "")]
    if must:
        out.append(f"- 有提醒、建议一并看：{'、'.join(sorted(must))}")
    out.append("")
    if problems:
        out += ["## 没有处理的文件", ""]
        out += [f"- {p['文件']}：{p['原因']}" + (f"。{p['怎么办']}" if p.get("怎么办") else "") for p in problems]
        out.append("")
    return "\n".join(out)
