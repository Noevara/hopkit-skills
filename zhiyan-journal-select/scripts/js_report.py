"""生成结果：选刊报告.docx、候选期刊对比表.xlsx、Cover letter 草稿.docx、目标期刊.md。"""

from __future__ import annotations

import math
import shutil
import time
import unicodedata
from datetime import date, timedelta
from pathlib import Path

from js_check import USER_FIELDS
from mr_search import ref_full

DOCX = "选刊报告.docx"
XLSX = "候选期刊对比表.xlsx"
COVER = "Cover letter 草稿.docx"
TARGET = "目标期刊.md"
TIER_ORDER = {"冲刺": 0, "匹配": 1, "保底": 2}
TIER_FILL = {"冲刺": "F8CBAD", "匹配": "C6E0B4", "保底": "BDD7EE"}
DISCLAIMER = ("本报告根据公开数据（OpenAlex、Crossref、PubMed、期刊官网）和稿件内容整理，用来缩小选刊范围、准备投稿，"
              "不预测能否录用。影响因子、分区、收录状态、版面费和投稿要求以官方最新信息为准，投稿前请逐项核实。")
VERIFY = [
    "影响因子和 JCR 分区：Clarivate Journal Citation Reports（jcr.clarivate.com，学校图书馆一般有权限）。",
    "中科院分区：中国科学院文献情报中心期刊分区表（fenqubiao.com）。学校认定的分区口径以本校文件为准。",
    "是否被 SCI / SSCI 收录：Clarivate Master Journal List（mjl.clarivate.com）。EI 收录看 Engineering Village 的期刊列表。",
    "预警期刊：中国科学院文献情报中心发布的《国际期刊预警名单》，以及本校的期刊黑名单。",
    "OA 期刊资质：DOAJ（doaj.org）。版面费以期刊官网的 Article Processing Charge 页面为准，减免政策也在那里。",
    "投稿要求（篇幅、格式、是否接受预印本、数据共享政策）：期刊官网的 Guide for Authors / Author Guidelines。",
]
NOTES = [
    "「近两年篇均被引」是 OpenAlex 按期刊近两年论文算的平均被引，和 JCR 影响因子口径不同，数值也会不同，只能横向粗比。",
    "审稿周期取自近两年已发表论文标注的收稿、录用日期（Crossref 或 PubMed），是中位数：一半论文比它快，一半比它慢；"
    "包含作者修改的时间；被拒稿件的时间没有公开数据。没有这类日期的期刊显示「没取到」。",
    "「含中国机构作者占比」按 OpenAlex 的作者机构国家统计，只作参考。",
    "候选期刊来自 OpenAlex 检索：近几年发过和稿件相近论文的期刊才会出现。没出现的期刊不代表不合适，可以用 add 加进来再评估。",
]


def _cycle(p: dict) -> tuple[int | None, int | None]:
    t = (p or {}).get("审稿周期") or {}
    return t.get("收稿到录用中位天数"), t.get("录用到上线中位天数")


def _user(e: dict) -> str:
    u = e.get("用户") or {}
    return "；".join(f"{k} {u[k]}" for k in USER_FIELDS if u.get(k))


def collect(res, ctx, settings: dict, search: dict, title: str) -> dict:
    J = ctx.J
    works = {w["编号"]: w for w in search.get("works", []) if w.get("编号")}
    recs = []
    for r in sorted(res.recs, key=lambda r: TIER_ORDER.get(r["分层"], 1)):
        e = J[r["期刊"]]
        recs.append({**r, "画像": e.get("画像") or {}, "用户": _user(e), "范围网址": (e.get("范围") or {}).get("网址", "")})
    by = {r["期刊"]: r for r in recs}
    today = date.today()
    c = settings.get("约束") or {}
    dl = date.fromisoformat(c["截止时间"]) if c.get("截止时间") else None
    timeline = []
    for k, j in enumerate(res.plan.get("顺序", []), 1):
        r = by[j]
        acc, onl = _cycle(r["画像"])
        if acc is None:
            note, eta = "审稿周期没取到，请看期刊官网公布的平均审稿时间", None
        else:
            eta = today + timedelta(days=acc)
            note = f"收稿到录用中位 {acc} 天" + (f"，录用到上线中位 {onl} 天" if onl is not None else "")
        fit = ""
        if dl and eta:
            fit = "中位数在截止前" if eta <= dl else "中位数已超过截止时间"
        timeline.append({"序号": k, "编号": j, "期刊": r["名称"], "分层": r["分层"], "收稿到录用": acc, "录用到上线": onl,
                         "预计录用": eta.isoformat() if eta else "", "周期说明": note, "截止": fit})
    deadline_note = ""
    if dl:
        first = timeline[0] if timeline else None
        if first and first["预计录用"]:
            deadline_note = (f"截止时间 {dl.isoformat()}：如果今天投第一本（{first['期刊']}）并按中位时间录用，约 {first['预计录用']} 录用，"
                             + ("在截止前。" if first["截止"] == "中位数在截止前" else "已经晚于截止时间，要考虑先投审稿更快的期刊。")
                             + "被拒后转投还要再加上前一本的审稿时间和改格式的时间。")
        else:
            deadline_note = f"截止时间 {dl.isoformat()}：第一本期刊没有审稿周期数据，请到官网查平均审稿时间后自己估算。"
    cited = [works[x] for x in res.cited if x in works]
    return {"title": res.summary.get("题目") or title, "summary": res.summary, "settings": settings, "recs": recs,
            "rejects": res.rejects, "plan": res.plan, "timeline": timeline, "deadline_note": deadline_note,
            "reviewers": res.reviewers, "cover": res.cover, "cited": cited, "works": works, "J": J}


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
            run = cells[i].paragraphs[0].add_run("" if v is None else str(v))
            run.font.size = Pt(9)
            if fills and fills[k] and fills[k][0] == i:
                _shade(cells[i], fills[k][1])
    if widths:
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Cm(w)
    return t


def _gray(doc, text: str, size: float = 9):
    from docx.shared import Pt, RGBColor

    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.font.color.rgb = RGBColor(0x60, 0x60, 0x60)
    return p


def _kv(doc, k: str, v: str):
    if not v:
        return
    p = doc.add_paragraph()
    p.add_run(f"{k}：").bold = True
    p.add_run(str(v))


def _quote(doc, head: str, text: str):
    from docx.shared import Pt

    p = doc.add_paragraph(style="Quote") if "Quote" in [s.name for s in doc.styles] else doc.add_paragraph()
    if head:
        run = p.add_run(head)
        run.font.size = Pt(9)
    run = p.add_run(text)
    run.italic = True
    run.font.size = Pt(9.5)


def _cyc_short(p: dict) -> str:
    acc, onl = _cycle(p)
    if acc is None:
        return "没取到"
    return f"{acc} 天" + (f"（+上线 {onl} 天）" if onl is not None else "")


def _data_rows(p: dict, user: str) -> list[list[str]]:
    if p.get("手动"):
        return [["数据", "手动添加的期刊，程序没有数据，请查期刊官网"]] + ([["用户提供", user]] if user else [])
    yrs = p.get("年发文") or {}
    t = p.get("审稿周期") or {}
    rows = [["出版社", p.get("出版社") or ""], ["ISSN", "、".join(p.get("ISSN") or [])], ["主页", p.get("主页") or ""],
            ["费用", p.get("费用") or ""],
            ["年发文", "，".join(f"{y}：{n}" for y, n in yrs.items())],
            ["近三年论文结构", f"研究论文 {p.get('近三年研究论文', 0)} 篇，综述 {p.get('近三年综述', 0)} 篇"],
            ["近两年篇均被引（OpenAlex）", str(p.get("近两年篇均被引"))], ["h 指数（OpenAlex）", str(p.get("h指数"))]]
    if p.get("中国机构作者占比") is not None:
        rows.append(["含中国机构作者", f"{p['中国机构作者占比'] * 100:.1f}%"])
    rows.append(["近五年撤稿", str(p.get("近五年撤稿")) if p.get("近五年撤稿") is not None else "没查到"])
    if t:
        rows.append(["审稿周期", f"收稿到录用中位 {t['收稿到录用中位天数']} 天（中间一半 {t['收稿到录用四分位'][0]}～"
                              f"{t['收稿到录用四分位'][1]} 天，{t['来源']} {t['样本']} 篇）"
                     + (f"；录用到上线中位 {t['录用到上线中位天数']} 天" if t.get("录用到上线中位天数") is not None else "")])
    else:
        rows.append(["审稿周期", "没取到"])
    if user:
        rows.append(["用户提供", user])
    return rows


def write_docx(out: Path, data: dict) -> Path:
    from docx import Document
    from docx.shared import RGBColor

    s, sm = data["settings"], data["summary"]
    doc = Document()
    _set_cjk(doc)
    doc.add_heading("选刊与投稿建议", level=0)
    p = doc.add_paragraph()
    r = p.add_run(DISCLAIMER)
    r.italic = True
    r.font.color.rgb = RGBColor(0x80, 0x80, 0x80)
    _kv(doc, "题目", data["title"])
    _kv(doc, "稿件类型", sm.get("稿件类型"))
    _kv(doc, "学科", sm.get("学科"))
    if s.get("模式") == "摘要":
        _kv(doc, "依据", "只有题目和摘要，档次对比较粗")
    c = s.get("约束") or {}
    cons = []
    if c.get("截止时间"):
        cons.append(f"最晚 {c['截止时间']} 录用")
    if c.get("APC预算美元") is not None:
        cons.append(f"版面费预算 ${c['APC预算美元']:,}")
    if c.get("OA"):
        cons.append(f"OA：{c['OA']}")
    if c.get("排除出版社"):
        cons.append("不考虑：" + "、".join(c["排除出版社"]))
    if c.get("其他要求"):
        cons.append(c["其他要求"])
    _kv(doc, "投稿要求", "；".join(cons) or "未提供")
    _kv(doc, "生成时间", time.strftime("%Y-%m-%d %H:%M"))

    doc.add_heading("稿件概况", level=1)
    _kv(doc, "研究问题", sm.get("研究问题"))
    _kv(doc, "主要贡献", sm.get("主要贡献"))
    for q in sm.get("证据") or []:
        _quote(doc, f"第 {q['段']} 段：", q["原文"])

    doc.add_heading("推荐一览", level=1)
    _gray(doc, "分层说明：冲刺 = 对口但档次高于稿件目前的水平，值得一试；匹配 = 对口且档次相当，首选；保底 = 对口、门槛较低或审稿较快。"
               "分层是按对口程度和刊内相近论文的对比判断的，不是录用概率。")
    recs = data["recs"]
    _table(doc, ["分层", "期刊", "出版社", "费用", "收稿到录用（中位）", "近两年篇均被引", "用户提供的指标", "提示"],
           [[r["分层"], f"{r['期刊']} {r['名称']}", r["画像"].get("出版社", ""), r["画像"].get("费用", "") or "查官网",
             _cyc_short(r["画像"]), r["画像"].get("近两年篇均被引", ""), r["用户"], f"{len(r['风险'])} 条" if r["风险"] else ""] for r in recs],
           [1.2, 4, 2.6, 3.6, 2.2, 1.6, 2.4, 1], [(0, TIER_FILL.get(r["分层"], "FFFFFF")) for r in recs])

    doc.add_heading("投稿计划", level=1)
    for row in data["timeline"]:
        doc.add_paragraph(f"{row['序号']}. {row['期刊']}（{row['编号']}，{row['分层']}）")
    doc.add_paragraph(data["plan"].get("说明", ""))
    _table(doc, ["顺序", "期刊", "收稿到录用中位", "录用到上线中位", "今天投稿、按中位时间录用", "和截止时间比"],
           [[row["序号"], row["期刊"], f"{row['收稿到录用']} 天" if row["收稿到录用"] is not None else "没取到",
             f"{row['录用到上线']} 天" if row["录用到上线"] is not None else "", row["预计录用"], row["截止"]]
            for row in data["timeline"]], [1.2, 4.5, 2.5, 2.5, 3.5, 3])
    if data["deadline_note"]:
        doc.add_paragraph(data["deadline_note"])
    _gray(doc, "时间按各刊近两年已发表论文的中位数估算，一半论文比它慢；包含作者修改时间；被拒稿件的时间没有公开数据。")

    for r in recs:
        p = r["画像"]
        doc.add_heading(f"{r['分层']}｜{r['名称']}（{r['期刊']}）", level=1)
        _kv(doc, "为什么对口", r["对口理由"])
        if r["范围原文"]:
            doc.add_heading("期刊 Aims & Scope 原文", level=3)
            for q in r["范围原文"]:
                _quote(doc, "", q)
            if r["范围网址"]:
                _gray(doc, f"来源：{r['范围网址']}")
        if r["稿件证据"]:
            doc.add_heading("稿件里对应的内容", level=3)
            for q in r["稿件证据"]:
                _quote(doc, f"第 {q['段']} 段：", q["原文"])
        if r["相近论文"]:
            doc.add_heading("刊内近期相近论文", level=3)
            for lid in r["相近论文"]:
                w = data["works"].get(lid)
                if w:
                    doc.add_paragraph(f"{lid}　{ref_full(w)}")
        _kv(doc, "档次对比", r["档次对比"])
        _kv(doc, "风险与注意", r["风险与注意"])
        for f in r["风险"]:
            _gray(doc, f"程序提示：{f}")
        _kv(doc, "投稿栏目", r["文章类型"])
        _kv(doc, "投这本刊要改的地方", r["要改的地方"])
        doc.add_heading("期刊数据", level=3)
        _table(doc, ["项目", "内容"], _data_rows(p, r["用户"]), [4, 12])

    if data["rejects"]:
        doc.add_heading("评估过但不推荐", level=1)
        _table(doc, ["期刊", "理由"], [[f"{x['期刊']} {x['名称']}", x["理由"]] for x in data["rejects"]], [5, 11])

    if data["reviewers"]:
        doc.add_heading("推荐审稿人（候选）", level=1)
        _table(doc, ["姓名", "依据论文", "说明"],
               [[x["姓名"], "；".join(f"{lid} {data['works'][lid]['题目'][:80]}" for lid in x["依据"] if lid in data["works"]),
                 x["说明"]] for x in data["reviewers"]], [3, 7, 6])
        doc.add_paragraph("填写前逐一核实：近 3～5 年没有和任何作者合作发表过论文、不在同一单位、不是导师或学生关系，"
                          "也没有其他利益冲突；单位和邮箱到对方最新论文或机构主页上查，不要用私人邮箱。"
                          "推荐审稿人只是建议，编辑不一定采用；也可以说明希望回避的审稿人。")

    doc.add_heading("数据说明", level=1)
    for n in NOTES:
        doc.add_paragraph(n, style="List Bullet")
    doc.add_heading("投稿前去哪里核实", level=2)
    for n in VERIFY:
        doc.add_paragraph(n, style="List Bullet")
    if data["cited"]:
        doc.add_heading("引用的论文", level=1)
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


MANUAL_COLS = ("影响因子", "JCR分区", "中科院分区", "我的备注")


def _read_manual(path: Path) -> dict:
    """旧表里用户手填的列，按期刊编号保留。"""
    from openpyxl import load_workbook

    out = {}
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return out
    try:
        for name in ("推荐", "全部候选"):
            if name not in wb.sheetnames:
                continue
            rows = list(wb[name].iter_rows(values_only=True))
            h = [str(x or "") for x in rows[0]] if rows else []
            for r in rows[1:]:
                d = dict(zip(h, r))
                j = str(d.get("编号") or "")
                vals = {k: d.get(k) for k in MANUAL_COLS if d.get(k) not in (None, "")}
                if j and vals:
                    out.setdefault(j, {}).update(vals)
    finally:
        wb.close()
    return out


def write_excel(out: Path, data: dict) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    path = out / XLSX
    manual = {}
    if path.exists():
        manual = _read_manual(path)
        bak = out / ".cache" / "旧版"
        bak.mkdir(parents=True, exist_ok=True)
        shutil.copy2(path, bak / f"候选期刊对比表_{time.strftime('%Y%m%d_%H%M%S')}.xlsx")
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
        ws.append(["" if v is None else v for v in vals])
        row = ws.max_row
        for c in ws[row]:
            c.alignment = wrap
        h = max(_lines(str(v if v is not None else ""), w) for v, w in zip(vals, widths)) * 15.5 + 4
        ws.row_dimensions[row].height = min(409, max(18, h))
        return row

    def metric(j, e, k):
        u = e.get("用户") or {}
        return u.get(k) or (manual.get(j) or {}).get(k, "")

    J = data["J"]
    last = str(date.today().year - 1)
    ws = wb.active
    ws.title = "推荐"
    heads = ["分层", "编号", "期刊", "出版社", "ISSN", "费用", "APC美元", "收稿到录用中位天数", "录用到上线中位天数",
             "近两年篇均被引", "h指数", f"{last}年发文", "近三年研究论文", "近三年综述", "含中国机构作者占比", "近五年撤稿",
             "影响因子", "JCR分区", "中科院分区", "程序提示", "主页", "我的备注"]
    widths = [7, 6, 30, 20, 20, 30, 9, 10, 10, 9, 7, 9, 9, 8, 10, 8, 9, 9, 10, 40, 30, 24]
    header(ws, heads, widths)
    for r in data["recs"]:
        p, e, j = r["画像"], J[r["期刊"]], r["期刊"]
        acc, onl = _cycle(p)
        row = put(ws, [r["分层"], j, r["名称"], p.get("出版社", ""), "、".join(p.get("ISSN") or []), p.get("费用", ""),
                       p.get("APC美元"), acc, onl, p.get("近两年篇均被引"), p.get("h指数"), (p.get("年发文") or {}).get(last),
                       p.get("近三年研究论文"), p.get("近三年综述"),
                       f"{p['中国机构作者占比'] * 100:.1f}%" if p.get("中国机构作者占比") is not None else "",
                       p.get("近五年撤稿"), metric(j, e, "影响因子"), metric(j, e, "JCR分区"), metric(j, e, "中科院分区"),
                       "\n".join(r["风险"]), p.get("主页", ""), (manual.get(j) or {}).get("我的备注", "")], widths)
        ws.cell(row, 1).fill = PatternFill("solid", fgColor=TIER_FILL.get(r["分层"], "FFFFFF"))
    ws.freeze_panes = "D2"

    verdict = {r["期刊"]: f"推荐（{r['分层']}）" for r in data["recs"]}
    verdict.update({x["期刊"]: "不推荐" for x in data["rejects"]})
    reason = {x["期刊"]: x["理由"] for x in data["rejects"]}
    ws2 = wb.create_sheet("全部候选")
    h2 = ["编号", "期刊", "出版社", "来源", "检索排名", "命中篇数", "参考文献引用", "结论", "不推荐理由", "费用", "近两年篇均被引",
          f"{last}年发文", "影响因子", "JCR分区", "中科院分区", "我的备注"]
    w2 = [6, 32, 20, 9, 8, 8, 9, 11, 36, 30, 9, 9, 9, 9, 10, 24]
    header(ws2, h2, w2)

    def key(j):
        rk = (J[j].get("统计") or {}).get("排名")
        return (rk is None, rk or 0, int(j[1:]))

    for j in sorted(J, key=key):
        e = J[j]
        st = e.get("统计") or {}
        meta = e.get("元数据") or {}
        p = e.get("画像") or {}
        by_year = {str(x["year"]): x["works_count"] for x in meta.get("counts_by_year") or []}
        stats = meta.get("summary_stats") or {}
        cited = stats.get("2yr_mean_citedness")
        put(ws2, [j, e.get("期刊", ""), meta.get("host_organization_name") or p.get("出版社", ""), e.get("来源", ""),
                  st.get("排名"), st.get("命中篇数"), st.get("参考文献引用") or "",
                  verdict.get(j, "已做画像，未下结论" if p else "未评估"), reason.get(j, ""),
                  p.get("费用", ""), round(cited, 2) if cited is not None else "", by_year.get(last),
                  metric(j, e, "影响因子"), metric(j, e, "JCR分区"), metric(j, e, "中科院分区"),
                  (manual.get(j) or {}).get("我的备注", "")], w2)
    ws2.freeze_panes = "C2"
    ws2.auto_filter.ref = f"A1:{get_column_letter(len(h2))}{ws2.max_row}"

    ws3 = wb.create_sheet("相近论文")
    h3 = ["期刊编号", "期刊", "论文编号", "题目", "作者", "年份", "被引", "DOI"]
    w3 = [8, 28, 8, 60, 36, 7, 7, 30]
    header(ws3, h3, w3)
    for r in data["recs"]:
        for lid in r["画像"].get("相近论文") or []:
            w = data["works"].get(lid)
            if w:
                au = w.get("作者") or []
                put(ws3, [r["期刊"], r["名称"], lid, w["题目"], ", ".join(au[:6]) + (" 等" if len(au) > 6 else ""),
                          w.get("年份"), w.get("被引"), w.get("DOI") or ""], w3)
    ws3.freeze_panes = "D2"

    ws4 = wb.create_sheet("说明")
    ws4.column_dimensions["A"].width = 110
    lines = [("候选期刊对比表 · 使用说明", True), (DISCLAIMER, False), (f"稿件：{data['title']}", False),
             (f"生成时间：{time.strftime('%Y-%m-%d %H:%M')}", False), ("", False),
             ("「推荐」：推荐的期刊和关键数据，按冲刺、匹配、保底排列。", False),
             ("「全部候选」：检索汇总出的全部候选期刊，以及评估结论。检索排名只说明近几年常发这类论文，不是期刊档次。", False),
             ("「相近论文」：各推荐期刊近几年发表的、和稿件相近的论文，可以下载来对照写法和篇幅。", False),
             ("「影响因子」「JCR分区」「中科院分区」只显示你提供的数值（import 导入或直接填在这张表里），程序不提供这些数据；"
              "「我的备注」由你填。重新生成时这几列会保留。", False), ("", False)]
    lines += [(n, False) for n in NOTES] + [("", False), ("投稿前去哪里核实：", True)] + [(n, False) for n in VERIFY]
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


# ---------- Cover letter ----------

def write_cover(out: Path, data: dict) -> Path:
    from docx import Document
    from docx.shared import Pt, RGBColor

    cl = data["cover"]
    doc = Document()
    _set_cjk(doc)
    p = doc.add_paragraph()
    run = p.add_run(f"草稿：写给 {cl['名称']}。投稿前请核对期刊对 cover letter 的要求（有的期刊要求写明稿件类型、字数、"
                    "利益冲突声明、是否投过别处），把方括号里的内容换成实际信息，删掉这一段。稿件里的数字已和稿件核对过。")
    run.italic = True
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(0x80, 0x80, 0x80)
    for para in [x.strip() for x in cl["正文"].split("\n") if x.strip()]:
        doc.add_paragraph(para)
    path = out / COVER
    doc.save(str(path))
    return path


# ---------- 目标期刊.md ----------

def write_target(out: Path, data: dict) -> Path:
    by = {r["期刊"]: r for r in data["recs"]}
    lines = ["# 目标期刊", "", f"稿件：{data['title']}", "", "按投稿顺序：", ""]
    for row in data["timeline"]:
        r = by[row["编号"]]
        p = r["画像"]
        lines += [f"## {row['序号']}. {r['名称']}（{r['分层']}）", ""]
        if p.get("ISSN"):
            lines.append(f"- ISSN：{'、'.join(p['ISSN'])}")
        if p.get("主页"):
            lines.append(f"- 主页：{p['主页']}")
        if p.get("费用"):
            lines.append(f"- 费用：{p['费用']}")
        lines += [f"- 投稿栏目：{r['文章类型']}", f"- 审稿周期：{row['周期说明']}"]
        if r["要改的地方"]:
            lines.append(f"- 投这本刊要改的地方：{r['要改的地方']}")
        lines.append("")
    first = data["timeline"][0]["期刊"] if data["timeline"] else ""
    lines += ["## 接下来", "",
              f"1. 到 {first} 官网下载作者指南（Guide for Authors），存成 txt，用「投稿前格式自查」技能对照检查稿件（--guidelines 指定这个 txt）。",
              f"2. 用「投稿前模拟审稿」技能按这本期刊的标准预审一遍：extract 时加 --journal \"{first}\"。",
              "3. 修改 Cover letter 草稿，核实推荐审稿人的单位、邮箱和利益冲突。",
              "4. 投稿前按选刊报告最后的「投稿前去哪里核实」核对影响因子、分区、收录状态和版面费。", ""]
    path = out / TARGET
    path.write_text("\n".join(lines), encoding="utf-8")
    return path
