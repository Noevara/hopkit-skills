"""毕业倒排的 Excel（里程碑、甘特图、每天打卡、每周复盘）。技能和工作台共用这一份（需要 openpyxl）。"""
from __future__ import annotations

import datetime as _dt
import sys
from pathlib import Path
from typing import Optional

sys.path.insert(0, str(Path(__file__).resolve().parent))
import grad_core as gc  # noqa: E402

STATUS = {"done": "已完成", "late": "已过最晚时间", "risk": "可能赶不上", "soon": "快到了", "ok": "还有时间"}
COLORS = {"thesis": "7C9CBF", "paper": "8FBF8F", "wait": "D9D9D9", "node": "E06666"}
KIND_NAME = {"thesis": "学位论文", "paper": "小论文", "wait": "等待（送审、审稿）", "node": "节点"}
MAX_MONTHS = 60


def _months(a: _dt.date, b: _dt.date) -> list[_dt.date]:
    out, d = [], _dt.date(a.year, a.month, 1)
    while d <= b and len(out) < MAX_MONTHS:
        out.append(d)
        d = _dt.date(d.year + (d.month == 12), d.month % 12 + 1, 1)
    return out


def _gantt_sheet(wb, p: dict, sch: dict, now: _dt.date) -> None:
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    rows = gc.gantt(p, sch, now)
    g = wb.create_sheet("甘特图")
    if not rows:
        return
    start = min([now] + [r["start"] for r in rows])
    months = _months(start, max(r["end"] for r in rows))
    g.append(["事项", "开始", "结束"] + [f"{m.year % 100:02d}/{m.month}" for m in months])
    cur = Side(style="medium", color="C00000")
    for i, r in enumerate(rows, 2):
        g.cell(i, 1, r["name"])
        g.cell(i, 2, gc.iso(r["start"]))
        g.cell(i, 3, gc.iso(r["end"]))
        for j, m in enumerate(months):
            nxt = _dt.date(m.year + (m.month == 12), m.month % 12 + 1, 1)
            c = g.cell(i, 4 + j)
            if r["start"] < nxt and r["end"] >= m:
                c.fill = PatternFill("solid", fgColor=COLORS[r["kind"]])
                if r["kind"] == "node":
                    c.value = "◆"
                    c.font = Font(color="FFFFFF", bold=True)
                    c.alignment = Alignment(horizontal="center")
            if m.year == now.year and m.month == now.month:
                c.border = Border(left=cur, right=cur)
    for c in g[1]:
        c.font = Font(bold=True)
    tc = g.cell(1, 4 + next(j for j, m in enumerate(months) if (m.year, m.month) == (now.year, now.month)))
    tc.font = Font(bold=True, color="C00000")
    g.column_dimensions["A"].width = 28
    g.column_dimensions["B"].width = g.column_dimensions["C"].width = 11
    from openpyxl.utils import get_column_letter
    for j in range(len(months)):
        g.column_dimensions[get_column_letter(4 + j)].width = 5.5
    g.freeze_panes = "D2"
    n = len(rows) + 3
    g.cell(n, 1, "颜色：").font = Font(bold=True)
    for k, (kind, name) in enumerate(KIND_NAME.items()):
        c = g.cell(n + 1 + k, 1, name)
        c.fill = PatternFill("solid", fgColor=COLORS[kind])
    g.cell(n + 6, 1, "红框是这个月。每格是一个月；日子都是按你填的要求倒推的「最晚」日子，以学院通知为准。")


def export_xlsx(rows: dict, plan: Optional[dict], now: _dt.date, dest: Path) -> None:
    """rows：{"day": [...], "week": [...]}；plan 为空时里程碑和甘特图两页只有表头。"""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font

    wb = Workbook()
    ws = wb.active
    ws.title = "里程碑"
    ws.append(["最晚日期", "节点", "状态", "还有几天", "说明"])
    sch = gc.schedule(plan, 0, now) if plan else None
    if sch:
        for m in sch["milestones"]:
            ws.append([gc.iso(m["date"]), m["name"], STATUS[m["status"]], m["days"], m["note"]])
        _gantt_sheet(wb, plan, sch, now)
    d = wb.create_sheet("每天打卡")
    d.append(["日期", "做了什么", "卡在哪", "明天做什么", "深度工作（小时）", "时间黑洞"])
    for e in sorted(rows.get("day") or [], key=lambda e: e["date"]):
        d.append([e["date"], e.get("done", ""), e.get("stuck", ""), e.get("next", ""), e.get("deep_h", 0),
                  "、".join(e.get("holes") or [])])
    w = wb.create_sheet("每周复盘")
    w.append(["这周（周一）", "最满意的一件事", "下周最重要的三件事", "需要找人帮忙的", "其他"])
    for e in sorted(rows.get("week") or [], key=lambda e: e["week"]):
        w.append([e["week"], e.get("best", ""), "\n".join(e.get("top3") or []), e.get("ask", ""), e.get("note", "")])
    for sh, widths in ((ws, [12, 30, 14, 10, 60]), (d, [12, 40, 30, 30, 10, 24]), (w, [12, 30, 40, 30, 30])):
        for i, wd in enumerate(widths):
            sh.column_dimensions[chr(65 + i)].width = wd
        for c in sh[1]:
            c.font = Font(bold=True)
        for row in sh.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        sh.freeze_panes = "A2"
    dest.parent.mkdir(parents=True, exist_ok=True)
    wb.save(dest)
