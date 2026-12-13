"""投票计票统计：读选票表（票号、投票人、各候选人选项，宽表一行一张票，或一票一人的长表），
按选举规则（应选人数、每票最多选几人、过半口径）判废票（超选、空白、票号重复、候选人不在名单里），
算各候选人得票、得票率、是否过半，判定当选、差额和并列；并列影响当选时只标「需另行投票」，不替人决定。
出《计票结果.xlsx》（汇总、选票明细、废票清单）和《计票报告.docx》。
全部在本机算，不联网、不调模型。工具只做统计，结果以监票人和选举委员会确认为准。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("计票只按选票表上的勾选算：废票判定、过半口径按事先公布的选举办法执行，同一张票人工复核过再录；"
            "并列、差额和当选名单以监票人、选举委员会确认的结果为准，工具不替人做决定。")

MARK_YES = {"1", "√", "✓", "✔", "●", "○", "■", "是", "对", "有", "选中", "同意", "y", "yes", "v", "x",
            "勾", "选", "划", "t", "true"}
MARK_NO = {"", "0", "否", "不", "无", "空", "-", "—", "–", "/", "n", "no", "×", "✗", "❌", "不选", "未选",
           "f", "false"}

ALIASES = {
    "no": ("票号", "选票号", "选票编号", "票编号", "编号", "序号", "选票序号", "ballot", "no"),
    "voter": ("投票人", "投票人姓名", "选民", "代表", "姓名", "单位", "部门", "代表团", "小组", "选区"),
    "cand": ("候选人", "被选举人", "候选", "选项", "候选对象", "被选人"),
    "note": ("备注", "说明", "投票时间", "日期", "签名", "签字", "记录人"),
}
ROLE_ORDER = ["no", "voter", "cand", "note"]
ROLE_NAME = {"no": "票号", "voter": "投票人", "cand": "候选人", "note": "备注"}

SKIP_HEAD = ("序号", "时间", "日期", "签名", "合计", "小计", "总数", "统计", "备注说明")

RULES = {"gt": "得票 > 有效票 ÷ 2", "ge": "得票 ≥ 有效票 ÷ 2", "attendees": "得票 > 应到人数 ÷ 2"}


# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect(headers):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in ROLE_ORDER:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in ALIASES[role]:
                found[role] = i
                used.add(i)
                break
    cand = []
    for ri, role in enumerate(ROLE_ORDER):
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            hit = [a for a in ALIASES[role] if a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found, used


def find_header(rows):
    for i, r in enumerate(rows[:20]):
        cols, _ = detect(r)
        if "no" in cols or "cand" in cols:
            return i, cols
    raise hk.UserError("前 20 行里找不到表头：请把「票号」「候选人」这类列名写在一行里，别合并单元格")


def open_rows(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return [("CSV", [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)])]
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        if sheet:
            if sheet not in wb.sheetnames:
                raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(wb.sheetnames)}")
            names = [sheet]
        else:
            names = [n for n in wb.sheetnames if not norm(n).startswith("填写说明")]
        out = [((n, [list(r) for r in wb[n].iter_rows(values_only=True)][:20000])) for n in names]
        out = [(n, rows) for n, rows in out if rows]
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


def is_mark(v):
    """勾选判定：1/√/是/选中 算选了，空/0/否/× 算没选；认不出的非空值也按选了算，并在 check 里提醒"""
    if v is None or isinstance(v, bool):
        return bool(v)
    if isinstance(v, (int, float)):
        return v != 0
    s = norm(v)
    if s in MARK_NO:
        return False
    if s in MARK_YES:
        return True
    return True


def cell_text(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


# ---------- 读选票 ----------

def parse_ballots(rows, hrow, cols, used):
    """宽表：一行一张票，每个候选人一列；长表：一行一个勾选，同一票号多行"""
    header = rows[hrow] or []
    long_mode = "cand" in cols
    if long_mode:
        ci = cols["cand"]
        ballots, order = {}, []
        for i in range(hrow + 1, len(rows)):
            row = rows[i] or []
            no = cell_text(row[cols["no"]]) if cols.get("no") is not None and cols["no"] < len(row) else ""
            who = cell_text(row[cols["voter"]]) if cols.get("voter") is not None and cols["voter"] < len(row) else ""
            val = cell_text(row[ci]) if ci < len(row) else ""
            if not (no or who or val):
                continue
            key = norm(no) or f"第{i + 1}行"
            if key not in ballots:
                ballots[key] = {"no": no or f"行{i + 1}", "voter": who, "marks": [], "row": i + 1}
                order.append(key)
            for part in re.split(r"[、,，;；/／\s]+", val):
                if part and part not in ballots[key]["marks"]:
                    ballots[key]["marks"].append(part)
        got = list(ballots[k] for k in order)
        cands = list(dict.fromkeys(m for b in got for m in b["marks"]))
        return got, cands

    cand_idx = [(i, cell_text(header[i])) for i in range(len(header))
                if i not in used and cell_text(header[i]) and norm(header[i]) not in SKIP_HEAD]
    cands = [t for _, t in cand_idx]
    ballots = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        no = cell_text(row[cols["no"]]) if cols.get("no") is not None and cols["no"] < len(row) else ""
        who = cell_text(row[cols["voter"]]) if cols.get("voter") is not None and cols["voter"] < len(row) else ""
        marks = [name for j, name in cand_idx if j < len(row) and is_mark(row[j])]
        if not (no or who or marks):
            continue
        ballots.append({"no": no or f"行{i + 1}", "voter": who, "marks": marks, "row": i + 1})
    return ballots, cands


def sample_sheet(books):
    best = None
    for name, rows in books:
        try:
            hrow, cols = find_header(rows)
            _, used = detect(rows[hrow])
            _b, cands = parse_ballots(rows, hrow, cols, used)
            sc = len(cands) + (4 if "no" in cols else 0) + (2 if "voter" in cols else 0)
        except hk.UserError:
            continue
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    if best is None:
        raise hk.UserError("没找到能当选票的表：要有「票号」列，候选人按列排或有一列「候选人」")
    return best[1], best[2], best[3], best[4]


# ---------- 计票 ----------

def classify(raw, cands, max_mark):
    """判废：返回 (有效票列表, 废票列表)"""
    seen, good, bad = {}, [], []
    cs = set(cands)
    for b in raw:
        reasons, marks = [], []
        for m in b["marks"]:
            if m not in cs:
                reasons.append(f"候选人「{m}」不在名单里")
            elif m not in marks:
                marks.append(m)
        key = norm(b["no"])
        if key and key in seen:
            reasons.append(f"票号重复（第一次出现见第 {seen[key]} 行）")
        elif key:
            seen[key] = b["row"]
        if not marks and not reasons:
            reasons.append("空白票（一个候选人都没选）")
        if len(marks) > max_mark:
            reasons.append(f"超选（选了 {len(marks)} 人，每票最多 {max_mark} 人）")
        if reasons:
            bad.append({**b, "marks": marks, "why": reasons})
        else:
            good.append({**b, "marks": marks})
    return good, bad


def threshold_text(rule, valid, attendees):
    if rule == "ge":
        need = (valid + 1) // 2
        return f"得票 ≥ 有效票 ÷ 2（{valid} ÷ 2，即 ≥ {need} 票）", need
    if rule == "attendees":
        need = attendees // 2 + 1
        return f"得票 > 应到人数 ÷ 2（{attendees} ÷ 2，即 ≥ {need} 票）", need
    need = valid // 2 + 1
    return f"得票 > 有效票 ÷ 2（{valid} ÷ 2 = {valid / 2:g}，即 ≥ {need} 票）", need


def meets(votes, rule, valid, attendees):
    if rule == "ge":
        return votes * 2 >= valid
    if rule == "attendees":
        return votes * 2 > attendees
    return votes * 2 > valid


def judge(counts, seats, rule, valid, attendees, max_mark):
    """counts: [(候选人, 得票)]，按候选人原始顺序"""
    order = sorted(range(len(counts)), key=lambda i: (-counts[i][1], i))
    ranked = [counts[i] for i in order]
    thr_text, need = threshold_text(rule, valid, attendees)
    # 名次：并列同名次
    rank, prev, prev_rank = {}, None, 0
    for k, (name, v) in enumerate(ranked, 1):
        r = prev_rank if (prev is not None and v == prev) else k
        rank[name] = r
        prev, prev_rank = v, r
    eligible = [(n, v) for n, v in ranked if meets(v, rule, valid, attendees)]
    winners, pending, notes = [], [], []
    i = 0
    while i < len(eligible) and len(winners) < seats:
        v = eligible[i][1]
        grp = [n for n, x in eligible[i:] if x == v]
        room = seats - len(winners)
        if len(grp) <= room:
            winners += grp
            i += len(grp)
        else:
            pending = grp
            seat_txt = f"第 {seats} 个席位" if room == 1 else f"第 {len(winners) + 1}–{seats} 个席位"
            notes.append(f"{'、'.join(grp)} 都是 {v} 票，并列争{seat_txt}（{len(grp)} 人争 {room} 席）："
                         f"需另行投票，工具不替你决定")
            break
    if not pending and len(winners) < seats:
        if len(eligible) < seats:
            notes.append(f"过线的只有 {len(eligible)} 人，应选 {seats} 人，还差 {seats - len(eligible)} 人："
                         f"按「差额选举」处理，不足名额另行补选或按选举办法规定执行")
    if not valid:
        notes.append("有效票为 0：先查选票是不是没读对，这种情况不能下当选结论")
    # 不影响当选的并列也提示一句
    if not pending:
        for idx in range(len(ranked) - 1):
            if ranked[idx][1] == ranked[idx + 1][1] and ranked[idx][1] > 0:
                a, b = ranked[idx][0], ranked[idx + 1][0]
                notes.append(f"{a}、{b} 都是 {ranked[idx][1]} 票并列第 {rank[a]} 名（不影响当选，名次并列）")

    results = []
    for name, v in ranked:
        if name in winners:
            res = "当选"
        elif name in pending:
            res = "需另行投票"
        elif not meets(v, rule, valid, attendees):
            res = "未当选（未过半）"
        else:
            res = "未当选（得票不足）"
        results.append({"name": name, "votes": v, "rate": (v / valid if valid else 0.0),
                        "over": meets(v, rule, valid, attendees), "rank": rank[name], "result": res})
    return {"results": results, "winners": winners, "pending": pending, "notes": notes,
            "threshold": thr_text, "need": need, "seats": seats, "rule": rule,
            "valid": valid, "attendees": attendees, "max_mark": max_mark}


def tally(raw, cands, seats, max_mark, rule, attendees):
    good, bad = classify(raw, cands, max_mark)
    cnt = {c: 0 for c in cands}
    for b in good:
        for m in b["marks"]:
            cnt[m] += 1
    valid = len(good)
    J = judge([(c, cnt[c]) for c in cands], seats, rule, valid, attendees, max_mark)
    J.update({"total": len(raw), "valid_n": valid, "bad": bad, "good": good, "cands": cands,
              "counts": cnt})
    return J


# ---------- 输出 ----------

def pad(s, n):
    s = str(s)
    w = sum(2 if ord(ch) > 127 else 1 for ch in s)
    return s + " " * max(0, n - w)


def print_table(head, rows):
    widths = [max([sum(2 if ord(ch) > 127 else 1 for ch in str(x)) for x in col]) + 2
              for col in zip(head, *rows)] if rows else [8] * len(head)
    print("  " + "".join(pad(h, w) for h, w in zip(head, widths)))
    for r in rows:
        print("  " + "".join(pad(x, w) for x, w in zip(r, widths)))


def write_xlsx(out, R, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    wb = Workbook()
    head_fill = PatternFill("solid", fgColor="DCE6F1")
    ok_fill = PatternFill("solid", fgColor="E2EFDA")
    warn_fill = PatternFill("solid", fgColor="FFEB9C")
    bad_fill = PatternFill("solid", fgColor="FFC7CE")
    grey = PatternFill("solid", fgColor="EDEDED")

    def table(ws, title, head, rows, widths, fills=None, freeze=True):
        ws["A1"] = title
        ws["A1"].font = Font(bold=True, size=13)
        hrow = 3
        for j, h in enumerate(head, 1):
            c = ws.cell(hrow, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for i, r in enumerate(rows):
            for j, v in enumerate(r, 1):
                c = ws.cell(hrow + 1 + i, j, v)
                c.alignment = Alignment(vertical="top", wrap_text=isinstance(v, str) and len(v) > 18)
                if fills and fills[i]:
                    c.fill = fills[i]
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        if freeze:
            ws.freeze_panes = ws.cell(hrow + 1, 1)

    ws = wb.active
    ws.title = "计票汇总"
    ws["A1"] = meta["title"] or "计票结果"
    ws["A1"].font = Font(bold=True, size=15)
    info = [
        ("应选人数", R["seats"]), ("每票最多选", f"{R['max_mark']} 人"),
        ("过半口径", R["threshold"]), ("读到的选票", f"{R['total']} 张"),
        ("有效票", f"{R['valid_n']} 张"), ("废票", f"{len(R['bad'])} 张"),
        ("当选人数", f"{len(R['winners'])} / {R['seats']}"),
        ("当选名单", "、".join(R["winners"]) or "无"),
    ]
    if R["pending"]:
        info.append(("需另行投票", "、".join(R["pending"])))
    for k, (a, b) in enumerate(info, 3):
        ws.cell(k, 1, a).font = Font(bold=True)
        ws.cell(k, 2, b)
    start = 3 + len(info) + 1
    head = ["名次", "候选人", "得票", "得票率", "是否过半", "结果"]
    for j, h in enumerate(head, 1):
        c = ws.cell(start, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(R["results"]):
        fills = ok_fill if r["result"] == "当选" else (warn_fill if r["result"] == "需另行投票" else None)
        vals = [r["rank"], r["name"], r["votes"], f"{r['rate'] * 100:.1f}%",
                "是" if r["over"] else "否", r["result"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(start + 1 + i, j, v)
            if fills:
                c.fill = fills
    for j, w in enumerate([6, 16, 8, 10, 10, 20], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("选票明细")
    rows, fills = [], []
    for b in R["good"]:
        rows.append([b["no"], b["voter"], "、".join(b["marks"]), len(b["marks"]), "有效", ""])
        fills.append(None)
    for b in R["bad"]:
        rows.append([b["no"], b["voter"], "、".join(b["marks"]) or "（空）", len(b["marks"]), "废票",
                     "；".join(b["why"])])
        fills.append(bad_fill)
    table(ws2, f"选票明细（一共 {R['total']} 张：有效 {R['valid_n']} 张、废票 {len(R['bad'])} 张）",
          ["票号", "投票人", "所选候选人", "所选人数", "判定", "说明"], rows, [16, 14, 34, 10, 8, 46], fills)

    ws3 = wb.create_sheet("废票清单")
    rows, fills = [], []
    for b in R["bad"]:
        rows.append([b["no"], b["voter"], "；".join(b["why"]), "、".join(b["marks"]) or "（空）",
                     "人工复核后交监票人确认"])
        fills.append(bad_fill)
    if not rows:
        rows = [["—", "—", "没有废票", "—", "—"]]
    table(ws3, f"废票清单（{len(R['bad'])} 张，不计入得票）",
          ["票号", "投票人", "废票原因", "所选内容", "怎么处理"], rows, [16, 14, 46, 30, 26], fills or None)

    ws4 = wb.create_sheet("计票口径")
    lines = [
        ["项目", "说明"],
        ["应选人数", f"{R['seats']} 人"],
        ["每票最多选", f"{R['max_mark']} 人（超过即废票）"],
        ["过半口径", R["threshold"]],
        ["有效票", "没超选、不空白、票号不重复、候选人都在名单里的票"],
        ["得票率", "得票 ÷ 有效票；废票不进分母"],
        ["并列", "得票相同且影响当选时不自动决定，标「需另行投票」"],
        ["差额", "过线人数少于应选人数时，剩余名额另行补选或按选举办法执行"],
        ["工具边界", "只做统计，当选结果以监票人、选举委员会确认为准"],
    ]
    for i, r in enumerate(lines, 1):
        for j, v in enumerate(r, 1):
            c = ws4.cell(i, j, v)
            if i == 1:
                c.font = Font(bold=True)
                c.fill = head_fill
            c.alignment = Alignment(vertical="top", wrap_text=True)
    ws4.column_dimensions["A"].width = 16
    ws4.column_dimensions["B"].width = 76
    if R["notes"]:
        row = len(lines) + 2
        ws4.cell(row, 1, "提示").font = Font(bold=True)
        for k, n in enumerate(R["notes"]):
            ws4.cell(row + 1 + k, 1, "").fill = warn_fill
            ws4.cell(row + 1 + k, 2, n)
            ws4.cell(row + 1 + k, 2).alignment = Alignment(wrap_text=True, vertical="top")
    wb.save(str(out))


def write_docx(out, R, meta):
    from docx import Document
    from docx.shared import Pt
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name = "微软雅黑"
    st.font.size = Pt(10.5)
    try:
        from docx.oxml.ns import qn
        st.element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
    except (AttributeError, ImportError):
        pass
    doc.add_heading(meta["title"] or "计票报告", 0)
    doc.add_paragraph(f"数据来源：{meta['file']}（第 {meta['rows']} 行表头，读到 {R['total']} 张选票）"
                      f"　生成：{meta['today']}")
    doc.add_heading("一、计票结果", 1)
    doc.add_paragraph(f"应选 {R['seats']} 人，每票最多选 {R['max_mark']} 人，过半口径：{R['threshold']}。"
                      f"共收到 {R['total']} 张，有效票 {R['valid_n']} 张，废票 {len(R['bad'])} 张。")
    t = doc.add_table(rows=1, cols=6)
    t.style = "Table Grid"
    for i, h in enumerate(["名次", "候选人", "得票", "得票率", "是否过半", "结果"]):
        t.rows[0].cells[i].text = h
    for r in R["results"]:
        cells = t.add_row().cells
        for i, v in enumerate([str(r["rank"]), r["name"], str(r["votes"]),
                               f"{r['rate'] * 100:.1f}%", "是" if r["over"] else "否", r["result"]]):
            cells[i].text = v

    doc.add_heading("二、废票情况", 1)
    if R["bad"]:
        for b in R["bad"]:
            doc.add_paragraph(f"{b['no']}（{b['voter'] or '投票人未填'}）：{'；'.join(b['why'])}；"
                              f"所选：{'、'.join(b['marks']) or '空'}。", style="List Bullet")
    else:
        doc.add_paragraph("没有废票。")

    doc.add_heading("三、当选结果", 1)
    if R["winners"]:
        doc.add_paragraph(f"当选 {len(R['winners'])} 人：" + "、".join(R["winners"]) + "。")
    else:
        doc.add_paragraph("按本次口径没有候选人当选。")
    if R["pending"]:
        doc.add_paragraph("需另行投票：" + "、".join(R["pending"]) + "。", style="List Bullet")
    for n in R["notes"]:
        doc.add_paragraph(n, style="List Bullet")

    doc.add_heading("四、口径说明", 1)
    for s in (
        "有效票：没有超选、不是空白、票号不重复、所选候选人都在名单里的票；废票不计入得票，也不进得票率的分母。",
        "得票率 = 得票 ÷ 有效票，反映的是在有效票里的支持度，不等于应到人数的得票率。",
        "过半：默认「得票 > 有效票 ÷ 2」；选举办法规定按应到人数或允许等于一半的，用 --rule 指定后重算。",
        "票号重复：同一票号第二张起判废，第一张照算，废票清单里注明第一次出现的行号。",
        "并列：得票相同且影响是否当选时只标「需另行投票」，工具不按姓名顺序、不按其他规则替人决定。",
        DISCLAIM,
    ):
        doc.add_paragraph(s, style="List Bullet")
    doc.save(str(out))


# ---------- 命令 ----------

def base_date():
    from datetime import date
    return date.today().isoformat()


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    books = open_rows(f, getattr(a, "sheet", None))
    name, rows, hrow, cols = sample_sheet(books)
    _, used = detect(rows[hrow])
    raw, cands = parse_ballots(rows, hrow, cols, used)
    if not raw:
        raise hk.UserError("表头下面没有选票行")
    if getattr(a, "candidates", None):
        cands = [x for x in re.split(r"[、,，;；/／\s]+", a.candidates) if x]
    if not cands:
        raise hk.UserError("没认出候选人：宽表要每个候选人一列，或单独一列「候选人」")
    return f, name, hrow, cols, raw, cands


def cmd_count(a):
    seats = a.seats
    if seats <= 0:
        raise hk.UserError("应选人数要大于 0")
    max_mark = a.max_mark if a.max_mark is not None else seats
    if max_mark <= 0:
        raise hk.UserError("每票最多选几人要大于 0")
    if max_mark < seats:
        print(f"⚠ 每票最多选 {max_mark} 人，比应选 {seats} 人少：确认这是选举办法规定的，不是参数写错。")
    att = a.attendees or 0
    if a.rule == "attendees" and att <= 0:
        raise hk.UserError("按应到人数口径要同时给 --attendees 应到人数")
    f, name, hrow, cols, raw, cands = load(a)
    R = tally(raw, cands, seats, max_mark, a.rule, att)
    print(f"读到：{f.name} 的「{name}」表，第 {hrow + 1} 行是表头")
    print(f"认出：票号列「{'有' if cols.get('no') is not None else '无'}」、"
          f"投票人列「{'有' if cols.get('voter') is not None else '无'}」，"
          f"候选人 {len(cands)} 人：{'、'.join(cands)}")
    print(f"规则：应选 {seats} 人、每票最多选 {max_mark} 人、{R['threshold']}")
    print(f"\n一、选票：共 {R['total']} 张，有效 {R['valid_n']} 张，废票 {len(R['bad'])} 张")
    if R["bad"]:
        for b in R["bad"]:
            print(f"  ✘ {b['no']}（{b['voter'] or '投票人未填'}）：{'；'.join(b['why'])}")
    print("\n二、得票")
    print_table(["名次", "候选人", "得票", "得票率", "过半", "结果"],
                [[r["rank"], r["name"], r["votes"], f"{r['rate'] * 100:.1f}%", "是" if r["over"] else "否",
                  r["result"]] for r in R["results"]])
    print("\n三、当选")
    print("  " + ("、".join(R["winners"]) if R["winners"] else "无"))
    for n in R["notes"]:
        print(f"  ⚠ {n}")
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_dir.mkdir(parents=True, exist_ok=True)
    x = hk.new_path(out_dir / "计票结果.xlsx")
    w = hk.new_path(out_dir / "计票报告.docx")
    meta = {"title": a.title or "计票结果", "file": f.name, "rows": hrow + 1, "today": base_date()}
    write_xlsx(x, R, meta)
    write_docx(w, R, meta)
    print(f"\n出好了：{x.name}（汇总、选票明细、废票清单、计票口径）和 {w.name}（计票报告）")
    print("接着可以用 check 做自检，或把结果交给监票人核对后再宣布。")
    return 0


def quality(f, name, hrow, cols, raw, cands):
    """查表里的问题：认不出的勾选、候选人列空、投票人没填、票号空"""
    issues = []
    if "voter" not in cols:
        issues.append("没有投票人列：能算得票，但废票和签收没法对到人，建议补一列投票人")
    blank_no = [b for b in raw if re.fullmatch(r"行\d+", b["no"] or "")]
    if blank_no:
        issues.append(f"{len(blank_no)} 张票没填票号（第 {'、'.join(str(b['row']) for b in blank_no[:8])} 行），"
                      f"暂按行号记；重号只按填了票号的判")
    no_voter = [b for b in raw if not b["voter"]]
    if no_voter and "voter" in cols:
        issues.append(f"{len(no_voter)} 张票没填投票人（第 {'、'.join(str(b['row']) for b in no_voter[:8])} 行）")
    known = set(cands)
    unk = {}
    for b in raw:
        for m in b["marks"]:
            if m not in known:
                unk.setdefault(m, []).append(b["no"])
    for m, nos in unk.items():
        issues.append(f"「{m}」不在候选人名单里（票号 {'、'.join(nos[:6])}）：会按废票处理，"
                      f"确认是写错名字还是名单漏了人")
    return issues


def cmd_check(a):
    print("一、内置算例自检（数字都是手算好的，对不上就是算错了）")
    fails, stat = [], {"n": 0}

    def eq(what, got, want):
        stat["n"] += 1
        good = got == want
        print(f"  {'✔' if good else '✘'} {what}：{got}" + ("" if good else f"（应为 {want}）"))
        if not good:
            fails.append(what)

    cands = ["甲", "乙", "丙", "丁"]
    raw = (
        [{"no": f"B{i}", "voter": f"代表{i}", "marks": ["甲", "乙"], "row": i + 1} for i in range(1, 5)] +
        [{"no": f"B{i}", "voter": f"代表{i}", "marks": ["甲", "丙"], "row": i + 1} for i in range(5, 7)] +
        [{"no": "B7", "voter": "代表7", "marks": ["乙"], "row": 8},
          {"no": "B8", "voter": "代表8", "marks": ["丙", "丁"], "row": 9},
          {"no": "B9", "voter": "代表9", "marks": ["甲", "乙", "丙"], "row": 10},
          {"no": "B10", "voter": "代表10", "marks": [], "row": 11}]
    )
    R = tally(raw, cands, 2, 2, "gt", 0)
    eq("10 张票、废票 2 张（超选 1 + 空白 1）", len(R["bad"]), 2)
    eq("有效票", R["valid_n"], 8)
    eq("甲得票", R["counts"]["甲"], 6)
    eq("乙得票", R["counts"]["乙"], 5)
    eq("丙得票", R["counts"]["丙"], 3)
    eq("丁得票", R["counts"]["丁"], 1)
    eq("过半线（> 4 票）", R["need"], 5)
    eq("当选（应选 2 人）", R["winners"], ["甲", "乙"])
    eq("甲得票率 6/8", round(R["results"][0]["rate"], 4), 0.75)
    eq("废票是 B9（超选）和 B10（空白）", [b["no"] for b in R["bad"]], ["B9", "B10"])

    # 票号重复：第二张起判废
    raw2 = [{"no": "T1", "voter": "A", "marks": ["甲"], "row": 2},
            {"no": "T1", "voter": "A", "marks": ["甲"], "row": 3},
            {"no": "T2", "voter": "B", "marks": ["甲"], "row": 4},
            {"no": "T3", "voter": "C", "marks": ["乙"], "row": 5},
            {"no": "T4", "voter": "D", "marks": ["丙"], "row": 6}]
    R2 = tally(raw2, ["甲", "乙", "丙"], 1, 1, "ge", 0)
    eq("重复票号第二张判废", [b["row"] for b in R2["bad"]], [3])
    eq("重复票废票原因写第一次出现的行", "第 2 行" in R2["bad"][0]["why"][0], True)
    eq("重复票只算第一张：甲 2 票、有效 4 张", (R2["counts"]["甲"], R2["valid_n"]), (2, 4))
    eq("≥ 口径：2 票正好一半算过半，甲当选", R2["winners"], ["甲"])
    R2b = tally(raw2, ["甲", "乙", "丙"], 1, 1, "gt", 0)
    eq("> 口径：2 票正好一半不算过半", R2b["winners"], [])

    # 并列影响当选：6 张、应选 1 人、每票选 1 人 → 3:3 并列
    raw3 = [{"no": f"X{i}", "voter": "", "marks": [("甲" if i <= 3 else "乙")], "row": i + 1}
            for i in range(1, 7)]
    R3 = tally(raw3, ["甲", "乙"], 1, 1, "ge", 0)
    eq("并列：需另行投票", R3["pending"], ["甲", "乙"])
    eq("并列：不自动产生当选人", R3["winners"], [])
    R4 = tally(raw3, ["甲", "乙"], 1, 1, "gt", 0)
    eq("> 口径下 3 票不算过半（3×2 不大于 6）", R4["winners"], [])
    eq("> 口径下提示差额", any("差额" in n for n in R4["notes"]), True)

    # 应到人数口径：8 张有效、应到 10 人 → 需 > 5 票
    R5 = tally(raw, cands, 2, 2, "attendees", 10)
    eq("应到口径：过半线 > 5", R5["need"], 6)
    eq("应到口径：只有甲 6 票过线", R5["winners"], ["甲"])
    eq("应到口径：乙 5 票不过线", [r["result"] for r in R5["results"] if r["name"] == "乙"][0],
       "未当选（未过半）")

    # 不在名单里的候选人按废票
    raw6 = [{"no": "Z1", "voter": "", "marks": ["甲", "戊"], "row": 2}]
    R6 = tally(raw6, ["甲", "乙"], 1, 2, "gt", 0)
    eq("名单外候选人按废票", len(R6["bad"]), 1)

    print("\n二、表和数据检查")
    if getattr(a, "file", None):
        f, name, hrow, cols, raw7, cands7 = load(a)
        issues = quality(f, name, hrow, cols, raw7, cands7)
        print(f"  {f.name}「{name}」：{len(raw7)} 张票、候选人 {len(cands7)} 人")
        for s in issues:
            print(f"  ⚠ {s}")
        if not issues:
            print("  ✔ 没查出问题：票号、投票人、勾选都认得出")
    else:
        print("  （没给文件，只跑了算例；查具体选票表：check 选票.xlsx）")
    print()
    if fails:
        print(f"✘ 自检没通过：{len(fails)} 项对不上（{'、'.join(fails)}）")
        return 2
    print(f"✔ 自检通过：{stat['n']} 项算例都对，可以放心用")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "选票"
    ws["A1"] = "示例选票（10 张：应选 2 人、每票最多选 2 人；第 9 行故意超选、第 10 行故意空白）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["票号", "投票人", "甲", "乙", "丙", "丁"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    data = [
        ("B001", "代表01", "√", "√", "", ""), ("B002", "代表02", "√", "√", "", ""),
        ("B003", "代表03", "√", "√", "", ""), ("B004", "代表04", "√", "√", "", ""),
        ("B005", "代表05", "√", "", "√", ""), ("B006", "代表06", "√", "", "√", ""),
        ("B007", "代表07", "", "√", "", ""), ("B008", "代表08", "", "", "√", "√"),
        ("B009", "代表09", "√", "√", "√", ""), ("B010", "代表10", "", "", "", ""),
    ]
    for i, row in enumerate(data):
        for j, v in enumerate(row, 1):
            ws.cell(4 + i, j, v).alignment = Alignment(horizontal="center")
    for col, w in zip("ABCDEF", [10, 12, 8, 8, 8, 8]):
        ws.column_dimensions[col].width = w
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "选票.xlsx")
    if out.suffix.lower() != ".xlsx":
        out = out.with_suffix(".xlsx")
    wb.save(str(out))
    print(f"造好了：{out.name}（10 张票、4 个候选人，应选 2 人、每票最多选 2 人）")
    print("手算结果：有效票 8 张；甲 6、乙 5、丙 3、丁 1；过半线 > 4 票；甲、乙当选。")
    print("接着跑：count 选票.xlsx --seats 2 --max-mark 2")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读选票表、能写计票结果 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        v = getattr(docx, "__version__", "")
        print(f"python-docx {v}：能写计票报告 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传选票，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="vc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("count", help="计票：判废票、算得票和得票率、判过半和当选，出 Excel 和 Word")
    c.add_argument("file")
    c.add_argument("--seats", type=int, default=2, help="应选人数（默认 2）")
    c.add_argument("--max-mark", type=int, default=None, help="每票最多选几人（默认等于应选人数）")
    c.add_argument("--rule", choices=["gt", "ge", "attendees"], default="gt",
                   help="过半口径：gt=得票>有效票/2（默认）、ge=得票≥有效票/2、attendees=得票>应到人数/2")
    c.add_argument("--attendees", type=int, default=0, help="应到人数（只在 --rule attendees 时用）")
    c.add_argument("--sheet", help="Excel 里哪张表是选票")
    c.add_argument("--candidates", help="正式候选人名单，用顿号或逗号隔开；长表里有人 0 票时用它补全，名单外的名字按废票")
    c.add_argument("--title", help="会议或选举名称，写进报告标题")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="自检：内置算例断言计算正确；给了文件再顺带查选票表")
    c.add_argument("file", nargs="?", help="要检查的选票表（不给就只跑算例）")
    c.add_argument("--sheet")
    c.add_argument("--candidates", help="正式候选人名单")
    c = s.add_parser("sample", help="造一份 10 张票的示例选票（故意留超选和空白各 1 张）")
    c.add_argument("--out", help="存成哪个文件")
    return hk.run(p, {"count": cmd_count, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
