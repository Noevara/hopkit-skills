"""志愿服务时长统计：读活动表（活动、日期、开始、结束、时长上限）和签到签退记录（活动、姓名、证件号或尾号、
签到、签退），算每次服务时长（取整规则、超上限截断、缺签退处理、同一人时间重叠只算一次），按人按年度累计、
按活动汇总、出达标名单；出时长台账 Excel 和个人服务证明 Word（每人一页，证件只显示尾号）。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import random
import re
import sys
from collections import defaultdict
from datetime import date, datetime, time, timedelta
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("时长认定只按签到签退记录和你选的规则算：缺签退、时间重叠的要找活动负责人核实后再补录；"
            "服务证明须由出具单位核对、盖章后才有效，平台记录以各地志愿服务信息系统为准。")

ROUND_RULES = {"none": "不取整（精确到分钟）", "0.5": "按 0.5 小时向下取整", "1": "按 1 小时向下取整"}
TARGET = 20.0

ACT_ALIASES = {
    "act": ("活动", "活动名称", "项目", "项目名称", "服务项目", "活动名"),
    "date": ("日期", "活动日期", "服务日期"),
    "start": ("开始", "开始时间", "活动开始", "起始时间"),
    "end": ("结束", "结束时间", "活动结束", "截止时间"),
    "cap": ("时长上限", "上限", "最多认定", "认定上限", "最长时长", "可认定时长"),
    "place": ("地点", "活动地点", "服务地点"),
    "org": ("组织方", "主办", "主办方", "组织单位", "负责人"),
}
REC_ALIASES = {
    "act": ("活动", "活动名称", "项目", "项目名称", "服务项目", "活动名"),
    "date": ("日期", "活动日期", "服务日期"),
    "name": ("姓名", "志愿者", "志愿者姓名", "名字", "人员"),
    "id": ("证件尾号", "身份证尾号", "证件号", "身份证号", "身份证", "证件号码", "学号", "工号", "编号"),
    "in": ("签到", "签到时间", "到岗时间", "开始服务", "上岗时间"),
    "out": ("签退", "签退时间", "离岗时间", "结束服务", "下岗时间"),
    "note": ("备注", "说明"),
}

EXCEL_EPOCH = date(1899, 12, 30)
DATE_RE = re.compile(r"(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})|(?<!\d)(\d{4})(\d{2})(\d{2})(?!\d)")
TIME_RE = re.compile(r"(?<!\d)(\d{1,2})\s*[:：点时]\s*(\d{1,2})?")


# ---------- 读表 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect(headers, aliases):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role, names in aliases.items():
        for i, h in enumerate(hs):
            if i not in used and h and h in names:
                found[role], _ = i, used.add(i)
                break
    for role, names in aliases.items():
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i not in used and h and any(a in h for a in names if len(a) > 1):
                found[role], _ = i, used.add(i)
                break
    return found


def pick_sheet(book, aliases, must, prefer=(), skip=None):
    best = (-1, None)
    for name, rows in book:
        if name == skip:
            continue
        for i, r in enumerate(rows[:15]):
            cols = detect(r, aliases)
            if not all(m in cols for m in must):
                continue
            sc = len(cols) + (6 if any(p in name for p in prefer) else 0)
            if sc > best[0]:
                best = (sc, (name, rows, i, cols))
    return best[1]


def open_book(f):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        text = hk.read_text(f)
        delim = "\t" if text[:4000].count("\t") > text[:4000].count(",") else ","
        return [("CSV", [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)])]
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except ImportError:
        raise hk.UserError("没装 openpyxl：运行 pip install -r requirements.txt")
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        out = []
        for name in wb.sheetnames:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if rows:
                out.append((name, rows[:50000]))
        return out
    finally:
        wb.close()


def cell(row, cols, role):
    i = cols.get(role)
    if i is None or i >= len(row):
        return None
    v = row[i]
    return v.strip() if isinstance(v, str) else v


def parse_date(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)):
        x = int(v)
        if 19000101 <= x <= 21001231:
            try:
                return date(x // 10000, x // 100 % 100, x % 100)
            except ValueError:
                return None
        if 20000 <= x <= 80000:
            return EXCEL_EPOCH + timedelta(days=x)
        return None
    m = DATE_RE.search(str(v))
    if not m:
        return None
    y, mo, d = (m.group(1), m.group(2), m.group(3)) if m.group(1) else (m.group(4), m.group(5), m.group(6))
    try:
        return date(int(y), int(mo), int(d))
    except ValueError:
        return None


def parse_dt(v):
    """返回 (日期或 None, 时刻或 None)；认 datetime、time、Excel 小数、「09:05」「2026-11-08 9:05」「9点05」"""
    if v is None or v == "" or isinstance(v, bool):
        return None, None
    if isinstance(v, datetime):
        return v.date(), v.time().replace(second=0, microsecond=0)
    if isinstance(v, time):
        return None, v.replace(second=0, microsecond=0)
    if isinstance(v, date):
        return v, None
    if isinstance(v, (int, float)):
        frac = float(v) % 1
        d = parse_date(v) if v >= 1 else None
        mins = round(frac * 1440)
        return d, (time(mins // 60 % 24, mins % 60) if (frac or v < 1) else None)
    s = str(v).strip()
    d = parse_date(s)
    rest = DATE_RE.sub(" ", s)
    m = TIME_RE.search(rest)
    t = None
    if m:
        h, mi = int(m.group(1)), int(m.group(2) or 0)
        if h < 24 and mi < 60:
            t = time(h, mi)
    return d, t


def num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip()
    m = re.search(r"(\d+(?:\.\d+)?)\s*(?:小时|h|时)?\s*(?:(\d+)\s*分)?", s, re.I)
    if not m:
        return None
    return float(m.group(1)) + (int(m.group(2)) / 60 if m.group(2) else 0)


def tail4(v):
    s = re.sub(r"[^0-9a-zA-Z]", "", str(v or ""))
    return s[-4:].upper() if s else ""


# ---------- 计算 ----------

def hm(minutes):
    if minutes is None:
        return ""
    m = int(round(minutes))
    h, mm = divmod(m, 60)
    return f"{h} 小时 {mm} 分" if h else f"{mm} 分"


def round_hours(minutes, rule):
    if rule == "none":
        return round(minutes / 60 + 1e-9, 2)
    step = 30 if rule == "0.5" else 60
    return (int(minutes + 1e-6) // step) * step / 60


def compute(acts, recs, rule="0.5", missing="zero", target=TARGET):
    """acts: {key: {act, date, start(datetime|None), end, cap(小时|None)}}
    recs: [{act_key, name, tail, in(datetime|None), out(datetime|None), row, note}]"""
    for r in recs:
        a = acts.get(r["act_key"]) or {}
        r.setdefault("in0", r["in"])
        r.setdefault("out0", r["out"])
        r["in"], r["out"] = r["in0"], r["out0"]
        r.update({"raw": None, "eff": None, "rounded": 0.0, "hours": 0.0, "flags": [], "pending": False})
        cap = a.get("cap")
        if r["in"] and r["out"]:
            if r["out"] <= r["in"]:
                r["flags"].append("签退早于签到")
                r["pending"] = True
            else:
                r["raw"] = (r["out"] - r["in"]).total_seconds() / 60
        else:
            lack = "缺签退" if r["in"] else ("缺签到" if r["out"] else "缺签到签退")
            if missing == "activity" and a.get("start") and a.get("end") and a["end"] > a["start"]:
                r["raw"] = (a["end"] - a["start"]).total_seconds() / 60
                r["flags"].append(f"{lack}，按活动时长认定")
                r["in"], r["out"] = a["start"], a["end"]  # 原始签到签退留在 in0/out0 里给台账看
            else:
                r["flags"].append(f"{lack}待核")
                r["pending"] = True
    # 同一人时间重叠：按开始时间排，和前面已经算过的时段重叠的部分只算一次
    by_p = defaultdict(list)
    for r in recs:
        if r["raw"] is not None:
            by_p[(r["name"], r["tail"])].append(r)
    for lst in by_p.values():
        lst.sort(key=lambda x: (x["in"], x["row"]))
        last_end, last_act = None, ""
        for r in lst:
            st = r["in"]
            if last_end and st < last_end:
                over = (min(last_end, r["out"]) - st).total_seconds() / 60
                r["flags"].append(f"时间重叠（和「{last_act}」重叠 {hm(over)}，重叠部分只算一次）")
                st = min(last_end, r["out"])
            r["eff"] = max(0.0, (r["out"] - st).total_seconds() / 60)
            if not last_end or r["out"] > last_end:
                last_end, last_act = r["out"], r["act"]
    for r in recs:
        if r["eff"] is None:
            continue
        h = round_hours(r["eff"], rule)
        r["rounded"] = h
        cap = (acts.get(r["act_key"]) or {}).get("cap")
        if cap is not None and h > cap:
            h = cap
            r["flags"].append(f"超上限截断（上限 {cap:g} 小时）")
        r["hours"] = h
    # 按人按年度累计
    people = defaultdict(lambda: {"recs": [], "hours": 0.0, "pending": 0})
    for r in recs:
        y = r["date"].year if r.get("date") else 0
        p = people[(y, r["name"], r["tail"])]
        p["recs"].append(r)
        p["hours"] += r["hours"]
        p["pending"] += r["pending"]
    for p in people.values():
        p["hours"] = round(p["hours"] + 1e-9, 2)
        p["ok"] = p["hours"] >= target - 1e-9
    by_act = defaultdict(lambda: {"recs": [], "hours": 0.0})
    for r in recs:
        a = by_act[r["act_key"]]
        a["recs"].append(r)
        a["hours"] += r["hours"]
    return {"recs": recs, "people": people, "by_act": by_act}


# ---------- 读入 ----------

def load(path):
    f = hk.need_file(path, ".xlsx", ".xlsm", ".csv")
    book = open_book(f)
    issues = []
    got = pick_sheet(book, REC_ALIASES, ("name", "in"), ("签到", "记录"))
    if not got:
        raise hk.UserError("没找到签到签退表：要有「姓名」「签到」两列（最好还有活动、证件尾号、签退）。用 sample 看示例格式")
    rname, rrows, rhi, rc = got
    acts = {}
    got = pick_sheet(book, ACT_ALIASES, ("act",), ("活动",), skip=rname)
    if got and not ("name" in detect(got[1][got[2]], REC_ALIASES)):
        aname, arows, ahi, ac = got
        for i, r in enumerate(arows[ahi + 1:], start=ahi + 2):
            act = str(cell(r, ac, "act") or "").strip()
            if not act:
                continue
            d = parse_date(cell(r, ac, "date"))
            sd, st = parse_dt(cell(r, ac, "start"))
            ed, et = parse_dt(cell(r, ac, "end"))
            d = d or sd
            start = datetime.combine(sd or d, st) if st and (sd or d) else None
            end = datetime.combine(ed or d, et) if et and (ed or d) else None
            capv = cell(r, ac, "cap")
            cap = num(capv) if capv not in (None, "") else None
            if d is None:
                issues.append(("活动表", aname, i, act, "日期认不出", "写成 2026-11-08 这样；签到里带日期的照样能算"))
            key = (act, d)
            if key in acts:
                issues.append(("活动表", aname, i, act, "活动重复", "同名同日期的活动写了两行，用第一行"))
                continue
            acts[key] = {"act": act, "date": d, "start": start, "end": end, "cap": cap,
                         "place": str(cell(r, ac, "place") or ""), "org": str(cell(r, ac, "org") or "")}
    by_name = defaultdict(list)
    for k, a in acts.items():
        by_name[k[0]].append(k)
    recs = []
    for i, r in enumerate(rrows[rhi + 1:], start=rhi + 2):
        name = str(cell(r, rc, "name") or "").strip()
        if not name:
            continue
        act = str(cell(r, rc, "act") or "").strip() or "（未写活动）"
        d = parse_date(cell(r, rc, "date"))
        di, ti = parse_dt(cell(r, rc, "in"))
        do, to = parse_dt(cell(r, rc, "out"))
        d = d or di or do
        key = (act, d) if (act, d) in acts else None
        if key is None:
            ks = by_name.get(act, [])
            if d is None and len(ks) == 1:
                key = ks[0]
            elif d is None and len(ks) > 1:
                issues.append(("签到表", rname, i, name, "分不清是哪天的活动",
                               f"「{act}」办了 {len(ks)} 次，签到里要写日期；这行先按没有活动信息算"))
        if key:
            d = d or key[1]
        if d is None:
            issues.append(("签到表", rname, i, name, "没有日期", "签到时间或日期列里要带日期，或者活动表里写日期；这行没算"))
            continue
        tail = tail4(cell(r, rc, "id"))
        if not tail:
            issues.append(("签到表", rname, i, name, "缺证件号", "同名的人分不开，证明上也没有尾号；补上证件号或尾号"))
        if (di or d) and ti is None and cell(r, rc, "in") not in (None, ""):
            issues.append(("签到表", rname, i, name, "签到时间认不出", f"「{cell(r, rc, 'in')}」写成 09:05 这样"))
        if to is None and cell(r, rc, "out") not in (None, ""):
            issues.append(("签到表", rname, i, name, "签退时间认不出", f"「{cell(r, rc, 'out')}」写成 11:50 这样"))
        tin = datetime.combine(di or d, ti) if ti else None
        tout = datetime.combine(do or d, to) if to else None
        k = key or (act, d)
        if k not in acts:
            acts[k] = {"act": act, "date": d, "start": None, "end": None, "cap": None, "place": "", "org": "",
                       "missing": True}
        recs.append({"act_key": k, "act": act, "date": d, "name": name, "tail": tail, "in": tin, "out": tout,
                     "row": i, "note": str(cell(r, rc, "note") or "")})
    miss = sorted({k[0] for k, a in acts.items() if a.get("missing")})
    if miss and any(not a.get("missing") for a in acts.values()):
        issues.append(("签到表", rname, "", "", "活动表里没有", "这些活动没有上限信息，不截断：" + "、".join(miss)))
    return {"acts": acts, "recs": recs, "issues": issues, "sheet": rname, "cols": rc, "headers": rrows[rhi]}


# ---------- 输出 ----------

def _wb():
    try:
        from openpyxl import Workbook
    except ImportError:
        raise hk.UserError("没装 openpyxl：运行 pip install -r requirements.txt")
    wb = Workbook()
    wb.remove(wb.active)
    return wb


def sheet(wb, title, header, rows, widths=None, fills=None):
    from openpyxl.styles import Alignment, Font, PatternFill
    ws = wb.create_sheet(title)
    ws.append(header)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="4472C4")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, r in enumerate(rows):
        ws.append(r)
        if fills and fills[i]:
            for c in ws[ws.max_row]:
                c.fill = PatternFill("solid", fgColor=fills[i])
    for i, h in enumerate(header):
        ws.column_dimensions[ws.cell(1, i + 1).column_letter].width = \
            (widths or {}).get(i) or max(8, min(40, len(str(h)) * 2 + 2))
    ws.freeze_panes = "A2"
    return ws


def tm(x):
    return x.strftime("%H:%M") if x else ""


def write_excel(data, res, out_dir, rule, target):
    wb = _wb()
    recs = sorted(res["recs"], key=lambda r: (r["date"], r["act"], r["in"] or datetime.max, r["row"]))
    sheet(wb, "明细", ["日期", "活动", "姓名", "证件尾号", "签到", "签退", "实际时长", "计入时长（去重叠）",
                     f"取整后（{ROUND_RULES[rule]}）", "上限", "认定时长（小时）", "标记", "原表行"],
          [[r["date"].isoformat(), r["act"], r["name"], r["tail"], tm(r["in0"]), tm(r["out0"]), hm(r["raw"]),
            hm(r["eff"]), r["rounded"], (data["acts"].get(r["act_key"]) or {}).get("cap"), r["hours"],
            "；".join(r["flags"]), r["row"]] for r in recs],
          {0: 12, 1: 22, 6: 13, 7: 15, 8: 16, 11: 46},
          ["FFC7CE" if r["pending"] else ("FFEB9C" if r["flags"] else None) for r in recs])
    ppl = sorted(res["people"].items(), key=lambda x: (x[0][0], -x[1]["hours"], x[0][1]))
    sheet(wb, "按人累计", ["年度", "姓名", "证件尾号", "服务次数", "累计认定时长（小时）", f"达标（{target:g} 小时）",
                       "还差（小时）", "待核记录"],
          [[k[0], k[1], k[2], len(v["recs"]), v["hours"], "达标" if v["ok"] else "未达标",
            0 if v["ok"] else round(target - v["hours"], 2), v["pending"]] for k, v in ppl],
          None, ["C6EFCE" if v["ok"] else None for _, v in ppl])
    acts = sorted(res["by_act"].items(), key=lambda x: (x[0][1] or date.min, x[0][0]))
    sheet(wb, "按活动", ["日期", "活动", "地点", "开始", "结束", "时长上限", "人数", "认定时长合计", "人均", "待核", "有标记"],
          [[k[1].isoformat() if k[1] else "", k[0], data["acts"][k].get("place", ""), tm(data["acts"][k]["start"]),
            tm(data["acts"][k]["end"]), data["acts"][k]["cap"], len({(r["name"], r["tail"]) for r in v["recs"]}),
            round(v["hours"], 2), round(v["hours"] / len(v["recs"]), 2) if v["recs"] else 0,
            sum(r["pending"] for r in v["recs"]), sum(bool(r["flags"]) for r in v["recs"])] for k, v in acts],
          {0: 12, 1: 22})
    ok = [(k, v) for k, v in ppl if v["ok"]]
    sheet(wb, "达标名单", ["年度", "序号", "姓名", "证件尾号", "服务次数", "累计认定时长（小时）"],
          [[k[0], i, k[1], k[2], len(v["recs"]), v["hours"]] for i, (k, v) in enumerate(ok, start=1)])
    pend = [r for r in recs if r["flags"]]
    rows = [[r["date"].isoformat(), r["act"], r["name"], r["tail"], "；".join(r["flags"]),
             "找活动负责人核实签退时间，补录后重跑" if r["pending"] else "已按规则处理，核对一下", f"签到表第 {r['row']} 行"]
            for r in pend]
    rows += [["", "", who, "", kind, how, f"{src}「{sn}」第 {row} 行" if row else f"{src}「{sn}」"]
             for src, sn, row, who, kind, how in data["issues"]]
    sheet(wb, "待核", ["日期", "活动", "姓名", "证件尾号", "问题", "怎么处理", "位置"], rows, {4: 46, 5: 36, 6: 22},
          ["FFC7CE" if i < len(pend) and pend[i]["pending"] else "FFEB9C" for i in range(len(rows))])
    f = hk.new_path(Path(out_dir or ".") / "志愿时长台账.xlsx")
    wb.save(str(f))
    return f


def _font(run, name="宋体", size=None, bold=False):
    from docx.oxml.ns import qn
    from docx.shared import Pt
    run.font.name = name
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), name)
    if size:
        run.font.size = Pt(size)
    run.bold = bold


def write_docx(res, out_dir, org, issue_date, only_ok):
    try:
        from docx import Document
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt
    except ImportError:
        raise hk.UserError("没装 python-docx：运行 pip install -r requirements.txt（台账 Excel 已经出了）")
    doc = Document()
    ppl = sorted(res["people"].items(), key=lambda x: (x[0][0], x[0][1]))
    ppl = [(k, v) for k, v in ppl if v["hours"] > 0 and (v["ok"] or not only_ok)]
    if not ppl:
        return None, 0
    for n, (k, v) in enumerate(ppl):
        if n:
            doc.add_page_break()
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _font(p.add_run("志愿服务证明"), "黑体", 22, True)
        doc.add_paragraph()
        recs = sorted([r for r in v["recs"] if r["hours"] > 0], key=lambda r: (r["date"], r["in"] or datetime.min))
        year = f"{k[0]} 年度" if k[0] else ""
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Pt(28)
        p.paragraph_format.line_spacing = 1.5
        _font(p.add_run(f"兹证明 {k[1]}（证件尾号 {k[2] or '____'}）{year}参加志愿服务活动 {len(recs)} 次，"
                        f"经核实累计认定志愿服务时长 {v['hours']:g} 小时，具体如下："), size=14)
        t = doc.add_table(rows=1, cols=4)
        t.style = "Table Grid"
        for c, h in zip(t.rows[0].cells, ("序号", "日期", "活动", "认定时长（小时）")):
            c.text = ""
            _font(c.paragraphs[0].add_run(h), size=11, bold=True)
        for i, r in enumerate(recs, start=1):
            cells = t.add_row().cells
            for c, x in zip(cells, (str(i), r["date"].isoformat(), r["act"], f"{r['hours']:g}")):
                _font(c.paragraphs[0].add_run(x), size=11)
        cells = t.add_row().cells
        _font(cells[0].paragraphs[0].add_run("合计"), size=11, bold=True)
        _font(cells[3].paragraphs[0].add_run(f"{v['hours']:g}"), size=11, bold=True)
        doc.add_paragraph()
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Pt(28)
        _font(p.add_run("特此证明。"), size=14)
        for _ in range(2):
            doc.add_paragraph()
        for txt in (f"出具单位：{org}", f"日期：{issue_date.year} 年 {issue_date.month} 月 {issue_date.day} 日"):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            _font(p.add_run(txt), size=14)
    f = hk.new_path(Path(out_dir or ".") / "志愿服务证明.docx")
    doc.save(str(f))
    return f, len(ppl)


# ---------- 命令 ----------

def parse_day(s, what):
    if not s:
        return date.today()
    d = parse_date(s)
    if not d:
        raise hk.UserError(f"{what} 写成 2026-12-06 这样")
    return d


def cmd_stat(a):
    data = load(a.file)
    if a.year:
        data["recs"] = [r for r in data["recs"] if r["date"].year == a.year]
    if not data["recs"]:
        raise hk.UserError("没有能算的签到记录" + (f"（{a.year} 年）" if a.year else "") + "：看看姓名、日期、签到列")
    res = compute(data["acts"], data["recs"], a.round, a.missing, a.target)
    print(f"读到：{a.file} 的「{data['sheet']}」表，{len(data['recs'])} 条签到记录，"
          f"{len({k for k, v in data['acts'].items() if not v.get('missing')})} 个活动")
    print("认出：" + "、".join(f"{k}→{data['headers'][i]}" for k, i in data["cols"].items()))
    print(f"规则：{ROUND_RULES[a.round]}；缺签退{'按活动时长认定' if a.missing == 'activity' else '认定 0 待核'}；"
          f"超活动上限截断；同一人时间重叠只算一次；达标线 {a.target:g} 小时")
    recs = res["recs"]
    print(f"\n一、认定：{sum(r['hours'] > 0 for r in recs)} 条有时长，合计 {round(sum(r['hours'] for r in recs), 2):g} 小时")
    for label in ("超上限截断", "缺签", "时间重叠", "签退早于签到"):
        n = sum(any(label in f for f in r["flags"]) for r in recs)
        if n:
            print(f"  {label}：{n} 条")
    print("\n二、按人累计（前 10）")
    ppl = sorted(res["people"].items(), key=lambda x: (x[0][0], -x[1]["hours"]))
    for k, v in ppl[:10]:
        print(f"  {k[0]} {k[1]}（尾号 {k[2] or '无'}）：{len(v['recs'])} 次，{v['hours']:g} 小时"
              + ("，达标" if v["ok"] else ""))
    ok = sum(v["ok"] for v in res["people"].values())
    print(f"\n三、达标名单：{ok} 人达到 {a.target:g} 小时（共 {len(res['people'])} 人）")
    pend = sum(r["pending"] for r in recs)
    if pend or data["issues"]:
        print(f"\n四、待核：{pend} 条记录没认定时长，另有 {len(data['issues'])} 处表格问题（见「待核」表）")
    f1 = write_excel(data, res, a.out_dir, a.round, a.target)
    f2, n = write_docx(res, a.out_dir, a.org, parse_day(a.date, "--date"), a.only_ok)
    print(f"\n已出：{f1}")
    print(f"已出：{f2}（{n} 人，每人一页，证件只显示尾号）" if f2 else "没有可出证明的人（认定时长都是 0）")
    print(f"\n{DISCLAIM}")
    return 0


def cmd_check(a):
    """内置小例子：手算的结果和脚本算的必须一致"""
    d = date(2026, 11, 8)

    def dt(h, m, day=d):
        return datetime.combine(day, time(h, m))

    def acts():
        return {("清扫", d): {"act": "清扫", "date": d, "start": dt(9, 0), "end": dt(12, 0), "cap": None},
                ("导览", d): {"act": "导览", "date": d, "start": dt(9, 0), "end": dt(12, 0), "cap": 2.0},
                ("义诊", d): {"act": "义诊", "date": d, "start": dt(9, 0), "end": dt(11, 0), "cap": None},
                ("敬老", d): {"act": "敬老", "date": d, "start": dt(14, 0), "end": dt(16, 0), "cap": None}}

    def rec(act, name, tin, tout, row, tail="1234"):
        return {"act_key": (act, d), "act": act, "date": d, "name": name, "tail": tail, "in": tin, "out": tout,
                "row": row, "note": ""}

    def one(rule="0.5", missing="zero", act="清扫", out=(11, 50)):
        r = rec(act, "甲", dt(9, 5), dt(*out) if out else None, 2)
        compute(acts(), [r], rule, missing)
        return r

    base = one()
    ov = [rec("清扫", "乙", dt(9, 0), dt(11, 0), 2), rec("义诊", "乙", dt(9, 0), dt(11, 0), 3),
          rec("敬老", "乙", dt(10, 0), dt(12, 0), 4)]
    res = compute(acts(), ov, "0.5", "zero")
    tgt = [rec("清扫", "丙", dt(8, 0), dt(18, 0), 2, "0001"), rec("清扫", "丙", dt(8, 0), dt(18, 0), 3, "0001")]
    tgt[1]["date"] = d + timedelta(days=1)
    tgt[1]["in"], tgt[1]["out"] = tgt[1]["in"] + timedelta(days=1), tgt[1]["out"] + timedelta(days=1)
    rt = compute(acts(), tgt, "0.5", "zero", 20)
    rt2 = compute(acts(), [dict(x, flags=[]) for x in tgt[:1]], "0.5", "zero", 20)
    cases = [
        ("09:05–11:50 实际时长 = 2 小时 45 分", hm(base["raw"]), "2 小时 45 分"),
        ("默认按 0.5 小时向下取整 → 2.5", base["hours"], 2.5),
        ("不取整 → 2.75", one("none")["hours"], 2.75),
        ("按 1 小时向下取整 → 2.0", one("1")["hours"], 2.0),
        ("活动上限 2 小时 → 认定 2.0", one(act="导览")["hours"], 2.0),
        ("超上限标「超上限截断」", any("超上限截断" in f for f in one(act="导览")["flags"]), True),
        ("缺签退 → 认定 0", one(out=None)["hours"], 0),
        ("缺签退标「缺签退待核」", one(out=None)["flags"], ["缺签退待核"]),
        ("缺签退按活动时长（9:00–12:00）→ 3.0", one(missing="activity", out=None)["hours"], 3.0),
        ("同时段两条（9–11 清扫、9–11 义诊）后一条认定 0", res["recs"][1]["hours"], 0),
        ("后一条标「时间重叠」", any("时间重叠" in f for f in res["recs"][1]["flags"]), True),
        ("部分重叠 10–12 只算 11–12 → 1.0", res["recs"][2]["hours"], 1.0),
        ("乙累计 = 2 + 0 + 1 = 3.0", res["people"][(2026, "乙", "1234")]["hours"], 3.0),
        ("丙两天各 10 小时 = 20 → 达标", rt["people"][(2026, "丙", "0001")]["ok"], True),
        ("丙只有 10 小时 → 未达标", rt2["people"][(2026, "丙", "0001")]["ok"], False),
        ("证件号只留尾号：110101199001011234 → 1234", tail4("110101199001011234"), "1234"),
        ("尾号带 X：11010119900101123X → 123X", tail4("11010119900101123x"), "123X"),
    ]
    bad = 0
    for label, got, want in cases:
        ok = got == want
        bad += not ok
        print(f"{'✔' if ok else '✘'} {label}" + ("" if ok else f"：算出来是 {got}"))
    print(f"\n{len(cases) - bad}/{len(cases)} 项通过。" + ("算法正常。" if not bad else "算法有问题，别拿结果用。"))
    return 0 if not bad else 1


def cmd_sample(a):
    from openpyxl import Workbook
    rnd = random.Random(15)
    acts = [("社区垃圾分类引导", date(2026, 3, 14), "08:30", "11:30", 3, "阳光社区"),
            ("图书馆整理", date(2026, 4, 18), "09:00", "12:00", 3, "市图书馆"),
            ("马拉松补给站", date(2026, 5, 10), "06:30", "12:30", 5, "滨江大道"),   # 上限比活动短：超出的截断
            ("敬老院陪伴", date(2026, 6, 20), "14:00", "17:00", 3, "康乐敬老院"),
            ("博物馆讲解", date(2026, 7, 25), "09:00", "16:00", 7, "市博物馆"),
            ("社区科普讲座", date(2026, 7, 25), "10:30", "12:00", 1.5, "阳光社区"),
            ("社区义诊协助", date(2026, 9, 12), "08:00", "11:00", 3, "阳光社区"),
            ("河道清洁", date(2026, 10, 17), "08:00", "11:00", 3, "东湖河道"),
            ("儿童课业辅导", date(2026, 11, 7), "14:00", "17:00", 3, "青少年宫")]
    people = [("陈晓", "110101199803151234"), ("林一凡", "330106200001024567"), ("王悦", "440305199912128901"),
              ("赵子涵", "510104200105053456"), ("孙明", "320102199707077890"), ("周婷", "370202200203032345"),
              ("吴昊", "420106199811116789"), ("郑可", "21010220001010123X"), ("黄磊", "350203199909099012"),
              ("何佳", "120101200204043210")]
    freq = [0.95, 0.9, 0.85, 0.7, 0.6, 0.5, 0.4, 0.3, 0.25, 0.2]
    planted = {("河道清洁", "王悦"), ("博物馆讲解", "孙明"), ("社区科普讲座", "孙明")}  # 下面单独造的
    wb = Workbook()
    ws = wb.active
    ws.title = "活动"
    ws.append(["活动", "日期", "开始", "结束", "时长上限", "地点"])
    for a_ in acts:
        ws.append([a_[0], a_[1].isoformat(), a_[2], a_[3], a_[4], a_[5]])
    ws = wb.create_sheet("签到记录")
    ws.append(["活动", "日期", "姓名", "证件号", "签到", "签退", "备注"])
    for act, d, st, en, cap, _ in acts:
        sh, sm = map(int, st.split(":"))
        eh, em = map(int, en.split(":"))
        for (name, pid), p in zip(people, freq):
            if rnd.random() > p or (act, name) in planted or act == "社区科普讲座":
                continue
            tin = datetime.combine(d, time(sh, sm)) + timedelta(minutes=rnd.choice([0, 3, 5, 10, 15]))
            tout = datetime.combine(d, time(eh, em)) - timedelta(minutes=rnd.choice([0, 5, 10, 20, 35]))
            ws.append([act, d.isoformat(), name, pid, tin.strftime("%H:%M"), tout.strftime("%H:%M"), ""])
    ws.append(["河道清洁", "2026-10-17", "王悦", "440305199912128901", "08:10", "", "忘了签退"])
    ws.append(["博物馆讲解", "2026-07-25", "孙明", "320102199707077890", "09:05", "11:50", ""])
    ws.append(["社区科普讲座", "2026-07-25", "孙明", "320102199707077890", "10:30", "12:00", "和讲解时间重叠"])
    ws.append(["图书馆整理", "2026-04-18", "新来的", "", "09:00", "12:00", "没填证件号"])
    for s in wb.worksheets:
        for c, w in zip("ABCDEFG", (20, 12, 10, 22, 8, 8, 16)):
            s.column_dimensions[c].width = w
    out = Path(a.out) if a.out else Path("志愿签到.xlsx")
    if out.is_dir():
        out = out / "志愿签到.xlsx"
    f = hk.new_path(out)
    wb.save(str(f))
    print(f"已造示例：{f}（2 张表：活动 {len(acts)} 个、签到记录）")
    print("故意留了：马拉松补给站上限 5 小时比活动短（会截断）、1 条缺签退、1 对时间重叠（孙明 7 月 25 日）、"
          "1 条没填证件号。")
    print(f"下一步：python3 vh.py stat {f.name} --org 某某志愿者协会")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读签到表、能写时长台账 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx  # noqa: F401
        print("python-docx 已装：能出个人服务证明 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt（不装就只能出 Excel 台账）")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="vh.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("stat", help="出志愿时长台账 Excel 和个人服务证明 Word")
    c.add_argument("file")
    c.add_argument("--round", choices=list(ROUND_RULES), default="0.5",
                   help="取整：none 不取整、0.5 按半小时向下（默认）、1 按整小时向下")
    c.add_argument("--missing", choices=["zero", "activity"], default="zero",
                   help="缺签退：zero 认定 0 待核（默认）、activity 按活动时长认定")
    c.add_argument("--target", type=float, default=TARGET, help="年度达标线（小时），默认 20")
    c.add_argument("--year", type=int, help="只算哪一年")
    c.add_argument("--org", default="（出具单位，盖章）", help="证明上的出具单位")
    c.add_argument("--date", help="证明落款日期（默认今天）")
    c.add_argument("--only-ok", action="store_true", help="只给达标的人出证明")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    s.add_parser("check", help="自检：用内置小例子核对时长、取整、截断、缺签退、重叠和达标")
    c = s.add_parser("sample", help="造一份示例表（活动、签到记录）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"stat": cmd_stat, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
