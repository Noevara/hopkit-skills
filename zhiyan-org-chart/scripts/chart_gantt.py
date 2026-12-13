"""甘特图：读任务（文字或 Excel），排日期（前置任务、工作日、节假日调休），核对，出 Excel（改日期条会跟着动）和 PNG。"""
from __future__ import annotations

import datetime as dt
import re

from PIL import Image, ImageDraw

import draw_util as U
import hk_route as hk

S = 2
DATE = re.compile(r"^(?:(\d{4})[-/.年])?(\d{1,2})[-/.月](\d{1,2})日?$")
DUR = re.compile(r"^(\d+(?:\.\d)?)(天|日|工作日|个工作日|周|星期)$")


class Task:
    def __init__(self, name, line, phase=""):
        self.name, self.line, self.phase = name, line, phase
        self.start = self.end = None
        self.days = None
        self.workdays = False
        self.owner = ""
        self.pct = None
        self.pred = []
        self.ms = False
        self.ids = None


def holiday_info(d):
    try:
        from lunar_python.util import HolidayUtil
        h = HolidayUtil.getHoliday(d.year, d.month, d.day)
    except Exception:
        return None
    return (h.getName(), h.isWork()) if h else None


def is_work(d):
    h = holiday_info(d)
    if h:
        return h[1]
    return d.weekday() < 5


def add_work(d, n):
    """从 d（算第一天）起数 n 个工作日，返回最后一天"""
    while not is_work(d):
        d += dt.timedelta(1)
    k = 1
    while k < n:
        d += dt.timedelta(1)
        if is_work(d):
            k += 1
    return d


def next_work(d):
    d += dt.timedelta(1)
    while not is_work(d):
        d += dt.timedelta(1)
    return d


def count_work(a, b):
    n, d = 0, a
    while d <= b:
        n += is_work(d)
        d += dt.timedelta(1)
    return n


def pdate(tok, year):
    m = DATE.match(tok)
    if not m:
        return None
    try:
        return dt.date(int(m[1]) if m[1] else year, int(m[2]), int(m[3]))
    except ValueError:
        raise hk.UserError(f"日期「{tok}」不存在")


def parse_line(s, no, phase, year):
    t = Task("", no, phase)
    s = re.sub(r"(\d)\s*[~～至到]\s*(\d)", r"\1 \2", s)
    s = re.sub(r"(?:^|\s)(?:后|前置|after)\s*[:：]\s*", " 后:", s, flags=re.I)
    toks = [x for x in re.split(r"[\s|｜]+", s) if x]
    name = []
    for tok in toks:
        d = pdate(tok, year)
        if d:
            if t.start is None:
                t.start = d
            else:
                t.end = d
            continue
        m = DUR.match(tok)
        if m:
            v = float(m[1])
            t.days = int(round(v * (7 if m[2] in ("周", "星期") else 1)))
            if "工作" in m[2]:
                t.workdays = True
            elif m[2] in ("周", "星期"):
                t.workdays = None
            continue
        if re.fullmatch(r"\d{1,3}%", tok):
            t.pct = int(tok[:-1])
            continue
        if tok.startswith(("@", "＠")):
            t.owner = (t.owner + "、" + tok[1:]).strip("、")
            continue
        if tok.startswith("后:"):
            t.pred += [x for x in re.split(r"[,，、]", tok[2:]) if x]
            continue
        if tok in ("◆", "◇", "里程碑", "★"):
            t.ms = True
            continue
        name.append(tok)
    t.name = " ".join(name)
    if not t.name:
        raise hk.UserError(f"第 {no} 行没有任务名：{s}")
    return t


def read_text(txt, year):
    info, tasks, phase = {"name": ""}, [], ""
    for no, raw in enumerate(txt.splitlines(), 1):
        s = raw.strip()
        if not s or s.startswith("//"):
            continue
        if s.startswith("# "):
            info["name"] = s[2:].strip()
            continue
        if s.startswith("## "):
            phase = s[3:].strip()
            continue
        s = re.sub(r"^(?:[-*•·]|\d{1,3}[.、)）])\s+", "", s)
        tasks.append(parse_line(s, no, phase, year))
    return info, tasks


def read_book(f, year):
    import chart_tree
    rows = chart_tree.hk_rows(f)
    head = [str(h).strip() for h in rows[0]]

    def idx(*names):
        for i, h in enumerate(head):
            if any(n in h for n in names):
                return i
        return None
    c = {k: idx(*v) for k, v in {"name": ("任务", "名称", "工作", "事项"), "phase": ("阶段", "分组"), "start": ("开始",),
                                  "end": ("结束", "完成日", "截止"), "days": ("天数", "工期", "时长"), "owner": ("负责", "责任人"),
                                  "pct": ("进度", "完成%", "完成率"), "pred": ("前置", "依赖", "紧前"), "ms": ("里程碑",)}.items()}
    if c["name"] is None:
        raise hk.UserError("表头要有「任务」列，再加「开始」「结束」或「天数」；可选 阶段、负责人、进度、前置任务、里程碑")
    tasks = []
    for k, r in enumerate(rows[1:], 2):
        r = list(r) + [""] * (len(head) - len(r))
        g = {key: (r[i] if i is not None else "") for key, i in c.items()}
        if not str(g["name"]).strip():
            continue
        t = Task(str(g["name"]).strip(), k, str(g["phase"]).strip())
        for key in ("start", "end"):
            v = g[key]
            if isinstance(v, dt.datetime):
                v = v.date()
            if isinstance(v, dt.date):
                setattr(t, key, v)
            elif str(v).strip():
                d = pdate(str(v).strip().split()[0], year)
                if not d:
                    raise hk.UserError(f"第 {k} 行「{t.name}」的日期「{v}」看不懂，写成 2027-03-01")
                setattr(t, key, d)
        if str(g["days"]).strip():
            v = str(g["days"]).strip()
            m = DUR.match(v)
            if m:
                t.days, t.workdays = int(float(m[1]) * (7 if m[2] in ("周", "星期") else 1)), "工作" in m[2]
            elif re.fullmatch(r"\d+(\.0)?", v):
                t.days = int(float(v))
            else:
                raise hk.UserError(f"第 {k} 行「{t.name}」的天数「{v}」看不懂")
        t.owner = str(g["owner"]).strip()
        pv = str(g["pct"]).strip().rstrip("%")
        if pv:
            x = float(pv)
            t.pct = int(round(x * 100)) if x <= 1 and "." in pv else int(x)
        t.pred = [x for x in re.split(r"[,，、;；]", str(g["pred"])) if x.strip()]
        t.ms = str(g["ms"]).strip() in ("是", "Y", "y", "1", "◆", "√", "True")
        tasks.append(t)
    return {"name": ""}, tasks


def schedule(tasks, workdays, start=None):
    """补齐开始、结束：前置任务结束后接着做；没写前置也没写开始，就接在上一个任务后面。"""
    issues = []
    by = {}
    for i, t in enumerate(tasks, 1):
        by.setdefault(t.name, t)
        by.setdefault(str(i), t)
    for t in tasks:
        ps = []
        for p in t.pred:
            p = p.strip()
            if p not in by:
                raise hk.UserError(f"第 {t.line} 行「{t.name}」的前置任务「{p}」找不到（写任务名或序号）")
            if by[p] is t:
                raise hk.UserError(f"「{t.name}」把自己写成了前置任务")
            ps.append(by[p])
        t.pred = ps
    for t in tasks:
        t.given_both = bool(t.start and t.end and t.days)
    done, busy = set(), set()

    def solve(t, prev):
        if t in done:
            return
        if t in busy:
            raise hk.UserError(f"前置任务绕成了一圈，查一下「{t.name}」")
        busy.add(t)
        for p in t.pred:
            i = tasks.index(p)
            solve(p, tasks[i - 1] if i else None)
        wd = t.workdays if t.workdays is not None else False
        wd = wd or workdays
        if t.start is None:
            if t.pred:
                last = max(p.end for p in t.pred)
                t.start = next_work(last) if wd else last + dt.timedelta(1)
                if t.ms:
                    t.start = last
            elif t.end and t.days:
                t.start = t.end - dt.timedelta(t.days - 1)
            elif prev is not None and prev.end:
                t.start = prev.end if t.ms else (next_work(prev.end) if wd else prev.end + dt.timedelta(1))
            elif start:
                t.start = start
            else:
                raise hk.UserError(f"第 {t.line} 行「{t.name}」不知道哪天开始：写个开始日期，或者加 --start 项目开始日期")
        if t.end is None:
            if t.ms:
                t.end = t.start
            elif t.days:
                t.end = add_work(t.start, t.days) if wd else t.start + dt.timedelta(t.days - 1)
            else:
                t.end = t.start
                issues.append(("提醒", f"「{t.name}」没写结束日期和天数", "先按 1 天画"))
        t.wd = wd
        busy.discard(t)
        done.add(t)
    prev = None
    for t in tasks:
        solve(t, prev)
        prev = t
    return issues


def check(tasks, workdays, today=None):
    today = today or dt.date.today()
    out = []
    for t in tasks:
        w = f"「{t.name}」"
        if t.end < t.start:
            out.append(("✘", f"{w}结束 {t.end} 在开始 {t.start} 前面", "日期写反了，或者年份不对"))
        for p in t.pred:
            if t.start < p.end or (t.start == p.end and not t.ms and not p.ms):
                out.append(("✘", f"{w}{t.start} 开始，前置任务「{p.name}」{p.end} 才结束", "往后挪，或者去掉前置关系"))
        if t.days and t.start and t.end and not t.ms:
            real = count_work(t.start, t.end) if t.wd else (t.end - t.start).days + 1
            if real != t.days and t.given_both:
                out.append(("✘", f"{w}写了 {t.days} 天，{t.start}～{t.end} 实际 {real} 天", ""))
        for d, what in ((t.start, "开始"), (t.end, "结束")):
            h = holiday_info(d)
            if h and not h[1]:
                out.append(("提醒", f"{w}{what}日 {d:%m-%d} 是{h[0]}假期", "节假日不上班的话往后挪"))
            elif t.ms and d.weekday() >= 5 and not h:
                out.append(("提醒", f"{w}{d:%m-%d} 是周{'六日'[d.weekday() - 5]}", "里程碑（评审、上线、交付）一般放工作日"))
                break
            if t.ms:
                break
        if t.pct is not None and not 0 <= t.pct <= 100:
            out.append(("✘", f"{w}进度 {t.pct}%", "写 0～100"))
        if t.end < today and (t.pct or 0) < 100:
            out.append(("提醒", f"{w}{t.end} 就该完成，进度{'没写' if t.pct is None else f' {t.pct}%'}", "延期了的话改结束日期"))
        if not t.owner and not t.ms:
            out.append(("提醒", f"{w}没写负责人", "每项落到一个人，用 @名字"))
    owners = {}
    for t in tasks:
        for o in [x for x in re.split(r"[、,，]", t.owner) if x]:
            owners.setdefault(o, []).append(t)
    for o, ts in owners.items():
        ts = sorted([t for t in ts if not t.ms], key=lambda t: t.start)
        for a, b in zip(ts, ts[1:]):
            if b.start <= a.end:
                out.append(("提醒", f"{o} 同时做「{a.name}」和「{b.name}」（{b.start:%m-%d}～{min(a.end, b.end):%m-%d} 重叠）",
                            "人手够的话没关系"))
                break
    years = {d.year for t in tasks for d in (t.start, t.end)}
    try:
        from lunar_python.util import HolidayUtil
        miss = sorted(y for y in years if not HolidayUtil.getHolidays(y))
    except Exception:
        miss = sorted(years)
    if miss and (workdays or any(t.wd for t in tasks)):
        out.append(("提醒", f"{'、'.join(map(str, miss))} 年的放假安排还没公布", "这些年份只跳过周末，公布后重新排一次"))
    return out


def critical(tasks):
    end = max(t.end for t in tasks)
    last = [t for t in tasks if t.end == end]
    chain, cur = [], last[-1]
    while cur:
        chain.append(cur)
        cur = max(cur.pred, key=lambda p: p.end) if cur.pred else None
    return list(reversed(chain))


# ---------- Excel ----------

def to_xlsx(tasks, info, path, workdays, accent):
    from openpyxl import Workbook
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter as L
    wb = Workbook()
    ws = wb.active
    ws.title = "甘特图"
    lo = min(t.start for t in tasks)
    hi = max(t.end for t in tasks)
    span = (hi - lo).days + 1
    week = span > 120
    if week:
        lo = lo - dt.timedelta(lo.weekday())
        cols = [lo + dt.timedelta(7 * i) for i in range((hi - lo).days // 7 + 1)]
    else:
        cols = [lo + dt.timedelta(i) for i in range(span)]
    hol = sorted({d for t in tasks for d in daterange(lo, hi + dt.timedelta(7)) if holiday_info(d) and not holiday_info(d)[1]})
    adj = sorted({d for d in daterange(lo, hi + dt.timedelta(7)) if holiday_info(d) and holiday_info(d)[1]})
    hs = wb.create_sheet("节假日")
    hs.append(["放假（不上班）", "调休上班"])
    for i in range(max(len(hol), len(adj))):
        hs.append([hol[i] if i < len(hol) else None, adj[i] if i < len(adj) else None])
    for r in hs.iter_rows(min_row=2):
        for c in r:
            c.number_format = "yyyy-mm-dd"
    hs.column_dimensions["A"].width = hs.column_dimensions["B"].width = 16
    fixed = ["序号", "阶段", "任务", "负责人", "开始", "结束", "天数", "进度", "前置"]
    F0 = len(fixed) + 1
    ws.cell(1, 1, info.get("name") or "项目进度计划").font = Font(bold=True, size=14)
    ws.cell(1, 4, "改「开始」「结束」「进度」，右边的条会跟着变；天数" + ("按工作日算（扣掉周末和节假日、加上调休）" if any(t.wd for t in tasks) else "按日历天算")).font = Font(color="808080")
    for j, h in enumerate(fixed, 1):
        ws.cell(3, j, h)
    for j, d in enumerate(cols, F0):
        c = ws.cell(3, j, d)
        c.number_format = "m/d" if week else "d"
        c.alignment = Alignment(horizontal="center")
        if week or d.day == 1 or j == F0:
            ws.cell(2, j, f"{d.year}年{d.month}月" if j == F0 or d.month == 1 else f"{d.month}月").font = Font(bold=True, color="595959")
    thin = Side(style="thin", color="D9D9D9")
    for c in ws[3]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="F2F2F2")
        c.border = Border(bottom=thin)
    r0 = 4
    idx = {t: i for i, t in enumerate(tasks, 1)}
    for i, t in enumerate(tasks):
        r = r0 + i
        days = (f"=NETWORKDAYS(E{r},F{r},节假日!$A$2:$A$400)+COUNTIFS(节假日!$B$2:$B$400,\">=\"&E{r},节假日!$B$2:$B$400,\"<=\"&F{r})"
                if t.wd else f"=F{r}-E{r}+1")
        vals = [i + 1, t.phase, ("◆ " if t.ms else "") + t.name, t.owner, t.start, t.end, 0 if t.ms else days,
                (t.pct or 0) / 100, "、".join(str(idx[p]) for p in t.pred)]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (5, 6):
                c.number_format = "yyyy-mm-dd"
            if j == 8:
                c.number_format = "0%"
    rN = r0 + len(tasks) - 1
    first, last = L(F0), L(F0 + len(cols) - 1)
    rng = f"{first}{r0}:{last}{rN}"
    span_end = "+6" if week else ""
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'AND(LEFT($C{r0},1)="◆",{first}$3<=$E{r0},{first}$3{span_end}>=$E{r0})'],
                                                   fill=PatternFill("solid", fgColor="C00000"), stopIfTrue=True))
    ws.conditional_formatting.add(rng, FormulaRule(
        formula=[f"AND({first}$3{span_end}>=$E{r0},{first}$3<=$F{r0},{first}$3<$E{r0}+($F{r0}-$E{r0}+1)*$H{r0})"],
        fill=PatternFill("solid", fgColor=accent[0].lstrip("#")), stopIfTrue=True))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f"AND({first}$3{span_end}>=$E{r0},{first}$3<=$F{r0})"],
                                                   fill=PatternFill("solid", fgColor=accent[1].lstrip("#")), stopIfTrue=True))
    if not week:
        ws.conditional_formatting.add(rng, FormulaRule(
            formula=[f"OR(COUNTIF(节假日!$A$2:$A$400,{first}$3)>0,AND(WEEKDAY({first}$3,2)>5,COUNTIF(节假日!$B$2:$B$400,{first}$3)=0))"],
            fill=PatternFill("solid", fgColor="F2F2F2")))
    ws.conditional_formatting.add(f"{first}3:{last}3", FormulaRule(
        formula=[f"AND({first}$3<=TODAY(),{first}$3{span_end if week else ''}>=TODAY())"],
        fill=PatternFill("solid", fgColor="FFE699")))
    for col, w in zip("ABCDEFGHI", (5, 10, 26, 10, 11, 11, 6, 6, 6)):
        ws.column_dimensions[col].width = w
    for j in range(F0, F0 + len(cols)):
        ws.column_dimensions[L(j)].width = 5.5 if week else 3.2
    ws.freeze_panes = ws.cell(r0, F0)
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "1:3"
    for r in range(r0, rN + 1):
        for j in range(1, F0 + len(cols)):
            ws.cell(r, j).border = Border(bottom=thin)
    wb.save(path)
    return len(cols), week


def daterange(a, b):
    d = a
    while d <= b:
        yield d
        d += dt.timedelta(1)


# ---------- 图 ----------

def to_png(tasks, info, path, accent, today=None):
    today = today or dt.date.today()
    dark, mid, light = accent
    lo = min(t.start for t in tasks)
    hi = max(t.end for t in tasks)
    lo -= dt.timedelta(lo.weekday())
    hi += dt.timedelta(6 - hi.weekday())
    days = (hi - lo).days + 1
    dw = max(6, min(34, 1500 / days)) * S
    ft, fs, fb = U.F("sans", 17 * S), U.F("sans", 14 * S), U.F("bold", 17 * S)
    namew = max(fb.getlength(t.name) for t in tasks) + 40 * S
    namew = min(max(namew, 160 * S), 360 * S)
    ownw = max([fs.getlength(t.owner) for t in tasks] + [fs.getlength("负责人")]) + 24 * S
    datew = fs.getlength("12-31～12-31") + 24 * S
    rows = []
    phase = None
    for t in tasks:
        if t.phase and t.phase != phase:
            rows.append(("phase", t.phase))
            phase = t.phase
        rows.append(("task", t))
    rh = 34 * S
    m = 40 * S
    title_h = 64 * S if info.get("name") else 20 * S
    head = 52 * S
    gx = m + namew + ownw + datew
    W = int(gx + days * dw + m)
    H = int(m + title_h + head + rh * len(rows) + 50 * S)
    img = Image.new("RGB", (W, H), "#FFFFFF")
    d = ImageDraw.Draw(img)
    if info.get("name"):
        d.text((m, m + 34 * S), info["name"], font=U.F("bold", 30 * S), fill=dark, anchor="ls")
        d.text((W - m, m + 34 * S), f"{min(t.start for t in tasks):%Y-%m-%d} ～ {max(t.end for t in tasks):%Y-%m-%d}",
               font=fs, fill="#7F7F7F", anchor="rs")
    y0 = m + title_h
    gy = y0 + head
    gb = gy + rh * len(rows)
    for i in range(days):
        day = lo + dt.timedelta(i)
        x = gx + i * dw
        h = holiday_info(day)
        off = (h and not h[1]) or (not h and day.weekday() >= 5)
        if off and (dw >= 8 * S or (h and not h[1])):
            d.rectangle([x, gy, x + dw, gb], fill="#F3F3F3")
        if day.weekday() == 0:
            d.line([(x, gy - 18 * S), (x, gb)], fill="#E0E0E0", width=1)
            if dw * 7 > fs.getlength("12/31") + 4 * S:
                d.text((x + 3 * S, gy - 6 * S), f"{day.month}/{day.day}", font=fs, fill="#7F7F7F", anchor="ls")
        if day.day == 1 or i == 0:
            d.text((x + 3 * S, y0 + 18 * S), f"{day.year}年{day.month}月" if (day.month == 1 or i == 0) else f"{day.month}月",
                   font=fb, fill=dark, anchor="ls")
            d.line([(x, y0), (x, gb)], fill="#BFBFBF", width=int(1.2 * S))
    for j, (lab, x) in enumerate((("任务", m + 8 * S), ("负责人", m + namew + 8 * S), ("日期", m + namew + ownw + 8 * S))):
        d.text((x, gy - 6 * S), lab, font=fb, fill="#595959", anchor="ls")
    d.line([(m, gy), (W - m, gy)], fill="#BFBFBF", width=int(1.2 * S))
    crit = set(critical(tasks))
    pos = {}
    y = gy
    for kind, v in rows:
        cy = y + rh / 2
        if kind == "phase":
            d.rectangle([m, y, W - m, y + rh], fill=light)
            d.text((m + 8 * S, cy + 6 * S), v, font=fb, fill=dark, anchor="ls")
            ts = [t for t in tasks if t.phase == v]
            a, b = min(t.start for t in ts), max(t.end for t in ts)
            x1, x2 = gx + (a - lo).days * dw, gx + ((b - lo).days + 1) * dw
            d.rectangle([x1, cy - 3 * S, x2, cy + 3 * S], fill=dark)
            d.polygon([(x1, cy + 3 * S), (x1 + 7 * S, cy + 3 * S), (x1, cy + 10 * S)], fill=dark)
            d.polygon([(x2, cy + 3 * S), (x2 - 7 * S, cy + 3 * S), (x2, cy + 10 * S)], fill=dark)
        else:
            t = v
            name = t.name
            while ft.getlength(name) > namew - 24 * S and len(name) > 2:
                name = name[:-2] + "…"
            d.text((m + (20 if t.phase else 8) * S, cy + 6 * S), name, font=ft, fill="#262626", anchor="ls")
            d.text((m + namew + 8 * S, cy + 6 * S), t.owner, font=fs, fill="#595959", anchor="ls")
            ds = f"{t.start:%m-%d}" if t.ms or t.start == t.end else f"{t.start:%m-%d}～{t.end:%m-%d}"
            d.text((m + namew + ownw + 8 * S, cy + 6 * S), ds, font=fs, fill="#595959", anchor="ls")
            x1, x2 = gx + (t.start - lo).days * dw, gx + ((t.end - lo).days + 1) * dw
            if t.ms:
                cx, r = (x1 + x2) / 2, 9 * S
                d.polygon([(cx, cy - r), (cx + r, cy), (cx, cy + r), (cx - r, cy)], fill="#C00000")
                d.text((cx + r + 5 * S, cy + 5 * S), f"{t.start:%m-%d}", font=fs, fill="#C00000", anchor="ls")
                pos[t] = (cx - r, cx + r, cy)
            else:
                col = mid
                d.rounded_rectangle([x1 + 1, cy - 9 * S, x2 - 1, cy + 9 * S], radius=4 * S, fill=col,
                                    outline="#C00000" if t in crit and len(crit) > 1 else None, width=int(1.5 * S))
                if t.pct:
                    xp = x1 + (x2 - x1) * min(t.pct, 100) / 100
                    d.rounded_rectangle([x1 + 1, cy - 9 * S, max(x1 + 2, xp - 1), cy + 9 * S], radius=4 * S, fill=dark)
                    lab = f"{t.pct}%"
                    if fs.getlength(lab) + 8 * S < x2 - x1:
                        d.text((x1 + 5 * S, cy + 5 * S), lab, font=fs, fill="#FFFFFF", anchor="ls")
                pos[t] = (x1, x2, cy)
        d.line([(m, y + rh), (W - m, y + rh)], fill="#EDEDED", width=1)
        y += rh
    for t in tasks:
        for p in t.pred:
            if p in pos and t in pos:
                ax, ay = pos[p][1], pos[p][2]
                bx, by = pos[t][0], pos[t][2]
                mx = max(ax + 6 * S, bx - 8 * S) if bx - ax > 14 * S else ax + 6 * S
                pts = [(ax, ay), (mx, ay), (mx, by - (10 * S if by > ay else -10 * S)) if bx <= ax + 14 * S else (mx, by), (bx, by)]
                if bx <= ax + 14 * S:
                    pts = [(ax, ay), (ax + 6 * S, ay), (ax + 6 * S, by), (bx, by)]
                d.line(pts, fill="#8C8C8C", width=int(1.2 * S))
                d.polygon([(bx, by), (bx - 6 * S, by - 4 * S), (bx - 6 * S, by + 4 * S)], fill="#8C8C8C")
    if lo <= today <= hi:
        x = gx + ((today - lo).days + .5) * dw
        d.line([(x, gy - 4 * S), (x, gb)], fill="#E04040", width=int(1.6 * S))
        d.text((x, gb + 18 * S), "今天", font=fs, fill="#E04040", anchor="ms")
    d.text((m, H - 16 * S), "灰色是周末和节假日（调休上班的日子不灰）；深色是已完成部分；红框是决定总工期的任务链；◆ 是里程碑",
           font=fs, fill="#9E9E9E", anchor="ls")
    img.save(path, dpi=(192, 192))
    return W, H
