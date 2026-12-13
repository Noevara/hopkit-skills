"""看病前准备的图和文件：趋势图（Pillow）、吃药表 Word、吃药提醒日历。

  trend_png(panels, 路径)         panels: [{"title", "title_en", "series": [(名, [(日期, 数)])], "band": (下限, 上限) 或 None}]
  meds_docx(meds, 路径, 称呼, 开始日期)   一周打勾表，横版 A4
  meds_ics(meds, 路径, 称呼, 今天)        每种药每个时间一个每天重复的提醒，到停药日为止
"""
from __future__ import annotations

import datetime as _dt
import hashlib
import math
import os
from pathlib import Path

import health_core as hc

WEEK = "一二三四五六日"
COLORS = [(31, 119, 180), (214, 39, 40), (44, 160, 44), (148, 103, 189), (255, 127, 14)]


def _cjk_font(size: int):
    from PIL import ImageFont
    win = os.environ.get("WINDIR", r"C:\Windows")
    for f in ("/System/Library/Fonts/PingFang.ttc", "/System/Library/Fonts/STHeiti Medium.ttc",
              "/System/Library/Fonts/Hiragino Sans GB.ttc", "/Library/Fonts/Arial Unicode.ttf",
              os.path.join(win, "Fonts", "msyh.ttc"), os.path.join(win, "Fonts", "msyh.ttf"),
              os.path.join(win, "Fonts", "simhei.ttf"), os.path.join(win, "Fonts", "simsun.ttc"),
              "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc",
              "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc"):
        try:
            if os.path.exists(f):
                return ImageFont.truetype(f, size)
        except OSError:
            continue
    return None


def _num_font(size: int):
    from PIL import ImageFont
    try:
        return ImageFont.load_default(size=size)
    except TypeError:
        return ImageFont.load_default()


def _nice(lo: float, hi: float, n: int = 5) -> list[float]:
    span = hi - lo
    if span <= 0:
        return [lo]
    step = 10 ** math.floor(math.log10(span / n))
    for m in (1, 2, 2.5, 5, 10):
        if span / (step * m) <= n:
            step *= m
            break
    t = math.ceil(lo / step) * step
    out = []
    while t <= hi + 1e-9:
        out.append(round(t, 10))
        t += step
    return out

# ---------------------------------------------------------------- 趋势图


def trend_png(panels: list[dict], out: Path) -> int:
    from PIL import Image, ImageDraw
    if not panels:
        return 0
    cols = 2 if len(panels) > 1 else 1
    PW, PH = 640, 320
    rows = math.ceil(len(panels) / cols)
    im = Image.new("RGB", (PW * cols, PH * rows), "white")
    dr = ImageDraw.Draw(im)
    cjk, num = _cjk_font(20), _num_font(15)
    for idx, p in enumerate(panels):
        ox, oy = (idx % cols) * PW, (idx // cols) * PH
        L, R, T, B = ox + 70, ox + PW - 30, oy + 52, oy + PH - 50
        pts = [(d, v) for _, s in p["series"] for d, v in s]
        days = [d.toordinal() for d, _ in pts]
        x0, x1 = min(days), max(days)
        if x1 == x0:
            x0, x1 = x0 - 1, x1 + 1
        vals = [v for _, v in pts] + [b for b in (p.get("band") or ()) if b is not None]
        ymin, ymax = min(vals), max(vals)
        pad = (ymax - ymin) * 0.12 or abs(ymax) * 0.1 or 1
        ymin, ymax = ymin - pad, ymax + pad

        def X(d):
            return L + (d.toordinal() - x0) / (x1 - x0) * (R - L)

        def Y(y):
            return B - (y - ymin) / (ymax - ymin) * (B - T)
        band = p.get("band")
        if band and (band[0] is not None or band[1] is not None):
            lo = band[0] if band[0] is not None else ymin
            hi = band[1] if band[1] is not None else ymax
            dr.rectangle([L, Y(min(hi, ymax)), R, Y(max(lo, ymin))], fill=(232, 245, 233))
        for t in _nice(ymin, ymax):
            dr.line([(L, Y(t)), (R, Y(t))], fill=(230, 230, 230))
            dr.text((L - 8, Y(t)), f"{t:g}", fill=(90, 90, 90), font=num, anchor="rm")
        span = x1 - x0
        fmt = "%m-%d" if span < 300 else "%Y-%m"
        step = max(1, math.ceil(span / 4))
        for o in range(x0, x1 + 1, step):
            d = _dt.date.fromordinal(o)
            dr.text((X(d), B + 8), d.strftime(fmt), fill=(90, 90, 90), font=num, anchor="mt")
        dr.rectangle([L, T, R, B], outline=(170, 170, 170))
        for si, (name, s) in enumerate(p["series"]):
            c = COLORS[si % len(COLORS)]
            s = sorted(s)
            if len(s) > 1:
                dr.line([(X(d), Y(v)) for d, v in s], fill=c, width=2)
            for d, v in s:
                dr.ellipse([X(d) - 4, Y(v) - 4, X(d) + 4, Y(v) + 4], fill=c)
            if len(p["series"]) > 1:
                lx = R - 10 - (len(p["series"]) - si) * 110
                dr.line([(lx, oy + 36), (lx + 20, oy + 36)], fill=c, width=3)
                dr.text((lx + 26, oy + 36), name if cjk else p.get("names_en", [str(si + 1)] * 9)[si], fill=(60, 60, 60),
                        font=cjk or num, anchor="lm")
        title = p["title"] if cjk else p["title_en"]
        dr.text((ox + 16, oy + 14), title, fill=(30, 30, 30), font=cjk or num)
    im.save(out)
    return len(panels)

# ---------------------------------------------------------------- 吃药表


def _each(m: dict) -> str:
    return m.get("each") or "照医嘱或药盒，问医生或药师"


def _when(m: dict) -> str:
    return "、".join(hc.slot_label(t) for t in m.get("times") or []) or "照医嘱或药盒，问医生或药师"


def meds_docx(meds: list[dict], out: Path, who: str, start: _dt.date) -> None:
    from docx import Document
    from docx.enum.section import WD_ORIENT
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    doc = Document()
    sec = doc.sections[0]
    sec.orientation = WD_ORIENT.LANDSCAPE
    sec.page_width, sec.page_height = Cm(29.7), Cm(21.0)
    sec.left_margin = sec.right_margin = sec.top_margin = sec.bottom_margin = Cm(1.5)

    def font(run, size, bold=False):
        run.font.name = "宋体"
        run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")
        run.font.size = Pt(size)
        run.bold = bold
    p = doc.add_paragraph()
    font(p.add_run(f"{who}的吃药表（{start:%Y-%m-%d} 起一周）"), 16, True)
    days = [start + _dt.timedelta(k) for k in range(7)]
    head = ["药名", "每次", "时间", "饭前饭后"] + [f"{d:%m-%d} 周{WEEK[d.weekday()]}" for d in days]
    rows = []
    for t0, m in sorted(((t, m) for m in meds for t in (m.get("times") or [""])), key=lambda x: (x[0] or "99", meds.index(x[1]))):
        for t in (t0,):
            on = [(not m.get("start") or d >= _dt.date.fromisoformat(m["start"])) and
                  (not m.get("until") or d <= _dt.date.fromisoformat(m["until"])) for d in days]
            rows.append([m["name"], _each(m), hc.slot_label(t) if t else "照医嘱或药盒", m.get("meal") or ""] +
                        ["□" if x else "—" for x in on])
    t = doc.add_table(rows=1 + len(rows), cols=len(head))
    t.style = "Table Grid"
    t.autofit = False
    widths = [4.6, 3.2, 1.6, 1.8] + [(26.7 - 11.2) / 7] * 7
    for row in t.rows:
        row.height = Cm(1.0)
        for j, c in enumerate(row.cells):
            c.width = Cm(widths[j])
    for j, h in enumerate(head):
        font(t.cell(0, j).paragraphs[0].add_run(h), 10, True)
    for i, r in enumerate(rows, 1):
        for j, v in enumerate(r):
            font(t.cell(i, j).paragraphs[0].add_run(v), 14 if v == "□" else 10)
    for line in ("吃了就在格子里打勾。「—」是这天不在吃药的日子里（还没开始或已经停了）。",
                 "药名、每次多少、什么时候吃都照药盒或医嘱抄；本表不算药量，不建议停药、换药，有疑问问医生或药师。"):
        p = doc.add_paragraph()
        font(p.add_run(line), 9)
    out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out))

# ---------------------------------------------------------------- 一页纸


def compact_docx(path: Path, margin_cm: float = 1.5, width_cm: float = 18.0) -> None:
    """md_to_docx 出来的 Word 压成一页 A4 的排法：字小一号、段距收紧、表格按内容分列宽。"""
    from docx import Document
    from docx.shared import Cm, Pt
    doc = Document(str(path))
    for s in doc.sections:
        s.top_margin = s.bottom_margin = s.left_margin = s.right_margin = Cm(margin_cm)
    for p in doc.paragraphs:
        for r in p.runs:
            sz = r.font.size.pt if r.font.size else 10.5
            r.font.size = Pt(15 if sz >= 16 else 11 if sz >= 12 else 9.5)
        p.paragraph_format.space_before = Pt(4 if any(r.bold for r in p.runs) and len(p.runs) == 1 else 0)
        p.paragraph_format.space_after = Pt(1)
        p.paragraph_format.line_spacing = 1.0
    for t in doc.tables:
        t.autofit = False
        n = len(t.columns)
        need = [3.0] * n
        for row in t.rows:
            for j, c in enumerate(row.cells[:n]):
                need[j] = max(need[j], min(30.0, float(len(c.text))))
        ws = [width_cm * x / sum(need) for x in need]
        for row in t.rows:
            for j, c in enumerate(row.cells[:n]):
                c.width = Cm(ws[j])
                for p in c.paragraphs:
                    p.paragraph_format.space_after = Pt(0)
                    p.paragraph_format.line_spacing = 1.0
                    for r in p.runs:
                        r.font.size = Pt(9)
    doc.save(str(path))

# ---------------------------------------------------------------- 吃药提醒


def _esc(s: str) -> str:
    return s.replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")


def _fold(line: str) -> str:
    if len(line.encode("utf-8")) <= 75:
        return line
    out, cur, limit = [], b"", 75
    for ch in line:
        e = ch.encode("utf-8")
        if len(cur) + len(e) > limit:
            out.append(cur.decode("utf-8"))
            cur, limit = b"", 74
        cur += e
    out.append(cur.decode("utf-8"))
    return "\r\n ".join(out)


def meds_ics(meds: list[dict], out: Path, who: str, today: _dt.date) -> int:
    """按当地时间（不带时区）每天提醒；有停药日的到那天为止。没写时间的不提醒。"""
    L = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//health-tool//CN", "CALSCALE:GREGORIAN", "METHOD:PUBLISH",
         f"X-WR-CALNAME:{_esc(who + '吃药提醒')}"]
    stamp = today.strftime("%Y%m%dT000000Z")
    n = 0
    for m in meds:
        start = max(today, _dt.date.fromisoformat(m["start"])) if m.get("start") else today
        until = _dt.date.fromisoformat(m["until"]) if m.get("until") else None
        if until and until < start:
            continue
        for t in m.get("times") or []:
            h, mi = map(int, t.split(":"))
            s = _dt.datetime.combine(start, _dt.time(h, mi))
            uid = hashlib.md5(f"{who}|{m['name']}|{t}".encode()).hexdigest()[:16]
            title = f"{who}吃药：{m['name']}" + (f" {m['each']}" if m.get("each") else "")
            desc = "，".join(x for x in (m.get("meal"), "照药盒或医嘱；有疑问问医生或药师") if x)
            rule = "RRULE:FREQ=DAILY" + (f";UNTIL={until:%Y%m%d}T235959" if until else "")
            L += ["BEGIN:VEVENT", f"UID:{uid}@health-tool", f"DTSTAMP:{stamp}", f"DTSTART:{s:%Y%m%dT%H%M%S}",
                  f"DTEND:{s + _dt.timedelta(minutes=10):%Y%m%dT%H%M%S}", rule, f"SUMMARY:{_esc(title)}", f"DESCRIPTION:{_esc(desc)}",
                  "BEGIN:VALARM", "ACTION:DISPLAY", f"DESCRIPTION:{_esc(title)}", "TRIGGER:PT0M", "END:VALARM", "END:VEVENT"]
            n += 1
    L.append("END:VCALENDAR")
    out.write_bytes(("\r\n".join(_fold(x) for x in L) + "\r\n").encode("utf-8"))
    return n
