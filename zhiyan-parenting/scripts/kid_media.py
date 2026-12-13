"""育儿记录与活动：画成长曲线（PNG、Excel 图表），做成长手册（照片去掉 EXIF、按月龄分组）。

照片只由这里处理，AI 不打开照片。
"""
from __future__ import annotations

import datetime as _dt
import math
import os
from pathlib import Path

import kid_core as kc

PHOTO_EXT = {".jpg", ".jpeg", ".png", ".heic", ".heif", ".webp", ".tif", ".tiff", ".bmp"}
CHART_KEYS = (("weight", "体重", "kg"), ("height", "身长/身高", "cm"), ("head", "头围", "cm"))

# ---------------------------------------------------------------- 字体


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

# ---------------------------------------------------------------- 曲线


def _window(key: str, pts: list[kc.Point]) -> tuple[float, float]:
    xs = [p.x for p in pts]
    top = 36 if key == "head" else 81
    lo = max(0.0, math.floor(min(xs)) - 3)
    hi = min(float(top), math.ceil(max(xs)) + 6)
    if hi - lo < 6:
        lo = max(0.0, hi - 6)
    return lo, hi


def _ref_series(key: str, sex: str, lo: float, hi: float, n: int = 240) -> list[tuple[float, list[float] | None]]:
    out = []
    for i in range(n + 1):
        x = lo + (hi - lo) * i / n
        if key in ("height",) and lo < 24 < hi and abs(x - 24) < (hi - lo) / n:
            out.append((x, None))  # 2 岁前后分开画
            continue
        out.append((x, kc.ref_at(key, sex, x)))
    return out


def _nice(lo: float, hi: float, n: int = 6) -> list[float]:
    span = hi - lo
    raw = span / n
    mag = 10 ** math.floor(math.log10(raw))
    step = min((s * mag for s in (1, 2, 2.5, 5, 10) if s * mag >= raw), default=raw)
    first = math.ceil(lo / step) * step
    out, v = [], first
    while v <= hi + 1e-9:
        out.append(round(v, 6))
        v += step
    return out


def growth_png(kid: kc.Kid, ev: dict[str, list[kc.Point]], out: Path) -> list[str]:
    """一张 PNG，体重、身长/身高、头围各一块。返回画了哪几块。"""
    from PIL import Image, ImageDraw
    panels = [(k, n, u) for k, n, u in CHART_KEYS if any(p.band is not None for p in ev[k])]
    if not panels:
        return []
    W, PH = 1000, 520
    img = Image.new("RGB", (W, PH * len(panels)), "white")
    dr = ImageDraw.Draw(img)
    cjk, num = _cjk_font(22), _num_font(16)
    for idx, (key, name, unit) in enumerate(panels):
        top = idx * PH
        pts = [p for p in ev[key] if p.band is not None]
        lo, hi = _window(key, pts)
        ser = _ref_series(key, kid.sex, lo, hi)
        vals = [v for _, ls in ser if ls for v in (ls[0], ls[-1])] + [p.value for p in pts]
        ymin, ymax = min(vals), max(vals)
        pad = (ymax - ymin) * 0.06 or 1
        ymin, ymax = ymin - pad, ymax + pad
        L, R, T, B = 80, W - 70, top + 50, top + PH - 55

        def X(x):
            return L + (x - lo) / (hi - lo) * (R - L)

        def Y(y):
            return B - (y - ymin) / (ymax - ymin) * (B - T)
        for t in _nice(ymin, ymax):
            dr.line([(L, Y(t)), (R, Y(t))], fill=(235, 235, 235))
            dr.text((L - 8, Y(t)), f"{t:g}", fill=(90, 90, 90), font=num, anchor="rm")
        for t in _nice(lo, hi, 8):
            dr.line([(X(t), T), (X(t), B)], fill=(240, 240, 240))
            dr.text((X(t), B + 8), f"{t:g}", fill=(90, 90, 90), font=num, anchor="mt")
        dr.rectangle([L, T, R, B], outline=(150, 150, 150))
        for j, lab in enumerate(kc.LINES):
            color = (46, 125, 50) if lab == "P50" else (200, 80, 60) if lab in ("P3", "P97") else (175, 175, 175)
            width = 3 if lab == "P50" else 2
            seg = []
            for x, ls in ser + [(None, None)]:
                if ls is None:
                    if len(seg) > 1:
                        dr.line(seg, fill=color, width=width)
                    seg = []
                    continue
                seg.append((X(x), Y(ls[j])))
            last = next((ls for x, ls in reversed(ser) if ls), None)
            if last:
                dr.text((R + 6, Y(last[j])), lab, fill=color, font=num, anchor="lm")
        line = [(X(p.x), Y(p.value)) for p in pts]
        if len(line) > 1:
            dr.line(line, fill=(25, 90, 200), width=3)
        for p, (px, py) in zip(pts, line):
            if p.flags:
                dr.ellipse([px - 10, py - 10, px + 10, py + 10], outline=(230, 120, 0), width=3)
            dr.ellipse([px - 5, py - 5, px + 5, py + 5], fill=(25, 90, 200))
        title = f"{name}（{unit}）　横轴：{'矫正' if any(p.corrected for p in pts) else ''}月龄"
        if cjk:
            dr.text((L, top + 14), title, fill=(30, 30, 30), font=cjk)
        else:
            dr.text((L, top + 18), {"weight": "kg", "height": "cm", "head": "cm"}[key] + "  /  months", fill=(30, 30, 30), font=num)
    out.parent.mkdir(parents=True, exist_ok=True)
    img.save(out, "PNG", optimize=True)
    return [n for _, n, _ in panels]


def growth_xlsx_charts(wb, kid: kc.Kid, ev: dict[str, list[kc.Point]]) -> None:
    """每个指标一页：标准线（P3..P97）和孩子的点，Excel 自带的折线（散点）图。"""
    from openpyxl.chart import Reference, ScatterChart, Series
    from openpyxl.styles import Font
    for key, name, unit in CHART_KEYS:
        pts = [p for p in ev[key] if p.band is not None]
        if not pts:
            continue
        ws = wb.create_sheet(f"{name.replace('/', '')}曲线")
        lo, hi = _window(key, pts)
        ser = [(x, ls) for x, ls in _ref_series(key, kid.sex, lo, hi, 80) if ls]
        ws.append(["月龄", *kc.LINES, "", "孩子的月龄", f"孩子的{name}（{unit}）"])
        for c in ws[1]:
            c.font = Font(bold=True)
        for i, (x, ls) in enumerate(ser):
            ws.append([round(x, 2), *[round(v, 2) for v in ls]])
        for i, p in enumerate(pts):
            ws.cell(row=i + 2, column=10, value=round(p.x, 2))
            ws.cell(row=i + 2, column=11, value=p.value)
        ch = ScatterChart()
        ch.title = f"{name}（{unit}）"
        ch.style = 13
        ch.x_axis.title = "矫正月龄" if any(p.corrected for p in pts) else "月龄"
        ch.y_axis.title = unit
        ch.x_axis.scaling.min, ch.x_axis.scaling.max = lo, hi
        ys = [v for _, ls in ser for v in ls] + [p.value for p in pts]
        ch.y_axis.scaling.min, ch.y_axis.scaling.max = math.floor(min(ys)), math.ceil(max(ys))
        ch.x_axis.delete = False
        ch.y_axis.delete = False
        ch.height, ch.width = 11, 20
        n = len(ser)
        xref = Reference(ws, min_col=1, min_row=2, max_row=n + 1)
        for c in range(2, 9):
            s = Series(Reference(ws, min_col=c, min_row=1, max_row=n + 1), xref, title_from_data=True)
            s.marker.symbol = "none"
            s.smooth = False
            s.graphicalProperties.line.width = 28000 if c == 5 else 12000
            s.graphicalProperties.line.solidFill = "2E7D32" if c == 5 else "C8503C" if c in (2, 8) else "B0B0B0"
            ch.series.append(s)
        s = Series(Reference(ws, min_col=11, min_row=1, max_row=len(pts) + 1),
                   Reference(ws, min_col=10, min_row=2, max_row=len(pts) + 1), title_from_data=True)
        s.marker.symbol = "circle"
        s.marker.size = 7
        s.graphicalProperties.line.solidFill = "1959C8"
        s.graphicalProperties.line.width = 28000
        ch.series.append(s)
        ws.add_chart(ch, "M2")

# ---------------------------------------------------------------- 照片


def heif_ok() -> bool:
    try:
        import pillow_heif
        pillow_heif.register_heif_opener()
        return True
    except Exception:  # noqa: BLE001
        return False


def list_photos(paths: list[str]) -> list[Path]:
    out = []
    for s in paths:
        p = Path(s).expanduser()
        if p.is_dir():
            out += sorted(f for f in p.rglob("*") if f.is_file() and f.suffix.lower() in PHOTO_EXT and not f.name.startswith("."))
        elif p.is_file():
            out.append(p)
        else:
            raise kc.UserError(f"找不到：{p}")
    seen, uniq = set(), []
    for f in out:
        k = f.resolve()
        if k not in seen:
            seen.add(k)
            uniq.append(f)
    return uniq


def photo_time(path: Path) -> tuple[_dt.datetime | None, str]:
    """拍摄时间：先读 EXIF，读不到返回 (文件时间, '文件时间')；打不开返回 (None, 原因)。"""
    from PIL import Image
    try:
        with Image.open(path) as im:
            ex = im.getexif()
            raw = None
            try:
                raw = ex.get_ifd(0x8769).get(36867) or ex.get_ifd(0x8769).get(36868)
            except Exception:  # noqa: BLE001
                raw = None
            raw = raw or ex.get(306)
    except Exception as e:  # noqa: BLE001
        if path.suffix.lower() in (".heic", ".heif") and not heif_ok():
            return None, "HEIC 打不开（缺 pillow-heif），先在手机或电脑上转成 JPG"
        return None, f"打不开（{type(e).__name__}）"
    if raw:
        try:
            return _dt.datetime.strptime(str(raw).strip().replace("\x00", "")[:19], "%Y:%m:%d %H:%M:%S"), "EXIF"
        except ValueError:
            pass
    return _dt.datetime.fromtimestamp(path.stat().st_mtime), "文件时间"


def clean_photo(src: Path, dst: Path, size: int = 1600) -> None:
    """转正、缩小、重新存成 JPG：不带 EXIF（拍摄时间、GPS 位置、手机型号都去掉）。"""
    from PIL import Image, ImageOps
    with Image.open(src) as im:
        im = ImageOps.exif_transpose(im)
        if im.mode not in ("RGB", "L"):
            bg = Image.new("RGB", im.size, "white")
            im = im.convert("RGBA")
            bg.paste(im, mask=im.split()[-1])
            im = bg
        im = im.convert("RGB")
        im.thumbnail((size, size))
        im.save(dst, "JPEG", quality=85, optimize=True)


def spread(items: list, n: int) -> list:
    if len(items) <= n:
        return list(items)
    if n == 1:
        return [items[len(items) // 2]]
    return [items[round(i * (len(items) - 1) / (n - 1))] for i in range(n)]


def month_label(k: int) -> str:
    if k == 0:
        return "出生到满月"
    if k < 12:
        return f"{k} 个月"
    y, m = divmod(k, 12)
    return f"{y} 岁" + (f" {m} 个月" if m else "")


def album_docx(out: Path, title: str, intro: str, ending: str, sections: list[dict], unsure: list[tuple[Path, str]], tmp: Path) -> None:
    """sections: [{k, label, range, text, firsts, measures, photos:[(Path, datetime)]}]"""
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor

    def _east(rpr, name):
        rf = rpr.find(qn("w:rFonts"))
        if rf is None:
            rf = rpr.makeelement(qn("w:rFonts"), {})
            rpr.insert(0, rf)
        rf.set(qn("w:eastAsia"), name)

    doc = Document()
    for s in doc.sections:
        s.top_margin = s.bottom_margin = Cm(2)
        s.left_margin = s.right_margin = Cm(2)
    st = doc.styles["Normal"]
    st.font.name = "宋体"
    st.font.size = Pt(11)
    _east(st.element.get_or_add_rPr(), "宋体")

    def para(text, size=11, bold=False, center=False, color=None):
        p = doc.add_paragraph()
        r = p.add_run(text)
        r.font.size = Pt(size)
        r.bold = bold
        r.font.name = "黑体" if bold else "宋体"
        _east(r._element.get_or_add_rPr(), "黑体" if bold else "宋体")
        if color:
            r.font.color.rgb = RGBColor(*color)
        if center:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        return p

    n = [0]

    def photos(items):
        if not items:
            return
        t = doc.add_table(rows=math.ceil(len(items) / 2), cols=2)
        for i, (src, when) in enumerate(items):
            n[0] += 1
            dst = tmp / f"p{n[0]:04d}.jpg"
            clean_photo(src, dst)
            cell = t.cell(i // 2, i % 2)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run().add_picture(str(dst), width=Cm(7.8))
            if when:
                c = cell.add_paragraph(f"{when:%Y-%m-%d}")
                c.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for r in c.runs:
                    r.font.size = Pt(9)
                    r.font.color.rgb = RGBColor(120, 120, 120)

    para(title, 24, True, True)
    if intro:
        for line in intro.splitlines():
            if line.strip():
                para(line.strip(), 12, center=True)
    for sec in sections:
        doc.add_page_break()
        para(sec["label"], 18, True)
        para(sec["range"], 10, color=(120, 120, 120))
        if sec["text"]:
            for line in sec["text"].splitlines():
                if line.strip():
                    para(line.strip(), 12)
        if sec["firsts"]:
            para("这个月的第一次", 12, True)
            for d, f in sec["firsts"]:
                para(f"• {d}：{f}")
        if sec["measures"]:
            para("这个月量的", 12, True)
            for m in sec["measures"]:
                para("• " + m)
        photos(sec["photos"])
    if unsure:
        doc.add_page_break()
        para("拍摄日期不确定的照片", 18, True)
        para("这些照片里没有拍摄日期，没有放进上面的月份。", 10, color=(120, 120, 120))
        photos([(p, None) for p, _ in unsure])
    if ending:
        doc.add_page_break()
        for line in ending.splitlines():
            if line.strip():
                para(line.strip(), 12, center=True)
    out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out))
