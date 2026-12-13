"""海报内容（JSON）→ 单页可编辑 .pptx：页面就是海报尺寸，分栏版式，原生可编辑图表。"""

from __future__ import annotations

import math
import re
from dataclasses import dataclass, field
from itertools import combinations
from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_MARKER_STYLE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Cm, Pt

import datatools as dtl

PPT_MAX_CM = 142.24  # PowerPoint 页面上限 56 英寸
PPT_MIN_CM = 2.54
A0_SIDE = math.sqrt(84.1 * 118.9)

# 名称: (宽 cm, 高 cm, 说明)，按竖版写
PRESETS = {
    "A0": (84.1, 118.9, "国内外会议最常见"),
    "A1": (59.4, 84.1, "部分国内会议、校内学术展示"),
    "A2": (42.0, 59.4, "小型研讨会、实验室展示"),
    "36x48in": (91.44, 121.92, "北美会议常见（3 × 4 英尺）"),
    "42x42in": (106.68, 106.68, "部分北美会议的方形展位"),
    "90x120cm": (90.0, 120.0, "国内会议展板常见"),
    "60x90cm": (60.0, 90.0, "国内会议小号展板"),
}

# A0 上的字号（pt），其他尺寸按面积等比换算
FONT_A0 = {
    "title": 96, "title_min": 72, "authors": 44, "affil": 32, "contact": 28,
    "section": 52, "section_min": 40, "body": 32, "body_min": 24, "highlight": 40,
    "caption": 26, "footer": 24, "footer_min": 20, "chart": 26, "read_min": 20,
}

THEMES = {
    "深蓝": {"primary": "1F3A5F", "accent": "D9822B", "tint": "EDF2F8", "soft": "C9D6E3"},
    "墨绿": {"primary": "0E4D4A", "accent": "C9A227", "tint": "E8F3F1", "soft": "BFD9D5"},
    "绛紫": {"primary": "3B2D5C", "accent": "D9822B", "tint": "F0EDF6", "soft": "D2CBE3"},
}
THEME_ALIASES = {"蓝": "深蓝", "blue": "深蓝", "绿": "墨绿", "green": "墨绿", "紫": "绛紫", "purple": "绛紫"}
TEXT, MUTED, LINE, ZEBRA, WHITE = "1F2937", "6B7280", "D1D5DB", "F6F7F9", "FFFFFF"
SERIES_COLORS = ["1F3A5F", "D9822B", "3A8FB7", "4E9A6B", "B5517A", "7A7A7A"]
BLOCK_TYPES = ("text", "bullets", "chart", "image", "table", "highlight")
TB_MARGIN = 0.15  # 文本框内边距 cm
LINE_BODY, LINE_TITLE = 1.25, 1.1
PORTRAIT_WORDS = ("竖", "portrait", "vertical")
LANDSCAPE_WORDS = ("横", "landscape", "horizontal")


class SpecError(Exception):
    pass


def rgb(h: str) -> RGBColor:
    return RGBColor.from_string(h)


def as_list(v) -> list:
    if v is None:
        return []
    return v if isinstance(v, list) else [v]


def blend(hex_color: str, toward: str = "FFFFFF", t: float = 0.5) -> str:
    a = [int(hex_color[i:i + 2], 16) for i in (0, 2, 4)]
    b = [int(toward[i:i + 2], 16) for i in (0, 2, 4)]
    return "".join(f"{round(x + (y - x) * t):02X}" for x, y in zip(a, b))


# ---------- 尺寸 ----------

@dataclass
class Size:
    label: str        # 文件名里用，如 A0竖版
    width: float      # 页面宽 cm（pptx 里的）
    height: float
    orient: str       # 竖版 / 横版 / 方形
    print_scale: float = 1.0

    @property
    def print_w(self):
        return self.width * self.print_scale

    @property
    def print_h(self):
        return self.height * self.print_scale


def _orient_of(word) -> str | None:
    w = str(word or "").lower()
    if any(k in w for k in LANDSCAPE_WORDS):
        return "横版"
    if any(k in w for k in PORTRAIT_WORDS):
        return "竖版"
    return None


def _num(s: str) -> str:
    return f"{float(s):g}"


def resolve_size(size, orientation=None, print_scale=1.0) -> Size:
    try:
        scale = float(print_scale or 1)
    except (TypeError, ValueError):
        raise SpecError("print_scale 要写成数字，如 2 表示按 200% 放大打印")
    if scale < 1:
        raise SpecError("print_scale 不能小于 1")
    want = _orient_of(orientation)
    if orientation and not want:
        raise SpecError(f"orientation 只能写 竖版 / 横版（或 portrait / landscape），现在是「{orientation}」")
    if size is None:
        size = "A0"
    if isinstance(size, dict):
        if "width_cm" in size and "height_cm" in size:
            w, h = float(size["width_cm"]), float(size["height_cm"])
        elif "width_in" in size and "height_in" in size:
            w, h = float(size["width_in"]) * 2.54, float(size["height_in"]) * 2.54
        else:
            raise SpecError('自定义尺寸要写成 {"width_cm": 宽, "height_cm": 高}（或 width_in / height_in，单位英寸）')
        label = f"自定义{w:g}x{h:g}cm"
        return _check_size(Size(label, w, h, _orient_wh(w, h), 1.0), scale)
    raw = str(size).strip()
    key = re.sub(r"\s+", "", raw).lower().replace("×", "x").replace("*", "x")
    word = _orient_of(key)
    for wd in ("竖版", "横版", "竖", "横", "portrait", "landscape", "-", "_"):
        key = key.replace(wd, "")
    want = want or word
    for name, (w, h, _) in PRESETS.items():
        n = name.lower()
        if key == n:
            return _preset(name, w, h, want or ("方形" if w == h else "竖版"), scale)
        m = re.fullmatch(r"([\d.]+)x([\d.]+)(cm|in)", n)
        if m and key == f"{m.group(2)}x{m.group(1)}{m.group(3)}":
            return _preset(name, w, h, want or "横版", scale)
    m = re.fullmatch(r"([\d.]+)x([\d.]+)(cm|in|英寸|厘米)?", key)
    if m:
        k = 2.54 if m.group(3) in ("in", "英寸") else 1.0
        w, h = float(m.group(1)) * k, float(m.group(2)) * k
        if want == "横版" and w < h or want == "竖版" and w > h:
            w, h = h, w
        return _check_size(Size(f"自定义{w:g}x{h:g}cm", w, h, _orient_wh(w, h)), scale)
    raise SpecError(f"不认识的尺寸「{raw}」。可用：{'、'.join(PRESETS)}，或自定义 {{\"width_cm\": 宽, \"height_cm\": 高}}。"
                    "运行 poster.py sizes 可以看全部预置尺寸")


def _orient_wh(w, h) -> str:
    return "方形" if abs(w - h) < 0.01 else ("竖版" if h > w else "横版")


def _preset(name, w, h, orient, scale) -> Size:
    if orient == "横版" and w != h:
        w, h = h, w
    if w == h:
        label = f"{name}方形"
    elif orient == "横版" and "x" in name:
        m = re.fullmatch(r"([\d.]+)x([\d.]+)(cm|in)", name)
        label = f"{m.group(2)}x{m.group(1)}{m.group(3)}横版"
    else:
        label = f"{name}{orient}"
    return _check_size(Size(label, w, h, _orient_wh(w, h)), scale)


def _check_size(sz: Size, scale: float) -> Size:
    pw, ph = sz.width, sz.height
    sz.width, sz.height, sz.print_scale = pw / scale, ph / scale, scale
    big = max(sz.width, sz.height)
    if big > PPT_MAX_CM + 1e-6:
        k = math.ceil(big / PPT_MAX_CM)
        raise SpecError(
            f"海报尺寸 {pw:g} × {ph:g} cm 超过了 PowerPoint 页面上限（最长边 {PPT_MAX_CM} cm，即 56 英寸），做不出这么大的页面。"
            f"办法：按 1/{k} 比例设计，在 JSON 里写 \"size\": {{\"width_cm\": {pw:g}, \"height_cm\": {ph:g}}} 再加 \"print_scale\": {k}，"
            f"脚本会生成 {pw / k:.1f} × {ph / k:.1f} cm 的页面、字号和印刷检查都按放大后计算；打印时告诉打印店按 {k * 100}% 放大输出")
    if min(sz.width, sz.height) < PPT_MIN_CM:
        raise SpecError(f"海报尺寸太小：最短边至少 {PPT_MIN_CM} cm")
    return sz


def sizes_table() -> list[tuple[str, str, str, str, str]]:
    rows = []
    for name, (w, h, note) in PRESETS.items():
        orients = ["方形"] if w == h else ["竖版", "横版"]
        for o in orients:
            sz = _preset(name, w, h, o, 1.0)
            fs = math.sqrt(sz.width * sz.height) / A0_SIDE
            rows.append((sz.label, f"{sz.width:g} × {sz.height:g} cm", f"{sz.width / 2.54:.1f} × {sz.height / 2.54:.1f} in",
                         f"正文 {round(FONT_A0['body'] * fs)} pt / 标题 {round(FONT_A0['title'] * fs)} pt", note))
    return rows


# ---------- 上下文 ----------

@dataclass
class Ctx:
    spec_dir: Path
    roots: list[Path]
    size: Size
    theme: dict
    columns: int
    font_ea: str = "Microsoft YaHei"
    font_latin: str = "Arial"
    warnings: list[str] = field(default_factory=list)
    chart_notes: list[str] = field(default_factory=list)
    manual: list[str] = field(default_factory=list)
    chart_blocks: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    fig_no: int = 0

    @property
    def W(self):
        return self.size.width

    @property
    def H(self):
        return self.size.height

    @property
    def fs(self) -> float:
        """字号系数：按打印尺寸相对 A0 的面积换算，再除以打印放大倍数。"""
        return math.sqrt(self.size.print_w * self.size.print_h) / A0_SIDE / self.size.print_scale

    @property
    def u(self) -> float:
        """几何系数：页面短边相对 A0 短边。"""
        return min(self.W, self.H) / 84.1

    def pt(self, key: str) -> float:
        return round(FONT_A0[key] * self.fs * 2) / 2

    def resolve(self, p: str) -> Path:
        cand = Path(p).expanduser()
        if cand.is_absolute():
            return cand
        for base in [*self.roots, self.spec_dir]:
            if (base / cand).exists():
                return base / cand
        return (self.roots[0] if self.roots else self.spec_dir) / cand

    def rel(self, path: Path) -> str:
        for base in self.roots:
            try:
                return path.resolve().relative_to(base.resolve()).as_posix()
            except ValueError:
                continue
        return path.name


# ---------- 文字与估算 ----------

@dataclass
class Para:
    text: str
    level: int = 0
    bullet: bool = False
    bold: bool = False
    color: str = TEXT
    scale: float = 1.0
    line: float = LINE_BODY
    gap: float = 0.35


def text_em(s: str) -> float:
    w = 0.0
    for ch in s.replace("**", ""):
        o = ord(ch)
        if o >= 0x2E80:
            w += 1.0
        elif ch == " ":
            w += 0.28
        elif ch.isupper() or ch.isdigit():
            w += 0.62
        else:
            w += 0.52
    return w * 1.03


def para_size(p: Para, size: float) -> float:
    return round(size * p.scale * (0.9 if p.level else 1) * 2) / 2


def bullet_marl(sz: float, level: int) -> float:
    """项目符号缩进（cm）。"""
    return sz / 72 * 2.54 * (1.1 + 1.0 * level)


def para_height(text: str, sz: float, indent_cm: float, line_pt: float, after_pt: float, inner_w: float) -> float:
    em = sz / 72 * 2.54
    avail = max(inner_w - indent_cm, em * 2)
    lines = sum(max(1, math.ceil(text_em(seg) * em / avail)) for seg in (text.split("\n") or [""]))
    return (lines * line_pt + after_pt) / 72 * 2.54


def measure(paras: list[Para], size: float, inner_w: float) -> float:
    total = 0.0
    for p in paras:
        sz = para_size(p, size)
        total += para_height(p.text, sz, bullet_marl(sz, p.level) if p.bullet else 0, sz * p.line, sz * p.gap, inner_w)
    return total


def box_height(paras, size, w) -> float:
    return measure(paras, size, w - 2 * TB_MARGIN) + 2 * TB_MARGIN


def n_lines(text: str, sz: float, inner_w: float) -> int:
    em = sz / 72 * 2.54
    return max(1, math.ceil(text_em(text) * em / max(inner_w, em)))


def rich_runs(text: str) -> list[tuple[str, bool]]:
    parts = re.split(r"(\*\*.+?\*\*)", text)
    return [(p[2:-2], True) if p.startswith("**") and p.endswith("**") else (p, False) for p in parts if p]


def style_font(font, size: float, bold=False, color=TEXT, ctx: Ctx | None = None, italic=False):
    font.size = Pt(size)
    font.bold = bold
    font.italic = italic
    font.color.rgb = rgb(color)
    font.name = ctx.font_latin if ctx else "Arial"
    rpr = font._rPr
    for old in rpr.findall(qn("a:ea")):
        rpr.remove(old)
    el = OxmlElement("a:ea")
    el.set("typeface", ctx.font_ea if ctx else "Microsoft YaHei")
    rpr.find(qn("a:latin")).addnext(el)


def add_box(slide, x, y, w, h, name: str, anchor=MSO_ANCHOR.TOP, margin=TB_MARGIN):
    tb = slide.shapes.add_textbox(Cm(x), Cm(y), Cm(w), Cm(h))
    tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = anchor
    for side in ("left", "right", "top", "bottom"):
        setattr(tf, f"margin_{side}", Cm(margin))
    return tb


def write_paras(tf, paras: list[Para], size: float, ctx: Ctx, align=PP_ALIGN.LEFT):
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        sz = para_size(para, size)
        p.alignment = align
        p.line_spacing = Pt(sz * para.line)
        p.space_after = Pt(sz * para.gap)
        for txt, b in rich_runs(para.text.replace("\n", " ")):
            r = p.add_run()
            r.text = txt
            style_font(r.font, sz, bold=b or para.bold,
                       color=(ctx.theme["primary"] if b and not para.bold and para.color == TEXT else para.color), ctx=ctx)
        if para.bullet:
            _bullet(p, para.level, ctx, sz)


def _bullet(p, level: int, ctx: Ctx, sz: float):
    ppr = p._p.get_or_add_pPr()
    ppr.set("marL", str(int(Cm(bullet_marl(sz, level)))))
    ppr.set("indent", str(-int(Cm(sz / 72 * 2.54 * 0.9))))
    clr = OxmlElement("a:buClr")
    c = OxmlElement("a:srgbClr")
    c.set("val", ctx.theme["accent"] if level == 0 else MUTED)
    clr.append(c)
    ppr.append(clr)
    pct = OxmlElement("a:buSzPct")
    pct.set("val", "60000" if level == 0 else "100000")
    ppr.append(pct)
    fnt = OxmlElement("a:buFont")
    fnt.set("typeface", "Arial")
    ppr.append(fnt)
    ch = OxmlElement("a:buChar")
    ch.set("char", "■" if level == 0 else "–")
    ppr.append(ch)


def rect(slide, x, y, w, h, fill: str, name: str, shape=MSO_SHAPE.RECTANGLE):
    s = slide.shapes.add_shape(shape, Cm(x), Cm(y), Cm(w), Cm(h))
    s.name = name
    s.fill.solid()
    s.fill.fore_color.rgb = rgb(fill)
    s.line.fill.background()
    s.shadow.inherit = False
    if s.has_text_frame:
        s.text_frame.text = ""
    return s


# ---------- 区块 ----------

@dataclass
class Section:
    idx: int
    title: str
    blocks: list[dict]
    column: int | None
    span: int
    sources: list[str] = field(default_factory=list)
    col: int = 1           # 实际所在栏（1 起）
    level: int = 0         # 字号缩小了几档
    x: float = 0
    y: float = 0
    w: float = 0
    h: float = 0

    def name(self, part: str) -> str:
        cols = f"第{self.col}栏" if self.span == 1 else f"第{self.col}-{self.col + self.span - 1}栏"
        return f"区块{self.idx}｜{self.title}｜{cols}｜{part}"


def point_paras(points, sources: list[str], where: str) -> list[Para]:
    out = []
    for pt in as_list(points):
        if isinstance(pt, str):
            out.append(Para(pt, bullet=True))
            continue
        if not isinstance(pt, dict) or "text" not in pt:
            raise SpecError(f"{where}的要点格式不对：{pt!r}。要点可以是一句话，或 {{\"text\": ..., \"source\": ...}}")
        sources.extend(str(s) for s in as_list(pt.get("source")))
        out.append(Para(pt["text"], bullet=True))
        for sub in as_list(pt.get("sub")):
            if isinstance(sub, dict):
                sources.extend(str(s) for s in as_list(sub.get("source")))
                out.append(Para(sub.get("text", ""), level=1, bullet=True, color="4B5563"))
            else:
                out.append(Para(str(sub), level=1, bullet=True, color="4B5563"))
    return out


def text_paras(blk: dict, sources: list[str]) -> list[Para]:
    sources.extend(str(s) for s in as_list(blk.get("source")))
    return [Para(str(t), gap=0.5) for t in as_list(blk.get("text"))]


def cap_size(ctx: Ctx, body: float) -> float:
    return max(round(body * 0.8 * 2) / 2, ctx.pt("read_min"))


def gaps(ctx: Ctx) -> dict:
    u = ctx.u
    return {"margin": 2.0 * u, "gutter": 1.7 * u, "section": 1.4 * u, "block": 0.8 * u, "hdr": 0.7 * u, "pad": 0.7 * u}


# 每个区块：prepare（读数据、校验）→ measure（给定宽度和字号估高）→ render

def prepare_section(sec: Section, ctx: Ctx):
    for bi, blk in enumerate(sec.blocks, 1):
        where = f"区块「{sec.title}」第 {bi} 个内容块"
        if not isinstance(blk, dict) or blk.get("type") not in BLOCK_TYPES:
            got = blk.get("type") if isinstance(blk, dict) else blk
            raise SpecError(f"{where}的 type 不对：{got!r}。可用：{'、'.join(BLOCK_TYPES)}")
        t = blk["type"]
        blk["_where"] = where
        if t == "text":
            if not blk.get("text"):
                raise SpecError(f"{where}（text）没有 text")
            blk["_paras"] = text_paras(blk, sec.sources)
        elif t == "bullets":
            paras = point_paras(blk.get("items") or blk.get("points"), sec.sources, where)
            if not paras:
                raise SpecError(f"{where}（bullets）没有 items")
            blk["_paras"] = paras
        elif t == "highlight":
            if not blk.get("text"):
                raise SpecError(f"{where}（highlight）没有 text")
            sec.sources.extend(str(s) for s in as_list(blk.get("source")))
            blk["_paras"] = [Para(str(x), bold=True, color=ctx.theme["primary"], scale=1.25, gap=0.3)
                             for x in as_list(blk["text"])]
        elif t == "image":
            _prepare_image(blk, sec, ctx, where)
        elif t == "table":
            _prepare_table(blk, sec, ctx, where)
        elif t == "chart":
            try:
                _prepare_chart(blk, sec, ctx, where)
            except dtl.DataError as e:
                raise SpecError(f"{where}（图表）：{e}")


def block_height(blk: dict, ctx: Ctx, w: float, body: float) -> float:
    t = blk["type"]
    if t in ("text", "bullets"):
        return box_height(blk["_paras"], body, w)
    if t == "highlight":
        pad = gaps(ctx)["pad"]
        return measure(blk["_paras"], body, w - 2 * pad - 0.35 * ctx.u) + 2 * pad
    cap = blk.get("_caption")
    cap_h = box_height([Para(cap, color=MUTED, line=1.2, gap=0)], cap_size(ctx, body), w) if cap else 0
    if t == "image":
        return _image_dims(blk, w)[1] + cap_h
    if t == "chart":
        note_h = box_height([Para(blk["_note"], color=MUTED, line=1.2, gap=0)], cap_size(ctx, body), w)
        return w * blk["_ratio"] + note_h + cap_h
    if t == "table":
        return _table_height(blk, ctx, w, body) + cap_h
    return 0


def section_height(sec: Section, ctx: Ctx, w: float, body: float) -> float:
    g = gaps(ctx)
    h = header_height(sec.title, ctx, w)[0] + g["hdr"]
    for i, blk in enumerate(sec.blocks):
        h += block_height(blk, ctx, w, body) + (g["block"] if i < len(sec.blocks) - 1 else 0)
    return h


def header_height(title: str, ctx: Ctx, w: float) -> tuple[float, float, bool]:
    pad_x = 0.6 * ctx.u
    inner = w - 2 * pad_x
    size, ok = ctx.pt("section"), False
    while size >= ctx.pt("section_min"):
        if n_lines(title, size, inner) == 1:
            ok = True
            break
        size -= 2
    size = max(size, ctx.pt("section_min"))
    lines = n_lines(title, size, inner)
    h = lines * size * LINE_TITLE / 72 * 2.54 + 2 * 0.35 * ctx.u + 0.3
    return h, size, ok


def render_section(slide, sec: Section, ctx: Ctx, body: float):
    g = gaps(ctx)
    x, y, w = sec.x, sec.y, sec.w
    hh, hsize, ok = header_height(sec.title, ctx, w)
    bar = rect(slide, x, y, w, hh, ctx.theme["primary"], sec.name("标题"))
    tf = bar.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Cm(0.6 * ctx.u)
    tf.margin_top = tf.margin_bottom = Cm(0.35 * ctx.u)
    write_paras(tf, [Para(sec.title, bold=True, color=WHITE, line=LINE_TITLE, gap=0)], hsize, ctx)
    if not ok:
        ctx.warnings.append(f"区块「{sec.title}」的标题一行放不下，建议缩短到 {int((w - 1.2 * ctx.u) / (ctx.pt('section_min') / 72 * 2.54))} 个字以内")
    rect(slide, x, y + hh, w, 0.18 * ctx.u, ctx.theme["accent"], "zy-skip-deco-hdrline")
    y += hh + g["hdr"]
    for i, blk in enumerate(sec.blocks):
        h = block_height(blk, ctx, w, body)
        RENDER[blk["type"]](slide, blk, sec, ctx, x, y, w, h, body)
        y += h + g["block"]


def _render_paras(slide, blk, sec, ctx, x, y, w, h, body):
    tb = add_box(slide, x, y, w, h, sec.name("正文"))
    write_paras(tb.text_frame, blk["_paras"], body, ctx)


def _render_highlight(slide, blk, sec, ctx, x, y, w, h, body):
    pad = gaps(ctx)["pad"]
    bar_w = 0.35 * ctx.u
    box = rect(slide, x, y, w, h, ctx.theme["tint"], sec.name("结论框"))
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Cm(pad + bar_w)
    tf.margin_right = tf.margin_top = tf.margin_bottom = Cm(pad)
    write_paras(tf, blk["_paras"], body, ctx)
    rect(slide, x, y, bar_w, h, ctx.theme["accent"], "zy-skip-deco-hlbar")


def _render_caption(slide, blk, sec, ctx, x, y, w, body):
    cap = blk.get("_caption")
    if not cap:
        return
    size = cap_size(ctx, body)
    h = box_height([Para(cap, color=MUTED, line=1.2, gap=0)], size, w)
    tb = add_box(slide, x, y, w, h, sec.name("图注"))
    write_paras(tb.text_frame, [Para(cap, color=MUTED, line=1.2, gap=0)], size, ctx, align=PP_ALIGN.CENTER)


def _caption_text(blk: dict, ctx: Ctx, schematic=False) -> str | None:
    cap = blk.get("caption")
    if not cap and not schematic:
        return None
    cap = str(cap or "")
    if schematic and "示意" not in cap:
        cap = (cap + "（示意图）") if cap else "示意图"
    if blk.get("number", True) and not re.match(r"^\s*(图|Fig)", cap, re.I):
        ctx.fig_no += 1
        cap = f"图 {ctx.fig_no}　{cap}"
    return cap


# ---------- 图片 ----------

def _prepare_image(blk, sec, ctx, where):
    if not blk.get("image"):
        raise SpecError(f"{where}（image）没有 image（图片路径）")
    path = ctx.resolve(str(blk["image"]))
    if not path.exists():
        raise SpecError(f"{where}的图片不存在：{blk['image']}")
    if path.suffix.lower() in (".svg", ".pdf", ".eps"):
        raise SpecError(f"{where}的图片是 {path.suffix} 格式，PPT 放不进去。请导出成 PNG（300 dpi）后再用")
    from PIL import Image

    try:
        with Image.open(path) as im:
            blk["_px"] = im.size
    except Exception:
        raise SpecError(f"{where}的图片打不开：{blk['image']}，请确认是 PNG / JPG 图片")
    blk["_path"] = path
    rel = ctx.rel(path)
    sec.sources.append(rel)
    schematic = bool(blk.get("schematic"))
    blk["_caption"] = _caption_text(blk, ctx, schematic)
    if schematic:
        ctx.manual.append(f"区块「{sec.title}」的图片「{rel}」标成了示意图：确认图注里写明「示意图」，它只说明原理或结构，不代表实验数据")
    else:
        ctx.manual.append(f"区块「{sec.title}」的图片「{rel}」是原图直接放入的：确认是最新版、坐标轴单位和图例完整。"
                          "数据图请尽量用 chart 区块从原始数据生成；AI 生成的图只能当示意图，并在 JSON 里写 \"schematic\": true")


def _image_dims(blk, w) -> tuple[float, float]:
    iw, ih = blk["_px"]
    frac = float(blk.get("width", 1.0))
    frac = min(max(frac, 0.2), 1.0)
    pw = w * frac
    ph = pw * ih / iw
    max_h = w * 1.3
    if ph > max_h:
        ph = max_h
        pw = ph * iw / ih
    return pw, ph


def _render_image(slide, blk, sec, ctx, x, y, w, h, body):
    pw, ph = _image_dims(blk, w)
    pic = slide.shapes.add_picture(str(blk["_path"]), Cm(x + (w - pw) / 2), Cm(y), Cm(pw), Cm(ph))
    pic.name = sec.name("图片")
    _render_caption(slide, blk, sec, ctx, x, y + ph, w, body)


# ---------- 表格 ----------

def _prepare_table(blk, sec, ctx, where):
    if blk.get("data"):
        path = ctx.resolve(str(blk["data"]))
        try:
            t = dtl.load_table(path, blk.get("sheet"))
            cols = [str(c) for c in as_list(blk.get("columns"))] or t.header
            idx = [t.col(c) for c in cols]
        except dtl.DataError as e:
            raise SpecError(f"{where}（表格）：{e}")
        sec.sources.append(ctx.rel(path))
        rows = [[r[i] for i in idx] for r in t.rows]
        limit = blk.get("max_rows")
        if limit and len(rows) > limit:
            ctx.warnings.append(f"区块「{sec.title}」的表格只显示了前 {limit} 行（共 {len(rows)} 行）")
            rows = rows[:limit]
        header = [t.header[i] for i in idx]
    else:
        header = [str(c) for c in as_list(blk.get("columns"))]
        rows = [as_list(r) for r in as_list(blk.get("rows"))]
        if not header or not rows:
            raise SpecError(f"{where}（table）需要 data（数据文件），或 columns + rows")
        sec.sources.extend(str(x) for x in as_list(blk.get("source")))
    blk["_header"] = header
    blk["_rows"] = [[str(c) for c in r] + [""] * (len(header) - len(r)) for r in rows]
    if len(blk["_rows"]) > 8 or len(header) > 6:
        ctx.warnings.append(f"区块「{sec.title}」的表格有 {len(blk['_rows'])} 行 {len(header)} 列，海报上建议不超过 8 行、6 列，只留关键数据")
    blk["_caption"] = _caption_text(blk, ctx) if blk.get("caption") else None


def _table_size(ctx, body):
    return max(round(body * 0.85 * 2) / 2, ctx.pt("read_min"))


def _table_widths(blk, ctx, w, body):
    """先按每列不换行所需宽度分配；放不下时只压缩最宽的几列，短列保持一行。"""
    header, rows = blk["_header"], blk["_rows"]
    em = _table_size(ctx, body) / 72 * 2.54
    px = _cell_pad(ctx)[0]
    need = [max(text_em(h) * 1.05, *(text_em(r[i]) for r in rows)) * em + 2 * px + 0.2 for i, h in enumerate(header)]
    if sum(need) <= w:
        extra = (w - sum(need)) / len(need)
        return [n + extra for n in need]
    lo, hi = 0.0, max(need)
    for _ in range(50):
        cap = (lo + hi) / 2
        if sum(min(n, cap) for n in need) > w:
            hi = cap
        else:
            lo = cap
    widths = [min(n, lo) for n in need]
    rest = w - sum(widths)
    big = [i for i, n in enumerate(need) if n >= lo]
    for i in big:
        widths[i] += rest / len(big)
    return widths


def _cell_pad(ctx):
    return 0.25 * ctx.u, 0.15 * ctx.u


def _row_heights(blk, ctx, w, body) -> list[float]:
    size = _table_size(ctx, body)
    px, py = _cell_pad(ctx)
    out = []
    for r, row in enumerate([blk["_header"], *blk["_rows"]]):
        hs = [measure([Para(v, bold=(r == 0), line=1.2, gap=0)], size, cw - 2 * px) + 2 * py
              for v, cw in zip(row, _table_widths(blk, ctx, w, body))]
        out.append(max(hs))
    return out


def _table_height(blk, ctx, w, body):
    return sum(_row_heights(blk, ctx, w, body))


def _render_table(slide, blk, sec, ctx, x, y, w, h, body):
    header, rows = blk["_header"], blk["_rows"]
    widths = _table_widths(blk, ctx, w, body)
    heights = _row_heights(blk, ctx, w, body)
    size = _table_size(ctx, body)
    px, py = _cell_pad(ctx)
    gf = slide.shapes.add_table(len(rows) + 1, len(header), Cm(x), Cm(y), Cm(w), Cm(sum(heights)))
    gf.name = sec.name("表格")
    tbl = gf.table
    tbl.first_row = True
    tbl.horz_banding = False
    for i, cw in enumerate(widths):
        tbl.columns[i].width = Cm(cw)
    for r in range(len(rows) + 1):
        tbl.rows[r].height = Cm(heights[r])
        for c in range(len(header)):
            cell = tbl.cell(r, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(ctx.theme["primary"] if r == 0 else (ZEBRA if r % 2 == 0 else WHITE))
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = cell.margin_right = Cm(px)
            cell.margin_top = cell.margin_bottom = Cm(py)
            tf = cell.text_frame
            tf.word_wrap = True
            text = header[c] if r == 0 else rows[r - 1][c]
            write_paras(tf, [Para(text, bold=(r == 0), color=WHITE if r == 0 else TEXT, line=1.2, gap=0)], size, ctx)
    _render_caption(slide, blk, sec, ctx, x, y + sum(heights), w, body)


# ---------- 图表 ----------

def _prepare_chart(blk, sec, ctx, where):
    ch = blk.get("chart") if isinstance(blk.get("chart"), dict) else None
    if not ch or not ch.get("data"):
        raise SpecError(f"{where}（chart）需要 chart.data（数据文件）")
    path = ctx.resolve(str(ch["data"]))
    t = dtl.load_table(path, ch.get("sheet"))
    rel = ctx.rel(path)
    sec.sources.append(rel)
    kind = ch.get("type", "bar")
    if kind not in ("bar", "line", "scatter"):
        raise SpecError(f"{where}的图表类型只能是 bar / line / scatter，现在是「{kind}」")
    ys = [str(y) for y in as_list(ch.get("y"))]
    if not ys or not ch.get("x"):
        raise SpecError(f"{where}的图表需要 x（横轴列）和 y（数值列）")
    x = str(ch["x"])
    t.col(x)
    for y in ys:
        t.col(y)
    agg = ch.get("agg", "mean" if kind == "bar" else "none")
    err = ch.get("error", "sd") if agg == "mean" and kind != "scatter" else "none"
    rows, dropped = dtl.split_excluded(t, bool(ch.get("keep_all")))
    decs = {y: dtl.decimals_of([r[t.col(y)] for r in t.rows]) for y in ys}
    label = blk.get("caption") or sec.title
    errors: list[list[float]] = []
    short = ""
    if kind == "scatter":
        data = XyChartData()
        xi = t.col(x)
        for y in ys:
            yi = t.col(y)
            ser = data.add_series(y)
            for r in rows:
                xv, yv = dtl.to_num(r[xi]), dtl.to_num(r[yi])
                if xv is not None and yv is not None:
                    ser.add_data_point(xv, yv)
        xl_type = XL_CHART_TYPE.XY_SCATTER
        what = f"「{'、'.join(ys)}」对「{x}」逐点绘制"
        short = f"每点一个样品，n = {len(rows)}"
    elif agg == "mean":
        data = CategoryChartData()
        groups: list[str] = []
        per_y = []
        for y in ys:
            st = dtl.group_stats(t, rows, y, x)
            per_y.append(st)
            for g in st:
                if g.group not in groups:
                    groups.append(g.group)
            ctx.chart_blocks.append(dtl.stats_markdown(t, rel, y, x, st, dropped, ch.get("baseline"), decs[y],
                                                       purpose=f"区块「{sec.title}」图表「{label}」"))
        data.categories = groups
        peaks = [max(abs(g.mean) for g in st) for st in per_y]
        if len(peaks) > 1 and min(peaks) > 0 and max(peaks) / min(peaks) > 10:
            ctx.warnings.append(f"区块「{sec.title}」的图表里几个数值列量级相差很大（{'、'.join(ys)}），小的那组几乎看不见，建议分成几张图")
        for y, st in zip(ys, per_y):
            m = {g.group: g for g in st}
            data.add_series(y, [round(m[g].mean, decs[y] + 2) if g in m else None for g in groups])
            if err in ("sd", "se"):
                errors.append([(getattr(m[g], err) or 0) if g in m else 0 for g in groups])
        xl_type = XL_CHART_TYPE.LINE_MARKERS if kind == "line" else XL_CHART_TYPE.COLUMN_CLUSTERED
        ns = sorted({g.n for st in per_y for g in st})
        n_txt = f"n = {ns[0]}" if len(ns) == 1 else f"每组 n = {ns[0]}–{ns[-1]}"
        err_txt = {"sd": "均值 ± 标准差", "se": "均值 ± 标准误"}.get(err, "均值")
        what = f"「{'、'.join(ys)}」按「{x}」分组，{err_txt}（{n_txt}）"
        short = f"{err_txt}，{n_txt}"
    else:
        data = CategoryChartData()
        xi = t.col(x)
        data.categories = [r[xi] for r in rows]
        for y in ys:
            yi = t.col(y)
            data.add_series(y, [dtl.to_num(r[yi]) for r in rows])
        xl_type = XL_CHART_TYPE.LINE_MARKERS if kind == "line" else XL_CHART_TYPE.COLUMN_CLUSTERED
        what = f"「{'、'.join(ys)}」逐行绘制（未做统计汇总）"
    parts = [f"数据：{Path(rel).name}"]
    if short:
        parts.append(short)
    if dropped:
        parts.append(f"已按备注剔除 {'、'.join(k for k, _ in dropped)}")
    blk.update(_data=data, _xl=xl_type, _kind=kind, _ys=ys, _errors=errors, _ch=ch, _decs=[decs[y] for y in ys],
               _note=" · ".join(parts), _ratio=float(blk.get("height_ratio", 0.68)),
               _npoints=len(data.categories) if kind != "scatter" else 0)
    blk["_caption"] = _caption_text(blk, ctx) if blk.get("caption") else None
    record = "；计算过程见 计算记录.md" if agg == "mean" and kind != "scatter" else ""
    drop_txt = f"；按数据备注剔除 {len(dropped)} 行（{'；'.join(f'{k}：{why}' for k, why in dropped)}）" if dropped else ""
    ctx.chart_notes.append(f"区块「{sec.title}」图表「{label}」：{rel} 的{what}{drop_txt}{record}。图表数据由脚本直接读取原始文件生成，没有手工改动")
    if dropped:
        ctx.manual.append(f"区块「{sec.title}」的图表按数据备注剔除了 {'、'.join(k for k, _ in dropped)}，海报上或讲解时要说明剔除原因")
    if ch.get("y_min") is not None and kind == "bar":
        ctx.manual.append(f"区块「{sec.title}」的柱状图纵轴从 {ch['y_min']} 开始，会放大组间差异，讲解时说明一下")


def _render_chart(slide, blk, sec, ctx, x, y, w, h, body):
    ch_h = w * blk["_ratio"]
    gf = slide.shapes.add_chart(blk["_xl"], Cm(x), Cm(y), Cm(w), Cm(ch_h), blk["_data"])
    gf.name = sec.name("图表")
    chart = gf.chart
    _style_chart(chart, blk, ctx)
    for ser, e in zip(chart.plots[0].series, blk["_errors"]):
        _error_bars(ser, e, ctx)
    size = cap_size(ctx, body)
    para = Para(blk["_note"], color=MUTED, line=1.2, gap=0)
    nh = box_height([para], size, w)
    nb = add_box(slide, x, y + ch_h, w, nh, f"zy-skip-chartnote｜{sec.name('图表说明')}")
    write_paras(nb.text_frame, [para], size, ctx, align=PP_ALIGN.CENTER)
    _render_caption(slide, blk, sec, ctx, x, y + ch_h + nh, w, body)


def _style_chart(chart, blk, ctx: Ctx):
    kind, ys, ch = blk["_kind"], blk["_ys"], blk["_ch"]
    fsz = ctx.pt("chart")
    small = max(round(fsz * 0.92 * 2) / 2, ctx.pt("read_min"))
    style_font(chart.font, fsz, color="374151", ctx=ctx)
    chart.has_title = False
    multi = len(ys) > 1
    chart.has_legend = multi
    if multi:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
        style_font(chart.legend.font, small, color="374151", ctx=ctx)
    plot = chart.plots[0]
    colors = [ctx.theme["primary"], ctx.theme["accent"], *SERIES_COLORS[2:]]
    for i, ser in enumerate(plot.series):
        color = colors[i % len(colors)]
        if kind in ("line", "scatter"):
            ser.format.line.color.rgb = rgb(color)
            ser.format.line.width = Pt(2.25 * ctx.fs * 1.6)
            ser.marker.style = XL_MARKER_STYLE.CIRCLE
            ser.marker.size = max(2, min(72, round(9 * ctx.fs * 1.6)))
            ser.marker.format.fill.solid()
            ser.marker.format.fill.fore_color.rgb = rgb(color)
            ser.marker.format.line.color.rgb = rgb(color)
            if kind == "scatter":
                ser.format.line.fill.background()
        else:
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb = rgb(color)
            ser.invert_if_negative = False
    if kind == "bar":
        plot.gap_width = 70
        plot.overlap = -10 if multi else 0
    has_err = bool(blk["_errors"])
    if ch.get("labels", kind != "scatter" and blk["_npoints"] * len(ys) <= 24):
        for ser, dec in zip(plot.series, blk["_decs"]):
            dl = ser.data_labels
            dl.show_value = True
            dl.number_format = "0" if dec == 0 else "0." + "0" * dec
            dl.number_format_is_linked = False
            if kind == "bar" and has_err:
                dl.position = XL_LABEL_POSITION.INSIDE_END
                style_font(dl.font, small, bold=True, color=WHITE, ctx=ctx)
            else:
                dl.position = XL_LABEL_POSITION.OUTSIDE_END if kind == "bar" else XL_LABEL_POSITION.ABOVE
                style_font(dl.font, small, bold=True, color="374151", ctx=ctx)
    va = chart.value_axis
    va.has_major_gridlines = True
    va.major_gridlines.format.line.color.rgb = rgb("E5E7EB")
    va.format.line.fill.background()
    style_font(va.tick_labels.font, small, color=MUTED, ctx=ctx)
    if ch.get("y_min") is not None:
        va.minimum_scale = float(ch["y_min"])
    if ch.get("y_max") is not None:
        va.maximum_scale = float(ch["y_max"])
    ca = chart.category_axis
    ca.format.line.color.rgb = rgb("9CA3AF")
    ca.has_major_gridlines = False
    style_font(ca.tick_labels.font, fsz, color="374151", ctx=ctx)
    for axis, key in ((va, "y_title"), (ca, "x_title")):
        label = ch.get(key)
        if label is None and key == "y_title" and not multi:
            label = ys[0]
        if label is None and key == "x_title" and kind == "scatter":
            label = ch.get("x")
        if label:
            axis.has_title = True
            axis.axis_title.text_frame.text = str(label)
            style_font(axis.axis_title.text_frame.paragraphs[0].runs[0].font, small, color=MUTED, ctx=ctx)


def _error_bars(series, values: list[float], ctx: Ctx):
    ser = series._element
    eb = OxmlElement("c:errBars")
    if ser.getparent().tag == qn("c:lineChart"):
        d = OxmlElement("c:errDir")
        d.set("val", "y")
        eb.append(d)
    for tag, val in (("c:errBarType", "both"), ("c:errValType", "cust"), ("c:noEndCap", "0")):
        el = OxmlElement(tag)
        el.set("val", val)
        eb.append(el)
    for side in ("c:plus", "c:minus"):
        holder = OxmlElement(side)
        lit = OxmlElement("c:numLit")
        fc = OxmlElement("c:formatCode")
        fc.text = "General"
        lit.append(fc)
        cnt = OxmlElement("c:ptCount")
        cnt.set("val", str(len(values)))
        lit.append(cnt)
        for i, v in enumerate(values):
            pt = OxmlElement("c:pt")
            pt.set("idx", str(i))
            vv = OxmlElement("c:v")
            vv.text = f"{v:.6g}"
            pt.append(vv)
            lit.append(pt)
        holder.append(lit)
        eb.append(holder)
    sppr = OxmlElement("c:spPr")
    ln = OxmlElement("a:ln")
    ln.set("w", str(int(Pt(1.25 * ctx.fs * 1.8))))
    fill = OxmlElement("a:solidFill")
    clr = OxmlElement("a:srgbClr")
    clr.set("val", "374151")
    fill.append(clr)
    ln.append(fill)
    sppr.append(ln)
    eb.append(sppr)
    anchor = ser.find(qn("c:cat"))
    if anchor is None:
        anchor = ser.find(qn("c:val"))
    anchor.addprevious(eb)


RENDER = {"text": _render_paras, "bullets": _render_paras, "highlight": _render_highlight,
          "image": _render_image, "table": _render_table, "chart": _render_chart}


# ---------- 标题带 ----------

def _authors_runs(authors) -> tuple[list[tuple[str, bool]], str]:
    """返回 [(文字, 是否上标)] 与纯文本（用于估算）。"""
    runs = []
    for i, a in enumerate(as_list(authors)):
        if i:
            runs.append(("，", False))
        if isinstance(a, str):
            runs.append((a, False))
            continue
        if not isinstance(a, dict) or not a.get("name"):
            raise SpecError(f"authors 里的作者要写成字符串，或 {{\"name\": ..., \"aff\": [1], \"corresponding\": true}}：{a!r}")
        runs.append((str(a["name"]), False))
        sup = ",".join(str(x) for x in as_list(a.get("aff")))
        if a.get("corresponding"):
            sup += "*"
        if sup:
            runs.append((sup, True))
    return runs, "".join(t for t, _ in runs)


def title_band(slide, spec: dict, ctx: Ctx) -> float:
    g = gaps(ctx)
    W, m, u = ctx.W, g["margin"], ctx.u
    th = ctx.theme
    logos = [ctx.resolve(str(p)) for p in as_list(spec.get("logos"))]
    for p, raw in zip(logos, as_list(spec.get("logos"))):
        if not p.exists():
            raise SpecError(f"logo 图片不存在：{raw}")
    logo_h = 0.09 * min(ctx.W, ctx.H)
    dims = []
    if logos:
        from PIL import Image

        for p in logos[:3]:
            with Image.open(p) as im:
                iw, ih = im.size
            lw = min(logo_h * iw / ih, 0.16 * W)
            dims.append((p, lw, lw * ih / iw))
    side = 0.0
    if dims:
        side = max(dims[0][1], sum(d[1] for d in dims[1:]) + 0.6 * u * max(len(dims) - 2, 0)) + 1.2 * u
    text_w = W - 2 * m - 2 * side
    title = str(spec.get("title") or "").strip()
    if not title:
        raise SpecError("内容文件里没有 title（海报标题）")
    inner = text_w - 2 * TB_MARGIN
    size = ctx.pt("title")
    while size > ctx.pt("title_min") and n_lines(title, size, inner) > 2:
        size -= 2
    size = max(size, ctx.pt("title_min"))
    if n_lines(title, size, inner) > 2:
        ctx.warnings.append(f"海报标题太长，{ctx.pt('title_min'):g} pt 时仍超过两行，建议压缩到两行以内（约 {int(2 * inner / (size / 72 * 2.54))} 个字）")
    pad = 1.8 * u
    y = pad
    tparas = [Para(title, bold=True, color=WHITE, line=LINE_TITLE, gap=0)]
    h = box_height(tparas, size, text_w)
    blocks = [("title", y, h, size, tparas)]
    y += h + 0.5 * u
    runs, plain = _authors_runs(spec.get("authors"))
    if runs:
        asz = ctx.pt("authors")
        ah = box_height([Para(plain, line=1.2, gap=0)], asz, text_w)
        blocks.append(("authors", y, ah, asz))
        y += ah + 0.2 * u
    affs = [str(a) for a in as_list(spec.get("affiliations"))]
    if affs:
        sup = "¹²³⁴⁵⁶⁷⁸⁹"
        lines = [(f"{sup[i]} " if len(affs) > 1 and i < 9 else "") + a for i, a in enumerate(affs)]
        fsz = ctx.pt("affil")
        paras = [Para(t, color=th["soft"], line=1.2, gap=0.1) for t in lines]
        fh = box_height(paras, fsz, text_w)
        blocks.append(("affil", y, fh, fsz, paras))
        y += fh + 0.2 * u
    if spec.get("contact"):
        csz = ctx.pt("contact")
        para = Para(str(spec["contact"]), color=th["soft"], line=1.2, gap=0)
        chh = box_height([para], csz, text_w)
        blocks.append(("contact", y, chh, csz, [para]))
        y += chh
    band_h = max(y + pad, logo_h + 2 * pad)
    rect(slide, 0, 0, W, band_h, th["primary"], "zy-skip-deco-titleband")
    rect(slide, 0, band_h, W, 0.4 * u, th["accent"], "zy-skip-deco-titleline")
    shift = (band_h - y - pad) / 2 if band_h > y + pad else 0
    for b in blocks:
        kind, by, bh, bsz = b[:4]
        if kind == "title":
            box = add_box(slide, m + side, by + shift, text_w, bh, "标题区｜标题")
            write_paras(box.text_frame, b[4], bsz, ctx, align=PP_ALIGN.CENTER)
        elif kind == "authors":
            box = add_box(slide, m + side, by + shift, text_w, bh, "zy-skip-authors")
            p = box.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            p.line_spacing = Pt(bsz * 1.2)
            for txt, is_sup in runs:
                r = p.add_run()
                r.text = txt
                style_font(r.font, bsz, color=WHITE, ctx=ctx)
                if is_sup:
                    r.font._rPr.set("baseline", "30000")
        else:
            box = add_box(slide, m + side, by + shift, text_w, bh, f"zy-skip-{kind}")
            write_paras(box.text_frame, b[4], bsz, ctx, align=PP_ALIGN.CENTER)
    # logo：第一个放左边，其余放右边
    if dims:
        lp = 0.35 * u
        positions = [(m, dims[0])]
        rx = W - m
        for d in reversed(dims[1:]):
            rx -= d[1]
            positions.append((rx, d))
            rx -= 0.6 * u
        for lx, (p, lw, lh) in positions:
            ly = (band_h - lh) / 2
            rect(slide, lx - lp, ly - lp, lw + 2 * lp, lh + 2 * lp, WHITE, "zy-skip-deco-logobg", shape=MSO_SHAPE.ROUNDED_RECTANGLE)
            pic = slide.shapes.add_picture(str(p), Cm(lx), Cm(ly), Cm(lw), Cm(lh))
            pic.name = f"zy-skip-logo｜标题区｜logo {p.name}"
        if len(as_list(spec.get("logos"))) > 3:
            ctx.warnings.append("logo 最多放 3 个，多出的没有放")
    return band_h + 0.4 * u


# ---------- 页脚 ----------

def footer_band(slide, spec: dict, ctx: Ctx, render: bool) -> float:
    """返回页脚占用高度（含上方留白）；render=False 时只估算。"""
    ft = spec.get("footer")
    if not ft:
        return 0.0
    if not isinstance(ft, dict):
        raise SpecError('footer 要写成 {"references": [...], "acknowledgments": "...", "qr": {...}}')
    g = gaps(ctx)
    W, H, m, u = ctx.W, ctx.H, g["margin"], ctx.u
    refs = [str(r) for r in as_list(ft.get("references"))]
    ack = ft.get("acknowledgments") or ft.get("acknowledgements")
    qr = ft.get("qr")
    if isinstance(qr, str):
        qr = {"image": qr}
    qr_path = None
    if qr:
        qr_path = ctx.resolve(str(qr.get("image", "")))
        if not qr_path.exists():
            raise SpecError(f"footer 里的二维码图片不存在：{qr.get('image')}")
    gap = 1.2 * u
    avail = W - 2 * m
    qr_w = 0.075 * min(W, H) if qr_path else 0
    rest = avail - (qr_w + gap if qr_path else 0)
    parts = []
    if refs and ack:
        parts = [("refs", rest * 0.62 - gap / 2), ("ack", rest * 0.38 - gap / 2)]
    elif refs:
        parts = [("refs", rest)]
    elif ack:
        parts = [("ack", rest)]

    def paras_for(kind, size):
        if kind == "refs":
            return [Para("参考文献", bold=True, color=ctx.theme["primary"], line=1.2, gap=0.2)] + \
                   [Para((f"[{i}] " if not re.match(r"^\s*\[?\d+[\].]", r) else "") + r, color="374151", line=1.2, gap=0.12)
                    for i, r in enumerate(refs, 1)]
        return [Para("致谢", bold=True, color=ctx.theme["primary"], line=1.2, gap=0.2), Para(str(ack), color="374151", line=1.2, gap=0)]

    size = ctx.pt("footer")
    limit = 0.15 * H
    while True:
        hs = [box_height(paras_for(k, size), size, w) for k, w in parts]
        qr_h = qr_w + (box_height([Para(str(qr.get("caption", "")), line=1.2, gap=0)], size, qr_w + 0.8 * gap) if qr_path and qr.get("caption") else 0)
        content_h = max(hs + [qr_h, 0])
        if content_h <= limit or size <= ctx.pt("footer_min"):
            break
        size -= 1
    if content_h > limit and render:
        ctx.warnings.append(f"页脚内容偏多（参考文献 {len(refs)} 条），已缩到 {size:g} pt 仍占 {content_h:.1f} cm，建议只留 3～5 条最关键的文献")
    pad = 1.0 * u
    total = content_h + 2 * pad
    if not render:
        return total + 0.4 * u
    top = H - total
    rect(slide, 0, top, W, total, ctx.theme["tint"], "zy-skip-deco-footer")
    rect(slide, 0, top, W, 0.25 * u, ctx.theme["primary"], "zy-skip-deco-footerline")
    x = m
    for (k, w), h in zip(parts, hs):
        name = "zy-skip-refs｜页脚｜参考文献" if k == "refs" else "zy-skip-ack｜页脚｜致谢"
        box = add_box(slide, x, top + pad, w, h, name)
        write_paras(box.text_frame, paras_for(k, size), size, ctx)
        x += w + gap
    if qr_path:
        qx = W - m - qr_w
        pic = slide.shapes.add_picture(str(qr_path), Cm(qx), Cm(top + pad), Cm(qr_w), Cm(qr_w))
        pic.name = "页脚｜二维码"
        if qr.get("caption"):
            para = Para(str(qr["caption"]), color="374151", line=1.2, gap=0)
            ext = gap * 0.4
            ch = box_height([para], size, qr_w + 2 * ext)
            cb = add_box(slide, qx - ext, top + pad + qr_w, qr_w + 2 * ext, ch, "zy-skip-qrcap｜页脚｜二维码说明")
            write_paras(cb.text_frame, [para], size, ctx, align=PP_ALIGN.CENTER)
        ctx.manual.append("页脚的二维码：用手机扫一下，确认能打开、指向的是公开可访问的链接")
    if refs:
        ctx.manual.append("页脚参考文献的数字（卷、页码、年份）不做数字核对，请逐条核对作者、年份、期刊是否和原文一致")
    return total + 0.4 * u


# ---------- 分栏与自动缩字号 ----------

def _balanced_partition(heights: list[float], n: int) -> list[int]:
    """把按顺序排列的区块切成 n 段，使最高的一栏尽量矮。返回每个区块所在栏（1 起）。"""
    k = len(heights)
    if k <= n:
        return list(range(1, k + 1))
    best, best_cut = None, None
    for cuts in combinations(range(1, k), n - 1):
        bounds = (0, *cuts, k)
        worst = max(sum(heights[a:b]) for a, b in zip(bounds, bounds[1:]))
        if best is None or worst < best - 1e-9:
            best, best_cut = worst, bounds
    out = []
    for c, (a, b) in enumerate(zip(best_cut, best_cut[1:]), 1):
        out += [c] * (b - a)
    return out


def layout(sections: list[Section], ctx: Ctx, top: float, bottom: float):
    g = gaps(ctx)
    n = ctx.columns
    col_w = (ctx.W - 2 * g["margin"] - (n - 1) * g["gutter"]) / n
    xs = [g["margin"] + i * (col_w + g["gutter"]) for i in range(n)]
    base = ctx.pt("body")
    floor = ctx.pt("body_min")
    steps = []
    s = base
    while s > floor + 1e-6:
        steps.append(s)
        s = round((s - max(1.0, base * 0.04)) * 2) / 2
    steps.append(floor)

    def width(sec):
        return col_w * sec.span + g["gutter"] * (sec.span - 1)

    if all(sec.column is None and sec.span == 1 for sec in sections):
        hs = [section_height(sec, ctx, col_w, base) + g["section"] for sec in sections]
        for sec, c in zip(sections, _balanced_partition(hs, n)):
            sec.col = c
    else:
        cur = 1
        for sec in sections:
            if sec.column is not None:
                cur = sec.column
            sec.col = cur
            if sec.col + sec.span - 1 > n:
                raise SpecError(f"区块「{sec.title}」从第 {sec.col} 栏开始跨 {sec.span} 栏，超出了总栏数 {n}")

    def place():
        col_y = [top] * n
        for sec in sections:
            cols = range(sec.col - 1, sec.col - 1 + sec.span)
            sec.x, sec.w = xs[sec.col - 1], width(sec)
            sec.y = max(col_y[c] for c in cols)
            sec.h = section_height(sec, ctx, sec.w, steps[sec.level])
            for c in cols:
                col_y[c] = sec.y + sec.h + g["section"]
        return [y - g["section"] if y > top else top for y in col_y]

    while True:
        bottoms = place()
        changed = False
        for c in range(n):
            if bottoms[c] > bottom + 1e-6:
                for sec in sections:
                    if sec.col - 1 <= c < sec.col - 1 + sec.span and sec.level < len(steps) - 1:
                        sec.level += 1
                        changed = True
        if not changed:
            break
    avail = bottom - top
    for c in range(n):
        secs = [s for s in sections if s.col - 1 <= c < s.col - 1 + s.span]
        if not secs:
            ctx.warnings.append(f"第 {c + 1} 栏是空的，建议减少栏数（columns）或把区块分过去")
            continue
        used = bottoms[c] - top
        size = min(steps[s.level] for s in secs)
        names = "、".join(f"「{s.title}」" for s in secs)
        if bottoms[c] > bottom + 0.05:
            ctx.warnings.append(f"第 {c + 1} 栏内容太多：正文已缩到可读下限 {size:g} pt，仍超出 {bottoms[c] - bottom:.1f} cm（压到页脚或页面外）。"
                                f"请删减这一栏的文字或缩小图表，或把区块移到别的栏（这一栏有 {names}）")
        elif size < base:
            ctx.warnings.append(f"第 {c + 1} 栏内容偏多，正文字号已自动从 {base:g} pt 缩到 {size:g} pt（这一栏有 {names}）")
        elif used < avail * 0.7:
            ctx.warnings.append(f"第 {c + 1} 栏下方空着约 {avail - used:.0f} cm，可以把这一栏的图放大（height_ratio、width）或调整区块分布")
    return steps


# ---------- 总装 ----------

def make_ctx(spec: dict, spec_dir: Path, roots: list[Path]) -> Ctx:
    size = resolve_size(spec.get("size"), spec.get("orientation"), spec.get("print_scale", 1))
    th = spec.get("theme") or "深蓝"
    if isinstance(th, dict):
        if not th.get("primary") or not th.get("accent"):
            raise SpecError('自定义配色要写成 {"primary": "1F3A5F", "accent": "D9822B"}（六位十六进制颜色）')
        theme = {"primary": th["primary"].lstrip("#").upper(), "accent": th["accent"].lstrip("#").upper()}
        theme["tint"] = blend(theme["primary"], "FFFFFF", 0.9)
        theme["soft"] = blend(theme["primary"], "FFFFFF", 0.75)
    else:
        name = THEME_ALIASES.get(str(th).lower(), str(th))
        if name not in THEMES:
            raise SpecError(f"theme 只能是：{'、'.join(THEMES)}，或自定义 {{\"primary\": ..., \"accent\": ...}}")
        theme = THEMES[name]
    cols = spec.get("columns")
    if cols is None:
        cols = 4 if size.orient == "横版" else 3
    try:
        cols = int(cols)
    except (TypeError, ValueError):
        raise SpecError("columns 要写成 2～4 的整数")
    if not 2 <= cols <= 4:
        raise SpecError(f"columns 只能是 2～4，现在是 {cols}")
    ctx = Ctx(spec_dir=spec_dir, roots=roots, size=size, theme=theme, columns=cols)
    if spec.get("font"):
        ctx.font_ea = str(spec["font"])
    if spec.get("font_latin"):
        ctx.font_latin = str(spec["font_latin"])
    return ctx


def build(spec: dict, ctx: Ctx) -> Presentation:
    raw = as_list(spec.get("sections"))
    if not raw:
        raise SpecError("内容文件里没有 sections（海报的各个区块）")
    sections = []
    for i, s in enumerate(raw, 1):
        if not isinstance(s, dict) or not s.get("title"):
            raise SpecError(f"第 {i} 个区块没有 title")
        col = s.get("column")
        if col is not None and (not isinstance(col, int) or not 1 <= col <= ctx.columns):
            raise SpecError(f"区块「{s['title']}」的 column 只能是 1～{ctx.columns} 的整数")
        span = int(s.get("span", 1) or 1)
        if not 1 <= span <= ctx.columns:
            raise SpecError(f"区块「{s['title']}」的 span 只能是 1～{ctx.columns}")
        blocks = [dict(b) if isinstance(b, dict) else b for b in as_list(s.get("blocks"))]
        if not blocks:
            raise SpecError(f"区块「{s['title']}」没有 blocks（内容）")
        sec = Section(i, str(s["title"]), blocks, col, span)
        sec.sources.extend(str(x) for x in as_list(s.get("source")))
        sections.append(sec)
    for sec in sections:
        prepare_section(sec, ctx)

    prs = Presentation()
    prs.slide_width = Cm(ctx.W)
    prs.slide_height = Cm(ctx.H)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    top = title_band(slide, spec, ctx) + gaps(ctx)["gutter"]
    foot = footer_band(slide, spec, ctx, render=False)
    bottom = ctx.H - (foot if foot else gaps(ctx)["margin"]) - (gaps(ctx)["gutter"] * 0.6 if foot else 0)
    steps = layout(sections, ctx, top, bottom)
    for sec in sections:
        render_section(slide, sec, ctx, steps[sec.level])
    footer_band(slide, spec, ctx, render=True)

    lines = [f"海报尺寸：{ctx.size.print_w:g} × {ctx.size.print_h:g} cm（{ctx.size.label}）"
             + (f"；页面按 1/{ctx.size.print_scale:g} 设计，打印时放大 {ctx.size.print_scale * 100:g}%" if ctx.size.print_scale != 1 else "")]
    for sec in sections:
        src = list(dict.fromkeys(s for s in sec.sources if s))
        if src:
            lines.append(f"【{sec.title}】依据：" + "；".join(src))
    for n in as_list(spec.get("notes")):
        lines.append(f"· {n}")
    slide.notes_slide.notes_text_frame.text = "\n".join(lines)
    cp = prs.core_properties
    cp.title = str(spec.get("title", ""))[:200]
    cp.subject = "学术海报"
    cp.comments = (f"zhiyan-poster;size={ctx.size.label};print_scale={ctx.size.print_scale:g};"
                   f"columns={ctx.columns};print_w={ctx.size.print_w:g};print_h={ctx.size.print_h:g}")
    return prs
