"""把一页一页的结构画成可编辑的 pptx（16:9），统一字体、配色、版式。"""
from __future__ import annotations

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

W, H = Emu(12192000), Emu(6858000)
CM = 360000


def rgb(h):
    return RGBColor.from_string(h)


class R:
    def __init__(self, theme, font, foot=""):
        self.t, self.font, self.foot = theme, font, foot
        self.p = Presentation()
        self.p.slide_width, self.p.slide_height = W, H
        self.blank = self.p.slide_layouts[6]
        self.n = 0

    def _font(self, run, size, color=None, bold=False):
        f = run.font
        f.size = Pt(size)
        f.bold = bold
        f.name = self.font[1]
        rpr = run._r.get_or_add_rPr()
        for tag in ("a:ea", "a:cs"):
            e = rpr.find(qn(tag))
            if e is None:
                e = rpr.makeelement(qn(tag), {})
                rpr.append(e)
            e.set("typeface", self.font[0])
        f.color.rgb = rgb(color or self.t["text"])

    def text(self, s, x, y, w, h, txt, size, color=None, bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
        tb = s.shapes.add_textbox(Emu(x), Emu(y), Emu(w), Emu(h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = anchor
        for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
            setattr(tf, m, Emu(0))
        for i, line in enumerate(str(txt).split("\n")):
            para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            para.alignment = align
            r = para.add_run()
            r.text = line
            self._font(r, size, color, bold)
        return tb

    def rect(self, s, x, y, w, h, color, shape=MSO_SHAPE.RECTANGLE):
        r = s.shapes.add_shape(shape, Emu(x), Emu(y), Emu(w), Emu(h))
        r.fill.solid()
        r.fill.fore_color.rgb = rgb(color)
        r.line.fill.background()
        r.shadow.inherit = False
        return r

    def new(self, notes=None):
        s = self.p.slides.add_slide(self.blank)
        self.n += 1
        if self.t["bg"] != "FFFFFF":
            s.background.fill.solid()
            s.background.fill.fore_color.rgb = rgb(self.t["bg"])
        if notes:
            s.notes_slide.notes_text_frame.text = "\n".join(notes)
        return s

    def page_no(self, s, foot=True):
        self.text(s, W - 2.6 * CM, H - 1.1 * CM, 1.8 * CM, .6 * CM, str(self.n), 12, self.t["sub"], align=PP_ALIGN.RIGHT)
        if self.foot and foot:
            self.text(s, 1.6 * CM, H - 1.1 * CM, 16 * CM, .6 * CM, self.foot, 12, self.t["sub"])

    def cover(self, sl):
        s = self.new(sl.notes)
        self.rect(s, 0, 0, W, H * .62, self.t["main"] if self.t["bg"] == "FFFFFF" else self.t["light"])
        self.rect(s, 1.6 * CM, H * .62 - .15 * CM, 3 * CM, .3 * CM, self.t["accent"])
        fg = "FFFFFF" if self.t["bg"] == "FFFFFF" else self.t["text"]
        size = 40 if len(sl.title) <= 16 else 32 if len(sl.title) <= 26 else 26
        self.text(s, 1.6 * CM, 3.2 * CM, W - 3.2 * CM, H * .62 - 4.2 * CM, sl.title, size, fg, True, anchor=MSO_ANCHOR.BOTTOM)
        if sl.sub:
            self.text(s, 1.6 * CM, H * .62 + 1.0 * CM, W - 3.2 * CM, 4 * CM, sl.sub, 18, self.t["sub"])

    def section(self, sl, k):
        s = self.new(sl.notes)
        self.rect(s, 0, 0, W * .36, H, self.t["main"] if self.t["bg"] == "FFFFFF" else self.t["light"])
        fg = "FFFFFF" if self.t["bg"] == "FFFFFF" else self.t["text"]
        self.text(s, 1.2 * CM, 0, W * .36 - 2.4 * CM, H, f"{k:02d}", 88, fg, True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
        self.text(s, W * .36 + 1.8 * CM, H / 2 - 2.4 * CM, W * .64 - 3.6 * CM, 2.4 * CM, sl.title, 36, self.t["text"], True,
                  anchor=MSO_ANCHOR.BOTTOM)
        self.rect(s, W * .36 + 1.8 * CM, H / 2 + .3 * CM, 2.4 * CM, .2 * CM, self.t["accent"])
        if sl.sub:
            self.text(s, W * .36 + 1.8 * CM, H / 2 + .9 * CM, W * .64 - 3.6 * CM, 3 * CM, sl.sub, 16, self.t["sub"])
        self.page_no(s, False)

    def head(self, s, title):
        self.rect(s, 1.6 * CM, 1.25 * CM, .22 * CM, 1.2 * CM, self.t["accent"])
        size = 28 if len(title) <= 18 else 24 if len(title) <= 26 else 20
        self.text(s, 2.2 * CM, 1.05 * CM, W - 4 * CM, 1.6 * CM, title, size, self.t["text"], True, anchor=MSO_ANCHOR.MIDDLE)

    def bullets(self, s, items, x, y, w, h):
        n = sum(len(t) for _, t in items)
        size = 24 if n < 90 and len(items) <= 5 else 20 if n < 160 else 18 if n < 240 else 16
        tb = s.shapes.add_textbox(Emu(x), Emu(y), Emu(w), Emu(h))
        tf = tb.text_frame
        tf.word_wrap = True
        for i, (lv, t) in enumerate(items):
            para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            para.space_after = Pt(10 if lv == 0 else 4)
            para.line_spacing = 1.15
            mark = "■  " if lv == 0 else "–  "
            r0 = para.add_run()
            r0.text = "    " * lv + mark
            self._font(r0, max(10, size - 8 if lv == 0 else size - 6), self.t["accent"])
            bold, rest = "", t
            if t.startswith("**") and "**" in t[2:]:
                bold, rest = t[2:].split("**", 1)
            if bold:
                rb = para.add_run()
                rb.text = bold
                self._font(rb, size - 2 * lv, self.t["text"], True)
            r = para.add_run()
            r.text = rest.replace("**", "")
            self._font(r, size - 2 * lv, self.t["text"] if lv == 0 else self.t["sub"])

    def table(self, s, rows, x, y, w, h):
        nr, nc = len(rows), max(len(r) for r in rows)
        rh = min(1.2 * CM, h / nr)
        gs = s.shapes.add_table(nr, nc, Emu(x), Emu(y), Emu(w), Emu(int(rh * nr)))
        tbl = gs.table
        size = 16 if nr <= 6 and nc <= 4 else 14 if nr <= 9 else 12
        for i, row in enumerate(rows):
            for j in range(nc):
                c = tbl.cell(i, j)
                c.text = ""
                c.fill.solid()
                c.fill.fore_color.rgb = rgb(self.t["main"] if i == 0 else (self.t["light"] if i % 2 == 0 else self.t["bg"]))
                r = c.text_frame.paragraphs[0].add_run()
                r.text = row[j] if j < len(row) else ""
                self._font(r, size, "FFFFFF" if i == 0 and self.t["bg"] == "FFFFFF" else self.t["text"], i == 0)
                c.text_frame.paragraphs[0].alignment = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.CENTER
                c.vertical_anchor = MSO_ANCHOR.MIDDLE

    def picture(self, s, f, x, y, w, h):
        from PIL import Image
        with Image.open(f) as im:
            iw, ih = im.size
        k = min(w / iw, h / ih)
        pw, ph = iw * k, ih * k
        s.shapes.add_picture(str(f), Emu(int(x + (w - pw) / 2)), Emu(int(y + (h - ph) / 2)), Emu(int(pw)), Emu(int(ph)))

    def content(self, sl):
        s = self.new(sl.notes)
        self.head(s, sl.title)
        x, y, w, h = 1.6 * CM, 3.4 * CM, W - 3.2 * CM, H - 5.0 * CM
        if sl.big:
            k = len(sl.big)
            bw = (w - (k - 1) * .8 * CM) / k
            bh = 4.2 * CM
            for i, (num, lab) in enumerate(sl.big):
                bx = x + i * (bw + .8 * CM)
                self.rect(s, bx, y, bw, bh, self.t["light"], MSO_SHAPE.ROUNDED_RECTANGLE).adjustments[0] = .08
                self.text(s, bx, y + .4 * CM, bw, 2.2 * CM, num, 40 if len(num) <= 6 else 30, self.t["accent"], True,
                          PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
                self.text(s, bx + .4 * CM, y + 2.7 * CM, bw - .8 * CM, 1.3 * CM, lab, 14, self.t["sub"], align=PP_ALIGN.CENTER)
            y += bh + .8 * CM
            h -= bh + .8 * CM
        if sl.cols:
            k = len(sl.cols)
            cw = (w - (k - 1) * .8 * CM) / k
            for i, (t, items) in enumerate(sl.cols):
                cx = x + i * (cw + .8 * CM)
                cy = y
                if t:
                    self.rect(s, cx, cy, cw, 1.1 * CM, self.t["main"] if self.t["bg"] == "FFFFFF" else self.t["light"])
                    self.text(s, cx + .4 * CM, cy, cw - .8 * CM, 1.1 * CM, t, 18,
                              "FFFFFF" if self.t["bg"] == "FFFFFF" else self.t["text"], True, anchor=MSO_ANCHOR.MIDDLE)
                    cy += 1.5 * CM
                self.bullets(s, [(0, it) for it in items], cx + .2 * CM, cy, cw - .4 * CM, y + h - cy)
            y += h
        has_side = sl.image or sl.table
        if sl.bullets:
            bw = w * .48 if has_side else w
            self.bullets(s, sl.bullets, x, y, bw, h)
            if has_side:
                x, w = x + w * .52, w * .48
        if sl.table:
            th = h if not sl.image else h * .5
            self.table(s, sl.table, x, y, w, th)
            if sl.image:
                y, h = y + th + .4 * CM, h - th - .4 * CM
        if sl.image:
            self.picture(s, sl.image, x, y, w, h)
        self.page_no(s)

    def end(self, text):
        s = self.new()
        self.rect(s, 0, 0, W, H, self.t["main"] if self.t["bg"] == "FFFFFF" else self.t["light"])
        self.text(s, 0, 0, W, H, text, 44, "FFFFFF" if self.t["bg"] == "FFFFFF" else self.t["text"], True,
                  PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)

    def build(self, slides, end=None):
        k = 0
        for sl in slides:
            if sl.kind == "cover":
                self.cover(sl)
            elif sl.kind == "section":
                k += 1
                self.section(sl, k)
            else:
                self.content(sl)
        if end:
            self.end(end)
        return self.p
