"""长图·知识卡片：把文字、Markdown、Word 排成小红书 / 公众号尺寸的知识卡片（自动分页）或一张长图，多种风格可选。
全部在本机排版，不联网。"""
from __future__ import annotations

import argparse
import glob
import os
import re
import sys
from pathlib import Path

import hk_route as hk
import ig_style as S

# ---------- 字体 ----------
_SPEC = {}
_FC = {}


def _win():
    return os.environ.get("WINDIR", "C:" + "\\Windows")


def _pick(cands):
    from PIL import ImageFont
    for pat, want in cands:
        pat = _win() + pat if pat.startswith("\\") else pat
        for f in sorted(glob.glob(pat)):
            if not f.lower().endswith(".ttc") or not want:
                return f, 0
            for i in range(40):
                try:
                    fam, sty = ImageFont.truetype(f, 20, index=i).getname()
                except Exception:  # noqa: BLE001
                    break
                if want in f"{fam} {sty}":
                    return f, i
            return f, 0
    return None


def font_spec(family, bold, file=None):
    if file:
        return file, 0
    k = (family, bold)
    if k not in _SPEC:
        order = [(family, bold), (family, 0), ("sans", bold), ("sans", 0)]
        for fk in order:
            r = _pick(S.FONTS[fk])
            if r:
                _SPEC[k] = r
                break
        else:
            raise hk.UserError("电脑上没找到中文字体，用 --font-file 指定一个 .ttf / .ttc / .otf 中文字体文件")
    return _SPEC[k]


def font(spec, size):
    from PIL import ImageFont
    size = max(8, int(round(size)))
    k = (spec[0], spec[1], size)
    if k not in _FC:
        _FC[k] = ImageFont.truetype(spec[0], size, index=spec[1])
    return _FC[k]


# ---------- 表情符号 ----------
EMOJI_RE = re.compile("[\U0001F000-\U0001FAFF]")
SYM_RE = re.compile("[☀-➿⬀-⯿⌀-⏿〰〽㊗㊙]")
_GLYPH = {}


def has_glyph(spec, ch):
    """字体里有没有这个字（和「缺字方块」长得一样就是没有）"""
    k = (spec, ch)
    if k not in _GLYPH:
        f = font(spec, 40)
        try:
            a, b = f.getmask(ch), f.getmask("\U0010FFFD")
            _GLYPH[k] = not (a.size == b.size and bytes(a) == bytes(b))
        except Exception:  # noqa: BLE001
            _GLYPH[k] = True
    return _GLYPH[k]
_EMO = {"font": False, "cache": {}, "dropped": 0}


def emoji_font():
    from PIL import ImageFont
    if _EMO["font"] is False:
        _EMO["font"] = None
        for pat, size in S.EMOJI_FONTS:
            pat = _win() + pat if pat.startswith("\\") else pat
            for f in glob.glob(pat):
                for sz in ([size] if size else [96, 64]):
                    try:
                        ft = ImageFont.truetype(f, sz)
                        _EMO["font"] = (ft, sz)
                        if emoji_img("\U0001F600", 40) is None:
                            _EMO["font"] = None
                            _EMO["cache"].clear()
                            continue
                        break
                    except Exception:  # noqa: BLE001
                        continue
                if _EMO["font"]:
                    break
            if _EMO["font"]:
                break
    return _EMO["font"]


def emoji_img(ch, size):
    """表情符号画成 size×size 的彩色小图；没有表情字体就返回 None"""
    from PIL import Image, ImageDraw
    k = (ch, size)
    if k in _EMO["cache"]:
        return _EMO["cache"][k]
    ef = _EMO["font"] if _EMO["font"] else emoji_font()
    im = None
    if ef:
        ft, sz = ef
        try:
            bb = ft.getbbox(ch)
            w, h = max(1, bb[2] - bb[0]), max(1, bb[3] - bb[1])
            if w > 4 and h > 4:
                big = Image.new("RGBA", (w, h), (0, 0, 0, 0))
                ImageDraw.Draw(big).text((-bb[0], -bb[1]), ch, font=ft, embedded_color=True)
                if big.getbbox():
                    s = size / max(w, h)
                    im = big.resize((max(1, int(w * s)), max(1, int(h * s))), Image.LANCZOS)
        except Exception:  # noqa: BLE001
            im = None
    _EMO["cache"][k] = im
    return im


# ---------- 读入 ----------
def load_source(a):
    if a.text:
        return a.text.replace("\\n", "\n"), None
    if not a.file:
        raise hk.UserError("给一个 .md / .txt / Word 文件，或者用 --text 直接贴文字")
    f = hk.need_file(a.file, ".md", ".markdown", ".txt", ".docx")
    return (read_docx(f) if f.suffix.lower() == ".docx" else hk.read_text(f)), f


def read_docx(f):
    """Word → Markdown：标题、列表、表格、加粗；段落之间空一行"""
    try:
        from docx import Document
    except ImportError:
        raise hk.UserError("读 Word 要 python-docx，先跑 doctor；或者把 Word 另存为 .txt")
    d = Document(str(f))
    names = {s.style_id: (s.name or "") for s in d.styles}
    W = "{http://" "schemas.openxmlformats.org/wordprocessingml/2006/main}"
    out = []
    for el in d.element.body.iterchildren():
        tag = el.tag.rsplit("}", 1)[-1]
        if tag == "p":
            ppr = el.find(W + "pPr")
            sid = ""
            if ppr is not None and ppr.find(W + "pStyle") is not None:
                sid = ppr.find(W + "pStyle").get(W + "val") or ""
            name = names.get(sid, sid).lower()
            t = ""
            for r in el.iter(W + "r"):
                tx = "".join(x.text or "" for x in r.iter(W + "t"))
                rpr = r.find(W + "rPr")
                b = rpr is not None and rpr.find(W + "b") is not None and rpr.find(W + "b").get(W + "val") not in ("0", "false")
                t += f"**{tx}**" if b and tx.strip() and not name.startswith(("heading", "title")) else tx
            t = t.replace("****", "").strip()
            if not t:
                continue
            m = re.match(r"heading\s*(\d)", name)
            if name == "title":
                out.append("# " + t)
            elif m:
                out.append(("H", int(m[1]), t))
            elif "list" in name or (ppr is not None and ppr.find(W + "numPr") is not None):
                out.append(("1. " if "number" in name else "- ") + t)
            else:
                out.append(t)
            out.append("")
        elif tag == "tbl":
            rows = []
            for tr in el.iter(W + "tr"):
                rows.append([" ".join("".join(x.text or "" for x in tc.iter(W + "t")).split()).replace("|", "／")
                             for tc in tr if tc.tag == W + "tc"])
            for k, r in enumerate(rows):
                out.append("| " + " | ".join(r) + " |")
                if k == 0:
                    out.append("|" + " --- |" * len(r))
            out.append("")
    lv = [x[1] for x in out if isinstance(x, tuple)]
    has_title = any(isinstance(x, str) and x.startswith("# ") for x in out)
    # 没有「标题」样式、只有一个最高级标题的，把它当文章标题
    top = min(lv) if lv else 1
    off = 0 if (not has_title and lv.count(top) == 1 and lv[0] == top) else 1
    md = []
    for x in out:
        if isinstance(x, tuple):
            md.append("#" * max(1, min(x[1] - top + 1 + off, 4)) + " " + x[2])
        else:
            md.append(x)
    md = "\n".join(md)
    return md


INLINE = re.compile(r"\*\*(.+?)\*\*|__(.+?)__|==(.+?)==|`([^`]+)`|!\[[^\]]*\]\([^)]*\)|\[([^\]]+)\]\([^)]*\)|\*([^*\n]+)\*")


def runs(text):
    """一行 Markdown → [(文字, 样式)]；样式 n 普通、b 加粗强调、h 荧光笔、c 行内代码"""
    out, pos = [], 0
    for m in INLINE.finditer(text):
        if m.start() > pos:
            out.append((text[pos:m.start()], "n"))
        if m.group(1) or m.group(2):
            out.append((m.group(1) or m.group(2), "b"))
        elif m.group(3):
            out.append((m.group(3), "h"))
        elif m.group(4):
            out.append((m.group(4), "c"))
        elif m.group(5):
            out.append((m.group(5), "n"))
        elif m.group(6):
            out.append((m.group(6), "n"))
        pos = m.end()
    if pos < len(text):
        out.append((text[pos:], "n"))
    return [(t.replace("\\*", "*"), s) for t, s in out if t]


def plain(rs):
    return "".join(t for t, _ in rs)


def parse(md, base=None):
    """Markdown → 块列表"""
    lines = md.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    blocks, para, i = [], [], 0

    def flush():
        if para:
            s = para[0].strip()
            for x in para[1:]:
                x = x.strip()
                s += (" " if s[-1:].isascii() and s[-1:].isalnum() and x[:1].isascii() and x[:1].isalnum() else "") + x
            blocks.append({"t": "p", "r": runs(s)})
            para.clear()

    while i < len(lines):
        ln = lines[i]
        s = ln.strip()
        if not s:
            flush()
            i += 1
            continue
        if s.startswith("```"):
            flush()
            code = []
            i += 1
            while i < len(lines) and not lines[i].strip().startswith("```"):
                code.append(lines[i].rstrip())
                i += 1
            blocks.append({"t": "code", "text": "\n".join(code)})
            i += 1
            continue
        m = re.match(r"(#{1,6})\s+(.*)", s)
        if m:
            flush()
            lv = len(m.group(1))
            blocks.append({"t": "h1" if lv == 1 else "h2" if lv == 2 else "h3", "r": runs(m.group(2).strip().rstrip("#").strip())})
            i += 1
            continue
        if re.fullmatch(r"(-{3,}|\*{3,}|_{3,}|={3,})", s.replace(" ", "")):
            flush()
            blocks.append({"t": "hr"})
            i += 1
            continue
        if s.startswith(">"):
            flush()
            q = []
            while i < len(lines) and lines[i].strip().startswith(">"):
                q.append(lines[i].strip()[1:].strip())
                i += 1
            paras, cur = [], []
            for x in q:
                if x:
                    cur.append(x)
                elif cur:
                    paras.append(cur)
                    cur = []
            if cur:
                paras.append(cur)
            blocks.append({"t": "quote", "rs": [runs("".join(p)) for p in paras] or [[("", "n")]]})
            continue
        if s.startswith("|") and i + 1 < len(lines) and re.fullmatch(r"\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?", lines[i + 1].strip()):
            flush()
            rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                t = lines[i].strip()
                if not re.fullmatch(r"\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?", t):
                    rows.append([runs(c.strip()) for c in t.strip("|").split("|")])
                i += 1
            n = max(len(r) for r in rows)
            rows = [r + [[]] * (n - len(r)) for r in rows]
            blocks.append({"t": "table", "rows": rows})
            continue
        if s.startswith("|") and s.endswith("|") and s.count("|") >= 3:
            flush()
            rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                rows.append([runs(c.strip()) for c in lines[i].strip().strip("|").split("|")])
                i += 1
            n = max(len(r) for r in rows)
            blocks.append({"t": "table", "rows": [r + [[]] * (n - len(r)) for r in rows]})
            continue
        m = re.fullmatch(r"!\[([^\]]*)\]\(([^)\s]+)(?:\s+\"[^\"]*\")?\)", s)
        if m:
            flush()
            p = Path(m.group(2)).expanduser()
            if not p.is_absolute() and base:
                p = base / p
            blocks.append({"t": "img", "path": p, "cap": m.group(1).strip()})
            i += 1
            continue
        m = re.match(r"(\s*)([-*+•·]|\d{1,3}[.)、．])\s+(.*)", ln)
        if m and (m.group(2)[0] in "-*+•·" or m.group(2)[-1] in ".)、．"):
            flush()
            ind = len(m.group(1).replace("\t", "    "))
            mk = m.group(2)
            num = mk[:-1] if mk[0].isdigit() else None
            blocks.append({"t": "li", "r": runs(m.group(3).strip()), "num": num, "lv": min(2, ind // 2)})
            i += 1
            continue
        para.append(ln)
        i += 1
    flush()
    return blocks


def doc_title(blocks, title=None):
    """取出标题（第一个 # 标题）；返回 (标题, 其余块)"""
    rest = list(blocks)
    if title:
        if rest and rest[0]["t"] == "h1" and plain(rest[0]["r"]).strip() == title.strip():
            rest.pop(0)
        return title, rest
    for k, b in enumerate(rest):
        if b["t"] == "h1":
            rest.pop(k)
            return plain(b["r"]), rest
        if b["t"] not in ("hr",):
            break
    return None, rest


# ---------- 断行 ----------
NO_START = set("，。、；：？！）」』】》〉”’…—·～,.;:?!)]}%‰℃")
NO_END = set("（「『【《〈“‘([{")


class Ctx:
    """排版参数：宽度、字号、风格、字体"""

    def __init__(self, W, style, scale=1.0, font_file=None, bold_file=None, H=None):
        self.W = W
        self.u = (min(W, H * 0.75) if H else W) / 1242
        self.st = style
        self.fs = 46 * self.u * scale
        fam = style["family"]
        self.reg = font_spec(fam, 0, font_file)
        self.bold = font_spec(fam, 1, bold_file or font_file)
        self.sans_b = font_spec("sans", 1, bold_file or font_file)
        self.head_n = 0

    def f(self, style, size):
        return font(self.bold if style in ("b", "B") else self.reg, size)


def units(rs, c=None):
    """[(文字, 样式)] → [(片段, 样式, 类型)]；类型 w 文字、s 空格、e 表情"""
    out = []
    for text, st in rs:
        text = text.replace("\t", "    ").replace("️", "").replace("‍", "")
        word = ""
        for ch in text:
            if ch.isascii() and not ch.isspace():
                word += ch
                continue
            if word:
                out.append((word, st, "w"))
                word = ""
            if ch.isspace():
                out.append((" ", st, "s"))
            elif EMOJI_RE.match(ch) or (SYM_RE.match(ch) and c is not None and not has_glyph(c.reg, ch)):
                out.append((ch, st, "e"))
            else:
                out.append((ch, st, "w"))
        if word:
            out.append((word, st, "w"))
    return out


def uw(c, un, size):
    t, st, k = un
    if k == "e":
        return size * 1.15
    w = c.f(st, size).getlength(t)
    return w + (size * 0.5 if st == "c" else 0)


def wrap(c, rs, size, max_w, first=None):
    """断行：返回 [(单元列表, 宽度列表, 是否末行)]；first 是第一行可用宽度"""
    us = units(rs, c)
    lines, cur, ws, lw = [], [], [], 0.0
    lim = first if first is not None else max_w

    def push(last=False):
        nonlocal cur, ws, lw, lim
        while cur and cur[-1][2] == "s":
            cur.pop()
            ws.pop()
        lines.append([cur, ws, last])
        cur, ws, lw, lim = [], [], 0.0, max_w

    for un in us:
        w = uw(c, un, size)
        if un[2] == "s" and not cur:
            continue
        if un[2] == "w" and len(un[0]) > 1 and w > lim:  # 太长的英文、网址，按字母断开
            for ch in un[0]:
                cw = uw(c, (ch, un[1], "w"), size)
                if lw + cw > lim and cur:
                    push()
                cur.append((ch, un[1], "w"))
                ws.append(cw)
                lw += cw
            continue
        if lw + w > lim and cur:
            carry = []
            if un[0][:1] in NO_START and len(cur) > 1:
                carry = [(cur.pop(), ws.pop())]
            while len(cur) > 1 and cur[-1][0][-1:] in NO_END:
                carry.insert(0, (cur.pop(), ws.pop()))
            push()
            for x, xw in carry:
                cur.append(x)
                ws.append(xw)
                lw += xw
            if un[2] == "s":
                continue
        cur.append(un)
        ws.append(w)
        lw += w
    if cur or not lines:
        push(True)
    else:
        lines[-1][2] = True
    return lines


def draw_line(c, img, d, x, y, line, size, color, lh, max_w=None, justify=False, bold_all=False, color_b=None):
    """画一行；y 是行顶"""
    us, ws, last = line
    rf = c.f("B" if bold_all else "n", size)
    asc, desc = rf.getmetrics()
    base = y + (lh - (asc + desc)) / 2 + asc
    gap = 0.0
    if justify and not last and max_w and len(us) >= 6:
        extra = max_w - sum(ws)
        if 0 < extra < size * 2.5:
            gap = extra / (len(us) - 1)
    st = c.st
    xx = x
    for un, w in zip(us, ws):
        t, s, k = un
        if k == "e":
            em = emoji_img(t, int(size * 1.0))
            if em is not None:
                img.paste(em, (int(xx + (w - em.width) / 2), int(base - size * 0.86 + (size - em.height) / 2)), em)
            else:
                _EMO["dropped"] += 1
        elif k == "s":
            pass
        else:
            ft = c.f("B" if (bold_all or s == "b") else "n", size)
            col = color
            if s == "b" and not bold_all:
                col = color_b or st["accent"]
            if s == "h":
                d.rectangle([xx - 1, base - size * 0.42, xx + w + gap + 1, base + size * 0.16], fill=st["hl"])
            if s == "c":
                d.rounded_rectangle([xx + size * 0.06, base - size * 0.95, xx + w - size * 0.06, base + size * 0.28],
                                    radius=size * 0.2, fill=st["box"])
                d.text((xx + size * 0.25, base), t, font=ft, fill=col, anchor="ls")
            else:
                d.text((xx, base), t, font=ft, fill=col, anchor="ls")
        xx += w + gap
    return base


class Row:
    __slots__ = ("h", "fn", "sp")

    def __init__(self, h, fn, sp=False):
        self.h, self.fn, self.sp = h, fn, sp


def spacer(h):
    return Row(h, lambda *a: None, True)


def text_rows(c, rs, size, max_w, lh_k=1.75, color=None, dx=0, bold_all=False, justify=True, first=None, align="l", color_b=None):
    color = color or c.st["text"]
    lh = size * lh_k
    rows = []
    for ln in wrap(c, rs, size, max_w, first):
        def fn(img, d, x, y, ln=ln):
            xo = x + dx
            if align == "c":
                xo = x + dx + (max_w - sum(ln[1])) / 2
            draw_line(c, img, d, xo, y, ln, size, color, lh, max_w, justify and align == "l", bold_all, color_b)
        rows.append(Row(lh, fn))
    return rows


# ---------- 块排版 ----------
NUM_HEAD = re.compile(r"^\s*(?:第)?(\d{1,2}|[一二三四五六七八九十]{1,3})\s*(?:[.、．:：)）]|(?:个|步|招|点)\s*[：:、.]?)\s*")


def blk(rows, sb=0.0, sa=0.0, frame=None, pt=0.0, pb=0.0, keep=False, header=None):
    return {"rows": rows, "sb": sb, "sa": sa, "frame": frame, "pt": pt, "pb": pb, "keep": keep, "header": header}


def lay_heading(c, b, cw):
    st, fs = c.st, c.fs
    if b["t"] == "h3":
        size = fs * 1.1
        return blk(text_rows(c, b["r"], size, cw, 1.55, st["accent"], bold_all=True, justify=False), fs * 0.6, fs * 0.35, keep=True)
    size = fs * 1.3
    lh = size * 1.5
    rs = b["r"]
    head = st["head"]
    if head == "num":
        txt = plain(rs)
        m = NUM_HEAD.match(txt)
        c.head_n += 1
        n = c.head_n
        if m:
            d = m.group(1)
            n = int(d) if d.isdigit() else n
            cut = m.end()
            rest, acc = [], 0
            for t, s in rs:
                if acc + len(t) <= cut:
                    acc += len(t)
                    continue
                rest.append((t[max(0, cut - acc):], s))
                acc += len(t)
            rs = rest or rs
        nf = font(c.sans_b, size * 1.25)
        nw = nf.getlength(f"{n:02d}") + size * 0.45
        rows = text_rows(c, rs, size, cw - nw, 1.5, st["text"], dx=nw, bold_all=True, justify=False)
        f0 = rows[0].fn

        def first(img, d, x, y, f0=f0, n=n):
            asc = nf.getmetrics()[0]
            d.text((x, y + lh / 2 + asc * 0.36), f"{n:02d}", font=nf, fill=st["accent"], anchor="ls")
            f0(img, d, x, y)
        rows[0] = Row(rows[0].h, first)
        return blk(rows, fs * 1.0, fs * 0.5, keep=True)
    if head == "pill":
        ln = wrap(c, rs, size, cw - size * 1.2)
        if len(ln) == 1:
            w = sum(ln[0][1]) + size * 1.0

            def fn(img, d, x, y, ln=ln[0], w=w):
                d.rounded_rectangle([x, y + lh * 0.08, x + w, y + lh * 0.92], radius=lh * 0.42, fill=st["accent"])
                draw_line(c, img, d, x + size * 0.5, y, ln, size, st["on_accent"], lh, bold_all=True)
            return blk([Row(lh, fn)], fs * 1.0, fs * 0.55, keep=True)
        head = "bar"
    if head == "under":
        rows = []
        for ln in wrap(c, rs, size, cw):
            def fn(img, d, x, y, ln=ln):
                rf = c.f("B", size)
                asc, desc = rf.getmetrics()
                base = y + (lh - (asc + desc)) / 2 + asc
                d.rectangle([x - size * 0.05, base - size * 0.3, x + sum(ln[1]) + size * 0.1, base + size * 0.12], fill=st["hl"])
                draw_line(c, img, d, x, y, ln, size, st["text"], lh, bold_all=True)
            rows.append(Row(lh, fn))
        return blk(rows, fs * 1.0, fs * 0.5, keep=True)
    # bar
    bx = size * 0.55
    rows = text_rows(c, rs, size, cw - bx, 1.5, st["text"], dx=bx, bold_all=True, justify=False)
    f0 = rows[0].fn

    def first(img, d, x, y, f0=f0):
        d.rounded_rectangle([x, y + lh * 0.2, x + size * 0.2, y + lh * 0.8], radius=size * 0.1, fill=st["accent"])
        f0(img, d, x, y)
    rows[0] = Row(rows[0].h, first)
    return blk(rows, fs * 1.0, fs * 0.5, keep=True)


def lay_li(c, b, cw, nxt):
    st, fs = c.st, c.fs
    ind = b["lv"] * fs * 1.3
    if b["num"]:
        lab = f"{b['num']}."
        lf = font(c.bold, fs)
        mw = max(lf.getlength(lab), lf.getlength("0.")) + fs * 0.45
    else:
        mw = fs * 1.05
    rows = text_rows(c, b["r"], fs, cw - ind - mw, 1.7, dx=ind + mw)
    f0 = rows[0].fn
    lh = fs * 1.7

    def first(img, d, x, y, f0=f0):
        if b["num"]:
            lf = font(c.bold, fs)
            asc, desc = c.f("n", fs).getmetrics()
            d.text((x + ind, y + (lh - (asc + desc)) / 2 + asc), lab, font=lf, fill=st["accent"], anchor="ls")
        else:
            r = fs * (0.15 if b["lv"] == 0 else 0.12)
            cx, cy = x + ind + fs * 0.3, y + lh / 2 + fs * 0.02
            if b["lv"] == 0:
                d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=st["accent"])
            else:
                d.ellipse([cx - r, cy - r, cx + r, cy + r], outline=st["accent"], width=max(2, int(fs * 0.06)))
        f0(img, d, x, y)
    rows[0] = Row(lh, first)
    last = not (nxt and nxt["t"] == "li")
    return blk(rows, 0, fs * (0.8 if last else 0.25))


def lay_quote(c, b, cw):
    st, fs = c.st, c.fs
    size = fs * 0.95
    pl, pr = fs * 1.0, fs * 0.8
    rows = []
    for k, rs in enumerate(b["rs"]):
        if k:
            rows.append(spacer(fs * 0.35))
        rows += text_rows(c, rs, size, cw - pl - pr, 1.7, dx=pl)

    def frame(img, d, x0, y0, x1, y1):
        d.rounded_rectangle([x0, y0, x1, y1], radius=fs * 0.35, fill=st["box"])
        d.rounded_rectangle([x0, y0, x0 + fs * 0.16, y1], radius=fs * 0.08, fill=st["accent"])
    return blk(rows, fs * 0.2, fs * 0.9, frame, fs * 0.65, fs * 0.65)


def lay_code(c, b, cw):
    st, fs = c.st, c.fs
    size = fs * 0.78
    pad = fs * 0.7
    rows = []
    for raw in b["text"].split("\n") or [""]:
        lead = len(raw) - len(raw.lstrip(" "))
        ind = c.f("n", size).getlength(" ") * lead
        rs = [(raw.strip(" ") or " ", "n")]
        rows += text_rows(c, rs, size, cw - pad * 2 - ind, 1.55, st["text"], dx=pad + ind, justify=False)

    def frame(img, d, x0, y0, x1, y1):
        d.rounded_rectangle([x0, y0, x1, y1], radius=fs * 0.3, fill=st["box"], outline=st["line"] or st["box"], width=max(1, int(fs * 0.04)))
    return blk(rows, fs * 0.2, fs * 0.9, frame, pad * 0.8, pad * 0.8)


def lay_table(c, b, cw):
    st, fs = c.st, c.fs
    size = fs * 0.82
    px, py = size * 0.55, size * 0.42
    rows_in = b["rows"]
    n = len(rows_in[0])
    nat = [max((c.f("b" if r == 0 else "n", size).getlength(plain(row[j])) for r, row in enumerate(rows_in)), default=0) + px * 2
           for j in range(n)]
    mn = size * 3.2
    nat = [max(mn, x) for x in nat]
    if sum(nat) <= cw:
        ws = [x * cw / sum(nat) for x in nat]
    else:
        ws = [max(mn, x) for x in (x * cw / sum(nat) for x in nat)]
        k = cw / sum(ws)
        ws = [x * k for x in ws]
    lh = size * 1.55
    out = []
    for r, row in enumerate(rows_in):
        cells = [wrap(c, cell or [(" ", "n")], size, ws[j] - px * 2) for j, cell in enumerate(row)]
        h = max(len(x) for x in cells) * lh + py * 2

        def fn(img, d, x, y, cells=cells, h=h, r=r):
            if r == 0:
                d.rounded_rectangle([x, y, x + cw, y + h], radius=size * 0.3, fill=st["accent"])
                d.rectangle([x, y + h / 2, x + cw, y + h], fill=st["accent"])
            elif r % 2 == 0:
                d.rectangle([x, y, x + cw, y + h], fill=st["box"])
            if r:
                d.line([x, y + h, x + cw, y + h], fill=st["line"] or st["box"], width=max(1, int(size * 0.05)))
            xx = x
            for j, ls in enumerate(cells):
                yy = y + py
                for ln in ls:
                    draw_line(c, img, d, xx + px, yy, ln, size, st["on_accent"] if r == 0 else st["text"], lh, bold_all=(r == 0))
                    yy += lh
                xx += ws[j]
        out.append(Row(h, fn))
    return blk(out, fs * 0.3, fs * 0.9, header=out[0] if len(out) > 2 else None)


def lay_img(c, b, cw, max_h):
    from PIL import Image, ImageDraw, ImageOps
    st, fs = c.st, c.fs
    p = b["path"]
    if not p.is_file():
        raise hk.UserError(f"找不到图片：{p}")
    im = ImageOps.exif_transpose(Image.open(p)).convert("RGBA")
    capr = text_rows(c, [(b["cap"], "n")], fs * 0.78, cw, 1.5, st["sub"], align="c", justify=False) if b["cap"] else []
    ch = sum(r.h for r in capr) + (fs * 0.3 if capr else 0)
    s = min(cw / im.width, max(fs * 3, max_h - ch) / im.height)
    w, h = max(1, int(im.width * s)), max(1, int(im.height * s))
    im = im.resize((w, h), Image.LANCZOS)
    mask = Image.new("L", (w, h), 0)
    ImageDraw.Draw(mask).rounded_rectangle([0, 0, w - 1, h - 1], radius=int(fs * 0.4), fill=255)
    a = im.getchannel("A")
    from PIL import ImageChops
    im.putalpha(ImageChops.multiply(a, mask))

    def fn(img, d, x, y, im=im):
        img.paste(im, (int(x + (cw - w) / 2), int(y)), im)
        yy = y + h + fs * 0.3
        for r in capr:
            r.fn(img, d, x, yy)
            yy += r.h
    return blk([Row(h + ch, fn)], fs * 0.3, fs * 0.9)


def lay_hr(c, cw):
    st, fs = c.st, c.fs

    def fn(img, d, x, y):
        cx, cy = x + cw / 2, y + fs
        for k in (-1, 0, 1):
            r = fs * 0.1
            d.ellipse([cx + k * fs * 0.7 - r, cy - r, cx + k * fs * 0.7 + r, cy + r], fill=st["accent"])
    return blk([Row(fs * 2, fn)], fs * 0.3, fs * 0.6)


def lay_p(c, b, cw):
    return blk(text_rows(c, b["r"], c.fs, cw, 1.75), 0, c.fs * 0.85)


def merge_lists(laid, blocks):
    """连着的列表项并成一块，分页时一起考虑，免得最后一项孤零零跑到下一页"""
    out, prev_li = [], False
    for it, b in zip(laid, blocks):
        is_li = b["t"] == "li"
        if is_li and prev_li and out and out[-1] != "PAGE":
            last = out[-1]
            last["rows"] = last["rows"] + [spacer(last["sa"])] + it["rows"]
            last["sa"] = it["sa"]
        else:
            out.append(dict(it) if it != "PAGE" else it)
        prev_li = is_li
    return out


def layout(c, blocks, cw, max_img_h, cards):
    """块 → 排好的块；cards 为 True 时 --- 当分页"""
    out = []
    for k, b in enumerate(blocks):
        t = b["t"]
        nxt = blocks[k + 1] if k + 1 < len(blocks) else None
        if t == "hr":
            out.append("PAGE" if cards else lay_hr(c, cw))
        elif t in ("h1", "h2", "h3"):
            out.append(lay_heading(c, b, cw))
        elif t == "li":
            out.append(lay_li(c, b, cw, nxt))
        elif t == "quote":
            out.append(lay_quote(c, b, cw))
        elif t == "code":
            out.append(lay_code(c, b, cw))
        elif t == "table":
            out.append(lay_table(c, b, cw))
        elif t == "img":
            out.append(lay_img(c, b, cw, max_img_h))
        else:
            out.append(lay_p(c, b, cw))
    return merge_lists(out, blocks)


def tidy(blocks):
    """纯文字的稿子：短的第一行当标题，「一、xxx」这样的短段落当小标题"""
    out = []
    for k, b in enumerate(blocks):
        if b["t"] == "p":
            t = plain(b["r"]).strip()
            if len(t) <= 30 and re.match(r"[一二三四五六七八九十]{1,3}[、.．]", t):
                b = {"t": "h2", "r": b["r"]}
        out.append(b)
    if out and not any(b["t"] == "h1" for b in out) and out[0]["t"] == "p" and len(plain(out[0]["r"])) <= 30 and len(out) > 1 \
            and not re.search(r"[。！？；]$", plain(out[0]["r"]).strip()):
        out[0] = {"t": "h1", "r": out[0]["r"]}
    return out


# ---------- 分页 ----------
def paginate(items, top, bottom):
    """返回 [[(类型, …)]]：("f", 背景函数, y0, y1)、("r", 行, y)、("cut", y)"""
    pages = [[]]
    st = {"y": top}

    def newpage():
        pages.append([])
        st["y"] = top

    def first_rows_h(it):
        """下一块至少要放下多少（和下面防孤行的规则一致）"""
        real = [r for r in it["rows"] if not r.sp]
        if len(real) <= 6:
            return it["sb"] + it["pt"] + sum(r.h for r in it["rows"]) + it["pb"]
        h, n = it["sb"] + it["pt"], 0
        for r in it["rows"]:
            h += r.h
            n += not r.sp
            if n >= 2:
                break
        return h

    for idx, it in enumerate(items):
        if it == "PAGE":
            if pages[-1]:
                newpage()
            continue
        rows = it["rows"]
        y = st["y"]
        sb = it["sb"] if y > top else 0
        if pages[-1]:
            if it["keep"]:
                nxt = next((x for x in items[idx + 1:] if x != "PAGE"), None)
                extra = first_rows_h(nxt) if nxt and items[idx + 1] != "PAGE" else 0
                if y + sb + sum(r.h for r in rows) + it["sa"] + extra > bottom:
                    newpage()
            else:
                yy, cnt = y + sb + it["pt"], 0
                for r in rows:
                    if yy + r.h + it["pb"] > bottom:
                        break
                    yy += r.h
                    cnt += 1
                real = [r for r in rows if not r.sp]
                here = sum(1 for r in rows[:cnt] if not r.sp)
                if cnt == 0 or (here < len(real) and (here < 2 or len(real) - here < 2) and len(real) <= 6):
                    newpage()
            y = st["y"]
            sb = it["sb"] if y > top else 0
        pages[-1].append(("cut", y))
        y += sb
        f0 = y
        y += it["pt"]
        placed = 0
        for r in rows:
            if r.sp and y + r.h + it["pb"] > bottom:
                continue
            if y + r.h + it["pb"] > bottom and any(op[0] == "r" for op in pages[-1]):
                if it["frame"] and placed:
                    pages[-1].append(("f", it["frame"], f0, y + it["pb"]))
                newpage()
                y = st["y"]
                f0 = y
                y += it["pt"]
                placed = 0
                if it["header"] is not None and r is not it["header"]:
                    pages[-1].append(("r", it["header"], y))
                    y += it["header"].h
            pages[-1].append(("r", r, y))
            y += r.h
            placed += 1
        if it["frame"]:
            pages[-1].append(("f", it["frame"], f0, y + it["pb"]))
        y += it["pb"] + it["sa"]
        st["y"] = y
    if not pages[-1] and len(pages) > 1:
        pages.pop()
    return pages


def end_y(page):
    ys = [op[2] + op[1].h for op in page if op[0] == "r"] + [op[3] for op in page if op[0] == "f"]
    return max(ys) if ys else 0


def shift(page, dy):
    return [(op[0], op[1], op[2] + dy) if op[0] == "r" else (op[0], op[1], op[2] + dy, op[3] + dy) if op[0] == "f"
            else (op[0], op[1] + dy) if op[0] == "cut" else op for op in page]


def draw_ops(img, d, page, x0, x1):
    for op in page:
        if op[0] == "f":
            op[1](img, d, x0, op[2], x1, op[3])
    for op in page:
        if op[0] == "r":
            op[1].fn(img, d, x0, op[2])


# ---------- 背景和装饰 ----------
def canvas(c, W, H, deco=False, deco_h=None):
    from PIL import Image, ImageDraw, ImageFilter
    st = c.st
    if st["bg2"]:
        g = Image.linear_gradient("L").resize((W, H))
        img = Image.composite(Image.new("RGB", (W, H), st["bg2"]), Image.new("RGB", (W, H), st["bg"]), g)
    else:
        img = Image.new("RGB", (W, H), st["bg"])
    d = ImageDraw.Draw(img)
    u = c.u
    if st["paper"] == "grid":
        step = 46 * u
        col = st["line"]
        x = step / 2
        while x < W:
            d.line([x, 0, x, H], fill=col, width=max(1, int(u * 1.5)))
            x += step
        y = step / 2
        while y < H:
            d.line([0, y, W, y], fill=col, width=max(1, int(u * 1.5)))
            y += step
    if deco:
        dh = deco_h or H
        kind = st["deco"]
        if kind in ("circle", "glow"):
            ov = Image.new("RGBA", (W, dh), (0, 0, 0, 0))
            od = ImageDraw.Draw(ov)
            a = 40 if kind == "circle" else 70
            R = 330 * u
            od.ellipse([W - R * 1.3, -R * 0.7, W + R * 0.7, R * 1.3], fill=st["accent"] + (a,))
            if dh > 900 * u:
                r2 = 210 * u
                od.ellipse([-r2 * 0.8, dh - r2 * 1.5, r2 * 1.2, dh + r2 * 0.5], fill=st["accent"] + (int(a * 0.7),))
            if kind == "glow":
                ov = ov.filter(ImageFilter.GaussianBlur(90 * u))
            img.paste(ov, (0, 0), ov)
            d = ImageDraw.Draw(img)
        elif kind == "tape":
            ov = Image.new("RGBA", (int(360 * u), int(70 * u)), st["accent"] + (110,))
            ov = ov.rotate(-4, expand=True, resample=Image.BICUBIC)
            img.paste(ov, (int(W / 2 - ov.width / 2), int(40 * u)), ov)
            d = ImageDraw.Draw(img)
        elif kind == "rule":
            m = 70 * u
            d.line([m, 90 * u, W - m, 90 * u], fill=st["text"], width=max(2, int(5 * u)))
            d.line([m, 104 * u, W - m, 104 * u], fill=st["text"], width=max(1, int(1.5 * u)))
            if dh == H:
                d.line([m, H - 90 * u, W - m, H - 90 * u], fill=st["text"], width=max(1, int(1.5 * u)))
    return img, d


def pill(c, d, x, y, text, size, fill=None, color=None):
    f = font(c.sans_b, size)
    w = f.getlength(text) + size * 1.1
    h = size * 1.7
    d.rounded_rectangle([x, y, x + w, y + h], radius=h / 2, fill=fill or c.st["accent"])
    d.text((x + size * 0.55, y + h / 2), text, font=f, fill=color or c.st["on_accent"], anchor="lm")
    return w, h


def title_rows(c, title, cw, start, lo, max_lines, align):
    """标题：字号从大往小试，行数不超过 max_lines；再把各行排匀，免得最后一行只剩一两个字"""
    size = start
    while True:
        ls = wrap(c, [(title, "n")], size, cw)
        if len(ls) <= max_lines or size <= lo:
            break
        size *= 0.93
    w = cw
    if len(ls) > 1:
        lo_w, hi_w = cw * 0.45, cw
        for _ in range(14):
            mid = (lo_w + hi_w) / 2
            if len(wrap(c, [(title, "n")], size, mid)) <= len(ls):
                hi_w = mid
            else:
                lo_w = mid
        w = hi_w + 1
    rows = text_rows(c, [(title, "n")], size, w, 1.32, c.st["text"], bold_all=True, justify=False, align=align)
    if align == "c" and w < cw:
        rows = [Row(r.h, (lambda img, d, x, y, f=r.fn: f(img, d, x + (cw - w) / 2, y))) for r in rows]
    return rows, size


def get_style(name):
    k = S.STYLE_ALIAS.get(name, name)
    if k not in S.STYLES:
        raise hk.UserError(f"没有「{name}」这个风格，可选：{'、'.join(S.STYLES)}")
    return k, S.STYLES[k]


def get_size(name):
    m = re.fullmatch(r"(\d{3,4})\s*[x×*]\s*(\d{3,4})", name or "")
    if m:
        w, h = int(m.group(1)), int(m.group(2))
        if not (600 <= w <= 2400 and 600 <= h <= 4000):
            raise hk.UserError("自定义尺寸宽 600～2400、高 600～4000 像素")
        return f"{w}×{h}", (w, h)
    k = S.SIZE_ALIAS.get(name, name)
    if k not in S.SIZES:
        raise hk.UserError(f"没有「{name}」这个尺寸，可选：{'、'.join(S.SIZES)}，或者写 1242x1660 这样的像素")
    return k, S.SIZES[k][:2]


def short(t, n=16):
    return t if len(t) <= n else t[:n - 1] + "…"


# ---------- 卡片 ----------
def card_geom(c, W, H):
    u = c.u
    if c.st["panel"]:
        pr = (48 * u, 130 * u, W - 48 * u, H - 110 * u)
        return {"panel": pr, "x0": pr[0] + 66 * u, "x1": pr[2] - 66 * u, "top": pr[1] + 66 * u, "bottom": pr[3] - 56 * u,
                "hy": 66 * u, "fy": H - 56 * u}
    return {"panel": None, "x0": 96 * u, "x1": W - 96 * u, "top": 196 * u, "bottom": H - 140 * u, "hy": 78 * u, "fy": H - 70 * u}


def draw_page(c, W, H, g, page, no, total, title, author):
    from PIL import ImageDraw
    u, st = c.u, c.st
    img, d = canvas(c, W, H)
    if g["panel"]:
        d.rounded_rectangle(g["panel"], radius=40 * u, fill=st["panel"])
    f = font(c.reg, 30 * u)
    hx = g["x0"] if not g["panel"] else g["panel"][0] + 10 * u
    if title:
        d.rounded_rectangle([hx, g["hy"] - 17 * u, hx + 12 * u, g["hy"] + 17 * u], radius=6 * u, fill=st["accent"])
        d.text((hx + 30 * u, g["hy"]), short(title, 20), font=f, fill=st["sub"], anchor="lm")
    if st["deco"] == "rule" and not g["panel"]:
        d.line([g["x0"], 130 * u, g["x1"], 130 * u], fill=st["text"], width=max(1, int(2 * u)))
    draw_ops(img, d, page, g["x0"], g["x1"])
    d = ImageDraw.Draw(img)
    fx = g["x1"] if not g["panel"] else g["panel"][2] - 10 * u
    if author:
        d.text((hx, g["fy"]), author, font=f, fill=st["sub"], anchor="lm")
    if total > 1:
        d.text((fx, g["fy"]), f"{no} / {total}", font=f, fill=st["sub"], anchor="rm")
    return img


def draw_cover(c, W, H, title, sub, tag, author, heads, total):
    from PIL import ImageDraw
    u, st = c.u, c.st
    img, d = canvas(c, W, H, deco=True)
    x0 = 110 * u
    if st["panel"]:
        d.rounded_rectangle([56 * u, 140 * u, W - 56 * u, H - 140 * u], radius=48 * u, fill=st["panel"])
        x0 = 130 * u
    cw = W - 2 * x0
    align = "c" if st["deco"] == "rule" else "l"
    rows, tsize = title_rows(c, title, cw, 128 * u, 70 * u, 4, align)
    subr = text_rows(c, runs(sub), 44 * u, cw, 1.6, st["sub"], justify=False, align=align) if sub else []
    th = sum(r.h for r in rows)
    parts = (78 * u if tag else 0) + th + 90 * u + sum(r.h for r in subr) + (40 * u if subr else 0)
    toc_h, step = 0, 96 * u
    heads = [short(h, 18) for h in heads]
    fy = H - (190 * u if st["panel"] else 100 * u)
    top_min, limit = (230 * u if st["panel"] else 200 * u), fy - 80 * u
    if 2 <= len(heads) <= 6:
        step = min(96 * u, (limit - top_min - parts - 40 * u) / len(heads))
        if step >= 72 * u:
            toc_h = 40 * u + len(heads) * step
    y = max(top_min, min((H - parts - toc_h) / 2 - 30 * u, limit - parts - toc_h))
    if tag:
        tw = font(c.sans_b, 36 * u).getlength(tag) + 36 * 1.1 * u
        pill(c, d, x0 + (cw - tw) / 2 if align == "c" else x0, y, tag, 36 * u)
        y += 78 * u + 10 * u
    for r in rows:
        r.fn(img, d, x0, y)
        y += r.h
    y += 26 * u
    bw = 130 * u
    bx = x0 + (cw - bw) / 2 if align == "c" else x0 + 4 * u
    d.rounded_rectangle([bx, y, bx + bw, y + 14 * u], radius=7 * u, fill=st["accent"])
    y += 14 * u + 50 * u
    for r in subr:
        r.fn(img, d, x0, y)
        y += r.h
    if subr:
        y += 40 * u
    if toc_h:
        nf = font(c.sans_b, 34 * u)
        tf = font(c.bold, 38 * u)
        for k, h in enumerate(heads, 1):
            bh = step - 16 * u
            d.rounded_rectangle([x0, y, x0 + cw, y + bh], radius=20 * u, fill=st["box"])
            d.text((x0 + 28 * u, y + bh / 2), f"{k:02d}", font=nf, fill=st["accent"], anchor="lm")
            d.text((x0 + 100 * u, y + bh / 2), h, font=tf, fill=st["text"], anchor="lm")
            y += step
    f = font(c.reg, 32 * u)
    if align == "c":
        fy = H - 140 * u
    if author:
        if align == "c":
            d.text((W / 2, fy), author, font=f, fill=st["sub"], anchor="mm")
        else:
            d.text((x0, fy), author, font=f, fill=st["sub"], anchor="lm")
    if total > 1 and align != "c":
        d.text((W - x0, fy), f"共 {total} 张  →", font=f, fill=st["sub"], anchor="rm")
    return img


def heads_of(blocks):
    return [NUM_HEAD.sub("", plain(b["r"])).strip() or plain(b["r"]) for b in blocks if b["t"] in ("h2", "h1")]


def build_cards(c, W, H, title, blocks, sub=None, tag=None, author=None, cover=True):
    g = card_geom(c, W, H)
    laid = layout(c, blocks, g["x1"] - g["x0"], (g["bottom"] - g["top"]) * 0.6, True)
    pages = paginate(laid, g["top"], g["bottom"]) if laid else []
    pages = [p for p in pages if any(op[0] == "r" for op in p)]
    has_cover = bool(title) and cover
    if len(pages) == 1 and not has_cover:
        # 只有一张、字又少：放到中间偏上，免得下面大片空白
        used = end_y(pages[0]) - g["top"]
        room = g["bottom"] - g["top"]
        if used < room * 0.55:
            pages[0] = shift(pages[0], (room - used) * 0.42)
    total = len(pages) + has_cover
    imgs = []
    if has_cover:
        imgs.append(draw_cover(c, W, H, title, sub, tag, author, heads_of(blocks), total))
    for k, p in enumerate(pages):
        imgs.append(draw_page(c, W, H, g, p, k + 1 + has_cover, total, title, author))
    return imgs, pages


def page_heads(page):
    return page


def save_img(im, p, jpg=False):
    if jpg:
        p = p.with_suffix(".jpg")
        im.convert("RGB").save(p, quality=92, optimize=True)
    else:
        im.save(p, optimize=True)
    return p


def overview(imgs, cols=None):
    from PIL import Image, ImageDraw
    n = len(imgs)
    cols = cols or min(4, max(1, n))
    tw = 300
    th = int(imgs[0].height * tw / imgs[0].width)
    gap = 24
    rows = (n + cols - 1) // cols
    sheet = Image.new("RGB", (cols * (tw + gap) + gap, rows * (th + gap) + gap), (236, 237, 240))
    for k, im in enumerate(imgs):
        t = im.convert("RGB").resize((tw, th), Image.LANCZOS)
        x, y = gap + (k % cols) * (tw + gap), gap + (k // cols) * (th + gap)
        sheet.paste(t, (x, y))
        ImageDraw.Draw(sheet).rectangle([x, y, x + tw - 1, y + th - 1], outline=(210, 212, 218))
    return sheet


def out_dir(p):
    p, i = Path(p).expanduser(), 2
    base = p
    while p.exists() and any(p.iterdir()):
        p = base.with_name(f"{base.name}_{i}")
        i += 1
    p.mkdir(parents=True, exist_ok=True)
    return p


def prep(a):
    md, f = load_source(a)
    blocks = tidy(parse(md, f.parent if f else Path.cwd()))
    title, blocks = doc_title(blocks, a.title)
    if not blocks and not title:
        raise hk.UserError("没有内容：文件是空的，或者全是空行")
    stem = (f.stem if f else re.sub(r"[\\/:*?\"<>|\s]+", "", title or "卡片")[:16] or "卡片")
    return title, blocks, f, stem


def report_emoji():
    if _EMO["dropped"]:
        print(f"⚠ 有 {_EMO['dropped']} 个表情符号画不出来（电脑上没有彩色表情字体），已经空出位置；不想留空就把表情删掉")


def cmd_cards(a):
    title, blocks, f, stem = prep(a)
    sname, st = get_style(a.style)
    zname, (W, H) = get_size(a.size)
    if a.font_size not in S.FONT_SCALE:
        raise hk.UserError("--font-size 写 大、中、小")
    c = Ctx(W, st, S.FONT_SCALE[a.font_size], a.font_file, H=H)
    imgs, pages = build_cards(c, W, H, title, blocks, a.sub, a.tag, a.author, not a.no_cover)
    if not imgs:
        raise hk.UserError("没有可以排的内容")
    d = out_dir(a.out or ((f.parent if f else Path.cwd()) / f"{stem}_卡片_{sname}"))
    files = [save_img(im, d / f"{k:02d}.png", a.jpg) for k, im in enumerate(imgs, 1)]
    ov = overview(imgs)
    ov.save(d / "总览.png", optimize=True)
    print(f"✔ {len(imgs)} 张卡片（{zname if zname in S.SIZES else '自定义'} {W}×{H}，{sname}风格，正文字号{a.font_size}）→ {d}")
    for p in files:
        print(f"  {p.name}")
    print(f"  总览.png：所有卡片的缩略图，先看这张")
    if len(imgs) > 18:
        print(f"⚠ 一共 {len(imgs)} 张，小红书一篇最多 18 张：删掉一些内容、加 --font-size 小，或者用 --- 手动分页拆成两篇")
    dense = [k + 1 + bool(title and not a.no_cover) for k, p in enumerate(pages)
             if sum(1 for op in p if op[0] == "r") > (24 if a.font_size != "小" else 30)]
    if dense:
        print(f"⚠ 第 {'、'.join(map(str, dense))} 张字比较多，手机上看着累，可以删减或加 --- 拆开")
    if title and len(title) > 28 and not a.no_cover:
        print("⚠ 标题有点长，封面上字会变小；封面标题最好在 20 字以内")
    report_emoji()
    return 0


# ---------- 长图 ----------
def build_long(c, W, title, blocks, sub=None, tag=None, author=None, footer=None):
    from PIL import ImageDraw
    u, st = c.u, c.st
    pan = st["panel"] is not None
    x0 = (44 + 64) * u if pan else 96 * u
    x1 = W - x0
    cw = x1 - x0
    hx0 = 96 * u
    hcw = W - 2 * hx0
    align = "c" if st["deco"] == "rule" else "l"
    y = 170 * u if st["deco"] in ("rule", "tape") else 140 * u
    head_ops = []
    if title:
        if tag:
            head_ops.append(("tag", y))
            y += 88 * u
        rows, _ = title_rows(c, title, hcw, 96 * u, 62 * u, 5, align)
        for r in rows:
            head_ops.append(("row", r, y))
            y += r.h
        y += 24 * u
        head_ops.append(("bar", y))
        y += 14 * u + 44 * u
        if sub:
            for r in text_rows(c, runs(sub), 40 * u, hcw, 1.6, st["sub"], justify=False, align=align):
                head_ops.append(("row", r, y))
                y += r.h
            y += 20 * u
        if author:
            head_ops.append(("author", y))
            y += 60 * u
        y += 40 * u
    else:
        y = 110 * u
    ptop = y
    top = y + (70 * u if pan else 10 * u)
    laid = layout(c, blocks, cw, 2600 * u, False)
    page = paginate(laid, top, float("inf"))[0] if laid else []
    end = max(end_y(page), top)
    pbot = end + 50 * u
    fy = pbot + (80 * u if pan else 60 * u)
    ftxt = footer if footer is not None else ("— 完 —")
    H = int(fy + (90 * u if (ftxt or author) else 0) + 60 * u)
    img, d = canvas(c, W, H, deco=bool(title), deco_h=int(min(H, max(ptop, 900 * u))))
    for op in head_ops:
        if op[0] == "row":
            op[1].fn(img, d, hx0, op[2])
        elif op[0] == "tag":
            tw = font(c.sans_b, 34 * u).getlength(tag) + 34 * 1.1 * u
            pill(c, d, hx0 + (hcw - tw) / 2 if align == "c" else hx0, op[1], tag, 34 * u)
        elif op[0] == "bar":
            bw = 120 * u
            bx = hx0 + (hcw - bw) / 2 if align == "c" else hx0 + 4 * u
            d.rounded_rectangle([bx, op[1], bx + bw, op[1] + 14 * u], radius=7 * u, fill=st["accent"])
        elif op[0] == "author":
            f = font(c.reg, 32 * u)
            d.text((W / 2 if align == "c" else hx0, op[1] + 20 * u), author, font=f, fill=st["sub"], anchor="mm" if align == "c" else "lm")
    if pan:
        d.rounded_rectangle([44 * u, ptop, W - 44 * u, pbot], radius=40 * u, fill=st["panel"])
    draw_ops(img, d, page, x0, x1)
    d = ImageDraw.Draw(img)
    f = font(c.reg, 32 * u)
    line = " · ".join(x for x in (ftxt, author if not title else None) if x)
    if line:
        d.text((W / 2, fy + 20 * u), line, font=f, fill=st["sub"], anchor="mm")
    cuts = sorted({int(op[1]) for op in page if op[0] == "cut"} | {int(pbot + 10 * u)})
    return img, cuts, ptop


def cmd_long(a):
    title, blocks, f, stem = prep(a)
    sname, st = get_style(a.style)
    if not 600 <= a.width <= 2000:
        raise hk.UserError("--width 在 600～2000 之间，公众号、朋友圈用 1080 就行")
    if a.font_size not in S.FONT_SCALE:
        raise hk.UserError("--font-size 写 大、中、小")
    c = Ctx(a.width, st, S.FONT_SCALE[a.font_size], a.font_file)
    img, cuts, ptop = build_long(c, a.width, title, blocks, a.sub, a.tag, a.author, a.footer)
    base = f.parent if f else Path.cwd()
    out = hk.new_path(a.out or (base / f"{stem}_长图_{sname}.png"))
    W, H = img.size
    if a.slice:
        if a.slice < W * 0.8:
            raise hk.UserError(f"--slice 太小了，至少 {int(W * 0.8)}")
        d = out_dir(out.with_suffix(""))
        pieces, y0 = [], 0
        while y0 < H:
            if H - y0 <= a.slice:
                y1 = H
            else:
                ok = [y for y in cuts if y0 + a.slice * 0.4 < y <= y0 + a.slice]
                y1 = max(ok) if ok else y0 + a.slice
            pieces.append(img.crop((0, y0, W, y1)))
            y0 = y1
        files = [save_img(p, d / f"{k:02d}.png", a.jpg) for k, p in enumerate(pieces, 1)]
        print(f"✔ 长图 {W}×{H}，按段落切成 {len(files)} 张（每张不超过 {a.slice} 像素高）→ {d}")
        for p in files:
            print(f"  {p.name}  {Image_size(p)}")
    else:
        p = save_img(img, out, a.jpg)
        mb = p.stat().st_size / 1048576
        print(f"✔ 长图 {W}×{H}（{sname}风格）→ {p}（{mb:.1f} MB）")
        if mb > 10:
            print("⚠ 超过 10 MB，公众号可能传不上：加 --jpg 存成 JPG，或者 --slice 1800 切成几张")
        if H > 16000:
            print(f"⚠ 图很长（{H} 像素），有的平台会压缩得看不清：可以加 --slice 1800 切成几张，或者用 cards 出卡片")
    report_emoji()
    return 0


def Image_size(p):
    from PIL import Image
    with Image.open(p) as im:
        return f"{im.width}×{im.height}"


# ---------- 其他命令 ----------
def cmd_styles(a):
    from PIL import Image, ImageDraw
    print("风格（--style）：")
    for k, v in S.STYLES.items():
        print(f"  {k}　{v['desc']}")
    print("\n卡片尺寸（cards --size）：")
    for k, v in S.SIZES.items():
        print(f"  {k}　{v[0]}×{v[1]}　{v[2]}")
    print("  也可以写 1242x1660 这样的像素")
    print(f"\n长图（long）：宽 {S.LONG_WIDTH} 像素，公众号文章里、朋友圈、发给别人都合适；--width 改宽度")
    print("\n正文字号（--font-size）：大、中（默认）、小")
    if a.no_image:
        return 0
    blocks = parse(S.DEMO)
    title, blocks = doc_title(blocks)
    W, H = 621, 830
    thumbs = []
    for k, st in S.STYLES.items():
        c = Ctx(W, st, H=H)
        imgs, _ = build_cards(c, W, H, title, blocks, tag="干货", author="@你的名字")
        thumbs.append((k, imgs[0], imgs[2] if len(imgs) > 2 else imgs[-1]))
    tw, th, gap, lab = 300, 401, 20, 54
    cols = 4
    rows = (len(thumbs) + cols - 1) // cols
    sheet = Image.new("RGB", (cols * (tw * 2 + gap * 2) + gap, rows * (th + lab + gap) + gap), (236, 237, 240))
    d = ImageDraw.Draw(sheet)
    f = font(font_spec("sans", 1), 26)
    for i, (k, a1, a2) in enumerate(thumbs):
        x = gap + (i % cols) * (tw * 2 + gap * 2)
        y = gap + (i // cols) * (th + lab + gap)
        sheet.paste(a1.resize((tw, th), Image.LANCZOS), (x, y))
        sheet.paste(a2.resize((tw, th), Image.LANCZOS), (x + tw + 8, y))
        d.text((x, y + th + 12), k, font=f, fill=(40, 40, 40))
    out = hk.new_path(a.out or "风格预览.png")
    sheet.save(out, optimize=True)
    print(f"\n✔ 风格预览图 → {out}（每个风格两张：封面和正文页）")
    return 0


def cmd_demo(a):
    out = hk.new_path(a.out or "卡片示例.md")
    out.write_text(S.DEMO, encoding="utf-8")
    print(f"✔ 示例稿 → {out}")
    print("写法：# 标题（做封面）　## 小标题　- 列表　1. 编号　> 引用框　**重点**（变色加粗）　==荧光笔==　| 表格 |　![说明](图片.png)　--- 换下一张卡片")
    return 0


def doctor():
    ok = True
    print("长图·知识卡片 运行环境：")
    print(f"  Python {sys.version.split()[0]}")
    try:
        import PIL
        print(f"  图片处理 Pillow {PIL.__version__}")
    except Exception:  # noqa: BLE001
        print("  ✘ 没有 Pillow")
        return 1
    for fam in ("sans", "serif", "kai"):
        for b in (0, 1):
            r = _pick(S.FONTS[(fam, b)])
            nm = S.FAMILY_CN[fam] + ("粗" if b else "")
            if r:
                print(f"  字体 {nm}：{Path(r[0]).name}")
            elif fam == "sans":
                print(f"  ✘ 字体 {nm}：没找到，用 --font-file 指定中文字体")
                ok = False
            else:
                print(f"  字体 {nm}：没有，用黑体代替")
    print(f"  彩色表情：{'有' if emoji_font() else '没有，表情符号会空出来'}")
    try:
        import docx  # noqa: F401
        print("  读 Word：可以")
    except Exception:  # noqa: BLE001
        print("  读 Word：python-docx 没装，只能读 .md / .txt")
    print("本技能不联网、不用 Key。")
    print("结论：" + ("可以用。" if ok else "有问题，按上面的提示处理。"))
    return 0 if ok else 1


def common(p, long=False):
    p.add_argument("file", nargs="?")
    p.add_argument("--text")
    p.add_argument("--style", default="简约")
    p.add_argument("--font-size", default="中")
    p.add_argument("--title")
    p.add_argument("--sub")
    p.add_argument("--tag")
    p.add_argument("--author")
    p.add_argument("--out")
    p.add_argument("--font-file")
    p.add_argument("--jpg", action="store_true")


def main(argv=None):
    ap = argparse.ArgumentParser(description="长图·知识卡片：文字、Markdown、Word 排成小红书 / 公众号尺寸的卡片或长图")
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("cards", help="排成多张卡片（自动分页，第一张是封面）")
    common(p)
    p.add_argument("--size", default="小红书")
    p.add_argument("--no-cover", action="store_true")
    p = sub.add_parser("long", help="排成一张长图")
    common(p)
    p.add_argument("--width", type=int, default=S.LONG_WIDTH)
    p.add_argument("--footer")
    p.add_argument("--slice", type=int, default=0)
    p = sub.add_parser("styles", help="风格、尺寸一览，出一张预览图")
    p.add_argument("--out")
    p.add_argument("--no-image", action="store_true")
    p = sub.add_parser("demo", help="出一份示例稿，看看怎么写")
    p.add_argument("--out")
    hk.add_parsers(sub)
    hk.cmd_doctor = doctor
    return hk.run(ap, {"cards": cmd_cards, "long": cmd_long, "styles": cmd_styles, "demo": cmd_demo}, argv)


if __name__ == "__main__":
    raise SystemExit(main())
