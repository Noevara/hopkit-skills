"""菜单、价目表画成图：店名、分类、品名、虚线、价格，多栏排版，字多时自动缩小，放不下就分页。"""
from __future__ import annotations

import io
import os

from PIL import Image, ImageDraw, ImageFont

import hk_route as hk

WIN = os.environ.get("WINDIR", r"C:\Windows") + "\\Fonts\\"
FONTS = {
    "title": [("/System/Library/Fonts/Supplemental/Songti.ttc", 1), (WIN + "STZHONGS.TTF", 0), (WIN + "msyhbd.ttc", 0),
              (WIN + "simhei.ttf", 0), ("/usr/share/fonts/opentype/noto/NotoSerifCJK-Bold.ttc", 2),
              ("/usr/share/fonts/noto-cjk/NotoSerifCJK-Bold.ttc", 2), ("/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc", 2)],
    "sans": [("/System/Library/Fonts/Hiragino Sans GB.ttc", 0), ("/System/Library/Fonts/STHeiti Light.ttc", 1),
             (WIN + "msyh.ttc", 0), (WIN + "simhei.ttf", 0), ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", 2),
             ("/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc", 2), ("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", 0)],
    "bold": [("/System/Library/Fonts/Hiragino Sans GB.ttc", 2), ("/System/Library/Fonts/STHeiti Medium.ttc", 1),
             (WIN + "msyhbd.ttc", 0), (WIN + "simhei.ttf", 0), ("/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc", 2),
             ("/usr/share/fonts/noto-cjk/NotoSansCJK-Bold.ttc", 2), ("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", 0)],
}
STYLES = {
    "简约白": {"bg": "#FFFFFF", "bg2": "#FFFFFF", "title": "#1F1F1F", "text": "#262626", "sub": "#7A7A7A", "accent": "#C8102E",
            "price": "#1F1F1F", "line": "#D9D9D9", "badge_text": "#FFFFFF"},
    "中国红": {"bg": "#FFF9F2", "bg2": "#FBEFE2", "title": "#B3121B", "text": "#2B2B2B", "sub": "#7D6B5D", "accent": "#B3121B",
            "price": "#B3121B", "line": "#E8D5C4", "badge_text": "#FFFFFF"},
    "黑板": {"bg": "#2F3E36", "bg2": "#24312A", "title": "#F4EBD0", "text": "#F3F1E7", "sub": "#BFC8BE", "accent": "#F4D35E",
           "price": "#F4D35E", "line": "#5C6E63", "badge_text": "#2F3E36"},
    "牛皮纸": {"bg": "#EBDDC0", "bg2": "#DFCBA5", "title": "#4A2E17", "text": "#3B2A1A", "sub": "#7A5F45", "accent": "#8B2E16",
            "price": "#8B2E16", "line": "#C4AA82", "badge_text": "#FFF4E0"},
    "清新绿": {"bg": "#F5FAF5", "bg2": "#E7F2E9", "title": "#1F5F3F", "text": "#263A2E", "sub": "#617767", "accent": "#2E7D4F",
            "price": "#1F5F3F", "line": "#C9DDCD", "badge_text": "#FFFFFF"},
    "奶茶粉": {"bg": "#FFF6F1", "bg2": "#FCE6DC", "title": "#9C4A3C", "text": "#4A322B", "sub": "#9A7B70", "accent": "#D9776A",
            "price": "#C0533F", "line": "#F0D2C6", "badge_text": "#FFFFFF"},
    "黑金": {"bg": "#161616", "bg2": "#0C0C0C", "title": "#D9B566", "text": "#EDEDED", "sub": "#A6A6A6", "accent": "#D4AF37",
           "price": "#D9B566", "line": "#3A3A3A", "badge_text": "#161616"},
}
SIZES = {"手机": (1080, 0, 200), "A5": (1748, 2480, 300), "A4": (2480, 3508, 300), "A3": (3508, 4961, 300)}
HOT = {"辣", "微辣", "中辣", "特辣", "麻辣"}
GREY = {"售罄", "停售", "暂停"}
_cache = {}
MIN_S = .72


def font_path(kind, custom=None):
    if custom:
        if not os.path.exists(custom):
            raise hk.UserError(f"字体文件不存在：{custom}")
        return custom, 0
    for p, i in FONTS[kind] + FONTS["sans"]:
        if os.path.exists(p):
            return p, i
    raise hk.UserError("电脑上没找到中文字体，用 --font 指定一个 .ttf / .ttc / .otf 字体文件")


def F(kind, size, custom=None):
    key = (kind, max(8, int(size)), custom)
    if key not in _cache:
        p, i = font_path(kind, custom)
        _cache[key] = ImageFont.truetype(p, key[1], index=i)
    return _cache[key]


def wrap(font, s, width):
    out, line = [], ""
    for ch in s:
        if line and font.getlength(line + ch) > width and ch not in "，。、；：！？）),.;:!?":
            out.append(line)
            line = ch
        else:
            line += ch
    return out + [line] if line or not out else out


class Row:
    def __init__(self, kind, cat, item=None, cont=False):
        self.kind, self.cat, self.item, self.cont = kind, cat, item, cont
        self.h = self.h_first = 0


class Painter:
    def __init__(self, style, custom_font=None, yuan=True):
        self.st, self.cf, self.yuan = STYLES[style], custom_font, yuan

    def f(self, kind, size):
        return F(kind if not self.cf else "sans", size, self.cf)

    def price_cols(self, cat, u):
        """每个价格列的宽度"""
        fb, fs, fl = self.f("bold", 34 * u), self.f("sans", 22 * u), self.f("sans", 24 * u)
        ws = []
        n = max(1, len(cat["specs"]))
        for j in range(n):
            w = fl.getlength(cat["specs"][j]) if cat["specs"] else 0
            for it in cat["items"]:
                p = it["prices"][j] if j < len(it["prices"]) else ""
                unit = ("/" + it["unit"]) if it["unit"] and n == 1 and p and (p[-1].isdigit() or p.endswith("起")) else ""
                w = max(w, fb.getlength(p) + (fs.getlength(unit) + 4 * u if unit else 0))
            ws.append(w)
        return ws

    def rows(self, cats, u, colw):
        out = []
        for cat in cats:
            cat["_pw"] = self.price_cols(cat, u)
            pw = sum(cat["_pw"]) + 30 * u * (len(cat["_pw"]) - 1)
            cat["_name_w"] = colw - pw - 26 * u
            if cat["name"] or cat["specs"]:
                r = Row("cat", cat)
                r.h_first = 46 * u * 1.35 + 18 * u
                r.h = r.h_first + 30 * u
                out.append(r)
            for it in cat["items"]:
                r = Row("item", cat, it)
                fn, fd = self.f("sans", 34 * u), self.f("sans", 24 * u)
                bw = self.badges_w(it, u)
                nw = max(cat["_name_w"] * .45, cat["_name_w"] - bw - 10 * u)
                it["_lines"] = wrap(fn, it["name"], nw)
                it["_desc"] = wrap(fd, it["desc"], cat["_name_w"]) if it["desc"] else []
                r.h = r.h_first = 34 * u * 1.5 * len(it["_lines"]) + 24 * u * 1.45 * len(it["_desc"]) + 14 * u
                out.append(r)
        return out

    def badges_w(self, it, u):
        fb = self.f("bold", 20 * u)
        return sum(fb.getlength(t) + 16 * u + 8 * u for t in it["tags"])

    def cont_row(self, cat, u):
        r = Row("cat", cat, cont=True)
        r.h = r.h_first = 46 * u * 1.35 + 18 * u
        return r

    def draw_row(self, d, r, x, y, colw, u, first):
        st = self.st
        if r.kind == "cat":
            cat = r.cat
            if not first:
                y += 30 * u
            fh = self.f("bold", 46 * u)
            base = y + 46 * u * 1.08
            name = cat["name"] + ("（续）" if r.cont and cat["name"] else "")
            d.text((x, base), name, font=fh, fill=st["accent"], anchor="ls")
            if cat["specs"]:
                fl = self.f("sans", 24 * u)
                px = x + colw
                for j in range(len(cat["_pw"]) - 1, -1, -1):
                    d.text((px - cat["_pw"][j] / 2, base), cat["specs"][j], font=fl, fill=st["sub"], anchor="ms")
                    px -= cat["_pw"][j] + 30 * u
            ly = y + 46 * u * 1.35 + 4 * u
            d.line([(x, ly), (x + colw, ly)], fill=st["accent"], width=max(1, int(2.2 * u)))
            return
        it, cat = r.item, r.cat
        grey = any(t in GREY for t in it["tags"])
        col = st["sub"] if grey else st["text"]
        fn = self.f("sans", 34 * u)
        lh = 34 * u * 1.5
        base = y
        for i, ln in enumerate(it["_lines"]):
            base = y + lh * i + 34 * u * 1.1
            d.text((x, base), ln, font=fn, fill=col, anchor="ls")
        bx = x + fn.getlength(it["_lines"][-1]) + 10 * u
        fb = self.f("bold", 20 * u)
        for t in it["tags"]:
            tw = fb.getlength(t) + 16 * u
            fill = "#9E9E9E" if t in GREY else "#D62D20" if t in HOT else st["accent"]
            d.rounded_rectangle([bx, base - 27 * u, bx + tw, base + 3 * u], radius=6 * u, fill=fill)
            d.text((bx + tw / 2, base - 5 * u), t, font=fb, fill=st["badge_text"] if t not in HOT | GREY else "#FFFFFF",
                   anchor="ms")
            bx += tw + 8 * u
        px = x + colw
        fp, fs = self.f("bold", 34 * u), self.f("sans", 22 * u)
        n = len(cat["_pw"])
        starts = []
        for j in range(n - 1, -1, -1):
            p = it["prices"][j] if j < len(it["prices"]) else ""
            w = cat["_pw"][j]
            if p:
                unit = ("/" + it["unit"]) if it["unit"] and n == 1 and (p[-1].isdigit() or p.endswith("起")) else ""
                tw = fp.getlength(p) + (fs.getlength(unit) + 4 * u if unit else 0)
                sx = px - tw if n == 1 else px - w / 2 - tw / 2
                d.text((sx, base), p, font=fp, fill=st["sub"] if grey else st["price"], anchor="ls")
                if unit:
                    d.text((sx + fp.getlength(p) + 4 * u, base), unit, font=fs, fill=st["sub"], anchor="ls")
                starts.append(sx)
            px -= w + 30 * u
        lead_end = (min(starts) if starts else x + colw) - 12 * u
        lx = bx + 6 * u
        step, rad = 11 * u, max(1, 1.6 * u)
        while lx < lead_end:
            d.ellipse([lx - rad, base - 8 * u - rad, lx + rad, base - 8 * u + rad], fill=st["line"])
            lx += step
        fd = self.f("sans", 24 * u)
        dy = y + lh * len(it["_lines"])
        for ln in it["_desc"]:
            d.text((x, dy + 24 * u * 1.05), ln, font=fd, fill=st["sub"], anchor="ls")
            dy += 24 * u * 1.45


def flow(rows, colh, painter, u):
    """按列往下排，排满换下一列。返回 [[行…], …] 每个元素是一列"""
    cols, h = [[]], 0
    for i, r in enumerate(rows):
        first = not cols[-1]
        need = r.h_first if first else r.h
        if r.kind == "cat" and i + 1 < len(rows):
            need += rows[i + 1].h_first
        if not first and h + need > colh:
            cols.append([])
            h = 0
            if r.kind == "item" and (r.cat["name"] or r.cat["specs"]):
                c = painter.cont_row(r.cat, u)
                cols[-1].append(c)
                h += c.h_first
            first = not cols[-1]
        cols[-1].append(r)
        h += r.h_first if first else r.h
    return cols


def col_h(col):
    return sum(r.h_first if i == 0 else r.h for i, r in enumerate(col))


def gradient(w, h, c1, c2):
    if c1 == c2:
        return Image.new("RGB", (w, h), c1)
    mask = Image.linear_gradient("L").resize((w, h))
    return Image.composite(Image.new("RGB", (w, h), c2), Image.new("RGB", (w, h), c1), mask)


def head_h(info, u):
    h = 0
    if info.get("logo"):
        h += 170 * u
    if info.get("name"):
        h += 104 * u * 1.3
    if info.get("sub"):
        h += 32 * u * 1.6
    return h + (50 * u if h else 0)


def foot_h(info, u):
    return (len(info.get("foot") or []) * 26 * u * 1.6 + 36 * u) if info.get("foot") else 0


def draw_frame_head_foot(img, info, painter, u, W, H, m):
    st = painter.st
    d = ImageDraw.Draw(img)
    fm = 30 * u
    d.rectangle([fm, fm, W - fm, H - fm], outline=st["accent"], width=max(2, int(2.5 * u)))
    d.rectangle([fm + 10 * u, fm + 10 * u, W - fm - 10 * u, H - fm - 10 * u], outline=st["line"], width=max(1, int(1 * u)))
    y = m
    if info.get("logo"):
        lg = Image.open(info["logo"]).convert("RGBA")
        lh = int(150 * u)
        lg = lg.resize((max(1, int(lg.width * lh / lg.height)), lh))
        img.paste(lg, (int((W - lg.width) / 2), int(y)), lg)
        y += 170 * u
    if info.get("name"):
        ft = painter.f("title", 104 * u)
        name = info["name"]
        sp = 14 * u if len(name) <= 8 else 0
        tw = ft.getlength(name) + sp * (len(name) - 1)
        x = (W - tw) / 2
        for ch in name:
            d.text((x, y + 104 * u * 1.05), ch, font=ft, fill=st["title"], anchor="ls")
            x += ft.getlength(ch) + sp
        y += 104 * u * 1.3
    if info.get("sub"):
        d.text((W / 2, y + 32 * u * 1.15), info["sub"], font=painter.f("sans", 32 * u), fill=st["sub"], anchor="ms")
        y += 32 * u * 1.6
    if info.get("name") or info.get("sub") or info.get("logo"):
        cy = y + 22 * u
        d.line([(W / 2 - 120 * u, cy), (W / 2 + 120 * u, cy)], fill=st["accent"], width=max(1, int(2 * u)))
        r = 7 * u
        d.polygon([(W / 2, cy - r), (W / 2 + r, cy), (W / 2, cy + r), (W / 2 - r, cy)], fill=st["accent"])
    if info.get("foot"):
        ff = painter.f("sans", 26 * u)
        lines = info["foot"]
        fy = H - m - len(lines) * 26 * u * 1.6
        d.line([(m, fy - 14 * u), (W - m, fy - 14 * u)], fill=st["line"], width=max(1, int(1.2 * u)))
        for ln in lines:
            d.text((W / 2, fy + 26 * u * 1.15), ln, font=ff, fill=st["sub"], anchor="ms")
            fy += 26 * u * 1.6
    return d


def render(cats, info, size, style, ncols=None, landscape=False, custom_font=None, yuan=True):
    painter = Painter(style, custom_font, yuan)
    W, H, dpi = SIZES[size]
    if landscape and H:
        W, H = H, W
    u = (W if H == 0 else min(W, H)) / 1000
    m = 80 * u
    gap = 60 * u
    top = m + head_h(info, u)
    if H == 0:
        colw = W - 2 * m
        rows = painter.rows(cats, u, colw)
        body = col_h(rows)
        H = int(top + body + foot_h(info, u) + m + 30 * u)
        H = max(H, int(W * 16 / 9 * .6))
        img = gradient(W, H, painter.st["bg"], painter.st["bg2"])
        d = draw_frame_head_foot(img, info, painter, u, W, H, m)
        y = top
        for i, r in enumerate(rows):
            painter.draw_row(d, r, m, y, colw, u, i == 0)
            y += r.h_first if i == 0 else r.h
        return [img], dpi, 1, 1.0
    avail = H - top - foot_h(info, u) - m
    bu = dpi / 72 * 14 / 34 * (1.15 if size == "A3" else 1)

    def fit(nc):
        cw = (W - 2 * m - (nc - 1) * gap) / nc
        s = 1.5
        while s >= MIN_S:
            rows = painter.rows(cats, bu * s, cw)
            if any(len(r.item["_lines"]) > 2 for r in rows if r.kind == "item"):
                s *= .95
                continue
            if len(flow(rows, avail, painter, bu * s)) <= nc:
                return s, cw, rows
            s *= .95
        return None, cw, None
    max_c = 4 if W > H else 3
    tries = [ncols] if ncols else [c for c in range(1, max_c + 1) if (W - 2 * m - (c - 1) * gap) / c > 4.5 / 2.54 * dpi]
    best = None
    for nc in tries:
        s, cw, rows = fit(nc)
        if s and (not best or s > best[0] * 1.08):
            best = (s, nc, cw, rows)
        if best and best[0] >= 1:
            break
    if best:
        s, ncols, colw, rows = best
        su = bu * s
        lo, hi = max(r.h_first for r in rows), avail
        for _ in range(18):
            mid = (lo + hi) / 2
            if len(flow(rows, mid, painter, su)) <= ncols:
                hi = mid
            else:
                lo = mid
        pages = [flow(rows, hi, painter, su)]
    else:
        ncols = ncols or max(tries)
        colw = (W - 2 * m - (ncols - 1) * gap) / ncols
        s = MIN_S
        su = bu * s
        rows = painter.rows(cats, su, colw)
        cols = flow(rows, avail, painter, su)
        pages = [cols[i:i + ncols] for i in range(0, len(cols), ncols)]
    imgs = []
    for cols in pages:
        img = gradient(W, H, painter.st["bg"], painter.st["bg2"])
        d = draw_frame_head_foot(img, info, painter, u, W, H, m)
        body = max(col_h(c) for c in cols)
        y0 = top + (max(0, (avail - body) / 2) if len(pages) == 1 else 0)
        for k, col in enumerate(cols):
            x = m + k * (colw + gap)
            y = y0
            for i, r in enumerate(col):
                painter.draw_row(d, r, x, y, colw, su, i == 0)
                y += r.h_first if i == 0 else r.h
            if k:
                d.line([(x - gap / 2, y0), (x - gap / 2, y0 + body)], fill=painter.st["line"], width=max(1, int(1.2 * u)))
        imgs.append(img)
    return imgs, dpi, ncols, s


def pdf(images, path, dpi):
    """一张一页写 PDF（JPEG）"""
    offs, kids, n = {}, [], 3
    with open(path, "wb") as f:
        f.write(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")

        def obj(i, body, stream=None):
            offs[i] = f.tell()
            f.write(f"{i} 0 obj\n".encode() + body)
            if stream is not None:
                f.write(b"\nstream\n" + stream + b"\nendstream")
            f.write(b"\nendobj\n")
        for img in images:
            buf = io.BytesIO()
            img.save(buf, "JPEG", quality=92, dpi=(dpi, dpi))
            jpg = buf.getvalue()
            w, h = img.size
            pw, ph = w / dpi * 72, h / dpi * 72
            im_id, ct_id, pg_id = n, n + 1, n + 2
            n += 3
            obj(im_id, f"<< /Type /XObject /Subtype /Image /Width {w} /Height {h} /ColorSpace /DeviceRGB "
                       f"/BitsPerComponent 8 /Filter /DCTDecode /Length {len(jpg)} >>".encode(), jpg)
            ct = f"q {pw:.2f} 0 0 {ph:.2f} 0 0 cm /Im0 Do Q".encode()
            obj(ct_id, f"<< /Length {len(ct)} >>".encode(), ct)
            obj(pg_id, f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {pw:.2f} {ph:.2f}] "
                       f"/Resources << /XObject << /Im0 {im_id} 0 R >> >> /Contents {ct_id} 0 R >>".encode())
            kids.append(pg_id)
        obj(2, f"<< /Type /Pages /Kids [{' '.join(f'{k} 0 R' for k in kids)}] /Count {len(kids)} >>".encode())
        obj(1, b"<< /Type /Catalog /Pages 2 0 R >>")
        x = f.tell()
        f.write(f"xref\n0 {n}\n0000000000 65535 f \n".encode())
        for i in range(1, n):
            f.write(f"{offs[i]:010d} 00000 n \n".encode())
        f.write(f"trailer\n<< /Size {n} /Root 1 0 R >>\nstartxref\n{x}\n%%EOF\n".encode())
    return len(kids)
