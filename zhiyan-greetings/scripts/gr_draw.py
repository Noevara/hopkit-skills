"""贺卡画成图：背景、边框、标题、称呼、正文、落款，字多时自动缩小。"""
from __future__ import annotations

import os

from PIL import Image, ImageDraw, ImageFont

import hk_route as hk

WIN = os.environ.get("WINDIR", r"C:\Windows") + "\\Fonts\\"
FONTS = {
    "serif": [("/System/Library/Fonts/Supplemental/Songti.ttc", 6), (WIN + "simsun.ttc", 0), (WIN + "STSONG.TTF", 0),
              ("/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc", 2),
              ("/usr/share/fonts/noto-cjk/NotoSerifCJK-Regular.ttc", 2)],
    "title": [("/System/Library/Fonts/Supplemental/Songti.ttc", 1), (WIN + "STZHONGS.TTF", 0), (WIN + "simhei.ttf", 0),
              ("/usr/share/fonts/opentype/noto/NotoSerifCJK-Bold.ttc", 2),
              ("/usr/share/fonts/noto-cjk/NotoSerifCJK-Bold.ttc", 2),
              ("/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc", 2)],
    "sans": [("/System/Library/Fonts/STHeiti Medium.ttc", 1), ("/System/Library/Fonts/Hiragino Sans GB.ttc", 0),
             (WIN + "msyh.ttc", 0), (WIN + "simhei.ttf", 0),
             ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", 2),
             ("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", 0)],
}
STYLES = {
    "红金": {"bg": "#C0161F", "bg2": "#8E0E15", "accent": "#F2D18B", "title": "#F6DFA4", "text": "#F8E7BE", "sub": "#E9C98A"},
    "白金": {"bg": "#FBF7EF", "bg2": "#F3EBDB", "accent": "#B8913A", "title": "#9C2F2F", "text": "#3A2E22", "sub": "#7A6A55"},
    "中国红": {"bg": "#FFFFFF", "bg2": "#FFF6F4", "accent": "#B3121B", "title": "#B3121B", "text": "#2B2B2B", "sub": "#666666"},
    "商务蓝": {"bg": "#FFFFFF", "bg2": "#F2F6FB", "accent": "#1F4E79", "title": "#1F4E79", "text": "#262626", "sub": "#595959"},
    "森林绿": {"bg": "#F6FAF6", "bg2": "#E6F0E8", "accent": "#1F5F3F", "title": "#1F5F3F", "text": "#262626", "sub": "#55655B"},
    "粉色": {"bg": "#FFF4F6", "bg2": "#FFE3E9", "accent": "#D94F70", "title": "#C23B5C", "text": "#3B2A2F", "sub": "#8A6670"},
    "月白": {"bg": "#F4F1EA", "bg2": "#E4E0D6", "accent": "#8C7A55", "title": "#3E4A61", "text": "#2E2E2E", "sub": "#6B6B6B"},
    "简约": {"bg": "#FFFFFF", "bg2": "#FFFFFF", "accent": "#262626", "title": "#262626", "text": "#262626", "sub": "#666666"},
}
SIZES = {"手机": (1080, 1920, 200), "方形": (1440, 1440, 240), "明信片": (1748, 1240, 300), "A5": (1748, 2480, 300)}
NO_HEAD = set("，。、；：！？）」』》,.;:!?)")
_cache = {}


def font_path(kind, custom=None):
    if custom:
        if not os.path.exists(custom):
            raise hk.UserError(f"字体文件不存在：{custom}")
        return custom, 0
    for p, i in FONTS[kind]:
        if os.path.exists(p):
            return p, i
    for p, i in FONTS["serif"] + FONTS["sans"]:
        if os.path.exists(p):
            return p, i
    raise hk.UserError("电脑上没找到中文字体，用 --font 指定一个 .ttf / .ttc / .otf 字体文件")


def F(kind, size, custom=None):
    key = (kind, int(size), custom)
    if key not in _cache:
        p, i = font_path(kind, custom)
        _cache[key] = ImageFont.truetype(p, int(size), index=i)
    return _cache[key]


def wrap(font, s, width, spacing=0):
    out = []
    for para in s.split("\n"):
        line = ""
        for ch in para:
            if line and font.getlength(line + ch) + spacing * len(line) > width and ch not in NO_HEAD:
                out.append(line)
                line = ch
            else:
                line += ch
        out.append(line)
    return out


class Block:
    """一段：kind text / guest / gap / rule"""

    def __init__(self, kind, text="", font="serif", size=40, color="text", align="center", after=0, spacing=0,
                 indent=False, line=1.6):
        self.kind, self.text, self.font, self.size, self.color = kind, text, font, size, color
        self.align, self.after, self.spacing, self.indent, self.line = align, after, spacing, indent, line


def gradient(w, h, c1, c2):
    if c1 == c2:
        return Image.new("RGB", (w, h), c1)
    top = Image.new("RGB", (w, h), c1)
    bot = Image.new("RGB", (w, h), c2)
    mask = Image.linear_gradient("L").resize((w, h))
    return Image.composite(bot, top, mask)


def frame(d, w, h, u, col):
    m = 42 * u
    d.rectangle([m, m, w - m, h - m], outline=col, width=max(2, int(3 * u)))
    m2 = m + 14 * u
    d.rectangle([m2, m2, w - m2, h - m2], outline=col, width=max(1, int(1.2 * u)))
    r = 11 * u
    for x, y in ((m, m), (w - m, m), (m, h - m), (w - m, h - m)):
        d.polygon([(x, y - r), (x + r, y), (x, y + r), (x - r, y)], fill=col)


def render(blocks, size, style, custom_font=None):
    W, H, _ = SIZES[size]
    st = STYLES[style]
    u = W / 1000
    img = gradient(W, H, st["bg"], st["bg2"])
    d = ImageDraw.Draw(img)
    frame(d, W, H, u, st["accent"])
    left, right = 120 * u, W - 120 * u
    avail_h = H - 2 * 150 * u
    scale = 1.0
    for _ in range(14):
        lay, tot = layout(blocks, u * scale, right - left, custom_font)
        if tot <= avail_h:
            break
        scale *= .93
    while scale < 1.4 and tot < avail_h * .78:
        lay2, tot2 = layout(blocks, u * scale * 1.06, right - left, custom_font)
        if tot2 > avail_h * .85 or any(len(l2) > len(l1) for (_, l1, _, _), (_, l2, _, _) in zip(lay, lay2)):
            break
        scale, lay, tot = scale * 1.06, lay2, tot2
    y = 150 * u + max(0, (avail_h - tot) / 2)
    for b, lines, fnt, lh in lay:
        col = st.get(b.color, b.color)
        if b.kind == "gap":
            y += lh
            continue
        if b.kind == "rule":
            cx = W / 2
            d.line([(cx - 90 * u, y + lh / 2), (cx + 90 * u, y + lh / 2)], fill=st["accent"], width=max(1, int(2 * u)))
            r = 6 * u
            d.polygon([(cx, y + lh / 2 - r), (cx + r, y + lh / 2), (cx, y + lh / 2 + r), (cx - r, y + lh / 2)], fill=st["accent"])
            y += lh
            continue
        sp = b.spacing * u * scale
        for ln in lines:
            tw = fnt.getlength(ln) + sp * max(0, len(ln) - 1)
            x = left if b.align == "left" else right - tw if b.align == "right" else (left + right - tw) / 2
            if b.kind == "guest":
                pre, name, post = b.text
                gw = fnt.getlength(pre + post) + max(fnt.getlength(name), fnt.size * 4)
                x0 = left if b.align == "left" else (left + right - gw) / 2
                d.text((x0, y), pre, font=fnt, fill=st["sub"])
                nx = x0 + fnt.getlength(pre)
                nw = max(fnt.getlength(name), fnt.size * 4)
                d.text((nx + (nw - fnt.getlength(name)) / 2, y), name, font=fnt, fill=col)
                d.line([(nx, y + fnt.size * 1.25), (nx + nw, y + fnt.size * 1.25)], fill=st["accent"], width=max(1, int(1.5 * u)))
                d.text((nx + nw, y), post, font=fnt, fill=st["sub"])
            elif sp:
                for ch in ln:
                    d.text((x, y), ch, font=fnt, fill=col)
                    x += fnt.getlength(ch) + sp
            else:
                d.text((x, y), ln, font=fnt, fill=col)
            y += lh
        y += b.after * u * scale
    return img


def layout(blocks, u, width, custom_font):
    out, tot = [], 0
    for b in blocks:
        if b.kind == "gap":
            out.append((b, [], None, b.size * u))
            tot += b.size * u
            continue
        if b.kind == "rule":
            out.append((b, [], None, 30 * u))
            tot += 30 * u
            continue
        fnt = F(b.font, b.size * u, custom_font if b.font != "title" else custom_font)
        if b.kind == "guest":
            lines = [""]
        else:
            txt = b.text
            if b.indent:
                txt = "\n".join("　　" + p.lstrip("　 ") if p.strip() else p for p in txt.split("\n"))
            lines = wrap(fnt, txt, width, b.spacing * u)
        lh = b.size * u * b.line
        out.append((b, lines, fnt, lh))
        tot += lh * len(lines) + b.after * u
    return out, tot


def pdf(pages, path, size):
    """一张一页写 PDF：每页是 JPEG，边写边释放，几百张也不占内存"""
    W, H, dpi = SIZES[size]
    pw, ph = W / dpi * 72, H / dpi * 72
    offs, kids = {}, []
    n = 3
    with open(path, "wb") as f:
        f.write(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")

        def obj(i, body, stream=None):
            offs[i] = f.tell()
            f.write(f"{i} 0 obj\n".encode() + body)
            if stream is not None:
                f.write(b"\nstream\n" + stream + b"\nendstream")
            f.write(b"\nendobj\n")
        for jpg in pages:
            im_id, ct_id, pg_id = n, n + 1, n + 2
            n += 3
            w, h = SIZES[size][:2]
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
