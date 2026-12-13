"""电子名片·名片设计：姓名、职务、电话写进来，出几种样式的名片——
带出血的印刷文件（PDF + PNG，90×54 等尺寸）、手机上发的电子名片图、扫码存进通讯录的二维码（vCard）；
按名单批量出、A4 拼版自己打印；核对手机号位数、座机区号、邮箱写错、字太小、颜色看不清、二维码太密。
不联网、不要 Key、免费。"""
from __future__ import annotations

import argparse
import csv
import os
import re
import sys
from pathlib import Path

import card_rules as R
import hk_route as hk

WIN = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts") + os.sep
FONTS = {
    "bold": [("/System/Library/Fonts/Hiragino Sans GB.ttc", 2), ("/System/Library/Fonts/STHeiti Medium.ttc", 1),
             (WIN + "msyhbd.ttc", 0), (WIN + "msyhbd.ttf", 0), (WIN + "simhei.ttf", 0),
             ("/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc", 2), ("/usr/share/fonts/noto-cjk/NotoSansCJK-Bold.ttc", 2),
             ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", 2), ("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", 0)],
    "regular": [("/System/Library/Fonts/Hiragino Sans GB.ttc", 0), ("/System/Library/Fonts/STHeiti Light.ttc", 1),
                (WIN + "msyh.ttc", 0), (WIN + "msyh.ttf", 0), (WIN + "simhei.ttf", 0),
                ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", 2),
                ("/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc", 2), ("/usr/share/fonts/truetype/wqy/wqy-microhei.ttc", 0)],
    "serif": [("/System/Library/Fonts/Supplemental/Songti.ttc", 1), (WIN + "simsun.ttc", 0), (WIN + "STSONG.TTF", 0),
              ("/usr/share/fonts/opentype/noto/NotoSerifCJK-Bold.ttc", 2), ("/usr/share/fonts/noto-cjk/NotoSerifCJK-Bold.ttc", 2)],
}
_cache = {}
CUSTOM = {}


def font_path(kind):
    if CUSTOM.get(kind):
        return CUSTOM[kind]
    for p, i in FONTS[kind] + FONTS["bold"] + FONTS["regular"]:
        if os.path.exists(p):
            return p, i
    raise hk.UserError("电脑上没找到中文字体，用 --font 指定一个 .ttf / .ttc / .otf 字体文件")


def set_font(path):
    if not path:
        return
    f = Path(path).expanduser()
    if not f.exists():
        raise hk.UserError(f"字体文件不存在：{f}")
    for k in FONTS:
        CUSTOM[k] = (str(f), 0)


def F(kind, px):
    from PIL import ImageFont
    key = (kind, max(6, int(round(px))))
    if key not in _cache:
        p, i = font_path(kind)
        _cache[key] = ImageFont.truetype(p, key[1], index=i)
    return _cache[key]


def rgb(h):
    h = h.strip().lstrip("#")
    if len(h) == 3:
        h = "".join(c * 2 for c in h)
    if not re.fullmatch(r"[0-9a-fA-F]{6}", h):
        raise hk.UserError(f"颜色写成 #1E4AA0 这样，或者写颜色名：{'、'.join(R.COLORS)}")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def color_of(s):
    if not s:
        return rgb(R.COLORS["商务蓝"])
    return rgb(R.COLORS.get(s, s))


def mix(a, b, k):
    return tuple(int(a[i] + (b[i] - a[i]) * k) for i in range(3))


def lum(c):
    def ch(v):
        v /= 255
        return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4
    r, g, b = (ch(x) for x in c)
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def contrast(a, b):
    la, lb = sorted((lum(a), lum(b)), reverse=True)
    return (la + 0.05) / (lb + 0.05)


# ---------- 号码、邮箱 ----------
def to_half(s):
    out = []
    for ch in s or "":
        o = ord(ch)
        if 0xFF01 <= o <= 0xFF5E:
            ch = chr(o - 0xFEE0)
        elif ch == "　":
            ch = " "
        out.append(ch)
    return "".join(out)


def fmt_mobile(raw, issues, who=""):
    """手机号：返回显示用的写法（138 0013 8000）、存通讯录用的写法"""
    s = to_half(raw).strip()
    if s != raw.strip():
        issues.append(("△", f"{who}手机号里有全角数字或符号，已改成半角"))
    intl = s.startswith("+") and not s.startswith("+86")
    d = re.sub(r"\D", "", s)
    if intl:
        if not 6 <= len(d) <= 15:
            issues.append(("×", f"{who}手机号 {raw} 位数不对"))
        return s, "+" + d
    if d.startswith("86") and len(d) == 13:
        d = d[2:]
    if len(d) != 11:
        more = "多" if len(d) > 11 else "少"
        issues.append(("×", f"{who}手机号 {raw} 是 {len(d)} 位，{more}了 {abs(len(d) - 11)} 位（大陆手机号 11 位）"))
        return s, d
    if not re.fullmatch(r"1[3-9]\d{9}", d):
        issues.append(("×", f"{who}手机号 {raw} 开头不对（大陆手机号是 13～19 开头）"))
    return f"{d[:3]} {d[3:7]} {d[7:]}", d


def fmt_tel(raw, issues, who=""):
    """座机、400 电话"""
    s = to_half(raw).strip()
    ext = ""
    m = re.search(r"(?:转|ext\.?|-?分机)\s*(\d{1,6})$", s, re.I)
    if m:
        ext, s = m.group(1), s[:m.start()]
    d = re.sub(r"\D", "", s)
    if s.startswith("+") and not s.startswith("+86"):
        return to_half(raw).strip(), "+" + d
    if d.startswith("86") and len(d) >= 11:
        d = d[2:]
    if d[:3] in ("400", "800"):
        if len(d) != 10:
            issues.append(("×", f"{who}电话 {raw}：400 / 800 号码一共 10 位，这里是 {len(d)} 位"))
            return s, d
        show = f"{d[:3]}-{d[3:6]}-{d[6:]}"
    elif d.startswith("1") and len(d) == 11:
        return fmt_mobile(raw, issues, who)
    elif d.startswith("0"):
        area = d[:3] if d[:3] in R.AREA3 else d[:4]
        local = d[len(area):]
        if d[:2] in ("01", "02") and d[:3] not in R.AREA3:
            issues.append(("△", f"{who}电话 {raw}：区号 {d[:3]} 不像国内区号，核对一下"))
        if len(area) == 3 and len(local) != 8:
            issues.append(("×", f"{who}电话 {raw}：区号 {area} 后面应该是 8 位，这里是 {len(local)} 位"))
        elif len(area) == 4 and len(local) not in (7, 8):
            issues.append(("×", f"{who}电话 {raw}：区号 {area} 后面应该是 7 或 8 位，这里是 {len(local)} 位"))
        loc = f"{local[:4]} {local[4:]}" if len(local) == 8 else local
        show = f"{area}-{loc}"
    else:
        if len(d) in (7, 8):
            issues.append(("△", f"{who}电话 {raw} 没写区号，外地人打不通，建议写上（比如 021-）"))
        else:
            issues.append(("×", f"{who}电话 {raw} 看不出是什么号码，核对一下"))
        show = s
    if ext:
        show += f" 转 {ext}"
        return show, d + "," + ext
    return show, d


def check_email(raw, issues, who=""):
    s = to_half(raw).strip().replace("。", ".")
    if s != raw.strip():
        issues.append(("△", f"{who}邮箱 {raw} 里有全角字符或中文句号，已改"))
    s = s.replace(" ", "")
    if s.count("@") != 1 or not re.fullmatch(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(\.[A-Za-z0-9-]+)+", s):
        issues.append(("×", f"{who}邮箱 {raw} 格式不对（要写成 名字@公司.com）"))
        return s
    dom = s.split("@")[1].lower()
    for bad, good in R.EMAIL_TYPO.items():
        if dom == bad or (bad.startswith(".") and dom.endswith(bad)):
            issues.append(("×", f"{who}邮箱 {raw} 可能写错了：{bad} → {good}"))
            break
    else:
        tld = dom.rsplit(".", 1)[-1]
        if tld in R.BAD_TLD:
            issues.append(("×", f"{who}邮箱 {raw} 结尾「.{tld}」多半是「.{R.BAD_TLD[tld]}」打错了"))
    return s


def split_name(name):
    n = name.strip()
    if re.search(r"[A-Za-z]", n):
        parts = n.split()
        return (parts[-1], " ".join(parts[:-1])) if len(parts) > 1 else (n, "")
    for c in R.COMPOUND_SURNAMES:
        if n.startswith(c) and len(n) > 2:
            return c, n[2:]
    return n[:1], n[1:]


# ---------- 一个人的信息 ----------
def prepare(raw, who=""):
    """整理一个人的信息，核对号码邮箱；返回 (p, issues)"""
    p = {k: str(raw.get(k) or "").strip() for k in R.FIELDS}
    p["wechat"], p["web"] = to_half(p["wechat"]), to_half(p["web"])
    issues = []
    if not p["name"]:
        issues.append(("×", f"{who}没写姓名"))
    p["mobiles"], p["tels"] = [], []
    for part in re.split(r"[/、,，;；]+", p["phone"]):
        if part.strip():
            p["mobiles"].append(fmt_mobile(part, issues, who))
    for part in re.split(r"[/、,，;；]+", p["tel"]):
        if part.strip():
            p["tels"].append(fmt_tel(part, issues, who))
    if p["email"]:
        p["email"] = check_email(p["email"], issues, who)
    web = re.sub(r"^https?://", "", p["web"], flags=re.I).rstrip("/")
    if web and (re.search(r"[一-鿿\s]", web) or "." not in web):
        issues.append(("△", f"{who}网址 {p['web']} 看着不对，核对一下"))
    p["web"] = web
    if not (p["mobiles"] or p["tels"] or p["email"] or p["wechat"]):
        issues.append(("×", f"{who}没有手机、电话、邮箱、微信，别人拿到名片联系不上"))
    if len(p["title"]) > 14:
        issues.append(("△", f"{who}职务「{p['title']}」有 {len(p['title'])} 个字，名片上会很挤，挑一个最主要的"))
    if len(p["address"]) > 34:
        issues.append(("△", f"{who}地址 {len(p['address'])} 个字，会排成两行、字变小；可以省掉省份或「XX 区」"))
    if p["wechat"] and p["mobiles"] and re.sub(r"\D", "", p["wechat"]) == p["mobiles"][0][1]:
        p["wechat"] = "同手机号"
    return p, issues


def contact_items(p, short=False):
    items = []
    for i, (show, _) in enumerate(p["mobiles"]):
        items.append(("手机" if i == 0 else "", show))
    for i, (show, _) in enumerate(p["tels"]):
        items.append(("电话" if i == 0 else "", show))
    if p["email"]:
        items.append(("邮箱", p["email"]))
    if p["wechat"]:
        items.append(("微信", p["wechat"]))
    if p["web"] and not short:
        items.append(("网址", p["web"]))
    if p["address"] and not short:
        items.append(("地址", p["address"]))
    return items


def esc(s):
    return s.replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")


def vcard(p, lite=False, nl="\n"):
    fam, given = split_name(p["name"])
    out = ["BEGIN:VCARD", "VERSION:3.0", f"N:{esc(fam)};{esc(given)};;;", f"FN:{esc(p['name'])}"]
    if p["company"]:
        out.append("ORG:" + esc(p["company"]) + (";" + esc(p["dept"]) if p["dept"] and not lite else ""))
    if p["title"]:
        out.append("TITLE:" + esc(p["title"]))
    for _, d in p["mobiles"]:
        out.append("TEL;TYPE=CELL:" + d)
    for _, d in p["tels"][:1 if lite else 9]:
        out.append("TEL;TYPE=WORK:" + d)
    if p["email"]:
        out.append("EMAIL:" + p["email"])
    if not lite:
        if p["address"]:
            out.append(f"ADR;TYPE=WORK:;;{esc(p['address'])};;;;")
        if p["web"]:
            out.append("URL:" + "https://" + p["web"])
        if p["wechat"] and p["wechat"] != "同手机号":
            out.append("NOTE:" + esc("微信 " + p["wechat"]))
    out.append("END:VCARD")
    return nl.join(out) + nl


def make_qr(p, lite=False):
    import segno
    return segno.make(vcard(p, lite), error="l", micro=False, mode="byte", encoding="utf-8")


def qr_image(qr, px, dark=(0, 0, 0), light=(255, 255, 255), border=2):
    """二维码画成 px×px 的图（含 border 格白边）"""
    from PIL import Image
    mat = qr.matrix
    n = len(mat) + 2 * border
    small = Image.new("RGB", (n, n), light)
    pix = small.load()
    for y, row in enumerate(mat):
        for x, v in enumerate(row):
            if v & 1:
                pix[x + border, y + border] = dark
    return small.resize((px, px), Image.NEAREST)


def load_logo(path):
    if not path:
        return None
    from PIL import Image
    f = hk.need_file(path, ".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif")
    im = Image.open(f)
    im.load()
    return im.convert("RGBA")


def logo_info(im):
    """有没有透明底、是不是白底、主色"""
    a = im.getchannel("A")
    transparent = a.getextrema()[0] < 250
    small = im.convert("RGB").resize((40, 40))
    w, h = small.size
    corners = [small.getpixel(c) for c in ((0, 0), (w - 1, 0), (0, h - 1), (w - 1, h - 1))]
    white_bg = not transparent and all(min(c) > 235 for c in corners)
    px = [c for c, al in zip(pixels(im.convert("RGB").resize((40, 40))), pixels(im.getchannel("A").resize((40, 40))))
          if al > 128 and min(c) < 235]
    main = tuple(sum(c[i] for c in px) // len(px) for i in range(3)) if px else (0, 0, 0)
    return transparent, white_bg, main


def pixels(im):
    f = getattr(im, "get_flattened_data", None) or im.getdata
    return list(f())


def trim_logo(im):
    """去掉透明或白色的空边"""
    from PIL import ImageChops
    a = im.getchannel("A")
    box = a.point(lambda v: 255 if v > 10 else 0).getbbox()
    if box and a.getextrema()[0] < 250:
        return im.crop(box)
    from PIL import Image
    rgb_im = im.convert("RGB")
    bg = Image.new("RGB", rgb_im.size, (255, 255, 255))
    diff = ImageChops.difference(rgb_im, bg).convert("L").point(lambda v: 255 if v > 20 else 0)
    box = diff.getbbox()
    return im.crop(box) if box else im


# ---------- 画布（单位 mm，原点在裁切线左上角） ----------
class Card:
    def __init__(self, w, h, bleed, dpi, bg):
        from PIL import Image, ImageDraw
        self.w, self.h, self.b, self.dpi = w, h, bleed, dpi
        self.k = dpi / 25.4
        self.img = Image.new("RGB", (self.P(w + 2 * bleed), self.P(h + 2 * bleed)), bg)
        self.d = ImageDraw.Draw(self.img)
        self.sizes = []          # (说明, 字号 pt)
        self.notes = []

    def P(self, mm):
        return int(round(mm * self.k))

    def xy(self, x, y):
        return self.P(x + self.b), self.P(y + self.b)

    def rect(self, x, y, w, h, fill, r=0):
        """碰到裁切线的边自动延伸到出血"""
        x1, y1, x2, y2 = x, y, x + w, y + h
        x1 = -self.b if x1 <= 0 else x1
        y1 = -self.b if y1 <= 0 else y1
        x2 = self.w + self.b if x2 >= self.w else x2
        y2 = self.h + self.b if y2 >= self.h else y2
        box = [*self.xy(x1, y1), *self.xy(x2, y2)]
        if r:
            self.d.rounded_rectangle(box, radius=self.P(r), fill=fill)
        else:
            self.d.rectangle(box, fill=fill)

    def pxs(self, pt):
        return pt / 72 * self.dpi

    def tw(self, s, pt, kind="regular"):
        """文字宽多少 mm"""
        return F(kind, self.pxs(pt)).getlength(s) / self.k

    def fit(self, s, pt, kind, maxw, low=4.0):
        while maxw and pt > low and self.tw(s, pt, kind) > maxw:
            pt -= 0.25
        return pt

    def text(self, x, y, s, pt, kind="regular", fill=(34, 34, 34), anchor="ls", maxw=None, label=None):
        if not s:
            return 0
        pt = self.fit(s, pt, kind, maxw)
        if label:
            self.sizes.append((label, pt))
        self.d.text(self.xy(x, y), s, font=F(kind, self.pxs(pt)), fill=fill, anchor=anchor)
        return self.tw(s, pt, kind)

    def image(self, im, x, y, w, h, align="l"):
        """图放进框里，按比例缩，返回实际宽度"""
        from PIL import Image
        r = min(w / im.width, h / im.height)
        ww, hh = im.width * r, im.height * r
        dx = {"l": 0, "c": (w - ww) / 2, "r": w - ww}[align]
        dy = (h - hh) / 2
        pw, ph = max(1, self.P(ww)), max(1, self.P(hh))
        need = ww / 25.4 * 300
        if im.width < need * 0.95:
            self.notes.append(("△", f"标志图片只有 {im.width} 像素宽，印 {ww:.0f} mm 宽要 {need:.0f} 像素以上，印出来会糊；"
                                    "找设计师要矢量图或大图"))
        sm = im.resize((pw, ph), Image.LANCZOS)
        self.img.paste(sm, self.xy(x + dx, y + dy), sm)
        return ww

    def qr(self, qr, x, y, size, dark=(0, 0, 0)):
        n = len(qr.matrix) + 4
        im = qr_image(qr, self.P(size), dark=dark)
        self.img.paste(im, self.xy(x, y))
        mod = size / n
        if mod < R.QR_MIN_MODULE:
            self.notes.append(("△", f"二维码每个小格只有 {mod:.2f} mm，信息太多、太密，有的手机扫不出来；"
                                    "加 --qr-lite 只放姓名、电话、公司、邮箱"))

    def trimmed(self):
        b = self.P(self.b)
        return self.img.crop((b, b, self.img.width - b, self.img.height - b))


def wrap_mm(c, s, pt, kind, maxw):
    lines, cur = [], ""
    for ch in s:
        if c.tw(cur + ch, pt, kind) > maxw and cur:
            lines.append(cur)
            cur = ch
        else:
            cur += ch
    if cur:
        lines.append(cur)
    return lines


def brand_row(c, p, logo, x, y, h, color, align="l", maxw=None, pt=7.5, kind="bold", logo_ok=True):
    """标志 + 公司名排一行，(x, y) 是这一行的左上角（居中时 x 是中线）"""
    maxw = maxw or (c.w - 2 * x)
    comp = p["company"]
    lw = 0
    if logo is not None and logo_ok:
        r = min(h / logo.height, maxw * 0.45 / logo.width)
        lw = logo.width * r
    gap = 2 if (lw and comp) else 0
    pt = c.fit(comp, pt, kind, maxw - lw - gap) if comp else pt
    total = lw + gap + (c.tw(comp, pt, kind) if comp else 0)
    x0 = x - total / 2 if align == "c" else (x - total if align == "r" else x)
    if lw:
        c.image(logo, x0, y, lw, h)
    if comp:
        c.text(x0 + lw + gap, y + h / 2, comp, pt, kind, color, anchor="lm", label="公司名")
    return total


LONG = ("地址", "网址")


def plan_contacts(c, items, maxw, pt, align="l", two_col=False):
    """联系方式排成行：每行 [(dx, 标签, 文字)]"""
    rows = []
    if align == "c":
        for lb, v in items:
            for i, ln in enumerate(wrap_mm(c, (lb + " " if lb else "") + v, pt, "regular", maxw)):
                rows.append([(0, "", ln)])
        return rows, 0
    labw = (max(c.tw(lb, pt) for lb, _ in items if lb) + 1.6) if any(lb for lb, _ in items) else 0
    half = maxw / 2
    i = 0
    while i < len(items):
        lb, v = items[i]
        if two_col and i + 1 < len(items) and lb not in LONG and items[i + 1][0] not in LONG:
            lb2, v2 = items[i + 1]
            if labw + c.tw(v, pt) <= half - 1.5 and labw + c.tw(v2, pt) <= half - 1.5:
                rows.append([(0, lb, v), (half, lb2, v2)])
                i += 2
                continue
        for j, ln in enumerate(wrap_mm(c, v, pt, "regular", maxw - labw)):
            rows.append([(0, lb if j == 0 else "", ln)])
        i += 1
    return rows, labw


def contacts_need(c, items, maxw, pt=6.6, lh=1.5):
    if not items:
        return 0
    rows, _ = plan_contacts(c, items, maxw, pt)
    return pt * 25.4 / 72 * (lh * (len(rows) - 1) + 1)


def contacts(c, items, x, top, bottom, maxw, lab, val, pt=7.0, align="l", lh=1.5):
    """联系方式从 bottom 往上排；放不下先试两列，再缩小字号"""
    if not items:
        return bottom
    tries = [(False, q) for q in frange(pt, R.MIN_PT)] + [(True, q) for q in frange(pt, R.MIN_PT)]
    tries += [(True, q) for q in frange(R.MIN_PT - 0.25, 4.5)]
    for two, q in tries:
        rows, labw = plan_contacts(c, items, maxw, q, align, two and align == "l")
        step = q * 25.4 / 72 * lh
        need = step * (len(rows) - 1) + q * 25.4 / 72
        if need <= bottom - top:
            break
    c.sizes.append(("联系方式", q))
    y = bottom - need + q * 25.4 / 72
    for row in rows:
        for dx, lb, ln in row:
            if align == "l":
                if lb:
                    c.text(x + dx, y, lb, q, "regular", lab)
                c.text(x + dx + labw, y, ln, q, "regular", val)
            else:
                lb2, _, rest = ln.partition(" ")
                if lb2 in ("手机", "电话", "邮箱", "微信", "网址", "地址") and rest and "　" not in ln:
                    w1, w2 = c.tw(lb2 + " ", q), c.tw(rest, q)
                    x0 = x - (w1 + w2) / 2
                    c.text(x0, y, lb2, q, "regular", lab)
                    c.text(x0 + w1, y, rest, q, "regular", val)
                else:
                    c.text(x, y, ln, q, "regular", val, anchor="ms")
        y += step
    return bottom - need


def frange(hi, lo, st=0.25):
    out = []
    v = hi
    while v >= lo - 1e-6:
        out.append(round(v, 2))
        v -= st
    return out


# ---------- 样式 ----------
WHITE, INK, GRAY = (255, 255, 255), (34, 34, 38), (110, 112, 118)


def name_y_for(c, p, items, maxw, default, top_min, bottom, gap=6.0, align="l"):
    """联系方式多时把名字往上挪，给下面腾地方"""
    if align == "c":
        rows, _ = plan_contacts(c, items, maxw, 6.6, "c")
        need = 6.6 * 25.4 / 72 * (1.5 * (len(rows) - 1) + 1) if rows else 0
    else:
        need = contacts_need(c, items, maxw)
    extra = (5.2 if (p["title"] or p["dept"]) else 1.2) + (3.6 if len(p["en"]) > 14 else 0)
    return max(top_min, min(default, bottom - need - gap - extra))


def name_block(c, p, x, y, cn, ct, align="l", maxw=None, pt=17.0):
    """名字基线在 y；返回职务那一行的基线"""
    maxw = maxw or c.w - 2 * x
    anchor = {"l": "ls", "c": "ms", "r": "rs"}[align]
    pt = c.fit(p["name"], pt, "bold", maxw * 0.8)
    nw = c.text(x, y, p["name"], pt, "bold", cn, anchor=anchor, label="姓名")
    ty = y + 5.2
    if p["en"]:
        if align == "l" and c.tw(p["en"], 7) + nw + 2.5 < maxw:
            c.text(x + nw + 2.5, y, p["en"], 7, "regular", ct, label="英文名")
        else:
            c.text(x, y + 4, p["en"], 6.5, "regular", ct, anchor=anchor, maxw=maxw, label="英文名")
            ty += 3.6
    title = "　".join(s for s in (p["dept"], p["title"]) if s)
    c.text(x, ty, title, 8, "regular", ct, anchor=anchor, maxw=maxw, label="职务")
    return ty if title else ty - 4


def put_qr(c, o, x, y, size, dark=(0, 0, 0), pad=1.2, cap_color=GRAY, caption=True):
    """二维码放白底小方块里，下面一行小字"""
    c.rect(x - pad, y - pad, size + 2 * pad, size + 2 * pad, WHITE, r=1.2)
    if o["qr_img"] is not None:
        c.image(o["qr_img"], x, y, size, size, align="c")
    else:
        c.qr(o["qr"], x, y, size, dark=dark)
    if caption:
        cap = "扫码存号码" if o["qr_img"] is None else o["qr_caption"]
        c.text(x + size / 2, y + size + pad + 2.8, cap, 6.5, "regular", cap_color, anchor="ms", label="二维码说明")


def f_simple(c, p, o, dark=False):
    a = o["accent"]
    bg = rgb(R.DARK_BG) if dark else WHITE
    acc = o["accent"] if (dark and o["user_color"]) else (rgb(R.GOLD) if dark else a)
    cn = (242, 238, 230) if dark else INK
    ct = acc if dark else GRAY
    val = (205, 205, 212) if dark else (60, 62, 68)
    c.rect(0, 0, c.w, c.h, bg)
    m = 6
    qr_front = o["qr_pos"] == "front"
    qs = 15 if qr_front else 0
    if dark:
        c.rect(0, 0, c.w, 1.2, acc)
    brand_row(c, p, o["logo"], m, m - 0.5, 6.5, acc, maxw=c.w - 2 * m)
    right = c.w - m - (qs + 4 if qr_front else 0)
    items = contact_items(p)
    ny = name_y_for(c, p, items, right - m, c.h * 0.47, m + 15, c.h - m + 0.4)
    ty = name_block(c, p, m, ny, cn, ct, maxw=c.w - 2 * m)
    c.rect(m, ty + 2.4, 10, 0.6, acc)
    contacts(c, items, m, ty + 5.5, c.h - m + 0.4, right - m, acc, val, pt=6.8)
    if qr_front:
        put_qr(c, o, c.w - m - qs, c.h - m - qs - 3, qs, cap_color=ct)


def f_business(c, p, o):
    a = o["accent"]
    c.rect(0, 0, c.w, c.h, WHITE)
    bw = c.w * 0.36
    c.rect(0, 0, bw, c.h, a)
    fg = WHITE if contrast(a, WHITE) >= 2.2 else INK
    logo = o["logo_on_color"]
    cy = c.h / 2
    if logo is not None:
        lh = 13
        r = min(lh / logo.height, (bw - 10) / logo.width)
        lw, lh = logo.width * r, logo.height * r
        lines = wrap_mm(c, p["company"], 7, "bold", bw - 7) if p["company"] else []
        total = lh + (3 + 3.6 * len(lines[:2]) if lines else 0)
        y0 = cy - total / 2
        c.image(logo, (bw - lw) / 2, y0, lw, lh, align="c")
        for i, ln in enumerate(lines[:2]):
            c.text(bw / 2, y0 + lh + 5 + 3.6 * i, ln, 7, "bold", fg, anchor="ms", label="公司名")
    elif p["company"]:
        lines = wrap_mm(c, p["company"], 9, "bold", bw - 7)[:3]
        y0 = cy - 4.4 * (len(lines) - 1) / 2 + 1.5
        for i, ln in enumerate(lines):
            c.text(bw / 2, y0 + 4.4 * i, ln, 9, "bold", fg, anchor="ms", label="公司名")
    x0 = bw + 5
    items = contact_items(p)
    ny = name_y_for(c, p, items, c.w - x0 - 4.5, c.h * 0.33, 11.5, c.h - 5.6)
    ty = name_block(c, p, x0, ny, INK, GRAY, maxw=c.w - x0 - 5)
    c.rect(x0, ty + 2.4, 8, 0.6, a)
    contacts(c, items, x0, ty + 5.5, c.h - 5.6, c.w - x0 - 4.5, a, (60, 62, 68), pt=6.6)


def f_block(c, p, o):
    a = o["accent"]
    c.rect(0, 0, c.w, c.h, WHITE)
    bh = c.h * 0.47
    c.rect(0, 0, c.w, bh, a)
    fg = WHITE if contrast(a, WHITE) >= 2.2 else INK
    m = 6
    if o["logo_on_color"] is not None:
        logo = o["logo_on_color"]
        r = min(7 / logo.height, 24 / logo.width)
        c.image(logo, c.w - m - logo.width * r, m - 1, logo.width * r, 7, align="r")
    if p["company"]:
        c.text(m, m + 3, p["company"], 7, "bold", mix(fg, a, 0.12), maxw=c.w - 2 * m - 26, label="公司名")
    pt = c.fit(p["name"], 16, "bold", c.w * 0.45)
    nw = c.text(m, bh - 4.5, p["name"], pt, "bold", fg, label="姓名")
    title = "　".join(s for s in (p["dept"], p["title"]) if s)
    sub = mix(fg, a, 0.2)
    if p["en"]:
        title = (title + "　" + p["en"]) if title else p["en"]
    c.text(m + nw + 3, bh - 4.5, title, 7.5, "regular", sub, maxw=c.w - m - nw - 3 - m, label="职务")
    qr_front = o["qr_pos"] == "front"
    qs = 14 if qr_front else 0
    contacts(c, contact_items(p), m, bh + 4.5, c.h - m + 0.6, c.w - 2 * m - (qs + 4 if qr_front else 0), a,
             (60, 62, 68), pt=6.8)
    if qr_front:
        put_qr(c, o, c.w - m - qs, bh + 3.5, qs, caption=False)


def f_center(c, p, o):
    a = o["accent"]
    c.rect(0, 0, c.w, c.h, WHITE)
    c.rect(0, c.h - 1.6, c.w, 1.6, a)
    m = 6
    brand_row(c, p, o["logo"], c.w / 2, m - 0.5, 6, a, align="c", maxw=c.w - 2 * m, pt=7)
    items = contact_items(p)
    # 短的两条并成一行
    merged, i = [], 0
    while i < len(items):
        lb, v = items[i]
        if lb != "地址" and i + 1 < len(items) and items[i + 1][0] != "地址":
            pair = f"{lb} {v}　{items[i + 1][0]} {items[i + 1][1]}"
            if c.tw(pair, 6.6) < c.w - 2 * m:
                merged.append(("", pair))
                i += 2
                continue
        merged.append((lb, v))
        i += 1
    ny = name_y_for(c, p, merged, c.w - 2 * m, c.h * 0.45, m + 14.5, c.h - m + 0.2, gap=5.5, align="c")
    ty = name_block(c, p, c.w / 2, ny, INK, GRAY, align="c", maxw=c.w - 2 * m)
    c.rect(c.w / 2 - 4, ty + 2.3, 8, 0.5, a)
    contacts(c, merged, c.w / 2, ty + 5.5, c.h - m + 0.2, c.w - 2 * m, a, (60, 62, 68), pt=6.6, align="c")


def f_vertical(c, p, o):
    a = o["accent"]
    c.rect(0, 0, c.w, c.h, WHITE)
    c.rect(0, 0, 1.8, c.h, a)
    m = 6
    brand_row(c, p, o["logo"], m, m, 6.5, a, maxw=c.w - 2 * m, pt=7)
    qs = 0 if o["qr_pos"] == "none" else 17
    bottom = c.h - m - (qs + 6.5 if qs else 0)
    items = contact_items(p)
    ny = name_y_for(c, p, items, c.w - 2 * m, 30, 22, bottom)
    ty = name_block(c, p, m, ny, INK, GRAY, maxw=c.w - 2 * m, pt=16)
    c.rect(m, ty + 2.4, 8, 0.6, a)
    contacts(c, items, m, ty + 5.5, bottom, c.w - 2 * m, a, (60, 62, 68), pt=6.6)
    if qs:
        put_qr(c, o, (c.w - qs) / 2, c.h - m - qs - 3.5, qs)


def back(c, p, o, style):
    """反面：底色 + 标志 + 公司 + 标语，二维码在反面时放右边"""
    a = rgb(R.DARK_BG) if style == "深色" else o["accent"]
    acc = (o["accent"] if o["user_color"] else rgb(R.GOLD)) if style == "深色" else WHITE
    if contrast(a, WHITE) < 2.2 and style != "深色":
        acc = INK
    c.rect(0, 0, c.w, c.h, a)
    qr_back = o["qr_pos"] == "back"
    vertical = c.h > c.w
    qs = 0
    if qr_back:
        qs = 17 if vertical else 18
    if vertical:
        cx, area_top, area_bot = c.w / 2, 8, c.h - (qs + 16 if qs else 8)
        maxw = c.w - 12
    else:
        cx = (c.w - (qs + 10 if qs else 0)) / 2 + (2 if qs else 0)
        area_top, area_bot = 6, c.h - 6
        maxw = (c.w - qs - 16) if qs else c.w - 16
    logo = o["logo_on_color"] if style != "深色" else o["logo_on_dark"]
    lines = wrap_mm(c, p["company"], 10, "bold", maxw)[:2] if p["company"] else []
    slog = wrap_mm(c, p["slogan"], 7, "regular", maxw)[:2] if p["slogan"] else []
    lh = 0
    if logo is not None:
        lh = min(16, (area_bot - area_top) * 0.45)
        r = min(lh / logo.height, maxw / logo.width)
        lh = logo.height * r
    total = lh + (3 if lh and lines else 0) + 4.6 * len(lines) + (2.5 + 3.4 * len(slog) if slog else 0)
    y = (area_top + area_bot) / 2 - total / 2
    if logo is not None:
        r = lh / logo.height
        c.image(logo, cx - logo.width * r / 2, y, logo.width * r, lh, align="c")
        y += lh + 3
    for ln in lines:
        y += 3.6
        c.text(cx, y, ln, 10, "bold", acc, anchor="ms", label="公司名")
        y += 1
    if slog:
        y += 2.5
        for ln in slog:
            y += 3.0
            c.text(cx, y, ln, 7, "regular", mix(acc, a, 0.15), anchor="ms", label="标语")
            y += 0.4
    if qr_back:
        if vertical:
            put_qr(c, o, (c.w - qs) / 2, c.h - qs - 12, qs, cap_color=mix(acc, a, 0.1))
        else:
            put_qr(c, o, c.w - 7 - qs, (c.h - qs) / 2 - 1.6, qs, cap_color=mix(acc, a, 0.1))


FRONT = {"简约": f_simple, "商务": f_business, "色块": f_block, "深色": lambda c, p, o: f_simple(c, p, o, dark=True),
         "居中": f_center, "竖版": f_vertical}


def silhouette(im, color):
    """有颜色的部分变成 color，标志里白色的部分挖空"""
    from PIL import Image, ImageChops
    out = Image.new("RGBA", im.size, color + (0,))
    r, g, b, al = im.split()
    lightest = ImageChops.darker(ImageChops.darker(r, g), b)
    keep = lightest.point(lambda v: max(0, min(255, (255 - v) * 255 // 120)))
    out.putalpha(ImageChops.multiply(al, keep))
    return out


def padded(im, pad_ratio=0.12):
    """白底标志放在白色圆角小方块里"""
    from PIL import Image, ImageDraw
    pad = int(max(im.size) * pad_ratio)
    out = Image.new("RGBA", (im.width + 2 * pad, im.height + 2 * pad), (0, 0, 0, 0))
    ImageDraw.Draw(out).rounded_rectangle([0, 0, out.width - 1, out.height - 1], radius=pad, fill=(255, 255, 255, 255))
    out.paste(im, (pad, pad), im)
    return out


def options(a, p, issues):
    o = {"accent": color_of(a.color), "user_color": bool(a.color), "qr": None, "qr_img": None,
         "qr_caption": getattr(a, "qr_caption", None) or "扫码加微信"}
    style = a.style
    if style not in R.STYLES:
        raise hk.UserError(f"没有「{style}」样式，可选：{'、'.join(R.STYLES)}")
    qp = a.qr or ("front" if style == "竖版" else "back")
    o["qr_pos"] = {"正面": "front", "反面": "back", "不要": "none", "无": "none"}.get(qp, qp)
    if o["qr_pos"] not in ("front", "back", "none"):
        raise hk.UserError("--qr 写 front（正面）、back（反面）或 none（不要）")
    if o["qr_pos"] != "none":
        if getattr(a, "qr_image", None):
            from PIL import Image
            f = hk.need_file(a.qr_image, ".png", ".jpg", ".jpeg", ".webp")
            o["qr_img"] = Image.open(f).convert("RGBA")
        else:
            o["qr"] = make_qr(p, lite=a.qr_lite)
            front = o["qr_pos"] == "front"
            size = 17 if style == "竖版" else ((14 if style == "色块" else 15) if front else 18)
            most = int(size / R.QR_MIN_MODULE) - 4
            if len(o["qr"].matrix) > most and not a.qr_lite:
                lite = make_qr(p, lite=True)
                if len(lite.matrix) < len(o["qr"].matrix):
                    o["qr_full"] = o["qr"]
                    o["qr"] = lite
                    a.qr_lite = True
                    issues.append(("·", "信息多，二维码太密不好扫，自动只放姓名、电话、公司、邮箱（地址、网址看名片上的字）"))
    logo = load_logo(getattr(a, "logo", None))
    o["logo"] = o["logo_on_color"] = o["logo_on_dark"] = None
    if logo is not None:
        logo = trim_logo(logo)
        transparent, white_bg, main = logo_info(logo)
        o["logo"] = logo
        acc = o["accent"]
        dark = rgb(R.DARK_BG)
        if transparent:
            o["logo_on_color"] = silhouette(logo, WHITE) if contrast(main, acc) < 2.2 else logo
            o["logo_on_dark"] = silhouette(logo, (242, 238, 230)) if contrast(main, dark) < 2.2 else logo
            if contrast(main, acc) < 2.2 and style in ("商务", "色块"):
                issues.append(("·", "标志和底色太近，色块上的标志改成了白色"))
        else:
            o["logo_on_color"] = o["logo_on_dark"] = padded(logo) if white_bg else logo
        if style == "深色":
            o["logo"] = o["logo_on_dark"]
    acc = o["accent"]
    if style != "深色" and contrast(acc, WHITE) < 2.6:
        issues.append(("△", "主色太浅，白底上的小字和白字都不清楚，换深一点的颜色（--color）"))
    if style == "深色" and o["user_color"] and contrast(acc, rgb(R.DARK_BG)) < 3:
        issues.append(("△", "深色样式下这个主色太暗，看不清，换亮一点的颜色或不写 --color（默认金色）"))
    return o


def render(p, a, dpi, issues):
    o = options(a, p, issues)
    w, h = R.SIZES[a.size][:2]
    if a.style == "竖版":
        w, h = h, w
    bg = rgb(R.DARK_BG) if a.style == "深色" else WHITE
    front = Card(w, h, a.bleed, dpi, bg)
    FRONT[a.style](front, p, o)
    bk = None
    if p["company"] or o["logo"] is not None or p["slogan"] or o["qr_pos"] == "back":
        bk = Card(w, h, a.bleed, dpi, bg)
        back(bk, p, o, a.style)
    for c in (front, bk):
        if c is None:
            continue
        for n in c.notes:
            if n not in issues:
                issues.append(n)
    sizes = front.sizes + (bk.sizes if bk else [])
    low = {}
    for lab, pt in sizes:
        low[lab] = min(low.get(lab, 99), pt)
    for lab, pt in low.items():
        if pt < R.MIN_PT - 0.01:
            issues.append(("×", f"{lab}挤到了 {pt:.1f} pt，印出来看不清（至少 {R.MIN_PT:.0f} pt）：删掉一些信息、"
                                f"地址写短一点，或换竖版"))
        elif pt < R.SMALL_PT - 0.01:
            issues.append(("△", f"{lab}只有 {pt:.1f} pt，偏小，能看但费劲"))
    return front, bk, o, low


# ---------- 电子名片（手机上发的长图） ----------
def ecard(p, o, style):
    from PIL import Image, ImageDraw
    W = 1080
    a = rgb(R.DARK_BG) if style == "深色" else o["accent"]
    fg = WHITE if contrast(a, WHITE) >= 2.2 else INK
    sub = (rgb(R.GOLD) if not o["user_color"] else o["accent"]) if style == "深色" else mix(fg, a, 0.2)
    items = contact_items(p)
    f_lab, f_val = F("regular", 34), F("regular", 42)
    rows = []
    for lb, v in items:
        lines, cur = [], ""
        for ch in v:
            if f_val.getlength(cur + ch) > W - 2 * 70 - 170 - 40 and cur:
                lines.append(cur)
                cur = ch
            else:
                cur += ch
        lines.append(cur)
        rows.append((lb, lines))
    rows_h = sum(60 + 56 * len(ls) for _, ls in rows) + 40
    has_qr = o["qr_pos"] != "none"
    qr_h = 560 if has_qr else 0
    head = 620
    H = head + rows_h + qr_h + (110 if p["slogan"] else 60) + 40
    img = Image.new("RGB", (W, H), (244, 245, 247))
    d = ImageDraw.Draw(img)
    d.rectangle([0, 0, W, head + 80], fill=a)
    x = 72
    logo = o["logo_on_dark"] if style == "深色" else o["logo_on_color"]
    lx = x
    if logo is not None:
        r = min(96 / logo.height, 300 / logo.width)
        lg = logo.resize((max(1, int(logo.width * r)), max(1, int(logo.height * r))), Image.LANCZOS)
        img.paste(lg, (x, 84), lg)
        lx = x + lg.width + 24
    if p["company"]:
        fc = F("bold", 40)
        comp = p["company"]
        while fc.getlength(comp) > W - lx - 60 and len(comp) > 2:
            comp = comp[:-2] + "…"
        d.text((lx, 132), comp, font=fc, fill=fg, anchor="lm")
    fn = F("bold", 104)
    d.text((x, 390), p["name"], font=fn, fill=fg, anchor="ls")
    nw = fn.getlength(p["name"])
    if p["en"]:
        d.text((x + nw + 28, 390), p["en"], font=F("regular", 40), fill=sub, anchor="ls")
    title = "　".join(s for s in (p["dept"], p["title"]) if s)
    if title:
        d.text((x, 470), title, font=F("regular", 44), fill=sub, anchor="ls")
    # 联系方式白卡
    top = head
    d.rounded_rectangle([40, top, W - 40, top + rows_h], radius=36, fill=WHITE)
    y = top + 40
    for i, (lb, ls) in enumerate(rows):
        yy = y + 46
        d.text((x + 10, yy), lb, font=f_lab, fill=(140, 142, 150), anchor="ls")
        for j, ln in enumerate(ls):
            d.text((x + 170, yy + 56 * j), ln, font=f_val, fill=INK, anchor="ls")
        y += 60 + 56 * len(ls)
        if i < len(rows) - 1:
            d.line([(x + 10, y - 8), (W - x - 10, y - 8)], fill=(232, 233, 236), width=2)
    y = top + rows_h + 40
    if has_qr:
        d.rounded_rectangle([40, y, W - 40, y + qr_h - 40], radius=36, fill=WHITE)
        qs = 380
        if o["qr_img"] is not None:
            q = o["qr_img"].copy()
            q.thumbnail((qs, qs))
            img.paste(q, ((W - q.width) // 2, y + 40), q)
            cap = o["qr_caption"]
        else:
            q = qr_image(o.get("qr_full") or o["qr"], qs)
            img.paste(q, ((W - qs) // 2, y + 40))
            cap = "用手机相机扫一扫，存进通讯录"
        d.text((W / 2, y + 40 + qs + 62), cap, font=F("regular", 34), fill=(120, 122, 130), anchor="ms")
        y += qr_h
    if p["slogan"]:
        d.text((W / 2, y + 40), p["slogan"], font=F("regular", 34), fill=(120, 122, 130), anchor="ms")
    return img


# ---------- 输出 ----------
def pdf_cards(path, cards):
    from reportlab.lib.units import mm
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfgen import canvas
    c0 = cards[0]
    pw, ph = (c0.w + 2 * c0.b) * mm, (c0.h + 2 * c0.b) * mm
    cv = canvas.Canvas(str(path), pagesize=(pw, ph))
    for c in cards:
        cv.drawImage(ImageReader(c.img), 0, 0, pw, ph)
        cv.showPage()
    cv.save()


def pdf_a4(path, people, w, h):
    """每人一页正面（排满一张 A4）+ 一页反面（左右镜像，双面打印选长边翻转）；外面画裁切线"""
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfgen import canvas
    cols, rows = int((210 - 20) // w), int((297 - 24) // h)
    gx, gy = (210 - cols * w) / 2, (297 - rows * h) / 2
    cv = canvas.Canvas(str(path), pagesize=A4)

    def marks():
        cv.setLineWidth(0.25)
        cv.setStrokeColorRGB(0.3, 0.3, 0.3)
        for i in range(cols + 1):
            x = (gx + i * w) * mm
            cv.line(x, (297 - gy + 2) * mm, x, (297 - gy + 7) * mm)
            cv.line(x, (gy - 2) * mm, x, (gy - 7) * mm)
        for j in range(rows + 1):
            y = (297 - gy - j * h) * mm
            cv.line((gx - 2) * mm, y, (gx - 7) * mm, y)
            cv.line((210 - gx + 2) * mm, y, (210 - gx + 7) * mm, y)

    for name, fimg, bimg in people:
        for k, im in enumerate((fimg, bimg)):
            if im is None:
                continue
            ir = ImageReader(im)
            for j in range(rows):
                for i in range(cols):
                    col = (cols - 1 - i) if k == 1 else i
                    x, y = gx + col * w, 297 - gy - (j + 1) * h
                    cv.drawImage(ir, x * mm, y * mm, w * mm, h * mm)
            marks()
            cv.showPage()
    cv.save()
    return cols * rows


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s)[:30] or "名片"


def show_issues(issues, indent=""):
    for lv, msg in issues:
        print(f"{indent}{lv} {msg}")


def write_one(p, a, folder, issues, a4_people=None, prefix=""):
    front, bk, o, low = render(p, a, 600, issues)
    nm = safe(p["name"])
    cards = [front] + ([bk] if bk else [])
    files = {}
    pdf = folder / f"{prefix}印刷文件.pdf" if not prefix else folder / "印刷文件" / f"{nm}.pdf"
    pdf.parent.mkdir(parents=True, exist_ok=True)
    pdf_cards(pdf, cards)
    files["pdf"] = pdf
    pv = folder if not prefix else folder / "预览"
    pv.mkdir(parents=True, exist_ok=True)
    for tag, c in (("正面", front), ("反面", bk)):
        if c is None:
            continue
        t = c.trimmed()
        t = t.resize((t.width // 2, t.height // 2))
        f = pv / (f"{tag}.png" if not prefix else f"{nm}-{tag}.png")
        t.save(str(f), dpi=(300, 300))
        files[tag] = f
    ef = folder / "电子名片.png" if not prefix else folder / "电子名片" / f"{nm}.png"
    ef.parent.mkdir(parents=True, exist_ok=True)
    ecard(p, o, a.style).save(str(ef))
    files["e"] = ef
    vf = folder / f"{nm}.vcf" if not prefix else folder / "通讯录" / f"{nm}.vcf"
    vf.parent.mkdir(parents=True, exist_ok=True)
    vf.write_bytes(vcard(p, nl="\r\n").encode("utf-8"))
    files["vcf"] = vf
    if o["qr"] is not None and not prefix:
        qf = folder / "二维码.png"
        qr_image(o["qr"], 800, border=4).save(str(qf))
        files["qr"] = qf
    if a4_people is not None:
        a4_people.append((p["name"], front.trimmed(), bk.trimmed() if bk else None))
    return files, front, bk, o, low


# ---------- 命令 ----------
INFO = ["name", "en", "title", "company", "dept", "phone", "tel", "email", "wechat", "web", "address", "slogan"]


def from_args(a):
    return {k: getattr(a, k, None) for k in INFO}


def cmd_make(a):
    set_font(a.font)
    raw = from_args(a)
    if not raw["name"]:
        raise hk.UserError("至少写 --name 姓名 和一个联系方式（--phone 手机）")
    p, issues = prepare(raw)
    if any(lv == "×" for lv, _ in issues) and not a.force:
        print("先改一下这些再出名片（确定没问题加 --force 照样出）：")
        show_issues(issues, "  ")
        return 1
    folder = Path(a.out).expanduser() if a.out else hk.new_path(Path(f"名片-{safe(p['name'])}"))
    folder.mkdir(parents=True, exist_ok=True)
    a4 = [] if a.a4 else None
    files, front, bk, o, low = write_one(p, a, folder, issues, a4)
    w, h = front.w, front.h
    print(f"{a.style}样式，成品 {w:g}×{h:g} mm，出血每边 {a.bleed:g} mm（印刷文件 {w + 2 * a.bleed:g}×{h + 2 * a.bleed:g} mm，600 dpi）")
    print("最小字号：" + "，".join(f"{k} {v:.1f} pt" for k, v in low.items()))
    if o["qr"] is not None:
        q = o["qr"]
        print(f"二维码：{'精简版（姓名、电话、公司、邮箱）' if a.qr_lite else '完整信息'}，{len(q.matrix)}×{len(q.matrix)} 格，"
              f"放在{'正面' if o['qr_pos'] == 'front' else '反面'}，手机相机扫了能直接存通讯录")
    elif o["qr_img"] is not None:
        print(f"二维码：用的你给的图（{o['qr_caption']}）")
    if bk is None:
        print("没有公司、标志、标语，反面没东西放，只出单面" if o["qr"] is not None or o["qr_img"] is not None
              else "没有公司、标志、标语，也没放二维码，只出单面")
    if issues:
        print()
        show_issues(issues)
    print(f"\n印刷文件（发给印厂）：{files['pdf']}")
    print(f"预览：{files['正面']}" + (f"、{files['反面']}" if "反面" in files else ""))
    print(f"电子名片（发微信、朋友圈）：{files['e']}")
    print(f"通讯录文件：{files['vcf']}" + (f"；二维码：{files['qr']}" if "qr" in files else ""))
    if a4 is not None:
        f = folder / "A4拼版.pdf"
        n = pdf_a4(f, a4, w, h)
        print(f"A4 拼版（一页 {n} 张，自己打印裁）：{f}")
    return 0


def norm_head(h):
    h = str(h or "").strip().lower()
    for k, alts in R.FIELDS.items():
        if h in [x.lower() for x in alts]:
            return k
    return None


def read_list(path):
    f = hk.need_file(path, ".xlsx", ".csv", ".txt")
    rows = []
    if f.suffix.lower() == ".xlsx":
        from openpyxl import load_workbook
        ws = load_workbook(f, read_only=True, data_only=True).active
        rows = [["" if v is None else str(v).strip() for v in r] for r in ws.iter_rows(values_only=True)]
    else:
        data = f.read_bytes()
        for enc in ("utf-8-sig", "gb18030"):
            try:
                text = data.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        lines = [ln for ln in text.splitlines() if ln.strip()]
        if not lines:
            raise hk.UserError("名单是空的")
        delim = "\t" if "\t" in lines[0] else ","
        if f.suffix.lower() == ".txt" and not any(norm_head(x) for x in re.split(r"[\t,，]", lines[0])):
            return [free_line(ln) for ln in lines]
        rows = [[x.strip() for x in r] for r in csv.reader([ln.replace("，", ",") if delim == "," else ln for ln in lines],
                                                          delimiter=delim)]
    rows = [r for r in rows if any(r)]
    if not rows:
        raise hk.UserError("名单是空的")
    keys = [norm_head(h) for h in rows[0]]
    if "name" not in keys:
        raise hk.UserError("名单第一行要是表头，至少有「姓名」，还可以有：职务、手机、电话、邮箱、微信、部门、地址……"
                           "（sample 出一份示例）")
    out = []
    for r in rows[1:]:
        d = {k: (r[i] if i < len(r) else "") for i, k in enumerate(keys) if k}
        if d.get("name"):
            out.append(d)
    return out


def free_line(ln):
    """没有表头的 txt：一行一个人，「张三 销售经理 13800138000 zhang@a.com」"""
    d, rest = {}, []
    for t in re.split(r"[\s,，;；]+", ln.strip()):
        if not t:
            continue
        digits = re.sub(r"\D", "", to_half(t))
        numeric = re.fullmatch(r"[\d\-+() 转]+", to_half(t)) and len(digits) >= 7
        if "@" in t:
            d["email"] = t
        elif numeric and to_half(t).lstrip("+")[:1] == "1" and "phone" not in d:
            d["phone"] = t
        elif numeric:
            d["tel"] = (d["tel"] + "/" + t) if d.get("tel") else t
        else:
            rest.append(t)
    if rest:
        d["name"] = rest[0]
    if len(rest) > 1:
        d["title"] = " ".join(rest[1:])
    return d


def merged_people(a):
    people = read_list(a.list)
    shared = {k: v for k, v in from_args(a).items() if v}
    return [{**shared, **{k: v for k, v in pr.items() if v}} for pr in people]


def check_people(people):
    allp, allis = [], []
    seen_phone, seen_name = {}, {}
    for i, raw in enumerate(people, 1):
        who = f"{raw.get('name', '') or f'第 {i} 个人'}："
        p, issues = prepare(raw, who)
        for _, d in p["mobiles"]:
            if d in seen_phone:
                issues.append(("△", f"{who}手机号和 {seen_phone[d]} 一样"))
            seen_phone.setdefault(d, p["name"])
        if p["name"] in seen_name:
            issues.append(("△", f"{who}名单里有两个同名的，确认不是重复"))
        seen_name.setdefault(p["name"], i)
        allp.append(p)
        allis.append(issues)
    return allp, allis


def cmd_check(a):
    people = merged_people(a)
    allp, allis = check_people(people)
    bad = sum(1 for x in allis if any(lv == "×" for lv, _ in x))
    print(f"名单 {len(allp)} 人，{bad} 人有要改的（×），{sum(1 for x in allis if x) - bad} 人只有提醒（△）")
    for x in allis:
        show_issues(x, "  ")
    if not any(allis):
        print("号码、邮箱都没看出问题。")
    return 0


def cmd_batch(a):
    set_font(a.font)
    people = merged_people(a)
    allp, allis = check_people(people)
    folder = Path(a.out).expanduser() if a.out else hk.new_path(Path("名片-批量"))
    folder.mkdir(parents=True, exist_ok=True)
    a4 = [] if a.a4 else None
    rows = []
    done = 0
    for p, issues in zip(allp, allis):
        if any(lv == "×" for lv, _ in issues) and not a.force:
            rows.append((p, issues, "没出，先改"))
            continue
        _, front, _, o, low = write_one(p, a, folder, issues, a4, prefix="x")
        done += 1
        rows.append((p, issues, "已出"))
    allv = folder / "通讯录" / "全部联系人.vcf"
    if done:
        allv.write_bytes("".join(vcard(p, nl="\r\n") for p, _, st in rows if st == "已出").encode("utf-8"))
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "核对"
    ws.append(["姓名", "职务", "手机", "电话", "邮箱", "状态", "问题"])
    for p, issues, st in rows:
        ws.append([p["name"], p["title"], " / ".join(s for s, _ in p["mobiles"]), " / ".join(s for s, _ in p["tels"]),
                   p["email"], st, "\n".join(f"{lv} {m.split('：', 1)[-1]}" for lv, m in issues)])
        if st != "已出":
            ws.cell(ws.max_row, 6).fill = PatternFill("solid", fgColor="F8D7DA")
    for col, wd in zip("ABCDEFG", (10, 14, 16, 18, 26, 10, 60)):
        ws.column_dimensions[col].width = wd
    for r in ws.iter_rows(min_row=2):
        r[6].alignment = Alignment(wrap_text=True, vertical="top")
    for cell in ws[1]:
        cell.font = Font(bold=True)
    xf = folder / "核对表.xlsx"
    wb.save(str(xf))
    print(f"{a.style}样式，名单 {len(allp)} 人，出了 {done} 人")
    for p, issues, st in rows:
        if issues or st != "已出":
            print(f"  {p['name']}：{st}" if st != "已出" else f"  {p['name']}：")
            show_issues(issues, "    ")
    if done < len(allp):
        print("有「×」的没出：改好名单再跑一次，或确定没问题加 --force")
    print(f"\n印刷文件：{folder / '印刷文件'}（一人一个 PDF）")
    print(f"预览：{folder / '预览'}；电子名片：{folder / '电子名片'}")
    if done:
        print(f"通讯录：{allv}（一次导入全部人）")
    print(f"核对表：{xf}")
    if a4 is not None and a4:
        f = folder / "A4拼版.pdf"
        w, h = R.SIZES[a.size][:2]
        if a.style == "竖版":
            w, h = h, w
        n = pdf_a4(f, a4, w, h)
        print(f"A4 拼版（每人一页正面一页反面，一页 {n} 张）：{f}")
    return 0


DEMO = {"name": "林知夏", "en": "Lin Zhixia", "title": "市场总监", "company": "青禾文化传媒有限公司", "dept": "",
        "phone": "13812345678", "tel": "021-62345678", "email": "linzhixia@qinghe.example",
        "wechat": "", "web": "www.qinghe.example", "address": "上海市徐汇区漕溪北路 88 号 12 楼", "slogan": "让好内容被看见"}


def cmd_styles(a):
    from PIL import Image, ImageDraw
    set_font(a.font)
    raw = {**DEMO, **{k: v for k, v in from_args(a).items() if v}}
    p, issues = prepare(raw)
    tiles = []
    for st in R.STYLES:
        a.style = st
        front, bk, o, low = render(p, a, 300, [])
        tiles.append((st, front.trimmed(), bk.trimmed() if bk else None))
    tw = 560
    pad = 36
    cells = []
    for st, f, b in tiles:
        r = tw / max(f.width, f.height) if st == "竖版" else tw / f.width
        f2 = f.resize((int(f.width * r), int(f.height * r)))
        b2 = b.resize((int(b.width * r), int(b.height * r))) if b else None
        cells.append((st, f2, b2))
    cw = 2 * tw + 3 * pad
    heights = [max(f.height, b.height if b else 0) + 90 for _, f, b in cells]
    cols = 2
    rows = (len(cells) + 1) // 2
    rh = [max(heights[i * 2:(i + 1) * 2]) for i in range(rows)]
    W, H = cols * cw + pad, sum(rh) + pad * (rows + 1) + 40
    img = Image.new("RGB", (W, H), (232, 234, 238))
    d = ImageDraw.Draw(img)
    y = pad
    for i in range(rows):
        for j in range(cols):
            k = i * 2 + j
            if k >= len(cells):
                continue
            st, f, b = cells[k]
            x = pad + j * cw
            d.text((x, y + 30), f"{st}：{R.STYLES[st]}", font=F("bold", 30), fill=INK, anchor="ls")
            img.paste(f, (x, y + 56))
            if b:
                img.paste(b, (x + f.width + pad, y + 56))
        y += rh[i] + pad
    out = Path(a.out).expanduser() if a.out else hk.new_path(Path("名片样式一览.png"))
    img.save(str(out))
    print(f"6 种样式（左边正面、右边反面）：{out}")
    for st, desc in R.STYLES.items():
        print(f"  {st}：{desc}")
    print("配色：" + "、".join(R.COLORS) + "，或者 --color #1E4AA0")
    return 0


def cmd_sample(a):
    from PIL import Image, ImageDraw
    from openpyxl import Workbook
    folder = Path(a.out or "名片示例").expanduser()
    folder.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.append(["姓名", "英文名", "职务", "部门", "手机", "邮箱", "微信"])
    ws.append(["林知夏", "Lin Zhixia", "市场总监", "市场部", "13812345678", "linzhixia@qinghe.example", ""])
    ws.append(["周远航", "", "高级设计师", "设计部", "139 0000 1234", "zhouyuanhang@qinghe.example", "zyh_design"])
    ws.append(["欧阳晴", "", "客户经理", "销售部", "1371234567", "ouyangqing@qinghe.con", ""])
    for col, wd in zip("ABCDEFG", (10, 12, 12, 10, 16, 30, 12)):
        ws.column_dimensions[col].width = wd
    lf = folder / "员工名单.xlsx"
    wb.save(str(lf))
    logo = Image.new("RGBA", (600, 600), (0, 0, 0, 0))
    d = ImageDraw.Draw(logo)
    d.ellipse([40, 40, 560, 560], fill=(31, 94, 74, 255))
    d.polygon([(300, 130), (440, 420), (160, 420)], fill=(255, 255, 255, 255))
    d.ellipse([255, 300, 345, 390], fill=(31, 94, 74, 255))
    gf = folder / "示例标志.png"
    logo.save(str(gf))
    print(f"示例名单：{lf}（3 人，第 3 个故意写错了手机号和邮箱）")
    print(f"示例标志：{gf}")
    print(f'试一下：make --name 林知夏 --title 市场总监 --company 青禾文化传媒有限公司 --phone 13812345678 '
          f'--logo "{gf}" --color 墨绿')
    print(f'　　　　batch "{lf}" --company 青禾文化传媒有限公司 --tel 021-62345678 --logo "{gf}" --style 商务 --a4')
    return 0


def doctor():
    import PIL
    print(f"Python {sys.version.split()[0]}，Pillow {PIL.__version__}")
    for mod in ("segno", "reportlab", "openpyxl"):
        try:
            m = __import__(mod)
            print(f"{mod} {getattr(m, '__version__', getattr(m, 'Version', ''))}")
        except ImportError:
            print(f"{mod}：没装")
    for k in ("bold", "regular"):
        try:
            print(f"中文字体（{'粗' if k == 'bold' else '细'}）：{font_path(k)[0]}")
        except hk.UserError:
            print("中文字体：没找到（用 --font 指定）")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def add_info(c, need_name=False):
    c.add_argument("--name", help="姓名")
    c.add_argument("--en", help="英文名或拼音")
    c.add_argument("--title", help="职务")
    c.add_argument("--company", help="公司")
    c.add_argument("--dept", help="部门")
    c.add_argument("--phone", help="手机，几个用 / 隔开")
    c.add_argument("--tel", help="座机或 400 电话")
    c.add_argument("--email", help="邮箱")
    c.add_argument("--wechat", help="微信号")
    c.add_argument("--web", help="网址")
    c.add_argument("--address", help="地址")
    c.add_argument("--slogan", help="一句话介绍、主营业务，放反面")


def add_look(c):
    c.add_argument("--style", default="简约", help="、".join(R.STYLES))
    c.add_argument("--color", help="主色：" + "、".join(R.COLORS) + "，或 #1E4AA0")
    c.add_argument("--size", default="90x54", choices=list(R.SIZES), help="成品尺寸，默认 90x54")
    c.add_argument("--bleed", type=float, default=R.BLEED, help="出血每边几毫米，默认 2（印厂要 3 就写 3）")
    c.add_argument("--logo", help="标志图片，透明底 PNG 最好")
    c.add_argument("--qr", help="二维码放 front（正面）/ back（反面，默认）/ none（不要）")
    c.add_argument("--qr-lite", action="store_true", help="二维码只放姓名、电话、公司、邮箱，格子少好扫")
    c.add_argument("--qr-image", help="不用通讯录二维码，放自己的二维码图（比如微信二维码截图）")
    c.add_argument("--qr-caption", help="自己的二维码下面写什么，默认「扫码加微信」")
    c.add_argument("--a4", action="store_true", help="另出 A4 拼版 PDF，自己打印裁")
    c.add_argument("--force", action="store_true", help="有「×」也照样出")
    c.add_argument("--font", help="字体文件路径")
    c.add_argument("--out", help="输出到哪")


def main(argv=None):
    p = argparse.ArgumentParser(prog="card.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("make", help="出一个人的名片")
    add_info(c)
    add_look(c)
    c = s.add_parser("batch", help="按名单批量出名片")
    c.add_argument("list", help="名单 .xlsx / .csv / .txt")
    add_info(c)
    add_look(c)
    c = s.add_parser("check", help="只核对名单里的号码、邮箱")
    c.add_argument("list")
    add_info(c)
    c = s.add_parser("styles", help="出 6 种样式的预览图")
    add_info(c)
    add_look(c)
    c = s.add_parser("sample", help="出示例名单和标志")
    c.add_argument("--out")
    return hk.run(p, {"make": cmd_make, "batch": cmd_batch, "check": cmd_check, "styles": cmd_styles,
                      "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
