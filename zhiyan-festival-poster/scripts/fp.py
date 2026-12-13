"""节日海报：查节日、节气的日期和放假安排，本机画节日海报（朋友圈、竖版、方图、横版），带门店名、活动、二维码，核对海报文字。
本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import datetime as dt
import os
import random
import re
import sys
from pathlib import Path

import hk_route as hk
import fp_rules as R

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
SIZES = {"朋友圈": (1080, 1920), "竖版": (1242, 1660), "方图": (1080, 1080), "横版": (1920, 1080), "A4": (2480, 3508)}
MOTIFS = ("sun", "lantern", "moon", "heart", "snow", "hill", "dots", "none")
NO_HEAD = set("，。、；：！？）」』》,.;:!?)")
_cache = {}


def font_path(kind, custom=None):
    if custom:
        if not os.path.exists(custom):
            raise hk.UserError(f"字体文件不存在：{custom}")
        return custom, 0
    for p, i in FONTS[kind] + FONTS["serif"] + FONTS["sans"]:
        if os.path.exists(p):
            return p, i
    raise hk.UserError("电脑上没找到中文字体，用 --font 指定一个 .ttf / .ttc / .otf 字体文件")


def F(kind, size, custom=None):
    from PIL import ImageFont
    key = (kind, int(size), custom)
    if key not in _cache:
        p, i = font_path(kind, custom)
        _cache[key] = ImageFont.truetype(p, max(8, int(size)), index=i)
    return _cache[key]


def wrap(font, s, width):
    out = []
    for para in s.split("\n"):
        line = ""
        for ch in para:
            if line and font.getlength(line + ch) > width and ch not in NO_HEAD:
                out.append(line)
                line = ch
            else:
                line += ch
        out.append(line)
    return out


def rgb(c):
    from PIL import ImageColor
    return ImageColor.getrgb(c)


def dark(c):
    r, g, b = rgb(c)[:3]
    return 0.299 * r + 0.587 * g + 0.114 * b < 128


def gradient(w, h, c1, c2):
    from PIL import Image
    top = Image.new("RGB", (w, h), c1)
    bot = Image.new("RGB", (w, h), c2)
    return Image.composite(bot, top, Image.linear_gradient("L").resize((w, h)))


# ---------------------------------------------------------------- 图案

def edge_points(rng, W, H, n):
    out = []
    while len(out) < n:
        x, y = rng.uniform(0, W), rng.uniform(0, H)
        if W * .14 < x < W * .86 and H * .26 < y < H * .74:
            continue
        out.append((x, y))
    return out


def motif(img, kind, th, seed):
    from PIL import Image, ImageDraw
    W, H = img.size
    m = min(W, H)
    rng = random.Random(seed)
    lay = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    d = ImageDraw.Draw(lay)
    acc, fg = rgb(th["acc"]), rgb(th["fg"])
    light = dark(th["bg"][0])
    if kind == "sun":
        import math
        cx, cy, r = (W / 2, H * .2, m * .12) if H > W * 1.2 else (W * .1, H * .1, m * .14)
        for i in range(24):
            a = i * math.pi / 12
            a1, a2 = a - .05, a + .05
            d.polygon([(cx + r * 1.25 * math.cos(a1), cy + r * 1.25 * math.sin(a1)),
                       (cx + r * 2.1 * math.cos(a), cy + r * 2.1 * math.sin(a)),
                       (cx + r * 1.25 * math.cos(a2), cy + r * 1.25 * math.sin(a2))], fill=acc + (70,))
        d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=acc + (150,))
    elif kind == "moon":
        cx, cy, r = (W * .72, H * .19, m * .15) if H > W * 1.2 else (W * .84, H * .2, m * .12)
        for i in range(6, 0, -1):
            rr = r * (1 + i * .12)
            d.ellipse([cx - rr, cy - rr, cx + rr, cy + rr], fill=(255, 240, 200, 10))
        d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=(255, 243, 205, 235))
        for _ in range(5):
            x, y, s = cx + rng.uniform(-.6, .5) * r, cy + rng.uniform(-.5, .6) * r, rng.uniform(.08, .18) * r
            d.ellipse([x - s, y - s * .7, x + s, y + s * .7], fill=(226, 208, 160, 235))
        for x, y in edge_points(rng, W, H, 26):
            s = rng.uniform(1.5, 4) * m / 1080
            d.ellipse([x - s, y - s, x + s, y + s], fill=(255, 246, 220, rng.randint(120, 230)))
    elif kind == "lantern":
        dk = rgb(th["bg"][1])
        for cx, top, sc in ((W * .14, 0, 1.0), (W * .86, 0, 1.0), (W * .27, 0, .72), (W * .73, 0, .72)):
            w, h = m * .15 * sc, m * .13 * sc
            cy = top + m * (.17 if sc == 1 else .11) + h / 2
            d.line([(cx, top), (cx, cy - h / 2)], fill=acc + (255,), width=max(2, int(m / 400)))
            d.rectangle([cx - w * .22, cy - h / 2 - h * .1, cx + w * .22, cy - h / 2 + h * .04], fill=acc + (255,))
            d.ellipse([cx - w / 2, cy - h / 2, cx + w / 2, cy + h / 2], fill=acc + (255,))
            for k in (-.3, 0, .3):
                ww = abs(k) * w
                if ww:
                    d.arc([cx - ww, cy - h / 2, cx + ww, cy + h / 2], 0, 360, fill=dk + (200,), width=max(2, int(m / 500)))
                else:
                    d.line([(cx, cy - h / 2), (cx, cy + h / 2)], fill=dk + (200,), width=max(2, int(m / 500)))
            d.rectangle([cx - w * .22, cy + h / 2 - h * .04, cx + w * .22, cy + h / 2 + h * .1], fill=acc + (255,))
            for k in range(-2, 3):
                x = cx + k * w * .05
                d.line([(x, cy + h / 2 + h * .1), (x, cy + h / 2 + h * .5)], fill=acc + (220,), width=max(1, int(m / 700)))
    elif kind == "heart":
        for x, y in edge_points(rng, W, H, 16):
            s = rng.uniform(.025, .06) * m
            col = (acc if rng.random() < .6 else fg) + (rng.randint(60, 150),)
            d.ellipse([x - s, y - s * .5, x, y + s * .5], fill=col)
            d.ellipse([x, y - s * .5, x + s, y + s * .5], fill=col)
            d.polygon([(x - s * .97, y + s * .12), (x + s * .97, y + s * .12), (x, y + s * 1.15)], fill=col)
    elif kind == "snow":
        import math
        col = (255, 255, 255) if light else acc
        for x, y in edge_points(rng, W, H, 22):
            s = rng.uniform(.012, .04) * m
            a0 = rng.uniform(0, math.pi)
            al = rng.randint(90, 200)
            for k in range(6):
                a = a0 + k * math.pi / 3
                ex, ey = x + s * math.cos(a), y + s * math.sin(a)
                d.line([(x, y), (ex, ey)], fill=col + (al,), width=max(1, int(s / 9)))
                for t in (.55,):
                    bx, by = x + s * t * math.cos(a), y + s * t * math.sin(a)
                    for b in (a + .6, a - .6):
                        d.line([(bx, by), (bx + s * .3 * math.cos(b), by + s * .3 * math.sin(b))], fill=col + (al,), width=max(1, int(s / 12)))
    elif kind == "hill":
        import math
        for k, (base, amp, al) in enumerate(((.70, .07, 28), (.77, .06, 42), (.85, .05, 60))):
            ph = rng.uniform(0, 6.28)
            pts = [(0, H)]
            for i in range(41):
                x = W * i / 40
                y = H * base - H * amp * (math.sin(i / 40 * 6.28 * (1 + k * .4) + ph) * .6 + math.sin(i / 40 * 15 + ph * 2) * .25)
                pts.append((x, y))
            pts.append((W, H))
            d.polygon(pts, fill=fg + (al,))
    elif kind == "dots":
        for x, y in edge_points(rng, W, H, 34):
            s = rng.uniform(.006, .022) * m
            col = (acc if rng.random() < .6 else fg) + (rng.randint(60, 170),)
            d.ellipse([x - s, y - s, x + s, y + s], fill=col)
    e = m * .035
    d.rectangle([e, e, W - e, H - e], outline=acc + (150,), width=max(2, int(m / 360)))
    img.paste(Image.alpha_composite(img.convert("RGBA"), lay).convert("RGB"))


# ---------------------------------------------------------------- 画海报

def text_c(d, W, y, s, fnt, col, spacing=0):
    tw = fnt.getlength(s) + spacing * max(0, len(s) - 1)
    x = (W - tw) / 2
    if spacing:
        for ch in s:
            d.text((x, y), ch, font=fnt, fill=col)
            x += fnt.getlength(ch) + spacing
    else:
        d.text((x, y), s, font=fnt, fill=col)


def draw(p):
    """p：title line top date hol shop info qr theme motif size font seed"""
    from PIL import Image, ImageDraw
    W, H = SIZES[p["size"]]
    th = R.THEMES[p["theme"]]
    u = min(W, H) / 1080
    img = gradient(W, H, *th["bg"])
    motif(img, p["motif"], th, p["seed"])
    d = ImageDraw.Draw(img)
    cf = p.get("font")
    pad = W * .09
    width = W - 2 * pad
    # 顶部小字
    if p["top"]:
        fnt = F("sans", 34 * u, cf)
        text_c(d, W, H * .045 + 26 * u, p["top"], fnt, th["sub"], spacing=4 * u)
    # 底部：店名、信息、二维码
    qr = None
    qs = 0
    if p.get("qr"):
        qr = Image.open(p["qr"]).convert("RGB")
        qs = int(min(W, H) * (.2 if H >= W else .24))
    foot = []
    if p["shop"]:
        foot.append(("title", 54, p["shop"], th["fg"]))
    for x in p["info"]:
        foot.append(("sans", 30, x, th["sub"]))
    fw = width - (qs + 30 * u if qr else 0)
    flines = []
    for kind, sz, s, col in foot:
        fnt = F(kind, sz * u, cf)
        for ln in wrap(fnt, s, fw):
            flines.append((fnt, ln, col, sz * u * 1.5))
    fh = max(sum(x[3] for x in flines), qs)
    bottom = H - H * .045 - 40 * u
    if flines or qr:
        y0 = bottom - fh
        if qr:
            y = y0 + (fh - sum(x[3] for x in flines)) / 2
            for fnt, ln, col, lh in flines:
                d.text((pad, y + lh * .15), ln, font=fnt, fill=col)
                y += lh
            bx = int(W - pad - qs)
            by = int(y0 + (fh - qs) / 2)
            m = int(qs * .06)
            d.rectangle([bx - m, by - m, bx + qs + m, by + qs + m], fill="#FFFFFF")
            img.paste(qr.resize((qs, qs)), (bx, by))
        else:
            y = y0
            for fnt, ln, col, lh in flines:
                text_c(d, W, y + lh * .15, ln, fnt, col)
                y += lh
        sep = y0 - 34 * u
        d.line([(W / 2 - 120 * u, sep), (W / 2 + 120 * u, sep)], fill=th["acc"], width=max(1, int(2 * u)))
        mid_bottom = sep - 30 * u
    else:
        mid_bottom = bottom
    mid_top = H * .045 + 100 * u
    if p["motif"] in ("sun", "moon", "lantern") and H > W * 1.2:
        mid_top = H * .3
    # 中间：标题、文案、日期、放假
    avail = mid_bottom - mid_top
    for sc in [1 - i * .07 for i in range(12)]:
        blocks = []
        t = p["title"]
        tsz = min(260 * u * sc, width * .92 / max(len(t), 1) / 1.1, avail * .42)
        tf = F("title", tsz, cf)
        tl = wrap(tf, t, width) if tf.getlength(t) > width else [t]
        for ln in tl:
            blocks.append(("t", tf, ln, th["fg"], tsz * 1.25, tsz * .12))
        if p["line"]:
            lf = F("serif", 64 * u * sc, cf)
            blocks.append(("g", None, "", None, 40 * u * sc, 0))
            for ln in wrap(lf, p["line"], width):
                blocks.append(("l", lf, ln, th["fg"], 64 * u * sc * 1.5, 6 * u * sc))
        if p["date"]:
            df = F("sans", 38 * u * sc, cf)
            blocks.append(("g", None, "", None, 34 * u * sc, 0))
            for ln in wrap(df, p["date"], width):
                blocks.append(("d", df, ln, th["sub"], 38 * u * sc * 1.5, 0))
        if p["hol"]:
            hf = F("sans", 32 * u * sc, cf)
            blocks.append(("g", None, "", None, 40 * u * sc, 0))
            for ln in p["hol"]:
                for x in wrap(hf, ln, width - 80 * u):
                    blocks.append(("h", hf, x, th["sub"], 32 * u * sc * 1.6, 0))
        tot = sum(b[4] for b in blocks)
        if tot <= avail:
            break
    y = mid_top + max(0, (avail - tot) / 2) - (tot * .04 if not p["hol"] else 0)
    hb = [b for b in blocks if b[0] == "h"]
    if hb:
        hy = y + sum(b[4] for b in blocks[:blocks.index(hb[0])])
        hw = max(b[1].getlength(b[2]) for b in hb) + 70 * u
        hh = sum(b[4] for b in hb)
        d.rounded_rectangle([W / 2 - hw / 2, hy - 18 * u, W / 2 + hw / 2, hy + hh + 6 * u], radius=int(18 * u),
                            outline=th["acc"], width=max(1, int(2 * u)))
    for kind, fnt, s, col, lh, sp in blocks:
        if fnt:
            text_c(d, W, y + (lh - fnt.size) / 2 - fnt.size * .08, s, fnt, col, spacing=sp)
        y += lh
    return img


# ---------------------------------------------------------------- 参数整理

def parse_date(s):
    s = (s or "").strip()
    m = re.fullmatch(r"(\d{4})[-./年](\d{1,2})[-./月](\d{1,2})日?", s)
    if m:
        return dt.date(int(m[1]), int(m[2]), int(m[3]))
    m = re.fullmatch(r"(\d{1,2})[-./月](\d{1,2})日?", s)
    if m:
        return dt.date(dt.date.today().year, int(m[1]), int(m[2]))
    raise hk.UserError(f"日期写成 2026-10-01 或 10月1日：{s}")


def today(a):
    return parse_date(a.start) if getattr(a, "start", None) else dt.date.today()


def resolve(a):
    """返回 (节日名, 日期, 用户写的日期, 是不是认识的节日)"""
    given = parse_date(a.date) if a.date else None
    try:
        n, d = R.find(a.name, start=today(a), year=a.year)
        return n, d, given, True
    except hk.UserError:
        if not given:
            raise
        return a.name.strip(), given, None, False


def build(a, name, d, known, given=None):
    title = a.title or (R.SHOW.get(name, name) if known else name)
    line = a.line if a.line is not None else (R.default_line(name) if known else "")
    tn, mt = R.theme_of(name) if known else ("白", "dots")
    if a.theme:
        if a.theme not in R.THEMES:
            raise hk.UserError(f"配色写：{'、'.join(R.THEMES)}")
        tn = a.theme
    if a.motif:
        if a.motif not in MOTIFS:
            raise hk.UserError(f"图案写：{'、'.join(MOTIFS)}")
        mt = a.motif
    if mt in ("", "none"):
        mt = "none"
    if a.size not in SIZES:
        raise hk.UserError(f"尺寸写：{'、'.join(SIZES)}")
    top = ""
    if not a.no_date:
        top = f"{d.year} · " + ("二十四节气 · " + name if name in R.JIEQI else R.lunar_text(d))
    date = "" if a.no_date else f"{d.month}月{d.day}日 {R.week(d)}" + (f" · {R.lunar_text(d)}" if name in R.JIEQI else "")
    hol = R.holiday_lines(name, d) if a.holiday and known else []
    if a.holiday and known and not hol and name in R.OFFICIAL:
        print(f"提醒：没查到 {d.year} 年{title}的放假安排（不是法定节假日，或者国务院还没发通知），海报里不写放假")
    if a.qr:
        a.qr = str(hk.need_file(a.qr, ".png", ".jpg", ".jpeg", ".webp", ".bmp"))
    if a.font:
        font_path("serif", a.font)
    p = {"title": title, "line": line, "top": top, "date": date, "hol": hol, "shop": a.shop or "",
         "info": [x for x in (a.info or []) if x.strip()], "qr": a.qr, "theme": tn, "motif": mt, "size": a.size,
         "font": a.font, "seed": f"{name}{d}"}
    issues = R.check(name, [title, line, a.shop] + p["info"] + list(a.text or []), given=given, real=d if known else None,
                     has_qr=bool(a.qr))
    return p, issues


def show(issues):
    for lv, msg, tip in issues:
        print(f"  {lv} {msg}" + (f"：{tip}" if tip else ""))


def out_dir(a):
    return Path(a.out).expanduser() if a.out else Path(".")


# ---------------------------------------------------------------- 命令

def cmd_days(a):
    st = today(a)
    rows = R.upcoming(st, a.days)
    if not rows:
        print(f"从 {st} 起 {a.days} 天里没有节日、节气")
        return 0
    print(f"从 {st} 起 {a.days} 天的节日、节气：\n")
    for d, n in rows:
        h = R.holiday(n, d)
        tag = "  放假" if h and h[0] and d in h[0] else ""
        kind = "节气" if n in R.JIEQI else "节日"
        print(f"  {f'{d.month}月{d.day}日':<6} {R.week(d)}  {R.lunar_text(d):<8} {kind}  {R.SHOW.get(n, n)}{tag}"
              + ("" if R.default_line(n) else "  （没有默认文案，用 --line 写）"))
    print("\n出海报：make 节日名；一次出这段时间的全部：batch --days 天数")
    return 0


def cmd_when(a):
    n, d = R.find(a.name, start=today(a), year=a.year)
    print(f"{R.SHOW.get(n, n)}：{d.year}年{d.month}月{d.day}日 {R.week(d)}，{R.lunar_text(d)}" +
          (f"，还有 {(d - dt.date.today()).days} 天" if d >= dt.date.today() else ""))
    for x in R.holiday_lines(n, d):
        print(f"  {x}")
    if n in R.OFFICIAL and not R.holiday(n, d):
        print(f"  {d.year} 年的放假安排还没查到：国务院办公厅一般在前一年 11 月前后发通知，以通知为准")
    return 0


def cmd_holidays(a):
    y = a.year or dt.date.today().year
    if not R.has_table(y):
        raise hk.UserError(f"没有 {y} 年的放假安排：国务院办公厅一般在前一年 11 月前后发通知")
    print(f"{y} 年法定节假日放假安排（以国务院办公厅通知为准）：\n")
    for n in R.OFFICIAL:
        try:
            _, d = R.find(n, year=y)
        except hk.UserError:
            continue
        ls = R.holiday_lines(n, d)
        print(f"  {R.SHOW.get(n, n)}（{d.month}月{d.day}日）：" + ("；".join(ls) if ls else "没查到"))
    return 0


def cmd_make(a):
    from PIL import Image  # noqa: F401
    name, d, given, known = resolve(a)
    p, issues = build(a, name, d, known, given)
    img = draw(p)
    fn = f"{p['title']}-{d.isoformat()}-{a.size}.png"
    out = hk.new_path(Path(a.out).expanduser() if a.out and a.out.lower().endswith((".png", ".jpg")) else out_dir(a) / fn)
    out.parent.mkdir(parents=True, exist_ok=True)
    img.save(out, quality=95)
    print(f"海报：{out}（{SIZES[a.size][0]}×{SIZES[a.size][1]}，配色「{p['theme']}」，图案 {p['motif']}）")
    print(f"{p['title']}：{d.year}年{d.month}月{d.day}日 {R.week(d)}，{R.lunar_text(d)}" + ("" if known else "（不是认识的节日，按 --date 画）"))
    if issues:
        print("")
        show(issues)
    bad = sum(1 for x in issues if x[0] == "✘")
    if bad:
        print(f"{bad} 个要改，海报已经按现在的文字出了，改完再出一次")
    return 0


def cmd_batch(a):
    st = today(a)
    rows = [(d, n) for d, n in R.upcoming(st, a.days) if R.default_line(n)]
    if a.only:
        want = {R.norm(x) for x in re.split(r"[,，、\s]+", a.only) if x}
        rows = [(d, n) for d, n in rows if n in want]
    if a.skip_jieqi:
        rows = [(d, n) for d, n in rows if n not in R.JIEQI]
    if not rows:
        raise hk.UserError(f"从 {st} 起 {a.days} 天里没有能出海报的节日、节气")
    od = out_dir(a)
    od.mkdir(parents=True, exist_ok=True)
    nbad = 0
    for d, n in rows:
        a.title, a.line, a.date = None, None, None
        p, issues = build(a, n, d, True)
        out = hk.new_path(od / f"{d.isoformat()}-{p['title']}-{a.size}.png")
        draw(p).save(out, quality=95)
        mark = "  " + "；".join(x[1] for x in issues if x[0] == "✘") if any(x[0] == "✘" for x in issues) else ""
        nbad += bool(mark)
        print(f"  {f'{d.month}月{d.day}日':<6} {R.week(d)}  {p['title']:<6} → {out.name}{mark}")
    print(f"\n共 {len(rows)} 张，放在 {od.resolve()}。清明、公祭日这类日子不搞促销，发之前看一眼文字。")
    if a.holiday:
        print("放假安排只写在有国家放假的节日上。")
    return 1 if nbad else 0


def cmd_check(a):
    texts = list(a.text or [])
    if a.file:
        texts += hk.read_text(hk.need_file(a.file, ".txt", ".md", ".docx")).splitlines()
    if not texts:
        raise hk.UserError("写要核对的文字：--text \"…\"（可以写几次），或者 --file 文案.txt")
    known, d, given = False, None, parse_date(a.date) if a.date else None
    try:
        name, d = R.find(a.name, start=today(a), year=a.year)
        known = True
    except hk.UserError:
        name = a.name.strip()
    issues = R.check(name, texts, given=given, real=d, has_qr=a.qr)
    if known:
        print(f"{R.SHOW.get(name, name)}：{d.year}年{d.month}月{d.day}日 {R.week(d)}，{R.lunar_text(d)}")
        for x in R.holiday_lines(name, d):
            print(f"  {x}")
    print(f"核对 {len([x for x in texts if x.strip()])} 行文字：")
    if not issues:
        print("  没发现问题。")
    show(issues)
    bad = sum(1 for x in issues if x[0] == "✘")
    print(f"\n{bad} 个要改，{len(issues) - bad} 个提醒。机器只查常见的写法问题，商品宣传以广告法、市场监管部门的规定为准。")
    return 1 if bad else 0


def cmd_themes(a):
    print("配色（--theme）：")
    for k, v in R.THEMES.items():
        used = [R.SHOW.get(n, n) for n, (t, _) in R.FEST_THEME.items() if t == k]
        print(f"  {k:<4} 底色 {v['bg'][0]}→{v['bg'][1]}，字 {v['fg']}" + (f"（{'、'.join(used[:6])}默认用）" if used else ""))
    print("\n节气默认按季节用 春 / 夏 / 秋 / 冬。")
    print("图案（--motif）：sun 太阳光芒、lantern 灯笼、moon 圆月、heart 爱心、snow 雪花、hill 山峦、dots 彩点、none 不要")
    print("尺寸（--size）：" + "、".join(f"{k} {w}×{h}" for k, (w, h) in SIZES.items()))
    return 0


def doctor():
    import PIL
    import lunar_python  # noqa: F401
    print(f"Python {sys.version.split()[0]}，Pillow {PIL.__version__}，lunar_python 可用")
    try:
        p, i = font_path("title")
        print(f"中文字体：{p}")
    except hk.UserError as e:
        print(f"✘ {e}")
        return 1
    y = dt.date.today().year
    print("放假安排：" + "、".join(f"{x} 年{'有' if R.has_table(x) else '没有'}" for x in (y, y + 1)))
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def add_look(c):
    c.add_argument("--title", help="大标题，默认节日名")
    c.add_argument("--line", help="一句文案，默认按节日给；写空字符串就不要")
    c.add_argument("--shop", help="店名、单位名，写在底部")
    c.add_argument("--info", action="append", help="底部信息（活动、地址、电话），可以写几次")
    c.add_argument("--text", action="append", help="另外要核对的文字")
    c.add_argument("--size", default="朋友圈", help="、".join(SIZES))
    c.add_argument("--theme", help="配色，themes 命令看")
    c.add_argument("--motif", help="图案：" + "、".join(MOTIFS))
    c.add_argument("--qr", help="二维码图片")
    c.add_argument("--font", help="字体文件")
    c.add_argument("--holiday", action="store_true", help="写上放假安排")
    c.add_argument("--no-date", action="store_true", help="不写日期")
    c.add_argument("--start", help="从哪天起找下一次（默认今天）")
    c.add_argument("--out", help="文件夹，make 也可以写 .png 文件名")


def main(argv=None):
    p = argparse.ArgumentParser(prog="fp.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("days", help="接下来有哪些节日、节气")
    c.add_argument("--days", type=int, default=60)
    c.add_argument("--start")
    c = s.add_parser("when", help="某个节日是哪天、放几天假")
    c.add_argument("name")
    c.add_argument("--year", type=int)
    c.add_argument("--start")
    c = s.add_parser("holidays", help="一年的法定节假日放假安排")
    c.add_argument("year", nargs="?", type=int)
    c = s.add_parser("make", help="出一张节日海报")
    c.add_argument("name")
    c.add_argument("--year", type=int)
    c.add_argument("--date", help="不是节日（店庆、开业）时写日期；写了节日也会核对日期对不对")
    add_look(c)
    c = s.add_parser("batch", help="一次出一段时间里每个节日、节气的海报")
    c.add_argument("--days", type=int, default=90)
    c.add_argument("--only", help="只出这几个，逗号隔开")
    c.add_argument("--skip-jieqi", action="store_true", help="不出节气")
    add_look(c)
    c = s.add_parser("check", help="核对海报文字")
    c.add_argument("name")
    c.add_argument("--text", action="append")
    c.add_argument("--file")
    c.add_argument("--date", help="海报上写的节日日期")
    c.add_argument("--year", type=int)
    c.add_argument("--start")
    c.add_argument("--qr", action="store_true", help="海报上有二维码")
    s.add_parser("themes", help="配色、图案、尺寸")
    return hk.run(p, {"days": cmd_days, "when": cmd_when, "holidays": cmd_holidays, "make": cmd_make, "batch": cmd_batch,
                      "check": cmd_check, "themes": cmd_themes}, argv)


if __name__ == "__main__":
    sys.exit(main())
