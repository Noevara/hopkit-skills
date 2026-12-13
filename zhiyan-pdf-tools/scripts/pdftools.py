"""PDF 工具箱：合并、拆分、取页、删页、调顺序、旋转、压缩、转图片、图片转 PDF、加水印、加页码、盖章签名、
加密和去密码（要知道密码）、取文字、转 Word。全部在本机做，原文件不动，不联网、不要 Key、免费。"""
from __future__ import annotations

import argparse
import glob
import io
import os
import platform
import re
import sys
from pathlib import Path

import hk_route as hk

IMG = (".jpg", ".jpeg", ".png", ".bmp", ".webp", ".tif", ".tiff", ".heic")
CN_FONTS = ["/System/Library/Fonts/STHeiti Medium.ttc", "/System/Library/Fonts/Supplemental/Songti.ttc",
            "/Library/Fonts/Arial Unicode.ttf", r"\Fonts\msyh.ttc", r"\Fonts\simhei.ttf", r"\Fonts\simsun.ttc",
            "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc",
            "/usr/share/fonts/truetype/droid/DroidSansFallbackFull.ttf"]
SIZES = {"A4": (595, 842), "A3": (842, 1191), "A5": (420, 595), "B5": (499, 709), "Letter": (612, 792)}
CM = 72 / 2.54


def human(n):
    for u in ("B", "KB", "MB", "GB"):
        if n < 1024 or u == "GB":
            return f"{n:.0f} {u}" if u == "B" else f"{n:.1f} {u}"
        n /= 1024


def natural(s):
    return [int(x) if x.isdigit() else x for x in re.split(r"(\d+)", str(s))]


def reader(p, password=None):
    from pypdf import PdfReader
    f = hk.need_file(p, ".pdf")
    try:
        r = PdfReader(str(f))
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"打不开「{f.name}」：文件可能损坏（{str(e)[:60]}）") from None
    if r.is_encrypted:
        ok = False
        for pw in ([password] if password else []) + [""]:
            try:
                if r.decrypt(pw):
                    ok = True
                    break
            except Exception:  # noqa: BLE001
                pass
        if not ok:
            raise hk.UserError(f"「{f.name}」设了打开密码：知道密码的话加 --password 再来；不知道密码的没法处理")
    return f, r


def pages(spec, n):
    """1-3,5,8-end、last、odd、even；按写的顺序，可以重复"""
    if not spec:
        return list(range(1, n + 1))
    out = []
    for part in re.split(r"[,，、\s]+", spec.strip()):
        if not part:
            continue
        low = part.lower()
        if low in ("odd", "奇数"):
            out += list(range(1, n + 1, 2))
            continue
        if low in ("even", "偶数"):
            out += list(range(2, n + 1, 2))
            continue
        m = re.fullmatch(r"(\d+|last|end|末)(?:[-~－到](\d+|end|last|末))?", low)
        if not m:
            raise hk.UserError(f"页码写法不对：{part}（例：1-3,5,8-end；last 是最后一页；odd、even 是奇数页、偶数页）")
        a = n if m[1] in ("last", "end", "末") else int(m[1])
        b = n if m[2] in ("end", "last", "末") else int(m[2] or a)
        if not (1 <= a <= n and 1 <= b <= n):
            raise hk.UserError(f"页码超出范围：{part}（这份 PDF 有 {n} 页）")
        out += list(range(a, b + 1)) if a <= b else list(range(a, b - 1, -1))
    return out


def out_path(a, src, suffix, ext=".pdf"):
    if getattr(a, "out", None):
        o = Path(a.out).expanduser()
        if o.suffix.lower() == ext:
            return hk.new_path(o)
        return hk.new_path(o / f"{src.stem}_{suffix}{ext}")
    return hk.new_path(src.with_name(f"{src.stem}_{suffix}{ext}"))


def save(w, path):
    with open(path, "wb") as fh:
        w.write(fh)
    return path


def image_pdf(p):
    from PIL import Image, ImageOps
    if p.suffix.lower() == ".heic":
        raise hk.UserError(f"{p.name} 是 HEIC：先在手机或电脑上导出成 JPG 再来")
    im = ImageOps.exif_transpose(Image.open(p)).convert("RGB")
    b = io.BytesIO()
    im.save(b, "PDF", resolution=150)
    b.seek(0)
    from pypdf import PdfReader
    return PdfReader(b)


def expand(items):
    files = []
    for x in items:
        p = Path(x).expanduser()
        if p.is_dir():
            got = sorted([q for q in p.iterdir() if q.suffix.lower() in (".pdf",) + IMG], key=lambda q: natural(q.name))
            if not got:
                raise hk.UserError(f"{p} 里没有 PDF 或图片")
            files += got
        elif p.is_file():
            files.append(p)
        else:
            raise hk.UserError(f"找不到：{x}")
    return files


# ---------------------------------------------------------------- 看、合、拆


def cmd_info(a):
    import pypdfium2 as pdfium
    for x in a.files:
        f, r = reader(x, a.password)
        n = len(r.pages)
        w, h = (float(v) for v in r.pages[0].mediabox[2:])
        size = next((k for k, (sw, sh) in SIZES.items() if {round(w), round(h)} == {sw, sh} or
                     (abs(w - sw) < 4 and abs(h - sh) < 4) or (abs(w - sh) < 4 and abs(h - sw) < 4)), None)
        doc = pdfium.PdfDocument(str(f), password=a.password)
        scan = []
        for i in range(n):
            t = doc[i].get_textpage().get_text_range()
            if len(t.strip()) < 20:
                scan.append(i + 1)
        print(f"{f.name}：{n} 页，{human(f.stat().st_size)}，第 1 页 {w / CM:.1f} × {h / CM:.1f} 厘米" + (f"（{size}）" if size else ""))
        if r.is_encrypted:
            print("  设了密码（已用密码打开）")
        if r.outline:
            print(f"  有书签 {len(r.outline)} 个（split --bookmarks 可以按书签拆）")
        if len(scan) == n:
            print("  每页都几乎没有文字，是扫描件或图片：转 Word、取文字要先识别（hopkit-ocr-word）")
        elif scan:
            print(f"  第 {pick_str(scan)} 页几乎没有文字（扫描页或图片页）")
        else:
            print("  有文字层，可以取文字、转 Word")
        sizes = {(round(float(p.mediabox.width)), round(float(p.mediabox.height))) for p in r.pages}
        if len(sizes) > 1:
            print(f"  页面大小不一样（{len(sizes)} 种）")
        rot = [i + 1 for i, p in enumerate(r.pages) if p.rotation % 360]
        if rot:
            print(f"  第 {pick_str(rot)} 页是旋转过的")
    return 0


def pick_str(nums):
    s, i = [], 0
    while i < len(nums):
        j = i
        while j + 1 < len(nums) and nums[j + 1] == nums[j] + 1:
            j += 1
        s.append(str(nums[i]) if i == j else f"{nums[i]}-{nums[j]}")
        i = j + 1
    return ",".join(s[:12]) + ("……" if len(s) > 12 else "")


def cmd_merge(a):
    from pypdf import PdfWriter
    files = expand(a.files)
    if len(files) < 2:
        raise hk.UserError("合并至少要两个文件（PDF 和图片都行，也可以给一个文件夹）")
    w = PdfWriter()
    for f in files:
        start = len(w.pages)
        r = image_pdf(f) if f.suffix.lower() in IMG else reader(f, a.password)[1]
        w.append(r, import_outline=not a.no_bookmarks)
        if not a.no_bookmarks:
            w.add_outline_item(title=f.stem, page_number=start)
    o = Path(a.out).expanduser() if a.out else files[0].with_name("合并.pdf")
    if o.suffix.lower() != ".pdf":
        o = o / "合并.pdf"
    g = save(w, hk.new_path(o))
    print(f"合并了 {len(files)} 个文件，共 {len(w.pages)} 页：{g}")
    print("顺序：" + " → ".join(f.name for f in files[:20]) + ("……" if len(files) > 20 else ""))
    if not a.no_bookmarks:
        print("每个文件加了一个书签（文件名），不要书签加 --no-bookmarks。")
    return 0


def cmd_split(a):
    from pypdf import PdfWriter
    f, r = reader(a.file, a.password)
    n = len(r.pages)
    groups = []
    if a.bookmarks:
        marks = sorted({(r.get_destination_page_number(o), o.title) for o in r.outline if not isinstance(o, list)})
        if not marks:
            raise hk.UserError("这份 PDF 没有书签，用 --every 或 --at 拆")
        if marks[0][0] != 0:
            marks.insert(0, (0, "封面"))
        for i, (p, t) in enumerate(marks):
            end = marks[i + 1][0] if i + 1 < len(marks) else n
            if end > p:
                groups.append((re.sub(r'[\\/:*?"<>|\s]+', "_", t)[:30], list(range(p + 1, end + 1))))
    elif a.at:
        for k, seg in enumerate(re.split(r"[;；]", a.at), 1):
            if seg.strip():
                groups.append((f"第{seg.strip().replace(',', '_')}页", pages(seg, n)))
    else:
        step = a.every or 1
        for s in range(1, n + 1, step):
            e = min(n, s + step - 1)
            groups.append((f"第{s}页" if s == e else f"第{s}-{e}页", list(range(s, e + 1))))
    if len(groups) < 2 and not a.at:
        raise hk.UserError(f"这份 PDF 只有 {n} 页，拆不开")
    base = Path(a.out).expanduser() if a.out else f.with_name(f"{f.stem}_拆分")
    base = hk.new_path(base) if base.exists() and not base.is_dir() else base
    base.mkdir(parents=True, exist_ok=True)
    wid = len(str(len(groups)))
    for i, (nm, ps) in enumerate(groups, 1):
        w = PdfWriter()
        for p in ps:
            w.add_page(r.pages[p - 1])
        save(w, hk.new_path(base / f"{i:0{wid}d}_{f.stem}_{nm}.pdf"))
    print(f"拆成 {len(groups)} 个文件：{base}")
    return 0


def rebuild(a, op):
    from pypdf import PdfWriter
    f, r = reader(a.file, a.password)
    n = len(r.pages)
    if op == "pick":
        keep = pages(a.pages, n)
        suffix, msg = "取页", f"按顺序取了 {len(keep)} 页（{a.pages}）"
    elif op == "delete":
        drop = set(pages(a.pages, n))
        keep = [i for i in range(1, n + 1) if i not in drop]
        if not keep:
            raise hk.UserError("不能把每一页都删掉")
        suffix, msg = "删页", f"删了 {len(drop)} 页（第 {pick_str(sorted(drop))} 页），剩 {len(keep)} 页"
    elif op == "reverse":
        keep = list(range(n, 0, -1))
        suffix, msg = "倒序", f"{n} 页倒过来排了"
    else:
        rot = set(pages(a.pages, n)) if a.pages else set(range(1, n + 1))
        keep = list(range(1, n + 1))
        suffix, msg = "旋转", f"第 {pick_str(sorted(rot))} 页顺时针转了 {a.angle} 度"
    w = PdfWriter()
    for i in keep:
        pg = w.add_page(r.pages[i - 1])
        if op == "rotate" and i in rot:
            pg.rotate(a.angle)
    g = save(w, out_path(a, f, suffix))
    print(f"{msg}：{g}")
    return 0


def cmd_compress(a):
    from PIL import Image
    from pypdf import PdfWriter
    f, r = reader(a.file, a.password)
    w = PdfWriter(clone_from=r)
    done = fail = 0
    for page in w.pages:
        for img in page.images:
            try:
                im = img.image
                if max(im.size) > a.max_px:
                    im.thumbnail((a.max_px, a.max_px), Image.LANCZOS)
                if a.gray:
                    im = im.convert("L")
                elif im.mode not in ("RGB", "L"):
                    im = im.convert("RGB")
                img.replace(im, quality=a.quality)
                done += 1
            except Exception:  # noqa: BLE001
                fail += 1
        page.compress_content_streams()
    w.compress_identical_objects()
    o = out_path(a, f, "压缩")
    tmp = o.with_name(o.name + ".tmp")
    save(w, tmp)
    before, after = f.stat().st_size, tmp.stat().st_size
    if after >= before * 0.97:
        tmp.unlink()
        print(f"压不下来（{human(before)} → {human(after)}），没出新文件：这份 PDF 主要是文字或者已经压过了。"
              "要更小可以加 --quality 40 --max-px 1400，或者 --gray 转黑白。")
        return 0
    tmp.rename(o)
    print(f"{human(before)} → {human(after)}（少了 {1 - after / before:.0%}；图片 {done} 张重新压缩，质量 {a.quality}，"
          f"最长边 ≤ {a.max_px} 像素{'，转成黑白' if a.gray else ''}{f'；{fail} 张格式特殊没动' if fail else ''}）：{o}")
    if a.limit and after > a.limit * 1024:
        print(f"⚠ 还是比 {a.limit} KB 大：试试 --quality 40 --max-px 1200，或者删掉不要的页")
    print("打开新文件看一眼字还清不清楚，不清楚就把 --quality 调高（比如 75）再压一次。")
    return 0


# ---------------------------------------------------------------- 图片


def cmd_images(a):
    import pypdfium2 as pdfium
    f, r = reader(a.file, a.password)
    doc = pdfium.PdfDocument(str(f), password=a.password)
    ps = pages(a.pages, len(doc))
    base = Path(a.out).expanduser() if a.out else hk.new_path(f.with_name(f"{f.stem}_图片"))
    base.mkdir(parents=True, exist_ok=True)
    wid = len(str(len(doc)))
    for i in ps:
        im = doc[i - 1].render(scale=a.dpi / 72).to_pil().convert("RGB")
        im.save(hk.new_path(base / f"{f.stem}_第{i:0{wid}d}页.{a.fmt}"), quality=92)
    print(f"转了 {len(ps)} 页（{a.dpi} dpi，{a.fmt}）：{base}")
    if a.long:
        from PIL import Image
        ims = [doc[i - 1].render(scale=min(a.dpi, 110) / 72).to_pil().convert("RGB") for i in ps]
        W = max(x.width for x in ims)
        H = sum(x.height for x in ims) + 12 * (len(ims) - 1)
        if H > 60000:
            raise hk.UserError("页数太多，拼成长图太长了：用 --pages 少取几页")
        L = Image.new("RGB", (W, H), "#e6e6e6")
        y = 0
        for x in ims:
            L.paste(x, ((W - x.width) // 2, y))
            y += x.height + 12
        g = hk.new_path(base / f"{f.stem}_长图.jpg")
        L.save(g, quality=88)
        print(f"长图：{g}")
    return 0


def cmd_from_images(a):
    from PIL import Image, ImageOps
    files = expand(a.files)
    files = [f for f in files if f.suffix.lower() in IMG]
    if not files:
        raise hk.UserError("没有图片（jpg、png 等）")
    ims = []
    for f in files:
        if f.suffix.lower() == ".heic":
            raise hk.UserError(f"{f.name} 是 HEIC：先导出成 JPG 再来")
        ims.append(ImageOps.exif_transpose(Image.open(f)).convert("RGB"))
    o = Path(a.out).expanduser() if a.out else files[0].with_name("图片合并.pdf")
    if o.suffix.lower() != ".pdf":
        o = o / "图片合并.pdf"
    o = hk.new_path(o)
    if a.a4:
        dpi = 150
        PW, PH = int(21 / 2.54 * dpi), int(29.7 / 2.54 * dpi)
        m = int(1.5 / 2.54 * dpi)
        out = []
        for im in ims:
            landscape = im.width > im.height * 1.15
            pw, ph = (PH, PW) if landscape else (PW, PH)
            page = Image.new("RGB", (pw, ph), "white")
            c = im.copy()
            c.thumbnail((pw - 2 * m, ph - 2 * m), Image.LANCZOS)
            page.paste(c, ((pw - c.width) // 2, (ph - c.height) // 2 if a.center else m))
            out.append(page)
        ims = out
        out[0].save(o, save_all=True, append_images=out[1:], resolution=dpi)
    else:
        ims[0].save(o, save_all=True, append_images=ims[1:], resolution=150)
    print(f"{len(ims)} 张图片合成 PDF（{'每张放进 A4 页面' if a.a4 else '一张图一页，页面和图片一样大'}）：{o}")
    print("顺序：" + " → ".join(f.name for f in files[:20]) + ("……" if len(files) > 20 else ""))
    return 0


# ---------------------------------------------------------------- 叠加：水印、页码、盖章


def font():
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    win = os.environ.get("WINDIR", r"C:\Windows")
    for pat in CN_FONTS:
        pat = win + pat if pat.startswith("\\") else pat
        for fp in sorted(glob.glob(pat)):
            try:
                pdfmetrics.registerFont(TTFont("CN", fp, subfontIndex=0))
                return "CN"
            except Exception:  # noqa: BLE001
                continue
    return None


def overlay(page, draw):
    """在 page 上叠一层（draw(canvas, x0, y0, w, h)），处理好旋转和裁切框"""
    from pypdf import PdfReader
    from reportlab.pdfgen import canvas
    if page.rotation % 360:
        page.transfer_rotation_to_content()
    box = page.cropbox
    x0, y0, w, h = float(box.left), float(box.bottom), float(box.width), float(box.height)
    b = io.BytesIO()
    c = canvas.Canvas(b, pagesize=(float(page.mediabox.right), float(page.mediabox.top)))
    draw(c, x0, y0, w, h)
    c.save()
    b.seek(0)
    page.merge_page(PdfReader(b).pages[0])


def need_cn(text):
    fn = font()
    if not fn and re.search(r"[^\x00-\x7f]", text):
        raise hk.UserError("电脑上没找到中文字体，中文水印、页码写不了；可以先用英文或数字")
    return fn or "Helvetica"


def color(s):
    from reportlab.lib import colors
    try:
        return colors.HexColor(s if s.startswith("#") else "#" + s) if re.fullmatch(r"#?[0-9a-fA-F]{6}", s) else \
            {"灰": colors.HexColor("#888888"), "红": colors.HexColor("#d32f2f"), "蓝": colors.HexColor("#1e5aa8"),
             "黑": colors.black}.get(s) or getattr(colors, s)
    except AttributeError:
        raise hk.UserError(f"颜色写法不对：{s}（写 #888888，或 灰、红、蓝、黑）") from None


def cmd_watermark(a):
    from pypdf import PdfWriter
    f, r = reader(a.file, a.password)
    fn = need_cn(a.text)
    col = color(a.color)
    w = PdfWriter(clone_from=r)
    ps = set(pages(a.pages, len(w.pages)))

    def draw(c, x0, y0, W, H):
        c.setFillColor(col, alpha=a.opacity)
        size = a.size or max(18, min(W, H) / max(6, len(a.text) * 1.3))
        c.setFont(fn, size)
        tw = c.stringWidth(a.text, fn, size)
        if a.tile:
            c.saveState()
            c.translate(x0 + W / 2, y0 + H / 2)
            c.rotate(a.angle)
            sx, sy = tw + size * 3, size * 5
            D = (W ** 2 + H ** 2) ** 0.5
            yy = -D / 2
            row = 0
            while yy < D / 2:
                xx = -D / 2 + (sx / 2 if row % 2 else 0)
                while xx < D / 2:
                    c.drawString(xx, yy, a.text)
                    xx += sx
                yy += sy
                row += 1
            c.restoreState()
        else:
            c.saveState()
            c.translate(x0 + W / 2, y0 + H / 2)
            c.rotate(a.angle)
            c.drawString(-tw / 2, -size / 3, a.text)
            c.restoreState()
    for i, pg in enumerate(w.pages, 1):
        if i in ps:
            overlay(pg, draw)
    g = save(w, out_path(a, f, "水印"))
    print(f"加了水印「{a.text}」（{'铺满' if a.tile else '居中'}，透明度 {a.opacity}，{len(ps)} 页）：{g}")
    print("提醒：这种水印是叠在页面上的一层，懂行的人能去掉；证件复印件这类建议再转成图片（images）发出去。")
    return 0


def cmd_number(a):
    from pypdf import PdfWriter
    f, r = reader(a.file, a.password)
    w = PdfWriter(clone_from=r)
    n = len(w.pages)
    ps = [i for i in pages(a.pages, n)]
    total = len(ps)
    fmt = {"n": "{n}", "第n页": "第 {n} 页", "n/N": "{n} / {N}", "第n页共N页": "第 {n} 页 共 {N} 页",
           "-n-": "- {n} -"}.get(a.style, a.style)
    if "{n}" not in fmt:
        raise hk.UserError("--style 写 n、第n页、n/N、第n页共N页、-n-，或者自己写带 {n} 的格式，比如「{n}」「P{n}」")
    fn = need_cn(fmt)
    for k, i in enumerate(ps):
        num = a.start + k
        text = fmt.replace("{n}", str(num)).replace("{N}", str(a.start + total - 1))

        def draw(c, x0, y0, W, H, text=text, num=num):
            c.setFillColor(color(a.color))
            c.setFont(fn, a.size)
            tw = c.stringWidth(text, fn, a.size)
            m = a.margin * CM
            pos = a.pos
            if pos == "outside":
                pos = "right" if num % 2 else "left"
            x = {"center": x0 + (W - tw) / 2, "right": x0 + W - m - tw, "left": x0 + m}[pos]
            y = y0 + H - m - a.size if a.top else y0 + m
            c.drawString(x, y, text)
        overlay(w.pages[i - 1], draw)
    g = save(w, out_path(a, f, "页码"))
    print(f"加了页码（{fmt.replace('{n}', str(a.start)).replace('{N}', str(a.start + total - 1))} 起，"
          f"{'页眉' if a.top else '页脚'}{ {'center': '居中', 'right': '靠右', 'left': '靠左', 'outside': '奇右偶左'}[a.pos] }，"
          f"{total} 页）：{g}")
    if a.pages:
        print(f"只给第 {pick_str(ps)} 页编了号（封面、目录不编号就这样用 --pages）。")
    return 0


def cmd_stamp(a):
    from PIL import Image, ImageChops
    from pypdf import PdfWriter
    from reportlab.lib.utils import ImageReader
    f, r = reader(a.file, a.password)
    img = hk.need_file(a.image, *IMG)
    im = Image.open(img)
    if a.white:
        im = im.convert("RGBA")
        r_, g_, b_, al = im.split()
        keep = ImageChops.darker(ImageChops.darker(r_, g_), b_).point(lambda v: 0 if v > 235 else 255)
        im.putalpha(ImageChops.multiply(keep, al))
    ratio = im.height / im.width
    w = PdfWriter(clone_from=r)
    ps = pages(a.pages, len(w.pages))
    ir = ImageReader(im)
    width = a.width * CM

    def draw(c, x0, y0, W, H):
        ww, hh = width, width * ratio
        m = a.margin * CM
        if a.xy:
            x, y = x0 + a.xy[0] * CM, y0 + H - a.xy[1] * CM - hh
        else:
            x = {"l": x0 + m, "c": x0 + (W - ww) / 2, "r": x0 + W - m - ww}[a.pos[1]]
            y = {"t": y0 + H - m - hh, "m": y0 + (H - hh) / 2, "b": y0 + m}[a.pos[0]]
        c.drawImage(ir, x, y, ww, hh, mask="auto")
    for i in ps:
        overlay(w.pages[i - 1], draw)
    g = save(w, out_path(a, f, "盖章"))
    print(f"在第 {pick_str(ps)} 页放了「{img.name}」（宽 {a.width:g} 厘米）：{g}")
    print("打开看位置，不对就换 --pos（tl 左上 … br 右下）或用 --xy 横 竖（厘米，从左上角量）。")
    print("提醒：这只是把图片放在页面上，不是电子签名，没有法律上的防篡改效力；只在自己有权使用的印章和签名上用。")
    return 0


# ---------------------------------------------------------------- 密码


def cmd_lock(a):
    from pypdf import PdfWriter
    f, r = reader(a.file, a.old_password)
    if len(a.password) < 4:
        raise hk.UserError("密码至少 4 位")
    w = PdfWriter(clone_from=r)
    w.encrypt(user_password=a.password, owner_password=a.owner or a.password, algorithm="AES-256",
              permissions_flag=(-3904 if a.no_print else -1))
    g = save(w, out_path(a, f, "加密"))
    print(f"加了打开密码（AES-256）：{g}")
    print("密码请自己记好、分开发给对方（不要和文件发在同一条消息里）；忘了密码这个文件就打不开了。")
    return 0


def cmd_unlock(a):
    from pypdf import PdfReader, PdfWriter
    f = hk.need_file(a.file, ".pdf")
    r = PdfReader(str(f))
    if not r.is_encrypted:
        print("这份 PDF 没有密码，不用去。")
        return 0
    try:
        ok = r.decrypt(a.password)
    except Exception:  # noqa: BLE001
        ok = 0
    if not ok:
        raise hk.UserError("密码不对。只能去掉自己知道密码的 PDF 的密码，不做破解")
    w = PdfWriter(clone_from=r)
    g = save(w, out_path(a, f, "无密码"))
    print(f"去掉了密码：{g}")
    return 0


# ---------------------------------------------------------------- 文字、Word


END = re.compile(r"[。！？；：…!?;:”」』）)]$")


def page_paras(text):
    lines = [x.rstrip() for x in text.replace("\r\n", "\n").replace("\r", "\n").split("\n")]
    paras, cur = [], ""
    for ln in lines:
        s = ln.strip()
        if not s:
            if cur:
                paras.append(cur)
                cur = ""
            continue
        if re.fullmatch(r"[-—\s]*\d+[-—\s]*|第\s*\d+\s*页(\s*[，,/]?\s*共\s*\d+\s*页)?|\d+\s*/\s*\d+|[Pp]age\s*\d+(\s*of\s*\d+)?", s):
            continue
        new = (re.match(r"^(第[一二三四五六七八九十百\d]+[章节条部分]|[一二三四五六七八九十]+、|（[一二三四五六七八九十]+）|\d+(\.\d+)*[、.．\s]|[•·●■◆▪\-*]\s)", s)
               or ln.startswith(("　", "  ")))
        if cur and (new or END.search(cur)):
            paras.append(cur)
            cur = s
        else:
            sep = " " if cur and re.search(r"[A-Za-z0-9,]$", cur) and re.match(r"[A-Za-z0-9]", s) else ""
            cur = cur + sep + s if cur else s
    if cur:
        paras.append(cur)
    return paras


def get_texts(f, password):
    import pypdfium2 as pdfium
    doc = pdfium.PdfDocument(str(f), password=password)
    return [doc[i].get_textpage().get_text_range() for i in range(len(doc))]


def cmd_text(a):
    f, r = reader(a.file, a.password)
    texts = get_texts(f, a.password)
    ps = pages(a.pages, len(texts))
    empty = [i for i in ps if len(texts[i - 1].strip()) < 20]
    if len(empty) == len(ps):
        raise hk.UserError("这几页没有文字层（扫描件或图片），要先识别：用 hopkit-ocr-word")
    body = []
    for i in ps:
        body.append(f"\n===== 第 {i} 页 =====\n" if a.mark else "")
        body.append("\n\n".join(page_paras(texts[i - 1])) if not a.raw else texts[i - 1])
    g = out_path(a, f, "文字", ".txt")
    g.write_text("\n".join(body).strip() + "\n", encoding="utf-8")
    n = sum(len(re.sub(r"\s", "", texts[i - 1])) for i in ps)
    print(f"取出 {len(ps)} 页、约 {n} 字：{g}")
    if empty:
        print(f"⚠ 第 {pick_str(empty)} 页没有文字（扫描页或图片页），这几页要识别：hopkit-ocr-word")
    return 0


def cmd_word(a):
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    f, r = reader(a.file, a.password)
    texts = get_texts(f, a.password)
    ps = pages(a.pages, len(texts))
    empty = [i for i in ps if len(texts[i - 1].strip()) < 20]
    if len(empty) == len(ps):
        raise hk.UserError("这份 PDF 是扫描件或图片，没有文字层：转 Word 要先识别，用 hopkit-ocr-word")
    d = Document()
    sec = d.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.5)
    st = d.styles["Normal"]
    st.font.name, st.font.size = "宋体", Pt(12)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    st.paragraph_format.line_spacing = 1.5
    n_img = 0
    for k, i in enumerate(ps):
        if k and a.page_break:
            d.add_page_break()
        for para in page_paras(texts[i - 1]):
            if len(para) <= 30 and re.match(r"^(第[一二三四五六七八九十百\d]+[章节部分]|[一二三四五六七八九十]+、)", para):
                d.add_heading(para, level=1 if para.startswith("第") else 2)
            else:
                p = d.add_paragraph(para)
                if len(para) > 30:
                    p.paragraph_format.first_line_indent = Pt(24)
        if a.images:
            for img in r.pages[i - 1].images:
                try:
                    im = img.image
                    if im.width < 80 or im.height < 80:
                        continue
                    b = io.BytesIO()
                    im.convert("RGB").save(b, "PNG")
                    b.seek(0)
                    d.add_picture(b, width=Cm(min(16, im.width / 96 * 2.54)))
                    n_img += 1
                except Exception:  # noqa: BLE001
                    continue
        if i in empty:
            d.add_paragraph(f"【第 {i} 页是扫描页或图片，没有文字，要识别】")
    g = out_path(a, f, "转Word", ".docx")
    d.save(g)
    print(f"转好了（{len(ps)} 页{f'，图片 {n_img} 张' if a.images else ''}）：{g}")
    print("说明：只取文字和段落，表格、分栏、字体字号、页眉页脚不保留；排版复杂的（表格多、双栏论文）转完要对照原文整理。")
    if empty:
        print(f"⚠ 第 {pick_str(empty)} 页是扫描页，要识别：hopkit-ocr-word")
    return 0


def doctor():
    print(f"Python {platform.python_version()}（{platform.system()}）")
    import pypdf
    import pypdfium2  # noqa: F401
    import reportlab
    print(f"pypdf {pypdf.__version__}，reportlab {reportlab.Version}，pypdfium2 有")
    print(f"中文字体（水印、页码用）：{'有' if font() else '没找到，只能写英文和数字'}")
    print("这个技能不联网、不用 Key，文件不上传。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="pdftools.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def mk(name, help_, many=False, pg=False, out=True):
        c = s.add_parser(name, help=help_)
        c.add_argument("files" if many else "file", nargs="+" if many else None)
        if pg:
            c.add_argument("--pages", help="1-3,5,8-end；last；odd；even")
        c.add_argument("--password", help="原文件的打开密码")
        if out:
            c.add_argument("--out", "-o")
        return c
    mk("info", "看页数、大小、是不是扫描件", many=True, out=False)
    c = mk("merge", "合并 PDF 和图片（可以给文件夹）", many=True)
    c.add_argument("--no-bookmarks", action="store_true")
    c = mk("split", "拆分")
    c.add_argument("--every", type=int, help="每 N 页一个文件")
    c.add_argument("--at", help="按段拆：1-3;4-10;11-end")
    c.add_argument("--bookmarks", action="store_true", help="按书签拆")
    c = mk("pick", "按顺序取页（也能调顺序、复制页）")
    c.add_argument("--pages", required=True)
    c = mk("delete", "删页")
    c.add_argument("--pages", required=True)
    mk("reverse", "倒序")
    c = mk("rotate", "旋转", pg=True)
    c.add_argument("--angle", type=int, default=90, choices=(90, 180, 270))
    c = mk("compress", "压缩")
    c.add_argument("--quality", type=int, default=60)
    c.add_argument("--max-px", type=int, default=2000)
    c.add_argument("--gray", action="store_true", help="转黑白")
    c.add_argument("--limit", type=int, help="想压到多少 KB 以内（只提醒）")
    c = mk("images", "转图片", pg=True)
    c.add_argument("--dpi", type=int, default=150)
    c.add_argument("--fmt", choices=("png", "jpg"), default="png")
    c.add_argument("--long", action="store_true", help="另外拼一张长图")
    c = mk("from-images", "图片合成 PDF", many=True)
    c.add_argument("--a4", action="store_true", help="每张图放进 A4 页面")
    c.add_argument("--center", action="store_true", help="--a4 时上下居中")
    c = mk("watermark", "加文字水印", pg=True)
    c.add_argument("--text", required=True)
    c.add_argument("--opacity", type=float, default=0.15)
    c.add_argument("--angle", type=float, default=35)
    c.add_argument("--size", type=float)
    c.add_argument("--color", default="灰")
    c.add_argument("--tile", action="store_true", help="铺满整页")
    c = mk("number", "加页码", pg=True)
    c.add_argument("--style", default="n", help="n、第n页、n/N、第n页共N页、-n-，或带 {n} {N} 的格式")
    c.add_argument("--pos", choices=("center", "right", "left", "outside"), default="center")
    c.add_argument("--top", action="store_true", help="放页眉")
    c.add_argument("--start", type=int, default=1)
    c.add_argument("--size", type=float, default=10.5)
    c.add_argument("--margin", type=float, default=1.2, help="离纸边多少厘米")
    c.add_argument("--color", default="黑")
    c = mk("stamp", "放签名、印章图片", pg=True)
    c.add_argument("--image", required=True)
    c.add_argument("--width", type=float, default=4, help="宽多少厘米")
    c.add_argument("--pos", default="br", choices=("tl", "tc", "tr", "ml", "mc", "mr", "bl", "bc", "br"))
    c.add_argument("--xy", type=float, nargs=2, help="横 竖（厘米，从左上角量）")
    c.add_argument("--margin", type=float, default=2.5)
    c.add_argument("--white", action="store_true", help="把图片的白底变透明")
    c = s.add_parser("lock", help="加打开密码")
    c.add_argument("file")
    c.add_argument("--password", required=True)
    c.add_argument("--owner")
    c.add_argument("--old-password")
    c.add_argument("--no-print", action="store_true")
    c.add_argument("--out", "-o")
    c = s.add_parser("unlock", help="去掉密码（要知道密码）")
    c.add_argument("file")
    c.add_argument("--password", required=True)
    c.add_argument("--out", "-o")
    c = mk("text", "取文字（txt）", pg=True)
    c.add_argument("--mark", action="store_true", help="标出每页从哪开始")
    c.add_argument("--raw", action="store_true", help="不合并断行")
    c = mk("word", "转 Word（只取文字和段落）", pg=True)
    c.add_argument("--images", action="store_true", help="把 PDF 里的图片也放进去")
    c.add_argument("--page-break", action="store_true", help="每页 PDF 另起一页")

    def guard(fn):
        def run(a):
            if a.cmd == "stamp" and a.pages is None:
                a.pages = "last"
            return fn(a)
        return run
    return hk.run(p, {"info": cmd_info, "merge": cmd_merge, "split": cmd_split,
                      "pick": lambda a: rebuild(a, "pick"), "delete": lambda a: rebuild(a, "delete"),
                      "reverse": lambda a: rebuild(a, "reverse"), "rotate": lambda a: rebuild(a, "rotate"),
                      "compress": cmd_compress, "images": cmd_images, "from-images": cmd_from_images,
                      "watermark": cmd_watermark, "number": cmd_number, "stamp": guard(cmd_stamp),
                      "lock": cmd_lock, "unlock": cmd_unlock, "text": cmd_text, "word": cmd_word}, argv)


if __name__ == "__main__":
    sys.exit(main())
