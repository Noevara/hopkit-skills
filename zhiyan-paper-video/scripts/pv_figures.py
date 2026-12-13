"""把论文里的每张图裁成 figures/fig-N.png，再拼一张总览图给本人确认。"""
from __future__ import annotations

import json
import re
from pathlib import Path

import mr_read as mr

FIG_DIR = "figures"
INDEX = "figures.json"
SHEET = "总览.png"
IMG_EXT = {".png", ".jpg", ".jpeg", ".webp", ".tif", ".tiff", ".bmp"}
MARGIN = 6  # 点；裁图时四周多留一点，免得切掉坐标轴的字


def _caption_lines(page) -> list[dict]:
    """这一页上图注开头的行：[{num, top, bottom, x0}]（PDF 坐标，原点在左下）。"""
    out = []
    for ln in mr._page_lines(page):
        text = "".join(c[0] for c in ln["chars"]).strip()
        cap = mr.caption_of(text)
        if not cap or cap[0] != "图" or cap[1].startswith("S"):
            continue
        vis = [c for c in ln["chars"] if not c[0].isspace()]
        out.append({"num": cap[1], "top": max(c[2][3] for c in vis), "bottom": min(c[2][1] for c in vis),
                    "x0": ln["x0"], "x1": ln["x1"]})
    # 正文里「Fig. 2 shows」已被 caption_of 排除；同一张图只认最靠上的那行
    seen, uniq = set(), []
    for c in sorted(out, key=lambda c: -c["top"]):
        if c["num"] not in seen:
            seen.add(c["num"])
            uniq.append(c)
    return uniq


def _graphic_boxes(page, w: float, h: float) -> list[tuple[float, float, float, float]]:
    import pypdfium2.raw as raw
    boxes = []
    for o in page.get_objects(max_depth=1):
        if o.type not in (raw.FPDF_PAGEOBJ_IMAGE, raw.FPDF_PAGEOBJ_FORM, raw.FPDF_PAGEOBJ_PATH, raw.FPDF_PAGEOBJ_SHADING):
            continue
        l, b, r, t = o.get_bounds()
        l, b, r, t = max(l, 0), max(b, 0), min(r, w), min(t, h)
        if r - l <= 0 or t - b <= 0:
            continue
        if (r - l) * (t - b) > w * h * 0.85:
            continue  # 整页底色、裁剪框
        if o.type == raw.FPDF_PAGEOBJ_PATH and (r - l) * (t - b) < 4 and max(r - l, t - b) < 30:
            continue
        if o.type == raw.FPDF_PAGEOBJ_PATH and t - b < 1.5 and (t > h * 0.85 or b < h * 0.12):
            continue  # 页眉页脚的分隔线
        boxes.append((l, b, r, t))
    return boxes


def _text_boxes(page) -> list[tuple[float, float, float, float]]:
    out = []
    for ln in mr._page_lines(page):
        vis = [c for c in ln["chars"] if not c[0].isspace()]
        if vis:
            out.append((min(c[2][0] for c in vis), min(c[2][1] for c in vis),
                        max(c[2][2] for c in vis), max(c[2][3] for c in vis), ln["size"]))
    return out


def _union(boxes):
    return (min(b[0] for b in boxes), min(b[1] for b in boxes), max(b[2] for b in boxes), max(b[3] for b in boxes))


def locate(pdf: Path) -> list[dict]:
    """每张图在哪一页、哪一块：[{图, 页, 区域(x0,y0,x1,y1 0～1 从左上算), 方式}]。"""
    import pypdfium2 as pdfium
    doc = pdfium.PdfDocument(pdf.read_bytes())
    found: dict[str, dict] = {}
    for pi in range(len(doc)):
        page = doc[pi]
        w, h = page.get_size()
        caps = _caption_lines(page)
        if not caps:
            continue
        gfx = [b for b in _graphic_boxes(page, w, h) if (b[2] - b[0]) * (b[3] - b[1]) >= 50 or b[3] - b[1] > 20]
        texts = _text_boxes(page)
        body = sorted(t[4] for t in texts)[len(texts) // 2] if texts else 9
        for k, c in enumerate(caps):
            if c["num"] in found:
                continue
            ceiling = caps[k - 1]["bottom"] if k else h - 40
            # 图通常在图注上面；版式把图注放在图下方
            above = [b for b in gfx if b[1] >= c["top"] - 2 and b[3] <= ceiling + 2]
            how = "图注上方"
            if not above or (_union(above)[3] - _union(above)[1]) < 40:
                floor = caps[k + 1]["top"] if k + 1 < len(caps) else 40
                above = [b for b in gfx if b[3] <= c["bottom"] + 2 and b[1] >= floor - 2]
                how = "图注下方"
            if not above:
                continue
            l, b, r, t = _union(above)
            if (r - l) * (t - b) < w * h * 0.03:
                continue
            # 把落在图框里、比正文小的字（坐标轴、面板字母）也框进来
            for x0, y0, x1, y1, size in texts:
                if size <= body * 1.05 and x0 >= l - 25 and x1 <= r + 25 and y0 >= b - 14 and y1 <= t + 14 \
                        and (y0 >= c["top"] - 1 if how == "图注上方" else y1 <= c["bottom"] + 1):
                    l, b, r, t = min(l, x0), min(b, y0), max(r, x1), max(t, y1)
            l, b, r, t = max(0, l - MARGIN), max(0, b - MARGIN), min(w, r + MARGIN), min(h, t + MARGIN)
            if how == "图注上方":
                b = max(b, c["top"] + 1)
            found[c["num"]] = {"图": int(c["num"]), "页": pi + 1, "方式": how,
                               "区域": [round(l / w, 4), round(1 - t / h, 4), round(r / w, 4), round(1 - b / h, 4)]}
    doc.close()
    return [found[k] for k in sorted(found, key=int)]


def crop_pdf(pdf: Path, outdir: Path, width: int = 2000, say=print) -> list[dict]:
    outdir.mkdir(parents=True, exist_ok=True)
    figs = locate(pdf)
    for f in figs:
        name = f"fig-{f['图']}.png"
        mr.render_region(pdf, f["页"], tuple(f["区域"]), outdir / name, width)
        f["文件"] = name
        say(f"  ✓ 图 {f['图']}：第 {f['页']} 页（{f['方式']}）→ {FIG_DIR}/{name}")
    return figs


def from_docx(docx: Path, outdir: Path, captions: list[str], say=print) -> list[dict]:
    """Word 里的图按出现顺序对应图 1、图 2 …（图注数量对得上时）。"""
    outdir.mkdir(parents=True, exist_ok=True)
    tmp = outdir / "_word"
    imgs = mr.docx_images(docx, tmp)
    figs = []
    for k, im in enumerate(imgs, 1):
        src = tmp / im["文件"]
        if not src.exists() or src.suffix.lower() not in IMG_EXT:
            say(f"  · Word 里的 {im.get('来源', im['文件'])} 是矢量格式，导不出来；请另存成 PNG 后用 figures --use")
            continue
        name = f"fig-{k}{src.suffix.lower()}"
        src.replace(outdir / name)
        figs.append({"图": k, "页": None, "方式": "Word 里的图片（按顺序）", "区域": None, "文件": name})
        say(f"  ✓ 图 {k}：{name}")
    if tmp.exists():
        for f in tmp.iterdir():
            f.unlink()
        tmp.rmdir()
    if not imgs:
        say("  · Word 里没有嵌入的图片：有原图就用 figures --use 图号=图片文件 加进来")
    elif captions and len(captions) != len(figs):
        say(f"  ⚠ Word 里导出 {len(figs)} 张图，图注有 {len(captions)} 条，对应关系可能不对，请看总览图核对")
    return figs


def save_index(outdir: Path, figs: list[dict]) -> None:
    outdir.mkdir(parents=True, exist_ok=True)
    (outdir / INDEX).write_text(json.dumps(figs, ensure_ascii=False, indent=1), encoding="utf-8")


def load_index(outdir: Path) -> list[dict]:
    f = outdir / INDEX
    return json.loads(f.read_text(encoding="utf-8")) if f.exists() else []


def contact_sheet(outdir: Path, figs: list[dict], font_path: str | None) -> Path | None:
    from PIL import Image, ImageDraw, ImageFont, ImageOps
    items = [(f, outdir / f["文件"]) for f in figs if f.get("文件") and (outdir / f["文件"]).exists()]
    if not items:
        return None
    cols = 3 if len(items) > 4 else 2 if len(items) > 1 else 1
    cw, ch, pad, lab = 640, 480, 24, 54
    rows = (len(items) + cols - 1) // cols
    sheet = Image.new("RGB", (cols * (cw + pad) + pad, rows * (ch + lab + pad) + pad), "white")
    d = ImageDraw.Draw(sheet)
    try:
        font = ImageFont.truetype(font_path, 30) if font_path else ImageFont.load_default()
    except OSError:
        font = ImageFont.load_default()
    for i, (f, p) in enumerate(items):
        x, y = pad + (i % cols) * (cw + pad), pad + (i // cols) * (ch + lab + pad)
        im = ImageOps.contain(Image.open(p).convert("RGB"), (cw, ch))
        sheet.paste(im, (x + (cw - im.width) // 2, y + lab + (ch - im.height) // 2))
        d.rectangle((x, y + lab, x + cw - 1, y + lab + ch - 1), outline="#bbbbbb")
        where = f"第 {f['页']} 页" if f.get("页") else "本人提供" if f.get("方式") == "本人提供" else "Word"
        d.text((x, y + 8), f"图 {f['图']}  {f['文件']}  （{where}）", fill="#222222", font=font)
    out = outdir / SHEET
    sheet.save(out, optimize=True)
    return out


def use_file(outdir: Path, figs: list[dict], spec: str) -> list[dict]:
    """「2=路径」：用本人给的图替换图 2（或新增）。"""
    m = re.match(r"^\s*(?:图|fig\.?|figure)?\s*(\d+)\s*[=＝:：]\s*(.+)$", spec, re.I)
    if not m:
        raise mr.UserError(f"--use 写成「2=图片路径」：{spec}")
    n, p = int(m[1]), Path(m[2].strip().strip('"')).expanduser()
    if not p.is_file() or p.suffix.lower() not in IMG_EXT:
        raise mr.UserError(f"找不到图片或格式不支持（png / jpg / webp / tif）：{p}")
    for old in outdir.glob(f"fig-{n}.*"):
        old.unlink()
    name = f"fig-{n}{p.suffix.lower()}"
    (outdir / name).write_bytes(p.read_bytes())
    figs = [f for f in figs if f["图"] != n] + [{"图": n, "页": None, "方式": "本人提供", "区域": None, "文件": name,
                                                  "原文件": str(p)}]
    return sorted(figs, key=lambda f: f["图"])
