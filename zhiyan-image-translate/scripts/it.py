"""图片翻译：截图、说明书、菜单、海报、路牌拍照 → 识别文字并翻译（要 Key），译文贴回原图、中外对照 Word（本机免费）；
中文菜单（文字或 Excel）→ 中英对照菜单，按内置菜名词库和做法规则翻（本机免费）。
"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import hk_paid as pay
import hk_route as hk

OUT = "图片翻译"
MODEL = "qwen3.8-omni-flash"
UNIT = 0.01                  # ¥/张（长截图按切开的段数算），2026-12 实测一张 1080×1400 的说明书约 ¥0.004
PROMPT_V = "v1"
IMG = (".jpg", ".jpeg", ".png", ".webp", ".bmp", ".heic", ".tif", ".tiff")
HERE = Path(__file__).resolve().parent
REF = HERE.parent / "references"

LANGS = {   # 叫法 → (给模型的名字, 字体类型)
    "中文": ("简体中文", "sc"), "简体中文": ("简体中文", "sc"), "简体": ("简体中文", "sc"), "zh": ("简体中文", "sc"),
    "繁体中文": ("繁體中文", "tc"), "繁体": ("繁體中文", "tc"), "繁體": ("繁體中文", "tc"),
    "英文": ("English", "latin"), "英语": ("English", "latin"), "english": ("English", "latin"), "en": ("English", "latin"),
    "日文": ("日本語", "ja"), "日语": ("日本語", "ja"), "ja": ("日本語", "ja"),
    "韩文": ("한국어", "ko"), "韩语": ("한국어", "ko"), "ko": ("한국어", "ko"),
    "法文": ("Français", "latin"), "法语": ("Français", "latin"), "德文": ("Deutsch", "latin"), "德语": ("Deutsch", "latin"),
    "西班牙文": ("Español", "latin"), "西班牙语": ("Español", "latin"), "俄文": ("Русский", "latin"), "俄语": ("Русский", "latin"),
    "泰文": ("ไทย", "th"), "泰语": ("ไทย", "th"), "越南文": ("Tiếng Việt", "latin"), "越南语": ("Tiếng Việt", "latin"),
}
FONTS = {
    "sc": ["/System/Library/Fonts/PingFang.ttc", "/System/Library/Fonts/Hiragino Sans GB.ttc", "/System/Library/Fonts/STHeiti Medium.ttc",
           "C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/simhei.ttf", "C:/Windows/Fonts/simsun.ttc"],
    "tc": ["/System/Library/Fonts/PingFang.ttc", "C:/Windows/Fonts/msjh.ttc", "C:/Windows/Fonts/mingliu.ttc", "C:/Windows/Fonts/msyh.ttc"],
    "ja": ["/System/Library/Fonts/ヒラギノ角ゴシック W3.ttc", "/System/Library/Fonts/Hiragino Sans GB.ttc",
           "C:/Windows/Fonts/YuGothM.ttc", "C:/Windows/Fonts/meiryo.ttc", "C:/Windows/Fonts/msgothic.ttc"],
    "ko": ["/System/Library/Fonts/AppleSDGothicNeo.ttc", "C:/Windows/Fonts/malgun.ttf", "C:/Windows/Fonts/gulim.ttc"],
    "th": ["/System/Library/Fonts/Supplemental/Thonburi.ttc", "/System/Library/Fonts/Thonburi.ttc", "C:/Windows/Fonts/tahoma.ttf"],
    "latin": ["/System/Library/Fonts/Supplemental/Arial.ttf", "/Library/Fonts/Arial.ttf", "/System/Library/Fonts/Helvetica.ttc",
              "C:/Windows/Fonts/arial.ttf", "C:/Windows/Fonts/segoeui.ttf"],
}
LINUX = {"sc": ["NotoSansCJK", "NotoSansSC", "SourceHanSans", "wqy-microhei", "wqy-zenhei", "DroidSansFallback"],
         "tc": ["NotoSansCJK", "NotoSansTC", "SourceHanSans"], "ja": ["NotoSansCJK", "NotoSansJP"], "ko": ["NotoSansCJK", "NotoSansKR"],
         "th": ["NotoSansThai"], "latin": ["DejaVuSans.ttf", "LiberationSans-Regular", "NotoSans-Regular"]}


# ---------------------------------------------------------------- 通用

def lang_of(name: str) -> tuple[str, str]:
    k = (name or "中文").strip()
    v = LANGS.get(k) or LANGS.get(k.lower())
    if not v:
        raise hk.UserError(f"不认识「{name}」，可选：中文、繁体中文、英文、日文、韩文、法文、德文、西班牙文、俄文、泰文、越南文")
    return v


_font_cache: dict = {}


def font_path(kind: str, override: str = "") -> str:
    if override:
        if not Path(override).expanduser().is_file():
            raise hk.UserError(f"找不到字体文件：{override}")
        return str(Path(override).expanduser())
    for p in FONTS.get(kind, []) + (FONTS["sc"] if kind != "latin" else []):
        if Path(p).is_file():
            return p
    for d in ("/usr/share/fonts", "/usr/local/share/fonts", str(Path.home() / ".fonts"), str(Path.home() / ".local/share/fonts")):
        if not Path(d).is_dir():
            continue
        for key in LINUX.get(kind, []) + LINUX["sc"]:
            hit = sorted(Path(d).rglob(f"*{key}*"))
            hit = [h for h in hit if h.suffix.lower() in (".ttf", ".ttc", ".otf")]
            if hit:
                return str(hit[0])
    raise hk.UserError("这台电脑上没找到能显示译文的字体；用 --font 指定一个 .ttf / .ttc 字体文件")


def font(path: str, size: int):
    from PIL import ImageFont
    k = (path, size)
    if k not in _font_cache:
        _font_cache[k] = ImageFont.truetype(path, size)
    return _font_cache[k]


def open_image(p: Path):
    try:
        from PIL import Image, ImageOps
    except ImportError:
        raise hk.UserError("缺少 Pillow，先运行 doctor") from None
    if p.suffix.lower() == ".heic":
        try:
            import pillow_heif  # type: ignore
            pillow_heif.register_heif_opener()
        except ImportError:
            raise hk.UserError("HEIC 照片请先在手机或电脑上另存为 JPG 再用") from None
    im = ImageOps.exif_transpose(Image.open(p))
    return im.convert("RGB")


def out_root(a) -> Path:
    return Path(getattr(a, "out", None) or OUT).expanduser()


def is_latin(s: str) -> bool:
    letters = [c for c in s if c.isalpha()]
    return bool(letters) and sum(c.isascii() or "À" <= c <= "ɏ" or "Ѐ" <= c <= "ӿ" for c in letters) > len(letters) * 0.7


# ---------------------------------------------------------------- 长截图切段

def chunks(im) -> list[tuple[int, int]]:
    """长图按空白行切成几段（每段高不超过宽的 1.8 倍），返回 [(top, bottom)]"""
    w, h = im.size
    if h <= w * 2.2:
        return [(0, h)]
    small = im.convert("L").resize((min(200, w), h * min(200, w) // w or 1))
    sw, sh = small.size
    px = small.load()
    scale = h / sh

    def busy(y):
        row = [px[x, y] for x in range(sw)]
        m = sum(row) / sw
        return sum((v - m) ** 2 for v in row) / sw
    out, top = [], 0
    step = int(w * 1.8)
    while h - top > w * 2.2:
        target = top + step
        lo, hi = int((target - w * 0.35) / scale), int(target / scale)
        best = min(range(max(1, lo), min(sh - 1, hi)), key=busy)
        cut = int(best * scale)
        out.append((top, cut))
        top = cut
    out.append((top, h))
    return out


# ---------------------------------------------------------------- 识别 + 翻译（要 Key）

def prompt(to: str, menu: bool) -> str:
    p = (f"找出图片里所有文字块并翻译成{to}。一块是视觉上连在一起的一行或一段（标题、一行说明、一个按钮、一个菜名、一个价格），"
         "按从上到下、从左到右的阅读顺序。只输出 JSON 数组，每项 {\"bbox_2d\": [x1, y1, x2, y2], \"text\": 原文, \"tr\": 译文}，"
         "坐标是 0-1000 的相对坐标（左上角为 0,0）。原文照图抄，不要改；数字、价格、型号、网址、电话原样保留；"
         f"已经是{to}的块 tr 照抄原文；Logo、品牌名可以不译（照抄）。")
    if menu:
        p += "这是菜单：菜名按餐馆常用的英文菜名译法（如 宫保鸡丁 Kung Pao Chicken），分类名、规格（大份、小份、例）也要译。"
    return p


def clean_blocks(raw, top: int, bottom: int, w: int) -> list[dict]:
    out = []
    for it in raw if isinstance(raw, list) else []:
        if not isinstance(it, dict):
            continue
        text = str(it.get("text") or "").strip()
        tr = str(it.get("tr") or "").strip()
        if not text:
            continue
        box = it.get("bbox_2d") or it.get("box")
        good = None
        if isinstance(box, list) and len(box) == 4 and all(isinstance(v, (int, float)) for v in box):
            x1, y1, x2, y2 = (max(0.0, min(1000.0, float(v))) for v in box)
            x1, x2 = sorted((x1, x2))
            y1, y2 = sorted((y1, y2))
            hh = (y2 - y1) / 1000 * (bottom - top)
            if x2 - x1 > 2 and y2 - y1 > 2 and hh < (bottom - top) * 0.6:
                good = [round(x1 / 1000 * w), round(top + y1 / 1000 * (bottom - top)),
                        round(x2 / 1000 * w), round(top + y2 / 1000 * (bottom - top))]
        out.append({"box": good, "text": text, "tr": tr or text})
    return out


def cache_file(root: Path, data: bytes, to: str, menu: bool) -> Path:
    h = hashlib.sha1(data + f"|{to}|{menu}|{MODEL}|{PROMPT_V}".encode()).hexdigest()[:16]
    return root / ".识别缓存" / f"{h}.json"


def piece_bytes(im, top, bottom) -> bytes:
    from io import BytesIO
    part = im.crop((0, top, im.size[0], bottom))
    part.thumbnail((2000, 2000))
    buf = BytesIO()
    part.save(buf, "JPEG", quality=90)
    return buf.getvalue()


def cmd_scan(a):
    files = []
    for x in a.files:
        p = Path(x).expanduser()
        files += sorted(f for f in p.iterdir() if f.suffix.lower() in IMG) if p.is_dir() else [hk.need_file(x, *IMG)]
    if not files:
        raise hk.UserError("没有图片")
    to, kind = lang_of(a.to)
    root = out_root(a)
    plan = []          # (文件, 图, [(top, bottom, bytes, 缓存)])
    for f in files:
        im = open_image(f)
        ps = [(t, b, piece_bytes(im, t, b)) for t, b in chunks(im)]
        plan.append((f, im, [(t, b, d, cache_file(root, d, to, a.menu)) for t, b, d in ps]))
    todo = [p for _, _, ps in plan for p in ps if not p[3].exists()]
    n = sum(len(ps) for *_, ps in plan)
    long = [f.name for f, _, ps in plan if len(ps) > 1]
    if not todo:
        print("这些图都识别过（有缓存），不用再调接口，不扣费。")
    elif not pay.quote(f"识别 {len(files)} 张图里的文字并翻译成{a.to}" + (f"（长截图切成 {n} 段）" if long else "")
                       + "，译文贴回原图、出对照 Word", len(todo) * UNIT,
                       f"{len(todo)} 张图片（压缩到长边 2000 像素）", a.yes,
                       note=f"识图按用量计费，按每张约 ¥{UNIT:.2f} 估，字很多的长截图会多一点；同一张图再做不再收钱"):
        return 0
    key = before = None
    if todo:
        key, before = pay.begin(len(todo) * UNIT)
        p_text = prompt(to, a.menu)
        done = [0]

        def one(job):
            _, _, data, cf = job
            import base64
            part = {"type": "image_url", "image_url": {"url": "data:image/jpeg;base64," + base64.b64encode(data).decode()}}
            txt, fin = pay.chat(MODEL, [{"type": "text", "text": p_text}, part], key, max_tokens=6000, temperature=0)
            try:
                raw = pay.json_from(txt)
            except ValueError:
                raise hk.UserError("模型这次没按格式回，重跑同一条命令再试（已识别好的不再收钱）") from None
            cf.parent.mkdir(parents=True, exist_ok=True)
            cf.write_text(json.dumps(raw, ensure_ascii=False), encoding="utf-8")
            done[0] += 1
            print(f"  识别好 {done[0]}/{len(todo)}", flush=True)
        try:
            with ThreadPoolExecutor(3) as ex:
                list(ex.map(one, todo))
        except hk.UserError as e:
            raise hk.UserError(f"{e}。已经识别好的存着了，重跑同一条命令只补没做的") from None
    font_p = font_path(kind, a.font)
    root.mkdir(parents=True, exist_ok=True)
    pages = []
    for f, im, ps in plan:
        blocks = []
        for t, b, _, cf in ps:
            blocks += clean_blocks(json.loads(cf.read_text(encoding="utf-8")), t, b, im.size[0])
        if a.menu and kind == "latin" and to == "English":
            dishes = load_dishes(root)
            for bl in blocks:
                k = norm_dish(bl["text"])
                if k in dishes:
                    bl["tr"] = dishes[k]
        for i, bl in enumerate(blocks, 1):
            bl["no"] = i
        doc = {"image": str(f.resolve()), "to": a.to, "font": font_p, "blocks": blocks}
        jf = hk.new_path(root / f"{f.stem}_译文.json")
        jf.write_text(json.dumps(doc, ensure_ascii=False, indent=1), encoding="utf-8")
        img_out, over = render(im, blocks, font_p, root / f"{f.stem}_译图.png")
        pages.append((f, blocks, jf, img_out, over))
        miss = sum(1 for bl in blocks if not bl["box"])
        print(f"{f.name}：{len(blocks)} 块文字 → {img_out.name}" + (f"（{miss} 块没拿到位置，只在对照里）" if miss else "")
              + (f"（第 {'、'.join(map(str, over[:8]))} 块译文太长，字缩得很小）" if over else ""))
    wd = write_bilingual(pages, root, files[0].stem if len(files) == 1 else f"{files[0].stem}等{len(files)}张")
    print(f"\n对照 Word：{wd}\n译文（可以改）：{pages[0][2]}" + ("等" if len(pages) > 1 else ""))
    print("机器翻译会有不准的地方（专有名词、菜名、药品说明尤其要核对）；要改哪句，改 json 里的 tr 后用 fill 重新贴图，不再收钱。")
    if key:
        pay.finish(key, before)
    return 0


# ---------------------------------------------------------------- 贴回原图（本机）

NO_START = set("，。、；：？！）」』》〉】,.;:?!)%…”’")


def wrap(text: str, f, maxw: int) -> list[str]:
    lines = []
    for para in text.split("\n"):
        tokens = re.findall(r"\S+\s*", para) if is_latin(para) else list(para)
        cur = ""
        for tk in tokens:
            trial = cur + tk
            if cur and f.getlength(trial.rstrip()) > maxw and not (tk in NO_START and f.getlength(trial) <= maxw * 1.08):
                lines.append(cur.rstrip())
                cur = tk.lstrip() if not is_latin(para) else tk
            else:
                cur = trial
        lines.append(cur.rstrip())
    return [x for x in lines if x] or [""]


def fit(text: str, fp: str, w: int, h: int, start: int) -> tuple[int, list[str], bool]:
    size = max(8, start)
    while True:
        f = font(fp, size)
        lines = wrap(text, f, w)
        lh = size * 1.18
        tall = len(lines) * lh <= h * 1.12 or (len(lines) == 1 and size <= h * 1.15)
        if (max(f.getlength(x) for x in lines) <= w * 1.08 and tall) or size <= 9:
            return size, lines, size <= 9 and (len(lines) * lh > h * 1.12 or max(f.getlength(x) for x in lines) > w)
        size -= max(1, size // 12)


def pixels(im):
    g = getattr(im, "get_flattened_data", None)
    return list(g() if g else im.getdata())


def sample(im, box):
    """框外一圈的底色、框里的字色（取和底色差得最多的那一批像素，避开字边上的半透明像素）"""
    from PIL import ImageStat
    W, H = im.size
    x1, y1, x2, y2 = box
    strips = []
    for bx in ((x1, max(0, y1 - 5), x2, y1), (x1, y2, x2, min(H, y2 + 5)), (max(0, x1 - 5), y1, x1, y2), (x2, y1, min(W, x2 + 5), y2)):
        if bx[2] > bx[0] and bx[3] > bx[1]:
            strips.append(ImageStat.Stat(im.crop(bx)).median)
    if not strips:
        strips = [ImageStat.Stat(im.crop(box)).median]
    bg = tuple(int(sorted(s[c] for s in strips)[len(strips) // 2]) for c in range(3))
    crop = im.crop(box)
    if crop.size[0] * crop.size[1] > 40000:
        crop.thumbnail((400, 400))
    dist = sorted(((sum((p[c] - bg[c]) ** 2 for c in range(3)), p) for p in pixels(crop)), key=lambda x: x[0])
    far = [p for d, p in dist if d > 60 ** 2]
    lum = 0.299 * bg[0] + 0.587 * bg[1] + 0.114 * bg[2]
    if len(far) >= 6:
        top = far[-max(3, len(far) // 4):]          # 最“实”的那四分之一
        fg = tuple(sorted(p[c] for p in top)[len(top) // 2] for c in range(3))
    else:
        fg = (20, 20, 20) if lum > 128 else (250, 250, 250)
    return bg, fg


def ink_rows(im, box) -> list[int]:
    """框里每一行字的墨迹宽度（按横向投影分行）"""
    from PIL import Image, ImageChops
    crop = im.crop(box)
    bg, _ = sample(im, box)
    mask = ImageChops.difference(crop, Image.new("RGB", crop.size, bg)).convert("L").point(lambda v: 255 if v > 60 else 0)
    w, h = mask.size
    if w < 2 or h < 2:
        return []
    prof = pixels(mask.resize((1, h), Image.BOX))
    runs, start, gap = [], None, 0
    for y, v in enumerate(prof + [0] * (int(h * 0.04) + 4)):
        if v > 2:
            if start is None:
                start = y
            gap = 0
        elif start is not None:
            gap += 1
            if gap > max(2, h * 0.04):
                runs.append((start, y - gap + 1))
                start = None
    out = []
    for y1, y2 in runs:
        bb = mask.crop((0, y1, w, y2)).getbbox()
        if bb and y2 - y1 >= 3:
            out.append(bb[2] - bb[0])
    return out


def src_size(bl, im=None) -> float:
    """估原图字号：用同类字体量出原文在 1 号字时多宽 → 跟原图里每行墨迹宽度加起来一比"""
    x1, y1, x2, y2 = bl["box"]
    bh, bw = y2 - y1, x2 - x1
    t = " ".join(bl["text"].split())
    try:
        unit = font(font_path("latin" if is_latin(t) else "sc"), 100).getlength(t) / 100
    except (hk.UserError, OSError):
        unit = len(t) * 0.47 if is_latin(t) else sum(0.55 if c.isascii() else 1.0 for c in t)
    unit = max(unit, 0.5)
    rows = ink_rows(im, bl["box"]) if im is not None else []
    bl["_rows"] = len(rows)
    if rows and sum(rows) > bw * 0.3:
        s = sum(rows) / unit
        return min(s, bh / len(rows) * 1.15)
    s = bw / unit
    if bh > s * 1.8:
        s = (bh * bw / (1.35 * unit)) ** 0.5
    return min(s, bh * 1.15)


def render(im, blocks: list[dict], fp: str, out: Path) -> tuple[Path, list[int]]:
    from PIL import ImageDraw
    img = im.copy()
    W, H = img.size
    draw = ImageDraw.Draw(img)
    boxes = [b["box"] for b in blocks if b["box"]]
    todo = [bl for bl in blocks if bl["box"] and bl["tr"].strip() != bl["text"].strip()]
    plan = []
    for bl in todo:
        x1, y1, x2, y2 = bl["box"]
        bh = y2 - y1
        pad = max(2, int(bh * 0.1))
        lefts = sum(1 for o in boxes if o is not bl["box"] and abs(o[0] - x1) < W * 0.01)
        centered = abs((x1 + x2) / 2 - W / 2) < W * 0.06 and (x2 - x1) < W * 0.8 and x1 > W * 0.1 and lefts < 2
        # 右边（居中的是两边）空着就多用一点：中文译成英文会变长
        right = W - pad
        for o in boxes:
            if o is not bl["box"] and o[0] >= x2 - 2 and o[1] < y2 and o[3] > y1:
                right = min(right, o[0] - pad * 2)
        if centered:
            half = min((x1 + x2) / 2 - pad, W - pad - (x1 + x2) / 2)
            for o in boxes:
                if o is not bl["box"] and o[1] < y2 and o[3] > y1:
                    half = min(half, abs((x1 + x2) / 2 - (o[2] if o[2] <= x1 else o[0])) - pad * 2)
            room = int(max(x2 - x1, half * 2))
        else:
            room = max(x2 - x1, right - x1)
        start = int(src_size(bl, im))
        width = x2 - x1
        size, lines, bad = fit(bl["tr"], fp, width, bh, start)
        if size < start * 0.95 and room > x2 - x1 + 4:
            size2, lines2, bad2 = fit(bl["tr"], fp, room, bh, start)
            if size2 > size:
                size, lines, bad, width = size2, lines2, bad2, room
        plan.append([bl, size, lines, bad, start, centered, pad, width])
    # 原图字号差不多的块（正文、小标题）译完也用一样大的字，不要一行大一行小
    wants = []
    for row in plan:
        sizes = sorted(r[1] for r in plan if abs(r[4] - row[4]) <= row[4] * 0.12)
        wants.append(sizes[len(sizes) // 2])
    for row, want in zip(plan, wants):
        if want != row[1]:
            bh = row[0]["box"][3] - row[0]["box"][1]
            size, lines, bad = fit(row[0]["tr"], fp, row[7], bh, want)
            row[1], row[2], row[3] = size, lines, bad
    over = []
    for bl, size, lines, bad, _, centered, pad, _w in plan:
        k = bl.pop("_rows", 0)
        x1, y1, x2, y2 = bl["box"]
        bh = y2 - y1
        cover = (max(0, x1 - pad), max(0, y1 - pad), min(W, x2 + pad), min(H, y2 + pad))
        bg, fg = sample(img, cover)
        f = font(fp, size)
        lh = size * 1.18
        if k > 1 and len(lines) > 1:           # 多行的段落尽量用原图的行距
            lh = max(lh, min((y2 - y1) / k, size * 1.8, (y2 - y1) * 1.1 / len(lines)))
        tw = int(max(f.getlength(x) for x in lines))
        th = int(len(lines) * lh)
        draw.rectangle(cover, fill=bg)
        cx = (x1 + x2) / 2
        if centered and tw > x2 - x1:
            draw.rectangle((max(0, cx - tw / 2 - pad), cover[1], min(W, cx + tw / 2 + pad), cover[3]), fill=bg)
        elif x1 + tw > x2:
            draw.rectangle((x2, cover[1], min(W, x1 + tw + pad), cover[3]), fill=bg)
        y = y1 + (bh - th) / 2 if k <= 1 else y1 + (lh - size * 1.18) / 2
        for ln in lines:
            lw = f.getlength(ln)
            x = cx - lw / 2 if centered else x1
            draw.text((x, y), ln, font=f, fill=fg)
            y += lh
        if bad:
            over.append(bl["no"])
    f_out = hk.new_path(out)
    img.save(f_out)
    return f_out, over


def write_bilingual(pages, root: Path, title: str) -> Path:
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    doc = Document()
    s = doc.sections[0]
    s.left_margin = s.right_margin = Cm(1.8)
    st = doc.styles["Normal"]
    st.font.size = Pt(10.5)
    st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "微软雅黑")
    for i, (f, blocks, *_rest) in enumerate(pages):
        if i:
            doc.add_page_break()
        doc.add_heading(f.name, level=2)
        t = doc.add_table(rows=1, cols=3)
        t.style = "Table Grid"
        for c, h in zip(t.rows[0].cells, ("#", "原文", "译文")):
            c.text = h
            c.paragraphs[0].runs[0].bold = True
        for bl in blocks:
            r = t.add_row().cells
            r[0].text, r[1].text, r[2].text = str(bl["no"]), bl["text"], bl["tr"]
        t.autofit = False
        for col, w in zip(t.columns, (Cm(1), Cm(8.2), Cm(8.2))):
            col.width = w
            for c in col.cells:
                c.width = w
    f = hk.new_path(root / f"{title}_中外对照.docx")
    doc.save(str(f))
    return f


def cmd_fill(a):
    jf = hk.need_file(a.json, ".json")
    try:
        d = json.loads(jf.read_text(encoding="utf-8"))
        blocks = d["blocks"]
    except (ValueError, KeyError, TypeError):
        raise hk.UserError(f"{jf.name} 不是 scan 出的译文文件") from None
    img = Path(a.image).expanduser() if a.image else Path(d.get("image", ""))
    if not img.is_file():
        raise hk.UserError(f"找不到原图 {img}，用 --image 指定")
    for kv in a.set or []:
        no, _, tr = kv.partition("=")
        hit = [b for b in blocks if str(b.get("no")) == no.strip()]
        if not hit or not tr:
            raise hk.UserError(f"--set 写成 序号=译文，没有第 {no} 块")
        hit[0]["tr"] = tr
    if a.set:
        jf.write_text(json.dumps(d, ensure_ascii=False, indent=1), encoding="utf-8")
    kind = lang_of(d.get("to") or a.to)[1]
    fp = font_path(kind, a.font) if (a.font or not Path(d.get("font", "")).is_file()) else d["font"]
    out, over = render(open_image(img), blocks, fp, out_root(a) / f"{img.stem}_译图.png")
    print(f"做好了：{out}" + (f"\n第 {'、'.join(map(str, over))} 块译文太长，字缩得很小，可以改短一点再 fill" if over else ""))
    return 0


# ---------------------------------------------------------------- 原图 + 译文对照图（本机）

def cmd_side(a):
    from PIL import Image, ImageDraw
    f = hk.need_file(a.image, *IMG)
    t = Path(a.text).expanduser()
    text = (json.loads(t.read_text(encoding="utf-8"))["blocks"] if t.suffix == ".json" else None) if t.is_file() else None
    if text is not None:
        text = "\n".join(b["tr"] for b in text)
    elif t.is_file():
        text = hk.read_text(t)
    else:
        text = a.text
    text = text.strip()
    if not text:
        raise hk.UserError("译文是空的")
    im = open_image(f)
    if max(im.size) > 2400:
        im.thumbnail((2400, 2400))
    w, h = im.size
    kind = "latin" if is_latin(text) else lang_of(a.to)[1]
    fp = font_path(kind, a.font)
    tall = h >= w
    pw = w if tall else w
    size = max(16, int((pw if tall else w) / 26))
    f_ = font(fp, size)
    margin = size
    lines = wrap(text, f_, pw - margin * 2)
    lh = int(size * 1.5)
    th = len(lines) * lh + margin * 2
    if tall:
        canvas = Image.new("RGB", (w + pw, max(h, th)), "white")
        canvas.paste(im, (0, 0))
        ox, oy = w + margin, margin
    else:
        canvas = Image.new("RGB", (w, h + th), "white")
        canvas.paste(im, (0, 0))
        ox, oy = margin, h + margin
    d = ImageDraw.Draw(canvas)
    d.line((w, 0, w, canvas.size[1]) if tall else (0, h, w, h), fill=(210, 210, 210), width=2)
    for ln in lines:
        d.text((ox, oy), ln, font=f_, fill=(30, 30, 30))
        oy += lh
    out = hk.new_path(out_root(a) / f"{f.stem}_对照图.png")
    canvas.save(out)
    print(f"做好了：{out}（原图在{'左' if tall else '上'}，译文在{'右' if tall else '下'}）")
    return 0


# ---------------------------------------------------------------- 菜单（本机）

CATS = {"热菜": "Hot Dishes", "凉菜": "Cold Dishes", "冷菜": "Cold Dishes", "主食": "Staple Food", "汤": "Soups", "汤类": "Soups",
        "汤品": "Soups", "汤羹": "Soups", "饮品": "Drinks", "饮料": "Drinks", "酒水": "Beverages", "酒水饮料": "Beverages",
        "甜品": "Desserts", "甜点": "Desserts", "小吃": "Snacks", "特色小吃": "Local Snacks", "烧烤": "Barbecue", "烤串": "Barbecue",
        "招牌菜": "Chef's Specials", "招牌": "Signature Dishes", "特色菜": "House Specials", "推荐": "Recommended", "店长推荐": "Recommended",
        "素菜": "Vegetable Dishes", "蔬菜": "Vegetables", "海鲜": "Seafood", "水产": "Seafood", "面食": "Noodles", "面": "Noodles",
        "粉面": "Noodles", "米饭": "Rice", "盖饭": "Rice Dishes", "盖浇饭": "Rice Dishes", "粥": "Congee", "粥品": "Congee",
        "早餐": "Breakfast", "早点": "Breakfast", "套餐": "Set Meals", "火锅": "Hot Pot", "锅底": "Soup Base", "涮菜": "Hot Pot Ingredients",
        "荤菜": "Meat", "肉类": "Meat", "丸滑": "Balls and Pastes", "蘸料": "Dipping Sauces", "调料": "Sauces", "点心": "Dim Sum",
        "茶点": "Dim Sum", "茶饮": "Tea", "茶水": "Tea", "咖啡": "Coffee", "果汁": "Juice", "啤酒": "Beer", "白酒": "Baijiu",
        "饺子": "Dumplings", "炒菜": "Stir-Fried Dishes", "炖菜": "Stews", "家常菜": "Home-Style Dishes", "下酒菜": "Bar Snacks",
        "儿童餐": "Kids' Menu", "外卖": "Takeaway", "加料": "Add-ons", "小料": "Add-ons"}
INGR = {
    "鸡": "Chicken", "鸡肉": "Chicken", "鸡丁": "Diced Chicken", "鸡块": "Chicken", "鸡丝": "Shredded Chicken", "鸡翅": "Chicken Wings",
    "鸡中翅": "Chicken Wings", "鸡腿": "Chicken Drumsticks", "鸡爪": "Chicken Feet", "凤爪": "Chicken Feet", "鸡胗": "Chicken Gizzards",
    "鸡蛋": "Eggs", "蛋": "Eggs", "鸭": "Duck", "鸭肉": "Duck", "鸭血": "Duck Blood", "鸭掌": "Duck Feet", "鸭脖": "Duck Neck", "鹅": "Goose",
    "猪肉": "Pork", "肉": "Pork", "肉丝": "Shredded Pork", "肉片": "Sliced Pork", "肉末": "Minced Pork", "五花肉": "Pork Belly",
    "里脊": "Pork Tenderloin", "排骨": "Spare Ribs", "小排": "Spare Ribs", "猪蹄": "Pig Trotters", "猪肝": "Pork Liver",
    "肥肠": "Pork Intestines", "大肠": "Pork Intestines", "腰花": "Pork Kidney", "腊肉": "Cured Pork", "腊肠": "Chinese Sausage",
    "香肠": "Sausage", "培根": "Bacon", "火腿": "Ham", "牛肉": "Beef", "牛柳": "Beef Tenderloin", "牛腩": "Beef Brisket",
    "牛排": "Steak", "牛肚": "Beef Tripe", "牛蛙": "Bullfrog", "羊肉": "Lamb", "羊排": "Lamb Chops", "羊蝎子": "Lamb Spine",
    "鱼": "Fish", "鱼片": "Fish Fillet", "鱼块": "Fish", "鱼头": "Fish Head", "鲈鱼": "Sea Bass", "鲫鱼": "Crucian Carp",
    "草鱼": "Grass Carp", "黑鱼": "Snakehead Fish", "桂鱼": "Mandarin Fish", "鳜鱼": "Mandarin Fish", "黄鱼": "Yellow Croaker",
    "带鱼": "Hairtail", "三文鱼": "Salmon", "鳕鱼": "Cod", "鳗鱼": "Eel", "黄鳝": "Eel", "鱿鱼": "Squid", "墨鱼": "Cuttlefish",
    "虾": "Shrimp", "大虾": "Prawns", "虾仁": "Shrimps", "基围虾": "Shrimp", "龙虾": "Lobster", "小龙虾": "Crayfish", "蟹": "Crab",
    "螃蟹": "Crab", "大闸蟹": "Hairy Crab", "花甲": "Clams", "花蛤": "Clams", "蛤蜊": "Clams", "扇贝": "Scallops", "生蚝": "Oysters",
    "蛏子": "Razor Clams", "海参": "Sea Cucumber", "鲍鱼": "Abalone", "田螺": "River Snails", "豆腐": "Tofu", "嫩豆腐": "Soft Tofu",
    "豆干": "Dried Tofu", "香干": "Dried Tofu", "千张": "Tofu Skin", "百叶": "Tofu Skin", "腐竹": "Dried Tofu Sticks",
    "土豆": "Potatoes", "土豆丝": "Shredded Potatoes", "土豆片": "Potato Slices", "茄子": "Eggplant", "西红柿": "Tomatoes",
    "番茄": "Tomatoes", "黄瓜": "Cucumber", "青椒": "Green Pepper", "尖椒": "Chili Pepper", "辣椒": "Chili", "白菜": "Chinese Cabbage",
    "大白菜": "Chinese Cabbage", "包菜": "Cabbage", "卷心菜": "Cabbage", "圆白菜": "Cabbage", "娃娃菜": "Baby Cabbage",
    "菠菜": "Spinach", "生菜": "Lettuce", "油麦菜": "Romaine Lettuce", "空心菜": "Water Spinach", "西兰花": "Broccoli",
    "花菜": "Cauliflower", "菜花": "Cauliflower", "菜心": "Choy Sum", "芥兰": "Chinese Broccoli", "上海青": "Bok Choy",
    "小白菜": "Bok Choy", "豆角": "Green Beans", "四季豆": "Green Beans", "豇豆": "Long Beans", "荷兰豆": "Snow Peas",
    "芹菜": "Celery", "韭菜": "Chinese Chives", "韭黄": "Yellow Chives", "蒜苔": "Garlic Shoots", "蒜薹": "Garlic Shoots",
    "莴笋": "Celtuce", "山药": "Chinese Yam", "莲藕": "Lotus Root", "藕": "Lotus Root", "藕片": "Lotus Root Slices",
    "冬瓜": "Winter Melon", "南瓜": "Pumpkin", "苦瓜": "Bitter Melon", "丝瓜": "Loofah", "玉米": "Corn", "胡萝卜": "Carrots",
    "萝卜": "Radish", "白萝卜": "White Radish", "洋葱": "Onion", "木耳": "Black Fungus", "黑木耳": "Black Fungus",
    "银耳": "Snow Fungus", "蘑菇": "Mushrooms", "香菇": "Shiitake Mushrooms", "金针菇": "Enoki Mushrooms",
    "杏鲍菇": "King Oyster Mushrooms", "平菇": "Oyster Mushrooms", "茶树菇": "Tea Tree Mushrooms", "时蔬": "Seasonal Vegetables",
    "青菜": "Greens", "粉丝": "Vermicelli", "粉条": "Vermicelli", "年糕": "Rice Cakes", "花生": "Peanuts", "毛豆": "Edamame",
    "鹌鹑蛋": "Quail Eggs", "皮蛋": "Preserved Eggs", "咸蛋黄": "Salted Egg Yolk", "芝士": "Cheese", "米饭": "Rice",
    "西瓜": "Watermelon", "橙": "Orange", "橙子": "Orange", "柠檬": "Lemon", "芒果": "Mango", "苹果": "Apple", "草莓": "Strawberry",
    "葡萄": "Grape", "椰子": "Coconut", "菠萝": "Pineapple", "猕猴桃": "Kiwi", "百香果": "Passion Fruit", "雪梨": "Pear", "梨": "Pear",
    "桃": "Peach", "水蜜桃": "Peach", "香蕉": "Banana", "牛油果": "Avocado", "红豆": "Red Bean", "绿豆": "Mung Bean", "黑米": "Black Rice",
    "酸菜": "Pickled Cabbage", "雪菜": "Preserved Greens", "梅菜": "Preserved Vegetables", "笋": "Bamboo Shoots",
    "竹笋": "Bamboo Shoots", "春笋": "Spring Bamboo Shoots", "冬笋": "Winter Bamboo Shoots", "海带": "Kelp", "紫菜": "Seaweed",
}
METHODS = [  # 前缀 → 译法（{} 是主料）
    ("红烧", "Braised {} in Brown Sauce"), ("清蒸", "Steamed {}"), ("粉蒸", "Steamed {} with Rice Flour"), ("清炒", "Stir-Fried {}"),
    ("小炒", "Stir-Fried {}"), ("爆炒", "Quick-Fried {}"), ("干煸", "Dry-Fried {}"), ("干锅", "Griddle-Cooked {}"),
    ("香煎", "Pan-Fried {}"), ("油炸", "Deep-Fried {}"), ("香炸", "Deep-Fried {}"), ("酥炸", "Crispy Fried {}"),
    ("炭烤", "Charcoal-Grilled {}"), ("碳烤", "Charcoal-Grilled {}"), ("烤", "Grilled {}"), ("凉拌", "{} Salad"),
    ("白灼", "Blanched {}"), ("水煮", "Poached {} in Hot Chili Oil"), ("酸辣", "Hot and Sour {}"), ("糖醋", "Sweet and Sour {}"),
    ("椒盐", "Salt and Pepper {}"), ("麻辣", "Spicy {}"), ("香辣", "Spicy {}"), ("蒜蓉", "{} with Garlic"), ("蒜香", "Garlic {}"),
    ("蚝油", "{} with Oyster Sauce"), ("黑椒", "{} with Black Pepper"), ("酱爆", "Sautéed {} with Bean Paste"),
    ("葱爆", "Stir-Fried {} with Scallion"), ("孜然", "{} with Cumin"), ("卤", "Braised {} with Soy Sauce"),
    ("酱", "Braised {} with Soy Sauce"), ("泡椒", "{} with Pickled Peppers"), ("剁椒", "{} with Diced Hot Red Peppers"),
    ("铁板", "Sizzling {}"), ("炖", "Stewed {}"), ("清炖", "Stewed {}"), ("油焖", "Braised {}"), ("焖", "Braised {}"),
    ("蒸", "Steamed {}"), ("炒", "Stir-Fried {}"), ("煎", "Pan-Fried {}"), ("炸", "Deep-Fried {}"), ("鱼香", "Yu-Shiang {}"),
    ("宫保", "Kung Pao {}"), ("咖喱", "Curry {}"), ("回锅", "Twice-Cooked {}"), ("口水", "Mouth-Watering {}"),
    ("啤酒", "{} Braised in Beer"), ("可乐", "Coca-Cola {}"), ("豉汁", "{} with Black Bean Sauce"), ("XO酱", "{} with XO Sauce"),
]
JOINS = [("炒", "Stir-Fried {b} with {a}"), ("烧", "Braised {b} with {a}"), ("炖", "Stewed {b} with {a}"),
         ("焖", "Braised {b} with {a}"), ("蒸", "Steamed {b} with {a}"), ("拌", "{b} Salad with {a}"), ("爆", "Quick-Fried {b} with {a}")]
SUFFIX = [("炒饭", "{} Fried Rice"), ("盖浇饭", "Rice with {}"), ("盖饭", "Rice with {}"), ("拌饭", "Rice with {}"),
          ("煲仔饭", "Claypot Rice with {}"), ("汤面", "{} Noodle Soup"), ("拌面", "Noodles with {}"), ("炒面", "Fried Noodles with {}"),
          ("拉面", "Hand-Pulled Noodles with {}"), ("米线", "Rice Noodles with {}"), ("米粉", "Rice Noodles with {}"),
          ("河粉", "Rice Noodles with {}"), ("面", "Noodles with {}"), ("饭", "Rice with {}"), ("汤", "{} Soup"), ("羹", "{} Soup"),
          ("粥", "{} Congee"), ("水饺", "{} Dumplings"), ("饺子", "{} Dumplings"), ("饺", "{} Dumplings"), ("包子", "{} Buns"),
          ("包", "{} Bun"), ("馄饨", "{} Wontons"), ("串", "{} Skewers"), ("煲", "{} Casserole"), ("锅", "{} Pot"),
          ("饼", "{} Pancake"), ("沙拉", "{} Salad"), ("奶茶", "{} Milk Tea"), ("果汁", "{} Juice"), ("汁", "{} Juice")]
PREFIX = [("鲜榨", "Freshly Squeezed {}"), ("冰", "Iced {}"), ("热", "Hot {}"), ("招牌", "Signature {}"), ("秘制", "House Special {}"), ("特色", "Special {}"), ("家常", "Home-Style {}"),
          ("农家", "Farmhouse {}"), ("老", "{}")]
SIZE = {"大份": "Large", "中份": "Medium", "小份": "Small", "大": "Large", "中": "Medium", "小": "Small", "例": "Regular",
        "半份": "Half", "位": "Per Person", "整只": "Whole", "半只": "Half"}
PRICE = re.compile(r"\s*[¥￥$]?\s*(\d+(?:\.\d+)?)\s*(元|块)?\s*((?:/|每)\s*(?:份|斤|两|位|个|只|串|碗|杯|瓶|例|盘|人|条|打|g|kg|500g))?\s*$")


def load_dishes(root: Path) -> dict[str, str]:
    d = {}
    for p in (REF / "dishes.txt", root / "我的菜名.tsv", root / "我的菜名.txt"):
        if p.is_file():
            for ln in p.read_text(encoding="utf-8-sig").splitlines():
                if ln.strip() and not ln.startswith("#") and "\t" in ln:
                    k, v = ln.split("\t", 1)
                    d[norm_dish(k)] = v.strip()
    return d


def norm_dish(s: str) -> str:
    return re.sub(r"[\s·•、，,。.!！*★☆🌶️​]+", "", s)


def ingr(s: str, join: str = "with") -> str | None:
    if s in INGR:
        return INGR[s]
    for i in range(1, len(s)):
        a, b = s[:i], s[i:]
        if a in INGR and b in INGR:
            return f"{INGR[b]} with {INGR[a]}" if join == "with" else f"{INGR[a]} and {INGR[b]}"
    return None


def compose(name: str, dishes: dict, depth: int = 0) -> str | None:
    if name in dishes:
        return dishes[name]
    if depth > 2 or len(name) < 2:
        return None
    for p, tpl in PREFIX:
        if name.startswith(p) and len(name) > len(p) + 1:
            r = compose(name[len(p):], dishes, depth + 1)
            if r:
                return tpl.format(r)
    for suf, tpl in SUFFIX:
        if name.endswith(suf) and len(name) > len(suf):
            core = name[: -len(suf)]
            r = dishes.get(core) or ingr(core, "and")
            if r:
                return tpl.format(r)
    for p, tpl in METHODS:
        if name.startswith(p) and len(name) > len(p):
            r = ingr(name[len(p):])
            if r:
                return tpl.format(r)
    for mid, tpl in JOINS:
        i = name.find(mid, 1)
        if 0 < i < len(name) - 1:
            a, b = name[:i], name[i + 1:]
            if a in INGR and b in INGR:
                return tpl.format(a=INGR[a], b=INGR[b])
    r = ingr(name)
    return r


def translate_dish(raw: str, dishes: dict) -> tuple[str, str]:
    """→ (英文, 来源)"""
    name = norm_dish(raw)
    note = ""
    m = re.search(r"[（(]([^）)]+)[）)]$", name)
    if m:
        name, note = name[: m.start()], m[1]
    else:
        for k in sorted(SIZE, key=len, reverse=True):
            if name.endswith(k) and len(name) > len(k) + 1 and k in ("大份", "中份", "小份", "半份", "整只", "半只"):
                name, note = name[: -len(k)], k
                break
    tail = f" ({SIZE[note]})" if note in SIZE else (f" ({note})" if note and note.isascii() else "")
    if name in dishes:
        return dishes[name] + tail, "词库"
    r = compose(name, dishes)
    if r:
        return r + tail, "拼的（请核对）"
    return "", "没翻"


def parse_menu(path: Path) -> list[dict]:
    rows = []
    if path.suffix.lower() == ".xlsx":
        import openpyxl
        ws = openpyxl.load_workbook(path, data_only=True).active
        head = None
        for r in ws.iter_rows(values_only=True):
            cells = ["" if v is None else str(v).strip() for v in r]
            if head is None:
                low = [c.lower() for c in cells]
                if any(c in ("菜名", "中文", "名称", "品名") for c in cells):
                    def col(*names):
                        return next((i for i, c in enumerate(low) if c in names), None)
                    head = {"cat": col("分类", "类别"), "cat_en": col("category"), "name": col("菜名", "中文", "名称", "品名"),
                            "en": col("english", "英文", "英文名"), "price": col("价格", "售价", "单价"), "src": col("来源", "怎么来的")}
                continue
            name = cells[head["name"]] if head["name"] is not None and head["name"] < len(cells) else ""
            if not name:
                continue
            g = (lambda k: cells[head[k]] if head[k] is not None and head[k] < len(cells) else "")
            rows.append({"cat": g("cat"), "cat_en": g("cat_en"), "name": name, "en": g("en"), "price": g("price"), "src": g("src")})
        if head is None:
            raise hk.UserError(f"{path.name} 第一行要有「菜名」这一列（可以再有 分类、English、价格）")
        return rows
    cat = ""
    for raw in hk.read_text(path).splitlines():
        line = raw.strip().strip("|").strip()
        if not line or line.startswith("//"):
            continue
        hm = re.match(r"^(?:#+\s*|【)?([^\d¥￥$]{1,8}?)(?:】)?[:：]?$", line)
        m = PRICE.search(line)
        if not m and hm and len(norm_dish(hm[1])) <= 6:
            cat = norm_dish(hm[1])
            continue
        if m:
            name = line[: m.start()].strip(" .·…-—:：\t")
            price = m[1] + (m[3] or "").replace(" ", "")
        else:
            name, price = line, ""
        for part in re.split(r"\s{2,}|\t", name):
            if part.strip():
                rows.append({"cat": cat, "cat_en": "", "name": part.strip(), "en": "", "price": price, "src": ""})
    if not rows:
        raise hk.UserError(f"{path.name} 里没认出菜名；一行写一道菜，如「宫保鸡丁 38」，分类单独一行")
    return rows


def cmd_menu(a):
    f = hk.need_file(a.file, ".txt", ".md", ".docx", ".xlsx", ".csv")
    if f.suffix.lower() == ".csv":
        f2 = f.with_suffix(".txt")
        raise hk.UserError(f"csv 请另存为 Excel（.xlsx），或者把内容存成 {f2.name}")
    dishes = load_dishes(out_root(a))
    rows = parse_menu(f)
    for r in rows:
        if r["en"] and r["src"] in ("", "没翻"):
            r["src"] = "已有"
        elif r["en"]:
            pass
        else:
            r["en"], r["src"] = translate_dish(r["name"], dishes)
    cats = list(dict.fromkeys(r["cat"] for r in rows))
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "中英菜单"
    ws.append(["分类", "Category", "菜名", "English", "价格", "来源"])
    for c in ws[1]:
        c.font = Font(bold=True)
    yellow, red = PatternFill("solid", fgColor="FFF2CC"), PatternFill("solid", fgColor="F8CBAD")
    for r in rows:
        ws.append([r["cat"], r["cat_en"] or CATS.get(r["cat"], ""), r["name"], r["en"], r["price"], r["src"]])
        if r["src"].startswith("拼"):
            ws.cell(ws.max_row, 4).fill = yellow
        elif r["src"] == "没翻":
            ws.cell(ws.max_row, 4).fill = red
    for col, w in zip("ABCDEF", (10, 18, 18, 44, 10, 14)):
        ws.column_dimensions[col].width = w
    root = out_root(a)
    root.mkdir(parents=True, exist_ok=True)
    title = a.title or re.sub(r"_中英菜单(_\d+)?$", "", f.stem)
    xf = hk.new_path(root / f"{title}_中英菜单.xlsx")
    wb.save(xf)
    df = write_menu_doc(rows, cats, title, a.shop, root)
    n = {k: sum(r["src"] == k or (k == "拼" and r["src"].startswith("拼")) for r in rows) for k in ("词库", "拼", "没翻", "已有")}
    print(f"{len(rows)} 道：词库里有的 {n['词库']}，按做法拼出来的 {n['拼']}（黄色，请核对）"
          + (f"，已有英文的 {n['已有']}" if n["已有"] else "") + f"，没翻的 {n['没翻']}（红色）")
    miss = [r["name"] for r in rows if r["src"] == "没翻"]
    if miss:
        print("没翻的：" + "、".join(miss[:40]) + ("…" if len(miss) > 40 else ""))
    unk = [c for c in cats if c and c not in CATS and not any(r["cat"] == c and r["cat_en"] for r in rows)]
    if unk:
        print("分类没翻的：" + "、".join(unk) + "（在 Excel 的 Category 列补上）")
    print(f"Excel：{xf}\n对照菜单 Word：{df}")
    if miss or n["拼"]:
        print("没翻的、拼的，补好或改好 Excel 的 English 列后，再对这个 Excel 运行 menu，就按改好的重新出 Word。")
    return 0


def write_menu_doc(rows, cats, title, shop, root: Path) -> Path:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
    doc = Document()
    s = doc.sections[0]
    s.left_margin = s.right_margin = Cm(2.2)
    st = doc.styles["Normal"]
    st.font.name = "Arial"
    st.font.size = Pt(11)
    st.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "微软雅黑")
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(shop or title)
    r.bold, r.font.size = True, Pt(20)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run("菜单 Menu").font.size = Pt(12)
    for c in cats:
        items = [x for x in rows if x["cat"] == c]
        if c:
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(12)
            ce = next((x["cat_en"] for x in items if x["cat_en"]), "") or CATS.get(c, "")
            r = p.add_run(c + (f"  {ce}" if ce else ""))
            r.bold, r.font.size = True, Pt(14)
        for x in items:
            p = doc.add_paragraph()
            p.paragraph_format.tab_stops.add_tab_stop(Cm(16.5), WD_TAB_ALIGNMENT.RIGHT)
            p.paragraph_format.space_after = Pt(0)
            p.add_run(x["name"]).bold = True
            if x["price"]:
                pr = x["price"]
                p.add_run("\t¥" + pr if re.match(r"^\d", pr) else "\t" + pr)
            e = doc.add_paragraph()
            e.paragraph_format.space_after = Pt(6)
            er = e.add_run(x["en"] or "（待补英文）")
            er.italic, er.font.size = True, Pt(9.5)
            er.font.color.rgb = RGBColor(0x66, 0x66, 0x66) if x["en"] else RGBColor(0xC0, 0x30, 0x30)
    f = hk.new_path(root / f"{title}_中英菜单.docx")
    doc.save(str(f))
    return f


# ---------------------------------------------------------------- 其他

def doctor():
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    for mod, why in (("PIL", "贴图、对照图"), ("docx", "对照 Word、菜单"), ("openpyxl", "菜单 Excel")):
        try:
            __import__(mod)
            print(f"  {mod}：有（{why}）")
        except ImportError:
            print(f"  {mod}：没有（{why}用不了）")
    for k, name in (("sc", "中文"), ("latin", "英文"), ("ja", "日文"), ("ko", "韩文")):
        try:
            print(f"  {name}字体：{Path(font_path(k)).name}")
        except hk.UserError:
            print(f"  {name}字体：没找到（译成{name}贴图时用 --font 指定）")
    print("Key：" + ("已配置" if pay.get_key() else "还没配（只有识别图片文字并翻译这一步要）"))
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="it.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("scan", help="识别图片文字并翻译，贴回原图、出对照 Word（要 Key）")
    c.add_argument("files", nargs="+", help="图片或放图片的文件夹")
    c.add_argument("--to", default="中文", help="译成什么：中文、英文、日文、韩文……")
    c.add_argument("--menu", action="store_true", help="菜单照片：菜名按常用英文菜名译")
    c.add_argument("--font")
    c.add_argument("--out")
    c.add_argument("--yes", action="store_true")
    c = s.add_parser("fill", help="按译文 json 重新贴图（改了译文后用）")
    c.add_argument("json")
    c.add_argument("--image")
    c.add_argument("--set", action="append", help="序号=新译文")
    c.add_argument("--to", default="中文")
    c.add_argument("--font")
    c.add_argument("--out")
    c = s.add_parser("side", help="原图 + 译文拼成一张对照图（译文你自己写好）")
    c.add_argument("image")
    c.add_argument("text", help="译文：txt 文件、scan 出的 json，或直接写文字")
    c.add_argument("--to", default="中文", help="译文是什么语言（选字体用）")
    c.add_argument("--font")
    c.add_argument("--out")
    c = s.add_parser("menu", help="中文菜单（txt、Word、Excel）→ 中英对照菜单")
    c.add_argument("file")
    c.add_argument("--shop", help="店名，放菜单最上面")
    c.add_argument("--title")
    c.add_argument("--out")
    return hk.run(p, {"scan": cmd_scan, "fill": cmd_fill, "side": cmd_side, "menu": cmd_menu}, argv)


if __name__ == "__main__":
    sys.exit(main())
