"""原图里的复杂图标：从原图裁下来，嵌成位图或在本机描成矢量路径。

作图方案里写成 image 元素：
  {"type": "image", "xywh": [x, y, w, h]}                    从原图同一位置裁下来，原样嵌进去
  {"type": "image", "xywh": [x, y, w, h], "trace": true}     裁下来再描成矢量路径（能改颜色、能拆开）
  {"type": "image", "xywh": [...], "crop": [x, y, w, h]}     从原图别的位置裁（毫米，按原图坐标）
  {"type": "image", "xywh": [...], "path": "图标.png"}       用单独的图片文件，不从原图裁

描边前先降噪、把颜色归成几种、和四边连着的背景变透明，再交给 vtracer 描。都在本机跑，不联网。
"""

import io
import os
import re

import numpy as np
from PIL import Image, ImageDraw, ImageFilter

# 细节档位：colors 最多几种颜色，merge 两种颜色差多少以内算一种（RGB 三项差值之和），
# speckle 小于多少像素的碎块丢掉（按长边 1000 像素算），min_share 占比低于多少的颜色不要
DETAIL = {
    "低": dict(colors=8, merge=60, speckle=40, min_share=0.004),
    "中": dict(colors=14, merge=42, speckle=24, min_share=0.0015),
    "高": dict(colors=24, merge=28, speckle=12, min_share=0.0005),
}
DETAIL_ALIAS = {"low": "低", "medium": "中", "mid": "中", "high": "高"}

# 描边时把图缩放到这个长边（小图放大曲线更平滑，大图缩小不至于太碎）
TRACE_SIDE = 1000
TRACE_MAX_SIDE = 2000
# 路径太多 PPT 会很卡
MANY_PATHS = 400

_SRC_CACHE = {}
_TRACE_CACHE = {}


class Source:
    """原图和毫米坐标的对应关系：原图整张铺满 source_width_mm 宽。"""

    def __init__(self, path, width_mm):
        self.path = path
        self.img = Image.open(path).convert("RGBA")
        self.px_w, self.px_h = self.img.size
        self.width_mm = float(width_mm)
        self.height_mm = self.width_mm * self.px_h / self.px_w
        self.px_per_mm = self.px_w / self.width_mm

    def crop_mm(self, box):
        x, y, w, h = box
        k = self.px_per_mm
        l, t = max(0, round(x * k)), max(0, round(y * k))
        r, b = min(self.px_w, round((x + w) * k)), min(self.px_h, round((y + h) * k))
        if r - l < 2 or b - t < 2:
            raise ValueError(f"裁剪范围 {box} 落在原图外面或太小（原图 {self.width_mm:.1f}×{self.height_mm:.1f} mm）")
        return self.img.crop((l, t, r, b))


def source_of(spec):
    """作图方案里的原图。没写 source 返回 None。"""
    src = spec.get("source")
    if not src:
        return None
    path = src if os.path.isabs(src) else os.path.join(spec.get("_base", "."), src)
    key = (os.path.abspath(path), spec.get("source_width_mm"))
    if key not in _SRC_CACHE:
        if not os.path.exists(path):
            raise FileNotFoundError(f"找不到原图 {path}")
        _SRC_CACHE[key] = Source(path, spec.get("source_width_mm") or spec["width_mm"])
    return _SRC_CACHE[key]


def element_image(e, spec):
    """取 image 元素对应的图片（RGBA）。"""
    if e.get("path"):
        path = e["path"] if os.path.isabs(e["path"]) else os.path.join(spec["_base"], e["path"])
        if not os.path.exists(path):
            raise FileNotFoundError(f"找不到图片文件 {path}")
        return Image.open(path).convert("RGBA")
    src = source_of(spec)
    if src is None:
        raise ValueError("没写 path，作图方案里也没有 source（原图）可以裁")
    return src.crop_mm(e.get("crop") or e["xywh"])


def background_rgb(img):
    """估背景色：取四条边上出现最多的颜色。"""
    a = np.asarray(img.convert("RGB"))
    edge = np.concatenate([a[0], a[-1], a[:, 0], a[:, -1]])
    q = (edge // 8).astype(np.int32)
    keys = q[:, 0] * 1024 + q[:, 1] * 32 + q[:, 2]
    vals, counts = np.unique(keys, return_counts=True)
    k = vals[counts.argmax()]
    sel = edge[keys == k]
    return tuple(int(v) for v in sel.mean(axis=0))


def _hex(rgb):
    return "#%02X%02X%02X" % tuple(rgb[:3])


def _parse_hex(s):
    s = s.lstrip("#")
    return tuple(int(s[i:i + 2], 16) for i in (0, 2, 4))


def _dist(a, b):
    """RGB 三项差值之和。a 是 (N, 3)，b 是 (K, 3)，返回 (N, K)。"""
    return np.abs(a[:, None, :].astype(np.int32) - b[None, :, :].astype(np.int32)).sum(axis=2)


def _cluster(px, merge, min_count):
    """把像素按颜色贪心聚类：先按 16 级分箱数数，从多到少收，离已收颜色近的并进去。"""
    if len(px) == 0:
        return []
    q = (px // 16).astype(np.int32)
    keys = q[:, 0] * 256 + q[:, 1] * 16 + q[:, 2]
    vals, inv, counts = np.unique(keys, return_inverse=True, return_counts=True)
    sums = np.zeros((len(vals), 3))
    np.add.at(sums, inv, px)
    means = sums / counts[:, None]
    centers, weight = [], []
    for i in np.argsort(-counts):
        c = means[i]
        if centers:
            d = np.abs(np.array(centers) - c).sum(axis=1)
            j = int(d.argmin())
            if d[j] < merge:
                weight[j] += counts[i]
                continue
        centers.append(c)
        weight.append(int(counts[i]))
    return [(tuple(int(round(v)) for v in c), w) for c, w in zip(centers, weight) if w >= min_count]


def _unexplained(px, pal, tol=30):
    """哪些像素既不像调色板里的某种颜色，也不像其中两种颜色的过渡（抗锯齿边）。细线的颜色靠这个补回来。"""
    p = px.astype(np.float64)
    c = np.array(pal, dtype=np.float64)
    best = np.abs(p[:, None, :] - c[None]).sum(axis=2).min(axis=1)
    for i in range(len(c)):
        for j in range(i + 1, len(c)):
            d = c[j] - c[i]
            dd = (d * d).sum()
            if dd == 0:
                continue
            t = np.clip(((p - c[i]) @ d) / dd, 0, 1)
            proj = c[i] + t[:, None] * d
            best = np.minimum(best, np.abs(p - proj).sum(axis=1))
    return best > tol


def palette(img, detail="中"):
    """找图里的颜色：背景色排第一，后面是主要颜色。"""
    prm = DETAIL[detail]
    small = img.convert("RGB")
    small.thumbnail((500, 500))
    a = np.asarray(small).astype(np.int32)
    bg = background_rgb(small)
    # 局部平坦的像素才是「真颜色」，边上的抗锯齿像素不算
    pad = np.pad(a, ((1, 1), (1, 1), (0, 0)), mode="edge")
    spread = np.zeros(a.shape[:2], dtype=np.int32)
    for dy in (0, 1, 2):
        for dx in (0, 1, 2):
            sh = pad[dy:dy + a.shape[0], dx:dx + a.shape[1]]
            spread = np.maximum(spread, np.abs(sh - a).sum(axis=2))
    px = a.reshape(-1, 3)
    flat = spread.reshape(-1) < 36
    total = len(px)
    pal = [bg]

    def take(cands):
        for c, w in cands:
            if len(pal) >= prm["colors"]:
                return
            # 已有颜色或两种已有颜色的过渡（抗锯齿、JPEG 晕开的边）不算新颜色
            if not _unexplained(np.array([c]), pal, prm["merge"])[0]:
                continue
            pal.append(c)

    take(_cluster(px[flat], prm["merge"] * 0.6, prm["min_share"] * total))
    # 细线、小字：没有平坦像素，但颜色和已有的都不像
    rest = px[~flat]
    if len(rest) and len(pal) < prm["colors"]:
        sample = min(len(rest), 20000)
        if len(rest) > sample:
            rest = rest[np.random.default_rng(0).choice(len(rest), sample, replace=False)]
        odd = rest[_unexplained(rest, pal, prm["merge"])]
        # 抽样后的像素数折回全图，门槛放宽到平坦颜色的三成：细线本来就占得少
        need = prm["min_share"] * total * 0.3 * sample / max(1, int((~flat).sum()))
        take(_cluster(odd, prm["merge"] * 1.5, need))
    return pal


def _prepare(img, detail, keep_background, all_background=False):
    """描边前的预处理：降噪，每个像素归到最近的颜色，和四边连着的背景变透明。返回 (RGBA 图, 缩放倍数)。

    all_background：背景色不管连不连着四边都变透明（黑白线稿用：框里的白底就是纸，不是一块白色）。"""
    work = img.convert("RGBA")
    flat = Image.new("RGB", work.size, "white")
    flat.paste(work, mask=work.split()[3])
    w0, h0 = flat.size
    side = max(w0, h0)
    scale = (TRACE_SIDE if side < TRACE_SIDE else min(side, TRACE_MAX_SIDE)) / side
    if abs(scale - 1) > 0.02:
        flat = flat.resize((max(1, round(w0 * scale)), max(1, round(h0 * scale))), Image.LANCZOS)
    flat = flat.filter(ImageFilter.MedianFilter(3))
    pal = palette(flat, detail)
    a = np.asarray(flat)
    H, W = a.shape[:2]
    # 分块算最近颜色，免得大图一次占太多内存
    idx = np.empty(H * W, dtype=np.int32)
    px = a.reshape(-1, 3)
    cp = np.array(pal)
    for s in range(0, len(px), 200000):
        idx[s:s + 200000] = _dist(px[s:s + 200000], cp).argmin(axis=1)
    out = cp[idx].reshape(H, W, 3).astype(np.uint8)
    alpha = np.full((H, W), 255, dtype=np.uint8)
    if all_background and not keep_background:
        alpha[(idx == 0).reshape(H, W)] = 0
    elif not keep_background:
        m = Image.fromarray(((idx == 0).reshape(H, W) * 255).astype(np.uint8)).copy()
        border = [(x, 0) for x in range(W)] + [(x, H - 1) for x in range(W)] + \
                 [(0, y) for y in range(H)] + [(W - 1, y) for y in range(H)]
        for p in border:
            if m.getpixel(p) == 255:
                ImageDraw.floodfill(m, p, 128)
        alpha[np.asarray(m) == 128] = 0
    rgba = Image.fromarray(np.dstack([out, alpha]), "RGBA")
    return rgba, scale


def trace(img, detail="中", mono=False, keep_background=False):
    """把图片描成矢量路径。

    返回 (路径列表, 图片宽, 图片高)。每条路径是 {"fill": "#RRGGBB", "subpaths": [[段, ...], ...]}，
    段是 ("M", (x, y)) / ("L", (x, y)) / ("C", (x1, y1), (x2, y2), (x, y))，坐标单位是原图像素。
    """
    import vtracer

    detail = DETAIL_ALIAS.get(str(detail).lower(), detail)
    if detail not in DETAIL:
        detail = "中"
    w0, h0 = img.size
    raw = io.BytesIO()
    img.save(raw, format="PNG")
    key = (hash(raw.getvalue()), detail, mono, keep_background)
    if key in _TRACE_CACHE:
        return _TRACE_CACHE[key]

    if mono:
        g = img.convert("L")
        thr = np.asarray(g).mean() * 0.8
        img = g.point(lambda v: 0 if v < thr else 255).convert("RGB")
    work, scale = _prepare(img, "低" if mono else detail, keep_background, all_background=mono)
    buf = io.BytesIO()
    work.save(buf, format="PNG")
    speckle = max(2, round(DETAIL[detail]["speckle"] * max(work.size) / TRACE_SIDE))
    svg = vtracer.convert_raw_image_to_svg(
        buf.getvalue(), img_format="png", colormode="color", hierarchical="stacked", mode="spline",
        filter_speckle=speckle, color_precision=8, layer_difference=1,
        corner_threshold=60, length_threshold=4.0, max_iterations=10, splice_threshold=45,
        path_precision=2)

    W, H = work.size
    paths = []
    for attrs in re.findall(r"<path ([^>]+?)/>", svg):
        d = re.search(r'\bd="([^"]+)"', attrs)
        if not d:
            continue
        fill = re.search(r'fill="([^"]+)"', attrs)
        fill = fill.group(1) if fill else "#000000"
        if not fill.startswith("#"):
            fill = "#000000"
        tr = re.search(r"translate\(([-\d.]+),\s*([-\d.]+)\)", attrs)
        dx, dy = (float(tr.group(1)), float(tr.group(2))) if tr else (0.0, 0.0)
        subs = _parse_d(d.group(1), dx, dy)
        if not subs:
            continue
        paths.append({"fill": fill.upper(), "subpaths": subs})

    s = 1.0 / scale
    for p in paths:
        p["subpaths"] = [[(seg[0],) + tuple((pt[0] * s, pt[1] * s) for pt in seg[1:]) for seg in sp]
                         for sp in p["subpaths"]]
    out = (paths, w0, h0)
    _TRACE_CACHE[key] = out
    return out


def _parse_d(d, dx, dy):
    toks = re.findall(r"[MLCZmlcz]|-?\d*\.?\d+(?:e-?\d+)?", d)
    subs, cur, cmd, i = [], None, None, 0
    start = (0.0, 0.0)
    while i < len(toks):
        t = toks[i]
        if t.isalpha():
            cmd = t.upper()
            i += 1
            if cmd == "Z":
                if cur:
                    cur.append(("L", start))
                    subs.append(cur)
                cur = None
            continue
        n = {"M": 2, "L": 2, "C": 6}.get(cmd)
        if n is None:
            i += 1
            continue
        nums = [float(x) for x in toks[i:i + n]]
        i += n
        if len(nums) < n:
            break
        pts = [(nums[k] + dx, nums[k + 1] + dy) for k in range(0, n, 2)]
        if cmd == "M":
            if cur:
                subs.append(cur)
            cur = [("M", pts[0])]
            start = pts[0]
            cmd = "L"
        elif cur is not None:
            cur.append((cmd,) + tuple(pts))
    if cur:
        subs.append(cur)
    return subs


def flatten(subpath, steps=8):
    """把一条子路径里的曲线拆成折线（PPT 的自由曲线只认直线段）。"""
    pts = []
    for seg in subpath:
        if seg[0] in ("M", "L"):
            pts.append(seg[1])
        else:
            p0 = pts[-1] if pts else seg[1]
            p1, p2, p3 = seg[1], seg[2], seg[3]
            for k in range(1, steps + 1):
                t = k / steps
                u = 1 - t
                pts.append((u ** 3 * p0[0] + 3 * u * u * t * p1[0] + 3 * u * t * t * p2[0] + t ** 3 * p3[0],
                            u ** 3 * p0[1] + 3 * u * u * t * p1[1] + 3 * u * t * t * p2[1] + t ** 3 * p3[1]))
    return pts


def erase(img, boxes, xywh):
    """把图里几块矩形（画布毫米）抹成它四周的颜色。图标里的字先抹掉，再用 text 元素另写，字才改得了。"""
    if not boxes:
        return img
    x, y, bw, bh = xywh
    img = img.convert("RGBA").copy()
    a = np.asarray(img).copy()
    H, W = a.shape[:2]
    for b in boxes:
        l = max(0, int((b[0] - x) / bw * W))
        t = max(0, int((b[1] - y) / bh * H))
        r = min(W, int(np.ceil((b[0] + b[2] - x) / bw * W)))
        btm = min(H, int(np.ceil((b[1] + b[3] - y) / bh * H)))
        if r - l < 1 or btm - t < 1:
            continue
        ring = []
        if t > 0:
            ring.append(a[t - 1, l:r])
        if btm < H:
            ring.append(a[btm, l:r])
        if l > 0:
            ring.append(a[t:btm, l - 1])
        if r < W:
            ring.append(a[t:btm, r])
        if not ring:
            continue
        a[t:btm, l:r] = np.median(np.concatenate(ring), axis=0).astype(np.uint8)
    return Image.fromarray(a, "RGBA")


def trace_element(e, spec):
    """描好的路径，坐标已换成画布毫米。返回 (路径列表, 提醒)。"""
    img = erase(element_image(e, spec), e.get("erase"), e["xywh"])
    paths, w, h = trace(img, e.get("detail", "中"), bool(e.get("mono")), bool(e.get("keep_background")))
    x, y, bw, bh = e["xywh"]
    sx, sy = bw / w, bh / h
    out = []
    for p in paths:
        subs = [[(seg[0],) + tuple((x + pt[0] * sx, y + pt[1] * sy) for pt in seg[1:]) for seg in sp]
                for sp in p["subpaths"]]
        out.append({"fill": p["fill"], "subpaths": subs})
    note = None
    if len(out) > MANY_PATHS:
        note = (f"元素 {e.get('id')} 描出来 {len(out)} 条路径，放进 PPT 会很卡。"
                f"可以写 \"detail\": \"低\"，或去掉 trace 直接嵌原图")
    if not out:
        note = f"元素 {e.get('id')} 描边后什么都没剩下，裁剪范围可能是空白，或者图标颜色和背景太接近"
    return out, note


# ---------------------------------------------------------------- 画到 matplotlib


SHADOW = {"dx": 1.0, "dy": 1.0, "blur": 2.0, "color": "#000000", "alpha": 0.15}


def shadow_of(e):
    """方框的阴影参数（毫米）。"shadow": true 用默认值，也可以写成对象改其中几项。没有阴影返回 None。"""
    s = e.get("shadow")
    if not s:
        return None
    out = dict(SHADOW)
    if isinstance(s, dict):
        out.update({k: s[k] for k in SHADOW if k in s})
    return out


def draw_image(ax, e, spec, checks):
    """替换示意图引擎里的 image：支持从原图裁剪、描成矢量。"""
    from matplotlib.patches import PathPatch, Rectangle
    from matplotlib.path import Path

    x, y, w, h = e["xywh"]
    z = e.get("z", 2)
    try:
        if e.get("trace"):
            paths, note = trace_element(e, spec)
            if note:
                checks["warnings"].append(note)
            for p in paths:
                verts, codes = [], []
                for sp in p["subpaths"]:
                    for seg in sp:
                        if seg[0] == "M":
                            verts.append(seg[1])
                            codes.append(Path.MOVETO)
                        elif seg[0] == "L":
                            verts.append(seg[1])
                            codes.append(Path.LINETO)
                        else:
                            verts += list(seg[1:])
                            codes += [Path.CURVE4] * 3
                ax.add_patch(PathPatch(Path(verts, codes), fc=p["fill"], ec="none",
                                       alpha=e.get("alpha", 1.0), zorder=z))
        else:
            img = erase(element_image(e, spec), e.get("erase"), e["xywh"])
            ax.imshow(np.asarray(img), extent=(x, x + w, y + h, y), zorder=z,
                      interpolation=e.get("interpolation", "lanczos"))
    except (FileNotFoundError, ValueError) as ex:
        checks["problems"].append(f"元素 {e.get('id')}：{ex}")
        return
    if e.get("frame"):
        ax.add_patch(Rectangle((x, y), w, h, fc="none", ec=e.get("edge", "#4D4D4D"),
                               lw=e.get("line_width", spec["_lw"]), zorder=z + 1))
    checks["elements"].append(("image", e.get("id"), (x, y, w, h)))
