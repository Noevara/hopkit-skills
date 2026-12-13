#!/usr/bin/env python3
"""Hopkit 三维结构图 —— 命令行入口。

用法：
  vis3d.py presets                              列出画法、配色和期刊规格
  vis3d.py info  结构文件                       看看里面有什么，不出图
  vis3d.py check 作图方案.json                  只校验，不出图
  vis3d.py draw  作图方案.json [--out 目录] [--name 文件名]
  vis3d.py render 绘图脚本.py                   运行改过的绘图脚本

能读：PDB、mmCIF、STL、OBJ。
"""

import argparse
import json
import os
import re
import shutil
import sys
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import numpy as np  # noqa: E402

import struct_io as sio  # noqa: E402
import render3d as r3  # noqa: E402

# 期刊规格和 zhiyan-data-figure / zhiyan-schematic 用同一套，同一篇文章里规格统一
PRESETS = {
    "nature": {"width": 89, "height": 75, "latin": "Arial", "cjk": "黑体",
               "size": 7, "min_size": 5, "dpi": 600, "formats": ["png", "pdf", "svg"]},
    "science": {"width": 55, "height": 60, "latin": "Arial", "cjk": "黑体",
                "size": 7, "min_size": 5, "dpi": 600, "formats": ["png", "pdf", "svg"]},
    "cell": {"width": 85, "height": 75, "latin": "Arial", "cjk": "黑体",
             "size": 7, "min_size": 6, "dpi": 1000, "formats": ["png", "pdf", "svg"]},
    "acs": {"width": 84.7, "height": 75, "latin": "Arial", "cjk": "黑体",
            "size": 7, "min_size": 4.5, "dpi": 600, "formats": ["png", "pdf"]},
    "elsevier": {"width": 90, "height": 80, "latin": "Arial", "cjk": "黑体",
                 "size": 7, "min_size": 6, "dpi": 1000, "formats": ["png", "pdf"]},
    "wiley": {"width": 85, "height": 75, "latin": "Arial", "cjk": "黑体",
              "size": 7, "min_size": 6, "dpi": 600, "formats": ["png", "pdf"]},
    "rsc": {"width": 83, "height": 75, "latin": "Arial", "cjk": "黑体",
            "size": 7, "min_size": 6, "dpi": 600, "formats": ["png", "pdf"]},
    "ieee": {"width": 88.9, "height": 80, "latin": "Times New Roman", "cjk": "宋体",
             "size": 9, "min_size": 8, "dpi": 600, "formats": ["png", "pdf"]},
    "中文期刊": {"width": 84, "height": 75, "latin": "Times New Roman", "cjk": "宋体",
             "size": 7.5, "min_size": 6.5, "dpi": 600, "formats": ["png", "pdf"]},
    "学位论文": {"width": 110, "height": 90, "latin": "Times New Roman", "cjk": "宋体",
             "size": 9, "min_size": 7.5, "dpi": 600, "formats": ["png", "svg", "pdf"]},
    "汇报PPT": {"width": 150, "height": 110, "latin": "Arial", "cjk": "微软雅黑",
             "size": 14, "min_size": 12, "dpi": 200, "formats": ["png", "svg"]},
    "自定义": {"width": 120, "height": 90, "latin": "Arial", "cjk": "黑体",
            "size": 9, "min_size": 5, "dpi": 600, "formats": ["png", "pdf", "svg"]},
}

# 视角向量指向相机所在的一侧（从结构看向相机），默认 z 朝上
DEFAULT_VIEWS = {
    "正面": (0.0, -1.0, 0.0),
    "斜视": (0.9, -0.55, 0.5),
    "侧面": (1.0, 0.0, 0.0),
    "俯视": (0.0, 0.0, 1.0),
    "沿c轴": (0.0, 0.0, 1.0),
}


# ---------------------------------------------------------------- 字体


FONT_CANDIDATES = {
    "宋体": ["Songti SC", "SimSun", "Noto Serif CJK SC", "Source Han Serif SC"],
    "黑体": ["Heiti SC", "SimHei", "Noto Sans CJK SC", "Source Han Sans SC"],
    "微软雅黑": ["Microsoft YaHei", "PingFang SC", "Noto Sans CJK SC"],
    "楷体": ["Kaiti SC", "KaiTi"],
}
LATIN_CANDIDATES = {
    "Arial": ["Arial", "Helvetica", "Liberation Sans", "DejaVu Sans"],
    "Times New Roman": ["Times New Roman", "Times", "Liberation Serif", "DejaVu Serif"],
}


def resolve_font(name):
    from matplotlib import font_manager as fm
    if not name:
        return "DejaVu Sans"
    for cand in FONT_CANDIDATES.get(name, [name]) + [name]:
        try:
            path = fm.findfont(cand, fallback_to_default=False)
            if path and os.path.exists(path):
                return cand
        except Exception:
            continue
    return "DejaVu Sans"


# ---------------------------------------------------------------- 取用


def choose_atoms(struct, spec):
    """按作图方案决定画哪些原子。返回一个 Structure 和一句说明。"""
    notes = []
    work = struct
    if not spec.get("show_hydrogens", False) and work.has_hydrogens():
        n0 = len(work)
        work = work.without_hydrogens()
        notes.append(f"隐藏了 {n0 - len(work)} 个氢原子（要显示就把 show_hydrogens 改成 true）")

    lig = spec.get("ligands", "auto")
    if work.kind == "atoms" and len(work):
        is_lig = np.array([_is_ligand(work, i) for i in range(len(work))])
        if lig == "only":
            if is_lig.any():
                work = work.select(is_lig)
                notes.append(f"只画配体 / 离子 / 水，共 {len(work)} 个原子")
            else:
                notes.append("没找到配体、离子或水，画的是全部原子")
        elif lig == "hide":
            if is_lig.any():
                work = work.select(~is_lig)
                notes.append(f"隐藏了配体、离子和水，共 {int(is_lig.sum())} 个原子")
        elif lig == "auto" and is_lig.any():
            notes.append(f"保留了 {int(is_lig.sum())} 个配体 / 离子 / 水原子"
                         "（不想要就把 ligands 改成 hide）")

    chains = spec.get("chains")
    if chains and work.kind == "atoms":
        want = {str(c) for c in chains}
        mask = np.array([c in want for c in work.chains])
        if mask.any() and not mask.all():
            n0 = len(work)
            work = work.select(mask)
            notes.append(f"只画链 {'、'.join(sorted(want))}，从 {n0} 个原子减到 {len(work)} 个")
        elif not mask.any():
            notes.append(f"指定的链 {'、'.join(sorted(want))} 在结构里不存在，已忽略")
    return work, notes


def _is_ligand(struct, i):
    if struct.hetero[i]:
        rn = struct.resnames[i].upper()
        if rn in ("HOH", "WAT", "DOD", "SOL"):
            return True
        # 标准氨基酸、核苷酸不算配体
        if rn in AMINO and struct.atomnames[i] in BACKBONE:
            return False
        return True
    return False


AMINO = {
    "ALA", "ARG", "ASN", "ASP", "CYS", "GLN", "GLU", "GLY", "HIS", "ILE",
    "LEU", "LYS", "MET", "PHE", "PRO", "SER", "THR", "TRP", "TYR", "VAL",
    "MSE", "SEC", "PYL", "ASX", "GLX", "UNK",
}
BACKBONE = {"N", "CA", "C", "O", "OXT", "CB"}


# ---------------------------------------------------------------- 绘图


def render_spec(spec, out_dir, base_dir=".", stem=None, overwrite=False):
    """画一张图，返回 (写出的文件, 检查结果, 文件名, 尺寸, 字体说明)。

    overwrite=False 时同名图自动加 _2、_3，不盖掉旧版；
    改脚本重画的是同一张图，传 True 直接覆盖。
    """
    checks = {"problems": [], "warnings": [], "notes": []}
    path = spec.get("structure")
    if not path:
        raise sio.StructureError("作图方案里没写 structure（结构文件路径）。")
    full = path if os.path.isabs(path) else os.path.join(base_dir, path)
    obj = sio.read_any(full)

    preset = PRESETS.get(spec.get("preset", "中文期刊"))
    if preset is None:
        raise sio.StructureError(
            f"不认识的 preset「{spec.get('preset')}」。可选：{'、'.join(PRESETS)}")

    W = float(spec.get("width_mm") or preset["width"])
    H = float(spec.get("height_mm") or preset["height"])
    dpi = int(spec.get("dpi") or preset["dpi"])
    formats = spec.get("formats") or preset["formats"]
    background = spec.get("background", "white")
    fs = float(spec.get("font_size") or preset["size"])

    want_cjk = resolve_font(spec.get("font") or preset["cjk"])
    want_latin = resolve_font(spec.get("font_latin") or preset["latin"])
    fonts = (want_cjk, want_latin)

    view = spec.get("view", "斜视")
    if isinstance(view, str):
        vec = DEFAULT_VIEWS.get(view)
        if vec is None:
            checks["warnings"].append(
                f"不认识的视角「{view}」，已按斜视画。可选：{'、'.join(DEFAULT_VIEWS)}")
            vec = DEFAULT_VIEWS["斜视"]
    else:
        vec = tuple(float(v) for v in view)

    style = spec.get("style", "球棍")
    if style not in r3.STYLES:
        raise sio.StructureError(f"不认识的 style「{style}」。可选：{'、'.join(r3.STYLES)}")
    coloring = spec.get("coloring", "元素")
    if coloring not in r3.COLORINGS:
        raise sio.StructureError(f"不认识的 coloring「{coloring}」。可选：{'、'.join(r3.COLORINGS)}")

    if obj.kind == "atoms":
        work, notes = choose_atoms(obj, spec)
    else:
        work, notes = obj, []
    checks["notes"] = notes
    if work.kind == "atoms" and len(work) == 0:
        raise sio.StructureError("筛完之后没有原子可画，检查一下 chains / ligands 设置。")

    up_hint = spec.get("up", (0, 0, 1))
    single = spec.get("color") or "#4C8FBF"

    # 相机分两步定：先用单位缩放把图元都做出来，量出它们实际占多大，
    # 再按这个尺寸反解缩放和中心，最后用定好的相机重做一遍。
    # 不按世界包围盒估——球棍的半径是三维尺寸，投影后不会再缩，
    # 而且斜着看的时候包围盒的角并不落在成像平面上，估出来会偏。
    pad = 1.0
    head = 0.0
    if spec.get("title"):
        head = fs * 0.3528 * 2.6
    avail_w = W - pad * 2
    avail_h = H - pad * 2 - head
    if avail_w <= 4 or avail_h <= 4:
        raise sio.StructureError(
            f"画布 {W:g}×{H:g} mm 扣掉边距后放不下图，改用大一点的画布或去掉标题。")
    avail_cx = W / 2.0
    avail_cy = pad + head + avail_h / 2.0

    probe = r3.Camera(np.zeros(3), vec, up_hint=up_hint, zoom=1.0)
    prims = _build_prims(work, probe, spec, style, coloring, single)
    if spec.get("cell"):
        _draw_cell(work, obj, probe, prims, spec)

    u0, u1, v0, v1 = _prim_bounds(prims)
    if u0 is None:
        raise sio.StructureError("没画出一个图元，检查一下结构文件和画法设置。")
    scale = min(avail_w / max(u1 - u0, 1e-6), avail_h / max(v1 - v0, 1e-6))
    scale *= float(spec.get("zoom") or 1.0)

    cam = r3.Camera(np.zeros(3), vec, up_hint=up_hint, zoom=scale)
    # 把图元在成像平面上的中心挪到可用区中心上。
    # 成像平面 y 向上、画布 y 向下：可用区中心在成像平面上的高度是 H/2 - avail_cy。
    u_mid, v_mid = (u0 + u1) / 2.0, (v0 + v1) / 2.0
    cam.center = (cam.right * (u_mid - (avail_cx - W / 2.0) / scale)
                  + cam.up * (v_mid - (H / 2.0 - avail_cy) / scale))

    prims = _build_prims(work, cam, spec, style, coloring, single)
    if spec.get("cell"):
        _draw_cell(work, obj, cam, prims, spec)

    stem = stem or spec.get("title") or os.path.splitext(os.path.basename(full))[0]
    stem = re.sub(r"[\\/:*?\"<>|]", "_", str(stem))
    os.makedirs(out_dir, exist_ok=True)
    if not overwrite:
        stem = _unique_stem(out_dir, stem)

    written = []
    low_res = spec.get("_preview_dpi", 110)
    for fmt in formats:
        fmt = fmt.lower().lstrip(".")
        out = os.path.join(out_dir, f"{stem}.{fmt}")
        shading = 3 if fmt in ("svg", "pdf") else 10
        r3.render(prims, W, H, out, dpi=dpi, background=background,
                  shading_steps=shading, fonts=fonts, font_size=fs,
                  title=spec.get("title"), credit=spec.get("credit"))
        written.append(out)

    prev = os.path.join(out_dir, f"{stem}_预览.png")
    r3.render(prims, W, H, prev, dpi=low_res, background=background,
              shading_steps=10, fonts=fonts, font_size=fs,
              title=spec.get("title"), credit=spec.get("credit"))
    written.append(prev)

    checks["elements"] = [("结构" if work.kind == "atoms" else "网格",
                           os.path.basename(full), tuple(work.extent))]
    _check(work, prims, W, H, preset, checks)
    if spec.get("title"):
        b = _prim_bounds(prims)
        if b[0] is not None and H / 2.0 - b[3] < pad + head - 0.3:
            checks["problems"].append(
                "结构压到了标题上。把 zoom 调小一点，或去掉 title 改在图注里写。")
    return written, checks, stem, (W, H), f"{want_cjk} / {want_latin}"


def _unique_stem(out_dir, stem):
    exts = ("png", "pdf", "svg", "tif", "tiff")
    if not any(os.path.exists(os.path.join(out_dir, f"{stem}.{f}")) for f in exts):
        return stem
    i = 2
    while any(os.path.exists(os.path.join(out_dir, f"{stem}_{i}.{f}")) for f in exts):
        i += 1
    return f"{stem}_{i}"


def _build_prims(work, cam, spec, style, coloring, single):
    prims = r3.Prims()
    if work.kind == "mesh":
        r3.draw_mesh(work, cam, prims, coloring=spec.get("mesh_coloring", "单色"),
                     single_color=single, cmap=spec.get("cmap", "viridis"))
    elif style == "主链管":
        r3.draw_backbone_tube(work, cam, prims, coloring=coloring,
                              single_color=single,
                              tube_radius=float(spec.get("tube_radius") or 0.9))
    else:
        r3.draw_atoms(work, cam, prims, style=style, coloring=coloring,
                      radius_scale=float(spec.get("radius_scale") or 1.0),
                      single_color=single,
                      bond_radius=(float(spec["bond_radius"])
                                   if spec.get("bond_radius") else None),
                      bond_color=spec.get("bond_color") or "#9A9A9A",
                      bond_style=spec.get("bond_style", "同色棍"))
    return prims


def _draw_cell(work, obj, cam, prims, spec):
    """画晶胞外框。给的是 abc 三个矢量（按结构文件的惯用设置），没给就不画。"""
    cell = spec.get("cell")
    if not isinstance(cell, dict):
        return
    a = cell.get("a")
    b = cell.get("b")
    c = cell.get("c")
    if not (a and b and c):
        return
    a, b, c = (np.asarray(v, float) for v in (a, b, c))
    org = np.asarray(cell.get("origin", (0.0, 0.0, 0.0)), float)
    if cell.get("auto") and work.kind == "atoms" and len(work):
        # 让框套住整个结构：以结构中心为原点往回挪半个体对角线
        org = work.center - (a + b + c) / 2
    corners = [org, org + a, org + a + b, org + b,
               org + c, org + a + c, org + a + b + c, org + b + c]
    r3.draw_cell_box(corners, cam, prims, color=cell.get("color", "#666666"),
                     width=float(cell.get("width") or 0.8))


def _prim_bounds(prims):
    """量出所有图元在成像平面上占的范围，含球和棍的半径。返回 (u0, u1, v0, v1)。"""
    us, vs = [], []
    for _, xy, r, _, _ in prims.spheres:
        us += [xy[0] - r, xy[0] + r]
        vs += [xy[1] - r, xy[1] + r]
    for kind, geom, radii, _, _, _, _ in prims.tris:
        if kind == "quad":
            x0, y0, x1, y1 = geom
            r0, r1 = radii
            us += [x0 - r0, x0 + r0, x1 - r1, x1 + r1]
            vs += [y0 - r0, y0 + r0, y1 - r1, y1 + r1]
        else:
            for x, y in geom:
                us.append(x)
                vs.append(y)
    for _, xy, r, _, _ in prims.strips:
        us += [xy[:, 0].min() - r, xy[:, 0].max() + r]
        vs += [xy[:, 1].min() - r, xy[:, 1].max() + r]
    for _, xy, _, _, _, _ in prims.lines:
        us += [xy[:, 0].min(), xy[:, 0].max()]
        vs += [xy[:, 1].min(), xy[:, 1].max()]
    for _, xy, _, _, _, _, _, _ in prims.labels:
        us += [xy[0] - 1.0, xy[0] + 1.0]
        vs += [xy[1] - 1.0, xy[1] + 1.0]
    if not us:
        return None, None, None, None
    return min(us), max(us), min(vs), max(vs)


def _check(work, prims, W, H, preset, checks):
    """出图检查。只查得出机器能判的，图对不对还得自己看。"""
    for _, xy, r, _, _ in prims.spheres:
        x, y = r3.to_px(xy, W, H)
        if x - r < -0.2 or x + r > W + 0.2 or y - r < -0.2 or y + r > H + 0.2:
            checks["problems"].append(
                f"有原子画到了画布外（位置 {x:.1f}, {y:.1f} mm，画布 {W:g}×{H:g} mm）。"
                "把 zoom 调小一点，或改用大一号的画布尺寸。")
            break
    if work.kind == "atoms" and len(work):
        if not work.has_hydrogens() and len(work) < 60:
            checks["warnings"].append(
                f"这个结构只有 {len(work)} 个原子、又没有氢原子，球棍图看起来会偏空。"
                "确认一下读进来的文件对不对。")
    if len(prims.tris) > 80000:
        checks["warnings"].append(
            f"图元有 {len(prims.tris)} 个，出图会比较慢、PDF / SVG 文件也会很大。"
            "可以按链或按配体筛一下再画。")


# ---------------------------------------------------------------- 子命令


def _out_dir(spec_path, given):
    """图放哪。给了就用给的目录，没给就在方案旁边新建一个同名子目录。

    在输出目录里重画时方案叫「作图方案.json」，直接用当前目录，
    不然每重画一次就多套一层。
    """
    if given:
        os.makedirs(given, exist_ok=True)
        return given
    d = os.path.dirname(os.path.abspath(spec_path))
    name = os.path.splitext(os.path.basename(spec_path))[0]
    if name == "作图方案":
        return d
    target = os.path.join(d, f"三维图_{name}")
    os.makedirs(target, exist_ok=True)
    return target


def load_spec(path):
    if not os.path.exists(path):
        raise sio.StructureError(f"找不到作图方案：{path}")
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except json.JSONDecodeError as e:
        raise sio.StructureError(
            f"作图方案不是合法的 JSON（第 {e.lineno} 行第 {e.colno} 列）：{e.msg}。"
            '字符串要用英文双引号 "，最后一项后面不能有逗号。') from e


def cmd_presets(args):
    print("画法（style）")
    print("  球棍        原子画小球、键画短棍，最常用的分子图")
    print("  空间填充    按范德华半径画球，看堆积和空间位阻")
    print("  线框        键画细线，原子只留小圆点，原子多的时候用")
    print("  主链管      沿蛋白质主链走一根管子，看整体折叠形态")
    print()
    print("配色（coloring）")
    print("  元素        CPK 标准色：碳灰、氮蓝、氧红、硫黄")
    print("  链          每条链一个颜色，多链蛋白、复合物用")
    print("  二级结构    螺旋红、折叠黄、无规灰（只染碳，氮氧仍按元素色）")
    print("  单色        全部一个颜色，看整体形状最干净")
    print()
    print("视角（view）")
    for k, v in DEFAULT_VIEWS.items():
        print(f"  {k:<6}{v}")
    print("  也可以直接写方向向量，如 [1, 0.4, 0.2]")
    print()
    print("期刊规格（preset）")
    print(f"{'名称':<12}{'画布宽 mm':<12}{'默认/最小字号':<14}{'默认输出'}")
    print("-" * 60)
    for k, v in PRESETS.items():
        print(f"{k:<12}{v['width']:<12}{v['size']:g} / {v['min_size']:g}      {'、'.join(v['formats'])}")
    print()
    print("能读的格式：PDB、mmCIF（.cif）、STL、OBJ")
    return 0


def cmd_info(args):
    obj = sio.read_any(args.structure)
    print(f"文件：{obj.source}")
    if obj.kind == "mesh":
        print(f"类型：三角网格，{len(obj.vertices)} 个顶点、{len(obj.faces)} 个面")
        ext = obj.extent
        print(f"尺寸：{ext[0]:.2f} × {ext[1]:.2f} × {ext[2]:.2f}（{args.unit}）")
        return 0

    print(f"类型：原子结构，{len(obj)} 个原子，{len(obj.bonds)} 根键")
    if obj.title:
        print(f"标题：{obj.title}")
    chains = obj.chains_present()
    print(f"链：{'、'.join(chains)}（共 {len(chains)} 条）")
    els = obj.elements_present()
    counts = {e: obj.elements.count(e) for e in els}
    print("元素：" + "  ".join(f"{e} {n}" for e, n in
                              sorted(counts.items(), key=lambda kv: -kv[1])))
    if obj.kind == "atoms":
        res = sorted({(obj.chains[i], obj.residues[i], obj.resnames[i])
                      for i in range(len(obj)) if not obj.hetero[i]})
        print(f"蛋白质 / 核酸残基数：{len(res)}")
        ligs = sorted({obj.resnames[i] for i in range(len(obj))
                       if _is_ligand(obj, i)})
        if ligs:
            print(f"配体 / 离子 / 水：{'、'.join(ligs[:20])}"
                  + ("（等）" if len(ligs) > 20 else ""))
        ss = [s for s in obj.ss if s in ("H", "E")]
        if ss:
            print(f"二级结构：{obj.ss.count('H')} 个原子在螺旋上、{obj.ss.count('E')} 个在折叠片上")
    ext = obj.extent
    print(f"包围盒：{ext[0]:.2f} × {ext[1]:.2f} × {ext[2]:.2f} Å")
    print(f"氢原子：{'有' if obj.has_hydrogens() else '没有'}")
    return 0


def cmd_check(args):
    spec = load_spec(args.spec)
    from zy_tmp import make_tmp
    tmp = str(make_tmp("zhiyan3d_"))
    try:
        written, checks, stem, size, font = render_spec(
            spec, tmp, os.path.dirname(os.path.abspath(args.spec)), stem="_check")
    except sio.StructureError as e:
        print(f"错误：{e}")
        return 1
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    _report(checks, size, font)
    return 1 if checks["problems"] else 0


def cmd_draw(args):
    spec = load_spec(args.spec)
    out = _out_dir(args.spec, args.out)
    base = os.path.dirname(os.path.abspath(args.spec))
    try:
        written, checks, stem, size, font = render_spec(spec, out, base, stem=args.name)
    except sio.StructureError as e:
        print(f"错误：{e}")
        return 1
    _report(checks, size, font)
    print()
    print(f"输出目录：{out}")
    for f in written:
        print(f"  {os.path.basename(f)}")
    script = _write_script(spec, out, stem)
    print(f"  {os.path.basename(script)}   ← 改里面的参数可以重画")
    _write_record(out, spec, checks, stem, size, font)
    _copy_spec(spec, out, os.path.join(base, spec.get("structure") or ""))
    print()
    if checks["problems"]:
        print(f"有 {len(checks['problems'])} 个问题必须改，见上面的「问题」。")
        return 2
    print("已出图。请打开预览图确认朝向、配色和构图。")
    return 0


def cmd_render(args):
    path = args.script
    if not os.path.exists(path):
        print(f"错误：找不到脚本 {path}")
        return 1
    spec_path = _spec_beside(path)
    if not spec_path:
        print("错误：脚本旁边没有找到 作图方案.json，无法确认输出目录。")
        return 1
    spec = load_spec(spec_path)
    out = _out_dir(spec_path, None)
    import runpy
    ns = runpy.run_path(path, run_name="__zhiyan3d_script__")
    build = ns.get("build")
    if not callable(build):
        print("错误：脚本里没有 build() 函数。请用 draw 生成的脚本。")
        return 1
    spec.update(build())
    stem = ns.get("NAME") or spec.get("title")
    written, checks, stem, size, font = render_spec(
        spec, out, os.path.dirname(os.path.abspath(path)), stem=stem, overwrite=True)
    _report(checks, size, font)
    print()
    print(f"已重新生成：{os.path.join(out, stem + '_预览.png')}")
    return 2 if checks["problems"] else 0


def _spec_beside(script):
    d = os.path.dirname(os.path.abspath(script))
    p = os.path.join(d, "作图方案.json")
    return p if os.path.exists(p) else None


def _copy_spec(spec, out, structure_path):
    """把作图方案连同结构文件抄一份到输出目录。

    render 靠脚本旁边的这份方案确认输出位置。结构文件也一起抄进来、路径改成
    相对当前目录，这样整个输出目录拿走就能重画，不会指回原来的位置。
    """
    saved = dict(spec)
    if structure_path and os.path.exists(structure_path):
        name = os.path.basename(structure_path)
        target = os.path.join(out, name)
        try:
            if os.path.abspath(target) != os.path.abspath(structure_path):
                shutil.copyfile(structure_path, target)
            saved["structure"] = name
        except OSError:
            saved["structure"] = structure_path
    p = os.path.join(out, "作图方案.json")
    try:
        with open(p, "w", encoding="utf-8") as f:
            json.dump(saved, f, ensure_ascii=False, indent=2)
    except OSError:
        pass
    return p


def _report(checks, size, font):
    W, H = size
    print(f"画布 {W:g}×{H:g} mm　字体 {font}")
    for n in checks.get("notes", []):
        print(f"  · {n}")
    if checks["problems"]:
        print(f"\n问题（{len(checks['problems'])} 个，必须改）：")
        for m in checks["problems"]:
            print(f"  ✗ {m}")
    if checks["warnings"]:
        print(f"\n提醒（{len(checks['warnings'])} 条，确认一下）：")
        for m in checks["warnings"]:
            print(f"  ! {m}")
    if not checks["problems"] and not checks["warnings"]:
        print("检查通过：尺寸、构图、字体都没有发现问题。")


def _py_literal(value, indent=0):
    """JSON 值写成 Python 字面量。

    json.dumps 出来的 null / true / false 直接放进 .py 里，脚本一 import 就报
    NameError——这两个写法长得像，但 Python 不认。也不能用正则替换，
    图名里正好有「null」这个词就会被改坏。
    """
    pad = "    " * indent
    inner = "    " * (indent + 1)
    if isinstance(value, dict):
        if not value:
            return "{}"
        items = [f"{inner}{json.dumps(str(k), ensure_ascii=False)}: {_py_literal(v, indent + 1)}"
                 for k, v in value.items()]
        return "{\n" + ",\n".join(items) + f"\n{pad}}}"
    if isinstance(value, (list, tuple)):
        if not value:
            return "[]"
        return "[" + ", ".join(_py_literal(v, indent + 1) for v in value) + "]"
    if value is None:
        return "None"
    if value is True or value is False:
        return "True" if value else "False"
    return json.dumps(value, ensure_ascii=False)


def _write_script(spec, out, stem):
    """生成可改参数的绘图脚本：改 SETTINGS 再 render 就能重画。"""
    settings = {
        "structure": spec.get("structure"),
        "preset": spec.get("preset", "中文期刊"),
        "width_mm": spec.get("width_mm"),
        "height_mm": spec.get("height_mm"),
        "view": spec.get("view", "斜视"),
        "style": spec.get("style", "球棍"),
        "coloring": spec.get("coloring", "元素"),
        "zoom": spec.get("zoom"),
        "background": spec.get("background", "white"),
        "dpi": spec.get("dpi"),
        "formats": spec.get("formats"),
        "title": spec.get("title"),
    }
    body = f'''#!/usr/bin/env python3
"""{stem} —— 可以改的绘图脚本。

改下面 SETTINGS 里的内容，保存后运行：
  node <技能目录>/scripts/zhiyan_env.mjs run --req <技能目录>/requirements.txt \\
       <技能目录>/scripts/vis3d.py render 本文件路径
图会在原位置重新生成，并重新做出图检查。
"""

NAME = {json.dumps(stem, ensure_ascii=False)}

SETTINGS = {_py_literal(settings)}


def build():
    """返回作图方案的字段。想改视角、画法、配色、晶胞，改 SETTINGS 就行。

    要写更细的东西（chains、ligands、cell、bond_radius 等），
    直接往下面这个 dict 里加，字段说明见 references/spec_format.md。
    """
    extra = {{
        # "chains": ["A", "B"],
        # "ligands": "hide",
        # "show_hydrogens": False,
        # "cell": {{"a": [1, 0, 0], "b": [0, 1, 0], "c": [0, 0, 1], "auto": True}},
    }}
    return dict(SETTINGS, **extra)
'''
    path = os.path.join(out, f"{stem}_绘图脚本.py")
    with open(path, "w", encoding="utf-8") as f:
        f.write(body)
    return path


def _write_record(out, spec, checks, stem, size, font):
    p = os.path.join(out, f"作图记录_{datetime.now():%Y-%m-%d}.md")
    lines = [f"# 三维作图记录 {datetime.now():%Y-%m-%d %H:%M}", "",
             f"- 图名：{stem}",
             f"- 结构文件：{spec.get('structure')}",
             f"- 期刊规格：{spec.get('preset')}",
             f"- 画布：{size[0]:g} × {size[1]:g} mm",
             f"- 画法：{spec.get('style', '球棍')}　配色：{spec.get('coloring', '元素')}",
             f"- 视角：{spec.get('view', '斜视')}",
             f"- 字体：{font}", ""]
    if checks.get("notes"):
        lines += ["## 取用说明", ""] + [f"- {n}" for n in checks["notes"]] + [""]
    if checks["problems"]:
        lines += ["## 未解决的问题", ""] + [f"- {m}" for m in checks["problems"]] + [""]
    if checks["warnings"]:
        lines += ["## 提醒", ""] + [f"- {m}" for m in checks["warnings"]] + [""]
    lines += ["## 请自行核对", "",
              "- 结构文件的来源和版本（PDB ID、下载日期、是否经过处理）；",
              "- 图上的朝向、配色、原子半径是否与你在文中要表达的结论一致；",
              "- 三维结构图属于示意性表达，投稿时按目标期刊要求在图注里写明结构来源和 PDB ID。", ""]
    with open(p, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


def main():
    ap = argparse.ArgumentParser(prog="vis3d.py", description="Hopkit 三维结构图")
    sub = ap.add_subparsers(dest="cmd")

    sub.add_parser("presets", help="列出画法、配色、视角和期刊规格")

    i = sub.add_parser("info", help="看看结构文件里有什么，不出图")
    i.add_argument("structure")
    i.add_argument("--unit", default="Å", help="网格文件的长度单位标注")

    c = sub.add_parser("check", help="只校验作图方案，不出图")
    c.add_argument("spec")

    d = sub.add_parser("draw", help="按作图方案出图")
    d.add_argument("spec")
    d.add_argument("--out", help="输出目录（默认在作图方案旁边新建）")
    d.add_argument("--name", help="输出文件名（不含扩展名）")

    r = sub.add_parser("render", help="运行改过的绘图脚本")
    r.add_argument("script")

    args = ap.parse_args()
    if not args.cmd:
        ap.print_help()
        return 0
    try:
        return {"presets": cmd_presets, "info": cmd_info, "check": cmd_check,
                "draw": cmd_draw, "render": cmd_render}[args.cmd](args) or 0
    except sio.StructureError as e:
        print(f"错误：{e}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
