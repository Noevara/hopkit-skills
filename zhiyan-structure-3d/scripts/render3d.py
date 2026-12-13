"""三维结构绘制的核心：相机、投影、遮挡排序、光栅与矢量输出。

不用 mpl_toolkits 的三维轴，因为它的画家算法对球棍模型不靠谱——球和棍
交错时反复现白边和穿插。这里自己做：先把所有图元投影到二维、按深度排序，
再用 matplotlib 的图元画出来，光栅和矢量走同一套几何。
"""

import io
import os
import numpy as np

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
from matplotlib.patches import Circle, Polygon  # noqa: E402
from matplotlib.collections import LineCollection  # noqa: E402

from struct_io import VDW, DEFAULT_VDW, StructureError  # noqa: E402

# CPK 配色：碳灰、氮蓝、氧红、硫黄，和主流分子可视化软件一致
ELEMENT_COLORS = {
    "H": "#F2F2F2", "C": "#3C3C3C", "N": "#3050F8", "O": "#FF0D0D",
    "F": "#90E050", "CL": "#1FF01F", "BR": "#A62929", "I": "#940094",
    "P": "#FF8000", "S": "#FFD123", "B": "#FFB5B5", "SE": "#FFA100",
    "SI": "#F0C8A0", "NA": "#AB5CF2", "MG": "#8AFF00", "K": "#8F40D4",
    "CA": "#3DFF00", "ZN": "#7D80B0", "FE": "#E06633", "MN": "#9C7AC7",
    "CU": "#C88033", "NI": "#50D050", "CO": "#F090A0", "MO": "#54B5B5",
    "W": "#2194D6", "AU": "#FFD123", "AG": "#C0C0C0", "PT": "#D0D0E0",
    "CD": "#FFD98F", "HG": "#B8B8D0", "PB": "#575961", "SN": "#668080",
    "AL": "#BFA6A6", "TI": "#BFC2C7", "V": "#A6A6AB", "CR": "#8A99C7",
}
DEFAULT_COLOR = "#FF1493"

# 链配色：十几个链也分得开
CHAIN_COLORS = [
    "#1F77B4", "#FF7F0E", "#2CA02C", "#D62728", "#9467BD",
    "#8C564B", "#E377C2", "#7F7F7F", "#BCBD22", "#17BECF",
    "#AEC7E8", "#FFBB78", "#98DF8A", "#FF9896", "#C5B0D5",
]
# 二级结构配色，和文献里的习惯一致。- 的灰别太浅，太浅的话受光面会糊进白底
SS_COLORS = {"H": "#E4572E", "E": "#F3A712", "C": "#4A90D9", "-": "#9AA0A6", " ": "#9AA0A6"}

STYLES = ("球棍", "空间填充", "线框", "主链管")
COLORINGS = ("元素", "链", "二级结构", "单色")


# ---------------------------------------------------------------- 相机


class Camera:
    """正交相机：投影是线性的，深度在二维图元里可以直接插值。"""

    def __init__(self, center, view=(1.0, 0.6, 0.45), up_hint=(0, 0, 1), zoom=0.42):
        self.center = np.asarray(center, dtype=float)
        v = np.asarray(view, dtype=float)
        n = np.linalg.norm(v)
        if n < 1e-9:
            v = np.array([1.0, 0.6, 0.45])
            n = np.linalg.norm(v)
        self.view = v / n
        u = np.asarray(up_hint, dtype=float)
        if abs(np.dot(u / (np.linalg.norm(u) + 1e-12), self.view)) > 0.999:
            u = np.array([0.0, 1.0, 0.0])
        up = u - np.dot(u, self.view) * self.view
        self.up = up / (np.linalg.norm(up) + 1e-12)
        # 右 = 上 × 视线。反过来写（视线 × 上）是左手系，整张图会左右镜像——
        # 蛋白质里右手螺旋会画成左手的，L 型氨基酸会画成 D 型。
        self.right = np.cross(self.up, self.view)
        self.zoom = zoom

    def to_view(self, pts):
        """世界坐标 → 相机坐标：xy 是成像平面（mm），z 是深度（越大越近）。"""
        p = np.asarray(pts, dtype=float) - self.center
        v = np.stack([p @ self.right, p @ self.up, p @ self.view], axis=-1)
        return v * self.zoom

    def depth(self, pts):
        return (np.asarray(pts, dtype=float) - self.center) @ self.view

    def fit(self, coords_2d, width_mm, height_mm, margin=0.92):
        """按投影后的实际范围定缩放，让图形在画布里的占比稳定。"""
        if len(coords_2d) == 0:
            return
        span = coords_2d.max(axis=0) - coords_2d.min(axis=0)
        mid = (coords_2d.max(axis=0) + coords_2d.min(axis=0)) / 2
        need_x = span[0] / max(width_mm * margin, 1e-6)
        need_y = span[1] / max(height_mm * margin, 1e-6)
        need = max(need_x, need_y, 1e-6)
        self.zoom = self.zoom / need
        self.center = self.center + self.right * (mid[0] / self.zoom) + self.up * (mid[1] / self.zoom)



def to_px(p, width_mm, height_mm):
    """成像平面坐标（中心为原点、y 向上）→ 画布坐标（左上为原点、y 向下，mm）。"""
    return (p[0] + width_mm / 2.0, height_mm / 2.0 - p[1])

# ---------------------------------------------------------------- 几何图元


class Prims:
    """收集所有图元，最后统一排序、统一画。"""

    def __init__(self):
        self.spheres = []
        self.tris = []
        self.strips = []
        self.lines = []
        self.labels = []

    def sphere(self, center_view, radius, color, shaded=True):
        self.spheres.append((float(center_view[2]), np.asarray(center_view[:2], float),
                             float(radius), color, shaded))

    def tube(self, p0, p1, r0, r1, color, segments=1, shaded=True):
        p0 = np.asarray(p0, float)
        p1 = np.asarray(p1, float)
        for k in range(segments):
            t0 = k / segments
            t1 = (k + 1) / segments
            a = p0 + (p1 - p0) * t0
            b = p0 + (p1 - p0) * t1
            ra = r0 + (r1 - r0) * t0
            rb = r0 + (r1 - r0) * t1
            self.tris.append(("quad", (a[0], a[1], b[0], b[1]), (ra, rb), color,
                              (a[2] + b[2]) / 2, shaded, (a[2], b[2])))

    def strip(self, pts_view, radius, colors, shaded=True):
        """一整条主链管：一条折线 + 每个点各自的颜色。

        管子不能按小段画。逐段画的话，后一段的暗色轮廓会盖住前一段的高光，
        每个接缝上留一道深色的弧。整条折线作为一个图元，
        里面所有着色层按「先铺宽后铺窄」的顺序连在一起画，接缝才看不出来。
        """
        pts = np.asarray(pts_view, float)
        if len(pts) < 2:
            return
        self.strips.append((float(pts[:, 2].mean()), pts[:, :2],
                            float(radius), list(colors), shaded))

    def quad(self, corners, color, shaded=True):
        """corners 是四个相机坐标点，按顺序围成一圈。"""
        c = [np.asarray(p, float) for p in corners]
        depth = sum(p[2] for p in c) / 4
        self.tris.append(("poly", [(p[0], p[1]) for p in c], None, color,
                          depth, shaded, tuple(p[2] for p in c)))

    def triangle(self, p0, p1, p2, color, shaded=True):
        a, b, c = (np.asarray(p, float) for p in (p0, p1, p2))
        self.tris.append(("poly", [(a[0], a[1]), (b[0], b[1]), (c[0], c[1])], None,
                          color, (a[2] + b[2] + c[2]) / 3, shaded, (a[2], b[2], c[2])))

    def line(self, pts_view, color, width, z=None, dashed=False, alpha=1.0):
        pts = np.asarray(pts_view, float)
        if z is None:
            z = float(pts[:, 2].mean())
        self.lines.append((float(z), pts[:, :2], color, float(width), dashed, alpha))

    def label(self, xy, text, color, size, z, ha="center", va="center", weight="normal"):
        self.labels.append((float(z), np.asarray(xy, float), text, color, float(size),
                            ha, va, weight))

    def count(self):
        return len(self.spheres) + len(self.tris) + len(self.lines) + len(self.labels)


# ---------------------------------------------------------------- 颜色


def hex_to_rgb(c):
    c = c.lstrip("#")
    if len(c) == 3:
        c = "".join(ch * 2 for ch in c)
    return np.array([int(c[i:i + 2], 16) / 255 for i in (0, 2, 4)])


def rgb_to_hex(rgb):
    return "#" + "".join(f"{int(round(max(0, min(1, v)) * 255)):02X}" for v in rgb)


def darken(color, amount):
    """amount > 0 变亮，< 0 变暗（按 RGB 线性缩放，保持色相）。"""
    rgb = hex_to_rgb(color)
    if amount >= 0:
        out = rgb + (1 - rgb) * amount
    else:
        out = rgb * (1 + amount)
    return rgb_to_hex(out)


LIGHT_DIR = np.array([-0.36, 0.36, 0.86])
LIGHT_DIR = LIGHT_DIR / np.linalg.norm(LIGHT_DIR)
WHITE = np.array([1.0, 1.0, 1.0])
AMBIENT = 0.46
DIFFUSE = 1.05


def shade_color(color, k):
    """球面着色。k 是从球心起算的归一化半径：0 是正中、1 是轮廓。

    一圈圈同心圆叠出立体感，每圈的颜色由它在球面上的位置决定。
    亮的地方往白色插值而不是乘系数——红色这种已经饱和的颜色，
    乘系数只会削掉色相，往白里插才是高光的观感。
    """
    k = min(max(k, 0.0), 1.0)
    base = hex_to_rgb(color)
    nz = float(np.sqrt(max(0.0, 1.0 - k * k)))
    lit = AMBIENT + DIFFUSE * nz * float(LIGHT_DIR[2])
    if lit >= 1.0:
        return rgb_to_hex(base + (WHITE - base) * min(lit - 1.0, 0.55))
    return rgb_to_hex(np.clip(base * lit, 0.0, 1.0))


def color_for_atom(struct, i, scheme, single="#4C8FBF", chain_map=None, ss_map=None):
    if scheme == "单色":
        return single
    if scheme == "链":
        ch = struct.chains[i]
        if chain_map is None:
            return CHAIN_COLORS[0]
        return chain_map.get(ch, CHAIN_COLORS[0])
    if scheme == "二级结构":
        # 碳按二级结构上色，氮氧硫仍按元素上色。
        # 全都刷成二级结构的颜色的话，氮和氧这些认路的地标就没了，
        # 整张图会糊成一片红黄。
        if struct.elements[i] != "C":
            return ELEMENT_COLORS.get(struct.elements[i], DEFAULT_COLOR)
        if ss_map is None:
            return SS_COLORS["-"]
        return ss_map.get(i, SS_COLORS["-"])
    return ELEMENT_COLORS.get(struct.elements[i], DEFAULT_COLOR)


def build_chain_map(struct):
    return {c: CHAIN_COLORS[k % len(CHAIN_COLORS)]
            for k, c in enumerate(struct.chains_present())}


def build_ss_map(struct):
    """只有主链原子参与二级结构配色，侧链跟随它所属残基的主链。"""
    res_ss = {}
    for i, ss in enumerate(struct.ss):
        key = (struct.chains[i], struct.residues[i])
        if struct.atomnames[i] == "CA" or key not in res_ss:
            res_ss[key] = ss
    return {i: SS_COLORS.get(res_ss.get((struct.chains[i], struct.residues[i]), "-"),
                             SS_COLORS["-"])
            for i in range(len(struct.elements))}


# ---------------------------------------------------------------- 各画法


def _radius_for(struct, i, style, radius_scale):
    if style == "空间填充":
        r = VDW.get(struct.elements[i], DEFAULT_VDW) * radius_scale
    elif style == "球棍":
        # 球半径取范德华半径的三成，画出来是文献里常见的那种比例
        base = VDW.get(struct.elements[i], DEFAULT_VDW)
        r = 0.30 * base * radius_scale
    else:
        r = 0.30 * radius_scale
    return r


def draw_atoms(struct, cam, prims, style="球棍", coloring="元素", radius_scale=1.0,
               single_color="#4C8FBF", bond_radius=None, bond_color="#9A9A9A",
               bond_style="同色棍"):
    """画原子。棍比球细，两端各缩进一点，免得把球盖住。"""
    view = cam.to_view(struct.coords)
    chain_map = build_chain_map(struct)
    ss_map = build_ss_map(struct)
    colors = [color_for_atom(struct, i, coloring, single_color, chain_map, ss_map)
              for i in range(len(struct))]
    # 半径按 Å 算，再乘相机缩放换成画布上的毫米——坐标已经乘过了，半径也得乘，
    # 不然缩放越大球越显小，空间填充的原子会互相碰不到
    radii = [_radius_for(struct, i, style, radius_scale) * cam.zoom
             for i in range(len(struct))]

    if style in ("球棍", "空间填充", "线框"):
        for i in range(len(struct)):
            prims.sphere(view[i], radii[i], colors[i])

    if style == "线框":
        for a, b in struct.bonds:
            prims.line([view[a], view[b]], bond_color, 1.0,
                       z=min(view[a][2], view[b][2]), alpha=0.85)
        return view, colors

    if style != "球棍":
        return view, colors

    if bond_radius is None:
        # 棍径跟着球走：太粗会把球吞掉、整张图糊成一片灰，太细又看着像线框
        # radii 已经乘过 radius_scale，这里不再乘
        bond_radius = 0.42 * (sum(radii) / len(radii))
    else:
        bond_radius = float(bond_radius) * cam.zoom
    for a, b in struct.bonds:
        pa, pb = view[a], view[b]
        d = pb - pa
        L = float(np.linalg.norm(d))
        if L < 1e-9:
            continue
        # 两端各缩到球面附近，球和棍的接缝看不出来
        shrink_a = max(0.0, radii[a] - bond_radius * 0.9)
        shrink_b = max(0.0, radii[b] - bond_radius * 0.9)
        if shrink_a + shrink_b >= L * 0.85:
            shrink_a = shrink_b = 0.0
        u = d / L
        qa = pa + u * shrink_a
        qb = pb - u * shrink_b
        if bond_style == "同色棍" and colors[a] != colors[b]:
            mid = (qa + qb) / 2
            prims.tube(qa, mid, bond_radius, bond_radius, colors[a])
            prims.tube(mid, qb, bond_radius, bond_radius, colors[b])
        else:
            col = bond_color if bond_style == "灰棍" else colors[a]
            prims.tube(qa, qb, bond_radius, bond_radius, col)
    return view, colors


def draw_backbone_tube(struct, cam, prims, coloring="二级结构", single_color="#4C8FBF",
                       tube_radius=0.9, resample=6):
    """主链管：沿 CA 走一条样条，链条断了就分成几段各画各的。"""
    ca_idx = [i for i in range(len(struct))]
    ca_idx = [i for i in ca_idx if struct.atomnames[i] == "CA"]
    if len(ca_idx) < 3:
        raise StructureError(
            "这个结构里没有足够的主链 CA 原子（少于 3 个），画不了管状图。"
            "核酸或多糖结构请改用球棍 / 线框。")
    pts = struct.coords[ca_idx]
    chain_map = build_chain_map(struct)
    ss_map = build_ss_map(struct)
    colors = [color_for_atom(struct, i, coloring, single_color, chain_map, ss_map)
              for i in ca_idx]

    tube_r = tube_radius * cam.zoom  # Å → 画布毫米，和坐标同一个缩放

    runs = [[0]]
    for k in range(1, len(ca_idx)):
        same_chain = struct.chains[ca_idx[k]] == struct.chains[ca_idx[k - 1]]
        contiguous = np.linalg.norm(pts[k] - pts[k - 1]) < 4.5
        if same_chain and contiguous:
            runs[-1].append(k)
        else:
            runs.append([k])

    for run in runs:
        if len(run) == 1:
            prims.sphere(cam.to_view(pts[run[0]])[0], tube_r, colors[run[0]])
            continue
        if resample and len(run) >= 2:
            n_out = max(2, (len(run) - 1) * resample + 1)
            cp = _catmull_rom(pts[run], n_out)
            pos = np.linspace(0, len(run) - 1, n_out)
            run_colors = [colors[run[int(round(t))]] for t in pos]
        else:
            cp = pts[run]
            run_colors = [colors[k] for k in run]

        # 整条走线交给一个图元，管子才不会一段一段地断
        prims.strip(cam.to_view(cp), tube_r, run_colors)


def _catmull_rom(pts, n_out):
    pts = np.asarray(pts, dtype=float)
    if len(pts) < 2:
        return pts
    if len(pts) == 2:
        t = np.linspace(0, 1, n_out)[:, None]
        return pts[0] * (1 - t) + pts[1] * t
    ext = np.vstack([pts[0], pts, pts[-1]])
    out = []
    segs = len(pts) - 1
    per = max(2, int(round(n_out / segs)))
    for i in range(segs):
        p0, p1, p2, p3 = ext[i], ext[i + 1], ext[i + 2], ext[i + 3]
        t = np.linspace(0, 1, per, endpoint=False)[:, None]
        out.append(0.5 * ((2 * p1) + (-p0 + p2) * t
                          + (2 * p0 - 5 * p1 + 4 * p2 - p3) * t ** 2
                          + (-p0 + 3 * p1 - 3 * p2 + p3) * t ** 3))
    out.append(pts[-1][None, :])
    return np.vstack(out)


def _scale(color, factor):
    return rgb_to_hex(np.clip(hex_to_rgb(color) * factor, 0.0, 1.0))


def draw_mesh(mesh, cam, prims, coloring="单色", single_color="#7FA8C9", cmap="viridis"):
    """网格（STL / OBJ）：每个三角形按法线做朗伯着色，可选按高度上色。"""
    verts = cam.to_view(mesh.vertices)
    faces = mesh.faces
    if coloring == "高度":
        z = mesh.vertices[:, 2]
        lo, hi = float(z.min()), float(z.max())
        span = hi - lo if hi - lo > 1e-9 else 1.0
        mapper = plt.get_cmap(cmap)
        face_colors = [rgb_to_hex(mapper((z[faces[k]].mean() - lo) / span)[:3])
                       for k in range(len(faces))]
    else:
        face_colors = [single_color] * len(faces)

    light = np.array([0.4, 0.5, 0.76])
    light = light / np.linalg.norm(light)
    for k in range(len(faces)):
        i0, i1, i2 = faces[k]
        p0, p1, p2 = verts[i0], verts[i1], verts[i2]
        n = np.cross(p1 - p0, p2 - p0)
        nl = np.linalg.norm(n)
        if nl < 1e-12:
            continue
        n = n / nl
        if n[2] < 0:
            n = -n
        shade = 0.45 + 0.55 * abs(float(np.dot(n, light)))
        base = rgb_to_hex(n / 2 + 0.5) if coloring == "法向" else face_colors[k]
        prims.triangle(p0, p1, p2, _scale(base, shade))
    return verts


def draw_cell_box(corners, cam, prims, color="#666666", width=0.8):
    """晶胞外框：corners 是 8 个顶点，先底面按 (0,0)(1,0)(1,1)(0,1) 绕一圈，再是上面四个。"""
    edges = [(0, 1), (1, 2), (2, 3), (3, 0), (4, 5), (5, 6), (6, 7), (7, 4),
             (0, 4), (1, 5), (2, 6), (3, 7)]
    v = cam.to_view(corners)
    for a, b in edges:
        prims.line([v[a], v[b]], color, width, z=min(v[a][2], v[b][2]), alpha=0.9)


# ---------------------------------------------------------------- 排序与绘制


def _strip_path(P, N, rr):
    """沿折线走一条带宽度的闭合轮廓，两端圆头。P 是中心线，N 是每点的法向。"""
    if len(P) < 2:
        return None
    left = P + N * rr
    right = P - N * rr
    t_end = P[-1] - P[-2]
    t_end = t_end / max(float(np.linalg.norm(t_end)), 1e-9)
    t_start = P[1] - P[0]
    t_start = t_start / max(float(np.linalg.norm(t_start)), 1e-9)
    a = np.linspace(0.0, np.pi, 9)
    cap_end = P[-1] + rr * (np.cos(a)[:, None] * N[-1] + np.sin(a)[:, None] * t_end)
    cap_start = P[0] + rr * (np.cos(a)[:, None] * (-N[0]) + np.sin(a)[:, None] * (-t_start))
    return np.vstack([left, cap_end, right[::-1], cap_start])


def _color_runs(cols):
    """把逐点颜色压成若干连续同色的区段，返回 (起, 止) 闭区间，相邻段共用一个端点。"""
    runs = []
    start = 0
    for k in range(1, len(cols)):
        if cols[k] != cols[start]:
            runs.append((start, k))
            start = k
    if start < len(cols) - 1:
        runs.append((start, len(cols) - 1))
    elif not runs:
        runs.append((0, len(cols) - 1))
    return runs


def _strip_normals(P):
    """折线每点的单位法向，用相邻点的差分定切线再转 90°。"""
    n = len(P)
    T = np.zeros_like(P)
    if n == 1:
        return np.array([[0.0, 1.0]])
    T[0] = P[1] - P[0]
    T[-1] = P[-1] - P[-2]
    if n > 2:
        T[1:-1] = P[2:] - P[:-2]
    L = np.linalg.norm(T, axis=1)
    L[L < 1e-9] = 1.0
    T = T / L[:, None]
    N = np.stack([-T[:, 1], T[:, 0]], axis=1)
    # 全部法向朝同一侧，高光才连成一条；哪一侧由整体朝向光源定
    lx, ly = float(LIGHT_DIR[0]), -float(LIGHT_DIR[1])
    if float(np.sum(N @ np.array([lx, ly]))) < 0:
        N = -N
    return N


def _quad_path(x0, y0, x1, y1, r0, r1):
    """从 (x0,y0) 到 (x1,y1) 的圆头线段，返回多边形轮廓。"""
    dx, dy = x1 - x0, y1 - y0
    L = np.hypot(dx, dy)
    if L < 1e-9:
        t = np.linspace(0, 2 * np.pi, 12, endpoint=False)
        return np.stack([x0 + r0 * np.cos(t), y0 + r0 * np.sin(t)], axis=1)
    ux, uy = dx / L, dy / L
    nx, ny = -uy, ux
    ang = np.linspace(np.pi / 2, 3 * np.pi / 2, 8)
    cap0 = np.stack([x0 + r0 * (np.cos(ang) * ux + np.sin(ang) * nx),
                     y0 + r0 * (np.cos(ang) * uy + np.sin(ang) * ny)], axis=1)
    ang = np.linspace(-np.pi / 2, np.pi / 2, 8)
    cap1 = np.stack([x1 + r1 * (np.cos(ang) * ux + np.sin(ang) * nx),
                     y1 + r1 * (np.cos(ang) * uy + np.sin(ang) * ny)], axis=1)
    return np.vstack([cap0, cap1])


def render(prims, width_mm, height_mm, out_path, dpi=600, background="white",
           shading_steps=10, fonts=None, font_size=None, title=None, credit=None,
           colorbar=None):
    """把收集好的图元画到画布上并写出文件。

    fonts 是 (中文字体, 西文字体)；标签里含中文的自动用中文字体。
    colorbar 传 (标签, vmin, vmax, cmap) 时在右下角画一根色标。
    """
    MM = 1.0 / 25.4
    fig = plt.figure(figsize=(width_mm * MM, height_mm * MM), dpi=dpi)
    fig.patch.set_facecolor(background)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, width_mm)
    ax.set_ylim(height_mm, 0)
    ax.set_aspect("equal")
    ax.axis("off")
    ax.set_facecolor(background)

    items = []
    for z, xy, r, color, shaded in prims.spheres:
        items.append((z, "sphere", (to_px(xy, width_mm, height_mm), r, color, shaded)))
    for kind, geom, radii, color, z, shaded, zs in prims.tris:
        if kind == "quad":
            x0, y0, x1, y1 = geom
            p0 = to_px((x0, y0), width_mm, height_mm)
            p1 = to_px((x1, y1), width_mm, height_mm)
            items.append((z, "quad", (p0, p1, radii[0], radii[1], color, shaded)))
        else:
            pts = [to_px(p, width_mm, height_mm) for p in geom]
            items.append((z, "poly", (pts, color, shaded)))
    for z, xy, r, colors, shaded in prims.strips:
        pts = [to_px(p, width_mm, height_mm) for p in xy]
        items.append((z, "strip", (np.asarray(pts, float), r, colors, shaded)))
    for z, xy, color, width, dashed, alpha in prims.lines:
        pts = [to_px(p, width_mm, height_mm) for p in xy]
        items.append((z, "line", (pts, color, width, dashed, alpha)))
    for z, xy, text, color, size, ha, va, weight in prims.labels:
        items.append((z, "text", (to_px(xy, width_mm, height_mm), text, color, size, ha, va, weight)))

    items.sort(key=lambda it: it[0])

    f_cjk, f_latin = (fonts or (None, None))
    cjk_re = _cjk_re()

    for _, kind, payload in items:
        if kind == "sphere":
            (cx, cy), r, color, shaded = payload
            if r <= 0:
                continue
            if not shaded:
                # 平涂的球：主链管关节用，只为了把管子的缝补上
                ax.add_patch(Circle((cx, cy), r, facecolor=color, edgecolor="none"))
                continue
            # 由外向内叠同心圆：圆心朝光源方向偏一点，做出体积感。
            # 画布 y 轴朝下，所以高光偏左上就是 x 正、y 负。
            steps = max(1, int(shading_steps))
            # 高光朝光源方向偏；画布 y 轴朝下，所以光源的 y 取负
            hx = cx + r * float(LIGHT_DIR[0])
            hy = cy - r * float(LIGHT_DIR[1])
            # 由外向内叠：先铺满整个轮廓（球的最边缘，最暗），
            # 再一圈圈缩小并朝高光挪，最后落在正对光源的那点上（最亮）。
            for s in range(steps):
                t = s / max(steps - 1, 1)
                # k = 1 - t 同时是这一圈的半径占比和它在球面上的位置（1 是轮廓、0 是正对光源），
                # 朝高光的偏移是 t。先画 k=1 的整圆（最暗），一圈圈缩小、变亮、朝高光挪。
                # 顺序反了的话最后一个整圆是最亮色，会把前面的全盖住，球就成了平涂的圆片。
                k = 1.0 - t
                rr = r * max(k, 0.08)
                ox = cx + (hx - cx) * t
                oy = cy + (hy - cy) * t
                ax.add_patch(Circle((ox, oy), rr, facecolor=shade_color(color, k),
                                    edgecolor="none"))
        elif kind == "quad":
            p0, p1, r0, r1, color, shaded = payload
            if shaded:
                # 圆柱的侧面：横向从轮廓的暗色过渡到朝光源一侧的高光。
                # 偏移方向取「垂直于轴、且朝向光源」的那一侧——
                # 这样整根管子的高光连成一条，不会每段各偏各的、鼓成一串珠子。
                dx, dy = p1[0] - p0[0], p1[1] - p0[1]
                L = float(np.hypot(dx, dy))
                if L < 1e-9:
                    ax.add_patch(Polygon(_quad_path(p0[0], p0[1], p1[0], p1[1], r0, r1),
                                         closed=True, facecolor=color, edgecolor="none"))
                    continue
                ux, uy = dx / L, dy / L
                nx, ny = -uy, ux
                lx, ly = float(LIGHT_DIR[0]), -float(LIGHT_DIR[1])
                toward = nx * lx + ny * ly
                if toward < 0:
                    nx, ny, toward = -nx, -ny, -toward
                r_avg = (r0 + r1) / 2.0
                layers = max(2, min(int(shading_steps), 8))
                for s in range(layers):
                    t = s / (layers - 1)
                    # 轮廓那一层铺满整个管径，越往高光越窄、越靠光源一侧
                    rr = max(r_avg * (1.0 - 0.80 * t), r_avg * 0.06)
                    off = toward * r_avg * 0.80 * t
                    a = (p0[0] + nx * off, p0[1] + ny * off)
                    b = (p1[0] + nx * off, p1[1] + ny * off)
                    ax.add_patch(Polygon(_quad_path(a[0], a[1], b[0], b[1], rr, rr),
                                         closed=True, edgecolor="none",
                                         facecolor=shade_color(color, 1.0 - 0.72 * t)))
            else:
                path = _quad_path(p0[0], p0[1], p1[0], p1[1], r0, r1)
                ax.add_patch(Polygon(path, closed=True, facecolor=color,
                                     edgecolor="none"))
        elif kind == "strip":
            P, r, colors, shaded = payload
            if len(P) < 2 or r <= 0:
                continue
            N = _strip_normals(P)
            runs = _color_runs(colors)
            if not shaded:
                path = _strip_path(P, N, r)
                if path is not None:
                    ax.add_patch(Polygon(path, closed=True, facecolor=colors[0],
                                         edgecolor="none"))
                continue
            # 先铺满整个管径（最暗），再一层层收窄、朝光源挪，最后是细高光。
            # 每一层把所有颜色段都画完再进下一层——层序压过段序，
            # 相邻颜色的接缝才不会互相盖住。
            layers = max(2, min(int(shading_steps), 10))
            for s in range(layers):
                t = s / (layers - 1)
                rr = max(r * (1.0 - 0.80 * t), r * 0.05)
                off = 0.80 * t
                for a, b in runs:
                    path = _strip_path(P[a:b + 1] + N[a:b + 1] * off,
                                       N[a:b + 1], rr)
                    if path is None:
                        continue
                    ax.add_patch(Polygon(path, closed=True, edgecolor="none",
                                         facecolor=shade_color(colors[a], 1.0 - 0.72 * t)))
        elif kind == "poly":
            pts, color, shaded = payload
            ax.add_patch(Polygon(pts, closed=True, facecolor=color, edgecolor="none"))
        elif kind == "line":
            pts, color, width, dashed, alpha = payload
            xs = [p[0] for p in pts]
            ys = [p[1] for p in pts]
            ax.plot(xs, ys, color=color, linewidth=width, linestyle="--" if dashed else "-",
                    alpha=alpha, solid_capstyle="round")
        elif kind == "text":
            (x, y), text, color, size, ha, va, weight = payload
            fam = f_cjk if (cjk_re.search(text) and f_cjk) else f_latin
            ax.text(x, y, text, color=color, fontsize=size or font_size or 8,
                    ha=ha, va=va, fontweight=weight,
                    fontfamily=fam or "sans-serif")

    if colorbar:
        label, vmin, vmax, cmap = colorbar
        _draw_colorbar(ax, width_mm, height_mm, label, vmin, vmax, cmap, f_cjk, f_latin)

    if title:
        fam = f_cjk if (cjk_re.search(title) and f_cjk) else f_latin
        ax.text(width_mm / 2, 1.2, title, ha="center", va="top", fontsize=(font_size or 8),
                color="#1A1A1A", fontfamily=fam or "sans-serif")

    if credit:
        fam = f_cjk if (cjk_re.search(credit) and f_cjk) else f_latin
        ax.text(width_mm - 1.0, height_mm - 0.8, credit, ha="right", va="bottom",
                fontsize=(font_size or 8) * 0.8, color="#8A8A8A",
                fontfamily=fam or "sans-serif")

    ext = os.path.splitext(out_path)[1].lower()
    meta = {}
    if ext == ".png":
        fig.savefig(out_path, dpi=dpi, facecolor=background)
    elif ext == ".tif" or ext == ".tiff":
        # TIFF 必须是 RGB 且带分辨率标记，投稿系统才认
        import PIL.Image
        buf = io.BytesIO()
        fig.savefig(buf, format="png", dpi=dpi, facecolor=background)
        buf.seek(0)
        img = PIL.Image.open(buf).convert("RGB")
        img.save(out_path, format="TIFF", compression="tiff_lzw",
                 dpi=(dpi, dpi))
        meta["dpi_written"] = dpi
    elif ext == ".pdf":
        fig.savefig(out_path, format="pdf", facecolor=background)
    elif ext == ".svg":
        fig.savefig(out_path, format="svg", facecolor=background)
    else:
        fig.savefig(out_path, dpi=dpi, facecolor=background)
    plt.close(fig)
    return meta


_CJK_CACHE = None


def _cjk_re():
    global _CJK_CACHE
    if _CJK_CACHE is None:
        import re
        _CJK_CACHE = re.compile("[⺀-鿿豈-﫿＀-￯　-〿℀-⅏]")
    return _CJK_CACHE


def _draw_colorbar(ax, W, H, label, vmin, vmax, cmap, f_cjk, f_latin):
    import matplotlib.cm as cm
    n = 48
    x0, x1 = W - 6.0, W - 3.2
    y0, y1 = H - 26.0, H - 6.0
    mapper = plt.get_cmap(cmap)
    for k in range(n):
        t0 = k / n
        t1 = (k + 1) / n
        y = y1 - (y1 - y0) * t1
        ax.add_patch(plt.Rectangle((x0, y), x1 - x0, (y1 - y0) / n + 1e-6,
                                   facecolor=mapper(t0), edgecolor="none", zorder=5))
    ax.add_patch(plt.Rectangle((x0, y0), x1 - x0, y1 - y0, facecolor="none",
                               edgecolor="#4A4A4A", linewidth=0.5, zorder=6))
    fam = f_cjk if (_cjk_re().search(label) and f_cjk) else f_latin
    ax.text(x1 + 0.6, y0, f"{vmin:g}", fontsize=6, va="center", ha="left",
            color="#333333", fontfamily=fam, zorder=6)
    ax.text(x1 + 0.6, y1, f"{vmax:g}", fontsize=6, va="center", ha="left",
            color="#333333", fontfamily=fam, zorder=6)
    ax.text((x0 + x1) / 2, y0 - 1.0, label, fontsize=6, va="bottom", ha="center",
            color="#333333", fontfamily=fam, zorder=6)
