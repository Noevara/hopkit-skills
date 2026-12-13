"""印刷检查：页面尺寸、图片实际打印分辨率、字号可读下限、文字溢出、总字数、超出页面与重叠。"""

from __future__ import annotations

import math
import re
from dataclasses import dataclass, field
from pathlib import Path

from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Emu

from render_poster import A0_SIDE, FONT_A0, PRESETS, para_height

EMU_CM = 360000
DPI_WARN, DPI_MUST = 150, 100
MUST, SHOULD, INFO = "必须处理", "建议处理", "提示"


@dataclass
class Issue:
    level: str
    item: str
    where: str
    detail: str
    fix: str = ""


@dataclass
class Report:
    issues: list[Issue] = field(default_factory=list)
    size_text: str = ""
    words: int = 0
    images: list[tuple[str, str, str, str, str]] = field(default_factory=list)  # 位置, 像素, 打印尺寸, dpi, 结论
    fonts: list[str] = field(default_factory=list)

    def add(self, *a, **k):
        self.issues.append(Issue(*a, **k))

    def count(self, level):
        return sum(1 for i in self.issues if i.level == level)


def cm(v) -> float:
    return int(v or 0) / EMU_CM


def poster_meta(prs) -> dict:
    raw = prs.core_properties.comments or ""
    if not raw.startswith("zhiyan-poster"):
        return {}
    out = {}
    for part in raw.split(";")[1:]:
        k, _, v = part.partition("=")
        out[k] = v
    return out


def iter_shapes(shapes):
    for s in shapes:
        if s.shape_type == 6:
            yield from iter_shapes(s.shapes)
        else:
            yield s


def is_deco(shape) -> bool:
    return shape.name.startswith("zy-skip-deco")


def locate(shape, W: float, H: float, ncols: int = 0) -> str:
    parts = [p for p in shape.name.split("｜") if p]
    if parts and parts[0].startswith("zy-skip"):
        parts = parts[1:]
    if parts and parts[0].startswith("区块") and len(parts) >= 4:
        return f"区块「{parts[1]}」（{parts[2]}）{parts[3]}"
    if parts and (parts[0] in ("标题区", "页脚")):
        return "·".join(parts)
    kind = "图片" if shape.shape_type == 13 else ("图表" if getattr(shape, "has_chart", False) and shape.has_chart else
                                                ("表格" if getattr(shape, "has_table", False) and shape.has_table else "文本框"))
    xc = cm(shape.left) + cm(shape.width) / 2
    y = cm(shape.top)
    if ncols:
        c = min(max(int(xc / (W / ncols)) + 1, 1), ncols)
        return f"第 {c} 栏附近、距顶部约 {y:.0f} cm 的{kind}（{shape.name}）"
    side = "左侧" if xc < W / 3 else ("右侧" if xc > W * 2 / 3 else "中部")
    return f"页面{side}、距顶部约 {y:.0f} cm 的{kind}（{shape.name}）"


# ---------- 文字估算 ----------

def _para_metrics(p, default_sz=18.0):
    text = "".join(r.text for r in p.runs).replace("\v", "\n")
    sizes = [r.font.size.pt for r in p.runs if r.font.size is not None]
    sz = max(sizes) if sizes else default_sz
    ls = p.line_spacing
    if ls is None:
        line_pt = sz * 1.2
    elif isinstance(ls, float):
        line_pt = sz * 1.2 * ls
    else:
        line_pt = Emu(ls).pt
    after = p.space_after.pt if p.space_after is not None else 0
    ppr = p._p.pPr
    indent = int(ppr.get("marL", "0")) / EMU_CM if ppr is not None else 0
    return text, sz, indent, line_pt, after


def tf_height(tf, inner_w: float) -> float:
    return sum(para_height(*_para_metrics(p), inner_w) for p in tf.paragraphs)


def count_words(text: str) -> int:
    cjk = len(re.findall(r"[⺀-鿿豈-﫿]", text))
    latin = len(re.findall(r"[A-Za-z0-9][A-Za-z0-9.%/\-–]*", text))
    return cjk + latin


def shape_text(shape) -> str:
    out = []
    if shape.has_text_frame:
        out.append(shape.text_frame.text)
    if getattr(shape, "has_table", False) and shape.has_table:
        out += [c.text for row in shape.table.rows for c in row.cells]
    return "\n".join(out)


def _font_sizes(shape) -> list[float]:
    sizes = []
    if getattr(shape, "has_chart", False) and shape.has_chart:
        for el in shape.chart._chartSpace.iter():
            if el.tag in (qn("a:defRPr"), qn("a:rPr")) and el.get("sz"):
                sizes.append(int(el.get("sz")) / 100)
        return sizes
    frames = []
    if shape.has_text_frame:
        frames.append(shape.text_frame)
    if getattr(shape, "has_table", False) and shape.has_table:
        frames += [c.text_frame for row in shape.table.rows for c in row.cells]
    for tf in frames:
        for p in tf.paragraphs:
            for r in p.runs:
                if r.text.strip():
                    sizes.append(r.font.size.pt if r.font.size is not None else 18.0)
    return sizes


def _typefaces(shape, acc: set):
    if not shape.has_text_frame:
        return
    for el in shape.text_frame._txBody.iter():
        if el.tag in (qn("a:latin"), qn("a:ea")) and el.get("typeface") and not el.get("typeface").startswith("+"):
            acc.add(el.get("typeface"))


# ---------- 主检查 ----------

def match_preset(w: float, h: float) -> str:
    for name, (pw, ph, _) in PRESETS.items():
        for a, b, o in ((pw, ph, "竖版"), (ph, pw, "横版")):
            if abs(w - a) < 0.3 and abs(h - b) < 0.3:
                return f"{name}{'方形' if pw == ph else o}"
    return ""


def check(pptx_path: Path, print_scale: float | None = None, required: tuple[float, float] | None = None,
          required_label: str = "") -> Report:
    prs = Presentation(str(pptx_path))
    rep = Report()
    meta = poster_meta(prs)
    scale = float(print_scale or meta.get("print_scale") or 1)
    ncols = int(meta.get("columns") or 0)
    W, H = cm(prs.slide_width), cm(prs.slide_height)
    PW, PH = W * scale, H * scale
    preset = match_preset(PW, PH)
    rep.size_text = f"{PW:.1f} × {PH:.1f} cm（{PW / 2.54:.1f} × {PH / 2.54:.1f} in）" + (f"，{preset}" if preset else "，非预置尺寸") + \
        (f"；页面按 1/{scale:g} 设计，打印放大 {scale * 100:g}%" if scale != 1 else "")
    fsp = math.sqrt(PW * PH) / A0_SIDE
    read_min = FONT_A0["read_min"] * fsp
    body_min = FONT_A0["body_min"] * fsp
    u = min(W, H) / 84.1

    # 1. 页面尺寸
    if len(prs.slides) != 1:
        rep.add(MUST, "页数", "整个文件", f"文件里有 {len(prs.slides)} 页，海报应该只有 1 页", "删掉多余的页，或只导出第 1 页")
    if required:
        rw, rh = required
        if abs(PW - rw) > 0.5 or abs(PH - rh) > 0.5:
            same_turned = abs(PW - rh) <= 0.5 and abs(PH - rw) <= 0.5
            rep.add(MUST, "页面尺寸", "整个页面", f"海报是 {PW:.1f} × {PH:.1f} cm，会议要求 {rw:g} × {rh:g} cm{'（' + required_label + '）' if required_label else ''}"
                    + ("，方向反了" if same_turned else ""), "在 JSON 里改 size / orientation 后重新生成")
        else:
            rep.add(INFO, "页面尺寸", "整个页面", f"{rep.size_text}，与要求一致")
    else:
        rep.add(INFO, "页面尺寸", "整个页面", rep.size_text, "请对照会议通知确认尺寸和横竖方向（通知里一般写在 Poster Guidelines / 墙报要求）")

    slide = prs.slides[0] if len(prs.slides) else None
    if slide is None:
        return rep
    shapes = list(iter_shapes(slide.shapes))
    words_text = []
    faces: set = set()
    boxes = []
    for sh in shapes:
        where = locate(sh, W, H, ncols)
        x, y, w, h = cm(sh.left), cm(sh.top), cm(sh.width), cm(sh.height)
        # 2. 超出页面 / 离边太近
        out = max(-x, -y, x + w - W, y + h - H)
        if out > 0.05:
            rep.add(MUST, "超出页面", where, f"有 {out:.1f} cm 在页面外，打印会被裁掉", "移回页面内，或缩小")
        elif not is_deco(sh) and min(x, y, W - x - w, H - y - h) < 1.0 * u - 0.01:
            rep.add(SHOULD, "离纸边太近", where, f"离纸边不到 {1.0 * u:.1f} cm，裁切时可能被切到", "往里挪一点")
        if not is_deco(sh):
            boxes.append((sh, where, x, y, w, h))
        _typefaces(sh, faces)
        # 3. 图片分辨率
        if sh.shape_type == 13:
            try:
                px_w, px_h = sh.image.size
            except Exception:
                continue
            eff_w = px_w * (1 - (sh.crop_left or 0) - (sh.crop_right or 0))
            eff_h = px_h * (1 - (sh.crop_top or 0) - (sh.crop_bottom or 0))
            pw_in, ph_in = w * scale / 2.54, h * scale / 2.54
            dpi = min(eff_w / pw_in, eff_h / ph_in) if pw_in > 0 and ph_in > 0 else 0
            max_w = eff_w / DPI_WARN * 2.54
            verdict = "清楚" if dpi >= DPI_WARN else ("偏糊" if dpi >= DPI_MUST else "会糊")
            rep.images.append((where, f"{px_w}×{px_h}", f"{w * scale:.1f} × {h * scale:.1f} cm", f"{dpi:.0f} dpi", verdict))
            fix = (f"换一张更高分辨率的原图（作图软件导出时选 300 dpi 以上），或把它缩小到 {max_w:.1f} cm 宽以内")
            if dpi < DPI_MUST:
                rep.add(MUST, "图片分辨率", where, f"{px_w}×{px_h} 像素印成 {w * scale:.1f} cm 宽，实际只有 {dpi:.0f} dpi（低于 {DPI_MUST}），打印出来明显发糊", fix)
            elif dpi < DPI_WARN:
                rep.add(SHOULD, "图片分辨率", where, f"{px_w}×{px_h} 像素印成 {w * scale:.1f} cm 宽，实际 {dpi:.0f} dpi（低于 {DPI_WARN}），近看会糊", fix)
            continue
        # 4. 字号
        sizes = _font_sizes(sh)
        if sizes:
            smin = min(sizes) * scale
            body_like = sh.name.endswith("｜正文") or sh.name.endswith("｜结论框")
            if smin < read_min - 0.01:
                rep.add(SHOULD, "字号太小", where, f"最小字号 {smin:g} pt，低于这个尺寸海报的可读下限 {read_min:.0f} pt（1.5 米外看不清）",
                        "放大字号；内容放不下就删减文字")
            elif body_like and smin < body_min - 0.01:
                rep.add(SHOULD, "正文偏小", where, f"正文 {smin:g} pt，低于建议的正文下限 {body_min:.0f} pt", "精简文字后放大字号")
        # 5. 文字溢出
        if sh.has_text_frame and not (getattr(sh, "has_chart", False) and sh.has_chart):
            tf = sh.text_frame
            inner_w = w - cm(tf.margin_left) - cm(tf.margin_right)
            inner_h = h - cm(tf.margin_top) - cm(tf.margin_bottom)
            if tf.text.strip():
                need = tf_height(tf, inner_w)
                if need > inner_h * 1.03 + 0.3:
                    rep.add(SHOULD, "文字可能溢出", where, f"估计文字需要 {need:.1f} cm 高，文本框只有 {inner_h:.1f} cm，多出约 {need - inner_h:.1f} cm",
                            "删减文字，或在 PowerPoint 里把文本框拉高（注意别压到下面的内容）")
        if getattr(sh, "has_table", False) and sh.has_table:
            tbl = sh.table
            total = 0.0
            for row in tbl.rows:
                need = 0.0
                for ci, cell in enumerate(row.cells):
                    cw = cm(tbl.columns[ci].width) - cm(cell.margin_left) - cm(cell.margin_right)
                    need = max(need, tf_height(cell.text_frame, cw) + cm(cell.margin_top) + cm(cell.margin_bottom))
                total += max(need, cm(row.height))
            if total > h * 1.03 + 0.3:
                rep.add(SHOULD, "表格会被撑高", where, f"表格实际高度约 {total:.1f} cm，比占位 {h:.1f} cm 多 {total - h:.1f} cm，可能压到下面的内容",
                        "减少行数或文字，或把下面的内容往下挪")
        if not sh.name.startswith("zy-skip"):
            words_text.append(shape_text(sh))

    # 6. 重叠
    for i in range(len(boxes)):
        a = boxes[i]
        for b in boxes[i + 1:]:
            ox = min(a[2] + a[4], b[2] + b[4]) - max(a[2], b[2])
            oy = min(a[3] + a[5], b[3] + b[5]) - max(a[3], b[3])
            if ox > 0.05 and oy > 0.05:
                rep.add(SHOULD, "内容重叠", a[1], f"和「{b[1]}」重叠（约 {ox:.1f} × {oy:.1f} cm）", "挪开其中一个，或删减内容")

    # 7. 总字数
    rep.words = count_words("\n".join(words_text))
    if rep.words > 1500:
        rep.add(SHOULD, "总字数", "整张海报", f"约 {rep.words} 字，明显偏多（海报一般 500～1000 字），观众站着只会看 1～2 分钟",
                "只留核心结论和关键数据，方法和讨论改成要点，细节放进二维码链接的全文")
    elif rep.words > 1000:
        rep.add(SHOULD, "总字数", "整张海报", f"约 {rep.words} 字，偏多（海报一般 500～1000 字）", "精简要点，每条一两行")
    elif rep.words < 300:
        rep.add(INFO, "总字数", "整张海报", f"约 {rep.words} 字，偏少，可以补充方法或结论要点")
    else:
        rep.add(INFO, "总字数", "整张海报", f"约 {rep.words} 字，在 500～1000 字的常见范围内" if rep.words >= 500 else f"约 {rep.words} 字，比较精简")
    rep.fonts = sorted(faces)
    if faces:
        rep.add(INFO, "字体", "整张海报", f"用到的字体：{'、'.join(rep.fonts)}",
                "打印店的电脑不一定有这些字体，交给打印店的请用 PDF，并打开 PDF 确认字体没被替换")
    return rep
