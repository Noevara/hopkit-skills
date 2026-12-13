"""学校 / 课题组 PPT 模板：读主题色和字体、列出版式和样页、复制样页上的校徽和底纹、删掉模板自带的样页。

各技能共用。源文件在 _shared/deck_template.py，打包时复制进技能的 scripts/，不要在技能里单独改。

两种模板都认：
- 版式型：校徽、底纹画在母版 / 版式里（PowerPoint「新建幻灯片」能选到），按版式新建页面即可；
- 样页型：校徽、底纹直接画在模板的某几页上，复制那一页的图片和图形（文字框默认不要），再在上面排内容。
"""

from __future__ import annotations

import copy
import io
import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn

EMU = 914400
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
TITLE_TYPES = (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)
SUPPORTED = {".pptx", ".potx", ".pptm", ".potm"}
OLD_HINT = {
    ".ppt": "旧版 .ppt 模板读不了，请在 PowerPoint / WPS 里另存为 .pptx",
    ".pot": "旧版 .pot 模板读不了，请在 PowerPoint / WPS 里另存为 .pptx",
    ".dpt": "WPS 模板（.dpt）读不了，请在 WPS 里另存为 .pptx",
    ".dps": "WPS 演示（.dps）读不了，请在 WPS 里另存为 .pptx",
    ".key": "Keynote 文件读不了，请在 Keynote 里导出为 PowerPoint（.pptx）",
}


class TemplateError(Exception):
    pass


def open_template(path: Path) -> Presentation:
    suf = path.suffix.lower()
    if suf in OLD_HINT:
        raise TemplateError(OLD_HINT[suf])
    if suf not in SUPPORTED:
        raise TemplateError(f"模板要是 .pptx 或 .potx 文件：{path.name}")
    if not path.exists():
        raise TemplateError(f"找不到模板文件：{path}")
    data = path.read_bytes()
    if suf in (".potx", ".potm", ".pptm"):
        data = _as_pptx(data)
    try:
        return Presentation(io.BytesIO(data))
    except Exception as e:  # noqa: BLE001
        raise TemplateError(f"模板打不开（{type(e).__name__}）。请用 PowerPoint / WPS 打开后另存为 .pptx 再试") from None


def _as_pptx(data: bytes) -> bytes:
    """.potx / .pptm 的主文档类型不同，python-pptx 不认，改成普通 .pptx 的类型（宏不保留）。"""
    src = zipfile.ZipFile(io.BytesIO(data))
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            raw = src.read(info.filename)
            if info.filename == "[Content_Types].xml":
                raw = re.sub(rb"presentationml\.(?:template|slideshow)\.main\+xml|presentation\.macroEnabled\.main\+xml|"
                             rb"template\.macroEnabled\.main\+xml",
                             b"presentationml.presentation.main+xml", raw)
            dst.writestr(info, raw)
    return buf.getvalue()


# ---------- 主题 ----------

def all_layouts(prs) -> list:
    return [lo for m in prs.slide_masters for lo in m.slide_layouts]


def theme_info(prs, master=None) -> dict:
    """主题色（accent1…、dk2）和主题字体（标题 / 正文的中文、西文）。"""
    out = {"colors": {}, "fonts": {}}
    try:
        part = (master or prs.slide_master).part.part_related_by(RT.THEME)
        root = etree.fromstring(part.blob)
    except Exception:  # noqa: BLE001
        return out
    scheme = root.find(f".//{{{NS_A}}}clrScheme")
    if scheme is not None:
        for el in scheme:
            name = etree.QName(el).localname
            c = el.find(f"{{{NS_A}}}srgbClr")
            if c is None:
                c = el.find(f"{{{NS_A}}}sysClr")
                val = c.get("lastClr") if c is not None else None
            else:
                val = c.get("val")
            if val:
                out["colors"][name] = val.upper()
    for kind in ("major", "minor"):
        f = root.find(f".//{{{NS_A}}}{kind}Font")
        if f is None:
            continue
        lat, ea = f.find(f"{{{NS_A}}}latin"), f.find(f"{{{NS_A}}}ea")
        if lat is not None and lat.get("typeface"):
            out["fonts"][f"{kind}_latin"] = lat.get("typeface")
        if ea is not None and ea.get("typeface"):
            out["fonts"][f"{kind}_ea"] = ea.get("typeface")
        for s in f.findall(f"{{{NS_A}}}font"):
            if s.get("script") == "Hans" and s.get("typeface") and not out["fonts"].get(f"{kind}_ea"):
                out["fonts"][f"{kind}_ea"] = s.get("typeface")
    return out


def _lum(h: str) -> float:
    r, g, b = (int(h[i:i + 2], 16) / 255 for i in (0, 2, 4))
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def pick_colors(info: dict, dark: bool = False) -> tuple[str | None, str | None]:
    """从主题色里挑主色、强调色。浅底跳过太浅的和接近黑色的；深底（dark）跳过太暗的。
    强调色优先用彩色的 accent，dk2 多半是灰色，放最后。"""
    cs = info.get("colors", {})
    lo, hi = (0.3, 0.92) if dark else (0.08, 0.72)
    ok = lambda c: c and lo < _lum(c) < hi  # noqa: E731
    cand = [c for c in (cs.get(k) for k in ("accent1", "dk2", "accent2", "accent5", "accent3", "accent4", "accent6")) if ok(c)]
    if not cand:
        return None, None
    primary = cand[0]
    rest = [c for c in (cs.get(k) for k in ("accent2", "accent4", "accent3", "accent5", "accent6", "accent1", "dk2")) if ok(c)]
    accent = next((c for c in rest if c != primary and (abs(_lum(c) - _lum(primary)) > 0.08 or c[:2] != primary[:2])), None)
    return primary, accent


def contrast(a: str, b: str) -> float:
    """两个颜色的对比度（WCAG 公式）。"""
    def rel(h):
        vals = [int(h[i:i + 2], 16) / 255 for i in (0, 2, 4)]
        v = [x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4 for x in vals]
        return 0.2126 * v[0] + 0.7152 * v[1] + 0.0722 * v[2]
    hi, lo = sorted((rel(a), rel(b)), reverse=True)
    return (hi + 0.05) / (lo + 0.05)


# ---------- 页面背景色 ----------

SCHEME_ALIAS = {"bg1": "lt1", "bg2": "lt2", "tx1": "dk1", "tx2": "dk2"}


def _scheme_hex(name: str, master) -> str | None:
    cm = master._element.find(qn("p:clrMap"))
    if cm is not None and cm.get(name):
        name = cm.get(name)
    return theme_info(None, master)["colors"].get(SCHEME_ALIAS.get(name, name))


def _color_hex(node, master) -> str | None:
    """node 下第一个颜色（srgbClr 或 schemeClr）。"""
    for el in node.iter(f"{{{NS_A}}}srgbClr", f"{{{NS_A}}}schemeClr"):
        if el.tag.endswith("srgbClr"):
            return (el.get("val") or "").upper() or None
        return _scheme_hex(el.get("val", ""), master)
    return None


def _image_hex(blob: bytes) -> str | None:
    """图片的平均颜色。"""
    from PIL import Image

    try:
        with Image.open(io.BytesIO(blob)) as im:
            px = im.convert("RGB").resize((1, 1)).getpixel((0, 0))
    except Exception:  # noqa: BLE001  矢量图、损坏的图：当作不知道
        return None
    return "%02X%02X%02X" % px


def _bg_of(obj, master) -> str | None:
    """slide / layout / master 自己的背景：先看盖满整页的图片、形状，再看背景设置。"""
    try:
        pres = obj.part.package.presentation_part.presentation
        area = (pres.slide_width or 0) * (pres.slide_height or 0)
    except Exception:  # noqa: BLE001
        area = 0
    for sh in reversed(list(obj.shapes)):
        if area and (sh.width or 0) * (sh.height or 0) >= area * 0.9 and not sh.is_placeholder:
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                c = _image_hex(sh.image.blob)
                if c:
                    return c
            sp = sh._element.find(qn("p:spPr"))
            fill = sp.find(qn("a:solidFill")) if sp is not None else None
            if fill is not None and _color_hex(fill, master):
                return _color_hex(fill, master)
    bg = obj._element.cSld.find(qn("p:bg"))
    if bg is None:
        return None
    blip = bg.find(f".//{{{NS_A}}}blip")
    if blip is not None:
        rid = blip.get(f"{{{NS_R}}}embed")
        try:
            return _image_hex(obj.part.related_part(rid).blob)
        except Exception:  # noqa: BLE001
            return None
    return _color_hex(bg, master)


def page_bg(src) -> str:
    """这种版面实际的背景色（十六进制）。样页 → 版式 → 母版，都没写按白色。"""
    lo = src.layout
    master = lo.slide_master
    for obj in (src.slide, lo, master):
        if obj is not None:
            c = _bg_of(obj, master)
            if c:
                return c
    return _scheme_hex("bg1", master) or "FFFFFF"


# ---------- 形状分类 ----------

def _has_text(el) -> bool:
    return any((t.text or "").strip() for t in el.iter(f"{{{NS_A}}}t"))


def _has_slidenum(el) -> bool:
    return any(f.get("type") == "slidenum" for f in el.iter(f"{{{NS_A}}}fld"))


def shape_kind(sh) -> str:
    if sh.is_placeholder:
        return "占位符"
    t = sh.shape_type
    if t == MSO_SHAPE_TYPE.PICTURE:
        return "图片"
    if t == MSO_SHAPE_TYPE.GROUP:
        return "组合"
    if t == MSO_SHAPE_TYPE.FREEFORM:
        return "自由曲线"
    if t == MSO_SHAPE_TYPE.LINE or sh._element.tag == qn("p:cxnSp"):
        return "线条"
    if getattr(sh, "has_chart", False) and sh.has_chart:
        return "图表"
    if getattr(sh, "has_table", False) and sh.has_table:
        return "表格"
    if t == MSO_SHAPE_TYPE.TEXT_BOX:
        return "文本框"
    if sh._element.tag == qn("p:graphicFrame"):
        return "其他对象"
    return "形状"


def default_keep(sh) -> bool:
    """样页上默认保留的：图片、图形、线条、不带字的组合；带字的、占位符、表格图表都是样例内容，不要。页码域保留。"""
    el = sh._element
    if _has_slidenum(el):
        return True
    kind = shape_kind(sh)
    if kind in ("占位符", "表格", "图表", "其他对象"):
        return False
    return not _has_text(el)


def in_body(sh, W: int, H: int) -> bool:
    """正文区中间的小图、小图形：借作内容页时算样例内容（示例截图、「重点」图标之类）。校徽、页眉页脚在四边，底图很大。"""
    x, y, w, h = sh.left or 0, sh.top or 0, sh.width or 0, sh.height or 0
    if not (W and H) or w * h > W * H * 0.35:
        return False
    cx, cy = (x + w / 2) / W, (y + h / 2) / H
    return 0.12 < cx < 0.88 and 0.18 < cy < 0.85


def font_size_of(sh) -> float:
    """形状里第一处写明的字号（磅），没写返回 0。"""
    for r in sh._element.iter(f"{{{NS_A}}}rPr", f"{{{NS_A}}}defRPr", f"{{{NS_A}}}endParaRPr"):
        if r.get("sz"):
            return int(r.get("sz")) / 100
    return 0.0


def inches(v) -> float:
    return round((v or 0) / EMU, 2)


# ---------- 检查模板 ----------

def describe(prs, path: Path) -> tuple[str, dict]:
    """生成模板说明（Markdown）和机器可读的摘要。"""
    W, H = prs.slide_width / EMU, prs.slide_height / EMU
    ratio = "16:9" if abs(W / H - 16 / 9) < 0.02 else ("4:3" if abs(W / H - 4 / 3) < 0.02 else f"{W / H:.2f}:1")
    info = theme_info(prs)
    master_src = PageSource(layout=all_layouts(prs)[0]) if all_layouts(prs) else None
    primary, accent = pick_colors(info, dark=bool(master_src) and _lum(page_bg(master_src)) < 0.45)
    lines = [f"# 模板说明 · {path.name}", "",
             f"- 页面：{W:.2f} × {H:.2f} 英寸（{ratio}）",
             f"- 主题色：{'、'.join(f'{k} #{v}' for k, v in info['colors'].items() if k.startswith(('accent', 'dk2'))) or '没读到'}",
             f"- 建议主色 #{primary or '（用默认）'}，强调色 #{accent or '（用默认）'}",
             f"- 主题字体：{'、'.join(f'{k} {v}' for k, v in info['fonts'].items()) or '没写（用默认字体）'}",
             ""]
    lines += ["## 版式（母版里的，PowerPoint「新建幻灯片」能选到）", "",
              "| 序号 | 名称 | 占位符 | 母版 / 版式上的装饰 |", "|---|---|---|---|"]
    layouts = []
    for i, lo in enumerate(all_layouts(prs), 1):
        phs = [f"{_ph_name(p)}" for p in lo.placeholders]
        deco = sum(1 for s in lo.shapes if not s.is_placeholder) + sum(1 for s in lo.slide_master.shapes if not s.is_placeholder)
        layouts.append({"序号": i, "名称": lo.name, "占位符": phs, "装饰": deco})
        lines.append(f"| {i} | {lo.name} | {'、'.join(phs) or '无'} | {deco} 个 |")
    lines += ["", "## 样页（模板里自带的页面，生成时会删掉，只借用版面）", ""]
    slides = []
    for i, s in enumerate(prs.slides, 1):
        lines.append(f"### 第 {i} 页（版式：{s.slide_layout.name}）")
        lines.append("")
        lines.append("| 形状编号 | 类型 | 位置（左, 上, 宽, 高，英寸） | 字号 | 文字 | 默认 |")
        lines.append("|---|---|---|---|---|---|")
        shapes = []
        for sh in s.shapes:
            txt = " ".join((t.text or "") for t in sh._element.iter(f"{{{NS_A}}}t")).strip()
            keep = default_keep(sh)
            pos = (inches(sh.left), inches(sh.top), inches(sh.width), inches(sh.height))
            shapes.append({"编号": sh.shape_id, "类型": shape_kind(sh), "位置": pos, "文字": txt[:40], "保留": keep})
            lines.append(f"| {sh.shape_id} | {shape_kind(sh)} | {', '.join(f'{v:g}' for v in pos)} | "
                         f"{font_size_of(sh) or ''} | {txt[:30].replace('|', '／')} | {'保留' if keep else '去掉'} |")
        if _bg_image(s):
            lines.append("")
            lines.append("这一页有背景图，会一起借用。")
        slides.append({"页": i, "版式": s.slide_layout.name, "形状": shapes})
        lines.append("")
    deco_layout = any(l["装饰"] for l in layouts)
    deco_slides = any(any(sh["保留"] for sh in sl["形状"]) for sl in slides)
    lines += ["## 怎么用", ""]
    if deco_slides and (not deco_layout or len(slides) >= 2):
        lines.append("校徽、底纹画在样页上：请对照预览图，在内容 JSON 的 template 里写清封面、内容页（还可以写过渡页、结束页）各借用第几页，见 references/template.md。")
    elif deco_layout:
        lines.append("校徽、底纹在版式里：template 只写文件路径就行，程序自动挑「标题幻灯片」「仅标题」等版式；挑得不对再按 references/template.md 指定版式名称。")
    else:
        lines.append("这个模板的母版和样页上都没有图片、图形，借用它主要是借主题色和字体。")
    return "\n".join(lines) + "\n", {"宽": W, "高": H, "版式": layouts, "样页": slides,
                                     "主色": primary, "强调色": accent, "字体": info["fonts"]}


def _ph_name(p) -> str:
    t = p.placeholder_format.type
    names = {PP_PLACEHOLDER.TITLE: "标题", PP_PLACEHOLDER.CENTER_TITLE: "居中标题", PP_PLACEHOLDER.SUBTITLE: "副标题",
             PP_PLACEHOLDER.BODY: "正文", PP_PLACEHOLDER.OBJECT: "内容", PP_PLACEHOLDER.PICTURE: "图片",
             PP_PLACEHOLDER.DATE: "日期", PP_PLACEHOLDER.FOOTER: "页脚", PP_PLACEHOLDER.SLIDE_NUMBER: "页码"}
    return names.get(t, str(t).split(".")[-1].split(" ")[0].lower())


def _bg_image(slide) -> bool:
    bg = slide._element.cSld.find(qn("p:bg"))
    return bg is not None and bg.find(f".//{{{NS_A}}}blip") is not None


# ---------- 版式 / 样页的选择 ----------

@dataclass
class PageSource:
    """一种页面（封面 / 内容 / 过渡 / 结束）借用的版面。"""
    layout: object = None  # SlideLayout
    slide: object = None  # 样页（原模板里的 Slide）
    title_id: int | None = None  # 样页上当标题用的文字框
    info_id: int | None = None  # 样页上放副标题 / 汇报人信息的文字框
    keep: set = field(default_factory=set)
    drop: set = field(default_factory=set)


def find_layout(prs, want: str | int | None, prefer: tuple[str, ...], need_title=True):
    los = all_layouts(prs)
    if isinstance(want, int) or (isinstance(want, str) and want.isdigit()):
        n = int(want)
        if not 1 <= n <= len(los):
            raise TemplateError(f"模板只有 {len(los)} 个版式，没有第 {n} 个")
        return los[n - 1]
    if isinstance(want, str) and want:
        for lo in los:
            if lo.name == want:
                return lo
        raise TemplateError(f"模板里没有叫「{want}」的版式。现有：{'、'.join(l.name for l in los)}")
    for key in prefer:
        for lo in los:
            if key.lower() in lo.name.lower() and (not need_title or _title_ph(lo) is not None):
                return lo
    return None


def _title_ph(obj):
    for p in obj.placeholders:
        if p.placeholder_format.type in TITLE_TYPES:
            return p
    return None


COVER_LAYOUTS = ("标题幻灯片", "title slide", "封面", "标题页")
CONTENT_LAYOUTS = ("仅标题", "title only", "标题和内容", "title and content", "内容", "content")
SECTION_LAYOUTS = ("节标题", "section header", "section", "过渡", "章节")


def resolve(prs, conf: dict | str | None, role: str) -> PageSource | None:
    """conf：{"slide": 3, "title": 5, "info": 6, "keep": [...], "drop": [...]} 或 {"layout": "仅标题"}。"""
    if isinstance(conf, (int, str)) and str(conf).strip():
        conf = {"slide": int(conf)} if str(conf).isdigit() else {"layout": conf}
    conf = conf or {}
    if not isinstance(conf, dict):
        raise TemplateError(f"template 里的 {role} 要写成 {{\"slide\": 页码}} 或 {{\"layout\": \"版式名称\"}}")
    slides = list(prs.slides)
    if conf.get("slide"):
        n = int(conf["slide"])
        if not 1 <= n <= len(slides):
            raise TemplateError(f"模板只有 {len(slides)} 页样页，{role} 写的第 {n} 页不存在")
        src = slides[n - 1]
        ids = {sh.shape_id for sh in src.shapes}
        for k in ("title", "info"):
            if conf.get(k) is not None and int(conf[k]) not in ids:
                raise TemplateError(f"模板第 {n} 页没有编号为 {conf[k]} 的形状（{role}.{k}），请对照模板说明.md 里的形状编号")
        return PageSource(layout=src.slide_layout, slide=src,
                          title_id=int(conf["title"]) if conf.get("title") is not None else None,
                          info_id=int(conf["info"]) if conf.get("info") is not None else None,
                          keep={int(x) for x in conf.get("keep", [])}, drop={int(x) for x in conf.get("drop", [])})
    prefer = {"cover": COVER_LAYOUTS, "content": CONTENT_LAYOUTS, "section": SECTION_LAYOUTS, "ending": COVER_LAYOUTS}[role]
    lo = find_layout(prs, conf.get("layout"), prefer, need_title=role != "ending")
    if lo is None and role == "content":
        lo = next((l for l in all_layouts(prs) if _title_ph(l) is not None), None)
    if lo is None and role == "cover":
        lo = next((l for l in all_layouts(prs) if any(p.placeholder_format.type == PP_PLACEHOLDER.CENTER_TITLE
                                                       for p in l.placeholders)), None)
    if lo is None:
        return None
    return PageSource(layout=lo)


# ---------- 复制样页 ----------

def _remap_rels(el, src_part, dst_part):
    for node in list(el.iter()):
        for attr in list(node.attrib):
            if not attr.startswith(f"{{{NS_R}}}"):
                continue
            rid = node.get(attr)
            try:
                rel = src_part.rels[rid]
            except KeyError:
                continue
            if rel.reltype == RT.SLIDE:  # 跳到别的样页的链接：样页要删掉，链接也不要
                if node.getparent() is not None:
                    node.getparent().remove(node)
                break
            if rel.is_external:
                new = dst_part.relate_to(rel.target_ref, rel.reltype, is_external=True)
            else:
                new = dst_part.relate_to(rel.target_part, rel.reltype)
            node.set(attr, new)


def new_slide(prs, src: PageSource, keep_ph=()):
    """按借用的版面新建一页。样页型：复制背景和要保留的形状；返回 (slide, {原编号: 新形状元素})。
    keep_ph：版式型留下这些类型的占位符（标题留着，PowerPoint 的大纲和导航才有页名）。"""
    s = prs.slides.add_slide(src.layout)
    for ph in list(s.placeholders):
        if src.slide is None and ph.placeholder_format.type in keep_ph:
            continue
        ph._element.getparent().remove(ph._element)
    copied = {}
    if src.slide is None:
        return s, copied
    if src.slide._element.get("showMasterSp") is not None:
        s._element.set("showMasterSp", src.slide._element.get("showMasterSp"))
    bg = src.slide._element.cSld.find(qn("p:bg"))
    if bg is not None:
        nb = copy.deepcopy(bg)
        _remap_rels(nb, src.slide.part, s.part)
        csld = s._element.cSld
        old = csld.find(qn("p:bg"))
        if old is not None:
            csld.remove(old)
        csld.insert(0, nb)
    tree = s.shapes._spTree
    for sh in src.slide.shapes:
        sid = sh.shape_id
        want = sid in (src.title_id, src.info_id) or sid in src.keep or (default_keep(sh) and sid not in src.drop)
        if sid in src.drop and sid not in (src.title_id, src.info_id):
            want = False
        if not want:
            continue
        el = copy.deepcopy(sh._element)
        _remap_rels(el, src.slide.part, s.part)
        tree.append(el)
        copied[sid] = el
    return s, copied


def has_slidenum(copied: dict) -> bool:
    return any(_has_slidenum(el) for el in copied.values())


def remove_original_slides(prs, n: int):
    """删掉模板自带的前 n 页样页（新页面都加在它们后面）。"""
    sld_ids = prs.slides._sldIdLst
    for sid in list(sld_ids)[:n]:
        prs.part.drop_rel(sid.get(qn("r:id")))
        sld_ids.remove(sid)
    # 分节和自定义放映还记着旧页的编号，留着 PowerPoint 打开时会提示修复
    root = prs.part._element
    for ext in list(root.iter(f"{{{NS_P}}}ext")):
        if any(etree.QName(c).localname == "sectionLst" for c in ext):
            ext.getparent().remove(ext)
    for tag in ("custShowLst",):
        for el in root.findall(f"{{{NS_P}}}{tag}"):
            root.remove(el)


def guess_title_shape(slide, height, top_frac=0.3):
    """样页上最像标题的文字框：在上部、字最大（没写字号就按宽度）。"""
    H = height
    best, score = None, -1.0
    for sh in slide.shapes:
        if shape_kind(sh) in ("表格", "图表", "图片") or not getattr(sh, "has_text_frame", False) or not sh.has_text_frame:
            continue
        if not sh.text_frame.text.strip() and not sh.is_placeholder:
            continue
        if (sh.top or 0) > H * top_frac:
            continue
        sc = font_size_of(sh) * 100 + (sh.width or 0) / EMU
        if sc > score:
            best, score = sh, sc
    return best


def guess_cover_title(slide):
    best, score = None, -1.0
    for sh in slide.shapes:
        if not getattr(sh, "has_text_frame", False) or not sh.has_text_frame or not sh.text_frame.text.strip():
            continue
        sc = font_size_of(sh) * 10 + len(sh.text_frame.text.strip()) * 0.1 + (sh.width or 0) / EMU
        if sc > score:
            best, score = sh, sc
    return best
