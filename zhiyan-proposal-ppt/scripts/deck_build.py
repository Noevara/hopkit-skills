"""开题、答辩 PPT 的总装：封面、目录、过渡页、内容页、结束页；套学校模板；讲稿时长。

各技能共用。源文件在 _shared/deck_build.py，打包时复制进技能的 scripts/，不要在技能里单独改。
版面一律按「高 7.5 英寸」设计（deck_render 的设计单位），模板页面大小不同时整体等比缩放。
"""

from __future__ import annotations

import copy
import math
import re
from dataclasses import dataclass, field

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn

import deck_pages as pages
import deck_render as r
import deck_template as tpl
from deck_render import MUTED, TEXT, WHITE, Para, SpecError, add_box, as_list, fit_size, rect, write_paras

EMU = 914400
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
CONTENT_TYPES = {
    "bullets": r.bullets_slide, "chart": r.chart_slide, "image": r.image_slide, "table": r.table_slide,
    "discussion": r.discussion_slide, **pages.RENDERERS,
}
SLIDE_TYPES = ("toc", "section", *CONTENT_TYPES.keys(), "ending")
CHARS_PER_MIN = 240  # 中文讲稿语速，字 / 分钟（英文按 1 词 ≈ 1.5 字）


@dataclass
class Profile:
    """两个技能各自的称呼和默认值。"""
    kind: str  # 开题报告 / 毕业答辩
    label: str  # 封面上的小字
    author_label: str
    advisor_label: str
    theme: dict
    page_range: tuple[int, int]
    ending_title: str
    default_titles: dict = field(default_factory=dict)
    slide_defaults: dict = field(default_factory=dict)  # 按页面类型补的默认字段，如开题的 timeline 默认 future_only


# ---------- 文字填进模板里的形状 ----------

def _txbody(el):
    return el.find(qn("p:txBody"))


def _line_ratio(ppr, size: float) -> tuple[float, bool]:
    """段落行距相对字号的倍数；第二项表示模板写的是固定磅值（换字号时要跟着缩放）。"""
    ln = ppr.find(qn("a:lnSpc")) if ppr is not None else None
    if ln is not None:
        pts, pct = ln.find(qn("a:spcPts")), ln.find(qn("a:spcPct"))
        if pts is not None and pts.get("val") and size:
            return int(pts.get("val")) / 100 / size, True
        if pct is not None and pct.get("val"):
            return int(pct.get("val")) / 100000 * 1.2, False
    return 1.2, False


def _text_height(lines: list[str], size: float, width_in: float, ratio: float) -> float:
    em = size / 72
    avail = max(width_in - 0.2, 0.5) * 0.92  # 模板字体常比估算的宽，留点余量
    n = sum(max(1, math.ceil(r.text_em(t) * em / avail)) for t in lines)
    return n * em * ratio + 0.1


def _grow(el, need_in: float):
    """把文字框加高到 need_in 英寸（只改写明了位置的形状）。"""
    xfrm = el.find(f"{qn('p:spPr')}/{qn('a:xfrm')}")
    ext = xfrm.find(qn("a:ext")) if xfrm is not None else None
    if ext is not None:
        old, new = int(ext.get("cy")), int(need_in * EMU)
        if new <= old:  # 可用高度比框小（框上半截被插图压着）：字号已经缩过，不再动框
            return False
        ext.set("cy", str(new))
        bp = el.find(f"{qn('p:txBody')}/{qn('a:bodyPr')}")
        off = xfrm.find(qn("a:off"))
        if bp is not None and bp.get("anchor") == "b" and off is not None:
            off.set("y", str(max(0, int(off.get("y")) - (new - old))))  # 底端对齐的框往上长
        return True
    return False


def fill_text(el, lines: list[str], width_in: float, height_in: float, start: float, min_size: float | None = None,
              color: str | None = None, ctx=None, what: str = "", single: bool = False) -> float:
    """把样页 / 版式里的文字框换成新文字，保留原来的段落格式和字体；放不下时缩字号，还放不下就把框加高。返回实际字号。"""
    body = _txbody(el)
    if body is None:
        return 0.0
    paras = body.findall(qn("a:p"))
    proto = next((p for p in paras if p.find(qn("a:r")) is not None), paras[0] if paras else None)
    ppr = proto.find(qn("a:pPr")) if proto is not None else None
    rpr = None
    if proto is not None:
        run = proto.find(qn("a:r"))
        rpr = run.find(qn("a:rPr")) if run is not None else proto.find(qn("a:endParaRPr"))
    for p in paras:
        body.remove(p)
    orig = int(rpr.get("sz")) / 100 if rpr is not None and rpr.get("sz") else start
    ratio, fixed = _line_ratio(ppr, orig)
    floor = min_size or start * 0.5
    sizes = [round(start * k, 1) for k in (1, 0.92, 0.85, 0.78, 0.7, 0.62, 0.55, 0.5, 0.45, 0.4)]
    sizes = [s for s in sizes if s >= floor] or [start]
    size = next((s for s in sizes if _text_height(lines, s, width_in, ratio) <= height_in + 0.04), sizes[-1])
    if single and len(lines) == 1:  # 标题尽量一行放下，避免最后一行只剩一两个字
        one = next((s for s in sizes if _text_height(lines, s, width_in, ratio) <= _text_height(["字"], s, 99, ratio) + 0.01), None)
        if one is not None:
            size = min(size, one)
    need = _text_height(lines, size, width_in, ratio)
    if need > height_in + 0.04 and _grow(el, need) and ctx is not None and what:
        ctx.warnings.append(f"{what}放不下模板原来的文字框，已把框加高，请看一眼有没有压住别的元素")
    for t in lines:
        p = etree.SubElement(body, qn("a:p"))
        if ppr is not None:
            np_ = copy.deepcopy(ppr)
            if fixed and abs(size - orig) > 0.01:
                pts = np_.find(f"{qn('a:lnSpc')}/{qn('a:spcPts')}")
                pts.set("val", str(int(round(size * ratio * 100))))
            p.append(np_)
        run = etree.SubElement(p, qn("a:r"))
        nr = copy.deepcopy(rpr) if rpr is not None else etree.Element(qn("a:rPr"))
        nr.tag = qn("a:rPr")
        for k in ("dirty", "err"):
            nr.attrib.pop(k, None)
        if size < start - 0.01 or not nr.get("sz"):
            nr.set("sz", str(int(round(size * 100))))
        if color:
            for old in nr.findall(qn("a:solidFill")):
                nr.remove(old)
            fill = etree.Element(qn("a:solidFill"))
            etree.SubElement(fill, qn("a:srgbClr"), val=color)
            nr.insert(0, fill)
        run.insert(0, nr)
        etree.SubElement(run, qn("a:t")).text = t
    return size


def _inherited_size(slide_layout, ph_type) -> float:
    """版式 / 母版里这类占位符的字号。"""
    for src in (slide_layout, slide_layout.slide_master):
        for p in src.placeholders:
            t = p.placeholder_format.type
            same = t == ph_type or (ph_type in tpl.TITLE_TYPES and t in tpl.TITLE_TYPES)
            if same and tpl.font_size_of(p):
                return tpl.font_size_of(p)
    styles = slide_layout.slide_master._element.find(qn("p:txStyles"))
    if styles is not None:
        node = styles.find(qn("p:titleStyle") if ph_type in tpl.TITLE_TYPES else qn("p:bodyStyle"))
        if node is not None:
            d = node.find(f".//{{{NS_A}}}defRPr")
            if d is not None and d.get("sz"):
                return int(d.get("sz")) / 100
    return 0.0


# ---------- 模板里的一种版面 ----------

@dataclass
class Page:
    src: tpl.PageSource
    title_sh: object = None  # 当标题用的形状（样页上的形状，或版式里的标题占位符）
    info_sh: object = None
    decos: list = field(default_factory=list)  # [(左, 上, 宽, 高)] 实际英寸
    body: tuple | None = None  # 内容区（设计单位）：左、上、右、下
    has_num: bool = False  # 底版上已经有页码
    bg: str = "FFFFFF"  # 实际背景色


def _geom(sh) -> tuple[float, float, float, float]:
    return ((sh.left or 0) / EMU, (sh.top or 0) / EMU, (sh.width or 0) / EMU, (sh.height or 0) / EMU)


def _deco_shapes(src: tpl.PageSource) -> list:
    out = []
    show_master = True
    if src.slide is not None:
        show_master = src.slide._element.get("showMasterSp") not in ("0", "false")
        for sh in src.slide.shapes:
            sid = sh.shape_id
            if sid in (src.title_id, src.info_id):
                continue
            if sid in src.keep or (tpl.default_keep(sh) and sid not in src.drop):
                out.append(_geom(sh))
    lo = src.layout
    if lo is not None:
        if lo._element.get("showMasterSp") in ("0", "false"):
            show_master = False
        out += [_geom(s) for s in lo.shapes if not s.is_placeholder]
        if show_master:
            out += [_geom(s) for s in lo.slide_master.shapes if not s.is_placeholder]
    return out


def prepare(prs, src: tpl.PageSource, role: str, W: float, H: float, body_conf=None) -> Page:
    pg = Page(src=src)
    if src.slide is not None:
        ids = {sh.shape_id: sh for sh in src.slide.shapes}
        if src.title_id is None:
            guess = tpl.guess_title_shape(src.slide, H * EMU) if role == "content" else tpl.guess_cover_title(src.slide)
            if guess is not None:
                src.title_id = guess.shape_id
        pg.title_sh = ids.get(src.title_id)
        pg.info_sh = ids.get(src.info_id)
        if role == "content":  # 内容页正文区里的示例图标、截图不要带到每一页上；真要留在 keep 里写
            for sid, sh in ids.items():
                if (sid not in src.keep and sid not in (src.title_id, src.info_id) and tpl.default_keep(sh)
                        and not tpl._has_slidenum(sh._element) and tpl.in_body(sh, W * EMU, H * EMU)):
                    src.drop.add(sid)
    else:
        want = (PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE)
        pg.title_sh = next((p for t in want for p in src.layout.placeholders if p.placeholder_format.type == t), None)
        if role != "content":
            pg.info_sh = next((p for p in src.layout.placeholders if p.placeholder_format.type == PP_PLACEHOLDER.SUBTITLE), None)
    pg.decos = _deco_shapes(src)
    pg.bg = tpl.page_bg(src)
    if src.slide is not None:
        pg.has_num = any(tpl._has_slidenum(sh._element) for sh in src.slide.shapes
                         if sh.shape_id in src.keep or (tpl.default_keep(sh) and sh.shape_id not in src.drop))
    if role == "content":
        pg.body = _body_area(pg, W, H, body_conf)
    return pg


def _body_area(pg: Page, W: float, H: float, conf) -> tuple:
    S = H / 7.5
    if isinstance(conf, dict) and conf:
        try:
            left = float(conf.get("left", 0.6 * S))
            top = float(conf.get("top", 1.5 * S))
            right = float(conf.get("right", left))
            bottom = float(conf.get("bottom", H - 0.6 * S))
        except (TypeError, ValueError):
            raise SpecError("template.body 的 left、top、right、bottom 要写数字（英寸，和模板说明.md 里的位置同一单位）") from None
        return left / S, top / S, (W - right) / S, bottom / S
    if pg.src.slide is None:  # 版式型：优先用版式里正文占位符的位置
        for p in pg.src.layout.placeholders:
            if p.placeholder_format.type in (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT) and (p.width or 0) > W * EMU * 0.4:
                x, y, w, h = _geom(p)
                return x / S, y / S, (x + w) / S, (y + h) / S
    if pg.title_sh is not None:
        tx, ty, tw, th = _geom(pg.title_sh)
        top = ty + th + 0.15 * S
        left = tx if 0.25 * S < tx < 1.6 * S else 0.65 * S
    else:
        top, left = 1.45 * S, 0.65 * S
    right = W - left
    bottom = H - 0.45 * S
    for x, y, w, h in pg.decos:
        if w <= 0 or h <= 0 or (w > W * 0.95 and h > H * 0.95):
            continue  # 整页底图
        if (y + h < H * 0.3 and w > W * 0.35) or y + h < H * 0.14:  # 顶部横条、页眉、角上的校徽
            top = max(top, y + h + 0.12 * S)
        elif y > H * 0.62 and w > W * 0.25:  # 底部横条、页脚
            bottom = min(bottom, y - 0.12 * S)
        elif h > H * 0.5 and x + w < W * 0.18:  # 左侧竖条
            left = max(left, x + w + 0.2 * S)
        elif h > H * 0.5 and x > W * 0.82:
            right = min(right, x - 0.2 * S)
    if bottom - top < 3.5 * S:
        bottom = H - 0.35 * S
    return left / S, top / S, right / S, bottom / S


# ---------- 讲稿时长 ----------

def speech_len(text: str) -> float:
    cjk = len(re.findall(r"[㐀-鿿]", text))
    words = len(re.findall(r"[A-Za-z]+(?:[-'][A-Za-z]+)*|\d+(?:\.\d+)?", text))
    return cjk + words * 1.5


def _record_script(ctx, page: int, title: str, spec: dict):
    lines = [str(x) for x in as_list(spec.get("notes"))]
    chars = sum(speech_len(x) for x in lines)
    ctx.script.append({"page": page, "title": title, "chars": chars, "seconds": chars / CHARS_PER_MIN * 60, "notes": lines})


def script_markdown(ctx, prof: Profile, minutes: float | None, pptx_name: str) -> str:
    total = sum(x["seconds"] for x in ctx.script)
    out = [f"# 讲稿 · {pptx_name}", "",
           f"按每分钟约 {CHARS_PER_MIN} 字估算，讲完全部备注约 **{total / 60:.1f} 分钟**"
           + (f"，规定时间 {minutes:g} 分钟" if minutes else "") + "。实际语速因人而异，请对着 PPT 计时讲一遍。", ""]
    if minutes:
        if total > minutes * 60 * 1.1:
            out += [f"> 超时约 {total / 60 - minutes:.1f} 分钟：请删减讲稿或合并页面。", ""]
        elif total < minutes * 60 * 0.6:
            out += [f"> 讲稿偏短（不到规定时间的六成）：可以补充方法细节和结果解读，或确认是否要留时间给提问。", ""]
    out += ["| 页 | 标题 | 估计时长 |", "|---|---|---|"]
    for x in ctx.script:
        out.append(f"| {x['page']} | {x['title'].replace('|', '／')} | {_fmt_sec(x['seconds'])} |")
    out.append("")
    for x in ctx.script:
        out.append(f"## 第 {x['page']} 页 · {x['title']}（约 {_fmt_sec(x['seconds'])}）")
        out.append("")
        out += [f"{t}" for t in x["notes"]] or ["（这一页没有写讲稿）"]
        out.append("")
    return "\n".join(out)


def _fmt_sec(s: float) -> str:
    s = int(round(s / 5) * 5)
    return f"{s // 60} 分 {s % 60} 秒" if s >= 60 else f"{s} 秒"


# ---------- 没有模板时的过渡页、结束页 ----------

def _plain_section(s, num: int, title: str, sub: str, all_titles: list[str], ctx):
    th = ctx.theme
    rect(s, 0, 0, 4.4, 7.5, th["primary"], name="zy-skip-secband")
    nb = add_box(s, 0.6, 2.2, 3.4, 2.4, name="zy-skip-secnum", anchor=MSO_ANCHOR.MIDDLE)
    write_paras(nb.text_frame, [Para(f"{num:02d}", bullet=False, bold=True, color=WHITE)], 88, ctx, align=PP_ALIGN.CENTER, gap=0)
    _section_text(s, 5.0, r.SLIDE_W - 5.6, title, sub, all_titles, num, ctx)


def _section_text(s, x, w, title, sub, all_titles, num, ctx):
    th = ctx.theme
    paras = [Para(title, bullet=False, bold=True, color=th["primary"])]
    size, ok = fit_size(paras, w, 1.5, sizes=(40, 36, 32, 30, 28, 26, 24))
    tb = add_box(s, x, 2.0, w, 1.5, anchor=MSO_ANCHOR.BOTTOM)
    write_paras(tb.text_frame, paras, size, ctx, gap=0)
    if not ok:
        ctx.warnings.append(f"过渡页「{title}」的标题太长")
    rect(s, x, 3.65, 1.1, 0.07, th["accent"], name="zy-skip-secbar")
    y = 3.95
    if sub:
        sb = add_box(s, x, y, w, 0.7)
        write_paras(sb.text_frame, [Para(sub, bullet=False, color=MUTED)], 18, ctx, gap=0)
        y += 0.8
    if len(all_titles) > 1:
        rows = [Para(f"{i:02d}　{t}", bullet=False, bold=(i == num), color=th["primary"] if i == num else "9CA3AF")
                for i, t in enumerate(all_titles, 1)]
        h = min(7.0 - y, 0.42 * len(rows))
        size, _ = fit_size(rows, w, h, sizes=(15, 14, 13, 12, 11))
        lb = add_box(s, x, y, w, h, name="zy-skip-seclist")
        write_paras(lb.text_frame, rows, size, ctx, gap=0.25)


def _plain_ending(s, spec, ctx):
    th = ctx.theme
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = r.rgb(th["primary"])
    rect(s, r.SLIDE_W - 3.8, -1.6, 5.4, 5.4, r.blend(th["primary"], "FFFFFF", 0.08), shape=MSO_SHAPE.OVAL, name="zy-skip-deco1")
    title = spec["title"]
    paras = [Para(title, bullet=False, bold=True, color=WHITE)]
    size, _ = fit_size(paras, r.SLIDE_W - 2.4, 1.6, sizes=(44, 40, 36, 32, 28))
    tb = add_box(s, 1.2, 2.3, r.SLIDE_W - 2.4, 1.6, anchor=MSO_ANCHOR.MIDDLE)
    write_paras(tb.text_frame, paras, size, ctx, align=PP_ALIGN.CENTER, gap=0)
    rect(s, r.SLIDE_W / 2 - 0.5, 4.05, 1.0, 0.07, th["accent"], name="zy-skip-endbar")
    lines = pages.closing_paras(spec, ctx) or []
    tail = " · ".join(x for x in [ctx.footer] if x)
    if tail:
        lines.append(Para(tail, bullet=False, color=th["soft"], rel_size=-2))
    if lines:
        for p in lines:
            if p.color == TEXT:
                p.color = WHITE
        size, _ = fit_size(lines, r.SLIDE_W - 3, 2.4, sizes=(20, 18, 17, 16, 15, 14))
        ib = add_box(s, 1.5, 4.35, r.SLIDE_W - 3, 2.4, name="zy-skip-endinfo")
        write_paras(ib.text_frame, lines, size, ctx, align=PP_ALIGN.CENTER, gap=0.4)


# ---------- 总装 ----------

def cover_lines(spec, prof: Profile) -> list[str]:
    out = []
    if spec.get("subtitle"):
        out.append(str(spec["subtitle"]))
    who = "　　".join(x for x in [f"{spec.get('author_label', prof.author_label)}：{spec['author']}" if spec.get("author") else "",
                                f"{spec.get('advisor_label', prof.advisor_label)}：{spec['advisor']}" if spec.get("advisor") else ""] if x)
    if who:
        out.append(who)
    tail = " · ".join(str(x) for x in [spec.get("group", ""), spec.get("date", "")] if x)
    if tail:
        out.append(tail)
    return out


def check_slides(spec) -> list[dict]:
    slides = as_list(spec.get("slides"))
    if not slides:
        raise SpecError("内容文件里没有 slides")
    for i, sp in enumerate(slides, 2):
        if not isinstance(sp, dict) or sp.get("type") not in SLIDE_TYPES:
            got = sp.get("type") if isinstance(sp, dict) else sp
            hint = "（组会用的计划对照、下周计划这里没有，请改用 bullets、cards 或 timeline）" if got in ("plan_review", "next", "issues") else ""
            raise SpecError(f"第 {i} 页的 type 不对：{got!r}{hint}。可用：{'、'.join(SLIDE_TYPES)}")
    if slides[-1].get("type") != "ending" and spec.get("ending") is not False:
        slides = [*slides, {"type": "ending"}]
    return slides


def build(spec: dict, ctx, prof: Profile, template_path=None) -> Presentation:
    slides = check_slides(spec)
    conf = spec.get("template") if isinstance(spec.get("template"), dict) else {}
    prs, T = None, None
    if template_path is not None:
        prs = tpl.open_template(template_path)
        W, H = prs.slide_width / EMU, prs.slide_height / EMU
        r.configure(W, H)
        n_orig = len(prs.slides)
        T = {}
        slide_based = bool(conf.get("content") or conf.get("cover")) and any(
            isinstance(conf.get(k), (dict, int)) and (isinstance(conf.get(k), int) or conf[k].get("slide"))
            for k in ("content", "cover"))
        for role in ("content", "cover", "section", "ending"):
            if slide_based and role in ("section", "ending") and not conf.get(role):
                T[role] = None  # 样页型模板没指定过渡页、结束页：在内容页 / 封面的底版上画，不去乱找版式
                continue
            src = tpl.resolve(prs, conf.get(role), role)
            T[role] = prepare(prs, src, role, W, H, conf.get("body") if role == "content" else None) if src else None
        if T["content"] is None:
            raise SpecError("模板里找不到能当内容页的版式或样页，请在 template.content 里指定")
        if T["cover"] is None:
            T["cover"] = T["content"]
        if T["ending"] is None and not conf.get("ending"):
            T["ending"] = T["cover"]
        l, t, rt, b = T["content"].body
        r.set_body(l, rt - l, b)
        body_top = t
        ctx.manual.append("按学校模板生成：请对照模板确认校徽、页眉页脚没有被正文挡住；挡住了在 template.body 里调整内容区")
    else:
        r.configure(13.333, 7.5)
        r.set_body(0.7, 13.333 - 1.4, 6.8)
        prs = Presentation()
        prs.slide_width = r.Inches(r.SLIDE_W)
        prs.slide_height = r.Inches(r.SLIDE_H)
        body_top = None

    section_titles = [str(sp.get("title", "")) for sp in slides if sp.get("type") == "section"]
    total = len(slides) + 1

    # 封面
    if T:
        _template_cover(prs, T["cover"], spec, ctx, prof)
    else:
        r.cover(prs, {**spec, "label": spec.get("label") or prof.label, "author_label": spec.get("author_label", prof.author_label),
                      "advisor_label": spec.get("advisor_label", prof.advisor_label)}, ctx)
    _record_script(ctx, 1, "封面", spec.get("cover") if isinstance(spec.get("cover"), dict) else {})

    sec_no = 0
    for page, sp in enumerate(slides, 2):
        kind = sp["type"]
        title = str(sp.get("title") or prof.default_titles.get(kind, ""))
        sp = {**prof.slide_defaults.get(kind, {}), **sp, "title": title}
        sources: list[str] = []
        if kind == "toc" and not sp.get("items"):
            if not section_titles:
                raise SpecError(f"第 {page} 页（toc）没写 items，也没有 section 过渡页可以自动生成目录")
            sp["items"] = section_titles
        if kind == "section":
            sec_no += 1
            s = _section_page(prs, T, sp, sec_no, section_titles, page, ctx)
        elif kind == "ending":
            sp["title"] = str(sp.get("title") or prof.ending_title)
            s = _ending_page(prs, T, sp, spec, page, ctx, prof)
        else:
            if T:
                s, top = _template_content(prs, T["content"], title, body_top, page, ctx)
                top = r.key_box(s, sp.get("key"), top, page, ctx)
                if conf.get("page_number", not T["content"].has_num):
                    _page_number(s, page, total, ctx)
            else:
                s = prs.slides.add_slide(prs.slide_layouts[6])
                top = r.page_frame(s, title, page, total, ctx, sp.get("key"))
            CONTENT_TYPES[kind](s, sp, top, page, ctx, sources)
        if T and tpl._lum(T["content"].bg) < 0.45 and not (
                (kind == "section" and T["section"] is not None) or (kind == "ending" and T["ending"] is not None)):
            _fix_dark(s, T["content"].bg)
        r.notes(s, sp, sources)
        _record_script(ctx, page, sp["title"] or kind, sp)

    if T:
        tpl.remove_original_slides(prs, n_orig)
    lo, hi = prof.page_range
    minutes = spec.get("minutes")
    if minutes:
        try:
            minutes = float(minutes)
        except (TypeError, ValueError):
            raise SpecError("minutes 要写数字（规定的汇报分钟数）") from None
        lo, hi = max(6, int(minutes * 0.7)), int(minutes * 1.5) + 2
    if not lo <= total <= hi:
        ctx.warnings.append(f"一共 {total} 页（含封面、过渡页）。{prof.kind}" + (f"讲 {minutes:g} 分钟" if minutes else "")
                            + f"一般 {lo}～{hi} 页比较合适")
    return prs


def _page_number(s, page, total, ctx):
    y = min(r.BODY_BOTTOM + 0.12, 7.5 - 0.38)
    pn = add_box(s, r.MARGIN_X + r.BODY_W - 2, y, 2, 0.3, name="zy-skip-page", anchor=MSO_ANCHOR.MIDDLE)
    write_paras(pn.text_frame, [Para(f"{page} / {total}", bullet=False, color=MUTED)], 10, ctx, align=PP_ALIGN.RIGHT)


def _place(el, x: float, y: float, w: float, h: float):
    """写明形状的位置（占位符可能继承版式位置，没有 xfrm）。"""
    sp = el.find(qn("p:spPr"))
    xfrm = sp.find(qn("a:xfrm"))
    if xfrm is None:
        xfrm = etree.Element(qn("a:xfrm"))
        etree.SubElement(xfrm, qn("a:off"))
        etree.SubElement(xfrm, qn("a:ext"))
        sp.insert(0, xfrm)
    off, ext = xfrm.find(qn("a:off")), xfrm.find(qn("a:ext"))
    off.set("x", str(int(x * EMU)))
    off.set("y", str(int(y * EMU)))
    ext.set("cx", str(int(w * EMU)))
    ext.set("cy", str(int(h * EMU)))


def _tighten(el):
    """段前段后清零、单倍行距、去掉自动缩放；写在样例段落上，fill_text 会照它复制。"""
    body = _txbody(el)
    bp = body.find(qn("a:bodyPr"))
    for af in list(bp):
        if etree.QName(af).localname in ("normAutofit", "spAutoFit"):
            bp.remove(af)
    for p in body.findall(qn("a:p")):
        ppr = p.find(qn("a:pPr"))
        if ppr is None:
            ppr = etree.Element(qn("a:pPr"))
            p.insert(0, ppr)
        for tag in ("a:lnSpc", "a:spcBef", "a:spcAft"):
            for old in ppr.findall(qn(tag)):
                ppr.remove(old)
        for i, (tag, kind, val) in enumerate((("a:lnSpc", "a:spcPct", "100000"), ("a:spcBef", "a:spcPts", "0"), ("a:spcAft", "a:spcPts", "0"))):
            e = etree.Element(qn(tag))
            etree.SubElement(e, qn(kind), val=val)
            ppr.insert(i, e)


def _fill_or_box(s, copied, pg: Page, which: str, lines: list[str], start: float, ctx, fallback, color=None, widen=False, room=None):
    """往模板的标题 / 信息框里填字；模板没有这个框时在 fallback=(x, y, w, h, 字号, 对齐) 处新建文字框。"""
    sh = pg.title_sh if which == "title" else pg.info_sh
    if sh is not None:
        el = copied.get(sh.shape_id) if pg.src.slide is not None else _slide_ph(s, sh)
        if el is not None:
            x, y, w, h = _geom(sh)
            if room is not None:  # 让位：换到标题下面，行距收紧，模板的自动缩放不再适用
                y, h = room
                _place(el, x, y, w, h)
                _tighten(el)
            widened = False
            if pg.src.slide is not None:
                page_w = s.part.package.presentation_part.presentation.slide_width / EMU
                page_h = s.part.package.presentation_part.presentation.slide_height / EMU
                nw = page_w - 2.0 * r.SCALE
                nx = (page_w - nw) / 2
                blocked = any(dw * dh < page_w * page_h * 0.6 and dx < nx + nw and dx + dw > nx and dy < y + h and dy + dh > y
                              for dx, dy, dw, dh in pg.decos)  # 放宽后会压到校徽、二维码等装饰就不放宽
                if widen and w < page_w * 0.4 and not blocked:  # 只有结束页的窄标签框才放宽，内容页标题保持模板原位
                    w = nw
                    xfrm = el.find(qn('p:spPr') + '/' + qn('a:xfrm'))
                    if xfrm is not None:
                        xfrm.find(qn('a:off')).set('x', str(int((page_w - w) / 2 * EMU)))
                        xfrm.find(qn('a:ext')).set('cx', str(int(w * EMU)))
                    bp = el.find(qn('p:txBody') + '/' + qn('a:bodyPr'))
                    if bp is not None:
                        bp.set('wrap', 'square')
                    x, widened = (page_w - w) / 2, True
            top = y
            if which == 'title' and pg.src.slide is not None:
                for dx, dy, dw, dh in pg.decos:
                    if dh > 1.0 and dy < y + 0.2 and y + 0.3 < dy + dh < y + h - 0.8 and dx < x + w and dx + dw > x:
                        top = max(top, dy + dh)
            base = tpl.font_size_of(sh) or (_inherited_size(pg.src.layout, sh.placeholder_format.type) if sh.is_placeholder else 0)
            size = fill_text(el, lines, w, y + h - top, base or start, (base or start) * 0.6, color, ctx, what=f"「{lines[0][:14]}」", single=widen)
            if widened:
                for ppr in el.iter(qn('a:pPr')):
                    ppr.set('algn', 'ctr')
            return size, w, y + h - top
    x, y, w, h, size, align = fallback
    paras = [Para(t, bullet=False, bold=which == "title", color=color or (ctx.theme["primary"] if which == "title" else TEXT))
             for t in lines]
    fs, _ = fit_size(paras, w, h, sizes=tuple(round(size * k, 1) for k in (1, 0.9, 0.8, 0.7, 0.6)))
    tb = add_box(s, x, y, w, h, anchor=MSO_ANCHOR.MIDDLE if which == "title" else MSO_ANCHOR.TOP,
                 name=None if which == "title" else "zy-skip-coverinfo")
    write_paras(tb.text_frame, paras, fs, ctx, align=align, gap=0.3)


def _slide_ph(s, layout_ph):
    """版式型：新页面上与版式占位符对应的占位符。"""
    t = layout_ph.placeholder_format.type
    for p in s.placeholders:
        pt = p.placeholder_format.type
        if pt == t or (t in tpl.TITLE_TYPES and pt in tpl.TITLE_TYPES):
            return p._element
    return None


def _keep_ph(pg: Page):
    return tuple(tpl.TITLE_TYPES) + ((PP_PLACEHOLDER.SUBTITLE,) if pg.info_sh is not None else ())


def _below(pg: Page, default_y: float) -> tuple[float, float, float]:
    """标题框下方（设计单位）：x、y、宽。"""
    S = r.SCALE
    if pg.title_sh is not None:
        x, y, w, h = _geom(pg.title_sh)
        if w / S < r.SLIDE_W * 0.4:
            return 1.0, (y + h) / S + 0.2, r.SLIDE_W - 2.0
        return x / S, (y + h) / S + 0.2, w / S
    return 1.0, default_y, r.SLIDE_W - 2.0


def _info_room(pg: Page, title: str, got: tuple, info: list[str]) -> tuple[tuple | None, list[str]]:
    """标题折行后比框高时，信息框要让到标题下面。返回（新的上边和高度，信息行）；色块里放不下三行就并成两行。"""
    size, tw, th = got
    extra = _text_height([title], size, tw, 1.2) - th
    if extra <= 0.05:
        return None, info
    tx, ty, tww, thh = _geom(pg.title_sh)
    _, iy, _, ih = _geom(pg.info_sh)
    top = iy + extra
    floors = [dy + dh for dx, dy, dw, dh in pg.decos
              if dh > 0.8 and dx < tx + tww and dx + dw > tx and dy < ty + thh and dy + dh > ty]  # 标题所在的色块
    if not floors:
        return (top, ih), info
    height = min(floors) - top - 0.05
    if len(info) > 2 and len(info) * 12 / 72 * 1.2 + 0.1 > height:
        info = [info[0] + " · " + info[1]] + info[2:]
    return (top, height), info


def _template_cover(prs, pg: Page, spec, ctx, prof):
    s, copied = tpl.new_slide(prs, pg.src, keep_ph=_keep_ph(pg))
    title = str(spec.get("title") or prof.kind)
    got = _fill_or_box(s, copied, pg, "title", [title], 36, ctx, (1.0, 2.0, r.SLIDE_W - 2.0, 1.8, 36, PP_ALIGN.CENTER))
    info = cover_lines(spec, prof)
    label = spec.get("label") or prof.label
    if label and label != title and not any(str(label) in x for x in info):
        info.insert(0, str(label))
    if info:
        x, y, w = _below(pg, 4.2)
        room = None
        if got and pg.info_sh is not None and pg.title_sh is not None and pg.src.slide is not None:
            room, info = _info_room(pg, title, got, info)
        h = max(0.8, min(7.0 - y, 0.5 * len(info) + 0.4))
        _fill_or_box(s, copied, pg, "info", info, 18, ctx, (x, y, w, h, 18, PP_ALIGN.CENTER if pg.title_sh is None else _align_of(pg.title_sh)), room=room)
    r.notes(s, spec.get("cover", {}) if isinstance(spec.get("cover"), dict) else {}, [])


def _align_of(sh) -> int:
    if (sh.width or 0) / EMU < r.SLIDE_W * r.SCALE * 0.4:  # 窄标签框会被放宽并居中，下面的信息也居中
        return PP_ALIGN.CENTER
    for p in sh._element.iter(f"{{{NS_A}}}pPr"):
        a = p.get("algn")
        if a == "ctr":
            return PP_ALIGN.CENTER
        if a == "r":
            return PP_ALIGN.RIGHT
        if a:
            return PP_ALIGN.LEFT
    if sh.is_placeholder and sh.placeholder_format.type in (PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.SUBTITLE):
        return PP_ALIGN.CENTER
    return PP_ALIGN.LEFT


def _template_content(prs, pg: Page, title: str, body_top: float, page: int, ctx):
    s, copied = tpl.new_slide(prs, pg.src, keep_ph=tuple(tpl.TITLE_TYPES))
    if pg.title_sh is not None:
        _fill_or_box(s, copied, pg, "title", [title], 28, ctx, None)
    else:
        tb = add_box(s, r.MARGIN_X, max(0.3, body_top - 1.0), r.BODY_W, 0.8, anchor=MSO_ANCHOR.MIDDLE)
        size, _ = fit_size([Para(title, bullet=False)], r.BODY_W - 0.2, 0.8, sizes=(28, 26, 24, 22, 20))
        write_paras(tb.text_frame, [Para(title, bullet=False, bold=True, color=ctx.theme["primary"])], size, ctx, gap=0)
    if len(title) > 22:
        ctx.warnings.append(f"第 {page} 页标题偏长，建议 20 字以内")
    return s, body_top


def _blank_on_content(prs, pg: Page):
    """内容页的底版，不带标题框（样页上的标题框里还是样例文字）。"""
    s, copied = tpl.new_slide(prs, pg.src, keep_ph=())
    for sid in (pg.src.title_id, pg.src.info_id):
        el = copied.get(sid)
        if el is not None:
            el.getparent().remove(el)
    return s


# ---------- 深色底：画在底版上的字换成看得清的颜色 ----------

def _readable(color: str, bg: str, want: float = 4.0) -> str:
    if tpl.contrast(color, bg) >= want:
        return color
    for k in (0.3, 0.45, 0.6, 0.75, 0.9):
        c = r.blend(color, "FFFFFF", k)
        if tpl.contrast(c, bg) >= want:
            return c
    return "FFFFFF"


def _fix_dark_chart(chart, bg: str):
    root = chart._chartSpace
    for el in root.iter(f"{{{NS_A}}}srgbClr"):
        chain = [etree.QName(a).localname for a in el.iterancestors()]
        if "majorGridlines" in chain or "minorGridlines" in chain:
            el.set("val", r.blend(bg, "FFFFFF", 0.22))
        elif "dLbls" in chain or ("ser" in chain and "errBars" not in chain):
            continue  # 柱子和柱子上的白字不动
        else:
            el.set("val", _readable(el.get("val", "000000").upper(), bg))


def _fix_dark(slide, bg: str):
    """深色底的模板：直接落在底色上的文字调亮；压在卡片、色块上的不动。"""
    fills = []
    for sh in slide.shapes:
        x, y, w, h = _geom(sh)
        if getattr(sh, "has_chart", False) and sh.has_chart:
            _fix_dark_chart(sh.chart, bg)
            continue
        if sh.shape_type == 13 or getattr(sh, "has_table", False) and sh.has_table:
            continue
        sp = sh._element.find(qn("p:spPr"))
        if sp is not None and sp.find(qn("a:solidFill")) is not None:
            fills.append((x, y, x + w, y + h))
            continue
        body = _txbody(sh._element)
        if body is None:
            continue
        cx, cy = x + w / 2, y + h / 2
        if any(a <= cx <= c and b <= cy <= d for a, b, c, d in fills):
            continue
        for el in body.iter(f"{{{NS_A}}}srgbClr"):
            c = el.get("val", "000000").upper()
            el.set("val", _readable(c, bg, 7.0 if tpl._lum(c) < 0.3 else 4.0))  # 正文（原来是深色字）要更亮


def _section_page(prs, T, sp, num, titles, page, ctx):
    title, sub = sp["title"], str(sp.get("subtitle", ""))
    if T and T["section"] is not None:
        pg = T["section"]
        s, copied = tpl.new_slide(prs, pg.src, keep_ph=_keep_ph(pg))
        _fill_or_box(s, copied, pg, "title", [title], 36, ctx, (1.0, 2.6, r.SLIDE_W - 2.0, 1.4, 36, PP_ALIGN.CENTER))
        if sub and pg.info_sh is not None:
            _fill_or_box(s, copied, pg, "info", [sub], 18, ctx, None)
        return s
    if T:  # 模板没有过渡页：在内容页的底版上画
        s = _blank_on_content(prs, T["content"])
        x = r.MARGIN_X + 0.2
        nb = add_box(s, x, 1.9, 2.6, 1.6, name="zy-skip-secnum", anchor=MSO_ANCHOR.BOTTOM)
        write_paras(nb.text_frame, [Para(f"{num:02d}", bullet=False, bold=True, color=ctx.theme["accent"])], 72, ctx, gap=0)
        _section_text(s, x + 2.8, r.BODY_W - 3.2, title, sub, titles, num, ctx)
        return s
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _plain_section(s, num, title, sub, titles, ctx)
    return s


def _ending_page(prs, T, sp, spec, page, ctx, prof):
    if T and T["ending"] is not None:
        pg = T["ending"]
        s, copied = tpl.new_slide(prs, pg.src, keep_ph=_keep_ph(pg))
        _fill_or_box(s, copied, pg, "title", [sp["title"]], 36, ctx, (1.0, 2.4, r.SLIDE_W - 2.0, 1.5, 36, PP_ALIGN.CENTER), widen=True)
        lines = [p.text for p in pages.closing_paras(sp, ctx)]
        who = cover_lines({k: spec.get(k) for k in ("author", "advisor", "date", "author_label", "advisor_label") if spec.get(k)}, prof)
        lines += who
        if lines:
            x, y, w = _below(pg, 4.3)
            _fill_or_box(s, copied, pg, "info", lines, 18, ctx,
                         (x, y, w, max(0.8, min(7.0 - y, 0.5 * len(lines) + 0.4)), 18,
                          PP_ALIGN.CENTER if pg.title_sh is None else _align_of(pg.title_sh)))
        return s
    if T:
        s = _blank_on_content(prs, T["content"])
        paras = [Para(sp["title"], bullet=False, bold=True, color=ctx.theme["primary"])]
        size, _ = fit_size(paras, r.BODY_W, 1.4, sizes=(40, 36, 32, 28))
        tb = add_box(s, r.MARGIN_X, 2.3, r.BODY_W, 1.4, anchor=MSO_ANCHOR.MIDDLE)
        write_paras(tb.text_frame, paras, size, ctx, align=PP_ALIGN.CENTER, gap=0)
        lines = pages.closing_paras(sp, ctx)
        if lines:
            size, _ = fit_size(lines, r.BODY_W - 1, 2.4, sizes=(20, 18, 16, 14))
            ib = add_box(s, r.MARGIN_X + 0.5, 4.0, r.BODY_W - 1, 2.4)
            write_paras(ib.text_frame, lines, size, ctx, align=PP_ALIGN.CENTER, gap=0.4)
        return s
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _plain_ending(s, sp, ctx)
    return s
