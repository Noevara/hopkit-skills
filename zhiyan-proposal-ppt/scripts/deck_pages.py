"""开题、答辩 PPT 专用的页面类型：目录、过渡页、卡片、技术路线、进度甘特图、引文史料、公式、参考文献、结束页。

各技能共用。源文件在 _shared/deck_pages.py，打包时复制进技能的 scripts/，不要在技能里单独改。
图形都是 PowerPoint 原生形状，可以直接改字、改颜色；公式是图片（图片说明里留了 LaTeX 原文）。
"""

from __future__ import annotations

import datetime as dt
import re

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

import deck_render as r
from deck_render import MUTED, TEXT, WHITE, Para, SpecError, add_box, as_list, fit_size, rect, write_paras


def _src(item, sources):
    if isinstance(item, dict):
        sources.extend(str(x) for x in as_list(item.get("source")))


def _txt(item, *keys) -> str:
    if isinstance(item, str):
        return item
    for k in keys:
        if item.get(k):
            return str(item[k])
    return ""


# ---------- 目录 ----------

def toc_slide(s, spec, top, page, ctx, sources):
    items = as_list(spec.get("items"))
    if not items:
        raise SpecError(f"第 {page} 页（toc）没有 items")
    if len(items) > 8:
        ctx.warnings.append(f"第 {page} 页目录有 {len(items)} 项，建议合并到 6 项以内")
    cols = 2 if len(items) > 4 else 1
    rows = (len(items) + cols - 1) // cols
    avail = r.BODY_BOTTOM - top
    h = min(0.95, (avail - 0.2 * (rows - 1)) / rows)
    w = (r.BODY_W - 0.5 * (cols - 1)) / cols
    block = rows * h + 0.2 * (rows - 1)
    y0 = top + max(0, (avail - block) / 2) * 0.6
    for i, it in enumerate(items):
        x = r.MARGIN_X + (i // rows if cols == 2 else 0) * (w + 0.5)
        y = y0 + (i % rows) * (h + 0.2)
        num = rect(s, x, y + (h - 0.62) / 2, 0.62, 0.62, ctx.theme["primary"], shape=MSO_SHAPE.OVAL, name="zy-skip-num")
        tf = num.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = tf.margin_right = 0
        write_paras(tf, [Para(str(i + 1), bullet=False, bold=True, color=WHITE)], 18, ctx, align=PP_ALIGN.CENTER)
        text = _txt(it, "title", "text")
        paras = [Para(text, bullet=False, bold=True, color=TEXT)]
        size, ok = fit_size(paras, w - 0.9, h, sizes=(22, 20, 18, 17, 16, 15, 14))
        tb = add_box(s, x + 0.82, y, w - 0.82, h, anchor=MSO_ANCHOR.MIDDLE)
        write_paras(tb.text_frame, paras, size, ctx, gap=0)
        if not ok:
            ctx.warnings.append(f"第 {page} 页目录第 {i + 1} 项太长")


# ---------- 卡片：研究内容、创新点、理论框架、成果清单 ----------

def cards_slide(s, spec, top, page, ctx, sources):
    items = as_list(spec.get("items"))
    if not items:
        raise SpecError(f"第 {page} 页（cards）没有 items")
    n = len(items)
    if n > 6:
        ctx.warnings.append(f"第 {page} 页有 {n} 张卡片，建议拆页或合并到 4 张以内")
    across = n if n <= 3 else (2 if n == 4 else 3)
    down = (n + across - 1) // across
    gap = 0.28
    w = (r.BODY_W - gap * (across - 1)) / across
    h = (r.BODY_BOTTOM - top - gap * (down - 1)) / down
    numbered = spec.get("numbered", True)
    for i, it in enumerate(items):
        if isinstance(it, str):
            it = {"text": it}
        _src(it, sources)
        x = r.MARGIN_X + (i % across) * (w + gap)
        y = top + (i // across) * (h + gap)
        rect(s, x, y, w, h, ctx.theme["tint"], name="zy-skip-card")
        rect(s, x, y, w, 0.07, ctx.theme["accent"], name="zy-skip-cardbar")
        paras = []
        if it.get("title"):
            head = f"{i + 1}　{it['title']}" if numbered else str(it["title"])
            paras.append(Para(head, bullet=False, bold=True, color=ctx.theme["primary"], rel_size=1))
        if it.get("text"):
            paras.append(Para(str(it["text"]), bullet=False))
        for sub in as_list(it.get("points")):
            paras.append(Para(str(sub), level=1, color="4B5563"))
        size, ok = fit_size(paras, w - 0.5, h - 0.4, sizes=(18, 17, 16, 15, 14, 13, 12))
        tb = add_box(s, x + 0.2, y + 0.2, w - 0.4, h - 0.3)
        write_paras(tb.text_frame, paras, size, ctx, gap=0.35)
        if not ok:
            ctx.warnings.append(f"第 {page} 页第 {i + 1} 张卡片文字太多，建议一两句话")


# ---------- 技术路线 / 研究流程（原生形状） ----------

def flow_slide(s, spec, top, page, ctx, sources):
    stages = as_list(spec.get("stages"))
    if len(stages) < 2:
        raise SpecError(f"第 {page} 页（flow）至少要 2 个 stages。复杂的路线图请用 image 页放图")
    n = len(stages)
    if n > 6:
        ctx.warnings.append(f"第 {page} 页有 {n} 个阶段，放不下时建议合并，或用技术路线图技能画好后用 image 页放进来")
    arrow = 0.34
    w = (r.BODY_W - arrow * (n - 1)) / n
    total_h = r.BODY_BOTTOM - top
    foot = spec.get("output")
    if foot:
        total_h -= 0.72
    head_h = 0.8
    palette = [ctx.theme["primary"], r.blend(ctx.theme["primary"], "FFFFFF", 0.14)]
    for i, st in enumerate(stages):
        if isinstance(st, str):
            st = {"title": st}
        _src(st, sources)
        x = r.MARGIN_X + i * (w + arrow)
        hd = rect(s, x, top, w, head_h, palette[i % 2])
        tf = hd.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = tf.margin_right = r.Inches(0.06)
        title = str(st.get("title", ""))
        tparas = [Para(title, bullet=False, bold=True, color=WHITE)]
        ts, ok = fit_size(tparas, w - 0.2, head_h - 0.05, sizes=(17, 16, 15, 14, 13, 12))
        write_paras(tf, tparas, ts, ctx, align=PP_ALIGN.CENTER, gap=0)
        if not ok:
            ctx.warnings.append(f"第 {page} 页第 {i + 1} 个阶段的标题太长")
        rect(s, x, top + head_h, w, total_h - head_h, ctx.theme["tint"], name="zy-skip-flowbody")
        paras = [Para(str(t), bullet=len(as_list(st.get("items"))) > 1) for t in as_list(st.get("items"))]
        if paras:
            size, ok = fit_size(paras, w - 0.28, total_h - head_h - 0.25, sizes=(15, 14, 13, 12, 11))
            tb = add_box(s, x + 0.08, top + head_h + 0.1, w - 0.16, total_h - head_h - 0.15)
            write_paras(tb.text_frame, paras, size, ctx, gap=0.3)
            if not ok:
                ctx.warnings.append(f"第 {page} 页第 {i + 1} 个阶段文字太多")
        if i < n - 1:
            rect(s, x + w + 0.05, top + head_h / 2 - 0.13, arrow - 0.1, 0.26, ctx.theme["accent"],
                 shape=MSO_SHAPE.RIGHT_ARROW, name="zy-skip-arrow")
    if foot:
        y = top + total_h + 0.14
        box = rect(s, r.MARGIN_X, y, r.BODY_W, 0.58, r.blend(ctx.theme["accent"], "FFFFFF", 0.82))
        tf = box.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        paras = [Para(str(foot), bullet=False, bold=True, color=TEXT)]
        size, _ = fit_size(paras, r.BODY_W - 0.4, 0.54, sizes=(15, 14, 13, 12))
        write_paras(tf, paras, size, ctx, align=PP_ALIGN.CENTER, gap=0)


# ---------- 进度安排（甘特图） ----------

_YM = re.compile(r"(\d{4})\s*[-./年]\s*(\d{1,2})")


def _ym(v) -> int | None:
    m = _YM.search(str(v or ""))
    if not m or not 1 <= int(m[2]) <= 12:
        return None
    return int(m[1]) * 12 + int(m[2]) - 1


def timeline_slide(s, spec, top, page, ctx, sources):
    items = as_list(spec.get("items"))
    if not items:
        raise SpecError(f"第 {page} 页（timeline）没有 items")
    spans = []
    for it in items:
        if not isinstance(it, dict) or not it.get("task"):
            raise SpecError(f'第 {page} 页的进度要写成 {{"task": ..., "start": "2026-09", "end": "2026-12", "output": ...}}')
        a, b = _ym(it.get("start")), _ym(it.get("end"))
        if a is None or b is None:
            raise SpecError(f"第 {page} 页「{it['task']}」的 start、end 要写成 2026-09 这样的年月")
        if b < a:
            raise SpecError(f"第 {page} 页「{it['task']}」的结束时间早于开始时间")
        spans.append((a, b))
        _src(it, sources)
    lo, hi = min(a for a, _ in spans), max(b for _, b in spans)
    months = hi - lo + 1
    step = 1 if months <= 12 else (3 if months <= 36 else 6)
    label_w = min(3.7, r.BODY_W * 0.32)
    out_w = min(2.8, r.BODY_W * 0.24) if any(it.get("output") for it in items) else 0
    grid_x = r.MARGIN_X + label_w
    grid_w = r.BODY_W - label_w - out_w
    head_h = 0.42
    n = len(items)
    row_h = min(0.72, (r.BODY_BOTTOM - top - head_h) / n)
    if row_h < 0.36:
        ctx.warnings.append(f"第 {page} 页进度有 {n} 行，太挤，建议合并到 8 行以内")
    per = grid_w / months
    rect(s, r.MARGIN_X, top, r.BODY_W, head_h, ctx.theme["primary"], name="zy-skip-ganttbar")
    heads = [(r.MARGIN_X, label_w, "任务")]
    if out_w:
        heads.append((grid_x + grid_w, out_w, "产出"))
    for x, w, t in heads:
        tb = add_box(s, x + 0.05, top, w - 0.1, head_h, name="zy-skip-gantthead", anchor=MSO_ANCHOR.MIDDLE)
        write_paras(tb.text_frame, [Para(t, bullet=False, bold=True, color=WHITE)], 13, ctx, gap=0)
    m = lo
    while m <= hi:
        cw = per * min(step, hi - m + 1)
        if cw < 0.5 and m != lo:
            break  # 最后一段不满一个刻度，标签放不下就不标
        label =f"{m // 12}.{m % 12 + 1:02d}" if (m == lo or m % 12 == 0 or step > 1) else f"{m % 12 + 1}月"
        size = 10.5 if cw >= 0.52 else 9
        tb = add_box(s, grid_x + (m - lo) * per, top, cw, head_h, name="zy-skip-ganttmonth", anchor=MSO_ANCHOR.MIDDLE, margin=0)
        write_paras(tb.text_frame, [Para(label, bullet=False, color=WHITE)], size, ctx, align=PP_ALIGN.CENTER, gap=0)
        m += step
    for i, (it, (a, b)) in enumerate(zip(items, spans)):
        y = top + head_h + i * row_h
        if i % 2:
            rect(s, r.MARGIN_X, y, r.BODY_W, row_h, r.ZEBRA, name="zy-skip-ganttrow")
        paras = [Para(str(it["task"]), bullet=False)]
        size, ok = fit_size(paras, label_w - 0.15, row_h - 0.02, sizes=(14, 13, 12, 11))
        tb = add_box(s, r.MARGIN_X + 0.05, y, label_w - 0.1, row_h, anchor=MSO_ANCHOR.MIDDLE)
        write_paras(tb.text_frame, paras, size, ctx, gap=0)
        if not ok:
            ctx.warnings.append(f"第 {page} 页「{it['task']}」太长")
        bar_h = min(0.3, row_h * 0.5)
        color = ctx.theme["accent"] if it.get("milestone") else ctx.theme["primary"]
        rect(s, grid_x + (a - lo) * per + 0.02, y + (row_h - bar_h) / 2, (b - a + 1) * per - 0.04, bar_h, color,
             shape=MSO_SHAPE.ROUNDED_RECTANGLE, name="zy-skip-ganttspan")
        if out_w and it.get("output"):
            paras = [Para(str(it["output"]), bullet=False, color="4B5563")]
            size, ok = fit_size(paras, out_w - 0.15, row_h - 0.02, sizes=(12, 11, 10))
            tb = add_box(s, grid_x + grid_w + 0.05, y, out_w - 0.1, row_h, anchor=MSO_ANCHOR.MIDDLE)
            write_paras(tb.text_frame, paras, size, ctx, gap=0)
            if not ok:
                ctx.warnings.append(f"第 {page} 页「{it['task']}」的产出写得太长")
    today = dt.date.today().year * 12 + dt.date.today().month - 1
    if spec.get("future_only") and lo < today:
        ctx.manual.append(f"第 {page} 页进度从 {lo // 12}.{lo % 12 + 1:02d} 开始，早于今天，请确认时间写对了")
    ctx.manual.append(f"第 {page} 页的时间安排是计划，请确认和学校的开题、中期、送审、答辩节点对得上")


# ---------- 引文 / 史料 ----------

def quote_slide(s, spec, top, page, ctx, sources):
    quotes = as_list(spec.get("quotes"))
    if not quotes:
        raise SpecError(f"第 {page} 页（quote）没有 quotes")
    if len(quotes) > 3:
        ctx.warnings.append(f"第 {page} 页引文有 {len(quotes)} 段，投影上读不过来，建议每页 1～2 段")
    avail = r.BODY_BOTTOM - top
    gap = 0.22
    h = (avail - gap * (len(quotes) - 1)) / len(quotes)
    total = sum(len(str(q.get("text", "")) + str(q.get("note", ""))) for q in quotes if isinstance(q, dict))
    if total < 160 * len(quotes):
        h = min(h, 3.0)  # 短引文不必铺满整页
    y0 = top + max(0.0, (avail - h * len(quotes) - gap * (len(quotes) - 1)) / 2) * 0.7
    for i, q in enumerate(quotes):
        if not isinstance(q, dict) or not q.get("text"):
            raise SpecError(f'第 {page} 页的引文要写成 {{"text": 原文, "from": 出处, "note": 解读, "source": 材料文件}}')
        _src(q, sources)
        ctx.quote_items.append({"page": page, "text": str(q["text"]), "from": str(q.get("from", ""))})
        y = y0 + i * (h + gap)
        rect(s, r.MARGIN_X, y, 0.07, h, ctx.theme["accent"], name="zy-skip-quotebar")
        rect(s, r.MARGIN_X + 0.07, y, r.BODY_W - 0.07, h, ctx.theme["tint"], name="zy-skip-quotebg")
        paras = [Para(f"「{q['text']}」", bullet=False)]
        if q.get("from"):
            paras.append(Para(f"—— {q['from']}", bullet=False, color=MUTED, rel_size=-3))
        if q.get("note"):
            paras.append(Para(str(q["note"]), bullet=False, bold=True, color=ctx.theme["primary"], rel_size=-1))
        size, ok = fit_size(paras, r.BODY_W - 0.65, h - 0.2, sizes=(20, 19, 18, 17, 16, 15, 14, 13))
        tb = add_box(s, r.MARGIN_X + 0.3, y + 0.08, r.BODY_W - 0.5, h - 0.14, anchor=MSO_ANCHOR.MIDDLE)
        write_paras(tb.text_frame, paras, size, ctx, gap=0.35)
        if not ok:
            ctx.warnings.append(f"第 {page} 页第 {i + 1} 段引文太长，建议摘关键句，用「……」省略")


# ---------- 公式 / 定理 ----------

def _transparent(path):
    """公式图默认白底，放在浅色卡片上会露出白框：按深浅换成透明底（字色不变）。"""
    from PIL import Image

    out = path.with_name(path.stem + "_t.png")
    if not out.exists():
        with Image.open(path) as im:
            rgb = im.convert("RGB")
        ink = min(rgb.getdata(), key=sum)
        lo = sum(ink) / 3
        alpha = rgb.convert("L").point(lambda v: 0 if v >= 255 else int(round(255 * (255 - v) / max(255 - lo, 1))))
        result = Image.new("RGBA", rgb.size, (*ink, 0))
        result.putalpha(alpha)
        result.save(out)
    return out


def formula_slide(s, spec, top, page, ctx, sources):
    import tch_math as tm

    items = as_list(spec.get("formulas"))
    if not items:
        raise SpecError(f"第 {page} 页（formula）没有 formulas")
    if ctx.formulas is None:
        ctx.formulas = tm.Renderer(ctx.out_dir / ".公式缓存")
    avail = r.BODY_BOTTOM - top
    gap = 0.18
    h = (avail - gap * (len(items) - 1)) / len(items)
    for i, it in enumerate(items):
        if isinstance(it, str):
            it = {"latex": it}
        if not it.get("latex"):
            raise SpecError(f'第 {page} 页的公式要写成 {{"latex": "E = mc^2", "label": "式 (3-1)", "note": "说明"}}')
        _src(it, sources)
        y = top + i * (h + gap)
        rect(s, r.MARGIN_X, y, r.BODY_W, h, ctx.theme["tint"], name="zy-skip-formulabg")
        latex = str(it["latex"]).strip().strip("$")
        note = it.get("note")
        label_w = 1.5 if it.get("label") else 0
        form_h = h * (0.62 if note else 0.9)
        try:
            img = ctx.formulas.render(latex, 30, "111827")
        except tm.FormulaError as e:
            raise SpecError(f"第 {page} 页第 {i + 1} 个公式：{e}") from None
        max_w = r.BODY_W - label_w - 0.5
        scale = min(max_w / img.w_in, form_h / img.h_in, 1.0)
        pw, ph = img.w_in * scale, img.h_in * scale
        px = r.MARGIN_X + (r.BODY_W - label_w - pw) / 2
        py = y + (form_h - ph) / 2 + (h * 0.04 if note else h * 0.05)
        pic = s.shapes.add_picture(str(_transparent(img.path)), r.Inches(px), r.Inches(py), r.Inches(pw), r.Inches(ph))
        pic.name = f"公式 {i + 1}"
        pic._element.nvPicPr.cNvPr.set("descr", f"LaTeX: {latex}")
        if scale < 0.55:
            ctx.warnings.append(f"第 {page} 页第 {i + 1} 个公式太长，缩得很小，建议拆成两行或单独一页")
        ctx.manual.append(f"第 {page} 页的公式是图片，请核对符号和论文一致（公式里的数字不进数字核对）")
        if it.get("label"):
            tb = add_box(s, r.MARGIN_X + r.BODY_W - label_w - 0.1, y, label_w, form_h, anchor=MSO_ANCHOR.MIDDLE, name="zy-skip-formulalabel")
            write_paras(tb.text_frame, [Para(str(it["label"]), bullet=False, color=MUTED)], 14, ctx, align=PP_ALIGN.RIGHT, gap=0)
        if note:
            paras = [Para(str(note), bullet=False)]
            nh = h - form_h - 0.06
            size, ok = fit_size(paras, r.BODY_W - 0.7, nh, sizes=(16, 15, 14, 13, 12))
            tb = add_box(s, r.MARGIN_X + 0.3, y + form_h + 0.02, r.BODY_W - 0.6, nh, anchor=MSO_ANCHOR.MIDDLE)
            write_paras(tb.text_frame, paras, size, ctx, align=PP_ALIGN.CENTER, gap=0)
            if not ok:
                ctx.warnings.append(f"第 {page} 页第 {i + 1} 个公式的说明太长")


# ---------- 参考文献 ----------

def references_slide(s, spec, top, page, ctx, sources):
    items = as_list(spec.get("items"))
    if not items:
        raise SpecError(f"第 {page} 页（references）没有 items")
    paras = []
    for i, it in enumerate(items, 1):
        text = _txt(it, "text")
        _src(it, sources)
        ctx.ref_items.append({"page": page, "text": text})
        shown = text if re.match(r"\s*[\[［(（]?\d+[\]］)）.、]", text) else f"[{i}] {text}"
        paras.append(Para(shown, bullet=False))
    h = r.BODY_BOTTOM - top
    size, ok = fit_size(paras, r.BODY_W, h, sizes=(15, 14, 13, 12, 11, 10))
    tb = add_box(s, r.MARGIN_X, top, r.BODY_W, h)
    write_paras(tb.text_frame, paras, size, ctx, gap=0.3)
    if not ok:
        ctx.warnings.append(f"第 {page} 页参考文献太多，放不下。答辩和开题 PPT 只列最关键的几篇就够")


# ---------- 致谢 / 结束页的正文（模板和默认版式共用） ----------

def closing_paras(spec, ctx) -> list[Para]:
    out = []
    for t in as_list(spec.get("points")):
        out.append(Para(str(t), bullet=False))
    return out


RENDERERS = {
    "toc": toc_slide,
    "cards": cards_slide,
    "flow": flow_slide,
    "timeline": timeline_slide,
    "quote": quote_slide,
    "formula": formula_slide,
    "references": references_slide,
}
