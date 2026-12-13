"""组织架构图和思维导图：读缩进文字 / Markdown / Excel，排版，出 PNG、可编辑 PPTX、XMind。"""
from __future__ import annotations

import json
import re
import uuid
import zipfile
from xml.sax.saxutils import escape

from PIL import Image, ImageDraw

import draw_util as U
import hk_route as hk

S = 2


class Node:
    def __init__(self, text, line=0):
        parts = [x.strip() for x in re.split(r"\s*[|｜]\s*", text.strip())]
        self.title = parts[0]
        self.subs = [p for p in parts[1:] if p]
        self.kids = []
        self.line = line
        self.depth = 0

    def walk(self):
        yield self
        for k in self.kids:
            yield from k.walk()


BULLET = re.compile(r"^(?:[-*+•·]|\d{1,3}[.、)）])\s+")


def parse_text(t, title=None):
    root = Node("（根）")
    stack = [(("h", 0), root)]
    for no, raw in enumerate(t.splitlines(), 1):
        if not raw.strip() or raw.strip().startswith("//"):
            continue
        s = raw.replace("\t", "    ")
        ind = len(s) - len(s.lstrip(" "))
        s = s.strip()
        m = re.match(r"^(#{1,6})\s+(.*)$", s)
        if m:
            h = len(m[1])
            while stack[-1][0][0] == "b" or stack[-1][0][1] >= h:
                stack.pop()
            n = Node(m[2], no)
            stack[-1][1].kids.append(n)
            stack.append((("h", h), n))
            continue
        s = BULLET.sub("", s)
        if not s:
            continue
        while stack[-1][0][0] == "b" and stack[-1][0][1] >= ind:
            stack.pop()
        n = Node(s, no)
        stack[-1][1].kids.append(n)
        stack.append((("b", ind), n))
    return finish_root(root, title)


def finish_root(root, title):
    if not root.kids:
        raise hk.UserError("没读到内容：一行一个，用缩进（空格或 Tab）表示上下级，第一行是最上面的（公司名或中心主题）")
    if len(root.kids) == 1 and not title:
        r = root.kids[0]
    else:
        if not title:
            names = "、".join(k.title for k in root.kids[:4])
            raise hk.UserError(f"最上面有 {len(root.kids)} 个（{names}…），要只有一个：把它们往里缩一格放到公司名 / 中心主题下面，"
                               "或者加 --title 指定一个")
        r = root if len(root.kids) > 1 else root.kids[0]
        if r is root:
            r.title, r.subs = title, []
        else:
            r.title = title
    for n in r.walk():
        for k in n.kids:
            k.depth = n.depth + 1
    return r


def read_org_book(f):
    rows = hk_rows(f)
    head = [str(h).strip() for h in rows[0]]
    used = set()

    def idx(*names):
        for exact in (True, False):
            for i, h in enumerate(head):
                if i not in used and any((n == h) if exact else (n in h) for n in names):
                    used.add(i)
                    return i
        return None
    i_par = idx("上级", "上级部门", "汇报对象", "隶属")
    i_key = idx("部门", "岗位", "职位", "名称", "姓名", "单位")
    if i_key is None or i_par is None:
        raise hk.UserError("表头要有「部门」（或 岗位、名称、姓名）和「上级」两列；其他列（负责人、人数）会写在框里")
    extra = [i for i, h in enumerate(head) if i not in used and h]
    nodes, order = {}, []
    for k, r in enumerate(rows[1:], 2):
        r = list(r) + [""] * (len(head) - len(r))
        key = str(r[i_key]).strip()
        if not key:
            continue
        if key in nodes:
            raise hk.UserError(f"第 {k} 行「{key}」重名了，上级对不上；重名的写成「销售部（华东）」这样区分开")
        n = Node(" | ".join([key] + [str(r[i]).strip() for i in extra if str(r[i]).strip()]), k)
        n.title = key
        nodes[key] = n
        order.append((n, str(r[i_par]).strip()))
    roots = []
    for n, p in order:
        if not p:
            roots.append(n)
        elif p not in nodes:
            raise hk.UserError(f"第 {n.line} 行「{n.title}」的上级「{p}」在表里找不到（名字要和「{head[i_key]}」列一模一样）")
        else:
            nodes[p].kids.append(n)
    for n, _ in order:
        seen, cur = set(), n
        while True:
            par = next((p for p, kids in ((x, x.kids) for x in nodes.values()) if cur in kids), None)
            if par is None:
                break
            if par in seen or par is n:
                raise hk.UserError(f"「{n.title}」的上级绕成了一圈，查一下「上级」列")
            seen.add(par)
            cur = par
    top = Node("（根）")
    top.kids = roots
    return top


def hk_rows(f):
    if f.suffix.lower() in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook
        ws = load_workbook(f, read_only=True, data_only=True).worksheets[0]
        rows = [["" if v is None else v for v in r] for r in ws.iter_rows(values_only=True)]
    else:
        import csv
        import io
        rows = list(csv.reader(io.StringIO(hk.read_text(f))))
    rows = [r for r in rows if any(str(x).strip() for x in r)]
    if len(rows) < 2:
        raise hk.UserError("表里没内容：第一行表头，下面一行一个")
    return rows


def load_tree(src, title=None, org=False):
    f = hk.need_file(src, ".txt", ".md", ".docx", ".csv", ".xlsx", ".xlsm")
    if f.suffix.lower() in (".csv", ".xlsx", ".xlsm"):
        if not org:
            raise hk.UserError("思维导图用文字（缩进或 Markdown 标题）写，不用表格")
        return finish_root(read_org_book(f), title)
    return parse_text(hk.read_text(f), title)


# ---------- 组织架构图 ----------

def org_check(root):
    out = []
    names = {}
    nodes = list(root.walk())
    for n in nodes:
        names.setdefault(n.title, []).append(n)
        if len(n.kids) > 12:
            out.append(("提醒", f"「{n.title}」下面直接有 {len(n.kids)} 个", "图会很宽；可以分几个组，或者用默认的竖排（不加 --wide）"))
        if len(n.title) > 20:
            out.append(("提醒", f"「{n.title[:12]}…」名字太长", "框里会折成几行，长说明放到 | 后面"))
    for k, v in names.items():
        if len(v) > 1 and not v[0].kids and all(not x.kids for x in v):
            continue
        if len(v) > 1:
            out.append(("提醒", f"「{k}」出现了 {len(v)} 次", "是不是同一个部门写了两遍"))
    depth = max(n.depth for n in nodes)
    if depth >= 6:
        out.append(("提醒", f"有 {depth + 1} 层", "层级太多看不清，考虑拆成总图和部门图"))
    return out


def org_layout(root, color, wide=False):
    dark, mid, light = color
    ft, fs = U.F("bold", 22 * S), U.F("sans", 17 * S)
    pad = 16 * S
    for n in root.walk():
        n.stack = (not wide) and n.depth >= 1 and n.kids and all(not k.kids for k in n.kids)
    stacked = {k for n in root.walk() if n.stack for k in n.kids}
    allw = [max([ft.getlength(n.title)] + [fs.getlength(x) for x in n.subs]) + (34 * S if n in stacked else 0)
            for n in root.walk()]
    bw = max(150 * S, min(300 * S, max(allw) + 2 * pad))
    for n in root.walk():
        n.w = bw
    for n in root.walk():
        if n.stack:
            for k in n.kids:
                k.w = bw - 34 * S
    for n in root.walk():
        n.tl = U.wrap(ft, n.title, n.w - 2 * pad)
        n.sl = [y for x in n.subs for y in U.wrap(fs, x, n.w - 2 * pad)]
        n.h = pad * 1.4 + len(n.tl) * 22 * S * 1.35 + len(n.sl) * 17 * S * 1.45
    rowh = {}
    for n in root.walk():
        if n not in stacked:
            rowh[n.depth] = max(rowh.get(n.depth, 0), n.h)
    for n in root.walk():
        if n not in stacked:
            n.h = rowh[n.depth]
    gap, vgap = 26 * S, 56 * S

    def measure(n):
        if not n.kids or n.stack:
            n.sw = n.w
            return
        for k in n.kids:
            measure(k)
        n.sw = max(n.w, sum(k.sw for k in n.kids) + gap * (len(n.kids) - 1))
    measure(root)
    m = 50 * S
    rowtop = {0: m}
    for d in sorted(rowh):
        rowtop[d + 1] = rowtop[d] + rowh[d] + vgap

    def place(n, left):
        n.x = left + n.sw / 2
        n.y = rowtop[n.depth]
        if n.stack:
            ky = n.y + n.h + 22 * S
            for k in n.kids:
                k.x = n.x - n.w / 2 + 34 * S + k.w / 2
                k.y = ky
                ky += k.h + 14 * S
            return
        if not n.kids:
            return
        tot = sum(k.sw for k in n.kids) + gap * (len(n.kids) - 1)
        cx = left + (n.sw - tot) / 2
        for k in n.kids:
            place(k, cx)
            cx += k.sw + gap
    place(root, m)
    W = int(root.sw + 2 * m)
    H = int(max(n.y + n.h for n in root.walk()) + m)
    lines = []
    for n in root.walk():
        if not n.kids:
            continue
        if n.stack:
            sx = n.x - n.w / 2 + 17 * S
            lines.append([(sx, n.y + n.h), (sx, n.kids[-1].y + n.kids[-1].h / 2)])
            for k in n.kids:
                lines.append([(sx, k.y + k.h / 2), (k.x - k.w / 2, k.y + k.h / 2)])
            continue
        mid_y = rowtop[n.depth + 1] - vgap / 2
        lines.append([(n.x, n.y + n.h), (n.x, mid_y)])
        if len(n.kids) > 1:
            lines.append([(n.kids[0].x, mid_y), (n.kids[-1].x, mid_y)])
        for k in n.kids:
            lines.append([(k.x, mid_y), (k.x, k.y)])
    for n in root.walk():
        if n.depth == 0:
            n.fill, n.fg, n.edge = dark, "#FFFFFF", dark
        elif n.depth == 1 and n not in stacked:
            n.fill, n.fg, n.edge = mid, "#FFFFFF", mid
        else:
            n.fill, n.fg, n.edge = (light if n not in stacked else "#FFFFFF"), "#262626", mid
    return W, H, lines


def org_png(root, W, H, lines, path):
    img = Image.new("RGB", (W, H), "#FFFFFF")
    d = ImageDraw.Draw(img)
    ft, fs = U.F("bold", 22 * S), U.F("sans", 17 * S)
    for ln in lines:
        d.line(ln, fill="#8C8C8C", width=int(1.6 * S))
    for n in root.walk():
        box = [n.x - n.w / 2, n.y, n.x + n.w / 2, n.y + n.h]
        d.rounded_rectangle(box, radius=8 * S, fill=n.fill, outline=n.edge, width=int(1.5 * S))
        th = len(n.tl) * 22 * S * 1.35 + len(n.sl) * 17 * S * 1.45
        y = n.y + (n.h - th) / 2
        for t in n.tl:
            d.text((n.x, y + 22 * S * 1.05), t, font=ft, fill=n.fg, anchor="ms")
            y += 22 * S * 1.35
        for t in n.sl:
            d.text((n.x, y + 17 * S * 1.1), t, font=fs, fill=n.fg if n.fg == "#FFFFFF" else "#595959", anchor="ms")
            y += 17 * S * 1.45
    img.save(path, dpi=(192, 192))


def _rgb(h):
    from pptx.dml.color import RGBColor
    return RGBColor.from_string(h.lstrip("#"))


def set_font(run, size, bold=False, color="#262626", name="微软雅黑"):
    from pptx.oxml.ns import qn
    f = run.font
    f.size, f.bold, f.name = size, bold, name
    f.color.rgb = _rgb(color)
    rpr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        el = rpr.find(qn(tag))
        if el is None:
            el = rpr.makeelement(qn(tag), {})
            rpr.append(el)
        el.set("typeface", name)


def org_pptx(root, W, H, lines, path):
    from pptx import Presentation
    from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Emu, Pt
    k = min(1.0, 51 * 914400 / (W / S * 9525), 51 * 914400 / (H / S * 9525))
    e = 9525 / S * k
    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(int(W * e)), Emu(int(H * e))
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    for ln in lines:
        (x1, y1), (x2, y2) = ln
        c = sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Emu(int(x1 * e)), Emu(int(y1 * e)), Emu(int(x2 * e)), Emu(int(y2 * e)))
        c.line.color.rgb = _rgb("#8C8C8C")
        c.line.width = Emu(int(1.6 * S * e))
    for n in root.walk():
        sh = sl.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Emu(int((n.x - n.w / 2) * e)), Emu(int(n.y * e)),
                                 Emu(int(n.w * e)), Emu(int(n.h * e)))
        sh.adjustments[0] = 0.08
        sh.fill.solid()
        sh.fill.fore_color.rgb = _rgb(n.fill)
        sh.line.color.rgb = _rgb(n.edge)
        sh.shadow.inherit = False
        tf = sh.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        for a in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
            setattr(tf, a, Emu(int(6 * S * e)))
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        set_font(p.add_run(), Pt(22 * 0.75 * k), True, n.fg)
        p.runs[0].text = n.title
        for s in n.subs:
            q = tf.add_paragraph()
            q.alignment = PP_ALIGN.CENTER
            r = q.add_run()
            r.text = s
            set_font(r, Pt(17 * 0.75 * k), False, n.fg if n.fg == "#FFFFFF" else "#595959")
    prs.save(path)


# ---------- 思维导图 ----------

def mind_layout(root, right_only=False):
    for i, b in enumerate(root.kids):
        for n in b.walk():
            n.col = U.BRANCH[i % len(U.BRANCH)]
    root.col = "#2B2B2B"
    sizes = {0: 34, 1: 24, 2: 19}
    for n in root.walk():
        sz = sizes.get(n.depth, 17) * S
        n.font = U.F("bold" if n.depth <= 1 else "sans", sz)
        n.sz = sz
        maxw = (300 if n.depth else 380) * S
        txt = n.title + ("：" + "；".join(n.subs) if n.subs else "")
        n.tl = U.wrap(n.font, txt, maxw)
        tw = max(n.font.getlength(t) for t in n.tl)
        if n.depth <= 1:
            px, py = (28 if n.depth == 0 else 18) * S, (16 if n.depth == 0 else 10) * S
            n.w, n.h = tw + 2 * px, len(n.tl) * sz * 1.35 + 2 * py
        else:
            n.w, n.h = tw + 8 * S, len(n.tl) * sz * 1.35 + 8 * S
    vg, hg = 12 * S, 56 * S

    def sh(n):
        n.sh = max(n.h, sum(sh(k) for k in n.kids) + vg * (len(n.kids) - 1)) if n.kids else n.h
        return n.sh
    for b in root.kids:
        sh(b)
    right, left = [], []
    if right_only or len(root.kids) <= 2:
        right = list(root.kids)
    else:
        tot = sum(b.sh for b in root.kids)
        acc = 0
        for b in root.kids:
            (right if acc < tot / 2 else left).append(b)
            acc += b.sh + vg * 2
        left.reverse()

    def place(n, side, x_edge, cy):
        n.side = side
        n.cy = cy
        n.x0 = x_edge if side > 0 else x_edge - n.w
        n.y0 = cy - n.h / 2
        if not n.kids:
            return
        tot = sum(k.sh for k in n.kids) + vg * (len(n.kids) - 1)
        y = cy - tot / 2
        for k in n.kids:
            place(k, side, (n.x0 + n.w + hg) if side > 0 else (n.x0 - hg), y + k.sh / 2)
            y += k.sh + vg
    root.x0, root.y0, root.cy, root.side = -root.w / 2, -root.h / 2, 0, 0
    for group, side in ((right, 1), (left, -1)):
        tot = sum(b.sh for b in group) + vg * 2 * (len(group) - 1)
        y = -tot / 2
        for b in group:
            place(b, side, (root.w / 2 + hg * 1.4) if side > 0 else (-root.w / 2 - hg * 1.4), y + b.sh / 2)
            y += b.sh + vg * 2
    nodes = list(root.walk())
    m = 60 * S
    minx, miny = min(n.x0 for n in nodes), min(n.y0 for n in nodes)
    for n in nodes:
        n.x0 += m - minx
        n.y0 += m - miny
        n.cy += m - miny
    W = int(max(n.x0 + n.w for n in nodes) + m)
    H = int(max(n.y0 + n.h for n in nodes) + m)
    return W, H


def anchor(n, out):
    """out=True：从这个节点往外连的点；False：别人连进来的点"""
    if n.depth == 0:
        return None
    y = n.cy if n.depth == 1 else n.y0 + n.h
    if (n.side > 0) == out:
        return n.x0 + n.w, y
    return n.x0, y


def mind_png(root, W, H, path):
    img = Image.new("RGB", (W, H), "#FFFFFF")
    d = ImageDraw.Draw(img)
    for n in root.walk():
        for k in n.kids:
            if n.depth == 0:
                p0 = (n.x0 + n.w / 2 + (n.w / 2 - 6 * S) * k.side, n.cy)
            else:
                p0 = anchor(n, True)
            p3 = anchor(k, False)
            dx = (p3[0] - p0[0]) * .5
            pts = U.bezier(p0, (p0[0] + dx, p0[1]), (p3[0] - dx, p3[1]), p3)
            w = int(max(1.4, 4.2 - k.depth) * S)
            d.line(pts, fill=k.col, width=w, joint="curve")
    for n in root.walk():
        if n.depth <= 1:
            fill = n.col
            d.rounded_rectangle([n.x0, n.y0, n.x0 + n.w, n.y0 + n.h], radius=(14 if n.depth == 0 else 10) * S, fill=fill)
            y = n.y0 + (n.h - len(n.tl) * n.sz * 1.35) / 2
            for t in n.tl:
                d.text((n.x0 + n.w / 2, y + n.sz * 1.08), t, font=n.font, fill="#FFFFFF", anchor="ms")
                y += n.sz * 1.35
        else:
            y = n.y0 + 2 * S
            for t in n.tl:
                d.text((n.x0 + 4 * S, y + n.sz * 1.05), t, font=n.font, fill="#262626", anchor="ls")
                y += n.sz * 1.35
            d.line([(n.x0, n.y0 + n.h), (n.x0 + n.w, n.y0 + n.h)], fill=n.col, width=int(max(1.4, 4.2 - n.depth) * S))
    img.save(path, dpi=(192, 192))


def xmind(root, path, right_only=False):
    def topic(n):
        t = {"id": uuid.uuid4().hex, "class": "topic", "title": n.title}
        if n.subs:
            t["notes"] = {"plain": {"content": "\n".join(n.subs)}}
            t["title"] = n.title + "：" + "；".join(n.subs)
        if n.kids:
            t["children"] = {"attached": [topic(k) for k in n.kids]}
        return t
    rt = topic(root)
    rt["structureClass"] = "org.xmind.ui.logic.right" if right_only else "org.xmind.ui.map.unbalanced"
    content = [{"id": uuid.uuid4().hex, "class": "sheet", "title": "画布 1", "rootTopic": rt}]

    def xml_topic(t):
        kids = t.get("children", {}).get("attached", [])
        inner = "".join(xml_topic(k) for k in kids)
        return (f'<topic id="{t["id"]}"><title>{escape(t["title"])}</title>' +
                (f'<children><topics type="attached">{inner}</topics></children>' if kids else "") + "</topic>")
    xml = ('<?xml version="1.0" encoding="UTF-8" standalone="no"?>'
           '<xmap-content xmlns="urn:xmind:xmap:xmlns:content:2.0" version="2.0">'
           f'<sheet id="{content[0]["id"]}">{xml_topic(rt)}<title>画布 1</title></sheet></xmap-content>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("content.json", json.dumps(content, ensure_ascii=False))
        z.writestr("metadata.json", json.dumps({"creator": {"name": "hopkit-org-chart", "version": "1"}}))
        z.writestr("manifest.json", json.dumps({"file-entries": {"content.json": {}, "metadata.json": {}}}))
        z.writestr("content.xml", xml)
        z.writestr("META-INF/manifest.xml",
                   '<?xml version="1.0" encoding="UTF-8" standalone="no"?><manifest xmlns="urn:xmind:xmap:xmlns:manifest:1.0">'
                   '<file-entry full-path="content.xml" media-type="text/xml"/>'
                   '<file-entry full-path="META-INF/" media-type=""/>'
                   '<file-entry full-path="META-INF/manifest.xml" media-type="text/xml"/></manifest>')


def outline_md(root):
    out = [f"# {root.title}"]
    for n in root.walk():
        if n.depth == 0:
            continue
        out.append("  " * (n.depth - 1) + "- " + n.title + ("：" + "；".join(n.subs) if n.subs else ""))
    return "\n".join(out) + "\n"
