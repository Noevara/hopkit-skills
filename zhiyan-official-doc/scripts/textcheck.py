"""文字比对（排版前后一字不差）、排好的 docx 版式自查、《公文格式检查清单》。"""
from __future__ import annotations

import datetime as dt
from difflib import SequenceMatcher

from docxlib import Styles, W, label_blocks, on, squash, stream, wval, xp
from gwbuild import CHAR_SPACE, LINE, MM, PAGE_H, PAGE_W, SZ_BODY, SZ_SMALL, SZ_TITLE
from gwparse import clean
from gwrules import ASK, FAIL, GB, LEVEL_CN, WARN, Finding

# ----------------------------------------------------------------------
# 文字比对
# ----------------------------------------------------------------------


def out_text(doc, skip=0):
    """排好的文档正文文字（去掉空白），跳过开头 skip 个版头块（红头模板自带的内容）。"""
    labels = label_blocks(doc.element.body)
    excluded = {lab for lab, _ in labels[:skip]}
    return squash("".join(t for lab, t in stream(doc, Styles(doc.styles.element)) if lab not in excluded))


def _ctx(s, i, j, n=12):
    mid = s[i:j]
    return s[max(0, i - n): i] + "【" + (mid[:40] + ("…" if len(mid) > 40 else "")) + "】" + s[j: j + n]


def compare(orig, new):
    """返回差异列表 [(类型, 原文处, 排版后处)]；空列表表示一字不差。"""
    if orig == new:
        return []
    sm = SequenceMatcher(None, orig, new, autojunk=False)
    out = []
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == "equal":
            continue
        kind = {"replace": "改动", "delete": "缺少", "insert": "多出"}[op]
        out.append((kind, _ctx(orig, i1, i2), _ctx(new, j1, j2)))
    return out


# ----------------------------------------------------------------------
# 版式自查
# ----------------------------------------------------------------------


def _font(st, r, p, attr="eastAsia"):
    """文字块的有效字体（直接格式 → 字符样式 → 段落样式链 → 文档默认）。"""
    def get(rpr):
        if rpr is None:
            return None
        f = rpr.find(W("rFonts"))
        if f is None:
            return None
        if f.get(W(attr)):
            return f.get(W(attr))
        if f.get(W(attr + "Theme")):
            return "（主题字体）"
        return None

    rp = r.find(W("rPr"))
    v = get(rp)
    if v:
        return v
    if rp is not None and rp.find(W("rStyle")) is not None:
        for s in st.chain(wval(rp.find(W("rStyle")))):
            v = get(s.find(W("rPr")))
            if v:
                return v
    for s in st.chain(st.para_style_id(p)):
        v = get(s.find(W("rPr")))
        if v:
            return v
    return get(st.rpr_default) or "（未设置）"


def _size(st, r, p):
    e = st.rpr_lookup(r, p, "sz")
    return int(wval(e, "20")) if e is not None else 20


def _runs(p):
    for r in p.iter(W("r")):
        t = "".join(x.text or "" for x in r.iter(W("t")))
        if t.strip():
            yield r, t


def _pt(hp):
    v = hp / 2
    return f"{v:g} 磅"


SIZE_CN = {44: "2 号", 32: "3 号", 28: "4 号", 30: "小 3 号", 36: "小 2 号", 24: "小 4 号", 21: "5 号"}


def _sz_name(hp):
    return SIZE_CN.get(hp, _pt(hp))


def _want(font, kind):
    """kind：标题 / 正文 / 一级标题 / 二级标题 / 页码 —— 不指定方案时按 GB/T 9704 的一般要求判断。"""
    f = font or ""
    return {"标题": "小标宋" in f, "正文": "仿宋" in f, "一级标题": "黑体" in f, "二级标题": "楷体" in f,
            "页码": "宋体" in f or f in ("SimSun", "宋体")}[kind]


GB_FONT = {"标题": "小标宋体", "正文": "仿宋体", "一级标题": "黑体", "二级标题": "楷体", "页码": "宋体"}
GB_BASIS = {"标题": "7.3.1", "正文": "5.2.2", "一级标题": "7.3.3", "二级标题": "7.3.3", "页码": "7.5"}


def layout_checks(doc, D, fonts=None):
    """检查排好的 docx：纸张、版心、行距、各要素字体字号、页码。fonts 为排版方案里的字体（自查时用），不给则按国标一般要求。"""
    out = []
    add = lambda *a: out.append(Finding(*a))
    body = doc.element.body
    st = Styles(doc.styles.element)
    sect = body.find(W("sectPr"))
    tol = round(1 * MM)  # GB 允许 ±1 mm
    if sect is None:
        add(FAIL, "页面设置", "全文", "文档没有页面设置信息，请用 Word 打开后另存再检查", f"{GB} 5.1、5.2.1")
        return out
    sz, mar = sect.find(W("pgSz")), sect.find(W("pgMar"))
    pw, ph = int(sz.get(W("w"), 0)) if sz is not None else 0, int(sz.get(W("h"), 0)) if sz is not None else 0
    if abs(pw - PAGE_W) > 30 or abs(ph - PAGE_H) > 30:
        add(FAIL, "纸张", "页面设置", f"纸张是 {pw / MM:.0f} × {ph / MM:.0f} mm，公文用 A4（210 × 297 mm）纵向", f"{GB} 5.1")
    if mar is not None:
        g = lambda k: int(float(mar.get(W(k), 0)))
        top, left, right, bottom = g("top"), g("left"), g("right"), g("bottom")
        tw, th = pw - left - right, ph - top - bottom
        bad = []
        if abs(top - round(37 * MM)) > tol:
            bad.append(f"上边距（天头）{top / MM:.1f} mm，应为 37 mm")
        if abs(left - round(28 * MM)) > tol:
            bad.append(f"左边距（订口）{left / MM:.1f} mm，应为 28 mm")
        if abs(tw - round(156 * MM)) > tol or abs(th - round(225 * MM)) > tol:
            bad.append(f"版心 {tw / MM:.1f} × {th / MM:.1f} mm，应为 156 × 225 mm（右边距 26 mm、下边距 35 mm）")
        if bad:
            add(FAIL, "页边与版心", "页面设置", "；".join(bad) + "（允许误差 ±1 mm）", f"{GB} 5.2.1")
    grid = sect.find(W("docGrid"))
    pitch = int(grid.get(W("linePitch"), 0)) if grid is not None and grid.get(W("type")) in ("lines", "linesAndChars") else 0
    # 段落角色
    roles = {}
    for it in D.items:
        if it.kind == "p" and it.pos.startswith("第 "):
            n = int(it.pos.split()[1])
            roles.setdefault(n, it)
    paras = {int(lab[1:]): el for lab, el in label_blocks(body) if lab.startswith("P")}
    want = (lambda f, k: f == fonts[k]) if fonts else _want
    expect_sz = {"标题": SZ_TITLE, "正文": SZ_BODY, "一级标题": SZ_BODY, "二级标题": SZ_BODY}
    bad_font, bad_size, bad_line = {}, {}, []
    for n, it in sorted(roles.items()):
        p = paras.get(n)
        if p is None:
            continue
        if it.role == "title":
            kinds = [("标题", list(_runs(p)))]
        elif it.role == "body" and it.level in (1, 2):
            rs = list(_runs(p))
            kinds = [("一级标题" if it.level == 1 else "二级标题", rs[:1]), ("正文", rs[1:] if it.head_len < len(it.text) else [])]
        elif it.role in ("body", "recipient", "attach_note", "attach_note_cont", "signature", "date", "annot"):
            kinds = [("正文", list(_runs(p)))]
        else:
            kinds = []
        for kind, rs in kinds:
            for r, _t in rs:
                f = _font(st, r, p)
                if not want(f, kind):
                    bad_font.setdefault(kind, []).append((it.pos, f))
                    break
            for r, _t in rs:
                s = _size(st, r, p)
                if s != expect_sz[kind]:
                    bad_size.setdefault(kind, []).append((it.pos, s))
                    break
        if it.role in ("body", "recipient", "attach_note", "signature", "date"):
            sp = st.ppr_lookup(p, "spacing")
            rule = sp.get(W("lineRule"), "auto") if sp is not None else "auto"
            line = int(sp.get(W("line"), 240)) if sp is not None and sp.get(W("line")) else 240
            snap = st.ppr_lookup(p, "snapToGrid")
            on_grid = pitch and (snap is None or on(snap))
            ok = (rule == "exact" and abs(line - LINE) <= 12) or (rule == "auto" and line == 240 and on_grid
                                                                  and abs(pitch - LINE) <= 12)
            if not ok:
                bad_line.append(it.pos)
    lev = WARN if not fonts else FAIL
    for kind, lst in bad_font.items():
        where = "、".join(x for x, _ in lst[:5]) + ("等" if len(lst) > 5 else "")
        need = fonts[kind] if fonts else GB_FONT[kind]
        add(lev, f"{kind}字体", where, f"用的是「{lst[0][1]}」，{kind}一般用{need}", f"{GB} {GB_BASIS[kind]}")
    for kind, lst in bad_size.items():
        where = "、".join(x for x, _ in lst[:5]) + ("等" if len(lst) > 5 else "")
        add(lev, f"{kind}字号", where, f"用的是 {_sz_name(lst[0][1])}，{kind}一般用 {_sz_name(expect_sz[kind])}",
            f"{GB} {GB_BASIS[kind]}")
    if bad_line:
        where = "、".join(bad_line[:5]) + ("等" if len(bad_line) > 5 else "")
        add(lev, "行数和字数", where, f"共 {len(bad_line)} 段的行距不是每页 22 行（固定值约 28.95 磅）。公文一般每面排 22 行、每行 28 个字",
            f"{GB} 5.2.3")
    gtype = grid.get(W("type")) if grid is not None else None
    if gtype not in ("linesAndChars", "charsAndLines"):
        add(WARN, "行数和字数", "页面设置", "没有设置「每行 28 字」的文档网格，每行字数可能不是 28", f"{GB} 5.2.3")
    elif fonts and abs(int(grid.get(W("charSpace"), 0)) - CHAR_SPACE) > 50:
        add(FAIL, "行数和字数", "页面设置", "文档网格的字符数不是每行 28 字", f"{GB} 5.2.3")
    out += _footer_checks(doc, st, fonts)
    return out


def _footer_checks(doc, st, fonts):
    out = []
    sec = doc.sections[-1]
    eo = doc.settings.odd_and_even_pages_header_footer
    footers = [("单页", sec.footer)] + ([("双页", sec.even_page_footer)] if eo else [])
    for name, ftr in footers:
        el = ftr._element
        instr = "".join(x.text or "" for x in el.iter(W("instrText"))) + "".join(
            x.get(W("instr")) or "" for x in el.iter(W("fldSimple")))
        if "PAGE" not in instr.upper():
            out.append(Finding(WARN, "页码", f"{name}页脚", "页脚里没有自动页码", f"{GB} 7.5"))
            continue
        txt = "".join(x.text or "" for x in el.iter(W("t")))
        if "—" not in txt:
            out.append(Finding(WARN, "页码", f"{name}页脚", "页码数字左右各放一条一字线，如「— 1 —」", f"{GB} 7.5"))
        p = next(iter(el.iter(W("p"))))
        rs = [r for r in p.iter(W("r")) if r.find(W("t")) is not None]
        if rs:
            s = _size(st, rs[0], p)
            f = _font(st, rs[0], p, "ascii")
            if s != SZ_SMALL:
                out.append(Finding(WARN, "页码", f"{name}页脚", f"页码字号是 {_sz_name(s)}，一般用 4 号", f"{GB} 7.5"))
            if not (fonts and f == fonts["页码"]) and not _want(f, "页码"):
                out.append(Finding(WARN, "页码", f"{name}页脚", f"页码字体是「{f}」，一般用半角宋体阿拉伯数字", f"{GB} 7.5"))
        jc = st.ppr_lookup(p, "jc")
        side = wval(jc, "left") if jc is not None else "left"
        if eo:
            if name == "单页" and side not in ("right", "end"):
                out.append(Finding(WARN, "页码", "单页页脚", "单页码应居右空一字", f"{GB} 7.5"))
            if name == "双页" and side not in ("left", "start"):
                out.append(Finding(WARN, "页码", "双页页脚", "双页码应居左空一字", f"{GB} 7.5"))
    if not eo:
        out.append(Finding(WARN, "页码", "页面设置", "没有设置「奇偶页不同」，单页码居右、双页码居左无法同时做到", f"{GB} 7.5"))
    return out


# ----------------------------------------------------------------------
# 检查清单
# ----------------------------------------------------------------------


def _esc(s):
    return str(s).replace("|", "\\|").replace("\n", " ")


def stats(D):
    items = D.items
    lv = {k: sum(1 for it in items if it.role == "body" and it.level == k) for k in range(1, 5)}
    return [
        ("初稿", f"{D.src.name}（{D.fmt}）"),
        ("正文段落", sum(1 for it in items if it.role == "body" and it.region == "main")),
        ("层次标题", f"一级 {lv[1]} 个，二级 {lv[2]} 个，三级 {lv[3]} 个，四级 {lv[4]} 个"),
        ("表格", sum(1 for it in items if it.kind == "tbl")),
        ("附件", f"附件说明 {sum(1 for it in items if it.role in ('attach_note', 'attach_note_cont'))} 项，"
               f"文后附件 {sum(1 for it in items if it.role == 'attach_head')} 个"),
        ("字数（不含空白）", len(D.orig_text)),
    ]


ROLE_CN = {"mark": "份号/密级/紧急程度", "head": "版头文字", "doc_number": "发文字号", "signer": "签发人", "title": "标题",
           "recipient": "主送机关", "attach_note": "附件说明", "attach_note_cont": "附件说明", "signature": "发文机关署名",
           "date": "成文日期", "annot": "附注", "attach_head": "附件标识", "attach_title": "附件标题", "cc": "抄送机关",
           "issuer": "印发机关和印发日期", "minutes": "出席/列席人员"}


def recognized(D):
    rows = []
    for it in D.items:
        if it.role in ROLE_CN:
            rows.append((it.pos, ROLE_CN[it.role], clean(it.text)[:30]))
        elif it.role == "body" and it.level:
            rows.append((it.pos, f"{'一二三四'[it.level - 1]}级标题", clean(it.text)[:30]))
    return rows


def write_checklist(path, *, D, doc_type, out_name, diffs, changes, findings, font_rows, manual, mode, extra_notes=()):
    L = []
    w = L.append
    w("# 公文格式检查清单")
    w("")
    w(f"- 生成时间：{dt.datetime.now():%Y-%m-%d %H:%M}")
    w(f"- 文种：{doc_type or '未识别'}")
    if out_name:
        w(f"- 排好的文件：{out_name}")
    nf = sum(1 for f in findings if f.level == FAIL)
    nw = sum(1 for f in findings if f.level == WARN)
    na = sum(1 for f in findings if f.level == ASK)
    w(f"- 结论：✗ 必须改 {nf} 项，⚠ 建议改 {nw} 项，需人工确认 {na + len(manual)} 项")
    w("")
    w("## 一、统计")
    w("")
    w("| 项目 | 数量 |")
    w("|---|---|")
    for k, v in stats(D):
        w(f"| {k} | {_esc(v)} |")
    w("")
    w("识别出的公文要素（识别错了请在初稿里调整后重新运行）：")
    w("")
    w("| 位置 | 要素 | 内容 |")
    w("|---|---|---|")
    for pos, role, txt in recognized(D):
        w(f"| {pos} | {role} | {_esc(txt)} |")
    w("")
    n = 2
    if mode == "format":
        w(f"## 二、文字比对")
        w("")
        if not diffs:
            w("排版前后正文文字逐字比对一致：只改了格式，没有增删改任何文字。")
        else:
            w(f"**发现 {len(diffs)} 处文字不一致，请逐条核对**（【】里是不一致的文字）：")
            w("")
            w("| 类型 | 初稿 | 排好的文件 |")
            w("|---|---|---|")
            for k, a, b in diffs[:50]:
                w(f"| {k} | {_esc(a)} | {_esc(b)} |")
        w("")
        for s in extra_notes:
            w(f"- {s}")
        if extra_notes:
            w("")
        w("## 三、格式调整")
        w("")
        for i, c in enumerate(changes, 1):
            w(f"{i}. {c}")
        w("")
        n = 4
    sec = "一二三四五六七八"
    w(f"## {sec[n - 1]}、文种与规范检查")
    w("")
    for lvl in (FAIL, WARN, ASK):
        fs = [f for f in findings if f.level == lvl]
        w(f"### {LEVEL_CN[lvl]}（{len(fs)} 项）")
        w("")
        if not fs:
            w("无。")
            w("")
            continue
        w("| 检查项 | 位置 | 说明 | 依据 |")
        w("|---|---|---|---|")
        for f in fs:
            w(f"| {_esc(f.item)} | {_esc(f.where)} | {_esc(f.detail)} | {_esc(f.basis or '—')} |")
        w("")
    w(f"## {sec[n]}、字体")
    w("")
    w("| 用途 | 字体 | 本机 | 说明 |")
    w("|---|---|---|---|")
    for r in font_rows:
        w("| " + " | ".join(_esc(x) for x in r) + " |")
    w("")
    w(f"## {sec[n + 1]}、需人工确认")
    w("")
    for i, m in enumerate(manual, 1):
        w(f"{i}. {m}")
    w("")
    if mode == "format":
        w(f"## {sec[n + 2]}、打开文件后请做")
        w("")
        w("1. 用 Word 或 WPS 打开排好的文件，从头到尾翻一遍，看分页、表格、署名和日期的位置是否合适。")
        w("2. 先处理上面「✗ 必须改」的各项（改初稿后重新运行，或直接在排好的文件里改）。")
        w("3. 所有【待填写】换成真实信息；发文字号、日期、联系人电话以本单位确定的为准。")
        w("4. 打印一页，用尺子量一下：上白边 37 mm、左白边 28 mm，正文每页 22 行。")
        w("")
    path.write_text("\n".join(L), encoding="utf-8")
