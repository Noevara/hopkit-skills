"""编号：章节标题自动编号、图表题注域、交叉引用、公式编号。"""
from __future__ import annotations

import copy
import re

from docxlib import (BARRIER, Mt, W, fmt_number, field_runs, isolate, make, new_run, segments, squash, wval, xp)
from classify import CAP_RE, EQREF_RE, REF_RE, parse_label

WS_CHARS = " \t　\xa0"


# ----------------------------------------------------------------------
# 章节标题
# ----------------------------------------------------------------------

def _lvl_spec(typ, lv, gap, prefix, cn):
    """→ (lvlText, numFmt, isLgl)；做不到时返回 None。"""
    ch_fmt = "chineseCounting" if cn else "decimal"
    if typ == "zhang":
        return f"第%{lv}章", ch_fmt, False
    if typ == "jie":
        return f"第%{lv}节", ch_fmt, False
    if typ in ("D1", "D2", "D3", "D4"):
        k = int(typ[1])
        first = lv - k + 1
        if first < 1:
            return None
        return ".".join(f"%{i}" for i in range(first, lv + 1)), "decimal", k > 1
    if typ == "CN_DUN":
        return f"%{lv}、", "chineseCounting", False
    if typ == "CN_PAREN":
        return f"{prefix[0]}%{lv}{prefix[-1]}", "chineseCounting", False
    if typ == "AR_DOT":
        return f"%{lv}{squash(gap) or '.'}", "decimal", False
    if typ == "AR_PAREN":
        return f"{prefix[0]}%{lv}{prefix[-1]}", "decimal", False
    return None


def _render(lvls, counters, lv):
    text, _, lgl = lvls[lv]["spec"]

    def rep(m):
        k = int(m.group(1))
        fmt = "decimal" if lgl else lvls[k]["spec"][1]
        return fmt_number(counters[k], fmt)
    return re.sub(r"%(\d)", rep, text)


def plan_heading_numbers(S, R, log):
    """检查能否改成自动编号。能则返回 {级别: {spec, suff}}，否则返回 None 并说明原因。"""
    if R["structure"]["heading_numbering"] != "auto":
        return None
    why = None
    heads = [b for b in S.blocks if b.part == "body" and (b.role or "").startswith("heading")
             and not b.info.get("appendix_sub") and not b.info["hm"].get("unnumbered")]
    lvls = {}
    for b in heads:
        hm = b.info["hm"]
        if not hm.get("type"):
            why = f"{b.id}「{b.text[:16]}」没有编号"
            break
        if hm["type"] != S.heading_types.get(b.level):
            why = f"{b.id}「{b.text[:16]}」的编号写法与同级标题不同"
            break
        if b.level not in lvls:
            spec = _lvl_spec(hm["type"], b.level, hm["gap"], hm["prefix"], hm["cn"])
            if spec is None:
                why = f"{b.id}「{b.text[:16]}」的编号无法用自动编号表示"
                break
            ws = "".join(c for c in hm["gap"] if c in WS_CHARS)
            lvls[b.level] = {"spec": spec, "suff": "space" if ws else "nothing"}
    if why is None and not S.numbering_ok:
        why = "标题编号有不连续的地方"
    if why is None and heads:
        if sorted(lvls) != list(range(1, max(lvls) + 1)):
            why = "标题层级有跳级"
    if why is None:
        counters = {i: 0 for i in range(1, 6)}
        for b in heads:
            lv = b.level
            counters[lv] += 1
            for i in range(lv + 1, 6):
                counters[i] = 0
            hm = b.info["hm"]
            lab = _render(lvls, counters, lv)
            lit = squash(hm["prefix"] + ("" if b.info.get("numlabel") else hm["gap"]))
            if squash(lab) != lit and squash(lab) != squash(hm["prefix"]):
                why = f"{b.id}「{b.text[:16]}」的编号推算结果与原文不一致"
                break
            b.info["auto_label"] = lab
    if why and heads and not any(b.info["hm"].get("type") for b in heads):
        log.note("原文标题没有编号，保持原样（没有自动加编号）")
        return None
    if why:
        log.note(f"标题编号保留原文的手写编号，没有改成自动编号（原因：{why}）")
        return None
    return lvls


def make_heading_numbering(doc, lvls, heading_style_ids):
    """新建多级列表，返回 {级别: 样式里用的 numPr 元素}。"""
    numbering = doc.part.numbering_part.element
    aids = [int(a.get(W("abstractNumId"))) for a in numbering.iterchildren(W("abstractNum"))]
    nids = [int(n.get(W("numId"))) for n in numbering.iterchildren(W("num"))]
    aid, nid = max(aids, default=0) + 1, max(nids, default=0) + 1
    an = make("w:abstractNum", abstractNumId=str(aid))
    an.append(make("w:multiLevelType", val="multilevel"))
    for lv, d in sorted(lvls.items()):
        text, fmt, lgl = d["spec"]
        l = make("w:lvl", ilvl=str(lv - 1))
        l.append(make("w:start", val="1"))
        l.append(make("w:numFmt", val=fmt))
        l.append(make("w:pStyle", val=heading_style_ids[f"heading{lv}"]))
        if lgl:
            l.append(make("w:isLgl"))
        l.append(make("w:suff", val=d["suff"]))
        l.append(make("w:lvlText", val=text))
        l.append(make("w:lvlJc", val="left"))
        ppr = make("w:pPr")
        ppr.append(make("w:ind", left="0", firstLine="0"))
        l.append(ppr)
        an.append(l)
    first_num = numbering.find(W("num"))
    if first_num is not None:
        first_num.addprevious(an)
    else:
        numbering.append(an)
    num = make("w:num", numId=str(nid))
    num.append(make("w:abstractNumId", val=str(aid)))
    numbering.append(num)
    out = {}
    for lv in lvls:
        np_ = make("w:numPr")
        np_.append(make("w:ilvl", val=str(lv - 1)))
        np_.append(make("w:numId", val=str(nid)))
        out[lv] = np_
    return out


def strip_heading_prefix(b, log):
    """自动编号时删去标题里手写的编号文字。"""
    hm = b.info["hm"]
    if b.info.get("numlabel"):
        return True
    lit = hm["prefix"] + hm["gap"]
    text, _ = segments(b.el)
    if not text.startswith(lit) or BARRIER in lit:
        return False
    for r in isolate(b.el, 0, len(lit)):
        r.getparent().remove(r)
    return True


def no_number(p):
    from docxlib import PPR_ORDER, get_ppr, put
    np_ = make("w:numPr")
    np_.append(make("w:ilvl", val="0"))
    np_.append(make("w:numId", val="0"))
    put(get_ppr(p), np_, PPR_ORDER)


# ----------------------------------------------------------------------
# 题注与交叉引用
# ----------------------------------------------------------------------

class Bookmarks:
    def __init__(self, doc):
        ids = [int(x) for x in xp(doc.element.body, ".//w:bookmarkStart/@w:id") if str(x).lstrip("-").isdigit()]
        self.next = max(ids, default=0) + 1
        self.n = 0
        self.used = set(xp(doc.element.body, ".//w:bookmarkStart/@w:name"))

    def new(self):
        self.n += 1
        while f"_RefZy{self.n:06d}" in self.used:
            self.n += 1
        bid, self.next = self.next, self.next + 1
        return bid, f"_RefZy{self.n:06d}"


def _replace(p, start, end, new_nodes):
    runs = isolate(p, start, end)
    if not runs:
        return None
    rpr = runs[0].find(W("rPr"))
    anchor = runs[0]
    for n in new_nodes(rpr):
        anchor.addprevious(n)
    for r in runs:
        r.getparent().remove(r)
    return True


def caption_groups(S):
    """哪些（类别, 章）的题注可以改成自动编号域：只在正文中、连续、不重复、章号对得上。"""
    chap, ok, seen = None, {}, {}
    for b in S.blocks:
        if b.role == "heading1" and b.info.get("hm") and b.info["hm"]["nums"]:
            chap = b.info["hm"]["nums"][0]
        if b.role not in ("figure_caption", "table_caption"):
            continue
        c = b.info["cap"]
        if c["cont"] or c["n"] is None:
            continue
        key = (c["kind"], c["chapter"])
        good = b.part == "body" and (c["chapter"] is None or c["chapter"] == chap)
        seen.setdefault(key, []).append(c["n"])
        ok[key] = ok.get(key, True) and good
    for key, ns in seen.items():
        if ns != list(range(1, len(ns) + 1)):
            ok[key] = False
    return ok


def do_captions(doc, S, R, log, heading_auto):
    cfg = R["caption"]
    groups = caption_groups(S)
    bm = Bookmarks(doc)
    chapter_field = heading_auto and S.heading_types.get(1) == "D1"
    targets = {}
    for b in S.blocks:
        if b.role not in ("figure_caption", "table_caption"):
            continue
        c = b.info["cap"]
        text, _ = segments(b.el)
        m = CAP_RE.match(text)
        if not m or BARRIER in text[: m.start(4) + 1] or re.sub(r"\s", "", m.group(3)) != c["label"]:
            if any("SEQ" in (t.text or "") for t in b.el.iter(W("instrText"))):
                log.count("图表题注已经是 Word 自动编号，保持不变")
                continue
            log.todo_add(b.id, f"「{b.text[:16]}」含有 Word 题注域或特殊内容，题注编号保持原样")
            continue
        cont, word, lab, title = m.groups()
        sep = c["sep"] if cfg["separator"] == "keep" else cfg["separator"]
        sp = " " if cfg.get("space_after_word") else ""
        ch = c["chapter"]
        label = f"{ch}{sep}{c['n']}" if ch is not None else str(c["n"])
        mid = text[m.end(3): m.start(4)]
        if not squash(mid):
            mid = " " * cfg["gap_spaces"]
        else:
            mid = mid.strip(WS_CHARS)
        head = (cont or "") + word + sp
        display = word + sp + label
        use_field = cfg["use_fields"] and groups.get((c["kind"], ch), False) and c["n"] is not None
        ident = word.rstrip(".")

        def nodes(rpr):
            if not use_field:
                return [new_run(head + label + mid, rpr)]
            wid, name = bm.new()
            out = [make("w:bookmarkStart", id=str(wid), name=name)]
            if ch is None:
                out.append(new_run(head, rpr))
                out += field_runs(f"SEQ {ident} \\* ARABIC", str(c["n"]), rpr)
            elif chapter_field:
                out.append(new_run(head, rpr))
                out += field_runs("STYLEREF 1 \\s", str(ch), rpr)
                out.append(new_run(sep, rpr))
                out += field_runs(f"SEQ {ident} \\* ARABIC \\s 1", str(c["n"]), rpr)
            else:
                out.append(new_run(head + f"{ch}{sep}", rpr))
                out += field_runs(f"SEQ {ident} \\* ARABIC \\s 1", str(c["n"]), rpr)
            out.append(make("w:bookmarkEnd", id=str(wid)))
            targets[(c["kind"], ch, c["n"])] = (name, display)
            if mid:
                out.append(new_run(mid, rpr))
            return out

        if not _replace(b.el, 0, m.start(4), nodes):
            continue
        if not use_field and not c["cont"]:
            targets.setdefault((c["kind"], ch, c["n"]), (None, display))
        orig, new = squash(text[: m.start(4)]), squash(head + label + mid)
        if orig != new:
            log.sub(b.id, orig, new)
        log.count("图表题注" + ("改为自动编号（题注域）" if use_field else "统一格式（编号保持原文）"))
    return targets


def do_crossrefs(S, R, log, targets, eq_labels):
    use_ref = R["structure"]["cross_references"]
    for b in S.blocks:
        if b.role not in ("body", "table_note") or b.kind != "p" or b.part == "cover":
            continue
        text, _ = segments(b.el)
        hits = []
        for m in REF_RE.finditer(text):
            ch, n, _ = parse_label(m.group(2))
            t = targets.get((m.group(1), ch, n))
            if t:
                hits.append((m.start(), m.end(), m.group(0), t[0], t[1]))
        for m in EQREF_RE.finditer(text):
            ch, n, _ = parse_label(m.group(2))
            lab = eq_labels.get((ch, n))
            if lab:
                hits.append((m.start(), m.end(), m.group(0), None, m.group(1) + lab))
        for s, e, orig, name, disp in sorted(hits, reverse=True):
            if name and use_ref:
                done = _replace(b.el, s, e, lambda rpr: field_runs(f"REF {name} \\h", disp, rpr))
                if done:
                    log.count("正文里的图表引用改为交叉引用（随题注编号自动更新）")
            elif squash(orig) != squash(disp):
                done = _replace(b.el, s, e, lambda rpr: [new_run(disp, rpr)])
                if done:
                    log.count("正文里的图表、公式引用统一编号写法")
            else:
                continue
            if done and squash(orig) != squash(disp):
                log.sub(b.id, squash(orig), squash(disp))


# ----------------------------------------------------------------------
# 公式
# ----------------------------------------------------------------------

def eq_label(b, R):
    e = b.info["eq"]
    sep = e["sep"] if R["equation"]["separator"] == "keep" else R["equation"]["separator"]
    lab = f"{e['chapter']}{sep}{e['n']}" if e["chapter"] is not None else str(e["n"])
    br = R["equation"]["brackets"]
    raw = b.info["eq_raw"]
    l, r = {"half": ("(", ")"), "full": ("（", "）")}.get(br, (raw[0], raw[-1]))
    return l + lab + r


def _is_math(ch):
    if ch.tag in (Mt("oMath"), Mt("oMathPara")):
        return True
    return ch.tag == W("r") and (ch.find(W("object")) is not None or ch.find(W("drawing")) is not None)


def _run_text(r):
    out = ""
    for k in r:
        if k.tag == W("t"):
            out += k.text or ""
        elif k.tag == W("tab"):
            out += "\t"
        elif k.tag != W("rPr"):
            return None
    return out


def do_equations(S, R, log):
    eq_labels = {}
    for b in S.blocks:
        if b.role != "equation":
            continue
        p = b.el
        kids = list(p)
        maths = [i for i, ch in enumerate(kids) if _is_math(ch)]
        if not maths:
            continue
        num_text, num_rpr, trailing = None, None, []
        # 公式前面的空格
        for ch in kids[: maths[0]]:
            if ch.tag == W("r") and (_run_text(ch) or "x").strip(WS_CHARS) == "":
                p.remove(ch)
        tail = [ch for ch in kids[maths[-1] + 1:] if ch.tag == W("r")]
        tail_txt = [_run_text(r) for r in tail]
        if b.info.get("eq_num") and not b.info.get("num_block") and None not in tail_txt and \
                squash("".join(tail_txt)) == squash(b.info["eq_raw"]):
            trailing = tail
            num_rpr = next((r.find(W("rPr")) for r in tail if squash(_run_text(r))), None)
        elif b.info.get("num_block"):
            nb = S.by_id[b.info["num_block"]]
            num_rpr = next((r.find(W("rPr")) for r in nb.el.iter(W("r")) if r.find(W("t")) is not None), None)
        elif not b.info.get("eq_num"):
            for r in tail:
                if (_run_text(r) or "x").strip(WS_CHARS) == "":
                    p.remove(r)
            continue
        else:
            log.todo_add(b.id, "公式编号与公式混在一起，未调整版式")
            continue
        for r in trailing:
            p.remove(r)
        oms = [ch for ch in p if ch.tag == Mt("oMathPara")]
        for omp in oms:
            inner = [x for x in omp if x.tag == Mt("oMath")]
            if len(inner) != 1:
                continue
            omp.addprevious(inner[0])
            p.remove(omp)
        lab = eq_label(b, R)
        num_rpr = copy.deepcopy(num_rpr) if num_rpr is not None else None
        first = next(ch for ch in p if _is_math(ch))
        last = [ch for ch in p if _is_math(ch)][-1]
        if R["equation"].get("jc") != "left":
            first.addprevious(new_run("\t", num_rpr))
        last.addnext(new_run("\t", num_rpr))
        p[list(p).index(last) + 1].addnext(new_run(lab, num_rpr))
        b.info["numbered_layout"] = True
        e = b.info["eq"]
        eq_labels[(e["chapter"], e["n"])] = lab
        src_id = b.info.get("num_block") or b.id
        if squash(lab) != squash(b.info["eq_raw"]):
            log.sub(src_id, squash(b.info["eq_raw"]), squash(lab))
        if b.info.get("num_block"):
            nb = S.by_id[b.info["num_block"]]
            nb.el.getparent().remove(nb.el)
            nb.info["removed"] = True
            log.count("公式编号并入公式所在行并右对齐")
        else:
            log.count("公式左起编排、编号右对齐" if R["equation"].get("jc") == "left" else "公式居中、编号右对齐")
    return eq_labels
