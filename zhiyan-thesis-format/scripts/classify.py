"""识别论文结构：每个段落/表格是什么（章节标题、正文、图题、表题、公式……），以及封面、前置、正文、后置的分界。"""
from __future__ import annotations

import re
from collections import Counter, defaultdict

from docxlib import (W, Mt, Numbering, Styles, has_drawing, has_math, has_page_break, is_empty_para, is_toc_sdt,
                     label_blocks, on, ptext, run_props, squash, wval, xp)

# ----------------------------------------------------------------------
# 规则
# ----------------------------------------------------------------------

FRONT_TITLES = {
    "摘要": "abstract_cn", "中文摘要": "abstract_cn", "内容摘要": "abstract_cn", "内容提要": "abstract_cn", "提要": "abstract_cn",
    "abstract": "abstract_en", "英文摘要": "abstract_en",
    "目录": "toc", "contents": "toc", "tableofcontents": "toc",
    "符号说明": "other", "主要符号表": "other", "符号表": "other", "主要符号对照表": "other", "缩略语表": "other",
    "缩略词表": "other", "缩写说明": "other", "插图清单": "other", "附表清单": "other", "插图目录": "other",
    "表格目录": "other", "图目录": "other", "表目录": "other", "图表目录": "other", "插图和附表清单": "other",
}
BACK_TITLES = {
    "参考文献": "references", "主要参考文献": "references", "参考书目": "references", "references": "references",
    "bibliography": "references",
    "致谢": "ack", "致谢辞": "ack", "谢辞": "ack", "后记": "ack", "acknowledgements": "ack", "acknowledgments": "ack",
    "作者简介": "other", "个人简历": "other", "作者简历": "other", "学位论文数据集": "other",
}
BACK_RE = [
    (re.compile(r"^(附录|附\s*录)\s*([A-Za-z\d一二三四五六七八九十]*)([\s　:：、.．].*)?$"), "appendix"),
    (re.compile(r"^appendix(\s*[A-Za-z\d]+)?([\s:.].*)?$", re.I), "appendix"),
    (re.compile(r"^(攻读|在读|在学|读研|硕士|博士|研究生).{0,16}(期间|阶段).{0,20}(成果|论文|科研|研究|发表|情况)"), "other"),
    (re.compile(r"^(作者)?(在学|攻读学位)期间.{0,24}$"), "other"),
    (re.compile(r"^(独创性|原创性)?声明$"), "other"),
]
UNNUMBERED_CHAPTERS = {"引言", "绪论", "前言", "导论", "结论", "结语", "结束语", "结论与展望", "总结与展望", "结论与建议", "研究结论"}

CN = "一二三四五六七八九十百零〇两"
CN_NUM = f"[{CN}]+"
SP = r"[\s　]*"
HEADING_PATTERNS = [
    ("zhang", re.compile(rf"^第\s*({CN_NUM}|\d+)\s*章({SP})(.*)$"), True),
    ("jie", re.compile(rf"^第\s*({CN_NUM}|\d+)\s*节({SP})(.*)$"), True),
    ("D4", re.compile(rf"^(\d{{1,2}})[.．](\d{{1,2}})[.．](\d{{1,2}})[.．](\d{{1,2}})(?![.．]?\d)({SP})(\S.*)$"), True),
    ("D3", re.compile(rf"^(\d{{1,2}})[.．](\d{{1,2}})[.．](\d{{1,2}})(?![.．]?\d)({SP})(\S.*)$"), True),
    ("D2", re.compile(rf"^(\d{{1,2}})[.．](\d{{1,2}})(?![.．]?\d|[%％])({SP})(\S.*)$"), True),
    ("D1", re.compile(r"^(\d{1,2})([\s　]+)(?![\d.．%％])(\S.*)$"), False),
    ("CN_DUN", re.compile(rf"^({CN_NUM})(、{SP})(\S.*)$"), False),
    ("CN_PAREN", re.compile(rf"^[（(]({CN_NUM})[）)]({SP})(\S.*)$"), False),
    ("AR_DOT", re.compile(r"^(\d{1,2})([.．、](?!\d)[\s　]*)(\S.*)$"), False),
    ("AR_PAREN", re.compile(r"^[（(](\d{1,2})[）)]([\s　]*)(\S.*)$"), False),
]
TYPE_RANK = ["zhang", "D1", "jie", "D2", "CN_DUN", "D3", "CN_PAREN", "D4", "AR_DOT", "AR_PAREN"]
APPX_SUB = re.compile(r"^([A-Z])[.．](\d{1,2})(?:[.．](\d{1,2}))?(?![.．]?\d)[\s　]*(\S.*)$")

CAP_RE = re.compile(r"^(续)?\s*(图|表|Figure|Fig\.|Table)\s*([A-Z]?\d+(?:\s*[.．\-－—–]\s*\d+)?)(?!\d)\s*[:：.．]?\s*(.*)$",
                    re.I)
EQ_NUM_RE = re.compile(r"[（(]\s*([A-Z]?\d+(?:\s*[.．\-－—–]\s*\d+)?)\s*[）)]\s*$")
NOTE_RE = re.compile(r"^(注|说明|资料来源|数据来源|来源|Note|Notes|Source)\s*\d*\s*[:：.．]", re.I)
KW_RE = re.compile(r"^(关键词|关键字|关\s*键\s*词|key\s*words?|keywords)\s*[:：]", re.I)
TOC_LINE = re.compile(r"(\.{3,}|…{2,}|·{3,}|-{4,}|\t)\s*[\dIVXLivxl]+\s*$")
REF_RE = re.compile(r"(?<![试企意构版略插])(图|表)\s*([A-Z]?\d+(?:\s*[.．\-－—–]\s*\d+)?)(?![\d])")
EQREF_RE = re.compile(r"(式|公式)\s*[（(]\s*([A-Z]?\d+(?:\s*[.．\-－—–]\s*\d+)?)\s*[）)]")
HEI = ("黑体", "simhei", "方正黑体", "华文黑体", "思源黑体", "source han sans", "微软雅黑粗", "方正小标宋", "小标宋", "华文中宋")


def cn2int(s: str) -> int:
    if s.isdigit():
        return int(s)
    d = {c: i for i, c in enumerate("零一二三四五六七八九")}
    d.update({"〇": 0, "两": 2})
    total, cur = 0, 0
    for ch in s:
        if ch in d:
            cur = d[ch]
        elif ch == "十":
            total += (cur or 1) * 10
            cur = 0
        elif ch == "百":
            total += (cur or 1) * 100
            cur = 0
    return total + cur


def parse_label(s: str):
    """'2.1' / '2-1' / '3' / 'A.1' → (章, 序号, 分隔符)。"""
    s = re.sub(r"\s", "", s)
    m = re.match(r"^([A-Z]?\d*|[A-Z])([.．\-－—–])(\d+)$", s)
    if m:
        sep = {"．": ".", "－": "-", "—": "-", "–": "-"}.get(m.group(2), m.group(2))
        ch = m.group(1)
        return (int(ch) if ch.isdigit() else ch), int(m.group(3)), sep
    if s.isdigit():
        return None, int(s), ""
    return None, None, ""


# ----------------------------------------------------------------------
# 结果结构
# ----------------------------------------------------------------------

class Block:
    __slots__ = ("id", "el", "kind", "text", "role", "level", "part", "info", "auto_role")

    def __init__(self, bid, el, kind, text):
        self.id, self.el, self.kind, self.text = bid, el, kind, text
        self.role, self.level, self.part, self.info, self.auto_role = None, None, None, {}, None

    def __repr__(self):
        return f"<{self.id} {self.role}{self.level or ''} {self.text[:20]!r}>"


class Structure:
    def __init__(self):
        self.blocks: list[Block] = []
        self.by_id: dict[str, Block] = {}
        self.issues: list[tuple[str, str]] = []  # (块编号, 说明)
        self.heading_types: dict[int, str] = {}
        self.numbering_ok = False
        self.captions = []
        self.equations = []
        self.body_size = 12.0
        self.parts = {}

    def issue(self, bid, msg):
        self.issues.append((bid, msg))


# ----------------------------------------------------------------------
# 识别
# ----------------------------------------------------------------------

def toc_field_ranges(body_blocks):
    """跨段落的目录域（TOC 域）所在的段落编号集合。"""
    inside, depth, ids = False, 0, set()
    for b in body_blocks:
        if b.kind != "p":
            if inside:
                ids.add(b.id)
            continue
        touched = inside
        stack = []
        for el in b.el.iter(W("fldChar"), W("instrText")):
            if el.tag == W("instrText"):
                if stack is not None and depth == 0 and not inside and (el.text or "").strip().upper().startswith("TOC"):
                    inside, touched = True, True
                continue
            t = el.get(W("fldCharType"))
            if t == "begin" and inside:
                depth += 1
            elif t == "end" and inside:
                if depth == 0:
                    inside = False
                    touched = True
                else:
                    depth -= 1
        if touched:
            ids.add(b.id)
    return ids


def emphasis(st: Styles, p, body_size):
    props = run_props(st, p)
    n = sum(x[0] for x in props) or 1
    bold = sum(x[0] for x in props if x[1]) / n >= 0.6
    size = sum(x[0] * x[2] for x in props) / n if props else body_size
    hei = any((x[3] or "").lower().startswith(HEI) or (x[4] or "").lower().startswith(HEI) for x in props)
    outline = st.outline_level(p)
    return {"bold": bold, "size": round(size, 1), "hei": hei, "outline": outline,
            "emph": bold or size >= body_size + 1 or hei or outline is not None}


def jc_of(st, p):
    e = st.ppr_lookup(p, "jc")
    return wval(e, "left") if e is not None else "left"


def classify(doc) -> Structure:
    S = Structure()
    st = Styles(doc.styles.element)
    num = Numbering(doc, st)
    body = doc.element.body

    for bid, el in label_blocks(body):
        if el.tag == W("tbl"):
            b = Block(bid, el, "tbl", "")
        elif el.tag == W("sdt"):
            b = Block(bid, el, "toc", squash("".join(t.text or "" for t in el.iter(W("t"))))[:40])
        else:
            lab = num.label(el)
            txt = ptext(el).strip(" \t　\xa0")
            b = Block(bid, el, "p", txt)
            b.info["numlabel"] = lab
        S.blocks.append(b)
        S.by_id[bid] = b
    blocks = S.blocks

    # 正文字号：长段落的众数
    sizes = Counter()
    for b in blocks:
        if b.kind == "p" and len(b.text) > 60:
            for n, _, sz, _, _ in run_props(st, b.el):
                sizes[sz] += n
    S.body_size = sizes.most_common(1)[0][0] if sizes else 12.0

    for b in blocks:
        if b.kind == "p":
            b.info.update(emphasis(st, b.el, S.body_size))
            b.info["jc"] = jc_of(st, b.el)

    # ---- 旧目录 ----
    toc_ids = toc_field_ranges(blocks)
    for b in blocks:
        if b.kind == "toc" or b.id in toc_ids:
            b.role = "toc_old"

    def title_kind(b):
        if b.kind != "p" or b.role == "toc_old" or not b.text:
            return None, None
        s = squash(b.text).lower().rstrip(":：")
        if len(s) > 30 or has_drawing(b.el):
            return None, None
        if s in FRONT_TITLES:
            return "front", FRONT_TITLES[s]
        if s in BACK_TITLES:
            return "back", BACK_TITLES[s]
        for rx, k in BACK_RE:
            if rx.match(b.text.strip()) and (b.info.get("emph") or b.info.get("jc") == "center"):
                return "back", k
        return None, None

    for b in blocks:
        part, k = title_kind(b)
        if part:
            b.role, b.info["title_part"], b.info["title_kind"] = "title", part, k

    # 手工目录：目录标题之后连续的目录行
    for i, b in enumerate(blocks):
        if b.role == "title" and b.info["title_kind"] == "toc":
            for c in blocks[i + 1:]:
                if c.role == "toc_old":
                    continue
                if c.kind == "p" and (is_empty_para(c.el) or TOC_LINE.search(ptext(c.el))):
                    c.role = "toc_old"
                    continue
                break

    # ---- 标题候选 ----
    def heading_match(b):
        if b.kind != "p" or b.role or not b.text or has_drawing(b.el) or has_math(b.el):
            return None
        full = (b.info.get("numlabel") or "") + ("" if not b.info.get("numlabel") else " ") + b.text
        if len(full) > 50:
            return None
        core = full.rstrip("。.")
        if re.search(r"[，,；;。]", core[:-1] if len(core) > 1 else core):
            return None
        for typ, rx, strong in HEADING_PATTERNS:
            m = rx.match(full)
            if not m:
                continue
            if not strong and not b.info["emph"]:
                return None
            if strong and typ in ("D2", "D3", "D4") and not b.info["emph"] and len(full) > 30:
                return None
            g = m.groups()
            title = g[-1].strip()
            nums = [cn2int(x) for x in g[:-2]] if typ not in ("zhang", "jie") else [cn2int(g[0])]
            prefix = full[: m.start(len(g))]
            return {"type": typ, "nums": nums, "prefix": prefix.strip(), "gap": g[-2], "title": title,
                    "cn": bool(re.match(rf"^第?\s*{CN_NUM}", full)) and typ in ("zhang", "jie", "CN_DUN", "CN_PAREN")}
        if b.info.get("outline") and b.info["outline"] <= 4:
            return {"type": None, "nums": [], "prefix": "", "gap": "", "title": b.text, "cn": False}
        return None

    cands = {}
    for b in blocks:
        m = heading_match(b)
        if m:
            cands[b.id] = m
            b.info["hm"] = m

    # 封面 / 前置 / 正文 / 后置 分界
    idx = {b.id: i for i, b in enumerate(blocks)}
    front_titles = [b for b in blocks if b.role == "title" and b.info["title_part"] == "front"]
    first_front = idx[front_titles[0].id] if front_titles else None
    last_front = idx[front_titles[-1].id] if front_titles else -1
    after_front = max(last_front, max([idx[b.id] for b in blocks if b.role == "toc_old"], default=-1))
    present = [cands[b.id]["type"] for b in blocks[after_front + 1:] if b.id in cands and cands[b.id]["type"]]
    top_type = min(present, key=TYPE_RANK.index) if present else None
    body_start = None
    for b in blocks[after_front + 1:]:
        if b.id in cands and (cands[b.id]["type"] == top_type or (cands[b.id]["type"] is None and b.info.get("outline") == 1)):
            body_start = idx[b.id]
            break
        if b.kind == "p" and squash(b.text) in UNNUMBERED_CHAPTERS and b.info.get("emph"):
            body_start = idx[b.id]
            break
    if body_start is None:
        raise_no_body(S)
    back_start = len(blocks)
    for b in blocks[body_start + 1:]:
        if b.role == "title" and b.info["title_part"] == "back":
            back_start = idx[b.id]
            break
    # 正文区里被误认为前置标题的（如正文里单独一行「目录」），改回普通段落
    for b in blocks[body_start:]:
        if b.role == "title" and b.info["title_part"] == "front":
            b.role = None
    cover_end = first_front if first_front is not None else body_start
    for i, b in enumerate(blocks):
        b.part = "cover" if i < cover_end else "front" if i < body_start else "body" if i < back_start else "back"
    S.parts = {"cover_end": cover_end, "body_start": body_start, "back_start": back_start}
    for b in blocks:
        if b.part == "cover" and b.role in ("title", "toc_old"):
            b.role = None

    # ---- 层级 ----
    body_blocks = [b for b in blocks if b.part == "body"]
    types = sorted({cands[b.id]["type"] for b in body_blocks if b.id in cands and cands[b.id]["type"]}, key=TYPE_RANK.index)
    level_of = {t: i + 1 for i, t in enumerate(types)}
    for t, lv in level_of.items():
        S.heading_types[lv] = t
    for b in body_blocks:
        m = cands.get(b.id)
        if m is None:
            if b.kind == "p" and squash(b.text) in UNNUMBERED_CHAPTERS and b.info.get("emph") and not b.role:
                b.role, b.level = "heading1", 1
                b.info["hm"] = {"type": None, "nums": [], "prefix": "", "gap": "", "title": b.text, "cn": False,
                                "unnumbered": True}
            continue
        lv = level_of.get(m["type"]) if m["type"] else b.info.get("outline")
        if not lv:
            continue
        if lv > 4:
            S.issue(b.id, f"「{b.text[:20]}」的层级超过四级，按正文处理")
            continue
        b.role, b.level = f"heading{lv}", lv
        if b.text.endswith(("。", ".")) and not b.text.endswith(".."):
            S.issue(b.id, f"标题末尾有句号：「{b.text}」（未改动，请自行决定是否删去）")
    # 后置部分的附录小标题 A.1
    for b in blocks:
        if b.part == "back" and b.kind == "p" and not b.role and b.info.get("emph") and len(b.text) <= 40:
            m = APPX_SUB.match(b.text)
            if m:
                b.role, b.level = ("heading3" if m.group(3) else "heading2"), (3 if m.group(3) else 2)
                b.info["appendix_sub"] = True

    _check_heading_numbers(S, body_blocks)

    # ---- 图、表、公式、注、关键词、参考文献 ----
    _figures_tables(S, st)
    _equations(S)
    in_refs = False
    for b in blocks:
        if b.role == "title":
            in_refs = b.info.get("title_kind") == "references"
            continue
        if b.role or b.kind != "p":
            continue
        if b.part == "cover":
            b.role = "keep"
            continue
        if is_empty_para(b.el):
            b.role = "empty"
            b.info["page_break"] = has_page_break(b.el)
            continue
        if KW_RE.match(b.text):
            b.role = "keywords"
        elif in_refs and b.part == "back":
            b.role = "reference"
        elif has_drawing(b.el) and len(squash(b.text)) > 4:
            b.role = "body"
        else:
            b.role = "body"
    for b in blocks:
        if b.kind == "tbl" and b.role is None:
            b.role = "keep" if b.part == "cover" else "table_other"
        if b.kind == "toc" and b.role is None:
            b.role = "toc_old"
        b.auto_role = b.role

    _check_refs(S)
    for b in blocks:
        if b.part in ("front", "body", "back") and b.kind == "p" and b.role not in ("empty", "toc_old", "keep") and \
                xp(b.el, ".//w:txbxContent"):
            S.issue(b.id, "段落里有文本框，文本框里的文字不调整格式")
    return S


def raise_no_body(S):
    from docxlib import UserError
    raise UserError("没有找到正文的第一章标题。请确认章标题以「第1章」「第一章」或「1 绪论」这类形式开头，"
                    "或者用 Word 的「标题 1」样式标出章标题，然后重新运行 inspect。")


def _check_heading_numbers(S: Structure, body_blocks):
    """检查字面编号是否连续；全部连续时才允许改成自动编号。"""
    counters = [0, 0, 0, 0, 0]
    ok = True
    have = False
    for b in body_blocks:
        if not (b.role or "").startswith("heading") or b.info.get("appendix_sub"):
            continue
        m = b.info["hm"]
        lv = b.level
        if m.get("unnumbered"):
            continue
        if not m["type"]:
            ok = False
            continue
        have = True
        counters[lv - 1] += 1
        for i in range(lv, 5):
            counters[i] = 0
        expect = counters[lv - 1]
        got = m["nums"][-1] if m["nums"] else None
        if got != expect:
            ok = False
            S.issue(b.id, f"标题编号不连续：「{b.text[:24]}」，按顺序应为第 {expect} 个")
            counters[lv - 1] = got or expect
        if len(m["nums"]) > 1:
            parents = [counters[i] for i in range(len(m["nums"]) - 1)]
            if m["nums"][:-1] != parents:
                ok = False
                S.issue(b.id, f"标题编号与上级不一致：「{b.text[:24]}」")
        if lv > 1 and counters[lv - 2] == 0:
            S.issue(b.id, f"标题层级跳级：「{b.text[:24]}」前面没有上一级标题")
    S.numbering_ok = ok and have


def _figures_tables(S: Structure, st):
    blocks = S.blocks
    n = len(blocks)

    def nb(i, step):
        j = i + step
        while 0 <= j < n and blocks[j].kind == "p" and is_empty_para(blocks[j].el) and not has_page_break(blocks[j].el):
            j += step
        return blocks[j] if 0 <= j < n else None

    def is_fig(b):
        return b is not None and b.kind == "p" and has_drawing(b.el) and len(squash(b.text)) <= 4

    def tbl_kind(b):
        if b.kind != "tbl":
            return None
        if xp(b.el, ".//w:drawing | .//w:pict"):
            return "figure"
        if xp(b.el, ".//m:oMath") and len(xp(b.el, "./w:tr")) <= 2:
            return "equation"
        return "data"

    for i, b in enumerate(blocks):
        if b.part not in ("body", "back", "front") or b.role:
            continue
        if is_fig(b):
            b.role = "figure"
            continue
        if b.kind != "p" or not b.text or len(b.text) > 80:
            continue
        m = CAP_RE.match(b.text)
        if not m:
            continue
        cont, word, lab, title = m.groups()
        kind = "figure" if word in ("图",) or word.lower().startswith("fig") else "table"
        prev, nxt = nb(i, -1), nb(i, 1)
        if kind == "figure":
            adj_ok = is_fig(prev) or (prev is not None and tbl_kind(prev) == "figure")
            wrong = not adj_ok and (is_fig(nxt) or (nxt is not None and tbl_kind(nxt) == "figure"))
        else:
            adj_ok = nxt is not None and nxt.kind == "tbl"
            wrong = not adj_ok and prev is not None and prev.kind == "tbl"
        if not (adj_ok or wrong):
            if "，" in b.text or "。" in b.text or len(b.text) > 40 or b.info.get("jc") != "center":
                continue
        ch, num, sep = parse_label(lab)
        b.role = "figure_caption" if kind == "figure" else "table_caption"
        b.info["cap"] = {"kind": "图" if kind == "figure" else "表", "word": word, "label": re.sub(r"\s", "", lab),
                         "chapter": ch, "n": num, "sep": sep, "cont": bool(cont), "title": title.strip(),
                         "en": word.lower() in ("figure", "fig.", "table")}
        S.captions.append(b)
        if wrong:
            S.issue(b.id, f"「{b.text[:20]}」的位置不对：{'图题应在图的下方' if kind == 'figure' else '表题应在表格上方'}（未移动，请手工调整）")
        elif not adj_ok:
            S.issue(b.id, f"「{b.text[:20]}」附近没有找到对应的{'图片' if kind == 'figure' else '表格'}")
        if kind == "table" and adj_ok:
            nxt.role = "table_data"
            nxt.info["caption"] = b.id
        if kind == "figure" and adj_ok and prev.kind == "tbl":
            prev.role = "table_figure"

    for i, b in enumerate(blocks):
        if b.kind == "tbl" and b.role is None and b.part != "cover":
            k = tbl_kind(b)
            if k == "figure":
                b.role = "table_figure"
            elif k == "equation":
                b.role = "table_equation"
                S.issue(b.id, "公式放在表格里排版，未改动")
            else:
                b.role = "table_other"
                S.issue(b.id, "这张表格前面没有表题，未改成三线表")
        if b.kind == "tbl" and b.role == "table_data":
            b.info["header_rows"] = header_rows(b.el)

    # 表注、图注
    for i, b in enumerate(blocks):
        if b.role in ("table_data", "table_other", "figure_caption", "table_figure", "figure"):
            j = i + 1
            while j < n and blocks[j].kind == "p" and not blocks[j].role and blocks[j].text and NOTE_RE.match(blocks[j].text):
                blocks[j].role = "table_note"
                j += 1

    # 图题编号检查
    for kind in ("图", "表"):
        caps = [c for c in S.captions if c.info["cap"]["kind"] == kind and not c.info["cap"]["cont"]]
        seps = Counter(c.info["cap"]["sep"] for c in caps)
        if len(seps) > 1:
            main = seps.most_common(1)[0][0]
            for c in caps:
                if c.info["cap"]["sep"] != main:
                    S.issue(c.id, f"「{c.text[:16]}」编号写法与其他{kind}题不一致（在排版方案里设置 caption.separator 可以统一）")
        seen = defaultdict(list)
        for c in caps:
            seen[c.info["cap"]["chapter"]].append(c)
        for ch, lst in seen.items():
            for k, c in enumerate(lst, 1):
                if c.info["cap"]["n"] != k:
                    S.issue(c.id, f"{kind}号不连续：「{c.text[:16]}」，按顺序应为第 {k} 个")
                    break
        dup = Counter((c.info["cap"]["chapter"], c.info["cap"]["n"]) for c in caps)
        for c in caps:
            if dup[(c.info["cap"]["chapter"], c.info["cap"]["n"])] > 1:
                S.issue(c.id, f"{kind}号重复：「{c.text[:16]}」")
    _check_caption_chapter(S)


def _check_caption_chapter(S):
    chap = None
    for b in S.blocks:
        if b.role == "heading1" and b.info.get("hm") and b.info["hm"]["nums"]:
            chap = b.info["hm"]["nums"][0]
        if b.role in ("figure_caption", "table_caption") and isinstance(b.info["cap"]["chapter"], int) and chap:
            if b.info["cap"]["chapter"] != chap and b.part == "body":
                S.issue(b.id, f"「{b.text[:16]}」位于第 {chap} 章，编号却是第 {b.info['cap']['chapter']} 章")


def header_rows(tbl):
    """表头行数：标了「重复标题行」的行；否则第一行及其纵向合并覆盖到的行。"""
    rows = xp(tbl, "./w:tr")
    marked = 0
    for r in rows:
        if xp(r, "./w:trPr/w:tblHeader[not(@w:val='0') and not(@w:val='false')]"):
            marked += 1
        else:
            break
    if marked:
        return marked

    def grid(r):
        out, c = {}, 0
        for tc in xp(r, "./w:tc"):
            span = int(wval(tc.find(f"{W('tcPr')}/{W('gridSpan')}"), "1") or 1)
            vm = tc.find(f"{W('tcPr')}/{W('vMerge')}")
            out[c] = None if vm is None else (wval(vm, "continue"))
            c += span
        return out
    if not rows:
        return 0
    g0 = grid(rows[0])
    h = 1
    for col, v in g0.items():
        if v == "restart":
            k = 1
            while k < len(rows) and grid(rows[k]).get(col) == "continue":
                k += 1
            h = max(h, k)
    return min(h, max(1, len(rows) - 1))


def _equations(S: Structure):
    blocks = S.blocks
    for i, b in enumerate(blocks):
        if b.kind != "p" or b.role or b.part not in ("body", "back", "front") or not has_math(b.el):
            continue
        t = squash(b.text)
        m = EQ_NUM_RE.search(b.text)
        rest = squash(b.text[: m.start()]) if m else t
        if rest:
            continue  # 行内公式，按正文处理
        b.role = "equation"
        b.info["eq_num"] = re.sub(r"\s", "", m.group(1)) if m else None
        b.info["eq_raw"] = m.group(0).strip() if m else None
        if not m:
            j = i + 1
            while j < len(blocks) and blocks[j].kind == "p" and is_empty_para(blocks[j].el):
                j += 1
            if j < len(blocks) and blocks[j].kind == "p" and not blocks[j].role and not has_math(blocks[j].el):
                m2 = EQ_NUM_RE.fullmatch(blocks[j].text.strip()) if blocks[j].text else None
                if m2 and EQ_NUM_RE.search(blocks[j].text).start() == 0:
                    blocks[j].role = "equation_number"
                    blocks[j].info["of"] = b.id
                    b.info["eq_num"] = re.sub(r"\s", "", m2.group(1))
                    b.info["eq_raw"] = blocks[j].text.strip()
                    b.info["num_block"] = blocks[j].id
        S.equations.append(b)
    chap = None
    seen = defaultdict(int)
    for b in blocks:
        if b.role == "heading1" and b.info.get("hm") and b.info["hm"]["nums"]:
            chap = b.info["hm"]["nums"][0]
        if b.role != "equation":
            continue
        if not b.info["eq_num"]:
            S.issue(b.id, f"{'第 %s 章' % chap if chap else ''}有一个独立公式没有编号（未补编号，如需编号请手工添加）")
            continue
        ch, n, sep = parse_label(b.info["eq_num"])
        b.info["eq"] = {"chapter": ch, "n": n, "sep": sep}
        key = ch if ch is not None else "_"
        seen[key] += 1
        if n != seen[key]:
            S.issue(b.id, f"公式编号不连续：({b.info['eq_num']})，按顺序应为第 {seen[key]} 个")
            seen[key] = n or seen[key]


def _check_refs(S: Structure):
    caps = {(c.info["cap"]["kind"], c.info["cap"]["chapter"], c.info["cap"]["n"]) for c in S.captions}
    eqs = {(b.info["eq"]["chapter"], b.info["eq"]["n"]) for b in S.equations if b.info.get("eq")}
    for b in S.blocks:
        if b.role not in ("body", "table_note", "keywords") or b.kind != "p":
            continue
        for m in REF_RE.finditer(b.text):
            ch, n, _ = parse_label(m.group(2))
            if n is None:
                continue
            if (m.group(1), ch, n) not in caps:
                S.issue(b.id, f"正文提到「{m.group(0)}」，但文中没有这个{m.group(1)}")
        for m in EQREF_RE.finditer(b.text):
            ch, n, _ = parse_label(m.group(2))
            if n is not None and (ch, n) not in eqs:
                S.issue(b.id, f"正文提到「{m.group(0)}」，但文中没有这个公式编号")


# ----------------------------------------------------------------------
# 用户改动
# ----------------------------------------------------------------------

ROLES = {"title", "title_noToc", "heading1", "heading2", "heading3", "heading4", "body", "keywords", "figure",
         "figure_caption", "table_caption", "table_note", "equation", "equation_number", "reference", "toc_old", "keep",
         "empty", "table_data", "table_other"}


def apply_overrides(S: Structure, roles: dict, tables: dict):
    from docxlib import UserError
    for bid, role in (roles or {}).items():
        if bid.startswith("_"):
            continue
        b = S.by_id.get(bid)
        if b is None:
            raise UserError(f"排版方案 roles 里的「{bid}」在论文里不存在，请对照结构概览.md 里的编号。")
        if role not in ROLES:
            raise UserError(f"排版方案 roles 里「{bid}」的值「{role}」不认识。可用的值：{'、'.join(sorted(ROLES))}")
        b.role = role
        if role.startswith("heading"):
            b.level = int(role[-1])
            if "hm" not in b.info:
                b.info["hm"] = {"type": None, "nums": [], "prefix": "", "gap": "", "title": b.text, "cn": False}
        if role in ("figure_caption", "table_caption") and "cap" not in b.info:
            m = CAP_RE.match(b.text)
            if not m:
                raise UserError(f"「{bid}」不是以「图/表+编号」开头，不能设为题注。")
            ch, n, sep = parse_label(m.group(3))
            b.info["cap"] = {"kind": "图" if role == "figure_caption" else "表", "word": m.group(2),
                             "label": re.sub(r"\s", "", m.group(3)), "chapter": ch, "n": n, "sep": sep,
                             "cont": bool(m.group(1)), "title": m.group(4).strip(), "en": False}
            S.captions.append(b)
    for bid, how in (tables or {}).items():
        if bid.startswith("_"):
            continue
        b = S.by_id.get(bid)
        if b is None or b.kind != "tbl":
            raise UserError(f"排版方案 tables 里的「{bid}」不是表格编号（表格编号以 T 开头）。")
        if how not in ("three_line", "keep"):
            raise UserError(f"排版方案 tables 里「{bid}」只能写 \"three_line\" 或 \"keep\"。")
        b.role = "table_data" if how == "three_line" else "table_other"
        if how == "three_line":
            b.info["header_rows"] = header_rows(b.el)
    S.captions.sort(key=lambda c: S.blocks.index(c))
