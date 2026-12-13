"""提纲对照：从当年申请书模板读出固定提纲标题和填写说明，与初稿比对缺失、改名、顺序、括号文字、残留说明。"""
from __future__ import annotations

import difflib
import re

from textcheck import norm_ws

# 编号写法 → 类型名（级别按模板里第一次出现的先后决定）
PREFIXES = [
    ("第一章", r"第[一二三四五六七八九十百\d]+[章部篇节]"),
    ("一、", r"[一二三四五六七八九十]+[、．.]"),
    ("（一）", r"[（(][一二三四五六七八九十]+[）)]"),
    ("1.1", r"\d+\.\d+(?:\.\d+)*[.、]?"),
    ("1.", r"\d+[、．.](?!\d)"),
    ("（1）", r"[（(]\d+[）)]"),
    ("①", r"[①-⑳]"),
    ("A.", r"[A-H][.、]"),
]
PREFIX_RE = re.compile(r"^\s*(?:" + "|".join(f"(?P<p{i}>{p})" for i, (_, p) in enumerate(PREFIXES)) + r")\s*")
PAREN_RE = re.compile(r"[（(][^（）()]*[）)]|【[^【】]*】|\[[^\[\]]*\]")
INSTR_WORDS = re.compile(r"请|须|应当|填写|撰写|说明|参照|按照|不超过|字以[内下]|建议|注[:：]|提示|示例|例如")
DELETE_HINT = re.compile(r"(?:删除|删去|删掉)[^。；;\n]{0,24}(?:蓝色|提示|说明|填写|括号)|(?:蓝色|提示文字|填写说明|说明文字)[^。；;\n]{0,24}(?:删除|删去|删掉)")
KEEP_HINT = re.compile(r"(?:勿|不要|不得|不能|不可|切勿)[^。；;\n]{0,4}(?:删除|删改|改动|修改|更改|调整)[^。；;\n]{0,24}(?:标题|提纲)")
NEG = re.compile(r"(?:勿|不要|不得|不能|不可|切勿)[^。；;\n]{0,4}$")


def prefix_of(text: str) -> tuple[str | None, str]:
    m = PREFIX_RE.match(text)
    if not m:
        return None, text.strip()
    kind = next(PREFIXES[i][0] for i in range(len(PREFIXES)) if m.group(f"p{i}"))
    return kind, text[m.end():].strip()


def squash(s: str) -> str:
    return re.sub(r"[\s　:：。.，,;；]+", "", s or "")


def core_of(text: str) -> str:
    """提纲标题的「主体」：去掉编号、括号里的提示和末尾冒号。"""
    _, rest = prefix_of(norm_ws(text))
    prev = None
    while prev != rest:
        prev, rest = rest, PAREN_RE.sub("", rest)
    return squash(rest)


def parens_of(text: str) -> str:
    _, rest = prefix_of(norm_ws(text))
    return squash("".join(PAREN_RE.findall(rest)))


def _is_heading(p: dict) -> bool:
    flat = p["flat"]
    if p["in_table"] and len(flat) > 40:
        return False
    if p["chars"] and p["blue_chars"] >= 0.6 * p["chars"]:
        return False
    core = core_of(flat)
    if not core or len(core) > 40 or re.search(r"[。；;]$", flat.rstrip("）)")):
        return False
    if INSTR_WORDS.match(core) or core.startswith(("请", "注")):
        return False
    if p["level"]:
        return True
    kind, _ = prefix_of(flat)
    if kind and kind not in ("A.",):
        return len(core) <= 30
    return p["bold"] and len(core) <= 24


def _is_instruction(p: dict, heading: bool) -> bool:
    if heading:
        return False
    flat = p["flat"]
    if p["chars"] and p["blue_chars"] >= 0.5 * p["chars"]:
        return True
    if re.fullmatch(r"[（(【\[].*[）)】\]]", flat):
        return True
    return bool(re.match(r"^(?:填写说明|撰写说明|注[:：]|说明[:：]|提示[:：]|【说明】|【提示】)", flat)) or \
        bool(re.match(r"^请(?:在此|于此|按|根据|参照|围绕|结合|填写|简要|重点|分别|逐项|阐述|说明|列出)", flat))


def read_template(t: dict) -> dict:
    """t 是 docread.read_docx 的结果。"""
    heads, instr = [], []
    kinds_order: list[str] = []
    full = "\n".join(p["text"] for p in t["paras"])
    for p in t["paras"]:
        h = _is_heading(p)
        if h:
            kind, _ = prefix_of(p["flat"])
            if kind and kind not in kinds_order:
                kinds_order.append(kind)
            # 标题段里的蓝色括号说明：标题保留，蓝色部分另记为说明
            heads.append({"i": p["i"], "text": p["flat"], "core": core_of(p["flat"]), "parens": parens_of(p["flat"]),
                          "kind": kind, "outline": p["level"], "blue": p["blue_segs"]})
        elif _is_instruction(p, h):
            instr.append({"i": p["i"], "text": p["flat"], "blue": p["chars"] and p["blue_chars"] >= 0.5 * p["chars"]})
        elif p["blue_segs"]:
            for s in p["blue_segs"]:
                if len(squash(s)) >= 6:
                    instr.append({"i": p["i"], "text": norm_ws(s), "blue": True})
    # 去掉重复标题（模板里常有目录式重复）
    seen, uniq = set(), []
    for h in heads:
        if h["core"] in seen:
            continue
        seen.add(h["core"])
        uniq.append(h)
    for h in uniq:
        if h["outline"]:
            h["level"] = h["outline"]
        elif h["kind"]:
            h["level"] = kinds_order.index(h["kind"]) + 1
        else:
            h["level"] = 1
    del_hint = next(_sentences_matching(full, DELETE_HINT), None)
    keep_hint = next(_sentences_matching(full, KEEP_HINT), None)
    return {"heads": uniq, "instr": instr, "delete_hint": del_hint, "keep_hint": keep_hint, "full": full}


def _sentences_matching(text: str, rx):
    for s in re.split(r"(?<=[。；;!！?？])|\n", text):
        m = rx.search(s)
        if m and not (rx is DELETE_HINT and NEG.search(s[:m.start()])):
            yield norm_ws(s)


def _heading_like(p: dict) -> bool:
    core = core_of(p["flat"])
    if not core or len(core) > 40 or re.search(r"[。；;]$", p["flat"]):
        return False
    kind, _ = prefix_of(p["flat"])
    return bool(p["level"] or kind or p["bold"])


def compare(tpl: dict, d: dict) -> dict:
    """返回提纲对照结果：每个模板标题对应初稿的哪一段、状态。"""
    paras = d["paras"]
    by_core: dict[str, list[dict]] = {}
    for p in paras:
        c = core_of(p["flat"])
        if c and len(c) <= 60:
            by_core.setdefault(c, []).append(p)
    used: set[int] = set()
    rows = []
    for h in tpl["heads"]:
        cand = [p for p in by_core.get(h["core"], []) if p["i"] not in used]
        if cand:
            p = cand[0]
            used.add(p["i"])
            rows.append({"head": h, "para": p, "status": "found"})
        else:
            rows.append({"head": h, "para": None, "status": "missing"})
    # 第二轮：相似标题视为改名
    pool = [p for p in paras if p["i"] not in used and _heading_like(p)]
    for r in rows:
        if r["status"] != "missing":
            continue
        best, score = None, 0.0
        for p in pool:
            if p["i"] in used:
                continue
            c = core_of(p["flat"])
            s = difflib.SequenceMatcher(None, r["head"]["core"], c).ratio()
            if s > score:
                best, score = p, s
        if best is not None and score >= 0.6:
            used.add(best["i"])
            r.update(para=best, status="renamed", score=score)
    # 括号文字、编号
    for r in rows:
        if r["para"] is None:
            continue
        h, p = r["head"], r["para"]
        r["paren_changed"] = bool(h["parens"]) and parens_of(p["flat"]) != h["parens"]
        kind, _ = prefix_of(p["flat"])
        hp = re.match(PREFIX_RE, h["text"])
        pp = re.match(PREFIX_RE, p["flat"])
        r["prefix_changed"] = bool(h["kind"]) and (kind != h["kind"] or squash(hp.group(0) if hp else "") != squash(pp.group(0) if pp else ""))
    # 顺序：取最长递增子序列，其余为顺序不对
    found = [(k, r["para"]["i"]) for k, r in enumerate(rows) if r["para"] is not None]
    keep = _lis([i for _, i in found])
    keep_idx = {found[k][0] for k in keep}
    for k, r in enumerate(rows):
        r["out_of_order"] = r["para"] is not None and k not in keep_idx
    return {"rows": rows}


def _lis(seq: list[int]) -> list[int]:
    """最长递增子序列的下标。"""
    if not seq:
        return []
    import bisect
    tails, tails_idx, prev = [], [], [-1] * len(seq)
    for i, x in enumerate(seq):
        j = bisect.bisect_left(tails, x)
        if j == len(tails):
            tails.append(x)
            tails_idx.append(i)
        else:
            tails[j] = x
            tails_idx[j] = i
        prev[i] = tails_idx[j - 1] if j else -1
    out, k = [], tails_idx[-1]
    while k >= 0:
        out.append(k)
        k = prev[k]
    return out[::-1]


def leftover_instructions(tpl: dict | None, d: dict) -> list[dict]:
    """初稿里残留的模板填写说明（逐条对照模板原文）。"""
    if not tpl:
        return []
    hits, seen = [], set()
    for ins in tpl["instr"]:
        s = squash(ins["text"])
        if len(s) < 6:
            continue
        for p in d["paras"]:
            body = squash(p["text"])
            if _contains(body, s) and (ins["i"], p["i"]) not in seen:
                seen.add((ins["i"], p["i"]))
                hits.append({"para": p, "text": ins["text"], "blue": ins["blue"]})
                break
    return hits


def _contains(body: str, s: str) -> bool:
    if len(s) <= 16:
        return s in body
    if s in body:
        return True
    chunks = [s[k:k + 10] for k in range(0, len(s) - 9, 5)]
    got = sum(1 for c in chunks if c in body)
    return got >= max(2, 0.5 * len(chunks))


PLACEHOLDER = re.compile(r"请在此(?:处)?(?:填写|输入|撰写)|此处(?:填写|输入|撰写)|在此(?:处)?键入|单击(?:或点击)?此处|"
                         r"X{3,}|×{3,}|Ｘ{3,}|【请[^】]*】|【待填写[^】]*】|"
                         r"[（(]请(?:在此|填写|输入|注明|列出|简述|简要|根据|按照?|参照|删除)[^）)]{0,40}[）)]")


def placeholders(d: dict, skip: set[int]) -> list[dict]:
    out = []
    for p in d["paras"]:
        if p["i"] in skip:
            continue
        m = PLACEHOLDER.search(p["text"])
        if m:
            out.append({"para": p, "text": m.group(0)})
    return out


def blue_text(d: dict, skip: set[int], heading_paras: set[int]) -> list[dict]:
    out = []
    for p in d["paras"]:
        if p["i"] in skip or p["i"] in heading_paras:
            continue
        segs = [s for s in p["blue_segs"] if len(squash(s)) >= 4]
        if segs:
            out.append({"para": p, "text": max(segs, key=len)})
    return out


def draft_headings(d: dict) -> list[dict]:
    """没有模板时：初稿里看起来像提纲标题的段落。"""
    return [p for p in d["paras"] if _is_heading(p)]
