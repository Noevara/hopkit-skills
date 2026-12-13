"""投稿前格式自查：对照期刊作者指南，检查稿件的字数、摘要、关键词、图表、结构、必需声明和参考文献格式，生成检查清单。

  check  <稿件.docx|.tex> [--guidelines 作者指南.txt] [--out 结果目录]

只读取稿件和作者指南，不修改原文件；结果仅供参考，以期刊官方作者指南为准，不替作者选刊。
"""

from __future__ import annotations

import argparse
import re
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import zy_privacy as zp  # noqa: E402

REPORT_NAME = "投稿前检查清单.md"
CJK = r"㐀-䶿一-鿿豈-﫿"
NUM = r"(\d{1,3}(?:,\d{3})+|\d+)"

GENERIC = {"abstract_en": 250, "abstract_zh": 300, "kw_min": 4, "kw_max": 8, "dpi": 300}


class UserError(Exception):
    pass


# ---------------------------------------------------------------- 文本工具

def norm_ws(s: str) -> str:
    return re.sub(r"\s+", " ", s or "").strip()


def count_words(text: str) -> tuple[int, int]:
    """返回（英文词数, 中文字数）。英文按空格/标点分词，中文逐字计。"""
    cjk = len(re.findall(f"[{CJK}]", text))
    rest = re.sub(f"[{CJK}]", " ", text)
    en = len(re.findall(r"[A-Za-z0-9]+(?:['’.\-][A-Za-z0-9]+)*", rest))
    return en, cjk


def total_words(text: str) -> int:
    en, zh = count_words(text)
    return en + zh


def snippet(s: str, n: int = 40) -> str:
    s = norm_ws(s).replace("|", "/")
    return s if len(s) <= n else s[:n] + "…"


def to_int(s: str) -> int:
    return int(s.replace(",", ""))


# ---------------------------------------------------------------- 章节识别

SECTIONS = {
    "abstract": r"abstract|summary|摘\s*要",
    "keywords": r"key\s*words?|index\s+terms|关\s*键\s*词|关键字",
    "introduction": r"introduction|background|引\s*言|绪\s*论|前\s*言",
    "methods": r"(?:[a-z ]+ )?methods?|methodology|experimental(?: section| details| procedures?)?|方\s*法|实验(?:部分|方法)?",
    "results": r"results?(?: and discussion)?|结\s*果(?:与讨论)?",
    "discussion": r"(?:results and )?discussion|讨\s*论",
    "conclusion": r"conclusions?(?: and outlook| and perspectives?)?|concluding remarks|summary and conclusions?|结\s*论|结\s*语",
    "acknowledgements": r"acknowledge?ments?|致\s*谢",
    "references": r"references?(?: and notes)?|bibliography|literature cited|works cited|参\s*考\s*文\s*献",
}
SECTION_LABEL = {
    "title": "标题", "abstract": "摘要（Abstract）", "keywords": "关键词（Keywords）",
    "introduction": "引言（Introduction）", "methods": "方法（Methods）", "results": "结果（Results）",
    "discussion": "讨论（Discussion）", "conclusion": "结论（Conclusion）",
    "acknowledgements": "致谢（Acknowledgements）", "references": "参考文献（References）",
}
NUMBER_PREFIX = r"^\s*(?:\d+(?:\.\d+)*[.、)）]?|(?:[IVXivx]+|[A-Z])[.、)）]|[一二三四五六七八九十]+[、.．]|第[一二三四五六七八九十\d]+[章节])\s*"


def strip_heading(text: str) -> str:
    t = norm_ws(text)
    t = re.sub(NUMBER_PREFIX, "", t)
    return re.sub(r"[\s:：.。]+$", "", t).strip().lower()


def section_of(text: str) -> str | None:
    """标题文字属于哪个标准章节（只认整行就是章节名的情况）。"""
    h = strip_heading(text)
    if not h or len(h) > 60:
        return None
    for key, pat in SECTIONS.items():
        if re.fullmatch(f"(?:{pat})", h):
            return key
    return None


def looks_like_heading(text: str) -> bool:
    t = norm_ws(text)
    if not t or len(t) > 90 or re.search(r"[.。;；,，]$", t):
        return False
    if section_of(t):
        return True
    words = len(t.split()) if not re.search(f"[{CJK}]", t) else len(t) // 2
    if words > 14:
        return False
    if re.match(r"^(?:\d+(?:\.\d+)*\.?|[一二三四五六七八九十]+[、.．]|第[一二三四五六七八九十\d]+[章节])\s*\S", t):
        return not re.match(r"^\d+(?:\.\d+)?\s*(?:mol|%|mA|V|nm|°|mg|g|mL|K)\b", t)
    return bool(re.search(r"[A-Z]{3,}", t)) and t.upper() == t and words <= 8


# ---------------------------------------------------------------- 读稿件

def read_docx(path: Path) -> dict:
    try:
        import docx  # python-docx
    except ImportError as e:  # pragma: no cover
        raise UserError("缺少 python-docx。请用技能命令运行（会自动准备环境），或先 pip install python-docx") from e
    try:
        d = docx.Document(str(path))
    except Exception as e:
        raise UserError(f"无法读取 {path.name}：{e}。请确认是 Word 2007 及以后的 .docx（旧版 .doc 请另存为 .docx）") from e
    paras = []
    for p in d.paragraphs:
        text = p.text.replace("\r", "\n")
        if not text.strip():
            continue
        style = (p.style.name if p.style is not None else "") or ""
        heading = None
        if re.match(r"(?i)^(heading|标题)\s*\d", style):
            heading = True
        is_title = style.lower() in ("title", "标题")
        paras.append({"text": text, "heading": heading, "title": is_title})
    extra = {"word_tables": len(d.tables), "images": len(d.inline_shapes)}
    return {"paras": paras, "kind": "docx", "extra": extra}


def _brace_arg(s: str, start: int) -> tuple[str, int]:
    """s[start] 应是 '{'，返回配对大括号里的内容和结束位置。"""
    depth, i = 0, start
    while i < len(s):
        c = s[i]
        if c == "\\":
            i += 2
            continue
        if c == "{":
            depth += 1
        elif c == "}":
            depth -= 1
            if depth == 0:
                return s[start + 1:i], i + 1
        i += 1
    return s[start + 1:], len(s)


def _replace_cmd(s: str, names: str, fn) -> str:
    """把 \\name[可选]{参数} 替换成 fn(参数)。"""
    out, pos = [], 0
    pat = re.compile(rf"\\(?:{names})\*?\s*(?:\[[^\]]*\]\s*)?(?=\{{)")
    while True:
        m = pat.search(s, pos)
        if not m:
            out.append(s[pos:])
            return "".join(out)
        arg, end = _brace_arg(s, m.end())
        out.append(s[pos:m.start()])
        out.append(fn(m, arg))
        pos = end


def tex_plain(s: str) -> str:
    s = re.sub(r"\\(?:cite[a-z]*|ref|eqref|autoref|cref|Cref|label|url|href|footnote)\*?(?:\[[^\]]*\])*\{[^{}]*\}", " ", s)
    for _ in range(3):
        s = re.sub(r"\\[a-zA-Z@]+\*?(?:\[[^\]]*\])?\{([^{}]*)\}", r"\1", s)
    s = re.sub(r"\\[a-zA-Z@]+\*?", " ", s)
    s = s.replace("~", " ").replace("\\\\", " ")
    s = re.sub(r"[{}]", "", s)
    s = re.sub(r"\\.", "", s)
    return s


def read_tex(path: Path) -> dict:
    raw = None
    for enc in ("utf-8", "gbk", "latin-1"):
        try:
            raw = path.read_text(encoding=enc)
            break
        except UnicodeDecodeError:
            continue
    s = re.sub(r"(?<!\\)%.*", "", raw)
    title = ""
    m = re.search(r"\\title\s*(?:\[[^\]]*\])?\s*\{", s)
    if m:
        title, _ = _brace_arg(s, m.end() - 1)
        title = norm_ws(tex_plain(title))
    if "\\begin{document}" in s:
        s = s.split("\\begin{document}", 1)[1]
    s = s.split("\\end{document}", 1)[0]

    cite_keys = []
    for m in re.finditer(r"\\(?:[a-zA-Z]*cite[a-zA-Z]*)\*?(?:\[[^\]]*\])*\{([^}]*)\}", s):
        cite_keys += [k.strip() for k in m.group(1).split(",") if k.strip()]
    extra = {
        "figure_envs": len(re.findall(r"\\begin\{figure\*?\}", s)),
        "table_envs": len(re.findall(r"\\begin\{(?:table|longtable|sidewaystable)\*?\}", s)),
        "images": len(re.findall(r"\\includegraphics", s)),
        "bib_external": None,
        "cite_keys": cite_keys,
        "bib_keys": [k.strip() for k in re.findall(r"\\bibitem\s*(?:\[[^\]]*\])?\{([^}]*)\}", s)],
    }
    # 图表环境、数学公式不计入字数（图注里的 Figure 引用照样保留在 captions 里不计）
    s = re.sub(r"\\begin\{(figure|table|longtable|sidewaystable)\*?\}.*?\\end\{\1\*?\}", "\n\n", s, flags=re.S)
    s = re.sub(r"\\begin\{(equation|align|gather|multline|eqnarray|displaymath)\*?\}.*?\\end\{\1\*?\}", " ", s, flags=re.S)
    s = re.sub(r"\$\$.*?\$\$|\\\[.*?\\\]|(?<!\\)\$.*?(?<!\\)\$|\\\(.*?\\\)", " ", s, flags=re.S)

    H = "\n\n@@H@@{}\n\n"
    s = re.sub(r"\\begin\{abstract\}", H.format("Abstract"), s)
    s = re.sub(r"\\end\{abstract\}", "\n\n", s)
    s = re.sub(r"\\begin\{keywords?\}(.*?)\\end\{keywords?\}",
               lambda m: "\n\nKeywords: " + m.group(1).replace("\\sep", ";") + "\n\n", s, flags=re.S)
    s = _replace_cmd(s, "keywords?|IEEEkeywords", lambda m, a: "\n\nKeywords: " + a + "\n\n")
    s = _replace_cmd(s, "chapter|section|subsection|subsubsection",
                     lambda m, a: H.format(norm_ws(tex_plain(a))))
    s = re.sub(r"\\(?:acknowledgments|acknowledgements|ack)\b", H.format("Acknowledgements"), s)
    s = re.sub(r"\\begin\{(?:acknowledgments|acknowledgements|ack)\}", H.format("Acknowledgements"), s)

    def bib_ext(m):
        extra["bib_external"] = m.group(1) if m.lastindex else "biblatex"
        return H.format("References")
    s = re.sub(r"\\bibliography\{([^}]*)\}", bib_ext, s)
    s = re.sub(r"\\printbibliography(?:\[[^\]]*\])?", bib_ext, s)
    s = re.sub(r"\\begin\{thebibliography\}\{[^}]*\}", H.format("References"), s)
    s = re.sub(r"\\end\{thebibliography\}", "\n\n", s)
    counter = iter(range(1, 100000))
    s = re.sub(r"\\bibitem\s*(?:\[[^\]]*\])?\{[^}]*\}", lambda m: f"\n\n[{next(counter)}] ", s)
    s = re.sub(r"\\(?:maketitle|tableofcontents|newpage|clearpage|appendix|noindent)\b", "\n\n", s)
    s = re.sub(r"\\item\b", "\n", s)

    paras = []
    if title:
        paras.append({"text": title, "heading": False, "title": True})
    for block in re.split(r"\n\s*\n", s):
        if block.startswith("@@H@@"):
            paras.append({"text": block[5:].strip(), "heading": True, "title": False})
            continue
        t = norm_ws(tex_plain(block))
        if t:
            paras.append({"text": t, "heading": False, "title": False})
    return {"paras": paras, "kind": "tex", "extra": extra}


def read_manuscript(path: Path) -> dict:
    suf = path.suffix.lower()
    if suf == ".docx":
        return read_docx(path)
    if suf == ".tex":
        return read_tex(path)
    if suf == ".pdf":
        raise UserError("不支持 PDF。请使用投稿用的 .docx 或 .tex 稿件")
    if suf == ".doc":
        raise UserError("不支持旧版 .doc。请在 Word 里另存为 .docx 后再运行")
    raise UserError(f"不支持的格式 {suf}。请使用 .docx 或 .tex 稿件")


# ---------------------------------------------------------------- 分析稿件

DECLARATIONS = {
    "coi": ("利益冲突声明", r"conflicts?\s+of\s+interests?|competing\s+(?:financial\s+)?interests?|declaration\s+of\s+interests?|利益冲突"),
    "data": ("数据可用性声明", r"data\s+availability|availability\s+of\s+(?:data|materials)|data\s+access(?:ibility)?\s+statement|数据可用性|数据可获得性|数据获取"),
    "ai": ("AI 使用声明", r"generative\s+ai|ai[-\s]assisted|ai[-\s]generated|use\s+of\s+(?:generative\s+)?ai\b|large\s+language\s+models?|chatgpt|\bllms?\b|ai\s*辅助|人工智能辅助|生成式人工智能|生成式\s*ai|ai\s*使用声明"),
    "ethics": ("伦理声明", r"ethic(?:s|al)\s+(?:statement|approval|committee)|informed\s+consent|institutional\s+review\s+board|\birb\b|animal\s+care|伦理|知情同意"),
    "ack": ("致谢", r"acknowledge?ments?|致\s*谢"),
    "contrib": ("作者贡献声明", r"author\s+contributions?|credit\s+author(?:ship)?\s+statement|作者贡献"),
    "funding": ("基金资助", r"\bfunding\b|financial\s+support|funded\s+by|grant\s+(?:no\.?|number)|基金|资助"),
}

FIG_RE = re.compile(r"(?<![A-Za-z])(?:Figures?|Figs?\.?)\s*(\d+)(?:\s*(?:[-–—]|to|and|&|,)\s*(\d+))?", re.I)
FIG_ZH = re.compile(r"图\s*(\d+)")
TAB_RE = re.compile(r"(?<![A-Za-z])Tables?\s*(\d+)(?:\s*(?:[-–—]|to|and|&|,)\s*(\d+))?", re.I)
TAB_ZH = re.compile(r"(?<![发代列外图])表\s*(\d+)")


def _numbers(text: str, rx_list) -> list[int]:
    out = []
    for rx in rx_list:
        for m in rx.finditer(text):
            a = int(m.group(1))
            b = int(m.group(2)) if m.lastindex and m.lastindex >= 2 and m.group(2) else None
            if b and a < b <= a + 20 and re.search(r"[-–—]|to", m.group(0)):
                out.extend(range(a, b + 1))
            else:
                out.append(a)
                if b:
                    out.append(b)
    return [n for n in out if 0 < n < 200]


def item_stats(paras: list[str], rx_list) -> dict:
    order, seen = [], set()
    for t in paras:
        for n in _numbers(t, rx_list):
            if n not in seen:
                seen.add(n)
                order.append(n)
    if not order:
        return {"max": 0, "unique": 0, "missing": [], "order": []}
    mx = max(order)
    return {"max": mx, "unique": len(seen), "missing": [n for n in range(1, mx + 1) if n not in seen], "order": order}


def split_references(texts: list[str]) -> list[str]:
    joined = "\n".join(texts)
    if re.search(r"\[\d+\]", joined):
        parts = re.split(r"(?=\[\d+\])", joined)
    elif re.search(r"(?m)^\s*\d+[.)]\s+\S", joined):
        parts = re.split(r"(?m)(?=^\s*\d+[.)]\s+\S)", joined)
    else:
        parts = texts
    return [norm_ws(p) for p in parts if norm_ws(p)]


CITE_RES = [
    re.compile(r"\[(\s*\d{1,3}(?:\s*[-–—,，]\s*\d{1,3})*\s*)\]"),
    re.compile(r"(?<![A-Za-z])Refs?\.?\s*(\d{1,3}(?:\s*(?:[-–—,]|and)\s*\d{1,3})*)", re.I),
]


def cite_numbers(text: str) -> list[int]:
    out = []
    for rx in CITE_RES:
        for m in rx.finditer(text):
            for piece in re.split(r"\s*(?:[,，]|and)\s*", m.group(1).strip()):
                r = re.match(r"(\d+)\s*[-–—]\s*(\d+)$", piece)
                if r and int(r.group(1)) < int(r.group(2)) <= int(r.group(1)) + 50:
                    out.extend(range(int(r.group(1)), int(r.group(2)) + 1))
                elif piece.isdigit():
                    out.append(int(piece))
    return [n for n in out if n > 0]


def citation_stats(scan: list[str], refs: list[str]) -> dict:
    nums = [re.match(r"^\[?\(?(\d+)", r) for r in refs]
    numbered = bool(refs) and sum(1 for m in nums if m) >= 0.8 * len(refs)
    if not numbered:
        return {"numbered": False}
    listed = [int(m.group(1)) for m in nums if m]
    order, seen = [], set()
    for t in scan:
        for n in cite_numbers(t):
            if n not in seen:
                seen.add(n)
                order.append(n)
    listed_set = set(listed)
    return {"numbered": True, "n_listed": len(listed), "order": order,
            "out_of_range": sorted(n for n in seen if n not in listed_set),
            "uncited": [n for n in listed if n not in seen],
            "in_order": order == sorted(order)}


def compress(nums: list[int]) -> str:
    out, i = [], 0
    while i < len(nums):
        j = i
        while j + 1 < len(nums) and nums[j + 1] == nums[j] + 1:
            j += 1
        out.append(str(nums[i]) if i == j else f"{nums[i]}–{nums[j]}")
        i = j + 1
    return "、".join(out)


def analyze_reference(ref: str) -> dict:
    marker = "作者-年份（无编号）"
    if re.match(r"^\[\d+\]", ref):
        marker = "[n]"
    elif re.match(r"^\d+\.\s", ref):
        marker = "n."
    elif re.match(r"^\(?\d+\)", ref):
        marker = "(n)"
    body = re.sub(r"^(?:\[\d+\]|\(?\d+[.)])\s*", "", ref)
    letters = len(re.findall(f"[A-Za-z{CJK}]", body))
    placeholder = "..." in body or "…" in body or letters < 8

    years = list(re.finditer(r"(?<!\d)(?:19|20)\d{2}[a-z]?(?!\d)", body))
    year_pos = None
    if years:
        year_pos = "靠前（作者后）" if years[0].start() < len(body) * 0.45 else "靠后（末尾）"
    has_author = bool(
        re.search(r"[A-Z][A-Za-z'\-]+,\s*(?:[A-Z]\.\s*-?)+", body)
        or re.search(r"(?:^|[,;]\s*|and\s+)(?:[A-Z]\.\s*-?){1,3}\s*[A-Z][a-z]+", body)
        or re.search(r"(?:^|[,;]\s*)[A-Z][A-Za-z'\-]+\s+[A-Z]{1,3}(?:[,.;]|\s+(?:and|et)\b)", body)
        or re.search(r"et\s+al\.?|等\.?", body)
        or re.match(rf"^[{CJK}]{{2,4}}[,，、\s]", body)
    )
    gb = re.search(r"\[(J|M|C|D|R|S|P|N|EB/OL|Z)\]", body)
    if gb:
        rtype = {"J": "期刊文章", "M": "图书", "C": "会议论文", "D": "学位论文", "R": "报告", "S": "标准",
                 "P": "专利", "N": "报纸", "EB/OL": "网页"}.get(gb.group(1), "其他")
    elif re.search(r"arxiv|biorxiv|chemrxiv|preprint", body, re.I):
        rtype = "预印本"
    elif re.search(r"proceedings|proc\.|conference|symposium|workshop|会议", body, re.I):
        rtype = "会议论文"
    elif re.search(r"\bpress\b|publishers?|\bed(?:s|itor)?\.|isbn|出版社", body, re.I):
        rtype = "图书"
    elif re.search(r"\b\d+\s*(?:\(\d+\))?\s*[,:]\s*[A-Za-z]?\d+(?:\s*[-–]\s*[A-Za-z]?\d+)?", body) or \
            re.search(r"\b(?:J\.|Chem\.|Phys\.|Lett\.|Rev\.|Mater\.|Catal\.|Commun\.|Sci\.|Nat\.|Journal|Proc\.)", body):
        rtype = "期刊文章"
    elif re.search(r"https?://|www\.", body):
        rtype = "网页"
    else:
        rtype = "未识别"
    has_source = rtype not in ("未识别",) or bool(re.search(r"doi|https?://", body, re.I))

    problems = []
    if placeholder:
        problems.append("内容不完整（含省略号或过短）")
    if not years:
        problems.append("缺年份")
    if not has_author:
        problems.append("未识别出作者")
    if not has_source:
        problems.append("未识别出期刊/来源")
    return {"text": ref, "marker": marker, "type": rtype, "author": has_author, "year": bool(years),
            "year_pos": year_pos, "source": has_source, "problems": problems}


def analyze(ms: dict) -> dict:
    paras = ms["paras"]
    for p in paras:
        flat = norm_ws(p["text"])
        p["flat"] = flat
        if p["heading"] is None:
            p["heading"] = looks_like_heading(flat)
        p["section"] = section_of(flat) if p["heading"] or len(flat) <= 40 else None
    n = len(paras)

    # 标题
    title = next((p["flat"] for p in paras if p.get("title")), "")
    if not title:
        first = next((p for p in paras if p["flat"]), None)
        if first and not first["section"]:
            title = first["flat"]

    # 关键词
    kw_idx, keywords = None, []
    kw_rx = re.compile(rf"^\s*(?:{SECTIONS['keywords']})\s*[:：.\-—]?\s*(.*)$", re.I)
    for i, p in enumerate(paras):
        m = kw_rx.match(p["flat"])
        if m:
            rest = m.group(1).strip()
            if not rest and i + 1 < n:
                rest = paras[i + 1]["flat"]
            keywords = [k.strip(" .。") for k in re.split(r"[;,；，、·•]|\s{2,}", rest) if k.strip(" .。")]
            kw_idx = i
            break

    # 摘要
    abs_idx, abstract_parts = None, []
    abs_inline = re.compile(rf"^\s*(?:{SECTIONS['abstract']})\s*[:：.\-—]\s*(\S.*)$", re.I)
    for i, p in enumerate(paras):
        if p["section"] == "abstract":
            abs_idx = i
            for q in paras[i + 1:]:
                if q["heading"] or kw_rx.match(q["flat"]):
                    break
                abstract_parts.append(q["flat"])
            break
        m = abs_inline.match(p["flat"])
        if m and i < n * 0.3:
            abs_idx = i
            abstract_parts = [m.group(1)]
            break
    abstract = " ".join(abstract_parts)

    # 章节
    found = {}
    for i, p in enumerate(paras):
        sec = p["section"]
        if sec and sec not in found and (p["heading"] or sec in ("abstract", "references", "acknowledgements")):
            found[sec] = (i, p["flat"])
        if p["heading"] and re.search(r"results?\s+and\s+discussion|结果与讨论", p["flat"], re.I):
            found.setdefault("results", (i, p["flat"]))
            found.setdefault("discussion", (i, p["flat"]))
    if abs_idx is not None:
        found.setdefault("abstract", (abs_idx, paras[abs_idx]["flat"]))
    if kw_idx is not None:
        found.setdefault("keywords", (kw_idx, paras[kw_idx]["flat"]))
    ref_idx = found.get("references", (None,))[0]

    # 参考文献
    refs, ref_end = [], n
    if ref_idx is not None:
        texts = []
        for j in range(ref_idx + 1, n):
            q = paras[j]
            if q["heading"] and not re.match(r"^\[\d+\]", q["flat"]):
                ref_end = j
                break
            texts.append(q["text"])
        refs = split_references(texts)

    # 正文范围：关键词（或摘要）之后到参考文献之前
    if kw_idx is not None:
        start = kw_idx + 1
    elif abs_idx is not None:
        start = abs_idx + 1 + len(abstract_parts)
    else:
        start = 1 if title else 0
    end = ref_idx if ref_idx is not None else n
    body = "\n".join(p["flat"] for p in paras[start:end])
    en, zh = count_words(body)
    zh_dominant = zh > en
    a_en, a_zh = count_words(abstract)

    # 图表、声明（不在参考文献条目里找）
    scan = [p["flat"] for k, p in enumerate(paras) if not (ref_idx is not None and ref_idx < k < ref_end)]
    figs = item_stats(scan, [FIG_RE, FIG_ZH])
    tabs = item_stats(scan, [TAB_RE, TAB_ZH])

    decl = {}
    for key, (_, pat) in DECLARATIONS.items():
        rx = re.compile(pat, re.I)
        for k, p in enumerate(paras):
            if ref_idx is not None and ref_idx < k < ref_end:
                continue
            if rx.search(p["flat"]):
                decl[key] = (k + 1, p["flat"])
                break

    return {
        "title": title, "keywords": keywords, "abstract": abstract, "abstract_words": a_en + a_zh,
        "body_words": en + zh, "body_en": en, "body_zh": zh, "zh": zh_dominant,
        "found": found, "refs": refs, "ref_sample": [analyze_reference(r) for r in refs[:5]],
        "figs": figs, "tabs": tabs, "decl": decl, "n_paras": n,
        "cites": citation_stats(scan, refs) if ms["kind"] == "docx" else None,
        "body_range": (start + 1, end),
    }


# ---------------------------------------------------------------- 读作者指南

LIMIT = r"(?:no\s+more\s+than|not\s+(?:to\s+)?exceed(?:ing)?|up\s+to|a\s+maximum\s+of|maximum(?:\s+of)?|max\.?|limited\s+to|at\s+most|≤|<=|<|under)"
LIMIT_ZH = r"(?:不超过|不多于|不得超过|最多|限|控制在|以内|≤|<=)"


def _first(patterns, text, flags=re.I):
    for pat in patterns:
        m = re.search(pat, text, flags)
        if m:
            return m
    return None


def read_guidelines(path: Path) -> dict:
    raw = None
    for enc in ("utf-8-sig", "gbk", "latin-1"):
        try:
            raw = path.read_text(encoding=enc)
            break
        except UnicodeDecodeError:
            continue
    text = raw.replace("–", "-").replace("—", "-")
    flat = norm_ws(text)
    sentences = [s for s in re.split(r"(?<=[.;。；])\s+|\n", text) if s.strip()]
    g = {"name": path.name, "word_limit": None, "abstract": None, "kw": None, "figures": None,
         "tables": None, "references": None, "dpi": [], "required": set(), "sections": set()}

    m = _first([rf"word\s*(?:limit|count)\w*\s*(?:[:：]|is|of)?\s*{LIMIT}?\s*{NUM}",
                rf"(?:main\s+text|manuscript|article|paper|body)[^.\n\d]{{0,60}}?{LIMIT}\s*{NUM}\s*words",
                rf"正文[^\n\d]{{0,10}}?{LIMIT_ZH}?\s*{NUM}\s*字", rf"全文[^\n\d]{{0,10}}?{LIMIT_ZH}?\s*{NUM}\s*字"], flat)
    if not m:
        for s in sentences:
            if not re.search(r"abstract|摘要|keyword|关键词", s, re.I):
                m = re.search(rf"{LIMIT}\s*{NUM}\s*words", s, re.I)
                if m:
                    break
    if m:
        g["word_limit"] = to_int(m.group(1))

    m = _first([rf"abstract\w*[^.\n\d]{{0,60}}?{LIMIT}\s*{NUM}\s*words",
                rf"abstract\w*\s*(?:[:：(（]\s*)?{LIMIT}?\s*{NUM}\s*(?:words)?(?!\s*(?:figures|tables|keywords))",
                rf"摘要[^\n\d]{{0,10}}?{LIMIT_ZH}?\s*{NUM}\s*字"], flat)
    if m:
        g["abstract"] = to_int(m.group(1))

    m = _first([r"(\d+)\s*(?:-|to|~|～|至|到)\s*(\d+)\s*(?:key\s*words?|keywords)",
                r"key\s*words?[^.\n\d]{0,30}?(\d+)\s*(?:-|to|~|～|至|到|and)\s*(\d+)",
                r"关键词[^\n\d]{0,8}?(\d+)\s*(?:-|~|～|至|到)\s*(\d+)"], flat)
    if m:
        g["kw"] = (int(m.group(1)), int(m.group(2)))
    else:
        m = _first([rf"{LIMIT}\s*(\d+)\s*key\s*words?", rf"关键词[^\n\d]{{0,8}}?{LIMIT_ZH}\s*(\d+)"], flat)
        if m:
            g["kw"] = (1, int(m.group(1)))

    for key, en, zh in (("figures", r"(?:figures?|figs?\.?|display\s+items)", "图"),
                        ("tables", r"tables?", "表")):
        m = _first([rf"{LIMIT}\s*(\d+)\s*(?:\w+\s+)?{en}\b",
                    rf"\b{en}\s*(?:[:：]|≤|<=)\s*{LIMIT}?\s*(\d+)",
                    rf"{zh}[^\n\d]{{0,6}}?{LIMIT_ZH}\s*(\d+)"], flat)
        if m:
            g[key] = int(m.group(1))

    if re.search(r"references?\s*[:：]?\s*(?:are\s+)?(?:unlimited|no\s+limit|not\s+limited)|no\s+limit\s+on\s+(?:the\s+number\s+of\s+)?references|参考文献[^\n]{0,8}不限", flat, re.I):
        g["references"] = "不限"
    else:
        m = _first([rf"{LIMIT}\s*(\d+)\s*references", rf"references?\s*[:：]\s*{LIMIT}?\s*(\d+)\b",
                    rf"参考文献[^\n\d]{{0,8}}?{LIMIT_ZH}\s*(\d+)"], flat)
        if m:
            g["references"] = int(m.group(1))

    g["dpi"] = sorted({int(x) for x in re.findall(r"(\d{3,4})\s*dpi", flat, re.I)})

    for key, (_, pat) in DECLARATIONS.items():
        if key in ("funding",):
            continue
        if re.search(pat, flat, re.I):
            g["required"].add(key)
    for sec in ("methods", "results", "discussion", "conclusion", "introduction", "acknowledgements"):
        names = {"methods": r"Methods|Methodology|Materials and Methods|Experimental|方法",
                 "results": r"Results|结果", "discussion": r"Discussion|讨论", "conclusion": r"Conclusions?|结论",
                 "introduction": r"Introduction|引言", "acknowledgements": r"Acknowledge?ments|致谢"}[sec]
        if re.search(rf"\b(?:{names})\b", text):
            g["sections"].add(sec)
    return g


# ---------------------------------------------------------------- 生成清单

OK, FAIL, WARN, GUIDE, MANUAL = "✓", "✗", "⚠", "需对照作者指南", "需人工确认"


class Report:
    def __init__(self):
        self.lines: list[str] = []
        self.todo: list[str] = []
        self.tally = {"pass": 0, "fail": 0, "check": 0}

    def table(self, title: str, header: list[str], rows: list[list[str]]):
        self.lines += ["", f"## {title}", "", "| " + " | ".join(header) + " |", "|" + "---|" * len(header)]
        for r in rows:
            st = r[-1]
            if st.startswith(OK):
                self.tally["pass"] += 1
            elif st.startswith(FAIL):
                self.tally["fail"] += 1
            else:
                self.tally["check"] += 1
            self.lines.append("| " + " | ".join(r) + " |")


def limit_row(name, actual, unit, limit, src, actual_text=None):
    shown = actual_text or f"{actual:,} {unit}"
    if limit is None:
        return [name, "—", shown, GUIDE]
    req = f"≤ {limit:,} {unit}（{src}）"
    if actual > limit:
        return [name, req, shown, f"{FAIL} 超出 {actual - limit:,} {unit}"]
    return [name, req, shown, OK]


def build_report(ms_path: Path, ms: dict, a: dict, g: dict | None) -> tuple[str, Report]:
    R = Report()
    unit = "字" if a["zh"] else "词"
    src = "指南" if g else "通用"
    if g:
        got = []
        if g["word_limit"]: got.append(f"正文 ≤ {g['word_limit']:,} 词")
        if g["abstract"]: got.append(f"摘要 ≤ {g['abstract']} 词")
        if g["kw"]: got.append(f"关键词 {g['kw'][0]}–{g['kw'][1]} 个")
        if g["figures"]: got.append(f"图 ≤ {g['figures']}")
        if g["tables"]: got.append(f"表 ≤ {g['tables']}")
        if g["references"]: got.append(f"参考文献 {g['references'] if g['references'] == '不限' else '≤ ' + str(g['references'])}")
        basis = f"作者指南 {g['name']}（已提取：{'、'.join(got) or '未提取到数字限制'}）"
    else:
        basis = "通用学术期刊标准（无作者指南）"
    R.lines += ["# 投稿前格式检查清单", "", f"稿件：{ms_path.name}  ", f"对照：{basis}  ",
                f"检查时间：{time.strftime('%Y-%m-%d %H:%M')}"]

    # 字数与篇幅
    rows = []
    rows.append(limit_row("正文字数", a["body_words"], unit, g["word_limit"] if g else None, "指南"))
    if not a["abstract"]:
        rows.append(["摘要字数", "—", "未找到摘要", f"{FAIL} 缺失"])
    else:
        lim = (g["abstract"] if g and g["abstract"] else None) or (GENERIC["abstract_zh"] if a["zh"] else GENERIC["abstract_en"])
        rows.append(limit_row("摘要字数", a["abstract_words"], unit, lim,
                              "指南" if g and g["abstract"] else "通用"))
    lo, hi = (g["kw"] if g and g["kw"] else (GENERIC["kw_min"], GENERIC["kw_max"]))
    ksrc = "指南" if g and g["kw"] else "通用"
    k = len(a["keywords"])
    if "keywords" not in a["found"]:
        rows.append(["关键词数量", f"{lo}–{hi} 个（{ksrc}）", "未找到关键词", f"{FAIL} 缺失"])
    else:
        st = OK if lo <= k <= hi else f"{FAIL} {'少于' if k < lo else '多于'}要求"
        rows.append(["关键词数量", f"{lo}–{hi} 个（{ksrc}）", f"{k} 个", st])
    nref = len(a["refs"])
    if g and g["references"] == "不限":
        rows.append(["参考文献条数", "不限（指南）", f"{nref} 条", OK])
    elif g and isinstance(g["references"], int):
        rows.append(limit_row("参考文献条数", nref, "条", g["references"], "指南"))
    else:
        rows.append(["参考文献条数", "—", f"{nref} 条", GUIDE])
    R.table("字数与篇幅", ["项目", "要求", "实际", "状态"], rows)
    lo_p, hi_p = a["body_range"]
    R.lines += ["", f"> 正文统计范围：第 {lo_p}–{hi_p} 段（关键词之后到参考文献之前，含小节标题、致谢和声明；"
                    f"不含标题、摘要、参考文献、图注和表格）。英文按空格分词，中文逐字计"
                    + (f"；本稿英文 {a['body_en']:,} 词 + 中文 {a['body_zh']:,} 字" if a["body_en"] and a["body_zh"] else "")
                    + "。期刊对字数口径（是否含图注、参考文献）规定不同，请以指南为准。"]

    # 图表
    rows = []
    ex = ms["extra"]
    for key, label, unit_f, env in (("figs", "图数量", "幅", "figure_envs"), ("tabs", "表数量", "张", "table_envs")):
        st = a[key]
        if ms["kind"] == "tex":
            cnt = ex[env]
            text = f"{cnt} 个 {env.split('_')[0]} 环境" + (f"（正文引用编号最大为 {st['max']}）" if st["max"] else "")
        else:
            cnt = st["max"]
            text = f"{cnt} {unit_f}（按正文引用编号）"
        lim = g["figures" if key == "figs" else "tables"] if g else None
        rows.append(limit_row(label, cnt, unit_f, lim, "指南", text))
        name = "Figure" if key == "figs" else "Table"
        if st["missing"]:
            rows.append([f"{label[0]}编号连续性", "从 1 起连续", f"未出现 {name} " + "、".join(map(str, st["missing"])),
                         f"{WARN} 编号不连续"])
            R.todo.append(f"{name} 编号不连续（没找到 {'、'.join(map(str, st['missing']))}），确认是否漏引或编号错误。")
        if st["order"] and st["order"] != sorted(st["order"]):
            seq = ", ".join(map(str, st["order"][:8]))
            rows.append([f"{label[0]}首次引用顺序", "按编号顺序首次引用", seq, f"{WARN} 顺序不一致"])
            R.todo.append(f"{name} 首次引用顺序为 {seq}，多数期刊要求按 1、2、3… 顺序首次引用。")
    dpi = g["dpi"] if g and g["dpi"] else [GENERIC["dpi"]]
    dsrc = "指南" if g and g["dpi"] else "通用"
    rows.append(["图分辨率（正文引用）", f"≥ {dpi[0]} dpi（{dsrc}" + (f"；另有 {'/'.join(map(str, dpi[1:]))} dpi 要求" if len(dpi) > 1 else "") + "）",
                 "无法自动检测", MANUAL])
    R.table("图表", ["项目", "要求", "实际", "状态"], rows)
    if ms["kind"] == "docx":
        R.lines += ["", f"> 稿件里嵌入的图片 {ex['images']} 张、Word 表格 {ex['word_tables']} 个"
                        "（图表放在文末或单独上传时可能为 0，以正文引用编号为准）。"]

    # 结构完整性
    required = {"title", "abstract", "keywords", "introduction", "conclusion", "references"}
    if g:
        required |= g["sections"] & set(SECTION_LABEL)
    rows = []
    for sec in ("title", "abstract", "keywords", "introduction", "methods", "results", "discussion",
                "conclusion", "acknowledgements", "references"):
        need = "必需（指南）" if g and sec in g["sections"] else ("必需（通用）" if sec in required else "建议")
        if sec == "title":
            hit = (0, a["title"]) if a["title"] else None
        else:
            hit = a["found"].get(sec)
        if hit:
            rows.append([SECTION_LABEL[sec], need, f"「{snippet(hit[1], 30)}」", OK])
        elif sec == "acknowledgements" and "ack" in a["decl"]:
            rows.append([SECTION_LABEL[sec], need, f"第 {a['decl']['ack'][0]} 段提到", OK])
        elif need.startswith("必需"):
            rows.append([SECTION_LABEL[sec], need, "未找到", f"{FAIL} 缺失"])
        else:
            rows.append([SECTION_LABEL[sec], need, "未找到", f"{WARN} 建议确认"])
    R.table("结构完整性", ["章节", "要求", "检测结果", "状态"], rows)
    if ms["kind"] == "tex" and ms["extra"].get("bib_external"):
        R.todo.append(f"参考文献由 BibTeX 文件（{ms['extra']['bib_external']}）生成，不在 .tex 里，条数和格式请编译后在 PDF 中核对，并检查正文有没有显示成 [?] 的引用。")

    # 必需声明
    rows = []
    for key in ("coi", "data", "ai", "ethics", "contrib", "funding"):
        label, _ = DECLARATIONS[key]
        hit = a["decl"].get(key)
        in_guide = bool(g and key in g["required"])
        if key in ("coi", "data"):
            need = "必需（指南）" if in_guide else "必需（通用）"
        elif key == "ai":
            need = "用过 AI 时必需（指南）" if in_guide else "多数期刊要求"
        elif key == "ethics":
            need = "涉及人或动物时必需" + ("（指南）" if in_guide else "")
        else:
            need = "指南提到" if in_guide else "建议"
        if hit:
            rows.append([label, need, f"第 {hit[0]} 段：「{snippet(hit[1], 30)}」", OK])
        elif key == "ethics":
            rows.append([label, need, "未找到", MANUAL])
            R.todo.append("伦理声明：未找到。研究涉及人类受试者或动物时必须补充伦理审批和知情同意说明。")
        elif need.startswith("必需"):
            rows.append([label, need, "未找到", f"{FAIL} 缺失"])
        elif key == "ai":
            rows.append([label, need, "未找到", f"{WARN} 用过 AI 须补充"])
            R.todo.append("AI 使用声明：未找到。写作、润色、作图、数据分析中用过生成式 AI 的，按期刊要求补充声明（没用过也可声明未使用）。")
        else:
            rows.append([label, need, "未找到", f"{WARN} 建议补充"])
    R.table("必需声明", ["声明", "要求", "检测结果", "状态"], rows)
    if "ai" in a["decl"]:
        R.lines += ["", "> AI 使用声明按关键词匹配，命中的可能是正文里提到大语言模型，请确认是否为正式声明。"]

    # 正文引用与参考文献列表对应
    rows = []
    c = a["cites"]
    ex = ms["extra"]
    if ms["kind"] == "tex":
        keys, bib = ex["cite_keys"], ex["bib_keys"]
        uniq = list(dict.fromkeys(keys))
        if not uniq:
            rows.append(["正文引用", "—", "没有找到 \\cite 命令", MANUAL])
        elif bib:
            missing = [k for k in uniq if k not in set(bib)]
            uncited = [k for k in bib if k not in set(uniq)]
            rows.append(["正文引用了但列表里没有", "无", "、".join(missing[:8]) or "无",
                         f"{FAIL} 编译后显示 [?]" if missing else OK])
            rows.append(["列表里有但正文没引用", "无", "、".join(uncited[:8]) or "无",
                         f"{WARN} 建议删除或补引" if uncited else OK])
            if missing:
                R.todo.append(f"\\cite 里的 {'、'.join(missing[:8])} 在 thebibliography 里没有对应的 \\bibitem，编译后会显示 [?]。")
            if uncited:
                R.todo.append(f"\\bibitem {'、'.join(uncited[:8])} 在正文里没有被引用，确认是删掉还是补上引用。")
        else:
            rows.append(["正文引用", "—", f"{len(uniq)} 个不同的 \\cite 键（列表由 BibTeX 生成）", MANUAL])
    elif c is None or not a["refs"]:
        pass
    elif not c["numbered"]:
        rows.append(["正文引用与列表对应", "—", "参考文献不是编号格式（作者-年份制）", MANUAL])
        R.todo.append("参考文献为作者-年份格式，正文引用和列表是否一一对应需要人工核对。")
    elif not c["order"]:
        rows.append(["正文引用", "—", "没找到 [n] 或 Ref. n 形式的引用", MANUAL])
        R.todo.append("正文里没识别到 [n] 形式的引用（上标数字引用识别不了），正文引用和参考文献列表是否对应请人工核对。")
    else:
        n_cited = len(c["order"])
        rows.append(["正文引用", "—", f"{n_cited} 个不同编号（列表 {c['n_listed']} 条）", OK])
        oor = c["out_of_range"]
        rows.append(["引用编号超出列表", "无", ("[" + compress(oor) + "]") if oor else "无",
                     f"{FAIL} 列表里没有" if oor else OK])
        if oor:
            R.todo.append(f"正文引用了 [{compress(oor)}]，参考文献列表里没有这些编号，补上条目或改正引用。")
        un = c["uncited"]
        rows.append(["列表条目未被引用", "无", ("[" + compress(un) + "]") if un else "无",
                     f"{WARN} 建议删除或补引" if un else OK])
        if un:
            R.todo.append(f"参考文献 [{compress(un)}] 在正文里没有被引用，确认是删掉还是补上引用（多数期刊不接受未引用的条目）。")
        seq = ", ".join(map(str, c["order"][:12])) + ("…" if len(c["order"]) > 12 else "")
        rows.append(["首次引用顺序", "按编号顺序", seq, OK if c["in_order"] else f"{WARN} 顺序不一致"])
        if not c["in_order"]:
            R.todo.append(f"参考文献首次引用顺序为 {seq}。顺序编号制（ACS、Vancouver 等）要求按 1、2、3… 首次引用，请对照指南。")
    if rows:
        R.table("正文引用与参考文献", ["项目", "要求", "检测结果", "状态"], rows)
        if ms["kind"] == "docx" and c and c["numbered"] and c["order"]:
            R.lines += ["", "> 识别 [1]、[2,3]、[4–6]、Ref. 7、Refs. 8–11 这几种写法；上标数字引用识别不了。"]

    # 参考文献
    R.lines += ["", "## 参考文献格式（抽样）", ""]
    sample = a["ref_sample"]
    if not sample:
        R.lines.append("未找到参考文献条目。" + ("" if "references" in a["found"] else "稿件里没有识别到 References / 参考文献 标题。"))
        R.tally["fail"] += 1
    else:
        R.lines += [f"共识别 {len(a['refs'])} 条，抽查前 {len(sample)} 条：", "",
                    "| # | 条目 | 类型 | 作者 | 年份 | 来源 | 问题 |", "|---|---|---|---|---|---|---|"]
        yn = lambda b: "有" if b else "无"
        bad = 0
        for i, r in enumerate(sample, 1):
            if r["problems"]:
                bad += 1
            R.lines.append(f"| {i} | {snippet(r['text'], 60)} | {r['type']} | {yn(r['author'])} | {yn(r['year'])} | "
                           f"{yn(r['source'])} | {'；'.join(r['problems']) or '—'} |")
        markers = {r["marker"] for r in sample}
        ypos = {r["year_pos"] for r in sample if r["year_pos"]}
        types = {r["type"] for r in sample if r["type"] != "未识别"}
        R.lines += [""]
        if len(markers) > 1 or len(ypos) > 1:
            R.lines.append(f"- {WARN} 格式可能不统一：编号样式 {'/'.join(sorted(markers))}；年份位置 {'/'.join(sorted(ypos)) or '—'}。")
            R.tally["check"] += 1
            R.todo.append("参考文献抽样格式不统一（编号样式或年份位置），请按期刊要求的样式统一。")
        else:
            R.lines.append(f"- {OK} 抽样格式一致：编号样式 {next(iter(markers))}" + (f"，年份{next(iter(ypos))}" if ypos else "") + "。")
            R.tally["pass"] += 1
        if bad:
            R.lines.append(f"- {FAIL} 抽样中 {bad} 条信息不完整（见上表「问题」列）。")
            R.tally["fail"] += 1
            R.todo.append(f"参考文献抽样有 {bad} 条信息不完整，请补齐作者、年份、期刊/来源、卷期页码或 DOI，并检查全部条目。")
        R.lines.append(f"- 抽样类型：{'、'.join(sorted(types)) or '未识别'}。只看了前 {len(sample)} 条，其余条目和具体样式（APA / ACS / Vancouver 等）请对照指南人工核对。")

    # 需人工确认
    R.lines += ["", "## 需人工确认的事项", ""]
    for t in R.todo:
        R.lines.append(f"- [ ] {t}")
    always = [f"图分辨率：检查投稿用的原图（{'指南要求 ' + '/'.join(map(str, g['dpi'])) + ' dpi' if g and g['dpi'] else '通用：照片/彩图 ≥ 300 dpi，线条图 ≥ 600 dpi'}）。",
              "图片文件格式（TIFF / EPS / PDF 等）和图片是否需要单独上传。",
              "参考文献样式是否符合期刊要求；参考文献真实性可用 zhiyan-ref-check 核验。",
              "版式：行号、行距、字号、页边距是否按期刊模板。",
              "投稿系统里的其他材料：Cover letter、Highlights、图文摘要、补充材料、作者 ORCID 等。"]
    if g:
        miss = [n for n, v in (("正文字数", g["word_limit"]), ("摘要字数", g["abstract"]), ("关键词数量", g["kw"]),
                               ("图数量", g["figures"]), ("表数量", g["tables"]), ("参考文献数量", g["references"])) if not v]
        if miss:
            always.insert(0, f"作者指南里没提取到：{'、'.join(miss)}。指南没写就不限；写了但没提取到的请手动核对。")
    else:
        always.insert(0, "未提供作者指南：正文字数、图表数量等无法对照，拿到目标期刊的作者指南后用 --guidelines 重新检查。")
    for t in always:
        R.lines.append(f"- [ ] {t}")

    R.lines += ["", "---", "", "> 检查结果仅供参考，以期刊官方作者指南为准；不替作者选刊。", ""]
    return "\n".join(R.lines), R


# ---------------------------------------------------------------- 命令行

def cmd_check(args) -> int:
    ms_path = Path(args.manuscript).expanduser().resolve()
    if not ms_path.is_file():
        raise UserError(f"找不到稿件文件：{ms_path}")
    zp.require(args, [ms_path], mode="marks")
    g = None
    if args.guidelines:
        gp = Path(args.guidelines).expanduser().resolve()
        if not gp.is_file():
            raise UserError(f"找不到作者指南文件：{gp}")
        if gp.suffix.lower() not in (".txt", ".md"):
            raise UserError("作者指南请复制粘贴成 .txt 文件（不支持 PDF / 网页文件）")
        g = read_guidelines(gp)
    ms = read_manuscript(ms_path)
    if not ms["paras"]:
        raise UserError(f"{ms_path.name} 里没有读到文字")
    a = analyze(ms)
    text, R = build_report(ms_path, ms, a, g)

    out = Path(args.out).expanduser().resolve() if args.out else ms_path.parent / f"投稿检查_{ms_path.stem}"
    out.mkdir(parents=True, exist_ok=True)
    dest = out / REPORT_NAME
    try:
        dest.write_text(text, encoding="utf-8")
    except PermissionError as e:
        raise UserError(f"没法写入 {dest}，请关闭正在打开它的程序后重试") from e

    unit = "字" if a["zh"] else "词"
    fig_n = ms["extra"]["figure_envs"] if ms["kind"] == "tex" else a["figs"]["max"]
    tab_n = ms["extra"]["table_envs"] if ms["kind"] == "tex" else a["tabs"]["max"]
    print(f"已生成检查清单：{dest}")
    print(f"统计：正文 {a['body_words']:,} {unit}｜摘要 {a['abstract_words']} {unit}｜关键词 {len(a['keywords'])} 个｜"
          f"图 {fig_n}｜表 {tab_n}｜参考文献 {len(a['refs'])} 条｜"
          f"通过 {R.tally['pass']} 项｜未通过 {R.tally['fail']} 项｜需确认 {R.tally['check']} 项"
          + ("" if g else "｜未提供作者指南，按通用标准检查"))
    return 0


def main(argv=None) -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except Exception:
            pass
    ap = argparse.ArgumentParser(prog="submit_check.py", description="投稿前格式自查（对照期刊作者指南）")
    sub = ap.add_subparsers(dest="cmd", required=True)
    c = sub.add_parser("check", help="检查稿件，生成投稿前检查清单.md")
    c.add_argument("manuscript", help="稿件文件（.docx 或 .tex）")
    c.add_argument("--guidelines", "-g", help="期刊作者指南（.txt，可选）")
    c.add_argument("--out", "-o", help="结果目录（默认在稿件旁边建「投稿检查_稿件名」）")
    zp.add_args(c, full=False)
    args = ap.parse_args(argv)
    try:
        return cmd_check(args)
    except UserError as e:
        print(f"出错：{e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
