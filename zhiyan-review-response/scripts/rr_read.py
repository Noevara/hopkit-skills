"""读材料：审稿意见（txt / md / docx）按段编号、认出审稿人和条目；稿件（docx / tex / md / txt）按段编号、认出章节标题。"""

from __future__ import annotations

import hashlib
import re
from pathlib import Path


class UserError(Exception):
    pass


COMMENT_SUFFIX = {".txt", ".md", ".docx"}
MS_SUFFIX = {".docx", ".tex", ".md", ".txt"}
SKIP_HINT = {
    ".doc": "旧版 Word（.doc），请在 Word / WPS 里另存为 .docx",
    ".pdf": "PDF 不处理。审稿意见请从投稿系统或邮件里复制出来，粘贴进一个 .txt 文件；稿件请用投稿用的 Word（.docx）或 LaTeX（.tex）",
    ".wps": "WPS 文字格式，请另存为 .docx",
    ".rtf": "请另存为 .docx 或 .txt",
    ".pages": "Pages 文稿，请导出为 Word（.docx）",
    ".eml": "邮件文件，请把审稿意见复制出来，粘贴进一个 .txt 文件",
    ".html": "网页文件，请把审稿意见复制出来，粘贴进一个 .txt 文件",
}

_CJK = re.compile(r"[㐀-鿿]")


def md5_of(path: Path) -> str:
    return hashlib.md5(path.read_bytes()).hexdigest()


def read_text_file(path: Path) -> str:
    raw = path.read_bytes()
    for enc in ("utf-8-sig", "gb18030"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    raise UserError(f"{path.name} 的文字编码无法识别，请用记事本或 Word 另存为 UTF-8 编码的 .txt")


def check_suffix(path: Path, allowed: set, what: str):
    if not path.exists():
        raise UserError(f"找不到{what}：{path}")
    if path.is_dir():
        raise UserError(f"{what}要写文件路径，不是文件夹：{path}")
    suf = path.suffix.lower()
    if suf not in allowed:
        hint = SKIP_HINT.get(suf, f"只支持 {'、'.join(sorted(allowed))}")
        raise UserError(f"{what}「{path.name}」读不了：{hint}")


def _join(a: str, b: str) -> str:
    if not a:
        return b
    if _CJK.search(a[-1:]) or _CJK.search(b[:1]):
        return a + b
    if a.endswith("-") and not a.endswith(" -") and b[:1].islower():
        return a + b
    return a + " " + b


def is_cjk_text(texts: list[str]) -> bool:
    s = "".join(texts)
    cjk = len(_CJK.findall(s))
    latin = len(re.findall(r"[A-Za-z]", s))
    return cjk > 0 and cjk >= latin * 0.3


def _open_docx(path: Path):
    from docx import Document

    try:
        return Document(str(path))
    except Exception as e:
        raise UserError(f"{path.name} 打不开（{type(e).__name__}），文件可能损坏，或正在 Word 里编辑未保存") from e


def _docx_blocks(path: Path) -> list[tuple[str, str, int | None]]:
    """[(文本, 样式名, 第几个正文段落)]，表格每行一条（段落序号为 None）。"""
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    doc = _open_docx(path)
    out, pi = [], -1
    for el in doc.element.body.iterchildren():
        tag = el.tag.rsplit("}", 1)[-1]
        if tag == "p":
            pi += 1
            p = Paragraph(el, doc)
            t = p.text.strip()
            if t:
                out.append((t, p.style.name if p.style is not None else "", pi))
        elif tag == "tbl":
            for row in Table(el, doc).rows:
                cells = [c.text.strip() for c in row.cells]
                cells = [c for i, c in enumerate(cells) if c and c not in cells[:i]]
                if cells:
                    out.append((" | ".join(cells), "表格", None))
    return out


# ---------- 稿件 ----------

_NUM_HEAD = re.compile(r"^(?:\d+(?:\.\d+){0,3}\.?|[IVX]{1,5}\.|[A-Z]\.|[一二三四五六七八九十]+、|[(（][一二三四五六七八九十]+[)）]|第[一二三四五六七八九十\d]+[章节部分])\s*\S")
_NAMED_HEAD = re.compile(
    r"^(?:abstract|introduction|background|methods?|materials and methods|experimental(?: section| methods)?|results?"
    r"|results and discussion|discussion|conclusions?|references|bibliography|acknowledg(?:e)?ments?|appendix"
    r"|supporting information|supplementary (?:information|material)|figure captions|figure legends|tables?"
    r"|data availability|author contributions|conflicts? of interest|funding|keywords"
    r"|摘要|引言|前言|绪论|方法|材料与方法|实验部分|结果|结果与讨论|讨论|结论|参考文献|致谢|附录|关键词)\s*[:：]?$", re.I)


def is_heading(text: str, style: str = "") -> bool:
    t = text.strip()
    if not t or "\n" in t:
        return False
    st = (style or "").lower()
    if st.startswith(("heading", "标题", "title")) and len(t) <= 150:
        return True
    if _NAMED_HEAD.match(t):
        return True
    if t.count(",") + t.count("，") >= 2:  # 作者行「J. Chen, Y. Sun, …」
        return False
    if len(t) > 90 or t.endswith((".", "。", "；", ";", ",", "，", ":", "：")) and not _NUM_HEAD.match(t):
        return False
    if _NUM_HEAD.match(t) and len(t) <= 90 and not re.search(r"[。；]", t):
        words = t.split()
        # 「1.23 V vs RHE」这类以数字开头的句子：第一个词是小数且后面不像标题
        if re.fullmatch(r"\d+\.\d+", words[0]) and len(words) > 1 and not words[1][:1].isupper():
            return False
        return not t.endswith(".") or len(words) <= 12
    letters = re.sub(r"[^A-Za-z]", "", t)
    return len(letters) >= 4 and letters.isupper() and len(t) <= 60


def _tex_units(text: str) -> tuple[list[dict], str]:
    text = re.sub(r"(?<!\\)%.*", "", text)
    title = ""
    m = re.search(r"\\title\s*(?:\[[^\]]*\])?\s*\{((?:[^{}]|\{[^{}]*\})*)\}", text)
    if m:
        title = re.sub(r"\s+", " ", m.group(1)).strip()
    b = text.find("\\begin{document}")
    if b >= 0:
        text = text[b + len("\\begin{document}"):]
    e = text.find("\\end{document}")
    if e >= 0:
        text = text[:e]
    head_rx = re.compile(r"^\s*\\(?:section|subsection|subsubsection|chapter|paragraph)\*?\s*\{(.+)\}\s*$")
    blocks, cur = [], []
    for ln in text.splitlines():
        s = ln.strip()
        hm = head_rx.match(s)
        if hm or not s:
            if cur:
                blocks.append((" ".join(cur), False))
                cur = []
            if hm:
                blocks.append((hm.group(1).strip(), True))
            continue
        cur.append(s)
    if cur:
        blocks.append((" ".join(cur), False))
    units = []
    for t, h in blocks:
        if re.fullmatch(r"\\(?:maketitle|newpage|clearpage|begin\{abstract\}|end\{abstract\})", t):
            continue
        units.append({"文本": t, "标题": h, "位置": None})
    return units, title


def _plain_units(text: str) -> list[dict]:
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    has_blank = any(not ln.strip() for ln in lines[1:-1])
    units, cur = [], ""

    def flush():
        nonlocal cur
        if cur:
            units.append({"文本": cur, "标题": is_heading(cur), "位置": None})
        cur = ""

    for ln in lines:
        s = ln.strip()
        if not s or re.fullmatch(r"[=\-_*#~]{4,}", s):
            flush()
            continue
        mh = re.match(r"^#{1,6}\s+(.+)$", s)
        if mh:
            flush()
            units.append({"文本": mh.group(1).strip(), "标题": True, "位置": None})
            continue
        if not has_blank or is_heading(s) or not cur:
            flush()
            cur = s
        else:
            cur = _join(cur, s)
    flush()
    return units


def read_manuscript(path: Path) -> tuple[list[dict], str]:
    """返回 (段落列表, 题目)。段落：段、文本、章节、标题、位置（docx 正文段落序号，用于批注版）。"""
    suf = path.suffix.lower()
    title = ""
    if suf == ".docx":
        units = [{"文本": t, "标题": st != "表格" and is_heading(t, st), "位置": pi} for t, st, pi in _docx_blocks(path)]
    elif suf == ".tex":
        units, title = _tex_units(read_text_file(path))
    else:
        units = _plain_units(read_text_file(path))
    if not units:
        raise UserError(f"稿件「{path.name}」里没有读到文字")
    sec = ""
    for i, u in enumerate(units, 1):
        u["段"] = i
        if u["标题"]:
            sec = re.sub(r"\s+", " ", u["文本"]).strip()[:60]
        u["章节"] = sec
    if not title:
        first = next((u for u in units if not u["标题"]), units[0])
        title = re.sub(r"\s+", " ", first["文本"]).strip()
        if len(title) > 250:
            title = ""
    return units, title


# ---------- 审稿意见 ----------

_REVIEWER = re.compile(
    r"^(?:comments?\s+(?:from|of|by|to\s+the\s+author\s+from)\s+)?(?:the\s+)?(reviewer|referee)\s*[#№:]?\s*(\d+|[A-Z])\b"
    r"(?:\s*(?:'s)?\s*(?:comments?|report|remarks)?)?\s*[:：.]?\s*(.*)$", re.I)
_EDITOR = re.compile(
    r"^((?:associate|academic|handling|guest|managing|senior|deputy)?\s*editor(?:-in-chief)?)(?:'s)?"
    r"(?:\s*(?:comments?|remarks|decision))?\s*(?:\(.*?\))?\s*[:：.]?\s*(.*)$", re.I)
_REVIEWER_ZH = re.compile(r"^(审稿人|评审人|评审专家|审稿专家|外审专家|专家)\s*[#＃]?\s*([一二三四五六七八九十\d]+|[A-Z])\s*(?:的)?(?:审稿意见|评审意见|意见)?\s*[:：]?\s*(.*)$")
_EDITOR_ZH = re.compile(r"^(编辑部|责任编辑|主编|副主编|编辑)\s*(?:的)?(?:意见|审稿意见|处理意见)?\s*[:：]?\s*(.*)$")
_SUBHEAD = re.compile(
    r"^(?:(?:major|minor|specific|general|other|additional|technical|editorial)\s+(?:comments?|issues?|points?|concerns?|revisions?|remarks)"
    r"|(?:主要|次要|具体|其他|一般|重大|细节)(?:问题|意见|修改意见|修改建议))\s*[:：]?$", re.I)
_META = re.compile(
    r"^(manuscript\s*(?:id|number|no\.?|#)|ms\s*(?:id|no\.?)|paper\s*(?:id|number)|submission\s*(?:id|number)|title|journal|decision|"
    r"稿件编号|稿号|文章编号|题目|论文题目|标题|期刊|刊名|审稿结论|处理意见|决定)\s*[:：]\s*(.+)$", re.I)
_MARKERS = [
    re.compile(r"^((?:R|Rev)\s*\d+|AE|ED|Ed|E)\s*[-–.]\s*(\d+)\s*[.)：:]?\s*", re.I),
    re.compile(r"^(?:comment|point|issue|question|concern|remark|query)\s*#?\s*(\d+)\s*[.)：:]?\s*", re.I),
    re.compile(r"^(?:[(（](\d{1,2})[)）]|(\d{1,2})(?:[)）、]|\.(?=\s|[㐀-鿿])))\s*"),
    re.compile(r"^第\s*([一二三四五六七八九十\d]+)\s*[条点]\s*[:：，,]?\s*"),
    re.compile(r"^([一二三四五六七八九十]+)、\s*"),
    re.compile(r"^[Qq](\d{1,2})\s*[.)：:]\s*"),
]
_ZH_NUM = {c: i for i, c in enumerate("一二三四五六七八九十", 1)}


def marker_of(text: str) -> tuple[str, str]:
    """(条目标记原样, 显式编号如 R1-1)；不是条目开头返回 ("", "")。"""
    for k, rx in enumerate(_MARKERS):
        m = rx.match(text)
        if m and len(text) > m.end():
            explicit = ""
            if k == 0:
                pre = re.sub(r"\s+", "", m.group(1)).upper().replace("REV", "R")
                explicit = f"{'ED' if pre in ('AE', 'ED', 'E') else pre}-{m.group(2)}"
            return m.group(0).strip(), explicit
    return "", ""


def _reviewer_header(s: str) -> tuple[str, str, str] | None:
    """(显示名, 编号前缀, 同一行后面的正文)"""
    if len(s) > 200:
        return None
    m = _REVIEWER.match(s)
    if m and (len(s) <= 60 or len(m.group(3)) > 20):
        n = m.group(2).upper()
        return f"Reviewer {n}", f"R{n}", m.group(3).strip()
    m = _REVIEWER_ZH.match(s)
    if m:
        n = m.group(2)
        n = str(_ZH_NUM.get(n, n)) if n in _ZH_NUM else n
        return f"审稿人 {n}", f"R{n}", m.group(3).strip()
    m = _EDITOR.match(s)
    if m and (len(s) <= 60 or len(m.group(2)) > 20):
        name = re.sub(r"\s+", " ", m.group(1)).strip().title().replace("-In-", "-in-")
        return name, "ED", m.group(2).strip()
    m = _EDITOR_ZH.match(s)
    if m and len(s) <= 40 + len(m.group(2)):
        return m.group(1), "ED", m.group(2).strip()
    return None


def _comment_paragraphs(path: Path) -> list[str]:
    if path.suffix.lower() == ".docx":
        return [t for t, _, _ in _docx_blocks(path)]
    lines = read_text_file(path).replace("\r\n", "\n").replace("\r", "\n").split("\n")
    out, cur, closed = [], "", False
    for ln in lines:
        s = ln.strip()
        if not s or re.fullmatch(r"[=\-_*#~]{4,}", s):
            if cur:
                out.append(cur)
            cur = ""
            continue
        h = _reviewer_header(s)
        alone = (h is not None and not h[2]) or bool(_SUBHEAD.match(s)) or bool(_META.match(s))
        starts = bool(marker_of(s)[0]) or h is not None or alone
        if not cur or starts or closed:
            closed = alone
            if cur:
                out.append(cur)
            cur = s
        elif ln[:1] in (" ", "\t") or re.match(r"^(?:\[\d+\]|[-•*·]\s|\([a-z]\)|[a-z]\))", s):
            cur += "\n" + s
        else:
            cur = _join(cur, s)
    if cur:
        out.append(cur)
    return out


def read_comments(paths: list[Path]) -> tuple[list[dict], dict]:
    """返回 (段落列表, 元信息)。段落：段、文本、类别（正文 / 审稿人 / 小标题 / 元信息 / 文件）、审稿人、前缀、标记、编号。"""
    units, meta = [], {}
    reviewer, prefix = "", ""
    for path in paths:
        if len(paths) > 1:
            units.append({"文本": f"（文件：{path.name}）", "类别": "文件", "审稿人": "", "前缀": "", "标记": "", "编号": ""})
            reviewer, prefix = "", ""
        for p in _comment_paragraphs(path):
            first = p.split("\n", 1)[0].strip()
            mm = _META.match(first) if "\n" not in p else None
            if mm:
                key = mm.group(1).lower()
                val = mm.group(2).strip()
                if re.match(r"manuscript|ms|paper|submission|稿件编号|稿号|文章编号", key):
                    meta.setdefault("稿件编号", val)
                elif re.match(r"title|题目|论文题目|标题", key):
                    meta.setdefault("题目", val)
                elif re.match(r"journal|期刊|刊名", key):
                    meta.setdefault("期刊", val)
                else:
                    meta.setdefault("结论", val)
                units.append({"文本": p, "类别": "元信息", "审稿人": reviewer, "前缀": prefix, "标记": "", "编号": ""})
                continue
            h = _reviewer_header(first) if "\n" not in p or len(first) <= 60 else None
            if h:
                reviewer, prefix, rest = h
                head = first[: len(first) - len(rest)].strip() if rest and first.endswith(rest) else first
                units.append({"文本": head, "类别": "审稿人", "审稿人": reviewer, "前缀": prefix,
                              "标记": "", "编号": ""})
                if rest:
                    p = rest + p[len(first):]
                else:
                    continue
            if _SUBHEAD.match(p):
                units.append({"文本": p, "类别": "小标题", "审稿人": reviewer, "前缀": prefix, "标记": "", "编号": ""})
                continue
            mk, explicit = marker_of(p)
            units.append({"文本": p, "类别": "正文", "审稿人": reviewer, "前缀": prefix, "标记": mk, "编号": explicit})
    for i, u in enumerate(units, 1):
        u["段"] = i
    return units, meta


def propose_items(units: list[dict], zh: bool) -> list[dict]:
    """按审稿人和条目标记，自动拆出一条条意见（意见段 = 段号列表）。"""
    items: list[dict] = []
    groups: dict[str, list[dict]] = {}
    order = []
    for u in units:
        if u["类别"] != "正文":
            continue
        key = u["审稿人"] or ""
        if key not in groups:
            groups[key] = []
            order.append(key)
        groups[key].append(u)
    used = set()
    for key in order:
        us = groups[key]
        prefix = us[0]["前缀"] or ("ED" if not key else "R")
        name = key or ("编辑来信" if zh else "Editor")
        has_marker = any(u["标记"] for u in us)
        cur = None
        seq = 0
        for u in us:
            if not has_marker or u["标记"] or cur is None:
                if has_marker and not u["标记"]:
                    iid = f"{prefix}-0"
                else:
                    seq += 1
                    iid = u["编号"] or f"{prefix}-{seq}"
                base, k = iid, 2
                while iid in used:
                    iid = f"{base}-{k}"
                    k += 1
                used.add(iid)
                cur = {"编号": iid, "审稿人": name, "意见段": [u["段"]]}
                items.append(cur)
            else:
                cur["意见段"].append(u["段"])
    return items
