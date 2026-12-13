"""读稿件：docx / tex / pdf / md / txt 按段编号，认出章节标题和图注表注；PDF 另外找出图所在的页，渲染成 PNG 供看图核对。"""

from __future__ import annotations

import hashlib
import re
import statistics
import unicodedata
from collections import Counter
from pathlib import Path


class UserError(Exception):
    pass


MS_SUFFIX = {".docx", ".tex", ".pdf", ".md", ".txt"}
SKIP_HINT = {
    ".doc": "旧版 Word（.doc），请在 Word / WPS 里另存为 .docx",
    ".wps": "WPS 文字格式，请另存为 .docx",
    ".rtf": "请另存为 .docx",
    ".pages": "Pages 文稿，请导出为 Word（.docx）或 PDF",
    ".zip": "压缩包，请解压后写主稿件文件（.docx / .tex / .pdf）",
}

_CJK = re.compile(r"[㐀-鿿]")
SOFT_BREAK = ("￾", "\x02", "\xad")


def md5_of(path: Path) -> str:
    return hashlib.md5(path.read_bytes()).hexdigest()


def read_text_file(path: Path) -> str:
    raw = path.read_bytes()
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):  # Windows 记事本「另存为 Unicode」
        try:
            return raw.decode("utf-16")
        except UnicodeDecodeError:
            pass
    for enc in ("utf-8-sig", "gb18030"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    raise UserError(f"{path.name} 的文字编码无法识别，请另存为 UTF-8 编码")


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
    if a.endswith(SOFT_BREAK):
        return a.rstrip("".join(SOFT_BREAK)) + b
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


# ---------- 标题与图注 ----------

_NUM_HEAD = re.compile(r"^(?:\d+(?:\.\d+){0,3}\.?|[IVX]{1,5}\.|[A-Z]\.|[一二三四五六七八九十]+、|[(（][一二三四五六七八九十]+[)）]|第[一二三四五六七八九十\d]+[章节部分])\s*\S")
_NAMED_HEAD = re.compile(
    r"^(?:abstract|introduction|background|methods?|materials and methods|experimental(?: section| methods)?|results?"
    r"|results and discussion|discussion|conclusions?|references|bibliography|acknowledg(?:e)?ments?|appendix"
    r"|supporting information|supplementary (?:information|material)|supplementa(?:ry|l) figure legends|figure captions|figure legends"
    r"|tables?|data(?: and code)? availability|code availability|author contributions|conflicts? of interest|competing interests"
    r"|funding|keywords|limitations|star methods|online methods"
    r"|摘要|引言|前言|绪论|方法|材料与方法|实验部分|结果|结果与讨论|讨论|结论|参考文献|致谢|附录|关键词|图注|数据可用性)\s*[:：]?$", re.I)


def is_heading(text: str, style: str = "") -> bool:
    t = text.strip()
    if not t or "\n" in t:
        return False
    st = (style or "").lower()
    if st.startswith(("heading", "标题", "title")) and len(t) <= 150:
        return True
    if _NAMED_HEAD.match(t):
        return True
    if t.count(",") + t.count("，") >= 2:
        return False
    if len(t) > 90 or t.endswith((".", "。", "；", ";", ",", "，", ":", "：")) and not _NUM_HEAD.match(t):
        return False
    if _NUM_HEAD.match(t) and len(t) <= 90 and not re.search(r"[。；]", t):
        words = t.split()
        if re.fullmatch(r"\d+(?:\.\d+)?", words[0]) and len(words) > 1 and not words[1][:1].isupper():
            # 「2.3 光照归一化模块」：编号后接中文的短行算标题；「3 名标注员参与了复核」这类句子更长或带标点
            return bool(_CJK.match(words[1][:1])) and len(t) <= 30 and not re.search(r"[，、,]", t)
        return not t.endswith(".") or len(words) <= 12
    letters = re.sub(r"[^A-Za-z]", "", t)
    # 全大写英文标题（RESULTS AND DISCUSSION）；「4. 还没做 DNA-SIP，也没做……。」这种带中文句读的句子里只是有个缩写，不算
    return len(letters) >= 4 and letters.isupper() and len(t) <= 60 and not re.search(r"[。，；、！？]", t)


CAPTION = re.compile(
    r"^(?:(?:Supplementa(?:ry|l)|Extended\s+Data)\s+)?(?P<kind>Figure|Fig\.?|Table|Scheme|图|表|附图|附表)\s*"
    r"(?P<num>S?\d+)(?![\d.]\d)(?![A-Za-z]?(?:\s*[-–][A-Za-z])?\s*[),;])", re.I)
_CAPTION_VERB = re.compile(
    r"^\S+\s*S?\d+[a-z]?\s*(?:\([^)]*\)\s*)?(?:shows|show|illustrates|presents|summarizes|summarises|demonstrates|displays"
    r"|depicts|lists|compares|reveals|indicates|suggests|is|are|was|were|also|and)\b|^\S+\s*S?\d+[a-z]?\s*,"
    r"|^(?:附)?[图表]\s*S?\d+[a-z]?\s*(?:[（(][^）)]*[）)]\s*)?(?:列出|展示|显示|给出|表明|说明|比较|对比|总结|汇总|呈现|描述|反映"
    r"|中|所示|和|与|及|的|为|是|可见|进一步|则|也|还|[，,、])", re.I)


def caption_of(text: str) -> tuple[str, str] | None:
    """图注 / 表注开头返回 (图 或 表, 编号如 3 / S2)；正文句子「Figure 2 shows …」不算。"""
    m = CAPTION.match(text.strip())
    if not m or _CAPTION_VERB.match(text.strip()):
        return None
    kind = m.group("kind").lower()
    is_table = kind.startswith(("table", "表", "附表"))
    num = m.group("num").upper()
    if re.match(r"(?:supplementa|extended|附)", text.strip(), re.I) and not num.startswith("S"):
        num = "S" + num
    return ("表" if is_table else "图"), num


# ---------- docx ----------

def _open_docx(path: Path):
    from docx import Document

    try:
        return Document(str(path))
    except Exception as e:
        raise UserError(f"{path.name} 打不开（{type(e).__name__}），文件可能损坏，或正在 Word 里编辑未保存") from e


def _docx_blocks(path: Path) -> list[tuple[str, str, int | None]]:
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


def docx_images(path: Path, outdir: Path) -> list[dict]:
    """把 Word 里嵌入的图片导出成 PNG / JPG；EMF / WMF 等矢量格式导不出来，只记下文件名。"""
    import io
    import zipfile

    from PIL import Image

    out = []
    with zipfile.ZipFile(path) as z:
        names = sorted(n for n in z.namelist() if n.startswith("word/media/"))
        for k, n in enumerate(names, 1):
            ext = Path(n).suffix.lower()
            data = z.read(n)
            if ext in (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff"):
                try:
                    w, h = Image.open(io.BytesIO(data)).size
                except Exception:
                    w = h = 0
                if w and h and min(w, h) < 120:
                    continue  # 图标、公式小图、logo
            elif len(data) < 8_000:
                continue
            outdir.mkdir(parents=True, exist_ok=True)
            if ext in (".png", ".jpg", ".jpeg"):
                dst = outdir / f"图片{k}{ext}"
                dst.write_bytes(data)
                out.append({"文件": dst.name, "来源": n})
            elif ext in (".gif", ".bmp", ".tif", ".tiff"):
                try:
                    im = Image.open(io.BytesIO(data))
                    dst = outdir / f"图片{k}.png"
                    im.convert("RGB").save(dst)
                    out.append({"文件": dst.name, "来源": n})
                except Exception:
                    out.append({"文件": "", "来源": n, "说明": "格式转换失败"})
            else:
                out.append({"文件": "", "来源": n, "说明": f"{ext} 矢量图导不出来，看图请另给 PDF"})
    return out


# ---------- tex / 纯文本 ----------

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
    cap_rx = re.compile(r"\\caption\s*(?:\[[^\]]*\])?\s*\{")
    blocks, cur = [], []
    env = []
    for ln in text.splitlines():
        s = ln.strip()
        me = re.match(r"\\begin\{(figure|table)\*?\}", s)
        if me:
            env.append(me.group(1))
        if re.match(r"\\end\{(figure|table)\*?\}", s) and env:
            env.pop()
        hm = head_rx.match(s)
        if hm or not s:
            if cur:
                blocks.append((" ".join(cur), "正文"))
                cur = []
            if hm:
                blocks.append((hm.group(1).strip(), "标题"))
            continue
        cm = cap_rx.search(s)
        if cm and env:
            if cur:
                blocks.append((" ".join(cur), "正文"))
                cur = []
            body = s[cm.end():].rstrip("}")
            blocks.append((("Table: " if env[-1] == "table" else "Figure: ") + body, "图注" if env[-1] == "figure" else "表注"))
            continue
        if env:
            continue
        cur.append(s)
    if cur:
        blocks.append((" ".join(cur), "正文"))
    units = []
    for t, kind in blocks:
        if re.fullmatch(r"\\(?:maketitle|newpage|clearpage|begin\{abstract\}|end\{abstract\})", t):
            continue
        units.append({"文本": t, "类别": kind})
    return units, title


def _plain_units(text: str) -> list[dict]:
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    has_blank = any(not ln.strip() for ln in lines[1:-1])
    units, cur = [], ""

    def flush():
        nonlocal cur
        if cur:
            units.append({"文本": cur, "类别": "标题" if is_heading(cur) else "正文"})
        cur = ""

    for ln in lines:
        s = ln.strip()
        if not s or re.fullmatch(r"[=\-_*#~]{4,}", s):
            flush()
            continue
        mh = re.match(r"^#{1,6}\s+(.+)$", s)
        if mh:
            flush()
            units.append({"文本": mh.group(1).strip(), "类别": "标题"})
            continue
        if not has_blank or is_heading(s) or caption_of(s) or not cur:
            flush()
            cur = s
        else:
            cur = _join(cur, s)
    flush()
    return units


# ---------- PDF ----------

_COVER = re.compile(r"Posted Date:|doi\.org/10\.21203/rs\.|rs\.3\.rs-\d|bioRxiv preprint doi|medRxiv preprint doi", re.I)
_SUPP_LIST = re.compile(r"^\s*Supplementary Files\s+This is a list of supplementary files", re.I)
_BOLD = re.compile(r"bold|black|heavy|semibold|demi|cmbx|-bx|\.b$|,b$", re.I)


def _bad_ratio(s: str) -> float:
    s = "".join(ch for ch in s if not ch.isspace())
    if not s:
        return 0.0
    bad = sum(1 for ch in s if ord(ch) < 32 or 0xE000 <= ord(ch) <= 0xF8FF or 0x0B80 <= ord(ch) <= 0x0BFF
              or 0x0700 <= ord(ch) <= 0x074F)
    return bad / len(s)


def _font_name(tp, i: int) -> str:
    import ctypes

    import pypdfium2.raw as raw

    buf = ctypes.create_string_buffer(128)
    flags = ctypes.c_int()
    raw.FPDFText_GetFontInfo(tp.raw, i, buf, 128, ctypes.byref(flags))
    return buf.value.decode("latin-1", "replace")


def _page_lines(page) -> list[dict]:
    import ctypes

    import pypdfium2.raw as raw

    mtx = raw.FS_MATRIX()
    tp = page.get_textpage()
    n = tp.count_chars()
    lines, cur = [], []

    def flush():
        if cur:
            lines.append(cur.copy())
        cur.clear()

    hi = 0
    for i in range(n):
        u = raw.FPDFText_GetUnicode(tp.raw, i)
        if 0xD800 <= u <= 0xDBFF:
            hi = u
            continue
        if 0xDC00 <= u <= 0xDFFF:
            u = 0x10000 + ((hi - 0xD800) << 10) + (u - 0xDC00) if hi else 0
        hi = 0
        ch = unicodedata.normalize("NFKC", chr(u)) if u > 0xFFFF else chr(u) if u else ""
        if ch in ("\r", "\n"):
            flush()
            continue
        if not ch:
            continue
        size = raw.FPDFText_GetFontSize(tp.raw, i)
        if size <= 1.01:
            # Springer/iText 等把字号写进文字矩阵、字号本身是 1，要乘上矩阵缩放才是真实字号
            raw.FPDFText_GetMatrix(tp.raw, i, ctypes.byref(mtx))
            size *= abs(mtx.a * mtx.d - mtx.b * mtx.c) ** 0.5 or 1
        box = tp.get_charbox(i)
        cur.append((ch, size, box, i))
    flush()
    # 上标、引用号会让 pdfium 在行中间断行；同一基线、紧接在后面的片段并回去
    merged: list[list] = []
    for chars in lines:
        vis = [c for c in chars if not c[0].isspace()]
        if vis and merged:
            pv = [c for c in merged[-1] if not c[0].isspace()]
            if pv:
                py = statistics.median(c[2][1] for c in pv)
                ny = statistics.median(c[2][1] for c in vis)
                ps = sorted(c[1] for c in pv)[len(pv) // 2]
                ns = sorted(c[1] for c in vis)[len(vis) // 2]
                after = vis[0][2][0] >= max(c[2][2] for c in pv) - 1
                sup = len(vis) <= 8 and ns < ps * 0.85 and abs(py - ny) < ps
                if after and (abs(py - ny) < ps * 0.5 or sup):
                    merged[-1].extend(chars)
                    continue
        merged.append(list(chars))
    out = []
    for chars in merged:
        vis = [c for c in chars if not c[0].isspace()]
        if not vis:
            continue
        sizes = sorted(c[1] for c in vis)
        sample = [vis[0][3], vis[len(vis) // 2][3], vis[-1][3]]
        bold = sum(1 for i in sample if _BOLD.search(_font_name(tp, i))) >= 2
        out.append({"chars": chars, "size": sizes[len(sizes) // 2], "bold": bold,
                    "x0": min(c[2][0] for c in vis), "x1": max(c[2][2] for c in vis),
                    "y": statistics.median(c[2][1] for c in vis)})
    return out


def _clean_line(ln: dict, left: float, right: float) -> str:
    keep = []
    for ch, size, box, _ in ln["chars"]:
        if ch.isdigit() and (box[2] <= left - 2 or box[0] >= right + 4):
            continue  # 页边行号
        keep.append(ch)
    s = "".join(keep)
    s = re.sub(r"[￾\x02\xad]\s*", "￾", s)
    s = re.sub(r"[ \t ]+", " ", s).strip()
    return s


def _mode(vals, default=0.0):
    vals = [round(v) for v in vals]
    return Counter(vals).most_common(1)[0][0] if vals else default


def read_pdf(path: Path) -> tuple[list[dict], str, dict]:
    import pypdfium2 as pdfium

    try:
        doc = pdfium.PdfDocument(path.read_bytes())
    except Exception as e:
        raise UserError(f"{path.name} 打不开（{type(e).__name__}），可能加了密码或已损坏") from e
    import pypdfium2.raw as raw

    npages = len(doc)
    texts = [doc[i].get_textpage().get_text_range() for i in range(npages)]
    if sum(len(t.strip()) for t in texts) < 200:
        raise UserError(f"{path.name} 几乎没有可复制的文字（可能是扫描版），请改用投稿用的 Word 或 LaTeX 稿件")
    start = 0
    for i in range(min(3, npages)):
        if _COVER.search(texts[i]) and not re.search(r"^\s*(?:abstract|introduction)\b", texts[i], re.I | re.M):
            start = i + 1
    end = npages
    while end > start and _SUPP_LIST.match(texts[end - 1]):
        end -= 1

    pages = []
    for i in range(start, end):
        page = doc[i]
        w, h = page.get_size()
        img_area, paths = 0.0, 0
        for o in page.get_objects(max_depth=3):
            if o.type == raw.FPDF_PAGEOBJ_IMAGE or (o.type == raw.FPDF_PAGEOBJ_FORM and o.level == 0):
                # 顶层 Form XObject 通常是整张嵌入的矢量图（LaTeX \includegraphics{*.pdf}）
                l, b, r, t = o.get_bounds()
                img_area += max(0.0, min(r, w) - max(l, 0)) * max(0.0, min(t, h) - max(b, 0))
            elif o.type == raw.FPDF_PAGEOBJ_PATH:
                paths += 1
        pages.append({"页": i + 1, "w": w, "h": h, "img": min(img_area / (w * h), 1.0), "paths": paths,
                      "garbled": _bad_ratio(texts[i]) > 0.15, "lines": _page_lines(page)})

    allv = [(c[1], c[0]) for p in pages if not p["garbled"] for ln in p["lines"] for c in ln["chars"] if not c[0].isspace()]
    if not allv:
        raise UserError(f"{path.name} 没有读到正文文字")
    # 按行宽计票：小字号的英文参考文献字符密，按字数数会压过中文正文
    width = Counter()
    for p in pages:
        if not p["garbled"]:
            for ln in p["lines"]:
                width[round(ln["size"] * 2) / 2] += ln["x1"] - ln["x0"]
    body = width.most_common(1)[0][0]
    body_lines = [ln for p in pages for ln in p["lines"] if abs(ln["size"] - body) < 0.6]
    left = _mode([next((c[2][0] for c in ln["chars"] if c[0].isalpha()), ln["x0"]) for ln in body_lines], 72)
    right = _mode([ln["x1"] for ln in body_lines], 520)
    # 双栏：左右两栏各有自己的行首行尾，判断「这行没写满」要按所在的栏
    mid = pages[0]["w"] / 2 if pages else 300
    lc = [ln for ln in body_lines if ln["x1"] <= mid + body]
    rc = [ln for ln in body_lines if ln["x0"] >= mid - body]
    two = len(lc) >= len(body_lines) * 0.25 and len(rc) >= len(body_lines) * 0.25
    cols = ((_mode([ln["x0"] for ln in lc]), _mode([ln["x1"] for ln in lc])),
            (_mode([ln["x0"] for ln in rc]), _mode([ln["x1"] for ln in rc]))) if two else ()
    if two:  # 页边行号按整页的外边界判断，不然右栏里的数字全被当成行号
        left, right = min(left, cols[0][0]), max(right, cols[1][1])

    def col(ln) -> tuple[float, float]:
        if not two:
            return left, right
        if ln["x1"] <= mid + body:
            return cols[0]
        if ln["x0"] >= mid - body:
            return cols[1]
        return ln["x0"], cols[1][1]  # 跨栏的行（摘要等）

    # 页眉页脚：在很多页的顶部或底部重复出现的行
    edge = Counter()
    for p in pages:
        for ln in p["lines"]:
            if ln["y"] > p["h"] - max(60, p["h"] * 0.12) or ln["y"] < max(60, p["h"] * 0.1):
                edge[re.sub(r"\d+", "#", _clean_line(ln, left, right))] += 1
    repeated = {k for k, v in edge.items() if v >= max(3, len(pages) * 0.2) and k.strip("# ")}  # 奇偶页页眉各占一半

    units: list[dict] = []
    fig_pages: list[dict] = []
    orphan_caps: list[str] = []  # 所在页没有图的图注
    cur = None  # 正在拼的段落
    prev = None  # 上一行（同一页）

    def flush():
        nonlocal cur
        if cur and cur["类别"] in ("正文", "标题") and len(re.sub(r"[\W\d_]", "", cur["文本"])) <= 3 and len(cur["文本"]) <= 8 \
                and not (cur["类别"] == "标题" and len(_CJK.findall(cur["文本"])) >= 2):  # 「摘要」「1 引言」留着
            cur = None  # 图里的面板字母、孤立符号
            return
        if cur and cur["文本"].strip():
            cur["文本"] = cur["文本"].replace("￾", "")
            units.append(cur)
        cur = None

    for p in pages:
        lines = []
        for ln in p["lines"]:
            s = _clean_line(ln, left, right)
            if not s:
                continue
            if (ln["y"] > p["h"] - max(60, p["h"] * 0.12) or ln["y"] < max(60, p["h"] * 0.1)) and (
                    re.fullmatch(r"(?:page\s*)?\d{1,4}(?:\s*(?:of|/)\s*\d+)?", s, re.I)
                    or re.sub(r"\d+", "#", s) in repeated):
                continue
            ln["text"] = s
            kept = [c[2][0] for c in ln["chars"] if not c[0].isspace()
                    and not (c[0].isdigit() and (c[2][2] <= left - 2 or c[2][0] >= right + 4))]
            if kept:
                ln["x0"] = min(kept)
            lines.append(ln)
        body_chars = sum(len(ln["text"]) for ln in lines if abs(ln["size"] - body) < 0.6)
        pure_fig = p["garbled"] or body_chars < 150
        has_fig = pure_fig or p["img"] >= 0.12 or p["paths"] >= 300
        info = {"页": p["页"], "整页图": pure_fig, "图注": [], "图中文字": [], "w": p["w"], "h": p["h"]}
        if pure_fig:
            if not p["garbled"]:
                info["图中文字"] = [ln["text"] for ln in lines]
            fig_pages.append(info)
            continue
        spacing = [a["y"] - b["y"] for a, b in zip(lines, lines[1:])
                   if abs(a["size"] - body) < 0.6 and abs(b["size"] - body) < 0.6 and 0 < a["y"] - b["y"] < body * 3]
        gap_norm = statistics.median(spacing) if spacing else body * 1.4
        prev = None
        in_caption = False
        for ln in lines:
            s = ln["text"]
            small = ln["size"] < body * 0.88
            cap = caption_of(s)
            gap = (prev["y"] - ln["y"]) if prev else 0
            if small and not cap and not in_caption:
                info["图中文字"].append(s)
                continue
            if small and in_caption and not cap:
                if prev is not None and gap > gap_norm * 2.2:
                    in_caption = False
                    info["图中文字"].append(s)
                    continue
                cur["文本"] = _join(cur["文本"], s)
                prev = ln
                continue
            if cap and not small and prev is not None and cur is not None and cur["类别"] == "正文" \
                    and prev["x1"] >= col(prev)[1] - body * 2.5 and gap <= gap_norm * 1.6 and not ln["bold"] \
                    and not prev["text"].rstrip().endswith((".", "。", ":", "：")):
                cap = None  # 句子中间换行后恰好以「Figure 3」开头
            if cap:
                flush()
                kind, num = cap
                cur = {"文本": s, "类别": "图注" if kind == "图" else "表注", "页": p["页"]}
                info["图注"].append(f"{'Figure' if kind == '图' else 'Table'} {num}")
                in_caption = small
                prev = ln
                continue
            in_caption = False
            # 一个汉字按两个字母算，「1 引言」「4 讨论」这类两个字的中文标题才认得出
            letters = sum((2 if _CJK.match(ch) else 1) for ch in s if ch.isalpha())
            wordy = letters >= 4 and sum(ch.isdigit() for ch in s) < letters * 0.5
            heading = wordy and (ln["bold"] and len(s) <= 150 and not s.endswith((".", ",", ";"))) or wordy and (
                    is_heading(s) and len(s) <= 90 and (ln["bold"] or ln["size"] > body + 0.6 or _NAMED_HEAD.match(s)))
            if heading:
                if cur and cur["类别"] == "标题" and prev is not None and 0 < gap <= gap_norm * 1.3:
                    cur["文本"] = _join(cur["文本"], s)
                else:
                    flush()
                    cur = {"文本": s, "类别": "标题", "页": p["页"]}
                prev = ln
                continue
            if (cur is not None and cur["类别"] in ("图注", "表注") and prev is not None
                    and prev["x1"] >= col(prev)[1] - body * 2.5 and gap <= gap_norm * 2.5):
                cur["文本"] = _join(cur["文本"], s)
                prev = ln
                continue
            new_para = (cur is None or cur["类别"] == "标题"
                        or (prev is not None and prev["x1"] < col(prev)[1] - body * 2.5 and not prev["text"].endswith(SOFT_BREAK))
                        or (prev is None and cur["文本"].rstrip().endswith((".", "。")) and ln["x0"] > col(ln)[0] + body * 0.6)
                        or ln["x0"] > col(ln)[0] + body * 0.6 and not s[:1].islower() and s[:1] not in ".,;:)]，。；："
                        or (prev is not None and gap > gap_norm * (1.6 if prev["text"].rstrip().endswith((".", "。", ":")) else 2.6)))
            if new_para:
                flush()
                cur = {"文本": s, "类别": "正文", "页": p["页"]}
            else:
                cur["文本"] = _join(cur["文本"], s)
            prev = ln
        if has_fig:
            fig_pages.append(info)
        else:
            orphan_caps += [c for c in info["图注"] if c.startswith("Figure")]
        # 跨页：最后一行没写满说明段落结束
        if prev is not None and prev["x1"] < col(prev)[1] - body * 2.5:
            flush()
    flush()
    # 图注集中写在正文后、图集中放在文末：数量对得上就按顺序对应
    blank = [f for f in fig_pages if not f["图注"]]
    if orphan_caps and len(blank) == len(orphan_caps):
        for f, c in zip(blank, orphan_caps):
            f["图注"], f["按顺序推断"] = [c], True

    meta_title = (doc.get_metadata_dict().get("Title") or "").strip()
    if re.match(r"(?:microsoft\s+(?:word|powerpoint)\s*-|untitled)|.*\.(?:docx?|pdf|tex|indd)$", meta_title, re.I):
        meta_title = ""  # 转 PDF 时留下的文件名
    title = meta_title if len(meta_title) > 15 else ""
    if not title and pages:
        # 首页字号最大、比正文大得多的那一行（期刊排版的题目）
        runs: list[list[dict]] = []  # 同字号、上下相邻的大字行
        for ln in sorted(pages[0]["lines"], key=lambda x: -x["y"]):
            if ln["size"] < body * 1.5:
                continue
            r = next((r for r in runs if abs(r[-1]["size"] - ln["size"]) < 0.5
                      and 0 < r[-1]["y"] - ln["y"] < ln["size"] * 1.6), None)
            if r:
                r.append(ln)
            else:
                runs.append([ln])
        # 刊头（期刊名、PAPER）也是大字但字少；题目是字最多的那段
        texts = [" ".join(_clean_line(ln, left, right) for ln in r) for r in runs]
        texts = [t for t in texts if len(re.sub(r"\s", "", t)) >= 12 and len(t) < 250]
        if texts:
            title = re.sub(r"[*∗†]+$", "", max(texts, key=len)).strip()
    if not title:
        first = next((u for u in units if u["类别"] in ("标题", "正文") and 20 < len(u["文本"]) < 250), None)
        title = first["文本"] if first else ""
    doc.close()
    for f in fig_pages:
        f.pop("w", None)
        f.pop("h", None)
    return units, title, {"总页数": npages, "跳过的页": [i + 1 for i in range(npages) if i < start or i >= end],
                          "图页": fig_pages}


def render_pages(pdf: Path, pages: list[int], outdir: Path, width: int = 1600) -> list[str]:
    import pypdfium2 as pdfium

    outdir.mkdir(parents=True, exist_ok=True)
    doc = pdfium.PdfDocument(pdf.read_bytes())
    names = []
    for n in pages:
        page = doc[n - 1]
        w, _ = page.get_size()
        img = page.render(scale=max(1.0, min(3.0, width / w))).to_pil()
        name = f"第{n}页.png"
        img.convert("RGB").save(outdir / name, optimize=True)
        names.append(name)
    doc.close()
    return names


_REGIONS = {"左上": (0, 0, .5, .5), "右上": (.5, 0, 1, .5), "左下": (0, .5, .5, 1), "右下": (.5, .5, 1, 1),
            "上": (0, 0, 1, .5), "下": (0, .5, 1, 1), "左": (0, 0, .5, 1), "右": (.5, 0, 1, 1),
            "上三分之一": (0, 0, 1, 1 / 3), "中三分之一": (0, 1 / 3, 1, 2 / 3), "下三分之一": (0, 2 / 3, 1, 1)}
REGION_NAMES = tuple(_REGIONS)


def parse_region(spec: str) -> tuple[float, float, float, float]:
    """「右上」或「x0,y0,x1,y1」（0～1，从左上角算）。"""
    spec = spec.strip()
    if spec in _REGIONS:
        return _REGIONS[spec]
    try:
        x0, y0, x1, y1 = (float(v) for v in re.split(r"[,，\s]+", spec))
    except ValueError:
        raise UserError(f"区域写成 {' / '.join(_REGIONS)}，或 x0,y0,x1,y1（0～1 之间，从左上角算，如 0,0.5,0.5,1）") from None
    if not (0 <= x0 < x1 <= 1 and 0 <= y0 < y1 <= 1):
        raise UserError("区域坐标要在 0～1 之间，且 x0 < x1、y0 < y1")
    return x0, y0, x1, y1


def render_region(pdf: Path, page_no: int, region: tuple, out: Path, width: int = 2000) -> Path:
    import pypdfium2 as pdfium

    doc = pdfium.PdfDocument(pdf.read_bytes())
    if not 1 <= page_no <= (n := len(doc)):
        doc.close()
        raise UserError(f"PDF 只有 {n} 页")
    page = doc[page_no - 1]
    w, h = page.get_size()
    x0, y0, x1, y1 = region
    crop = (x0 * w, (1 - y1) * h, (1 - x1) * w, y0 * h)  # 左、下、右、上要裁掉的点数
    scale = max(1.0, min(8.0, width / ((x1 - x0) * w)))
    page.render(scale=scale, crop=crop).to_pil().convert("RGB").save(out, optimize=True)
    doc.close()
    return out


# ---------- 入口 ----------

def read_manuscript(path: Path) -> tuple[list[dict], str, dict]:
    """返回 (段落列表, 题目, PDF 信息)。段落：段、文本、类别（正文 / 标题 / 图注 / 表注）、章节、页（PDF）、位置（docx 段落序号）。"""
    suf = path.suffix.lower()
    title, pdf_info = "", {}
    if suf == ".docx":
        units = []
        for t, st, pi in _docx_blocks(path):
            cap = caption_of(t) if st != "表格" else None
            if cap or (st or "").lower() in ("caption", "题注"):
                kind = "表注" if (cap and cap[0] == "表") else "图注"
            elif st != "表格" and is_heading(t, st):
                kind = "标题"
            else:
                kind = "正文"
            units.append({"文本": t, "类别": kind, "位置": pi})
    elif suf == ".tex":
        units, title = _tex_units(read_text_file(path))
    elif suf == ".pdf":
        units, title, pdf_info = read_pdf(path)
    else:
        units = _plain_units(read_text_file(path))
    if not units:
        raise UserError(f"稿件「{path.name}」里没有读到文字")
    sec = ""
    for i, u in enumerate(units, 1):
        u["段"] = i
        u["标题"] = u["类别"] == "标题"
        if u["类别"] in ("正文", "标题"):
            cap = caption_of(u["文本"])
            if cap and len(u["文本"]) < 3000:
                u["类别"] = "图注" if cap[0] == "图" else "表注"
                u["标题"] = False
        if u["标题"]:
            sec = re.sub(r"\s+", " ", u["文本"]).strip()[:150]
        u["章节"] = sec
    if not title and units[0]["标题"] and not _NAMED_HEAD.match(units[0]["文本"].strip()) \
            and not _NUM_HEAD.match(units[0]["文本"].strip()) and len(units[0]["文本"]) > 8:
        title = re.sub(r"\s+", " ", units[0]["文本"]).strip()
    if not title:
        first = next((u for u in units if not u["标题"]), units[0])
        title = re.sub(r"\s+", " ", first["文本"]).strip()
        if len(title) > 250:
            title = ""
    return units, title, pdf_info
