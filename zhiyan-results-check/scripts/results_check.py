"""结果与统计自查：从稿件里找出报告的统计结果（t、F、χ²、r、z 及其 p 值），按自由度复算 p，
核对显著性措辞、p 值写法、自由度与样本量、百分比、效应量、正文与表格是否一致；可选对照原始数据核对描述统计。

  check  <稿件.docx|.tex|.md|.txt> [--data 原始数据.csv|.xlsx] [--out 结果目录]

只读取稿件和数据，不修改原文件。只核对报告的数字是否自洽，不判断统计方法选得对不对。
"""

from __future__ import annotations

import argparse
import math
import re
import sys
import time
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import zy_privacy as zp  # noqa: E402

REPORT_NAME = "结果与统计自查.md"
ALPHA = 0.05
NUM = r"-?(?:\d+(?:\.\d+)?|\.\d+)"
DF = r"\d+(?:\.\d+)?"
FIX, WARN = "要改", "提醒"


class UserError(Exception):
    pass


# ---------------------------------------------------------------- 文本工具

def norm_ws(s: str) -> str:
    return re.sub(r"\s+", " ", s or "").strip()


def snippet(s: str, n: int = 60) -> str:
    s = norm_ws(s).replace("|", "/")
    return s if len(s) <= n else s[:n] + "…"


def norm(s: str) -> str:
    """统一统计符号的写法，便于匹配。"""
    s = s.replace("（", "(").replace("）", ")").replace("＝", "=").replace("＜", "<").replace("＞", ">")
    s = s.replace("﹤", "<").replace("﹥", ">").replace("≦", "≤").replace("≧", "≥").replace("：", ":")
    s = s.replace(" ", " ").replace(" ", " ").replace(" ", " ")
    s = re.sub(r"[−–—](?=\s*\.?\d)", "-", s)
    s = re.sub(r"(?:χ|\\chi)\s*\^?\s*\{?\s*2\s*\}?|(?i:chi-?squared?)(?=\s*\()|X\^?2(?=\s*\()|卡方值?(?=\s*\()", "χ²", s)
    s = re.sub(r"(?:偏|partial\s*)\s*η\s*\^?\s*\{?2\}?", "η²p", s)
    s = re.sub(r"η\s*_?\s*\{?p\}?\s*\^?\s*\{?2\}?|η\s*\^?\s*\{?2\}?\s*_?\s*\{?p\}?(?![A-Za-z])", "η²p", s)
    s = re.sub(r"η\s*\^?\s*\{?2\}?(?!p)", "η²", s)
    return s


def decimals(s: str) -> int:
    s = s.strip().lstrip("-")
    return len(s.split(".", 1)[1]) if "." in s else 0


def half_unit(s: str) -> float:
    return 0.5 * 10 ** -decimals(s)


def to_float(s: str) -> float:
    return float(s.replace(" ", ""))


def round_half_up(x: float, nd: int) -> str:
    q = Decimal(1).scaleb(-nd)
    return str(Decimal(repr(x)).quantize(q, rounding=ROUND_HALF_UP))


def fmt_p(p: float) -> str:
    if p < 0.001:
        return "< .001"
    s = f"{p:.4f}" if p < 0.1 else f"{p:.3f}"
    return s[1:] if s.startswith("0") else s


def fmt_num(s: str) -> str:
    return s.replace("-", "−") if s.startswith("-") else s


# ---------------------------------------------------------------- 读稿件

def read_docx(path: Path) -> list[dict]:
    try:
        import docx  # python-docx
        from docx.table import Table
        from docx.text.paragraph import Paragraph
    except ImportError as e:  # pragma: no cover
        raise UserError("缺少 python-docx。请用技能命令运行（会自动准备环境）") from e
    try:
        d = docx.Document(str(path))
    except Exception as e:
        raise UserError(f"无法读取 {path.name}：{e}。请确认是 Word 2007 及以后的 .docx（旧版 .doc 请另存为 .docx）") from e
    blocks = []
    for el in d.element.body.iterchildren():
        tag = el.tag.rsplit("}", 1)[-1]
        if tag == "p":
            text = Paragraph(el, d).text.replace("\r", "\n")
            if text.strip():
                blocks.append({"type": "p", "text": text})
        elif tag == "tbl":
            rows = []
            for row in Table(el, d).rows:
                cells, seen = [], set()
                for c in row.cells:
                    if id(c._tc) in seen:
                        continue
                    seen.add(id(c._tc))
                    cells.append(norm_ws(c.text))
                rows.append(cells)
            blocks.append({"type": "table", "rows": rows})
    return blocks


def _brace_arg(s: str, start: int) -> tuple[str, int]:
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


TEX_SYMBOLS = [
    (r"\\chi\s*\^\s*\{?2\}?", "χ²"), (r"\\eta\s*\^\s*\{?2\}?\s*_\s*\{?p\}?", "η²p"),
    (r"\\eta\s*_\s*\{?p\}?\s*\^\s*\{?2\}?", "η²p"), (r"\\eta\s*\^\s*\{?2\}?", "η²"),
    (r"\\(?:leq?|leqslant)\b", "≤"), (r"\\(?:geq?|geqslant)\b", "≥"), (r"\\pm\b", "±"),
    (r"\\times\b", "×"), (r"\\phi\b", "φ"), (r"\\varphi\b", "φ"), (r"\\alpha\b", "α"), (r"\\beta\b", "β"),
    (r"\\omega\b", "ω"), (r"\\[,;:!]", " "), (r"\\%", "%"), (r"\\textless\b", "<"), (r"\\textgreater\b", ">"),
    (r"\^\{?(\*+)\}?", r"\1"), (r"\\left|\\right", ""),
]


def tex_plain(s: str) -> str:
    for pat, rep in TEX_SYMBOLS:
        s = re.sub(pat, rep, s)
    s = re.sub(r"\\(?:cite[a-z]*|ref|eqref|autoref|cref|Cref|label|url|href|footnote)\*?(?:\[[^\]]*\])*\{[^{}]*\}", " ", s)
    s = re.sub(r"\\multicolumn\{[^{}]*\}\{[^{}]*\}", "", s)
    for _ in range(3):
        s = re.sub(r"\\[a-zA-Z@]+\*?(?:\[[^\]]*\])?\{([^{}]*)\}", r"\1", s)
    s = re.sub(r"\\[a-zA-Z@]+\*?", " ", s)
    s = s.replace("~", " ").replace("$", "")
    s = re.sub(r"[{}]", "", s)
    s = re.sub(r"\\.", "", s)
    return s


def read_tex(path: Path) -> list[dict]:
    raw = None
    for enc in ("utf-8", "gbk", "latin-1"):
        try:
            raw = path.read_text(encoding=enc)
            break
        except UnicodeDecodeError:
            continue
    s = re.sub(r"(?<!\\)%.*", "", raw)
    if "\\begin{document}" in s:
        s = s.split("\\begin{document}", 1)[1]
    s = s.split("\\end{document}", 1)[0]
    s = re.sub(r"\\begin\{thebibliography\}.*?\\end\{thebibliography\}", "\n\n", s, flags=re.S)
    tables = []

    def grab(m):
        body = m.group(2)
        body = re.sub(r"\\(?:hline|toprule|midrule|bottomrule|cline\{[^}]*\}|cmidrule(?:\([^)]*\))?\{[^}]*\})", "", body)
        rows = []
        for line in re.split(r"\\\\(?:\[[^\]]*\])?", body):
            if not line.strip():
                continue
            cells = [norm_ws(tex_plain(c)) for c in re.split(r"(?<!\\)&", line)]
            if any(cells):
                rows.append(cells)
        tables.append(rows)
        return f"\n\n@@TABLE{len(tables) - 1}@@\n\n"
    s = re.sub(r"\\begin\{(tabular\*?|tabularx|longtable)\}(?:\{[^{}]*\})*(.*?)\\end\{\1\}", grab, s, flags=re.S)
    s = re.sub(r"\\(?:section|subsection|subsubsection|paragraph)\*?\{([^{}]*)\}", r"\n\n\1\n\n", s)
    s = re.sub(r"\\(?:begin|end)\{[^{}]*\}(?:\[[^\]]*\])?", "\n\n", s)
    s = re.sub(r"\\(?:maketitle|centering|toprule|midrule|bottomrule|hline|small|footnotesize)\b", " ", s)
    s = re.sub(r"\\(?:caption)\{", r"\n\n\\caption{", s)
    blocks = []
    for block in re.split(r"\n\s*\n", s):
        m = re.fullmatch(r"\s*@@TABLE(\d+)@@\s*", block)
        if m:
            blocks.append({"type": "table", "rows": tables[int(m.group(1))]})
            continue
        t = norm_ws(tex_plain(block))
        if t:
            blocks.append({"type": "p", "text": t})
    return blocks


def read_text(path: Path) -> list[dict]:
    raw = None
    for enc in ("utf-8-sig", "gbk"):
        try:
            raw = path.read_text(encoding=enc)
            break
        except UnicodeDecodeError:
            continue
    if raw is None:
        raise UserError(f"无法读取 {path.name}，请另存为 UTF-8 编码")
    blocks, table, para = [], [], []

    def flush():
        if para:
            blocks.append({"type": "p", "text": " ".join(para)})
            para.clear()
        if table:
            blocks.append({"type": "table", "rows": list(table)})
            table.clear()
    for line in raw.splitlines():
        st = line.strip()
        if st.startswith("|") and st.endswith("|"):
            if para:
                blocks.append({"type": "p", "text": " ".join(para)})
                para.clear()
            if re.fullmatch(r"\|[\s:|-]+\|", st):
                continue
            table.append([norm_ws(c) for c in st.strip("|").split("|")])
        elif not st:
            flush()
        else:
            if table:
                flush()
            para.append(st.lstrip("#").strip())
    flush()
    return blocks


def read_manuscript(path: Path) -> list[dict]:
    suf = path.suffix.lower()
    if suf == ".docx":
        return read_docx(path)
    if suf == ".tex":
        return read_tex(path)
    if suf in (".md", ".txt"):
        return read_text(path)
    if suf == ".pdf":
        raise UserError("不支持 PDF。请用 .docx 或 .tex 稿件，或把结果部分复制到 .txt 里")
    if suf == ".doc":
        raise UserError("不支持旧版 .doc。请在 Word 里另存为 .docx 后再运行")
    raise UserError(f"不支持的格式 {suf}。请用 .docx、.tex，或把结果部分复制到 .txt 里")


# ---------------------------------------------------------------- 复算

def p_value(kind: str, v: float, df1: float | None, df2: float | None) -> float:
    from scipy import stats
    if kind == "t":
        return float(2 * stats.t.sf(abs(v), df1))
    if kind == "F":
        return float(stats.f.sf(v, df1, df2))
    if kind == "χ²":
        return float(stats.chi2.sf(v, df1))
    if kind == "r":
        r = min(abs(v), 0.999999)
        return float(2 * stats.t.sf(r * math.sqrt(df1 / (1 - r * r)), df1))
    return float(2 * stats.norm.sf(abs(v)))  # z


def p_range(kind, val_s, df1, df2) -> tuple[float, float]:
    v, h = abs(to_float(val_s)), half_unit(val_s)
    lo_v, hi_v = max(v - h, 0.0), v + h
    if kind == "r":
        hi_v = min(hi_v, 0.999999)
    return p_value(kind, hi_v, df1, df2), p_value(kind, lo_v, df1, df2)


def reported_interval(op: str, pv_s: str) -> tuple[float, float]:
    pv = to_float(pv_s)
    if op in ("<", "≤"):
        return 0.0, pv
    if op in (">", "≥"):
        return pv, 1.0
    h = half_unit(pv_s)
    return max(pv - h, 0.0), pv + h


def consistent(op, pv_s, lo, hi) -> bool:
    pv = to_float(pv_s)
    if op in ("<", "≤"):
        return lo < pv or (op == "≤" and lo <= pv)
    if op in (">", "≥"):
        return hi > pv or (op == "≥" and hi >= pv)
    a, b = reported_interval(op, pv_s)
    return not (hi < a - 1e-12 or lo > b + 1e-12)


def reported_sig(op, pv_s) -> bool | None:
    pv = to_float(pv_s)
    if op in ("<", "≤") and pv <= ALPHA:
        return True
    if op == "=":
        return pv < ALPHA
    if op in (">", "≥") and pv >= ALPHA:
        return False
    return None


def stat_label(st: dict) -> str:
    k, v = st["kind"], fmt_num(st["val"])
    if k == "F":
        return f"F({st['df1']}, {st['df2']}) = {v}"
    if k == "χ²":
        return f"χ²({st['df1']}" + (f", N = {st['n']}" if st.get("n") else "") + f") = {v}"
    if k == "z":
        return f"z = {v}"
    return f"{k}({st['df1']}) = {v}"


# ---------------------------------------------------------------- 识别

STAT_RES = [
    ("t", re.compile(rf"(?<![A-Za-z])t\s*\(\s*(?P<df1>{DF})\s*\)\s*=\s*(?P<val>{NUM})")),
    ("F", re.compile(rf"(?<![A-Za-z])F\s*\(\s*(?P<df1>{DF})\s*[,，/]\s*(?P<df2>{DF})\s*\)\s*=\s*(?P<val>{NUM})")),
    ("χ²", re.compile(rf"χ²\s*\(\s*(?P<df1>{DF})(?:\s*[,，]\s*[Nn]\s*=\s*(?P<n>\d+))?\s*\)\s*=\s*(?P<val>{NUM})")),
    ("r", re.compile(rf"(?<![A-Za-z])r\s*\(\s*(?P<df1>{DF})\s*\)\s*=\s*(?P<val>{NUM})")),
    ("z", re.compile(rf"(?<![A-Za-z])[zZ]\s*=\s*(?P<val>{NUM})")),
]
NODF_RE = re.compile(rf"(?<![A-Za-z])(?P<kind>t|F|χ²|r)\s*=\s*(?P<val>{NUM})")
P_RE = re.compile(rf"(?<![A-Za-z])[pP](?:s|'s|’s)?\s*(?P<op><=|>=|[<>=≤≥])\s*(?P<pv>{NUM})")
ES_RE = re.compile(r"(?<![A-Za-z])(?:d|g|r|R²|R2|φ|ω²|OR|V)\s*=|η²|Cohen|Hedges|Cramér|Cramer|效应量")
ETA_RE = re.compile(rf"(?P<kind>η²p|η²)\s*=\s*(?P<val>{NUM})")
SENT_RE = re.compile(r"[^。！？；;]+[。！？；;]?")
POS_SIG = re.compile(r"(?<![不未无非没])显著(?!性)|(?<![A-Za-z-])significant(?:ly)?|(?<![A-Za-z])significance(?! level)")
NEG_SIG = re.compile(r"(?:不|未|无|没有|并不|并未|未达到?)[^，,。；;]{0,4}显著(?!性)|(?:not|no|non-?)\s*(?:statistically\s*)?significant(?:ly)?|n\.\s?s\.")
MARGINAL = re.compile(r"边缘显著|临界显著|趋势显著|接近显著|marginally significant|approach(?:ed|ing)? significance|trend(?:ed)? toward significance")
ONE_TAIL = re.compile(r"单侧|单尾|one-tailed|one-sided|directional test")
POSTHOC = re.compile(r"事后|两两比较|多重比较|post[- ]?hoc|pairwise", re.I)
CORRECTION = re.compile(r"Bonferroni|Holm|[ŠS]id[aá]k|Tukey|Scheff|FDR|Benjamini|Games[- ]Howell|Dunnett|校正|矫正|调整后|adjusted", re.I)
PM_DEF = re.compile(r"±\s*(?:SD|SEM?|s\b|标准差|标准误)|(?:SD|SEM?|标准差|标准误)\s*(?:表示|为|=)\s*±|±\s*(?:后|号)?(?:为|表示)(?:标准差|标准误)")
N_RES = [
    re.compile(r"(?<![A-Za-z])N\s*=\s*(\d{2,})"),
    re.compile(r"(?<![A-Za-z])n\s*=\s*(\d{2,})"),
    re.compile(r"(\d{2,})\s*(?:名|位|个|例)(?:[一-鿿]{0,6})?(?:被试|学生|大学生|研究生|参与者|受试者|受访者|患者|教师|家长|儿童|对象|样本|员工|用户)"),
    re.compile(r"有效(?:问卷|样本|数据)\s*(\d{2,})\s*(?:份|个|条)?"),
    re.compile(r"共\s*(\d{2,})\s*人"),
    re.compile(r"(\d{2,})\s*(?:participants|students|respondents|subjects|patients)"),
]
NPCT_RE = re.compile(r"(?P<n>\d+)\s*(?:人|名|例|份|个|位)?\s*\(\s*(?P<pct>\d+(?:\.\d+)?)\s*%\s*\)")
DESC_RE = re.compile(rf"(?<![A-Za-z])(?:M|Mean|SD|均值|平均分|平均数|标准差)\s*(?:为|=|:)\s*(?P<v>{NUM})|(?P<m>{NUM})\s*±\s*(?P<s>{NUM})")
TABLE_REF = re.compile(r"表\s*(\d+)|Table\s*(\d+)", re.I)
STAT_HDR = re.compile(rf"^(?P<kind>t|F|χ²|r|z)\s*(?:值)?\s*(?:\(\s*(?P<df1>{DF})(?:\s*[,，/]\s*(?P<df2>{DF}))?\s*\))?$")
P_HDR = re.compile(r"^(?:[pP]\s*值?|[pP]-value|Sig\.?|sig\.?|显著性)(?:\s*\(.*\))?$")
DF_HDR = re.compile(r"^(?:df|自由度)$", re.I)
CELL_P = re.compile(rf"^(?P<op><=|>=|[<>=≤≥])?\s*(?P<pv>{NUM})\s*\**$")
CELL_STAT = re.compile(rf"^(?P<val>{NUM})\s*(?P<stars>\**)\s*[a-z†‡]?$")


def sentences(text: str):
    """切成句子，返回 (起点, 句子)。英文按「. + 大写」切。"""
    out = []
    for m in SENT_RE.finditer(text):
        seg, base = m.group(0), m.start()
        last = 0
        for e in re.finditer(r"\.\s+(?=[A-Z])", seg):
            out.append((base + last, seg[last:e.end()]))
            last = e.end()
        out.append((base + last, seg[last:]))
    return [(s, t) for s, t in out if t.strip()]


class Checker:
    def __init__(self, blocks: list[dict]):
        self.blocks = blocks
        self.issues: list[dict] = []
        self.stats: list[dict] = []      # 识别到并复算的检验
        self.nodf: list[dict] = []       # 有 p 值但没写自由度的检验
        self.no_es: list[dict] = []      # 没报告效应量的检验
        self.p_count = 0
        self.paras = []                  # (段号, 规范化文字)
        self.tables = []                 # (表号, 规范化单元格)
        pi = ti = 0
        last_p = ""
        for b in blocks:
            if b["type"] == "p":
                pi += 1
                last_p = norm(b["text"])
                self.paras.append((pi, last_p))
            else:
                ti += 1
                cap = re.match(r"^\s*(?:表|Table)\s*(\d+)", last_p, re.I)  # 表题在表格上方时按表题编号
                self.tables.append((int(cap.group(1)) if cap else ti, [[norm(c) for c in r] for r in b["rows"]]))
                last_p = ""
        self.full = "\n".join(t for _, t in self.paras) + "\n" + "\n".join(
            " ".join(c for r in rows for c in r) for _, rows in self.tables)
        self.one_tail_doc = bool(ONE_TAIL.search(self.full))
        self.declared_n = self._declared_n()

    def add(self, level, loc, raw, msg):
        self.issues.append({"level": level, "loc": loc, "raw": raw, "msg": msg})

    def _declared_n(self) -> list[int]:
        ns = set()
        text = re.sub(r"χ²\s*\([^)]*\)", " ", self.full)  # χ²(1, N = …) 里的 N 是检验本身的，不算声明的样本量
        for rx in N_RES:
            for m in rx.finditer(text):
                ns.add(int(m.group(1)))
        return sorted(ns)

    # ---- 单个检验
    def check_stat(self, st: dict, one_tail_ctx: bool):
        kind, val_s = st["kind"], st["val"]
        v = to_float(val_s)
        df1 = float(st["df1"]) if st.get("df1") else None
        df2 = float(st["df2"]) if st.get("df2") else None
        label = stat_label(st)
        if kind == "r" and abs(v) > 1:
            self.add(FIX, st["loc"], st["raw"], "相关系数的绝对值不能超过 1")
            st["result"] = "✗ 数值不可能"
            return
        if kind in ("F", "χ²") and v < 0:
            self.add(FIX, st["loc"], st["raw"], f"{kind} 值不能为负")
            st["result"] = "✗ 数值不可能"
            return
        if (df1 is not None and df1 <= 0) or (df2 is not None and df2 <= 0):
            self.add(FIX, st["loc"], st["raw"], "自由度必须大于 0")
            st["result"] = "✗ 自由度不对"
            return
        lo, hi = p_range(kind, val_s, df1, df2)
        st["p_calc"] = p_value(kind, v, df1, df2)
        op, pv_s = st.get("op"), st.get("pv")
        if op is None:
            st["result"] = "— 没写 p 值"
            return
        pv = to_float(pv_s)
        if pv > 1 or pv < 0:
            self.add(FIX, st["loc"], st["raw"], f"p 值必须在 0 和 1 之间，这里是 {pv_s}")
            st["result"] = "✗ p 值不可能"
            return
        zero = pv == 0 and op in ("=", "≤")
        if zero:  # 「p = .000」另行报出；软件显示 .000 表示 p < .0005，按这个复算
            op, pv_s = "<", ".0005"
        if consistent(op, pv_s, lo, hi):
            st["result"] = "✓ 一致"
            return
        if zero:
            self.add(FIX, st["loc"], st["raw"],
                     f"写的是 .000（即 p < .0005），按 {label} 复算 p = {fmt_p(st['p_calc'])}，请核对")
            st["result"] = "✗ 不一致"
            return
        if kind in ("t", "z", "r") and consistent(op, pv_s, lo / 2, hi / 2):
            if one_tail_ctx:
                st["result"] = "✓ 一致（单侧）"
                return
            self.add(FIX, st["loc"], st["raw"],
                     f"报告 p {op} {pv_s}，按 {label} 复算双侧 p = {fmt_p(st['p_calc'])}，报告值正好是它的一半。"
                     "如果用的是单侧检验，请在文中写明并说明理由；否则改成双侧 p")
            st["result"] = "✗ 像是单侧 p，文中没写明"
            return
        rs = reported_sig(op, pv_s)
        cs = True if hi < ALPHA else (False if lo >= ALPHA else None)
        flip = rs is not None and cs is not None and rs != cs
        self.add(FIX, st["loc"], st["raw"],
                 f"报告 p {op} {pv_s}，按 {label} 复算双侧 p = {fmt_p(st['p_calc'])}"
                 + ("；显著性结论也随之改变（α = .05），请核对检验值、自由度和 p 值哪个抄错了" if flip
                    else "；请核对检验值、自由度和 p 值哪个抄错了"))
        st["result"] = "✗ 不一致" + ("，影响显著性结论" if flip else "")

    def check_df_vs_n(self, st: dict):
        if not self.declared_n:
            return
        need = None
        if st["kind"] == "t" and st.get("df1"):
            need = math.ceil(float(st["df1"])) + 1
        elif st["kind"] == "r" and st.get("df1"):
            need = math.ceil(float(st["df1"])) + 2
        elif st["kind"] == "F" and st.get("df1") and st.get("df2"):
            need = math.ceil(float(st["df2"]) / float(st["df1"])) + 1
        elif st["kind"] == "χ²" and st.get("n"):
            need = int(st["n"])
        biggest = max(self.declared_n)
        if need and need > biggest:
            what = f"样本量 N = {need}" if st["kind"] == "χ²" else f"自由度 {st['df2'] if st['kind'] == 'F' else st['df1']} 意味着至少 {need} 人"
            self.add(FIX, st["loc"], st["raw"], f"{what}，但稿件里写的样本量最大是 {biggest}，请核对自由度或样本量")

    # ---- 正文
    def scan_text(self):
        for pi, text in self.paras:
            loc = f"第 {pi} 段"
            ps = [(m.start(), m) for m in P_RE.finditer(text)]
            self.p_count += len(ps)
            for _, m in ps:
                if to_float(m.group("pv")) == 0 and m.group("op") in ("=", "≤"):
                    self.add(FIX, loc, snippet(text[max(m.start() - 25, 0):m.end()].lstrip("，,；;。 "), 50),
                             f"p 不可能等于 0（统计软件显示 {m.group('pv')} 表示小于 .0005），改写为 p < .001")
            found = []
            for kind, rx in STAT_RES:
                for m in rx.finditer(text):
                    if any(a <= m.start() < b for a, b, _ in found):
                        continue
                    found.append((m.start(), m.end(), (kind, m)))
            found.sort()
            for i, (a, b, (kind, m)) in enumerate(found):
                stop = min([found[i + 1][0] if i + 1 < len(found) else len(text), b + 80])
                end_sent = re.search(r"[。；;]|\.\s+[A-Z]", text[b:stop])
                if end_sent:
                    stop = b + end_sent.start()
                pm = P_RE.search(text, b, stop)
                if kind == "z" and not pm:
                    continue
                st = {"kind": kind, "val": m.group("val"), "df1": m.groupdict().get("df1"),
                      "df2": m.groupdict().get("df2"), "n": m.groupdict().get("n"),
                      "op": pm.group("op") if pm else None, "pv": pm.group("pv") if pm else None,
                      "loc": loc, "where": "正文"}
                st["raw"] = snippet(text[a:(pm.end() if pm else b)], 70)
                sent = next((t for s, t in sentences(text) if s <= a < s + len(t)), text)
                self.check_stat(st, bool(ONE_TAIL.search(text)) or self.one_tail_doc)
                self.check_df_vs_n(st)
                if kind in ("t", "F", "χ²", "z") and not ES_RE.search(sent):
                    self.no_es.append(st)
                if kind == "F":
                    em = ETA_RE.search(sent, a)
                    if em:
                        self.check_eta(st, em)
                self.stats.append(st)
            covered = [(a, b) for a, b, _ in found]
            for m in NODF_RE.finditer(text):
                if any(a <= m.start() < b for a, b in covered):
                    continue
                pm = P_RE.search(text, m.end(), m.end() + 40)
                if pm:
                    self.nodf.append({"loc": loc, "raw": snippet(text[m.start():pm.end()], 50)})
            self.check_wording(loc, text)
            self.check_pct(loc, [(m, text) for m in NPCT_RE.finditer(text)], by_sentence=text)

    def check_eta(self, st, em):
        f, df1, df2 = to_float(st["val"]), float(st["df1"]), float(st["df2"])
        h = half_unit(st["val"])
        lo = (f - h) * df1 / ((f - h) * df1 + df2)
        hi = (f + h) * df1 / ((f + h) * df1 + df2)
        rep, rh = to_float(em.group("val")), half_unit(em.group("val"))
        if hi < rep - rh - 1e-12 or lo > rep + rh + 1e-12:
            calc = f * df1 / (f * df1 + df2)
            name = "η²p" if em.group("kind") == "η²p" else "η²"
            msg = f"按 {stat_label(st)} 算 η²p = {calc:.3f}".replace("0.", ".", 1) + f"，报告的 {name} = {em.group('val')}"
            if name == "η²p":
                self.add(FIX, st["loc"], st["raw"], msg + "，请核对")
            else:
                self.add(WARN, st["loc"], st["raw"], msg + "。单因素方差分析里两者应相等；多因素设计的 η² 会更小，确认是否写成了偏 η²")

    def check_wording(self, loc, text):
        for s0, sent in sentences(text):
            ps = [(m.start(), m) for m in P_RE.finditer(sent)]
            if not ps:
                continue
            marg = list(MARGINAL.finditer(sent))
            for mm in marg:
                after = [x for x in ps if x[0] >= mm.start()]
                pos, pm = after[0] if after else min(ps, key=lambda x: abs(x[0] - mm.start()))
                if reported_sig(pm.group("op"), pm.group("pv")):
                    self.add(FIX, loc, snippet(sent, 60),
                             f"写了「{mm.group(0)}」，但 p {pm.group('op')} {pm.group('pv')}（< .05），措辞和 p 值矛盾")
                    continue
                self.add(WARN, loc, snippet(sent, 60),
                         f"写了「{mm.group(0)}」（p {pm.group('op')} {pm.group('pv')}）：p ≥ .05 应按不显著报告，"
                         "并给出效应量和置信区间；多数期刊不接受「边缘显著」「趋势显著」的说法")
            marg_spans = [(m.start(), m.end()) for m in marg]
            neg = [m for m in NEG_SIG.finditer(sent)]
            neg_spans = [(m.start(), m.end()) for m in neg]
            pos_ = [m for m in POS_SIG.finditer(sent)
                    if not any(a <= m.start() < b for a, b in neg_spans + marg_spans)]
            for words, want in ((pos_, True), (neg, False)):
                for w in words:
                    after = [x for x in ps if x[0] >= w.start()]
                    pos, pm = (after[0] if after else min(ps, key=lambda x: abs(x[0] - w.start())))
                    rs = reported_sig(pm.group("op"), pm.group("pv"))
                    if rs is None or rs == want:
                        continue
                    word = w.group(0)
                    if want:
                        self.add(FIX, loc, snippet(sent, 60),
                                 f"写了「{word}」，但 p {pm.group('op')} {pm.group('pv')}（≥ .05），应写成差异不显著")
                    else:
                        self.add(FIX, loc, snippet(sent, 60),
                                 f"写了「{word}」，但 p {pm.group('op')} {pm.group('pv')}（< .05），措辞和 p 值矛盾")

    def check_pct(self, loc, items, by_sentence=None):
        """items: [(NPCT 匹配, 所在文字)]。同一句（或表格同一组）里的 n(%) 合计等于样本量或百分比合计约 100 时，逐条核对。"""
        groups = []
        if by_sentence is not None:
            for s0, sent in sentences(by_sentence):
                g = [m for m, _ in items if s0 <= m.start() < s0 + len(sent)]
                if len(g) >= 2:
                    groups.append(g)
        else:
            groups = [[m for m, _ in items]] if len(items) >= 2 else []
        for g in groups:
            counts = [int(m.group("n")) for m in g]
            pcts = [float(m.group("pct")) for m in g]
            total = sum(counts)
            tol_sum = 0.06 * len(g) + 0.05
            if not (total in self.declared_n or abs(sum(pcts) - 100) <= tol_sum):
                continue
            for m, c, p in zip(g, counts, pcts):
                d = decimals(m.group("pct"))
                exp = c / total * 100
                if abs(exp - p) > 0.5 * 10 ** -d + 1e-9:
                    self.add(FIX, loc, snippet(m.group(0), 30),
                             f"同组合计 {total}，{c}/{total} = {round_half_up(exp, d)}%，写的是 {m.group('pct')}%")

    # ---- 表格
    def scan_tables(self):
        for ti, rows in self.tables:
            if not rows:
                continue
            width = max(len(r) for r in rows)
            grid = [r + [""] * (width - len(r)) for r in rows]
            cols = [[grid[r][c] for r in range(len(grid))] for c in range(width)]
            p_zero = 0
            for orient, series, keys in (("col", cols, [r[0] for r in grid]), ("row", grid, grid[0])):
                stat_s = [(i, s) for i, s in enumerate(series) if STAT_HDR.match(s[0])]
                p_s = [(i, s) for i, s in enumerate(series) if P_HDR.match(s[0])]
                df_s = [(i, s) for i, s in enumerate(series) if DF_HDR.match(s[0])]
                for _, s in p_s:
                    for cell in s[1:]:
                        m = CELL_P.match(cell)
                        if m:
                            self.p_count += 1
                            if to_float(m.group("pv")) == 0:
                                p_zero += 1
                for si, s in stat_s:
                    h = STAT_HDR.match(s[0])
                    kind = h.group("kind")
                    pser = next((ps for pi_, ps in p_s if pi_ > si), p_s[0][1] if p_s else None)
                    dser = next((ds for di, ds in df_s if di > si), df_s[0][1] if df_s else None)
                    stars_used = any("*" in c for c in s[1:])
                    for k in range(1, len(s)):
                        cm = CELL_STAT.match(s[k])
                        if not cm:
                            continue
                        df1, df2 = h.group("df1"), h.group("df2")
                        if not df1 and dser is not None:
                            dm = re.match(rf"^({DF})(?:\s*[,，/]\s*({DF}))?$", dser[k])
                            if dm:
                                df1, df2 = dm.group(1), dm.group(2)
                        key = keys[k] if k < len(keys) else ""
                        loc = f"表 {ti}" + (f"「{snippet(key, 16)}」" if key else "")
                        st = {"kind": kind, "val": cm.group("val"), "df1": df1, "df2": df2, "n": None,
                              "op": None, "pv": None, "loc": loc, "where": "表格"}
                        if pser is not None and CELL_P.match(pser[k] or ""):
                            pm = CELL_P.match(pser[k])
                            st["op"], st["pv"] = pm.group("op") or "=", pm.group("pv")
                            raw_p = f"，p {pser[k]}" if pm.group("op") else f"，p = {pser[k]}"
                        elif stars_used:
                            n_star = len(cm.group("stars"))
                            st["op"], st["pv"] = ("<", (".05", ".01", ".001")[min(n_star, 3) - 1]) if n_star else (">", ".05")
                            raw_p = "" if n_star else "（没标星号）"
                        else:
                            raw_p = ""
                        st["raw"] = f"{s[0]} = {s[k]}{raw_p}"
                        need_df = kind != "z" and (not df1 or (kind == "F" and not df2))
                        if st["op"] is None:
                            continue
                        if need_df:
                            self.nodf.append({"loc": loc, "raw": st["raw"]})
                            continue
                        self.check_stat(st, self.one_tail_doc)
                        self.check_df_vs_n(st)
                        self.stats.append(st)
            if p_zero:
                self.add(FIX, f"表 {ti}", "p 列", f"有 {p_zero} 处 p 写成 0 / .000（软件显示 .000 表示小于 .0005），改写为 < .001")
            # 表格里的 n(%)：按第一列（变量名）分组
            for c in range(1, width):
                group, last_key, cur = [], None, []
                for r in range(1, len(grid)):
                    key = grid[r][0] or last_key
                    if key != last_key and cur:
                        group.append(cur)
                        cur = []
                    last_key = key
                    m = NPCT_RE.search(grid[r][c])
                    if m:
                        cur.append((m, grid[r][c]))
                if cur:
                    group.append(cur)
                for g in group:
                    if len(g) >= 2:
                        self.check_pct(f"表 {ti}", g)

    # ---- 正文与表格
    def table_numbers(self, ti):
        for t, rows in self.tables:
            if t == ti:
                return [m.group(0) for r in rows for c in r for m in re.finditer(NUM, c)]
        return None

    def check_text_vs_table(self):
        for pi, text in self.paras:
            refs = {int(a or b) for a, b in TABLE_REF.findall(text)}
            if not refs:
                continue
            nums_by_t = {t: self.table_numbers(t) for t in refs}
            nums_by_t = {t: v for t, v in nums_by_t.items() if v}
            if not nums_by_t:
                continue
            vals = []
            for m in DESC_RE.finditer(text):
                if m.group("v"):
                    vals.append(m.group("v"))
                else:
                    vals += [m.group("m"), m.group("s")]
            for v in vals:
                if decimals(v) < 1:
                    continue
                x = to_float(v)
                if not any(found_in(x, decimals(v), nums) for nums in nums_by_t.values()):
                    ts = "、".join(f"表 {t}" for t in sorted(nums_by_t))
                    self.add(WARN, f"第 {pi} 段", fmt_num(v), f"正文写的 {fmt_num(v)} 在{ts} 里找不到，核对正文和表格哪个是对的")

    # ---- 全文
    def check_global(self):
        if self.nodf:
            ex = "；".join(f"{x['loc']}「{x['raw']}」" for x in self.nodf[:5])
            self.add(WARN, "全文", f"{len(self.nodf)} 处", f"检验没写自由度，读者和审稿人没法复算：{ex}。写成 t(df) = …、F(df1, df2) = … 的形式")
        if self.no_es:
            ex = "；".join(f"{x['loc']}「{stat_label(x)}」" for x in self.no_es[:6])
            self.add(WARN, "全文", f"{len(self.no_es)} 处", f"检验没在同一句里报告效应量：{ex}。APA 和多数期刊要求报告效应量（d、η²p、φ、r 等）")
        has_posthoc = POSTHOC.search(self.full)
        if (has_posthoc or self.p_count >= 10) and not CORRECTION.search(self.full):
            why = "做了事后 / 两两比较" if has_posthoc else f"全文报告了 {self.p_count} 个 p 值"
            self.add(WARN, "全文", why, "没写多重比较的校正方法（Bonferroni、Holm、Tukey、FDR 等）。审稿人常问，请写明用了哪种，或说明为什么不需要")
        if "±" in self.full and not PM_DEF.search(self.full):
            self.add(WARN, "全文", "±", "用了「±」，但没说明 ± 后面是标准差（SD）还是标准误（SE）。在表注或方法里写明，例如「M ± SD」")

    def run(self):
        self.scan_text()
        self.scan_tables()
        self.check_text_vs_table()
        self.check_global()


def found_in(x: float, d: int, nums: list[str]) -> bool:
    for s in nums:
        ds = decimals(s)
        if ds < 1:
            continue
        y = to_float(s)
        if ds >= d and abs(round(y, d) - x) < 0.5 * 10 ** -d + 1e-9:
            return True
        if ds < d and abs(y - x) <= 0.5 * 10 ** -ds + 1e-9:
            return True
    return False


# ---------------------------------------------------------------- 原始数据

def check_data(path: Path, ck: Checker) -> list[list[str]]:
    try:
        import pandas as pd
    except ImportError as e:  # pragma: no cover
        raise UserError("缺少 pandas。请用技能命令运行（会自动准备环境）") from e
    suf = path.suffix.lower()
    if suf == ".csv":
        df = None
        for enc in ("utf-8-sig", "gbk"):
            try:
                df = pd.read_csv(path, encoding=enc)
                break
            except UnicodeDecodeError:
                continue
        if df is None:
            raise UserError(f"无法读取 {path.name}，请另存为 UTF-8 编码的 CSV")
    elif suf in (".xlsx", ".xlsm"):
        df = pd.read_excel(path)
    else:
        raise UserError("原始数据请用 .csv 或 .xlsx（SPSS 的 .sav 请先另存为 .csv）")
    df.columns = [str(c).strip() for c in df.columns]
    group = next((c for c in df.columns if not pd.api.types.is_numeric_dtype(df[c]) and 2 <= df[c].nunique() <= 10), None)
    num_cols = []
    for c in df.columns:
        if c == group or not pd.api.types.is_numeric_dtype(df[c]):
            continue
        s = df[c].dropna()
        if re.search(r"编号|序号|学号|工号|^id$|^ID$|_id$", c) or (len(s) > 2 and s.is_monotonic_increasing and s.is_unique):
            continue
        num_cols.append(c)
    if not num_cols:
        raise UserError(f"{path.name} 里没有找到数值列")
    nums = [m.group(0) for _, t in ck.paras for m in re.finditer(NUM, t)]
    nums += [m.group(0) for _, rows in ck.tables for r in rows for c in r for m in re.finditer(NUM, c)]
    rows = []
    parts = [(str(g), sub) for g, sub in df.groupby(group, sort=False)] if group else [("全部", df)]
    for col in num_cols:
        for gname, sub in parts:
            s = sub[col].dropna()
            if len(s) < 2:
                continue
            m, sd = float(s.mean()), float(s.std(ddof=1))
            m2, sd2 = round_half_up(m, 2), round_half_up(sd, 2)
            fm, fs = found_in(float(m2), 2, nums), found_in(float(sd2), 2, nums)
            rows.append([col, gname, str(len(s)), m2, sd2, "✓" if fm and fs else "⚠"])
            if not (fm and fs):
                miss = "、".join(x for x, ok in ((f"M = {m2}", fm), (f"SD = {sd2}", fs)) if not ok)
                ck.add(WARN, "原始数据", f"{col}（{gname}）",
                       f"按原始数据算 {miss}，稿件里没找到这个数。可能是稿件抄错、保留位数不同，或这个变量没报告")
    if len(df) not in ck.declared_n and ck.declared_n:
        ck.add(WARN, "原始数据", f"{len(df)} 行",
               f"数据有 {len(df)} 行，稿件里写的样本量是 {'、'.join(map(str, ck.declared_n))}，确认是否删了无效数据并在文中说明")
    return rows


# ---------------------------------------------------------------- 报告

def build_report(ms_path: Path, data_path: Path | None, ck: Checker, data_rows) -> str:
    fixes = [i for i in ck.issues if i["level"] == FIX]
    warns = [i for i in ck.issues if i["level"] == WARN]
    n_text = sum(1 for s in ck.stats if s["where"] == "正文")
    L = ["# 结果与统计自查", "", f"稿件：{ms_path.name}  ",
         f"原始数据：{data_path.name if data_path else '未提供'}  ", f"检查时间：{time.strftime('%Y-%m-%d %H:%M')}", "",
         f"识别到可复算的统计检验 {len(ck.stats)} 处（正文 {n_text}、表格 {len(ck.stats) - n_text}），"
         f"稿件里的样本量：{'、'.join(map(str, ck.declared_n)) or '没找到'}。",
         "", f"**要改 {len(fixes)} 处，提醒 {len(warns)} 处。**"]
    for title, items, col in (("要改", fixes, "问题"), ("提醒", warns, "说明")):
        L += ["", f"## {title}", ""]
        if not items:
            L.append("无。")
            continue
        L += [f"| # | 位置 | 原文 | {col} |", "|---|---|---|---|"]
        for i, it in enumerate(items, 1):
            L.append(f"| {i} | {it['loc']} | {it['raw'].replace('|', '/')} | {it['msg'].replace('|', '/')} |")
    L += ["", "## 复算明细", ""]
    if ck.stats:
        L += ["| # | 位置 | 报告 | 复算 p（双侧） | 结果 |", "|---|---|---|---|---|"]
        for i, s in enumerate(ck.stats, 1):
            rep = stat_label(s) + (f", p {s['op']} {s['pv']}" if s.get("op") else "")
            pc = fmt_p(s["p_calc"]) if "p_calc" in s else "—"
            L.append(f"| {i} | {s['loc']} | {rep} | {pc} | {s['result']} |")
        L += ["", "> 复算考虑了检验值的四舍五入（例如 t = 2.31 按 2.305～2.315 算），落在报告 p 值的舍入范围内即为一致。"
              "z 按标准正态，r 按 t = r√(df / (1 − r²)) 换算。"]
    else:
        L.append("没有识别到带自由度的统计检验。识别的写法：t(58) = 2.31、F(2, 87) = 4.12、χ²(1, N = 120) = 4.45、"
                 "r(88) = −.27、z = −2.48，后面跟 p 值；表格里要有 t / F / χ² / r 列（表头或 df 列写自由度）和 p 列。")
    if data_rows is not None:
        L += ["", "## 原始数据核对", "", "| 变量 | 分组 | n | M | SD | 稿件里找到 |", "|---|---|---|---|---|---|"]
        L += ["| " + " | ".join(r) + " |" for r in data_rows]
        L += ["", "> 按原始数据算均值和标准差（样本标准差，保留两位），在稿件正文和表格里找相同的数。⚠ 表示没找到，不一定是错，请逐条确认。"]
    L += ["", "## 需人工确认", ""]
    todo = ["检验方法是否适合数据：正态性、方差齐性、独立性等前提有没有检查和报告。本工具只核对数字是否自洽。",
            "Word 公式编辑器里写的统计量、图片形式的表格读不到，请人工核对。",
            "效应量的大小怎么解释、置信区间有没有报告。",
            "做了多次检验时，是否用了校正后的 p，校正方法有没有写清楚。"]
    if not ck.declared_n:
        todo.insert(0, "稿件里没找到样本量（N = …、「共 … 名被试」），自由度与样本量是否对得上没法核对。")
    if data_path is None:
        todo.append("描述统计（均值、标准差、人数）是否和原始数据一致：可以用 --data 带上原始数据再跑一次。")
    L += [f"- [ ] {t}" for t in todo]
    L += ["", "---", "", "> 自查只核对稿件里报告的统计数字是否前后自洽，不判断研究设计和统计方法是否恰当，"
          "也发现不了数据本身的问题。结论以导师和统计专业人员的意见为准。", ""]
    return "\n".join(L)


# ---------------------------------------------------------------- 命令行

def cmd_check(args) -> int:
    ms_path = Path(args.manuscript).expanduser().resolve()
    if not ms_path.is_file():
        raise UserError(f"找不到稿件文件：{ms_path}")
    data_path = None
    if args.data:
        data_path = Path(args.data).expanduser().resolve()
        if not data_path.is_file():
            raise UserError(f"找不到原始数据文件：{data_path}")
    zp.require(args, [ms_path], mode="marks")
    if data_path:
        zp.require(args, [data_path])
    blocks = read_manuscript(ms_path)
    if not blocks:
        raise UserError(f"{ms_path.name} 里没有读到文字")
    ck = Checker(blocks)
    ck.run()
    data_rows = check_data(data_path, ck) if data_path else None
    text = build_report(ms_path, data_path, ck, data_rows)

    out = Path(args.out).expanduser().resolve() if args.out else ms_path.parent / f"结果自查_{ms_path.stem}"
    out.mkdir(parents=True, exist_ok=True)
    dest = out / REPORT_NAME
    try:
        dest.write_text(text, encoding="utf-8")
    except PermissionError as e:
        raise UserError(f"没法写入 {dest}，请关闭正在打开它的程序后重试") from e
    nf = sum(1 for i in ck.issues if i["level"] == FIX)
    nw = len(ck.issues) - nf
    n_ok = sum(1 for s in ck.stats if s.get("result", "").startswith("✓"))
    print(f"已生成自查报告：{dest}")
    print(f"统计：复算 {len(ck.stats)} 处检验，一致 {n_ok} 处｜要改 {nf} 处｜提醒 {nw} 处"
          + ("" if data_path else "｜未提供原始数据"))
    return 0


def main(argv=None) -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except Exception:
            pass
    ap = argparse.ArgumentParser(prog="results_check.py", description="结果与统计自查：复算 p 值，核对统计报告是否自洽")
    sub = ap.add_subparsers(dest="cmd", required=True)
    c = sub.add_parser("check", help="检查稿件，生成 结果与统计自查.md")
    c.add_argument("manuscript", help="稿件文件（.docx、.tex，或复制了结果部分的 .md / .txt）")
    c.add_argument("--data", "-d", help="原始数据（.csv 或 .xlsx，可选），用来核对均值和标准差")
    c.add_argument("--out", "-o", help="结果目录（默认在稿件旁边建「结果自查_稿件名」）")
    zp.add_args(c)
    args = ap.parse_args(argv)
    try:
        return cmd_check(args)
    except UserError as e:
        print(f"出错：{e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
