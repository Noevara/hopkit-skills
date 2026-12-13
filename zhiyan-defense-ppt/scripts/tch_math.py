"""公式渲染（matplotlib mathtext → 透明 PNG）、行内公式切分、计算题答案复算。"""

from __future__ import annotations

import ast
import hashlib
import math
import re
from dataclasses import dataclass
from pathlib import Path

INLINE = re.compile(r"(?<!\\)\$(?!\$)(.+?)(?<!\\)\$")
BLOCK = re.compile(r"^\s*\$\$(.+?)\$\$\s*$", re.S)
CJK = re.compile(r"[㐀-鿿＀-￯　-〿]")


class FormulaError(Exception):
    pass


@dataclass
class Img:
    path: Path
    w_px: int
    h_px: int
    depth_px: float
    dpi: int

    @property
    def w_in(self) -> float:
        return self.w_px / self.dpi

    @property
    def h_in(self) -> float:
        return self.h_px / self.dpi


def split_inline(text: str) -> list[tuple[str, str]]:
    """「速度 $v_0$ 不变」→ [("t","速度 "), ("m","v_0"), ("t"," 不变")]"""
    out, pos = [], 0
    for m in INLINE.finditer(text or ""):
        if m.start() > pos:
            out.append(("t", text[pos:m.start()]))
        out.append(("m", m[1]))
        pos = m.end()
    if pos < len(text or ""):
        out.append(("t", text[pos:]))
    return out


def block_of(text: str) -> str | None:
    m = BLOCK.match(text or "")
    return m[1].strip() if m else None


def has_math(text: str) -> bool:
    return bool(INLINE.search(text or "")) or block_of(text) is not None


def problem(latex: str) -> str | None:
    """写法上 mathtext 一定不支持的，先给出人话提示。"""
    if CJK.search(latex):
        return "公式里有中文。中文写在公式外面，公式里只写符号，如「$v_0$ 是初速度」"
    if re.search(r"\\begin|\\end|\\\\", latex):
        return "不支持 \\begin{...} 环境和 \\\\ 换行。多行公式请拆成几行，每行一个 $$...$$"
    return None


class Renderer:
    def __init__(self, cache: Path):
        self.cache = cache
        self._done: dict[tuple, Img] = {}

    def render(self, latex: str, size: float, color: str = "000000", dpi: int = 300) -> Img:
        key = (latex, size, color, dpi)
        if key in self._done:
            return self._done[key]
        msg = problem(latex)
        if msg:
            raise FormulaError(msg)
        from matplotlib import mathtext
        from matplotlib.font_manager import FontProperties

        self.cache.mkdir(parents=True, exist_ok=True)
        h = hashlib.md5(repr(key).encode()).hexdigest()[:12]
        p = self.cache / f"f_{h}.png"
        try:
            depth = mathtext.math_to_image(f"${latex}$", str(p), prop=FontProperties(size=size, math_fontfamily="stix"),
                                           dpi=dpi, format="png", color="#" + color)
        except Exception as e:  # noqa: BLE001
            first = str(e).strip().splitlines()
            tip = first[-1] if first else type(e).__name__
            raise FormulaError(f"公式写法不支持（{tip[:80]}）。常用写法：\\frac{{a}}{{b}}、\\sqrt{{x}}、x^{{2}}、v_{{0}}、\\vec{{F}}、\\mathrm{{d}}t") from None
        from PIL import Image

        with Image.open(p) as im:
            w, hh = im.size
        img = Img(p, w, hh, float(depth or 0), dpi)
        self._done[key] = img
        return img


# ---------------------------------------------------------------- 计算题复算

_FUNCS = {n: getattr(math, n) for n in ("sin", "cos", "tan", "asin", "acos", "atan", "atan2", "sqrt", "log", "log10",
                                        "log2", "exp", "radians", "degrees", "floor", "ceil", "factorial", "comb", "hypot")}
_FUNCS.update({"abs": abs, "round": round, "pow": pow, "min": min, "max": max, "ln": math.log})
_CONST = {"pi": math.pi, "e": math.e}


def safe_eval(expr: str) -> float:
    expr = expr.replace("^", "**").replace("×", "*").replace("÷", "/").replace("π", "pi")
    try:
        tree = ast.parse(expr, mode="eval")
    except SyntaxError:
        raise ValueError(f"算式写错了：{expr}") from None

    def ev(n):
        if isinstance(n, ast.Expression):
            return ev(n.body)
        if isinstance(n, ast.Constant) and isinstance(n.value, (int, float)):
            return n.value
        if isinstance(n, ast.BinOp):
            a, b = ev(n.left), ev(n.right)
            ops = {ast.Add: lambda: a + b, ast.Sub: lambda: a - b, ast.Mult: lambda: a * b, ast.Div: lambda: a / b,
                   ast.Pow: lambda: a ** b, ast.Mod: lambda: a % b, ast.FloorDiv: lambda: a // b}
            if type(n.op) in ops:
                return ops[type(n.op)]()
        if isinstance(n, ast.UnaryOp) and isinstance(n.op, (ast.USub, ast.UAdd)):
            v = ev(n.operand)
            return -v if isinstance(n.op, ast.USub) else v
        if isinstance(n, ast.Name) and n.id in _CONST:
            return _CONST[n.id]
        if isinstance(n, ast.Call) and isinstance(n.func, ast.Name) and n.func.id in _FUNCS and not n.keywords:
            return _FUNCS[n.func.id](*[ev(x) for x in n.args])
        raise ValueError(f"算式里只能有数字、+ - * / ^ 和 sin、sqrt 等数学函数：{expr}")

    try:
        return float(ev(tree))
    except ZeroDivisionError:
        raise ValueError(f"算式里除以 0：{expr}") from None


_NUM = re.compile(r"(?<![\w.])[-−]?\d+(?:\.\d+)?(?:\s*[×x*]\s*10\^?\s*\{?([-−]?\d+)\}?|[eE]([-+]?\d+))?")


def numbers_shown(text: str) -> list[tuple[float, float]]:
    """答案里写出来的数及其精度：「a = 4.9 m/s²」→ [(4.9, 0.05)]，「1.2×10^3」→ [(1200, 50)]"""
    t = (text or "").replace("\\times", "×").replace("\\cdot", "×").replace("−", "-")
    t = re.sub(r"(?<!10)\^\s*\{?\s*-?\d+\s*\}?|_\s*\{?\w+\}?|[²³¹⁰⁴-⁹₀-₉]", " ", t)  # 单位指数、下标
    t = re.sub(r"\$|\\,|\\;|\{|\}", " ", t)
    out = []
    for m in _NUM.finditer(t):
        raw = m.group()
        mant = re.match(r"-?\d+(?:\.\d+)?", raw.replace("−", "-"))[0]
        exp = int((m[1] or m[2] or "0").replace("−", "-"))
        dec = len(mant.split(".")[1]) if "." in mant else 0
        out.append((float(mant) * 10 ** exp, 0.5 * 10 ** (exp - dec)))
    return out


_FRAC = re.compile(r"([-−]\s*)?\\[dt]?frac\s*\{\s*(\d+(?:\.\d+)?)\s*\}\s*\{\s*(\d+(?:\.\d+)?)\s*\}"
                   r"|(?<![\w.])([-−]\s*)?(\d+(?:\.\d+)?)\s*/\s*(\d+(?:\.\d+)?)(?![\w.])")


def fractions_shown(text: str) -> list[float]:
    """答案里写成分数的数：「\\frac{1}{3}」「-2/3」→ [0.333…, -0.666…]"""
    out = []
    for m in _FRAC.finditer(text or ""):
        sign, a, b = (m[1], m[2], m[3]) if m[2] else (m[4], m[5], m[6])
        if float(b):
            out.append((-1 if sign else 1) * float(a) / float(b))
    return out


def matches(value: float, text: str) -> bool:
    for shown, half in numbers_shown(text):
        tol = max(half * 1.0001, abs(value) * 1e-9)
        if abs(shown - value) <= tol or (value and abs(shown - value) / abs(value) < 0.005):
            return True
    return any(abs(f - value) <= max(abs(value), 1) * 1e-9 for f in fractions_shown(text))


# ---------------------------------------------------------------- 行内公式 → 可编辑文字

@dataclass
class Seg:
    text: str
    italic: bool = False
    bold: bool = False
    script: int = 0  # 1 上标，-1 下标


GREEK = {n: c for n, c in zip(
    "alpha beta gamma delta epsilon varepsilon zeta eta theta vartheta iota kappa lambda mu nu xi pi varpi rho varrho "
    "sigma varsigma tau upsilon phi varphi chi psi omega".split(),
    "αβγδεεζηθϑικλμνξπϖρϱσςτυϕφχψω")}
GREEK.update({"varphi": "φ", "phi": "ϕ"})
GREEK_UP = {n: c for n, c in zip("Gamma Delta Theta Lambda Xi Pi Sigma Upsilon Phi Psi Omega".split(), "ΓΔΘΛΞΠΣΥΦΨΩ")}
SYMBOLS = {
    "times": "×", "cdot": "·", "div": "÷", "pm": "±", "mp": "∓", "le": "≤", "leq": "≤", "ge": "≥", "geq": "≥",
    "ne": "≠", "neq": "≠", "approx": "≈", "sim": "∼", "simeq": "≃", "equiv": "≡", "propto": "∝", "infty": "∞",
    "to": "→", "rightarrow": "→", "leftarrow": "←", "Rightarrow": "⇒", "Leftarrow": "⇐", "Leftrightarrow": "⇔",
    "iff": "⇔", "partial": "∂", "nabla": "∇", "sum": "∑", "prod": "∏", "int": "∫", "iint": "∬", "oint": "∮",
    "circ": "∘", "degree": "°", "prime": "′", "ldots": "…", "cdots": "⋯", "dots": "…", "angle": "∠", "perp": "⊥",
    "parallel": "∥", "in": "∈", "notin": "∉", "subset": "⊂", "subseteq": "⊆", "cup": "∪", "cap": "∩",
    "forall": "∀", "exists": "∃", "therefore": "∴", "because": "∵", "hbar": "ħ", "ell": "ℓ", "mid": "|",
    "vert": "|", "lvert": "|", "rvert": "|", "langle": "⟨", "rangle": "⟩", "{": "{", "}": "}", "%": "%",
    "_": "_", "#": "#", "&": "&", "quad": "  ", "qquad": "    ", ",": " ", ";": " ", ":": " ", " ": " ", "!": "",
    "ll": "≪", "gg": "≫", "triangle": "△", "odot": "⊙", "otimes": "⊗", "oplus": "⊕", "neg": "¬", "land": "∧",
    "lor": "∨", "emptyset": "∅", "Re": "Re", "Im": "Im", "aleph": "ℵ", "uparrow": "↑", "downarrow": "↓",
}
FUNCS = set("sin cos tan cot sec csc arcsin arccos arctan sinh cosh tanh ln log lg exp lim max min sup inf det "
            "dim ker deg arg gcd mod Pr".split())
ACCENTS = {"bar": "̄", "overline": "̅", "hat": "̂", "widehat": "̂", "tilde": "̃",
           "widetilde": "̃", "dot": "̇", "ddot": "̈"}
UPRIGHT = {"mathrm", "text", "textrm", "rm", "operatorname", "mbox", "mathup"}
BOLD = {"vec", "mathbf", "boldsymbol", "bm", "textbf"}
IGNORE = {"left", "right", "big", "Big", "bigg", "Bigg", "displaystyle", "textstyle", "limits", "nolimits"}
SPACED = set("=<>≤≥≈≠→⇒⇔≡∝∼≃∈±")


class _P:
    def __init__(self, s: str):
        self.s, self.i = s, 0

    def peek(self):
        return self.s[self.i] if self.i < len(self.s) else ""

    def token(self):
        s, i = self.s, self.i
        if i >= len(s):
            return None
        if s[i] == "\\":
            j = i + 1
            if j < len(s) and s[j].isalpha():
                while j < len(s) and s[j].isalpha():
                    j += 1
            else:
                j += 1
            self.i = j
            return ("cmd", s[i + 1:j])
        self.i += 1
        return ("ch", s[i])

    def skip_space(self):
        while self.peek() == " ":
            self.i += 1

    def arg(self, raw=False):
        """取一个参数：{...} 或单个字符 / 命令。"""
        self.skip_space()
        if self.peek() == "{":
            depth, j = 0, self.i
            while j < len(self.s):
                if self.s[j] == "\\":
                    j += 2
                    continue
                if self.s[j] == "{":
                    depth += 1
                elif self.s[j] == "}":
                    depth -= 1
                    if depth == 0:
                        break
                j += 1
            if depth:
                raise FormulaError("公式里的大括号 { } 没有配对")
            inner = self.s[self.i + 1:j]
            self.i = j + 1
            return inner
        t = self.token()
        if t is None:
            raise FormulaError("公式在 ^ _ 或命令后面缺了内容")
        return ("\\" + t[1] + " ") if t[0] == "cmd" else t[1]

    def opt(self):
        self.skip_space()
        if self.peek() == "[":
            j = self.s.index("]", self.i)
            v = self.s[self.i + 1:j]
            self.i = j + 1
            return v
        return None


def _plain(segs: list[Seg]) -> str:
    return "".join(s.text for s in segs)


def _style(segs, **kw):
    return [Seg(**{**s.__dict__, **kw}) for s in segs]


def latex_runs(latex: str, upright=False) -> list[Seg]:
    """行内公式转成可编辑文字：变量斜体、上下标、希腊字母，\\vec 按教材习惯印成黑体。"""
    msg = problem(re.sub(r"\\(?:text|mbox|textrm|textbf)\s*\{[^{}]*\}", "", latex))  # 行内 \text{合} 可以写中文
    if msg:
        raise FormulaError(msg)
    p, out = _P(latex), []
    while True:
        t = p.token()
        if t is None:
            break
        kind, v = t
        if kind == "ch":
            if v in "^_":
                arg = p.arg()
                inner = [x for x in latex_runs(arg, upright) if x.text.strip()]
                if v == "^" and _plain(inner).strip() in ("∘", "°"):
                    out.append(Seg("°"))
                elif v == "^" and _plain(inner).strip() in ("′", "′′"):
                    out.append(Seg(_plain(inner).strip()))
                else:
                    out += _style(inner, script=1 if v == "^" else -1)
            elif v == " ":
                if upright:
                    out.append(Seg(" "))
            elif v in "{}":
                continue
            elif v.isalpha():
                out.append(Seg(v, italic=not upright))
            elif v == "-":
                out.append(Seg("−"))
            elif v == "~":
                out.append(Seg(" "))
            else:
                out.append(Seg(v))
            continue
        if v in IGNORE:
            continue
        if v in GREEK:
            out.append(Seg(GREEK[v], italic=not upright))
        elif v in GREEK_UP:
            out.append(Seg(GREEK_UP[v]))
        elif v in SYMBOLS:
            out.append(Seg(SYMBOLS[v]))
        elif v in FUNCS:
            p.skip_space()
            if out and out[-1].text[-1:].isalnum():
                out.append(Seg("\u2009"))
            out.append(Seg(v + ("" if p.peek() in "(^_" else "\u2009")))
        elif v == "mathbb":
            out += [Seg("".join({"R": "ℝ", "N": "ℕ", "Z": "ℤ", "Q": "ℚ", "C": "ℂ"}.get(c, c) for c in p.arg()))]
        elif v in ("frac", "dfrac", "tfrac"):
            a, b = latex_runs(p.arg(), upright), latex_runs(p.arg(), upright)
            def wrap(x, den=False):
                t = _plain(x).strip()
                need = len(t) > 1 and (re.search(r"[+−\-\s·×/]", t) or (den and not re.match(r"[d∂]", t)))
                return [Seg("(")] + x + [Seg(")")] if need else x
            out += wrap(a) + [Seg("/")] + wrap(b, True)
        elif v == "sqrt":
            n = p.opt()
            x = latex_runs(p.arg(), upright)
            if n:
                out += _style(latex_runs(n, upright), script=1)
            out += [Seg("√")] + ([Seg("(")] + x + [Seg(")")] if len(_plain(x).strip()) > 1 else x)
        elif v in ACCENTS:
            x = latex_runs(p.arg(), upright)
            out += [Seg("".join(c + ACCENTS[v] for c in s.text), s.italic, s.bold, s.script) for s in x]
        elif v in BOLD:
            out += _style(latex_runs(p.arg(), True), bold=True, italic=False)
        elif v in UPRIGHT:
            arg = p.arg()
            out += [Seg(arg)] if v.startswith("text") or v == "mbox" else latex_runs(arg, True)
        elif v in ("mathit",):
            out += _style(latex_runs(p.arg(), True), italic=True)
        elif v == "overrightarrow":
            out += _style(latex_runs(p.arg(), True), bold=True, italic=False)
        elif v == "binom":
            a, b = _plain(latex_runs(p.arg(), upright)), _plain(latex_runs(p.arg(), upright))
            out.append(Seg(f"C({a},{b})"))
        else:
            raise FormulaError(f"行内公式里的 \\{v} 不认识。行内只用简单写法（上下标、分数、根号、希腊字母、\\vec 等）；"
                               f"复杂的公式请单独成一行，写成 $$...$$")
    return _space_ops(out)


def _space_ops(segs: list[Seg]) -> list[Seg]:
    res = []
    for i, s in enumerate(segs):
        if not s.script and s.text in SPACED | {"+", "−"} and not s.italic:
            binary = s.text in SPACED or (res and _plain(res).strip() and _plain(res).rstrip()[-1] not in "(=<>≤≥≈+−×·/^")
            if binary:
                if res and not res[-1].text.endswith(" "):
                    res.append(Seg(" "))
                res.append(s)
                res.append(Seg(" "))
                continue
        if s.text == " " and res and res[-1].text.endswith(" "):
            continue
        res.append(s)
    while res and res[-1].text == " ":
        res.pop()
    while res and res[0].text == " ":
        res.pop(0)
    return res


def clip_rich(text: str, n: int) -> str:
    """按显示长度截断带 $...$ 的文字，不切断公式。"""
    out, used = [], 0
    for kind, v in split_inline(text or ""):
        w = len(math_plain(f"${v}$") if kind == "m" else v)
        if used + w > n:
            if kind == "t":
                out.append(v[:max(n - used, 0)])
            return "".join(out).rstrip("，。、；： ") + "…"
        out.append(f"${v}$" if kind == "m" else v)
        used += w
    return "".join(out)


def math_plain(text: str) -> str:
    """把一段带 $...$ 的文字转成纯文字（估算长度、写核对清单用）。"""
    out = []
    for kind, v in split_inline(text or ""):
        if kind == "t":
            out.append(v)
        else:
            try:
                out.append(_plain(latex_runs(v)))
            except FormulaError:
                out.append(v)
    return "".join(out)
