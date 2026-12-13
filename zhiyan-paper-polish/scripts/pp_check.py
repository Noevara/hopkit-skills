"""程序核对：模型改回来的每一段，逐句查数字、否定词、结论强弱、术语、改动幅度、新增内容、句子对应。

  review(orig, new, level, terms) → Review
    orig / new：带 ⟦n⟧ 占位符的段落文字
    Review.text：核对后的段落（不合格的句子换回原文），可以直接交给 zy_revise.apply
    Review.groups：每组句子的结果（kept / reverted / flagged，原因）
只用标准库。
"""
from __future__ import annotations

import difflib
import re
from collections import Counter
from dataclasses import dataclass, field

LIMITS = {"light": 0.20, "standard": 0.40, "deep": 0.40}
MIN_ALLOW = 3          # 再短的句子也允许改 3 个词（改冠词、单复数常常一句两三处）
RETRY_RATE = 0.30      # 一段里超过三成的句子被退回，换严格的提示再试一次

TOKEN = re.compile(r"⟦(\d+)(?::[^⟦⟧]*)?⟧")
WORDS = re.compile(r"⟦\d+⟧|[A-Za-z]+(?:['’\-][A-Za-z]+)*|\d+(?:[.,]\d+)*")
_ABBR = (r"et al|e\.g|i\.e|cf|vs|approx|ca|Fig|Figs|Eq|Eqs|Ref|Refs|Tab|No|Nos|Vol|pp|Dr|Mr|Ms|Mrs|Prof|St|Inc|Ltd|Co|Corp|"
         r"Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec|resp|incl|sp|spp|var|subsp|min|max|wt|vol")
_ABBR_END = re.compile(rf"(?:\b(?:{_ABBR})|\b[A-Z])\.$", re.I)
SENT_END = re.compile(r"(?<=[.!?])(?:⟦\d+⟧)*[\"'”’)\]]*\s+(?=[A-Z⟦\d\"“'‘(\[])")

NUMBER = re.compile(r"(?:[<>≤≥=±≈~]\s*)?(?:(?<![\w.])[-−])?\d+(?:[.,]\d+)*(?:\s*%)?")
NUM_WORDS = re.compile(r"\b(zero|one|two|three|four|five|six|seven|eight|nine|ten|eleven|twelve|thirteen|fourteen|fifteen|"
                       r"sixteen|seventeen|eighteen|nineteen|twenty|thirty|forty|fifty|sixty|seventy|eighty|ninety|hundred|"
                       r"thousand|million|billion|half|halves|third|thirds|quarter|quarters|twice|double|triple|tenfold|"
                       r"twofold|threefold|first|second|third|fourth|fifth|once|single|dozen)\b", re.I)
NEGATION = re.compile(r"\b(not|no|never|without|neither|nor|none|nothing|nobody|nowhere|cannot|lack|lacks|lacked|lacking|"
                      r"absent|absence|fail|fails|failed|unable)\b|n't\b", re.I)
HEDGE = re.compile(r"\b(may|might|could|suggests?|suggested|suggesting|indicates?|indicated|indicating|likely|"
                   r"unlikely|possibly|possible|potentially|potential|appears?|appeared|seems?|seemed|presumably|perhaps|"
                   r"probably|tentative(?:ly)?|implies|imply|implied)\b", re.I)
STRONG = re.compile(r"\b(proves?|proved|proven|demonstrates?|demonstrated|clearly|confirms?|confirmed|establish(?:es|ed)?|"
                    r"definitely|certainly|undoubtedly|conclusively|unequivocally|always|must|evidently|obviously|"
                    r"strongly|significantly|substantially|dramatically|remarkably|undeniably)\b", re.I)
ACRONYM = re.compile(r"\b[A-Z][A-Za-z]*[A-Z0-9][A-Za-z0-9]*(?:-[A-Za-z0-9]+)*\b")
CITE = re.compile(r"\[\d+(?:\s*[-–,]\s*\d+)*\]|\([A-Z][A-Za-z\-]+(?: et al\.?| and [A-Z][a-z]+)?,? (?:19|20)\d{2}[a-z]?\)")
URL = re.compile(r"https?://\S+|www\.\S+|\S+@\S+\.\w+")
CAP_WORD = re.compile(r"(?<![.!?]\s)(?<!^)\b[A-Z][a-z]{2,}\b")


@dataclass
class Group:
    o: str              # 原文这几句
    n: str              # 改后这几句
    status: str = "kept"    # kept / same / reverted / flagged
    reasons: list = field(default_factory=list)
    ratio: float = 0.0
    start: int = 0      # 在原段 flat 里的起止
    end: int = 0


@dataclass
class Review:
    text: str
    groups: list
    whole: str = ""     # 整段退回的原因（空 = 没有整段退回）

    @property
    def reverted(self) -> list:
        return [g for g in self.groups if g.status == "reverted"]

    @property
    def flagged(self) -> list:
        return [g for g in self.groups if g.status == "flagged"]

    def needs_retry(self) -> bool:
        changed = [g for g in self.groups if g.status != "same"]
        return bool(self.whole) or bool(changed) and len(self.reverted) >= 2 and len(self.reverted) / len(changed) > RETRY_RATE


def norm_tokens(s: str) -> str:
    return TOKEN.sub(lambda m: f"⟦{m.group(1)}⟧", s)


def sentences(s: str) -> list[str]:
    """按句切开，每句带着后面的空白；切出来拼回去和原文一模一样。"""
    out, last = [], 0
    for m in SENT_END.finditer(s):
        head = s[last:m.start()]
        if _ABBR_END.search(re.sub(r"(?:⟦\d+⟧)+$", "", head.rstrip("\"'”’)]"))):
            continue
        if re.search(r"\d\.$", head) and re.match(r"\d", s[m.end():]):
            continue
        out.append(s[last:m.end()])
        last = m.end()
    if last < len(s):
        out.append(s[last:])
    return out or [s]


def words(s: str) -> list[str]:
    return WORDS.findall(s)


def changed_words(a: str, b: str) -> int:
    ta, tb = [x.lower() for x in words(a)], [x.lower() for x in words(b)]
    n = 0
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, ta, tb, autojunk=False).get_opcodes():
        if tag != "equal":
            n += max(i2 - i1, j2 - j1)
    return n


def similarity(a: str, b: str) -> float:
    ta, tb = [x.lower() for x in words(a)], [x.lower() for x in words(b)]
    if not ta and not tb:
        return 1.0
    return difflib.SequenceMatcher(None, ta, tb, autojunk=False).ratio()


def align(os_: list[str], ns: list[str]) -> list[tuple[int, int, int, int]] | None:
    """句子对应：允许 1→1、1→2（一句拆两句）、2→1（两句并一句）。对不上返回 None。"""
    INF = float("inf")
    n, m = len(os_), len(ns)
    best = [[INF] * (m + 1) for _ in range(n + 1)]
    back: list[list] = [[None] * (m + 1) for _ in range(n + 1)]
    best[0][0] = 0.0
    for i in range(n + 1):
        for j in range(m + 1):
            if best[i][j] == INF:
                continue
            for di, dj, pen in ((1, 1, 0.0), (1, 2, 0.15), (2, 1, 0.15)):
                if i + di > n or j + dj > m:
                    continue
                sim = similarity("".join(os_[i:i + di]), "".join(ns[j:j + dj]))
                if sim < 0.35:
                    continue
                c = best[i][j] + (1 - sim) + pen
                if c < best[i + di][j + dj]:
                    best[i + di][j + dj] = c
                    back[i + di][j + dj] = (i, j)
    if best[n][m] == INF:
        return None
    out, i, j = [], n, m
    while (i, j) != (0, 0):
        pi, pj = back[i][j]
        out.append((pi, i, pj, j))
        i, j = pi, pj
    return out[::-1]


def _numbers(s: str) -> Counter:
    s = TOKEN.sub(" ", s)
    c = Counter(re.sub(r"\s+", "", x).replace("−", "-") for x in NUMBER.findall(s))
    c.update(x.lower() for x in NUM_WORDS.findall(s))
    return c


def _count(rx, s: str) -> int:
    return len(rx.findall(TOKEN.sub(" ", s)))


def _terms_in(s: str, terms) -> Counter:
    c = Counter()
    for t in terms:
        k = len(re.findall(rf"(?<![A-Za-z0-9]){re.escape(t)}(?![A-Za-z0-9])", s))
        if k:
            c[t] = k
    return c


def auto_terms(texts) -> set[str]:
    """全文的专有名词：缩写、基因和株系名（ABA、Col-0、CRISPR-Cas9），按原样大小写保护。"""
    out = set()
    for t in texts:
        for m in ACRONYM.findall(TOKEN.sub(" ", t)):
            if len(m) >= 2 and not m.isdigit():
                out.add(m)
    return out


def check_group(o: str, n: str, level: str, terms) -> tuple[str, list[str], float]:
    """返回 (状态, 原因, 改动比例)。"""
    if o.strip() == n.strip():
        return "same", [], 0.0
    reasons = []
    po, pn = TOKEN.findall(o), TOKEN.findall(n)
    if po != pn:
        return "reverted", ["引用、公式或带格式的文字被挪动或改了"], 1.0
    no, nn = _numbers(o), _numbers(n)
    if no != nn:
        lost = list((no - nn).elements())[:3]
        added = list((nn - no).elements())[:3]
        bits = []
        if lost and added:
            bits.append(f"数字 {'、'.join(lost)} 变成了 {'、'.join(added)}")
        elif lost:
            bits.append(f"数字 {'、'.join(lost)} 没了")
        else:
            bits.append(f"多出了数字 {'、'.join(added)}")
        reasons.append("；".join(bits))
    if _count(NEGATION, o) != _count(NEGATION, n):
        reasons.append("否定词（not、no、without 等）的个数变了，意思可能反了")
    to, tn = _terms_in(o, terms), _terms_in(n, terms)
    if to != tn:
        miss = [t for t in to if tn.get(t, 0) < to[t]][:3]
        reasons.append(f"术语 {'、'.join(miss)} 被改写了" if miss else "多出了术语表里的词")
    added = _new_content(o, n, terms)
    if added:
        reasons.append(f"加了原文没有的内容：{'、'.join(added[:3])}")
    k = changed_words(o, n)
    total = max(1, len([w for w in words(o) if not w.startswith("⟦")]))
    ratio = k / total
    allow = max(LIMITS[level] * total, MIN_ALLOW)
    if k > allow:
        reasons.append(f"改动较大（改了约 {min(100, round(ratio * 100))}% 的词，这一档上限 {round(LIMITS[level] * 100)}%）")
    if reasons:
        return "reverted", reasons, ratio
    ho, hn, so, sn = _count(HEDGE, o), _count(HEDGE, n), _count(STRONG, o), _count(STRONG, n)
    if (hn < ho and sn >= so) or (sn > so and hn <= ho):
        return "flagged", ["语气变强了（例如 may / suggest 变成 demonstrate / clearly），请确认没有把结论说过头"], ratio
    if (hn > ho and sn <= so) or (sn < so and hn >= ho):
        return "flagged", ["语气变弱了（例如 demonstrate 变成 suggest），请确认这是你想要的强度"], ratio
    return "kept", [], ratio


def _new_content(o: str, n: str, terms) -> list[str]:
    o2, n2 = TOKEN.sub(" ", o), TOKEN.sub(" ", n)
    out = []
    for rx in (CITE, URL):
        for x in rx.findall(n2):
            if x not in o2:
                out.append(x)
    low = set(w.lower() for w in words(o2))
    forms = set().union(*(_forms(w) for w in low)) if low else set()
    for x in ACRONYM.findall(n2):
        if x not in o2 and x.lower() not in low:
            out.append(x)
    for s in sentences(n2):
        for x in CAP_WORD.findall(s.strip()[1:]):
            if x.lower() not in low and not (_forms(x.lower()) & forms):
                out.append(x)
    return list(dict.fromkeys(out))


def _forms(w: str) -> set[str]:
    """一个词去掉常见词尾的几种写法；两个词有交集就算同一个词（Seedling / Seedlings、Analyse / Analysed）。"""
    out = {w}
    for suf in ("ies", "es", "s", "ed", "ing", "e"):
        if w.endswith(suf) and len(w) - len(suf) >= 3:
            out.add(w[:-len(suf)])
    return out


def review(orig: str, new: str, level: str = "standard", terms=()) -> Review:
    new = norm_tokens(new).strip()
    lead = orig[:len(orig) - len(orig.lstrip())]
    trail = orig[len(orig.rstrip()):]
    if not new:
        return Review(orig, [Group(orig, orig, "reverted", ["模型没有返回这一段"], 1.0, 0, len(orig))], "模型没有返回这一段")
    if TOKEN.findall(orig) != TOKEN.findall(new):
        return Review(orig, [Group(orig, new, "reverted", ["引用、公式或带格式的文字少了、多了或换了顺序"], 1.0, 0, len(orig))],
                      "引用、公式或带格式的文字少了、多了或换了顺序")
    os_, ns = sentences(orig), sentences(new)
    pairs = align(os_, ns)
    if pairs is None:
        return Review(orig, [Group(orig, new, "reverted", ["句子对不上原文，可能调整了段落结构"], 1.0, 0, len(orig))],
                      "句子对不上原文，可能调整了段落结构")
    groups, out, pos = [], [], 0
    for i1, i2, j1, j2 in pairs:
        o = "".join(os_[i1:i2])
        n = "".join(ns[j1:j2])
        status, reasons, ratio = check_group(o, n, level, terms)
        g = Group(o, n, status, reasons, ratio, pos, pos + len(o))
        pos += len(o)
        groups.append(g)
        if status in ("kept", "flagged"):
            ws = o[len(o.rstrip()):]
            out.append(n.rstrip() + ws)
        else:
            out.append(o)
    text = "".join(out)
    if not text.startswith(lead):
        text = lead + text.lstrip()
    if trail and not text.endswith(trail):
        text = text.rstrip() + trail
    return Review(text, groups)

