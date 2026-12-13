"""改后的稿子里新冒出来、原材料里找不到的事实：数字、日期、年份、单位名、奖项、英文词或英文专有名词。

    import zy_facts
    zy_facts.check_facts(稿子文字, [原材料文字, ...]) -> [(行号, 类别, 值, 那一行)]
    zy_facts.read_any(路径) -> 文字（docx / pdf / txt / md）

中文稿逐个查英文词；英文稿（字母占多数）只查句中大写的专有名词、全大写缩写和大小写混写的词，
英文数字词（five、twenty）当数字查。
"""
from __future__ import annotations

import re
import sys
import unicodedata
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import zy_privacy as zp  # noqa: E402

_NUM = re.compile(r"(?<![A-Za-z0-9.])(\d+(?:\.\d+)?)\s*(%|％|万|千|百|亿|k|K|w|W)?")
_DATE = re.compile(r"(?<![\d.])((?:19|20)\d{2})(?![\d.]\d)\s*(?:[年./\-]\s*(\d{1,2})(?!\d)\s*月?)?")
_LATIN = re.compile(r"(?<![A-Za-z0-9])([A-Za-z][A-Za-z0-9+#.\-]*[A-Za-z0-9+#]|[A-Za-z]{2,})(?![A-Za-z0-9])")
_CODE = re.compile(r"[〔【\[][^〔〕【】\[\]\s]{1,8}?\d+[〕】\]]")
_COMMON_LATIN = {"and", "or", "the", "of", "to", "in", "for", "with", "on", "at", "by", "a", "an", "is", "as", "cv", "jd",
                 "hr", "ok", "vs", "etc", "eg", "ie", "pdf", "md", "word", "excel", "ppt", "star", "email", "tel", "id",
                 "ps", "sop"}
_HEADER_WORDS = {"education", "experience", "skills", "projects", "awards", "summary", "profile", "work", "internship",
                 "publications", "languages", "certifications", "honors", "objective", "contact"}
_TITLE_WORDS = {"statement", "purpose", "personal", "essay", "why", "diversity", "cover", "letter", "draft", "version",
                "goals", "career", "background", "motivation", "research", "interests", "conclusion", "introduction"}

_EN_NUM = {"four": 4, "five": 5, "six": 6, "seven": 7, "eight": 8, "nine": 9, "ten": 10, "eleven": 11, "twelve": 12,
           "thirteen": 13, "fourteen": 14, "fifteen": 15, "sixteen": 16, "seventeen": 17, "eighteen": 18, "nineteen": 19,
           "twenty": 20, "thirty": 30, "forty": 40, "fifty": 50, "sixty": 60, "seventy": 70, "eighty": 80, "ninety": 90,
           "hundred": 100, "thousand": 1000}
_CN_NUM = {"四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}
_EN_NUM_RX = re.compile(r"(?<![A-Za-z])(" + "|".join(_EN_NUM) + r")(?![A-Za-z])", re.I)
_CN_NUM_RX = re.compile(r"([四五六七八九十])(?=个|名|人|篇|项|次|年|月|周|天|门|位|场|所)")
# 句中大写的专有名词：连续的大写开头词，中间可以夹 of / and / the / for / in / on / at / de
_EN_PROPER = re.compile(r"(?<![A-Za-z])([A-Z][A-Za-z0-9&'\-]*(?:[ \t]+(?:(?:of|and|the|for|in|on|at|de|&)[ \t]+)*[A-Z][A-Za-z0-9&'\-]*)*)")
_CONNECT = {"of", "and", "the", "for", "in", "on", "at", "de", "&"}
_EN_STOP = {"i", "i'm", "i've", "i'd", "my", "me", "we", "our", "dr", "mr", "ms", "mrs", "prof", "professor",
            "january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november",
            "december", "monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday",
            "english", "chinese", "mandarin", "china", "dear", "sincerely", "regards"}
_AWARD = re.compile(r"[一-龥A-Za-z0-9]{0,10}?(?:奖学金|[一二三特]等奖|金奖|银奖|铜奖|优胜奖|优秀奖|荣誉称号|标兵|三好学生|优秀毕业生|优秀学生干部)")
_AWARD_LEAD = re.compile(r"^(?:曾|先后|多次|连续)?(?:获得|荣获|获评|获|拿到|拿过|得到|评为|被评为)?了?")


def _norm(s: str) -> str:
    return unicodedata.normalize("NFKC", s)


def _num_key(v: str, unit: str | None) -> str:
    v = v.lstrip("0") or "0"
    if "." in v:
        v = v.rstrip("0").rstrip(".")
    u = (unit or "").lower().replace("％", "%")
    if u == "w":
        u = "万"
    return v + u


def is_english(text: str) -> bool:
    latin = len(re.findall(r"[A-Za-z]", text))
    han = len(re.findall(r"[一-鿿]", text))
    return latin > 3 * han and latin >= 40


def _sentence_start(t: str, i: int) -> bool:
    j = i - 1
    while j >= 0 and t[j] in " \t\"'“‘(（*_#>-":
        j -= 1
    return j < 0 or t[j] in ".!?。！？\n:：;；"


def _english_terms(t: str) -> list[tuple[int, str]]:
    out = []
    head_spans = [(m.start(), m.end()) for m in re.finditer(r"(?m)^#+[^\n]*", t)]
    for m in _EN_PROPER.finditer(t):
        if any(a <= m.start() < b for a, b in head_spans):
            continue
        words = [re.sub(r"'s$", "", w) for w in m[1].split()]
        while words and (words[0].lower() in _EN_STOP or words[0].lower() in _CONNECT):
            words = words[1:]
        while words and (words[-1].lower() in _EN_STOP or words[-1].lower() in _CONNECT):
            words = words[:-1]
        if not words:
            continue
        phrase = " ".join(words)
        multi = len(words) > 1
        odd = bool(re.search(r"[A-Z].*[A-Z]|\d|[+#]", words[0]))
        start = m.start() + m[1].find(words[0])
        if not multi and not odd and _sentence_start(t, start):
            continue
        if all(w.lower() in _HEADER_WORDS | _COMMON_LATIN | _TITLE_WORDS | _CONNECT for w in words):
            continue
        out.append((start, phrase))
    for m in re.finditer(r"(?<![A-Za-z0-9])([a-z]+[A-Z][A-Za-z0-9]*|[A-Za-z]+\+\+|[A-Za-z]#)(?![A-Za-z0-9])", t):
        out.append((m.start(), m[1]))
    return out


def _facts(text: str) -> list[tuple[int, str, str]]:
    """[(位置, 类别, 值)]"""
    t = _CODE.sub(lambda m: " " * len(m.group()), _norm(text))
    t = re.sub(r"(?<=\d),(?=\d{3}(?!\d))", "", t)
    en = is_english(t)
    out, taken = [], []
    for m in _DATE.finditer(t):
        if m[2]:
            out.append((m.start(), "日期", f"{m[1]}-{int(m[2]):02d}"))
            taken.append((m.start(), m.end()))
        elif re.fullmatch(r"(?:19|20)\d{2}", m[0].strip()):
            out.append((m.start(), "年份", m[1]))
            taken.append((m.start(), m.end()))
    for m in _NUM.finditer(t):
        if any(a <= m.start() < b for a, b in taken):
            continue
        v = m[1]
        if "." not in v and int(v) <= 3 and not m[2]:
            continue
        out.append((m.start(), "数字", _num_key(v, m[2])))
    for m in _EN_NUM_RX.finditer(t):
        out.append((m.start(), "数字", str(_EN_NUM[m[1].lower()])))
    for m in _CN_NUM_RX.finditer(t):
        out.append((m.start(), "数字", str(_CN_NUM[m[1]])))
    if en:
        for pos, w in _english_terms(t):
            out.append((pos, "英文专有名词", w))
    else:
        for m in _LATIN.finditer(t):
            w = m[1]
            if w.lower() in _COMMON_LATIN or w.lower() in _HEADER_WORDS or len(w) < 2:
                continue
            out.append((m.start(), "英文词", w))
    for m in _AWARD.finditer(t):
        v = _AWARD_LEAD.sub("", m[0])
        if len(v) >= 3:
            out.append((m.start(), "奖项", v))
    for f in zp.detect(t):
        if f.kind == "单位":
            out.append((f.start, "单位", f.value))
    return out


def _bare(v: str) -> str:
    return re.match(r"[\d.]+", v)[0]


_MULT = {"万": 10000, "千": 1000, "k": 1000, "百": 100, "亿": 100000000}


def _value(v: str) -> str:
    """12万、12k、120000 都折成 120000；带 % 的不折。"""
    m = re.fullmatch(r"([\d.]+)(.*)", v)
    if not m or m[2] == "%":
        return v
    x = float(m[1]) * _MULT.get(m[2], 1)
    return f"{x:g}" if x < 1e15 else v


def check_facts(draft: str, sources: list[str]) -> list[tuple[int, str, str, str]]:
    """稿子里每个数字、日期、英文词、单位名、奖项，原材料里有没有。"""
    have: dict[str, set] = {}
    for t in sources:
        for _, kind, v in _facts(t):
            have.setdefault(kind, set()).add(v.lower())
            if kind == "日期":
                have.setdefault("年份", set()).add(v[:4])
            if kind == "数字":
                have["数字"].update({_bare(v), _value(v)})
    flat = re.sub(r"\s+", "", _norm("\n".join(sources))).lower()
    lines = draft.splitlines()
    out, seen = [], set()
    for pos, kind, v in sorted(_facts(draft)):
        key = (kind, v.lower())
        if key in seen:
            continue
        seen.add(key)
        if kind == "数字":
            nums = have.get("数字", set())
            found = v.lower() in nums or _value(v) in nums or (not v[-1:].isdigit() and _bare(v) in nums)
        elif kind == "英文专有名词":
            parts = [w for w in v.split() if w.lower() not in _CONNECT]
            found = re.sub(r"\s+", "", v).lower() in flat or all(
                re.search(r"(?<![a-z])" + re.escape(w.lower()) + r"(?![a-z])", flat) for w in parts)
        elif kind in ("英文词", "单位", "奖项"):
            found = v.lower() in have.get(kind, set()) or re.sub(r"\s+", "", v).lower() in flat
        else:
            found = v in have.get(kind, set())
        if not found:
            line = draft.count("\n", 0, pos) + 1
            out.append((line, kind, v, lines[line - 1].strip()[:60] if line <= len(lines) else ""))
    return out


def read_any(p: Path) -> str:
    try:
        doc = zp.read_doc(p)
    except zp.Unsupported as e:
        raise SystemExit(f"读不了「{p.name}」：{e}")
    return "\n".join(u.text for u in doc.units if not u.marks_only)
