"""字数统计、正文引用与参考文献对应、图表编号（思路同 zhiyan-submit-check 的 submit_check.py）。"""
from __future__ import annotations

import re

CJK = r"㐀-䶿一-鿿豈-﫿"
CJK_PUNCT = r"，。、；：？！“”‘’（）《》〈〉【】『』「」—…·～"


def norm_ws(s: str) -> str:
    return re.sub(r"\s+", " ", s or "").strip()


def count_words(text: str) -> tuple[int, int, int]:
    """返回（中文字数, 英文词数和数字串, 中文标点数）。"""
    zh = len(re.findall(f"[{CJK}]", text))
    rest = re.sub(f"[{CJK}]", " ", text)
    en = len(re.findall(r"[A-Za-z0-9]+(?:['’.\-][A-Za-z0-9]+)*", rest))
    punct = len(re.findall(f"[{CJK_PUNCT}]", text))
    return zh, en, punct


def snippet(s: str, n: int = 40) -> str:
    s = norm_ws(s).replace("|", "/")
    return s if len(s) <= n else s[:n] + "…"


def compress(nums: list[int]) -> str:
    out, i = [], 0
    while i < len(nums):
        j = i
        while j + 1 < len(nums) and nums[j + 1] == nums[j] + 1:
            j += 1
        out.append(str(nums[i]) if i == j else f"{nums[i]}–{nums[j]}")
        i = j + 1
    return "、".join(out)


# ---------------------------------------------------------------- 图表编号

FIG_RES = [re.compile(r"(?<![A-Za-z])(?:Figures?|Figs?\.?)\s*(\d+)(?:\s*(?:[-–—~～]|to|and|&|,)\s*(\d+))?", re.I),
           re.compile(r"(?<![流路构意蓝地试])图\s*(\d+)(?:\s*(?:[-–—~～至和、，,]|及)\s*图?\s*(\d+))?")]
TAB_RES = [re.compile(r"(?<![A-Za-z])Tables?\s*(\d+)(?:\s*(?:[-–—~～]|to|and|&|,)\s*(\d+))?", re.I),
           re.compile(r"(?<![发代列外图年课时简报量价])表\s*(\d+)(?:\s*(?:[-–—~～至和、，,]|及)\s*表?\s*(\d+))?")]
CAP_FIG = re.compile(r"^\s*(?:图|Figure|Fig\.?)\s*(\d+)(?![\d.\-–])\s*[.:：、]?\s*\S", re.I)
CAP_TAB = re.compile(r"^\s*(?:表|Table)\s*(\d+)(?![\d.\-–])\s*[.:：、]?\s*\S", re.I)


def _numbers(text: str, rx_list) -> list[int]:
    out = []
    for rx in rx_list:
        for m in rx.finditer(text):
            a = int(m.group(1))
            b = int(m.group(2)) if m.lastindex and m.lastindex >= 2 and m.group(2) else None
            if b and a < b <= a + 20 and re.search(r"[-–—~～至]|to", m.group(0)):
                out.extend(range(a, b + 1))
            else:
                out.append(a)
                if b:
                    out.append(b)
    return [n for n in out if 0 < n < 100]


def item_stats(texts: list[tuple[int, str]], rx_list, cap_rx) -> dict:
    """texts: [(段号, 文字)]。图题、表题本身不算「正文引用」。"""
    order, seen, caps = [], set(), {}
    for i, t in texts:
        m = cap_rx.match(t)
        if m and len(t) <= 80:
            caps.setdefault(int(m.group(1)), i)
            continue
        for n in _numbers(t, rx_list):
            if n not in seen:
                seen.add(n)
                order.append(n)
    allnums = seen | set(caps)
    if not allnums:
        return {"max": 0, "missing": [], "order": [], "caps": {}, "no_caption": [], "uncited_caption": []}
    mx = max(allnums)
    return {"max": mx, "missing": [n for n in range(1, mx + 1) if n not in allnums], "order": order, "caps": caps,
            "no_caption": sorted(n for n in seen if n not in caps) if caps else [],
            "uncited_caption": sorted(n for n in caps if n not in seen)}


# ---------------------------------------------------------------- 参考文献

REF_HEAD = re.compile(r"^(?:主要)?参\s*考\s*文\s*献(?:目录|列表)?$|^references?$|^bibliography$", re.I)


def split_references(texts: list[str]) -> list[str]:
    joined = "\n".join(texts)
    if re.search(r"^\s*\[\d+\]", joined, re.M):
        parts = re.split(r"(?=^\s*\[\d+\])", joined, flags=re.M)
    elif re.search(r"(?m)^\s*\d+[.、)）]\s*\S", joined):
        parts = re.split(r"(?m)(?=^\s*\d+[.、)）]\s*\S)", joined)
    else:
        parts = texts
    return [norm_ws(p) for p in parts if norm_ws(p)]


CITE_RES = [
    re.compile(r"\[(\s*\d{1,3}(?:\s*[-–—,，、]\s*\d{1,3})*\s*)\]"),
    re.compile(r"(?<![A-Za-z])Refs?\.?\s*(\d{1,3}(?:\s*(?:[-–—,]|and)\s*\d{1,3})*)", re.I),
]


def cite_numbers(text: str) -> list[int]:
    out = []
    for rx in CITE_RES:
        for m in rx.finditer(text):
            for piece in re.split(r"\s*(?:[,，、]|and)\s*", m.group(1).strip()):
                r = re.match(r"(\d+)\s*[-–—]\s*(\d+)$", piece)
                if r and int(r.group(1)) < int(r.group(2)) <= int(r.group(1)) + 50:
                    out.extend(range(int(r.group(1)), int(r.group(2)) + 1))
                elif piece.isdigit():
                    out.append(int(piece))
    return [n for n in out if n > 0]


def citation_stats(scan: list[tuple[int, str]], refs: list[str]) -> dict:
    nums = [re.match(r"^\[?\(?(\d+)", r) for r in refs]
    numbered = bool(refs) and sum(1 for m in nums if m) >= 0.8 * len(refs)
    if not numbered:
        return {"numbered": False}
    listed = [int(m.group(1)) for m in nums if m]
    order, seen, where = [], set(), {}
    for i, t in scan:
        for n in cite_numbers(t):
            if n not in seen:
                seen.add(n)
                order.append(n)
                where[n] = i
    listed_set = set(listed)
    dup = sorted({n for n in listed if listed.count(n) > 1})
    gaps = [n for n in range(1, max(listed) + 1) if n not in listed_set] if listed else []
    return {"numbered": True, "n_listed": len(listed), "order": order, "where": where,
            "out_of_range": sorted(n for n in seen if n not in listed_set),
            "uncited": [n for n in listed if n not in seen], "dup": dup, "gaps": gaps,
            "in_order": order == sorted(order)}
