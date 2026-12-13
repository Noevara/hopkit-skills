"""正文引注与文献表的对应检查：正文引了文末没有、文末有正文没引、编号顺序。"""

from __future__ import annotations

from dataclasses import dataclass

from refparse import Citation, Entry, fold


@dataclass
class Finding:
    kind: str
    cite: str
    where: str
    context: str
    advice: str


MISSING = "正文引了，文献表里没有"
UNCITED = "文献表里有，正文没引"
ORDER = "编号顺序"


def _author_year_match(c: Citation, entries: list[Entry]) -> Entry | None:
    sur = fold(c.surname)
    for e in entries:
        if c.year in e.years and sur and sur in fold(e.raw[:80]):
            return e
    return None


def crosscheck(cites: list[Citation], entries: list[Entry]) -> tuple[list[Finding], set[int]]:
    """返回 (发现的问题, 被正文引用过的条目 idx)。"""
    findings: list[Finding] = []
    cited: set[int] = set()
    by_label = {e.label: e for e in entries}

    num_cites = [c for c in cites if c.kind == "num"]
    first_seen: list[int] = []
    reported: set[int] = set()
    for c in num_cites:
        for n in c.nums:
            e = by_label.get(str(n))
            if e:
                cited.add(e.idx)
            elif n not in reported:
                reported.add(n)
                findings.append(Finding(MISSING, f"[{n}]", f"第 {c.para} 段", c.context,
                                        f"文献表里没有编号 {n}，请补上这条文献或改正引注编号"))
            if n not in first_seen:
                first_seen.append(n)

    missing_ay = set()
    for c in cites:
        if c.kind != "author_year":
            continue
        e = _author_year_match(c, entries)
        if e:
            cited.add(e.idx)
        elif (fold(c.surname), c.year) not in missing_ay:
            missing_ay.add((fold(c.surname), c.year))
            findings.append(Finding(MISSING, c.text, f"第 {c.para} 段", c.context,
                                    f"文献表里找不到 {c.surname}（{c.year}），请补上这条文献，或核对作者和年份是否写对"))

    if cites:
        for e in entries:
            if e.idx not in cited:
                findings.append(Finding(UNCITED, f"[{e.label}]", "文献表", e.raw[:90] + ("…" if len(e.raw) > 90 else ""),
                                        "正文没有引用这条文献：确实用到了就在正文补引注，没用到就从文献表删除"))

    labels_numeric = all(e.label.isdigit() for e in entries)
    if num_cites and labels_numeric:
        expected = [n for n in first_seen if str(n) in by_label]
        wrong = [(i + 1, n) for i, n in enumerate(expected) if n != i + 1][:5]
        if wrong:
            desc = "；".join(f"第 {i} 个首次出现的是 [{n}]" for i, n in wrong)
            findings.append(Finding(ORDER, "—", "全文", desc,
                                    "顺序编码制要求按正文中首次出现的先后编号。如果学校或期刊要求顺序编码制，请调整编号"))
    return findings, cited
