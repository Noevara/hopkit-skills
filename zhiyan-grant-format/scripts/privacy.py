"""匿名检查：用户指定的姓名 / 单位 / 项目编号等敏感词，联系方式等个人信息，以及「本人」「我们团队前期发表」等间接透露身份的写法。

个人信息规则取自 zhiyan-html-report 的 privacy.py，另加了申请书里常见的身份写法。
"""
from __future__ import annotations

import re

_EDGE = r"(?<![0-9A-Za-z_.\-/])"
_END = r"(?![0-9A-Za-z])"

ADVICE = {
    "指定词": "删掉，或改成不指向具体人和单位的说法（如「前期研究」「某高校」）",
    "手机号": "删掉联系方式",
    "座机": "删掉联系方式",
    "邮箱": "删掉邮箱",
    "身份证号": "删掉身份证号",
    "学号/工号": "删掉学号、工号",
    "疑似项目编号": "删掉项目编号；前期成果是否可写、怎么写，按当年《指南》的要求",
    "自述前期成果": "去掉主语，改成客观表述（如「前期研究已……」「已有工作表明……」）；成果名称、刊物等能否列出，按当年《指南》的要求",
    "第一人称": "改成「本研究」「本课题」或无主语句",
    "团队自称": "改成「前期研究」「已有工作」，不要写「我们团队 / 本课题组」",
    "所在单位": "删掉，或改成不指向具体单位的说法",
}

_RULES: list[tuple[str, re.Pattern]] = [
    ("身份证号", re.compile(r"(?<![0-9A-Za-z])[1-9]\d{5}(?:18|19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[0-9Xx](?![0-9A-Za-z])")),
    ("手机号", re.compile(_EDGE + r"(?:\+?86[-\s]?)?1[3-9]\d(?:[-\s]?\d{4}){2}" + _END)),
    ("座机", re.compile(_EDGE + r"(?:\(0\d{2,3}\)\s*|0\d{2,3}[-－])\d{7,8}" + _END)),
    ("邮箱", re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9\-]+(?:\.[A-Za-z0-9\-]+)*\.[A-Za-z]{2,}")),
    ("学号/工号", re.compile(r"(?:学号|工号|职工号|Student\s*(?:ID|No\.?))\s*(?:是|为)?\s*[:：#]?\s*[A-Za-z]{0,4}\d{5,14}" + _END, re.I)),
    ("疑似项目编号", re.compile(r"(?:批准号|项目编号|项目批准号|资助编号|课题编号|项目号|立项编号|编号)\s*(?:是|为)?\s*[:：]?\s*[A-Za-z0-9][A-Za-z0-9\-]{4,}")),
    ("疑似项目编号", re.compile(r"(?<![A-Za-z0-9])\d{2}[A-Z]{1,4}\d{3,4}(?![A-Za-z0-9])")),
    ("自述前期成果", re.compile(r"(?:本人|笔者|申请人(?:本人)?|我们?(?:的)?(?:团队|课题组|研究组|实验室)|本?课题组|本团队|研究团队)"
                          r"[^，。；;,\n]{0,10}?(?:主持|承担|负责|参与|发表|出版|获得|获批|获|完成|申请到|撰写)")),
    ("自述前期成果", re.compile(r"我(?![国省市区县军党])们?[^，。；;,\n]{0,4}?(?:曾经?|已经?|先后|此前|前期|近年来?)[^，。；;,\n]{0,6}?"
                          r"(?:主持|承担|负责|参与|发表|出版|获得|获批|获|完成|申请到|撰写|提出|开展)")),
    ("团队自称", re.compile(r"(?:本|我们?(?:的)?)(?:课题组|研究团队|团队|研究组|实验室|研究室|研究中心)")),
    ("所在单位", re.compile(r"我校|本校|我院|本院|我所|本所|我系|本系|我单位|本单位|我中心|我们学校|我们学院")),
    ("第一人称", re.compile(r"本人|笔者|鄙人")),
]
_DOI = re.compile(r"\b10\.\d{4,9}/[^\s<>\"，。；）)]+")
_ID_W = [7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2]


def _id_ok(s: str) -> bool:
    total = sum(int(c) * w for c, w in zip(s[:17], _ID_W))
    return "10X98765432"[total % 11] == s[17].upper()


def split_words(words: list[str] | None) -> list[str]:
    out = []
    for w in words or []:
        out += [x.strip() for x in re.split(r"[,，、;；\s]+", w) if x.strip()]
    return list(dict.fromkeys(out))


def _context(text: str, a: int, b: int) -> str:
    left = text[max(0, a - 14):a]
    right = text[b:b + 14]
    return ("…" if a > 14 else "") + left + "【" + text[a:b] + "】" + right + ("…" if b + 14 < len(text) else "")


def scan_text(text: str, words: list[str], identity: bool = True) -> list[dict]:
    """返回 [{kind, text, context, advice}]；同一位置只报一次（指定词优先，其次是长的匹配）。"""
    cands = []
    low = text.lower()
    for w in words:
        start = 0
        while (i := low.find(w.lower(), start)) >= 0:
            cands.append((0, i, i + len(w), "指定词"))
            start = i + len(w)
    masked = _DOI.sub(lambda m: " " * len(m.group()), text)
    for prio, (kind, rx) in enumerate(_RULES, 1):
        if not identity and kind in ("自述前期成果", "团队自称", "所在单位", "第一人称"):
            continue
        for m in rx.finditer(text if kind == "邮箱" else masked):
            if kind == "身份证号" and not _id_ok(m.group()):
                continue
            cands.append((prio, m.start(), m.end(), kind))
    cands.sort(key=lambda c: (c[0] != 0, -(c[2] - c[1]), c[0]))
    taken, hits = [], []
    for _, a, b, kind in cands:
        if any(a < y and x < b for x, y in taken):
            continue
        taken.append((a, b))
        hits.append((a, {"kind": kind, "text": text[a:b], "context": _context(text, a, b), "advice": ADVICE[kind]}))
    return [h for _, h in sorted(hits, key=lambda x: x[0])]
