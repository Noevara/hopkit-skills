"""隐私扫描：手机号、座机、邮箱、身份证号、学号、本机路径、IP 地址和用户指定的敏感词。"""

from __future__ import annotations

import re
from dataclasses import dataclass

import numcheck

_EDGE = r"(?<![0-9A-Za-z_.\-/])"
_END = r"(?![0-9A-Za-z])"

ADVICE = {
    "手机号": "删掉，或改成「联系方式见私信」",
    "座机": "删掉座机号码",
    "邮箱": "删掉；确实要留联系方式时用公开的课题组邮箱，并在命令里加 --allow 这个邮箱",
    "身份证号": "删掉，报告里不应出现身份证号",
    "学号": "删掉学号（连同「学号：」一起删）",
    "本机路径": "改成相对材料文件夹的路径（如 数据/batch3_results.csv），或只写文件名",
    "IP 地址": "删掉，内网地址会暴露实验室网络信息",
    "指定的敏感词": "删掉，或换成代称（如「合作者 A」「样品 X」）",
}

_RULES: list[tuple[str, re.Pattern]] = [
    ("身份证号", re.compile(r"(?<![0-9A-Za-z])[1-9]\d{5}(?:18|19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[0-9Xx](?![0-9A-Za-z])")),
    ("手机号", re.compile(_EDGE + r"(?:\+?86[-\s]?)?1[3-9]\d(?:[-\s]?\d{4}){2}" + _END)),
    ("座机", re.compile(_EDGE + r"(?:\(0\d{2,3}\)\s*|0\d{2,3}[-－])\d{7,8}" + _END)),
    ("邮箱", re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9\-]+(?:\.[A-Za-z0-9\-]+)*\.[A-Za-z]{2,}")),
    ("学号", re.compile(r"(?:学号|学生号|学籍号|学生证号|工号|校园卡号|一卡通号?|Student\s*(?:ID|No\.?|Number))\s*(?:是|为)?\s*[:：#]?\s*[A-Za-z]{0,4}\d{5,14}" + _END, re.I)),
    ("本机路径", re.compile(r"(?:/Users|/home)/[^/\s<>\"'：:，,；;）)]+(?:/[^\s<>\"'，,；;）)]*)?")),
    ("本机路径", re.compile(r"(?<![A-Za-z])[A-Za-z]:[\\/](?:Users|Documents and Settings)[\\/][^\\/\s<>\"']+(?:[\\/][^\s<>\"'，,；;）)]*)?", re.I)),
    ("本机路径", re.compile(r"(?<![A-Za-z])[A-Za-z]:\\[^\s<>\"'，,；;）)]+")),
    ("IP 地址", re.compile(r"(?<![0-9A-Za-z.])(?:(?:25[0-5]|2[0-4]\d|1?\d?\d)\.){3}(?:25[0-5]|2[0-4]\d|1?\d?\d)(?![0-9A-Za-z]|\.\d)")),
]
_DOI = re.compile(r"\b10\.\d{4,9}/[^\s<>\"，。；）)]+")
_ID_W = [7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2]


def _id_ok(s: str) -> bool:
    total = sum(int(c) * w for c, w in zip(s[:17], _ID_W))
    return "10X98765432"[total % 11] == s[17].upper()


def _ip_ok(s: str) -> bool:
    return not (s.startswith("127.") or s.startswith("0.") or s.startswith("255."))


@dataclass
class PHit:
    kind: str
    text: str
    area: str
    context: str
    advice: str


def split_words(words: list[str] | None) -> list[str]:
    out = []
    for w in words or []:
        out += [x.strip() for x in re.split(r"[,，、;；\s]+", w) if x.strip()]
    return list(dict.fromkeys(out))


def _context(text: str, a: int, b: int) -> str:
    left = text[max(0, a - 16):a]
    right = text[b:b + 16]
    return ("…" if a > 16 else "") + left + "【" + text[a:b] + "】" + right + ("…" if b + 16 < len(text) else "")


def scan_text(text: str, area: str, words: list[str], allow: set[str]) -> list[PHit]:
    hits: list[PHit] = []
    taken: list[tuple[int, int]] = []
    masked = _DOI.sub(lambda m: " " * len(m.group()), text)

    def add(kind, a, b):
        s = text[a:b]
        if s in allow or s.lower() in allow or any(a < y and x < b for x, y in taken):
            return
        taken.append((a, b))
        hits.append(PHit(kind, s, area, _context(text, a, b), ADVICE[kind]))

    for kind, rx in _RULES:
        src = text if kind in ("本机路径", "邮箱") else masked
        for m in rx.finditer(src):
            s = m.group()
            if kind == "身份证号" and not _id_ok(s):
                continue
            if kind == "IP 地址" and not _ip_ok(s):
                continue
            add(kind, m.start(), m.end())
    low = text.lower()
    for w in words:
        start = 0
        while (i := low.find(w.lower(), start)) >= 0:
            add("指定的敏感词", i, i + len(w))
            start = i + len(w)
    return hits


def scan_html(html_text: str, words: list[str], allow: list[str] | None = None) -> list[PHit]:
    allow_set = {a.strip() for a in allow or []} | {a.strip().lower() for a in allow or []}
    out: list[PHit] = []
    seen = set()
    for it in numcheck.html_items(html_text):
        area = it.area + {"attr": "（属性）", "comment": "（注释）"}.get(it.kind, "")
        for h in scan_text(it.full, area, words, allow_set):
            key = (h.kind, h.text, h.area, h.context)
            if key not in seen:
                seen.add(key)
                out.append(h)
    return out


def _cell(s: str) -> str:
    return s.replace("|", "／").replace("\n", " ")


def markdown(hits: list[PHit], words: list[str], public: bool) -> list[str]:
    scope = "手机号、座机、邮箱、身份证号、学号、本机路径（/Users/…、C:\\Users\\…）、IP 地址"
    if words:
        scope += f"，以及你指定的 {len(words)} 个敏感词（{'、'.join(words)}）"
    lines = [f"检查范围：{scope}。", ""]
    if hits:
        lines += ["| 类型 | 区块 | 命中内容 | 上下文 | 怎么处理 |", "|---|---|---|---|---|"]
        for h in hits:
            lines.append(f"| {h.kind} | {_cell(h.area)} | {_cell(h.text)} | {_cell(h.context)} | {h.advice} |")
        lines += ["", "改报告内容 JSON（不是改网页）后重新 build。" + ("" if public else "要公开发布时加 --public，有命中会拒绝生成。")]
    else:
        lines.append("没有发现。")
    if not words:
        lines += ["", "没有指定 --private 敏感词。人名、合作单位、未公开的数据代号程序认不出来，请自己看一遍，或者用 --private 列出来让程序查。"]
    return lines


def terminal_lines(hits: list[PHit]) -> list[str]:
    return [f"  [{h.kind}] 「{h.area}」{h.text}：{h.context} → {h.advice}" for h in hits]
