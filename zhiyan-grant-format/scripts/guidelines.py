"""从当年申请指南 / 通知（.txt）和申请书模板文字里提取数字限制：字数、页数、预算比例和上限、匿名要求。

只提取用户材料里写明的内容，不内置任何年份、任何基金的具体规定。
"""
from __future__ import annotations

import re
from pathlib import Path

from docxlib import UserError
from textcheck import norm_ws

MAX_OPS = r"不超过|不多于|不得超过|不宜超过|不应超过|不能超过|原则上不超过|一般不超过|最多不超过|最高不超过|最多|控制在|限于|限|少于|低于|不高于|不得高于"
MIN_OPS = r"不少于|不低于|不得少于|至少"
SOFT = re.compile(r"建议|原则上|一般(?:不|在|为|应|控制)|不宜|为宜|左右|大约|约")
LEN_RE = re.compile(rf"(?P<op>{MIN_OPS}|{MAX_OPS}|以)?\s*(?P<n>\d+(?:\.\d+)?)\s*(?P<mul>万|千)?\s*(?P<unit>个?字|页)(?![号体型距码眉脚面边])(?P<post>以内|以下|之内|以上|左右)?")
PCT_RE = re.compile(r"(?P<n>\d+(?:\.\d+)?)\s*[%％]")
AMT_RE = re.compile(r"(?P<n>\d+(?:\.\d+)?)\s*(?P<u>万元|元)(?P<post>以内|以下|以上)?")
OP_IN = re.compile(rf"(?:{MAX_OPS})")
ANON = re.compile(r"匿名|(?:不得|不能|不要|禁止)(?:出现|透露|显示|填写|写入|含有|包含)[^。；;\n]{0,40}(?:姓名|单位|身份|个人信息|项目编号|批准号)|"
                  r"(?:姓名|单位|身份)[^。；;\n]{0,30}(?:不得|不能|不要|禁止)(?:出现|透露|显示)")
BUDGET_WORDS = re.compile(r"预算|经费|费用|包干|直接费|间接费|劳务费|设备费|业务费|资助强度|申请金额")
FORMAT_WORDS = re.compile(r"字号|号字|行距|页边距|字体|宋体|黑体|仿宋|楷体|Times|A4|版式|装订|页码|双面|单面")
WHOLE_WORDS = re.compile(r"全文|正文|全部|总字数|总篇幅|申请书|活页|报告|论证|材料|整体|本表")


def read_text(path: Path, what: str = "指南") -> str:
    if not path.is_file():
        raise UserError(f"找不到{what}文件：{path}")
    if path.suffix.lower() not in (".txt", ".md"):
        raise UserError(f"{what}请复制粘贴成 .txt 文件（不支持 PDF / 网页 / Word，可在 Word 里全选复制后粘贴到记事本保存）")
    for enc in ("utf-8-sig", "gbk", "utf-16"):
        try:
            return path.read_text(encoding=enc)
        except (UnicodeDecodeError, UnicodeError):
            continue
    raise UserError(f"{what} {path.name} 的编码无法识别，请另存为 UTF-8 编码的 .txt")


def sentences(text: str) -> list[str]:
    out = []
    for s in re.split(r"(?<=[。；;!！?？])|\n", text):
        s = norm_ws(s)
        if s:
            out.append(s)
    return out


def length_limits(text: str, source: str) -> list[dict]:
    """[{unit: 字/页, op: max/min/about, n, soft, pre, sentence, source}]"""
    out = []
    for s in sentences(text):
        for m in LEN_RE.finditer(s):
            op, post = m.group("op") or "", m.group("post") or ""
            if op == "以" and not post:
                continue
            if post == "左右":
                kind = "about"
            elif re.fullmatch(MIN_OPS, op) or post == "以上":
                kind = "min"
            elif op or post in ("以内", "以下", "之内"):
                kind = "max"
            else:
                continue
            n = float(m.group("n")) * {"万": 10000, "千": 1000}.get(m.group("mul") or "", 1)
            pre = s[:m.start()]
            unit = "页" if m.group("unit") == "页" else "字"
            out.append({"unit": unit, "op": kind, "n": int(n), "soft": bool(SOFT.search(pre[-12:] + op + post)),
                        "pre": pre, "sentence": s, "source": source, "raw": m.group(0).strip()})
    return out


def resolve_scope(lim: dict, heads: list[dict]) -> tuple[str, dict | None]:
    """限制针对哪一部分：('head', 标题) / ('abstract', None) / ('whole', None) / ('unknown', None)。"""
    if lim.get("head") is not None:
        return "head", lim["head"]
    pre = re.sub(r"[\s　]", "", lim["pre"])
    # 「不含参考文献」「不包括附件」里的名称不是限制对象
    pre = re.sub(r"(?:不含|不包含|不包括|不计|除去?|扣除|剔除)[^，,。；;）)]*", "", pre)
    # 引号里的名称优先
    quoted = re.findall(r"[「“\"《【]([^」”\"》】]{2,30})[」”\"》】]", pre)
    best, pos = None, -1
    for h in heads:
        c = h["core"]
        if not c:
            continue
        k = pre.rfind(c)
        if k > pos:
            best, pos = h, k
        for q in quoted:
            if len(q) >= 2 and (q in c or c in q) and pos < 0:
                best, pos = h, 0
    if best is not None:
        return "head", best
    if "摘要" in pre:
        return "abstract", None
    if WHOLE_WORDS.search(pre) or not pre.strip("：:，,。 "):
        return "whole", None
    return "unknown", None


def budget_limits(text: str, subjects: list[str]) -> tuple[list[dict], list[str]]:
    """预算比例和金额上限。返回（限制列表, 没能对应到科目的原文）。"""
    out, unmatched = [], []
    subj_sorted = sorted({s for s in subjects if s}, key=len, reverse=True)
    for s in sentences(text):
        if not BUDGET_WORDS.search(s) and not any(x in s for x in subj_sorted):
            continue
        for rx, kind in ((PCT_RE, "pct"), (AMT_RE, "amount")):
            for m in rx.finditer(s):
                pre = s[:m.start()]
                post = s[m.end():m.end() + 4]
                ops = list(OP_IN.finditer(pre))
                gpost = m.groupdict().get("post") or ""
                if gpost == "以上" or re.match(r"\s*(?:以上|及以上)", post):
                    continue
                if not ops and not re.match(r"\s*(?:以内|以下)", post) and not gpost:
                    continue
                if ops and len(pre) - ops[-1].end() > 30:
                    continue
                if re.search(r"约|平均|左右|一般为|资助强度", pre) and kind == "amount" and not ops:
                    continue
                cut = ops[-1].start() if ops else len(pre)
                subj_part, base_part = pre[:cut], pre[ops[-1].end():] if ops else ""
                if "占" in subj_part:
                    a, b = subj_part.rsplit("占", 1)
                    subj_part, base_part = a, b + base_part
                subj = _last_subject(subj_part, subj_sorted)
                item = {"kind": kind, "n": float(m.group("n")), "sentence": s, "subject": subj,
                        "unit": m.groupdict().get("u") or "%", "base_text": base_part.strip("的 ，,")}
                if kind == "pct":
                    if re.search(r"扣除|除去|剔除|减去|不含|不包括|以外", base_part):
                        item["base"] = None
                    elif "直接费" in base_part:
                        item["base"] = "direct"
                    else:
                        bs = _last_subject(base_part, subj_sorted)
                        if bs:
                            item["base"] = ("subject", bs)
                        elif re.search(r"申请|资助|总|项目经费|经费总额|预算总额|经费", base_part):
                            item["base"] = "total"
                        else:
                            item["base"] = None
                    if subj is None:
                        unmatched.append(s)
                        continue
                else:
                    if subj is None:
                        if re.search(r"申请|资助|项目|总|经费|预算", subj_part):
                            item["subject"] = "__total__"
                        else:
                            unmatched.append(s)
                            continue
                out.append(item)
    return out, list(dict.fromkeys(unmatched))


def _last_subject(text: str, subjects: list[str]) -> str | None:
    best, pos = None, -1
    for sub in subjects:
        k = text.rfind(sub)
        if k >= 0 and (k > pos or (k == pos and best and len(sub) > len(best))):
            best, pos = sub, k
    if best is None:
        # 「劳务费」写成「劳务」、「间接费用」写成「间接费」等
        for sub in subjects:
            stem = re.sub(r"(?:费用|费)$", "", sub)
            if len(stem) >= 2 and stem in text:
                return sub
    return best


def read_guidelines(path: Path) -> dict:
    text = read_text(path, "指南")
    sents = sentences(text)
    return {
        "name": path.name, "text": text,
        "lengths": length_limits(text, "指南"),
        "anon": [s for s in sents if ANON.search(s) and len(s) >= 10],
        "budget_sents": [s for s in sents if BUDGET_WORDS.search(s)],
        "format_sents": [s for s in sents if FORMAT_WORDS.search(s) and not BUDGET_WORDS.search(s) and len(s) >= 10],
    }
