"""文字比对（排版前后正文文字是否一字不差）和修改清单。"""
from __future__ import annotations

import datetime as dt
import re
from difflib import SequenceMatcher

from lxml import etree

from docxlib import Styles, W, squash, stream, xp

COUNT_XPATH = {"图片": ".//w:drawing | .//v:imagedata", "公式": ".//m:oMath", "表格": ".//w:tbl",
               "脚注": ".//w:footnoteReference", "尾注": ".//w:endnoteReference", "批注": ".//w:commentReference"}
SIDE_PARTS = {"footnotes": "脚注文字", "endnotes": "尾注文字", "comments": "批注文字"}


def block_texts(doc, excluded=()):
    out = {}
    order = []
    for bid, t in stream(doc, Styles(doc.styles.element)):
        if bid in excluded:
            continue
        if bid not in out:
            out[bid] = ""
            order.append(bid)
        out[bid] += t
    return order, {k: squash(v) for k, v in out.items()}


def side_text(doc, kind):
    for rel in doc.part.rels.values():
        if rel.is_external or not rel.reltype.endswith("/" + kind):
            continue
        el = etree.fromstring(rel.target_part.blob)
        return squash("".join(t.text or "" for t in el.iter(W("t"))))
    return ""


def counts(doc):
    body = doc.element.body
    return {k: len(xp(body, v)) for k, v in COUNT_XPATH.items()}


NORM_SEP = re.compile(r"(?<=[\dA-Z])\s*[.．\-－—–]\s*(?=\d)")


NO_BRACKET = str.maketrans("", "", "()")


def _norm(s):
    return NORM_SEP.sub(".", s).replace("（", "(").replace("）", ")")


def _ctx(s, i, j, n=15):
    return s[max(0, i - n): i], s[i:j][:60] + ("…" if j - i > 60 else ""), s[j: j + n]


def compare_docs(orig, new, log):
    diffs = []
    if log is not None:
        excluded = log.excluded
    else:
        try:
            from classify import classify
            excluded = {b.id for b in classify(orig).blocks if b.role == "toc_old"}
        except Exception:
            excluded = set()
    order, ot = block_texts(orig, excluded)
    if log is not None:
        for bid, o, n in log.subs:
            s = ot.get(bid, "")
            if _norm(o).translate(NO_BRACKET) != _norm(n).translate(NO_BRACKET):
                diffs.append(f"内部记录不一致：{bid} 的「{o}」→「{n}」不只是编号写法变化")
            elif o and o in s:
                ot[bid] = s.replace(o, n, 1)
            else:
                diffs.append(f"内部记录不一致：{bid} 里找不到「{o}」")
    A = "".join(ot[b] for b in order)
    _, nt = block_texts(new)
    B = "".join(nt.values())
    allowed = [squash(x) for x in (log.inserts if log is not None else ["目录"])]
    if log is None:
        A, B = _norm(A), _norm(B)
    if A != B:
        p = 0
        while p < min(len(A), len(B)) and A[p] == B[p]:
            p += 1
        q = 0
        while q < min(len(A), len(B)) - p and A[-1 - q] == B[-1 - q]:
            q += 1
        a, b = A[p: len(A) - q], B[p: len(B) - q]
        if len(a) + len(b) > 40000:
            pre, x, post = _ctx(A, p, len(A) - q)
            diffs.append(f"从「…{pre}」之后开始不一致，差异范围很大")
        else:
            for op, i1, i2, j1, j2 in SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
                if op == "equal":
                    continue
                if op == "insert" and b[j1:j2] in allowed:
                    allowed.remove(b[j1:j2])
                    continue
                pre, x, post = _ctx(A, p + i1, p + i2)
                if op == "delete":
                    diffs.append(f"排版后少了「{x}」（原文：…{pre}【{x}】{post}…）")
                elif op == "insert":
                    pre, y, post = _ctx(B, p + j1, p + j2)
                    diffs.append(f"排版后多了「{y}」（排版后：…{pre}【{y}】{post}…）")
                else:
                    y = b[j1:j2][:60]
                    diffs.append(f"「{x}」变成了「{y}」（原文：…{pre}【{x}】{post}…）")
    c1, c2 = counts(orig), counts(new)
    cnt = {k: (c1[k], c2[k]) for k in c1}
    for k, (u, v) in cnt.items():
        if u != v:
            diffs.append(f"{k}数量不同：原文 {u}，排版后 {v}")
    for kind, name in SIDE_PARTS.items():
        if side_text(orig, kind) != side_text(new, kind):
            diffs.append(f"{name}不一致")
    return {"ok": not diffs, "diffs": diffs, "counts": cnt, "chars": len(A)}


# ----------------------------------------------------------------------
# 修改清单
# ----------------------------------------------------------------------

def _para_desc(raw, sec):
    d = raw.get(sec, {})
    out = []
    if "font_cn" in d or "font_en" in d:
        out.append("/".join(x for x in (d.get("font_cn"), d.get("font_en")) if x))
    if "size" in d:
        out.append(str(d["size"]))
    if d.get("bold"):
        out.append("加粗")
    if "align" in d:
        out.append(str(d["align"]))
    if "line_spacing" in d:
        v = d["line_spacing"]
        out.append(f"{v} 倍行距" if isinstance(v, (int, float)) else f"行距 {v}")
    if d.get("space_before") or d.get("space_after"):
        out.append(f"段前 {d.get('space_before', 0)}、段后 {d.get('space_after', 0)}")
    if d.get("first_indent"):
        out.append(f"首行缩进 {d['first_indent']}")
    if d.get("hanging_indent"):
        out.append(f"悬挂缩进 {d['hanging_indent']}")
    return "，".join(out)


def write_report(src, out, S, R, log, res):
    raw = R["raw"]
    L = [f"# 排版修改清单：{src.name}", "",
         f"- 原文：{src.name}（没有被改动）",
         f"- 排版结果：{out.name}",
         f"- 时间：{dt.datetime.now():%Y-%m-%d %H:%M}",
         f"- 采用格式：{raw.get('名称', '通用版')}" + (f"（格式库，{raw['版本']}）" if raw.get("版本") else "")]
    if raw.get("提醒"):
        L.append(f"- 提醒：{raw['提醒']}")
    if raw.get("规范未写明"):
        L.append(f"- 学校规范没写的项：{'、'.join(raw['规范未写明'])}")
    L.append("")
    L += ["## 一、文字比对", ""]
    if res["ok"]:
        L.append(f"结果：**一致**。原文正文共 {res['chars']} 字（不计空格、空行和目录），排版后逐字相同；"
                 "唯一的例外是第三节列出的编号写法调整。")
    else:
        L.append("结果：**发现差异**。请不要使用这份排版结果，把这份清单发给老师或技术支持。")
        L.append("")
        for d in res["diffs"][:50]:
            L.append(f"- {d}")
    L += ["", "| 项目 | 原文 | 排版后 |", "|---|---|---|"]
    for k, (a, b) in res["counts"].items():
        L.append(f"| {k} | {a} | {b} |")
    L += ["", "## 二、做了哪些调整", ""]
    for k, v in log.changes.items():
        L.append(f"- {k}：{v} 处" if v > 1 else f"- {k}")
    for n in log.notes:
        L.append(f"- {n}")
    order = {b.id: i for i, b in enumerate(S.blocks)}
    L += ["", "## 三、编号写法调整", ""]
    if log.subs:
        L += ["下面这些地方只改了编号的写法（分隔符、括号），文字内容没有变。", "",
              "| 位置 | 原文 | 改为 |", "|---|---|---|"]
        for bid, o, n in sorted(log.subs, key=lambda x: order.get(x[0], 10 ** 6)):
            L.append(f"| {bid} | {o} | {n} |")
    else:
        L.append("没有改动任何编号写法。")
    L += ["", "## 四、需要你处理", ""]
    todo = sorted(set(log.todo), key=lambda x: (order.get(x[0], 10 ** 6), x[1]))
    if todo:
        L.append("位置编号对应结构概览.md 里的编号（P 开头是段落，T 开头是表格）。")
        L.append("")
        for bid, m in todo:
            L.append(f"- **{bid}**：{m}")
    else:
        L.append("没有需要手工处理的地方。")
    L += ["", "## 五、采用的主要格式", "", "| 部分 | 格式 |", "|---|---|"]
    pg = raw.get("page", {})
    L.append(f"| 页面 | {pg.get('size', 'A4')}，上 {pg.get('margin_top')} 下 {pg.get('margin_bottom')} "
             f"左 {pg.get('margin_left')} 右 {pg.get('margin_right')} 厘米 |")
    for sec, name in (("body", "正文"), ("heading1", "一级标题"), ("heading2", "二级标题"), ("heading3", "三级标题"),
                      ("title", "摘要/目录/参考文献/致谢标题"), ("caption", "图题、表题"), ("table", "表格文字"),
                      ("references", "参考文献条目")):
        L.append(f"| {name} | {_para_desc(raw, sec)} |")
    h = raw.get("header", {})
    htxt = h.get("text", "保持原文")
    if htxt in ("保持原文", "keep"):
        oh = getattr(log, "orig_header", "")
        htxt = f"沿用原文页眉「{oh}」" if oh else "原文没有页眉，不设页眉"
    if h.get("odd_pages") in ("章标题", "chapter"):
        htxt += "（奇数页显示章标题）"
    if h.get("even_text") and h.get("even_text") != h.get("text"):
        htxt += f"；偶数页「{h['even_text']}」"
    if h.get("text_right"):
        htxt += f"；右侧「{h['text_right']}」"
    L.append(f"| 页眉 | {'不设页眉' if h.get('enabled') is False else htxt}，{_para_desc(raw, 'header')} |")
    f = raw.get("footer", {})
    L.append(f"| 页码 | 封面无页码；前置部分{f.get('front_style', '小写罗马')}；正文起阿拉伯数字从 1 开始；"
             f"格式「{f.get('format', '{page}')}」 |")
    L += ["", "## 六、打开文件后请做", "",
          "1. 用 Word 打开时，如果提示「此文档包含的域可能引用了其他文件，是否更新域」，点「是」。"
          "目录的页码、图表编号会自动填好。",
          "2. 如果没有提示，或用的是 WPS：按 Ctrl+A（Mac 为 Command+A）全选，再按 F9 更新；"
          "目录上右键选「更新域 / 更新目录」→「更新整个目录」。",
          "3. 翻一遍目录、每章开头、图表题和页眉页码，确认没有问题后再另存一份交给导师。", ""]
    return "\n".join(L)
