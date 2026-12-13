"""文档转网页：读一个 Markdown 或纯文本文件（.md/.txt），用标准库解析标题（# 一到六级）、
无序和有序列表、表格（| 分隔）、代码块（```）、引用（>）、链接、图片、粗体斜体、分隔线，
生成单文件 HTML（CSS 全部内联、h2/h3 自动目录和锚点、打印友好、可选浅色/深色主题），
另出 检查清单.xlsx 列出标题层级跳跃、表格列数不一致、空链接、代码块未闭合、图片路径不存在。
不联网、不调模型、不读用户没指定的文件。"""
from __future__ import annotations

import argparse
import html as _html
import re
import sys
from datetime import date, datetime
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

FENCE = re.compile(r"^\s{0,3}(`{3,}|~{3,})\s*([^`\s]*)")
HEAD = re.compile(r"^\s{0,3}(#{1,6})\s+(.*?)\s*#*\s*$")
HR = re.compile(r"^\s{0,3}([-*_])(?:\s*\1){2,}\s*$")
UL = re.compile(r"^(\s*)[-*+]\s+(.*)$")
OL = re.compile(r"^(\s*)(\d{1,9})[.)]\s+(.*)$")
QUOTE = re.compile(r"^\s{0,3}>\s?(.*)$")
TSEP = re.compile(r"^\s*\|?\s*:?-{2,}:?\s*(\|\s*:?-{1,}:?\s*)*\|?\s*$")
CJK = re.compile(r"[⺀-鿿　-〿＀-￯]")

THEMES = ("light", "dark")


def esc(s):
    return _html.escape(str(s), quote=True)


def blank(s):
    return s is None or not str(s).strip()


def join_lines(parts):
    if not parts:
        return ""
    out = parts[0]
    for p in parts[1:]:
        if CJK.match(out[-1:]) or CJK.match(p[:1]):
            out += p
        else:
            out += " " + p
    return out


def split_row(line):
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|"):
        s = s[:-1]
    return [c.strip() for c in s.split("|")]


def align_of(cell):
    c = cell.strip()
    left, right = c.startswith(":"), c.endswith(":")
    if left and right:
        return "center"
    if right:
        return "right"
    return "left"


# ---------- 解析 ----------

def tokenize(text):
    """切成块，同时记下代码块未闭合这类结构问题。"""
    lines = text.splitlines()
    n = len(lines)
    blocks, issues = [], []
    i = 0
    while i < n:
        line = lines[i]
        ln = i + 1
        if not line.strip():
            i += 1
            continue

        m = FENCE.match(line)
        if m:
            fence = m.group(1)
            lang = (m.group(2) or "").strip()
            start = ln
            buf, closed = [], False
            i += 1
            while i < n:
                if re.match(r"^\s{0,3}" + re.escape(fence[0]) + "{" + str(len(fence)) + r",}\s*$", lines[i]):
                    closed = True
                    i += 1
                    break
                buf.append(lines[i])
                i += 1
            if not closed:
                issues.append({"lv": "✘", "line": start, "kind": "代码块未闭合",
                               "what": f"第 {start} 行开始的代码块没有结束标记，后面全被当成代码",
                               "fix": "在代码块最后补一行 ``` 收尾"})
            blocks.append({"t": "code", "lang": lang, "text": "\n".join(buf),
                           "line": start, "closed": closed})
            continue

        m = HEAD.match(line)
        if m:
            blocks.append({"t": "h", "level": len(m.group(1)),
                           "text": m.group(2).strip(), "line": ln})
            i += 1
            continue

        if HR.match(line):
            blocks.append({"t": "hr", "line": ln})
            i += 1
            continue

        if "|" in line and i + 1 < n and "|" in lines[i + 1] and TSEP.match(lines[i + 1]):
            header, start = split_row(line), ln
            aligns = [align_of(c) for c in split_row(lines[i + 1])]
            rows = []
            j = i + 2
            while j < n and lines[j].strip() and "|" in lines[j]:
                rows.append({"line": j + 1, "cells": split_row(lines[j])})
                j += 1
            blocks.append({"t": "table", "head": header, "aligns": aligns,
                           "rows": rows, "line": start})
            i = j
            continue

        if QUOTE.match(line):
            start = ln
            buf = []
            while i < n and QUOTE.match(lines[i]):
                buf.append(QUOTE.match(lines[i]).group(1))
                i += 1
            blocks.append({"t": "quote", "text": join_lines(buf), "line": start})
            continue

        if UL.match(line) or OL.match(line):
            ordered = OL.match(line) is not None
            items, start = [], ln
            while i < n:
                mm = OL.match(lines[i]) if ordered else UL.match(lines[i])
                if not mm:
                    break
                indent = len(mm.group(1).expandtabs(4))
                txt = mm.group(3) if ordered else mm.group(2)
                items.append({"indent": indent, "text": txt, "line": i + 1})
                i += 1
            blocks.append({"t": "list", "ordered": ordered, "items": items, "line": start})
            continue

        start = ln
        buf = [line.strip()]
        i += 1
        while i < n:
            l2 = lines[i]
            if not l2.strip():
                break
            if HEAD.match(l2) or HR.match(l2) or FENCE.match(l2) or QUOTE.match(l2) \
                    or UL.match(l2) or OL.match(l2):
                break
            if "|" in l2 and i + 1 < n and TSEP.match(lines[i + 1]):
                break
            buf.append(l2.strip())
            i += 1
        blocks.append({"t": "p", "text": join_lines(buf), "line": start})
    return blocks, issues


# ---------- 行内 ----------

def inline(text, line, ctx):
    s = esc(text)

    def code(m):
        return f"<code>{m.group(1)}</code>"

    s = re.sub(r"`([^`]+)`", code, s)

    def img(m):
        alt, src = m.group(1), m.group(2)
        if not src:
            ctx["issues"].append({"lv": "⚠", "line": line, "kind": "空链接",
                                  "what": f"图片地址空着：![{alt}]()",
                                  "fix": "补上图片路径，或者删掉这张图"})
            return f'<figure class="missing"><div class="ph">图片占位：{alt or "未命名"}</div></figure>'
        if "://" in src or src.startswith("data:"):
            return f'<figure><img src="{src}" alt="{alt}" loading="lazy"></figure>'
        p = Path(src)
        full = p if p.is_absolute() else (ctx["base"] / src)
        if not full.exists():
            ctx["issues"].append({"lv": "·", "line": line, "kind": "图片路径不存在",
                                  "what": f"图片 {src} 找不到（只提示，网页里留占位）",
                                  "fix": "把图片放到文档同目录，或者把路径改对"})
            return f'<figure class="missing"><div class="ph">图片占位：{alt or src}</div></figure>'
        return f'<figure><img src="{src}" alt="{alt}" loading="lazy"></figure>'

    s = re.sub(r"!\[([^\]]*)\]\(([^)\s]*)(?:\s+&quot;[^&]*&quot;)?\)", img, s)

    def link(m):
        txt, url = m.group(1), m.group(2)
        if not url or url == "#" or not txt.strip():
            ctx["issues"].append({"lv": "⚠", "line": line, "kind": "空链接",
                                  "what": f"链接 [{'—' if not txt.strip() else txt}]({url or '空'}) 点了没有去处",
                                  "fix": "补上真实地址或 #锚点，或者改成纯文字"})
            return f'<span class="link-empty">{txt or "（空链接）"}</span>'
        return f'<a href="{url}">{txt}</a>'

    s = re.sub(r"\[([^\]]*)\]\(([^)\s]*)(?:\s+&quot;[^&]*&quot;)?\)", link, s)
    s = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", s)
    s = re.sub(r"__(.+?)__", r"<strong>\1</strong>", s)
    s = re.sub(r"(?<!\*)\*(?![\s*])([^*]+?)(?<!\s)\*(?!\*)", r"<em>\1</em>", s)
    s = re.sub(r"(?<!_)_(?![\s_])([^_]+?)(?<!\s)_(?!_)", r"<em>\1</em>", s)
    return s


def list_html(items, ordered, line, ctx):
    tag = "ol" if ordered else "ul"
    indents = sorted({it["indent"] for it in items})
    out, level = [], -1
    for it in items:
        lv = indents.index(it["indent"])
        if lv > level:
            out.append(f"<{tag}>" * (lv - level))
        elif lv < level:
            out.append(f"</li></{tag}>" * (level - lv))
        else:
            out.append("</li>")
        out.append(f"<li>{inline(it['text'], it['line'], ctx)}")
        level = lv
    if level >= 0:
        out.append("</li>" + f"</{tag}>" * (level + 1))
    return "".join(out)


def render(blocks, issues, ctx):
    out, heads = [], []
    prev = 0
    for b in blocks:
        t = b["t"]
        if t == "h":
            lv, txt = b["level"], b["text"]
            if lv > prev + 1 and prev:
                issues.append({"lv": "⚠", "line": b["line"], "kind": "标题层级跳跃",
                               "what": f"从 h{prev} 直接跳到 h{lv}：{txt or '（空标题）'}",
                               "fix": f"补一级标题，或者把这一级改成 h{prev + 1}"})
            if not txt:
                issues.append({"lv": "⚠", "line": b["line"], "kind": "空标题",
                               "what": f"h{lv} 后面没有标题文字", "fix": "补上标题，或者删掉这一行"})
            prev = lv
            anchor = f"sec-{len(heads) + 1}"
            heads.append({"level": lv, "text": txt, "anchor": anchor, "line": b["line"]})
            out.append(f'<h{lv} id="{anchor}">{inline(txt, b["line"], ctx)}'
                       f'<a class="anchor" href="#{anchor}" aria-label="锚点">#</a></h{lv}>')
        elif t == "p":
            only_img = re.fullmatch(r"!\[[^\]]*\]\([^)]*\)", b["text"].strip())
            body = inline(b["text"], b["line"], ctx)
            out.append(body if only_img else f"<p>{body}</p>")
        elif t == "hr":
            out.append("<hr>")
        elif t == "quote":
            out.append(f"<blockquote><p>{inline(b['text'], b['line'], ctx)}</p></blockquote>")
        elif t == "code":
            cls = f' class="language-{esc(b["lang"])}"' if b["lang"] else ""
            out.append(f"<pre><code{cls}>{esc(b['text'])}</code></pre>")
        elif t == "list":
            out.append(list_html(b["items"], b["ordered"], b["line"], ctx))
        elif t == "table":
            ncol = len(b["head"])
            for row in b["rows"]:
                if len(row["cells"]) != ncol:
                    issues.append({"lv": "✘", "line": row["line"], "kind": "表格列数不一致",
                                   "what": f"表头 {ncol} 列，这一行 {len(row['cells'])} 列",
                                   "fix": f"补齐或删掉多余单元格，让每行都是 {ncol} 列"})
            out.append(render_table(b, ncol, ctx))
    return out, heads


def render_table(b, ncol, ctx):
    aligns = b["aligns"] + ["left"] * max(ncol - len(b["aligns"]), 0)

    def cell(tag, txt, i, line):
        al = aligns[i] if i < len(aligns) else "left"
        style = f' style="text-align:{al}"' if al != "left" else ""
        return f'<{tag}{style}>{inline(txt, line, ctx)}</{tag}>'

    head = "".join(cell("th", c, i, b["line"]) for i, c in enumerate(b["head"]))
    body = []
    for row in b["rows"]:
        cells = row["cells"][:ncol] + [""] * max(ncol - len(row["cells"]), 0)
        body.append("<tr>" + "".join(cell("td", c, i, row["line"]) for i, c in enumerate(cells)) + "</tr>")
    return (f'<div class="table-wrap"><table><thead><tr>{head}</tr></thead>'
            f'<tbody>{"".join(body)}</tbody></table></div>')


# ---------- 分析 ----------

def analyze(text, base, title, theme):
    issues = []
    if blank(text):
        issues.append({"lv": "✘", "line": 0, "kind": "空文档",
                       "what": "这个文件里没有内容", "fix": "确认不是空文件、编码不是乱码"})
        return {"blocks": [], "issues": issues, "heads": [], "body": "",
                "title": title, "theme": theme, "empty": True}

    blocks, issues = tokenize(text)
    if not blocks:
        issues.append({"lv": "✘", "line": 0, "kind": "空文档",
                       "what": "只有空白，没有任何可转换的内容", "fix": "补上正文再转"})
        return {"blocks": [], "issues": issues, "heads": [], "body": "",
                "title": title, "theme": theme, "empty": True}

    ctx = {"base": Path(base), "issues": issues}
    body, heads = render(blocks, issues, ctx)
    issues = ctx["issues"]

    if not heads:
        issues.append({"lv": "⚠", "line": 0, "kind": "没有标题",
                       "what": "整篇没有一个 # 标题，网页标题只能用文件名",
                       "fix": "第一行加一个「# 标题」"})
    if not any(h["level"] in (2, 3) for h in heads):
        issues.append({"lv": "·", "line": 0, "kind": "目录是空的",
                       "what": "没有二级（##）或三级（###）标题，网页里就不会有目录",
                       "fix": "把正文分节，用 ## 和 ### 做小标题"})

    levels = [h["level"] for h in heads]
    return {"blocks": blocks, "issues": issues, "heads": heads,
            "body": "".join(body), "title": title, "theme": theme, "empty": False,
            "n_heading": len(heads), "n_table": sum(1 for b in blocks if b["t"] == "table"),
            "n_code": sum(1 for b in blocks if b["t"] == "code"),
            "n_list": sum(1 for b in blocks if b["t"] == "list"),
            "n_quote": sum(1 for b in blocks if b["t"] == "quote"),
            "n_link": len(re.findall(r"\[[^\]]*\]\(", text)),
            "max_level": max(levels) if levels else 0}


# ---------- HTML ----------

CSS = """
:root{--bg:#ffffff;--fg:#1f2937;--muted:#6b7280;--line:#e5e7eb;--soft:#f4f6f9;
--accent:#2f5fd0;--code-bg:#f5f7fa;--code-fg:#1f2937;--warn:#b45309}
html[data-theme="dark"]{--bg:#11151b;--fg:#e6e9ef;--muted:#9aa4b2;--line:#2a323d;
--soft:#1a2028;--accent:#7aa7ff;--code-bg:#1b2027;--code-fg:#e6e9ef;--warn:#e0a458}
*{box-sizing:border-box}
html{-webkit-text-size-adjust:100%}
body{margin:0;background:var(--bg);color:var(--fg);
font:16px/1.8 -apple-system,BlinkMacSystemFont,"Segoe UI","PingFang SC","Hiragino Sans GB",
"Microsoft YaHei",sans-serif}
.wrap{max-width:900px;margin:0 auto;padding:48px 24px 96px}
header.doc{padding-bottom:16px;border-bottom:2px solid var(--line);margin-bottom:28px}
header.doc h1{margin:0 0 8px;font-size:30px;line-height:1.35;border:0;padding:0}
header.doc .meta{color:var(--muted);font-size:14px}
nav.toc{background:var(--soft);border:1px solid var(--line);border-radius:8px;
padding:16px 22px;margin:0 0 32px}
nav.toc .toc-title{font-weight:600;margin:0 0 8px;font-size:15px;color:var(--muted)}
nav.toc ul{list-style:none;margin:0;padding:0}
nav.toc li{margin:3px 0}
nav.toc li.h3{padding-left:20px;font-size:15px}
nav.toc a{color:var(--accent);text-decoration:none}
nav.toc a:hover{text-decoration:underline}
h1,h2,h3,h4,h5,h6{line-height:1.4;margin:1.6em 0 .6em;font-weight:650}
h1{font-size:28px}h2{font-size:23px;padding-bottom:6px;border-bottom:1px solid var(--line)}
h3{font-size:19px}h4{font-size:17px}h5{font-size:16px}h6{font-size:15px;color:var(--muted)}
h1:first-child,h2:first-child{margin-top:0}
.anchor{color:var(--line);text-decoration:none;margin-left:8px;font-weight:400;opacity:0}
h1:hover .anchor,h2:hover .anchor,h3:hover .anchor,h4:hover .anchor{opacity:1}
p{margin:.8em 0}
ul,ol{margin:.7em 0;padding-left:1.6em}
li{margin:.3em 0}
li>ul,li>ol{margin:.3em 0}
blockquote{margin:1em 0;padding:.5em 1em;border-left:4px solid var(--accent);
background:var(--soft);color:var(--fg);border-radius:0 6px 6px 0}
blockquote p{margin:.3em 0}
code{font-family:ui-monospace,SFMono-Regular,Menlo,Consolas,monospace;font-size:14px;
background:var(--code-bg);color:var(--code-fg);padding:1px 5px;border-radius:4px}
pre{background:var(--code-bg);color:var(--code-fg);padding:14px 16px;border-radius:8px;
overflow:auto;border:1px solid var(--line);line-height:1.6}
pre code{background:none;padding:0;font-size:13.5px;white-space:pre}
.table-wrap{overflow-x:auto;margin:1em 0}
table{border-collapse:collapse;width:100%;font-size:15px}
th,td{border:1px solid var(--line);padding:8px 10px;vertical-align:top}
th{background:var(--soft);font-weight:600;text-align:left}
hr{border:0;border-top:1px solid var(--line);margin:2em 0}
figure{margin:1.2em 0;text-align:center}
figure img{max-width:100%;height:auto;border-radius:6px;border:1px solid var(--line)}
figure.missing .ph{border:1px dashed var(--line);color:var(--muted);padding:32px 12px;
border-radius:6px;background:var(--soft);font-size:14px}
a{color:var(--accent)}
.link-empty{border-bottom:1px dashed var(--warn);color:var(--warn)}
footer.doc{margin-top:48px;padding-top:14px;border-top:1px solid var(--line);
color:var(--muted);font-size:13px}
@media (max-width:640px){.wrap{padding:24px 16px 64px}header.doc h1{font-size:24px}h2{font-size:20px}}
@media print{
:root{--bg:#fff;--fg:#000;--muted:#444;--line:#bbb;--soft:#f6f6f6;--accent:#000}
body{font-size:12pt}
.wrap{max-width:none;padding:0}
nav.toc{page-break-after:always}
h1,h2,h3,h4{page-break-after:avoid}
pre,table,figure,blockquote{page-break-inside:avoid}
a{color:inherit;text-decoration:none}
.anchor{display:none}
}
"""


def build_html(res, title, theme):
    toc = [h for h in res["heads"] if h["level"] in (2, 3)]
    if toc:
        items = []
        for h in toc:
            cls = "h3" if h["level"] == 3 else "h2"
            items.append(f'<li class="{cls}"><a href="#{h["anchor"]}">{esc(h["text"] or "（无标题）")}</a></li>')
        nav = ('<nav class="toc"><p class="toc-title">目录</p><ul>'
               + "".join(items) + "</ul></nav>")
    else:
        nav = ""
    today = date.today().isoformat()
    return f"""<!DOCTYPE html>
<html lang="zh-CN" data-theme="{theme}">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{esc(title)}</title>
<style>{CSS}</style>
</head>
<body>
<div class="wrap">
{nav}
<main class="doc-body">
{res["body"]}
</main>
<footer class="doc">由 Markdown 转换生成（单文件，样式全部内置，可离线打开、可直接打印）。</footer>
</div>
</body>
</html>
"""


# ---------- Excel ----------

def _styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B0B0B0")
    return {
        "head": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "box": Border(left=thin, right=thin, top=thin, bottom=thin),
        "center": Alignment(horizontal="center", vertical="center"),
        "wrap": Alignment(vertical="top", wrap_text=True),
        "Font": Font,
    }


def build_check_xlsx(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter

    s = _styles()
    Font, box, center, wrap = s["Font"], s["box"], s["center"], s["wrap"]

    wb = Workbook()
    ws = wb.active
    ws.title = "问题清单"
    ws["A1"] = f"检查清单：{meta['file']}（问题 {len(res['issues'])} 条）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = meta["note"]
    head = ["级别", "行", "类型", "问题", "怎么改"]
    for j, h in enumerate(head, 1):
        ws.cell(4, j, h)
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j)
        c.font = Font(bold=True)
        c.fill = s["head"]
        c.alignment = center
        c.border = box
    r = 5
    if res["issues"]:
        for x in res["issues"]:
            ws.cell(r, 1, x["lv"])
            ws.cell(r, 2, x["line"] or "")
            ws.cell(r, 3, x["kind"])
            ws.cell(r, 4, x["what"]).alignment = wrap
            ws.cell(r, 5, x["fix"]).alignment = wrap
            for j in range(1, 6):
                ws.cell(r, j).border = box
            ws.cell(r, 1).fill = s["red"] if x["lv"] == "✘" else (
                s["yellow"] if x["lv"] == "⚠" else s["head"])
            r += 1
    else:
        ws.cell(r, 1, "·")
        ws.cell(r, 4, "没发现问题，可以直接用")
        for j in range(1, 6):
            ws.cell(r, j).border = box
    for j, w in enumerate([7, 6, 18, 62, 52], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A5"

    ws2 = wb.create_sheet("文档结构")
    head2 = ["序号", "层级", "标题", "行", "锚点", "进目录"]
    for j, h in enumerate(head2, 1):
        ws2.cell(1, j, h)
    for j, h in enumerate(head2, 1):
        c = ws2.cell(1, j)
        c.font = Font(bold=True)
        c.fill = s["head"]
        c.alignment = center
        c.border = box
    for i, h in enumerate(res["heads"], 1):
        ws2.cell(i + 1, 1, i)
        ws2.cell(i + 1, 2, f"h{h['level']}")
        ws2.cell(i + 1, 3, h["text"])
        ws2.cell(i + 1, 4, h["line"])
        ws2.cell(i + 1, 5, "#" + h["anchor"])
        ws2.cell(i + 1, 6, "是" if h["level"] in (2, 3) else "")
        for j in range(1, 7):
            ws2.cell(i + 1, j).border = box
    for j, w in enumerate([6, 7, 50, 7, 12, 8], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A2"

    ws3 = wb.create_sheet("口径说明")
    ws3["A1"] = "这份检查清单怎么来的"
    ws3["A1"].font = Font(bold=True, size=12)
    notes = [
        "✘ 必须改：不改网页会变形或者内容丢；⚠ 留意：能生成但读起来别扭；· 看一眼：只是提示。",
        "标题层级跳跃：从 h2 直接跳到 h4 这种，网页结构乱、目录也会缺级；行号是原始文档的行。",
        "表格列数不一致：表头 3 列、某行 4 列，多出来的单元格在网页里会被截掉。",
        "空链接：[文字]() 或 [文字](#)，点了没有去处，网页里画成虚线下划线。",
        "代码块未闭合：开了 ``` 没关，后面的正文全被当成代码。",
        "图片路径不存在：按文档所在目录找，找不到就留一个占位框，不影响生成。",
        "解析的是 Markdown 子集：标题、列表、表格、代码块、引用、链接、图片、粗斜体、分隔线；复杂语法按纯文本输出。",
    ]
    for i, t in enumerate(notes, 3):
        ws3.cell(i, 1, t).alignment = wrap
    ws3.column_dimensions["A"].width = 100

    wb.save(str(out))
    return True


# ---------- 命令 ----------

def load_doc(path):
    f = hk.need_file(path, ".md", ".markdown", ".txt")
    text = hk.read_text(f)
    return f, text


def title_of(a, f, res):
    if getattr(a, "title", None):
        return str(a.title).strip()
    for h in res["heads"]:
        if h["level"] == 1 and h["text"]:
            return h["text"]
    for h in res["heads"]:
        if h["text"]:
            return h["text"]
    return f.stem


def cmd_build(a):
    theme = {"深色": "dark", "黑的": "dark", "暗": "dark",
             "浅色": "light", "白的": "light", "亮": "light"}.get(
        (a.theme or "").strip(), (a.theme or "light").strip().lower())
    if theme not in THEMES:
        raise hk.UserError(f"--theme 只能写 light 或 dark：{a.theme}")
    f, text = load_doc(a.file)
    res = analyze(text, f.parent, "", theme)
    if res["empty"]:
        raise hk.UserError(f"「{f.name}」是空的，没有可转换的内容；先写点东西再转")
    title = title_of(a, f, res)
    html = build_html(res, title, theme)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    page = hk.new_path(out_dir / (a.out_name or "网页.html"))
    if page.suffix.lower() not in (".html", ".htm"):
        page = page.with_suffix(".html")
    xls = hk.new_path(out_dir / "检查清单.xlsx")
    page.write_text(html, encoding="utf-8")
    build_check_xlsx(xls, res, {"file": f.name,
                                "note": (f"来源：{f.name}；主题 {theme}；"
                                         f"标题 {title}；单文件网页，样式全部内置。")})

    nbad = sum(1 for x in res["issues"] if x["lv"] == "✘")
    nwarn = sum(1 for x in res["issues"] if x["lv"] == "⚠")
    nnote = sum(1 for x in res["issues"] if x["lv"] == "·")
    print(f"读文档：{f.name}（{len(text)} 字）")
    print(f"解析出：标题 {res['n_heading']} 个（最深 h{res['max_level']}）、"
          f"表格 {res['n_table']} 张、代码块 {res['n_code']} 个、"
          f"列表 {res['n_list']} 个、引用 {res['n_quote']} 处、链接/图片 {res['n_link']} 个")
    toc = [h for h in res["heads"] if h["level"] in (2, 3)]
    print(f"目录：{len(toc)} 条" + ("（h2/h3 自动编号锚点 sec-1、sec-2…）" if toc else "（没有 h2/h3，网页里不放目录）"))
    print(f"标题：{title}　主题：{theme}")
    print_issues(res["issues"])
    print(f"\n汇总：✘ {nbad} 条、⚠ {nwarn} 条、· {nnote} 条")
    print("\n已生成：")
    print(f"  {page}")
    print("    单文件网页：样式全在文件里，不引用外链，可离线打开、可直接打印")
    print(f"  {xls}")
    print("    问题清单 + 文档结构（每个标题的行号和锚点）+ 口径说明")
    print("\n改过文档之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def print_issues(issues):
    if not issues:
        print("\n没发现问题。")
        return
    print("\n问题：")
    for x in issues:
        where = f"第 {x['line']} 行 " if x["line"] else ""
        print(f"  {x['lv']} {where}{x['kind']}：{x['what']}")
        print(f"      → {x['fix']}")


def cmd_check(a):
    if not a.file:
        return check_self()
    f, text = load_doc(a.file)
    res = analyze(text, f.parent, "", "light")
    print(f"体检：{f.name}（{len(text)} 字）")
    if res["empty"]:
        print_issues(res["issues"])
        print("\n体检不改文件，也不出网页；文档不是空的再跑 build。")
        return 0
    print(f"标题 {res['n_heading']} 个（最深 h{res['max_level']}）、表格 {res['n_table']} 张、"
          f"代码块 {res['n_code']} 个、列表 {res['n_list']} 个、引用 {res['n_quote']} 处")
    print_issues(res["issues"])
    nbad = sum(1 for x in res["issues"] if x["lv"] == "✘")
    nwarn = sum(1 for x in res["issues"] if x["lv"] == "⚠")
    nnote = sum(1 for x in res["issues"] if x["lv"] == "·")
    print(f"\n汇总：✘ {nbad} 条、⚠ {nwarn} 条、· {nnote} 条")
    kinds = list(dict.fromkeys(x["kind"] for x in res["issues"]))
    gap = [k for k in ("标题层级跳跃", "表格列数不一致", "空链接", "代码块未闭合", "空文档") if k in kinds]
    print("查到的类别：" + ("、".join(kinds) if kinds else "没有"))
    if not gap:
        print("五类硬伤（层级跳跃、表格列数、空链接、代码块未闭合、空文档）都没查到。")
    print("\n体检不改文件，也不出网页；要出网页和检查清单跑 build。")
    return 0


def check_self():
    print("内置例子自检（文档转网页）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    base = Path("/tmp/__md2html_no_such_dir__")

    print("\n例子 1：标题、列表、表格、代码块、引用都认得")
    src = (
        "# 标题\n\n"
        "## 一节\n\n"
        "正文有**粗体**、*斜体*和 `code`。\n\n"
        "### 一小节\n\n"
        "- 甲\n- 乙\n  - 乙一\n\n"
        "1. 第一\n2. 第二\n\n"
        "| 项 | 值 |\n|---|---|\n| A | 1 |\n\n"
        "> 引用一句\n\n"
        "```python\nprint(1)\n```\n\n"
        "---\n"
    )
    r = analyze(src, base, "", "light")
    ok(r["n_heading"] == 3, f"标题 3 个（实际 {r['n_heading']}）")
    ok(r["n_list"] == 2, f"列表 2 个（无序 + 有序，实际 {r['n_list']}）")
    ok(r["n_table"] == 1 and r["n_code"] == 1 and r["n_quote"] == 1, "表格 1、代码块 1、引用 1")
    ok("<strong>粗体</strong>" in r["body"] and "<em>斜体</em>" in r["body"], "粗体、斜体转成标签")
    ok("<code>code</code>" in r["body"], "行内代码转成 <code>")
    ok(r["body"].count("<ul>") == 2 and r["body"].count("<ol>") == 1,
       "嵌套列表：外层 <ul> 里面再套一层，有序列表一个 <ol>")
    ok("<blockquote>" in r["body"] and "<hr>" in r["body"], "引用和分隔线都在")
    ok(r["issues"] == [], "这份干净的文档不报问题")

    print("\n例子 2：目录只收 h2/h3，锚点按顺序编号")
    html = build_html(r, "测试文档", "light")
    ok("<html" in html and "</html>" in html, "生成的是完整 HTML 页面")
    ok('href="#sec-2"' in html and 'id="sec-2"' in html, "h2 进目录，锚点 #sec-2")
    ok('href="#sec-3"' in html and 'id="sec-3"' in html, "h3 进目录，锚点 #sec-3")
    ok('href="#sec-1"' not in html.split("<main", 1)[0].split("<nav", 1)[-1],
       "h1 不进目录（目录里只有 h2、h3）")

    print("\n例子 3：标题层级跳跃")
    r2 = analyze("# 标题\n\n## 一节\n\n#### 跳级了\n", base, "", "light")
    ok(any(x["kind"] == "标题层级跳跃" for x in r2["issues"]), "h2 直接到 h4 → 报标题层级跳跃")
    ok(any(x["line"] == 5 for x in r2["issues"]), "行号指到第 5 行")

    print("\n例子 4：表格列数不一致")
    r3 = analyze("| A | B |\n|---|---|\n| 1 | 2 | 3 |\n", base, "", "light")
    ok(any(x["kind"] == "表格列数不一致" and x["lv"] == "✘" for x in r3["issues"]),
       "表头 2 列、数据 3 列 → ✘")
    ok(r3["body"].count("<td>") == 2, f"多出来的单元格被截掉，只输出 2 列（实际 {r3['body'].count('<td>')} 个）")

    print("\n例子 5：空链接")
    r4 = analyze("看[联系表]()，再看[附件](#)。\n", base, "", "light")
    ok(sum(1 for x in r4["issues"] if x["kind"] == "空链接") == 2, "两个空链接都报出来")
    ok("link-empty" in r4["body"], "网页里画成虚线下划线")

    print("\n例子 6：代码块未闭合")
    r5 = analyze("# 标题\n\n```bash\necho 1\n", base, "", "light")
    ok(any(x["kind"] == "代码块未闭合" and x["lv"] == "✘" for x in r5["issues"]),
       "开了 ``` 没关 → ✘")
    ok("<pre>" in r5["body"], "没闭合的内容还是按代码块输出，不丢")

    print("\n例子 7：图片路径不存在只提示")
    r6 = analyze("![现场](images/a.png)\n", base, "", "light")
    ok(any(x["kind"] == "图片路径不存在" and x["lv"] == "·" for x in r6["issues"]),
       "找不到图片 → ·（只提示）")
    ok("图片占位" in r6["body"], "网页里留占位框")

    print("\n例子 8：空文档")
    r7 = analyze("   \n\n", base, "", "light")
    ok(r7["empty"] and any(x["kind"] == "空文档" for x in r7["issues"]), "空白文件 → 空文档 ✘")

    print("\n例子 9：HTML 转义，不把正文当标签")
    r8 = analyze("正文里写 <script>alert(1)</script> 要转义。\n", base, "", "light")
    ok("&lt;script&gt;" in r8["body"] and "<script>" not in r8["body"], "尖括号被转义，不会注入脚本")

    print("\n例子 10：两种主题都写进 data-theme")
    ok('data-theme="light"' in build_html(r, "t", "light"), "light 主题")
    ok('data-theme="dark"' in build_html(r, "t", "dark"), "dark 主题")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：标题、列表、表格、代码块、引用、粗斜体、目录锚点、五类问题、转义都对。")
    return 0


SAMPLE_MD = """# 滨江花园 3# 楼项目周报

> 本报告由项目部整理，数据截至 2026 年 12 月 5 日。

## 一、本周进展

本周完成三层顶板混凝土浇筑，主体结构累计完成 62%。

- 主体结构：浇筑三层顶板，验收合格
- 二次结构：砌筑完成两层
  - 填充墙砌筑
  - 构造柱支模
- 机电预埋：随主体同步

### 1.1 质量控制

| 检查项 | 责任人 | 状态 |
|---|---|---|
| 钢筋隐蔽验收 | 张建国 | 已完成 |
| 混凝土试块 | 刘伟 |
| 模板支护 | 王强 | 已完成 | 已复查 |

#### 1.1.1 旁站记录

本周旁站 4 次，未发现违规操作。

## 二、下周计划

#### 2.1 重点部位

1. 四层钢筋绑扎
2. 模板验收
3. 混凝土浇筑

### 2.2 需要的支持

材料进场计划见[项目部联系表]()，补充说明见[附件](#)。

## 三、现场照片

![三层顶板浇筑](images/dingban.jpg)

![材料堆场](images/cailiao.jpg)

## 四、格式示例

正文里有**加粗**、*斜体*和 `行内代码`，还有一条分隔线：

---

下面是正常收尾的代码块：

```python
def check():
    return "ok"
```

最后一段是一个故意没有结束的代码块：

```bash
echo "这个代码块没有写结束标记"
"""


def cmd_sample(a):
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out = hk.new_path(out_dir / (a.out or "示例.md"))
    if out.suffix.lower() not in (".md", ".txt"):
        out = out / "示例.md"
        out = hk.new_path(out)
    out.write_text(SAMPLE_MD, encoding="utf-8")
    print(f"已存：{out}（{len(SAMPLE_MD)} 字）")
    print("里面故意留了：h2 直接跳 h4、表格少一列 / 多一列、两个空链接、"
          "两张找不到的图、结尾没闭合的代码块。")
    print("\n接着跑：build 示例.md")
    print("　　　　build 示例.md --theme dark --title \"项目周报\"")
    print("　　　　check 示例.md　（只看问题，不出网页）")
    print("　　　　check　（内置例子自检）")
    return 0


def cmd_doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            can = "能读写 Excel"
        except Exception:  # noqa: BLE001
            can, ok = "能 import，但写不了文件", False
        print(f"openpyxl {openpyxl.__version__}：{can}")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import hk_route as _hk
        mod = Path(getattr(_hk, "__file__", ""))
        print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
        for fn in ("UserError", "new_path", "need_file", "run"):
            if not hasattr(_hk, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    if sys.version_info < (3, 8):
        ok = False
        print("Python 版本太低，要 3.8 以上")
    print("解析只用标准库 re、html、pathlib；网页样式全部内联，不引用外链。")
    print("这个技能在本机运行：不联网、不用 Key、不上传文件，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="wdzw.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = cmd_doctor

    c = s.add_parser("build", help="把 Markdown 转成单文件网页，出 网页.html 和 检查清单.xlsx")
    c.add_argument("file", help="Markdown 或纯文本（.md / .txt）")
    c.add_argument("--title", help="网页标题，默认用一级标题或文件名")
    c.add_argument("--theme", default="light", help="主题：light（默认）或 dark")
    c.add_argument("--out-name", help="网页文件名，默认 网页.html")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件=内置例子自检；带文件=体检（只报问题，不出网页）")
    c.add_argument("file", nargs="?", help="Markdown 或纯文本")

    c = s.add_parser("sample", help="造示例.md，含标题、列表、表格、代码块、图片占位和 5 类预埋问题")
    c.add_argument("--out", help="存成哪个文件（默认 示例.md）")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")

    return hk.run(p, {"build": cmd_build, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
