"""把报告内容（JSON）排成单文件 HTML：样式内联、图表是内联 SVG、图片 base64 内嵌，不请求任何外部资源。"""

from __future__ import annotations

import base64
import datetime as dt
import html
import json
import math
import re
from dataclasses import dataclass, field
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import datatools as dtl
from materials import Doc

THEMES = {
    "研究进展报告": {"cls": "k-progress", "primary": "#1F3A5F", "accent": "#D9822B", "tint": "#EDF2F8", "soft": "#C9D6E3", "bg": "#F3F5F8"},
    "文献综述": {"cls": "k-review", "primary": "#0E4D4A", "accent": "#B8901F", "tint": "#E8F3F1", "soft": "#BFD9D5", "bg": "#FAFAF7"},
    "项目看板": {"cls": "k-board", "primary": "#3B2D5C", "accent": "#E07A3F", "tint": "#F0EDF6", "soft": "#D2CBE3", "bg": "#F2F1F6"},
}
KIND_ALIASES = {
    "进展报告": "研究进展报告", "研究进展": "研究进展报告", "进展": "研究进展报告", "周报": "研究进展报告", "组会汇报": "研究进展报告", "汇报": "研究进展报告",
    "综述": "文献综述", "文献综述页": "文献综述", "文献": "文献综述",
    "看板": "项目看板", "研究看板": "项目看板", "项目看板页": "项目看板",
}
AUTHOR_LABEL = {"研究进展报告": "汇报人", "文献综述": "整理人", "项目看板": "负责人"}
SERIES = ["#3A8FB7", "#4E9A6B", "#B5517A", "#7A7A7A"]
STATUS = [
    (("未动", "未开始", "没做", "未做", "未完成", "待办", "逾期"), "todo"),
    (("进行中", "部分", "推进中", "未完", "进行"), "doing"),
    (("完成",), "done"),
    (("调整", "取消", "推迟", "暂缓", "改为"), "adj"),
]
DEFAULT_TITLES = {"plan_review": "上次计划完成情况", "issues": "遇到的问题", "next": "下一步计划", "discussion": "请老师指导",
                  "kanban": "项目看板", "timeline": "里程碑", "literature": "文献卡片", "metrics": "关键指标"}
IMG_MIME = {".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".gif": "image/gif", ".webp": "image/webp",
            ".svg": "image/svg+xml", ".bmp": "image/bmp"}
FULL_ON_BOARD = {"kanban", "timeline", "table", "chart", "metrics", "plan_review", "literature"}


class SpecError(Exception):
    pass


@dataclass
class Ctx:
    spec_dir: Path
    roots: list[Path]
    kind: str
    date: str
    show_sources: bool = True
    warnings: list[str] = field(default_factory=list)
    chart_notes: list[str] = field(default_factory=list)
    manual: list[str] = field(default_factory=list)
    chart_blocks: list[str] = field(default_factory=list)
    extra_docs: list[Doc] = field(default_factory=list)
    images: int = 0

    @property
    def theme(self) -> dict:
        return THEMES[self.kind]

    def resolve(self, p: str) -> Path:
        cand = Path(p).expanduser()
        if cand.is_absolute():
            return cand
        for base in [*self.roots, self.spec_dir]:
            if (base / cand).exists():
                return base / cand
        return (self.roots[0] if self.roots else self.spec_dir) / cand

    def rel(self, path: Path) -> str:
        for base in self.roots:
            try:
                return path.resolve().relative_to(base.resolve()).as_posix()
            except ValueError:
                continue
        return path.name


def normalize_kind(k) -> str:
    k = str(k or "研究进展报告").strip()
    return KIND_ALIASES.get(k, k)


# ---------- 文字 ----------

def esc(s) -> str:
    return html.escape("" if s is None else str(s), quote=True)


def rich(s) -> str:
    out = esc(s)
    out = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", out)
    return out.replace("\n", "<br>")


def as_list(v) -> list:
    if v is None:
        return []
    return v if isinstance(v, list) else [v]


def srcs(v) -> list[str]:
    return [str(s) for s in as_list(v) if str(s).strip()]


def tip(src: list[str]) -> str:
    return f' title="依据：{esc("；".join(src))}"' if src else ""


def text_em(s: str) -> float:
    w = 0.0
    for ch in str(s):
        o = ord(ch)
        if o >= 0x2E80:
            w += 1.0
        elif ch == " ":
            w += 0.3
        elif ch.isupper() or ch.isdigit():
            w += 0.62
        else:
            w += 0.52
    return w


def status_cls(status: str) -> str:
    for words, cls in STATUS:
        if any(w in status for w in words):
            return cls
    return "adj"


def pill(status: str) -> str:
    return f'<span class="pill st-{status_cls(status)}">{esc(status)}</span>'


# ---------- 要点 ----------

def points_html(points, sources: list[str]) -> str:
    items = []
    for pt in as_list(points):
        if isinstance(pt, str):
            items.append(f"<li>{rich(pt)}</li>")
            continue
        if not isinstance(pt, dict) or "text" not in pt:
            raise SpecError(f"要点格式不对：{pt!r}。要点可以是一句话，或 {{\"text\": ..., \"source\": ...}}")
        src = srcs(pt.get("source"))
        sources.extend(src)
        subs = []
        for sub in as_list(pt.get("sub")):
            if isinstance(sub, dict):
                ssrc = srcs(sub.get("source"))
                sources.extend(ssrc)
                subs.append(f"<li{tip(ssrc)}>{rich(sub.get('text', ''))}</li>")
            else:
                subs.append(f"<li>{rich(sub)}</li>")
        sub_html = f"<ul>{''.join(subs)}</ul>" if subs else ""
        items.append(f"<li{tip(src)}>{rich(pt['text'])}{sub_html}</li>")
    return f'<ul class="points">{"".join(items)}</ul>' if items else ""


def with_side(main: str, side: str) -> str:
    if not side:
        return main
    return f'<div class="split"><div class="split-main">{main}</div><div class="split-side">{side}</div></div>'


def fnum(v: float | None, d: int) -> str:
    """四舍五入（不用浮点的银行家舍入），1.1375 → 1.138，和手算一致。"""
    if v is None:
        return "—"
    return str(Decimal(repr(v)).quantize(Decimal(1).scaleb(-d), rounding=ROUND_HALF_UP))


# ---------- 各类区块 ----------

def b_bullets(sec, ctx, sources):
    body = points_html(sec.get("points"), sources)
    if not body:
        raise SpecError(f"「{sec['title']}」（bullets）没有 points")
    return body


def b_text(sec, ctx, sources):
    paras = as_list(sec.get("paragraphs") or sec.get("text"))
    if not paras:
        raise SpecError(f"「{sec['title']}」（text）没有 paragraphs")
    sources.extend(srcs(sec.get("source")))
    return "".join(f'<p class="para">{rich(p)}</p>' for p in paras)


def b_metrics(sec, ctx, sources):
    items = as_list(sec.get("items"))
    if not items:
        raise SpecError(f"「{sec['title']}」（metrics）没有 items")
    cards = []
    for it in items:
        if not isinstance(it, dict) or "value" not in it or "label" not in it:
            raise SpecError(f"「{sec['title']}」的指标要写成 {{\"value\": ..., \"label\": ..., \"source\": ...}}")
        src = srcs(it.get("source"))
        sources.extend(src)
        unit = f'<span class="unit">{esc(it["unit"])}</span>' if it.get("unit") else ""
        note = f'<div class="m-note">{rich(it["note"])}</div>' if it.get("note") else ""
        cards.append(f'<div class="metric"{tip(src)}><div class="m-val">{esc(it["value"])}{unit}</div>'
                     f'<div class="m-label">{rich(it["label"])}</div>{note}</div>')
        if not src:
            ctx.warnings.append(f"「{sec['title']}」的指标「{it['label']}」没有写 source，读者不知道这个数从哪来")
    return f'<div class="metrics">{"".join(cards)}</div>' + points_html(sec.get("points"), sources)


def _table_html(header, rows, cell=None) -> str:
    num = re.compile(r"^[\s+\-−±.,%0-9()（）~～–]*\d[\s+\-−±.,%0-9()（）~～–]*$")
    head = "".join(f"<th>{esc(h)}</th>" for h in header)
    body = []
    for ri, r in enumerate(rows):
        tds = []
        for ci, v in enumerate(r):
            inner = cell(ri, ci, v) if cell else None
            cls = ' class="num"' if inner is None and num.match(str(v) or "x") else ""
            tds.append(f"<td{cls}>{inner if inner is not None else rich(v)}</td>")
        body.append(f"<tr>{''.join(tds)}</tr>")
    return f'<div class="table-wrap"><table><thead><tr>{head}</tr></thead><tbody>{"".join(body)}</tbody></table></div>'


def b_table(sec, ctx, sources):
    title = sec["title"]
    if sec.get("data"):
        path = ctx.resolve(sec["data"])
        t = dtl.load_table(path, sec.get("sheet"))
        sources.append(ctx.rel(path))
        cols = as_list(sec.get("columns")) or t.header
        idx = [t.col(c) for c in cols]
        rows = [[r[i] for i in idx] for r in t.rows]
        limit = sec.get("max_rows")
        if limit and len(rows) > limit:
            ctx.warnings.append(f"「{title}」表格只显示了前 {limit} 行（共 {len(rows)} 行）")
            rows = rows[:limit]
        header = [t.header[i] for i in idx]
    else:
        header = as_list(sec.get("columns"))
        rows = [as_list(r) for r in as_list(sec.get("rows"))]
        if not header or not rows:
            raise SpecError(f"「{title}」（table）需要 data（数据文件），或 columns + rows")
        sources.extend(srcs(sec.get("source")))
    rows = [[str(c) for c in r] + [""] * (len(header) - len(r)) for r in rows]
    if len(header) > 8:
        ctx.warnings.append(f"「{title}」表格有 {len(header)} 列，手机上要左右滑动才能看全，建议只保留关键列")
    pts = points_html(sec.get("points"), sources)
    if len(header) > 4:  # 宽表格放不下侧栏，要点放到表格下面
        return _table_html(header, rows) + pts
    return with_side(_table_html(header, rows), pts)


def b_image(sec, ctx, sources):
    if not sec.get("image"):
        raise SpecError(f"「{sec['title']}」（image）没有 image")
    path = ctx.resolve(sec["image"])
    if not path.exists():
        raise SpecError(f"「{sec['title']}」的图片不存在：{sec['image']}")
    suffix = path.suffix.lower()
    if suffix not in IMG_MIME:
        raise SpecError(f"「{sec['title']}」的图片 {path.name} 浏览器显示不了，请另存为 PNG 或 JPG")
    data = path.read_bytes()
    rel = ctx.rel(path)
    sources.append(rel)
    mb = len(data) / 1024 / 1024
    if mb > 2:
        ctx.warnings.append(f"图片「{rel}」有 {mb:.1f} MB，网页会变大、手机上打开慢，建议压缩到 2 MB 以内（缩小尺寸或另存为 JPG）")
    ctx.images += 1
    cap = sec.get("caption")
    alt = cap or path.stem
    fig = (f'<figure class="img"><img src="data:{IMG_MIME[suffix]};base64,{base64.b64encode(data).decode()}" alt="{esc(alt)}">'
           + (f"<figcaption>{rich(cap)}</figcaption>" if cap else "") + "</figure>")
    ctx.manual.append(f"「{sec['title']}」的图片「{rel}」是原图直接嵌入的，请确认是最新版本，坐标轴、单位、图例完整")
    return with_side(fig, points_html(sec.get("points"), sources))


def b_plan_review(sec, ctx, sources):
    rows_in = as_list(sec.get("rows"))
    if not rows_in:
        raise SpecError(f"「{sec['title']}」（plan_review）没有 rows")
    rows, counts = [], {}
    for r in rows_in:
        if not isinstance(r, dict) or "item" not in r or "status" not in r:
            raise SpecError(f"「{sec['title']}」的计划条目要写成 {{\"item\": ..., \"status\": ..., \"note\": ...}}")
        sources.extend(srcs(r.get("source")))
        rows.append([r["item"], r["status"], r.get("note", "")])
        counts[r["status"]] = counts.get(r["status"], 0) + 1
    summary = '<div class="counts">' + "".join(f'<span class="cnt-item">{pill(k)}<b>{v}</b> 项</span>' for k, v in counts.items()) + "</div>"
    ctx.manual.append(f"「{sec['title']}」的状态是根据材料判断的，请逐条确认：做了就是做了，没做就写没做")
    return summary + _table_html(["计划", "状态", "说明"], rows, lambda ri, ci, v: pill(v) if ci == 1 else None)


def b_issues(sec, ctx, sources):
    items = as_list(sec.get("items"))
    if not items:
        raise SpecError(f"「{sec['title']}」（issues）没有 items")
    labels = [("problem", "问题"), ("tried", "已经试过"), ("ask", "希望老师")]
    cards = []
    for it in items:
        if not isinstance(it, dict) or "problem" not in it:
            raise SpecError(f"「{sec['title']}」的卡点要写成 {{\"problem\": ..., \"tried\": ..., \"ask\": ...}}")
        src = srcs(it.get("source"))
        sources.extend(src)
        parts = "".join(f'<dt class="l-{k}">{lab}</dt><dd>{rich(it[k])}</dd>' for k, lab in labels if it.get(k))
        cards.append(f'<dl class="issue"{tip(src)}>{parts}</dl>')
    return f'<div class="issues">{"".join(cards)}</div>'


def b_next(sec, ctx, sources):
    items = as_list(sec.get("items"))
    if not items:
        raise SpecError(f"「{sec['title']}」（next）没有 items")
    rows = []
    for it in items:
        if isinstance(it, str):
            it = {"task": it}
        sources.extend(srcs(it.get("source")))
        rows.append([it.get("task", ""), it.get("when", ""), it.get("output", "")])
    return _table_html(["任务", "预计完成", "产出 / 怎样算完成"], rows)


def b_discussion(sec, ctx, sources):
    qs = as_list(sec.get("questions") or sec.get("points"))
    if not qs:
        raise SpecError(f"「{sec['title']}」（discussion）没有 questions")
    lis = []
    for q in qs:
        if isinstance(q, dict):
            sources.extend(srcs(q.get("source")))
            q = q.get("text", "")
        lis.append(f"<li>{rich(q)}</li>")
    return f'<ol class="questions">{"".join(lis)}</ol>'


def _parse_due(s: str, year: int) -> dt.date | None:
    s = str(s).strip()
    for rx, f in ((r"(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})", lambda m: (int(m[1]), int(m[2]), int(m[3]))),
                  (r"^(\d{1,2})[/\-.月](\d{1,2})日?$", lambda m: (year, int(m[1]), int(m[2])))):
        m = re.search(rx, s)
        if m:
            try:
                return dt.date(*f(m))
            except ValueError:
                return None
    return None


KANBAN_ALIASES = {"待办": ("待办", "未开始", "未动", "待做", "todo", "计划"), "进行中": ("进行中", "进行", "doing", "推进中"),
                  "完成": ("完成", "已完成", "done")}


def b_kanban(sec, ctx, sources):
    cols = [str(c) for c in as_list(sec.get("columns"))] or ["待办", "进行中", "完成"]
    cards = as_list(sec.get("cards"))
    if not cards:
        raise SpecError(f"「{sec['title']}」（kanban）没有 cards")
    today = dt.date.fromisoformat(ctx.date)
    lanes: dict[str, list[str]] = {c: [] for c in cols}
    for cd in cards:
        if not isinstance(cd, dict) or "title" not in cd:
            raise SpecError(f"「{sec['title']}」的卡片要写成 {{\"title\": ..., \"status\": ..., \"owner\": ..., \"due\": ..., \"output\": ...}}")
        st = str(cd.get("status") or cols[0])
        lane = st if st in lanes else next((c for c in cols for a in KANBAN_ALIASES.get(c, ()) if a.lower() == st.lower()), None)
        if lane is None:
            raise SpecError(f"「{sec['title']}」卡片「{cd['title']}」的 status「{st}」不在看板的列里。可用：{'、'.join(cols)}")
        src = srcs(cd.get("source"))
        sources.extend(src)
        meta = []
        if cd.get("owner"):
            meta.append(f"<span>负责人：{esc(cd['owner'])}</span>")
        late = ""
        if cd.get("due"):
            meta.append(f"<span>截止：{esc(cd['due'])}</span>")
            d = _parse_due(cd["due"], today.year)
            if d and d < today and lane != cols[-1]:
                late = '<span class="late">已过截止日</span>'
        if cd.get("output"):
            meta.append(f"<span>产出：{rich(cd['output'])}</span>")
        note = f'<p class="c-note">{rich(cd["note"])}</p>' if cd.get("note") else ""
        lanes[lane].append(f'<article class="card"{tip(src)}><h4>{rich(cd["title"])}{late}</h4>{note}'
                           f'<div class="c-meta">{"".join(meta)}</div></article>')
    html_cols = []
    for i, c in enumerate(cols):
        cls = ["lane-todo", "lane-doing", "lane-done"][min(i, 2)] if len(cols) == 3 else ""
        body = "".join(lanes[c]) or '<p class="empty">（暂无）</p>'
        html_cols.append(f'<div class="lane {cls}"><div class="lane-h">{esc(c)}<span class="cnt" data-zy-skip>{len(lanes[c])}</span></div>{body}</div>')
    return f'<div class="kanban" style="--lanes:{len(cols)}">{"".join(html_cols)}</div>'


def b_timeline(sec, ctx, sources):
    items = as_list(sec.get("items"))
    if not items:
        raise SpecError(f"「{sec['title']}」（timeline）没有 items")
    lis = []
    for it in items:
        if not isinstance(it, dict) or "title" not in it:
            raise SpecError(f"「{sec['title']}」的里程碑要写成 {{\"date\": ..., \"title\": ..., \"status\": ...}}")
        src = srcs(it.get("source"))
        sources.extend(src)
        st = str(it.get("status", ""))
        cls = f"tl-{status_cls(st)}" if st else "tl-none"
        note = f'<p>{rich(it["note"])}</p>' if it.get("note") else ""
        lis.append(f'<li class="{cls}"{tip(src)}><div class="t-date">{esc(it.get("date", ""))}</div>'
                   f'<div class="t-body"><h4>{rich(it["title"])} {pill(st) if st else ""}</h4>{note}</div></li>')
    return f'<ol class="timeline">{"".join(lis)}</ol>'


def _summary(v) -> str:
    if isinstance(v, dict):
        return str(v.get("概括", "") or "")
    return "" if v is None else str(v)


def _card_pages(card: dict) -> str:
    pages = set()
    for k in ("研究问题", "方法", "数据与样本", "核心结论", "局限"):
        for q in as_list((card.get(k) or {}).get("原文") if isinstance(card.get(k), dict) else None):
            if isinstance(q, dict) and str(q.get("页", "")).strip():
                pages.add(str(q["页"]))
    nums = sorted(pages, key=lambda p: (not p.isdigit(), int(p) if p.isdigit() else 0, p))
    return ("第 " + "、".join(nums) + " 页") if nums else ""


def _from_card(card: dict) -> dict:
    b = card.get("题录") or {}
    method = _summary(card.get("方法"))
    data = _summary(card.get("数据与样本"))
    return {
        "id": card.get("编号", ""), "title": b.get("题名", ""), "authors": b.get("作者", []), "year": b.get("年份", ""),
        "venue": b.get("来源", ""), "doi": b.get("DOI", ""), "tag": card.get("分类层", ""),
        "question": _summary(card.get("研究问题")), "method": method + (f"（数据：{data}）" if data else ""),
        "findings": _summary(card.get("核心结论")), "limits": _summary(card.get("局限")),
        "relation": card.get("与我的关系", ""), "pages": _card_pages(card), "source": card.get("文件", ""),
        "_status": card.get("状态", ""),
    }


def _load_cards(spec_v, ctx: Ctx, title: str) -> list[dict]:
    files: list[Path] = []
    for p in as_list(spec_v):
        path = ctx.resolve(str(p))
        if path.is_dir():
            files += sorted(path.glob("*.json"))
        elif path.exists():
            files.append(path)
        else:
            raise SpecError(f"「{title}」的 cards 指向的位置不存在：{p}")
    out = []
    for f in files:
        try:
            card = json.loads(f.read_text(encoding="utf-8-sig"))
        except json.JSONDecodeError as e:
            raise SpecError(f"文献卡片 {f.name} 不是合法的 JSON（第 {e.lineno} 行附近）")
        ctx.extra_docs.append(Doc(f, f"卡片/{f.name}", "text", f.read_text(encoding="utf-8-sig").splitlines()))
        item = _from_card(card)
        if item["_status"] and item["_status"] not in ("已填写", "已核对", "已通过"):
            ctx.warnings.append(f"文献卡片 {f.name} 的状态是「{item['_status']}」，内容可能还没填完")
        out.append(item)
    return out


LIT_FIELDS = [("question", "研究问题"), ("method", "方法"), ("findings", "主要发现"), ("limits", "局限"), ("relation", "与我课题的关系")]


def b_literature(sec, ctx, sources):
    items = [it for it in as_list(sec.get("items"))] + _load_cards(sec.get("cards"), ctx, sec["title"])
    if not items:
        raise SpecError(f"「{sec['title']}」（literature）没有 items 或 cards")
    cards = []
    for it in items:
        if not isinstance(it, dict) or not it.get("title"):
            raise SpecError(f"「{sec['title']}」的文献要写成 {{\"title\": ..., \"authors\": ..., \"year\": ..., \"findings\": ...}}")
        src = srcs(it.get("source"))
        sources.extend(src)
        authors = [str(a) for a in as_list(it.get("authors"))]
        if len(authors) == 1 and ("," in authors[0] or "，" in authors[0]):
            authors = [a.strip() for a in re.split(r"[,，]", authors[0]) if a.strip()]
        who = "、".join(authors[:3]) + (" 等" if len(authors) > 3 else "")
        meta = [x for x in [esc(who), esc(it.get("venue", "")), esc(it.get("year", ""))] if x]
        doi = str(it.get("doi", "")).strip()
        doi_html = ""
        if doi:
            doi = re.sub(r"^(https?://(dx\.)?doi\.org/|doi:\s*)", "", doi, flags=re.I)
            if re.fullmatch(r"10\.\d{4,9}/\S+", doi):
                doi_html = f'<a class="doi" href="https://doi.org/{esc(doi)}" rel="noopener noreferrer">DOI: {esc(doi)}</a>'
            else:
                doi_html = f'<span class="doi">DOI: {esc(doi)}</span>'
        tag = f'<span class="tag">{esc(it["tag"])}</span>' if it.get("tag") else ""
        cid = f'<span class="cid" data-zy-skip>{esc(it["id"])}</span>' if it.get("id") else ""
        rows = "".join(f"<dt>{lab}</dt><dd>{rich(it[k])}</dd>" for k, lab in LIT_FIELDS if it.get(k))
        if not rows:
            ctx.warnings.append(f"文献「{it['title']}」只有题录，没有研究问题、方法、发现等内容")
        where = "；".join(x for x in ["出处：" + "；".join(src) if src else "", str(it.get("pages", ""))] if x)
        foot = f'<div class="lit-src" data-zy-skip>{esc(where)}</div>' if where else ""
        cards.append(f'<article class="lit"><div class="lit-h">{cid}{tag}<h3>{rich(it["title"])}</h3>'
                     f'<div class="lit-meta">{" · ".join(meta)}{" · " + doi_html if doi_html and meta else doi_html}</div></div>'
                     f'<dl>{rows}</dl>{foot}</article>')
    return f'<div class="lits">{"".join(cards)}</div>'


# ---------- 图表（内联 SVG） ----------

def nice_step(raw: float) -> float:
    if raw <= 0:
        return 1.0
    mag = 10 ** math.floor(math.log10(raw))
    for m in (1, 2, 2.5, 5, 10):
        if m * mag >= raw - 1e-12:
            return m * mag
    return 10 * mag


def step_dec(step: float) -> int:
    for d in range(0, 7):
        if abs(round(step, d) - step) < 1e-9:
            return d
    return 6


def axis_range(lo: float, hi: float, fix_lo=None, fix_hi=None, n=5) -> tuple[float, float, list[float], int]:
    if fix_lo is not None:
        lo = float(fix_lo)
    if fix_hi is not None:
        hi = float(fix_hi)
    if hi <= lo:
        hi = lo + (abs(lo) or 1)
    step = nice_step((hi - lo) / n)
    if fix_lo is None:
        lo = math.floor(lo / step + 1e-9) * step
    if fix_hi is None:
        hi = math.ceil(hi / step - 1e-9) * step
    ticks, v = [], math.ceil(lo / step - 1e-9) * step
    while v <= hi + step * 1e-6:
        ticks.append(round(v, 10))
        v += step
    return lo, hi, ticks, step_dec(step)


class Svg:
    W, H = 720, 400

    def __init__(self, ctx: Ctx, label: str):
        self.ctx = ctx
        self.label = label
        self.parts: list[str] = []
        self.skip: list[str] = []

    def colors(self) -> list[str]:
        return [self.ctx.theme["primary"], self.ctx.theme["accent"], *SERIES]

    def text(self, x, y, s, cls="", anchor="middle", extra="", skip=False):
        el = f'<text x="{x:.1f}" y="{y:.1f}" text-anchor="{anchor}" class="{cls}"{extra}>{esc(s)}</text>'
        (self.skip if skip else self.parts).append(el)

    def render(self) -> str:
        return (f'<svg class="chart" viewBox="0 0 {self.W} {self.H}" role="img" aria-label="{esc(self.label)}" preserveAspectRatio="xMidYMid meet">'
                f'<g class="axes" data-zy-skip>{"".join(self.skip)}</g>{"".join(self.parts)}</svg>')


def _legend(svg: Svg, names: list[str], x0: float, y: float):
    x = x0
    for i, n in enumerate(names):
        c = svg.colors()[i % len(svg.colors())]
        svg.parts.append(f'<rect x="{x:.1f}" y="{y - 10:.1f}" width="12" height="12" rx="2" fill="{c}"/>')
        svg.text(x + 17, y, n, "legend", "start")
        x += 17 + text_em(n) * 13 + 22


def _y_axis(svg: Svg, left, top, pw, ph, lo, hi, ticks, dec, title):
    def py(v):
        return top + ph * (1 - (v - lo) / (hi - lo))
    for t in ticks:
        y = py(t)
        svg.skip.append(f'<line x1="{left}" x2="{left + pw}" y1="{y:.1f}" y2="{y:.1f}" class="grid"/>')
        svg.text(left - 8, y + 4.5, f"{t:.{dec}f}", "tick", "end", skip=True)
    if title:
        cy = top + ph / 2
        svg.text(18, cy, title, "axis-title", "middle", f' transform="rotate(-90 18 {cy:.1f})"', skip=True)
    return py


def svg_category(kind: str, cats: list[str], series: list[tuple[str, list, list | None]], ch: dict, ctx: Ctx,
                 decs: list[int], labels: bool, label: str) -> str:
    svg = Svg(ctx, label)
    multi = len(series) > 1
    left, right = 74, 20
    top = 46 if multi else 26
    pw = svg.W - left - right
    slot = pw / max(len(cats), 1)
    rotate = max((text_em(c) * 13 for c in cats), default=0) > slot - 8
    bottom = 40 + (max(min(max(text_em(c) for c in cats) * 13 * 0.6, 90), 20) if rotate else 0) + (24 if ch.get("x_title") else 0)
    ph = svg.H - top - bottom
    vals = []
    for _, v, e in series:
        for i, x in enumerate(v):
            if x is None:
                continue
            err = (e[i] or 0) if e else 0
            vals += [x - err, x + err]
    if not vals:
        raise SpecError(f"「{label}」没有可以画的数值")
    vmin, vmax = min(vals), max(vals)
    if kind == "bar":
        vmin, vmax = min(vmin, 0), max(vmax, 0)
    span = (vmax - vmin) or abs(vmax) or 1
    if kind != "bar":
        vmin -= span * 0.08
    vmax += span * (0.12 if labels else 0.04)
    lo, hi, ticks, dec = axis_range(vmin, vmax, ch.get("y_min"), ch.get("y_max"))
    y_title = ch.get("y_title") if ch.get("y_title") is not None else (series[0][0] if not multi else "")
    py = _y_axis(svg, left, top, pw, ph, lo, hi, ticks, dec, y_title)
    base_v = min(max(0.0, lo), hi)
    colors = svg.colors()
    svg.skip.append(f'<line x1="{left}" x2="{left + pw}" y1="{py(base_v):.1f}" y2="{py(base_v):.1f}" class="baseline"/>')
    fs = 13 if slot > 70 else 11
    for i, c in enumerate(cats):
        cx = left + slot * (i + 0.5)
        if rotate:
            svg.text(cx, top + ph + 16, c, "xlabel", "end", f' transform="rotate(-35 {cx:.1f} {top + ph + 16:.1f})"')
        else:
            svg.text(cx, top + ph + 22, c, "xlabel")
    clip = lambda v: min(max(v, lo), hi)  # noqa: E731
    n = len(series)
    for si, (name, v, e) in enumerate(series):
        color = colors[si % len(colors)]
        if kind == "bar":
            gw = slot * 0.66
            bw = gw / n
            for i, x in enumerate(v):
                if x is None:
                    continue
                bx = left + slot * i + (slot - gw) / 2 + bw * si
                y1, y0 = py(clip(x)), py(base_v)
                svg.parts.append(f'<rect x="{bx + 1:.1f}" y="{min(y0, y1):.1f}" width="{max(bw - 2, 1):.1f}" height="{abs(y0 - y1):.1f}" rx="2" fill="{color}"/>')
        else:
            pts = [(left + slot * (i + 0.5), py(clip(x))) for i, x in enumerate(v) if x is not None]
            svg.parts.append(f'<polyline points="{" ".join(f"{a:.1f},{b:.1f}" for a, b in pts)}" fill="none" stroke="{color}" stroke-width="2.5" stroke-linejoin="round"/>')
            for a, b in pts:
                svg.parts.append(f'<circle cx="{a:.1f}" cy="{b:.1f}" r="4.5" fill="#fff" stroke="{color}" stroke-width="2.5"/>')
        for i, x in enumerate(v):
            if x is None:
                continue
            cx = (left + slot * i + (slot - slot * 0.66) / 2 + slot * 0.66 / n * (si + 0.5)) if kind == "bar" else left + slot * (i + 0.5)
            err = (e[i] or 0) if e else 0
            if err:
                ya, yb = py(clip(x + err)), py(clip(x - err))
                svg.parts.append(f'<path d="M{cx:.1f} {ya:.1f}V{yb:.1f}M{cx - 5:.1f} {ya:.1f}h10M{cx - 5:.1f} {yb:.1f}h10" class="err"/>')
            if labels:
                ly = py(clip(x + err)) - 7
                svg.text(cx, ly, fnum(x, decs[si]), "vlabel", extra=f' style="font-size:{fs}px"')
    svg.skip.append(f'<line x1="{left}" x2="{left}" y1="{top}" y2="{top + ph}" class="axis"/>')
    if ch.get("x_title"):
        svg.text(left + pw / 2, svg.H - 8, ch["x_title"], "axis-title", skip=True)
    if multi:
        _legend(svg, [s[0] for s in series], left, 22)
    return svg.render()


def svg_scatter(series: list[tuple[str, list[tuple[float, float]]]], ch: dict, ctx: Ctx, x_name: str, label: str) -> str:
    svg = Svg(ctx, label)
    multi = len(series) > 1
    left, right, top = 74, 24, (46 if multi else 26)
    bottom = 46 + 24
    pw, ph = svg.W - left - right, svg.H - top - bottom
    xs = [p[0] for _, pts in series for p in pts]
    ys = [p[1] for _, pts in series for p in pts]
    if not xs:
        raise SpecError(f"「{label}」没有可以画的数值")
    def pad(a, b):
        s = (b - a) or abs(b) or 1
        return a - s * 0.06, b + s * 0.06
    xlo, xhi, xt, xd = axis_range(*pad(min(xs), max(xs)), ch.get("x_min"), ch.get("x_max"))
    ylo, yhi, yt, yd = axis_range(*pad(min(ys), max(ys)), ch.get("y_min"), ch.get("y_max"))
    y_title = ch.get("y_title") if ch.get("y_title") is not None else (series[0][0] if not multi else "")
    py = _y_axis(svg, left, top, pw, ph, ylo, yhi, yt, yd, y_title)
    px = lambda v: left + pw * (v - xlo) / (xhi - xlo)  # noqa: E731
    for t in xt:
        svg.skip.append(f'<line x1="{px(t):.1f}" x2="{px(t):.1f}" y1="{top}" y2="{top + ph}" class="grid"/>')
        svg.text(px(t), top + ph + 20, f"{t:.{xd}f}", "tick", skip=True)
    svg.skip.append(f'<line x1="{left}" x2="{left + pw}" y1="{top + ph}" y2="{top + ph}" class="axis"/>')
    svg.skip.append(f'<line x1="{left}" x2="{left}" y1="{top}" y2="{top + ph}" class="axis"/>')
    colors = svg.colors()
    hidden = 0
    for si, (_, pts) in enumerate(series):
        c = colors[si % len(colors)]
        for a, b in pts:
            if not (xlo <= a <= xhi and ylo <= b <= yhi):
                hidden += 1
                continue
            svg.parts.append(f'<circle cx="{px(a):.1f}" cy="{py(b):.1f}" r="5" fill="{c}" fill-opacity=".78" stroke="#fff" stroke-width="1"/>')
    if hidden:
        ctx.warnings.append(f"「{label}」有 {hidden} 个点落在设定的坐标范围外，没有画出来。检查 x_min / x_max / y_min / y_max")
    svg.text(left + pw / 2, svg.H - 8, ch.get("x_title") or x_name, "axis-title", skip=True)
    if multi:
        _legend(svg, [s[0] for s in series], left, 22)
    return svg.render()


def b_chart(sec, ctx, sources):
    title = sec["title"]
    ch = sec.get("chart")
    if not isinstance(ch, dict) or not ch.get("data"):
        raise SpecError(f"「{title}」（chart）需要 chart.data（数据文件）")
    path = ctx.resolve(ch["data"])
    t = dtl.load_table(path, ch.get("sheet"))
    rel = ctx.rel(path)
    sources.append(rel)
    kind = ch.get("type", "bar")
    if kind not in ("bar", "line", "scatter"):
        raise SpecError(f"「{title}」的图表类型只能是 bar（柱状图）、line（折线图）、scatter（散点图）")
    ys = [str(y) for y in as_list(ch.get("y"))]
    if not ys or not ch.get("x"):
        raise SpecError(f"「{title}」的图表需要 x（横轴列）和 y（数值列）")
    x = str(ch["x"])
    agg = "none" if kind == "scatter" else ch.get("agg", "mean" if kind == "bar" else "none")
    err = ch.get("error", "sd") if agg == "mean" else "none"
    rows, dropped = dtl.split_excluded(t, bool(ch.get("keep_all")))
    decs = {y: dtl.decimals_of([r[t.col(y)] for r in t.rows]) for y in ys}
    short, data_table = "", ""
    if kind == "scatter":
        xi = t.col(x)
        series = []
        for y in ys:
            yi = t.col(y)
            pts = [(dtl.to_num(r[xi]), dtl.to_num(r[yi])) for r in rows]
            series.append((y, [(a, b) for a, b in pts if a is not None and b is not None]))
        svg = svg_scatter(series, ch, ctx, x, title)
        what = f"「{'、'.join(ys)}」对「{x}」逐点绘制"
    elif agg == "mean":
        groups: list[str] = []
        per_y = []
        for y in ys:
            st = dtl.group_stats(t, rows, y, x)
            per_y.append(st)
            groups += [g.group for g in st if g.group not in groups]
            ctx.chart_blocks.append(dtl.stats_markdown(t, rel, y, x, st, dropped, ch.get("baseline"), decs[y],
                                                       purpose=f"网页图表「{title}」"))
        series = []
        trows = []
        for y, st in zip(ys, per_y):
            m = {g.group: g for g in st}
            series.append((y, [m[g].mean if g in m else None for g in groups],
                           [(getattr(m[g], err) or 0) if g in m else 0 for g in groups] if err in ("sd", "se") else None))
            d = decs[y] + 2
            trows += [[y if len(ys) > 1 else g.group, *([g.group] if len(ys) > 1 else []), str(g.n), fnum(g.mean, d),
                       fnum(g.sd, d), fnum(g.se, d)] for g in st]
        peaks = [max(abs(g.mean) for g in st) for st in per_y]
        if len(peaks) > 1 and min(peaks) > 0 and max(peaks) / min(peaks) > 10:
            ctx.warnings.append(f"「{title}」的几个数值列量级相差很大（{'、'.join(ys)}），放在一张图里小的那组几乎看不见，建议分成几张图")
        svg = svg_category(kind, groups, series, ch, ctx, [decs[y] for y in ys],
                           ch.get("labels", len(groups) * len(ys) <= 24), title)
        ns = sorted({g.n for st in per_y for g in st})
        n_txt = f"n = {ns[0]}" if len(ns) == 1 else f"每组 n = {ns[0]}–{ns[-1]}"
        err_txt = {"sd": "均值 ± 标准差", "se": "均值 ± 标准误"}.get(err, "均值")
        what = f"「{'、'.join(ys)}」按「{x}」分组，{err_txt}（{n_txt}）"
        short = f"{err_txt}，{n_txt}"
        head = (["数值列", x] if len(ys) > 1 else [x]) + ["n", "均值", "标准差", "标准误"]
        data_table = f'<details class="chart-data"><summary>查看图表数据（与计算记录一致）</summary>{_table_html(head, trows)}</details>'
    else:
        xi = t.col(x)
        cats = [r[xi] for r in rows]
        series = [(y, [dtl.to_num(r[t.col(y)]) for r in rows], None) for y in ys]
        svg = svg_category(kind, cats, series, ch, ctx, [decs[y] for y in ys], ch.get("labels", len(cats) * len(ys) <= 24), title)
        what = f"「{'、'.join(ys)}」逐行绘制（未做统计汇总）"
    parts = [f"数据：{Path(rel).name}"]
    if short:
        parts.append(short)
    if kind == "bar" and ch.get("y_min") not in (None, 0):
        parts.append(f"纵轴从 {ch['y_min']} 起")
        ctx.manual.append(f"「{title}」的纵轴从 {ch['y_min']} 开始，不从 0 开始，会放大组间差异，给别人看时说明一下")
    if dropped:
        by_reason: dict[str, list[str]] = {}
        for k, why in dropped:
            by_reason.setdefault(why, []).append(k)
        parts.append("已按备注剔除 " + "；".join(f"{'、'.join(ks)}（{why}）" for why, ks in by_reason.items()))
    cap = f"<figcaption>{esc(' · '.join(parts))}</figcaption>"
    record = "；计算过程见 计算记录.md" if agg == "mean" and kind != "scatter" else ""
    drop_txt = f"；按数据备注剔除 {len(dropped)} 行（{'；'.join(f'{k}：{why}' for k, why in dropped)}）" if dropped else ""
    ctx.chart_notes.append(f"「{title}」：{rel} 的{what}{drop_txt}{record}。图由脚本直接读取原始文件画出，没有手工改动")
    if dropped:
        ctx.manual.append(f"「{title}」图按数据备注剔除了 {'、'.join(k for k, _ in dropped)}，图下已注明，讲解时主动说明原因")
    fig = f'<figure class="fig"><div class="chart-wrap">{svg}</div>{cap}{data_table}</figure>'
    return with_side(fig, points_html(sec.get("points"), sources))


RENDERERS = {
    "bullets": b_bullets, "text": b_text, "metrics": b_metrics, "chart": b_chart, "table": b_table, "image": b_image,
    "plan_review": b_plan_review, "kanban": b_kanban, "timeline": b_timeline, "literature": b_literature,
    "issues": b_issues, "next": b_next, "discussion": b_discussion,
}


# ---------- 总装 ----------

CSS = """
:root{--text:#1f2937;--muted:#6b7280;--line:#e5e7eb;--card:#fff;--ok:#2E7D32;--doing:#B7791F;--todo:#C62828;--adj:#6B7280;
--sans:-apple-system,BlinkMacSystemFont,"PingFang SC","Hiragino Sans GB","Microsoft YaHei","Noto Sans CJK SC","Source Han Sans SC","WenQuanYi Micro Hei","Segoe UI",Roboto,"Helvetica Neue",Arial,sans-serif;
--serif:"Songti SC","STSong","SimSun","Noto Serif CJK SC","Source Han Serif SC",Georgia,serif;
--mono:ui-monospace,SFMono-Regular,Menlo,Consolas,monospace}
*{box-sizing:border-box}
html{-webkit-text-size-adjust:100%;scroll-behavior:smooth}
body{margin:0;background:var(--bg);color:var(--text);font-family:var(--sans);font-size:16px;line-height:1.75;font-variant-numeric:tabular-nums}
a{color:var(--primary)}
strong{color:var(--primary);font-weight:700}
.hero{background:var(--primary);color:#fff;position:relative;overflow:hidden;padding:56px 24px 46px}
.hero::before{content:"";position:absolute;right:-120px;top:-160px;width:460px;height:460px;border-radius:50%;background:rgba(255,255,255,.06)}
.hero::after{content:"";position:absolute;right:120px;bottom:-200px;width:300px;height:300px;border-radius:50%;background:rgba(255,255,255,.05)}
.hero-in{max-width:1120px;margin:0 auto;position:relative;z-index:1}
.label{display:inline-block;font-size:13px;letter-spacing:.14em;color:var(--soft);font-weight:700}
.label::after{content:"";display:block;width:44px;height:4px;border-radius:2px;background:var(--accent);margin-top:12px}
h1{font-size:clamp(26px,4.2vw,40px);line-height:1.3;margin:18px 0 8px;font-weight:800;letter-spacing:.01em}
.subtitle{font-size:clamp(16px,2.2vw,19px);color:var(--soft);margin:0}
.meta{display:flex;flex-wrap:wrap;gap:6px 26px;margin-top:22px;font-size:14px;color:var(--soft)}
.meta b{color:#fff;font-weight:600;margin-left:4px}
.summary{margin:24px 0 0;max-width:820px;font-size:16px;line-height:1.8;background:rgba(255,255,255,.08);border-left:4px solid var(--accent);padding:12px 18px;border-radius:0 8px 8px 0}
.summary strong{color:#fff}
.layout{max-width:1120px;margin:0 auto;padding:30px 24px 36px;display:grid;grid-template-columns:210px minmax(0,1fr);gap:34px}
.toc{position:sticky;top:18px;align-self:start;font-size:14px}
.toc-h{font-size:12px;letter-spacing:.14em;color:var(--muted);font-weight:700;margin:4px 0 10px}
.toc ol{list-style:none;margin:0;padding:0;border-left:2px solid var(--line)}
.toc a{display:flex;gap:8px;padding:6px 0 6px 14px;margin-left:-2px;border-left:2px solid transparent;color:var(--muted);text-decoration:none;line-height:1.45}
.toc a:hover{color:var(--primary);border-left-color:var(--accent)}
.toc .n{color:var(--accent);font-family:var(--mono);font-size:12px;padding-top:2px}
main{min-width:0}
.block{background:var(--card);border-radius:14px;padding:28px 32px;margin:0 0 22px;box-shadow:0 1px 2px rgba(16,24,40,.05),0 2px 8px rgba(16,24,40,.04);scroll-margin-top:16px}
.block h2{display:flex;align-items:baseline;gap:12px;margin:0 0 16px;font-size:22px;line-height:1.4;color:var(--primary)}
.sn{font-family:var(--mono);font-size:14px;font-weight:700;color:var(--accent)}
.key{margin:0 0 18px;padding:11px 18px;background:var(--tint);border-left:4px solid var(--primary);border-radius:0 8px 8px 0;font-weight:600;color:var(--primary)}
.src{margin:18px 0 0;padding-top:12px;border-top:1px dashed var(--line);font-size:13px;color:var(--muted)}
.src code{font-family:var(--mono);font-size:12px;background:#f3f4f6;border-radius:4px;padding:1px 5px;margin-right:4px;word-break:break-all}
.note-box{margin:16px 0 0;padding:12px 16px;background:#fafafa;border-radius:8px;font-size:14px;color:#4b5563}
.note-box b{color:var(--muted);font-size:12px;letter-spacing:.1em}
.note-box ul{margin:4px 0 0;padding-left:18px}
.points{margin:0;padding-left:0;list-style:none}
.points>li{position:relative;padding:4px 0 4px 22px}
.points>li::before{content:"";position:absolute;left:3px;top:15px;width:8px;height:8px;border-radius:2px;background:var(--accent)}
.points ul{margin:4px 0 2px;padding-left:18px;color:#4b5563;font-size:15px}
.points ul li{list-style:"– ";padding:1px 0}
.para{margin:0 0 12px}
.split{display:grid;grid-template-columns:minmax(0,3fr) minmax(0,2fr);gap:28px;align-items:start}
.metrics{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:14px;margin-bottom:6px}
.metric{background:var(--tint);border-radius:12px;padding:16px 18px;border-top:4px solid var(--primary)}
.metric:nth-child(2n){border-top-color:var(--accent)}
.m-val{font-size:30px;font-weight:800;color:var(--primary);line-height:1.2;letter-spacing:-.01em;display:flex;flex-wrap:wrap;align-items:baseline;column-gap:4px}
.m-val .unit{font-size:16px;font-weight:600;color:var(--muted);white-space:nowrap}
.m-label{font-size:14px;color:var(--text);margin-top:6px;font-weight:600}
.m-note{font-size:12.5px;color:var(--muted);margin-top:4px;line-height:1.55}
.table-wrap{overflow-x:auto;-webkit-overflow-scrolling:touch;border:1px solid var(--line);border-radius:10px}
table{border-collapse:collapse;width:100%;font-size:14.5px;line-height:1.6}
th{background:var(--primary);color:#fff;font-weight:600;text-align:left;padding:10px 14px;white-space:nowrap}
td{padding:10px 14px;border-top:1px solid var(--line);vertical-align:top}
tbody tr:nth-child(2n) td{background:#f9fafb}
td.num{text-align:right;white-space:nowrap}
.pill{display:inline-block;font-size:12.5px;font-weight:700;padding:1px 10px;border-radius:999px;white-space:nowrap;line-height:1.8}
.st-done{color:var(--ok);background:#E8F5E9}.st-doing{color:var(--doing);background:#FEF3C7}.st-todo{color:var(--todo);background:#FDECEC}.st-adj{color:var(--adj);background:#F3F4F6}
.counts{display:flex;flex-wrap:wrap;gap:6px 18px;align-items:center;margin:0 0 14px;font-size:14px;color:var(--muted)}
.counts b{color:var(--text);margin:0 2px 0 6px}
.cnt-item{white-space:nowrap}
.fig{margin:0}
.chart-wrap{overflow-x:auto}
svg.chart{display:block;width:100%;min-width:460px;height:auto;font-family:var(--sans)}
svg.chart text{fill:#374151;font-size:13px}
svg.chart .tick{fill:var(--muted);font-size:12px}
svg.chart .axis-title{fill:var(--muted);font-size:12.5px}
svg.chart .vlabel{font-weight:700;fill:#111827}
svg.chart .legend{font-size:12.5px}
svg.chart .grid{stroke:#eceef1;stroke-width:1}
svg.chart .axis,svg.chart .baseline{stroke:#9ca3af;stroke-width:1}
svg.chart .err{stroke:#374151;stroke-width:1.4;fill:none}
figcaption{font-size:13px;color:var(--muted);margin-top:8px;line-height:1.6}
.chart-data{margin-top:10px;font-size:13px}
.chart-data summary{cursor:pointer;color:var(--primary);font-weight:600}
.chart-data .table-wrap{margin-top:8px}
.chart-data table{font-size:13px}
.img img{display:block;max-width:100%;height:auto;margin:0 auto;border-radius:8px;border:1px solid var(--line)}
.img figcaption{text-align:center}
.issues{display:grid;grid-template-columns:repeat(auto-fit,minmax(240px,1fr));gap:16px}
.issue{margin:0;background:var(--tint);border-radius:12px;padding:16px 18px;border-top:4px solid var(--accent)}
.issue dt{font-size:12px;font-weight:700;letter-spacing:.08em;color:var(--muted);margin-top:10px}
.issue dt:first-child{margin-top:0}
.issue dt.l-problem{color:var(--primary)}.issue dt.l-ask{color:var(--accent)}
.issue dd{margin:2px 0 0;font-size:15px}
.issue dd:first-of-type{font-weight:700}
.questions{margin:0;padding:0;list-style:none;counter-reset:q}
.questions li{counter-increment:q;position:relative;padding:10px 0 10px 50px;border-bottom:1px dashed var(--line)}
.questions li:last-child{border-bottom:0}
.questions li::before{content:counter(q);position:absolute;left:0;top:8px;width:32px;height:32px;border-radius:50%;background:var(--accent);color:#fff;font-weight:700;text-align:center;line-height:32px}
.kanban{display:grid;grid-template-columns:repeat(var(--lanes),minmax(0,1fr));gap:16px}
.lane{background:#f4f5f7;border-radius:12px;padding:12px;min-height:120px}
.lane-h{display:flex;justify-content:space-between;align-items:center;font-weight:700;font-size:15px;padding:2px 6px 10px;border-bottom:3px solid var(--adj);margin-bottom:12px}
.lane-todo .lane-h{border-color:var(--todo)}.lane-doing .lane-h{border-color:var(--doing)}.lane-done .lane-h{border-color:var(--ok)}
.cnt{font-size:12px;background:#fff;border-radius:999px;padding:0 9px;color:var(--muted)}
.card{background:#fff;border-radius:10px;padding:12px 14px;margin-bottom:10px;box-shadow:0 1px 2px rgba(16,24,40,.08)}
.card h4{margin:0;font-size:15px;line-height:1.5}
.c-note{margin:6px 0 0;font-size:13.5px;color:#4b5563;line-height:1.6}
.c-meta{display:flex;flex-direction:column;gap:1px;margin-top:8px;font-size:12.5px;color:var(--muted);line-height:1.55}
.late{display:inline-block;margin-left:8px;font-size:11.5px;font-weight:700;color:var(--todo);background:#FDECEC;border-radius:999px;padding:0 8px;vertical-align:2px}
.empty{color:var(--muted);font-size:13px;text-align:center;margin:18px 0}
.timeline{list-style:none;margin:0;padding:0;position:relative}
.timeline::before{content:"";position:absolute;left:111px;top:8px;bottom:8px;width:2px;background:var(--line)}
.timeline li{display:grid;grid-template-columns:96px minmax(0,1fr);gap:32px;padding:0 0 18px;position:relative}
.timeline li::before{content:"";position:absolute;left:105px;top:7px;width:14px;height:14px;border-radius:50%;background:#fff;border:3px solid var(--adj)}
.timeline li.tl-done::before{border-color:var(--ok);background:var(--ok)}
.timeline li.tl-doing::before{border-color:var(--doing)}
.timeline li.tl-todo::before{border-color:var(--todo)}
.t-date{text-align:right;font-weight:700;color:var(--primary);font-size:14px;padding-top:1px}
.t-body h4{margin:0;font-size:15.5px;line-height:1.5}
.t-body p{margin:4px 0 0;font-size:14px;color:#4b5563}
.lits{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,420px),1fr));gap:18px}
.lit{border:1px solid var(--line);border-radius:12px;padding:18px 20px;background:#fff;display:flex;flex-direction:column}
.lit-h h3{margin:6px 0 4px;font-size:17px;line-height:1.45;color:var(--text)}
.cid{font-family:var(--mono);font-size:12px;font-weight:700;color:#fff;background:var(--primary);border-radius:4px;padding:1px 7px;margin-right:6px}
.tag{font-size:12px;font-weight:700;color:var(--accent);border:1px solid var(--accent);border-radius:999px;padding:0 8px}
.lit-meta{font-size:13px;color:var(--muted)}
.doi{color:var(--muted);word-break:break-all}
.lit dl{margin:12px 0 0;display:grid;grid-template-columns:auto minmax(0,1fr);gap:6px 12px;font-size:14.5px}
.lit dt{font-weight:700;color:var(--primary);white-space:nowrap;font-size:13px;padding-top:2px}
.lit dd{margin:0}
.lit-src{margin-top:auto;padding-top:12px;font-size:12.5px;color:var(--muted)}
.foot{max-width:1120px;margin:0 auto;padding:18px 24px 40px;font-size:12.5px;color:var(--muted);border-top:1px solid var(--line)}
/* 文献综述 */
.k-review .hero{background:var(--tint);color:var(--text);border-bottom:1px solid var(--soft)}
.k-review .hero::before,.k-review .hero::after{background:rgba(14,77,74,.05)}
.k-review h1,.k-review .block h2,.k-review .lit-h h3{font-family:var(--serif)}
.k-review h1{color:var(--primary)}
.k-review .label{color:var(--primary)}
.k-review .subtitle,.k-review .meta{color:#4b5563}
.k-review .meta b{color:var(--text)}
.k-review .summary{background:#fff;color:var(--text)}
.k-review .summary strong{color:var(--primary)}
.k-review .block{box-shadow:none;border:1px solid var(--line);border-top:3px solid var(--primary);border-radius:6px}
/* 项目看板 */
.k-board .hero{padding:30px 24px 26px}
.k-board .hero-in,.k-board .layout,.k-board .foot{max-width:1360px}
.k-board h1{margin:12px 0 4px;font-size:clamp(24px,3.4vw,32px)}
.k-board .meta{margin-top:12px}
.k-board .layout{grid-template-columns:minmax(0,1fr);gap:0;padding-top:18px}
.k-board .toc{position:static}
.k-board .toc-h{display:none}
.k-board .toc ol{display:flex;flex-wrap:wrap;gap:8px;border:0;margin-bottom:18px}
.k-board .toc a{border:1px solid var(--line);background:#fff;border-radius:999px;padding:4px 14px;margin:0;font-size:13.5px}
.k-board main{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:20px}
.k-board .block{margin:0;padding:22px 24px}
.k-board .block:not(.full) .split{grid-template-columns:minmax(0,1fr);gap:14px}
.k-board .block.full{grid-column:1/-1}
.k-board .block h2{font-size:19px}
@media (max-width:960px){
.layout{grid-template-columns:minmax(0,1fr);gap:8px}
.toc{position:static}
.toc ol{display:flex;flex-wrap:wrap;gap:6px;border:0}
.toc a{border:1px solid var(--line);border-radius:999px;padding:3px 12px;margin:0;background:#fff;font-size:13px}
.split{grid-template-columns:minmax(0,1fr)}
.k-board main{grid-template-columns:minmax(0,1fr)}
.kanban{grid-template-columns:minmax(0,1fr)}
}
@media (max-width:600px){
body{font-size:15px}
.hero{padding:36px 18px 30px}
.layout{padding:18px 12px 24px}
.block{padding:20px 16px;border-radius:10px}
.block h2{font-size:19px}
.timeline::before{left:7px}
.timeline li{grid-template-columns:minmax(0,1fr);gap:2px;padding-left:28px}
.timeline li::before{left:1px}
.t-date{text-align:left}
.lit dl{grid-template-columns:minmax(0,1fr)}
}
@media print{
@page{margin:14mm}
body{background:#fff;font-size:12pt}
.hero,.pill,.metric,.key,th,.lane,.issue,.cid,.questions li::before,.timeline li::before{-webkit-print-color-adjust:exact;print-color-adjust:exact}
.toc{display:none}
.layout{display:block;padding:12px 0}
.k-board main{display:block}
.block{box-shadow:none;border:1px solid #d1d5db;break-inside:avoid;page-break-inside:avoid}
.k-board .block{margin-bottom:14px}
.card,.lit,.issue,tr,.metric{break-inside:avoid}
.chart-data{display:none}
svg.chart{min-width:0}
a{color:inherit;text-decoration:none}
}
"""


def build(spec: dict, ctx: Ctx, generated: str) -> str:
    sections = as_list(spec.get("sections"))
    if not sections:
        raise SpecError("内容文件里没有 sections（正文各节）")
    for i, sp in enumerate(sections, 1):
        if not isinstance(sp, dict) or sp.get("type") not in RENDERERS:
            got = sp.get("type") if isinstance(sp, dict) else sp
            raise SpecError(f"第 {i} 节的 type 不对：{got!r}。可用：{'、'.join(RENDERERS)}")
    th = ctx.theme
    toc, blocks = [], []
    for i, sp in enumerate(sections, 1):
        title = str(sp.get("title") or DEFAULT_TITLES.get(sp["type"], f"第 {i} 节"))
        sp = {**sp, "title": title}
        if len(title) > 28:
            ctx.warnings.append(f"第 {i} 节标题「{title}」偏长，建议 20 字以内")
        sources: list[str] = []
        body = RENDERERS[sp["type"]](sp, ctx, sources)
        uniq = list(dict.fromkeys(s for s in sources if s))
        key = f'<p class="key">{rich(sp["key"])}</p>' if sp.get("key") else ""
        notes = "".join(f"<li>{rich(n)}</li>" for n in as_list(sp.get("notes")))
        notes = f'<div class="note-box"><b>补充说明</b><ul>{notes}</ul></div>' if notes else ""
        src = ""
        if ctx.show_sources and uniq:
            src = '<p class="src" data-zy-skip>依据：' + "".join(f"<code>{esc(u)}</code>" for u in uniq) + "</p>"
        width = sp.get("width") or ("full" if sp["type"] in FULL_ON_BOARD else "half")
        cls = f"block b-{sp['type']}" + (" full" if width == "full" else "")
        blocks.append(f'<section id="s{i}" class="{cls}" data-zy-title="{esc(title)}" data-zy-sources="{esc("；".join(uniq))}">'
                      f'<h2><span class="sn" data-zy-skip>{i:02d}</span><span>{esc(title)}</span></h2>{key}{body}{notes}{src}</section>')
        toc.append(f'<li><a href="#s{i}"><span class="n">{i:02d}</span><span>{esc(title)}</span></a></li>')
    who = []
    if spec.get("author"):
        who.append(f'<span>{AUTHOR_LABEL[ctx.kind]}<b>{esc(spec["author"])}</b></span>')
    if spec.get("advisor"):
        who.append(f'<span>导师<b>{esc(spec["advisor"])}</b></span>')
    if spec.get("group"):
        who.append(f'<span>方向<b>{esc(spec["group"])}</b></span>')
    who.append(f'<span>{"更新日期" if ctx.kind == "项目看板" else "日期"}<b>{esc(ctx.date)}</b></span>')
    summary = f'<p class="summary">{rich(spec["summary"])}</p>' if spec.get("summary") else ""
    subtitle = f'<p class="subtitle">{rich(spec["subtitle"])}</p>' if spec.get("subtitle") else ""
    title = spec.get("title") or ctx.kind
    style_vars = ";".join(f"--{k}:{v}" for k, v in th.items() if k != "cls")
    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta name="generator" content="zhiyan-html-report">
<title>{esc(title)}</title>
<style>{CSS}</style>
</head>
<body class="{th['cls']}" style="{style_vars}">
<header class="hero"><div class="hero-in">
<span class="label">{esc(spec.get('label') or ctx.kind)}</span>
<h1>{esc(title)}</h1>
{subtitle}
<div class="meta">{''.join(who)}</div>
{summary}
</div></header>
<div class="layout">
<nav class="toc" data-zy-skip aria-label="目录"><div class="toc-h">目录</div><ol>{''.join(toc)}</ol></nav>
<main>
{chr(10).join(blocks)}
</main>
</div>
<footer class="foot" data-zy-skip>生成时间：{esc(generated)} · {"数据来源见各节「依据」" if ctx.show_sources else "数据来源见各节"} · 本页为单个文件，可离线打开</footer>
</body>
</html>
"""
