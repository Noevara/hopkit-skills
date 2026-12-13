"""大纲 md → 一页一页的结构；配色主题。"""
from __future__ import annotations

import re

import hk_route as hk

THEMES = {
    "商务蓝": {"main": "1F4E79", "accent": "2E75B6", "light": "DEEBF7", "text": "262626", "sub": "595959", "bg": "FFFFFF"},
    "森林绿": {"main": "1F5F3F", "accent": "3F8F62", "light": "E0EFE3", "text": "262626", "sub": "595959", "bg": "FFFFFF"},
    "中国红": {"main": "9C2F2F", "accent": "C8553D", "light": "F8E5E0", "text": "262626", "sub": "595959", "bg": "FFFFFF"},
    "科技紫": {"main": "4B2E83", "accent": "7B5EA7", "light": "ECE6F5", "text": "262626", "sub": "595959", "bg": "FFFFFF"},
    "活力橙": {"main": "C55A11", "accent": "F28F3B", "light": "FDEBDD", "text": "262626", "sub": "595959", "bg": "FFFFFF"},
    "极简灰": {"main": "262626", "accent": "4472C4", "light": "EDEDED", "text": "262626", "sub": "666666", "bg": "FFFFFF"},
    "深色": {"main": "F2F2F2", "accent": "5BA3E6", "light": "2B3542", "text": "F2F2F2", "sub": "BFBFBF", "bg": "1B2430"},
}
FONTS = {"微软雅黑": ("微软雅黑", "Arial"), "黑体": ("黑体", "Arial"), "思源黑体": ("思源黑体", "Arial"),
         "宋体": ("宋体", "Times New Roman"), "楷体": ("楷体", "Times New Roman")}


class Slide:
    def __init__(self, kind, title=""):
        self.kind, self.title = kind, title
        self.bullets = []      # [(层级, 文字)]
        self.image = None
        self.table = []
        self.notes = []
        self.sub = ""
        self.cols = []         # 两栏：[(小标题, [要点])]
        self.big = []          # 大数字：[(数字, 说明)]

    def __repr__(self):
        return f"Slide({self.kind}, {self.title!r}, {len(self.bullets)})"


def parse(text, base=None):
    """# 标题 → 封面；## 章 → 章节页；### 页 → 内容页（没有 ### 时 ## 就是内容页）。
    - 要点（缩进两格是下一级）；![](图.png) 配图；| 表 |；> 备注；::: 两栏 用 ---- 分开；**98%** 说明 → 大数字"""
    lines = text.replace("\r", "").split("\n")
    has3 = any(re.match(r"^###\s", l) for l in lines)
    slides, cur, in_tbl, col_mode = [], None, False, False

    def new(kind, title):
        nonlocal cur
        cur = Slide(kind, title)
        slides.append(cur)
        return cur
    for raw in lines:
        l = raw.rstrip()
        if not l.strip():
            in_tbl = False
            continue
        m = re.match(r"^(#{1,3})\s+(.+)$", l)
        if m:
            lv, t = len(m[1]), m[2].strip()
            col_mode = False
            if lv == 1:
                new("cover", t)
            elif lv == 2 and has3:
                new("section", t)
            else:
                new("content", t)
            continue
        if cur is None:
            new("cover", l.strip().lstrip("#").strip())
            continue
        s = l.strip()
        if s.startswith(">"):
            cur.notes.append(s.lstrip("> ").strip())
            continue
        if s.startswith(":::"):
            col_mode = not col_mode if s == ":::" else True
            if col_mode and not cur.cols:
                cur.cols.append(("", []))
            continue
        if col_mode and re.fullmatch(r"-{4,}", s):
            cur.cols.append(("", []))
            continue
        im = re.match(r"^!\[[^\]]*\]\(([^)]+)\)", s)
        if im:
            p = im[1].strip()
            from pathlib import Path
            f = Path(p).expanduser()
            if not f.is_absolute() and base:
                f = base / f
            if not f.exists():
                raise hk.UserError(f"「{cur.title}」这一页的图找不到：{p}")
            cur.image = f
            continue
        if s.startswith("|"):
            cells = [c.strip() for c in s.strip("|").split("|")]
            if all(re.fullmatch(r":?-{2,}:?", c) for c in cells):
                continue
            cur.table.append(cells)
            in_tbl = True
            continue
        bm = re.match(r"^\*\*([^*]{1,12})\*\*\s*(.*)$", s)
        if bm and re.search(r"\d", bm[1]) and not col_mode:
            cur.big.append((bm[1], bm[2].strip("：: ")))
            continue
        lm = re.match(r"^(\s*)([-*+]|\d+[.、)])\s+(.+)$", l)
        lv = 0
        if lm:
            lv = min(2, len(lm[1].replace("\t", "  ")) // 2)
            s = lm[3].strip()
        if col_mode:
            if re.match(r"^\*\*(.+)\*\*$", s) and not cur.cols[-1][1]:
                cur.cols[-1] = (s.strip("*"), [])
            else:
                cur.cols[-1][1].append(s.replace("**", ""))
            continue
        if cur.kind == "cover" and not lm:
            cur.sub = (cur.sub + "\n" + s).strip()
            continue
        if cur.kind == "section" and not lm:
            cur.sub = (cur.sub + " " + s).strip()
            continue
        cur.bullets.append((lv, s))
    if not slides:
        raise hk.UserError("大纲是空的：# 标题、## 章节或页、- 要点")
    for s in slides:
        if s.kind == "section" and (s.bullets or s.image or s.table):
            s.kind = "content"
    return slides


def check_density(slides):
    """一页字太多、要点太多的提醒"""
    out = []
    for i, s in enumerate(slides, 1):
        if s.kind != "content":
            continue
        n = sum(len(t) for _, t in s.bullets) + sum(len(t) for _, ts in s.cols for t in ts)
        if len(s.bullets) > 8:
            out.append(f"第 {i} 页「{s.title}」有 {len(s.bullets)} 条要点，超过 8 条，建议拆成两页")
        if n > 260 and not s.image:
            out.append(f"第 {i} 页「{s.title}」有 {n} 个字，字太多，建议精简或拆页")
        if len(s.title) > 24:
            out.append(f"第 {i} 页标题 {len(s.title)} 个字，建议 20 字以内")
        if s.table and len(s.table) > 10:
            out.append(f"第 {i} 页表格 {len(s.table)} 行，建议 8 行以内")
    return out
