#!/usr/bin/env python3
"""zhiyan-book-writer：非虚构书稿的程序部分。正文由 Codex 在对话里逐章写，程序管文件夹、每章该读什么、核对和导出。

子命令：
  doctor                         运行环境、导出 PDF 用的浏览器、当前书稿
  new "书名" [--type --words --source --sample --dir]   建书稿文件夹，素材转成文字副本，样章算风格基线
  add-source 文件…               追加素材，续编号
  status                         每章进度、核对结果、摘要是否过期，给出下一步
  context N                      写第 N 章要读哪些文件（只读前面各章的摘要，不读全文）
  check N | --all                单章核对 / 全书核对，报告写进 核对/
  export [--format docx,pdf,epub]  导出到 导出/，写作依据另出 依据清单.md
书稿位置：--book 指定；不指定就找当前文件夹（及上级）里有 book.md 的，再不行用上次用过的。
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import re
import shutil
import sys
from dataclasses import dataclass
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import book_md as bm  # noqa: E402
import quote_check as qc  # noqa: E402
import zy_check as ck  # noqa: E402
import zy_media as zm  # noqa: E402

SRC_DIR = ck.SRC_DIR  # 素材
ORAL = ck.ORAL  # 本人口述.md
CH_DIR, SUM_DIR, REP_DIR, OUT_DIR, SAMPLE_DIR = "章节", "摘要", "核对", "导出", "样章"
BASIS = bm.BASIS
TYPES = ("教材", "专著", "科普", "经验书", "手册", "其他")
CONTEXT_BUDGET = 60_000  # 写一章时要读的文字，超过就先挑素材
TAIL = 800  # 上一章结尾给多少字
SUMMARY_MAX = 1200
POINTER = zm.POINTER.parent / "book_writer.json"
CN = "零一二三四五六七八九"


def setup_stdout() -> None:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass


def read(p: Path) -> str:
    return p.read_text(encoding="utf-8") if p.exists() else ""


def cn_int(s: str) -> int | None:
    s = s.strip()
    if s.isdigit():
        return int(s)
    if not s or any(c not in CN + "十" for c in s):
        return None
    if "十" not in s:
        return int("".join(str(CN.index(c)) for c in s))
    a, _, b = s.partition("十")
    return (CN.index(a) if a else 1) * 10 + (CN.index(b) if b else 0)


# ---------------------------------------------------------------- 书稿和大纲

@dataclass
class Entry:
    key: str  # 前言 / 1 / 2 / 附录A / 后记
    prefix: str  # 文件名前缀 00 / 01 / 90 / 99
    label: str  # 前言 / 第1章 / 附录A / 后记
    title: str
    target: int  # 目标字数，0 = 没写
    sources: list[str]  # 素材编号 ["01", "03"]
    status: str
    points: str  # 大纲里这一章下面的全部文字

    @property
    def num(self) -> int | None:
        return int(self.key) if self.key.isdigit() else None

    @property
    def heading(self) -> str:
        return f"{self.label} {self.title}".strip() if self.num else (self.title or self.label)


_ENTRY = re.compile(r"^##\s+(?:第\s*([0-9一二三四五六七八九十]+)\s*章|(前言|序言|序|引言|导论)|(附录\s*[A-Z0-9一二三四五六七八九]?)|(后记|结语))\s*[：:、.．\-—]*\s*(.*?)\s*$")


def parse_outline(md: str) -> list[Entry]:
    md = zm.strip_comments(md)
    out: list[Entry] = []
    cur, buf = None, []
    appendix = 0

    def close():
        if cur:
            body = "\n".join(buf).strip()
            tm = re.search(r"目标字数\s*[：:]\s*约?\s*([\d,，]+)\s*(万)?", body)
            target = int(re.sub(r"[,，]", "", tm.group(1))) * (10000 if tm.group(2) else 1) if tm else 0
            sm = re.search(r"素材\s*[：:]\s*(.+)", body)
            srcs = [x.zfill(2) for x in re.findall(r"\d+", sm.group(1))] if sm else []
            st = re.search(r"状态\s*[：:]\s*(\S+)", body)
            cur.target, cur.sources, cur.status, cur.points = target, srcs, st.group(1) if st else "", body
            out.append(cur)

    for ln in md.splitlines():
        m = _ENTRY.match(ln)
        if m:
            close()
            buf = []
            num, front, app, back, title = m.groups()
            if num:
                n = cn_int(num)
                cur = Entry(str(n), f"{n:02d}", f"第{n}章", title, 0, [], "", "")
            elif front:
                cur = Entry("前言", "00", front, title or front, 0, [], "", "")
            elif app:
                lbl = re.sub(r"\s+", "", app)
                cur = Entry(lbl, f"{90 + appendix}", lbl, f"{lbl} {title}".strip(), 0, [], "", "")
                appendix += 1
            else:
                cur = Entry("后记", "99", back, title or back, 0, [], "", "")
        elif re.match(r"^#{1,2}\s", ln):
            close()
            cur, buf = None, []
        elif cur:
            buf.append(ln)
    close()
    return out


class Book:
    def __init__(self, root: Path):
        self.root = root
        self.book_md = read(root / "book.md")
        self.outline_md = read(root / "outline.md")
        self.entries = parse_outline(self.outline_md)
        self.style_md = read(root / "style.md")
        self.glossary = parse_glossary(read(root / "glossary.md"))

    @property
    def title(self) -> str:
        m = re.match(r"^#\s+(.+)$", zm.strip_comments(self.book_md).strip(), flags=re.M)
        return m.group(1).strip() if m else self.root.name

    def meta(self, key: str) -> str:
        m = re.search(rf"^\s*[-*]\s*{key}\s*[：:]\s*(.+)$", zm.strip_comments(self.book_md), flags=re.M)
        v = m.group(1).strip() if m else ""
        return "" if "待填写" in v else v

    @property
    def target(self) -> int:
        v = re.sub(r"[,，\s]", "", self.meta("目标字数"))
        m = re.match(r"(\d+(?:\.\d+)?)(万)?", v)
        return int(float(m.group(1)) * (10000 if m.group(2) else 1)) if m else 0

    def entry(self, arg: str) -> Entry:
        a = arg.strip()
        m = re.fullmatch(r"第?\s*([0-9一二三四五六七八九十]+)\s*章?", a)
        key = str(cn_int(m.group(1))) if m and cn_int(m.group(1)) is not None else re.sub(r"\s+", "", a)
        if key in ("序", "序言", "引言", "导论"):
            key = "前言"
        if key == "结语":
            key = "后记"
        for e in self.entries:
            if e.key == key or (key.startswith("附录") and e.key.startswith(key)):
                return e
        names = "、".join(e.label for e in self.entries) or "（大纲里还没有章节）"
        raise zm.UserError(f"大纲里没有「{arg}」。outline.md 里的章节：{names}")

    def chapter_file(self, e: Entry) -> Path | None:
        d = self.root / CH_DIR
        hits = sorted(d.glob(f"{e.prefix}-*.md")) + ([d / f"{e.prefix}.md"] if (d / f"{e.prefix}.md").exists() else [])
        if len(hits) > 1:
            raise zm.UserError(f"{CH_DIR}/ 里有 {len(hits)} 个 {e.prefix} 开头的文件（{'、'.join(h.name for h in hits)}），只留一个")
        return hits[0] if hits else None

    def new_chapter_path(self, e: Entry) -> Path:
        return self.root / CH_DIR / f"{e.prefix}-{zm.safe_name(e.title or e.label, 20)}.md"

    def summary_file(self, e: Entry) -> Path:
        return self.root / SUM_DIR / f"{e.prefix}.md"

    def report_file(self, e: Entry) -> Path:
        return self.root / REP_DIR / f"{e.prefix}.md"

    def sources(self) -> list[Path]:
        d = self.root / SRC_DIR
        return sorted(d.glob("*.md")) if d.is_dir() else []

    def samples(self) -> list[Path]:
        d = self.root / SAMPLE_DIR
        return sorted(d.glob("*.md")) if d.is_dir() else []

    def written(self) -> list[tuple[Entry, Path]]:
        return [(e, f) for e in self.entries if (f := self.chapter_file(e))]


def find_book(given: str | None) -> Path:
    if given:
        p = Path(given).expanduser().resolve()
        if p.is_file():
            p = p.parent
        for up in (p, *p.parents[:2]):
            if (up / "book.md").is_file():
                return up
        raise zm.UserError(f"{given} 不是书稿文件夹（里面没有 book.md）")
    here = Path.cwd().resolve()
    for up in (here, *here.parents):
        if (up / "book.md").is_file() and (up / "outline.md").is_file():
            return up
    try:
        last = Path(json.loads(POINTER.read_text(encoding="utf-8"))["book"])
        if (last / "book.md").is_file():
            return last
    except (OSError, ValueError, KeyError):
        pass
    raise zm.UserError("没找到书稿。先用 new 建一个，或者用 --book 写书稿文件夹的路径")


def remember(root: Path) -> None:
    try:
        POINTER.parent.mkdir(parents=True, exist_ok=True)
        POINTER.write_text(json.dumps({"book": str(root)}, ensure_ascii=False), encoding="utf-8")
    except OSError:
        pass


# ---------------------------------------------------------------- 术语表

@dataclass
class Term:
    term: str
    definition: str
    avoid: list[str]
    first: str


def parse_glossary(md: str) -> list[Term]:
    out, header = [], None
    for ln in zm.strip_comments(md).splitlines():
        if not ln.strip().startswith("|"):
            continue
        cells = bm._cells(ln)
        if bm._TABLE_SEP.match(ln):
            continue
        if header is None:
            header = cells
            continue
        row = dict(zip(header, cells))
        t = (row.get("术语") or "").strip().strip("「」“”*")
        if not t or "待填写" in t or t.startswith("例"):
            continue
        avoid = [w.strip().strip("「」“”") for w in re.split(r"[、，,；;/／]", row.get("不用的写法", "")) if w.strip()]
        avoid = [w for w in avoid if w and w != t and "待填写" not in w and w not in ("无", "-", "—")]
        out.append(Term(t, row.get("定义", ""), avoid, row.get("首次出现", "")))
    return out


def term_hits(text: str, terms: list[Term]) -> list[tuple[Term, str]]:
    """正文里用了「不用的写法」的地方。先把所有正式术语遮掉，免得「大语言模型」里的「语言模型」被当成误用。"""
    masked = text
    for t in sorted(terms, key=lambda x: -len(x.term)):
        masked = masked.replace(t.term, "\0" * len(t.term))
    out = []
    for t in terms:
        for w in t.avoid:
            ascii_w = w.isascii()
            rx = re.compile((r"(?<![A-Za-z0-9])" + re.escape(w) + r"(?![A-Za-z0-9])") if ascii_w else re.escape(w),
                            0 if not ascii_w or w.isupper() else re.I)
            if rx.search(masked):
                out.append((t, w))
    return out


# ---------------------------------------------------------------- 读素材

PDF_EXT = {".pdf"}


def collect(items: list[str]) -> tuple[list[Path], list[tuple[Path, str]]]:
    ok, skipped = zm.collect_files(items)
    pdfs = [f for f, _ in skipped if f.suffix.lower() in PDF_EXT]
    skipped = [(f, why) for f, why in skipped if f.suffix.lower() not in PDF_EXT]
    return ok + pdfs, skipped


def read_source(f: Path) -> str:
    if f.suffix.lower() in PDF_EXT:
        import mr_read
        try:
            units, _, _ = mr_read.read_manuscript(f)
        except mr_read.UserError as e:
            raise zm.UserError(str(e)) from None
        except ImportError:
            raise zm.UserError("读 PDF 要用 pypdfium2，请按 SKILL.md 用 zhiyan_env.mjs 运行程序") from None
        return "\n\n".join(("## " + u["文本"]) if u["标题"] else u["文本"] for u in units)
    return zm.read_doc(f)


def add_sources(root: Path, files: list[Path], skipped: list) -> list[tuple[str, str, int]]:
    d = root / SRC_DIR
    d.mkdir(exist_ok=True)
    nums = [int(m.group(1)) for p in d.glob("*.md") if (m := re.match(r"(\d+)-", p.name))]
    n = max(nums, default=0)
    rows = []
    for f in files:
        try:
            text = read_source(f).strip()
        except zm.UserError as e:
            skipped.append((f, str(e)))
            continue
        if not text:
            skipped.append((f, "没读到文字"))
            continue
        n += 1
        dst = d / f"{n:02d}-{zm.safe_name(f.stem, 24)}.md"
        dst.write_text(f"<!-- 原文件：{f} -->\n\n{text}\n", encoding="utf-8")
        rows.append((dst.name, f.name, zm.char_count(text)))
    return rows


# ---------------------------------------------------------------- doctor

def node_exe() -> str | None:
    return os.environ.get("ZHIYAN_NODE") or shutil.which("node")


def browser() -> str | None:
    import subprocess
    exe = node_exe()
    if not exe:
        return None
    try:
        r = subprocess.run([exe, str(HERE / "zy_render.mjs"), "doctor"], capture_output=True, text=True,
                           encoding="utf-8", errors="replace", timeout=30)
        return json.loads(r.stdout or "{}").get("browser")
    except (OSError, ValueError, subprocess.TimeoutExpired):
        return None


def cmd_doctor(a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    for mod, use in (("docx", "导出 Word"), ("pypdfium2", "读 PDF 素材")):
        try:
            __import__(mod)
            print(f"  ✓ {use}")
        except ImportError:
            print(f"  ✗ {use}：缺 {mod}，请用 SKILL.md 里的 BW 命令运行（会自动准备环境）")
    b = browser()
    print(f"  {'✓' if b else '·'} 导出 PDF：{b or '没找到 Chrome 或 Edge，只能导出 Word 和 EPUB'}")
    if b and os.environ.get("CODEX_SANDBOX"):
        print("  · 现在在 Codex 沙箱里：导出 PDF 要打开浏览器，得在沙箱外运行（对 export 命令申请提权）")
    try:
        root = find_book(a.book)
        bk = Book(root)
        print(f"  ✓ 当前书稿：{root}（{len(bk.entries)} 章，已写 {len(bk.written())} 章）")
    except zm.UserError:
        print("  · 还没有书稿，用 new 建一个")
    print("程序只在本机读写文件，不联网、不上传。")
    return 0


# ---------------------------------------------------------------- new

def cmd_new(a) -> int:
    title = a.title.strip()
    if not title:
        raise zm.UserError("书名不能为空")
    typ = a.type or "其他"
    if typ not in TYPES:
        raise zm.UserError(f"类型「{typ}」不认识，可以写：{'、'.join(TYPES)}")
    files, skipped = collect(a.source) if a.source else ([], [])
    samples, s_skipped = collect(a.sample) if a.sample else ([], [])
    parent = Path(a.dir).expanduser().resolve() if a.dir else Path.cwd().resolve()
    if not parent.is_dir():
        raise zm.UserError(f"找不到文件夹：{parent}")
    root = zm.unique(parent / zm.safe_name(title, 40))
    root.mkdir(parents=True)
    try:
        return _fill(root, title, typ, a.words, files, skipped, samples, s_skipped)
    except BaseException:
        shutil.rmtree(root, ignore_errors=True)
        raise


def _fill(root, title, typ, words, files, skipped, samples, s_skipped) -> int:
    for d in (CH_DIR, SUM_DIR, REP_DIR, OUT_DIR, SRC_DIR):
        (root / d).mkdir()
    rows = add_sources(root, files, skipped)
    (root / SRC_DIR / ORAL).write_text(
        "# 本人口述\n\n<!-- 本人在对话里说的经历、案例、数字记在这里，写进书里时依据写「本人口述」。每条注明日期。 -->\n",
        encoding="utf-8")

    base, s_rows = None, []
    if samples:
        (root / SAMPLE_DIR).mkdir()
        texts = []
        for i, f in enumerate(samples, 1):
            try:
                t = read_source(f).strip()
            except zm.UserError as e:
                s_skipped.append((f, str(e)))
                continue
            if not t:
                continue
            (root / SAMPLE_DIR / f"{i:02d}-{zm.safe_name(f.stem, 24)}.md").write_text(t + "\n", encoding="utf-8")
            texts.append(t)
            s_rows.append((f.name, zm.char_count(t)))
        joined = "\n\n".join(texts)
        if zm.char_count(joined) >= 1000:
            base = zm.measure(joined)
            base["篇数"] = len(texts)
            base["本人常用的AI腔条目"] = [r.label for r in zm.AI_TONE if len(r.rx.findall(joined)) >= 2]
    (root / "style.md").write_text(style_template(base, s_rows), encoding="utf-8")

    w = f"{words}" if words else "【待填写：如 120000】"
    (root / "book.md").write_text(f"""# {title}

- 类型：{typ}
- 作者：【待填写】
- 读者：【待填写：具体到人，如「刚入职的护士」「想自学统计的研究生」】
- 要解决的问题：【待填写：读者读完能做到什么，一两句话】
- 目标字数：{w}
- 章数：【待填写】

## 体例

- 人称：【待填写：如「我」「我们」或不出现作者】
- 每章结构：【待填写：如「案例引入 → 讲解 → 小结 → 练习」，见 references/体例.md】
- 图表编号：按章编号，图注写在图下方，表注写在表上方，如「图 2-1 xxx」「表 3-2 xxx」
- 引用和参考文献：【待填写：如 GB/T 7714 或 APA；用脚注 [^1] 还是书末参考文献】
- 术语：第一次出现给出定义（必要时附英文），之后统一用 glossary.md 里的写法

## 不写什么

- 【待填写：不涉及的话题、不能公开的单位和人名等】
""", encoding="utf-8")
    (root / "outline.md").write_text("""# 大纲

<!-- 每章一个二级标题，写成「## 第1章 标题」；前言、后记、附录写成「## 前言」「## 后记」「## 附录A 标题」。
每章下面写：状态（未写 / 草稿 / 定稿）、目标字数、素材（素材编号，如 01、03）、要点。 -->

## 第1章 【待填写：标题】

- 状态：未写
- 目标字数：【待填写】
- 素材：【待填写：如 01、03】
- 要点：
  - 【待填写】
""", encoding="utf-8")
    (root / "glossary.md").write_text("""# 术语表

<!-- 全书统一用「术语」这一列的写法；「不用的写法」出现在正文里，check 会提示改掉。多个写法用「、」隔开。
「首次出现」写第几章，那一章要给出定义。 -->

| 术语 | 定义 | 不用的写法 | 首次出现 |
|---|---|---|---|
""", encoding="utf-8")
    remember(root)

    print(f"书稿：{root}")
    print(f"素材：{len(rows)} 份，文字副本在 {SRC_DIR}/")
    for d, o, n in rows:
        print(f"  {d}（{o}，{n} 字）")
    for f, why in skipped + s_skipped:
        print(f"  没读：{f.name}（{why}）")
    if samples:
        print(f"样章：{len(s_rows)} 份，" + (f"风格基线已写进 style.md（{base['字数']} 字）" if base else "不到 1000 字，算不出风格基线，只查用语"))
    total = sum(n for _, _, n in rows)
    if total > CONTEXT_BUDGET:
        print(f"素材共 {total} 字，写大纲前先用 zhiyan_cost.mjs estimate 估一下读完的费用")
    print("下一步：补全 book.md 里的【待填写】，读素材写 outline.md 和 glossary.md，和本人确认大纲。")
    return 0


def style_template(base: dict | None, rows: list) -> str:
    out = ["# 文风", "", "<!-- 本人样章的风格基线，check 会拿每章和它比。没有样章就只查用语。 -->", ""]
    if base:
        out += [zm.BASELINE_START, "", f"样章：{'、'.join(f'{n}（{c} 字）' for n, c in rows)}", "",
                "```json", json.dumps(base, ensure_ascii=False, indent=1), "```", "", zm.BASELINE_END, ""]
    out += ["## 禁用表达", "", "<!-- 本人不用的说法，一行一条，如「- 赋能 → 帮助」 -->", ""]
    return "\n".join(out)


def cmd_add_source(a) -> int:
    root = find_book(a.book)
    files, skipped = collect(a.files)
    rows = add_sources(root, files, skipped)
    print(f"书稿：{root}")
    print(f"新加素材 {len(rows)} 份：")
    for d, o, n in rows:
        print(f"  {SRC_DIR}/{d}（{o}，{n} 字）")
    for f, why in skipped:
        print(f"  没读：{f.name}（{why}）")
    if rows:
        print("要用到这些素材的章节，在 outline.md 的「素材」里加上编号。")
    return 0


# ---------------------------------------------------------------- status

def last_verdict(bk: Book, e: Entry, f: Path) -> str:
    rep = bk.report_file(e)
    if not rep.exists():
        return "没核对"
    if rep.stat().st_mtime < f.stat().st_mtime:
        return "改过，要重新核对"
    m = re.search(r"结论：\*\*(.+?)\*\*", read(rep))
    return m.group(1) if m else "没核对"


def summary_state(bk: Book, e: Entry, f: Path) -> str:
    s = bk.summary_file(e)
    if not s.exists():
        return "没写"
    return "过期" if s.stat().st_mtime < f.stat().st_mtime else "有"


def cmd_status(a) -> int:
    root = find_book(a.book)
    bk = Book(root)
    remember(root)
    print(f"书稿：{bk.title}（{root}）")
    if not bk.entries or any("待填写" in e.title for e in bk.entries):
        print("大纲还没写好（outline.md 里没有章节，或章标题还是【待填写】）。下一步：读素材，写 outline.md 和 glossary.md，和本人确认。")
        return 0
    rows, total, nxt = [], 0, None
    for e in bk.entries:
        f = bk.chapter_file(e)
        if not f:
            rows.append((e.heading, "-", e.target or "-", "未写", "-", "-"))
            nxt = nxt or f"写{e.label}：先运行 context {e.key}"
            continue
        _, body, _ = bm.split_chapter(read(f))
        n = zm.char_count(body)
        total += n
        v, s = last_verdict(bk, e, f), summary_state(bk, e, f)
        rows.append((e.heading, n, e.target or "-", e.status or "-", v, s))
        if not nxt:
            if v in ("没核对", "改过，要重新核对") or v.startswith("有 "):
                nxt = f"{e.label}要核对：check {e.key}，改到没有 ✗"
            elif s != "有":
                nxt = f"{e.label}的摘要{s}：写 {SUM_DIR}/{e.prefix}.md"
    print("| 章 | 字数 | 目标 | 大纲状态 | 核对 | 摘要 |")
    print("|---|---|---|---|---|---|")
    for r in rows:
        print("| " + " | ".join(str(x) for x in r) + " |")
    tgt = bk.target
    print(f"合计 {total} 字" + (f"，目标 {tgt} 字（{total / tgt:.0%}）" if tgt else ""))
    print("下一步：" + (nxt or "各章都写完了：check --all 做全书核对，再 export 导出"))
    return 0


# ---------------------------------------------------------------- context

def cmd_context(a) -> int:
    root = find_book(a.book)
    bk = Book(root)
    remember(root)
    e = bk.entry(a.chapter)
    if "待填写" in e.title:
        raise zm.UserError("大纲还没写好（章标题是【待填写】）。先写 outline.md，和本人确认后再写正文")
    idx = bk.entries.index(e)
    files: list[tuple[str, Path, int]] = []

    def add(why: str, p: Path):
        if p.exists():
            files.append((why, p, zm.char_count(zm.strip_comments(read(p)))))

    add("定位和体例", root / "book.md")
    add("大纲", root / "outline.md")
    add("术语表", root / "glossary.md")
    if zm.read_baseline(bk.style_md) or zm.style_banned(bk.style_md):
        add("文风", root / "style.md")
    missing = []
    for pe in bk.entries[:idx]:
        if bk.chapter_file(pe):
            s = bk.summary_file(pe)
            if s.exists():
                add(f"{pe.label}摘要", s)
            else:
                missing.append(pe)
    srcs = bk.sources()
    picked = [p for p in srcs if p.name[:2] in e.sources]
    oral = root / SRC_DIR / ORAL
    for p in picked:
        add(f"素材 {p.name[:2]}", p)
    if oral.exists() and len(zm.strip_comments(read(oral)).strip().splitlines()) > 1:
        add("本人口述", oral)

    print(f"书稿：{bk.title}（{root}）")
    print(f"写：{e.heading}" + (f"，目标 {e.target} 字" if e.target else ""))
    f = bk.chapter_file(e)
    print(f"写到：{f or bk.new_chapter_path(e)}" + ("（已有，是改写）" if f else ""))
    if missing:
        print("✗ 前面这些章还没有摘要，先补上再写，不然前后会接不上：" + "、".join(
            f"{SUM_DIR}/{pe.prefix}.md（{pe.label}）" for pe in missing))
    print("\n要读的文件（只读这些，前面各章不要读全文）：")
    total = 0
    for why, p, n in files:
        total += n
        print(f"  {p.relative_to(root)}  —— {why}，{n} 字")
    if not e.sources:
        print("  · 大纲里这一章没写「素材」。下面是全部素材，挑相关的读，并把编号补进 outline.md：")
        for p in srcs:
            if p.name != ORAL:
                print(f"    {p.relative_to(root)}（{zm.char_count(read(p))} 字）")
    else:
        lost = [s for s in e.sources if not any(p.name.startswith(s + "-") for p in srcs)]
        if lost:
            print(f"  ✗ 大纲写的素材 {'、'.join(lost)} 不存在，核对 outline.md")
    print(f"合计约 {total} 字。")
    if total > CONTEXT_BUDGET:
        big = sorted(((n, p) for why, p, n in files if why.startswith("素材")), reverse=True)[:3]
        print(f"⚠ 超过 {CONTEXT_BUDGET} 字，一次读完又慢又贵。素材先用搜索找到和本章要点相关的段落，只读那几段："
              + "、".join(f"{p.name}（{n} 字）" for n, p in big))

    pts = re.sub(r"\n{3,}", "\n\n", e.points).strip()
    if pts:
        print(f"\n大纲里这一章：\n{pts}")
    later = [x.heading for x in bk.entries[idx + 1:]]
    if later:
        print("\n后面的章（这些内容留给它们，不要提前写）：" + "；".join(later))
    if idx > 0:
        prev = bk.entries[idx - 1]
        pf = bk.chapter_file(prev)
        if pf:
            _, body, _ = bm.split_chapter(read(pf))
            tail = body[-TAIL:]
            cut = tail.find("\n\n")
            tail = tail[cut + 2:] if 0 <= cut < TAIL // 2 else tail
            print(f"\n上一章（{prev.label}）结尾，用来接上语气和话头：\n----\n{tail.strip()}\n----")
    print(f"\n写完运行 check {e.key}；没有 ✗ 后写 {SUM_DIR}/{e.prefix}.md（{SUMMARY_MAX} 字以内）。")
    return 0


# ---------------------------------------------------------------- check：单章

QUOTE = re.compile(r"[「“\"]([^「」“”\"\n]{12,})[」”\"]")
FIG = re.compile(r"(?<![\w])(图|表)\s*(\d+)\s*[-–—.．]\s*(\d+)")
XREF = re.compile(r"第\s*([0-9一二三四五六七八九十]+)\s*章")


def for_numbers(body: str) -> str:
    """数字核对前去掉不是事实的数字：图表编号、脚注、链接、代码、列表序号、脚注内容（参考文献由 ref-check 管）。"""
    t = re.sub(r"```.*?```", "", body, flags=re.S)
    t = re.sub(r"^\[\^[^\]]+\]:.*$", "", t, flags=re.M)
    t = re.sub(r"\[\^[^\]]+\]", "", t)
    t = re.sub(r"!\[[^\]]*\]\([^)]*\)", "", t)
    t = re.sub(r"\]\([^)]*\)", "]", t)
    t = re.sub(r"`[^`]*`", "", t)
    t = FIG.sub("", t)
    t = re.sub(r"第\s*\d+\s*[章节部分篇讲课]", "", t)
    t = re.sub(r"^\s*\d+[.)、]\s", "", t, flags=re.M)
    t = re.sub(r"^#{1,6}\s+[\d.]+\s", "", t, flags=re.M)
    return t


def number_units(bk: Book, skip: Path | None = None) -> list[tuple[str, str]]:
    units = ck.source_units(bk.root, None)
    for p in bk.samples():
        units.append((f"样章 {p.name[:2]}", read(p)))
    # outline.md、glossary.md 是 Codex 自己写的，不算数字出处
    units.append(("book.md", read(bk.root / "book.md")))
    for e, f in bk.written():
        if f != skip:
            units.append((f"{e.label}", read(f)))
    return units


def style_items(body: str, me: dict, base: dict) -> list[tuple[str, str, str]]:
    out = []
    add = lambda msg: out.append(("⚠", "风格", msg))  # noqa: E731
    if me["句长中位数"] > max(base["句长中位数"] * 1.4, base["句长中位数"] + 5):
        add(f"句子比样章长：中位数 {me['句长中位数']} 字，样章 {base['句长中位数']} 字。拆短一些")
    cap = max(base.get("句长P90", 30) * 1.3, 40)
    longs = [s for s in zm.sentences(body) if zm.body_len(s) > cap]
    if len(longs) >= 3:
        add(f"{len(longs)} 句超过 {int(cap)} 字（样章的长句也就 {base.get('句长P90')} 字）：" + "；".join(s[:24] + "…" for s in longs[:3]))
    if me["段长中位数"] > max(base["段长中位数"] * 1.8, base["段长中位数"] + 40):
        add(f"段落比样章长：中位数 {me['段长中位数']} 字，样章 {base['段长中位数']} 字。多分段")
    if me["感叹句占比"] > base["感叹句占比"] + 0.1:
        add(f"感叹句 {me['感叹句占比']:.0%}，样章只有 {base['感叹句占比']:.0%}")
    if me["问句占比"] > base["问句占比"] + 0.12:
        add(f"问句 {me['问句占比']:.0%}，样章只有 {base['问句占比']:.0%}，设问太多")
    if base["每千字语气词"] < 2 and me["每千字语气词"] > 6:
        add(f"比样章口语（语气词每千字 {me['每千字语气词']}，样章 {base['每千字语气词']}）")
    if base["每千字语气词"] > 6 and me["每千字语气词"] < base["每千字语气词"] / 3:
        add(f"比样章书面（语气词每千字 {me['每千字语气词']}，样章 {base['每千字语气词']}）")
    if base["每千字我"] < 1 and me["每千字我"] > 5:
        add(f"「我」用得多（每千字 {me['每千字我']} 次，样章 {base['每千字我']}），对照 book.md 的人称")
    return out


def figure_items(bk: Book, e: Entry, body: str) -> list[tuple[str, str, str]]:
    out = []
    caps: dict[str, list[int]] = {"图": [], "表": []}
    for ln in body.splitlines():
        s = ln.strip()
        m = bm._IMG.match(s)
        if m:
            s = m.group(1)
        m = bm.is_caption(s)
        if m:
            kind, c, k = m.group(1), int(m.group(2)), int(m.group(3))
            if e.num and c != e.num:
                out.append(("⚠", "图表编号", f"「{s[:20]}」在{e.label}，编号应为 {kind} {e.num}-{k} 这样的格式"))
            caps[kind].append(k)
    for kind, ks in caps.items():
        if not ks:
            continue
        dup = sorted({k for k in ks if ks.count(k) > 1})
        if dup:
            out.append(("⚠", "图表编号", f"{kind}号重复：" + "、".join(f"{kind} {e.num}-{k}" for k in dup)))
        want = list(range(1, max(ks) + 1))
        gap = [k for k in want if k not in ks]
        if gap or ks != sorted(ks):
            out.append(("⚠", "图表编号", f"{kind}号不连续或顺序不对：{'、'.join(str(k) for k in ks)}"))
    if e.num:
        for m in FIG.finditer(body):
            kind, c, k = m.group(1), int(m.group(2)), int(m.group(3))
            if c == e.num and k not in caps[kind]:
                out.append(("⚠", "图表编号", f"正文提到「{m.group(0)}」，但这一章没有这个{kind}的图注/表注"))
    return list(dict.fromkeys(out))


def xref_items(bk: Book, body: str) -> list[tuple[str, str, str]]:
    nums = {e.num for e in bk.entries if e.num}
    out = []
    for m in XREF.finditer(body):
        n = cn_int(m.group(1))
        if n is not None and n not in nums:
            out.append(("✗", "章节引用", f"「{m.group(0)}」不存在（大纲里没有第{n}章）"))
    return list(dict.fromkeys(out))


def quote_items(body: str, units: list[tuple[str, str]]) -> list[tuple[str, str, str]]:
    src_units = [(l_, t) for l_, t in units if l_.startswith((SRC_DIR, "样章"))]
    if not src_units:
        return []
    src = qc.Source(src_units, unit="份")
    quotes = [m.group(1) for m in QUOTE.finditer(body)]
    quotes += [zm.strip_md(b) for b in re.findall(r"^>\s?(.+)$", body, flags=re.M)]
    out = []
    for q in dict.fromkeys(quotes):
        if len(qc.canon(q)) < 15:
            continue
        r = src.locate(q)
        if r.status == qc.NEAR:
            out.append(("⚠", "引文", f"「{q[:24]}…」和{'、'.join(map(str, r.units))}原文有出入，引号里要逐字照原文"))
        elif r.status == qc.MISSING:
            out.append(("⚠", "引文", f"「{q[:24]}…」在素材里找不到原文。是转述就去掉引号；是引用就把原文放进素材（add-source）"))
    return out


def check_chapter(bk: Book, e: Entry, f: Path) -> tuple[list, dict]:
    title, body, basis = bm.split_chapter(read(f))
    items: list[tuple[str, str, str]] = []
    add = lambda *it: items.append(it)  # noqa: E731
    n = zm.char_count(body)
    info = {"标题": title, "字数": n, "目标": e.target, "数字核对": [], "风格对比": (None, None)}
    if not title or "待填写" in title:
        add("✗", "标题", "第一行要写「# 标题」")
    elif zm.canon(title) not in (zm.canon(e.heading), zm.canon(e.title)) and zm.canon(e.title) not in zm.canon(title):
        add("⚠", "标题", f"「{title}」和大纲里的「{e.heading}」不一样，改其中一个")
    if n < 200:
        add("✗", "正文", f"只有 {n} 字，还没写")
        return items, info
    if e.target:
        if n < e.target * 0.7:
            add("⚠", "字数", f"{n} 字，大纲目标 {e.target} 字，差得较多")
        elif n > e.target * 1.5:
            add("⚠", "字数", f"{n} 字，大纲目标 {e.target} 字，超了一半，考虑拆章或删减")
    if re.search(r"^#\s", body, flags=re.M):
        add("⚠", "标题层级", "正文里还有一级标题「# 」，一章只有开头一个；节用「## 」，小节用「### 」")

    full = f"{title}\n\n{body}"
    for lv, wh, msg in ck.wording_items(full, bk.style_md):
        add(lv, wh, msg.replace("以本人的口吻写", "以作者的口吻写"))
    for t, w in term_hits(body, bk.glossary):
        add("⚠", "术语", f"「{w}」是术语表里不用的写法，统一成「{t.term}」")

    units = number_units(bk, skip=f)
    ok, bad = ck.number_check(for_numbers(full), units)
    for shown in bad:
        add("✗", "数字", f"{shown} 在素材、样章、口述里都找不到。照素材改；是本人说的，记进 {SRC_DIR}/{ORAL}；查不到的改成【待填写】")
    info["数字核对"] = ok
    for lbl, para in ck.long_copies(body, units):
        add("⚠", "照抄", f"有一大段和{lbl}一字不差（「{para}…」）。用自己的话写；确要引用，加引号并注明出处")
    items += quote_items(body, units)

    missing, unused = bm.note_problems(body)
    for k in missing:
        add("✗", "脚注", f"[^{k}] 没有写脚注内容（在章末写「[^{k}]: …」）")
    for k in unused:
        add("⚠", "脚注", f"[^{k}] 写了内容，正文里没有引用")
    for src in bm.image_paths(body):
        if re.match(r"^[a-z]+://", src):
            add("⚠", "图片", f"{src} 是网络图片，导出时不会下载，请存到书稿文件夹里")
        elif not ((f.parent / src).exists() or (bk.root / src).exists()):
            add("✗", "图片", f"找不到图片 {src}（相对于章节文件或书稿文件夹）")
    items += figure_items(bk, e, body)
    items += xref_items(bk, body)

    ph = zm.placeholders(full)
    if ph:
        add("待", "待填写", f"{len(ph)} 处：" + "；".join(list(dict.fromkeys(ph))[:8]))
    bl = zm.bullet_items(basis)
    if not bl or (zm.placeholders(basis) and len(bl) <= 1):
        add("⚠", BASIS, "没写依据。把每个案例、数字、观点的出处列在章末「## 写作依据」下")
    else:
        labels = [lbl for lbl, _ in units]
        for it in bl:
            for m in re.finditer(r"(素材|样章)\s*0*(\d+)", it):
                if not any(l_.startswith(f"{m.group(1)} {m.group(2).zfill(2)}") for l_ in labels):
                    add("✗", BASIS, f"「{it[:30]}」里的{m.group(1)} {m.group(2)} 不存在")
        oral = sum("口述" in it for it in bl)
        if oral:
            add("确认", BASIS, f"{oral} 条依据是本人口述，请本人核对有没有记错")

    base = zm.read_baseline(bk.style_md)
    me = zm.measure(body)
    info["风格对比"] = (base, me)
    if base:
        items += style_items(body, me, base)
    return items, info


ORDER = {"✗": 0, "待": 1, "⚠": 2, "确认": 3}
NAMES = {"✗": "✗ 必须改", "待": "待 本人补", "⚠": "⚠ 建议改", "确认": "需人工确认"}


def verdict_of(items) -> str:
    x = sum(1 for i in items if i[0] == "✗")
    w = sum(1 for i in items if i[0] == "⚠")
    if x:
        return f"有 {x} 处必须改"
    if any(i[0] == "待" for i in items):
        return "还有【待填写】" + (f"，另有 {w} 处建议改" if w else "")
    return "可以交给本人看了" + (f"，另有 {w} 处建议改" if w else "")


def report_lines(items) -> list[str]:
    out = []
    for lv in ORDER:
        sub = [i for i in items if i[0] == lv]
        if sub:
            out += [f"## {NAMES[lv]}", ""] + [f"- {wh}：{msg}" for _, wh, msg in sub] + [""]
    return out


def run_check_one(bk: Book, e: Entry, quiet: bool = False) -> tuple[str, list]:
    f = bk.chapter_file(e)
    if not f:
        raise zm.UserError(f"{e.label}还没写（{CH_DIR}/ 里没有 {e.prefix}-*.md）")
    items, info = check_chapter(bk, e, f)
    items.sort(key=lambda i: ORDER[i[0]])
    v = verdict_of(items)
    tgt = f"，目标 {info['目标']} 字" if info["目标"] else ""
    out = [f"# 核对：{e.heading}", "", f"结论：**{v}**。", "", f"- 文件：{f.relative_to(bk.root)}；正文 {info['字数']} 字{tgt}", ""]
    out += report_lines(items)
    if info["数字核对"]:
        lines = [f"- {s}：{'、'.join(map(str, locs[:3]))}" for s, locs in info["数字核对"]]
        out += ["## 数字出处", ""] + list(dict.fromkeys(lines)) + [""]
    base, me = info["风格对比"]
    if base and me:
        out += ["## 和样章风格对比", "", "| 指标 | 这一章 | 样章 |", "|---|---|---|"]
        for k in ("句长中位数", "段长中位数", "感叹句占比", "问句占比", "每千字语气词", "每千字我", "每千字你"):
            fmt = (lambda val: f"{val:.0%}") if "占比" in k else str
            out.append(f"| {k} | {fmt(me[k])} | {fmt(base[k])} |")
        out.append("")
    out += ["程序只核对用语、数字出处、引文、照抄、术语、编号和字数，不证明观点对、案例真。事实以本人确认为准。"]
    (bk.root / REP_DIR).mkdir(exist_ok=True)
    rep = bk.report_file(e)
    rep.write_text("\n".join(out) + "\n", encoding="utf-8")
    if not quiet:
        print(f"{e.heading}：{v}。")
        for lv, wh, msg in items:
            print(f"  {NAMES[lv].split()[0]} {wh}：{msg}")
        print(f"正文 {info['字数']} 字{tgt}")
        print(f"核对报告：{rep}")
        if not any(i[0] == "✗" for i in items):
            s = bk.summary_file(e)
            print(f"下一步：写（或更新）{s.relative_to(bk.root)}，{SUMMARY_MAX} 字以内，然后交给本人看。")
    return v, items


# ---------------------------------------------------------------- check：全书

def copies_between(body: str, others: dict[str, str], n: int = 50) -> list[tuple[str, str]]:
    src = {k: zm.canon(v) for k, v in others.items()}
    hits, seen = [], set()
    for para in zm.paragraphs(body):
        c = zm.canon(para)
        i = 0
        while i + n <= len(c):
            lbl = next((k for k, s in src.items() if c[i:i + n] in s), None)
            if not lbl:
                i += 5
                continue
            if lbl not in seen:
                seen.add(lbl)
                hits.append((lbl, para[:30]))
            break
    return hits


def book_items(bk: Book) -> list[tuple[str, str, str]]:
    items = []
    add = lambda *it: items.append(it)  # noqa: E731
    chs = bk.written()
    files = sorted((bk.root / CH_DIR).glob("*.md"))
    known = {f for _, f in chs}
    for f in files:
        if f not in known:
            add("⚠", "大纲", f"{CH_DIR}/{f.name} 在大纲里没有对应的章（文件名开头的编号要和大纲一致），导出时不会收进去")
    for e in bk.entries:
        if not bk.chapter_file(e):
            add("✗", "缺章", f"{e.heading} 还没写")
    seen_keys = [e.key for e in bk.entries]
    for k in {k for k in seen_keys if seen_keys.count(k) > 1}:
        add("✗", "大纲", f"大纲里「{k}」出现了不止一次")
    nums = [e.num for e in bk.entries if e.num]
    if nums and nums != list(range(1, len(nums) + 1)):
        add("✗", "大纲", f"章号不连续或顺序不对：{'、'.join(map(str, nums))}")

    texts = {}
    for e, f in chs:
        t, body, _ = bm.split_chapter(read(f))
        texts[e.label] = body
        s = bk.summary_file(e)
        if not s.exists():
            add("⚠", "摘要", f"{e.label}没有摘要（{SUM_DIR}/{e.prefix}.md），后面写作和全书核对会接不上")
        elif s.stat().st_mtime < f.stat().st_mtime:
            add("⚠", "摘要", f"{e.label}改过，摘要还是旧的，请更新 {SUM_DIR}/{e.prefix}.md")
        elif zm.char_count(read(s)) > SUMMARY_MAX * 1.5:
            add("⚠", "摘要", f"{e.label}的摘要 {zm.char_count(read(s))} 字，太长了，压到 {SUMMARY_MAX} 字以内")

    for lbl, body in texts.items():
        others = {k: v for k, v in texts.items() if k != lbl}
        for other, para in copies_between(body, others):
            if list(texts).index(other) < list(texts).index(lbl):
                add("⚠", "章节重复", f"{lbl}有一段和{other}几乎一样（「{para}…」），保留一处，另一处写「见{other}」")

    order = list(texts)
    for t in bk.glossary:
        first = next((lbl for lbl, body in texts.items() if t.term in body), None)
        if not first:
            continue
        m = re.match(r"第\s*([0-9一二三四五六七八九十]+)\s*章|前言|附录\s*[A-Z0-9]?", re.sub(r"\s", "", t.first))
        want = (f"第{cn_int(m.group(1))}章" if m.group(1) else m.group(0)) if m else ""
        if want in order and order.index(first) < order.index(want):
            add("⚠", "术语", f"「{t.term}」在{first}就用了，术语表写首次出现在{want}。定义要挪到{first}，或改术语表")
        variants = {lbl: [w for w in t.avoid if term_hits(body, [Term(t.term, "", [w], "")])] for lbl, body in texts.items()}
        bad = {lbl: ws for lbl, ws in variants.items() if ws}
        if bad:
            add("⚠", "术语", f"「{t.term}」有的章写成了别的写法：" + "；".join(f"{lbl}「{'、'.join(ws)}」" for lbl, ws in bad.items()))

    caps_seen: dict[str, str] = {}
    for e, f in chs:
        body = texts[e.label]
        for ln in body.splitlines():
            s = ln.strip()
            m = bm._IMG.match(s)
            s = m.group(1) if m else s
            m = bm.is_caption(s)
            if m:
                k = f"{m.group(1)} {m.group(2)}-{m.group(3)}"
                if k in caps_seen and caps_seen[k] != e.label:
                    add("⚠", "图表编号", f"{k} 在{caps_seen[k]}和{e.label}都出现了")
                caps_seen[k] = e.label
    for e, f in chs:
        for m in FIG.finditer(texts[e.label]):
            k = f"{m.group(1)} {m.group(2)}-{m.group(3)}"
            if int(m.group(2)) != (e.num or -1) and k not in caps_seen:
                add("⚠", "图表编号", f"{e.label}提到「{m.group(0)}」，全书没有这个图注/表注")
    total = sum(zm.char_count(b) for b in texts.values())
    if bk.target and chs and len(chs) == len(bk.entries):
        if total < bk.target * 0.8 or total > bk.target * 1.3:
            add("⚠", "全书字数", f"{total} 字，book.md 目标 {bk.target} 字")
    return list(dict.fromkeys(i for i in items if i[2]))


def cmd_check(a) -> int:
    root = find_book(a.book)
    bk = Book(root)
    remember(root)
    if not a.all:
        if not a.chapter:
            raise zm.UserError("写要核对哪一章（如 check 3），或用 --all 核对全书")
        _, items = run_check_one(bk, bk.entry(a.chapter))
        return 2 if any(i[0] == "✗" for i in items) else 0

    per = []
    for e, f in bk.written():
        v, items = run_check_one(bk, e, quiet=True)
        per.append((e, v, items))
    items = book_items(bk)
    items.sort(key=lambda i: ORDER[i[0]])
    x_ch = sum(1 for _, _, it in per if any(i[0] == "✗" for i in it))
    todo = sum(sum(1 for i in it if i[0] == "待") for _, _, it in per)
    x = sum(1 for i in items if i[0] == "✗") + x_ch
    v = f"有 {x} 处必须改" if x else ("还有【待填写】" if todo else "可以导出了")
    total = sum(zm.char_count(bm.split_chapter(read(f))[1]) for _, f in bk.written())
    out = [f"# 全书核对：{bk.title}", "", f"结论：**{v}**。", "",
           f"- 已写 {len(per)} / {len(bk.entries)} 章，合计 {total} 字" + (f"，目标 {bk.target} 字" if bk.target else ""), "",
           "## 各章", "", "| 章 | 结论 |", "|---|---|"]
    out += [f"| {e.heading} | {cv}（详见 {REP_DIR}/{e.prefix}.md） |" for e, cv, _ in per] + [""]
    out += report_lines(items)
    out += ["程序只核对格式、出处、术语和编号，不证明内容对。交稿前请本人通读一遍。"]
    rep = root / REP_DIR / "全书.md"
    rep.write_text("\n".join(out) + "\n", encoding="utf-8")
    print(f"全书核对：{v}。")
    for e, cv, _ in per:
        print(f"  {e.heading}：{cv}")
    for lv, wh, msg in items:
        print(f"  {NAMES[lv].split()[0]} {wh}：{msg}")
    print(f"合计 {total} 字。报告：{rep}")
    return 2 if x else 0


# ---------------------------------------------------------------- export

def cmd_export(a) -> int:
    import book_export as bx
    root = find_book(a.book)
    bk = Book(root)
    remember(root)
    fmts = [x.strip().lower() for x in re.split(r"[,，\s]+", a.format) if x.strip()]
    bad = [x for x in fmts if x not in ("docx", "pdf", "epub")]
    if bad:
        raise zm.UserError(f"不认识的格式：{'、'.join(bad)}。可以写 docx、pdf、epub")
    chs = bk.written()
    if not chs:
        raise zm.UserError("还没有写好的章节")
    chapters = []
    for e, f in chs:
        title, body, basis = bm.split_chapter(read(f))
        chapters.append(bx.ChapterIn(e.heading if not title or "待填写" in title else title, body, basis, f.parent,
                                     e.label))
    meta = {"title": bk.title, "author": bk.meta("作者"), "subtitle": bk.meta("副标题"), "lang": "zh-CN"}
    cover = Path(a.cover).expanduser().resolve() if a.cover else None
    if cover and not cover.is_file():
        raise zm.UserError(f"找不到封面图：{a.cover}")
    out_dir = root / OUT_DIR
    out_dir.mkdir(exist_ok=True)
    name = zm.safe_name(bk.title, 40)
    results, errors = [], []
    for fmt in fmts:
        try:
            p = {"docx": bx.export_docx, "epub": bx.export_epub, "pdf": bx.export_pdf}[fmt](
                chapters, meta, out_dir / f"{name}.{fmt}", cover=cover, size=a.size)
            results.append(p)
        except zm.UserError as e:
            errors.append(f"{fmt}：{e}")
    basis = bx.basis_list(chapters, meta)
    (out_dir / "依据清单.md").write_text(basis, encoding="utf-8")
    ph = sum(len(zm.placeholders(c.body)) for c in chapters)
    missing = [e.heading for e in bk.entries if not bk.chapter_file(e)]
    print(f"书稿：{bk.title}，收进 {len(chapters)} 章")
    for p in results:
        print(f"  ✓ {p}")
    for msg in errors:
        print(f"  ✗ {msg}")
    print(f"  ✓ {out_dir / '依据清单.md'}（每章的写作依据，不进正文）")
    if missing:
        print("⚠ 还没写的章没有收进去：" + "；".join(missing))
    if ph:
        print(f"⚠ 正文里还有 {ph} 处【待填写】，Word 里标黄了，本人补上前不能交稿")
    return 1 if errors and not results else 0


# ---------------------------------------------------------------- cli

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="book_writer.py", description="非虚构书稿：建书稿、每章上下文、核对、导出")
    p.add_argument("--book", dest="book_top", help=argparse.SUPPRESS)  # 写在子命令前面也认
    sub = p.add_subparsers(dest="command", required=True)

    def book(s):
        s.add_argument("--book", help="书稿文件夹（默认当前文件夹或上次用过的）")

    s = sub.add_parser("doctor", help="检查运行环境和当前书稿")
    book(s)
    s = sub.add_parser("new", help="建书稿文件夹")
    s.add_argument("title", help="书名")
    s.add_argument("--type", help="/".join(TYPES))
    s.add_argument("--words", type=int, help="目标字数")
    s.add_argument("--source", nargs="+", help="素材文件或文件夹（md/txt/html/docx/pdf）")
    s.add_argument("--sample", nargs="+", help="本人写过的样章，用来算风格基线")
    s.add_argument("--dir", help="在哪个文件夹下建书稿，默认当前文件夹")
    s = sub.add_parser("add-source", help="追加素材")
    s.add_argument("files", nargs="+")
    book(s)
    s = sub.add_parser("status", help="进度")
    book(s)
    s = sub.add_parser("context", help="写某一章要读哪些文件")
    s.add_argument("chapter", help="章号，如 3、第3章、前言、后记、附录A")
    book(s)
    s = sub.add_parser("check", help="核对一章或全书")
    s.add_argument("chapter", nargs="?")
    s.add_argument("--all", action="store_true", help="全书核对")
    book(s)
    s = sub.add_parser("export", help="导出 docx / pdf / epub")
    s.add_argument("--format", default="docx,pdf,epub")
    s.add_argument("--cover", help="EPUB 封面图（jpg/png）")
    s.add_argument("--size", default="A4", help="纸张（PDF 和 Word）：A4（默认）、B5、A5、16开")
    book(s)
    return p


def main(argv: list[str] | None = None) -> int:
    setup_stdout()
    a = build_parser().parse_args(argv)
    if a.book_top and hasattr(a, "book") and not a.book:
        a.book = a.book_top
    fn = {"doctor": cmd_doctor, "new": cmd_new, "add-source": cmd_add_source, "status": cmd_status,
          "context": cmd_context, "check": cmd_check, "export": cmd_export}[a.command]
    try:
        return fn(a)
    except zm.UserError as e:
        print(f"错误：{e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
