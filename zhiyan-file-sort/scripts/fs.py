"""电脑文件分类整理·重命名·索引：扫一个文件夹，按类型 / 修改月份 / 项目关键词出整理方案，
确认后再移动或复制（默认只预览、不删任何文件、重名自动加 _2），另出文件索引和整理报告。
只动命令行指定的那个文件夹，不跟随符号链接，跳过隐藏和系统文件，不联网、不调用模型。

子命令：sample 造示例文件夹、scan 出方案、apply 按方案执行、check 校验输入、doctor 查环境。
"""
from __future__ import annotations

import argparse
import hashlib
import os
import platform
import re
import shutil
import sys
import time
from datetime import datetime
from pathlib import Path

import hk_route as hk

MB = 1024 ** 2
GB = 1024 ** 3
LONG_CHARS = 80            # 文件名超过这么多字就算超长
LONG_BYTES = 200           # 或者字节数超过这个
HASH_MAX = 512 * MB        # 太大的文件不做内容比对，只比大小
HASH_SECONDS = 20          # 内容比对最多花这么久

TYPE_RULES = [
    ("文档", {".doc", ".docx", ".pdf", ".txt", ".md", ".rtf", ".odt", ".pages", ".wps",
             ".epub", ".mobi", ".azw3", ".tex", ".ofd"}),
    ("表格", {".xls", ".xlsx", ".xlsm", ".csv", ".tsv", ".numbers", ".ods", ".et"}),
    ("演示", {".ppt", ".pptx", ".pps", ".ppsx", ".key", ".odp", ".dps"}),
    ("图片", {".jpg", ".jpeg", ".png", ".gif", ".bmp", ".webp", ".heic", ".heif", ".tif", ".tiff",
             ".svg", ".ico", ".raw", ".cr2", ".nef", ".arw", ".dng", ".psd", ".ai", ".eps"}),
    ("音视频", {".mp3", ".wav", ".flac", ".aac", ".m4a", ".ogg", ".wma", ".ape", ".amr",
               ".mp4", ".mov", ".avi", ".mkv", ".wmv", ".flv", ".webm", ".m4v", ".mts", ".rmvb", ".3gp"}),
    ("压缩包", {".zip", ".rar", ".7z", ".tar", ".gz", ".bz2", ".xz", ".tgz", ".iso", ".dmg", ".cab"}),
    ("代码", {".py", ".js", ".ts", ".jsx", ".tsx", ".java", ".c", ".cpp", ".h", ".hpp", ".cs",
             ".go", ".rs", ".php", ".rb", ".sh", ".bat", ".ps1", ".sql", ".html", ".css",
             ".json", ".xml", ".yml", ".yaml", ".ipynb", ".swift", ".kt"}),
]
EXT_TYPE = {e: t for t, exts in TYPE_RULES for e in exts}
TYPE_ORDER = [t for t, _ in TYPE_RULES] + ["其他"]
TYPE_FOLDER = {t: t for t in TYPE_ORDER}          # 类型 → 目标文件夹名
SYSTEM_NAMES = {"thumbs.db", "ehthumbs.db", "desktop.ini", "$recycle.bin", ".ds_store",
                ".localized", "icon\r", "icon"}
SYSTEM_PREFIX = ("~$", "._")


# ---------- 小工具 ----------
def human(n):
    if n >= GB:
        return f"{n / GB:.1f} GB"
    if n >= MB:
        return f"{n / MB:.0f} MB" if n >= 10 * MB else f"{n / MB:.1f} MB"
    if n >= 1024:
        return f"{n / 1024:.0f} KB" if n >= 10 * 1024 else f"{n / 1024:.1f} KB"
    return f"{n} B"


def when(t):
    return datetime.fromtimestamp(t).strftime("%Y-%m-%d %H:%M")


def inside(p, q):
    """p 是不是在 q 里面（相等也算）"""
    try:
        Path(p).resolve().relative_to(Path(q).resolve())
        return True
    except (ValueError, OSError):
        return False


def key(p):
    return os.path.normcase(os.path.abspath(str(p)))


def rel(p, root):
    try:
        return str(Path(p).relative_to(root))
    except ValueError:
        return str(p)


def hidden(name):
    return name.startswith(".")


def system(name):
    low = name.lower()
    return low in SYSTEM_NAMES or name.startswith(SYSTEM_PREFIX)


def type_of(p):
    ext = Path(p).suffix.lower()
    return EXT_TYPE.get(ext, "其他")


def long_name(name):
    """文件名太长没有：返回 (是不是太长, 说明)"""
    if len(name) > LONG_CHARS:
        return True, f"{len(name)} 个字，超过 {LONG_CHARS} 字"
    if len(name.encode("utf-8")) > LONG_BYTES:
        return True, f"{len(name.encode('utf-8'))} 字节，超过 {LONG_BYTES} 字节"
    return False, ""


def sha1_file(p):
    h = hashlib.sha1()
    try:
        with open(p, "rb") as f:
            for chunk in iter(lambda: f.read(1 << 20), b""):
                h.update(chunk)
    except OSError:
        return None
    return h.hexdigest()


# ---------- 遍历 ----------
class Tree:
    """只读遍历：跳过隐藏、系统文件、符号链接；记下空文件夹和没权限的地方"""

    def __init__(self, root, seconds=120):
        self.root = Path(root)
        self.deadline = time.time() + seconds
        self.timeout = False
        self.denied = []
        self.links = 0
        self.hidden = 0
        self.dirs = 0
        self.empty_dirs = []
        self.files = []

    def scan(self):
        stack = [self.root]
        while stack:
            d = stack.pop()
            try:
                with os.scandir(d) as it:
                    entries = list(it)
            except OSError:
                self.denied.append(d)
                continue
            kept = 0
            for e in entries:
                if time.time() > self.deadline:
                    self.timeout = True
                    self.files.sort(key=lambda x: str(x[0]))
                    return self
                try:
                    if e.is_symlink():
                        self.links += 1
                        continue
                    if hidden(e.name) or system(e.name):
                        self.hidden += 1
                        continue
                    if e.is_dir(follow_symlinks=False):
                        self.dirs += 1
                        stack.append(Path(e.path))
                        kept += 1
                    elif e.is_file(follow_symlinks=False):
                        self.files.append((Path(e.path), e.stat(follow_symlinks=False)))
                        kept += 1
                    else:
                        self.hidden += 1
                except OSError:
                    self.denied.append(Path(e.path))
            if kept == 0 and d != self.root and len(self.empty_dirs) < 200:
                self.empty_dirs.append(d)
        self.files.sort(key=lambda x: str(x[0]))
        return self


def snapshot(root, seconds=120):
    tree = Tree(root, seconds).scan()
    items = [{"path": p, "rel": rel(p, root), "name": p.name, "size": s.st_size,
              "mtime": s.st_mtime, "type": type_of(p), "folder": "", "dest": p,
              "action": "", "reason": "", "conflict": "", "want": p.name} for p, s in tree.files]
    by_type, by_month = {}, {}
    for it in items:
        a = by_type.setdefault(it["type"], [0, 0])
        a[0] += 1
        a[1] += it["size"]
        ym = datetime.fromtimestamp(it["mtime"]).strftime("%Y-%m")
        b = by_month.setdefault(ym, [0, 0])
        b[0] += 1
        b[1] += it["size"]
    return {"root": Path(root), "tree": tree, "items": items, "n": len(items),
            "bytes": sum(i["size"] for i in items), "by_type": by_type, "by_month": by_month,
            "dirs": tree.dirs, "loose": sum(1 for i in items if i["path"].parent == Path(root))}


# ---------- 出方案 ----------
def parse_keywords(s):
    if not s:
        return []
    rules = []
    for part in re.split(r"[,;，；]", s):
        part = part.strip()
        if not part:
            continue
        if "=" not in part:
            raise hk.UserError(
                f"--keywords 要写成 关键词=文件夹，用逗号隔开（比如 合同=合同,发票=票据），这条看不懂：{part}")
        k, v = (x.strip() for x in part.split("=", 1))
        if not k or not v:
            raise hk.UserError(f"--keywords 里有空的：{part}")
        if any(c in v for c in "/\\:") or v in (".", ".."):
            raise hk.UserError(f"文件夹名不能带路径分隔符：{v}")
        rules.append((k, v))
    return rules


def prefix_of(name):
    stem = Path(name).stem
    return re.split(r"[_\-\s·.（）()\[\]]+", stem)[0].strip() or stem


def folder_for(it, mode, kw_rules, auto):
    if mode == "type":
        ext = it["path"].suffix.lower() or "无扩展名"
        return TYPE_FOLDER[it["type"]], f"按类型：{it['type']}（{ext}）"
    if mode == "date":
        ym = datetime.fromtimestamp(it["mtime"]).strftime("%Y-%m")
        return ym, f"按修改月份：{ym}"
    name = it["name"].casefold()
    for kw, fol in kw_rules:
        if kw.casefold() in name:
            return fol, f"按项目关键词「{kw}」"
    if kw_rules:
        return "其他", "没对上项目关键词，放「其他」"
    pre = prefix_of(it["name"])
    if auto.get(pre, 0) >= 2:
        return pre, f"按文件名前缀「{pre}」"
    return "其他", "文件名没有共同前缀，放「其他」"


def free(base, taken):
    """目标路径被占了就加 _2、_3；返回 (路径, 冲突说明)"""
    if key(base) not in taken and not os.path.lexists(str(base)):
        return base, "无"
    p, i = base, 2
    while key(p) in taken or os.path.lexists(str(p)):
        p = base.with_name(f"{base.stem}_{i}{base.suffix}")
        i += 1
    return p, f"重名，自动加序号改成 {p.name}"


def new_name(it, prefix, date_prefix):
    """落在新文件夹里的文件名：可加统一前缀、可加日期前缀"""
    name = it["name"]
    if date_prefix:
        name = datetime.fromtimestamp(it["mtime"]).strftime("%Y%m%d_") + name
    if prefix:
        name = prefix + name
    return name


def make_plan(root, items, mode, kw_rules, prefix="", date_prefix=False):
    auto = {}
    if mode == "project" and not kw_rules:
        for it in items:
            pre = prefix_of(it["name"])
            auto[pre] = auto.get(pre, 0) + 1
    taken = set()
    for it in items:
        folder, why = folder_for(it, mode, kw_rules, auto)
        it["folder"], it["reason"] = folder, why
        dest_dir = Path(root) / folder
        name = new_name(it, prefix, date_prefix)
        it["want"] = name
        base = dest_dir / name
        if name != it["name"]:
            it["reason"] += f"；重命名为 {name}"
        if it["path"].parent == dest_dir and name == it["name"]:
            it["action"], it["dest"], it["conflict"] = "跳过", it["path"], "已经在目标文件夹里"
            continue
        it["action"] = "移动"
        it["dest"], it["conflict"] = free(base, taken)
        taken.add(key(it["dest"]))
    return items


def name_dups(items):
    """整理后会撞名的文件（同一个目标文件夹 + 同名）"""
    g = {}
    for it in items:
        if it["action"] != "移动":
            continue
        g.setdefault((it["folder"], it["want"].casefold()), []).append(it)
    return [v for v in g.values() if len(v) > 1]


def content_dups(items, seconds=HASH_SECONDS):
    """内容一模一样的文件：先比大小，同大小再逐字节比 hash；0 字节的不算"""
    by_size = {}
    for it in items:
        if 0 < it["size"] <= HASH_MAX:
            by_size.setdefault(it["size"], []).append(it)
    groups, end = [], time.time() + seconds
    for size, fs in by_size.items():
        if len(fs) < 2:
            continue
        by_hash = {}
        for it in fs:
            if time.time() > end:
                groups.sort(key=lambda g: -g[0] * (len(g[1]) - 1))
                return groups
            h = sha1_file(it["path"])
            if h:
                by_hash.setdefault(h, []).append(it)
        groups += [(size, v) for v in by_hash.values() if len(v) > 1]
    groups.sort(key=lambda g: -g[0] * (len(g[1]) - 1))
    return groups


def simulate_after(root, items):
    """按方案推算整理后的情况（没真的动文件）"""
    root = Path(root)
    folders = set()
    loose = 0
    for it in items:
        dest = it["dest"] if it["action"] == "移动" else it["path"]
        folders.add(dest.parent)
        if dest.parent == root:
            loose += 1
    return {"folders": len(folders), "loose": loose,
            "dirs": len([f for f in folders if Path(f) != root]),
            "new_folders": len({it["folder"] for it in items if it["action"] == "移动"})}


def analyse(root, mode, kw_rules, big_mb, seconds, prefix="", date_prefix=False):
    snap = snapshot(root, seconds)
    make_plan(root, snap["items"], mode, kw_rules, prefix, date_prefix)
    snap["mode"] = mode
    snap["dups_name"] = name_dups(snap["items"])
    snap["dups_content"] = content_dups(snap["items"])
    snap["long"] = [(it, why) for it in snap["items"]
                    for bad, why in [long_name(it["name"])] if bad]
    snap["big"] = [it for it in snap["items"] if it["size"] >= big_mb * MB]
    snap["big_mb"] = big_mb
    snap["after"] = simulate_after(root, snap["items"])
    return snap


# ---------- 存 Excel ----------
def save_xlsx(path, sheets):
    try:
        from openpyxl import Workbook
    except ImportError:
        raise hk.UserError("没有 openpyxl，方案、索引、日志都存不了 Excel；先装 requirements.txt 里的包再跑")
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    wb.remove(wb.active)
    head_fill = PatternFill("solid", fgColor="DCE6F1")
    for title, head, rows in sheets:
        ws = wb.create_sheet(title[:31])
        ws.append(head)
        for c in ws[1]:
            c.font = Font(bold=True)
            c.fill = head_fill
        for r in rows:
            ws.append(list(r))
        for i, h in enumerate(head, 1):
            width = max([len(str(h))] + [len(str(r[i - 1])) for r in rows if len(r) >= i] + [4])
            ws.column_dimensions[ws.cell(1, i).column_letter].width = min(80, width * 1.5 + 2)
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(vertical="top", wrap_text=True)
        ws.freeze_panes = "A2"
    out = hk.new_path(path)
    wb.save(str(out))
    return out


# ---------- Word ----------
class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.2)
        sec.left_margin = sec.right_margin = Cm(2.4)

    def run(self, p, text, size=11, font="宋体", bold=False, color=None):
        from docx.oxml.ns import qn
        from docx.shared import Pt, RGBColor
        r = p.add_run("" if text is None else str(text))
        r.font.name = "Times New Roman"
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        r.font.size = Pt(size)
        r.bold = bold
        if color:
            r.font.color.rgb = RGBColor(*color)
        return r

    def p(self, text="", size=11, font="宋体", bold=False, center=False, before=0, after=2, color=None):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt
        q = self.d.add_paragraph()
        f = q.paragraph_format
        f.line_spacing = 1.4
        f.space_before, f.space_after = Pt(before), Pt(after)
        if center:
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            self.run(q, text, size, font, bold, color)
        return q

    def hint(self, text):
        return self.p(text, 9, color=(120, 120, 120))

    def h(self, text, size=13):
        q = self.p(text, size, "黑体", True, before=10, after=4)
        q.paragraph_format.keep_with_next = True
        return q

    def table(self, head, rows, widths, size=9.5):
        from docx.shared import Cm
        allr = ([head] if head else []) + rows
        t = self.d.add_table(rows=len(allr), cols=len(widths))
        t.style = "Table Grid"
        t.autofit = False
        for i, r in enumerate(allr):
            hd = bool(head) and i == 0
            for j, v in enumerate(r):
                c = t.cell(i, j)
                c.width = Cm(widths[j])
                c.paragraphs[0].text = ""
                self.run(c.paragraphs[0], v, size, "黑体" if hd else "宋体", hd)
        for j, w in enumerate(widths):
            t.columns[j].width = Cm(w)
        self.p(after=4)
        return t

    def save(self, out):
        self.d.save(str(out))


MODE_NAME = {"type": "按类型", "date": "按修改月份", "project": "按项目"}


def write_report(out, ctx):
    try:
        import docx  # noqa: F401
    except ImportError:
        raise hk.UserError("没有 python-docx，整理报告存不了 Word；先装 requirements.txt 里的包再跑")
    before, after = ctx["before"], ctx["after"]
    d = Doc()
    d.p("文件整理报告", 20, "黑体", True, center=True, after=2)
    d.p(f"{ctx['root']}　｜　{MODE_NAME[ctx['mode']]}　｜　{'已执行' if ctx['executed'] else '方案预览，未动文件'}",
        9.5, color=(110, 110, 110), center=True, after=10)

    moves = sum(1 for it in ctx["items"] if it["action"] == "移动")
    skipped = sum(1 for it in ctx["items"] if it["action"] == "跳过")
    d.h("一、概览")
    d.p(f"在 {ctx['root']} 里找到 {before['n']} 个文件（共 {human(before['bytes'])}），"
        f"按{MODE_NAME[ctx['mode']][1:]}整理：计划移动 {moves} 个，{skipped} 个已经在目标文件夹里。")
    if ctx["executed"]:
        d.p(f"实际执行：成功 {ctx['ok']} 个，失败 {ctx['fail']} 个，用时 {ctx['elapsed']:.1f} 秒；"
            f"整理后这个文件夹里还有 {after['n']} 个文件，直接放在根目录的从 {before['loose']} 个变成 "
            f"{after['loose']} 个。")
    else:
        d.p(f"这是执行前的预览：整理后根目录只剩 {ctx['after']['loose']} 个文件，"
            f"多出 {ctx['after']['new_folders']} 个分类文件夹。确认没问题再加 --yes 执行。")

    d.h("二、整理前后统计")
    rows = [
        ["文件数", before["n"], after["n"]],
        ["子文件夹数", before["dirs"], after["dirs"]],
        ["直接放在根目录的文件", before["loose"], after["loose"]],
        ["占用空间", human(before["bytes"]), human(after["bytes"])],
    ]
    d.table(["指标", "整理前", "整理后"], rows, [6.0, 5.1, 5.1])
    if not ctx["executed"]:
        d.hint("整理后一列是按方案推算的，还没真的移动。")

    d.h("三、按类型分布")
    trows = []
    for t in TYPE_ORDER:
        if t in before["by_type"]:
            n, b = before["by_type"][t]
            trows.append([t, n, human(b), f"{n / before['n'] * 100:.0f}%" if before["n"] else "—"])
    d.table(["类型", "文件数", "大小", "占比"], trows, [4.2, 3.0, 4.5, 4.5])

    d.h("四、按年份分布（按修改时间）")
    mrows = [[ym, n, human(b)] for ym, (n, b) in sorted(before["by_month"].items(), reverse=True)]
    d.table(["年月", "文件数", "大小"], mrows, [5.4, 5.4, 5.4])
    d.hint("月份取文件的修改时间；按日期整理时就是按这一栏分文件夹。")

    d.h("五、重复文件清单")
    d.p("5.1 同名的文件", 11, "黑体", True, before=4)
    if ctx["dups_name"]:
        nrows = []
        for g in ctx["dups_name"]:
            nrows.append([g[0]["name"], len(g), "\n".join(it["rel"] for it in g)])
        d.table(["文件名", "份数", "位置"], nrows, [5.4, 2.0, 8.8])
        d.hint("这些文件整理后会同名放进同一个文件夹，执行时自动加 _2、_3，不会覆盖。")
    else:
        d.p("没有整理后会撞名的文件。")
    d.p("5.2 内容相同的文件（逐字节比对）", 11, "黑体", True, before=6)
    if ctx["dups_content"]:
        crows = []
        for i, (size, fs) in enumerate(ctx["dups_content"], 1):
            crows.append([i, len(fs), human(size), "\n".join(it["rel"] for it in fs)])
        d.table(["组", "份数", "每份大小", "位置"], crows, [1.8, 1.8, 3.2, 9.4])
        d.hint("内容一模一样，留一份就够；本技能不会自动删，要删请你手动确认。")
    else:
        d.p("没有内容完全相同的文件（只比了 " + human(HASH_MAX) + " 以内的文件）。")

    d.h("六、需要留意")
    tree = before["tree"]
    d.p("6.1 超长文件名", 11, "黑体", True, before=4)
    if ctx["long"]:
        for it, why in ctx["long"][:30]:
            d.p(f"· {it['rel']}（{why}）")
        d.hint("太长的名字在 Windows 上容易被截断或复制失败，建议先改短一点。")
    else:
        d.p("没有超过 80 个字的文件名。")
    d.p(f"6.2 大文件（{ctx['big_mb']:g} MB 以上）", 11, "黑体", True, before=6)
    if ctx["big"]:
        for it in ctx["big"][:30]:
            d.p(f"· {it['rel']}　{human(it['size'])}")
        d.hint("移动大文件会比较慢；跨盘移动前先确认目标盘空间够。")
    else:
        d.p("没有。")
    d.p("6.3 空文件夹", 11, "黑体", True, before=6)
    if tree.empty_dirs:
        for p in tree.empty_dirs[:30]:
            d.p("· " + rel(p, ctx["root"]))
        d.hint("本技能不删文件夹，整理完这些空文件夹你自己看一眼要不要删。")
    else:
        d.p("没有空文件夹。")
    if tree.denied:
        d.p("6.4 没权限看的地方", 11, "黑体", True, before=6)
        for p in tree.denied[:20]:
            d.p("· " + rel(p, ctx["root"]))
        d.hint("这些地方的文件没算进来；要整理它们，先给文件夹读写权限。")

    d.h("七、整理记录和怎么撤回")
    if ctx["executed"]:
        d.p(f"· 每一条移动都记在 {ctx['log'].name}：原路径、新路径、结果、失败原因。")
        d.p("· 要撤回：打开日志，按新路径找到文件，移回原路径即可；本技能没有删任何文件。")
        if ctx["fail"]:
            d.p(f"· 有 {ctx['fail']} 个失败，原因逐条写在日志里；权限、文件被占用最常见，处理完再跑一次。")
    else:
        d.p("· 还没执行，没有产生任何改动。执行后会出一份整理日志.xlsx，按它一条条能撤回。")

    d.h("八、说明")
    d.p("· 只动命令行指定的这个文件夹；不动隐藏文件、系统文件，不跟随符号链接。")
    d.p("· 默认移动（move），加 --copy 才是复制；重名自动加 _2，不覆盖、不删除。")
    d.p("· 不联网、不调用模型，文件名和内容都不出本机。")
    d.hint("整理方案仅供参考；正式执行前建议先看一遍方案表，尤其是「冲突处理」那一列。")
    out = hk.new_path(out)
    d.save(str(out))
    return out


# ---------- 命令 ----------
def target_dir(a):
    p = Path(getattr(a, "dir", "") or "").expanduser()
    if not p.exists():
        raise hk.UserError(f"找不到文件夹：{a.dir}")
    if not p.is_dir():
        raise hk.UserError(f"{p} 是个文件，不是文件夹；要整理它，请传它所在的文件夹：{p.parent}")
    root = p.resolve()
    home = Path.home().resolve()
    if inside(home, root):
        raise hk.UserError("不整理用户主目录或整个磁盘，只整理你明确指定的文件夹；"
                           "比如先建一个待整理文件夹，再把文件放进去")
    try:
        os.scandir(root).close()
    except OSError:
        raise hk.UserError(f"没有权限看这个文件夹：{root}；换个有权限的，或在系统设置里给它授权")
    return root


def out_dir(a, root):
    base = Path(getattr(a, "out", None) or "").expanduser() if getattr(a, "out", None) else Path.cwd()
    base = base.resolve()
    if inside(base, root):
        raise hk.UserError("输出文件夹不能放在要整理的文件夹里面，换个地方（默认存到当前文件夹）")
    if base.exists() and not base.is_dir():
        raise hk.UserError(f"输出位置是个文件，不是文件夹：{base}")
    base.mkdir(parents=True, exist_ok=True)
    return base


def print_plan(root, data, top):
    items = data["items"]
    moves = [it for it in items if it["action"] == "移动"]
    skipped = len(items) - len(moves)
    print(f"找到 {data['n']} 个文件（共 {human(data['bytes'])}），按{MODE_NAME[data['mode']][1:]}整理："
          f"要移动 {len(moves)} 个" + (f"，{skipped} 个已经在目标文件夹里" if skipped else ""))
    folders = {}
    for it in moves:
        folders.setdefault(it["folder"], []).append(it)
    if folders:
        print("\n分到这些文件夹：")
        for name in sorted(folders):
            fs = folders[name]
            print(f"  {name + '/':<12} {len(fs):>3} 个　{human(sum(x['size'] for x in fs))}")
    if moves:
        print("\n前几条（原文件 → 整理后）：")
        for it in moves[:top]:
            mark = "" if it["conflict"] == "无" else f"　⚠ {it['conflict']}"
            print(f"  {it['rel']} → {rel(it['dest'], root)}{mark}")
        if len(moves) > top:
            print(f"  ……还有 {len(moves) - top} 条，见整理方案.xlsx")


def print_problems(data):
    tree = data["tree"]
    dups = data["dups_name"]
    if dups:
        for g in dups[:3]:
            print(f"  ⚠ {len(g)} 个文件同名：{g[0]['name']}（执行时自动加 _2）")
        if len(dups) > 3:
            print(f"  ⚠ 另有 {len(dups) - 3} 组同名文件")
    if data["long"]:
        print(f"  ⚠ {len(data['long'])} 个文件名超过 {LONG_CHARS} 字，建议先改短")
    if data["big"]:
        print(f"  ⚠ {len(data['big'])} 个文件大于 {data['big_mb']:g} MB，移动会比较慢")
    if tree.empty_dirs:
        print(f"  · {len(tree.empty_dirs)} 个空文件夹（不删，只是列出来）")
    if tree.denied:
        print(f"  ✘ {len(tree.denied)} 个文件夹没权限看，跳过了")
    if tree.links:
        print(f"  · 跳过 {tree.links} 个符号链接（不跟进去）")
    if tree.hidden:
        print(f"  · 跳过 {tree.hidden} 个隐藏 / 系统文件")
    if tree.timeout:
        print("  △ 到时间上限了，没扫完；要扫全加 --time 600")


def cmd_scan(a):
    root = target_dir(a)
    kw = parse_keywords(a.keywords)
    out = out_dir(a, root)
    data = analyse(root, a.by, kw, a.big_mb, a.time, a.prefix, a.date_prefix)
    print(f"目录：{root}")
    if not data["items"]:
        print("这个目录没有需要整理的文件。")
        return 0
    moves = [it for it in data["items"] if it["action"] == "移动"]
    if not moves:
        print("这个目录没有需要整理的文件（文件都已经在对应的文件夹里）。")
        return 0
    print_plan(root, data, a.top)
    print("\n检查：")
    print_problems(data)

    rows = [(str(it["path"]), str(it["dest"]), it["action"], it["reason"], it["conflict"])
            for it in data["items"]]
    f1 = save_xlsx(out / "整理方案.xlsx", [("整理方案", ["原路径", "新路径", "动作", "原因", "冲突处理"], rows)])
    irows = [(it["name"], str(it["path"]), round(it["size"] / 1024, 1), when(it["mtime"]), it["type"])
             for it in data["items"]]
    f2 = save_xlsx(out / "文件索引.xlsx",
                   [("文件索引", ["名称", "路径", "大小(KB)", "修改时间", "类型"], irows)])
    ctx = {"root": root, "mode": a.by, "items": data["items"], "before": data,
           "after": {"n": data["n"], "dirs": data["after"]["dirs"], "loose": data["after"]["loose"],
                     "new_folders": data["after"]["new_folders"], "bytes": data["bytes"]},
           "executed": False, "ok": 0, "fail": 0, "elapsed": 0, "log": None,
           "dups_name": data["dups_name"], "dups_content": data["dups_content"],
           "long": data["long"], "big": data["big"], "big_mb": a.big_mb}
    f3 = write_report(out / "整理报告.docx", ctx)
    print(f"\n整理方案：{f1}\n文件索引：{f2}\n整理报告：{f3}")
    print("\n这只是方案，没有动任何文件。确认后执行：")
    print(f"  python3 fs.py apply \"{root}\" --by {a.by}" + (f" --keywords \"{a.keywords}\"" if a.keywords else "")
          + " --yes")
    return 0


def moves_from_plan(root, plan):
    from openpyxl import load_workbook
    wb = load_workbook(str(plan), read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()
    if not rows:
        raise hk.UserError("方案表是空的")
    head = [str(x or "").strip() for x in rows[0]]
    idx = {h: i for i, h in enumerate(head)}
    miss = [h for h in ("原路径", "新路径", "动作") if h not in idx]
    if miss:
        raise hk.UserError(f"方案表缺列：{'、'.join(miss)}；请用本技能出的整理方案.xlsx")
    out = []
    for r in rows[1:]:
        if not r or len(r) <= max(idx.values()):
            continue
        act = str(r[idx["动作"]] or "").strip()
        src = str(r[idx["原路径"]] or "").strip()
        dst = str(r[idx["新路径"]] or "").strip()
        if act != "移动" or not src or not dst:
            continue
        note = str(r[idx["冲突处理"]] or "").strip() if "冲突处理" in idx else ""
        out.append({"src": Path(src), "dest": Path(dst), "note": "" if note == "无" else note})
    return out


def open_log(path):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "整理日志"
    ws.append(["序号", "时间", "动作", "原路径", "新路径", "结果", "说明"])
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
    for i, w in enumerate((6, 18, 8, 48, 48, 8, 30), 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = w
    ws.freeze_panes = "A2"
    out = hk.new_path(path)
    wb.save(str(out))
    return out, wb, ws


def cmd_apply(a):
    root = target_dir(a)
    kw = parse_keywords(a.keywords)
    out = out_dir(a, root)
    data = analyse(root, a.by, kw, a.big_mb, a.time, a.prefix, a.date_prefix)
    if not data["items"]:
        print("这个目录没有需要整理的文件。")
        return 0

    if a.plan:
        plan = hk.need_file(a.plan, ".xlsx")
        moves = moves_from_plan(root, plan)
        why = f"按方案表 {plan.name}"
    else:
        moves = [{"src": it["path"], "dest": it["dest"],
                  "note": "" if it["conflict"] in ("", "无") else it["conflict"]}
                 for it in data["items"] if it["action"] == "移动"]
        why = f"按{MODE_NAME[a.by][1:]}"
    if not moves:
        print("这个目录没有需要整理的文件（方案里没有要移动的文件）。")
        return 0
    for m in moves:
        if not inside(m["src"], root) or not inside(m["dest"], root):
            m["note"] = ((m.get("note") or "") + "；" if m.get("note") else "") + "不在这个文件夹里，执行时会跳过"

    print(f"目录：{root}\n{why}：要处理 {len(moves)} 个文件，"
          f"{'复制' if a.copy else '移动'}，重名自动加 _2，不删任何文件。")
    for m in moves[:a.top]:
        mark = "" if not m.get("note") else f"　⚠ {m['note']}"
        print(f"  {rel(m['src'], root)} → {rel(m['dest'], root)}{mark}")
    if len(moves) > a.top:
        print(f"  ……还有 {len(moves) - a.top} 条")

    if not a.yes:
        print("\n以上只是预览，没有动任何文件。确认后加 --yes 执行：")
        print(f"  python3 fs.py apply \"{root}\" --by {a.by}" + (" --copy" if a.copy else "") + " --yes")
        return 0

    log_path, wb, ws = open_log(out / "整理日志.xlsx")
    print(f"\n开始{'复制' if a.copy else '移动'}（日志先建好：{log_path.name}）……")
    ok = fail = 0
    t0 = time.time()
    act = "复制" if a.copy else "移动"
    for i, m in enumerate(moves, 1):
        src, dst0 = Path(m["src"]), Path(m["dest"])
        note = m.get("note") or ""
        try:
            if not inside(src, root):
                raise OSError("原文件不在这个文件夹里，为了安全跳过")
            if not src.exists():
                raise OSError("原文件已经不在了")
            if not src.is_file():
                raise OSError("不是文件")
            if not inside(dst0, root):
                raise OSError("目标路径不在这个文件夹里")
            dst = hk.new_path(dst0)
            if dst.name != dst0.name:
                note = (note + "；" if note else "") + f"执行时重名，实际用 {dst.name}"
            if a.copy:
                shutil.copy2(str(src), str(dst))
            else:
                shutil.move(str(src), str(dst))
            ok += 1
            ws.append([i, when(time.time()), act, str(src), str(dst), "成功", note])
            print(f"  ✔ {rel(src, root)} → {rel(dst, root)}")
        except (OSError, shutil.Error) as e:
            fail += 1
            msg = f"{type(e).__name__}：{e}"
            ws.append([i, when(time.time()), act, str(src), str(dst0), "失败", msg])
            print(f"  ✘ {rel(src, root)}：{msg}")
        if i % 20 == 0:
            wb.save(str(log_path))
    wb.save(str(log_path))
    elapsed = time.time() - t0

    after = snapshot(root, a.time)
    print(f"\n完成：成功 {ok}，失败 {fail}，用时 {elapsed:.1f} 秒。")
    print(f"  日志：{log_path}")
    if fail:
        print("  失败的都记在日志里（权限、文件被占用最常见），处理完可以再跑一次。")

    ctx = {"root": root, "mode": a.by, "items": data["items"], "before": data,
           "after": {"n": after["n"], "dirs": after["dirs"], "loose": after["loose"],
                     "new_folders": 0, "bytes": after["bytes"]},
           "executed": True, "ok": ok, "fail": fail, "elapsed": elapsed, "log": log_path,
           "dups_name": data["dups_name"], "dups_content": data["dups_content"],
           "long": data["long"], "big": data["big"], "big_mb": a.big_mb}
    f = write_report(out / "整理报告.docx", ctx)
    print(f"  报告：{f}")
    if data["tree"].empty_dirs:
        print(f"  有 {len(data['tree'].empty_dirs)} 个文件夹整理后空出来了，本技能不删，你自己看一眼。")
    return 0


def cmd_check(a):
    root = target_dir(a)
    kw = parse_keywords(a.keywords)
    data = analyse(root, a.by, kw, a.big_mb, a.time, a.prefix, a.date_prefix)
    tree = data["tree"]
    print(f"目录：{root}")
    print("能读：可以")
    if not data["items"]:
        print("文件：0 个")
        print("\n结论：这个目录没有需要整理的文件。")
        return 0
    print(f"文件：{data['n']} 个（共 {human(data['bytes'])}），子文件夹 {tree.dirs} 个")
    print(f"跳过：隐藏 / 系统 {tree.hidden} 个，符号链接 {tree.links} 个"
          + (f"，没权限 {len(tree.denied)} 处" if tree.denied else ""))
    issues = []
    for p in tree.denied[:5]:
        issues.append(f"✘ 没权限看：{rel(p, root)}（整理时会跳过，先给它读写权限）")
    for g in data["dups_name"][:5]:
        issues.append(f"⚠ {len(g)} 个同名文件：{g[0]['name']}（整理后同在一个文件夹，会自动加 _2）")
    for it, why in data["long"][:5]:
        issues.append(f"⚠ 文件名太长：{it['rel']}（{why}）")
    if data["big"]:
        issues.append(f"⚠ {len(data['big'])} 个文件大于 {a.big_mb:g} MB，移动会慢")
    if tree.empty_dirs:
        issues.append(f"· {len(tree.empty_dirs)} 个空文件夹："
                      + "、".join(rel(p, root) for p in tree.empty_dirs[:5]))
    zero = sum(1 for it in data["items"] if it["size"] == 0)
    if zero:
        issues.append(f"· {zero} 个文件是 0 字节（空文件，整理时照样按名字归类）")
    if kw:
        issues.append(f"· 项目关键词 {len(kw)} 条：" + "、".join(f"{k}={v}" for k, v in kw))
    if tree.timeout:
        issues.append("△ 到时间上限了，没扫完；要扫全加 --time 600")
    print("\n检查结果：")
    for s in issues:
        print("  " + s)
    if not issues:
        print("  没有发现问题")
    hard = bool(tree.denied)
    print("\n结论：" + ("有不能读的地方，整理会跳过它们；处理完再继续。" if hard
                      else "可以整理。先 scan 出方案看看，确认后再 apply --yes。"))
    return 0


def cmd_sample(a):
    base = Path(a.out or ".").expanduser() / "demo"
    if base.exists():
        raise hk.UserError(f"{base} 已经存在，换个地方（--out 文件夹）或先把它删掉")
    files = [
        ("项目方案.docx", 12), ("合同.pdf", 12), ("旧资料/合同.pdf", 240), ("会议纪要.txt", 45),
        ("报价单.xlsx", 45), ("数据汇总.csv", 75), ("汇报.pptx", 100), ("产品介绍.key", 100),
        ("封面.png", 130), ("现场照片.jpg", 130), ("扫描件.jpeg", 160), ("图标.svg", 160),
        ("宣传视频.mp4", 200), ("录音.m4a", 230), ("背景音乐.mp3", 260), ("资料包.zip", 300),
        ("备份.tar.gz", 310), ("安装包.rar", 330), ("脚本.py", 20), ("未命名文件", 5),
    ]
    now = time.time()
    for name, days in files:
        f = base / name
        f.parent.mkdir(parents=True, exist_ok=True)
        f.write_bytes(b"")                       # 空文件，只用来试命令
        t = now - days * 86400
        os.utime(f, (t, t))
    (base / "待整理归档").mkdir(parents=True, exist_ok=True)
    print(f"示例文件夹：{base}")
    print(f"{len(files)} 个空文件（文档 / 表格 / 演示 / 图片 / 音视频 / 压缩包 / 代码都有，"
          "另有一个重名的 合同.pdf 和一个空文件夹）。")
    print("\n先预览（不动文件）：")
    print("  python3 fs.py scan demo --by type")
    print("真执行（移动）：")
    print("  python3 fs.py apply demo --by type --yes")
    print("按月份：")
    print("  python3 fs.py scan demo --by date")
    print("按项目关键词：")
    print("  python3 fs.py scan demo --by project --keywords \"合同=合同,照片=照片\"")
    print(f"\n试完把 {base} 整个删掉就行。")
    return 0


def doctor():
    print(f"Python {platform.python_version()}，{platform.system()} {platform.release()}")
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}（方案、索引、日志存 Excel）")
    except ImportError:
        print("× 没有 openpyxl：方案、索引、日志都存不了 Excel；先装 requirements.txt 里的包")
    try:
        import docx  # noqa: F401
        print("python-docx：有（整理报告存 Word）")
    except ImportError:
        print("× 没有 python-docx：整理报告存不了 Word；先装 requirements.txt 里的包")
    print(f"当前文件夹：{Path.cwd()}")
    print("这个技能只整理命令行指定的那个文件夹，不联网、不调用模型、不用 Key。")
    print("结论：可以用。")
    return 0


# ---------- 入口 ----------
def add_common(c, with_by=True):
    if with_by:
        c.add_argument("--by", choices=["type", "date", "project"], default="type",
                       help="按什么整理：type 类型（默认）、date 修改月份、project 文件名关键词")
        c.add_argument("--keywords", help="按项目整理时的关键词，写成 关键词=文件夹，逗号隔开")
    c.add_argument("--prefix", help="统一加文件名前缀（批量重命名用，比如 2025合同_）")
    c.add_argument("--date-prefix", action="store_true", help="文件名前加修改日期（20250315_原名）")
    c.add_argument("--big-mb", type=float, default=200, help="多大算大文件（MB，默认 200）")
    c.add_argument("--time", type=int, default=120, help="最多扫几秒（默认 120）")


def main(argv=None):
    p = argparse.ArgumentParser(prog="fs.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)

    c = s.add_parser("scan", help="扫目录出整理方案（只读，不动文件）")
    c.add_argument("dir", help="要整理的文件夹")
    add_common(c)
    c.add_argument("--out", help="方案、索引、报告存哪（默认当前文件夹）")
    c.add_argument("--top", type=int, default=30, help="屏幕上最多列几条（默认 30）")

    c = s.add_parser("apply", help="按方案移动或复制（不加 --yes 只预览）")
    c.add_argument("dir", help="要整理的文件夹")
    add_common(c)
    c.add_argument("--plan", help="读 scan 出的整理方案.xlsx（不给就按 --by 重新算）")
    c.add_argument("--copy", action="store_true", help="复制而不是移动（原文件留在原处）")
    c.add_argument("--yes", action="store_true", help="确认执行（不加就只打印预览）")
    c.add_argument("--out", help="日志和报告存哪（默认当前文件夹）")
    c.add_argument("--top", type=int, default=20, help="屏幕上最多列几条（默认 20）")

    c = s.add_parser("check", help="校验输入：能不能整理、有哪些要注意的")
    c.add_argument("dir", help="要整理的文件夹")
    add_common(c)

    c = s.add_parser("sample", help="在当前文件夹造一个 demo 示例文件夹")
    c.add_argument("--out", help="造到哪个文件夹里（默认当前文件夹）")

    hk.cmd_doctor = doctor
    return hk.run(p, {"scan": cmd_scan, "apply": cmd_apply, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
