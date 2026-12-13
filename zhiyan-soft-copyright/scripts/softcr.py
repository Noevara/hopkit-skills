"""软件著作权申请材料：扫代码目录（语言、行数、第三方代码、密钥和个人信息），出源代码页（每页 50 行，
页眉软件名称和版本号、右上角页码，超过 60 页取前 30 页和后 30 页），出说明书提纲、把说明书 md 排成 Word，
列出申请表要填的源程序量等信息。不联网、不要 Key、免费。"""
from __future__ import annotations

import argparse
import datetime as dt
import os
import platform
import re
import sys
import unicodedata
from collections import Counter
from pathlib import Path

import hk_route as hk

LANG = {
    ".py": "Python", ".java": "Java", ".kt": "Kotlin", ".js": "JavaScript", ".jsx": "JavaScript", ".mjs": "JavaScript",
    ".ts": "TypeScript", ".tsx": "TypeScript", ".vue": "Vue", ".go": "Go", ".rs": "Rust", ".c": "C", ".h": "C",
    ".cpp": "C++", ".cc": "C++", ".hpp": "C++", ".cs": "C#", ".php": "PHP", ".rb": "Ruby", ".swift": "Swift",
    ".m": "Objective-C", ".dart": "Dart", ".scala": "Scala", ".lua": "Lua", ".sql": "SQL", ".sh": "Shell",
    ".html": "HTML", ".css": "CSS", ".scss": "CSS", ".less": "CSS", ".wxml": "小程序", ".wxss": "小程序",
    ".r": "R", ".jl": "Julia", ".ets": "ArkTS", ".svelte": "Svelte", ".xml": "XML",
}
SKIP_DIR = {".git", ".svn", ".hg", "node_modules", "vendor", "third_party", "thirdparty", "3rdparty", "dist", "build",
            "out", "target", "bin", "obj", ".venv", "venv", "env", "__pycache__", ".idea", ".vscode", ".next", ".nuxt",
            "coverage", "Pods", "DerivedData", ".gradle", "miniprogram_npm", "unpackage", "site-packages", ".tox",
            "migrations", "generated", "gen", ".dart_tool", "deps", "_build", "public", "static", "assets"}
SKIP_FILE = re.compile(r"(\.min\.(js|css)$|\.bundle\.js$|\.map$|-lock\.|\.lock$|\.pb\.go$|_pb2\.py$|\.d\.ts$|\.g\.dart$)", re.I)
ENTRY = re.compile(r"^(main|app|index|application|program|server|manage|run|start)\.", re.I)
SECRET = [
    (re.compile(r"""(?i)(api[_-]?key|secret|passw(or)?d|pwd|token|access[_-]?key|private[_-]?key)\s*[:=]\s*['"]([^'"\s]{6,})['"]"""), 3, "密钥或密码"),
    (re.compile(r"\b(sk-[A-Za-z0-9_\-]{16,}|AKIA[0-9A-Z]{16}|LTAI[0-9A-Za-z]{12,}|ghp_[A-Za-z0-9]{30,}|xox[bp]-[A-Za-z0-9\-]{20,})"), 1, "密钥"),
    (re.compile(r"-----BEGIN [A-Z ]*PRIVATE KEY-----"), 0, "私钥"),
    (re.compile(r"(?<!\d)(1[3-9]\d{9})(?!\d)"), 1, "手机号"),
    (re.compile(r"(?<!\d)(\d{17}[\dXx])(?!\d)"), 1, "身份证号"),
    (re.compile(r"\b([A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,})\b"), 1, "邮箱"),
    (re.compile(r"(?<![\d.])((?:\d{1,3}\.){3}\d{1,3})(?![\d.])"), 1, "IP 地址"),
]
THIRD = re.compile(r"(?i)(copyright\s*(\(c\)|©)|licensed under|SPDX-License-Identifier|MIT License|Apache License|GNU (General|Lesser) Public)")
LINES_PER_PAGE = 50
COLS = 86


def width(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in s)


def wrap(line, cols=COLS):
    line = line.replace("\t", "    ").rstrip()
    out, cur, w = [], "", 0
    for c in line:
        cw = 2 if unicodedata.east_asian_width(c) in "WF" else 1
        if w + cw > cols:
            out.append(cur)
            cur, w = "", 0
        cur += c
        w += cw
    out.append(cur)
    return out


def read_code(p):
    raw = p.read_bytes()
    if b"\x00" in raw[:4096]:
        return None
    for enc in ("utf-8-sig", "gb18030"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return None


def collect(root, exts=None, exclude=()):
    root = Path(root).expanduser()
    if not root.is_dir():
        raise hk.UserError(f"{root} 不是文件夹（写代码所在的文件夹）")
    allow = {e if e.startswith(".") else "." + e for e in exts} if exts else set(LANG)
    files, skipped = [], Counter()
    for dp, dns, fns in os.walk(root):
        rel = Path(dp).relative_to(root)
        keep = []
        for d in sorted(dns):
            if d in SKIP_DIR or d.startswith(".") or any(Path(rel, d).match(x) or d == x for x in exclude):
                skipped[d + "/"] += 1
            else:
                keep.append(d)
        dns[:] = keep
        for fn in sorted(fns):
            p = Path(dp) / fn
            ext = p.suffix.lower()
            if ext not in allow:
                continue
            r = p.relative_to(root)
            if SKIP_FILE.search(fn) or any(r.match(x) for x in exclude):
                skipped[fn] += 1
                continue
            if p.stat().st_size > 1_500_000:
                skipped[fn + "（太大，像是生成的）"] += 1
                continue
            text = read_code(p)
            if text is None:
                continue
            lines = text.splitlines()
            if lines and max(len(x) for x in lines) > 2000:
                skipped[fn + "（有超长行，像是压缩过的）"] += 1
                continue
            files.append({"path": p, "rel": r.as_posix(), "lang": LANG.get(ext, ext), "lines": lines})
    if not files:
        raise hk.UserError("文件夹里没找到代码文件（--ext 可以指定后缀，比如 --ext .py .vue）")
    return root, files, skipped


def order(files, first=None):
    def key(f):
        depth = f["rel"].count("/")
        return (0 if ENTRY.match(Path(f["rel"]).name) else 1, depth, f["rel"])
    fs = sorted(files, key=key)
    if first:
        hit = [f for f in fs if f["rel"] == first or f["rel"].endswith("/" + first) or Path(f["rel"]).name == first]
        if not hit:
            raise hk.UserError(f"没找到 --first 指定的文件：{first}")
        fs.remove(hit[0])
        fs.insert(0, hit[0])
    return fs


def scan_sensitive(files, owner=""):
    sec, third = [], []
    for f in files:
        for i, ln in enumerate(f["lines"], 1):
            for rx, g, what in SECRET:
                for m in rx.finditer(ln):
                    v = m.group(g) if g else m.group(0)
                    if what == "IP 地址" and (v.startswith(("127.", "0.", "255.")) or any(int(x) > 255 for x in v.split("."))):
                        continue
                    if what == "邮箱" and re.search(r"@(example|test|localhost)", v):
                        continue
                    if not any(s[0] == f["rel"] and s[1] == i and (v in s[3] or s[3] in v) for s in sec):
                        sec.append((f["rel"], i, what, v))
            if i <= 40 and THIRD.search(ln) and not (owner and owner in ln):
                third.append((f["rel"], i, ln.strip()[:80]))
                break
    return sec, third


def mask(v):
    return v[:3] + "*" * min(8, max(3, len(v) - 3)) if len(v) > 4 else "***"


def stats(files):
    by = Counter()
    nb = Counter()
    for f in files:
        by[f["lang"]] += len(f["lines"])
        nb[f["lang"]] += sum(1 for x in f["lines"] if x.strip())
    return by, nb


def cmd_scan(a):
    root, files, skipped = collect(a.dir, a.ext, a.exclude or ())
    fs = order(files, a.first)
    by, nb = stats(fs)
    total = sum(nb.values())
    disp = sum(len(wrap(x)) for f in fs for x in f["lines"] if x.strip())
    pages = -(-disp // LINES_PER_PAGE)
    print(f"代码文件夹：{root}")
    print(f"代码文件 {len(fs)} 个，非空行 {total} 行（排版后约 {pages} 页，每页 {LINES_PER_PAGE} 行）")
    for lang, n in nb.most_common():
        print(f"  {lang}：{n} 行")
    if skipped:
        print("跳过了（第三方库、生成的、压缩过的）：" + "、".join(list(skipped)[:15]) + ("……" if len(skipped) > 15 else ""))
    print(f"\n源代码页会按这个顺序排，第一个文件：{fs[0]['rel']}（要换用 --first）")
    for f in fs[:8]:
        print(f"  {f['rel']}（{sum(1 for x in f['lines'] if x.strip())} 行）")
    if len(fs) > 8:
        print(f"  ……共 {len(fs)} 个")
    sec, third = scan_sensitive(fs, a.owner or "")
    if sec:
        print(f"\n⚠ 有 {len(sec)} 处像是密钥、密码或个人信息（源代码页里会自动打码，最好在代码里也改掉）：")
        for rel, i, what, v in sec[:12]:
            print(f"  {rel}:{i} {what} {mask(v)}")
        if len(sec) > 12:
            print(f"  ……共 {len(sec)} 处")
    if third:
        print(f"\n⚠ 这 {len(third)} 个文件开头有别人的版权或开源协议声明，可能是第三方代码，不是自己写的不要放进源代码页（--exclude 排除）：")
        for rel, i, ln in third[:10]:
            print(f"  {rel}:{i} {ln}")
    if total < 3000:
        print(f"\n· 代码不到 3000 行（{total} 行），不足 60 页时要全部提交，这是正常的。")
    print("\n下一步：code 出源代码页；info 出申请表要填的信息；outline 出说明书提纲。")
    return 0


def set_cell_font(run, size, mono=True):
    from docx.oxml.ns import qn
    from docx.shared import Pt
    run.font.size = Pt(size)
    run.font.name = "Courier New" if mono else "宋体"
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = rpr.makeelement(qn("w:rFonts"), {})
        rpr.append(rf)
    rf.set(qn("w:eastAsia"), "宋体")


def header(doc, title, size=9):
    from docx.enum.text import WD_TAB_ALIGNMENT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm
    sec = doc.sections[0]
    hp = sec.header.paragraphs[0]
    for t in doc.styles["Header"].paragraph_format.tab_stops:
        hp.paragraph_format.tab_stops.add_tab_stop(t.position, WD_TAB_ALIGNMENT.CLEAR)
    hp.paragraph_format.tab_stops.add_tab_stop(Cm(17), WD_TAB_ALIGNMENT.RIGHT)
    r = hp.add_run(title + "\t")
    set_cell_font(r, size, False)
    r2 = hp.add_run()
    set_cell_font(r2, size, False)
    for tag, text in (("begin", None), (None, "PAGE"), ("end", None)):
        if tag:
            e = OxmlElement("w:fldChar")
            e.set(qn("w:fldCharType"), tag)
        else:
            e = OxmlElement("w:instrText")
            e.set(qn("xml:space"), "preserve")
            e.text = text
        r2._r.append(e)
    pPr = hp._p.get_or_add_pPr()
    bdr = OxmlElement("w:pBdr")
    b = OxmlElement("w:bottom")
    for k, v in (("w:val", "single"), ("w:sz", "4"), ("w:space", "1"), ("w:color", "000000")):
        b.set(qn(k), v)
    bdr.append(b)
    pPr.append(bdr)


def page_setup(doc):
    from docx.shared import Cm
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2)
    sec.top_margin, sec.bottom_margin = Cm(2.2), Cm(1.8)
    sec.header_distance = Cm(1.2)


def check_name(name, ver):
    if not name or len(name) < 4:
        raise hk.UserError("--name 写软件全称，比如「某某智能排课系统」")
    if not re.search(r"(软件|系统|平台|程序|App|APP|小程序|工具|游戏|插件|客户端|管理端|网站)$", name):
        print("· 软件全称一般以「软件」「系统」「平台」「App」这类词结尾，和申请表、说明书写得一字不差。")
    if not re.fullmatch(r"V\d+(\.\d+){1,2}", ver or ""):
        raise hk.UserError("--ver 写 V1.0 这样（大写 V，和申请表一致）")


def cmd_code(a):
    from docx import Document
    from docx.shared import Pt
    check_name(a.name, a.ver)
    root, files, _ = collect(a.dir, a.ext, a.exclude or ())
    fs = order(files, a.first)
    sec, _ = scan_sensitive(fs, a.owner or "")
    secrets = {}
    for rel, i, what, v in sec:
        secrets.setdefault((rel, i), []).append(v)
    lines = []
    for f in fs:
        if a.filename:
            lines.append(f"// ===== {f['rel']} =====" if f["lang"] not in ("Python", "Shell", "R", "Ruby") else f"# ===== {f['rel']} =====")
        for i, ln in enumerate(f["lines"], 1):
            if not ln.strip():
                continue
            for v in secrets.get((f["rel"], i), []):
                ln = ln.replace(v, mask(v))
            lines.extend(wrap(ln))
    pages = [lines[i:i + LINES_PER_PAGE] for i in range(0, len(lines), LINES_PER_PAGE)]
    n = len(pages)
    if n > 60:
        use = pages[:30] + pages[-30:]
        how = f"共 {n} 页，取前 30 页和后 30 页（共 60 页）"
    else:
        use = pages
        how = f"共 {n} 页，不足 60 页，全部提交"
    last_short = len(use[-1]) < LINES_PER_PAGE
    d = Document()
    page_setup(d)
    st = d.styles["Normal"]
    st.font.size = Pt(9)
    st.paragraph_format.space_before = st.paragraph_format.space_after = Pt(0)
    st.paragraph_format.line_spacing = Pt(13.6)
    header(d, f"{a.name} {a.ver}    源代码")
    first = True
    for pg in use:
        for j, ln in enumerate(pg):
            p = d.add_paragraph()
            if j == 0 and not first:
                p.paragraph_format.page_break_before = True
            r = p.add_run(ln.replace(" ", " ") if ln.startswith(" ") else ln)
            set_cell_font(r, 9)
        first = False
    out = Path(a.out).expanduser() if a.out else Path.cwd()
    out.mkdir(parents=True, exist_ok=True)
    g = hk.new_path(out / f"{a.name}{a.ver}_源代码.docx")
    d.save(g)
    print(f"写好了：{g}")
    print(f"{how}；每页 {LINES_PER_PAGE} 行（空行去掉了，长行折成两行算两行）；页眉「{a.name} {a.ver}」，右上角页码。")
    if last_short:
        print(f"· 最后一页 {len(use[-1])} 行，最后一页不满 50 行是允许的。")
    if sec:
        print(f"· {len(sec)} 处密钥、密码或个人信息已经打码（只改了源代码页，代码文件没动）。")
    print("下一步：用 Word 打开看一眼（第一页是不是程序入口、最后一页是不是一个文件的结尾），另存为 PDF 再上传。")
    return 0


def cmd_info(a):
    check_name(a.name, a.ver)
    root, files, _ = collect(a.dir, a.ext, a.exclude or ())
    by, nb = stats(files)
    total = sum(nb.values())
    langs = [k for k, _ in nb.most_common() if k not in ("HTML", "CSS", "XML", "小程序", "SQL")] or [k for k, _ in nb.most_common()]
    out = Path(a.out).expanduser() if a.out else Path.cwd()
    g = hk.new_path(out / f"{a.name}{a.ver}_申请表信息.md")
    rows = [
        ("软件全称", a.name), ("软件简称", "【可不填】"), ("版本号", a.ver),
        ("软件分类", "应用软件【按实际选】"), ("开发方式", "独立开发【或：合作开发、委托开发、下达任务开发】"),
        ("开发完成日期", "【年-月-日，不能晚于今天，也不能早于第一行代码】"),
        ("发表状态", "【未发表 / 已发表；已发表要写首次发表日期和地点】"),
        ("权利取得方式", "原始取得"), ("权利范围", "全部权利"),
        ("开发的硬件环境", "【比如：PC 机，CPU Intel i5 以上，内存 8GB 以上】"),
        ("运行的硬件环境", "【比如：服务器 4 核 8GB；客户端 PC 或手机】"),
        ("开发该软件的操作系统", "【比如：Windows 11 / macOS 15】"),
        ("软件开发环境 / 开发工具", "【比如：PyCharm 2025、VS Code、Android Studio】"),
        ("该软件的运行平台 / 操作系统", "【比如：Linux（Ubuntu 22.04）；Android 10 以上】"),
        ("软件运行支撑环境 / 支持软件", "【比如：Python 3.12、MySQL 8.0、Nginx】"),
        ("编程语言", "、".join(langs[:5])),
        ("源程序量", f"{total} 行"),
        ("开发目的", "【一句话，50 字以内】"),
        ("面向领域 / 行业", "【比如：教育、医疗、制造】"),
        ("软件的主要功能", "【100～200 字，和说明书一致】"),
        ("软件的技术特点", "【100 字以内】"),
    ]
    lines = [f"# {a.name} {a.ver} 申请表信息", "", f"程序统计（{dt.date.today()}，{root.name}）：" +
             "，".join(f"{k} {v} 行" for k, v in nb.most_common()) + f"；合计 {total} 行（不含空行）。", "",
             "| 栏目 | 填什么 |", "|---|---|"] + [f"| {k} | {v} |" for k, v in rows] + [
        "", "说明：", "",
        "- 软件全称、版本号在申请表、源代码页眉、说明书页眉里要一字不差。",
        "- 源程序量写的是不含空行的行数；以后代码改了要重新统计。",
        "- 【】里的请自己填；开发完成日期、发表状态照实写。",
        "- 申请表在中国版权保护中心的著作权登记系统里在线填写，本文件只是草稿。"]
    g.write_text("\n".join(lines), encoding="utf-8")
    print(f"写好了：{g}")
    print(f"编程语言：{'、'.join(langs[:5])}；源程序量：{total} 行（不含空行）")
    return 0


MANUAL = ["一、软件概述（软件全称、版本号、开发目的、面向用户、主要功能一览）",
          "二、运行环境（硬件环境、操作系统、支撑软件，和申请表一致）",
          "三、安装和启动（怎么安装、怎么打开、首次登录）",
          "四、功能说明（按菜单或模块逐个写：这个功能做什么、怎么操作、配一张截图）",
          "五、典型操作流程（一两个完整的业务流程，从登录到出结果，配截图）",
          "六、常见问题（可选）"]


def cmd_outline(a):
    check_name(a.name, a.ver)
    out = Path(a.out).expanduser() if a.out else Path.cwd()
    lines = [f"# {a.name} {a.ver} 用户手册", ""]
    for s in MANUAL:
        t, _, tip = s.partition("（")
        lines += [f"## {t}", "", f"（{tip}", "", "【待补】", ""]
        if t.startswith("四"):
            lines += ["### 4.1 【模块名】", "", "【这个功能做什么，怎么操作，一步一步写】", "", "![【截图说明】](截图/【文件名】.png)", ""]
    lines += ["---", "写法：软件全称和版本号每处都和申请表一致；每个功能配真实的软件截图（不能用效果图）；"
              "截图里不要有别家公司的名字、别人的商标和真实的个人信息；全文 60 页以内全交，超过交前 30 页和后 30 页，每页不少于 30 行。"]
    g = hk.new_path(out / f"{a.name}{a.ver}_说明书.md")
    g.write_text("\n".join(lines), encoding="utf-8")
    print(f"写好了：{g}\n截图放在同一个文件夹的「截图」里，写法 ![说明](截图/xxx.png)；写好用 manual 排成 Word。")
    return 0


def cmd_manual(a):
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
    check_name(a.name, a.ver)
    f = hk.need_file(a.file, ".md", ".txt")
    text = hk.read_text(f)
    bad = []
    todo = re.findall(r"【[^】]{0,20}】", text)
    if todo:
        bad.append(f"还有 {len(todo)} 处【】没填")
    names = set(re.findall(r"([一-鿿A-Za-z0-9]{2,30}(?:软件|系统|平台|App|APP|小程序))\s*(V\d+(?:\.\d+)*)?", text))
    names = {(re.split(r"[了的在和与用是及为把将对从比像如]", n)[-1], v) for n, v in names}
    other = sorted({n for n, v in names if n != a.name and a.name not in n and n not in a.name and len(n) >= 6})
    vers = sorted({v for _, v in names if v and v != a.ver})
    d = Document()
    page_setup(d)
    st = d.styles["Normal"]
    st.font.name, st.font.size = "宋体", Pt(12)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    st.paragraph_format.line_spacing = 1.5
    for lv in (1, 2, 3):
        h = d.styles[f"Heading {lv}"]
        h.font.name, h.font.color.rgb = "黑体", RGBColor(0, 0, 0)
        h.font.size = Pt({1: 18, 2: 15, 3: 13}[lv])
        h.element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
    header(d, f"{a.name} {a.ver}    用户手册", 10.5)
    n_img, missing = 0, []
    for ln in text.splitlines():
        s = ln.strip()
        if not s or s == "---":
            continue
        m = re.match(r"(#{1,3})\s+(.*)", s)
        im = re.fullmatch(r"!\[([^\]]*)\]\(([^)]+)\)", s)
        if m:
            hd = d.add_heading(m.group(2), level=len(m.group(1)))
            if len(m.group(1)) == 1:
                hd.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif im:
            p = (f.parent / im.group(2)).resolve()
            if p.exists():
                d.add_picture(str(p), width=Cm(15))
                d.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
                cap = d.add_paragraph(f"图 {n_img + 1}  {im.group(1)}")
                cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                n_img += 1
            else:
                missing.append(im.group(2))
                d.add_paragraph(f"【缺截图：{im.group(2)}】")
        elif re.match(r"[-*]\s+", s):
            d.add_paragraph(re.sub(r"^[-*]\s+", "", s), style="List Bullet")
        else:
            p = d.add_paragraph(s)
            p.paragraph_format.first_line_indent = Pt(24)
    out = Path(a.out).expanduser() if a.out else f.parent
    g = hk.new_path(out / f"{a.name}{a.ver}_说明书.docx")
    d.save(g)
    print(f"写好了：{g}（页眉「{a.name} {a.ver}」，右上角页码；截图 {n_img} 张）")
    if missing:
        bad.append(f"这几张截图找不到：{'、'.join(missing[:5])}")
    if other:
        print(f"⚠ 说明书里出现了别的软件名：{'、'.join(other[:5])}，和申请表的全称要一致")
    if vers:
        print(f"⚠ 说明书里出现了别的版本号：{'、'.join(vers)}，要统一成 {a.ver}")
    if n_img == 0:
        print("⚠ 一张截图都没有：说明书要配真实的软件界面截图")
    for x in bad:
        print(f"✘ {x}")
    print("用 Word 打开看页数：超过 60 页交前 30 页和后 30 页；每页不少于 30 行。另存为 PDF 再上传。")
    return 1 if bad else 0


def doctor():
    print(f"Python {platform.python_version()}（{platform.system()}）")
    import docx  # noqa: F401
    print("Word 组件：有")
    print("这个技能不联网、不用 Key，代码不上传。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="softcr.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def common(c, need_name=True):
        c.add_argument("dir")
        if need_name:
            c.add_argument("--name", required=True)
            c.add_argument("--ver", default="V1.0")
        c.add_argument("--ext", nargs="+")
        c.add_argument("--exclude", nargs="+", help="不要的文件或文件夹，比如 tests 'src/lib/*'")
        c.add_argument("--first", help="放在第一页的文件（程序入口）")
        c.add_argument("--owner", help="自己的公司或作者名（版权声明里有它的不算第三方）")
        c.add_argument("--out")
    common(s.add_parser("scan", help="扫代码目录"), need_name=False)
    c = s.add_parser("code", help="出源代码页")
    common(c)
    c.add_argument("--filename", action="store_true", help="每个文件前加一行文件名")
    common(s.add_parser("info", help="申请表要填的信息"))
    c = s.add_parser("outline", help="说明书提纲")
    c.add_argument("--name", required=True)
    c.add_argument("--ver", default="V1.0")
    c.add_argument("--out")
    c = s.add_parser("manual", help="说明书 md 排成 Word")
    c.add_argument("file")
    c.add_argument("--name", required=True)
    c.add_argument("--ver", default="V1.0")
    c.add_argument("--out")
    return hk.run(p, {"scan": cmd_scan, "code": cmd_code, "info": cmd_info, "outline": cmd_outline,
                      "manual": cmd_manual}, argv)


if __name__ == "__main__":
    sys.exit(main())
