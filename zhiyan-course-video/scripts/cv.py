"""微课·PPT 转讲课视频：读 PPT（每页的标题、字、备注、图），按目标分钟数出逐页讲稿骨架；检查讲稿（没填的【】、
每页多长、全课多长、开头、照着念屏幕上的字、长句、书面语、念不出来的符号、有没有提问和小结、页数对不对得上）；
把讲稿写进 PPT 备注（另存一份，录屏时看演讲者视图）；PPT、PDF 导出每页图片和总览图；出逐页讲稿 Word（提词稿）、
配音用的纯讲稿。配音转 hopkit-voiceover（收费，先报价）。不联网。"""
from __future__ import annotations

import argparse
import difflib
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import hk_route as hk

TEXT_EXT = (".md", ".txt", ".docx")
SPEED = 3.8  # 讲课每秒 3.8 个字左右，一分钟约 230 字
PAGE_RE = re.compile(r"^#{2,3}\s*(?:第\s*(\d+)\s*页|[Pp]\s*(\d+)\b|(\d+)\s*[.、．])\s*[：:\-—]?\s*(.*)$")
PAUSE = re.compile(r"【停顿(?:\s*\d+(?:\.\d+)?)?】")
WRITTEN = r"综上所述|由此可见|众所周知|不难看出|显而易见|与此同时|进行了|予以|此外|然而|鉴于|基于此|其中|该(?:方法|问题|概念|公式)"
SYMBOL = re.compile(r"→|←|⇒|=>|≥|≤|≠|±|√|∑|%|‰|℃|°|①|②|③|④|⑤|/|×|÷|\^|~|～|(?<![A-Za-z])[A-Z]{2,6}(?![A-Za-z])")
QUESTION = re.compile(r"[？?]|想一想|猜一猜|你觉得|大家想|你会怎么|试试看|暂停")
SUMMARY = re.compile(r"小结|总结|回顾|记住|今天我们|这节课我们|学会了|课后|作业|练习|挑战")
GREET = re.compile(r"^(?:大家好|同学们好|各位(?:同学|老师|朋友)|哈喽|欢迎(?:来到|大家)|我是)")


def out_file(o, default):
    """--out：没写用默认名；写的是文件夹就放进去；没写后缀补上默认的后缀；文件夹不在就建；已有的文件不覆盖"""
    default = Path(default)
    if not o:
        return hk.new_path(default)
    p = Path(o).expanduser()
    if p.is_dir() or str(o).endswith(("/", "\\")):
        p = p / default.name
    elif not p.suffix:
        p = p.with_name(p.name + default.suffix)
    p.parent.mkdir(parents=True, exist_ok=True)
    return hk.new_path(p)


def count(s):
    return len(re.findall(r"[一-鿿]", s)) + len(re.findall(r"[A-Za-z]+|\d+(?:\.\d+)?", s))


def han(s):
    return "".join(re.findall(r"[一-鿿A-Za-z0-9]", s or ""))


def fmt_t(x):
    return f"{int(x // 60)}:{int(x % 60):02d}"


def short(s, n=24):
    s = re.sub(r"\s+", " ", s or "").strip()
    return s if len(s) <= n else s[:n] + "…"


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s or "")[:20] or "微课"


# ---------- 读 PPT ----------

def read_pptx(f):
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    try:
        prs = Presentation(str(f))
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"{f.name} 打不开（{type(e).__name__}）：只认 .pptx；.ppt 先在 PowerPoint 或 WPS 里另存为 .pptx")
    pages = []

    def walk(shapes):
        for sh in shapes:
            if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
                yield from walk(sh.shapes)
            else:
                yield sh

    for i, s in enumerate(prs.slides, 1):
        texts, pics, title = [], 0, ""
        try:
            if s.shapes.title is not None and s.shapes.title.has_text_frame:
                title = s.shapes.title.text_frame.text.strip()
        except Exception:  # noqa: BLE001
            pass
        for sh in walk(s.shapes):
            if sh.shape_type in (MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.MEDIA) or (
                    sh.shape_type == MSO_SHAPE_TYPE.PLACEHOLDER and hasattr(sh, "image")):
                pics += 1
            if getattr(sh, "has_text_frame", False) and sh.has_text_frame:
                t = "\n".join(p.text.strip() for p in sh.text_frame.paragraphs if p.text.strip())
                if t:
                    texts.append(t)
            if getattr(sh, "has_table", False) and sh.has_table:
                for r in sh.table.rows:
                    texts.append(" | ".join(c.text.strip() for c in r.cells))
            if getattr(sh, "has_chart", False) and sh.has_chart:
                pics += 1
        body = "\n".join(texts)
        if not title:
            title = (texts[0].split("\n")[0] if texts else "")
        notes = ""
        if s.has_notes_slide and s.notes_slide.notes_text_frame is not None:
            notes = s.notes_slide.notes_text_frame.text.strip()
        pages.append(dict(no=i, title=short(title, 30), text=body, notes=notes, pics=pics,
                          hidden=s._element.get("show") == "0"))
    if not pages:
        raise hk.UserError(f"{f.name} 里没有幻灯片")
    return pages


def page_weight(p, n):
    c = count(p["text"])
    if p["no"] == 1 or (p["no"] == n and c < 30):
        return 0.5
    return 1 + min(c, 200) / 200 + (0.3 if p["pics"] else 0)


def plan_seconds(pages, minutes):
    live = [p for p in pages if not p["hidden"]]
    n = pages[-1]["no"]
    if minutes:
        tot = minutes * 60
        w = sum(page_weight(p, n) for p in live) or 1
        return {p["no"]: max(8, round(tot * page_weight(p, n) / w)) for p in live}
    return {p["no"]: (15 if page_weight(p, n) == 0.5 else int(min(60, max(25, 20 + count(p["text"]) * 0.25)))) for p in live}


def page_hint(p, n):
    c = count(p["text"])
    if p["no"] == 1:
        return "开场：一句话说这节课学完能做什么（30 秒内说清），自我介绍一句就够"
    if p["no"] == n:
        return "小结：用两三句话回顾重点，再留一个课后小任务"
    tips = []
    if c > 120:
        tips.append("页面字多：挑两三个重点讲、举个例子，别逐字念")
    elif c < 15:
        tips.append("页面字少：把这一页想说的意思讲出来，可以讲个例子或故事")
    if p["pics"]:
        tips.append("这页有图：先说图里看什么")
    if re.search(r"[？?]|练习|测验|思考|讨论", p["text"]):
        tips.append("这是提问页：问完说「先暂停想一想」，再讲答案")
    return "；".join(tips) or "讲清这一页的一个意思，举一个例子"


def outline_md(title, pages, minutes, speed):
    secs = plan_seconds(pages, minutes)
    n = pages[-1]["no"]
    tot = sum(secs.values())
    head = [f"# {title}", "",
            f"> 共 {len(pages)} 页（讲 {len(secs)} 页）· 约 {tot / 60:.1f} 分钟 · 每秒 {speed:g} 字 · 全课讲稿约 {int(tot * speed)} 字。"
            "讲稿写在每个「## 第 N 页」下面，一句一行；「>」开头的是页面上的字和提示，只给你看，不念。", ""]
    body = []
    for p in pages:
        body.append(f"## 第 {p['no']} 页：{p['title'] or '（没有标题）'}")
        body.append("")
        if p["hidden"]:
            body.append("> 这一页在 PPT 里是隐藏的，不讲；要讲就在 PPT 里取消隐藏")
            body.append("")
            continue
        if p["text"]:
            body.append(f"> 页面上的字：{short(p['text'].replace(chr(10), ' / '), 80)}")
        body.append(f"> 约 {secs[p['no']]} 秒、{int(secs[p['no']] * speed)} 字。{page_hint(p, n)}")
        body.append("")
        if p["notes"]:
            body += [x.strip() for x in p["notes"].split("\n") if x.strip()]
        else:
            body.append(f"【第 {p['no']} 页讲稿，约 {int(secs[p['no']] * speed)} 字】")
        body.append("")
    tail = ["> 下一步：把【】换成讲稿 → check 讲稿 --pptx 课件 --minutes 目标分钟 → notes 写进 PPT 备注录屏，"
            "或 export 出配音稿去配音。"]
    return "\n".join(head + body + tail)


# ---------- 读讲稿 ----------

def parse_script(text):
    text = re.sub(r"<!--.*?-->", "", text, flags=re.S)
    title, pages, cur = None, [], None
    for raw in text.split("\n"):
        l = raw.strip()
        if not l or l.startswith(">") or re.match(r"^-{3,}$", l):
            continue
        m = PAGE_RE.match(l)
        if m:
            no = int(next(g for g in m.groups()[:3] if g))
            cur = dict(no=no, title=m.group(4).strip(), say=[])
            pages.append(cur)
            continue
        h = re.match(r"^(#{1,6})\s+(.+)$", l)
        if h:
            if len(h.group(1)) == 1 and title is None and not pages:
                title = h.group(2).strip()
            continue
        if cur is None:
            continue
        s = re.sub(r"^\s*(?:[-*+]|\d+[.、．)])\s+", "", l).strip()
        if count(PAUSE.sub("", s)) or PAUSE.search(s) or "【" in s:
            cur["say"].append(s)
    return title, pages


def analyze(pages, speed):
    t = 0.0
    for p in pages:
        txt = PAUSE.sub("", re.sub(r"【[^】]*】", "", "".join(p["say"])))
        pause = sum(float(x or 1) for x in re.findall(r"【停顿\s*(\d+(?:\.\d+)?)?】", "".join(p["say"])))
        p["n"] = count(txt)
        p["sec"] = (p["n"] / speed + 0.8 + pause) if p["n"] else (2.0 + pause)
        p["st"] = t
        t += p["sec"]
    return dict(total=t, chars=sum(p["n"] for p in pages))


def copied(say, slide):
    """讲稿里照搬了多少页面上的字（按页面字数算）"""
    a, b = han(say), han(slide)
    if len(b) < 30 or not a:
        return 0.0
    sm = difflib.SequenceMatcher(None, a, b, autojunk=False)
    return sum(x.size for x in sm.get_matching_blocks() if x.size >= 6) / len(b)


# ---------- 检查 ----------

def check_script(pages, st, slides=None, minutes=None, speed=SPEED):
    res = []
    alltxt = "\n".join(s for p in pages for s in p["say"])
    ph = [x for x in re.findall(r"【[^】]*】", alltxt) if not PAUSE.fullmatch(x)]
    if ph:
        res.append(("✘", f"还有 {len(ph)} 处没填的【】：{'、'.join(short(x, 18) for x in list(dict.fromkeys(ph))[:3])}"))
    empty = [p for p in pages if not p["n"]]
    if empty:
        res.append(("⚠", f"{len(empty)} 页没有讲稿（第 {'、'.join(str(p['no']) for p in empty[:8])} 页）：没话说的页停 2 秒就翻，"
                         "或者删掉这一页"))
    if slides:
        live = [s["no"] for s in slides if not s["hidden"]]
        got = [p["no"] for p in pages]
        miss = [n for n in live if n not in got]
        extra = [n for n in got if n not in [s["no"] for s in slides]]
        if miss:
            res.append(("⚠", f"PPT 有 {len(live)} 页要讲，讲稿里没有第 {'、'.join(map(str, miss[:8]))} 页：补上，或者在 PPT 里隐藏这几页"))
        if extra:
            res.append(("✘", f"讲稿里的第 {'、'.join(map(str, extra[:5]))} 页，PPT 里没有（PPT 只有 {len(slides)} 页）：页码对不上，写进备注会错位"))
        by = {s["no"]: s for s in slides}
        cp = [(p, copied("".join(p["say"]), by[p["no"]]["text"])) for p in pages if p["no"] in by]
        cp = [(p, r) for p, r in cp if r >= 0.7]
        if cp:
            p, r = cp[0]
            res.append(("⚠", f"{len(cp)} 页基本在念屏幕上的字（如第 {p['no']} 页，页面上的字 {r:.0%} 都照搬了）：学生自己会看，"
                             "讲稿要解释为什么、举例子、说页面上没写的"))
    if minutes:
        if st["total"] > minutes * 60 * 1.15:
            res.append(("⚠", f"按每秒 {speed:g} 字估约 {st['total'] / 60:.1f} 分钟，比目标 {minutes:g} 分钟长：删掉重复的话，例子留最好的一个"))
        elif st["total"] < minutes * 60 * 0.7:
            res.append(("·", f"约 {st['total'] / 60:.1f} 分钟，比目标 {minutes:g} 分钟短：给重点页多讲一个例子"))
    elif st["total"] > 15 * 60:
        res.append(("·", f"约 {st['total'] / 60:.0f} 分钟：微课一般 5～10 分钟一个知识点，太长可以拆成几节"))
    if pages and pages[0]["n"]:
        p = pages[0]
        if p["sec"] > 35:
            res.append(("⚠", f"开场第 1 页讲了约 {p['sec']:.0f} 秒：30 秒内说清「这节课学完能做什么」，自我介绍一句就够"))
        first = p["say"][0] if p["say"] else ""
        if GREET.match(first) and not re.search(r"学完|学会|能做|今天(?:我们)?(?:来)?(?:学|讲|聊|看)|这节课", "".join(p["say"])):
            res.append(("·", "开场只有问好和介绍，没说这节课讲什么：加一句「今天我们学……，学完你就能……」"))
    long_pages = [p for p in pages if p["sec"] > 90]
    if long_pages:
        p = long_pages[0]
        res.append(("⚠", f"{len(long_pages)} 页一页讲 90 秒以上（如第 {p['no']} 页 {p['sec']:.0f} 秒）：画面停太久学生会走神，拆成两页或加动画逐条出"))
    longs = [s for p in pages for s in p["say"] if any(count(g) > 30 for g in re.split(r"[，。！？；、,.!?;：:…—\s]+", s))]
    if longs:
        res.append(("·", f"{len(longs)} 句 30 字以上没停顿：「{short(longs[0], 16)}」；拆短，讲起来才顺"))
    wr = list(dict.fromkeys(re.findall(WRITTEN, alltxt)))
    if wr:
        res.append(("·", f"书面语：{'、'.join(wr[:5])}；讲课是说话，换成「所以」「也就是说」「另外」"))
    sy = list(dict.fromkeys(m.group(0) for m in SYMBOL.finditer(PAUSE.sub("", alltxt))))
    if sy:
        res.append(("·", f"有念不出来或容易念错的符号：{'」「'.join(sy[:6]).join('「」')}；自己讲照常，AI 配音要写成字"
                         "（% 写「百分之」，→ 写「变成」，英文缩写写「P P T」），或者配音时用「字幕 => 念法」"))
    if len(pages) >= 4 and not QUESTION.search(alltxt):
        res.append(("·", "全课没有一个提问：中间问一两句「你觉得呢？先暂停想一想」，学生才会跟着动脑"))
    if len(pages) >= 4 and not SUMMARY.search("".join(s for p in pages[-2:] for s in p["say"])):
        res.append(("·", "最后没有小结：用两三句话回顾重点，再留一个小练习"))
    return sorted(res, key=lambda x: {"✘": 0, "⚠": 1}.get(x[0], 2))


# ---------- 写备注、导图、Word ----------

def write_notes(src, out, pages):
    from pptx import Presentation
    prs = Presentation(str(src))
    slides = list(prs.slides)
    done, replaced = 0, 0
    by = {p["no"]: p for p in pages}
    for i, s in enumerate(slides, 1):
        p = by.get(i)
        if not p or not p["say"]:
            continue
        tf = s.notes_slide.notes_text_frame
        if tf.text.strip():
            replaced += 1
        tf.text = "\n".join(p["say"])
        done += 1
    prs.save(str(out))
    return done, replaced, len(slides)


def find_office():
    for name in ("soffice", "libreoffice"):
        w = shutil.which(name)
        if w:
            return w
    for c in ("/Applications/LibreOffice.app/Contents/MacOS/soffice",
              r"C:\Program Files\LibreOffice\program\soffice.exe", r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        if os.path.exists(c):
            return c
    return None


def to_pdf(f, tmp):
    office = find_office()
    if not office:
        raise hk.UserError("这台电脑没装 LibreOffice，没法直接把 PPT 转成图片。先把 PPT 存成 PDF 再跑 images 那个 PDF："
                           "PowerPoint「文件 → 另存为 → PDF」，WPS「文件 → 输出为 PDF」，Keynote「文件 → 导出为 → PDF」")
    try:
        subprocess.run([office, "--headless", "--convert-to", "pdf", "--outdir", str(tmp), str(f)],
                       capture_output=True, timeout=300, check=False)
    except subprocess.TimeoutExpired:
        raise hk.UserError("PPT 转 PDF 超过 5 分钟没完成：先在 PowerPoint 或 WPS 里另存为 PDF，再跑 images 那个 PDF")
    pdf = Path(tmp) / (f.stem + ".pdf")
    if not pdf.exists():
        raise hk.UserError("PPT 转 PDF 没成功：先在 PowerPoint 或 WPS 里另存为 PDF，再跑 images 那个 PDF")
    return pdf


def render_pdf(pdf, outdir, width):
    import pypdfium2 as pdfium
    doc = pdfium.PdfDocument(str(pdf))
    files = []
    for i in range(len(doc)):
        page = doc[i]
        w, h = page.get_size()
        img = page.render(scale=width / w).to_pil()
        f = outdir / f"第{i + 1:02d}页.png"
        img.save(str(f))
        files.append(f)
    doc.close()
    return files


def contact_sheet(files, out, cols=4, tw=480):
    from PIL import Image, ImageDraw, ImageFont
    ims = [Image.open(f) for f in files]
    th = max(int(tw * im.height / im.width) for im in ims)
    rows = (len(ims) + cols - 1) // cols
    pad, lab = 16, 34
    sheet = Image.new("RGB", (cols * (tw + pad) + pad, rows * (th + lab + pad) + pad), "white")
    d = ImageDraw.Draw(sheet)
    font = None
    for c in ("/System/Library/Fonts/PingFang.ttc", "/System/Library/Fonts/STHeiti Medium.ttc", r"C:\Windows\Fonts\msyh.ttc",
              "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc"):
        if os.path.exists(c):
            try:
                font = ImageFont.truetype(c, 24)
                break
            except OSError:
                pass
    font = font or ImageFont.load_default()
    for k, im in enumerate(ims):
        x, y = pad + (k % cols) * (tw + pad), pad + (k // cols) * (th + lab + pad)
        t = im.copy()
        t.thumbnail((tw, th))
        sheet.paste(t, (x, y + lab))
        d.rectangle([x, y + lab, x + t.width - 1, y + lab + t.height - 1], outline="#C8D3CC")
        d.text((x, y + 4), f"第 {k + 1} 页", fill="#2E6B4F", font=font)
        im.close()
    sheet.save(str(out))


def write_word(out, title, pages, st, speed, imgs):
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
    d = Document()
    sec = d.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.2)
    sec.top_margin = sec.bottom_margin = Cm(2)

    def font(st_, east, size=None, bold=None, color=None):
        st_.font.name = "Times New Roman"
        st_.element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), east)
        if size:
            st_.font.size = Pt(size)
        if bold is not None:
            st_.font.bold = bold
        if color:
            st_.font.color.rgb = RGBColor.from_string(color)

    font(d.styles["Normal"], "宋体", 14)
    d.styles["Normal"].paragraph_format.line_spacing = 1.5
    for k, sz in (("Title", 22), ("Heading 1", 16), ("Heading 2", 14)):
        font(d.styles[k], "黑体", sz, True, "2E6B4F")
    d.add_paragraph(title, style="Title")
    info = d.add_paragraph(f"{len(pages)} 页 · 讲稿 {st['chars']} 字 · 约 {st['total'] / 60:.1f} 分钟（每秒 {speed:g} 字）")
    info.runs[0].font.size = Pt(11)
    tb = d.add_table(rows=1, cols=5)
    tb.style = "Table Grid"
    tb.alignment = WD_TABLE_ALIGNMENT.CENTER
    for c, h in zip(tb.rows[0].cells, ("页", "标题", "字数", "秒", "开始")):
        c.text = h
    for p in pages:
        r = tb.add_row().cells
        for c, v in zip(r, (str(p["no"]), p["title"] or "", str(p["n"]), f"{p['sec']:.0f}", fmt_t(p["st"]))):
            c.text = v
    tb.autofit = False
    for col, w in zip(tb.columns, (1.2, 8.5, 1.8, 1.6, 1.8)):
        col.width = Cm(w)
    for row in tb.rows:
        for c, w in zip(row.cells, (1.2, 8.5, 1.8, 1.6, 1.8)):
            c.width = Cm(w)
            for para in c.paragraphs:
                para.paragraph_format.line_spacing = 1.0
                for run in para.runs:
                    run.font.size = Pt(10.5)
    for p in pages:
        h = d.add_heading(level=1)
        h.add_run(f"第 {p['no']} 页　{p['title'] or ''}")
        h.paragraph_format.page_break_before = True
        m = d.add_paragraph(f"约 {p['sec']:.0f} 秒 · {p['n']} 字 · 从 {fmt_t(p['st'])} 开始")
        m.runs[0].font.size = Pt(10.5)
        m.runs[0].font.color.rgb = RGBColor.from_string("777777")
        if imgs.get(p["no"]):
            d.add_picture(str(imgs[p["no"]]), width=Cm(11))
        for s in p["say"] or ["（这一页不讲，停 2 秒翻页）"]:
            d.add_paragraph(s)
    d.save(str(out))


# ---------- 命令 ----------

SAMPLE_SLIDES = [
    ("垃圾分类，三分钟学会", "小学三年级 · 综合实践"),
    ("为什么要分类", "可回收的东西能再利用\n有害垃圾混进去会污染土地和水"),
    ("四种垃圾", "可回收物：纸、塑料瓶、金属、玻璃\n有害垃圾：电池、灯管、过期药\n厨余垃圾：剩饭、果皮、菜叶\n其他垃圾：用过的纸巾、陶瓷碎片"),
    ("最容易分错的", "大骨头 → 其他垃圾\n用过的纸巾 → 其他垃圾\n奶茶杯：倒掉剩下的 → 珍珠是厨余 → 杯子是其他垃圾"),
    ("考考你", "西瓜皮、旧报纸、纽扣电池，各扔哪个桶？"),
    ("今天学会了", "四种垃圾\n三个最容易分错的\n回家帮家里分一次"),
]

SAMPLE_SCRIPT = """# 垃圾分类，三分钟学会（讲稿）

## 第 1 页：垃圾分类，三分钟学会

大家好，我是三年级二班的王老师，我教综合实践课已经有八年了，平时喜欢带着同学们去校园里观察植物，也喜欢做手工，今天很高兴能和大家在这里见面，在开始上课之前，我想先和大家聊一聊我自己小时候的一件事情，那时候我们家门口只有一个大垃圾桶，什么东西都往里面扔，夏天的时候味道特别大，苍蝇也特别多，我每次倒垃圾都要捏着鼻子跑过去。

## 第 2 页：为什么要分类

综上所述，垃圾分类具有重要意义。
可回收的东西能再利用，有害垃圾混进去会污染土地和水。

## 第 3 页：四种垃圾

可回收物：纸、塑料瓶、金属、玻璃。有害垃圾：电池、灯管、过期药。厨余垃圾：剩饭、果皮、菜叶。其他垃圾：用过的纸巾、陶瓷碎片。

## 第 4 页：最容易分错的

【这一页讲三个容易分错的】
大骨头 → 其他垃圾，因为太硬了，处理厨余的机器打不碎，90% 的同学都会分错。

## 第 5 页：考考你

西瓜皮是厨余垃圾，旧报纸是可回收物，纽扣电池是有害垃圾。
"""


def read_in(a):
    if getattr(a, "text", None):
        return a.text.replace("\\n", "\n"), None
    if not getattr(a, "file", None):
        raise hk.UserError("给讲稿文件（md、txt、Word），或者用 --text 直接贴（换行写 \\n）")
    f = hk.need_file(a.file, *TEXT_EXT)
    return hk.read_text(f), f


def load(a):
    text, f = read_in(a)
    title, pages = parse_script(text)
    if not pages:
        raise hk.UserError("没读到页：每页讲稿前面写一行「## 第 1 页」「## 第 2 页」……（先跑 read 课件.pptx 出骨架最省事）")
    nos = [p["no"] for p in pages]
    dup = sorted({n for n in nos if nos.count(n) > 1})
    if dup:
        raise hk.UserError(f"第 {'、'.join(map(str, dup))} 页写了两次：一页只留一个「## 第 N 页」")
    st = analyze(pages, a.speed)
    return f, title or (f.stem if f else "微课"), pages, st


def no_ph(pages):
    ph = [x for p in pages for s in p["say"] for x in re.findall(r"【[^】]*】", s) if not PAUSE.fullmatch(x)]
    if ph:
        raise hk.UserError(f"还有没填的【】：{'、'.join(list(dict.fromkeys(ph))[:3])}；填好或删掉再出")


def cmd_sample(a):
    from pptx import Presentation
    from pptx.util import Inches, Pt
    d = Path(a.out).expanduser() if a.out else Path.cwd()
    if d.exists() and not d.is_dir():
        raise hk.UserError(f"--out 写一个文件夹（{d} 是个文件）")
    d.mkdir(parents=True, exist_ok=True)
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    for i, (t, body) in enumerate(SAMPLE_SLIDES):
        s = prs.slides.add_slide(prs.slide_layouts[0 if i == 0 else 1])
        s.shapes.title.text = t
        ph = s.placeholders[1]
        ph.left, ph.top, ph.width, ph.height = Inches(1), Inches(2), Inches(11.3), Inches(4.8)
        tt = s.shapes.title
        tt.left, tt.top, tt.width, tt.height = Inches(1), Inches(0.6), Inches(11.3), Inches(1.2)
        ph.text_frame.text = body.split("\n")[0]
        for line in body.split("\n")[1:]:
            ph.text_frame.add_paragraph().text = line
        for para in ph.text_frame.paragraphs:
            for r in para.runs:
                r.font.size = Pt(28)
    s = prs.slides[0]
    s.notes_slide.notes_text_frame.text = "开场：说这节课学完能做什么。"
    f1 = hk.new_path(d / "示例课件.pptx")
    prs.save(str(f1))
    f2 = hk.new_path(d / "示例讲稿.md")
    f2.write_text(SAMPLE_SCRIPT, encoding="utf-8")
    print(f"已存：{f1}（6 页小课件，第 1 页有备注）")
    print(f"已存：{f2}（故意写了开场太长、书面语、照着念、没填的【】、符号、少了最后一页、没有提问）")
    print(f"跑 read {f1.name} --minutes 3 出骨架；跑 check {f2.name} --pptx {f1.name} --minutes 3 看看问题")
    return 0


def cmd_read(a):
    f = hk.need_file(a.file, ".pptx", ".ppt")
    pages = read_pptx(f)
    title = a.title or f.stem
    for p in pages:
        flag = "（隐藏）" if p["hidden"] else ""
        extra = "，有备注" if p["notes"] else ""
        pic = f"，{p['pics']} 张图" if p["pics"] else ""
        print(f"第 {p['no']} 页{flag}：{p['title'] or '（没有标题）'}　{count(p['text'])} 字{pic}{extra}")
    md = outline_md(title, pages, a.minutes, a.speed)
    out = out_file(a.out, f.parent / f"讲稿_{safe(title)}.md")
    out.write_text(md + "\n", encoding="utf-8")
    hidden = sum(p["hidden"] for p in pages)
    noted = sum(1 for p in pages if p["notes"])
    print(f"\n已存：{out}（{len(pages)} 页{f'，{hidden} 页隐藏不讲' if hidden else ''}"
          f"{f'；{noted} 页原来有备注，已放进讲稿' if noted else ''}）")
    print(f"把【】换成讲稿，跑 check {out.name} --pptx {f.name}" + (f" --minutes {a.minutes:g}" if a.minutes else ""))
    return 0


def cmd_check(a):
    f, title, pages, st = load(a)
    slides = read_pptx(hk.need_file(a.pptx, ".pptx")) if a.pptx else None
    res = check_script(pages, st, slides, a.minutes, a.speed)
    print(f"【{f.name if f else '贴的讲稿'}】{len(pages)} 页、讲稿 {st['chars']} 字，约 {st['total'] / 60:.1f} 分钟（每秒 {a.speed:g} 字）")
    print("  " + "　".join(f"{p['no']}:{p['sec']:.0f}秒" for p in pages))
    print()
    for lv, m in res or [("✔", "没发现明显的问题")]:
        print(f"{lv} {m}")
    return 0


def cmd_notes(a):
    f, title, pages, st = load(a)
    no_ph(pages)
    src = hk.need_file(a.pptx, ".pptx")
    slides = read_pptx(src)
    extra = [p["no"] for p in pages if p["no"] > len(slides)]
    if extra:
        raise hk.UserError(f"讲稿里有第 {'、'.join(map(str, extra[:5]))} 页，PPT 只有 {len(slides)} 页：页码对不上")
    out = out_file(a.out, src.parent / f"{src.stem}_带讲稿.pptx")
    done, replaced, n = write_notes(src, out, pages)
    print(f"已存：{out}（{done} 页写进了备注{f'，其中 {replaced} 页原来的备注换成了讲稿' if replaced else ''}；原文件没动）")
    print("录课：PowerPoint「幻灯片放映 → 录制」（Mac 是「录制幻灯片演示」），看着演讲者视图里的备注讲，录完「文件 → 导出 → 视频」；"
          "WPS「放映 → 屏幕录制」或「文件 → 输出为视频」。")
    return 0


def cmd_images(a):
    f = hk.need_file(a.file, ".pptx", ".ppt", ".pdf")
    outdir = Path(a.out).expanduser() if a.out else f.parent / f"{safe(f.stem)}_页面图"
    if outdir.exists() and any(outdir.iterdir()):
        outdir = hk.new_path(outdir)
    with tempfile.TemporaryDirectory() as tmp:
        pdf = f if f.suffix.lower() == ".pdf" else to_pdf(f, tmp)
        outdir.mkdir(parents=True, exist_ok=True)
        files = render_pdf(pdf, outdir, a.width)
    if not files:
        raise hk.UserError("一页都没导出来")
    sheet = outdir / "总览.png"
    contact_sheet(files, sheet)
    print(f"已存：{outdir}（{len(files)} 张，第01页.png … 第{len(files):02d}页.png，宽 {a.width} 像素）")
    print(f"总览：{sheet}（所有页的缩略图，先看一眼有没有字跑版）")
    if f.suffix.lower() != ".pdf":
        print("用 LibreOffice 转的：字体和动画可能和 PowerPoint 里不一样，要求高就在 PowerPoint 里另存为 PDF 再导一次。")
    return 0


def cmd_word(a):
    f, title, pages, st = load(a)
    no_ph(pages)
    imgs = {}
    if a.images:
        d = Path(a.images).expanduser()
        if not d.is_dir():
            raise hk.UserError(f"--images 写 images 导出的文件夹（写的是 {d}）")
        for x in d.iterdir():
            m = re.search(r"(\d+)", x.stem)
            if m and x.suffix.lower() in (".png", ".jpg", ".jpeg"):
                imgs[int(m.group(1))] = x
    out = out_file(a.out, (f.parent if f else Path.cwd()) / f"逐页讲稿_{safe(title)}.docx")
    write_word(out, title, pages, st, a.speed, imgs)
    print(f"已存：{out}（开头一张时间表，之后一页 PPT 一页讲稿{'，带页面图' if imgs else ''}；14 号字，打印出来当提词稿）")
    return 0


def cmd_export(a):
    f, title, pages, st = load(a)
    no_ph(pages)
    if not st["chars"]:
        raise hk.UserError("讲稿里没有字，没东西可配音")
    if a.per_page:
        d = Path(a.out).expanduser() if a.out else (f.parent if f else Path.cwd()) / f"配音稿_{safe(title)}"
        if d.exists():
            d = hk.new_path(d)
        d.mkdir(parents=True)
        k = 0
        for p in pages:
            if p["say"]:
                (d / f"第{p['no']:02d}页.txt").write_text("\n".join(p["say"]) + "\n", encoding="utf-8")
                k += 1
        print(f"已存：{d}（{k} 个文件，一页一个；配好音一页一段，在 PPT 里每页插入对应的音频，设成自动播放、播完翻页）")
    else:
        out = out_file(a.out, (f.parent if f else Path.cwd()) / f"配音稿_{safe(title)}.txt")
        out.write_text("\n\n".join("\n".join(p["say"]) for p in pages if p["say"]) + "\n", encoding="utf-8")
        print(f"已存：{out}（一行一句，页和页之间空一行，配音时就是一个停顿；讲稿 {st['chars']} 字，约 {st['total'] / 60:.1f} 分钟）")
    left = list(dict.fromkeys(m.group(0) for p in pages for s in p["say"] for m in SYMBOL.finditer(PAUSE.sub("", s))))
    if left:
        print(f"注意：还有容易念错的「{'」「'.join(left[:5])}」，配音前改成字，或者在配音稿里写「字幕 => 念法」")
    print("配音用 hopkit-voiceover（收费，先报价）；想用自己的声音可以在那里克隆。做成竖屏短视频用 hopkit-slides-video。")
    return 0


def doctor():
    import docx  # noqa: F401
    import pptx
    import pypdfium2  # noqa: F401
    print(f"Python {sys.version.split()[0]}，python-pptx {pptx.__version__}，pypdfium2 有")
    o = find_office()
    print(f"LibreOffice：{'有（' + o + '）' if o else '没有（PPT 转图片要先另存为 PDF；读 PPT、写备注不受影响）'}")
    print("这个技能在本机运行，不联网、不用 Key。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="cv.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="出一个示例课件和一篇有问题的讲稿")
    c.add_argument("--out", help="存到哪个文件夹")
    c = s.add_parser("read", help="读 PPT，出逐页讲稿骨架")
    c.add_argument("file")
    c.add_argument("--minutes", type=float, help="想讲多久（分钟）")
    c.add_argument("--speed", type=float, default=SPEED, help="每秒讲几个字，默认 3.8")
    c.add_argument("--title")
    c.add_argument("--out", help="存成哪个文件")
    c = s.add_parser("images", help="PPT 或 PDF 导出每页图片和总览图")
    c.add_argument("file")
    c.add_argument("--width", type=int, default=1920, help="图片宽多少像素，默认 1920")
    c.add_argument("--out", help="存到哪个文件夹")
    for name, h in (("check", "检查讲稿"), ("notes", "把讲稿写进 PPT 备注（另存一份）"), ("word", "出逐页讲稿 Word"),
                    ("export", "出给配音用的纯讲稿")):
        c = s.add_parser(name, help=h)
        c.add_argument("file", nargs="?")
        c.add_argument("--text")
        c.add_argument("--speed", type=float, default=SPEED, help="每秒讲几个字，默认 3.8")
        if name in ("check", "notes"):
            c.add_argument("--pptx", required=name == "notes", help="对应的 PPT")
        if name == "check":
            c.add_argument("--minutes", type=float, help="目标分钟数")
        if name == "word":
            c.add_argument("--images", help="images 导出的文件夹，Word 里每页放图")
        if name == "export":
            c.add_argument("--per-page", action="store_true", help="一页一个文件")
        if name != "check":
            c.add_argument("--out")
    return hk.run(p, {"sample": cmd_sample, "read": cmd_read, "check": cmd_check, "notes": cmd_notes, "images": cmd_images,
                      "word": cmd_word, "export": cmd_export}, argv)


if __name__ == "__main__":
    sys.exit(main())
