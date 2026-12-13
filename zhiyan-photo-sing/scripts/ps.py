"""照片唱歌·宠物说话：给宠物、宝宝、朋友的照片配一段它自己唱的歌——出歌词骨架（几段、每句几个字、
副歌押哪个辙、同韵字），检查歌词（每句字数、押韵、不雅和忌讳词、隐私、平台禁词、没填的【】），
检查照片（尺寸、清晰度、人脸），出分镜表、字幕、配音纯文本和可打印的歌词卡。不联网、不上传照片。
把照片和歌词做成唱歌视频要调模型：hopkit-video-clip（画面）+ hopkit-song-writer（成歌），收费。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk

ZHE = {"发花": "a ia ua", "梭坡": "o e uo", "乜斜": "ie ve", "一七": "i v er", "姑苏": "u", "怀来": "ai uai",
       "灰堆": "ei uei", "遥条": "ao iao", "油求": "ou iou", "言前": "an ian uan van", "人辰": "en in uen vn",
       "江阳": "ang iang uang", "中东": "eng ing ong iong ueng"}
OF = {f: z for z, fs in ZHE.items() for f in fs.split()}
CHARS = {"发花": "家话下画花她妈大啦呀沙涯他", "梭坡": "歌河多我过火说错朵果窝着和坐", "乜斜": "夜月雪写叶街谢姐些蝶别学",
         "一七": "你里气起米意雨去地洗齐衣喜期", "姑苏": "路书树湖哭出读住舞福步护幕", "怀来": "来爱海开外快在白才带怀待",
         "灰堆": "飞回美岁归杯水谁对嘴追泪最陪", "遥条": "笑桥好跑高早少找要老抱到聊绕", "油求": "手走游秋头楼友口久后就留",
         "言前": "天年边见山安看圆暖眼变线伴甜", "人辰": "心人春们真云门问亲今林新深等", "江阳": "光阳长上房江香亮床窗望方忘想",
         "中东": "风中空星声行红冬东灯听重轻梦"}

WHO = {
    "宠物": ("猫狗照片配一首它自己唱的歌", ["名字", "品种或毛色", "一件常做的事（等饭、拆家、踩奶、追激光）", "一个口头禅或叫声"],
             "短句、欠揍、有梗；不装小孩说话"),
    "宝宝": ("宝宝照片配一首唱给他／她的歌", ["小名", "几个月大", "一件真发生过的小事", "最喜欢的东西"],
             "轻、慢、重复句多；不用「宝贝是天使」这种套话"),
    "纪念日": ("两个人或一家人的照片配一首纪念歌", ["称呼", "在一起多久", "一件具体的小事", "想去的地方"],
               "具体的事比形容词重要；不写太私密的内容"),
    "朋友": ("搞笑照片配一首损友歌", ["外号", "一件糗事", "一起做过的事", "怎么认识的"],
             "好笑但不伤人；不写别人的隐私和短处"),
}
BAD = ["死", "傻逼", "滚", "丑八怪", "废物", "去死", "有病", "智障", "贱"]
PLATFORM = ["加微信", "扫码", "私信", "扣1", "扣 1", "VX", "vx"]
EMPTY = ["梦想", "远方", "星辰", "大海", "时光", "岁月", "青春", "永远", "天使", "宝贝是", "最美"]


def count(s):
    return len(re.findall(r"[一-鿿]", s)) + len(re.findall(r"[A-Za-z]+", s))


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s or "")[:20] or "照片唱歌"


def out_file(o, default):
    return hk.new_path(Path(o).expanduser() if o else Path.cwd() / default)


def who_of(w):
    w = (w or "宠物").strip()
    if w in WHO:
        return w, WHO[w]
    for k, v in WHO.items():
        if k in w:
            return k, v
    return "宠物", WHO["宠物"]


def zhe_of(ch):
    from pypinyin import Style, pinyin
    f = pinyin(ch, style=Style.FINALS, strict=True, errors="ignore")
    return OF.get(f[-1][0]) if f and f[-1] else None


def last_han(s):
    h = re.findall(r"[一-鿿]", s)
    return h[-1] if h else ""


def sentences(text):
    return [x.strip() for x in re.split(r"[。！？!?；;\n]+", text) if x.strip()]


def sections(text):
    """按 [Verse]、## 主歌1 这类切：(段名, [句])"""
    ps, name, buf = [], None, []
    for line in text.splitlines():
        m = re.match(r"^\s*(?:#{1,4}\s*|\[|【)([^\]#】\n]{1,12})[\]】]?\s*$", line)
        if m and re.search(r"主歌|副歌|预副歌|桥段|尾声|Verse|Chorus|Bridge|Outro|Intro|前奏|间奏", m.group(1), re.I):
            if buf:
                ps.append((name or "正文", buf))
            name, buf = m.group(1).strip(), []
        elif line.strip() and not line.strip().startswith(">"):
            buf.append(line.strip())
    if buf:
        ps.append((name or "正文", buf))
    return ps


# ---------- 出歌词骨架 ----------

def lyric_md(who, name, secs_items, mood, per, zhe):
    desc, asks, tone = WHO[who]
    lines = [f"# 歌词骨架：{name or '【名字】'}", "",
             f"玩法：{desc}　语气：{tone}", "", f"每句 {per} 个字；副歌押「{zhe}」辙。", ""]
    if secs_items:
        lines.append("写进去的事：" + "；".join(secs_items))
    lines += ["", "> 一句写一件具体的事，用主人平时叫它的原话；写完跑 check。", ""]
    plan = [("主歌1", "叫名字、说它长什么样或在家里的样子", 4),
            ("副歌", "最想说的话，重复两遍也好记", 4),
            ("主歌2", "一件真实发生过的小事", 4),
            ("尾声", "一句收尾，留个梗", 2)]
    for sec, what, n in plan:
        lines += [f"## {sec}", "", f"- 写 {n} 句，每句 {per} 个字；{what}"]
        if sec == "副歌":
            lines.append(f"- 双数句句尾尽量押「{zhe}」辙，可以用：{'、'.join(CHARS[zhe][:10])}")
        lines += ["", "（写在这里）", ""]
    return "\n".join(lines)


# ---------- 检查 ----------

def check_lyric(text, per=7, zhe=None, name=None, items=None):
    issues = []
    body = text
    holes = sorted(set(re.findall(r"【[^】]{0,30}】|\[[^\]]{0,30}\]|××+", body)))
    if holes:
        issues.append(("✘", "还有没填的地方：" + "、".join(holes[:8])))
    ps = sections(text)
    if not ps:
        raise hk.UserError("没读出歌词；用 [Verse 1]、[Chorus] 或 ## 主歌1、## 副歌 分段，一行一句")
    total = 0
    for sec, lines in ps:
        ls = [x for x in lines if count(x)]
        total += sum(count(x) for x in ls)
        bad = [(i + 1, count(x), x) for i, x in enumerate(ls) if abs(count(x) - per) > 2]
        if bad:
            issues.append(("⚠", f"「{sec}」有 {len(bad)} 句字数和 {per} 差太多："
                                 + "；".join(f"第{i}句 {n} 字" for i, n, _ in bad[:3])))
        if re.search(r"副歌|chorus", sec, re.I) and len(ls) >= 2:
            tails = [zhe_of(last_han(x)) for x in ls]
            hit = [t for t in tails if t]
            if hit and len(set(hit)) > 1:
                z = zhe or max(set(hit), key=hit.count)
                issues.append(("⚠", f"「{sec}」句尾不太押韵（{'、'.join(x[-1] for x in ls[:4])}）；双数句尾换成{z}辙，"
                                     f"比如{'、'.join(CHARS.get(z, '')[:6])}"))
    if not total:
        raise hk.UserError("歌词里没读出字；一行一句写")
    badw = [w for w in BAD if w in body]
    if badw:
        issues.append(("⚠", "不雅或伤人的词：" + "、".join(badw) + "；公开的视频里换掉"))
    empty = [w for w in EMPTY if w in body]
    if empty:
        issues.append(("·", "空词堆砌：" + "、".join(empty) + "；换成一件具体的事"))
    if re.search(r"1[3-9]\d{9}|\d{3,4}弄|\d+栋|\d+号", body):
        issues.append(("⚠", "歌词里有手机号或门牌号；公开的视频里删掉"))
    plat = [w for w in PLATFORM if w in body]
    if plat:
        issues.append(("⚠", "平台不喜欢的说法：" + "、".join(plat)))
    if name and name not in body:
        issues.append(("⚠", f"通篇没叫「{name}」，唱起来不知道是写给谁的"))
    if items:
        miss = [x for x in items if x not in body]
        if miss:
            issues.append(("⚠", "说好要写的事没写进去：" + "、".join(miss)))
    return issues, ps, total


def report(issues, ps, total, who):
    print(f"{WHO[who][0]}　{len(ps)} 段，共 {total} 字")
    for sec, ls in ps:
        print(f"  {sec}：{len([x for x in ls if count(x)])} 句")
    for lv, msg in issues:
        print(f"{lv} {msg}")
    if not issues:
        print("✔ 没查出明显问题")
    if not any(lv == "✘" for lv, _ in issues):
        print("\n下一步：board 出分镜和字幕，export 出配音／唱歌用的纯歌词，card 出可打印的歌词卡。")
        print("要做成唱歌视频：hopkit-song-writer 成歌（收费）、hopkit-video-clip 让照片动起来（收费），先报价。")


# ---------- 照片 ----------

def cmd_photo(a):
    from PIL import Image, ImageFilter, ImageOps
    f = hk.need_file(a.image)
    try:
        im = ImageOps.exif_transpose(Image.open(f)).convert("RGB")
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"打不开这张图（{type(e).__name__}）：{f.name}")
    w, h = im.size
    g = im.convert("L")
    small = g.resize((min(w, 480), max(1, round(min(w, 480) * h / w))), Image.LANCZOS) if w > 480 else g
    px = list(getattr(small, "get_flattened_data", None) and small.get_flattened_data() or small.getdata())
    mean = sum(px) / len(px)
    e = small.filter(ImageFilter.FIND_EDGES)
    ep = list(getattr(e, "get_flattened_data", None) and e.get_flattened_data() or e.getdata())
    m = sum(ep) / len(ep)
    sharp = sum((x - m) ** 2 for x in ep) / len(ep)
    faces = []
    try:
        import cv2
        import numpy as np
        gray = cv2.cvtColor(np.array(im), cv2.COLOR_RGB2GRAY)
        cas = cv2.CascadeClassifier(cv2.data.haarcascades + "haarcascade_frontalface_default.xml")
        faces = list(cas.detectMultiScale(gray, 1.1, 5, minSize=(max(40, w // 20), max(40, h // 20))))
    except ImportError:
        pass
    ok = lambda b: "✔" if b else "⚠"  # noqa: E731
    print(f"照片：{a.image}（{w}×{h}）\n")
    print(f"{ok(min(w, h) >= 720)} 尺寸 {w}×{h}" + ("；竖屏 1080×1920 最合适" if min(w, h) < 720 else ""))
    print(f"{ok(sharp >= 80)} 清晰度 {sharp:.0f}" + ("（够）" if sharp >= 80 else "（偏糊，换原图）"))
    print(f"{ok(0.2 <= mean / 255 <= 0.9)} 亮度 {mean:.0f}/255")
    if faces:
        x, y, fw, fh = max(faces, key=lambda r: r[2] * r[3])
        print(f"{ok(fh / h >= 0.2)} 人脸 {len(faces)} 张，占画面高度 {fh / h:.0%}" + ("；合适" if fh / h >= 0.2 else "；再近一点"))
    else:
        print("· 没认出人脸（宠物、侧脸、背影都正常）；对象正面、眼睛朝镜头、脸不被挡住就行")
    print("\n机器看不出来的：对象要正面、眼睛清楚、嘴不被毛挡住；背景干净；多张照片光线一个样。")
    print("让照片动起来、唱起来：hopkit-video-clip（收费，先报价）。")
    return 0


# ---------- 分镜、字幕、配音、歌词卡 ----------

def sub_chunks(say, n=14):
    out, s = [], say
    while count(s) > n:
        cut = n
        while cut > n // 2 and s[cut - 1] not in "，、,：: ":
            cut -= 1
        out.append(s[:cut].strip("，、,：: "))
        s = s[cut:].strip("，、,：: ")
    if s:
        out.append(s)
    return out


def fmt_t(x):
    return f"{round(x, 1)} 秒"


def srt_t(x):
    ms = max(0, round(x * 1000))
    h, ms = divmod(ms, 3600000)
    m, ms = divmod(ms, 60000)
    s, ms = divmod(ms, 1000)
    return f"{h:02d}:{m:02d}:{s:02d},{ms:03d}"


def cmd_board(a):
    title, text = load(a)
    ps = sections(text)
    if not ps:
        raise hk.UserError("没读出歌词；用 ## 主歌1、## 副歌 分段")
    speed = a.speed or 3.6
    rows, t = [], 0.0
    for sec, ls in ps:
        body = "，".join(x for x in ls if count(x))
        d = count(body) / speed
        rows.append((sec, body, t, t + d))
        t += d
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    wb = Workbook()
    ws = wb.active
    ws.title = "分镜表"
    ws.append(["镜号", "时间", "段落", "画面", "歌词", "字幕"])
    thin = Side(style="thin", color="CCCCCC")
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2E6B4F")
        c.alignment = Alignment(horizontal="center", vertical="center")
    for i, (sec, body, t0, t1) in enumerate(rows, 1):
        ws.append([i, f"{fmt_t(t0)}–{fmt_t(t1)}", sec,
                   "正面特写，嘴部微动" if i == 1 else "同机位，可放大或换一张照片", body, " / ".join(sub_chunks(body))])
    for col, w in zip("ABCDEF", [6, 16, 12, 30, 60, 44]):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    out = out_file(a.out, f"分镜表_{safe(title)}.xlsx")
    wb.save(str(out))
    print(f"已存：{out}（{len(rows)} 段，约 {t:.0f} 秒）")
    srt = out_file(a.srt or str(out.with_suffix(".srt")), f"字幕_{safe(title)}.srt")
    subs, tt, idx = [], 0.0, 1
    for _, body, _, _ in rows:
        for s in sub_chunks(body):
            d = count(s) / speed
            subs.append((idx, tt, tt + d, s))
            idx, tt = idx + 1, tt + d
    lines = []
    for i, t0, t1, s in subs:
        lines += [str(i), f"{srt_t(t0)} --> {srt_t(t1)}", s, ""]
    srt.write_text("\n".join(lines), encoding="utf-8")
    print(f"已存：{srt}（{len(subs)} 条字幕）")
    return 0


def cmd_export(a):
    title, text = load(a)
    lines = []
    for sec, ls in sections(text):
        for x in ls:
            if count(x):
                lines.append(f"[{sec}] {x}" if a.tags else x)
    out = out_file(a.out, f"歌词_{safe(title)}.txt")
    out.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"已存：{out}（{len(lines)} 句）")
    print("做成歌：hopkit-song-writer（收费，先报价）；只要配音念出来：hopkit-voiceover。")
    return 0


def cmd_card(a):
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
    title, text = load(a)
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.6)
    sec.top_margin = sec.bottom_margin = Cm(2.4)
    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    st.font.size = Pt(13)

    def put(p, t, size=None, bold=False, color=None, font=None):
        r = p.add_run(t)
        r.bold = bold
        if size:
            r.font.size = Pt(size)
        if color:
            r.font.color.rgb = RGBColor.from_string(color)
        if font:
            r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    put(p, title, 20, True, font="黑体")
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    put(p, "照片唱歌 · 歌词卡", 10, color="888888")
    doc.add_paragraph()
    for sec_name, ls in sections(text):
        p = doc.add_paragraph()
        put(p, sec_name, 12, True, "2E6B4F", "黑体")
        for x in ls:
            if count(x):
                q = doc.add_paragraph()
                q.paragraph_format.line_spacing = 1.6
                put(q, x, 14)
        doc.add_paragraph()
    out = out_file(a.out, f"歌词卡_{safe(title)}.docx")
    doc.save(str(out))
    print(f"已存：{out}")
    return 0


def load(a):
    if a.text:
        return "照片唱歌", a.text.replace("\\n", "\n")
    if not a.file:
        raise hk.UserError("给一个歌词文件（md、txt、Word），或者用 --text 直接贴")
    f = hk.need_file(a.file, ".md", ".txt", ".docx")
    t = hk.read_text(f)
    title = next((x.strip("# ").strip() for x in t.splitlines() if x.strip()), "照片唱歌")
    return title, t


SAMPLE = """# 歌词骨架：咪咪

## 主歌1
我家有只大橘猫
每天睡在沙发角
听见开罐头的声
跑得比谁都快呀

## 副歌
咪咪咪咪你快来
今天晚上有罐头
咪咪咪咪你别跑
让我摸摸你的头

## 主歌2
昨天打翻了花瓶
还装作什么都没发生
躲在窗帘的后面
露出半条尾巴

## 尾声
咪咪最可爱
"""


def cmd_sample(a):
    out = out_file(a.out, "歌词_示例.md")
    out.write_text(SAMPLE, encoding="utf-8")
    print(f"已存：{out}\n这份故意写得不齐，跑 check 看能查出什么：\n  ps.py check {out.name} --who 宠物 --name 咪咪 --per 7")
    return 0


def cmd_who(a):
    for k, (desc, asks, tone) in WHO.items():
        print(f"【{k}】{desc}\n  要先问：{'、'.join(asks)}\n  语气：{tone}\n")
    return 0


def doctor():
    import docx
    import openpyxl
    from PIL import Image  # noqa: F401
    try:
        import pypinyin
        py = f"pypinyin {pypinyin.__version__}（能判押韵）"
    except ImportError:
        py = "没装 pypinyin，押韵只按句尾字粗看"
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}，openpyxl {openpyxl.__version__}，{py}")
    print("这个技能在本机运行，不联网、不上传照片、不用 Key。")
    print("做成唱歌视频、让照片动起来要调模型（hopkit-song-writer、hopkit-video-clip，收费，先报价）。\n结论：可以用。")
    return 0


def cmd_lyric(a):
    who = who_of(a.who)[0]
    if not (3 <= a.per <= 12):
        raise hk.UserError("每句字数写 3～12")
    zhe = (a.zhe or "").replace("辙", "") or "遥条"
    if zhe not in ZHE:
        raise hk.UserError(f"--zhe 写十三辙之一：{'、'.join(ZHE)}")
    items = [x.strip() for x in re.split(r"[,，;；]", a.items) if x.strip()] if a.items else []
    md = lyric_md(who, a.name, items, a.mood, a.per, zhe)
    out = out_file(a.out, f"歌词骨架_{safe(a.name or who)}.md")
    out.write_text(md + "\n", encoding="utf-8")
    print(md)
    print(f"\n已存：{out}")
    return 0


def cmd_check(a):
    title, text = load(a)
    items = [x.strip() for x in re.split(r"[,，;；]", a.items) if x.strip()] if a.items else None
    issues, ps, total = check_lyric(text, a.per, a.zhe, a.name, items)
    report(issues, ps, total, who_of(a.who)[0])
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="ps.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    s.add_parser("who", help="四种玩法各要问什么、什么语气")
    c = s.add_parser("lyric", help="出歌词骨架")
    c.add_argument("--who", default="宠物")
    c.add_argument("--name", help="对象的名字")
    c.add_argument("--items", help="要写进去的事，逗号分隔")
    c.add_argument("--mood", help="想要的感觉")
    c.add_argument("--per", type=int, default=7, help="每句几个字，默认 7")
    c.add_argument("--zhe", help="副歌押哪个辙")
    c.add_argument("--out")
    c = s.add_parser("check", help="检查歌词")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--who", default="宠物")
    c.add_argument("--name")
    c.add_argument("--items")
    c.add_argument("--per", type=int, default=7)
    c.add_argument("--zhe")
    c = s.add_parser("photo", help="检查照片")
    c.add_argument("image")
    c = s.add_parser("board", help="出分镜表 Excel 和字幕")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--speed", type=float)
    c.add_argument("--out")
    c.add_argument("--srt")
    c = s.add_parser("export", help="出唱歌用的纯歌词")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--tags", action="store_true", help="每句前面留 [段名]")
    c.add_argument("--out")
    c = s.add_parser("card", help="出可打印的歌词卡 Word")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--out")
    c = s.add_parser("sample", help="出一份示例歌词")
    c.add_argument("--out")
    return hk.run(p, {"who": cmd_who, "lyric": cmd_lyric, "check": cmd_check, "photo": cmd_photo,
                      "board": cmd_board, "export": cmd_export, "card": cmd_card, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
