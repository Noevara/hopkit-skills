"""照片说话·数字人口播：按类型出口播稿骨架（每段多少秒、多少字、说什么），检查口播稿
（开头钩子、一口气念不完的长句、书面语、数字和英文怎么念、站外导流、极限词、时长），
检查要用的照片（尺寸、清晰度、人脸、占比、位置、光线），出分镜表 Excel、字幕 srt 和配音纯文本。
不联网、不上传照片。合成说话视频和配音转到 hopkit-video-clip / hopkit-voiceover（收费）。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk
from dh_data import BOOKISH, DIVERT, HOMOPHONE, KINDS, LIMIT, PHOTO_RULES, SPEED

SUB_MAX = 16      # 一条字幕最多几个字
LONG = 26         # 一句超过几个字算一口气念不完
HOOK = 15         # 开场第一句最好不超过几个字
PARTICLES = "啊呢吧嘛呀哦哈"


# ---------- 小工具 ----------

def out_file(o, default):
    return hk.new_path(Path(o).expanduser() if o else Path.cwd() / default)


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s or "")[:24] or "口播稿"


def count(s):
    """口播字数：汉字、字母数字算 1，标点不算"""
    return len(re.findall(r"[0-9A-Za-z一-鿿]", s))


def fmt_t(x):
    m, s = divmod(max(0, round(x)), 60)
    return f"{m}:{s:02d}" if m else f"{round(x, 1)} 秒"


def srt_t(x):
    ms = max(0, round(x * 1000))
    h, ms = divmod(ms, 3600000)
    m, ms = divmod(ms, 60000)
    s, ms = divmod(ms, 1000)
    return f"{h:02d}:{m:02d}:{s:02d},{ms:03d}"


def get_kind(k):
    if k in KINDS:
        return k, KINDS[k]
    for name in KINDS:
        if k and (k in name or name in k):
            return name, KINDS[name]
    raise hk.UserError(f"类型写：{'、'.join(KINDS)}")


def sentences(text):
    return [x.strip() for x in re.split(r"[。！？!?；;\n]+", text) if x.strip()]


def paragraphs(text):
    """按 ## 段落名 切；(段名, 正文)"""
    ps, name, buf = [], None, []
    for line in text.splitlines():
        m = re.match(r"^#{1,3}\s*(.+?)\s*$", line)
        if m:
            if buf:
                ps.append((name or "正文", "\n".join(buf)))
            name, buf = m.group(1), []
        elif line.strip():
            buf.append(line.strip())
    if buf:
        ps.append((name or "正文", "\n".join(buf)))
    return ps


def read_text(p):
    return hk.read_text(Path(p).expanduser())


def load_script(a):
    if a.text:
        return "口播稿", a.text.replace("\\n", "\n")
    if not a.file:
        raise hk.UserError("给一个口播稿文件（md、txt、Word），或者用 --text 直接贴")
    f = hk.need_file(a.file, ".md", ".txt", ".docx")
    t = read_text(f)
    title = next((x.strip("# ").strip() for x in t.splitlines() if x.strip()), "口播稿")
    return title, t


# ---------- 出骨架 ----------

def script_md(kind, seconds, topic, to, facts):
    name, (desc, secs, tone, tail) = kind
    total = round(seconds * SPEED)
    topic = topic or "【写清楚要讲什么】"
    lines = [f"# 口播稿骨架：{topic}", "",
             f"类型：{name}（{desc}）　目标时长：{seconds} 秒　语速：每秒 {SPEED} 字　全文约 {total} 字", ""]
    if to:
        lines.append(f"称呼：{to}")
    if facts:
        lines.append("要讲进去的事实：" + "；".join(facts))
    lines += ["", "> 照骨架写：每句写一个信息，一句不超过 25 个字；写完跑 check。", ""]
    t = 0.0
    for n, ratio, what in secs:
        d = max(2.0, seconds * ratio)
        w = max(6, round(d * SPEED))
        lines += [f"## {n}（{fmt_t(t)}–{fmt_t(t + d)}，约 {w} 字）", "", f"- 这段要做的：{what}"]
        if n in ("开场钩子", "钩子", "开场", "打招呼", "是什么事"):
            lines.append("- 第一句把最狠的信息甩出来，不要「大家好」「今天给大家」开场")
        lines += ["", "（在这里写 1～3 句）", ""]
        t += d
    lines += [f"## 收尾要求", "", f"- {tail}", f"- 语气：{tone}", ""]
    return "\n".join(lines)


# ---------- 检查 ----------

def analyze(text, speed=SPEED):
    sents = sentences(re.sub(r"^#{1,3}.*$", "", text, flags=re.M))
    chars = sum(count(s) for s in sents)
    return {"chars": chars, "secs": chars / speed if speed else 0, "sents": sents,
            "n": len(sents), "avg": chars / len(sents) if sents else 0}


def check_script(text, kind, seconds=None, speed=SPEED, facts=None):
    issues = []   # (级别, 话)
    name, (_, secs, _, tail) = kind
    body = re.sub(r"^#{1,3}.*$", "", text, flags=re.M)
    ps = paragraphs(text)
    st = analyze(text, speed)
    if not st["chars"]:
        raise hk.UserError("稿子里没读出正文；给一个 md、txt 或 Word 文件，或者用 --text 直接贴")

    # 必改：没填的占位
    holes = sorted(set(re.findall(r"【[^】]{0,30}】|\[[^\]]{0,30}\]|＿+|××+", body)))
    if holes:
        issues.append(("✘", "还有没填的地方：" + "、".join(holes[:8]) + "，念出来会露馅"))

    # 开场
    first = next((s for s in st["sents"]), "")
    if first:
        if re.match(r"^(大家好|各位好|哈喽|hello|hi|今天给大家|今天我们来)", first, re.I):
            issues.append(("⚠", f"第一句是「{first[:12]}…」，数字人开口最容易划走，直接把冲突或好处说出来"))
        elif count(first) > HOOK:
            issues.append(("⚠", f"第一句 {count(first)} 个字，3 秒说不完；压到 {HOOK} 字以内"))
        elif not re.search(r"[0-9一二三四五六七八九十百千万]|别|不|竟然|居然|为什么|怎么|免费|错|亏|省钱", first):
            issues.append(("·", "第一句没有数字、冲突或提问，可以先给一个具体信息"))

    # 长句
    longs = [s for s in st["sents"] if count(s) > LONG]
    if longs:
        issues.append(("⚠", f"{len(longs)} 句超过 {LONG} 字，一口气念不完（最长 {count(max(longs, key=count))} 字）："
                             + "；".join(f"「{s[:16]}…」" for s in longs[:3])))

    # 书面语
    hits = [(k, v) for k, v in BOOKISH.items() if k in body]
    if hits:
        issues.append(("⚠", "书面语换成口语：" + "、".join(f"{k}→{v}" for k, v in hits[:6])))

    # 数字怎么念
    num = []
    for m in re.finditer(r"\d+(?:\.\d+)?%|\d{5,}|\d+\.\d+|\d{4}年|\d+/\d+", body):
        num.append(m.group())
    if num:
        issues.append(("·", "数字和符号先自己念一遍，确认不会念错：" + "、".join(dict.fromkeys(num))[:80]))

    # 符号、英文
    sym = sorted(set(re.findall(r"[~～^_#*\\/|<>{}@&+=，。！？；：“”‘’（）【】《》…—]+", body)))
    sym = [x for x in sym if x not in "，。！？；："]
    if sym:
        issues.append(("⚠", "这些符号念不出来，口播稿里去掉：" + " ".join(sym[:10])))
    en = sorted(set(re.findall(r"\b[A-Z]{2,}[0-9]*\b", body)))
    if en:
        issues.append(("·", "英文缩写确认念法（逐个字母还是连读）：" + "、".join(en[:8])))

    # 站外导流、极限词
    d = [w for w in DIVERT if w in body]
    if d:
        issues.append(("⚠", "平台不喜欢的导流说法：" + "、".join(d) + "；改成「主页」或直接不提"))
    # 「第一，把袋口理平」「第一步」是序号，不是极限词
    lim = [w for w in LIMIT if re.search(re.escape(w) + (r"(?![，,、步句天次时个分秒])" if w == "第一" else ""), body)]
    if lim:
        issues.append(("⚠", "极限词／不能承诺的说法：" + "、".join(lim) + "；换成可核实的说法"))

    # 同音歧义
    hp = [f"{k}（会被听成{v}）" for k, v in HOMOPHONE.items() if k in body]
    if hp:
        issues.append(("·", "容易听错的地方：" + "、".join(hp[:6])))

    # 语气词
    p = sum(body.count(x) for x in PARTICLES)
    if st["chars"] and p / st["chars"] > 0.06:
        issues.append(("⚠", f"「啊、呢、吧」这类语气词 {p} 个，占 {p / st['chars']:.0%}，听着油；删掉一半"))

    # 时长
    if seconds:
        ratio = st["secs"] / seconds
        if ratio > 1.25:
            issues.append(("⚠", f"约 {st['secs']:.0f} 秒，比目标 {seconds} 秒长 {st['chars'] - round(seconds * speed)} 字；删掉重复的"))
        elif ratio < 0.7:
            issues.append(("⚠", f"约 {st['secs']:.0f} 秒，比目标 {seconds} 秒短；补一个例子或细节"))
    else:
        issues.append(("·", f"没给目标时长；按每秒 {speed} 字，这条约 {st['secs']:.0f} 秒"))

    # 段落和类型
    if ps:
        names = [n for n, _ in ps]
        need = [n for n, _, _ in secs]
        miss = [n for n in need if not any(n in x or x in n for x in names)]
        if miss and len(ps) < len(need):
            issues.append(("⚠", "骨架里这几段没写：" + "、".join(miss)))
    if kind[0] in ("祝福寄语", "宠物拟人") and not re.search(r"你|您|妈妈|爸爸|宝贝|主人|铲屎官", body):
        issues.append(("·", "通篇没叫对方，祝福和宠物口吻里叫一声更像真人"))
    if kind[0] == "带货口播" and not re.search(r"元|块|折|赠|到手|库存|截止|今天|前\d", body):
        issues.append(("⚠", "带货口播没写价格、赠品或截止时间，观众不知道现在买图什么"))

    # 事实核对（忽略空格和标点：「19.9元」和「19.9 元」算对上）
    if facts:
        flat = lambda s: re.sub(r"[\s，。！？、；：,.;:!?]", "", s)
        miss = [f for f in facts if flat(f) not in flat(body)]
        if miss:
            issues.append(("⚠", "说好要讲的事实没写进去：" + "、".join(miss)))

    return issues, st, ps


def report(issues, st, ps, title, kind, seconds):
    print(f"【{title}】{kind[0]}　约 {st['chars']} 字　约 {st['secs']:.0f} 秒（每秒 {SPEED} 字）")
    if ps:
        print("段落：" + "　".join(f"{n} {count(t)} 字" for n, t in ps))
    print(f"句子：{st['n']} 句，平均 {st['avg']:.1f} 字")
    if issues:
        for lv, msg in issues:
            print(f"{lv} {msg}")
    else:
        print("✔ 没查出明显问题")
    if not any(lv == "✘" for lv, _ in issues):
        print("\n下一步：跑 board 出分镜表和字幕，export 出配音纯文本；合成说话视频转 hopkit-video-clip（收费，先报价）。")


# ---------- 照片检查 ----------

def pixels(im):
    """Pillow 14 起 getdata 改名 get_flattened_data，两种都认"""
    f = getattr(im, "get_flattened_data", None) or im.getdata
    return list(f())


def photo_report(img_path):
    from PIL import Image, ImageFilter, ImageOps
    f = hk.need_file(img_path)
    try:
        im = ImageOps.exif_transpose(Image.open(f)).convert("RGB")
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"打不开这张图（{type(e).__name__}）：{f.name}")
    w, h = im.size
    res = []
    g = im.convert("L")
    small = g.resize((min(w, 640), max(1, round(min(w, 640) * h / w))), Image.LANCZOS) if w > 640 else g
    px = pixels(small)
    mean = sum(px) / len(px)
    over = sum(1 for x in px if x >= 245) / len(px)
    under = sum(1 for x in px if x <= 20) / len(px)

    # 清晰度：拉普拉斯方差优先，没有 cv2 用边缘图方差
    sharp = None
    faces = []
    try:
        import cv2
        import numpy as np
        arr = np.array(small)
        sharp = float(cv2.Laplacian(arr, cv2.CV_64F).var())
        big = np.array(im)
        gray = cv2.cvtColor(big, cv2.COLOR_RGB2GRAY)
        cas = cv2.CascadeClassifier(cv2.data.haarcascades + "haarcascade_frontalface_default.xml")
        faces = list(cas.detectMultiScale(gray, 1.1, 5, minSize=(max(40, w // 20), max(40, w // 20))))
    except ImportError:
        e = small.filter(ImageFilter.FIND_EDGES)
        ep = pixels(e)
        m = sum(ep) / len(ep)
        sharp = sum((x - m) ** 2 for x in ep) / len(ep)

    ok = lambda b: "✔" if b else "✘"  # noqa: E731
    short = min(w, h)
    res.append((ok(short >= 720), f"尺寸 {w}×{h}" + ("；竖屏 1080×1920 最合适" if h >= w else "；横屏也能用，合成时按竖屏会裁")))
    res.append((ok(sharp >= (60 if faces else 100)), f"清晰度 {sharp:.0f}" + ("（够）" if sharp >= 100 else "（偏糊，换一张原图）")))
    if faces:
        x, y, fw, fh = max(faces, key=lambda r: r[2] * r[3])
        share = fh / h
        cx, cy = (x + fw / 2) / w, (y + fh / 2) / h
        res.append((ok(len(faces) == 1), f"人脸 {len(faces)} 张" + ("，正好" if len(faces) == 1 else "，合成时只认一张正脸")))
        res.append((ok(0.25 <= share <= 0.55), f"脸占画面高度 {share:.0%}" + ("，合适" if 0.25 <= share <= 0.55 else "；要 25%～55%")))
        res.append((ok(0.30 <= cx <= 0.70 and 0.15 <= cy <= 0.60), f"脸的位置 横向 {cx:.0%}、纵向 {cy:.0%}" + ("，居中偏上" if 0.30 <= cx <= 0.70 and 0.15 <= cy <= 0.60 else "；往中间偏上放")))
    else:
        res.append(("⚠", "没认出正脸：数字人合成要一张正对镜头、五官清楚的照片；侧脸、低头、戴墨镜都不行"))
    res.append((ok(0.25 <= mean / 255 <= 0.80 and over < 0.10 and under < 0.15),
                f"亮度平均 {mean:.0f}/255，过曝 {over:.0%}、欠曝 {under:.0%}" + ("；正常" if 0.25 <= mean / 255 <= 0.80 and over < 0.10 and under < 0.15 else "；换一张光更匀的")))
    return im, res, sharp, len(faces)


def cmd_photo(a):
    im, res, sharp, nf = photo_report(a.image)
    print(f"照片：{a.image}（{im.size[0]}×{im.size[1]}）\n")
    for mark, msg in res:
        print(f"{mark} {msg}")
    print("\n照片之外还要看（这些机器看不出来，自己确认）：")
    for _, good, bad in PHOTO_RULES[6:]:
        print(f"· {good}；{bad}")
    bad_n = sum(1 for m, _ in res if m == "✘")
    print("\n结论：" + ("可以拿去合成。" if bad_n == 0 else f"有 {bad_n} 项✘，先换一张或者修一下再合成。"))
    print("合成说话视频：hopkit-video-clip（收费，先报价）；配音：hopkit-voiceover（收费，先报价）。")
    if a.out:
        out = out_file(a.out, "照片检查.md")
        md = [f"# 照片检查：{Path(a.image).name}", ""] + [f"- {m} {t}" for m, t in res]
        md += ["", "## 机器看不出来、自己确认", ""] + [f"- {g}；{b}" for _, g, b in PHOTO_RULES[6:]]
        out.write_text("\n".join(md) + "\n", encoding="utf-8")
        print(f"\n已存：{out}")
    return 0


# ---------- 分镜、字幕、配音文本 ----------

def sub_chunks(say):
    out = []
    for s in sentences(say):
        while count(s) > SUB_MAX:
            cut = SUB_MAX
            while cut > SUB_MAX // 2 and s[cut - 1] not in "，、,：:":
                cut -= 1
            out.append(s[:cut].strip("，、,：: "))
            s = s[cut:].strip("，、,：: ")
        if s:
            out.append(s)
    return out


def time_table(ps, speed):
    """按段字数分配时间，返回 [(段名, 开始, 结束, 正文)]"""
    rows, t = [], 0.0
    for n, body in ps:
        d = count(body) / speed
        rows.append((n, t, t + d, body))
        t += d
    return rows


def cmd_board(a):
    title, text = load_script(a)
    ps = paragraphs(text)
    if not ps:
        raise hk.UserError("稿子里没读出正文；按「## 段名」分段，或者一行一句直接写")
    speed = a.speed or SPEED
    rows = time_table(ps, speed)
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    wb = Workbook()
    ws = wb.active
    ws.title = "分镜表"
    head = ["镜号", "时间", "时长(秒)", "段落", "画面／动作", "口播词", "字幕"]
    ws.append(head)
    thin = Side(style="thin", color="CCCCCC")
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2E6B4F")
        c.alignment = Alignment(horizontal="center", vertical="center")
    for i, (n, t0, t1, body) in enumerate(rows, 1):
        subs = " / ".join(sub_chunks(body))
        ws.append([i, f"{fmt_t(t0)}–{fmt_t(t1)}", round(t1 - t0, 1), n,
                   "数字人正面半身，口型随配音" if i == 1 else "同机位，可轻微推近", body, subs])
    widths = [6, 14, 9, 16, 26, 60, 46]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[chr(64 + i)].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    out = out_file(a.out, f"分镜表_{safe(title)}.xlsx")
    wb.save(str(out))
    print(f"已存：{out}（{len(rows)} 个镜头，共 {rows[-1][2]:.0f} 秒）")

    # 字幕
    subs, t, idx = [], 0.0, 1
    for _, _, _, body in rows:
        for s in sub_chunks(body):
            d = count(s) / speed
            subs.append((idx, t, t + d, s))
            idx, t = idx + 1, t + d
    if a.srt or a.out:
        srt = out_file(a.srt or str(out.with_suffix(".srt")), f"字幕_{safe(title)}.srt")
        lines = []
        for i, t0, t1, s in subs:
            lines += [str(i), f"{srt_t(t0)} --> {srt_t(t1)}", s, ""]
        srt.write_text("\n".join(lines), encoding="utf-8")
        print(f"已存：{srt}（{len(subs)} 条字幕）")
    return 0


def cmd_export(a):
    title, text = load_script(a)
    lines = [s for s in sentences(re.sub(r"^#{1,3}.*$", "", text, flags=re.M))]
    body = "\n".join(lines) + "\n"
    out = out_file(a.out, f"配音_{safe(title)}.txt")
    out.write_text(body, encoding="utf-8")
    print(f"已存：{out}（{len(lines)} 句，{count(body)} 字，约 {count(body) / (a.speed or SPEED):.0f} 秒）")
    print("拿去配音：hopkit-voiceover（收费，先报价）；用自己声音就照着念，不用这个文件。")
    return 0


# ---------- 示例、帮助 ----------

SAMPLE = """# 口播稿：这个迷你封口机

## 开场钩子
大家好，今天给大家介绍一款特别好用的产品，它采用了先进的加热技术，致力于为每一个家庭打造更便捷的生活体验。

## 痛点
每次吃不完的零食，袋子撕开了就只能用夹子夹，放两天就受潮，尤其是薯片，第二天就软了。

## 这是什么
就是一个巴掌大的封口机，装两节七号电池，按住三秒把袋口烫住。

## 怎么用
第一，把袋口理平。第二，夹住按住三秒。第三，松手就好了。

## 收尾
现在下单只要 19.9 元，还送两节电池，赶紧点击下方链接购买吧！
"""


def cmd_sample(a):
    out = out_file(a.out, "口播稿_示例.md")
    out.write_text(SAMPLE, encoding="utf-8")
    print(f"已存：{out}\n")
    print("这份示例故意写坏了，跑 check 看能查出什么：")
    print(f"  dh.py check {out} --kind 产品介绍 --seconds 30")
    return 0


def cmd_kinds(a):
    print(f"语速按每秒 {SPEED} 个字算（数字人比真人慢一点）。\n")
    for n, (desc, secs, tone, tail) in KINDS.items():
        print(f"【{n}】{desc}\n  段落：" + " → ".join(x[0] for x in secs))
        print(f"  语气：{tone}\n")
    print(f"照片要求：{PHOTO_RULES[0][1]}；{PHOTO_RULES[2][1]}；{PHOTO_RULES[3][1]}。跑 photo 检查一张照片。")
    return 0


def doctor():
    import docx
    import openpyxl
    from PIL import Image  # noqa: F401
    try:
        import cv2
        cv = f"opencv {cv2.__version__}（能查人脸）"
    except ImportError:
        cv = "没装 opencv，photo 只查尺寸和亮度（人脸查不了）"
    print(f"Python {sys.version.split()[0]}，python-docx {getattr(docx, '__version__', '?')}，"
          f"openpyxl {openpyxl.__version__}，{cv}")
    print("这个技能在本机运行，不联网、不上传照片、不用 Key。")
    print("合成说话视频、配音要调模型（hopkit-video-clip、hopkit-voiceover，收费，先报价）。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="dh.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    s.add_parser("kinds", help="列出口播类型、段落结构和照片要求")
    c = s.add_parser("script", help="出口播稿骨架")
    c.add_argument("topic", nargs="?", help="讲什么")
    c.add_argument("--kind", default="产品介绍")
    c.add_argument("--seconds", type=float, default=30, help="目标时长（秒），默认 30")
    c.add_argument("--to", help="称呼（祝福、宠物口播用）")
    c.add_argument("--facts", help="必须讲进去的事实，逗号分隔")
    c.add_argument("--out")
    c = s.add_parser("check", help="检查口播稿")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--kind", default="产品介绍")
    c.add_argument("--seconds", type=float)
    c.add_argument("--speed", type=float, default=SPEED)
    c.add_argument("--facts", help="说好要讲的事实，逗号分隔")
    c = s.add_parser("photo", help="检查要用的照片")
    c.add_argument("image")
    c.add_argument("--out", help="检查报告存成 md")
    c = s.add_parser("board", help="出分镜表 Excel 和字幕 srt")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--speed", type=float)
    c.add_argument("--out", help="Excel 存哪")
    c.add_argument("--srt", help="字幕存哪")
    c = s.add_parser("export", help="出配音用的纯文本")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--speed", type=float)
    c.add_argument("--out")
    c = s.add_parser("sample", help="出一份示例稿")
    c.add_argument("--out")
    return hk.run(p, {"kinds": cmd_kinds, "script": cmd_script, "check": cmd_check,
                      "photo": cmd_photo, "board": cmd_board, "export": cmd_export,
                      "sample": cmd_sample}, argv)


def cmd_script(a):
    kind = get_kind(a.kind)
    if not (5 <= a.seconds <= 600):
        raise hk.UserError("目标时长写 5～600 秒")
    facts = [x.strip() for x in re.split(r"[,，;；]", a.facts) if x.strip()] if a.facts else []
    md = script_md(kind, a.seconds, a.topic, a.to, facts)
    out = out_file(a.out, f"口播稿骨架_{kind[0]}_{safe(a.topic or '')}.md")
    out.write_text(md + "\n", encoding="utf-8")
    print(md)
    print(f"\n已存：{out}\n写完跑：dh.py check {out.name} --kind {kind[0]} --seconds {a.seconds:g}")
    return 0


def cmd_check(a):
    title, text = load_script(a)
    kind = get_kind(a.kind)
    facts = [x.strip() for x in re.split(r"[,，;；]", a.facts) if x.strip()] if a.facts else None
    issues, st, ps = check_script(text, kind, a.seconds, a.speed or SPEED, facts)
    report(issues, st, ps, title, kind, a.seconds)
    return 0


if __name__ == "__main__":
    sys.exit(main())
