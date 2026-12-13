"""解梦·周公解梦：说一个梦，按本机词典找出梦里的东西（掉牙、被追、蛇、考试、去世的亲人…），
给出民间老说法、心理角度的常见解读和一个可以想一想的问题；能出一张分享卡片，记梦境日记、看最近常梦到什么。
只供娱乐：不说吉凶、不吓人、不推销「破解」。不联网、不要 Key、免费。"""
from __future__ import annotations

import argparse
import datetime as dt
import os
import re
import sys
from pathlib import Path

import dream_rules as R
import hk_route as hk

FONTS = [r"AlibabaPuHuiTi.*-(85-Bold|75-SemiBold|65-Medium)", r"(SourceHanSans|NotoSansCJK|NotoSansSC).*(Bold|Medium)",
         r"HarmonyOS_Sans_SC_(Bold|Medium)", r"MiSans-(Bold|Semibold|Medium)", r"wqy-(zenhei|microhei)", r"STHeiti Medium",
         r"Hiragino Sans GB", r"msyhbd", r"msyh\.", r"simhei", r"PingFang"]
# 这些词里有单字关键词，但意思不相干，先遮掉
IGNORE = ("大家", "人家", "自家", "全家人", "家里人说", "出门", "门口", "马上", "马路", "牛奶", "牛逼", "花钱", "上海", "海南",
          "血压", "笑话", "水平", "薪水", "口水", "热水器", "火锅", "鬼子", "龙虾", "车站", "鞋店", "刀口", "钱包丢")
WEEK = "一二三四五六日"
_path = {}
_font = {}


def font_dirs():
    home = Path.home()
    win = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    local = Path(os.environ.get("LOCALAPPDATA", str(home))) / "Microsoft" / "Windows" / "Fonts"
    return [Path("/System/Library/Fonts"), Path("/Library/Fonts"), home / "Library" / "Fonts", win, local,
            Path("/usr/share/fonts"), Path("/usr/local/share/fonts"), home / ".local" / "share" / "fonts", home / ".fonts"]


def find_font(custom=None):
    if "f" in _path:
        return _path["f"]
    if custom:
        f = Path(custom).expanduser()
        if not f.exists():
            raise hk.UserError(f"字体文件不存在：{f}")
        _path["f"] = (str(f), 0)
        return _path["f"]
    files = []
    for d in font_dirs():
        if d.is_dir():
            try:
                files += [p for p in d.rglob("*") if p.suffix.lower() in (".ttf", ".ttc", ".otf")]
            except OSError:
                pass
    for pat in FONTS:
        for p in sorted(files, key=lambda x: x.name):
            if re.search(pat, p.name):
                idx = 2 if ("NotoSansCJK" in p.name and p.suffix.lower() == ".ttc") else 0
                _path["f"] = (str(p), idx)
                return _path["f"]
    _path["f"] = None
    return None


def font(px):
    from PIL import ImageFont
    key = max(8, int(px))
    if key not in _font:
        hit = find_font()
        if not hit:
            raise hk.UserError("电脑上没找到中文字体，用 --font 指定一个 .ttf / .ttc / .otf 字体文件")
        _font[key] = ImageFont.truetype(hit[0], key, index=hit[1])
    return _font[key]


# ---------- 解梦 ----------
def get_text(s):
    if not s:
        raise hk.UserError("说说梦到了什么，比如：look \"梦见被狗追，跑不动\"")
    p = Path(s).expanduser()
    if len(s) < 200 and p.suffix.lower() in (".txt", ".md", ".docx") and p.exists():
        return hk.read_text(p).strip()
    return s.strip()


def match(text):
    """找出梦里的东西：[(关键词, 条目)]，长词优先、不重叠"""
    t = text
    for w in IGNORE:
        t = t.replace(w, "□" * len(w))
    cands = []
    for e in R.DREAMS:
        for k in e[0].split("|"):
            if "~" in k:
                x, y = k.split("~")
                for m in re.finditer(re.escape(x) + r"[^，。！？,.!?\n]{0,8}?" + re.escape(y), t):
                    cands.append((m.start(), m.end(), e[0].split("|")[0], e,
                                  set(range(m.start(), m.start() + len(x))) | set(range(m.end() - len(y), m.end()))))
                continue
            start = 0
            while True:
                i = t.find(k, start)
                if i < 0:
                    break
                show = k if len(k) <= 4 else e[0].split("|")[0]
                cands.append((i, i + len(k), show, e, set(range(i, i + len(k)))))
                start = i + 1
    cands.sort(key=lambda c: (-(c[1] - c[0]), c[0]))
    used, hits, seen = set(), [], set()
    for a, b, k, e, span in cands:
        if span & used:
            continue
        used |= span
        if id(e) in seen:
            continue
        seen.add(id(e))
        hits.append((a, k, e))
    hits.sort(key=lambda h: h[0])
    return [(k, e) for _, k, e in hits]


def moods(text):
    return [(name, note) for name, words, note in R.MOODS if any(w in text for w in words)]


def crisis(text):
    return any(w in text for w in R.CRISIS)


def sleep_trouble(text):
    return any(w in text for w in R.SLEEP)


def title_of(text, hits):
    if hits:
        return "梦见" + "、".join(k for k, _ in hits[:3])
    t = re.sub(r"\s+", "", text)
    return (t[:14] + "…") if len(t) > 15 else t


def reading(text, limit=4):
    hits = match(text)
    return {"hits": hits[:limit], "more": hits[limit:], "moods": moods(text), "crisis": crisis(text),
            "sleep": sleep_trouble(text), "title": title_of(text, hits)}


def show(text, r):
    if r["crisis"]:
        print("先不解梦了。你提到了不想活之类的念头，这比梦重要得多。")
        print("可以马上找人说说：" + R.HOTLINE + "。也可以告诉一个信得过的家人或朋友，你不用一个人扛。")
        return
    print(f"【{r['title']}】\n")
    if not r["hits"]:
        print("词典里没找到梦里的具体东西。说说梦里有什么人、什么东西、在哪儿、你在做什么，能解得更细；")
        print("比如：「梦见在老家被狗追，跑不动，吓醒了」。\n")
    for k, (keys, cat, folk, psy, ask) in r["hits"]:
        print(f"◆ {k}")
        print(f"  老说法：{folk}")
        print(f"  心理角度：{psy}")
        print(f"  想一想：{ask}\n")
    if r["more"]:
        print("梦里还有：" + "、".join(k for k, _ in r["more"]) + "（look 只写这一段可以单看）\n")
    for name, note in r["moods"]:
        print(f"◇ 梦里的感受（{name}）：{note}")
    if r["sleep"]:
        print("\n◇ 你说常做噩梦或睡不好：试试固定作息、睡前一小时放下手机、别喝咖啡浓茶；"
              "持续两三周以上影响白天精神，去医院的睡眠科或心理科看看，这很常见也有办法。")
    print("\n" + R.TIP)


def cmd_look(a):
    text = get_text(" ".join(a.text))
    r = reading(text)
    show(text, r)
    if a.card and not r["crisis"]:
        path = make_card(text, r, a)
        print(f"\n分享卡片：{path}")
    return 0


# ---------- 卡片 ----------
def wrap(text, px, max_w):
    f = font(px)
    lines, cur = [], ""
    for ch in text:
        if ch == "\n":
            lines.append(cur)
            cur = ""
            continue
        if f.getlength(cur + ch) > max_w and cur:
            if ch in "，。、；：！？）」』…" and len(cur) > 1:
                lines.append(cur[:-1])
                cur = cur[-1] + ch
            else:
                lines.append(cur)
                cur = ch
        else:
            cur += ch
    if cur:
        lines.append(cur)
    return lines


def make_card(text, r, a):
    import random

    from PIL import Image, ImageDraw
    find_font(a.font)
    W, x0 = 1080, 80
    title = wrap(r["title"], 64, W - 2 * x0 - 120)[:2]
    quote = re.sub(r"\s+", " ", text)
    quote = quote if len(quote) <= 60 else quote[:58] + "…"
    qlines = wrap("「" + quote + "」", 34, W - 2 * x0)[:3]
    box_top = 120 + 84 * len(title) + 10 + 50 * len(qlines) + 30
    body = []
    for k, (keys, cat, folk, psy, ask) in r["hits"][:3]:
        body.append(("h", k))
        body.append(("t", "老说法：" + folk))
        body.append(("t", "心理角度：" + psy))
    if not body:
        body.append(("t", "梦里没认出具体的东西。梦多半是大脑在整理白天的事和情绪。"))
    if r["hits"]:
        body.append(("q", "想一想：" + r["hits"][0][1][4]))
    lines = []
    for kind, s in body:
        px = 40 if kind == "h" else 31
        for ln in wrap(s, px, W - 2 * x0 - 60):
            lines.append((kind, ln, px))
        lines.append(("gap", "", 14))
    if lines and lines[-1][0] == "gap":
        lines.pop()
    room = 1440 - 160 - box_top - 60
    total, keep = 0, []
    for ln in lines:
        h = ln[2] + (14 if ln[0] != "gap" else 0)
        if total + h > room:
            break
        keep.append(ln)
        total += h
    box_bot = box_top + total + 50
    H = min(1440, max(1080, box_bot + 200))
    img = Image.new("RGB", (W, H))
    d = ImageDraw.Draw(img)
    top, bot = (24, 28, 64), (78, 56, 120)
    for y in range(H):
        k = y / H
        d.line([(0, y), (W, y)], fill=tuple(int(top[i] + (bot[i] - top[i]) * k) for i in range(3)))
    # 星星避开标题、引文和白框
    tw = max([font(64).getlength(t) for t in title] + [font(34).getlength(q) for q in qlines] + [0])
    text_box = (x0 - 20, 100, x0 + tw + 20, box_top - 10)
    rnd = random.Random(len(text))
    n = 0
    while n < 80:
        x, y, s = rnd.randint(0, W), rnd.randint(0, H), rnd.choice((1, 1, 2, 2, 3))
        if text_box[0] <= x <= text_box[2] and text_box[1] <= y <= text_box[3]:
            continue
        if x0 - 40 <= x <= W - x0 + 40 and box_top - 10 <= y <= box_bot + 10:
            continue
        if y > H - 130:
            continue
        n += 1
        light = 255 if y < H * 0.5 else 200
        d.ellipse([x - s, y - s, x + s, y + s], fill=(light, light, int(light * 0.94)))
    d.ellipse([820, 70, 960, 210], fill=(255, 236, 170))
    d.ellipse([790, 52, 930, 192], fill=top)
    y = 120
    for line in title:
        d.text((x0, y), line, font=font(64), fill=(255, 244, 214))
        y += 84
    y += 10
    for line in qlines:
        d.text((x0, y), line, font=font(34), fill=(200, 196, 230))
        y += 50
    d.rounded_rectangle([x0 - 30, box_top, W - x0 + 30, box_bot], radius=28, fill=(255, 255, 255))
    yy = box_top + 30
    for kind, ln, px in keep:
        if kind == "gap":
            yy += px
            continue
        color = {"h": (90, 60, 150), "t": (60, 60, 72), "q": (176, 96, 60)}[kind]
        d.text((x0, yy), ln, font=font(px), fill=color)
        yy += px + 14
    tip = "只供娱乐 · 梦不预示吉凶"
    d.text(((W - font(28).getlength(tip)) / 2, H - 100), tip, font=font(28), fill=(220, 214, 240))
    out = Path(a.out).expanduser() if a.out else Path(f"解梦-{safe(r['title'])}.png")
    out = hk.new_path(out)
    img.save(str(out))
    return out


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s)[:20] or "梦"


# ---------- 梦境日记 ----------
ENTRY_RX = re.compile(r"^## (\d{4}-\d{2}-\d{2})", re.M)


def cmd_note(a):
    text = get_text(" ".join(a.text))
    day = dt.date.fromisoformat(a.date) if a.date else dt.date.today()
    r = reading(text, limit=10)
    f = Path(a.diary).expanduser()
    new = not f.exists()
    tags = "、".join(dict.fromkeys(e[0].split("|")[0] for _, e in r["hits"])) or "（没认出）"
    feel = "、".join(n for n, _ in r["moods"]) or "（没写）"
    block = (f"\n## {day} 星期{WEEK[day.weekday()]}\n\n{text}\n\n- 梦里有：{tags}\n- 感受：{feel}\n")
    with f.open("a", encoding="utf-8") as fh:
        if new:
            fh.write("# 梦境日记\n\n醒来就记，记得越细越好：人、地方、东西、你在做什么、什么感受。\n")
        fh.write(block)
    print(f"记下了（{day}）：{tags}；感受：{feel}")
    print(f"日记：{f}")
    if r["crisis"]:
        print("\n你提到了不想活之类的念头，先找人说说：" + R.HOTLINE)
    else:
        n = len(ENTRY_RX.findall(f.read_text(encoding="utf-8")))
        print(f"一共 {n} 篇。记满一两周用 review 看看最近常梦到什么。")
    return 0


def parse_diary(f):
    text = f.read_text(encoding="utf-8")
    parts = ENTRY_RX.split(text)
    out = []
    for i in range(1, len(parts) - 1, 2):
        body = re.sub(r"\n- (梦里有|感受)：.*", "", parts[i + 1].split("\n", 1)[-1]).strip()
        try:
            out.append((dt.date.fromisoformat(parts[i]), body))
        except ValueError:
            continue
    return out


def cmd_review(a):
    f = hk.need_file(a.diary, ".md", ".txt")
    items = parse_diary(f)
    if a.days:
        since = dt.date.today() - dt.timedelta(days=a.days)
        items = [x for x in items if x[0] >= since]
    if not items:
        raise hk.UserError("日记里没找到记录（每篇用「## 2026-12-01」开头），先用 note 记几篇")
    from collections import Counter
    sym, cat, feel = Counter(), Counter(), Counter()
    bad = 0
    for day, body in items:
        hits = match(body)
        for k, e in hits:
            sym[e[0].split("|")[0]] += 1
            cat[e[1]] += 1
        ms = [n for n, _ in moods(body)]
        feel.update(ms)
        if any(m in ("害怕", "着急", "难过") for m in ms):
            bad += 1
    print(f"{items[0][0]} ~ {items[-1][0]}，共 {len(items)} 个梦\n")
    if sym:
        print("最常梦到：" + "、".join(f"{k} {v} 次" for k, v in sym.most_common(6)))
        print("类别：" + "、".join(f"{k} {v}" for k, v in cat.most_common()))
    if feel:
        print("感受：" + "、".join(f"{k} {v}" for k, v in feel.most_common()))
    print(f"不舒服的梦（害怕、着急、难过）：{bad} 个，占 {bad * 100 // len(items)}%")
    top = [k for k, v in sym.most_common(3) if v >= 2]
    if top:
        print("\n反复出现的：" + "、".join(top))
        for k in top:
            e = next(x for x in R.DREAMS if x[0].split("|")[0] == k)
            print(f"  {k}：{e[3]}\n    想一想：{e[4]}")
        print("\n同一个东西反复出现，往往和一件还没放下的事有关，比解它「吉不吉」更值得想想。")
    if len(items) >= 5 and bad * 10 >= len(items) * 6:
        print("\n△ 大半是不舒服的梦。最近压力可能有点大：规律作息、睡前放松、找人聊聊；"
              "如果持续好几周、白天没精神，去医院睡眠科或心理科看看。")
    print("\n" + R.TIP)
    return 0


# ---------- 其他 ----------
def cmd_words(a):
    cats = {}
    for keys, cat, *_ in R.DREAMS:
        cats.setdefault(cat, []).append(keys.split("|")[0])
    for c, ks in cats.items():
        if a.cat and a.cat not in c:
            continue
        print(f"{c}（{len(ks)}）：" + "、".join(ks))
    print(f"\n词典共 {len(R.DREAMS)} 条，每条还有好几个说法（比如「掉牙」也认「牙齿松」「牙碎」）。")
    return 0


SAMPLE = ["梦见牙齿一颗一颗掉下来，我拼命想按回去，吓醒了",
          "梦见被一条大狗追，腿软跑不动，后来躲进了小时候的老家",
          "梦见去世的奶奶来看我，给我煮了一碗面，醒来哭了",
          "又梦见高考，卷子一道题都不会做，铃声响了特别着急",
          "梦见自己会飞，从楼顶飞到海边，特别开心"]


def cmd_sample(a):
    folder = Path(a.out or "解梦示例").expanduser()
    folder.mkdir(parents=True, exist_ok=True)
    f = folder / "梦境日记.md"
    if f.exists():
        f.unlink()
    today = dt.date.today()
    with f.open("w", encoding="utf-8") as fh:
        fh.write("# 梦境日记\n")
        for i, s in enumerate(SAMPLE):
            day = today - dt.timedelta(days=len(SAMPLE) - i)
            fh.write(f"\n## {day} 星期{WEEK[day.weekday()]}\n\n{s}\n")
    print(f"示例日记：{f}（5 个梦）")
    print(f'试一下：look "{SAMPLE[0]}" --card　｜　review "{f}"')
    return 0


def doctor():
    import PIL
    print(f"Python {sys.version.split()[0]}，Pillow {PIL.__version__}")
    hit = find_font()
    print("中文字体：" + (hit[0] if hit else "没找到（出卡片要 --font 指定字体）"))
    print(f"词典：{len(R.DREAMS)} 条，{sum(len(e[0].split('|')) for e in R.DREAMS)} 个说法")
    print("这个技能不联网、不用 Key。解梦只供娱乐。")
    print("结论：可以用。" if hit else "结论：能解梦，出卡片要先装中文字体或用 --font。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="dream.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("look", help="解一个梦")
    c.add_argument("text", nargs="+", help="梦的内容，或 .txt / .md / .docx 文件")
    c.add_argument("--card", action="store_true", help="出一张分享卡片 PNG")
    c.add_argument("--font", help="字体文件路径")
    c.add_argument("--out", help="卡片存到哪（.png）")
    c = s.add_parser("note", help="记进梦境日记")
    c.add_argument("text", nargs="+")
    c.add_argument("--date", help="哪天的梦，默认今天，写成 2026-12-01")
    c.add_argument("--diary", default="梦境日记.md", help="日记文件，默认 梦境日记.md")
    c = s.add_parser("review", help="看梦境日记里常梦到什么")
    c.add_argument("diary", nargs="?", default="梦境日记.md")
    c.add_argument("--days", type=int, help="只看最近几天")
    c = s.add_parser("words", help="词典里有哪些")
    c.add_argument("cat", nargs="?", help="身体、动作、人、动物、自然、地方、东西")
    c = s.add_parser("sample", help="出示例梦境日记")
    c.add_argument("--out")
    return hk.run(p, {"look": cmd_look, "note": cmd_note, "review": cmd_review, "words": cmd_words,
                      "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
