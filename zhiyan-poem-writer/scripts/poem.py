"""藏头诗、写诗：核对藏头字、押韵（中华新韵）、平仄格律（五绝七绝五律七律），出竖排诗笺图。诗由 AI 写，程序只核对和排版。"""
from __future__ import annotations

import argparse
import glob
import os
import random
import re
import sys
import zlib
from pathlib import Path

import hk_route as hk
import poem_rules as R

SPLIT = re.compile(r"[，,。.！!？?；;、：:\s\n]+")
HAN = re.compile(r"[一-鿿㐀-䶿]")
ZCS = ("zh", "ch", "sh", "r", "z", "c", "s")
INITIALS = ("zh", "ch", "sh", "b", "p", "m", "f", "d", "t", "n", "l", "g", "k", "h", "j", "q", "x", "r", "z", "c",
            "s", "y", "w")
YW = {"ya": "ia", "ye": "ie", "yao": "iao", "you": "iou", "yan": "ian", "yin": "in", "yang": "iang", "ying": "ing",
      "yong": "iong", "yi": "i", "yu": "v", "yue": "ve", "yuan": "van", "yun": "vn", "wa": "ua", "wo": "uo",
      "wai": "uai", "wei": "uei", "wan": "uan", "wen": "uen", "wang": "uang", "weng": "ueng", "wu": "u"}


# ---------- 读音 ----------
def final_of(py):
    """不带声调的拼音 → 韵母（ü 写成 v）"""
    p = py.replace("ü", "v")
    if p in YW:
        return YW[p]
    if p in ("er", "r"):
        return "er"
    ini = next((i for i in INITIALS if p.startswith(i)), "")
    f = p[len(ini):]
    if ini in ("j", "q", "x") and f.startswith("u"):
        f = "v" + f[1:]
    if f == "i" and ini in ZCS:
        return "-i"
    return {"iu": "iou", "ui": "uei", "un": "uen" if ini not in ("j", "q", "x") else "vn", "ue": "ve"}.get(f, f)


def readings(text, old=False):
    """每个字：(字, 带调拼音, 平/仄, 韵部, 提示)"""
    from pypinyin import Style, pinyin
    ctx = pinyin(text, style=Style.TONE3, neutral_tone_with_five=True)
    out = []
    for ch, py in zip(text, ctx):
        p = py[0]
        t = p[-1] if p[-1].isdigit() else "5"
        bare = re.sub(r"\d", "", p)
        pz = "平" if t in "12" else "仄"
        note = ""
        if ch in R.POLY:
            note = f"多音字，按 {p} 算{pz}"
        if ch in R.RU and pz == "平":
            if old:
                pz, note = "仄", "旧读入声，按平水韵算仄"
            else:
                note = note or "旧读入声，平水韵里算仄"
        out.append((ch, p, pz, R.GROUPS.get(final_of(bare), "?"), note))
    return out


def alts(ch):
    """一个字的所有读音：[(带调拼音, 平/仄, 韵部)]"""
    from pypinyin import Style, pinyin
    out = []
    for p in pinyin(ch, style=Style.TONE3, heteronym=True, neutral_tone_with_five=True)[0]:
        t = p[-1] if p[-1].isdigit() else "5"
        out.append((p, "平" if t in "12" else "仄", R.GROUPS.get(final_of(re.sub(r"\d", "", p)), "?")))
    return out


def fix_feet(lines, rd):
    """句末多音字：有一个读音能和别的韵脚押上，就按那个读音算"""
    ends = list(range(1, len(lines), 2))
    votes = {}
    for i in ends:
        for g in {x[2] for x in alts(lines[i][-1]) if x[1] == "平"} or {rd[i][-1][3]}:
            votes[g] = votes.get(g, 0) + 1
    if not votes:
        return
    main = max(votes, key=lambda g: (votes[g], sum(1 for i in ends if rd[i][-1][3] == g)))
    for i in ends + [0]:
        r = rd[i][-1]
        if r[3] == main and r[2] == "平":
            continue
        for p, pz, g in alts(r[0]):
            if g == main and pz == "平":
                rd[i][-1] = (r[0], p, pz, g, f"多音字，押韵处按 {p} 读")
                break


def split_lines(text):
    lines = [x for x in SPLIT.split(text or "") if x]
    return [re.sub(r"[^一-鿿㐀-䶿]", "", x) for x in lines if HAN.search(x)]


def get_poem(a):
    if getattr(a, "file", None):
        text = hk.read_text(hk.need_file(a.file))
        raw = [x.strip().lstrip("#").strip() for x in text.splitlines()]
        raw = [x for x in raw if x]
        # 第一行是诗题：带书名号，或者没有标点、下面还有诗句
        if len(raw) > 1 and (raw[0].startswith("《") or not re.search(r"[，,。.！!？?；;]", raw[0])) and \
                re.search(r"[，,。.！!？?；;]", "".join(raw[1:])):
            if not getattr(a, "title", None):
                a.title = raw[0].strip("《》 ")
            text = "\n".join(raw[1:])
    else:
        text = " ".join(a.poem or [])
    lines = split_lines(text)
    if not lines:
        raise hk.UserError("没有诗句。把诗写在命令后面（每句用逗号、句号隔开），或者 --file 诗.txt")
    return lines


# ---------- 格律谱 ----------
def seven(p5):
    return ("平平" if p5[:2] == "仄仄" else "仄仄") + p5


def templates(n_chars, n_lines):
    """近体诗的几种谱：[(名字, [每句平仄])]"""
    out = []
    for start, seq in (("A", [R.A, R.B, R.C, R.D]), ("C", [R.C, R.D, R.A, R.B])):
        for ru in (False, True):
            lines = [seq[i % 4] for i in range(n_lines)]
            if ru:
                lines[0] = R.D if start == "A" else R.B
            if n_chars == 7:
                lines = [seven(x) for x in lines]
            qi = "平起" if lines[0][1] == "平" else "仄起"
            out.append((f"{qi}{'首句入韵' if ru else '首句不入韵'}", lines))
    return out


def strict_pos(n):
    """要讲究的位置（从 0 起）：二四六和末字"""
    return [i for i in range(1, n, 2)] + ([n - 1] if (n - 1) % 2 == 0 else [])


def detect_form(lines, want):
    n = {len(x) for x in lines}
    if want in ("自由", "古风", "现代"):
        return None
    if want in R.FORMS:
        return want
    if len(n) == 1:
        c = n.pop()
        for k, (cc, ll) in R.FORMS.items():
            if c == cc and len(lines) == ll:
                return k
        if c in (5, 7) and len(lines) > 8 and len(lines) % 2 == 0:
            return f"{'五' if c == 5 else '七'}言排律"
    return None


# ---------- 检查 ----------
def check(lines, head="", tail="", form="auto", old=False, strict=False):
    bad, warn, info = [], [], []
    rd = [readings(x, old) for x in lines]
    if len(lines) > 1:
        fix_feet(lines, rd)
    # 藏头、藏尾
    for key, s, pos in (("藏头", head, 0), ("藏尾", tail, -1)):
        s = re.sub(r"[^一-鿿㐀-䶿]", "", s or "")
        if not s:
            continue
        if len(lines) < len(s):
            bad.append(f"{key}「{s}」有 {len(s)} 个字，诗只有 {len(lines)} 句，句数不够")
        for i, ch in enumerate(s[:len(lines)]):
            if lines[i][pos] != ch:
                bad.append(f"{key}：第 {i + 1} 句{'第一' if pos == 0 else '最后一'}个字是「{lines[i][pos]}」，应该是「{ch}」")
        if len(lines) > len(s):
            warn.append(f"{key}「{s}」{len(s)} 个字，诗有 {len(lines)} 句，后面 {len(lines) - len(s)} 句没藏字（一般句数和字数一样）")
    # 体裁
    f = detect_form(lines, form)
    lens = [len(x) for x in lines]
    if form in R.FORMS:
        cc, ll = R.FORMS[form]
        if len(lines) != ll or any(x != cc for x in lens):
            bad.append(f"{form}要 {ll} 句、每句 {cc} 个字，现在是 {len(lines)} 句、每句 " +
                       "、".join(str(x) for x in lens) + " 字")
            f = None
    elif len(set(lens)) > 1 and form not in ("自由", "现代", "古风"):
        warn.append("每句字数不一样（" + "、".join(str(x) for x in lens) + "），按古风、自由体只查押韵")
    info.append(f"体裁：{f or '古风 / 自由体（不查平仄格律）'}，{len(lines)} 句")
    # 押韵：偶数句末字
    feet = [(i, rd[i][-1]) for i in range(1, len(lines), 2)]
    first = rd[0][-1] if lines else None
    groups = {}
    for i, r in feet:
        groups.setdefault(r[3], []).append(i)
    main = max(groups, key=lambda g: len(groups[g])) if groups else None
    if feet:
        info.append(f"韵脚：" + "、".join(f"{r[0]}（{r[1]}，{r[3]}）" for _, r in feet) + f"，押{main}韵")
    for g, idx in groups.items():
        if g == main:
            continue
        near = any({g, main} <= s for s in R.NEAR)
        for i in idx:
            msg = f"第 {i + 1} 句末字「{lines[i][-1]}」（{rd[i][-1][1]}）是{g}，和其他韵脚（{main}）不押韵"
            if near:
                warn.append(msg + "；两韵相邻，宽一点算通押")
            elif old:
                warn.append(msg + "（按普通话；平水韵里押不押要另查）")
            else:
                bad.append(msg)
    used = [lines[i][-1] for i, _ in feet]
    for ch in {c for c in used if used.count(c) > 1}:
        warn.append(f"韵脚「{ch}」用了两次（重韵），换个同韵的字")
    ru_first = False
    if first and len(lines) > 1 and first[3] == main and first[2] == "平":
        ru_first = True
        info.append(f"首句末字「{first[0]}」也押韵（首句入韵）")
    # 平仄
    rows = []
    if f:
        for i, r in feet:
            if r[2] != "平":
                (bad if strict else warn).append(f"第 {i + 1} 句韵脚「{r[0]}」是仄声，近体诗要押平声韵")
        n = lens[0]
        cands = templates(n, len(lines))
        sp = strict_pos(n)

        def score(t):
            s = sum(1 for li, pat in enumerate(t[1]) for j in sp if rd[li][j][2] != pat[j])
            return s + (0 if (("首句入韵" in t[0]) == ru_first) else 0.5)
        name, pats = min(cands, key=score)
        info.append(f"按「{name}」的谱对照（一三五不论，二四六分明）")
        miss = 0
        for li, (line, pat) in enumerate(zip(lines, pats)):
            marks = []
            for j in range(n):
                ok = rd[li][j][2] == pat[j]
                if j in sp and not ok:
                    marks.append("Ｘ")
                    miss += 1
                    (bad if strict else warn).append(f"第 {li + 1} 句第 {j + 1} 字「{line[j]}」读{rd[li][j][2]}，"
                                                     f"这里要{pat[j]}" + (f"（{rd[li][j][4]}）" if rd[li][j][4] else ""))
                else:
                    marks.append("　")
            tail3 = "".join(r[2] for r in rd[li][-3:])
            if tail3 == "平平平":
                ru = [r[0] for r in rd[li][-3:] if r[0] in R.RU]
                (bad if strict else warn).append(f"第 {li + 1} 句末尾三个字都是平声（三平尾），律诗大忌" +
                                                 (f"；「{'、'.join(ru)}」旧读入声，加 --old 按平水韵看" if ru else ""))
            # 孤平：平平仄仄平 / 仄仄平平仄仄平 句里韵脚以外只有一个平
            if pat in (R.B, seven(R.B)):
                body = [r[2] for r in rd[li][:-1]]
                if body.count("平") == 1:
                    (bad if strict else warn).append(f"第 {li + 1} 句除韵脚外只有一个平声（犯孤平），"
                                                     f"把第 {n - 4} 字换成平声")
            rows.append((line, [r[2] for r in rd[li]], "".join("⊙" if j not in sp else pat[j] for j in range(n)), marks))
        info.append("平仄：" + ("全部合律" if not miss else f"有 {miss} 处要讲究的字平仄不对"))
    else:
        for li, line in enumerate(lines):
            rows.append((line, [r[2] for r in rd[li]], "", ["　"] * len(line)))
    # 重字
    allc = "".join(lines)
    rep = sorted({c for c in allc if allc.count(c) > 1 and c * 2 not in allc}, key=allc.index)
    if rep and f:
        warn.append("重复用字：" + "、".join(f"「{c}」{allc.count(c)} 次" for c in rep) + "（近体诗尽量不重字，叠字除外）")
    notes = [(lines[li][j], r[4]) for li in range(len(lines)) for j, r in enumerate(rd[li]) if r[4]]
    return bad, warn, info, rows, notes, f


def show(lines, res, title=""):
    bad, warn, info, rows, notes, f = res
    if title:
        print(f"《{title}》")
    for i, (line, pz, pat, marks) in enumerate(rows, 1):
        print(f"  {i:>2}  " + " ".join(line))
        print(f"      " + " ".join(pz) + ("    ← 读音" if i == 1 else ""))
        if pat:
            print(f"      " + " ".join(pat) + ("    ← 格律（⊙ 可平可仄）" if i == 1 else ""))
            if "Ｘ" in marks:
                print(f"      " + " ".join(marks) + "    ← Ｘ 平仄不对")
    print()
    for x in info:
        print("· " + x)
    for x in bad:
        print("✘ " + x)
    for x in warn:
        print("⚠ " + x)
    seen = set()
    nn = [f"「{c}」{n}" for c, n in notes if not (c in seen or seen.add(c))]
    if nn:
        print("读音提示：" + "；".join(nn[:8]))
    print("\n结论：" + ("有 ✘ 的要改" if bad else "可以用" + ("（⚠ 的看情况改）" if warn else "")))


def cmd_check(a):
    lines = get_poem(a)
    res = check(lines, a.head, a.tail, a.form, a.old, a.strict)
    show(lines, res, a.title)
    return 1 if res[0] else 0


def cmd_rhyme(a):
    from pypinyin import Style, pinyin
    ch = re.sub(r"[^一-鿿㐀-䶿]", "", a.char or "")
    if not ch:
        raise hk.UserError("写一个字，比如 rhyme 春")
    r = readings(ch[-1])[0]
    g = r[3]
    print(f"「{r[0]}」读 {r[1]}（{r[2]}声），中华新韵 {g}（韵母 {'、'.join(R.GROUP_FINALS.get(g, []))}）")
    pool = list(dict.fromkeys(R.POOL))
    same = []
    for c in pool:
        x = readings(c)[0]
        if x[3] == g and x[2] == "平" and c != r[0]:
            same.append(c)
    print(f"同韵平声的常用字（{len(same)} 个）：" + " ".join(c + ("*" if c in R.RU else "") for c in same)
          if same else "常用字表里没有同韵的平声字，换个韵")
    if any(c in R.RU for c in same):
        print("  带 * 的旧读入声，按平水韵（--old）不算平声，讲究古韵就别拿来做韵脚")
    near = [s - {g} for s in R.NEAR if g in s]
    if near:
        print(f"邻韵（宽一点可以通押）：{'、'.join(next(iter(n)) for n in near)}")
    print("近体诗韵脚用平声字，二、四句（律诗二四六八句）押韵，首句可押可不押。")
    return 0


def cmd_pattern(a):
    form = a.form
    if form not in R.FORMS:
        raise hk.UserError(f"写 {'、'.join(R.FORMS)} 之一")
    n, l = R.FORMS[form]
    print(f"{form}的四种谱（⊙ 可平可仄，末字带 ◎ 的是韵脚）：")
    sp = strict_pos(n)
    for name, pats in templates(n, l):
        print(f"\n【{name}】")
        for i, p in enumerate(pats):
            s = "".join(p[j] if j in sp else "⊙" for j in range(n))
            rhyme = i % 2 == 1 or (i == 0 and "首句入韵" in name)
            print(f"  {s}{' ◎' if rhyme else ''}    （{p}）")
    print("\n五言常用仄起首句不入韵，七言常用平起首句入韵。藏头诗多数只讲押韵，想更像样就照谱写。")
    return 0


# ---------- 诗笺 ----------
def find_font(key, file=None):
    if file:
        p = Path(file).expanduser()
        if not p.exists():
            raise hk.UserError(f"找不到字体文件：{file}")
        return str(p), p.stem
    win = os.environ.get("WINDIR", "C:" + "\\Windows")
    for k in [key] + [x for x in R.FONTS if x != key]:
        for pat in R.FONTS[k]:
            pat = win + pat if pat.startswith("\\") else pat
            for f in sorted(glob.glob(pat)):
                return f, R.FONT_CN[k]
    raise hk.UserError("电脑上没找到中文字体，用 --font-file 指定一个 .ttf / .ttc / .otf 文件")


def paper(W, H, spec, seed):
    from PIL import Image, ImageDraw, ImageFilter
    im = Image.new("RGB", (W, H), spec["bg"])
    if spec["grain"]:
        noise = Image.effect_noise((W // 2, H // 2), spec["grain"] * 3).resize((W, H)).filter(ImageFilter.GaussianBlur(1.2))
        im = Image.composite(Image.new("RGB", (W, H), tuple(max(0, c - 18) for c in spec["bg"])), im,
                             noise.point(lambda v: max(0, v - 128) // 3))
    if spec.get("gold"):
        d = ImageDraw.Draw(im)
        rng = random.Random(seed)
        for _ in range(W * H // 2500):
            x, y, r = rng.randrange(W), rng.randrange(H), rng.choice((1, 1, 2, 2, 3, 4))
            d.ellipse([x - r, y - r, x + r, y + r], fill=(222 + rng.randrange(30), 180 + rng.randrange(40), 70 + rng.randrange(40)))
    return im


def draw_char(d, ch, cx, cy, font, fill):
    l, t, r, b = d.textbbox((0, 0), ch, font=font)
    d.text((cx - (r - l) / 2 - l, cy - (b - t) / 2 - t), ch, font=font, fill=fill)


def seal(text, size, font_path, edge=None):
    """阴文方印：2 字竖排，3、4 字两列（右列先读）"""
    from PIL import Image, ImageDraw, ImageFont
    text = text[:4]
    im = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    red = (178, 34, 34, 235)
    d.rounded_rectangle([0, 0, size - 1, size - 1], radius=size // 14, fill=red,
                        outline=edge, width=max(2, size // 22) if edge else 0)
    pad = size * 0.1
    if len(text) <= 1:
        cells = [(size / 2, size / 2, size * 0.7)]
    elif len(text) == 2:
        cells = [(size / 2, pad + (size - 2 * pad) / 4, size * 0.4), (size / 2, size - pad - (size - 2 * pad) / 4, size * 0.4)]
    else:
        q = (size - 2 * pad) / 4
        cells = [(size - pad - q, pad + q, size * 0.38), (size - pad - q, size - pad - q, size * 0.38),
                 (pad + q, pad + q, size * 0.38), (pad + q, size - pad - q, size * 0.38)]
        if len(text) == 3:
            cells = [cells[0], cells[1], (pad + q, size / 2, size * 0.38)]
            cells[2] = (pad + q, size / 2, size * 0.5)
    for ch, (cx, cy, s) in zip(text, cells):
        f = ImageFont.truetype(font_path, int(s), index=0)
        draw_char(d, ch, cx, cy, f, (250, 240, 230, 255))
    return im


def render(lines, a, size, font_path, out):
    from PIL import Image, ImageDraw, ImageFont
    spec = R.PAPERS[a.paper]
    W, H = R.SIZES[size]
    im = paper(W, H, spec, zlib.crc32("".join(lines).encode()) & 0xffff)
    d = ImageDraw.Draw(im)
    head = re.sub(r"[^一-鿿㐀-䶿]", "", a.head or "")
    tail = re.sub(r"[^一-鿿㐀-䶿]", "", a.tail or "")
    by = (a.by or "").strip()
    title = (a.title or "").strip()
    mx = max(len(x) for x in lines)
    m = int(min(W, H) * 0.08)
    if a.horizontal or (size == "横" and mx > 9):
        # 横排：一句一行，居中
        rows = len(lines) + (2 if title else 0) + (1.6 if by else 0)
        cs = int(min((W - 2 * m) / (mx + 1), (H - 2 * m) / (rows * 1.45)))
        f = ImageFont.truetype(font_path, cs, index=0)
        ft = ImageFont.truetype(font_path, int(cs * 1.15), index=0)
        fb = ImageFont.truetype(font_path, int(cs * 0.55), index=0)
        total = rows * cs * 1.45
        y = (H - total) / 2 + cs * 0.7
        if title:
            for k, ch in enumerate(title):
                draw_char(d, ch, W / 2 + (k - (len(title) - 1) / 2) * cs * 1.2, y, ft, spec["ink"])
            y += cs * 1.45 * 2
        for li, line in enumerate(lines):
            for k, ch in enumerate(line):
                hi = (head and k == 0 and li < len(head)) or (tail and k == len(line) - 1 and li < len(tail))
                draw_char(d, ch, W / 2 + (k - (len(line) - 1) / 2) * cs * 1.15, y, f,
                          spec["head"] if hi and a.mark != "no" else spec["ink"])
            y += cs * 1.45
        if by:
            y += cs * 0.3
            bw = len(by) * cs * 0.6
            x0 = W / 2 + (mx * cs * 1.15) / 2 - bw
            for k, ch in enumerate(by):
                draw_char(d, ch, x0 + k * cs * 0.6, y, fb, spec["ink"])
            if a.seal != "no":
                s = int(cs * 0.9)
                st = seal(a.seal if a.seal not in (None, "", "yes") else by, s, font_path,
                          (245, 215, 150, 255) if spec.get("gold") else None)
                im.paste(st, (int(x0 + len(by) * cs * 0.6 + cs * 0.2), int(y - s / 2)), st)
        im.save(out, quality=95)
        return out
    # 竖排：从右往左，一句一列；诗题一列、落款一列
    def plan(per):
        groups = [list(range(i, min(i + per, len(lines)))) for i in range(0, len(lines), per)]
        cols = ([("title", 1.6, None)] if title else []) + [("line", 1.45, g) for g in groups] + \
               ([("by", 1.15, None)] if by else [])
        rows = max([len(title)] + [sum(len(lines[i]) for i in g) + 0.6 * (len(g) - 1) for g in groups])
        units = sum(w for _, w, _ in cols)
        return int(min((W - 2 * m) / units, (H - 2 * m) / (rows * 1.1 + 1.0))), cols, rows, units
    # 句子多、纸窄时一列放两句（一联），字能大一些
    cs, cols, rows, units = max((plan(1), plan(2)) if len(lines) > 2 else (plan(1),), key=lambda x: x[0])
    pitch = max(cs * 1.08, min(cs * 1.45, (H - 2 * m - cs) / rows))
    f = ImageFont.truetype(font_path, cs, index=0)
    ft = ImageFont.truetype(font_path, int(cs * 1.1), index=0)
    fb = ImageFont.truetype(font_path, int(cs * 0.58), index=0)
    bw, bh_all = units * cs, rows * pitch
    right, top = (W + bw) / 2, (H - bh_all) / 2
    xs = [right]
    for _, w, _ in cols:
        xs.append(xs[-1] - w * cs)
    y1, y2 = top - pitch * 0.3, top + bh_all + pitch * 0.3
    if spec["line"]:
        for xx in xs[1:-1]:
            d.line([xx, y1, xx, y2], fill=spec["line"], width=max(2, cs // 45))
        d.rectangle([xs[-1], y1, xs[0], y2], outline=spec["line"], width=max(3, cs // 28))
    for (kind, w, grp), x_r in zip(cols, xs):
        cx = x_r - w * cs / 2
        if kind == "title":
            for k, ch in enumerate(title):
                draw_char(d, ch, cx, top + pitch * (k + 0.5), ft, spec["ink"])
        elif kind == "line":
            r0 = 0.0
            for li in grp:
                line = lines[li]
                for k, ch in enumerate(line):
                    hi = (head and k == 0 and li < len(head)) or (tail and k == len(line) - 1 and li < len(tail))
                    draw_char(d, ch, cx, top + pitch * (r0 + k + 0.5), f,
                              spec["head"] if hi and a.mark != "no" else spec["ink"])
                r0 += len(line) + 0.6
        else:
            s_sz = int(cs * 0.8) if a.seal != "no" else 0
            n = sum(0.5 if ch == " " else 1 for ch in by)
            step = min(cs * 0.68, (bh_all - s_sz - cs * 0.2) / max(n, 1))
            y = top + bh_all - n * step - (s_sz + cs * 0.2 if s_sz else 0)
            y = max(top, y)
            for ch in by:
                if ch == " ":
                    y += step * 0.5
                    continue
                draw_char(d, ch, cx, y + step / 2, fb, spec["ink"])
                y += step
            if s_sz:
                name = by.split()[-1] if " " in by else by
                name = re.sub(r"(敬赠|敬书|敬题|题|书|赠|作|撰|手书)$", "", name) or name
                st = seal(a.seal if a.seal not in (None, "", "yes") else name[-4:], s_sz, font_path,
                          (245, 215, 150, 255) if spec.get("gold") else None)
                im.paste(st, (int(cx - s_sz / 2), int(y + cs * 0.2)), st)
    im.save(out, quality=95)
    return out


def cmd_make(a):
    lines = get_poem(a)
    if a.paper not in R.PAPERS:
        raise hk.UserError(f"--paper 写 {'、'.join(R.PAPERS)} 之一")
    sizes = list(R.SIZES) if a.size == "全部" else [a.size]
    for s in sizes:
        if s not in R.SIZES:
            raise hk.UserError(f"--size 写 {'、'.join(R.SIZES)} 或 全部")
    res = check(lines, a.head, a.tail, a.form, a.old, False)
    font_path, fname = find_font(a.font, a.font_file)
    name = re.sub(r'[\\/:*?"<>|\s]+', "", a.title or a.head or lines[0][:4])[:20] or "诗"
    d = Path(a.out).expanduser() if a.out else Path.cwd() / f"诗笺-{name}"
    d.mkdir(parents=True, exist_ok=True)
    outs = []
    for s in sizes:
        outs.append(render(lines, a, s, font_path, hk.new_path(d / f"{name}-{a.paper}-{s}.png")))
    txt = hk.new_path(d / f"{name}.txt")
    body = (f"《{a.title}》\n" if a.title else "") + "\n".join(
        lines[i] + ("，" if i % 2 == 0 else "。") for i in range(len(lines))) + (f"\n—— {a.by}" if a.by else "")
    txt.write_text(body + "\n", encoding="utf-8")
    print(f"✔ 诗笺（{a.paper}、{fname}{'、横排' if a.horizontal else '、竖排'}）：")
    for o in outs:
        print(f"  {o}")
    print(f"  文字：{txt}")
    bad = res[0]
    if bad:
        print("\n提醒：这首诗还有 ✘ 的问题（图照样出了）：")
        for x in bad[:6]:
            print("  ✘ " + x)
    elif res[1]:
        print(f"\n核对：没有硬伤，{len(res[1])} 处 ⚠ 可以看情况改（跑 check 看详细）")
    else:
        print("\n核对：藏字、押韵、平仄都没问题")
    return 0


def doctor():
    import platform
    import PIL
    print(f"Python {platform.python_version()}（{platform.system()}），Pillow {PIL.__version__}")
    try:
        import pypinyin
        print(f"  pypinyin {pypinyin.__version__}，能查平仄、押韵")
    except ImportError:
        print("  ✘ 缺 pypinyin，查不了平仄")
    for k in R.FONTS:
        try:
            p, n = find_font(k)
            print(f"  {R.FONT_CN[k]}（--font {k}）：" + ("有" if n == R.FONT_CN[k] else f"没有，会用{n}代替"))
        except hk.UserError:
            print(f"  {R.FONT_CN[k]}（--font {k}）：没有")
    print("本技能不联网、不用 Key。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="poem.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    for name, hp in (("check", "核对藏头、押韵、平仄"), ("make", "出竖排诗笺图")):
        c = s.add_parser(name, help=hp)
        c.add_argument("poem", nargs="*", help="诗句，每句用逗号、句号隔开")
        c.add_argument("--file", help="诗写在 txt、docx 里")
        c.add_argument("--head", help="藏头字，比如 春暖花开")
        c.add_argument("--tail", help="藏尾字")
        c.add_argument("--form", default="auto", help="五绝、七绝、五律、七律、古风、自由（默认按句数字数认）")
        c.add_argument("--old", action="store_true", help="旧读入声字算仄（平水韵）")
        c.add_argument("--title", help="诗题")
        if name == "check":
            c.add_argument("--strict", action="store_true", help="平仄不合律也算 ✘")
        else:
            c.add_argument("--by", help="落款，比如 小明 敬赠、甲辰年春 张三")
            c.add_argument("--seal", help="印章上的字（默认取落款的名字；no 不要印章）")
            c.add_argument("--paper", default="宣纸", help="、".join(R.PAPERS))
            c.add_argument("--size", default="竖", help="竖（3:4）、方、横、手机、全部")
            c.add_argument("--font", choices=tuple(R.FONTS), default="kai")
            c.add_argument("--font-file")
            c.add_argument("--horizontal", action="store_true", help="横排（默认竖排、从右往左）")
            c.add_argument("--mark", choices=["yes", "no"], default="yes", help="藏头字用红色标出来")
            c.add_argument("--out")
    c = s.add_parser("rhyme", help="查一个字是什么韵、同韵的平声字")
    c.add_argument("char")
    c = s.add_parser("pattern", help="看五绝、七绝、五律、七律的平仄谱")
    c.add_argument("form")
    return hk.run(p, {"check": cmd_check, "make": cmd_make, "rhyme": cmd_rhyme, "pattern": cmd_pattern}, argv)


if __name__ == "__main__":
    sys.exit(main())
