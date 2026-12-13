"""小学口算题、计算题：按年级和题型出练习纸（A4，可打印 PDF，答案另起一页，可以一次出几天的），
核对算好的题（口算、竖式、脱式每一步、有余数除法、解方程、单位换算）。不联网、不要 Key、免费。"""
from __future__ import annotations

import argparse
import glob
import os
import random
import re
import sys
import time
from fractions import Fraction as Fr
from pathlib import Path

import hk_route as hk
import ks_gen as G

FONTS = {
    "hei": [r"\Fonts\msyh.ttc", r"\Fonts\simhei.ttf", "/System/Library/Fonts/STHeiti Medium.ttc",
            "/System/Library/Fonts/PingFang.ttc", "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
            "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc"],
    "song": [r"\Fonts\simsun.ttc", "/System/Library/Fonts/Supplemental/Songti.ttc",
             "/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc"],
    "kai": [r"\Fonts\simkai.ttf", r"\Fonts\STKAITI.TTF",
            "/System/Library/AssetsV2/com_apple_MobileAsset_Font*/*/AssetData/Kaiti.ttc", "/Library/Fonts/Kaiti.ttc"],
}
FONT_CN = {"hei": "黑体", "song": "宋体", "kai": "楷体"}
W, H, M = 1240, 1754, 90          # A4，150 dpi
TOP, BOTTOM = 250, 90
# 版式: (列, 行, 字号, 题目放在格子上方留出演算地方)
LAYOUT = {"oral": (4, 25, 30, False), "wide": (2, 20, 30, False), "frac": (3, 12, 30, False),
          "eq": (2, 6, 32, True), "step": (2, 6, 32, True), "vert": (3, 4, 34, True)}
RANK = ["oral", "wide", "frac", "eq", "step", "vert"]
RED = "#c8102e"


def find_font(key, file=None):
    if file:
        p = Path(file).expanduser()
        if not p.exists():
            raise hk.UserError(f"找不到字体文件：{file}")
        return str(p)
    win = os.environ.get("WINDIR", r"C:\Windows")
    for k in [key] + [x for x in FONTS if x != key]:
        for pat in FONTS[k]:
            pat = win + pat if pat.startswith("\\") else pat
            for f in sorted(glob.glob(pat)):
                return f
    raise hk.UserError("电脑上没找到中文字体，用 --font-file 指定一个 .ttf / .ttc 文件")


def pretty(s):
    s = re.sub(r"\s*([+\-×÷=])\s*", r" \1 ", s).strip()
    return s.replace("（ ", "（").replace(" ）", "）")


def as_parts(x):
    if isinstance(x, list):
        return x
    if isinstance(x, Fr):
        return [G.num(x)]
    return [pretty(x) if isinstance(x, str) else str(x)]


class Pen:
    def __init__(self, path):
        from PIL import ImageFont
        self.path, self.cache, self.IF = path, {}, ImageFont

    def font(self, size):
        if size not in self.cache:
            self.cache[size] = self.IF.truetype(self.path, size, index=0)
        return self.cache[size]

    def width(self, d, parts, size):
        w = 0
        for p in parts:
            if isinstance(p, tuple) and p[0] == "f":
                f = self.font(int(size * .8))
                w += max(d.textlength(str(p[1]), font=f), d.textlength(str(p[2]), font=f)) + 12
            else:
                w += d.textlength(p[1] if isinstance(p, tuple) else p, font=self.font(size))
        return w

    def draw(self, d, x, y, parts, size, color="black"):
        """y 是这一行的中线"""
        base = color
        for p in parts:
            if isinstance(p, tuple) and p[0] == "f":
                f = self.font(int(size * .8))
                n, m = str(p[1]), str(p[2])
                color = p[3] if len(p) > 3 else base
                w = max(d.textlength(n, font=f), d.textlength(m, font=f)) + 8
                cx = x + 2 + w / 2
                d.text((cx, y - 4), n, font=f, fill=color, anchor="ms")
                d.line((x + 2, y, x + 2 + w, y), fill=color, width=2)
                d.text((cx, y + 4), m, font=f, fill=color, anchor="mt")
                x += w + 12
            else:
                c, t = (RED, p[1]) if isinstance(p, tuple) else (base, p)
                d.text((x, y), t, font=self.font(size), fill=c, anchor="lm")
                x += d.textlength(t, font=self.font(size))
        return x


def answer_parts(q, a):
    qp, ap = as_parts(q), as_parts(a)
    if len(qp) == 1 and G.BLANK in qp[0]:
        l, r = qp[0].split(G.BLANK, 1)
        return [l, ("c", f"（{ap[0]}）"), r]
    if len(qp) == 1 and "□" in qp[0]:
        return qp + [("c", f"   □ = {ap[0]}")]
    if isinstance(a, str) and a.startswith("x="):
        return qp + [("c", "    " + a)]
    if isinstance(qp[-1], str) and qp[-1].rstrip().endswith("="):
        return qp + [" "] + [("c", p) if isinstance(p, str) else p + (RED,) for p in ap]
    if isinstance(ap[0], str):
        return qp + [("c", " = " + ap[0])]
    return qp + [" = "] + [p + (RED,) for p in ap]


def header(d, pen, title, sub):
    d.text((W / 2, 70), title, font=pen.font(44), fill="black", anchor="mm")
    d.text((W / 2, 128), sub, font=pen.font(24), fill="#555", anchor="mm")
    d.text((M, 190), "姓名________   日期________   用时________   对了______题", font=pen.font(26),
           fill="black", anchor="lm")
    d.line((M, 220, W - M, 220), fill="#999", width=2)


def page(pen, title, sub, items, lay, answers=False):
    from PIL import Image, ImageDraw
    img = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(img)
    if answers:
        d.text((W / 2, 70), title + "（答案）", font=pen.font(40), fill="black", anchor="mm")
        d.text((W / 2, 128), sub, font=pen.font(24), fill="#555", anchor="mm")
        d.line((M, 220, W - M, 220), fill="#999", width=2)
        top = TOP if not lay[3] else 190
    else:
        header(d, pen, title, sub)
        top = TOP
    cols, rows, size, up = lay
    cw, ch = (W - 2 * M) / cols, (H - top - BOTTOM) / rows
    for i, (q, a, idx) in enumerate(items):
        c, r = i % cols, i // cols
        x, y0 = M + c * cw, top + r * ch
        y = y0 + (size * .9 if up and not answers else ch / 2)
        lab = f"{idx}." if up or (answers and lay[3]) or cols <= 2 else ""
        if lab:
            d.text((x, y), lab, font=pen.font(int(size * .75)), fill="#777", anchor="lm")
            x += size * 1.5
        parts = answer_parts(q, a) if answers else as_parts(q)
        fs = size
        while fs > 16 and pen.width(d, parts, fs) > M + (c + 1) * cw - x - 14:
            fs -= 2
        pen.draw(d, x, y, parts, fs)
        if up and not answers and r < rows - 1:
            d.line((M + c * cw + 10, y0 + ch - 6, M + (c + 1) * cw - 30, y0 + ch - 6), fill="#ddd", width=1)
    d.text((W / 2, H - 45), "认真看题，算完再检查一遍", font=pen.font(20), fill="#aaa", anchor="mm")
    return img


def pick_types(raw, grade):
    if not raw:
        return G.DEFAULT[grade]
    out = []
    for t in re.split(r"[,，、\s]+", raw.strip()):
        if not t:
            continue
        t = G.ALIAS.get(t, t) if t in G.ALIAS else t
        if t is None:
            t = G.DEFAULT[grade]
        for x in ([t] if isinstance(t, str) else t):
            if x in ("口算", "加减"):
                x = G.ADDSUB[grade]
            if x not in G.TYPES:
                raise hk.UserError(f"没有「{x}」这个题型，可以写：{'、'.join(G.TYPES)}（types 命令列出说明）")
            if x not in out:
                out.append(x)
    return out


def make_set(R, types, grade, n):
    seen, out = set(), []
    for i in range(n):
        for _ in range(30):
            t = types[i % len(types)] if len(types) > 1 and R.random() < .7 else R.choice(types)
            q, a = G.TYPES[t][0](R, grade)
            key = str(q)
            if key not in seen:
                break
        seen.add(key)
        out.append((q, a, i + 1))
    return out


def cmd_gen(a):
    if not 1 <= a.grade <= 6:
        raise hk.UserError("--grade 写 1～6")
    types = pick_types(a.type, a.grade)
    for t in types:
        if G.TYPES[t][2] > a.grade:
            print(f"提示：「{t}」一般 {G.TYPES[t][2]} 年级才学，已照样出。")
    lay = LAYOUT[max((G.TYPES[t][1] for t in types), key=RANK.index)]
    per = lay[0] * lay[1]
    n = a.n or per
    if not 1 <= n <= per:
        raise hk.UserError(f"这种版式一页最多 {per} 题，--n 写 1～{per}；要更多题用 --days 出几页")
    if not 1 <= a.days <= 60:
        raise hk.UserError("--days 写 1～60")
    seed = a.seed if a.seed is not None else int(time.time()) % 100000
    R = random.Random(seed)
    pen = Pen(find_font(a.font, a.font_file))
    title = a.title or f"{a.grade}年级 {'·'.join(types)}"
    sheets, keys = [], []
    for day in range(a.days):
        items = make_set(R, types, a.grade, n)
        sub = f"第 {day + 1} 天 · " if a.days > 1 else ""
        sub += f"共 {n} 题 · 编号 {seed}"
        sheets.append(page(pen, title, sub, items, lay))
        alay = (2, 15, 28, False) if lay[3] else lay
        step = alay[0] * alay[1]
        for k in range(0, n, step):
            keys.append(page(pen, title, sub, items[k:k + step], alay, answers=True))
    name = re.sub(r'[\\/:*?"<>|]', "", title).replace(" ", "-")
    out = hk.new_path(Path(a.out or ".") / f"{name}.pdf")
    pages = sheets + ([] if a.no_answer else keys)
    pages[0].save(out, save_all=True, append_images=pages[1:], resolution=150)
    print(f"已出：{out}")
    print(f"  {a.grade} 年级，题型：{'、'.join(types)}；每页 {n} 题 × {a.days} 页"
          + ("" if a.no_answer else f"，后面 {len(keys)} 页是答案") + f"；编号 {seed}（--seed {seed} 能出一模一样的）")
    if a.png:
        for i, im in enumerate(sheets, 1):
            f = hk.new_path(out.with_name(f"{out.stem}-{i}.png"))
            im.save(f)
        print(f"  另存了 {len(sheets)} 张 PNG（练习纸，不含答案）")
    print("打印：A4、实际大小（不要缩放到页面）。")
    return 0


# ---------- 核对 ----------
UNIT_F = {
    "len": {"千米": 10 ** 6, "公里": 10 ** 6, "米": 1000, "分米": 100, "厘米": 10, "毫米": 1},
    "mass": {"吨": 10 ** 6, "千克": 1000, "公斤": 1000, "克": 1},
    "time": {"小时": 3600, "时": 3600, "分钟": 60, "分": 60, "秒": 1},
    "area": {"平方千米": Fr(10 ** 6), "公顷": Fr(10 ** 4), "平方米": Fr(1), "平方分米": Fr(1, 100),
             "平方厘米": Fr(1, 10000)},
    "vol": {"立方米": 1000, "立方分米": 1, "升": 1, "立方厘米": Fr(1, 1000), "毫升": Fr(1, 1000)},
    "money": {"元": 100, "角": 10, "分": 1},
}
NUMRX = r"\d+(?:\.\d+)?(?:/\d+)?"


def unit_value(side, fam):
    us = sorted(UNIT_F[fam], key=len, reverse=True)
    rx = re.compile(rf"({NUMRX})\s*({'|'.join(us)})")
    pos, total, hit = 0, Fr(0), False
    for m in rx.finditer(side):
        if side[pos:m.start()].strip(" 　零"):
            return None
        total += Fr(m.group(1)) * UNIT_F[fam][m.group(2)]
        pos, hit = m.end(), True
    return total if hit and not side[pos:].strip() else None


def check_unit(line):
    if line.count("=") != 1:
        return None
    l, r = [s.strip().replace("（", "").replace("）", "").replace("(", "").replace(")", "") for s in line.split("=")]
    fams = ["money"] if re.search("[元角]", line) else ["area", "vol", "len", "mass", "time"]
    for fam in fams:
        lv, rv = unit_value(l, fam), unit_value(r, fam)
        if lv is not None and rv is not None:
            if lv == rv:
                return True, ""
            unit = re.findall("|".join(sorted(UNIT_F[fam], key=len, reverse=True)), r)[-1]
            return False, f"应该是 {G.num(lv / UNIT_F[fam][unit])}{unit}"
    return None


REM = re.compile(r"(?:……|…|\.{2,}|余)")


def check_line(line):
    """返回 (对不对, 说明)；看不懂返回 None"""
    s = line.strip().rstrip("。.;；")
    s = re.sub(r"^\(?\d+[.、)）]\s*(?=\S)", "", s) if re.match(r"^\(?\d+[.、)）]\s*\D", s) else s
    s = G.MIXED.sub(r"(\1+\2/\3)", s)
    if re.search("[一-鿿]", REM.sub("", s)):
        return check_unit(s)
    x_ans = re.search(r"[，,;；\s]\s*([xX□])\s*=\s*(" + NUMRX + r")\s*$", s)
    if x_ans:
        var, v = x_ans.group(1).lower(), Fr(x_ans.group(2))
        eq = s[:x_ans.start()].strip()
        if eq.count("=") != 1:
            return None
        l, r = eq.replace("□", "x").replace("X", "x").split("=")
        lv, rv = G.ev(G.prep(l, True), v), G.ev(G.prep(r, True), v)
        if lv == rv:
            return True, ""
        for c in range(-1000, 1001):  # 找正确答案只在整数里试；小数、分数的方程只说不对
            if G.ev(G.prep(l, True), c) == G.ev(G.prep(r, True), c):
                return False, f"应该是 {var}={c}"
        return False, f"{var}={G.num(v)} 代回去两边不相等"
    parts = [p.strip() for p in s.split("=")]
    if len(parts) < 2 or not all(parts):
        return None
    if REM.search(parts[-1]):
        if len(parts) != 2 or "÷" not in parts[0] and "/" not in parts[0]:
            return None
        q, r = [Fr(G.prep(t)) for t in REM.split(parts[-1], 1)]
        tot = G.ev(G.prep(parts[0]))
        ab = re.split(r"[÷/]", G.prep(parts[0]))
        if len(ab) != 2:
            return None
        dvd, dvs = Fr(ab[0]), Fr(ab[1])
        rq, rr = divmod(dvd, dvs)
        ok = q == rq and r == rr
        return (True, "") if ok else (False, f"应该是 {G.num(rq)}……{G.num(rr)}" + ("（余数要比除数小）" if r >= dvs else ""))
    vals = [G.ev(G.prep(p)) for p in parts]
    for i in range(1, len(vals)):
        if vals[i] != vals[0]:
            if len(vals) > 2:
                return False, f"第 {i} 步「{parts[i]}」错了，这一步应该等于 {G.num(vals[0])}"
            return False, f"应该是 {G.num(vals[0])}"
    return True, ""


def cmd_check(a):
    lines = list(a.items or [])
    if a.file:
        lines += hk.read_text(hk.need_file(a.file, ".txt", ".md", ".csv")).splitlines()
    lines = [l for l in (x.strip().strip("|").strip() for x in lines) if l and not l.startswith("#")]
    if not lines:
        raise hk.UserError("没有要核对的题：直接写「25+37=62」，或者 --file 题目.txt（一行一题）")
    right, wrong, skip = 0, [], []
    for i, line in enumerate(lines, 1):
        try:
            r = check_line(line)
        except (ValueError, ZeroDivisionError) as e:
            r = None if "看不懂" in str(e) else (False, str(e))
        if r is None:
            skip.append((i, line))
        elif r[0]:
            right += 1
        else:
            wrong.append((i, line, r[1]))
    tot = right + len(wrong)
    print(f"核对了 {tot} 题：对 {right} 题，错 {len(wrong)} 题" + (f"，正确率 {right * 100 // tot}%" if tot else ""))
    for i, line, why in wrong:
        print(f"  ✗ 第 {i} 题  {line}  → {why}")
    for i, line in skip:
        print(f"  ? 第 {i} 题  {line}  → 看不懂，没核对（应用题、比大小、估算要自己看）")
    if a.md:
        out = hk.new_path(Path(a.md).expanduser())
        rows = [f"# 错题本\n\n共 {tot} 题，对 {right} 题，错 {len(wrong)} 题。\n", "| 题号 | 原来写的 | 正确 |", "|---|---|---|"]
        rows += [f"| {i} | {line} | {why} |" for i, line, why in wrong]
        out.write_text("\n".join(rows) + "\n", encoding="utf-8")
        print(f"错题本：{out}")
    return 1 if wrong else 0


def cmd_types(a):
    for name, (_, lay, g, note) in G.TYPES.items():
        cols, rows = LAYOUT[lay][:2]
        print(f"{name}（{g} 年级起，一页 {cols * rows} 题）：{note}")
    print("\n不写 --type 时按年级出：" + "；".join(f"{g} 年级 {'、'.join(v)}" for g, v in G.DEFAULT.items()))
    return 0


def doctor():
    import PIL
    print(f"Python {sys.version.split()[0]}，Pillow {PIL.__version__}")
    for k in FONTS:
        try:
            f = None
            win = os.environ.get("WINDIR", r"C:\Windows")
            for pat in FONTS[k]:
                pat = win + pat if pat.startswith("\\") else pat
                f = f or next(iter(sorted(glob.glob(pat))), None)
            print(f"{FONT_CN[k]}（--font {k}）：{f or '没有'}")
        except OSError:
            pass
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="ks.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("gen", help="出练习纸 PDF（带答案页）")
    c.add_argument("--grade", type=int, required=True)
    c.add_argument("--type", help="题型，多个用逗号隔开（PY types 列出全部）")
    c.add_argument("--n", type=int, help="每页几题，默认排满一页")
    c.add_argument("--days", type=int, default=1, help="出几天的，每天一页、题目不一样")
    c.add_argument("--seed", type=int)
    c.add_argument("--title")
    c.add_argument("--font", choices=tuple(FONTS), default="hei")
    c.add_argument("--font-file")
    c.add_argument("--no-answer", action="store_true")
    c.add_argument("--png", action="store_true")
    c.add_argument("--out")
    c = s.add_parser("check", help="核对算好的题")
    c.add_argument("items", nargs="*")
    c.add_argument("--file")
    c.add_argument("--md", help="错题另存成 md")
    s.add_parser("types", help="列出题型")
    return hk.run(p, {"gen": cmd_gen, "check": cmd_check, "types": cmd_types}, argv)


if __name__ == "__main__":
    sys.exit(main())
