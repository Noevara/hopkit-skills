"""春联、对联：本机核对平仄（末字仄收平收、节奏点平仄相反、三平尾、重字、叠字、数字颜色方位对得上没有），
出上联、下联、横批、福字的图（PNG）和按实际尺寸打印的 PDF。不联网、不要 Key、免费。"""
from __future__ import annotations

import argparse
import glob
import os
import platform
import re
import sys
from pathlib import Path

import hk_route as hk

PUNCT = re.compile(r"[，,。.、；;：:！!？?\s]+")
HAN = re.compile(r"^[一-鿿]+$")
# 普通话读平声、旧时是入声的常用字（按平水韵算仄）
RU = set("一七八十出发白福国节竹学德敌直识石实食习席读族足毒独达答杂合盒集急级极及吉即积击激活舌折哲接杰洁结截觉决绝"
         "菊局橘屋烛逐叔熟淑俗薄博伯泊驳脱托说缺阔泼拔罚乏夹甲压鸭押插察滴笛锡惜息熄昔析夕吸悉膝媳袭峡狭侠匣辖协胁"
         "鹤阁格隔革割鸽则责泽择宅得额职织执值植殖侄汁失湿拾蚀黑忽喝哭秃突出督卓啄捉桌琢浊酌着勺杓福幅蝠服伏拂佛"
         "扑仆朴瀑叠蝶碟跌牒谍贴帖铁切别憋鳖撇灭杀刷擦搭塌塔拉八扒剥钵拨泼摸跋魄迫约曰月阅越悦粤乐药岳跃")
NUM = set("一二三四五六七八九十百千万亿两双半零")
COLOR = set("红黄蓝绿青紫白黑赤橙丹朱翠碧彩苍素")
# 平仄两读、对联里常碰到的多音字
POLY = set("看过思听望教重长为行相应数中将胜更量兴乐好少种调降转传处当分和正盛差朝难便王骑令占担任禁论")
DIR = set("东南西北上下左右前后中里外内")
FONTS = {
    "kai": [r"\Fonts\simkai.ttf", r"\Fonts\STKAITI.TTF",
            "/System/Library/AssetsV2/com_apple_MobileAsset_Font*/*/AssetData/Kaiti.ttc",
            "/Library/Fonts/Kaiti.ttc", "/usr/share/fonts/truetype/arphic/ukai.ttc",
            "/usr/share/fonts/opentype/noto/NotoSerifCJK-Bold.ttc"],
    "xing": [r"\Fonts\STXINGKA.TTF", "/System/Library/AssetsV2/com_apple_MobileAsset_Font*/*/AssetData/Xingkai.ttc"],
    "li": [r"\Fonts\SIMLI.TTF", r"\Fonts\STLITI.TTF",
           "/System/Library/AssetsV2/com_apple_MobileAsset_Font*/*/AssetData/Libian.ttc"],
    "wei": [r"\Fonts\STXINWEI.TTF", "/System/Library/AssetsV2/com_apple_MobileAsset_Font*/*/AssetData/Weibei.ttc"],
    "song": [r"\Fonts\simsun.ttc", "/System/Library/Fonts/Supplemental/Songti.ttc",
             "/usr/share/fonts/opentype/noto/NotoSerifCJK-Bold.ttc"],
    "hei": [r"\Fonts\msyhbd.ttc", r"\Fonts\simhei.ttf", "/System/Library/Fonts/STHeiti Medium.ttc",
            "/System/Library/Fonts/PingFang.ttc", "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
            "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc"],
}
FONT_CN = {"kai": "楷体", "xing": "行楷", "li": "隶书", "wei": "魏碑", "song": "宋体", "hei": "黑体"}
STYLES = {"gold": ("#c1121f", "#f4c95d", "#8a0a14"), "black": ("#d0142c", "#1a1a1a", "#8a0a14"),
          "pink": ("#e63946", "#fff3c4", "#a4161a")}


def clean(s):
    return PUNCT.sub("，", (s or "").strip()).strip("，")


def tones(text, old):
    """返回每个字的 (字, 拼音, 平/仄, 多音提示)"""
    from pypinyin import Style, pinyin
    chars = text.replace("，", "")
    ctx = pinyin(chars, style=Style.TONE3, neutral_tone_with_five=True)
    out = []
    for ch, py in zip(chars, ctx):
        p = py[0]
        t = p[-1] if p[-1].isdigit() else "5"
        pz = "平" if t in "12" else "仄"
        note = f"多音字，按 {p} 算{pz}，读音不对就换个字或核对一下" if ch in POLY else ""
        if old and pz == "平" and ch in RU:
            pz, note = "仄", "旧读入声，按平水韵算仄"
        elif not old and pz == "平" and ch in RU:
            note = note or "旧读入声（按平水韵算仄）"
        out.append((ch, p, pz, note))
    return out


def beats(n):
    """节奏点（从 0 起）：二四六……和末字"""
    pts = list(range(1, n, 2))
    if n - 1 not in pts:
        pts.append(n - 1)
    return pts


def check_pair(up, down, hp="", old=False):
    """返回 (要改, 提醒, 信息)"""
    bad, warn, info = [], [], []
    up, down = clean(up), clean(down)
    for nm, s in (("上联", up), ("下联", down)):
        if not s:
            raise hk.UserError(f"{nm}是空的")
        if not HAN.match(s.replace("，", "")):
            raise hk.UserError(f"{nm}里有不是汉字的东西：{s}")
    su, sd = up.split("，"), down.split("，")
    if len(up.replace("，", "")) != len(down.replace("，", "")):
        bad.append(f"字数不一样：上联 {len(up.replace('，', ''))} 字，下联 {len(down.replace('，', ''))} 字")
        return bad, warn, info, None, None
    if [len(x) for x in su] != [len(x) for x in sd]:
        bad.append(f"分句的字数对不上：上联 {'/'.join(str(len(x)) for x in su)}，下联 {'/'.join(str(len(x)) for x in sd)}")
        return bad, warn, info, None, None
    tu, td = tones(up, old), tones(down, old)
    if tu[-1][2] == "平" and td[-1][2] == "仄":
        bad.append(f"上联末字「{tu[-1][0]}」是平声、下联末字「{td[-1][0]}」是仄声：上下联可能放反了，交换一下")
    else:
        if tu[-1][2] != "仄":
            bad.append(f"上联末字「{tu[-1][0]}」（{tu[-1][1]}）是平声，上联要用仄声字收尾"
                       + (f"（「{tu[-1][0]}」旧读入声，按平水韵算仄，加 --old 按平水韵核对）" if tu[-1][0] in RU else ""))
        if td[-1][2] != "平":
            bad.append(f"下联末字「{td[-1][0]}」（{td[-1][1]}）是仄声，下联要用平声字收尾"
                       + (f"（「{td[-1][0]}」旧读入声，按平水韵也是仄）" if td[-1][0] in RU else ""))
    i0, miss, flat = 0, [], []
    for a, b in zip(su, sd):
        n = len(a)
        pts = beats(n)
        for k in pts[:-1] if (i0 + n == len(tu)) else pts:
            if tu[i0 + k][2] == td[i0 + k][2]:
                miss.append(f"第 {i0 + k + 1} 字「{tu[i0 + k][0]}」「{td[i0 + k][0]}」都是{tu[i0 + k][2]}")
        for nm, t in (("上联", tu), ("下联", td)):
            seq = [t[i0 + k][2] for k in pts]
            for x, y, k in zip(seq, seq[1:], pts[1:]):
                if x == y and not (k == n - 1 and n % 2):
                    flat.append(f"{nm}「{a if nm == '上联' else b}」第 {pts[pts.index(k) - 1] + 1}、{k + 1} 字都是{x}")
        if n >= 5:
            if all(t[2] == "平" for t in td[i0 + n - 3:i0 + n]) and i0 + n == len(td):
                warn.append(f"下联结尾三个字都是平声（三平尾）：{b[-3:]}")
            if all(t[2] == "仄" for t in tu[i0 + n - 3:i0 + n]) and i0 + n == len(tu):
                warn.append(f"上联结尾三个字都是仄声（三仄尾）：{a[-3:]}")
        i0 += n
    if miss:
        (bad if len(miss) * 2 > len(beats(len(tu))) else warn).append("上下联节奏点平仄没相反：" + "；".join(miss))
    for x in flat:
        warn.append("节奏点没有平仄交替：" + x)
    U, D = up.replace("，", ""), down.replace("，", "")
    for i, (a, b) in enumerate(zip(U, D)):
        if a == b and not (i > 0 and U[i - 1] == a) and not (i + 1 < len(U) and U[i + 1] == a):
            warn.append(f"上下联第 {i + 1} 字都是「{a}」，同一位置重字")
    for i in range(len(U) - 1):
        if (U[i] == U[i + 1]) != (D[i] == D[i + 1]):
            warn.append(f"第 {i + 1}～{i + 2} 字叠字没对上：「{U[i:i + 2]}」对「{D[i:i + 2]}」")
    rep = sorted({c for c in U if c in D and U.index(c) != D.index(c)} - {U[i] for i in range(len(U) - 1) if U[i] == U[i + 1]})
    if rep:
        warn.append(f"上下联用了同样的字：{'、'.join(rep)}（有意的重复可以不改）")
    for i, (a, b) in enumerate(zip(U, D)):
        for S, nm in ((NUM, "数字"), (COLOR, "颜色"), (DIR, "方位")):
            if (a in S) != (b in S) and a not in "上下中" and b not in "上下中":
                info.append(f"第 {i + 1} 字「{a}」对「{b}」：{nm}词一般对{nm}词")
    if hp:
        hp = clean(hp).replace("，", "")
        if len(hp) != 4:
            info.append(f"横批一般 4 个字，现在 {len(hp)} 个")
    for t in tu + td:
        if t[3]:
            info.append(f"「{t[0]}」{t[3]}")
    return bad, warn, list(dict.fromkeys(info)), tu, td


def show(up, down, hp, old, quiet=False):
    bad, warn, info, tu, td = check_pair(up, down, hp, old)
    print(f"上联：{clean(up)}")
    if tu:
        print("      " + "".join(t[2] for t in tu))
    print(f"下联：{clean(down)}")
    if td:
        print("      " + "".join(t[2] for t in td))
        mark = "".join("↑" if i in set(beats(len(tu))) else "　" for i in range(len(tu)))
        print("      " + mark + "（↑ 是节奏点）")
    if hp:
        print(f"横批：{clean(hp).replace('，', '')}")
    for x in bad:
        print(f"  ✘ {x}")
    for x in warn:
        print(f"  ⚠ {x}")
    if not quiet:
        for x in info:
            print(f"  · {x}")
    verdict = "要改" if bad else ("基本合格（⚠ 是可以更讲究的地方）" if warn else "平仄合格")
    print(f"  结论：{verdict}")
    return len(bad), len(warn)


def parse_file(f):
    out = []
    lines = [x.strip() for x in hk.read_text(f).splitlines() if x.strip()]
    i = 0
    while i < len(lines):
        ln = re.sub(r"^\s*(\d+[.、．)]|[-*])\s*", "", lines[i])
        parts = [p for p in re.split(r"[|｜/]", ln) if p.strip()]
        m = {k: v for k, v in re.findall(r"(上联|下联|横批)[：:]\s*([^\s|｜/]+(?:，[^\s|｜/]+)*)", ln)}
        if m.get("上联") and m.get("下联"):
            out.append((m["上联"], m["下联"], m.get("横批", "")))
        elif len(parts) >= 2:
            out.append((parts[0], parts[1], parts[2] if len(parts) > 2 else ""))
        elif ln.startswith("上联") and i + 1 < len(lines) and lines[i + 1].startswith("下联"):
            up = re.sub(r"^上联[：:]\s*", "", ln)
            dn = re.sub(r"^下联[：:]\s*", "", lines[i + 1])
            hp = ""
            if i + 2 < len(lines) and lines[i + 2].startswith("横批"):
                hp = re.sub(r"^横批[：:]\s*", "", lines[i + 2])
                i += 1
            out.append((up, dn, hp))
            i += 1
        i += 1
    if not out:
        raise hk.UserError("文件里没认出对联：一行写「上联｜下联｜横批」，或者分行写「上联：…」「下联：…」「横批：…」")
    return out


def cmd_check(a):
    if a.file:
        pairs = parse_file(hk.need_file(a.file, ".txt", ".md", ".docx"))
    else:
        if not a.up or not a.down:
            raise hk.UserError("写上联和下联：check 春回大地千山秀 日照神州万象新 --hp 万象更新")
        pairs = [(a.up, a.down, a.hp or "")]
    print(f"平仄按{'平水韵（入声字算仄）' if a.old else '普通话（新声韵）'}算。\n")
    res = []
    for i, (u, d, h) in enumerate(pairs, 1):
        if len(pairs) > 1:
            print(f"【{i}】")
        try:
            res.append((i, *show(u, d, h, a.old, a.quiet)))
        except hk.UserError as e:
            print(f"  ✘ {e}")
            res.append((i, 9, 0))
        print()
    if len(pairs) > 1:
        ok = [i for i, b, w in res if b == 0]
        print(f"共 {len(pairs)} 副，平仄合格的：{'、'.join(map(str, ok)) or '没有'}")
    return 1 if all(b for _, b, _ in res) else 0


def find_font(key, file=None):
    if file:
        p = Path(file).expanduser()
        if not p.exists():
            raise hk.UserError(f"找不到字体文件：{file}")
        return str(p), p.stem
    win = os.environ.get("WINDIR", r"C:\Windows")
    for k in [key] + [x for x in ("kai", "xing", "li", "wei", "song", "hei") if x != key]:
        for pat in FONTS[k]:
            pat = win + pat if pat.startswith("\\") else pat
            for f in sorted(glob.glob(pat)):
                return f, FONT_CN[k]
    raise hk.UserError("电脑上没找到中文字体，用 --font-file 指定一个 .ttf / .ttc 文件")


def load_font(path, size):
    from PIL import ImageFont
    return ImageFont.truetype(path, size, index=0)


def draw_text_cell(img, ch, box, font, color, shadow):
    from PIL import ImageDraw
    d = ImageDraw.Draw(img)
    x0, y0, x1, y1 = box
    l, t, r, b = d.textbbox((0, 0), ch, font=font)
    x = x0 + (x1 - x0 - (r - l)) / 2 - l
    y = y0 + (y1 - y0 - (b - t)) / 2 - t
    off = max(2, font.size // 60)
    d.text((x + off, y + off), ch, font=font, fill=shadow)
    d.text((x, y), ch, font=font, fill=color)


def strip(text, cell, vertical, font_path, style, ratio=0.82):
    from PIL import Image, ImageDraw
    bg, fg, sh = STYLES[style]
    n = len(text)
    pad = int(cell * 0.18)
    W, H = (cell + 2 * pad, n * cell + 2 * pad) if vertical else (n * cell + 2 * pad, cell + 2 * pad)
    img = Image.new("RGB", (W, H), bg)
    d = ImageDraw.Draw(img)
    g = int(cell * 0.06)
    d.rectangle([g, g, W - g - 1, H - g - 1], outline=fg if style != "black" else "#f4c95d", width=max(2, cell // 90))
    font = load_font(font_path, int(cell * ratio))
    for i, ch in enumerate(text):
        box = (pad, pad + i * cell, pad + cell, pad + (i + 1) * cell) if vertical else \
            (pad + i * cell, pad, pad + (i + 1) * cell, pad + cell)
        draw_text_cell(img, ch, box, font, fg, sh)
    return img


def fu(cell, font_path, style, ch="福"):
    from PIL import Image, ImageDraw
    bg, fg, sh = STYLES[style]
    S = int(cell * 2.2)
    img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    d = ImageDraw.Draw(img)
    c, r = S / 2, S / 2 - 2
    d.polygon([(c, c - r), (c + r, c), (c, c + r), (c - r, c)], fill=bg)
    g = r * 0.9
    d.polygon([(c, c - g), (c + g, c), (c, c + g), (c - g, c)], outline=fg if style != "black" else "#f4c95d",
              width=max(2, cell // 90))
    font = load_font(font_path, int(S * 0.5))
    draw_text_cell(img, ch, (0, 0, S, S), font, fg, sh)
    return img


def cmd_make(a):
    up, down = clean(a.up).replace("，", ""), clean(a.down).replace("，", "")
    hp = clean(a.hp or "").replace("，", "")
    for nm, s in (("上联", up), ("下联", down), ("横批", hp)):
        if s and not HAN.match(s):
            raise hk.UserError(f"{nm}里有不是汉字的东西：{s}")
    if not up or not down:
        raise hk.UserError("要有上联和下联")
    if len(up) > 30 or len(hp) > 8:
        raise hk.UserError("上下联最多 30 个字，横批最多 8 个字")
    print("先核对一下平仄：")
    nb, _ = show(up, down, hp, a.old, quiet=True)
    if nb:
        print("  （有 ✘ 的地方也照样出图；要改的话改好再出一次）")
    print()
    fp, fname = find_font(a.font, a.font_file)
    from PIL import Image
    cell = 400
    U = strip(up, cell, True, fp, a.style)
    D = strip(down, cell, True, fp, a.style)
    hp_disp = hp if a.ltr else hp[::-1]
    Hs = strip(hp_disp, int(cell * 0.85), False, fp, a.style) if hp else None
    F = fu(cell, fp, a.style, a.fu) if a.fu else None
    out = Path(a.out).expanduser() if a.out else Path.cwd()
    out.mkdir(parents=True, exist_ok=True)
    stem = a.name or f"春联_{up[:4]}"
    files = []
    for img, nm in ((U, "上联"), (D, "下联"), (Hs, "横批"), (F, "福")):
        if img is not None:
            f = hk.new_path(out / f"{stem}_{nm}.png")
            img.save(f)
            files.append(f)
    # 预览：传统贴法上联在右，横批从右往左；--ltr 则上联在左、横批从左往右
    gap = cell
    door_w = max(Hs.width if Hs else 0, cell * 3)
    W = U.width + D.width + door_w + 2 * gap // 2 + 160
    top = (Hs.height + 60) if Hs else 60
    H = top + max(U.height, D.height) + 120
    prev = Image.new("RGB", (W, H), "#f3ede4")
    xL, xR = 80, W - 80 - U.width
    left, right = (U, D) if a.ltr else (D, U)
    prev.paste(left, (xL, top))
    prev.paste(right, (xR, top))
    from PIL import ImageDraw
    dd = ImageDraw.Draw(prev)
    dd.rectangle([xL + left.width + 40, top, xR - 40, H - 60], fill="#7a4a2a")
    dd.line([(W // 2, top), (W // 2, H - 60)], fill="#5a341c", width=6)
    if Hs:
        prev.paste(Hs, ((W - Hs.width) // 2, 30))
    if F:
        fs = F.resize((int(cell * 1.6), int(cell * 1.6)))
        for cx in ((xL + left.width + 40 + W // 2) // 2, (W // 2 + xR - 40) // 2):
            prev.paste(fs, (cx - fs.width // 2, top + int(cell * 1.2)), fs)
    scale = 1600 / prev.height if prev.height > 1600 else 1
    if scale < 1:
        prev = prev.resize((int(prev.width * scale), int(prev.height * scale)), Image.LANCZOS)
    fpv = hk.new_path(out / f"{stem}_预览.png")
    prev.save(fpv)
    files.append(fpv)
    # 打印用 PDF：每张一页，按 --width 厘米宽算实际尺寸
    pages = [x.convert("RGB") for x in (U, D, Hs, F) if x is not None]
    pdpi = (U.width) / (a.width / 2.54)
    fpdf = hk.new_path(out / f"{stem}_打印.pdf")
    pages[0].save(fpdf, save_all=True, append_images=pages[1:], resolution=pdpi)
    files.append(fpdf)
    hcm = U.height / pdpi * 2.54
    print(f"字体：{fname}；配色：{ {'gold': '红底金字', 'black': '红底黑字', 'pink': '红底米黄字'}[a.style] }")
    print(f"上下联打印尺寸约 {a.width:g} × {hcm:.0f} 厘米（--width 改宽度）")
    print("写好了：")
    for f in files:
        print(f"  {f}")
    if a.ltr:
        print("怎么贴：横批从左往右读，上联贴在左边（人面对大门的左手边），下联贴在右边。")
    else:
        print("怎么贴：横批从右往左读，上联贴在右边（人面对大门的右手边），下联贴在左边。")
    print("打印：PDF 每张一页，打印店按原尺寸打；家里打印机可以选「海报 / 平铺」分几张打再拼。")
    return 0


def doctor():
    print(f"Python {platform.python_version()}（{platform.system()}）")
    import PIL
    import pypinyin
    print(f"Pillow {PIL.__version__}，pypinyin {pypinyin.__version__}")
    for k in ("kai", "xing", "li", "wei"):
        try:
            f, n = find_font(k)
            print(f"{FONT_CN[k]}（--font {k}）：{'有' if n == FONT_CN[k] else '没有，会用' + n + '代替'}")
        except hk.UserError:
            print(f"{FONT_CN[k]}（--font {k}）：没有")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="couplet.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("check", help="核对平仄")
    c.add_argument("up", nargs="?")
    c.add_argument("down", nargs="?")
    c.add_argument("--hp", help="横批")
    c.add_argument("--file", help="一个文件里写好几副，逐副核对")
    c.add_argument("--old", action="store_true", help="按平水韵（入声字算仄）")
    c.add_argument("--quiet", action="store_true")
    c = s.add_parser("make", help="出春联图和打印 PDF")
    c.add_argument("up")
    c.add_argument("down")
    c.add_argument("--hp", default="")
    c.add_argument("--fu", nargs="?", const="福", default="")
    c.add_argument("--style", choices=tuple(STYLES), default="gold")
    c.add_argument("--font", choices=tuple(FONTS), default="kai")
    c.add_argument("--font-file")
    c.add_argument("--ltr", action="store_true", help="横批从左往右，上联贴左边")
    c.add_argument("--width", type=float, default=30, help="上下联宽度（厘米）")
    c.add_argument("--old", action="store_true")
    c.add_argument("--name")
    c.add_argument("--out")

    def make(a):
        if not 5 <= a.width <= 120:
            raise hk.UserError("--width 写 5～120 厘米")
        return cmd_make(a)
    return hk.run(p, {"check": cmd_check, "make": make}, argv)


if __name__ == "__main__":
    sys.exit(main())
