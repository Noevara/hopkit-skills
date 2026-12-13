"""MBTI·性格测试：本机题库（简版 20 题、完整版 48 题），在对话里一题题问，答完算出 16 型性格倾向、
每个维度偏多少，讲长处、盲点、做事方式、怎么相处；能出结果卡片、打印用的问卷，看两个人怎么相处、团队缺什么。
题目是自己写的，不是官方量表，不是心理诊断。不联网、不要 Key、免费。"""
from __future__ import annotations

import argparse
import os
import re
import sys
from pathlib import Path

import hk_route as hk
import mbti_rules as R

FONTS = [r"AlibabaPuHuiTi.*-(85-Bold|75-SemiBold|65-Medium)", r"(SourceHanSans|NotoSansCJK|NotoSansSC).*(Bold|Medium)",
         r"HarmonyOS_Sans_SC_(Bold|Medium)", r"MiSans-(Bold|Semibold|Medium)", r"wqy-(zenhei|microhei)", r"STHeiti Medium",
         r"Hiragino Sans GB", r"msyhbd", r"msyh\.", r"simhei", r"PingFang"]
CODE_RX = re.compile(r"\b([EI][SN][TF][JP])(?:-[AT])?\b", re.I)
_path = {}
_font = {}


# ---------- 字体 ----------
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


def wrap(text, px, max_w):
    f = font(px)
    lines, cur = [], ""
    for ch in text:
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


# ---------- 出题 ----------
def cmd_questions(a):
    n = len(R.QUESTIONS) if a.full else R.SHORT
    lo = max(1, a.start or 1)
    hi = min(n, a.end or n)
    if lo > hi:
        raise hk.UserError(f"题号范围不对，这一版是 1～{n} 题")
    print(f"性格倾向小测试（{'完整版' if a.full else '简版'} {n} 题），这次出第 {lo}～{hi} 题")
    print("凭第一反应选，选平时的你、不是理想中的你；两个都像就选 C（差不多）。\n")
    for i in range(lo, hi + 1):
        _, stem, x, y, _ = R.QUESTIONS[i - 1]
        print(f"{i}. {stem}\n   A. {x}\n   B. {y}")
    print(f"\n答完写成：1A 2B 3C …，用 score 算结果（{'加 --full' if a.full else '简版不用加参数'}）")
    return 0


# ---------- 算分 ----------
def parse_answers(s):
    raw = s
    p = Path(s).expanduser()
    if len(s) < 200 and p.suffix.lower() in (".txt", ".md", ".docx") and p.exists():
        raw = hk.read_text(p)
    t = raw.upper().replace("Ａ", "A").replace("Ｂ", "B").replace("Ｃ", "C")
    t = re.sub(r"差不多|都有|一样|中间", "C", t)
    pairs = re.findall(r"(\d+)\s*[.:：、．\-)）]?\s*(?:选)?\s*([ABC])", t)
    ans = {}
    if pairs:
        for i, x in pairs:
            ans[int(i)] = x
    else:
        seq = re.sub(r"[^ABC]", "", t)
        if len(seq) > len(R.QUESTIONS):
            raise hk.UserError(f"按顺序写了 {len(seq)} 个答案，完整版只有 {len(R.QUESTIONS)} 题；多写了的话删掉，或者写成「1A 2B …」带题号")
        ans = {i + 1: x for i, x in enumerate(seq)}
    if not ans:
        raise hk.UserError("没认出答案。写成「1A 2B 3C …」，或者按顺序写「ABBAC…」（C 是差不多）")
    return ans


def score(ans, full=None):
    top = max(ans)
    if top > len(R.QUESTIONS):
        raise hk.UserError(f"题号 {top} 超出范围，完整版一共 {len(R.QUESTIONS)} 题")
    n = len(R.QUESTIONS) if (full or top > R.SHORT) else R.SHORT
    miss = [i for i in range(1, n + 1) if i not in ans]
    res = {}
    for dim, (_, l, *_r) in R.DIMS.items():
        left = cnt = 0.0
        for i, (d, _, _, _, pole) in enumerate(R.QUESTIONS[:n], 1):
            if d != dim or i not in ans:
                continue
            cnt += 1
            x = ans[i]
            left += 0.5 if x == "C" else (1 if (x == "A") == (pole == l) else 0)
        if cnt < 3:
            raise hk.UserError(f"「{R.DIMS[dim][0]}」这一组答了不到 3 题，算不准；漏了第 {'、'.join(map(str, miss[:12]))} 题")
        res[dim] = (round(left * 100 / cnt), int(cnt))
    code, alt = "", []
    for dim, (pct, _) in res.items():
        l, r = R.DIMS[dim][1], R.DIMS[dim][4]
        code += l if pct > 50 else r
        if pct == 50:
            alt.append(dim)
    return {"n": n, "miss": miss, "dims": res, "code": code, "tie": alt}


def clarity(pct):
    d = abs(pct - 50)
    return "两边一样" if d == 0 else "接近中间" if d < 10 else "中等" if d < 25 else "明显"


def bar(pct, w=20):
    k = round(pct * w / 100)
    return "█" * k + "░" * (w - k)


def flip(code, dim):
    i = list(R.DIMS).index(dim)
    l, r = R.DIMS[dim][1], R.DIMS[dim][4]
    return code[:i] + (r if code[i] == l else l) + code[i + 1:]


def show_type(code, head=True):
    nick, one, good, blind, work, talk, stress, grow = R.TYPES[code]
    if head:
        print(f"{code}（{nick}）")
    print(f"一句话：{one}\n")
    print("长处：\n" + "\n".join("  · " + x for x in good))
    print("可能的盲点：\n" + "\n".join("  · " + x for x in blind))
    print(f"做事方式：{work}")
    print(f"和 TA 相处：{talk}")
    print(f"压力大时：{stress}")
    print(f"可以试试：{grow}")


def cmd_score(a):
    ans = parse_answers(" ".join(a.answers))
    r = score(ans, a.full)
    code = r["code"]
    who = f"{a.name}的" if a.name else "你的"
    print(f"{who}结果：{code}（{R.TYPES[code][0]}）· {'完整版' if r['n'] > R.SHORT else '简版'} {r['n']} 题\n")
    for dim, (pct, cnt) in r["dims"].items():
        title, l, ln, _, rr, rn, _ = R.DIMS[dim]
        side, p = (f"{ln} {l}", pct) if pct >= 50 else (f"{rn} {rr}", 100 - pct)
        lean = "两边一样 50%" if pct == 50 else f"偏{side} {p}%（{clarity(pct)}）"
        print(f"  {ln} {l} {bar(pct)} {rn} {rr}   {lean}")
    if r["miss"]:
        print(f"\n△ 漏了第 {'、'.join(map(str, r['miss']))} 题，按答了的算")
    print()
    show_type(code, head=False)
    near = [d for d, (p, _) in r["dims"].items() if abs(p - 50) < 10]
    if near:
        print()
        for d in near:
            print(f"◇ {R.DIMS[d][0]}（{R.DIMS[d][1]}/{R.DIMS[d][4]}）两边差不多，也看看 {flip(code, d)}（{R.TYPES[flip(code, d)][0]}）：type {flip(code, d)}")
    if r["n"] == R.SHORT:
        print("\n简版题少，想更准一点做完整版 48 题：questions --full")
    if a.card:
        print(f"\n结果卡片：{make_card(r, a)}")
    print("\n" + R.TIP)
    return 0


def cmd_type(a):
    m = CODE_RX.search(a.code)
    if not m:
        raise hk.UserError("写 4 个字母的类型，比如 INFP、ESTJ")
    code = m.group(1).upper()
    show_type(code)
    print()
    for dim, (title, l, ln, ld, rr, rn, rd) in R.DIMS.items():
        mine = l if l in code else rr
        print(f"  {title}：{mine}（{ln if mine == l else rn}）— {ld if mine == l else rd}")
    print("\n" + R.TIP)
    return 0


def cmd_match(a):
    codes = [m.group(1).upper() for m in CODE_RX.finditer(" ".join(a.codes))]
    if len(codes) != 2:
        raise hk.UserError("写两个类型，比如：match INFP ENTJ")
    names = (a.names or ["甲", "乙"])[:2]
    if len(names) < 2:
        names.append("乙")
    x, y = codes
    print(f"{names[0]} {x}（{R.TYPES[x][0]}）× {names[1]} {y}（{R.TYPES[y][0]}）\n")
    for i, (dim, (title, *_)) in enumerate(R.DIMS.items()):
        if x[i] == y[i]:
            print(f"◇ {title}：都是 {x[i]}。{R.SAME[x[i]]}")
        else:
            print(f"◆ {title}：{x[i]} 和 {y[i]} 不一样。{R.DIFF[dim]}")
    if x == y:
        print(f"\n和 {x} 相处：{R.TYPES[x][5]}")
    else:
        print(f"\n和{names[0]}相处：{R.TYPES[x][5]}")
        print(f"和{names[1]}相处：{R.TYPES[y][5]}")
    print("\n任何两种类型都能处得好，类型不一样是互补，一样也有一样的坑；关键是知道对方和自己哪里不同。")
    print(R.TIP)
    return 0


# ---------- 团队 ----------
def read_team(f):
    rows = []
    if f.suffix.lower() in (".xlsx", ".csv"):
        if f.suffix.lower() == ".csv":
            import csv
            with f.open(encoding="utf-8-sig") as fh:
                lines = [" ".join(c for c in row if c) for row in csv.reader(fh)]
        else:
            from openpyxl import load_workbook
            ws = load_workbook(str(f), read_only=True, data_only=True).active
            lines = [" ".join(str(c) for c in row if c is not None) for row in ws.iter_rows(values_only=True)]
    else:
        lines = hk.read_text(f).splitlines()
    for ln in lines:
        m = CODE_RX.search(ln)
        if not m:
            continue
        name = re.sub(r"[\s,，:：、|\t-]+", " ", (ln[:m.start()] + ln[m.end():])).strip() or f"第{len(rows) + 1}位"
        rows.append((name, m.group(1).upper()))
    return rows


def cmd_team(a):
    f = hk.need_file(a.file, ".txt", ".md", ".docx", ".xlsx", ".csv")
    rows = read_team(f)
    if len(rows) < 2:
        raise hk.UserError("名单里没认出至少两个人的类型。每行写「名字 INTJ」")
    from collections import Counter
    n = len(rows)
    cnt = Counter(ch for _, c in rows for ch in c)
    print(f"团队 {n} 人\n")
    for dim, (title, l, ln, _, rr, rn, _) in R.DIMS.items():
        print(f"  {title}：{ln} {l} {cnt[l]:>2} 人  {bar(cnt[l] * 100 / n, 12)}  {rn} {rr} {cnt[rr]:>2} 人")
    groups = {"NT": "爱分析、看方向", "NF": "重意义、重人", "SJ": "重规矩、靠得住", "SP": "爱行动、会应变"}
    print()
    for g, desc in groups.items():
        who = [f"{nm}（{c}）" for nm, c in rows if R.group(c) == g]
        if who:
            print(f"  {g} {desc}：" + "、".join(who))
    lack = [ch for dim in R.DIMS.values() for ch in (dim[1], dim[4]) if cnt[ch] * 4 < n] if n >= 4 else []
    if lack:
        print("\n可能的盲点：")
        for ch in lack:
            print("  △ " + R.LACK[ch])
        print("  → 盲点不是缺点：开会时专门留一个环节补这一块，或者请擅长的人把关")
    else:
        print("\n各个维度的人都有，比较均衡；分工时让大家各展所长。")
    out = Path(a.out).expanduser() if a.out else Path("团队性格.xlsx")
    out = hk.new_path(out)
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "成员"
    ws.append(["名字", "类型", "昵称", "长处", "和 TA 相处"])
    for nm, c in rows:
        t = R.TYPES[c]
        ws.append([nm, c, t[0], "；".join(t[2]), t[5]])
    ws2 = wb.create_sheet("统计")
    ws2.append(["维度", "一边", "人数", "另一边", "人数"])
    for dim, (title, l, ln, _, rr, rn, _) in R.DIMS.items():
        ws2.append([title, f"{ln} {l}", cnt[l], f"{rn} {rr}", cnt[rr]])
    for w in (ws, ws2):
        for c in w[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="34469A")
        for col, wd in zip("ABCDE", (12, 8, 12, 44, 50)):
            w.column_dimensions[col].width = wd
        for row in w.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        w.freeze_panes = "A2"
    wb.save(str(out))
    print(f"\nExcel：{out}")
    print("\n" + R.TIP)
    return 0


# ---------- 打印问卷 ----------
def cmd_sheet(a):
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor
    n = len(R.QUESTIONS) if a.full else R.SHORT
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name = "宋体"
    st.font.size = Pt(11)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    h = doc.add_paragraph()
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = h.add_run(a.title or f"性格倾向小测试（{'完整版' if a.full else '简版'} {n} 题）")
    run.bold = True
    run.font.size = Pt(18)
    doc.add_paragraph("姓名：____________　　日期：____________")
    doc.add_paragraph("凭第一反应选，选平时的你、不是理想中的你；两个都像就勾「差不多」。没有对错，大约 "
                      f"{max(3, n // 6)} 分钟。")
    for i, (_, stem, x, y, _) in enumerate(R.QUESTIONS[:n], 1):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.keep_with_next = True
        p.add_run(f"{i}. {stem}").bold = True
        for k, opt in enumerate((f"□ A. {x}", f"□ B. {y}", "□ 差不多")):
            p = doc.add_paragraph(opt)
            p.paragraph_format.left_indent = Pt(18)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0 if k < 2 else 4)
            p.paragraph_format.keep_with_next = k < 2
    doc.add_paragraph()
    p = doc.add_paragraph("答完把答案写成「1A 2B 3C …」发给助手算结果。")
    p.runs[0].font.color.rgb = RGBColor(0x55, 0x55, 0x55)
    p = doc.add_paragraph(R.TIP)
    p.runs[0].font.size = Pt(9)
    p.runs[0].font.color.rgb = RGBColor(0x88, 0x88, 0x88)
    out = Path(a.out).expanduser() if a.out else Path(f"性格测试问卷-{'48' if a.full else '20'}题.docx")
    out = hk.new_path(out)
    doc.save(str(out))
    print(f"问卷：{out}（{n} 题，A4 打印）")
    print("收回来后把每个人的答案写成「1A 2B …」用 score 算；多人的结果汇成「名字 类型」一行一个，用 team 看团队。")
    return 0


# ---------- 卡片 ----------
def make_card(r, a):
    from PIL import Image, ImageDraw
    find_font(a.font)
    code = r["code"]
    nick, one, good, blind, work, talk, stress, grow = R.TYPES[code]
    bg, fg = R.COLORS[R.group(code)]
    W, H, x0 = 1080, 1440, 90
    img = Image.new("RGB", (W, H), bg)
    d = ImageDraw.Draw(img)
    d.ellipse([W - 360, -200, W + 160, 320], fill=tuple(min(255, c + 12) for c in bg))
    d.ellipse([-180, H - 380, 260, H + 60], fill=tuple(max(0, c - 10) for c in bg))
    y = 90
    head = (a.name + "的性格倾向") if a.name else "我的性格倾向"
    d.text((x0, y), head, font=font(36), fill=(90, 90, 100))
    y += 70
    d.text((x0, y), code, font=font(170), fill=fg)
    cw = font(170).getlength(code)
    d.text((x0 + cw + 30, y + 92), nick, font=font(58), fill=fg)
    y += 230
    for ln in wrap(one, 34, W - 2 * x0)[:3]:
        d.text((x0, y), ln, font=font(34), fill=(60, 60, 70))
        y += 50
    y += 30
    bw = W - 2 * x0 - 260
    for dim, (pct, _) in r["dims"].items():
        title, l, ln, _, rr, rn, _ = R.DIMS[dim]
        on, off = fg, (150, 150, 158)
        d.text((x0, y), f"{ln} {l}", font=font(30), fill=on if pct > 50 else off)
        d.text((W - x0 - 100, y), f"{rr} {rn}", font=font(30), fill=on if pct <= 50 else off)
        bx = x0 + 130
        d.rounded_rectangle([bx, y + 8, bx + bw, y + 34], radius=13, fill=(255, 255, 255))
        k = bw * pct / 100
        if pct >= 50:
            d.rounded_rectangle([bx, y + 8, bx + max(26, k), y + 34], radius=13, fill=fg)
            tag = f"{pct}%"
            d.text((bx + 12, y + 6), tag, font=font(22), fill=(255, 255, 255))
        else:
            d.rounded_rectangle([bx + k, y + 8, bx + bw, y + 34], radius=13, fill=fg)
            tag = f"{100 - pct}%"
            d.text((bx + bw - 12 - font(22).getlength(tag), y + 6), tag, font=font(22), fill=(255, 255, 255))
        y += 64
    y += 20
    box_top = y
    blocks = [("长处", ["· " + g for g in good]), ("可以试试", [grow]), ("和我相处", [talk])]
    items, h = [], 34
    for title, paras in blocks:
        part = [("h", title)] + [("t", ln) for para in paras for ln in wrap(para, 31, W - 2 * x0 - 20)]
        ph = 52 + 44 * (len(part) - 1) + 12
        if box_top + h + ph > H - 140:
            break
        items += part + [("gap", "")]
        h += ph
    box_bot = box_top + h + 10
    d.rounded_rectangle([x0 - 30, box_top, W - x0 + 30, box_bot], radius=28, fill=(255, 255, 255))
    y = box_top + 34
    for kind, txt in items:
        if kind == "h":
            d.text((x0, y), txt, font=font(36), fill=fg)
            y += 52
        elif kind == "t":
            d.text((x0, y), txt, font=font(31), fill=(60, 60, 70))
            y += 44
        else:
            y += 12
    tip = "性格倾向小测试 · 不是诊断，没有好坏"
    d.text(((W - font(28).getlength(tip)) / 2, H - 80), tip, font=font(28), fill=(120, 120, 130))
    out = Path(a.out).expanduser() if a.out else Path(f"性格测试-{(a.name + '-') if a.name else ''}{code}.png")
    out = hk.new_path(out)
    img.save(str(out))
    return out


# ---------- 其他 ----------
SAMPLE_TEAM = ["张伟 INTJ", "李娜 ENFP", "王磊 ISTJ", "刘洋 ESFJ", "陈静 INFP", "杨帆 ENTJ", "赵敏 ISFJ", "周杰 ISTP"]
SAMPLE_ANS = "1A 2B 3B 4A 5B 6A 7A 8B 9A 10B 11B 12C 13B 14A 15A 16B 17A 18C 19B 20A"


def cmd_sample(a):
    folder = Path(a.out or "性格测试示例").expanduser()
    folder.mkdir(parents=True, exist_ok=True)
    (folder / "团队名单.txt").write_text("\n".join(SAMPLE_TEAM) + "\n", encoding="utf-8")
    (folder / "示例答案.txt").write_text(SAMPLE_ANS + "\n", encoding="utf-8")
    print(f"示例：{folder / '团队名单.txt'}（8 人）、{folder / '示例答案.txt'}（简版 20 题）")
    print(f'试一下：score "{folder / "示例答案.txt"}" --card　｜　team "{folder / "团队名单.txt"}"　｜　match INFP ENTJ')
    return 0


def doctor():
    import PIL
    print(f"Python {sys.version.split()[0]}，Pillow {PIL.__version__}")
    for mod, name in (("openpyxl", "openpyxl"), ("docx", "python-docx")):
        try:
            __import__(mod)
            print(f"{name} 可用")
        except ImportError:
            print(f"{name} 没装（团队 Excel / 打印问卷要用）")
    hit = find_font()
    print("中文字体：" + (hit[0] if hit else "没找到（出卡片要 --font 指定字体）"))
    print(f"题库：完整版 {len(R.QUESTIONS)} 题，简版 {R.SHORT} 题；类型说明 {len(R.TYPES)} 种")
    print("这个技能不联网、不用 Key。结果只帮你了解自己，不是心理诊断。")
    print("结论：可以用。" if hit else "结论：能测，出卡片要先装中文字体或用 --font。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="mbti.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("questions", help="出题（在对话里问）")
    c.add_argument("--full", action="store_true", help="完整版 48 题，默认简版 20 题")
    c.add_argument("--from", dest="start", type=int, help="从第几题开始")
    c.add_argument("--to", dest="end", type=int, help="到第几题")
    c = s.add_parser("score", help="算结果")
    c.add_argument("answers", nargs="+", help="答案，如 1A 2B 3C …，或按顺序 ABBAC…，或 .txt 文件")
    c.add_argument("--full", action="store_true", help="按完整版算（答了 21 题以上会自动按完整版）")
    c.add_argument("--name", help="名字（写在卡片上）")
    c.add_argument("--card", action="store_true", help="出结果卡片 PNG")
    c.add_argument("--font", help="字体文件路径")
    c.add_argument("--out", help="卡片存到哪（.png）")
    c = s.add_parser("type", help="看一种类型的说明")
    c.add_argument("code", help="比如 INFP")
    c = s.add_parser("match", help="两个人怎么相处")
    c.add_argument("codes", nargs="+", help="两个类型，比如 INFP ENTJ")
    c.add_argument("--names", nargs="+", help="两个人的称呼")
    c = s.add_parser("team", help="看团队的性格分布和盲点")
    c.add_argument("file", help="名单：每行「名字 INTJ」，txt / md / docx / xlsx / csv")
    c.add_argument("--out", help="Excel 存到哪")
    c = s.add_parser("sheet", help="出打印用的问卷 Word")
    c.add_argument("--full", action="store_true")
    c.add_argument("--title")
    c.add_argument("--out")
    c = s.add_parser("sample", help="出示例名单和答案")
    c.add_argument("--out")
    return hk.run(p, {"questions": cmd_questions, "score": cmd_score, "type": cmd_type, "match": cmd_match,
                      "team": cmd_team, "sheet": cmd_sheet, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
