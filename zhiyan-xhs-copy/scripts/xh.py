"""小红书文案：核对标题字数、正文长度、话题标签、表情、广告法极限词、功效用语、站外导流；出能直接粘贴的文字、几篇笔记的 Excel。
本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

import hk_route as hk
import xh_rules as R

SAMPLE = """通勤包里常备的 5 样小东西🎒

在公司坐了三年工位，包里这几样是用下来真离不开的，都是自己买的，不是广告～

1️⃣ 折叠水杯
硅胶的，压扁了只有手机厚，开会、出差都带着。缺点是装热水有点软，要握下面。

2️⃣ 迷你充电宝
5000 毫安，口红大小，够手机充一次。地铁上刷剧刷到 20% 的时候真的救命。

3️⃣ 一次性洗脸巾
加完班脸油油的，擦一下再去吃饭。一包 20 片，一个月刚好。

4️⃣ 折叠衣架
在工位挂外套，不用搭在椅背上压出褶子。

5️⃣ 薄荷糖
下午三点犯困时含一颗，比喝第三杯咖啡强。

📝 小结：都是几块到几十块的东西，买之前想清楚自己的通勤场景，别跟风一次买齐。

你们包里还有什么必带的？评论区说说～

#通勤好物 #打工人 #上班族 #包里有什么 #职场好物
"""


def show(issues):
    for lv, msg, tip in issues:
        print(f"  {lv} {msg}" + (f"：{tip}" if tip else ""))


def load(files):
    out = []
    for f in files:
        p = hk.need_file(f, ".txt", ".md", ".docx")
        out += R.split_notes(hk.read_text(p), p.name)
    return out


def cmd_check(a):
    notes = load(a.files)
    nbad = nall = 0
    for e in notes:
        issues = R.check(e)
        print(f"【{e.name}】标题「{e.title}」{R.length(e.title)} 字，正文 {R.length(e.body)} 字，话题 {len(e.tags)} 个，表情 {len(R.emojis(e.title + e.body))} 个")
        if not issues:
            print("  没发现问题。")
        show(issues)
        nbad += sum(1 for x in issues if x[0] == "✘")
        nall += len(issues)
        print("")
    if len(notes) > 1:
        rows = []
        for i in range(len(notes)):
            for j in range(i + 1, len(notes)):
                s = R.similar(notes[i].body, notes[j].body)
                if s >= 0.4:
                    rows.append(("提醒", f"「{notes[i].name}」和「{notes[j].name}」有 {s:.0%} 的句子一样", "几篇内容太像会被判搬运、重复，换个角度写"))
        if rows:
            print("【几篇一起看】")
            show(rows)
            nall += len(rows)
            print("")
    print(f"{nbad} 个要改，{nall - nbad} 个提醒。")
    print("字数按一个汉字、字母、标点、表情各算一个，和 App 里可能差一两个，发之前在 App 里再看一眼。")
    return 1 if nbad else 0


def cmd_title(a):
    nbad = 0
    for t in a.titles:
        issues = R.check_title(t)
        print(f"{R.length(t):>3} 字  {t}")
        show(issues)
        nbad += sum(1 for x in issues if x[0] == "✘")
    return 1 if nbad else 0


def cmd_text(a):
    notes = load([a.file])
    out = hk.new_path(Path(a.out).expanduser().with_suffix(".txt") if a.out else Path(Path(a.file).stem + "-可粘贴.txt"))
    sep = "\n" + "—" * 12 + "\n\n"
    out.write_text(sep.join(e.text() for e in notes), encoding="utf-8")
    print(f"可粘贴的文字：{out}（{len(notes)} 篇；标题、正文、话题之间空一行）")
    print("话题标签发布时在 App 里重新输入「#」从弹出的话题里选，才会变成能点的蓝色话题。")
    bad = [(e, x) for e in notes for x in R.check(e) if x[0] == "✘"]
    for e, (lv, msg, tip) in bad:
        print(f"  {lv} 【{e.name}】{msg}")
    return 1 if bad else 0


def cmd_xlsx(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    notes = load(a.files)
    out = hk.new_path(Path(a.out or "笔记清单.xlsx").expanduser().with_suffix(".xlsx"))
    wb = Workbook()
    ws = wb.active
    ws.title = "笔记清单"
    ws.append(["序号", "标题", "标题字数", "正文", "正文字数", "话题", "要改", "提醒", "发布日期", "发了没"])
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="FDE8E8")
    for i, e in enumerate(notes, 1):
        issues = R.check(e)
        ws.append([i, e.title, R.length(e.title), e.body, R.length(e.body), " ".join("#" + t for t in e.tags),
                   "；".join(m for lv, m, _ in issues if lv == "✘"), "；".join(m for lv, m, _ in issues if lv != "✘"), "", ""])
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    for col, w in zip("ABCDEFGHIJ", (6, 24, 8, 60, 8, 24, 24, 30, 12, 8)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "C2"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    wb.save(out)
    print(f"Excel：{out}（{len(notes)} 篇，后两列留给你排期、打勾）")
    return 0


def cmd_sample(a):
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path("小红书笔记示例.md"))
    out.write_text(SAMPLE, encoding="utf-8")
    print(f"示例：{out}")
    print("格式：第一行标题，空一行写正文，最后一行写话题；几篇放一个文件时用一行「---」隔开。示例里的东西是编的，只看写法。")
    return 0


def doctor():
    import openpyxl
    print(f"Python {sys.version.split()[0]}，openpyxl {openpyxl.__version__}")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="xh.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="示例笔记")
    c.add_argument("--out")
    c = s.add_parser("check", help="核对笔记")
    c.add_argument("files", nargs="+")
    c = s.add_parser("title", help="核对几个候选标题")
    c.add_argument("titles", nargs="+")
    c = s.add_parser("text", help="出能直接粘贴的文字")
    c.add_argument("file")
    c.add_argument("--out")
    c = s.add_parser("xlsx", help="几篇笔记列成 Excel")
    c.add_argument("files", nargs="+")
    c.add_argument("--out")
    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "title": cmd_title, "text": cmd_text, "xlsx": cmd_xlsx}, argv)


if __name__ == "__main__":
    sys.exit(main())
