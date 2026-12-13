"""短视频脚本·分镜脚本：核对口播时长、每个镜头念不念得完、开头三秒、结尾引导、长句、念不顺的符号、极限词、功效、收益承诺、站外导流；排分镜表和拍摄清单 Excel，按口播出 SRT 字幕。
本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk
import vs_rules as R

SAMPLE = """标题：通勤包里只放这 5 样
平台：抖音
目标时长：40 秒

## 镜头 1（3 秒）
景别：特写
画面：手把包倒过来，东西哗啦倒在桌上
口播：包里东西越多，出门越慌。
字幕：通勤包只放 5 样

## 镜头 2（6 秒）
景别：俯拍
运镜：固定
画面：桌面上摆开五样东西，手一样一样点过去
口播：我用了三年，最后只留下这五样，每一样都有用。
道具：通勤包、充电宝、折叠伞、纸巾、润唇膏、钥匙扣

## 镜头 3（7 秒）
景别：近景
画面：充电宝插在手机上，屏幕显示电量从百分之十往上涨
口播：第一样，小一点的充电宝。一万毫安就够，太大的又沉又占地方。

## 镜头 4（6 秒）
景别：中景
运镜：跟拍
场景：地铁口
画面：走出地铁口，下雨，从包侧袋抽出折叠伞撑开
口播：第二样，折叠伞放侧袋，下雨不用翻包。

## 镜头 5（8 秒）
景别：近景
画面：纸巾、润唇膏、钥匙扣依次放进包的内袋，插入一个拉链特写
口播：剩下三样：纸巾、润唇膏、钥匙扣。小东西都放内袋，伸手就能摸到。

## 镜头 6（5 秒）
景别：中景
画面：背上包出门，回头对镜头笑
口播：你的通勤包里有什么？评论区说说。
音乐：轻快的吉他，结尾渐弱
"""


def show(issues):
    for lv, msg, tip in issues:
        print(f"  {lv} {msg}" + (f"：{tip}" if tip else ""))


def load(f):
    p = hk.need_file(f, ".txt", ".md", ".docx")
    meta, shots = R.parse(hk.read_text(p))
    return p, meta, shots


def cmd_sample(a):
    d = Path(a.out).expanduser() if a.out else Path(".")
    d.mkdir(parents=True, exist_ok=True)
    f = hk.new_path(d / "短视频脚本示例.md")
    f.write_text(SAMPLE, encoding="utf-8")
    print(f"示例：{f}")
    print("一个「## 镜头 N（几秒）」是一个镜头，下面写 画面、口播、字幕、景别、运镜、场景、道具、音乐；也可以写成 Markdown 表格，或者只写一段一段的口播。")
    return 0


def cmd_check(a):
    nbad = nall = 0
    for f in a.files:
        p, meta, shots = load(f)
        issues, total = R.check(meta, shots, a.speed, a.target)
        words = sum(R.say_len(s["say"]) for s in shots)
        print(f"【{p.name}】{len(shots)} 个镜头，口播 {words} 字，约 {total:.0f} 秒（按每秒 {a.speed:g} 个字）")
        for s in shots:
            flag = " ✘念不完" if s["sec_n"] and s["need"] > s["sec_n"] + 0.5 else ""
            print(f"  {R.mmss(s['start'])}-{R.mmss(s['end'])} 镜头 {s['no']}：{s['dur']:.1f} 秒，口播 {R.say_len(s['say'])} 字要 {s['need']:.1f} 秒{flag}")
        print("")
        if not issues:
            print("  没发现问题。")
        show(issues)
        nbad += sum(1 for x in issues if x[0] == "✘")
        nall += len(issues)
        print("")
    print(f"{nbad} 个要改，{nall - nbad} 个提醒。")
    print("时长按平均语速估算，正常说话每秒 4 个字左右，语速快的用 --speed 5；以实际录出来的为准。平台规则以发布页当前提示为准。")
    return 1 if nbad else 0


def cmd_xlsx(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    p, meta, shots = load(a.file)
    issues, total = R.check(meta, shots, a.speed, a.target)
    out = hk.new_path(Path(a.out).expanduser().with_suffix(".xlsx") if a.out else Path(p.stem + "-分镜表.xlsx"))
    wb = Workbook()
    ws = wb.active
    ws.title = "分镜表"
    title = meta.get("标题") or p.stem
    ws.append([f"{title}　{len(shots)} 个镜头，约 {total:.0f} 秒" + (f"　平台：{meta['平台']}" if meta.get("平台") else "")])
    ws["A1"].font = Font(bold=True, size=13)
    head = ["镜号", "时间", "时长(秒)", "景别", "运镜", "画面", "口播", "字幕", "音乐音效", "场景", "道具", "演员", "备注", "拍好了"]
    ws.append(head)
    for c in ws[2]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="FFF1E0")
    red = PatternFill("solid", fgColor="FFE0E0")
    for s in shots:
        ws.append([s["no"], f"{R.mmss(s['start'])}-{R.mmss(s['end'])}", round(s["dur"], 1), s["shot"], s["move"], s["pic"], s["say"],
                   s["sub"], s["music"], s["scene"], s["prop"], s["cast"], s["note"], ""])
        if s["sec_n"] and s["need"] > s["sec_n"] + 0.5:
            ws.cell(ws.max_row, 3).fill = red
            ws.cell(ws.max_row, 7).fill = red
    n = ws.max_row
    ws.append(["合计", "", f"=SUM(C3:C{n})"])
    ws[f"A{n + 1}"].font = ws[f"C{n + 1}"].font = Font(bold=True)
    for row in ws.iter_rows(min_row=3):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    for col, w in zip("ABCDEFGHIJKLMN", (5, 16, 7, 7, 7, 30, 34, 16, 12, 10, 14, 8, 12, 7)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "B3"

    ws2 = wb.create_sheet("拍摄清单")
    ws2.append(["按场景排，同一个场景的镜头一起拍；道具和演员出门前对一遍"])
    ws2["A1"].font = Font(bold=True)
    ws2.append(["场景", "镜号", "镜头数", "合计秒数", "道具", "演员", "备好了"])
    for c in ws2[2]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="FFF1E0")
    groups = {}
    for s in shots:
        groups.setdefault(s["scene"] or "（没写场景）", []).append(s)

    def uniq(vals):
        seen = []
        for v in vals:
            for x in re.split(r"[、，,；;\n]", v or ""):
                x = x.strip()
                if x and x not in seen:
                    seen.append(x)
        return "、".join(seen)
    for sc, ss in groups.items():
        ws2.append([sc, "、".join(s["no"] for s in ss), len(ss), round(sum(s["dur"] for s in ss), 1),
                    uniq(s["prop"] for s in ss), uniq(s["cast"] for s in ss), ""])
    allprop = uniq(s["prop"] for s in shots)
    if allprop:
        ws2.append([])
        ws2.append(["全部道具", "", "", "", allprop])
    for row in ws2.iter_rows(min_row=3):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    for col, w in zip("ABCDEFG", (16, 16, 7, 9, 36, 16, 8)):
        ws2.column_dimensions[col].width = w

    ws3 = wb.create_sheet("要改的地方")
    ws3.append(["级别", "问题", "怎么改"])
    for c in ws3[1]:
        c.font = Font(bold=True)
    for x in issues:
        ws3.append(list(x))
    if not issues:
        ws3.append(["", "没发现问题", ""])
    for row in ws3.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    for col, w in zip("ABC", (6, 50, 70)):
        ws3.column_dimensions[col].width = w
    for w_ in (ws, ws2, ws3):
        w_.page_setup.orientation = "landscape"
        w_.page_setup.fitToWidth = 1
        w_.page_setup.fitToHeight = 0
        w_.sheet_properties.pageSetUpPr.fitToPage = True
    wb.save(out)
    print(f"Excel：{out}（{len(shots)} 个镜头，约 {total:.0f} 秒；第二页拍摄清单按场景排，第三页是要改的地方）")
    bad = sum(1 for x in issues if x[0] == "✘")
    if bad:
        print(f"有 {bad} 个要改的，标红的镜头口播念不完。")
    return 0


def cmd_srt(a):
    p, meta, shots = load(a.file)
    R.timeline(shots, a.speed)
    rows = R.subs(shots, a.max)
    if not rows:
        raise hk.UserError("脚本里没有口播也没有字幕，出不了字幕")
    out = hk.new_path(Path(a.out).expanduser().with_suffix(".srt") if a.out else Path(p.stem + ".srt"))
    L = []
    for i, (s, e, t) in enumerate(rows, 1):
        L += [str(i), f"{R.srt_time(s)} --> {R.srt_time(e)}", t, ""]
    out.write_text("\n".join(L), encoding="utf-8")
    print(f"字幕：{out}（{len(rows)} 条，一行最多 {a.max} 个字，共 {rows[-1][1]:.0f} 秒）")
    print("时间是按字数估的，录好以后导入剪辑软件再对一下；要按真实录音对齐字幕用 hopkit-video-subs。")
    return 0


def doctor():
    import openpyxl
    print(f"Python {sys.version.split()[0]}，openpyxl {openpyxl.__version__}")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="vs.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="短视频脚本示例")
    c.add_argument("--out", help="放到哪个文件夹")
    c = s.add_parser("check", help="核对脚本")
    c.add_argument("files", nargs="+")
    c.add_argument("--speed", type=float, default=4.0, help="每秒念几个字，默认 4")
    c.add_argument("--target", type=float, help="目标时长（秒）")
    c = s.add_parser("xlsx", help="排分镜表和拍摄清单")
    c.add_argument("file")
    c.add_argument("--speed", type=float, default=4.0)
    c.add_argument("--target", type=float)
    c.add_argument("--out")
    c = s.add_parser("srt", help="按口播出字幕")
    c.add_argument("file")
    c.add_argument("--speed", type=float, default=4.0)
    c.add_argument("--max", type=int, default=16, help="一行最多几个字，默认 16")
    c.add_argument("--out")
    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "xlsx": cmd_xlsx, "srt": cmd_srt}, argv)


if __name__ == "__main__":
    sys.exit(main())
