"""白板动画·手绘动画：出讲解脚本骨架（开场问题、分几步、每步画什么、讲什么、多少秒），
按镜头给画面元素（框、箭头、人物、文字）和口播词；检查脚本（每步太长、画面字太多、
术语没解释、口播和画面对不上、总时长）；出分镜表 Excel、字幕 srt、配音纯文本。不联网。
真正画出来、动起来要调模型，转到 hopkit-slides-video / hopkit-video-clip（收费）。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk

SPEED = 4.2
SUB_MAX = 16
LONG = 26

KINDS = {
    "科普": ("把一个概念讲明白", 3, ["开场：一个反常识的问题或常见误区", "打比方：用一个生活里的东西类比",
                                  "拆开：分 2～3 步讲清楚", "例子：一个具体例子", "收尾：一句话记住"]),
    "教程": ("教一个操作、一个工具怎么用", 4, ["开场：做完能得到什么", "准备：需要什么",
                                          "第一步", "第二步", "第三步", "常见错误", "收尾：检查清单"]),
    "产品原理": ("讲一件产品为什么好用", 3, ["开场：用户的麻烦", "以前怎么解决、哪里不好",
                                        "里面的原理（画剖面、流程）", "实际效果", "收尾：适合谁"]),
    "数据说明": ("把一组数字讲清楚", 3, ["开场：结论先说", "数字是什么、怎么来的", "看图：变化和对比",
                                    "为什么会这样", "收尾：意味着什么"]),
    "历史故事": ("讲一段来龙去脉", 4, ["开场：一个悬念", "背景：人和时间", "转折：发生了什么",
                                  "结果", "收尾：和今天的关系"]),
}
ELEM = ["方框", "圆圈", "箭头", "人物", "图标", "文字", "表格", "时间轴", "对比图", "剖面图"]


def count(s):
    return len(re.findall(r"[0-9A-Za-z一-鿿]", s))


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s or "")[:24] or "白板脚本"


def out_file(o, default):
    return hk.new_path(Path(o).expanduser() if o else Path.cwd() / default)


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
    for n in KINDS:
        if k and (k in n or n in k):
            return n, KINDS[n]
    raise hk.UserError(f"类型写：{'、'.join(KINDS)}")


def sentences(text):
    return [x.strip() for x in re.split(r"[。！？!?；;\n]+", text) if x.strip()]


def paragraphs(text):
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


def load(a):
    if a.text:
        return "白板脚本", a.text.replace("\\n", "\n")
    if not a.file:
        raise hk.UserError("给一个脚本文件（md、txt、Word），或者用 --text 直接贴")
    f = hk.need_file(a.file, ".md", ".txt", ".docx")
    t = hk.read_text(f)
    title = next((x.strip("# ").strip() for x in t.splitlines() if x.strip()), "白板脚本")
    return title, t


# ---------- 骨架 ----------

def script_md(kind, topic, minutes, elems):
    name, (desc, _m, steps) = kind
    total = round(minutes * 60)
    lines = [f"# 白板动画脚本骨架：{topic or '【讲什么】'}", "",
             f"类型：{name}（{desc}）　时长：{minutes:g} 分钟（{total} 秒）　语速：每秒 {SPEED} 字", "",
             "> 每个镜头只画一个东西，画完停 1～2 秒再讲下一句；一屏文字不超过 12 个字。", ""]
    if elems:
        lines.append("可以用的画面元素：" + "、".join(elems))
    lines += ["", "## 镜头安排", ""]
    n = len(steps)
    each = minutes * 60 / n
    t = 0.0
    for i, s in enumerate(steps, 1):
        d = each
        w = round(d * SPEED)
        lines += [f"### 镜头 {i}：{s}（{fmt_t(t)}–{fmt_t(t + d)}，约 {w} 字）", "",
                  "- 画面：画什么（一个方框／一条箭头／一个人物），先画什么后画什么",
                  "- 口播：这段讲什么，一句一个信息",
                  "", "（写在这里）", ""]
        t += d
    lines += ["## 收尾要求", "",
              "- 最后一屏留 3 秒，把结论和下一步写出来", "- 全程一只手在画的感觉；不要每屏都换背景", ""]
    return "\n".join(lines)


# ---------- 检查 ----------

def check(text, kind, minutes=None):
    issues = []
    name, (_, _m, steps) = kind
    body = re.sub(r"^#{1,3}.*$", "", text, flags=re.M)
    sents = sentences(body)
    chars = sum(count(s) for s in sents)
    if not chars:
        raise hk.UserError("脚本里没读出正文；给一个 md、txt 或 Word 文件，或者用 --text 直接贴")
    st = {"chars": chars, "secs": chars / SPEED, "sents": sents, "n": len(sents)}
    ps = paragraphs(text)

    holes = sorted(set(re.findall(r"【[^】]{0,30}】|\[[^\]]{0,30}\]|××+", body)))
    if holes:
        issues.append(("✘", "还有没填的地方：" + "、".join(holes[:8])))
    first = st["sents"][0] if st["sents"] else ""
    if first and re.match(r"^(大家好|各位好|哈喽|hello|hi|今天给大家|今天我们来)", first, re.I):
        issues.append(("⚠", f"第一句是「{first[:12]}…」；白板动画开头用一个问题或一个误区更抓人"))
    longs = [s for s in st["sents"] if count(s) > LONG]
    if longs:
        issues.append(("⚠", f"{len(longs)} 句超过 {LONG} 字，一口气念不完（最长 {count(max(longs, key=count))} 字）"))
    # 每屏画的东西和字数
    for sec, txt in ps:
        c = count(txt)
        if c > 160:
            issues.append(("⚠", f"「{sec}」{c} 字，一个镜头讲太久了；拆成两个镜头"))
    # 画面字
    caps = re.findall(r"画面[：:]\s*(.+)", body)
    for c in caps:
        if count(c) > 24:
            issues.append(("⚠", f"画面文字太多（{count(c)} 字）：「{c[:20]}…」；一屏不超过 12 个字，其余放口播"))
            break
    # 术语
    terms = re.findall(r"[A-Za-z]{3,}", body)
    if terms and not re.search(r"就是|指的是|意思是|说的是", body):
        issues.append(("·", "出现了英文术语，第一次出现时用一句话解释一下"))
    # 步数
    if len(ps) and len(ps) < len(steps) - 1:
        issues.append(("⚠", f"骨架一般分 {len(steps)} 个镜头，这份只有 {len(ps)} 段"))
    # 时长
    if minutes:
        target = minutes * 60
        if st["secs"] > target * 1.3:
            issues.append(("⚠", f"约 {st['secs']:.0f} 秒，比 {target:.0f} 秒长；删掉重复和形容词"))
        elif st["secs"] < target * 0.6:
            issues.append(("⚠", f"约 {st['secs']:.0f} 秒，比 {target:.0f} 秒短；每步补一个例子或细节"))
    else:
        issues.append(("·", f"没给时长；按每秒 {SPEED} 字，这条约 {fmt_t(st['secs'])}"))
    if not re.search(r"比如|例如|举个例子|好比|就像", body):
        issues.append(("⚠", "全篇没有例子；白板动画靠一个具体例子撑着，加一个"))
    return issues, st, ps


def report(issues, st, title, kind):
    print(f"【{title}】{kind[0]}　约 {st['chars']} 字　约 {fmt_t(st['secs'])}　{st['n']} 句")
    for lv, msg in issues:
        print(f"{lv} {msg}")
    if not issues:
        print("✔ 没查出明显问题")
    if not any(lv == "✘" for lv, _ in issues):
        print("\n下一步：board 出分镜表和字幕、export 出配音文本；画出来转 hopkit-slides-video 或 hopkit-video-clip（收费，先报价）。")


# ---------- 分镜、字幕、配音 ----------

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


def cmd_board(a):
    title, text = load(a)
    ps = paragraphs(text)
    if not ps:
        raise hk.UserError("脚本里没读出正文；按「## 镜头名」分段")
    speed = a.speed or SPEED
    rows, t = [], 0.0
    for n, body in ps:
        d = count(body) / speed
        rows.append((n, body, t, t + d))
        t += d
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    wb = Workbook()
    ws = wb.active
    ws.title = "分镜表"
    ws.append(["镜号", "时间", "时长(秒)", "镜头", "画面（画什么）", "口播词", "字幕"])
    thin = Side(style="thin", color="CCCCCC")
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2E6B4F")
        c.alignment = Alignment(horizontal="center", vertical="center")
    for i, (n, body, t0, t1) in enumerate(rows, 1):
        m = re.search(r"画面[：:]\s*(.+)", body)
        draw = m.group(1) if m else "先画标题，再按讲解顺序画"
        say = re.sub(r"画面[：:].*", "", body).strip() or "（这一段没写口播）"
        ws.append([i, f"{fmt_t(t0)}–{fmt_t(t1)}", round(t1 - t0, 1), n, draw, say, " / ".join(sub_chunks(say))])
    for col, w in zip("ABCDEFG", [6, 14, 9, 20, 40, 56, 42]):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    out = out_file(a.out, f"分镜表_{safe(title)}.xlsx")
    wb.save(str(out))
    print(f"已存：{out}（{len(rows)} 个镜头，约 {t:.0f} 秒）")
    subs, tt, idx = [], 0.0, 1
    for n, body, _, _ in rows:
        say = re.sub(r"画面[：:].*", "", body).strip()
        for s in sub_chunks(say):
            d = count(s) / speed
            subs.append((idx, tt, tt + d, s))
            idx, tt = idx + 1, tt + d
    srt = out_file(a.srt or str(out.with_suffix(".srt")), f"字幕_{safe(title)}.srt")
    lines = []
    for i, t0, t1, s in subs:
        lines += [str(i), f"{srt_t(t0)} --> {srt_t(t1)}", s, ""]
    srt.write_text("\n".join(lines), encoding="utf-8")
    print(f"已存：{srt}（{len(subs)} 条字幕）")
    return 0


def cmd_export(a):
    title, text = load(a)
    lines = []
    for n, body in paragraphs(text):
        say = re.sub(r"画面[：:].*", "", body).strip()
        lines.append(f"[{n}] {say}" if a.tags else say)
    b = "\n".join(lines) + "\n"
    out = out_file(a.out, f"配音_{safe(title)}.txt")
    out.write_text(b, encoding="utf-8")
    print(f"已存：{out}（{len(lines)} 段，{count(b)} 字，约 {count(b) / (a.speed or SPEED):.0f} 秒）")
    print("配音：hopkit-voiceover（收费，先报价）。")
    return 0


SAMPLE = """# 白板动画脚本：为什么天是蓝的

## 开场问题
大家好，今天讲一个每个人小时候都问过的问题：天为什么是蓝的？

## 打比方
想象阳光是一大袋彩色小球，一起从天上往下倒。

## 拆开讲
空气里有很多很小的分子，蓝色小球最容易被它们弹开，弹得到处都是。

## 例子
傍晚太阳斜着照，光要穿过更厚的空气，蓝色被弹没了，就剩下红色。

## 收尾
所以天是蓝的，不是因为海，是因为空气把蓝光散射开了。
"""


def cmd_sample(a):
    out = out_file(a.out, "白板脚本_示例.md")
    out.write_text(SAMPLE, encoding="utf-8")
    print(f"已存：{out}\n这份故意写得缺例子，跑 check 看能查出什么：\n  wb.py check {out.name} --kind 科普 --minutes 2")
    return 0


def cmd_kinds(a):
    for k, (desc, m, steps) in KINDS.items():
        print(f"【{k}】{desc}，一般 {m} 分钟\n  镜头：" + " → ".join(steps) + "\n")
    print("画面元素：" + "、".join(ELEM))
    print("一屏文字不超过 12 个字；每个镜头只画一个东西，画完停 1～2 秒再讲。")
    return 0


def doctor():
    import openpyxl
    print(f"Python {sys.version.split()[0]}，openpyxl {openpyxl.__version__}")
    print("这个技能在本机运行，不联网、不用 Key。")
    print("真正画出动画要调模型：hopkit-slides-video、hopkit-video-clip（收费，先报价）。\n结论：可以用。")
    return 0


def cmd_script(a):
    kind = get_kind(a.kind)
    if not (0.5 <= a.minutes <= 10):
        raise hk.UserError("时长写 0.5～10 分钟")
    elems = [x.strip() for x in re.split(r"[,，;；]", a.elements) if x.strip()] if a.elements else []
    md = script_md(kind, a.topic, a.minutes, elems)
    out = out_file(a.out, f"白板脚本_{kind[0]}_{safe(a.topic or '')}.md")
    out.write_text(md + "\n", encoding="utf-8")
    print(md)
    print(f"\n已存：{out}")
    return 0


def cmd_check(a):
    title, text = load(a)
    kind = get_kind(a.kind)
    issues, st, ps = check(text, kind, a.minutes)
    report(issues, st, title, kind)
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="wb.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    s.add_parser("kinds", help="五类白板动画的镜头结构")
    c = s.add_parser("script", help="出脚本骨架")
    c.add_argument("topic", nargs="?")
    c.add_argument("--kind", default="科普")
    c.add_argument("--minutes", type=float, default=3)
    c.add_argument("--elements", help="要用的画面元素，逗号分隔")
    c.add_argument("--out")
    c = s.add_parser("check", help="检查脚本")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--kind", default="科普")
    c.add_argument("--minutes", type=float)
    c = s.add_parser("board", help="出分镜表 Excel 和字幕")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--speed", type=float)
    c.add_argument("--out")
    c.add_argument("--srt")
    c = s.add_parser("export", help="出配音纯文本")
    c.add_argument("file", nargs="?")
    c.add_argument("--text")
    c.add_argument("--tags", action="store_true")
    c.add_argument("--speed", type=float)
    c.add_argument("--out")
    c = s.add_parser("sample", help="出一份示例脚本")
    c.add_argument("--out")
    return hk.run(p, {"kinds": cmd_kinds, "script": cmd_script, "check": cmd_check,
                      "board": cmd_board, "export": cmd_export, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
