"""视频总结·视频转文字：读视频导出的字幕（srt、vtt、ass）或者已有文字稿（txt、md、Word），
合并成段落、按时间切章节、出总结骨架（一句话、三句话、要点、时间线、行动项、金句），
检查总结稿（时间点在不在视频里、数字和人名在原文找不到、覆盖了哪几段、空话）；出章节 Excel、
带时间点的 Markdown 和纯文本。不联网、不上传视频。要转写没有字幕的视频，转 hopkit-meeting-minutes（收费）。"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import hk_route as hk

SUB = {".srt", ".vtt", ".ass", ".ssa", ".txt", ".md", ".docx"}
TIME = re.compile(r"(?:(\d+):)?(\d{1,2}):(\d{2})[.,](\d{1,3})")
ARROW = re.compile(r"^\s*(\S+)\s*-->\s*(\S+)")
TAG = re.compile(r"<[^>]+>|\{[^}]*\}")


# ---------- 读字幕 ----------

def to_sec(s):
    m = TIME.search(s or "")
    if not m:
        return None
    h, mi, se, ms = m.groups()
    return int(h or 0) * 3600 + int(mi) * 60 + int(se) + int(ms.ljust(3, "0")) / 1000


def fmt(sec, short=False):
    sec = max(0, sec)
    h, r = divmod(int(sec), 3600)
    m, s = divmod(r, 60)
    if short or not h:
        return f"{m}:{s:02d}"
    return f"{h}:{m:02d}:{s:02d}"


def fmt2(sec):
    sec = max(0, sec)
    h, r = divmod(int(sec), 3600)
    m, s = divmod(r, 60)
    return f"{h}:{m:02d}:{s:02d}"


def clean(t):
    t = TAG.sub("", t)
    t = re.sub(r"^\s*-\s*", "", t)
    return re.sub(r"\s+", " ", t).strip()


def parse_srt(text):
    """→ [(开始, 结束, 文本)]"""
    rows = []
    blocks = re.split(r"\n\s*\n", text.replace("\r\n", "\n").replace("\r", "\n"))
    for b in blocks:
        lines = [x for x in b.split("\n") if x.strip()]
        t0 = t1 = None
        body = []
        for line in lines:
            m = ARROW.match(line)
            if m:
                t0, t1 = to_sec(m.group(1)), to_sec(m.group(2))
                if t0 is None or t1 is None:
                    # 有的 srt 用 1:02.500 这种省略小时的写法
                    t0, t1 = to_sec("0:" + m.group(1)), to_sec("0:" + m.group(2))
                continue
            if re.fullmatch(r"\d+", line.strip()):
                continue
            body.append(clean(line))
        if body and t0 is not None:
            rows.append((t0, t1 if t1 is not None else t0, " ".join(x for x in body if x)))
    return rows


def parse_ass(text):
    rows = []
    for line in text.splitlines():
        if not line.lower().startswith("dialogue:"):
            continue
        parts = line.split(",", 9)
        if len(parts) < 10:
            continue
        t0, t1 = to_sec(parts[1]), to_sec(parts[2])
        body = clean(re.sub(r"\\N|\\n", " ", parts[9]))
        if t0 is not None and body:
            rows.append((t0, t1 or t0, body))
    return rows


def parse_plain(text):
    """没有时间轴：一行一句，时间按每秒 4.5 字估"""
    out, t = [], 0.0
    for line in text.splitlines():
        s = clean(line)
        if not s or s.startswith("#"):
            continue
        d = max(0.6, len(re.findall(r"[0-9A-Za-z一-鿿]", s)) / 4.5)
        out.append((t, t + d, s))
        t += d
    return out


def load(a):
    f = hk.need_file(a.file, *SUB)
    text = hk.read_text(f)
    ext = f.suffix.lower()
    if ext in (".srt", ".vtt"):
        rows = parse_srt(text)
    elif ext in (".ass", ".ssa"):
        rows = parse_ass(text)
    else:
        rows = parse_plain(text)
    if not rows:
        raise hk.UserError(f"{f.name} 里没读出字幕；检查是不是标准 srt／vtt／ass，或者直接给 txt 文字稿")
    return f, text, rows


# ---------- 合并成段落 ----------

def merge(rows, gap=2.0, maxlen=90):
    """相邻字幕合成段落：间隔超过 gap 秒或太长就断"""
    ps, cur = [], None
    for t0, t1, s in rows:
        if cur and t0 - cur[1] <= gap and len(cur[2]) + len(s) < maxlen:
            cur[1] = t1
            cur[2] += ("，" if cur[2] and not cur[2][-1] in "。！？，；：" else "") + s
        else:
            if cur:
                ps.append(tuple(cur))
            cur = [t0, t1, s]
    if cur:
        ps.append(tuple(cur))
    return ps


def cmd_parse(a):
    f, _, rows = load(a)
    ps = merge(rows, a.gap, a.maxlen)
    dur = rows[-1][1]
    chars = sum(len(re.findall(r"[0-9A-Za-z一-鿿]", s)) for _, _, s in rows)
    print(f"{f.name}：{len(rows)} 条字幕，{len(ps)} 段，{fmt2(dur)}，约 {chars} 字\n")
    for t0, t1, s in ps[:a.show]:
        print(f"[{fmt(t0)}] {s}")
    if len(ps) > a.show:
        print(f"……还有 {len(ps) - a.show} 段")
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"{f.stem}_文字稿.txt")
    out.write_text("\n".join(f"[{fmt(t0)}] {s}" for t0, _, s in ps) + "\n", encoding="utf-8")
    print(f"\n已存：{out}")
    return 0


# ---------- 章节 ----------

def chapters(ps, every=None, n=None):
    if n:
        size = max(1, len(ps) // n)
        groups = [ps[i:i + size] for i in range(0, len(ps), size)][:n]
    else:
        every = every or 180
        groups, cur, start = [], [], ps[0][0] if ps else 0
        for p in ps:
            if cur and p[0] - start >= every:
                groups.append(cur)
                cur, start = [], p[0]
            cur.append(p)
        if cur:
            groups.append(cur)
    return groups


def cmd_chapters(a):
    f, _, rows = load(a)
    ps = merge(rows, a.gap, a.maxlen)
    gs = chapters(ps, a.every, a.n)
    print(f"{f.name}：{len(ps)} 段 → {len(gs)} 个章节\n")
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "章节"
    ws.append(["章节", "开始", "时长", "字数额", "内容"])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2E6B4F")
    for i, g in enumerate(gs, 1):
        t0, t1 = g[0][0], g[-1][1]
        body = "".join(x[2] for x in g)
        title = body[:24] + ("…" if len(body) > 24 else "")
        ws.append([i, fmt2(t0), fmt(t1 - t0), len(re.findall(r"[0-9A-Za-z一-鿿]", body)), body])
        print(f"{i}. [{fmt2(t0)}–{fmt2(t1)}] {title}")
    for col, w in zip("ABCDE", [6, 10, 10, 9, 100]):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"{f.stem}_章节.xlsx")
    wb.save(str(out))
    print(f"\n已存：{out}")
    md = [f"# {f.stem} 章节", ""]
    for i, g in enumerate(gs, 1):
        md += [f"## {i}. {fmt2(g[0][0])}–{fmt2(g[-1][1])}", "", "".join(x[2] for x in g), ""]
    mdp = hk.new_path(out.with_suffix(".md"))
    mdp.write_text("\n".join(md), encoding="utf-8")
    print(f"已存：{mdp}")
    return 0


# ---------- 总结骨架 ----------

def outline_md(name, ps, dur):
    n = len(ps)
    lines = [f"# 视频总结骨架：{name}", "",
             f"时长 {fmt2(dur)}，{n} 段。照这个骨架写，别复述全文。", "",
             "## 一句话总结", "", "- 这条视频讲了什么、给谁看、看完能拿走什么（30 字以内）", "",
             "## 三句话总结", "", "- 第一句：问题／背景", "- 第二句：核心做法或观点", "- 第三句：结论或建议", "",
             "## 要点（5～8 条）", ""]
    for t0, t1, s in ps:
        if len(s) > 18:
            lines.append(f"- [{fmt(t0)}] 从这段里提炼一条：{s[:26]}…")
    lines += ["", "## 时间线", ""]
    for g in chapters(ps, 180, None)[:8]:
        lines.append(f"- {fmt2(g[0][0])}–{fmt2(g[-1][1])}：这一段讲什么（一句话）")
    lines += ["", "## 行动项（有就写，没有就不写）", "", "- 看完要做什么、谁做、什么时候", "",
              "## 金句（原话，标时间）", "", "- 「……」（mm:ss）", "",
              "> 总结只写视频里有的，不补充视频外的事实；数字、人名、结论要能在原文找到。"]
    return "\n".join(lines)


def cmd_outline(a):
    f, _, rows = load(a)
    ps = merge(rows, a.gap, a.maxlen)
    md = outline_md(a.name or f.stem, ps, rows[-1][1])
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / f"总结骨架_{f.stem}.md")
    out.write_text(md + "\n", encoding="utf-8")
    print(md)
    print(f"\n已存：{out}\n写完跑 check：sum.py check {out.name} --srt {f.name}")
    return 0


# ---------- 检查总结 ----------

def nums(s):
    return set(re.findall(r"\d+(?:\.\d+)?(?:%|万|亿|元|分钟|小时|天|人|次)?", s))


def cmd_check(a):
    f, text, rows = load(a)
    s = hk.read_text(hk.need_file(a.report, ".md", ".txt", ".docx"))
    body = re.sub(r"^#{1,3}.*$", "", s, flags=re.M)
    issues = []
    dur = rows[-1][1]
    full = "".join(x[2] for x in rows)
    if len(re.findall(r"[一-鿿]", body)) < 60:
        issues.append(("⚠", f"总结只有 {len(re.findall(r'[一-鿿]', body))} 个汉字，太短，像提纲不像总结"))
    # 时间点
    times = re.findall(r"(?:(\d+):)?(\d{1,2}):(\d{2})", body)
    for h, m, sec in times:
        t = int(h or 0) * 3600 + int(m) * 60 + int(sec)
        if t > dur + 5:
            issues.append(("⚠", f"时间点 {h + ':' if h else ''}{m}:{sec} 超出视频时长（{fmt2(dur)}）"))
            break
    # 数字核对
    plain = re.sub(r"(?:\d+:)?\d{1,2}:\d{2}", " ", body)   # 时间点里的数字不算「编造的数字」
    miss = [x for x in nums(plain) if x not in full and len(x) > 1]
    if miss:
        issues.append(("⚠", "这些数字在原文里找不到，确认没有编：" + "、".join(sorted(miss)[:8])))
    # 覆盖：看总结提到的段落比例（按关键词命中）
    ps = merge(rows)
    hit = sum(1 for _, _, x in ps if any(k in body for k in re.findall(r"[一-鿿]{2,4}", x)[:6]))
    cover = hit / max(1, len(ps))
    if cover < 0.3:
        issues.append(("·", f"只覆盖了约 {cover:.0%} 的段落；视频后半段可能没总结到"))
    if re.search(r"视频中提到|据了解|众所周知|值得一提", body):
        issues.append(("·", "有「视频中提到」这类空话，直接说结论"))
    print(f"总结 {len(re.findall(r'[一-鿿]', body))} 字，视频 {fmt2(dur)}，覆盖约 {cover:.0%}")
    for lv, msg in issues:
        print(f"{lv} {msg}")
    if not issues:
        print("✔ 没查出明显问题")
    print("\n要转写没有字幕的视频：hopkit-meeting-minutes（收费，先报价）。")
    return 0


SAMPLE = """1
00:00:01,000 --> 00:00:04,200
大家好，今天聊聊怎么把短视频脚本写短。

2
00:00:04,500 --> 00:00:08,000
很多人的稿子一开口就是自我介绍，观众三秒就划走了。

3
00:00:08,300 --> 00:00:12,600
所以第一句要直接给结论，比如价格、数字或者一个反常识的说法。

4
00:00:13,000 --> 00:00:18,000
我试了 50 条，开头给数字的完播率高了 30%。

5
00:00:18,400 --> 00:00:22,000
结尾不要只说点赞关注，给一个具体的动作。
"""


def cmd_sample(a):
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "示例.srt")
    out.write_text(SAMPLE, encoding="utf-8")
    print(f"已存：{out}\n跑 parse 看合并、outline 出骨架、chapters 切章节。")
    return 0


def doctor():
    import openpyxl
    print(f"Python {sys.version.split()[0]}，openpyxl {openpyxl.__version__}")
    print("这个技能在本机运行，不联网、不上传视频、不用 Key。")
    print("只有已有字幕或文字稿才能用；没有字幕要转写：hopkit-meeting-minutes（收费，先报价）。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="sum.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("parse", help="读字幕，合并成段落，出文字稿")
    c.add_argument("file")
    c.add_argument("--gap", type=float, default=2.0, help="间隔超过几秒断段")
    c.add_argument("--maxlen", type=int, default=90)
    c.add_argument("--show", type=int, default=20)
    c.add_argument("--out")
    c = s.add_parser("chapters", help="按时间切章节，出 Excel 和 Markdown")
    c.add_argument("file")
    c.add_argument("--every", type=float, help="每多少秒一章，默认 180")
    c.add_argument("--n", type=int, help="固定切几章")
    c.add_argument("--gap", type=float, default=2.0)
    c.add_argument("--maxlen", type=int, default=90)
    c.add_argument("--out")
    c = s.add_parser("outline", help="出总结骨架")
    c.add_argument("file")
    c.add_argument("--name", help="视频标题")
    c.add_argument("--gap", type=float, default=2.0)
    c.add_argument("--maxlen", type=int, default=90)
    c.add_argument("--out")
    c = s.add_parser("check", help="检查总结稿")
    c.add_argument("report")
    c.add_argument("--srt", dest="file", required=True, help="对应的字幕或文字稿")
    c = s.add_parser("sample", help="出一份示例字幕")
    c.add_argument("--out")
    return hk.run(p, {"parse": cmd_parse, "chapters": cmd_chapters, "outline": cmd_outline,
                      "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
