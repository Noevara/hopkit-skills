#!/usr/bin/env python3
"""zhiyan-talk-script：口播稿和提词器的程序部分（纯标准库，不联网、不花钱）。

子命令：
  doctor                         检查运行环境、IP 档案、局域网地址
  plan  内容包 | 文章 | --topic   建口播稿骨架 platforms/talk-script.md（已有的不覆盖）
  check 内容包 | 稿子.md          核对时长、开头、句长、念不出来的符号、数字出处、用语、导流
  prompter 内容包 | 稿子.md       生成离线提词器网页 platforms/提词器.html
  serve 内容包 | 稿子.md          在局域网开提词器，手机扫码打开；--stop 关掉
  status 内容包                   口播稿、提词器、配音、视频做到哪一步
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import re
import secrets
import socket
import subprocess
import sys
import time
import urllib.parse
import urllib.request
from html import escape
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import zy_check as ck  # noqa: E402
import zy_media as zm  # noqa: E402
import zy_qr  # noqa: E402

OUT = "platforms"
MAIN = "talk-script.md"
REPORT = "口播稿核对.md"
STATE = ".提词器服务.json"
CPM = 250            # 估时长：每分钟大约念多少字（和 zhiyan-multi-platform 一致）
PROMPT_CPM = 220     # 提词器默认速度：看着屏幕念比照稿子念慢一点
OPEN_SEC = 3         # 开头要在几秒内说出看完能得到什么
LINE_WARN, LINE_BAD = 30, 45
PORT = 8765
SERVE_MINUTES = 120

OPENER = re.compile(r"^(大家好|哈喽|hello|hi|嗨|各位)|^(我是|这里是)[^，。！？]{1,12}[，。！？]|"
                    r"^今天(我)?(给|跟|和)?(大家|你们)?(来)?(分享|聊聊|讲讲|说说|介绍)", re.I)
CTA = re.compile(r"评论|留言|收藏|关注|点赞|转发|分享给|试试|你(们)?(平时|会|怎么|呢|有没有)|[？?]\s*$")
DRAIN = re.compile(r"https?://|www\.|\.com\b|\.cn\b|微信号?|[vV][xX]|wx号|加我|私信(我)?领|扫码|二维码|公众号[:：「]|主页(链接|置顶)|橱窗")
URL_RE = re.compile(r"https?://\S+|www\.\S+", re.I)
SYMBOLS = re.compile(r"[（）()【】\[\]{}<>|/\\~^_=+*#&@]")
ACRONYM = re.compile(r"(?<![A-Za-z])[A-Z][A-Za-z0-9]*[A-Z][A-Za-z0-9]*(?![A-Za-z])|(?<![A-Za-z])[A-Z]{2,}(?![A-Za-z])")
COMMON_ACRONYMS = {"AI", "APP", "PPT", "PDF", "OK", "VS", "PK", "CEO", "GPT", "PS", "ID", "DIY", "UP", "VIP", "TV"}
READING = re.compile(r"^\s*[-*]?\s*[「“\"]?(.+?)[」”\"]?\s*(?:读作|读成|念作|念成|=>)\s*[「“\"]?(.+?)[」”\"]?\s*$")
NOTE_RE = re.compile(r"<!--\s*画面\s*[：:]\s*(.*?)\s*-->", re.S)
LIST_PREFIX = re.compile(r"^([-*+]|\d+[.)、])\s+")
CN_NUM = {"半": 0.5, "一": 1, "两": 2, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "八": 8, "十": 10}


def setup_stdout() -> None:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass


# ---------------------------------------------------------------- 时长

def parse_dur(s: str | None) -> float | None:
    """「1 分钟」「30秒」「1分30秒」「半分钟」「90s」「3」→ 秒。"""
    if not s or "待填写" in s:
        return None
    t = s.strip().lower().replace(" ", "")
    for k, v in CN_NUM.items():
        t = re.sub(rf"(?<![\d.]){k}(?=(分钟|分|秒))", str(v), t)
    sec, hit = 0.0, False
    m = re.search(r"(\d+(?:\.\d+)?)(分钟|分|min|m(?!s))", t)
    if m:
        sec += float(m.group(1)) * 60
        hit = True
    m = re.search(r"(\d+(?:\.\d+)?)(秒|s|sec)", t)
    if m:
        sec += float(m.group(1))
        hit = True
    if not hit and re.fullmatch(r"\d+(?:\.\d+)?", t):
        v = float(t)
        sec, hit = (v * 60 if v <= 10 else v), True
    return sec if hit and sec > 0 else None


def dur_label(sec: float) -> str:
    sec = round(sec)
    if sec >= 60 and sec % 60 == 0:
        return f"{sec // 60}分钟"
    if sec > 60 and sec % 30 == 0:
        return f"{sec / 60:g}分钟"
    return f"{sec}秒"


def mmss(sec: float) -> str:
    sec = max(0, round(sec))
    return f"{sec // 60}:{sec % 60:02d}"


# ---------------------------------------------------------------- 读口播稿

def parse_script(md: str) -> dict:
    """口播稿 → 标题、时长、条目（h 小标题 / l 一行 / g 空行停顿 / n 画面提示）。"""
    md = md.replace("\r\n", "\n")
    md = NOTE_RE.sub(lambda m: "\n\x00" + " ".join(m.group(1).split()) + "\n", md)
    md = zm.strip_comments(md)
    title, length, items = "", "", []
    for no, ln in enumerate(md.split("\n"), 1):
        s = ln.strip()
        if s.startswith("\x00"):
            if s[1:]:
                items.append({"t": "n", "s": "画面：" + s[1:]})
            continue
        if not s or re.fullmatch(r"[-*_]{3,}", s):
            if items and items[-1]["t"] != "g":
                items.append({"t": "g"})
            continue
        if s.startswith("# ") and not title and not any(i["t"] == "l" for i in items):
            title = s[2:].strip()
            continue
        m = re.match(r"^时长\s*[：:]\s*(.*)$", s)
        if m and not length:
            length = m.group(1).strip()
            continue
        m = re.match(r"^#{2,6}\s+(.+)$", s)
        if m:
            items.append({"t": "h", "s": m.group(1).strip()})
            continue
        items.append({"t": "l", "s": s, "no": no})
    while items and items[0]["t"] == "g":
        items.pop(0)
    while items and items[-1]["t"] == "g":
        items.pop()
    return {"title": title, "length": length, "target": parse_dur(length), "items": items}


def alt_openers(md: str) -> list[str]:
    """文末「备选开头」注释里列的几条（去掉编号，空的不算）。"""
    m = re.search(r"<!--\s*备选开头[^\n]*\n(.*?)-->", md.replace("\r\n", "\n"), flags=re.S)
    if not m:
        return []
    out = []
    for ln in m.group(1).splitlines():
        s = re.sub(r"^\s*(\d+[.、)）]|[-*])\s*", "", ln).strip()
        if s and not ck.PH.fullmatch(s):
            out.append(s)
    return out


def opener_text(sc: dict) -> str:
    """「## 开头」下面念的那几句（没有小标题的旧格式取第一行）。"""
    lines, inside = [], False
    for i in sc["items"]:
        if i["t"] == "h":
            if inside:
                break
            inside = i["s"] == "开头"
        elif inside and i["t"] == "l":
            lines.append(plain(i["s"]))
    if not lines and not any(i["t"] == "h" for i in sc["items"]):
        lines = [plain(i["s"]) for i in spoken_lines(sc)[:1]]
    return "".join(lines)


def plain(s: str) -> str:
    """一行念出来的字：去掉强调记号和列表编号。"""
    return LIST_PREFIX.sub("", s.replace("**", "")).strip()


def spoken_lines(sc: dict) -> list[dict]:
    return [i for i in sc["items"] if i["t"] == "l" and not ck.PH.fullmatch(i["s"].strip())]


def spoken_text(sc: dict) -> str:
    return "\n".join(plain(i["s"]) for i in spoken_lines(sc))


def readings(pd: Path | None) -> list[tuple[str, str]]:
    f = pd / "voice.md" if pd else None
    if not f or not f.exists():
        return []
    sec = zm.find_section(zm.sections(zm.strip_comments(f.read_text(encoding="utf-8"))), "读法") or ""
    out = []
    for ln in sec.splitlines():
        m = READING.match(ln)
        if m and "待填写" not in ln:
            out.append((m.group(1).strip(), m.group(2).strip()))
    return out


def audience(pd: Path | None) -> str:
    f = pd / "profile.md" if pd else None
    if not f or not f.exists():
        return ""
    sec = zm.find_section(zm.sections(zm.strip_comments(f.read_text(encoding="utf-8"))), "讲给谁") or ""
    for it in zm.bullet_items(sec):
        if it.startswith("目标人群") and "：" in it and "待填写" not in it:
            return it.split("：", 1)[1].strip().rstrip("。")
    return ""


# ---------------------------------------------------------------- 目标：内容包还是单篇稿子

def locate(target: str, script: str | None = None) -> tuple[Path | None, Path]:
    """返回 (内容包或 None, 口播稿文件)。"""
    p = Path(target).expanduser().resolve()
    if script:
        pack = zm.resolve_pack(str(p))
        f = Path(script).expanduser()
        f = f if f.is_absolute() else (pack / f if (pack / f).exists() else f.resolve())
        if not f.is_file():
            raise zm.UserError(f"找不到稿子：{script}")
        return pack, f
    if p.is_file():
        up = p.parent.parent
        if p.parent.name == OUT and ((up / "draft.md").exists() or (up / "brief.md").exists()):
            return up, p
        return (p.parent if (p.parent / "draft.md").exists() else None), p
    if not p.is_dir():
        raise zm.UserError(f"找不到：{target}")
    f = p / OUT / MAIN
    if not f.exists():
        raise zm.UserError(f"{p} 里还没有口播稿 {OUT}/{MAIN}。先运行 plan 建骨架再写")
    return p, f


def variant_suffix(f: Path) -> str:
    m = re.fullmatch(r"talk-script-(.+)\.md", f.name)
    return f"-{m.group(1)}" if m else ""


def html_path(pack: Path | None, f: Path) -> Path:
    if pack and f.parent == pack / OUT and (f.name == MAIN or variant_suffix(f)):
        return f.parent / f"提词器{variant_suffix(f)}.html"
    return f.with_name(f"{f.stem}-提词器.html")


def workspace_of(pack: Path | None, given: str | None) -> Path | None:
    if given:
        return zm.find_workspace(given)
    if pack:
        return zm.find_workspace_of_pack(pack)
    try:
        return zm.find_workspace()
    except zm.UserError:
        return None


# ---------------------------------------------------------------- doctor

def cmd_doctor(a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    try:
        ws = zm.find_workspace(a.workspace)
        pd = zm.profile_dir(ws)
        print(f"  ✓ IP 档案：{pd}")
        aud = audience(pd)
        print(f"  {'✓' if aud else '·'} 讲给谁：{aud or '档案里还没写目标人群，写稿时问本人'}")
        rd = readings(pd)
        if rd:
            print(f"  ✓ voice.md 读法 {len(rd)} 条（核对时这些词不再报念不出来）")
    except zm.UserError as e:
        print(f"  · {e}")
        print("  没有 IP 档案也能写口播稿、用提词器，但不知道讲给谁、不能核对本人不用的说法。")
    ips = lan_ips()
    if ips:
        print(f"  ✓ 局域网地址：{'、'.join(ips)}（serve 让手机扫码用）")
    else:
        print("  · 没找到局域网地址：电脑没连 Wi-Fi / 网线时，手机扫码用不了，电脑上的提词器照常用")
    print("程序只在本机读写文件，不联网、不花钱；serve 只在本机局域网开一个只读网页。")
    print("结论：可以用。")
    return 0


# ---------------------------------------------------------------- plan

HELP = """<!--
写法（这段说明不念、不进提词器，写完可以删）：
- 约 {chars} 字（按每分钟约 {cpm} 字）。{aud}
- 一句一行，每句不超过 30 字；空一行 = 换口气、停一下。
- 开头前 3 秒说出看完能得到什么，不用「大家好，我是……」。
- 要重读的词写成 **词**：提词器里加粗变色，配音、字幕照常。
- 想配的画面单独一行写成「画面」注释（格式照「正文」下面那行），提词器里灰色小字显示，不念。
- 经历、数字只用主稿、素材和本人说过的，不编。
- 不写括号、链接、表格、斜杠；单位、符号写成念法（mol/L 写「摩尔每升」）。
- 改念法、加停顿是配音稿的事（zhiyan-voiceover），这里不写「=>」和【停顿】。
-->"""


def skeleton(sec: float, aud: str) -> str:
    chars = round(sec / 60 * CPM)
    head = round(OPEN_SEC / 60 * CPM) + 5
    tail = 30 if sec >= 60 else 20
    body = max(chars - head - tail, 40)
    parts = "，分 2～3 小段，段间空一行" if sec >= 150 else ""
    return "\n".join([
        "# 【待填写：标题，2–30 字】", "",
        f"时长：{dur_label(sec).replace('分钟', ' 分钟').replace('秒', ' 秒')}", "",
        HELP.format(chars=chars, cpm=CPM, aud=f"讲给：{aud}。" if aud else "讲给谁：问本人，或看 IP 档案。"), "",
        "## 开头", "",
        f"【待填写：前 3 秒，1 句（约 {head} 字），说出看完能得到什么】", "",
        "## 正文", "",
        "<!-- 画面：这一段配什么画面（不需要就删掉这一行） -->",
        f"【待填写：约 {body} 字，一句一行{parts}】", "",
        "## 结尾", "",
        f"【待填写：1～2 句（约 {tail} 字），一个行动号召，如「你们平时怎么做？评论区聊聊」】", "",
        "<!-- 备选开头：写好后在这里列 3 个，本人挑一个换到「开头」",
        "1. ",
        "2. ",
        "3. ",
        "-->", "",
    ])


def new_pack(ws: Path, name: str) -> Path:
    lib = ws / zm.LIBRARY_DIR
    lib.mkdir(parents=True, exist_ok=True)
    pack = zm.unique(lib / f"{dt.date.today().isoformat()}-{zm.safe_name(name, 20)}")
    (pack / ck.SRC_DIR).mkdir(parents=True)
    return pack


def plan_workspace(given: str | None) -> tuple[Path, bool]:
    try:
        return zm.find_workspace(given), True
    except zm.UserError:
        return zm.find_workspace(None, must_exist=False), False


def cmd_plan(a) -> int:
    sec = parse_dur(a.length) if a.length else 60.0
    if not sec or not 10 <= sec <= 600:
        raise zm.UserError(f"时长「{a.length}」看不懂，写 30秒、1分钟、3分钟 这样的（10 秒～10 分钟）")
    ws, has_profile = None, False
    if a.topic:
        ws, has_profile = plan_workspace(a.workspace)
        pack = new_pack(ws, a.topic)
        (pack / "brief.md").write_text(f"# {a.topic}\n\n- 来源：口播选题，没有主稿\n- 时长：{dur_label(sec)}\n", encoding="utf-8")
        print(f"已建内容包：{pack}（选题：{a.topic}）")
    elif not a.target:
        raise zm.UserError("给一个内容包文件夹、一篇文章，或用 --topic \"选题\"")
    else:
        p = Path(a.target).expanduser().resolve()
        if p.is_file() and p.name != "draft.md" and p.parent.name != OUT:
            ws, has_profile = plan_workspace(a.workspace)
            text = zm.read_doc(p).strip()
            if zm.char_count(text) < 50:
                raise zm.UserError(f"{p.name} 只读到 {zm.char_count(text)} 字，不像一篇文章")
            h1 = re.match(r"#\s+(.+)", text)
            pack = new_pack(ws, h1.group(1).strip() if h1 else p.stem)
            if not text.startswith("# "):
                text = f"# {p.stem}\n\n{text}"
            (pack / "draft.md").write_text(text + "\n", encoding="utf-8")
            (pack / "brief.md").write_text(f"# {p.stem}\n\n- 主稿：从 {p} 复制，原件没改\n", encoding="utf-8")
            print(f"已建内容包：{pack}（主稿复制自 {p.name}，原件没改）")
        else:
            pack = zm.resolve_pack(str(p))
            if a.workspace:
                ws, has_profile = zm.find_workspace(a.workspace), True
            else:
                ws = zm.find_workspace_of_pack(pack)
                has_profile = bool(ws and zm.profile_dir(ws).is_dir())
    pd = zm.profile_dir(ws) if ws and has_profile else None
    out = pack / OUT
    out.mkdir(exist_ok=True)
    main = out / MAIN
    f = main
    if main.exists():
        cur = parse_script(main.read_text(encoding="utf-8"))["target"]
        if not a.length or (cur and abs(cur - sec) < 1):
            print(f"已有口播稿，没动：{main}（{parse_script(main.read_text(encoding='utf-8'))['length'] or '没写时长'}）")
            print("下一步：直接改这份稿子，改完运行 check；要另写一版别的时长，加 --length 30秒 / 3分钟。")
            return 0
        f = out / f"talk-script-{dur_label(sec)}.md"
        if f.exists():
            print(f"已有 {dur_label(sec)} 的口播稿，没动：{f}")
            return 0
    f.write_text(skeleton(sec, audience(pd)), encoding="utf-8")
    if ws and has_profile:
        zm.remember_workspace(ws)
    print(f"内容包：{pack}")
    print(f"新建：{f.relative_to(pack)}（{dur_label(sec)}，约 {round(sec / 60 * CPM)} 字）")
    src = []
    if (pack / "draft.md").exists():
        src.append(f"主稿 draft.md {zm.char_count(draft_body(pack))} 字")
    mats = sorted((pack / ck.SRC_DIR).glob("*.md")) if (pack / ck.SRC_DIR).is_dir() else []
    if mats:
        src.append("素材 " + "、".join(m.name for m in mats))
    print(f"能用的材料：{'；'.join(src) if src else '只有选题。先问本人的真实经历和数字，记进 素材/本人口述.md，不要编'}")
    if pd:
        aud = audience(pd)
        print(f"讲给：{aud or '档案里没写目标人群，问本人'}")
    else:
        print("没有 IP 档案：不知道讲给谁、本人不用哪些说法。可以先用 zhiyan-ip-profile 建档，也可以直接写。")
    print("下一步：按 references/talk-script.md 写进这份稿子（开头另外列 3 个备选），再运行 check。")
    return 0


def draft_body(pack: Path) -> str:
    md = (pack / "draft.md").read_text(encoding="utf-8")
    return re.split(r"^##\s*写作依据\s*$", md, maxsplit=1, flags=re.M)[0]


# ---------------------------------------------------------------- check

def check_script(f: Path, pack: Path | None, pd: Path | None, cpm: int) -> tuple[list, dict]:
    md = f.read_text(encoding="utf-8")
    sc = parse_script(md)
    items: list[tuple[str, str, str]] = []
    add = lambda *it: items.append(it)  # noqa: E731
    lines = spoken_lines(sc)
    text = spoken_text(sc)
    n = zm.char_count(ck.PH.sub("", text))
    est = n / cpm * 60
    info = {"标题": sc["title"], "字数": n, "估计": est, "目标": sc["target"], "行数": len(lines),
            "强调": sum(i["s"].count("**") // 2 for i in lines),
            "画面": sum(i["t"] == "n" for i in sc["items"])}
    rd = readings(pd)
    rd_words = [w for w, _ in rd]

    # 标题、正文、时长
    if not sc["title"] or "待填写" in sc["title"]:
        add("✗", "标题", "还没有标题（第一行写「# 标题」）")
    elif not 2 <= zm.char_count(sc["title"]) <= 30:
        add("⚠", "标题", f"{zm.char_count(sc['title'])} 字，口播标题 2–30 字")
    if n < 30:
        add("✗", "正文", "还没写（【待填写】不算字数）")
    if not sc["length"]:
        add("⚠", "时长", "标题下面写一行「时长：1 分钟」，check 才能对照")
    elif not sc["target"]:
        add("待", "时长", "「时长：」后面还没填")
    elif n >= 30 and abs(est - sc["target"]) > sc["target"] * 0.25:
        more = "删一些" if est > sc["target"] else "补一些"
        add("⚠", "时长", f"目标 {dur_label(sc['target'])}，稿子 {n} 字大约念 {mmss(est)}（每分钟 {cpm} 字）：{more}，"
                        f"或把「时长」改成实际想要的")

    # 开头、结尾
    if lines:
        first = plain(lines[0]["s"])
        if OPENER.search(first):
            add("⚠", "开头", f"「{first[:16]}」：开场白占掉前 3 秒，直接说看完能得到什么")
        fl = zm.body_len(first)
        if fl > round(OPEN_SEC / 60 * cpm) + 5 and not ck.PH.search(first):
            add("⚠", "开头", f"第一句 {fl} 字，3 秒念不完：第一句短一点，先抛结论或问题")
        tail = " ".join(plain(i["s"]) for i in lines[-2:])
        if n >= 30 and not CTA.search(tail):
            add("⚠", "结尾", "最后没有行动号召：加一句「你们平时怎么做？评论区聊聊」「先收藏，用的时候翻出来」之类")

    # 每一行
    long_warn, long_bad, prefixed = [], [], []
    syms: dict[str, list[int]] = {}
    acr: set[str] = set()
    for i in lines:
        raw, no = i["s"], i["no"]
        s = plain(raw)
        if "=>" in raw or "＝>" in raw:
            add("✗", f"第 {no} 行", "有「=>」：这是配音稿的写法。口播稿只写要说的话，改念法到 zhiyan-voiceover 的配音稿或 voice.md「读法」里改")
        if re.search(r"【\s*(停顿|停|pause)", raw, re.I):
            add("✗", f"第 {no} 行", "有【停顿】：口播稿用空一行表示停顿；配音时要停多久，在配音稿里加")
        if URL_RE.search(raw):
            add("✗", f"第 {no} 行", "有网址：念不出来，平台也会限流。改成「链接放在评论区」或删掉")
        if raw.lstrip().startswith("|"):
            add("✗", f"第 {no} 行", "是表格：口播念不出来，改成一句一句说")
        if LIST_PREFIX.match(raw):
            prefixed.append(no)
        if raw.count("**") % 2:
            add("⚠", f"第 {no} 行", "「**」没配对：强调写成 **词**，前后各两个星号")
        bl = zm.body_len(s)
        if bl > LINE_BAD:
            long_bad.append((no, bl, s))
        elif bl > LINE_WARN:
            long_warn.append((no, bl, s))
        if raw.lstrip().startswith("|"):
            continue
        scan = re.sub(r"[=＝]>|【\s*(停顿|停|pause)[^】]*】", "", URL_RE.sub("", s), flags=re.I)
        for w in sorted(rd_words, key=len, reverse=True):
            scan = scan.replace(w, "")
        scan = ck.PH.sub("", scan)
        for c in set(SYMBOLS.findall(scan)):
            syms.setdefault(c, []).append(no)
        if zm.emoji_count(scan):
            syms.setdefault("表情", []).append(no)
        for w in ACRONYM.findall(scan):
            if w not in COMMON_ACRONYMS and len(w) <= 12:
                acr.add(w)
    for no, bl, s in long_bad:
        add("✗", f"第 {no} 行", f"{bl} 字，一口气念不完：拆成两三行（每行不超过 {LINE_WARN} 字）——「{s[:18]}…」")
    if long_warn:
        add("⚠", "句长", f"{len(long_warn)} 行超过 {LINE_WARN} 字，念着喘：" + "；".join(f"第 {no} 行 {bl} 字" for no, bl, _ in long_warn[:5]))
    if prefixed:
        add("⚠", "编号", f"第 {'、'.join(map(str, prefixed[:6]))} 行开头有「-」「1.」：提词器里会显示出来，口播里说「第一」「第二」就行")
    if syms:
        desc = "；".join(f"{c}（第 {'、'.join(map(str, sorted(set(v))[:4]))} 行）" for c, v in sorted(syms.items()))
        add("⚠", "符号", f"念不出来的符号：{desc}。括号里的话改成直接说或删掉；单位写成念法，"
                        "或写进 IP档案/voice.md「读法」（如「mol/L 读作 摩尔每升」）")
    if acr:
        add("·", "英文", f"{'、'.join(sorted(acr))}：本人怎么念就怎么录。配音前在 voice.md「读法」写好念法；"
                        "自己录完视频加字幕时，把这些词作为 --terms 交给 zhiyan-video-subs，免得听写错")

    # 用语、导流、数字、待填写
    whole = f"{sc['title']}\n\n{text}"
    items += ck.wording_items(whole, (pd / "style.md").read_text(encoding="utf-8") if pd and (pd / "style.md").exists() else "")
    hits = list(dict.fromkeys(m.group(0) for m in DRAIN.finditer(text)))
    if hits:
        add("⚠", "导流", f"出现了「{'」「'.join(hits)}」：视频号、抖音、小红书的口播里引导加微信、留链接、扫码会被限流")
    if pack:
        extra = [("主稿 draft.md", (pack / "draft.md").read_text(encoding="utf-8"))] if (pack / "draft.md").exists() else []
        ok, bad = ck.number_check(whole, ck.source_units(pack, pd, extra))
        for s in bad:
            add("✗", "数字", f"{s} 在主稿、素材、档案里都没有：不编数字。是本人说的，先记进 素材/本人口述.md")
        info["数字核对"] = ok
    else:
        info["数字核对"] = None
    ph = zm.placeholders(zm.strip_comments(md))
    if ph:
        add("待", "待填写", f"{len(ph)} 处：" + "；".join(dict.fromkeys(p[:30] for p in ph)))
    alts = alt_openers(md)
    if n >= 30 and len(alts) < 3:
        add("⚠", "备选开头", f"只列了 {len(alts)} 个：文末「备选开头」注释里写 3 个，让本人挑")
    info["备选"] = [plain(s) for s in alts]
    info["开头"] = opener_text(sc)
    info["sc"] = sc
    return items, info


ORDER = {"✗": 0, "待": 1, "⚠": 2, "·": 3, "确认": 4}
NAMES = {"✗": "✗ 必须改", "待": "待 本人补", "⚠": "⚠ 建议改", "·": "· 提醒", "确认": "需人工确认"}


def verdict(items: list) -> str:
    x = sum(i[0] == "✗" for i in items)
    w = sum(i[0] == "⚠" for i in items)
    if x:
        return f"有 {x} 处必须改"
    if any(i[0] == "待" for i in items):
        return "还有【待填写】"
    return "可以录了" + (f"，另有 {w} 处建议改" if w else "")


def script_files(target: str, script: str | None) -> tuple[Path | None, list[Path]]:
    p = Path(target).expanduser().resolve()
    if p.is_dir() and not script:
        fs = sorted((p / OUT).glob("talk-script*.md")) if (p / OUT).is_dir() else []
        fs = [f for f in fs if f.name == MAIN or variant_suffix(f)]
        if not fs:
            raise zm.UserError(f"{p} 里还没有口播稿 {OUT}/{MAIN}。先运行 plan 建骨架再写")
        fs.sort(key=lambda f: (f.name != MAIN, f.name))
        return p, fs
    pack, f = locate(target, script)
    return pack, [f]


def cmd_check(a) -> int:
    pack, files = script_files(a.target, a.script)
    ws = workspace_of(pack, a.workspace)
    pd = zm.profile_dir(ws) if ws and zm.profile_dir(ws).is_dir() else None
    cpm = a.cpm or CPM
    print(f"内容包：{pack}" if pack else f"稿子：{files[0]}（不在内容包里，不核对数字出处）")
    rep = ["# 口播稿核对", ""]
    total_x = 0
    for f in files:
        items, info = check_script(f, pack, pd, cpm)
        items.sort(key=lambda i: ORDER[i[0]])
        total_x += sum(i[0] == "✗" for i in items)
        v = verdict(items)
        tgt = f"目标 {dur_label(info['目标'])}，" if info["目标"] else ""
        head = f"{f.name}：{v}。{tgt}{info['字数']} 字约念 {mmss(info['估计'])}，{info['行数']} 行"
        if info["强调"] or info["画面"]:
            head += f"，强调 {info['强调']} 处，画面提示 {info['画面']} 条"
        print(head)
        for lv, wh, msg in items:
            print(f"  {lv} {wh}：{msg}")
        rep += [f"## {f.name}", "", f"结论：**{v}**。{tgt}{info['字数']} 字，按每分钟 {cpm} 字约念 {mmss(info['估计'])}。", ""]
        rep += [f"- {NAMES[lv]} · {wh}：{msg}" for lv, wh, msg in items] or ["- 没有问题"]
        if info["备选"] and not any(i[0] in "✗待" for i in items):
            key = lambda s: re.sub(r"[\W_]+", "", s)  # noqa: E731
            cur = key(info["开头"])
            alts = [s + ("（现在用的）" if cur and key(s) == cur else "") for s in info["备选"]]
            print("  备选开头（请在回复里原样列给本人，问选哪个）：")
            for k, s in enumerate(alts, 1):
                print(f"    {k}. {s}")
            if not any(s.endswith("（现在用的）") for s in alts):
                print(f"    现在「开头」用的是：{info['开头'] or '（空）'}")
            rep += ["", "备选开头（本人挑一个换到「开头」）：", *[f"{k}. {s}" for k, s in enumerate(alts, 1)]]
        if info["数字核对"]:
            rep += ["", "数字出处：" + "；".join(f"{s}（{'、'.join(locs[:2])}）" for s, locs in info["数字核对"])]
        rep.append("")
    no = ck.profile_limits(pd)
    if no:
        print(f"需人工确认：档案里写了不写 / 不能公开：{'；'.join(no)}")
        rep += ["需人工确认：档案里写了不写 / 不能公开：" + "；".join(no) + "。请确认稿子没碰到", ""]
    rep += ["程序只核对时长、句长、符号、数字出处和用语，不证明内容对。录之前请本人念一遍。"]
    rp = (pack / OUT / REPORT) if pack else files[0].with_name(f"{files[0].stem}-核对.md")
    rp.write_text("\n".join(rep) + "\n", encoding="utf-8")
    print(f"核对报告：{rp}")
    return 2 if total_x else 0


# ---------------------------------------------------------------- prompter

def prompter_html(f: Path, cpm: int | None) -> tuple[str, dict]:
    sc = parse_script(f.read_text(encoding="utf-8"))
    ph = [i for i in sc["items"] if i["t"] == "l" and ck.PH.search(i["s"])]
    if ph:
        raise zm.UserError(f"{f.name} 还有 {len(ph)} 处【待填写】（第 {ph[0]['no']} 行起），写完再生成提词器")
    if not spoken_lines(sc):
        raise zm.UserError(f"{f.name} 里还没有要念的句子")
    data = {
        "title": sc["title"] or f.stem,
        "target": sc["target"],
        "cpm": cpm or PROMPT_CPM,
        "cpmGiven": bool(cpm),
        "items": [{"t": i["t"], "s": LIST_PREFIX.sub("", i["s"]) if i["t"] == "l" else i.get("s", "")} for i in sc["items"]],
    }
    tpl = (HERE / "prompter.html").read_text(encoding="utf-8")
    payload = json.dumps(data, ensure_ascii=False).replace("</", "<\\/")
    return (tpl.replace("__TITLE__", escape(data["title"])).replace("/*__DATA__*/null", payload)), data


def cmd_prompter(a) -> int:
    pack, f = locate(a.target, a.script)
    html, data = prompter_html(f, a.cpm)
    out = html_path(pack, f)
    out.write_text(html, encoding="utf-8")
    n = sum(zm.char_count(plain(i["s"])) for i in data["items"] if i["t"] == "l")
    print(f"提词器：{out}")
    print(f"  {data['title']}：{n} 字，按每分钟 {data['cpm']} 字约 {mmss(n / data['cpm'] * 60)}（网页里 +/− 调速度）")
    print("  双击用浏览器打开：空格 开始 / 暂停，↑↓ 上一句 / 下一句，+/− 调速度，翻页笔也能用。")
    print("  手机上用：运行 serve，扫码打开。")
    if a.open:
        open_url(out.as_uri())
    return 0


def open_url(url: str) -> None:
    import webbrowser
    try:
        webbrowser.open(url)
    except Exception:  # noqa: BLE001
        pass


# ---------------------------------------------------------------- serve

def lan_ips() -> list[str]:
    """本机的局域网 IPv4，常见的排前面；去掉回环、自动分配、代理软件的虚拟网段、虚拟机网卡。"""
    found: list[str] = []
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("192.168.1.1", 9))  # UDP 不真的发包，只为看走哪块网卡
        found.append(s.getsockname()[0])
        s.close()
    except OSError:
        pass
    try:
        if sys.platform == "darwin":
            out = subprocess.run(["ifconfig"], capture_output=True, text=True, timeout=5).stdout
            iface = ""
            for ln in out.splitlines():
                m = re.match(r"^(\S+?):", ln)
                if m:
                    iface = m.group(1)
                m = re.search(r"\binet (\d+\.\d+\.\d+\.\d+)", ln)
                if m and not re.match(r"(lo|utun|bridge|vnic|awdl|llw|gif|stf|anpi|ap\d)", iface):
                    found.append(m.group(1))
        elif os.name == "nt":
            out = subprocess.run(["ipconfig"], capture_output=True, timeout=5).stdout.decode("mbcs", "replace")
            skip = False
            for ln in out.splitlines():
                if ln and not ln[0].isspace() and ln.rstrip().endswith((":", "：")):  # 网卡标题行
                    skip = bool(re.search(r"vEthernet|VMware|VirtualBox|Hyper-V|WSL|Parallels|Bluetooth|蓝牙|Loopback|TAP|Tailscale|ZeroTier",
                                          ln, re.I))
                m = re.search(r"IPv4[^:：]*[:：]\s*(\d+\.\d+\.\d+\.\d+)", ln)
                if m and not skip:
                    found.append(m.group(1))
        else:
            out = subprocess.run(["hostname", "-I"], capture_output=True, text=True, timeout=5).stdout
            found += out.split()
    except (OSError, subprocess.SubprocessError):
        pass
    if len(found) <= 1:  # 上面都没拿到时才用主机名查（会带上虚拟机网卡）
        try:
            found += socket.gethostbyname_ex(socket.gethostname())[2]
        except OSError:
            pass

    def rank(ip: str) -> int | None:
        p = [int(x) for x in ip.split(".")] if re.fullmatch(r"\d+\.\d+\.\d+\.\d+", ip) else None
        if not p or p[0] == 127 or p[:2] == [169, 254] or (p[0] == 198 and p[1] in (18, 19)):
            return None
        if p[0] == 192 and p[1] == 168:
            return 0
        if p[0] == 10:
            return 1
        if p[0] == 172 and 16 <= p[1] <= 31:
            return 2
        return None

    uniq = list(dict.fromkeys(ip for ip in found if rank(ip) is not None))
    first = uniq[:1] if found and uniq and found[0] == uniq[0] else []
    return first + sorted((ip for ip in uniq if ip not in first), key=rank)


def state_file(pack: Path | None, f: Path) -> Path:
    return (pack / OUT / STATE) if pack else f.with_name(f".{f.stem}-提词器服务.json")


def read_state(sf: Path) -> dict:
    try:
        return json.loads(sf.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def ping(port: int, token: str) -> bool:
    try:
        with urllib.request.build_opener(urllib.request.ProxyHandler({})).open(
                f"http://127.0.0.1:{port}/{token}/ping", timeout=1.5) as r:
            return r.read() == b"ok"
    except OSError:
        return False


def free_port(start: int) -> int:
    for p in range(start, start + 40):
        s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        if os.name != "nt":  # 和 http.server 一样允许复用刚关掉的端口（Windows 上这个选项意思不同，不设）
            s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        try:
            s.bind(("0.0.0.0", p))
            return p
        except OSError:
            continue
        finally:
            s.close()
    raise zm.UserError(f"{start}～{start + 39} 端口都被占用了，用 --port 换一个")


def win_net_category() -> str:
    """Windows 当前网络是「公用」还是「专用」（Public / Private / DomainAuthenticated）；查不到返回空。"""
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command",
                            "(Get-NetConnectionProfile | ForEach-Object { $_.NetworkCategory }) -join ','"],
                           capture_output=True, text=True, timeout=8)
    except (OSError, subprocess.SubprocessError):
        return ""
    cats = [c.strip() for c in (r.stdout or "").split(",") if c.strip()]
    return "Public" if "Public" in cats else (cats[0] if cats else "")


def stop_server(st: dict) -> bool:
    """先请服务自己关（/令牌/stop，只认本机），不行再按 pid 杀。"""
    import signal
    port, token = st.get("port", 0), st.get("token", "")
    try:
        with urllib.request.build_opener(urllib.request.ProxyHandler({})).open(
                f"http://127.0.0.1:{port}/{token}/stop", timeout=2) as r:
            if r.read() == b"bye":
                for _ in range(20):
                    if not ping(port, token):
                        return True
                    time.sleep(0.1)
    except OSError:
        pass
    pid = st.get("pid")
    if not pid:
        return False
    try:
        os.kill(int(pid), signal.SIGTERM)
        return True
    except (OSError, ValueError):
        return False


def cmd_serve(a) -> int:
    pack, f = locate(a.target, a.script)
    sf = state_file(pack, f)
    st = read_state(sf)
    alive = bool(st) and ping(st.get("port", 0), st.get("token", ""))
    if a.stop:
        if alive and stop_server(st):
            time.sleep(0.5)
            print(f"已关掉手机提词器（端口 {st['port']}）")
        else:
            print("手机提词器没在运行")
        sf.unlink(missing_ok=True)
        return 0
    prompter_html(f, a.cpm)  # 先检查稿子能不能生成提词器，有【待填写】直接报错
    if alive and st.get("script") == str(f) and st.get("cpm") == a.cpm:
        print("手机提词器已经在运行，接着用：")
    else:
        if alive:
            stop_server(st)
            time.sleep(0.5)
        token = st.get("token") or secrets.token_urlsafe(6).replace("-", "x").replace("_", "y")
        port = free_port(st.get("port") or a.port if a.port == PORT else a.port)
        log = sf.with_name(".提词器服务.log") if pack else sf.with_suffix(".log")
        cmd = [sys.executable, str(Path(__file__).resolve()), "_serve", str(f), "--port", str(port), "--token", token,
               "--minutes", str(a.minutes)]
        if a.cpm:
            cmd += ["--cpm", str(a.cpm)]
        kw: dict = {"stdin": subprocess.DEVNULL, "stdout": open(log, "w", encoding="utf-8"), "stderr": subprocess.STDOUT,
                    "cwd": str(f.parent), "close_fds": True}
        if os.name == "nt":
            # DETACHED_PROCESS | CREATE_NEW_PROCESS_GROUP；再试 CREATE_BREAKAWAY_FROM_JOB：
            # Codex、ssh 这类把命令放进「作业」里跑的，命令结束会连带杀掉作业里的进程，要先脱离出来
            base = 0x00000008 | 0x00000200
            try:
                proc = subprocess.Popen(cmd, **kw, creationflags=base | 0x01000000)
            except OSError:  # 作业不允许脱离
                proc = subprocess.Popen(cmd, **kw, creationflags=base)
        else:
            proc = subprocess.Popen(cmd, **kw, start_new_session=True)
        for _ in range(40):
            if ping(port, token):
                break
            if proc.poll() is not None:
                break
            time.sleep(0.25)
        if not ping(port, token):
            tail = log.read_text(encoding="utf-8", errors="replace")[-600:] if log.exists() else ""
            proc.kill() if proc.poll() is None else None
            raise zm.UserError("提词器服务没起来。在 Codex 里运行时要申请在沙箱外运行（它要在局域网开一个网页）。" +
                               (f"\n{tail}" if tail.strip() else ""))
        st = {"pid": proc.pid, "port": port, "token": token, "script": str(f),
              "started": dt.datetime.now().isoformat(timespec="seconds"), "minutes": a.minutes, "cpm": a.cpm}
        sf.write_text(json.dumps(st, ensure_ascii=False), encoding="utf-8")
    port, token = st["port"], st["token"]
    ips = lan_ips()
    urls = [f"http://{ip}:{port}/{token}/" for ip in ips]
    qr_page = f"http://127.0.0.1:{port}/{token}/qr"
    print(f"稿子：{f}")
    if urls:
        print(f"手机打开：{urls[0]}")
        for u in urls[1:]:
            print(f"  扫不开换这个：{u}")
        print(f"二维码页面：{qr_page}" + ("（复制到电脑浏览器打开）" if a.no_open else "（已在浏览器打开；没打开就复制到浏览器）"))
        if sys.stdout.isatty():
            print(zy_qr.text_art(urls[0]))
    else:
        print("没找到局域网地址：电脑连上 Wi-Fi 后再运行 serve。电脑上可以先用：" + f"http://127.0.0.1:{port}/{token}/")
    print("手机和电脑要连同一个 Wi-Fi（公司、学校的访客网络常常互相不通，扫不开就用手机热点让电脑连上）。")
    if os.name == "nt":
        cat = win_net_category()
        print("Windows 第一次运行会弹「Windows 安全中心」防火墙提示，点「允许」，不然手机打不开。" +
              ("你现在连的网络在 Windows 里是「公用网络」：弹窗里「公用网络」要勾上。" if cat == "Public"
               else "" if cat else "弹窗里有「专用网络」「公用网络」两个勾的，都勾上。"))
        print("以前点过「取消」、没再弹的：设置 → Windows 安全中心 → 防火墙和网络保护 → 允许应用通过防火墙，"
              "把 python 的「专用」「公用」都勾上。")
    elif sys.platform == "darwin":
        print("Mac 弹出「允许传入网络连接」时点允许。")
    print(f"改了稿子，手机上刷新一下就是新的。{st['minutes']} 分钟后自动关；用完运行 serve --stop。")
    print("手机录的时候：设置里把「自动锁定 / 息屏」调长一点，免得念到一半黑屏。")
    if urls and not a.no_open:
        open_url(qr_page)
    return 0


def run_server(a) -> int:
    """后台进程：只回应 /令牌/（提词器）、/令牌/ping，以及只认本机的 /令牌/qr（二维码页面）、/令牌/stop（关掉）。"""
    import http.server
    import threading
    f = Path(a.script).resolve()
    token = a.token

    class H(http.server.BaseHTTPRequestHandler):
        def send(self, code: int, body: str | bytes, ctype: str = "text/html; charset=utf-8") -> None:
            b = body.encode("utf-8") if isinstance(body, str) else body
            self.send_response(code)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(b)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(b)

        def do_GET(self):  # noqa: N802
            path = urllib.parse.unquote(self.path.split("?")[0])
            if path in (f"/{token}", f"/{token}/"):
                try:
                    html, _ = prompter_html(f, a.cpm)
                    self.send(200, html)
                except (zm.UserError, OSError) as e:
                    self.send(500, f"<meta charset=utf-8><p style='font:20px sans-serif;padding:2em'>{escape(str(e))}</p>")
            elif path == f"/{token}/ping":
                self.send(200, "ok", "text/plain")
            elif path == f"/{token}/qr" and self.client_address[0] == "127.0.0.1":
                self.send(200, qr_html(a.port, token, f))
            elif path == f"/{token}/stop" and self.client_address[0] == "127.0.0.1":
                # serve --stop 走这里：Windows 的 venv python.exe 是个启动器，按 pid 杀不一定杀得到真正的服务
                self.send(200, "bye", "text/plain")
                threading.Thread(target=srv.shutdown, daemon=True).start()
            else:
                self.send(404, "not found", "text/plain")

        def log_message(self, fmt, *args):  # noqa: A002
            print(dt.datetime.now().strftime("%H:%M:%S"), self.client_address[0], fmt % args, flush=True)

    srv = http.server.ThreadingHTTPServer(("0.0.0.0", a.port), H)
    srv.daemon_threads = True
    timer = threading.Timer(a.minutes * 60, srv.shutdown)
    timer.daemon = True
    timer.start()
    print(f"提词器服务：端口 {a.port}，{a.minutes} 分钟后自动关", flush=True)
    srv.serve_forever()
    srv.server_close()
    print(dt.datetime.now().strftime("%H:%M:%S"), "提词器服务已关", flush=True)
    return 0


def qr_html(port: int, token: str, f: Path) -> str:
    ips = lan_ips()
    urls = [f"http://{ip}:{port}/{token}/" for ip in ips]
    blocks = []
    for k, u in enumerate(urls[:3]):
        blocks.append(f'<div class="q{" alt" if k else ""}">{zy_qr.svg(u, 8 if k == 0 else 4)}'
                      f'<p>{"手机相机扫这个" if k == 0 else "扫不开再试这个"}<br><code>{escape(u)}</code></p></div>')
    local = f"http://127.0.0.1:{port}/{token}/"
    return f"""<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><title>手机扫码打开提词器</title>
<style>body{{font:16px/1.7 -apple-system,"PingFang SC","Microsoft YaHei",sans-serif;margin:0;background:#f4f4f5;color:#222}}
main{{max-width:760px;margin:30px auto;background:#fff;border-radius:14px;padding:28px 34px}}h1{{font-size:22px;margin:0 0 6px}}
.qs{{display:flex;gap:28px;flex-wrap:wrap;align-items:flex-end}}.q p{{margin:6px 0 0;font-size:14px;color:#555}}code{{font-size:13px}}
ul{{padding-left:20px;color:#444}}.note{{color:#888;font-size:13px}}</style></head><body><main>
<h1>手机扫码打开提词器</h1><p class="note">{escape(f.name)} · 稿子改了，手机上刷新就是新的</p>
<div class="qs">{"".join(blocks)}</div>
<ul><li>手机和电脑连<b>同一个 Wi-Fi</b>。访客网络常常互相不通，扫不开就让电脑连手机热点，再运行一次 serve。</li>
<li>打开后点屏幕任意处：3、2、1 倒数后开始滚动；再点一下暂停。暂停时上下拖动可以调位置。</li>
<li>录的时候把手机「自动锁定 / 息屏」调长一点，免得念到一半黑屏。</li>
<li>这台电脑上也能用：<a href="{local}">{local}</a></li>
<li>用完让 Codex 运行 <code>serve --stop</code>；不关的话到时间自动关。只有知道这串网址的人能打开，别发到群里。</li></ul>
</main></body></html>"""


# ---------------------------------------------------------------- status

def cmd_status(a) -> int:
    pack = zm.resolve_pack(a.target)
    out = pack / OUT
    print(f"内容包：{pack}")
    fs = sorted(out.glob("talk-script*.md")) if out.is_dir() else []
    fs = [f for f in fs if f.name == MAIN or variant_suffix(f)]
    if not fs:
        print("  口播稿：还没有。下一步：plan")
        return 0
    rp = out / REPORT
    for f in sorted(fs, key=lambda f: (f.name != MAIN, f.name)):
        sc = parse_script(f.read_text(encoding="utf-8"))
        n = zm.char_count(ck.PH.sub("", spoken_text(sc)))
        ph = len(zm.placeholders(zm.strip_comments(f.read_text(encoding="utf-8"))))
        tgt = f"目标 {dur_label(sc['target'])}，" if sc["target"] else ""
        print(f"  口播稿 {f.name}：{tgt}{n} 字约念 {mmss(n / CPM * 60)}" + (f"，还有 {ph} 处【待填写】" if ph else ""))
        h = html_path(pack, f)
        if h.exists():
            stale = h.stat().st_mtime < f.stat().st_mtime
            print(f"    提词器 {h.name}" + ("：稿子改过，重新运行 prompter（手机上 serve 的刷新就是新的）" if stale else "：最新"))
        else:
            print("    提词器：还没生成（prompter）")
    if rp.exists():
        old = rp.stat().st_mtime < max(f.stat().st_mtime for f in fs)
        print(f"  核对：{REPORT}" + ("（稿子改过，重新 check）" if old else ""))
    else:
        print("  核对：还没运行 check")
    st = read_state(out / STATE)
    if st and ping(st.get("port", 0), st.get("token", "")):
        print(f"  手机提词器：运行中（端口 {st['port']}，serve --stop 关掉）")
    aud = pack / "audio"
    if (aud / "配音.mp3").exists():
        print("  配音：audio/配音.mp3（zhiyan-voiceover）" +
              ("——口播稿改过，要重新配音" if (out / MAIN).exists() and (aud / "配音.mp3").stat().st_mtime < (out / MAIN).stat().st_mtime else ""))
    vids = sorted((pack / "video").glob("*.mp4")) if (pack / "video").is_dir() else []
    if vids:
        print(f"  视频：{'、'.join(v.name for v in vids[:3])}（zhiyan-slides-video）")
    return 0


# ---------------------------------------------------------------- cli

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="talk_script.py", description="口播稿和提词器")
    sub = p.add_subparsers(dest="command", required=True)
    s = sub.add_parser("doctor", help="检查运行环境")
    s.add_argument("--workspace")
    s = sub.add_parser("plan", help="建口播稿骨架")
    s.add_argument("target", nargs="?", help="内容包文件夹，或一篇文章（.md / .txt / .docx / .html）")
    s.add_argument("--topic", help="只有选题、没有文章时：新建内容包")
    s.add_argument("--length", help="时长：30秒 / 1分钟（默认）/ 3分钟")
    s.add_argument("--workspace")
    for name, hlp in (("check", "核对口播稿"), ("prompter", "生成提词器网页"), ("serve", "手机扫码用提词器")):
        s = sub.add_parser(name, help=hlp)
        s.add_argument("target", help="内容包文件夹，或一份口播稿 .md")
        s.add_argument("--script", help="内容包里用这份稿子（如 platforms/talk-script-30秒.md）")
        s.add_argument("--cpm", type=int, help="每分钟多少字" + ("（估时长，默认 250）" if name == "check" else "（提词器起始速度，默认 220）"))
        s.add_argument("--workspace")
        if name == "prompter":
            s.add_argument("--open", action="store_true", help="生成后用浏览器打开")
        if name == "serve":
            s.add_argument("--port", type=int, default=PORT)
            s.add_argument("--minutes", type=int, default=SERVE_MINUTES, help="多少分钟后自动关（默认 120）")
            s.add_argument("--stop", action="store_true", help="关掉")
            s.add_argument("--no-open", action="store_true", help="不自动打开二维码页面")
    s = sub.add_parser("status", help="做到哪一步")
    s.add_argument("target", help="内容包文件夹")
    s = sub.add_parser("_serve")
    s.add_argument("script")
    s.add_argument("--port", type=int, required=True)
    s.add_argument("--token", required=True)
    s.add_argument("--minutes", type=float, default=SERVE_MINUTES)
    s.add_argument("--cpm", type=int)
    return p


def main(argv: list[str] | None = None) -> int:
    setup_stdout()
    a = build_parser().parse_args(argv)
    fn = {"doctor": cmd_doctor, "plan": cmd_plan, "check": cmd_check, "prompter": cmd_prompter,
          "serve": cmd_serve, "status": cmd_status, "_serve": run_server}[a.command]
    try:
        if a.command in ("prompter", "serve") and a.cpm is not None and not 60 <= a.cpm <= 600:
            raise zm.UserError("--cpm 写 60～600 之间（每分钟多少字）")
        return fn(a)
    except zm.UserError as e:
        print(f"错误：{e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
