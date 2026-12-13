#!/usr/bin/env python3
"""zhiyan-style-writer：按 IP 档案写稿的程序部分。

子命令：
  doctor                                   检查运行环境和 IP 档案（不联网）
  new  "选题" [--platform] [--source ...]   建内容包：brief.md、素材/（素材转成文字副本）、draft.md 骨架。
                                           素材可以是文档、PDF（论文）、字幕（.srt / .vtt）、录音和视频；
                                           录音和视频用 video_subs 转写（Hopkit，约 ¥0.005/分钟），结果和
                                           zhiyan-video-subs 共用；已有字幕的直接用，不扣费
  check 内容包或 draft.md                    核对草稿：承诺和绝对化用语、数字有没有出处、AI 腔、禁用表达、
                                           和旧文风格基线对比、平台字数、大段照抄素材、待填写
"""
from __future__ import annotations

import argparse
import datetime as dt
import re
import sys
from pathlib import Path
from types import SimpleNamespace

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import mr_read as mr  # noqa: E402
import video_subs as vs  # noqa: E402
import zy_check as ck  # noqa: E402
import zy_media as zm  # noqa: E402

SRC_DIR = ck.SRC_DIR
REPORT = "draft-check.md"
BASIS = "写作依据"
PLATFORMS = ck.PLATFORMS
norm_platform = ck.norm_platform


def setup_stdout() -> None:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass


# ---------------------------------------------------------------- doctor

def cmd_doctor(a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    try:
        ws = zm.find_workspace(a.workspace)
    except zm.UserError as e:
        print(f"  ✗ {e}")
        print("结论：还不能写稿，先建 IP 档案。")
        return 2
    pd = zm.profile_dir(ws)
    style = (pd / "style.md").read_text(encoding="utf-8") if (pd / "style.md").exists() else ""
    base = zm.read_baseline(style)
    print(f"  ✓ IP 档案：{pd}")
    print(f"  {'✓' if base else '·'} 风格基线：{'有（' + str(base.get('篇数')) + ' 篇旧文）' if base else '没有，写完只能查用语，不能对照风格'}")
    lib = ws / zm.LIBRARY_DIR
    n = len([p for p in lib.iterdir() if p.is_dir()]) if lib.is_dir() else 0
    print(f"  · 内容库：{lib}（{n} 条内容）")
    for mod, use in (("pypdfium2", "读 PDF（论文）"), ("imageio_ffmpeg", "读录音、视频"), ("requests", "转写录音")):
        try:
            __import__(mod)
            print(f"  ✓ {use}")
        except ImportError:
            print(f"  ✗ {use}：组件没装好。请按技能里的命令运行（会自动安装），文档素材不受影响")
    try:
        _, where = vs.resolve_key()
        print(f"  ✓ Hopkit 密钥：来自 {where}（只有录音、视频转写用到）")
    except vs.UserError:
        print("  · 没找到 Hopkit 密钥：文档、PDF、字幕照常读；录音、视频转写不了")
    print("文档、PDF、字幕只在本机读；录音和视频要上传到 Hopkit 转写（约 ¥0.005/分钟），这次检查没有联网。")
    print("结论：可以写稿。")
    return 0


# ---------------------------------------------------------------- new

def cmd_new(a) -> int:
    ws = zm.find_workspace(a.workspace)
    platform = norm_platform(a.platform)
    topic = a.topic.strip()
    if not topic:
        raise zm.UserError("选题不能为空")
    files, skipped = gather(a.source) if a.source else ([], [])
    subs, waiting = transcribe_media([f for f, k in files if k == "media"], a.terms, a.confirm)
    if waiting:
        print(f"内容包还没建：{'、'.join(f.name for f in waiting)} 要先确认转写费用。"
              "把上面的预估费用告诉本人，同意后原命令加 --confirm 重新运行（转好的不会再转、不会再扣费）。")
        return 0
    lib = ws / zm.LIBRARY_DIR
    lib.mkdir(exist_ok=True)
    pack = zm.unique(lib / f"{dt.date.today().isoformat()}-{zm.safe_name(topic, 20)}")
    (pack / SRC_DIR).mkdir(parents=True)
    try:
        return _fill_pack(ws, pack, topic, platform, files, skipped, subs)
    except BaseException:
        # 中途出错（读素材崩了、被中断）不留半个内容包，免得下次 new 变成「-2」
        import shutil
        shutil.rmtree(pack, ignore_errors=True)
        raise


def _fill_pack(ws, pack, topic, platform, files, skipped, subs) -> int:
    rows = []
    for f, kind in files:
        note = f"<!-- 原文件：{f} -->"
        try:
            if kind == "media":
                text = subs_text(subs[f])
                note = f"<!-- 原文件：{f}（录音转写，字幕在 {subs[f]}；可能有听错的字，人名、术语、数字以本人确认为准） -->"
            elif kind == "subs":
                text = subs_text(f)
            elif kind == "pdf":
                text = pdf_text(f)
            else:
                text = zm.read_doc(f)
        except (zm.UserError, vs.UserError, mr.UserError) as e:
            skipped.append((f, str(e)))
            continue
        text = text.strip()
        if not text:
            skipped.append((f, "没读到文字"))
            continue
        dst = pack / SRC_DIR / f"{len(rows) + 1:02d}-{zm.safe_name(f.stem, 20)}.md"  # 读不了的不占编号
        dst.write_text(f"{note}\n\n{text}\n", encoding="utf-8")
        rows.append((dst.name, f.name, KIND_NAME[kind], zm.char_count(text)))
    prof = zm.sections(zm.strip_comments((zm.profile_dir(ws) / "profile.md").read_text(encoding="utf-8")))
    reader = zm.find_section(prof, "讲给谁") or ""
    reader = next((ln.split("：", 1)[1].strip() for ln in reader.splitlines() if "目标人群" in ln and "：" in ln), "")
    brief = [f"# {topic}", "", f"- 平台：{platform}", f"- 目标读者：{reader or '【待填写】'}",
             "- 想讲清楚的一件事：【待填写：一句话】", "- 角度和结构：【待填写：和本人商量后写】", "", "## 素材", ""]
    brief += [f"- {SRC_DIR}/{d}（原文件：{o}，{k}{n} 字）" for d, o, k, n in rows] or ["- 没有给素材，只用 IP 档案和本人口述"]
    if any(k == KIND_NAME["media"] for _, _, k, _ in rows):
        brief += ["", "录音转写可能有听错的字（人名、术语、数字），引用前对照录音或问本人。"]
    if skipped:
        brief += ["", "## 没读的素材", ""] + [f"- {f.name}：{why}" for f, why in skipped]
    (pack / "brief.md").write_text("\n".join(brief) + "\n", encoding="utf-8")
    lim = PLATFORMS[platform]
    (pack / "draft.md").write_text(
        f"# 【待填写：标题，{lim['title'][0]}–{lim['title'][1]} 字】\n\n【待填写：正文】\n\n"
        f"## {BASIS}\n\n- 【待填写：每条经历、观点、数字写在哪里有依据，如「27 岁辞职读博：档案」「850 度：旧文 01」「导师那句话：素材 02」「周末去看了展：本人口述」】\n",
        encoding="utf-8")
    zm.remember_workspace(ws)
    print(f"内容包：{pack}")
    print(f"平台：{platform}（标题 {lim['title'][0]}–{lim['title'][1]} 字，正文 {lim['body'][0]}–{lim['body'][1]} 字）")
    print(f"素材：{len(rows)} 份，文字副本在 {SRC_DIR}/")
    for d, o, k, n in rows:
        print(f"  {d}：{o}（{k}{n} 字）")
    for f, why in skipped:
        print(f"  没读：{f.name}（{why}）")
    print("下一步：读 IP 档案和素材，和本人定好要讲的一件事和结构，写 draft.md，再运行 check。")
    return 0


# ---------------------------------------------------------------- 素材：文档、PDF、字幕、录音

SUB_EXT = {".srt", ".vtt"}
KIND_NAME = {"doc": "", "pdf": "PDF，", "subs": "字幕，", "media": "录音转写，"}
OUT_DIRS = ("_字幕", "_出海")                     # video-subs、go-global 的结果文件夹，里面是中间文件
OUT_FILES = {vs.PROGRESS, vs.FIXES_NAME, vs.SUSPECT_NAME, "剪辑设置.txt", "剪辑要点.txt", "出海设置.txt"}
DERIVED = re.compile(r"-(?:字幕版|英文版)$")       # video-subs / go-global 做出来的成片


def kind_of(f: Path) -> str | None:
    suf = f.suffix.lower()
    if suf in zm.READABLE:
        return "doc"
    if suf == ".pdf":
        return "pdf"
    if suf in SUB_EXT:
        return "subs"
    if suf in vs.MEDIA_EXT:
        return "media"
    return None


def gather(items: list[str]) -> tuple[list[tuple[Path, str]], list[tuple[Path, str]]]:
    """展开文件和文件夹 → ([(文件, 类型)], [(文件, 没读的原因)])。类型：doc / pdf / subs / media。

    文件夹里跳过 隐藏文件、video-subs / go-global 的结果文件夹；同一个视频的字幕和做出来的成片不重复算。"""
    found, skipped, seen = [], [], set()
    for it in items:
        p = Path(it).expanduser().resolve()
        if not p.exists():
            raise zm.UserError(f"找不到：{it}")
        if p.is_dir():
            files = []
            for x in sorted(p.rglob("*")):
                rel = x.relative_to(p).parts
                if not x.is_file() or any(part.startswith(".") for part in rel) or x.name.startswith("~$"):
                    continue
                if any(part.endswith(OUT_DIRS) for part in rel[:-1]) or x.name in OUT_FILES:
                    continue
                files.append(x)
        else:
            files = [p] if not p.name.startswith("~$") else []
        for f in files:
            if f in seen:
                continue
            seen.add(f)
            k = kind_of(f)
            if k:
                found.append((f, k))
            else:
                skipped.append((f, zm.NOT_READ.get(f.suffix.lower(), "不是文字材料，没读")))
    media = {(f.parent, f.stem) for f, k in found if k == "media"}
    found = [(f, k) for f, k in found if not (k == "subs" and (f.parent, f.stem) in media)]
    found = [(f, k) for f, k in found
             if not (k == "media" and DERIVED.search(f.stem) and (f.parent, DERIVED.sub("", f.stem)) in media)]
    return found, skipped


def media_srt(f: Path) -> Path | None:
    """已有的字幕：video-subs 的结果（套用过校对表）优先，其次视频旁边的同名 .srt。"""
    for p in (f.parent / f"{f.stem}_字幕" / vs.SRT_NAME, f.with_suffix(".srt")):
        if p.exists():
            return p
    return None


def transcribe_media(media: list[Path], terms: str | None, confirm: bool) -> tuple[dict, list[Path]]:
    """录音、视频 → 字幕文件。返回 ({文件: 字幕}, [要先确认费用、还没转的])。"""
    subs, waiting = {}, []
    for f in media:
        srt = media_srt(f)
        if srt:
            print(f"「{f.name}」用现成的字幕 {srt}，不转写、不扣费。")
        else:
            print(f"「{f.name}」没有现成的字幕，开始转写（结果放在旁边的 {f.stem}_字幕/，和 zhiyan-video-subs 共用，断了能续）。")
            vs.cmd_transcribe(SimpleNamespace(video=str(f), out=None, start=None, end=None, terms=terms,
                                              confirm=confirm, next_hint=""))
            srt = f.parent / f"{f.stem}_字幕" / vs.SRT_NAME
            if not srt.exists():
                waiting.append(f)
                continue
        subs[f] = srt
    return subs, waiting


def _glue(a: str, b: str) -> str:
    """接两段文字：英文、数字之间留空格，中文之间不留。"""
    if not a or not b:
        return a + b
    return f"{a} {b}" if re.match(r"[A-Za-z0-9,.!?;:'\"%)]", a[-1]) and re.match(r"[A-Za-z0-9('\"]", b[0]) else a + b


_END = "。！？!?…"
_PUNCT = _END + "，、；：,;:"


def read_cues(path: Path) -> list[list]:
    """.srt / .vtt → [[开始, 结束, 文字]]。去掉 vtt 的样式标签，滚动字幕重复的行只留一次。"""
    cues, last = [], ""
    for s, e, lines in vs.read_srt(path):
        keep = []
        for ln in lines:
            ln = re.sub(r"<[^>]*>|\{\\[^}]*\}", "", ln).strip()
            if ln and not last.endswith(ln) and not re.fullmatch(r"\d+", ln):
                keep.append(ln)
                last = ln
        text = ""
        for ln in keep:
            text = _glue(text, ln)
        if text:
            cues.append([s, e, text])
    return cues


def subs_text(path: Path) -> str:
    """字幕 → 分好段的文字，不带时间（时间里的数字不能算数字出处）。

    video-subs 的字幕去掉了句末标点、短句之间用空格隔开：中文之间补「，」，段尾补「。」。
    停顿超过 1.5 秒另起一段；一段到 200 字左右在句末换段，最长 320 字。"""
    cues = read_cues(path)
    paras, cur, prev_end = [], "", None

    def close(t: str) -> str:
        t = t.rstrip("，、；：,;: ")
        return t if not t or t[-1] in _END or not re.search(r"[\u4e00-\u9fff]", t[-1]) else t + "。"

    for s, e, t in cues:
        t = re.sub(r"(?<=[\u4e00-\u9fff])\s+(?=[\u4e00-\u9fff])", "，", t)
        gap = s - prev_end if prev_end is not None else 0
        n = zm.char_count(cur)
        if cur and (gap > 1.5 or n >= 320 or (n >= 200 and (cur[-1] in _END or gap >= 0.5))):
            paras.append(close(cur))
            cur = ""
        if not cur:
            cur = t
        elif cur[-1] in _PUNCT or not (re.search(r"[\u4e00-\u9fff]", cur[-1]) or re.search(r"[\u4e00-\u9fff]", t[0])):
            cur = _glue(cur, t)
        else:
            cur += "，" + t
        prev_end = e
    if cur:
        paras.append(close(cur))
    return "\n\n".join(paras)


_REFS = re.compile(r"^\s*(?:\d+\.?\s*)?(?:references|bibliography|参考文献|literature cited)\s*[:：]?\s*$", re.I)
_SKIP_SEC = re.compile(r"^\s*(?:\d+\.?\s*)?(?:致谢|acknowledg(?:e)?ments?|author contributions|conflicts? of interest"
                       r"|competing interests|funding|data(?: and code)? availability|code availability|数据可用性)\s*[:：]?\s*$", re.I)


def pdf_text(f: Path) -> str:
    """PDF（论文、报告）→ 带章节标题的文字。参考文献及之后不要，致谢、利益冲突这类小节跳过。"""
    try:
        units, title, _ = mr.read_manuscript(f)
    except ImportError:
        raise zm.UserError("读 PDF 的组件没装好，请按技能里的命令运行（会自动安装）") from None
    except mr.UserError as e:
        if "扫描版" in str(e):
            raise zm.UserError("几乎没有可复制的文字（可能是扫描版或图片），请找能复制文字的版本，"
                               "或把要用的段落复制进 .txt") from None
        raise zm.UserError(str(e)) from None
    except Exception as e:  # noqa: BLE001  PDF 千奇百怪，读不了就跳过这一份，不影响别的素材
        raise zm.UserError(f"读不了（{type(e).__name__}），可以另存为 .docx 或把正文复制进 .txt") from None
    title = re.sub(r"(?<=[\u4e00-\u9fff])\s+(?=[\u4e00-\u9fff])", "", title).strip()
    out = [f"# {title}"] if title else []
    skip = False
    bare = lambda x: re.sub(r"\s", "", x)  # noqa: E731
    for u in units:
        t = re.sub(r"\s+", " ", u["文本"]).strip() if u["类别"] == "标题" else u["文本"].strip()
        if not t or (title and bare(t) == bare(title)):
            continue
        if _REFS.match(t):
            break
        if u["类别"] == "标题" or _SKIP_SEC.match(t):
            skip = bool(_SKIP_SEC.match(t))
            if not skip and t != title:
                out.append(f"## {t}")
            continue
        if skip:
            continue
        out.append(f"（{u['类别']}）{t}" if u["类别"] in ("图注", "表注") else t)
    return "\n\n".join(out)


# ---------------------------------------------------------------- check

def split_draft(md: str) -> tuple[str, str, str]:
    md = zm.strip_comments(md)
    m = re.search(rf"^##\s*{BASIS}\s*$", md, flags=re.M)
    basis = md[m.end():].strip() if m else ""
    body = md[:m.start()] if m else md
    title = ""
    lines = body.strip().splitlines()
    if lines and lines[0].startswith("# "):
        title = lines[0][2:].strip()
        body = "\n".join(lines[1:])
    return title, body.strip(), basis


def check_draft(pack: Path, draft: Path, ws: Path | None) -> tuple[list, dict]:
    title, body, basis = split_draft(draft.read_text(encoding="utf-8"))
    pd = zm.profile_dir(ws) if ws else None
    style_md = (pd / "style.md").read_text(encoding="utf-8") if pd and (pd / "style.md").exists() else ""
    brief = (pack / "brief.md").read_text(encoding="utf-8") if (pack / "brief.md").exists() else ""
    pm = re.search(r"平台[：:]\s*(\S+)", brief)
    try:
        platform = norm_platform(pm.group(1) if pm else None)
    except zm.UserError:
        platform = "通用"
    full = f"{title}\n\n{body}"
    bl = zm.char_count(body)
    info = {"平台": platform, "标题": title, "正文字数": bl}
    items: list[tuple[str, str, str]] = []
    add = lambda *it: items.append(it)  # noqa: E731

    if not pd:
        add("⚠", "IP 档案", "没找到 IP 档案，只能查用语，不能对照本人风格")
    if not title or "待填写" in title:
        add("✗", "标题", "还没有标题（draft.md 第一行写「# 标题」）")
    if zm.placeholders(body) and bl < 30:
        add("✗", "正文", "还没写")
        bl_for_len = 0
    else:
        bl_for_len = bl
    items += ck.length_items(platform, title, bl_for_len)
    items += ck.wording_items(full, style_md)

    units = ck.source_units(pack, pd)
    nums_ok, nums_bad = ck.number_check(full, units)
    for shown in nums_bad:
        add("✗", "数字", f"{shown} 在素材、档案、旧文里都找不到。照素材改；是本人口述的，把口述记进 {SRC_DIR}/{ck.ORAL}")
    info["数字核对"] = nums_ok

    for lbl, para in ck.long_copies(body, units):
        add("⚠", "照抄", f"有一大段和{lbl}一字不差（「{para}…」）。别人的文章要用自己的话讲，引用要注明出处")

    ph = zm.placeholders(full)
    if ph:
        add("待", "待填写", f"{len(ph)} 处：" + "；".join(dict.fromkeys(ph)))

    if not basis or zm.placeholders(basis) and len(zm.bullet_items(basis)) <= 1:
        add("⚠", BASIS, "没写依据。把每条经历、观点、数字的出处列在草稿末尾「## 写作依据」下，发布前本人好核对")
    else:
        labels = [lbl for lbl, _ in units]
        for it in zm.bullet_items(basis):
            m = re.search(r"(素材|旧文)\s*0*(\d+)", it)
            if m and not any(l_.startswith(f"{m.group(1)} {m.group(2).zfill(2)}") for l_ in labels):
                add("⚠", BASIS, f"「{it[:30]}」指的出处不存在")
        oral = sum("口述" in it for it in zm.bullet_items(basis))
        if oral:
            add("确认", BASIS, f"{oral} 条依据是本人口述，发布前请本人看一眼有没有写错")

    base = zm.read_baseline(style_md)
    me = zm.measure(body) if bl >= 100 else None
    info["风格对比"] = (base, me)
    if base and me:
        items += style_items(body, me, base)

    no = ck.profile_limits(pd)
    if no:
        add("确认", "合规", "档案里写了不写 / 不能公开：" + "；".join(no) + "。请确认稿子没碰到")
    return items, info


def style_items(body: str, me: dict, base: dict) -> list[tuple[str, str, str]]:
    out = []
    add = lambda msg: out.append(("⚠", "风格", msg))  # noqa: E731
    if me["句长中位数"] > max(base["句长中位数"] * 1.4, base["句长中位数"] + 5):
        add(f"句子比旧文长：中位数 {me['句长中位数']} 字，旧文 {base['句长中位数']} 字。拆短一些")
    cap = max(base.get("句长P90", 30) * 1.3, 35)
    longs = [s for s in zm.sentences(body) if zm.body_len(s) > cap]
    if longs:
        add(f"{len(longs)} 句超过 {int(cap)} 字（旧文的长句也就 {base.get('句长P90')} 字）：" + "；".join(s[:24] + "…" for s in longs[:3]))
    if me["段长中位数"] > max(base["段长中位数"] * 1.8, base["段长中位数"] + 30):
        add(f"段落比旧文长：中位数 {me['段长中位数']} 字，旧文 {base['段长中位数']} 字。多分段")
    if me["感叹句占比"] > base["感叹句占比"] + 0.15:
        add(f"感叹句 {me['感叹句占比']:.0%}，旧文只有 {base['感叹句占比']:.0%}，语气太冲")
    if me["每千字表情"] > base["每千字表情"] + 5:
        add(f"表情每千字 {me['每千字表情']} 个，旧文 {base['每千字表情']} 个")
    if base["每千字语气词"] < 2 and me["每千字语气词"] > 6:
        add(f"比旧文口语（语气词每千字 {me['每千字语气词']}，旧文 {base['每千字语气词']}）")
    if base["每千字语气词"] > 6 and me["每千字语气词"] < base["每千字语气词"] / 3:
        add(f"比旧文书面（语气词每千字 {me['每千字语气词']}，旧文 {base['每千字语气词']}）")
    return out


def cmd_check(a) -> int:
    p = Path(a.target).expanduser().resolve()
    draft = p if p.is_file() else p / "draft.md"
    if not draft.is_file():
        raise zm.UserError(f"找不到草稿：{draft}")
    pack = zm.resolve_pack(str(draft))
    ws = zm.find_workspace(a.workspace) if a.workspace else zm.find_workspace_of_pack(pack)
    items, info = check_draft(pack, draft, ws)
    x = sum(1 for i in items if i[0] == "✗")
    w = sum(1 for i in items if i[0] == "⚠")
    todo = [i for i in items if i[0] == "待"]
    if x:
        verdict = f"有 {x} 处必须改"
    elif todo:
        verdict = "还有【待填写】，本人补上之前不能发"
    else:
        verdict = "可以交给本人看了" + (f"，另有 {w} 处建议改" if w else "")
    order = {"✗": 0, "待": 1, "⚠": 2, "确认": 3}
    items.sort(key=lambda i: order[i[0]])
    names = {"✗": "✗ 必须改", "待": "待 本人补", "⚠": "⚠ 建议改", "确认": "需人工确认"}

    out = [f"# 草稿核对：{info['标题'] or '（没有标题）'}", "", f"结论：**{verdict}**。",
           "", f"- 平台：{info['平台']}；正文 {info['正文字数']} 字", ""]
    for lv in ("✗", "待", "⚠", "确认"):
        sub = [i for i in items if i[0] == lv]
        if sub:
            out += [f"## {names[lv]}", ""] + [f"- {wh}：{msg}" for _, wh, msg in sub] + [""]
    if info["数字核对"]:
        out += ["## 数字出处", ""] + [f"- {s}：{'、'.join(locs[:3])}" for s, locs in info["数字核对"]] + [""]
    base, me = info["风格对比"]
    if base and me:
        out += ["## 和旧文风格对比", "", "| 指标 | 这篇 | 旧文 |", "|---|---|---|"]
        for k, unit in (("句长中位数", "字"), ("段长中位数", "字"), ("感叹句占比", ""), ("问句占比", ""),
                        ("每千字语气词", ""), ("每千字表情", ""), ("每千字我", ""), ("每千字你", "")):
            fmt = (lambda v: f"{v:.0%}") if "占比" in k else (lambda v: f"{v}{unit}")
            out.append(f"| {k} | {fmt(me[k])} | {fmt(base[k])} |")
        out.append("")
    out += ["程序只核对用语、数字出处、字数和风格指标，不证明观点对、经历真。事实以本人确认为准。"]
    rep = pack / REPORT
    rep.write_text("\n".join(out) + "\n", encoding="utf-8")

    print(f"结论：{verdict}。")
    for lv, wh, msg in items:
        print(f"  {names[lv].split()[0]} {wh}：{msg}")
    print(f"标题 {zm.char_count(info['标题'])} 字，正文 {info['正文字数']} 字（{info['平台']}）")
    print(f"核对报告：{rep}")
    return 2 if x else 0


# ---------------------------------------------------------------- cli

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="style_writer.py", description="按 IP 档案写稿：建内容包、核对草稿")
    sub = p.add_subparsers(dest="command", required=True)
    s = sub.add_parser("doctor", help="检查运行环境和 IP 档案")
    s.add_argument("--workspace")
    s = sub.add_parser("new", help="建内容包")
    s.add_argument("topic", help="选题")
    s.add_argument("--platform", help="小红书 / 公众号 / 知乎 / 口播 / 通用，默认通用")
    s.add_argument("--source", nargs="+", help="素材文件或文件夹：文档、PDF、字幕、录音、视频")
    s.add_argument("--terms", help="转写录音用：人名、术语，逗号隔开")
    s.add_argument("--confirm", action="store_true", help="转写费用超过 ¥10 或余额不够时，本人同意后加上")
    s.add_argument("--workspace")
    s = sub.add_parser("check", help="核对草稿")
    s.add_argument("target", help="内容包文件夹或 draft.md")
    s.add_argument("--workspace")
    return p


def main(argv: list[str] | None = None) -> int:
    setup_stdout()
    a = build_parser().parse_args(argv)
    fn = {"doctor": cmd_doctor, "new": cmd_new, "check": cmd_check}[a.command]
    try:
        return fn(a)
    except (zm.UserError, vs.UserError, mr.UserError) as e:
        print(f"错误：{e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
