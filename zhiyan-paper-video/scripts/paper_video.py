#!/usr/bin/env python3
"""zhiyan-paper-video：论文视频摘要（论文的图 + 配音 + 字幕，竖屏 9:16 / 横屏 16:9，中文或英文）。

子命令：
  doctor                  检查环境、字体、密钥、余额
  read   论文文件         读论文：编号段落、题录、许可，把每张图裁出来（本机，不花钱）
  figures 文件夹          重新裁图、换成本人给的图（--use 2=图片）、手动指定区域
  plan   文件夹           写分镜稿骨架 video/storyboard.md（固定结构，待填写）
  check  文件夹           核对分镜：出处、数字、夸大用语、结构
  voices [--sample]       候选音色；--sample 试听（收费）
  tts    文件夹 --voice   配音：不加 --confirm 只报价；改过的句子才重配
  render 文件夹           合成视频（本机，不花钱）：--ratio 9:16 / 16:9 / both
  bgm / hook / resume     背景音乐、开场示意画面（收费，可选）、接着等
  status 文件夹           做到哪一步、花了多少
  checklist 文件夹        写发布说明（引用、DOI、许可、AI 声明）
"""
from __future__ import annotations

import argparse
import datetime as dt
import os
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import mr_read as mr  # noqa: E402
import pv_cards as pc  # noqa: E402
import pv_check as pk  # noqa: E402
import pv_figures as pf  # noqa: E402
import pv_paper as pp  # noqa: E402
import sv_app as app  # noqa: E402
import sv_music as sm  # noqa: E402
import sv_render as sr  # noqa: E402
import sv_story as ss  # noqa: E402
import sv_tts as st  # noqa: E402
import zy_media as zm  # noqa: E402
import zy_spend as sp  # noqa: E402
import zy_video as zv  # noqa: E402

SKILL = "zhiyan-paper-video"
app.SKILL = SKILL
RATIOS = ("9:16", "16:9")
RATIO_NAME = {"9:16": "9x16", "16:9": "16x9"}
BG = "#1F2A37"


def resolve(arg: str) -> Path:
    p = Path(arg).expanduser().resolve()
    if p.is_file():
        p = p.parent
    for _ in range(3):
        if (p / pp.PAPER_DIR / pp.META).exists():
            return p
        if p.name in (pp.PAPER_DIR, pf.FIG_DIR, ss.VIDEO_DIR, ss.STORY, app.TTS_DIR, app.SAMPLE_DIR):
            p = p.parent
            continue
        break
    if (p / pp.PAPER_DIR / pp.META).exists():
        return p
    raise zm.UserError(f"{arg} 不是论文视频的文件夹（里面没有 paper/meta.json）。先运行 read 论文文件")


def lang_of(wd: Path | None, given: str | None = None) -> str:
    if given:
        return given
    return (app.load_settings(wd).get("lang") if wd else None) or "zh"


def ratio_of(wd: Path) -> str:
    r = app.load_settings(wd).get("ratio")
    return r if r in RATIOS else "9:16"


def checker(wd: Path):
    data = pp.load_units(wd)

    def run(pack: Path, scenes: list[dict], max_chars: int | None):
        uses = any(ss.split_image(sc["image"])[0].startswith(pf.FIG_DIR + "/") for sc in scenes)
        return pk.check(pack, scenes, data, max_chars, sr.layout(ratio_of(wd))["row"], uses)
    return run


# ---------------------------------------------------------------- doctor

def cmd_doctor(a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    try:
        ff = sr.ffmpeg_exe()
        if sr.has_ass(ff):
            print("  ✓ 音视频工具可用（自带，不用另装 ffmpeg），支持字幕")
        else:
            ok = False
            print("  ✗ 音视频工具不支持字幕（缺 libass）")
    except sr.RenderError as e:
        ok = False
        print(f"  ✗ {e}")
    for mod, what in (("pypdfium2", "读 PDF、裁图"), ("docx", "读 Word"), ("PIL", "画片头片尾卡")):
        try:
            __import__(mod)
            print(f"  ✓ {mod}（{what}）")
        except ImportError:
            ok = False
            print(f"  ✗ 没有 {mod}：请用技能说明里的完整命令运行，会自动准备环境")
    reg, _ = pc.font_files()
    print(f"  {'✓' if Path(reg[0]).exists() else '⚠'} 卡片字体：{reg[0]}；字幕字体：{sr.font()[0]}")
    key = sp.resolve_key()
    if key:
        print(f"  ✓ Hopkit 密钥已配置（取自{sp.KEY_FROM}）")
        info = sp.account(sp.BASE_URL, key)
        if info:
            app.show_balance(info)
        else:
            print("  · 查不到余额：可能是网络不通。配音要联网，Codex 沙箱不让联网时请对命令申请提权")
    else:
        ok = False
        print("  ✗ 没找到 Hopkit 密钥（配音要用）")
    print(f"  · 价格（{st.PRICE_DATE}）：一分钟视频配音中文约 ¥{st.per_minute(st.CHEAP):.2f}–"
          f"¥{st.per_minute(st.BEST):.2f}、英文约 ¥{st.per_minute(st.CHEAP, 'en'):.2f}–"
          f"¥{st.per_minute(st.BEST, 'en'):.2f}；读论文、裁图、合成 ¥0；"
          f"背景音乐 ¥{sm.PRICE:.2f}/次（可选）；开场示意画面 5 秒 ¥{zv.price(5, '768P', 1):.2f}（可选）")
    print("结论：" + ("可以做论文视频。" if ok else "先按上面的 ✗ 处理。"))
    return 0 if ok else 1


# ---------------------------------------------------------------- read / figures

def show_figs(wd: Path, figs: list[dict]) -> None:
    sheet = pf.contact_sheet(wd / pf.FIG_DIR, figs, pc.font_files()[0][0])
    if sheet:
        print(f"  总览图：{sheet}（请用看图工具打开，确认每张图裁得完整、编号对得上）")


def cmd_read(a) -> int:
    paper = Path(a.paper).expanduser().resolve()
    if not paper.is_file():
        raise zm.UserError(f"找不到论文文件：{a.paper}")
    wd = pp.work_dir(paper, a.out)
    if (wd / pp.PAPER_DIR / pp.META).exists() and not a.force:
        print(f"这篇已经读过：{wd}（要重读加 --force；分镜和配音不会丢）")
        return cmd_status(argparse.Namespace(pack=str(wd)))
    print(f"读论文：{paper.name} → {wd}")
    try:
        r = pp.read(paper, wd, online=not a.offline)
    except pp.PaperError as e:
        raise zm.UserError(str(e)) from None
    meta = r["meta"]
    app.save_settings(wd, lang=a.lang or app.load_settings(wd).get("lang") or "zh", own=bool(a.own))
    n_p = sum(x["标签"].startswith("P") for x in r["refs"])
    caps = [x for x in r["refs"] if not x["标签"].startswith("P")]
    print(f"  题目：{meta['题目']}")
    print(f"  作者：{pc.authors_text(meta['作者'], 'zh') or '（没读到，请在 paper/meta.json 里补）'}")
    print(f"  期刊：{pc.journal_text(meta) or '（没读到，请在 paper/meta.json 里补）'}")
    print(f"  DOI：{meta['DOI'] or '（没读到）'}；许可：{meta['许可'] or '没读到开放许可'}")
    print(f"  正文 {n_p} 段（[P1]–[P{n_p}]），图注 {len(caps)} 条 → {wd / pp.PAPER_DIR / pp.PARAS}")
    fd = wd / pf.FIG_DIR
    keep = [f for f in pf.load_index(fd) if f.get("方式") == "本人提供"]
    if paper.suffix.lower() == ".pdf":
        figs = pf.crop_pdf(wd / pp.PAPER_DIR / "原文.pdf", fd)
    else:
        figs = pf.from_docx(wd / pp.PAPER_DIR / "原文.docx", fd, [c["标签"] for c in caps if c["标签"].startswith("图")])
    figs = sorted([f for f in figs if f["图"] not in {k["图"] for k in keep}] + keep, key=lambda f: f["图"])
    pf.save_index(fd, figs)
    want = sorted(int(c["标签"][1:]) for c in caps if c["标签"].startswith("图") and c["标签"][1:].isdigit())
    miss = [n for n in want if n not in {f["图"] for f in figs}]
    if miss:
        print(f"  ⚠ 图 {'、'.join(map(str, miss))} 没裁出来：用 figures --use {miss[0]}=图片文件 换成原图，"
              f"或 figures --fig {miss[0]} --page 页码 --region 区域 手动裁")
    show_figs(wd, figs)
    note = pp.license_note(meta, a.own)
    print(f"  {'✓' if note['可转载'] else '⚠'} {note['提醒']}")
    print("下一步：核对题录（paper/meta.json）和总览图，然后 plan 写分镜骨架。")
    return 0


def cmd_figures(a) -> int:
    wd = resolve(a.pack)
    fd = wd / pf.FIG_DIR
    fd.mkdir(exist_ok=True)
    figs = pf.load_index(fd)
    src = pp.source_file(wd)
    if a.use:
        for spec in a.use:
            figs = pf.use_file(fd, figs, spec)
            print(f"  ✓ {spec.split('=')[0]} 换成本人给的图")
    elif a.fig:
        if src.suffix != ".pdf" or not a.page or not a.region:
            raise zm.UserError("手动裁图要写 --fig 图号 --page 页码 --region 区域（只对 PDF）；Word 的图用 --use")
        region = mr.parse_region(a.region)
        name = f"fig-{a.fig}.png"
        for old in fd.glob(f"fig-{a.fig}.*"):
            old.unlink()
        mr.render_region(src, a.page, region, fd / name)
        figs = sorted([f for f in figs if f["图"] != a.fig] + [{"图": a.fig, "页": a.page, "方式": "手动区域",
                                                                "区域": list(region), "文件": name}], key=lambda f: f["图"])
        print(f"  ✓ 图 {a.fig}：第 {a.page} 页 {a.region} → {pf.FIG_DIR}/{name}")
    elif a.pages:
        names = mr.render_pages(src, a.pages, fd / "整页")
        print("整页图（找图在哪、量区域用）：" + "、".join(str(fd / "整页" / n) for n in names))
        return 0
    else:
        keep = [f for f in figs if f.get("方式") in ("本人提供", "手动区域")]
        new = pf.crop_pdf(src, fd) if src.suffix == ".pdf" else pf.from_docx(src, fd, [])
        figs = sorted([f for f in new if f["图"] not in {k["图"] for k in keep}] + keep, key=lambda f: f["图"])
    pf.save_index(fd, figs)
    show_figs(wd, figs)
    return 0


# ---------------------------------------------------------------- plan / check

SKELETON = {
    "zh": [("问题", "figures/fig-1.png", "【待填写：一句问题开场，这项研究想回答什么，句末标出处如 [P3]】"),
           ("片头", "片头", "【待填写：一句话介绍这是谁、在哪发表的研究 [信息]】"),
           ("背景", "", "【待填写：背景 1–2 句，为什么这个问题重要 [P#]】"),
           ("方法", "figures/fig-1.png", "【待填写：方法 1–3 句，怎么做的，可用 @ 右上 放大局部 [P#]】"),
           ("结果一", "figures/fig-2.png", "【待填写：关键结果 1，数字照原文 [图2]】"),
           ("结果二", "figures/fig-3.png", "【待填写：关键结果 2 [P#]】"),
           ("意义与局限", "", "【待填写：意义 1 句 + 局限 1 句，照原文的讨论部分 [P#]】"),
           ("片尾", "片尾", "")],
    "en": [("Hook", "figures/fig-1.png", "【待填写：one-line question the study answers, tag the source like [P3]】"),
           ("Title card", "片头", "【待填写：who did it and where it was published [信息]】"),
           ("Background", "", "【待填写：1–2 lines of background [P#]】"),
           ("Method", "figures/fig-1.png", "【待填写：1–3 lines on the method; zoom with @ 右上 [P#]】"),
           ("Result 1", "figures/fig-2.png", "【待填写：key result 1, numbers exactly as in the paper [图2]】"),
           ("Result 2", "figures/fig-3.png", "【待填写：key result 2 [P#]】"),
           ("Significance & limits", "", "【待填写：one line on significance, one on limitations [P#]】"),
           ("End card", "片尾", "")],
}

PLAN_HELP = """<!--
论文视频分镜（格式同图文转视频，见技能的 references/storyboard.md）：
  ## 画面 N：图片      图片写 figures/fig-2.png；「片头」「片尾」是程序画的题录卡；不写图片就是纯色底大字幕。
  只放大图的一部分：figures/fig-2.png @ 右上（左上 / 右下 / 上三分之一 …）或 @ 0.5,0,1,0.5。
  每行一句 = 一条字幕；句末用 [P12] / [图2] 标出处（不显示、不念），check 会对照原文核对。
  单位、符号、缩写念不顺：显示的字 => 念法。
  数字只能用论文里有的；「首次、突破、颠覆、治愈」等原文没说就不能写。
-->"""


def cmd_plan(a) -> int:
    wd = resolve(a.pack)
    meta = pp.load_meta(wd)
    lang = lang_of(wd, a.lang)
    if a.ratio:
        if a.ratio not in RATIOS:
            raise zm.UserError("--ratio 只能是 9:16 或 16:9")
        app.save_settings(wd, ratio=a.ratio)
    app.save_settings(wd, lang=lang)
    f = ss.video_dir(wd) / ss.STORY
    if f.exists() and not a.force:
        print(f"分镜稿已经有了：{f}（不覆盖；要重写骨架加 --force）")
        return cmd_check(a)
    have = {x["图"] for x in pf.load_index(wd / pf.FIG_DIR)}
    title = "【待填写：视频标题，20 字内，不夸大】" if lang == "zh" else "【待填写：video title, under 60 characters】"
    out = [f"# 分镜：{title}", "", PLAN_HELP, ""]
    for i, (part, img, line) in enumerate(SKELETON[lang], 1):
        if img.startswith(pf.FIG_DIR):
            n = int(img.split("-")[1].split(".")[0])
            img = img if n in have else ""
        out.append(f"<!-- {part} -->")
        out.append(f"## 画面 {i}" + (f"：{img}" if img else ""))
        if line:
            out.append(line)
        out.append("")
    f.write_text("\n".join(out), encoding="utf-8")
    data = pp.load_units(wd)
    caps = [x for x in data["段落"] if not x["标签"].startswith("P")]
    print(f"✓ 分镜骨架：{f}（{'中文' if lang == 'zh' else '英文'}，{ratio_of(wd)}）")
    print(f"  论文：{meta['题目']}")
    print(f"  可引用：{sum(x['标签'].startswith('P') for x in data['段落'])} 段正文、{len(caps)} 条图注，见 {wd / pp.PAPER_DIR / pp.PARAS}")
    for c in caps:
        n = c["标签"][1:]
        mark = f"{pf.FIG_DIR}/fig-{n}.png" if c["标签"].startswith("图") and n.isdigit() and int(n) in have else "（没有图片）"
        print(f"  · [{c['标签']}] {mark}：{c['文本'][:70]}")
    print("接下来照骨架写稿：先读 paper/段落.md 的摘要、引言末段、结果、讨论，每句标出处，")
    print("中文一分钟约 250 字、英文约 150 词；写完运行 check，没有 ✗ 再配音。")
    return 0


def cmd_check(a) -> int:
    wd = resolve(a.pack)
    _, scenes = ss.load(wd)
    s = app.load_settings(wd)
    lim = st.max_chars(s["model"]) if s.get("model") in st.VOICE_MODELS else None
    items = checker(wd)(wd, scenes, lim)
    bad = ss.show_items(items)
    n = sum(len(sc["lines"]) for sc in scenes)
    sec = sum(ss.est_seconds(ss.split_say(ln)[1]) for sc in scenes for ln in sc["lines"])
    print(f"分镜：{len(scenes)} 个画面、{n} 句，念出来约 {sec:.0f} 秒。" + ("有 ✗，改完再配音。" if bad else "可以配音。"))
    return 1 if bad else 0


# ---------------------------------------------------------------- render

def cmd_render(a) -> int:
    wd = resolve(a.pack)
    meta = pp.load_meta(wd)
    title, scenes = ss.load(wd)
    s = app.load_settings(wd)
    lang = lang_of(wd)
    if not (s.get("model") and s.get("voice")):
        raise zm.UserError("还没有配音：先 voices 选音色，再 tts --voice … --confirm")
    model, voice = s["model"], s["voice"]
    ratios = list(RATIOS) if a.ratio == "both" else [a.ratio or ratio_of(wd)]
    if any(r not in RATIOS for r in ratios):
        raise zm.UserError("--ratio 只能是 9:16、16:9 或 both")
    items = checker(wd)(wd, scenes, st.max_chars(model))
    if any(i[0] == "✗" for i in items):
        ss.show_items(items)
        print("分镜稿有 ✗，改完再合成。")
        return 1
    for sc in scenes:
        img = ss.split_image(sc["image"])[0]
        sc["card"] = img if img in pc.CARDS else None
        sc["path"] = None if sc["card"] else ss.image_path(wd, sc["image"])
        sc["region"] = None if sc["card"] else ss.image_region(sc["image"])
    durs, wavs, missing = app.voiced(wd, scenes, model, voice)
    if missing:
        print(f"有 {len(missing)} 段还没配音（分镜改过、或换了音色）：" + "；".join(missing[:4]))
        print("先运行 tts（只配改动的几段，会先报价），再 render。")
        return 1
    bgm, bgm_note = app.find_bgm(wd, a.bgm)
    hook = app.find_hook(wd, a.hook)
    tl, total = sr.timeline(scenes, durs, lambda sc: app.segments(sc, model, voice))
    vd = ss.video_dir(wd)
    narr = vd / "配音.wav"
    sr.narration(tl, wavs, total, narr)
    note = pp.license_note(meta, s.get("own", False), lang)["片尾"]
    card_dir = vd / "cards"
    card_dir.mkdir(exist_ok=True)
    labels = [(0.0, tl[0]["end"], "示意画面（AI 生成）" if lang == "zh" else "Illustrative (AI-generated)")] if hook else []
    print(f"合成：{title}，{len(tl)} 个画面，约 {total:.0f} 秒；配音 {st.describe(model, voice)}")
    print(f"  背景音乐：{bgm_note}" + (f"；开场示意画面：{hook.name}" if hook else ""))
    outs = []
    for r in ratios:
        lay = sr.layout(r)
        _, _, bw, bh = lay["box"]
        tlr = [dict(x) for x in tl]
        for x, sc in zip(tlr, scenes):
            if sc["card"]:
                x["image"] = pc.card(sc["card"], meta, (bw, bh), card_dir / f"{sc['card']}-{RATIO_NAME[r]}.png",
                                     video_title=title, lang=lang, note=note)
        cues = [(b, e, ss.wrap(t, lay["row"])) for sc in tlr for u in sc["utts"] for t, b, e in u["lines"]]
        if r == ratios[0]:
            srt = [(b, e, [t]) for sc in tlr for u in sc["utts"] for t, b, e in u["lines"]]
            (vd / "字幕.srt").write_text(sr.srt_text(srt), encoding="utf-8")
        ass = sr.ass_text(lay, cues, False, labels)
        out = vd / f"{zm.safe_name(title, 20)}-{RATIO_NAME[r]}.mp4"
        print(f"  出 {r}（{lay['W']}×{lay['H']}）… 一分钟的视频本机大约要半分钟到两分钟", flush=True)
        try:
            sr.render(tlr, total, r, narr, ass, out, bg_color=BG, motion=not a.no_motion, bgm=bgm, hook=hook)
        except sr.RenderError as e:
            print(f"✗ {e}")
            return 1
        sr.poster(out, min(1.5, total / 2) if not hook else tl[0]["end"] + 0.6, out.with_suffix(".jpg"))
        outs.append(out)
        print(f"  ✓ {out}（{out.stat().st_size / 1e6:.1f} MB）")
    names = [os.path.relpath(o, wd) for o in outs]
    names += [f for f in s.get("rendered") or [] if f not in names and (wd / f).exists()
              and not any(RATIO_NAME[r] in f for r in ratios)]
    app.save_settings(wd, rendered=names,
                      rendered_bgm=app.rel_or_abs(bgm, wd) if bgm else "",
                      rendered_hook=app.rel_or_abs(hook, wd) if hook else "",
                      rendered_at=dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    print(f"  字幕文件：{vd / '字幕.srt'}；片头片尾卡：{card_dir}")
    print("合成在本机完成，没有扣费。请本人完整看一遍：数字、术语念得对不对，图和讲的内容对不对得上。")
    return 0


# ---------------------------------------------------------------- status / checklist

def cmd_status(a) -> int:
    wd = resolve(a.pack)
    meta = pp.load_meta(wd)
    s = app.load_settings(wd)
    print(f"文件夹：{wd}")
    print(f"  ✓ 论文：{meta['题目'][:60]}（{pc.journal_text(meta) or '期刊没读到'}）")
    figs = pf.load_index(wd / pf.FIG_DIR)
    print(f"  {'✓' if figs else '·'} 图：{len(figs)} 张" + (f"（{wd / pf.FIG_DIR / pf.SHEET}）" if figs else "，figures 补图"))
    print(f"  · 语言：{'英文' if s.get('lang') == 'en' else '中文'}；画幅：{ratio_of(wd)}")
    if not (wd / ss.VIDEO_DIR / ss.STORY).exists():
        print("  ✗ 分镜稿：还没有 → plan")
        return 0
    title, scenes = ss.load(wd)
    print(f"  ✓ 分镜稿：{len(scenes)} 个画面、{sum(len(sc['lines']) for sc in scenes)} 句（{title}）")
    app.status_tail(wd)
    return 0


def cmd_checklist(a) -> int:
    wd = resolve(a.pack)
    meta = pp.load_meta(wd)
    s = app.load_settings(wd)
    lang = lang_of(wd)
    outs = [wd / f for f in s.get("rendered") or [] if (wd / f).exists()]
    if not outs:
        raise zm.UserError("还没有合成好的视频，先 render")
    title, scenes = ss.load(wd)
    lines = [ss.split_say(x)[0] for sc in scenes for x in sc["lines"]]
    sep = " " if lang == "en" else ""
    intro = sep.join(lines[:3])
    cite = pp.citation(meta, lang)
    note = pp.license_note(meta, s.get("own", False))
    ai = app.ai_parts(wd)
    by = {("16x9" if "16x9" in o.name else "9x16"): o for o in outs}
    rel = lambda k: os.path.relpath(by[k], wd) if k in by else "（没有出这个画幅，要的话 render --ratio …）"
    md = [f"# 发布说明：{title}", "",
          "视频是本机合成的，发不发、发哪里由本人决定；这里只是建议。", "",
          "## 文件", "",
          f"- 竖屏 9:16：{rel('9x16')}（视频号、抖音、小红书、YouTube Shorts）",
          f"- 横屏 16:9：{rel('16x9')}（B 站、YouTube、组会和课堂播放）",
          f"- 字幕：{ss.VIDEO_DIR}/字幕.srt；封面：同名 .jpg（建议换成 {ss.VIDEO_DIR}/cards/ 里的片头卡）", "",
          "## 简介（可改）", "", intro, "",
          ("原文：" if lang == "zh" else "Paper: ") + cite, ""]
    if note["可转载"]:
        md += [f"图表来自原论文，按 {meta['许可']} 许可使用，有裁剪。" if lang == "zh"
               else f"Figures from the original paper under {meta['许可']}, cropped.", ""]
    md += ["## 引用与版权", "",
           f"- 引用：{cite}",
           f"- DOI：{'https://doi.org/' + meta['DOI'] if meta.get('DOI') else '没读到，请本人补上'}",
           f"- 许可：{meta.get('许可') or '没读到开放许可'}",
           f"- {'✓' if note['可转载'] else '⚠'} {note['提醒']}", ""]
    md += ["## AI 生成内容声明", ""]
    ai_txt = "；".join(ai) if ai else "没有用到 AI 生成的声音、音乐和画面"
    md += [f"- 这个视频里：{ai_txt}。",
           "- 稿子由 AI 根据论文整理、经本人核对；按平台要求勾选「内容由 AI 生成」或在简介里写明。"]
    if s.get("rendered_hook"):
        md.append("- 开场示意画面只是氛围画面，不是实验结果，画面左上角已标注。")
    md.append("")
    md += ["## 发之前", "",
           "- [ ] 完整看一遍：数字、单位、术语念得对，字幕没有错字",
           "- [ ] 每句话都能在原文里找到（分镜里的 [P#] / [图N] 对照 paper/段落.md）",
           "- [ ] 没有替作者拔高：没有原文没说的「首次、突破、治愈」",
           "- [ ] 片尾的出处、DOI 正确" + ("" if note["可转载"] else "；图表授权已确认"),
           "- [ ] 是别人的论文时，标题和简介写明「论文解读」，不要让人以为是自己的成果", ""]
    f = ss.video_dir(wd) / "发布说明.md"
    f.write_text("\n".join(md), encoding="utf-8")
    print(f"✓ 发布说明：{f}")
    if not note["可转载"]:
        print(f"  提醒：{note['提醒']}")
    if ai:
        print(f"  提醒：{'；'.join(ai)}，发布时要按平台要求标注 AI 生成。")
    return 0


# ---------------------------------------------------------------- 入口

def cmd_voices(a) -> int:
    wd = None
    if a.pack:
        try:
            wd = resolve(a.pack)
            a.pack = str(wd)
        except zm.UserError:
            wd = None
    return app.cmd_voices(a, lang_of(wd, a.lang))


def cmd_tts(a) -> int:
    wd = resolve(a.pack)
    a.pack = str(wd)
    return app.cmd_tts(a, checker(wd))


def with_resolved(fn):
    def run(a):
        a.pack = str(resolve(a.pack))
        return fn(a)
    return run


def cmd_hook(a) -> int:
    wd = resolve(a.pack)
    a.pack = str(wd)
    if not a.prompt:
        a.prompt = "镜头缓慢推近，科研实验室或材料的微观质感，光影安静流动，不要出现任何文字、数字和图表"
    return app.cmd_hook(a, RATIOS)


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="paper_video.py", description="论文视频摘要：论文的图 + 配音 + 字幕")
    sub = p.add_subparsers(dest="command", required=True)

    def with_pack(name: str, help_: str) -> argparse.ArgumentParser:
        q = sub.add_parser(name, help=help_)
        q.add_argument("pack", help="论文视频的文件夹（read 建的，或它里面的任意文件）")
        return q

    sub.add_parser("doctor", help="检查环境、密钥、余额")
    q = sub.add_parser("read", help="读论文、裁图（本机，不花钱）")
    q.add_argument("paper", help="论文 PDF 或 Word")
    q.add_argument("--out", help="放到哪个文件夹（默认论文旁边的「文件名-视频」）")
    q.add_argument("--lang", choices=("zh", "en"), help="视频语言：zh 中文（默认）/ en 英文")
    q.add_argument("--own", action="store_true", help="这是本人自己的论文")
    q.add_argument("--offline", action="store_true", help="不查 Crossref 题录")
    q.add_argument("--force", action="store_true", help="重新读")
    q = with_pack("figures", "重新裁图 / 换图 / 手动区域")
    q.add_argument("--use", action="append", help="图号=图片文件，如 2=~/Desktop/fig2.tif，可写多次")
    q.add_argument("--fig", type=int, help="手动裁哪张图（配合 --page --region）")
    q.add_argument("--page", type=int, help="PDF 页码")
    q.add_argument("--region", help="区域：上 / 下 / 左上 … 或 x0,y0,x1,y1（0～1）")
    q.add_argument("--pages", type=int, nargs="+", help="把这几页整页导出成图（量区域用）")
    q = with_pack("plan", "写分镜骨架")
    q.add_argument("--lang", choices=("zh", "en"))
    q.add_argument("--ratio", help="9:16（默认）或 16:9：决定字幕每行字数")
    q.add_argument("--force", action="store_true", help="覆盖已有的分镜稿")
    with_pack("check", "核对分镜")
    q = with_pack("render", "合成视频（本机，不花钱）")
    q.add_argument("--ratio", help="9:16、16:9 或 both（默认按 plan 时的设置）")
    q.add_argument("--bgm", help="背景音乐文件；写「无」不加")
    q.add_argument("--hook", help="开场画面视频文件；写「无」不用")
    q.add_argument("--no-motion", action="store_true", help="画面不做缓慢放大")
    with_pack("status", "做到哪一步、花了多少")
    with_pack("checklist", "写发布说明")
    app.add_common(sub, with_pack, "、".join(RATIOS))
    return p


def main(argv: list[str] | None = None) -> int:
    app.setup_stdout()
    a = build_parser().parse_args(argv)
    fn = {"doctor": cmd_doctor, "read": cmd_read, "figures": cmd_figures, "plan": cmd_plan, "check": cmd_check,
          "voices": cmd_voices, "tts": cmd_tts, "render": cmd_render, "bgm": with_resolved(app.cmd_bgm),
          "hook": cmd_hook, "resume": with_resolved(app.cmd_resume), "status": cmd_status,
          "checklist": cmd_checklist}[a.command]
    try:
        return fn(a)
    except (zm.UserError, mr.UserError, pp.PaperError) as e:
        print(f"错误：{e}", file=sys.stderr)
        return 1
    except KeyboardInterrupt:
        print("\n已中断。已提交的任务记在 costs.csv，运行 resume 接着等。", file=sys.stderr)
        return 130


if __name__ == "__main__":
    sys.exit(main())
