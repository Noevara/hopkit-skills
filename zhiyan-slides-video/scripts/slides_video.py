#!/usr/bin/env python3
"""zhiyan-slides-video：图文转视频（卡片 + 配音 + 字幕 + 背景音乐，竖屏 9:16 / 3:4）。

子命令：
  doctor                  检查音视频工具、字体、密钥、余额
  voices [--sample]       列出候选音色；--sample 给几个音色各配一句试听（收费，一角钱左右）
  plan   内容包           按口播稿和卡片图写分镜稿 video/storyboard.md，并核对
  check  内容包           只核对分镜稿
  tts    内容包 --voice   配音：不加 --confirm 只报价；改过的句子才重配
  render 内容包           合成视频（本机，不花钱）：--ratio 9:16 / 3:4 / both
  bgm    内容包           AI 背景音乐（Suno，收费，一次 2 首）：不加 --confirm 只报价
  hook   内容包 --image   AI 开场动态画面（MiniMax-H3，收费）：不加 --confirm 只报价
  resume 内容包           接着等没完成的背景音乐 / 开场画面任务（不重新提交、不重复扣费）
  status 内容包           做到哪一步、花了多少
  checklist 内容包        写发布说明 video/发布说明.md
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import re
import sys
from contextlib import contextmanager
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import sv_music as sm  # noqa: E402
import sv_render as sr  # noqa: E402
import sv_story as ss  # noqa: E402
import sv_tts as st  # noqa: E402
import zy_media as zm  # noqa: E402
import zy_spend as sp  # noqa: E402
import zy_video as zv  # noqa: E402

SKILL = "zhiyan-slides-video"
TTS_DIR = "tts"
SAMPLE_DIR = "配音试听"
STEP_TTS, STEP_SAMPLE, STEP_BGM, STEP_HOOK = "配音", "试听", "背景音乐", "开场画面"
VIDEO_EXT = {".mp4", ".mov", ".m4v", ".webm"}
AUDIO_EXT = {".mp3", ".wav", ".m4a", ".aac", ".flac", ".ogg"}
RATIO_NAME = {"9:16": "9x16", "3:4": "3x4"}
WAIT_HOOK, WAIT_BGM = 240, 300
DEFAULT_BGM = "轻快温暖的纯音乐，适合知识分享类短视频做背景，节奏平稳不抢戏，没有人声"
DEFAULT_HOOK = "镜头缓慢推近，光影轻轻流动，画面安静有质感，不要出现任何文字"
THEMES = json.loads((HERE / "zy_themes.json").read_text(encoding="utf-8"))


def setup_stdout() -> None:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass


def need_key() -> str:
    key = sp.resolve_key()
    if not key:
        raise zm.UserError("没找到 Hopkit 密钥：先让 Codex 接入 Hopkit，或设置环境变量 ZHIYAN_API_KEY")
    return key


def show_balance(info: dict | None) -> None:
    if info:
        where = "这个密钥剩余额度" if info["scope"] == "key" else "账户余额"
        print(f"  {where}约 {sp.money(info['balance'])}")


def ledger(pack: Path) -> sp.Ledger:
    return sp.Ledger(pack, SKILL)


def report_spent(key: str, info: dict | None, led: sp.Ledger, expect: bool) -> None:
    used = sp.spent(sp.BASE_URL, key, info, expect=expect)
    if used is not None:
        print(f"这次实际扣费 {sp.money(used)}（按平台记账）。")
    ok, to = led.total()
    print(f"这个内容包累计记账 {sp.money(ok)}" + (f"，另有超时可能扣了的 {sp.money(to)}" if to else "")
          + f"，明细在 {led.path}。")


def parse_note(note: str) -> dict:
    try:
        return json.loads(note) if note.startswith("{") else {}
    except ValueError:
        return {}


def workspace(pack: Path, given: str | None) -> Path | None:
    if given:
        return zm.find_workspace(given)
    return zm.find_workspace_of_pack(pack)


def theme_color(ws: Path | None) -> str:
    vis = {}
    pd = zm.profile_dir(ws) if ws else None
    if pd and (pd / "visual.json").exists():
        try:
            vis = json.loads((pd / "visual.json").read_text(encoding="utf-8"))
        except ValueError:
            pass
    name = vis.get("theme") if vis.get("theme") in THEMES["themes"] else "teal"
    c = THEMES["themes"][name].get("dark", "#1F2A37")
    return c if re.fullmatch(r"#[0-9A-Fa-f]{6}", c) else "#1F2A37"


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
    try:
        import PIL
        print(f"  ✓ Pillow {PIL.__version__}（处理图片）")
    except ImportError:
        ok = False
        print("  ✗ 没有 Pillow：请用技能说明里的完整命令运行，会自动准备环境")
    name, files = sr.font()
    if platform.system() == "Windows" and not files:
        print("  ⚠ 没找到微软雅黑 / 黑体字体文件，字幕可能显示成方块")
    else:
        print(f"  ✓ 字幕字体：{name}")
    key = sp.resolve_key()
    if key:
        print(f"  ✓ Hopkit 密钥已配置（取自{sp.KEY_FROM}）")
        info = sp.account(sp.BASE_URL, key)
        if info:
            show_balance(info)
        else:
            print("  · 查不到余额：可能是网络不通。配音要联网，Codex 沙箱不让联网时请对命令申请提权")
    else:
        ok = False
        print("  ✗ 没找到 Hopkit 密钥（配音要用）")
    print(f"  · 价格（{st.PRICE_DATE}）：配音每分钟约 ¥{st.per_minute(st.CHEAP):.2f}–"
          f"¥{st.per_minute(st.BEST):.2f}（看音色）；合成视频 ¥0；"
          f"背景音乐 ¥{sm.PRICE:.2f}/次（2 首，可用自己的音乐代替）；开场动态画面 5 秒 ¥{zv.price(5, '768P'):.2f}（可选）")
    vid = my_voice(try_workspace(None))
    print(f"  · 本人克隆音色：" + (f"有（{st.mask(vid)}），--voice 我的声音，每分钟约 ¥{st.per_minute(st.CLONE_TTS):.2f}"
                                 f"（{st.CLONE_PRICE_DATE}）" if vid else "没有（要用自己的声音，先在 zhiyan-voiceover 里克隆）"))
    print("结论：" + ("可以做视频。" if ok else "先按上面的 ✗ 处理。"))
    return 0 if ok else 1


# ---------------------------------------------------------------- voices

def cmd_voices(a) -> int:
    pack = zm.resolve_pack(a.pack) if a.pack else None
    ws = try_workspace(a.workspace, pack)
    if not a.sample:
        print("候选音色（先试听再选；每分钟配音价格按每分钟约 250 字算）：")
        for i, (m, v) in enumerate(st.SHORTLIST, 1):
            print(f"  {i}. {st.describe(m, v)}  —— --voice {m}:{v}  每分钟约 ¥{st.per_minute(m):.2f}")
        vid = my_voice(ws)
        if vid:
            print(f"  ★ {st.describe(st.CLONE_TTS, vid)}  —— --voice 我的声音  每分钟约 ¥{st.per_minute(st.CLONE_TTS):.2f}")
        else:
            print(f"  ★ 我的声音：还没有。想用本人的声音配，先在 zhiyan-voiceover 技能里克隆（¥1/个，只能克隆本人）")
        if a.all:
            print("全部音色：")
            for m, (name, _, lim, vs) in st.VOICE_MODELS.items():
                print(f"  {name}（{m}，每分钟约 ¥{st.per_minute(m):.2f}，一段最多 {lim} 字）："
                      + "、".join(f"{v}（{n}）" for v, n in vs))
        else:
            print("还有英文音色：加 --all 列出全部。")
        print("试听：voices --sample [--voice 模型:音色 ...]，不写 --voice 就试听上面 6 个，合计约 "
              f"¥{sum(st.cost(m, len(st.SAMPLE_TEXT)) for m, _ in st.SHORTLIST):.2f}"
              + ("；--voice 我的声音 试听克隆音色。" if vid else "。"))
        return 0
    picks = [resolve_spec(v, ws) for v in a.voice] if a.voice else [(m, v, v) for m, v in st.SHORTLIST]
    text = (a.text or st.SAMPLE_TEXT).strip()
    if pack:
        folder = ss.video_dir(pack) / SAMPLE_DIR
        led = ledger(pack)
    else:
        folder = Path.cwd() / SAMPLE_DIR
        led = sp.Ledger(folder, SKILL)
    folder.mkdir(parents=True, exist_ok=True)
    todo, have = [], []
    for m, v, real in picks:
        name = st.MY_VOICE if m == st.CLONE_TTS else f"{zm.safe_name(st.VOICE_MODELS[m][0], 12)}-{v}"
        f = folder / f"{name}.wav"
        fp = sp.fingerprint(m, v, text)
        (have if f.exists() and led.last(fp) else todo).append((m, v, real, f, fp))
    for m, v, real, f, _ in have:
        print(f"  已有：{f}（{st.describe(m, real)}）")
    if not todo:
        print("要试听的都已经有了，没有调用、没有扣费。")
        return 0
    hi = sum(st.cost(m, len(text)) for m, *_ in todo)
    print(f"试听句子：{text}（{len(text)} 字）")
    print(f"报价：{len(todo)} 个音色，合计约 {sp.money(hi) if hi >= 0.01 else '不到 ¥0.01'}（{st.PRICE_DATE} 价格，以实际扣费为准）")
    key = need_key()
    info = sp.account(sp.BASE_URL, key)
    if not a.confirm:
        show_balance(info)
        print("还没有生成，也没有扣费。请把报价告诉本人；本人同意后，原命令加 --confirm 运行。")
        return 0
    ff = sr.ffmpeg_exe()
    made = 0
    for m, v, real, f, fp in todo:
        c = st.cost(m, len(text))
        try:
            data = st.synth(m, real, text, key)
            sec = st.to_wav(ff, data, f)
        except sp.SpendError as e:
            led.add(STEP_SAMPLE, m, 1, c, e.status, "", fp, f"{v}：{e}")
            print(f"  ✗ {st.describe(m, real)}：{e}")
            continue
        led.add(STEP_SAMPLE, m, 1, c, sp.OK, os.path.relpath(f, led.path.parent), fp, v)
        made += 1
        print(f"  ✓ {f}（{sec:.1f} 秒，{st.describe(m, real)}）")
    report_spent(key, info, led, made > 0)
    print("请本人逐个打开听，选一个告诉你；之后 tts 用 --voice 模型:音色（本人的克隆音色用 --voice 我的声音）。")
    return 0 if made else 1


# ---------------------------------------------------------------- 设置（音色、背景音乐）

SETTINGS = "settings.json"


def rel_or_abs(p: Path, pack: Path) -> str:
    p = p.resolve()
    return p.relative_to(pack.resolve()).as_posix() if p.is_relative_to(pack.resolve()) else str(p)


def load_settings(pack: Path) -> dict:
    f = pack / ss.VIDEO_DIR / SETTINGS
    try:
        return json.loads(f.read_text(encoding="utf-8")) if f.exists() else {}
    except ValueError:
        return {}


def save_settings(pack: Path, **kw) -> None:
    s = load_settings(pack)
    s.update({k: v for k, v in kw.items() if v is not None})
    (ss.video_dir(pack) / SETTINGS).write_text(json.dumps(s, ensure_ascii=False, indent=2), encoding="utf-8")


def try_workspace(given: str | None, pack: Path | None = None) -> Path | None:
    if given or pack is not None:
        return workspace(pack, given)
    try:
        return zm.find_workspace()
    except zm.UserError:
        return None


def my_voice(ws: Path | None) -> str | None:
    """IP档案/voice.md 里本人的克隆音色编号（zhiyan-voiceover 克隆时写进去的）。"""
    p = zm.profile_dir(ws) / "voice.md" if ws else None
    if not (p and p.exists()):
        return None
    return st.my_voice_id(zm.strip_comments(p.read_text(encoding="utf-8")))


def need_my_voice(ws: Path | None) -> str:
    vid = my_voice(ws)
    if not vid:
        where = zm.profile_dir(ws) / "voice.md" if ws else "IP档案/voice.md"
        raise zm.UserError(f"还没有本人的克隆音色（{where} 里没有编号）。克隆在 zhiyan-voiceover 技能里做："
                           f"录一段开头念授权声明的录音，创建一次 ¥1；或者先用系统音色 --voice 模型:音色")
    return vid


def resolve_spec(spec: str, ws: Path | None) -> tuple[str, str, str]:
    """→ (模型, 记账和缓存用的音色名, 真正发给平台的音色)。克隆音色的编号只在调用时从 voice.md 读，不落到别处。"""
    spec = spec.strip()
    if st.VOICE_ID.fullmatch(spec):
        raise zm.UserError("不要在命令里写克隆音色的编号（它是使用凭证）。用 --voice 我的声音，编号会从 IP档案/voice.md 读")
    if st.is_mine(spec):
        vid = need_my_voice(ws)
        return st.CLONE_TTS, st.clone_tag(vid), vid
    try:
        m, v = st.resolve(spec)
    except ValueError as e:
        raise zm.UserError(str(e)) from None
    return m, v, v


def pick_voice(pack: Path, ws: Path | None, given: str | None) -> tuple[str, str, str]:
    if given:
        return resolve_spec(given, ws)
    s = load_settings(pack)
    if s.get("model") == st.CLONE_TTS:
        vid = my_voice(ws)
        if not vid:
            raise zm.UserError("上次用的是本人的克隆音色，但 IP档案/voice.md 里已经没有编号（删除了？）。"
                               "换系统音色用 --voice 模型:音色；要继续用自己的声音，先在 zhiyan-voiceover 里重新克隆")
        return st.CLONE_TTS, st.clone_tag(vid), vid
    if s.get("model") and s.get("voice"):
        try:
            st.check_model(s["model"])
        except ValueError as e:
            raise zm.UserError(f"上次用的音色不能再用了。{e}") from None
        return s["model"], s["voice"], s["voice"]
    raise zm.UserError("还没选音色。先运行 voices 列出候选、voices --sample 试听，本人选定后用 --voice 模型:音色"
                       "（用本人的克隆音色：--voice 我的声音）。刚报过价的：报价时的 --voice 也要带上，"
                       "即原命令加 --confirm（音色在 --confirm 配音后才记住）")


# ---------------------------------------------------------------- 分段

def segments(sc: dict, model: str, voice: str) -> list[dict]:
    """一个画面里连着念的几段：念的字、字幕、按字数分配时间的权重、缓存键。"""
    out = []
    for g in ss.utterances(sc["lines"]):
        pairs = [ss.split_say(sc["lines"][i]) for i in g]
        say = ss.join_say([p[1] for p in pairs])
        out.append({"key": sp.fingerprint(model, voice, say), "say": say, "shows": [p[0] for p in pairs],
                    "weights": [ss.weight(p[1]) for p in pairs]})
    return out


def tts_path(pack: Path, key: str) -> Path:
    return pack / ss.VIDEO_DIR / TTS_DIR / f"{key}.wav"


# ---------------------------------------------------------------- plan / check

def cmd_plan(a) -> int:
    pack = zm.resolve_pack(a.pack)
    ws = workspace(pack, a.workspace)
    vd = ss.video_dir(pack)
    f = vd / ss.STORY
    if f.exists() and not a.force:
        print(f"分镜稿已经有了：{f}（不覆盖；要按口播稿重新生成加 --force）")
        return cmd_check(a)
    script = Path(a.script).expanduser() if a.script else pack / ss.SCRIPT
    title, lines = ss.read_script(script)
    if a.text_only:
        images = []
    else:
        images = ss.find_images(pack, a.images)
    f.write_text(ss.build(title, lines, images, pack), encoding="utf-8")
    print(f"✓ 分镜稿：{f}")
    print(f"  口播稿 {script.name}：{len(lines)} 句，约 {sum(ss.weight(x) for x in lines)} 字，"
          f"念出来约 {sum(ss.weight(x) for x in lines) / st.CPM * 60:.0f} 秒")
    if images:
        print(f"  画面：{len(images)} 张图（{images[0].name} 起），句子先按字数平均分到各张图上，只是初稿")
        if (pack / "images" / "cards.md").exists() and not a.images:
            print("  · images/cards.md 是卡片上的文字：xhs-01 是封面，xhs-02 起依次是各张「## 卡片」"
                  "（内容多的卡片会续到下一页）。请对照它把句子挪到讲同一件事的图下面，画面顺序也可以调")
    else:
        print("  画面：没有图，纯色底 + 大字幕" + ("" if a.text_only else "（images/ 里没有 xhs-NN.png；有图的话用 --images 指定）"))
    _, scenes = ss.load(pack)
    for sc in scenes:
        first = ss.split_say(sc["lines"][0])[0][:16] if sc["lines"] else "（无句子，停 2.5 秒）"
        print(f"  画面 {sc['no']}：{Path(sc['image']).name if sc['image'] else '纯色底'}，{len(sc['lines'])} 句，从「{first}」开始")
    bad = ss.show_items(ss.check(pack, scenes, ws))
    print("请打开分镜稿和对应的图核对：每张图下面的句子是不是在讲这张图；不对就把句子剪切到对应的画面下面。")
    print("念不顺的词（单位、英文缩写、符号）写成「显示的字 => 念法」。")
    return 1 if bad else 0


def cmd_check(a) -> int:
    pack = zm.resolve_pack(a.pack)
    ws = workspace(pack, a.workspace)
    _, scenes = ss.load(pack)
    s = load_settings(pack)
    lim = st.max_chars(s["model"]) if s.get("model") in (*st.VOICE_MODELS, st.CLONE_TTS) else None
    items = ss.check(pack, scenes, ws, lim)
    bad = ss.show_items(items)
    n = sum(len(sc["lines"]) for sc in scenes)
    print(f"分镜：{len(scenes)} 个画面、{n} 句。" + ("有 ✗，改完再配音。" if bad else "可以配音。"))
    return 1 if bad else 0


# ---------------------------------------------------------------- tts

def cmd_tts(a) -> int:
    from concurrent.futures import ThreadPoolExecutor
    pack = zm.resolve_pack(a.pack)
    ws = workspace(pack, a.workspace)
    model, voice, real = pick_voice(pack, ws, a.voice)
    title, scenes = ss.load(pack)
    items = ss.check(pack, scenes, ws, st.max_chars(model))
    if any(i[0] == "✗" for i in items):
        ss.show_items(items)
        print("分镜稿有 ✗，改完再配音（没有调用、没有扣费）。")
        return 1
    led = ledger(pack)
    segs = [g for sc in scenes for g in segments(sc, model, voice)]
    uniq = list({g["key"]: g for g in segs}.values())
    todo = [g for g in uniq if not tts_path(pack, g["key"]).exists()]
    chars = sum(len(g["say"]) for g in todo)
    print(f"音色：{st.describe(model, real)}（{model}）")
    old = load_settings(pack)
    if old.get("voice") and (old.get("model"), old.get("voice")) != (model, voice):
        if old.get("model") == model == st.CLONE_TTS:
            print("  · 克隆音色换过了（voice.md 里是新编号），所有句子要按新的声音重配")
        else:
            print(f"  · 换了音色（之前是 {st.describe(old['model'], old['voice'])}），所有句子要按新音色重配")
    print(f"分镜：{len(scenes)} 个画面，{len(uniq)} 段配音；已有 {len(uniq) - len(todo)} 段，要配 {len(todo)} 段")
    if not todo:
        save_settings(pack, model=model, voice=voice)
        print("配音都有了，没有调用、没有扣费。下一步 render。")
        return 0
    for g in todo:
        last = led.last(g["key"])
        if last and last["状态"] == sp.TIMEOUT and not a.retry:
            print(f"✗ 「{g['say'][:16]}」上次{last['状态']}（{last['时间']}）。可能已经扣费，不会自动重来。")
            print("请本人到 Hopkit 控制台「使用日志」看看；确认要重配，原命令加 --retry。")
            return 3
    hi = st.cost(model, chars)
    print(f"报价：{chars} 字 × ¥{st.unit(model):.5f}/字 = {sp.money(hi) if hi >= 0.01 else '不到 ¥0.01'}"
          f"（{st.CLONE_PRICE_DATE if model == st.CLONE_TTS else st.PRICE_DATE} 价格，以实际扣费为准）")
    key = need_key()
    info = sp.account(sp.BASE_URL, key)
    if not a.confirm:
        show_balance(info)
        print("还没有配音，也没有扣费。请把音色和报价告诉本人；本人同意后，原命令加 --confirm 运行。")
        return 0
    if not sp.check(hi, True, info):
        return 0
    save_settings(pack, model=model, voice=voice)
    (pack / ss.VIDEO_DIR / TTS_DIR).mkdir(parents=True, exist_ok=True)
    ff = sr.ffmpeg_exe()

    def one(g):
        try:
            data = st.synth(model, real, g["say"], key)
            return g, st.to_wav(ff, data, tts_path(pack, g["key"])), None
        except sp.SpendError as e:
            return g, 0.0, e

    made, fails, timeouts = 0, 0, 0
    # 克隆音色上游限流更紧（并发 4 句会被限流），2 句一起配
    with ThreadPoolExecutor(max_workers=2 if model == st.CLONE_TTS else 4) as ex:
        for g, sec, err in ex.map(one, todo):
            c = st.cost(model, len(g["say"]))
            if err:
                led.add(STEP_TTS, model, 1, c, err.status, "", g["key"], f"{voice}：{g['say'][:30]}｜{err}")
                print(f"  ✗ 「{g['say'][:16]}」{err.status}：{err}")
                fails += 1
                timeouts += err.status == sp.TIMEOUT
                continue
            rel = os.path.relpath(tts_path(pack, g["key"]), pack)
            led.add(STEP_TTS, model, 1, c, sp.OK, rel, g["key"], f"{voice}：{g['say'][:30]}")
            made += 1
            print(f"  ✓ {sec:4.1f} 秒  {g['say'][:24]}", flush=True)
    report_spent(key, info, led, made > 0)
    if fails:
        print(f"有 {fails} 段没配好。" + ("超时的可能已经扣费，请本人看使用日志后决定是否 --retry。" if timeouts
                                      else "原命令再跑一次只补没配好的。"))
        return 1
    print("配音完成。下一步 render 合成视频（本机，不花钱）。")
    return 0


# ---------------------------------------------------------------- render

def find_bgm(pack: Path, given: str | None) -> tuple[Path | None, str]:
    s = load_settings(pack)
    if given:
        if given in ("无", "none", "no"):
            return None, "不加背景音乐"
        p = Path(given).expanduser()
        if not p.is_absolute() and (pack / given).exists():
            p = pack / given
        if not p.is_file():
            raise zm.UserError(f"找不到背景音乐：{given}")
        if p.suffix.lower() not in AUDIO_EXT:
            raise zm.UserError(f"{p.name} 不是常见音频格式（mp3、wav、m4a、aac、flac、ogg）")
        return p, f"本人提供的 {p.name}"
    if s.get("bgm") and (pack / s["bgm"]).exists():
        return pack / s["bgm"], f"{s['bgm']}"
    return None, "不加背景音乐（要加：--bgm 自己的音乐文件，或用 bgm 生成）"


def find_hook(pack: Path, given: str | None) -> Path | None:
    if given in ("无", "none", "no"):
        return None
    if given:
        p = Path(given).expanduser()
        if not p.is_absolute() and (pack / given).exists():
            p = pack / given
        if not p.is_file() or p.suffix.lower() not in VIDEO_EXT:
            raise zm.UserError(f"开场画面要是视频文件：{given}")
        return p
    s = load_settings(pack)
    return pack / s["hook"] if s.get("hook") and (pack / s["hook"]).exists() else None


def cmd_render(a) -> int:
    pack = zm.resolve_pack(a.pack)
    ws = workspace(pack, a.workspace)
    title, scenes = ss.load(pack)
    s = load_settings(pack)
    if not (s.get("model") and s.get("voice")):
        raise zm.UserError("还没有配音：先 voices 选音色，再 tts --voice … --confirm")
    model, voice = s["model"], s["voice"]
    items = ss.check(pack, scenes, ws, st.max_chars(model))
    if any(i[0] == "✗" for i in items):
        ss.show_items(items)
        print("分镜稿有 ✗，改完再合成。")
        return 1
    durs, wavs, missing = {}, {}, []
    for sc in scenes:
        sc["path"] = ss.image_path(pack, sc["image"])
        sc["region"] = ss.image_region(sc["image"])
        for g in segments(sc, model, voice):
            p = tts_path(pack, g["key"])
            if p.exists():
                durs[g["key"]], wavs[g["key"]] = st.wav_seconds(p), p
            else:
                missing.append(g["say"][:16])
    if missing:
        print(f"有 {len(missing)} 段还没配音（分镜改过、或换了音色）：" + "；".join(missing[:4]))
        print("先运行 tts（只配改动的几段，会先报价），再 render。")
        return 1
    ratios = ["9:16", "3:4"] if a.ratio == "both" else [a.ratio]
    for r in ratios:
        if r not in sr.CANVAS:
            raise zm.UserError("--ratio 只能是 9:16、3:4 或 both")
    bgm, bgm_note = find_bgm(pack, a.bgm)
    hook = find_hook(pack, a.hook)
    tl, total = sr.timeline(scenes, durs, lambda sc: segments(sc, model, voice))
    if hook:
        first = tl[0]["end"]
        hsec = sr.media_seconds(sr.ffmpeg_exe(), hook)
        if hsec + 0.5 < first:
            print(f"  · 开场画面 {hsec:.1f} 秒，第一个画面 {first:.1f} 秒：开场画面会循环播放")
    cues = [(b, e, ss.wrap(t)) for sc in tl for u in sc["utts"] for t, b, e in u["lines"]]
    labels = []
    if hook and s.get("hook_ai_label", True):
        labels.append((0.0, tl[0]["end"], "AI 生成画面"))
    vd = ss.video_dir(pack)
    (vd / "字幕.srt").write_text(sr.srt_text(cues), encoding="utf-8")
    narr = vd / "配音.wav"
    sr.narration(tl, wavs, total, narr)
    color = theme_color(ws)
    no_img = all(sc["image"] is None for sc in tl)
    print(f"合成：{title}，{len(tl)} 个画面，{len(cues)} 条字幕，约 {total:.0f} 秒；配音 {st.describe(model, voice)}")
    print(f"  背景音乐：{bgm_note}" + (f"；开场画面：{hook.name}" if hook else ""))
    outs = []
    for r in ratios:
        lay = sr.layout(r)
        ass = sr.ass_text(lay, cues, no_img, labels)
        out = vd / f"{zm.safe_name(title, 20)}-{RATIO_NAME[r]}.mp4"
        print(f"  出 {r}（{lay['W']}×{lay['H']}）… 一分钟的视频本机大约要半分钟到两分钟", flush=True)
        try:
            sr.render(tl, total, r, narr, ass, out, bg_color=color, motion=not a.no_motion and not no_img,
                      bgm=bgm, hook=hook)
        except sr.RenderError as e:
            print(f"✗ {e}")
            return 1
        sr.poster(out, min(1.5, total / 2) if not hook else tl[0]["end"] + 0.6, out.with_suffix(".jpg"))
        outs.append(out)
        print(f"  ✓ {out}（{out.stat().st_size / 1e6:.1f} MB）")
    save_settings(pack, rendered=[os.path.relpath(o, pack) for o in outs],
                  rendered_bgm=rel_or_abs(bgm, pack) if bgm else "",
                  rendered_hook=rel_or_abs(hook, pack) if hook else "",
                  rendered_at=dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    print(f"  字幕文件：{vd / '字幕.srt'}（平台要单独上传字幕时用）")
    print("合成在本机完成，没有扣费。请本人打开视频完整看一遍：字幕和声音对不对得上、哪张图停太久或太短。")
    print("要调：改 storyboard.md（把句子挪到别的画面），再 tts（只配改过的句子）和 render。")
    return 0


# ---------------------------------------------------------------- 异步任务（背景音乐、开场画面）

def task_rows(led: sp.Ledger, step: str, fp: str | None = None) -> list[dict]:
    return [r for r in led.rows() if r.get("技能") == SKILL and r.get("步骤") == step
            and (fp is None or r.get("指纹") == fp)]


def pending(led: sp.Ledger, step: str) -> list[dict]:
    rows = task_rows(led, step)
    done = {parse_note(r.get("说明", "")).get("task") for r in rows if r.get("状态") != zv.SUBMITTED}
    return [{**r, "_note": parse_note(r["说明"])} for r in rows
            if r.get("状态") == zv.SUBMITTED and parse_note(r.get("说明", "")).get("task") not in done]


def gate(led: sp.Ledger, step: str, fp: str, retry: bool, what: str) -> int | None:
    """同样的任务已有结果 / 在跑 / 上次超时：返回退出码；可以提交返回 None。"""
    rows = task_rows(led, step, fp)
    if any(p.get("指纹") == fp for p in pending(led, step)):
        print(f"同样的{what}已经提交过、还在生成：运行 resume 接着等，不重新提交、不再扣费。")
        return 0
    ok = [r for r in rows if r.get("状态") == sp.OK]
    if ok and not retry:
        print(f"同样的{what}已经有了：{ok[-1].get('文件')}（没有调用、没有扣费）。想再抽一次，本人确认后加 --retry。")
        return 0
    if rows and rows[-1].get("状态") == sp.TIMEOUT and not retry:
        print(f"✗ 上次提交{rows[-1]['状态']}（{rows[-1]['时间']}）。可能已经扣费，不会自动重来。")
        print("请本人到 Hopkit 控制台「使用日志」看看；确认要重新生成，原命令加 --retry。")
        return 3
    return None


def cmd_bgm(a) -> int:
    pack = zm.resolve_pack(a.pack)
    led = ledger(pack)
    if a.use:
        p = Path(a.use).expanduser()
        p = p if p.is_absolute() else (pack / a.use if (pack / a.use).exists() else p.resolve())
        if not p.is_file() or p.suffix.lower() not in AUDIO_EXT:
            raise zm.UserError(f"找不到音乐文件：{a.use}")
        save_settings(pack, bgm=rel_or_abs(p, pack))
        print(f"✓ 之后 render 默认用这首背景音乐：{p}")
        return 0
    prompt = (a.prompt or DEFAULT_BGM).strip()
    fp = sp.fingerprint(sm.MODEL, prompt)
    code = gate(led, STEP_BGM, fp, a.retry, "背景音乐")
    if code is not None:
        return code
    print(f"背景音乐描述：{prompt}")
    print(f"报价：一次出 {sm.CLIPS} 首纯音乐 × ¥{sm.PRICE_PER_CLIP:.2f} = ¥{sm.PRICE:.2f}（{sm.PRICE_DATE} 价格，以实际扣费为准），"
          "大约 1–3 分钟")
    print("  · 本人有自己的音乐可以不花这笔钱：render --bgm 音乐文件（注意版权，用自己有权使用的）")
    key = need_key()
    info = sp.account(sp.BASE_URL, key)
    if not a.confirm:
        show_balance(info)
        print("还没有生成，也没有扣费。请把报价告诉本人；本人同意后，原命令加 --confirm 运行。")
        return 0
    if not sp.check(sm.PRICE, True, info):
        return 0
    print("提交…", flush=True)
    try:
        tid = sm.submit(prompt, key)
    except sp.SpendError as e:
        led.add(STEP_BGM, sm.MODEL, 1, sm.PRICE, e.status, "", fp, str(e)[:200])
        print(f"✗ 提交{e.status}：{e}")
        return 1
    led.add(STEP_BGM, sm.MODEL, 1, sm.PRICE, zv.SUBMITTED, "", fp,
            json.dumps({"task": tid, "prompt": prompt}, ensure_ascii=False))
    print(f"  已提交，任务 {tid}（已记账；中途断了运行 resume 接着等，不会重新扣费）")
    return finish_bgm(pack, led, pending(led, STEP_BGM)[-1], key, info)


def finish_bgm(pack: Path, led: sp.Ledger, row: dict, key: str, info: dict | None) -> int:
    tid = row["_note"]["task"]
    print(f"等待生成（每 10 秒查一次，最多等 {WAIT_BGM // 60} 分钟）…", flush=True)
    try:
        t = sm.wait(tid, key, WAIT_BGM)
    except sp.SpendError as e:
        print(f"✗ {e}")
        return 1
    if any(parse_note(r.get("说明", "")).get("task") == tid and r.get("状态") != zv.SUBMITTED
           for r in task_rows(led, STEP_BGM)):
        print("这个任务已经有结果了（别的窗口记过），见 costs.csv。")
        return 0
    if t.get("status") == "FAILURE":
        led.add(STEP_BGM, sm.MODEL, 1, float(row.get("单价") or 0), sp.FAILED, "", row["指纹"],
                json.dumps({"task": tid, "reason": str(t.get("fail_reason"))[:200]}, ensure_ascii=False))
        print(f"✗ 生成失败：{t.get('fail_reason') or '没有给出原因'}。失败的一般会退回预扣费用，请到使用日志核对。")
        return 1
    clips = sm.clips_of(t)
    if not clips:
        print("还没生成完。任务已记账，过一两分钟运行 resume 接着等，不会重新扣费。")
        return 2
    vd = ss.video_dir(pack)
    files = []
    print("生成好了，下载中（音乐文件有时下得慢，几分钟都正常，别关窗口）…", flush=True)
    for i, c in enumerate(clips, 1):
        f = zm.unique(vd / f"背景音乐-{dt.datetime.now():%m%d}-{i}.mp3")
        try:
            zv.download(c["audio_url"], f)
        except OSError as e:
            print(f"✗ 第 {i} 首{e}。运行 resume 再下载（不扣费）")
            continue
        files.append(f)
        print(f"  ✓ {f}（{c.get('title') or ''}）")
    if len(files) < len(clips):  # 记了成功就续不了，没下全的这次不算
        for f in files:
            f.unlink(missing_ok=True)
        return 1
    rel = ";".join(os.path.relpath(f, pack) for f in files)
    led.add(STEP_BGM, sm.MODEL, 1, float(row.get("单价") or 0), sp.OK, rel, row["指纹"],
            json.dumps({"task": tid}, ensure_ascii=False))
    save_settings(pack, bgm=os.path.relpath(files[0], pack))
    if info is not None:
        report_spent(key, info, led, True)
    print(f"请本人两首都听一下；默认用第 1 首。想换第 2 首：bgm --use \"{files[-1]}\"。")
    print("AI 生成的音乐，发布时按平台要求勾选「AI 生成内容」。")
    return 0


def cmd_hook(a) -> int:
    pack = zm.resolve_pack(a.pack)
    led = ledger(pack)
    src = a.image or ""
    if not src:
        c = pack / "images" / "cover-1x1.png"
        raise zm.UserError("要给 --image：开场画面从哪张图动起来。建议用一张没有字的图（照片、AI 背景图）；"
                           f"卡片和封面上的字会被 AI 画花。" + (f"（{c.name} 有字，不建议）" if c.exists() else ""))
    try:
        uri, info_img = zv.prepare_image(src)
    except zv.ImageError as e:
        raise zm.UserError(str(e)) from None
    ratio = a.ratio if a.ratio in ("9:16", "3:4") else "9:16"
    prompt = (a.prompt or DEFAULT_HOOK).strip()
    fp = sp.fingerprint(zv.MODEL, prompt, zv.image_id(src), str(a.duration), "768P", ratio)
    code = gate(led, STEP_HOOK, fp, a.retry, "开场画面")
    if code is not None:
        return code
    if not zv.MIN_SECONDS <= a.duration <= 6:
        raise zm.UserError("开场画面 4–6 秒就够了")
    hi = zv.price(a.duration, "768P", 1)
    print(f"开场画面：用 {Path(src).name} 做首帧，{a.duration} 秒，768P，{ratio}；描述：{prompt}")
    print(f"报价：{zv.price_text(a.duration, '768P', 1)}（{zv.PRICE_DATE} 价格，以实际扣费为准），大约 1 分钟")
    print("  · 可选项：不做开场画面，视频照样能出")
    key = need_key()
    info = sp.account(sp.BASE_URL, key)
    if not a.confirm:
        show_balance(info)
        print("还没有生成，也没有扣费。请把报价告诉本人；本人同意后，原命令加 --confirm 运行。")
        return 0
    if not sp.check(hi, True, info):
        return 0
    payload = {"model": zv.MODEL, "prompt": prompt, "duration": a.duration, "images": [uri],
               "metadata": {"resolution": "768P", "ratio": ratio}}
    print("提交…", flush=True)
    try:
        tid = zv.submit(payload, key)
    except sp.SpendError as e:
        led.add(STEP_HOOK, zv.MODEL, 1, hi, e.status, "", fp, str(e)[:200])
        print(f"✗ 提交{e.status}：{e}")
        return 1
    led.add(STEP_HOOK, zv.MODEL, 1, hi, zv.SUBMITTED, "", fp,
            json.dumps({"task": tid, "prompt": prompt, "image": info_img["src"]}, ensure_ascii=False))
    print(f"  已提交，任务 {tid}（已记账；中途断了运行 resume 接着等，不会重新扣费）")
    return finish_hook(pack, led, pending(led, STEP_HOOK)[-1], key, info)


def finish_hook(pack: Path, led: sp.Ledger, row: dict, key: str, info: dict | None) -> int:
    tid = row["_note"]["task"]
    print(f"等待生成（通常 30–90 秒，最多等 {WAIT_HOOK // 60} 分钟）…", flush=True)
    try:
        t = zv.wait(tid, key, WAIT_HOOK)
    except sp.SpendError as e:
        print(f"✗ {e}")
        return 1
    if any(parse_note(r.get("说明", "")).get("task") == tid and r.get("状态") != zv.SUBMITTED
           for r in task_rows(led, STEP_HOOK)):
        print("这个任务已经有结果了（别的窗口记过），见 costs.csv。")
        return 0
    st_ = t.get("status")
    if st_ == "FAILURE":
        led.add(STEP_HOOK, zv.MODEL, 1, float(row.get("单价") or 0), sp.FAILED, "", row["指纹"],
                json.dumps({"task": tid, "reason": str(t.get("fail_reason"))[:200]}, ensure_ascii=False))
        print(f"✗ 生成失败：{t.get('fail_reason') or '没有给出原因'}。失败的一般会退回预扣费用，请到使用日志核对。")
        return 1
    if st_ != "SUCCESS" or not t.get("result_url"):
        print("还没生成完。任务已记账，过一两分钟运行 resume 接着等，不会重新扣费。")
        return 2
    f = zm.unique(ss.video_dir(pack) / f"开场画面-{dt.datetime.now():%m%d}.mp4")
    try:
        zv.download(t["result_url"], f)
    except OSError as e:
        print(f"✗ {e}。运行 resume 再下载（不扣费），链接有时效，请尽快。")
        return 1
    led.add(STEP_HOOK, zv.MODEL, 1, float(row.get("单价") or 0), sp.OK, os.path.relpath(f, pack), row["指纹"],
            json.dumps({"task": tid}, ensure_ascii=False))
    save_settings(pack, hook=os.path.relpath(f, pack))
    print(f"  ✓ {f}")
    if info is not None:
        report_spent(key, info, led, True)
    print("请本人看一遍。之后 render 会用它替换第一个画面（左上角标「AI 生成画面」）；不想用加 --hook 无。")
    return 0


def cmd_resume(a) -> int:
    pack = zm.resolve_pack(a.pack)
    led = ledger(pack)
    todo = [(STEP_BGM, r) for r in pending(led, STEP_BGM)] + [(STEP_HOOK, r) for r in pending(led, STEP_HOOK)]
    if not todo:
        print("没有还在生成的任务。")
        return 0
    key = need_key()
    code = 0
    for step, r in todo:
        print(f"{step}任务 {r['_note']['task']}（{r['时间']} 提交）")
        code = max(code, (finish_bgm if step == STEP_BGM else finish_hook)(pack, led, r, key, None))
    return code


# ---------------------------------------------------------------- status / checklist

def ai_parts(pack: Path) -> list[str]:
    s = load_settings(pack)
    led = ledger(pack)
    made = {f for r in led.rows() if r.get("状态") == sp.OK for f in (r.get("文件") or "").split(";") if f}
    out = []
    if s.get("model") == st.CLONE_TTS:
        out.append("配音是用本人声音克隆的 AI 合成声音（不是现场录音）")
    elif s.get("voice"):
        out.append("配音是 AI 合成的声音")
    bgm = s.get("rendered_bgm") if "rendered" in s else s.get("bgm")
    hook = s.get("rendered_hook") if "rendered" in s else s.get("hook")
    if bgm and bgm in made:
        out.append("背景音乐是 AI 生成的")
    if hook and hook in made:
        out.append("开场画面是 AI 生成的")
    return out


def cmd_status(a) -> int:
    pack = zm.resolve_pack(a.pack)
    vd = pack / ss.VIDEO_DIR
    s = load_settings(pack)
    print(f"内容包：{pack}")
    if not (vd / ss.STORY).exists():
        print("  ✗ 分镜稿：还没有 → plan")
        return 0
    title, scenes = ss.load(pack)
    print(f"  ✓ 分镜稿：{len(scenes)} 个画面、{sum(len(sc['lines']) for sc in scenes)} 句（{title}）")
    if s.get("model") and s.get("voice"):
        segs = [g for sc in scenes for g in segments(sc, s["model"], s["voice"])]
        have = sum(tts_path(pack, g["key"]).exists() for g in segs)
        mark = "✓" if have == len(segs) else "·"
        print(f"  {mark} 配音：{st.describe(s['model'], s['voice'])}，{have}/{len(segs)} 段"
              + ("" if have == len(segs) else " → tts"))
    else:
        print("  · 配音：还没选音色 → voices / voices --sample")
    print(f"  · 背景音乐：{s['bgm'] if s.get('bgm') else '没有（可选）'}")
    print(f"  · 开场画面：{s['hook'] if s.get('hook') else '没有（可选）'}")
    led = ledger(pack)
    for step in (STEP_BGM, STEP_HOOK):
        for r in pending(led, step):
            print(f"  · {step}任务 {r['_note']['task']} 还在生成（{r['时间']} 提交）→ resume")
    for f in s.get("rendered") or []:
        p = pack / f
        print(f"  {'✓' if p.exists() else '✗'} 视频：{p}" + ("" if p.exists() else "（已被删除或移动）"))
    if not s.get("rendered"):
        print("  · 视频：还没合成 → render")
    rows = [r for r in led.rows() if r.get("技能") == SKILL]
    if rows:
        def amt(r):
            try:
                return float(r.get("金额") or 0)
            except ValueError:
                return 0.0
        ok = sum(amt(r) for r in rows if r.get("状态") == sp.OK)
        print(f"  这个技能在本内容包记账 {sp.money(ok)}（{len(rows)} 条，明细 {led.path}）")
    return 0


def xhs_tags(pack: Path) -> list[str]:
    f = pack / "platforms" / "xhs.md"
    if not f.exists():
        return []
    tags = re.findall(r"#([^\s#]{1,20})", zm.strip_comments(f.read_text(encoding="utf-8")))
    return list(dict.fromkeys(t for t in tags if not t.startswith("#")))[:8]


def cmd_checklist(a) -> int:
    pack = zm.resolve_pack(a.pack)
    s = load_settings(pack)
    outs = [pack / f for f in s.get("rendered") or [] if (pack / f).exists()]
    if not outs:
        raise zm.UserError("还没有合成好的视频，先 render")
    title, scenes = ss.load(pack)
    lines = [ss.split_say(x)[0] for sc in scenes for x in sc["lines"]]
    intro = "".join(lines[:2])
    tags = xhs_tags(pack)
    ai = ai_parts(pack)
    by = {("9x16" if "9x16" in o.name else "3x4"): o for o in outs}
    v916, v34 = by.get("9x16"), by.get("3x4")
    rel = lambda p: os.path.relpath(p, pack) if p else "（没有出这个比例，要的话 render --ratio …）"
    tall = "9:16" if v916 else "3:4（没有出 9:16，这两个平台建议 render 一版 9:16）"
    red = "9:16（首页 3:4 也可以）" if v916 and v34 else ("9:16" if v916 else "3:4")
    xhs_note = "标题 20 字内；正文可直接用 platforms/xhs.md" if (pack / "platforms" / "xhs.md").exists() else "标题 20 字内"
    md = [f"# 发布说明：{title}", "",
          "视频是本机合成的，发不发、发哪里由本人决定；这里只是建议。", "",
          "## 文件", "",
          f"- 竖屏 9:16：{rel(v916)}",
          f"- 3:4：{rel(v34)}",
          f"- 字幕：{ss.VIDEO_DIR}/字幕.srt（视频里已经烧了字幕，平台要单独上传时才用）",
          "- 封面：同名 .jpg 是自动截的一帧" + ("，平台允许的话建议换成 images/cover.png（有标题，更醒目）"
                                              if (pack / "images" / "cover.png").exists() else "，平台允许的话换成一张有标题的图更醒目"), "",
          "## 各平台", "",
          "| 平台 | 用哪个文件 | 标题 | 说明 |", "|---|---|---|---|",
          f"| 视频号 | {tall} | {title} | 简介一两句，可挂公众号文章 |",
          f"| 抖音 | {tall} | {title} | 话题 3–5 个 |",
          f"| 小红书 | {red} | {title[:20]} | {xhs_note} |", "",
          "## 简介（可改）", "", intro, ""]
    if tags:
        md += ["## 话题", "", " ".join(f"#{t}" for t in tags), ""]
    md += ["## AI 生成内容声明", ""]
    if ai:
        md += [f"- 这个视频里：{'；'.join(ai)}。",
               "- 按平台要求，发布时勾选「内容由 AI 生成」或在简介里写明（各平台入口名称不同，在发布页的声明/标签里找）。", ""]
    else:
        md += ["- 没有用到 AI 生成的声音、音乐和画面。", ""]
    md += ["## 发之前", "",
           "- [ ] 完整看一遍：字幕和声音对得上，没有错字、念错的词",
           "- [ ] 数字和主稿一致（分镜核对过，但念法改过的地方再听一下）"]
    if s.get("rendered_bgm") and "背景音乐是 AI 生成的" not in ai:
        md.append("- [ ] 背景音乐有权使用（自己的音乐要确认版权）")
    md += ["- [ ] 封面、标题、话题按上面填好", ""]
    f = ss.video_dir(pack) / "发布说明.md"
    f.write_text("\n".join(md), encoding="utf-8")
    print(f"✓ 发布说明：{f}")
    if ai:
        print(f"  提醒：{'；'.join(ai)}，发布时要按平台要求标注 AI 生成。")
    return 0


# ---------------------------------------------------------------- 入口

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="slides_video.py", description="图文转视频：卡片 + 配音 + 字幕 + 背景音乐")
    sub = p.add_subparsers(dest="command", required=True)

    def with_pack(name: str, help_: str) -> argparse.ArgumentParser:
        q = sub.add_parser(name, help=help_)
        q.add_argument("pack", help="内容包文件夹（或它里面的任意文件）")
        q.add_argument("--workspace", help="自媒体工作区（默认按内容包位置找）")
        return q

    sub.add_parser("doctor", help="检查环境、密钥、余额")
    v = sub.add_parser("voices", help="列出候选音色；--sample 试听（收费）")
    v.add_argument("--all", action="store_true", help="列出全部音色")
    v.add_argument("--sample", action="store_true", help="给音色各配一句试听")
    v.add_argument("--voice", action="append", help="模型:音色，可写多次；「我的声音」是本人的克隆音色；不写就试听候选的 6 个")
    v.add_argument("--text", help="试听用的句子")
    v.add_argument("--pack", help="试听文件放进这个内容包的 video/配音试听/")
    v.add_argument("--workspace", help="自媒体工作区（找 IP档案/voice.md 里的克隆音色）")
    v.add_argument("--confirm", action="store_true")

    q = with_pack("plan", "写分镜稿 video/storyboard.md")
    q.add_argument("--script", help="口播稿（默认 platforms/talk-script.md）")
    q.add_argument("--images", nargs="+", help="图片或文件夹（默认 images/xhs-NN.png）")
    q.add_argument("--text-only", action="store_true", help="不用图，纯色底 + 大字幕")
    q.add_argument("--force", action="store_true", help="覆盖已有的分镜稿")
    with_pack("check", "核对分镜稿")
    q = with_pack("tts", "配音（收费）")
    q.add_argument("--voice", help="模型:音色，或「我的声音」（本人的克隆音色）；第一次必填，之后沿用")
    q.add_argument("--confirm", action="store_true")
    q.add_argument("--retry", action="store_true", help="上次超时的，本人确认后重配")
    q = with_pack("render", "合成视频（本机，不花钱）")
    q.add_argument("--ratio", default="9:16", help="9:16（默认）、3:4 或 both")
    q.add_argument("--bgm", help="背景音乐文件；写「无」不加")
    q.add_argument("--hook", help="开场画面视频文件；写「无」不用")
    q.add_argument("--no-motion", action="store_true", help="画面不做缓慢放大")
    q = with_pack("bgm", "AI 背景音乐（收费）或指定自己的音乐")
    q.add_argument("--prompt", help="想要什么样的音乐")
    q.add_argument("--use", help="用自己的音乐文件（不花钱）")
    q.add_argument("--confirm", action="store_true")
    q.add_argument("--retry", action="store_true")
    q = with_pack("hook", "AI 开场动态画面（收费）")
    q.add_argument("--image", help="首帧图片（建议没有字的图）")
    q.add_argument("--prompt", help="画面怎么动")
    q.add_argument("--duration", type=int, default=5, help="秒数 4–6，默认 5")
    q.add_argument("--ratio", default="9:16", help="9:16 或 3:4")
    q.add_argument("--confirm", action="store_true")
    q.add_argument("--retry", action="store_true")
    with_pack("resume", "接着等没完成的任务")
    with_pack("status", "做到哪一步、花了多少")
    with_pack("checklist", "写发布说明")
    return p


def lock_dir(a) -> Path | None:
    """要花钱、会改账本的命令（加了 --confirm）锁住所在文件夹；其他命令不锁。"""
    if not getattr(a, "confirm", False):
        return None
    if a.command == "voices":
        return ss.video_dir(zm.resolve_pack(a.pack)) if a.pack else Path.cwd()
    if getattr(a, "pack", None):
        return ss.video_dir(zm.resolve_pack(a.pack))
    return None


@contextmanager
def single_run(folder: Path | None):
    """同一个文件夹同时只跑一个收费命令：上一个还没结束时再跑会重复配音、重复扣费。
    用系统文件锁，进程退出（包括被中断）自动释放，不会留下死锁。"""
    if folder is None:
        yield
        return
    f = open(folder / ".slides-video.lock", "a+b")
    try:
        if os.name == "nt":
            import msvcrt
            f.seek(0)
            msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl
            fcntl.flock(f.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
    except OSError:
        f.close()
        raise zm.UserError("上一个收费命令（tts、试听、背景音乐或开场画面）还在运行（同一个内容包）。"
                           "等它结束、看完它的输出再决定要不要再跑；这次没有调用、没有扣费。") from None
    try:
        yield
    finally:
        f.close()


def main(argv: list[str] | None = None) -> int:
    setup_stdout()
    a = build_parser().parse_args(argv)
    fn = {"doctor": cmd_doctor, "voices": cmd_voices, "plan": cmd_plan, "check": cmd_check, "tts": cmd_tts,
          "render": cmd_render, "bgm": cmd_bgm, "hook": cmd_hook, "resume": cmd_resume, "status": cmd_status,
          "checklist": cmd_checklist}[a.command]
    try:
        with single_run(lock_dir(a)):
            return fn(a)
    except zm.UserError as e:
        print(f"错误：{e}", file=sys.stderr)
        return 1
    except KeyboardInterrupt:
        print("\n已中断。已提交的任务记在 costs.csv，运行 resume 接着等。", file=sys.stderr)
        return 130


if __name__ == "__main__":
    sys.exit(main())
