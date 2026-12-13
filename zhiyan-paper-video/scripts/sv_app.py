"""视频类技能共用的命令：试听、配音、背景音乐、开场画面、接着等、进度。调用方先设 SKILL。"""
from __future__ import annotations

import datetime as dt
import json
import os
import sys
from pathlib import Path

import sv_music as sm
import sv_render as sr
import sv_story as ss
import sv_tts as st
import zy_media as zm
import zy_spend as sp
import zy_video as zv

SKILL = ""
TTS_DIR = "tts"
SAMPLE_DIR = "配音试听"
SETTINGS = "settings.json"
STEP_TTS, STEP_SAMPLE, STEP_BGM, STEP_HOOK = "配音", "试听", "背景音乐", "开场画面"
VIDEO_EXT = {".mp4", ".mov", ".m4v", ".webm"}
AUDIO_EXT = {".mp3", ".wav", ".m4a", ".aac", ".flac", ".ogg"}
WAIT_HOOK, WAIT_BGM = 240, 300
DEFAULT_BGM = "轻快温暖的纯音乐，适合知识分享类短视频做背景，节奏平稳不抢戏，没有人声"
DEFAULT_HOOK = "镜头缓慢推近，光影轻轻流动，画面安静有质感，不要出现任何文字"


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
    print(f"这个文件夹累计记账 {sp.money(ok)}" + (f"，另有超时可能扣了的 {sp.money(to)}" if to else "")
          + f"，明细在 {led.path}。")


def parse_note(note: str) -> dict:
    try:
        return json.loads(note) if note.startswith("{") else {}
    except ValueError:
        return {}


# ---------------------------------------------------------------- 设置（音色、背景音乐、语言）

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


def pick_voice(pack: Path, given: str | None) -> tuple[str, str]:
    if given:
        try:
            return st.resolve(given)
        except ValueError as e:
            raise zm.UserError(str(e)) from None
    s = load_settings(pack)
    if s.get("model") and s.get("voice"):
        try:
            st.check_model(s["model"])
        except ValueError as e:
            raise zm.UserError(f"上次用的音色不能再用了。{e}") from None
        return s["model"], s["voice"]
    raise zm.UserError("还没选音色。先运行 voices 列出候选、voices --sample 试听，本人选定后用 --voice 模型:音色")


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


# ---------------------------------------------------------------- voices

def cmd_voices(a, lang: str = "zh") -> int:
    cands = st.shortlist(lang)
    if not a.sample:
        unit = "英文每分钟约 150 词" if lang == "en" else "每分钟约 250 字"
        print(f"候选音色（{'英文' if lang == 'en' else '中文'}；先试听再选；每分钟配音价格按{unit}算）：")
        for i, (m, v) in enumerate(cands, 1):
            print(f"  {i}. {st.describe(m, v)}  —— --voice {m}:{v}  每分钟约 ¥{st.per_minute(m, lang):.2f}")
        if a.all:
            print("全部音色：")
            for m, (name, _, lim, vs) in st.VOICE_MODELS.items():
                print(f"  {name}（{m}，每分钟约 ¥{st.per_minute(m, lang):.2f}，一段最多 {lim} 字）："
                      + "、".join(f"{v}（{n}）" for v, n in vs))
        else:
            print("更多音色：加 --all 列出全部。")
        sample = st.sample_text(lang)
        print(f"试听：voices --sample [--voice 模型:音色 ...]，不写 --voice 就试听上面 {len(cands)} 个，合计约 "
              f"¥{sum(st.cost(m, len(sample)) for m, _ in cands):.2f}。")
        return 0
    picks = [st.resolve(v) for v in a.voice] if a.voice else list(cands)
    text = (a.text or st.sample_text(lang)).strip()
    if a.pack:
        folder = ss.video_dir(zm.resolve_pack(a.pack)) / SAMPLE_DIR
        led = ledger(zm.resolve_pack(a.pack))
    else:
        folder = Path.cwd() / SAMPLE_DIR
        led = sp.Ledger(folder, SKILL)
    folder.mkdir(parents=True, exist_ok=True)
    todo, have = [], []
    for m, v in picks:
        f = folder / f"{zm.safe_name(st.VOICE_MODELS[m][0], 12)}-{v}.wav"
        fp = sp.fingerprint(m, v, text)
        (have if f.exists() and led.last(fp) else todo).append((m, v, f, fp))
    for m, v, f, _ in have:
        print(f"  已有：{f}（{st.describe(m, v)}）")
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
    for m, v, f, fp in todo:
        c = st.cost(m, len(text))
        try:
            data = st.synth(m, v, text, key)
            sec = st.to_wav(ff, data, f)
        except sp.SpendError as e:
            led.add(STEP_SAMPLE, m, 1, c, e.status, "", fp, f"{v}：{e}")
            print(f"  ✗ {st.describe(m, v)}：{e}")
            continue
        led.add(STEP_SAMPLE, m, 1, c, sp.OK, os.path.relpath(f, led.path.parent), fp, v)
        made += 1
        print(f"  ✓ {f}（{sec:.1f} 秒，{st.describe(m, v)}）")
    report_spent(key, info, led, made > 0)
    print("请本人逐个打开听，选一个告诉你；之后 tts 用 --voice 模型:音色。")
    return 0 if made else 1


# ---------------------------------------------------------------- tts

def cmd_tts(a, checker) -> int:
    """checker(pack, scenes, max_chars) → 核对结果；有 ✗ 不配音。"""
    from concurrent.futures import ThreadPoolExecutor
    pack = zm.resolve_pack(a.pack)
    model, voice = pick_voice(pack, a.voice)
    title, scenes = ss.load(pack)
    items = checker(pack, scenes, st.max_chars(model))
    if any(i[0] == "✗" for i in items):
        ss.show_items(items)
        print("分镜稿有 ✗，改完再配音（没有调用、没有扣费）。")
        return 1
    led = ledger(pack)
    segs = [g for sc in scenes for g in segments(sc, model, voice)]
    uniq = list({g["key"]: g for g in segs}.values())
    todo = [g for g in uniq if not tts_path(pack, g["key"]).exists()]
    chars = sum(len(g["say"]) for g in todo)
    print(f"音色：{st.describe(model, voice)}（{model}）")
    old = load_settings(pack)
    if old.get("voice") and (old.get("model"), old.get("voice")) != (model, voice):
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
          f"（{st.PRICE_DATE} 价格，以实际扣费为准）")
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
            data = st.synth(model, voice, g["say"], key)
            return g, st.to_wav(ff, data, tts_path(pack, g["key"])), None
        except sp.SpendError as e:
            return g, 0.0, e

    made, fails, timeouts = 0, 0, 0
    with ThreadPoolExecutor(max_workers=4) as ex:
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


def voiced(pack: Path, scenes: list[dict], model: str, voice: str) -> tuple[dict, dict, list[str]]:
    """每段配音的秒数、文件，以及还没配的段。"""
    durs, wavs, missing = {}, {}, []
    for sc in scenes:
        for g in segments(sc, model, voice):
            p = tts_path(pack, g["key"])
            if p.exists():
                durs[g["key"]], wavs[g["key"]] = st.wav_seconds(p), p
            else:
                missing.append(g["say"][:16])
    return durs, wavs, missing


# ---------------------------------------------------------------- 背景音乐、开场画面文件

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


def cmd_hook(a, ratios: tuple[str, ...]) -> int:
    pack = zm.resolve_pack(a.pack)
    led = ledger(pack)
    src = a.image or ""
    if not src:
        raise zm.UserError("要给 --image：开场画面从哪张图动起来。建议用一张没有字的图（照片、AI 背景图）；"
                           "卡片、封面、论文图表上的字会被 AI 画花。")
    try:
        uri, info_img = zv.prepare_image(src)
    except zv.ImageError as e:
        raise zm.UserError(str(e)) from None
    ratio = a.ratio if a.ratio in ratios else ratios[0]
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
    print("请本人看一遍。之后 render 会用它替换第一个画面（左上角标 AI 生成）；不想用加 --hook 无。")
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


# ---------------------------------------------------------------- status / AI 声明

def ai_parts(pack: Path) -> list[str]:
    s = load_settings(pack)
    led = ledger(pack)
    made = {f for r in led.rows() if r.get("状态") == sp.OK for f in (r.get("文件") or "").split(";") if f}
    out = ["配音是 AI 合成的声音"] if s.get("voice") else []
    bgm = s.get("rendered_bgm") if "rendered" in s else s.get("bgm")
    hook = s.get("rendered_hook") if "rendered" in s else s.get("hook")
    if bgm and bgm in made:
        out.append("背景音乐是 AI 生成的")
    if hook and hook in made:
        out.append("开场画面是 AI 生成的")
    return out


def status_tail(pack: Path) -> None:
    """配音、背景音乐、开场画面、视频、记账这几行。"""
    s = load_settings(pack)
    if (pack / ss.VIDEO_DIR / ss.STORY).exists() and s.get("model") and s.get("voice"):
        _, scenes = ss.load(pack)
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
        print(f"  这个技能在这里记账 {sp.money(ok)}（{len(rows)} 条，明细 {led.path}）")


def add_common(sub, with_pack, hook_ratios: str) -> None:
    """voices / tts / bgm / hook / resume 的参数。"""
    v = sub.add_parser("voices", help="列出候选音色；--sample 试听（收费）")
    v.add_argument("--all", action="store_true", help="列出全部音色")
    v.add_argument("--sample", action="store_true", help="给音色各配一句试听")
    v.add_argument("--voice", action="append", help="模型:音色，可写多次；不写就试听候选的 6 个")
    v.add_argument("--text", help="试听用的句子")
    v.add_argument("--pack", help="试听文件放进这个文件夹的 video/配音试听/")
    v.add_argument("--confirm", action="store_true")
    v.add_argument("--lang", choices=("zh", "en"), help="中文 / 英文音色（默认按文件夹设置，没有就中文）")
    q = with_pack("tts", "配音（收费）")
    q.add_argument("--voice", help="模型:音色（第一次必填，之后沿用）")
    q.add_argument("--confirm", action="store_true")
    q.add_argument("--retry", action="store_true", help="上次超时的，本人确认后重配")
    q = with_pack("bgm", "AI 背景音乐（收费）或指定自己的音乐")
    q.add_argument("--prompt", help="想要什么样的音乐")
    q.add_argument("--use", help="用自己的音乐文件（不花钱）")
    q.add_argument("--confirm", action="store_true")
    q.add_argument("--retry", action="store_true")
    q = with_pack("hook", "AI 开场动态画面（收费）")
    q.add_argument("--image", help="首帧图片（建议没有字的图）")
    q.add_argument("--prompt", help="画面怎么动")
    q.add_argument("--duration", type=int, default=5, help="秒数 4–6，默认 5")
    q.add_argument("--ratio", default=hook_ratios.split("、")[0], help=hook_ratios)
    q.add_argument("--confirm", action="store_true")
    q.add_argument("--retry", action="store_true")
    with_pack("resume", "接着等没完成的任务")
