"""AI 短剧共用：密钥、账本、设置、路径、关键帧 / 动态镜头 / 配音的请求内容和指纹（指纹只读本地文件，不联网）。"""
from __future__ import annotations

import json
import sys
from pathlib import Path

import dr_story as ds
import sv_tts as st
import zy_media as zm
import zy_seedance as sd
import zy_spend as sp
import zy_video as zv

SKILL = "zhiyan-short-drama"
SETTINGS = "settings.json"
KEY_DIR, TTS_DIR, CLIP_DIR, OUT_DIR = "关键帧", "配音", "镜头", "成片"
STEP_CAST, STEP_KEY, STEP_SAMPLE, STEP_TTS = "定妆照", "关键帧", "声音样本", "配音"
STEP_MOTION, STEP_VERIFY, STEP_BGM = "动态镜头", "台词核对", "配乐"
IMAGE_MODEL, IMAGE_PRICE = "seedream-5.0", 0.4
IMAGE_SIZE = {"9:16": "1440x2560", "16:9": "2560x1440"}
ASR_MODEL, ASR_PRICE = "mimo-v2.5-asr", 0.15
NO_TEXT = "画面里不要出现任何文字、字幕、logo、水印"
SAMPLE_LINE = "你好，我是{name}。这件事，我一定会弄清楚的。"


def setup_stdout() -> None:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass


def need_key() -> str:
    key = sp.resolve_key()
    if not key:
        raise zm.UserError("没找到 Hopkit 密钥：先让 Codex、Claude Code 或 OpenCode 接入 Hopkit，或设置环境变量 ZHIYAN_API_KEY")
    return key


def show_balance(info: dict | None) -> None:
    if info:
        where = "这个密钥剩余额度" if info["scope"] == "key" else "账户余额"
        print(f"  {where}约 {sp.money(info['balance'])}")


def ledger(series: ds.Series) -> sp.Ledger:
    return sp.Ledger(series.root, SKILL)


def report_spent(key: str, info: dict | None, led: sp.Ledger, expect: bool) -> None:
    used = sp.spent(sp.BASE_URL, key, info, expect=expect)
    if used is not None:
        print(f"这次实际扣费 {sp.money(used)}（按平台记账）。")
    ok, to = led.total()
    print(f"这部剧累计记账 {sp.money(ok)}" + (f"，另有超时可能扣了的 {sp.money(to)}" if to else "")
          + f"，明细在 {led.path}。")


def not_confirmed(info: dict | None) -> int:
    show_balance(info)
    print("还没有生成，也没有扣费。请把报价告诉本人；本人同意后，原命令加 --confirm 运行。")
    return 0


def parse_note(note: str) -> dict:
    try:
        return json.loads(note) if (note or "").startswith("{") else {}
    except ValueError:
        return {}


def rel(series: ds.Series, p: Path) -> str:
    return p.resolve().relative_to(series.root.resolve()).as_posix()


# ---------------------------------------------------------------- 设置

def load_settings(series: ds.Series) -> dict:
    f = series.root / SETTINGS
    try:
        return json.loads(f.read_text(encoding="utf-8")) if f.exists() else {}
    except ValueError:
        return {}


def save_settings(series: ds.Series, s: dict) -> None:
    (series.root / SETTINGS).write_text(json.dumps(s, ensure_ascii=False, indent=2), encoding="utf-8")


def voice_of(series: ds.Series, who: str, s: dict | None = None) -> tuple[str, str] | None:
    v = ((s if s is not None else load_settings(series)).get("voices") or {}).get(who)
    return (v["model"], v["voice"]) if v and v.get("model") in st.VOICE_MODELS else None


# ---------------------------------------------------------------- 账本里的任务

def ok_current(rows: list[dict], step: str, relpath: str, fp: str) -> bool:
    """这个文件最近一次成功记账的指纹是不是 fp（剧本、定妆照、音色改过，指纹就变）。"""
    rs = [r for r in rows if r.get("技能") == SKILL and r.get("步骤") == step and r.get("状态") == sp.OK
          and r.get("文件") == relpath]
    return bool(rs) and rs[-1].get("指纹") == fp


def task_rows(led: sp.Ledger, step: str, fp: str | None = None) -> list[dict]:
    return [r for r in led.rows() if r.get("技能") == SKILL and r.get("步骤") == step
            and (fp is None or r.get("指纹") == fp)]


def pending(led: sp.Ledger, step: str) -> list[dict]:
    rows = task_rows(led, step)
    done = {parse_note(r.get("说明", "")).get("task") for r in rows if r.get("状态") != zv.SUBMITTED}
    return [{**r, "_note": parse_note(r["说明"])} for r in rows
            if r.get("状态") == zv.SUBMITTED and parse_note(r.get("说明", "")).get("task") not in done]


def last_timeout(rows: list[dict], fp: str) -> dict | None:
    rs = [r for r in rows if r.get("指纹") == fp and r.get("状态") != sp.SKIPPED]
    return rs[-1] if rs and rs[-1].get("状态") == sp.TIMEOUT else None


def timeout_stop(r: dict, what: str) -> int:
    print(f"✗ {what}上次{r['状态']}（{r['时间']}）。可能已经扣费，不会自动重来。")
    print("请本人到 Hopkit 控制台「使用日志」看看；确认要重做，原命令加 --retry。")
    return 3


# ---------------------------------------------------------------- 路径

def tag(no: int) -> str:
    return f"镜头{no:02d}"


def key_path(ep_dir: Path, no: int) -> Path:
    return ep_dir / KEY_DIR / f"{tag(no)}.jpg"


def save_jpeg(data: bytes, out: Path) -> None:
    import io
    from PIL import Image
    out.parent.mkdir(parents=True, exist_ok=True)
    tmp = out.with_name(out.name + ".part")
    Image.open(io.BytesIO(data)).convert("RGB").save(tmp, "JPEG", quality=92)
    tmp.replace(out)


def clip_path(ep_dir: Path, no: int) -> Path:
    return ep_dir / CLIP_DIR / f"{tag(no)}.mp4"


def tts_path(ep_dir: Path, fp: str) -> Path:
    return ep_dir / TTS_DIR / f"{fp}.wav"


# ---------------------------------------------------------------- 关键帧

def cast_names(shot: ds.Shot) -> set[str]:
    return {ds.split_name(c)[0] for c in shot.cast}


def key_job(series: ds.Series, chars: dict, shot: ds.Shot) -> tuple[str, list[Path], str]:
    """(提示词, 参考图, 指纹)。参考图：出场角色的定妆照（最多 3 个）+ 场景图。"""
    kf, _ = series.style_text()
    refs, desc = [], []
    for i, ref in enumerate(shot.cast):
        name, look = ds.split_name(ref)
        c = chars.get(name)
        if not c:
            continue
        img = c.image(look) if i < ds.MAX_CAST_REFS else None
        if img:
            refs.append(img)
            desc.append(f"图{len(refs)}是{name}：{c.desc(look)}")
        else:
            desc.append(f"{name}：{c.desc(look)}")
    parts = []
    if desc:
        parts.append("；".join(desc) + "。人物的长相、发型和服装与参考图保持一致")
    scene_img = series.scene_image(shot.scene)
    if scene_img:
        refs.append(scene_img)
        parts.append(f"图{len(refs)}是场景参考，环境和它一致")
    if shot.scene:
        parts.append(f"场景：{series.scene_desc(shot.scene)}")
    if shot.size:
        parts.append(ds.SHOT_SIZE.get(shot.size, shot.size))
    parts.append(f"画面：{shot.action}")
    orient = "竖屏 9:16" if series.ratio == "9:16" else "横屏 16:9"
    parts.append(f"{kf}，{orient}电影感构图，短剧画面，{NO_TEXT}")
    prompt = "。".join(parts)
    fp = sp.fingerprint(IMAGE_MODEL, prompt, IMAGE_SIZE[series.ratio], *[zv.image_id(str(p)) for p in refs])
    return prompt, refs, fp


def cast_prompt(series: ds.Series, c: ds.Character, look: str | None) -> str:
    kf, _ = series.style_text()
    return (f"{kf}，角色定妆图：{c.name}，{c.desc(look)}。全身正面站立，人物居中，表情自然，"
            f"干净的浅色纯色背景，光线均匀，{NO_TEXT}")


# ---------------------------------------------------------------- 动态镜头

def motion_job(series: ds.Series, chars: dict, ep_dir: Path, shot: ds.Shot, res: str) -> dict:
    """Seedance 请求内容：关键帧当参考图（不能和首帧混用），说话角色的声音样本当参考声音。"""
    _, mv = series.style_text()
    key = key_path(ep_dir, shot.no)
    sec = ds.motion_seconds(shot)
    on = cast_names(shot)
    audios, says, missing = [], [], []
    for x in shot.talk:
        c = chars.get(x.who)
        who = f"{x.who}（{c.short()}）" if c else x.who
        smp = c.sample() if c else None
        if smp and smp.exists():
            if smp not in audios:
                audios.append(smp)
            voice = f"用音频{audios.index(smp) + 1}的声音"
        else:
            missing.append(x.who)
            vd = c.items.get("声音", "") if c else ""
            voice = f"（声音：{vd}）" if vd else ""
        where = "" if x.who in on else "在画外"
        says.append(f"{who}{where}{voice}用普通话说：「{x.say}」")
    env = f"环境音：{shot.sfx}" if shot.sfx else "可以有自然的环境音"
    if shot.mute:
        audio_txt = ""
    elif says:
        audio_txt = "；".join(says) + f"。只有这些台词，一字不改，没有旁白，没有背景音乐，{env}"
    else:
        audio_txt = f"画面里没有人说话，人物不发出任何声音，不要「啊」「哦」之类的语气声，没有旁白，没有背景音乐，{env}"
    parts = ["以图片1为画面"]
    if shot.scene:
        parts.append(series.scene_desc(shot.scene))
    parts += [shot.action, f"运镜：{shot.camera}" if shot.camera else "镜头平稳，人物动作自然连贯", audio_txt, mv]
    prompt = "。".join(p for p in parts if p)
    kid = zv.image_id(str(key)) if key.exists() else ""
    fp = sp.fingerprint(sd.MODEL, prompt, str(sec), res, series.ratio, str(not shot.mute), kid,
                        *[zv.image_id(str(a)) for a in audios])
    return {"shot": shot, "prompt": prompt, "seconds": sec, "key": key, "audios": audios, "fp": fp,
            "audio": not shot.mute, "no_sample": missing, "clip": clip_path(ep_dir, shot.no)}


# ---------------------------------------------------------------- 配音

def tts_jobs(series: ds.Series, ep_dir: Path, shots: list[ds.Shot], s: dict | None = None) -> tuple[list[dict], list[str]]:
    """图片镜头的全部台词和旁白、动态镜头里的旁白要配音。返回 (要配的句子, 没选音色的角色)。"""
    s = s if s is not None else load_settings(series)
    jobs, nov = [], []
    for sh in shots:
        lines = sh.lines if sh.kind == ds.STILL else sh.narration
        for x in lines:
            v = voice_of(series, x.who, s)
            if not v:
                if x.who not in nov:
                    nov.append(x.who)
                continue
            fp = sp.fingerprint(v[0], v[1], x.say)
            jobs.append({"shot": sh, "line": x, "model": v[0], "voice": v[1], "fp": fp, "path": tts_path(ep_dir, fp)})
    return jobs, nov
