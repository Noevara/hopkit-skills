"""配音（TTS）：候选音色、价格、调用、转成统一的 WAV。

平台接口：POST /v1/audio/speech {model, input, voice} → 音频字节。
返回的 Content-Type 不可靠，按文件头判断格式。
TTS 按字符计费（表达式计价，/api/pricing 查不到单价），报价按下面的表在本地算；改价只改 VOICE_MODELS。
"""
from __future__ import annotations

import hashlib
import re
import socket
import subprocess
import urllib.error
import urllib.request
import wave
from pathlib import Path

import zy_spend as sp

PRICE_DATE = "2026-11-05"
CPM = 250  # 中文每分钟大约念多少字
CPM_EN = 900  # 英文每分钟约 150 词，按字符（含空格）计费约 900 字符
MINIMAX_VOICES = [
    ("presenter_male", "男主持人，稳重"), ("female-yujie", "御姐，女声，成熟"),
    ("audiobook_female_1", "有声书女声，讲述感强"), ("male-qn-jingying", "精英青年，男声"),
    ("female-shaonv", "少女，女声，清亮"), ("male-qn-qingse", "青涩青年，男声"),
    ("English_Trustworth_Man", "英文男声，可信稳重"), ("English_expressive_narrator", "英文男声，讲述感强"),
    ("English_CalmWoman", "英文女声，平静"), ("English_Graceful_Lady", "英文女声，优雅偏慢")]
# 模型 → (显示名, ¥/字, 一次最多字数, [(音色, 说明)])
VOICE_MODELS = {
    "MiniMax/speech-2.6-turbo": ("MiniMax 快速", 0.0002, 3000, MINIMAX_VOICES),
    "MiniMax/speech-2.6-hd": ("MiniMax 高清", 0.00035, 3000, MINIMAX_VOICES),
}
CHEAP, BEST = "MiniMax/speech-2.6-turbo", "MiniMax/speech-2.6-hd"  # 最便宜、最贵（报价区间用）
# 给本人挑的候选：快速和高清都有，男女都有
SHORTLIST = [("MiniMax/speech-2.6-turbo", "female-yujie"), ("MiniMax/speech-2.6-turbo", "male-qn-jingying"),
             ("MiniMax/speech-2.6-turbo", "female-shaonv"), ("MiniMax/speech-2.6-turbo", "male-qn-qingse"),
             ("MiniMax/speech-2.6-hd", "presenter_male"), ("MiniMax/speech-2.6-hd", "audiobook_female_1")]
SAMPLE_TEXT = "大家好，这是一段试听。听听这个声音，适不适合你的视频。"
SHORTLIST_EN = [("MiniMax/speech-2.6-turbo", "English_CalmWoman"), ("MiniMax/speech-2.6-turbo", "English_Trustworth_Man"),
                ("MiniMax/speech-2.6-hd", "English_Graceful_Lady"), ("MiniMax/speech-2.6-hd", "English_expressive_narrator")]
SAMPLE_TEXT_EN = "Hi, this is a short voice sample. Listen and see if this voice suits your video."
RATE = 24000
# 已经停用的配音模型：之前选过的要换成现在的
RETIRED = ("qwen3-tts-flash", "cosyvoice-v3-flash", "MiniMax/speech-2.8-hd", "MiniMax/speech-2.8-turbo")

# 本人的克隆音色（zhiyan-voiceover 创建，编号记在 IP档案/voice.md）
CLONE_TTS = "voice-clone-tts"
CLONE_UNIT = 0.0006        # ¥/字
CLONE_MAX = 2000           # 一次最多字数
CLONE_PRICE_DATE = "2026-10-30"
MY_VOICE = "我的声音"
MINE = {"我的声音", "本人", "mine", "clone", "我的"}
VOICE_ID = re.compile(r"cosyvoice-[a-z0-9.]+(?:-[a-z0-9.]+)*-zy-[0-9a-f]{32}")
CLONE_TAG = re.compile(r"我的声音#[0-9a-f]{10}")


def mask(vid: str) -> str:
    """克隆音色编号是使用凭证，屏幕上只显示打码的。"""
    return vid[:-28] + "…" + vid[-4:] if len(vid) > 40 else vid


def clone_tag(vid: str) -> str:
    """存进设置、缓存键、账本的代号：不含编号本身；换了克隆音色代号就变，句子会重配。"""
    return MY_VOICE + "#" + hashlib.sha256(vid.encode("utf-8")).hexdigest()[:10]


def is_mine(spec: str | None) -> bool:
    return bool(spec) and spec.strip() in MINE


def my_voice_id(voice_md_text: str) -> str | None:
    m = re.search(r"本人克隆音色编号\s*[：:]\s*(" + VOICE_ID.pattern + ")", voice_md_text)
    return m[1] if m else None


def shortlist(lang: str = "zh") -> list[tuple[str, str]]:
    return SHORTLIST_EN if lang == "en" else SHORTLIST


def sample_text(lang: str = "zh") -> str:
    return SAMPLE_TEXT_EN if lang == "en" else SAMPLE_TEXT


def retired(model: str) -> str:
    return (f"配音模型 {model} 已经停用，换一个现在的音色：运行 voices 看候选（例如 "
            f"--voice {SHORTLIST[0][0]}:{SHORTLIST[0][1]}）")


def check_model(model: str) -> None:
    """存下来的音色设置里的模型现在还能不能用。"""
    if model != CLONE_TTS and model not in VOICE_MODELS:
        raise ValueError(retired(model) if model in RETIRED else f"没有配音模型 {model}，运行 voices 看可选的")


def resolve(spec: str, model: str | None = None) -> tuple[str, str]:
    """「音色」或「模型:音色」→ (模型, 音色)。只写音色时取第一个有这个音色的模型。"""
    if ":" in spec and not model:
        model, spec = spec.rsplit(":", 1)
    if model in RETIRED:
        raise ValueError(retired(model))
    if model:
        m = next((k for k in VOICE_MODELS if k == model or k.split("/")[-1] == model), None)
        if not m:
            raise ValueError(f"没有配音模型 {model}，可以用：{'、'.join(VOICE_MODELS)}")
        if spec not in [v for v, _ in VOICE_MODELS[m][3]]:
            raise ValueError(f"{m} 没有音色 {spec}，运行 voices 看可选的")
        return m, spec
    for m, (_, _, _, vs) in VOICE_MODELS.items():
        if spec in [v for v, _ in vs]:
            return m, spec
    raise ValueError(f"没有音色 {spec}，运行 voices 看可选的")


def describe(model: str, voice: str) -> str:
    if model == CLONE_TTS:
        return f"我的声音（克隆，{mask(voice)}）" if VOICE_ID.fullmatch(voice) else "我的声音（克隆）"
    if model not in VOICE_MODELS:
        return f"{model} · {voice}（已停用）"
    name = VOICE_MODELS[model][0]
    note = dict(VOICE_MODELS[model][3]).get(voice, "")
    return f"{name} · {voice}（{note}）"


def unit(model: str) -> float:
    return CLONE_UNIT if model == CLONE_TTS else VOICE_MODELS[model][1]


def max_chars(model: str) -> int | None:
    if model == CLONE_TTS:
        return CLONE_MAX
    return VOICE_MODELS[model][2] if model in VOICE_MODELS else None


def cost(model: str, chars: int) -> float:
    return chars * unit(model)


def per_minute(model: str, lang: str = "zh") -> float:
    return cost(model, CPM_EN if lang == "en" else CPM)


def synth(model: str, voice: str, text: str, key: str, timeout: int = 90) -> bytes:
    import json
    req = urllib.request.Request(sp.BASE_URL + "/audio/speech", method="POST",
                                 data=json.dumps({"model": model, "input": text, "voice": voice}).encode("utf-8"),
                                 headers={"Content-Type": "application/json", "Authorization": f"Bearer {key}",
                                          "User-Agent": sp.UA})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            data = r.read()
    except urllib.error.HTTPError as e:
        body = sp.error_text(e)
        if e.code in (502, 504):
            raise sp.SpendError(f"模型服务响应超时（{e.code}）", sp.TIMEOUT) from None
        if e.code == 401:
            raise sp.SpendError(f"密钥无效或已过期（401，密钥取自{sp.KEY_FROM or '未知'}）") from None
        if e.code == 429:
            raise sp.SpendError("请求太频繁（429），等一分钟再试") from None
        if e.code == 402 or "quota" in body.lower() or "余额" in body:
            raise sp.SpendError("余额不足，请先充值") from None
        raise sp.SpendError(f"配音失败（{e.code}）：{body}") from None
    except (TimeoutError, socket.timeout):
        raise sp.SpendError(f"等了 {timeout} 秒没有返回", sp.TIMEOUT) from None
    except urllib.error.URLError as e:
        if isinstance(e.reason, (TimeoutError, socket.timeout)):
            raise sp.SpendError(f"等了 {timeout} 秒没有返回", sp.TIMEOUT) from None
        raise sp.SpendError(f"连不上模型服务：{e.reason}") from None
    if len(data) < 512 or data[:1] in (b"{", b"<"):
        raise sp.SpendError(f"返回的不是音频：{data[:160].decode('utf-8', 'replace')}")
    return data


def audio_ext(b: bytes) -> str:
    if b[:4] == b"RIFF":
        return ".wav"
    if b[:3] == b"ID3" or (b[0] == 0xFF and b[1] & 0xE0 == 0xE0):
        return ".mp3"
    if b[:4] == b"OggS":
        return ".ogg"
    if b[:4] == b"fLaC":
        return ".flac"
    return ".bin"


def to_wav(ffmpeg: str, data: bytes, out: Path) -> float:
    """任意格式的音频 → 24kHz 单声道 WAV，去掉首尾静音，返回秒数。"""
    raw = out.with_suffix(audio_ext(data) + ".raw")
    raw.write_bytes(data)
    af = ("silenceremove=start_periods=1:start_threshold=-50dB:start_silence=0.05,"
          "areverse,silenceremove=start_periods=1:start_threshold=-50dB:start_silence=0.08,areverse")
    try:
        r = subprocess.run([ffmpeg, "-hide_banner", "-loglevel", "error", "-y", "-i", str(raw), "-af", af,
                            "-ac", "1", "-ar", str(RATE), "-c:a", "pcm_s16le", str(out)], capture_output=True)
    finally:
        raw.unlink(missing_ok=True)
    if r.returncode != 0 or not out.exists():
        raise sp.SpendError(f"配音文件转换失败：{r.stderr.decode('utf-8', 'replace')[:200]}")
    return wav_seconds(out)


def wav_seconds(p: Path) -> float:
    with wave.open(str(p), "rb") as w:
        return w.getnframes() / w.getframerate()
