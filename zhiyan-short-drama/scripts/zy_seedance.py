"""Seedance 2.0 视频（带原生配音、对口型）：报价、请求体、提交 / 查询 / 下载、拒绝原因翻译。源文件在 _shared/zy_seedance.py。

平台接口和 MiniMax-H3 相同（异步任务）：
  POST /v1/video/generations  {model, prompt, seconds: "5", metadata: {resolution, ratio, generate_audio, watermark,
                                content: [{type: image_url|audio_url, …, role: first_frame|reference_image|reference_audio}]}}
  GET  /v1/video/generations/{task_id}
按 token 计费：(24 × 秒 + 1) × 像素数 / 1024 × 每百万 token 单价；带参考声音时另有少量音频 token，报价留 8% 余量。
依赖同目录 zy_spend.py、zy_video.py。密钥只发给平台，不打印。
"""
from __future__ import annotations

import base64
import re
from pathlib import Path

import zy_spend as sp
import zy_video as zv

PRICE_DATE = "2026-10-30"
MODELS = {  # 模型 → (显示名, ¥ / 百万 token)
    "doubao-seedance-2-0-mini-260615": ("Seedance 2.0 mini", 42.9162),
    "doubao-seedance-2-0-fast-260128": ("Seedance 2.0 fast", 69.0662),
    "doubao-seedance-2-0-260128": ("Seedance 2.0", 85.9574),
}
MODEL = "doubao-seedance-2-0-mini-260615"
PIXELS = {"480p": 428544, "720p": 927408}
RESOLUTIONS = tuple(PIXELS)
MIN_SECONDS, MAX_SECONDS = 4, 15
MARGIN = 1.08
# 平台对每个在跑的任务预扣额度，余额低于这个数时同时提交多个会被拒
HOLD_PER_TASK = 13.0


def price(seconds: int, resolution: str = "480p", model: str = MODEL) -> float:
    tokens = (24 * seconds + 1) * PIXELS[resolution] / 1024
    return round(tokens * MODELS[model][1] / 1e6, 2)


def price_hi(seconds: int, resolution: str = "480p", model: str = MODEL) -> float:
    return round(price(seconds, resolution, model) * MARGIN, 2)


def per_second(resolution: str = "480p", model: str = MODEL) -> float:
    return PIXELS[resolution] / 1024 * 24 * MODELS[model][1] / 1e6


def audio_uri(path: Path) -> str:
    ext = path.suffix.lower().lstrip(".") or "wav"
    mime = {"wav": "audio/wav", "mp3": "audio/mpeg", "m4a": "audio/mp4"}.get(ext, "audio/wav")
    return f"data:{mime};base64," + base64.b64encode(path.read_bytes()).decode("ascii")


def body(prompt: str, seconds: int, resolution: str = "480p", ratio: str = "9:16", *, first_frame: str | None = None,
         refs: list[str] = (), audios: list[Path] = (), audio: bool = True, model: str = MODEL) -> dict:
    """first_frame / refs 是 zv.prepare_image 给的 data URI 或链接；audios 是本地音频（参考声音）。"""
    content = []
    if first_frame:
        content.append({"type": "image_url", "image_url": {"url": first_frame}, "role": "first_frame"})
    for r in refs:
        content.append({"type": "image_url", "image_url": {"url": r}, "role": "reference_image"})
    for a in audios:
        content.append({"type": "audio_url", "audio_url": {"url": audio_uri(Path(a))}, "role": "reference_audio"})
    meta = {"resolution": resolution, "ratio": ratio, "generate_audio": audio, "watermark": False}
    if content:
        meta["content"] = content
    return {"model": model, "prompt": prompt, "seconds": str(seconds), "metadata": meta}


submit = zv.submit
wait = zv.wait
status_text = zv.status_text


def result_url(task: dict) -> str | None:
    return (task.get("result_url") or task.get("url")
            or ((task.get("data") or {}).get("content") or {}).get("video_url"))


def download(url: str, out: Path, key: str) -> None:
    """平台自己托管的视频（/v1/videos/…）要带密钥下载；其他链接直接下。"""
    if not (url.startswith("/") or "/v1/videos/" in url):
        zv.download(url, out)
        return
    full = url if url.startswith("http") else sp.origin() + url
    zv.download(full, out, {"Authorization": f"Bearer {key}"}, timeout=180)


REASONS = [
    (r"InputImageSensitiveContentDetected\.PrivacyInformation|PrivacyInformation",
     "图片里像是真人（照片或写实人像），Seedance 不接受真人。定妆照和关键帧要用动画风格，换掉写实的图再做"),
    (r"InputImageSensitive", "图片被判定为敏感内容，换一张图（关键帧重出或改画面描述）"),
    (r"InputTextSensitive|PromptSensitive", "描述或台词里有被判定为敏感的词，改一下画面描述或台词"),
    (r"InputAudioSensitive", "参考声音被判定为敏感内容，换个音色重新试听后再做"),
    (r"OutputVideoSensitive|OutputAudioSensitive", "生成出来的画面或声音被判定为敏感，改一下画面描述（少写冲突、伤害类动作）再试"),
    (r"(?i)quota|余额", "余额不足，请先充值"),
]


def reason(text: str | None) -> str:
    t = str(text or "")
    for rx, msg in REASONS:
        if re.search(rx, t):
            return msg
    return t[:200] or "没有给出原因"
