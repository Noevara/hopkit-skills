"""录音：用内置 ffmpeg 读时长、按 2 分钟切段，逐段调用 Hopkit 转写，带断点续转。

转写用 qwen3.8-omni-flash（按用量计费，约 ¥0.005 / 分钟）；结果可疑的段落（没字、重复、快得不正常、模型加了说明）
再用 mimo-v2.5-asr（按次 ¥0.15 / 段）重转一次，取好的那个。2026-12 以前全部用 mimo，每小时约 ¥4.5。
"""

from __future__ import annotations

import base64
import hashlib
import json
import os
import re
import subprocess
import time
from pathlib import Path

from mm_source import UserError

BASE_URL = os.environ.get("ZHIYAN_BASE_URL", "https://hopkit.ai/v1").rstrip("/")
OMNI, MIMO = "qwen3.8-omni-flash", "mimo-v2.5-asr"
# 创作台的中转一个任务只放行一个模型，它用 ZHIYAN_ASR_MODEL=mimo-v2.5-asr 走老办法（全用 mimo，可疑段同模型重试）
MODEL = os.environ.get("ZHIYAN_ASR_MODEL") or OMNI
RECHECK_MODEL = MIMO if MODEL == OMNI else MODEL
SEG_SECONDS = 120          # omni 一次传 6 分钟会失败（不扣费），2 分钟稳
YUAN_PER_MIN = 0.005       # omni 按 token 计费，中文会议实测约 ¥0.003～0.005 / 分钟，按高的报
RECHECK_PRICE = 0.15       # mimo 按次计费
PRICE = YUAN_PER_MIN * SEG_SECONDS / 60 if MODEL == OMNI else RECHECK_PRICE   # 每段预估
ASK = ("把这段中文会议录音逐字转写成简体中文，带标点。要求：一字不漏，口头禅和重复也照写；"
       "不要省略、不要总结、不要改写、不要标说话人、不要加任何说明。听不到人声就输出空。")
AUDIO_EXT = {".mp3", ".wav", ".m4a", ".aac", ".flac", ".ogg", ".opus", ".wma", ".amr",
             ".mp4", ".mov", ".mkv", ".webm", ".m4v"}
UA = "zhiyan-meeting-minutes/1.0"


def ffmpeg_exe() -> str:
    try:
        import imageio_ffmpeg
        return imageio_ffmpeg.get_ffmpeg_exe()
    except Exception as e:  # noqa: BLE001
        raise UserError(f"内置的音频工具没有准备好（{e}）。请让 Codex 运行 doctor 重新准备运行环境。")


def resolve_key() -> tuple[str, str]:
    for env in ("ZHIYAN_API_KEY", "OPENAI_API_KEY"):
        if os.environ.get(env):
            return os.environ[env].strip(), f"环境变量 {env}"
    p = Path(os.environ.get("CODEX_HOME") or Path.home() / ".codex") / "auth.json"
    if p.exists():
        try:
            k = json.loads(p.read_text(encoding="utf-8")).get("OPENAI_API_KEY")
            if k:
                return k.strip(), "~/.codex/auth.json"
        except (OSError, ValueError):
            pass
    raise UserError("没有找到 Hopkit 密钥。请先让 Codex、Claude Code 或 OpenCode 接入 Hopkit，"
                    "或设置环境变量 ZHIYAN_API_KEY。")


def probe(path: Path) -> float:
    """录音时长（秒）。"""
    r = subprocess.run([ffmpeg_exe(), "-hide_banner", "-i", str(path)],
                       capture_output=True, text=True, encoding="utf-8", errors="replace")
    m = re.search(r"Duration:\s*(\d+):(\d+):(\d+(?:\.\d+)?)", r.stderr)
    if not m or "Audio:" not in r.stderr:
        raise UserError(f"「{path.name}」读不出声音，可能不是录音文件或文件已损坏。")
    return int(m[1]) * 3600 + int(m[2]) * 60 + float(m[3])


def file_md5(path: Path) -> str:
    h = hashlib.md5()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def segments(dur: float) -> list[tuple[float, float]]:
    out, s = [], 0.0
    while s < dur - 1:
        out.append((s, min(s + SEG_SECONDS, dur)))
        s += SEG_SECONDS
    return out or [(0.0, dur)]


def cut(path: Path, start: float, end: float) -> bytes:
    r = subprocess.run([ffmpeg_exe(), "-hide_banner", "-loglevel", "error", "-ss", f"{start:.2f}",
                        "-t", f"{end - start:.2f}", "-i", str(path), "-vn", "-ac", "1", "-ar", "16000",
                        "-b:a", "32k", "-f", "mp3", "pipe:1"], capture_output=True)
    if r.returncode != 0 or not r.stdout:
        raise UserError(f"「{path.name}」切段失败：{r.stderr.decode('utf-8', 'replace')[:200]}")
    return r.stdout


def _post(payload: dict, key: str) -> dict:
    import requests
    r = requests.post(f"{BASE_URL}/chat/completions", json=payload, timeout=180,
                      headers={"Authorization": f"Bearer {key}", "User-Agent": UA})
    if r.status_code == 200:
        return r.json()
    msg = r.text[:300]
    if r.status_code == 401:
        raise UserError("Hopkit 密钥无效（401）。请检查 Codex / Claude Code / OpenCode 接入的是不是 Hopkit 的密钥。")
    if r.status_code in (402, 403) or re.search(r"quota|余额|额度|insufficient", msg, re.I):
        raise UserError(f"Hopkit 余额不足或没有转写模型的权限（HTTP {r.status_code}）。请到 Hopkit 控制台充值后重试，"
                        "已经转好的段落不会重复扣费。")
    raise RuntimeError(f"HTTP {r.status_code}：{msg}")


def _content(d: dict) -> str:
    c = ((d.get("choices") or [{}])[0].get("message") or {}).get("content") or ""
    if isinstance(c, list):
        c = "".join(x.get("text", "") for x in c if isinstance(x, dict))
    return c.strip().strip("\"“”")


def asr(audio: bytes, key: str, model: str = MODEL) -> str:
    b64 = base64.b64encode(audio).decode()
    if model == OMNI:
        payload = {"model": model, "temperature": 0, "enable_thinking": False, "messages": [{"role": "user", "content": [
            {"type": "input_audio", "input_audio": {"data": "data:audio/mp3;base64," + b64, "format": "mp3"}},
            {"type": "text", "text": ASK}]}]}
    else:
        payload = {"model": model, "messages": [{"role": "user", "content": [
            {"type": "input_audio", "input_audio": {"data": b64, "format": "mp3"}}]}]}
    last = None
    for wait in (0, 3, 10):
        if wait:
            time.sleep(wait)
        try:
            return _content(_post(payload, key))
        except UserError:
            raise
        except Exception as e:  # noqa: BLE001  网络错误、5xx、429 重试
            last = e
    raise UserError(f"转写服务连续 3 次失败：{last}。已经转好的段落保存在进度文件里，稍后重新运行会从断点继续。")


_LOOP = re.compile(r"(.{2,20}?)\1{4,}")
_NOTE = re.compile(r"^(以下是|这段(录音|音频))|[（(][^）)]*(听不清|无法|音频|录音|静音|噪音|人声)[^）)]*[）)]")


def quality(text: str, seconds: float) -> str:
    """转写结果可疑时返回原因，正常返回空串。"""
    if not text.strip():
        return "这一段没有识别出文字（可能是静音、噪音或音量太小），请对照录音"
    if _LOOP.search(text):
        return "同一句话重复了很多遍，可能是转写出错，请对照录音"
    if _NOTE.search(text):
        return "转写里夹了模型自己的说明，请对照录音"
    rate = len(re.sub(r"\s", "", text)) / max(seconds, 1)
    if rate > 9:
        return f"每秒 {rate:.1f} 字，明显比正常语速快，可能有编造的内容，请对照录音"
    return ""


def transcribe(files: list[Path], progress: Path, key: str, log=print) -> list[dict]:
    """逐段转写。progress 里存已转好的段落（按文件 md5 + 起点），中断后重跑不重复扣费。"""
    done = json.loads(progress.read_text(encoding="utf-8")) if progress.exists() else {}
    out = []
    plan = [(f, file_md5(f), s, e) for f in files for s, e in segments(probe(f))]
    for i, (f, md5, s, e) in enumerate(plan, 1):
        k = f"{md5}:{int(s)}"
        if k in done:
            rec = done[k]
            log(f"  [{i}/{len(plan)}] {f.name} {int(s)}–{int(e)} 秒：已转写过，跳过")
        else:
            audio = cut(f, s, e)
            text = asr(audio, key)
            flag = quality(text, e - s)
            if flag:
                log(f"  [{i}/{len(plan)}] 结果可疑（{re.split(r'[，（]', flag)[0]}），"
                    + (f"换 {RECHECK_MODEL} 重转一次" if RECHECK_MODEL != MODEL else "重试一次"))
                text2 = asr(audio, key, RECHECK_MODEL)
                flag2 = quality(text2, e - s)
                # 重转的结果本身正常就用它；都可疑时取字多的（防漏字）
                if not flag2 or (flag and len(text2) > len(text)):
                    text, flag = text2, flag2
            rec = {"text": text, "flag": flag}
            done[k] = rec
            progress.write_text(json.dumps(done, ensure_ascii=False, indent=1), encoding="utf-8")
            log(f"  [{i}/{len(plan)}] {f.name} {int(s)}–{int(e)} 秒：{len(text)} 字" + (f"  ⚠ {flag}" if flag else ""))
        out.append({"file": f, "start": s, "end": e, **rec})
    return out
