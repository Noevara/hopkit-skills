"""要 Key 的一步共用：拿 Key、先报价等本人同意、查余额、调 Hopkit 接口、报实际花费。只用标准库。

Key 的顺序：环境变量 HOPKIT_API_KEY → ZHIYAN_API_KEY → ~/.hopkit/api_key（scripts/zhiyan_gate.mjs set-key 存的）。
Key 只发给 Hopkit 的接口，不打印。
"""
from __future__ import annotations

import base64
import http.client
import json
import os
import re
import socket
import ssl
import subprocess
import time
import urllib.error
import urllib.request
from pathlib import Path

import hk_route as hk

BASE_URL = os.environ.get("ZHIYAN_BASE_URL", "https://hopkit.ai/v1").rstrip("/")
ORIGIN = BASE_URL.removesuffix("/v1")
UA = "hopkit-skill/1.0"


class Unsure(hk.UserError):
    """请求发出去了但没拿到结果：可能已经扣费"""


def get_key() -> str:
    for env in ("HOPKIT_API_KEY", "ZHIYAN_API_KEY"):
        if os.environ.get(env, "").strip():
            return os.environ[env].strip()
    try:
        return (Path.home() / ".hopkit" / "api_key").read_text(encoding="utf-8").strip()
    except OSError:
        return ""


def no_key_text() -> str:
    return f"这一步要调模型，要 Hopkit 的 Key：先到 {hk.SIGNUP} 免费注册（新用户送 ¥1 试用），再按 SKILL.md「首次使用」保存 Key"


def need_key() -> str:
    k = get_key()
    if not k:
        raise hk.UserError(no_key_text())
    return k


def money(x: float) -> str:
    return f"¥{x:.2f}" if x >= 0.01 or x == 0 else "不到 ¥0.01"


def quote(what: str, cost: float, sends: str, yes: bool, note: str = "") -> bool:
    """打印要做什么、大约多少钱、会发什么出去。没有 --yes 就停在这里（不扣费），返回 False。"""
    print(f"要做：{what}")
    print(f"费用：约 {money(cost)}（按 Hopkit 标价估的，实际以扣费为准）" + (f"；{note}" if note else ""))
    print(f"会发给 Hopkit 接口的：{sends}")
    if yes:
        return True
    print("\n还没有调用，也没有扣费。把上面的费用和要发的内容告诉用户，用户同意后在原命令后面加 --yes 再运行。")
    if not get_key():
        print(no_key_text() + "。")
    return False


def account(key: str) -> dict | None:
    """{"balance": 还能花的元数, "key_used": 这个 Key 累计花了多少}；查不到返回 None"""
    req = urllib.request.Request(ORIGIN + "/zy/account/balance",
                                 headers={"Authorization": f"Bearer {key}", "Accept": "application/json", "User-Agent": UA})
    for _ in range(3):
        try:
            with urllib.request.urlopen(req, timeout=15) as r:
                d = json.loads(r.read().decode("utf-8")).get("data") or {}
            return {"balance": float(d["balance"]), "key_used": float(d["key_used"])}
        except Exception:  # noqa: BLE001
            time.sleep(1)
    return None


def begin(cost: float) -> tuple[str, dict | None]:
    """同意之后、调用之前：拿 Key、看余额够不够"""
    key = need_key()
    before = account(key)
    if before and before["balance"] < cost:
        raise hk.UserError(f"余额约 {money(before['balance'])}，不够这次的约 {money(cost)}，请本人到 https://hopkit.ai 充值。没有扣费")
    return key, before


def finish(key: str, before: dict | None) -> None:
    if not before:
        print("实际花费请到 Hopkit 控制台的「使用日志」看")
        return
    used = None
    for wait in (2, 4, 8):
        time.sleep(wait)
        now = account(key)
        if now:
            used = max(0.0, now["key_used"] - before["key_used"])
            if used > 0:
                break
    print(f"实际花费约 {money(used)}" if used else "实际花费请到 Hopkit 控制台的「使用日志」看（记账有几秒延迟）")


def _err(code: int, body: str) -> str:
    if code == 401:
        return "Key 无效或已删除，请本人到 https://hopkit.ai/keys 重新复制后用 set-key 保存"
    if code == 402 or re.search(r"quota|余额|额度|insufficient", body, re.I):
        return "余额不够，请本人到 https://hopkit.ai 充值"
    if code == 403:
        return "这把 Key 没有这个模型的权限，请本人到 https://hopkit.ai 看看 Key 的设置"
    if code == 413:
        return "发的内容太大（413），换小一点的文件"
    try:
        msg = str((json.loads(body).get("error") or {}).get("message") or body)
    except (ValueError, AttributeError):
        msg = body
    msg = re.sub(r"\s*\(request id:[^)]*\)", "", msg)
    return f"接口返回 {code}：{msg[:200]}"


def post(path: str, body: dict, key: str, timeout: int = 120, raw: bool = False, tries: int = 3):
    """POST 到 BASE_URL + path。429、5xx、超时最多试 tries 次；401/402/403 直接停。
    raw=True 返回字节（语音），否则返回 JSON。"""
    data = json.dumps(body).encode("utf-8")
    last = ""
    for i in range(tries):
        if i:
            time.sleep(3 * i * i)
        req = urllib.request.Request(BASE_URL + path, data=data, method="POST", headers={
            "Content-Type": "application/json", "Authorization": f"Bearer {key}", "User-Agent": UA})
        try:
            with urllib.request.urlopen(req, timeout=timeout) as r:
                out = r.read()
            return out if raw else json.loads(out.decode("utf-8"))
        except urllib.error.HTTPError as e:
            txt = e.read().decode("utf-8", "replace")
            if e.code in (429, 500, 502, 503, 504):
                last = _err(e.code, txt)
                continue
            raise hk.UserError(_err(e.code, txt) + "（这次没有扣费）") from None
        except (TimeoutError, socket.timeout, ConnectionError, http.client.HTTPException, ssl.SSLError) as e:
            last = f"连接中途断了或等了 {timeout} 秒没有返回（{type(e).__name__}）"
        except urllib.error.URLError as e:
            if isinstance(e.reason, (TimeoutError, socket.timeout, ConnectionError, ssl.SSLError)):
                last = f"连接中途断了或等了 {timeout} 秒没有返回（{type(e.reason).__name__}）"
                continue
            raise hk.UserError(f"连不上 Hopkit 接口：{e.reason}（没有扣费）") from None
    raise Unsure(f"试了 {tries} 次都没成功：{last}。失败的请求一般不扣费，可以请本人到控制台的「使用日志」核对")


# ---------------------------------------------------------------- 各类模型

def chat(model: str, content, key: str, max_tokens: int = 4000, temperature: float = 0.2, timeout: int = 180,
         system: str | None = None) -> tuple[str, str]:
    """content 是字符串或 OpenAI 格式的多段内容（文字、图片）。返回 (文字, finish_reason)"""
    msgs = ([{"role": "system", "content": system}] if system else []) + [{"role": "user", "content": content}]
    d = post("/chat/completions", {"model": model, "messages": msgs, "max_tokens": max_tokens,
                                   "temperature": temperature}, key, timeout)
    ch = (d.get("choices") or [{}])[0]
    return ((ch.get("message") or {}).get("content") or "").strip(), ch.get("finish_reason") or ""


def image_part(path: Path, max_side: int = 2000) -> dict:
    """图片 → chat 里的 image_url 段。大图先缩到长边 max_side（要 Pillow，没有就原样发）"""
    data, mime = path.read_bytes(), "image/png" if path.suffix.lower() == ".png" else "image/jpeg"
    try:
        from io import BytesIO

        from PIL import Image, ImageOps
        im = ImageOps.exif_transpose(Image.open(BytesIO(data)))
        if max(im.size) > max_side or len(data) > 3_000_000 or path.suffix.lower() not in (".png", ".jpg", ".jpeg"):
            im.thumbnail((max_side, max_side))
            buf = BytesIO()
            im.convert("RGB").save(buf, "JPEG", quality=88)
            data, mime = buf.getvalue(), "image/jpeg"
    except ImportError:
        pass
    return {"type": "image_url", "image_url": {"url": f"data:{mime};base64,{base64.b64encode(data).decode()}"}}


def json_from(text: str):
    """从模型回复里取出 JSON（去掉 ```json 围栏）"""
    t = re.sub(r"^```(?:json)?\s*|\s*```$", "", text.strip())
    try:
        return json.loads(t)
    except ValueError:
        m = re.search(r"[\[{].*[\]}]", t, re.S)
        if m:
            return json.loads(m.group(0))
        raise


def tts(model: str, voice: str, text: str, key: str, timeout: int = 90, speed: float = 1.0) -> bytes:
    body = {"model": model, "input": text, "voice": voice}
    if abs(speed - 1.0) > 0.01:
        body["speed"] = round(speed, 2)
    data = post("/audio/speech", body, key, timeout, raw=True)
    if len(data) < 512 or data[:1] in (b"{", b"<"):
        raise hk.UserError(f"返回的不是音频：{data[:160].decode('utf-8', 'replace')}")
    return data


def asr(mp3: bytes, key: str, model: str = "mimo-v2.5-asr") -> str:
    d = post("/chat/completions", {"model": model, "messages": [{"role": "user", "content": [
        {"type": "input_audio", "input_audio": {"data": base64.b64encode(mp3).decode(), "format": "mp3"}}]}]}, key, 180)
    return ((d.get("choices") or [{}])[0].get("message") or {}).get("content", "").strip()


def image(model: str, prompt: str, size: str, key: str, timeout: int = 300) -> list[bytes]:
    """请求 1 张；上游偶尔多给（也按张扣费），都交回来"""
    d = post("/images/generations", {"model": model, "prompt": prompt, "n": 1, "size": size,
                                     "response_format": "b64_json"}, key, timeout, tries=1)
    out = []
    for it in (d.get("data") or [])[:4]:
        if it.get("b64_json"):
            out.append(base64.b64decode(str(it["b64_json"]).split(";base64,", 1)[-1]))
        elif it.get("url"):
            with urllib.request.urlopen(urllib.request.Request(it["url"], headers={"User-Agent": UA}), timeout=60) as r:
                out.append(r.read())
    if not out:
        raise Unsure(f"返回里没有图片：{json.dumps(d, ensure_ascii=False)[:160]}")
    return out


def unit_price(model: str, fallback: float) -> float:
    """按次计费的模型现查 /api/pricing；查不到用 fallback"""
    try:
        req = urllib.request.Request(ORIGIN + "/api/pricing", headers={"User-Agent": UA, "Accept": "application/json"})
        with urllib.request.urlopen(req, timeout=8) as r:
            d = json.loads(r.read().decode("utf-8"))
        g = (d.get("group_ratio") or {}).get("default", 1)
        for m in d.get("data") or []:
            if m.get("model_name") == model and m.get("quota_type") == 1 and m.get("model_price"):
                return float(m["model_price"]) * g
    except Exception:  # noqa: BLE001
        pass
    return fallback


def ffmpeg() -> str:
    try:
        import imageio_ffmpeg
        return imageio_ffmpeg.get_ffmpeg_exe()
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"内置的音频工具没准备好（{e}），先运行 doctor") from None


# ---------------------------------------------------------------- 本机音频（用内置的 ffmpeg）

RATE = 24000


def to_pcm(src, rate: int = RATE) -> bytes:
    """音频文件路径或字节 → 16 位单声道 PCM"""
    ff = ffmpeg()
    if isinstance(src, (bytes, bytearray)):
        r = subprocess.run([ff, "-hide_banner", "-loglevel", "error", "-i", "pipe:0", "-f", "s16le", "-ac", "1",
                            "-ar", str(rate), "-"], input=bytes(src), capture_output=True)
    else:
        r = subprocess.run([ff, "-hide_banner", "-loglevel", "error", "-i", str(src), "-f", "s16le", "-ac", "1",
                            "-ar", str(rate), "-"], capture_output=True)
    if r.returncode or not r.stdout:
        raise hk.UserError(f"读不了这个音频：{r.stderr.decode('utf-8', 'replace')[-160:]}")
    return r.stdout


def silence(sec: float, rate: int = RATE) -> bytes:
    return b"\0\0" * int(rate * max(0.0, sec))


def seconds(pcm: bytes, rate: int = RATE) -> float:
    return len(pcm) / 2 / rate


def write_mp3(pcm: bytes, out: Path, rate: int = RATE, bitrate: str = "96k", af: str = "", out_rate: int = 0) -> Path:
    """PCM → mp3；af 是 ffmpeg 滤镜（如响度统一 loudnorm），out_rate 改采样率（有的喇叭只认 44100）"""
    cmd = [ffmpeg(), "-hide_banner", "-loglevel", "error", "-y", "-f", "s16le", "-ar", str(rate), "-ac", "1", "-i", "-"]
    if af:
        cmd += ["-af", af]
    if out_rate:
        cmd += ["-ar", str(out_rate)]
    cmd += ["-c:a", "libmp3lame", "-b:a", bitrate, str(out)]
    r = subprocess.run(cmd, input=pcm, capture_output=True)
    if r.returncode or not Path(out).exists():
        raise hk.UserError(f"生成 mp3 失败：{r.stderr.decode('utf-8', 'replace')[-200:]}")
    return Path(out)


def mmss(sec: float) -> str:
    return f"{int(sec // 60)}:{int(sec % 60):02d}"


def cached(root: Path, *parts: str) -> Path:
    """调过的结果按内容存一份（同样的内容再做不再扣费）"""
    import hashlib
    h = hashlib.sha1("|".join(parts).encode("utf-8")).hexdigest()[:16]
    return root / f"{h}.mp3"
