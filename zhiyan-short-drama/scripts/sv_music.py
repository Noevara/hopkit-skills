"""背景音乐（Suno，收费）：提交、查进度、下载。

平台接口（在根路径，不在 /v1 下）：
  POST /suno/submit/music {gpt_description_prompt, make_instrumental, mv} → {code, data: task_id}
  GET  /suno/fetch/{task_id} → {code, data: {status, fail_reason, progress, data: [{audio_url, title, ...}]}}
一次出 2 首，按首计费（¥0.49 / 首）。
"""
from __future__ import annotations

import json
import socket
import time
import urllib.error
import urllib.request

import zy_spend as sp

MODEL = "suno_music"
PRICE_PER_CLIP = 0.49
CLIPS = 2
PRICE = round(PRICE_PER_CLIP * CLIPS, 2)
PRICE_DATE = "2026-10-28"
MV = ""  # 空 = 用平台默认版本
POLL = 10


def _req(method: str, path: str, key: str, payload: dict | None = None, timeout: int = 60) -> dict:
    data = json.dumps(payload).encode("utf-8") if payload is not None else None
    req = urllib.request.Request(sp.origin() + path, data=data, method=method, headers={
        "Content-Type": "application/json", "Authorization": f"Bearer {key}", "User-Agent": sp.UA})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return json.loads(r.read().decode("utf-8"))


def submit(prompt: str, key: str) -> str:
    body = {"gpt_description_prompt": prompt, "make_instrumental": True}
    if MV:
        body["mv"] = MV
    try:
        d = _req("POST", "/suno/submit/music", key, body, timeout=90)
    except urllib.error.HTTPError as e:
        msg = sp.error_text(e)
        if e.code in (502, 504):
            raise sp.SpendError(f"模型服务响应超时（{e.code}）", sp.TIMEOUT) from None
        if e.code == 402 or "quota" in msg.lower() or "余额" in msg:
            raise sp.SpendError("余额不足，请先充值") from None
        raise sp.SpendError(f"提交失败（{e.code}）：{msg}") from None
    except (TimeoutError, socket.timeout, ConnectionError):
        raise sp.SpendError("提交后没等到返回", sp.TIMEOUT) from None
    except urllib.error.URLError as e:
        raise sp.SpendError(f"连不上模型服务：{e.reason}") from None
    tid = d.get("data") if isinstance(d.get("data"), str) else (d.get("data") or {}).get("task_id")
    if d.get("code") not in ("success", 200, None) or not tid:
        raise sp.SpendError(f"提交失败：{d.get('message') or json.dumps(d, ensure_ascii=False)[:160]}")
    return tid


def query(tid: str, key: str) -> dict:
    try:
        d = _req("GET", f"/suno/fetch/{tid}", key, timeout=30)
    except urllib.error.HTTPError as e:
        if e.code in (429, 500, 502, 503, 504):
            raise OSError(f"模型服务暂时没响应（{e.code}）") from None
        raise sp.SpendError(f"查不到任务 {tid}（{e.code}）：{sp.error_text(e)}") from None
    except (TimeoutError, socket.timeout, urllib.error.URLError, ValueError) as e:
        raise OSError(f"网络问题：{getattr(e, 'reason', e)}") from None
    return d.get("data") if isinstance(d.get("data"), dict) else {}


def wait(tid: str, key: str, limit: int, say=print) -> dict:
    end, last, shown = time.monotonic() + limit, {}, ""
    while True:
        try:
            last = query(tid, key)
        except OSError as e:
            say(f"  查询失败（{e}），稍后再查…")
        st = str(last.get("status") or "")
        clips = [c for c in last.get("data") or [] if isinstance(c, dict) and c.get("audio_url")]
        if st == "FAILURE" or (st == "SUCCESS" and clips):
            return last
        line = f"  {'生成中' if st in ('IN_PROGRESS', 'SUCCESS') else '排队中'} {last.get('progress') or ''}".rstrip()
        if line != shown:
            say(line)
            shown = line
        if time.monotonic() + POLL > end:
            return last
        time.sleep(POLL)


def clips_of(task: dict) -> list[dict]:
    return [c for c in task.get("data") or [] if isinstance(c, dict) and c.get("audio_url")]
