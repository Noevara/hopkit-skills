"""AI 短剧出图（Seedream 5.0，带参考图）：并发 2；524 先核对这个密钥的累计花费，确认没扣费才自动重试一次。
上游偶尔请求 1 张给 2 张、按张扣费：多给的存到同一文件夹的「多给的/」里（不顶替要出的那张），单独记账。"""
from __future__ import annotations

import base64
import time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import dr_base as b
import zy_spend as sp
import zy_video as zv

WORKERS = 2


EXTRA_DIR = "多给的"


def generate(prompt: str, refs: list[Path], size: str, key: str) -> list[bytes]:
    payload = {"model": b.IMAGE_MODEL, "prompt": prompt, "n": 1, "size": size, "response_format": "b64_json",
               "watermark": False, "sequential_image_generation": "disabled"}
    if refs:
        try:
            payload["image"] = [zv.prepare_image(str(p))[0] for p in refs]
        except zv.ImageError as e:
            raise sp.SpendError(str(e)) from None
    d = sp._post("/images/generations", payload, key, timeout=300)
    items = [x for x in (d.get("data") or []) if isinstance(x, dict) and x.get("b64_json")][:sp.MAX_PER_RUN]
    if items:
        return [base64.b64decode(x["b64_json"]) for x in items]
    raise sp.SpendError(f"返回里没有图片：{str(d)[:160]}", sp.TIMEOUT)


def extra_path(out: Path) -> Path:
    d = out.parent / EXTRA_DIR
    f, k = d / out.name, 2
    while f.exists():
        f, k = d / f"{out.stem}-{k}{out.suffix}", k + 1
    return f


def is_524(e: Exception) -> bool:
    return "（524）" in str(e)


def run(jobs: list[dict], key: str, led: sp.Ledger, series, step: str) -> tuple[int, int]:
    """jobs: [{prompt, refs, size, fp, out, label}]。成功写文件并记账。返回 (成功数, 失败数)。"""
    before = sp.account(sp.BASE_URL, key)

    def one(j):
        t = time.monotonic()
        try:
            data, *more = generate(j["prompt"], j["refs"], j["size"], key)
            b.save_jpeg(data, j["out"])
            j["extras"] = []
            for x in more:
                try:
                    f = extra_path(j["out"])
                    b.save_jpeg(x, f)
                    j["extras"].append(f)
                except OSError:  # 多给的存不下不影响要出的那张；账照记（上游已扣）
                    j["extras"].append(None)
            return j, None, time.monotonic() - t
        except (sp.SpendError, OSError) as e:
            err = e if isinstance(e, sp.SpendError) else sp.SpendError(f"图片保存失败：{e}")
            return j, err, time.monotonic() - t

    made, retry = 0, []
    fails = 0

    def record(results):
        nonlocal made, fails
        for j, err, sec in results:
            if err is None:
                led.add(step, b.IMAGE_MODEL, 1, b.IMAGE_PRICE, sp.OK, b.rel(series, j["out"]), j["fp"], j["label"])
                made += 1
                print(f"  ✓ {j['label']}：{j['out'].name}（{sec:.0f} 秒）", flush=True)
                for k, f in enumerate(j.get("extras") or [], 1):
                    led.add(step, b.IMAGE_MODEL, 1, b.IMAGE_PRICE, sp.OK, b.rel(series, f) if f else "",
                            sp.fingerprint(j["fp"], "多给", str(k)), f"{sp.EXTRA_NOTE}｜{j['label']}"[:200])
                    made += 1
                    print(f"  + {j['label']}：{EXTRA_DIR}/{f.name if f else '（没存下）'}（{sp.EXTRA_NOTE}，留给本人挑；"
                          "更喜欢这张就拿它替换同名图）", flush=True)
            elif is_524(err) and not j.get("_retried"):
                retry.append(j)
                print(f"  · {j['label']}：模型服务繁忙（524），核对没扣费后自动重试一次", flush=True)
            else:
                led.add(step, b.IMAGE_MODEL, 1, b.IMAGE_PRICE, err.status, "", j["fp"], f"{j['label']}｜{err}"[:200])
                fails += 1
                print(f"  ✗ {j['label']}：{err.status}：{err}", flush=True)

    print(f"出图中（一张约 1–2 分钟，同时出 {WORKERS} 张）…", flush=True)
    with ThreadPoolExecutor(max_workers=WORKERS) as ex:
        record(list(ex.map(one, jobs)))
    if retry:
        time.sleep(6)  # 平台记账有几秒延迟
        now = sp.account(sp.BASE_URL, key)
        charged = None if not (before and now) else now["key_used"] - before["key_used"]
        if charged is not None and charged < (made + 0.5) * b.IMAGE_PRICE:
            for j in retry:
                j["_retried"] = True
            record([one(j) for j in retry])
        else:
            for j in retry:
                led.add(step, b.IMAGE_MODEL, 1, b.IMAGE_PRICE, sp.TIMEOUT, "", j["fp"], f"{j['label']}｜524")
                fails += 1
                print(f"  ✗ {j['label']}：524，核对不了是否扣费，没有自动重试（本人看使用日志后再加 --retry）")
    return made, fails
