"""AI 短剧动态镜头（Seedance）：分批提交（同时最多 3 个）、等待、下载；中途断了用 resume 接着等，不重新扣费。"""
from __future__ import annotations

import json
import time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import dr_base as b
import zy_seedance as sd
import zy_spend as sp
import zy_video as zv

WORKERS = 3
WAIT = 900          # 前台每批最多等 15 分钟（一段一般 2–3.5 分钟）
WAIT_429 = 60


def submit_one(j: dict, res: str, ratio: str, key: str) -> str:
    try:
        ref, _ = zv.prepare_image(str(j["key"]))
    except zv.ImageError as e:
        raise sp.SpendError(str(e)) from None
    body = sd.body(j["prompt"], j["seconds"], res, ratio, refs=[ref], audios=j["audios"], audio=j["audio"])
    return sd.submit(body, key)


def finish(series, led: sp.Ledger, row: dict, key: str, limit: int = WAIT, say=print) -> str:
    """等一个已提交的任务、下载。返回 成功 / 失败 / 还在生成 / 下载失败。"""
    note = row["_note"]
    tid, label = note["task"], note.get("label", "")
    out = series.root / note["file"]
    try:
        t = sd.wait(tid, key, limit, say=lambda *a, **k: None)
    except sp.SpendError as e:
        say(f"  ✗ {label}：{e}")
        return "失败"
    if any(b.parse_note(r.get("说明", "")).get("task") == tid and r.get("状态") != zv.SUBMITTED
           for r in b.task_rows(led, b.STEP_MOTION)):
        say(f"  · {label}：别的窗口已经记过结果，见 costs.csv")
        return "成功" if out.exists() else "失败"
    price = float(row.get("单价") or 0)
    if t.get("status") == "FAILURE":
        why = sd.reason(t.get("fail_reason"))
        led.add(b.STEP_MOTION, sd.MODEL, 1, price, sp.FAILED, "", row["指纹"],
                json.dumps({"task": tid, "label": label, "reason": str(t.get("fail_reason"))[:200]}, ensure_ascii=False))
        say(f"  ✗ {label}：生成失败——{why}（失败的不扣费，可到使用日志核对）")
        return "失败"
    url = sd.result_url(t)
    if t.get("status") != "SUCCESS" or not url:
        say(f"  · {label}：还在生成（{zv.status_text(str(t.get('status') or ''))}），稍后 resume 接着等，不会重新扣费")
        return "还在生成"
    out.parent.mkdir(parents=True, exist_ok=True)
    try:
        sd.download(url, out, key)
    except OSError as e:
        say(f"  ✗ {label}：{e}。运行 resume 再下载（不扣费），链接有时效，请尽快")
        return "下载失败"
    led.add(b.STEP_MOTION, sd.MODEL, 1, price, sp.OK, b.rel(series, out), row["指纹"],
            json.dumps({"task": tid, "label": label, "seconds": note.get("seconds")}, ensure_ascii=False))
    say(f"  ✓ {label}：{out.name}")
    return "成功"


def run(series, led: sp.Ledger, jobs: list[dict], res: str, key: str, workers: int = WORKERS) -> dict:
    """jobs 见 dr_base.motion_job。返回各结果的个数。"""
    count = {"成功": 0, "失败": 0, "还在生成": 0, "下载失败": 0}
    queue = list(jobs)
    tries_429: dict[str, int] = {}
    while queue:
        batch, queue = queue[:workers], queue[workers:]
        rows = []
        for j in batch:
            label = b.tag(j["shot"].no)
            # 账本记按 token 公式算的价（实测和平台扣费一致）；报价另留 8% 余量
            price = sd.price(j["seconds"], res)
            try:
                tid = submit_one(j, res, series.ratio, key)
            except sp.SpendError as e:
                if "429" in str(e) and tries_429.get(j["fp"], 0) < 2:
                    tries_429[j["fp"]] = tries_429.get(j["fp"], 0) + 1
                    queue.append(j)
                    print(f"  · {label}：请求太频繁（429，没有扣费），等 {WAIT_429} 秒后只补这一个", flush=True)
                    time.sleep(WAIT_429)
                    continue
                led.add(b.STEP_MOTION, sd.MODEL, 1, price, e.status, "", j["fp"], f"{label}｜{sd.reason(str(e))}"[:200])
                print(f"  ✗ {label}：提交{e.status}——{sd.reason(str(e))}", flush=True)
                count["失败"] += 1
                continue
            note = {"task": tid, "label": label, "file": b.rel(series, j["clip"]), "seconds": j["seconds"]}
            led.add(b.STEP_MOTION, sd.MODEL, 1, price, zv.SUBMITTED, "", j["fp"], json.dumps(note, ensure_ascii=False))
            rows.append({"指纹": j["fp"], "单价": f"{price:.2f}", "_note": note})
            print(f"  已提交 {label}（{j['seconds']} 秒，任务已记账；断了用 resume 接着等）", flush=True)
        if not rows:
            continue
        print(f"等这一批 {len(rows)} 段生成（一段一般 2–4 分钟，最多等 {WAIT // 60} 分钟）…", flush=True)
        with ThreadPoolExecutor(max_workers=len(rows)) as ex:
            for r in ex.map(lambda r: finish(series, led, r, key), rows):
                count[r] += 1
    return count


def resume(series, led: sp.Ledger, key: str) -> dict:
    rows = b.pending(led, b.STEP_MOTION)
    count = {"成功": 0, "失败": 0, "还在生成": 0, "下载失败": 0}
    if not rows:
        return count
    print(f"接着等 {len(rows)} 段动态镜头…", flush=True)
    with ThreadPoolExecutor(max_workers=min(len(rows), 6)) as ex:
        for r in ex.map(lambda r: finish(series, led, r, key), rows):
            count[r] += 1
    return count


def clip_ok(p: Path) -> bool:
    return p.exists() and p.stat().st_size > 1024
