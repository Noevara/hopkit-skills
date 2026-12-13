#!/usr/bin/env python3
"""zhiyan-video-clip：AI 视频片段（MiniMax-H3，收费）。

子命令：
  doctor                    检查 Pillow、密钥、余额、保存位置
  frame  --prompt …         先出首帧图（文生视频用）：不加 --confirm 只报价；第一次只出 1 张样张
  make   --prompt … [--image 图]  生成视频：不传图是文生，1 张图是图生（照片活过来），2 张是首尾帧；不加 --confirm 只报价
  resume                    接着等没完成的任务、下载完成了还没下载的（不会重新提交、不重复扣费）
  list                      列出这个文件夹里生成过的片段和花费

所有文件和 costs.csv 存在 --out 指定的文件夹（默认当前文件夹下的「AI视频片段」，传内容包时存在内容包的 video/）。
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import zy_media as zm  # noqa: E402
import zy_spend as sp  # noqa: E402
import zy_video as zv  # noqa: E402

SKILL = "zhiyan-video-clip"
DEFAULT_DIR = "AI视频片段"
FRAME_MODELS = {  # 首帧图可用的模型：比例 → 尺寸，大概耗时
    "seedream-5.0": ({"9:16": "1440x2560", "16:9": "2560x1440", "1:1": "2048x2048", "3:4": "1728x2304",
                      "4:3": "2304x1728", "21:9": "3024x1296"}, "约 30 秒"),
    "nano-banana-2": ({"9:16": "768x1344", "16:9": "1344x768", "1:1": "1024x1024", "3:4": "864x1152",
                       "4:3": "1152x864", "21:9": "1536x672"}, "约 20 秒"),
}
DEFAULT_FRAME_MODEL = "seedream-5.0"
FRAME_RULE = "，电影感画面，画面里不要出现任何文字、字幕、logo、水印"
WAIT_LIMIT = 240  # 前台最多等 4 分钟，没完成就退出，之后用 resume 接着等
RETRY_WARN = 3  # 同一个描述做到第 3 次，提醒改描述或换首帧
STEP_VIDEO, STEP_FRAME = "视频", "首帧图"


def setup_stdout() -> None:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass


def out_dir(a) -> Path:
    if a.out:
        p = Path(a.out).expanduser().resolve()
        if (p / "draft.md").exists() or (p / "brief.md").exists():  # 内容包：存在 video/ 里，账本用内容包的
            p = p / "video"
    else:
        p = Path.cwd() / DEFAULT_DIR
    p.mkdir(parents=True, exist_ok=True)
    return p


def ledger_dir(folder: Path) -> Path:
    """内容包的 video/ 共用内容包根目录的 costs.csv。"""
    pack = folder.parent
    return pack if folder.name == "video" and ((pack / "draft.md").exists() or (pack / "brief.md").exists()) else folder


def need_key() -> str:
    key = sp.resolve_key()
    if not key:
        raise zm.UserError("没找到 Hopkit 密钥：在 Hopkit 控制台建一个，按技能说明配置好再来")
    return key


def show_balance(info: dict | None) -> None:
    if info:
        where = "这个密钥剩余额度" if info["scope"] == "key" else "账户余额"
        print(f"  {where}约 {sp.money(info['balance'])}")


def next_name(folder: Path, stem: str, ext: str) -> Path:
    k = 1
    while any((folder / f"{stem}-{k:02d}{e}").exists() for e in (ext, ".json", ".png", ".jpg", ".webp")):
        k += 1
    return folder / f"{stem}-{k:02d}{ext}"


def parse_note(note: str) -> dict:
    try:
        return json.loads(note) if note.startswith("{") else {}
    except ValueError:
        return {}


# ---------------------------------------------------------------- doctor

def cmd_doctor(a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    try:
        import PIL
        print(f"  ✓ Pillow {PIL.__version__}（处理本地照片）")
    except ImportError:
        ok = False
        print("  ✗ 没有 Pillow：请用技能说明里的完整命令运行，会自动准备环境")
    try:
        import pillow_heif  # noqa: F401
        print("  ✓ 能读 iPhone 的 HEIC 照片")
    except ImportError:
        print("  · 读不了 HEIC 照片：iPhone 照片请先导出为 JPG")
    key = sp.resolve_key()
    if key:
        info = sp.account(sp.BASE_URL, key)
        print(f"  ✓ Hopkit 密钥已配置（取自{sp.KEY_FROM}）")
        if info:
            show_balance(info)
        else:
            print("  · 查不到余额：可能是网络不通。生成视频要联网，Codex 沙箱不让联网时请对命令申请提权")
    else:
        ok = False
        print("  ✗ 没找到 Hopkit 密钥")
    print(f"  · 视频价格（{zv.PRICE_DATE}）：768P 每秒 ¥{zv.PRICE_PER_SECOND['768P']:.2f}、2K 每秒 "
          f"¥{zv.PRICE_PER_SECOND['2K']:.2f}，每个任务另加 ¥{zv.PRICE_PER_TASK:.2f}；默认 768P 5 秒 = "
          f"¥{zv.price(5, '768P'):.2f}")
    print(f"  · 默认保存到：{Path.cwd() / DEFAULT_DIR}（用 --out 换位置）")
    print("结论：" + ("可以生成。" if ok else "先按上面的 ✗ 处理。"))
    return 0 if ok else 1


# ---------------------------------------------------------------- frame（首帧图）

def cmd_frame(a) -> int:
    folder = out_dir(a)
    led = sp.Ledger(ledger_dir(folder), SKILL)
    model = a.model or DEFAULT_FRAME_MODEL
    if model not in FRAME_MODELS:
        raise zm.UserError(f"首帧图可以用：{'、'.join(FRAME_MODELS)}")
    sizes, eta = FRAME_MODELS[model]
    if a.ratio not in sizes:
        raise zm.UserError(f"比例可以是：{'、'.join(sizes)}")
    size = sizes[a.ratio]
    prompt = a.prompt.strip()
    if len(prompt) < 6:
        raise zm.UserError("--prompt 写具体一点：画面里有什么、什么风格、什么光线")
    if a.n > sp.MAX_PER_RUN:
        raise zm.UserError(f"一次最多 {sp.MAX_PER_RUN} 张；要更多先看看这几张")
    full = prompt + FRAME_RULE
    fps = [sp.fingerprint(model, full, size, str(i)) for i in range(1, a.n + 1)]
    base = led.path.parent
    have = {i: led.done_files(fp, base) for i, fp in enumerate(fps, 1)}
    sample = not have[1]
    want = [1] if sample else [i for i in range(1, a.n + 1) if not have[i]]
    print(f"保存到：{folder}")
    print(f"首帧图：{model}，{a.ratio}（{size}），每张{eta}")
    for i, fs in have.items():
        if fs:
            print(f"  第 {i} 张已有：{fs[-1]}（不再生成、不再扣费）")
    for i in want:
        last = led.last(fps[i - 1])
        if last and last["状态"] == sp.TIMEOUT and not a.retry:
            print(f"✗ 第 {i} 张上次{last['状态']}（{last['时间']}）。上游可能已经扣费，不会自动重来。")
            print("请本人到 Hopkit 控制台的「使用日志」看那次有没有扣费；确认要重新生成，原命令加 --retry。")
            return 3
    if not want:
        print("要的几张都已经有了，没有调用、没有扣费。")
        return 0
    if sample and a.n > 1:
        print(f"这个描述还没出过图：先出 1 张样张，本人看过满意，再用 --n {a.n} 出备选。")
    unit, src = sp.unit_price(model)
    if unit is None:
        raise zm.UserError(f"查不到 {model} 的价格，换一个模型")
    hi = unit * len(want)
    print(f"报价：{len(want)} 张 × {sp.money(unit)}（{src}）= {sp.money(hi)}")
    key = need_key()
    info = sp.account(sp.BASE_URL, key)
    if not a.confirm:
        show_balance(info)
        print("还没有生成，也没有扣费。请把报价告诉本人；本人同意后，原命令加 --confirm 运行。")
        return 0
    if not sp.check(hi, True, info):
        return 0
    made = []
    for i in want:
        fp = fps[i - 1]
        print(f"生成第 {i} 张…", flush=True)
        try:
            data, *more = sp.generate_images(model, full, size, key)
        except sp.SpendError as e:
            led.add(STEP_FRAME, model, 1, unit, e.status, "", fp, str(e))
            print(f"✗ 第 {i} 张{e.status}：{e}")
            if e.status == sp.TIMEOUT:
                print("上游可能已经扣费，不自动重来。请本人到 Hopkit 控制台「使用日志」看看；要重来加 --retry。")
            break
        f = next_name(folder, "首帧", sp.image_ext(data))
        f.write_bytes(data)
        rel = os.path.relpath(f, base)
        led.add(STEP_FRAME, model, 1, unit, sp.OK, rel, fp, prompt[:60])
        made.append(f)
        print(f"  ✓ {f}")
        sp.keep_extras(more, lambda k, ext: next_name(folder, "首帧", ext), led, STEP_FRAME, model, unit, fp, base, prompt[:60])
    report_spent(key, info, led, bool(made))
    if made:
        print("用看图工具打开给本人看。满意就用它生成视频：")
        print(f'  make --image "{made[0]}" --prompt "动作和镜头描述" ...')
        if sample:
            print("这是样张。不满意就改描述重出；想多几张备选，原命令加 --n 2～4 --confirm。")
    return 0 if made else 1


def report_spent(key: str, info: dict | None, led: sp.Ledger, expect: bool) -> None:
    used = sp.spent(sp.BASE_URL, key, info, expect=expect)
    ok, to = led.total()
    if used is not None:
        print(f"这次实际扣费 {sp.money(used)}（按平台记账）。")
    print(f"这个文件夹累计记账 {sp.money(ok)}" + (f"，另有超时可能扣了的 {sp.money(to)}" if to else "")
          + f"，明细在 {led.path}。")


# ---------------------------------------------------------------- make（视频）

def video_rows(led: sp.Ledger, fp: str | None = None) -> list[dict]:
    return [r for r in led.rows() if r.get("步骤") == STEP_VIDEO and (fp is None or r.get("指纹") == fp)]


def pending(led: sp.Ledger) -> list[dict]:
    """提交了、还没有结果（成功 / 失败）的任务。"""
    rows = video_rows(led)
    done = {parse_note(r.get("说明", "")).get("task") for r in rows if r.get("状态") != zv.SUBMITTED}
    out = []
    for r in rows:
        n = parse_note(r.get("说明", ""))
        if r.get("状态") == zv.SUBMITTED and n.get("task") and n["task"] not in done:
            out.append({**r, "_note": n})
    return out


def cmd_make(a) -> int:
    folder = out_dir(a)
    led = sp.Ledger(ledger_dir(folder), SKILL)
    base = led.path.parent
    prompt = (a.prompt or "").strip()
    images = a.image or []
    if len(images) > zv.MAX_IMAGES:
        raise zm.UserError("最多 2 张图：第 1 张是首帧，第 2 张是尾帧")
    if not prompt and not images:
        raise zm.UserError("要写 --prompt（画面和动作），或者给 --image")
    if not images and len(prompt) < 6:
        raise zm.UserError("--prompt 写具体一点：主体、动作、镜头怎么动、光线和风格")
    if not zv.MIN_SECONDS <= a.duration <= zv.MAX_SECONDS:
        raise zm.UserError(f"时长要在 {zv.MIN_SECONDS}–{zv.MAX_SECONDS} 秒之间（整数）")
    res = a.resolution.upper()
    res = "768P" if res == "768" else res
    if res not in zv.RESOLUTIONS:
        raise zm.UserError("清晰度只能是 768P 或 2K")
    ratio = a.ratio
    if ratio and ratio not in zv.RATIOS:
        raise zm.UserError(f"比例可以是：{'、'.join(zv.RATIOS)}")
    if not images and not ratio:
        ratio = "9:16"
    mode = ("首尾帧" if len(images) == 2 else "图生视频") if images else "文生视频"

    # 本地图片先检查、压缩（还没联网，不扣费）
    sent, infos = [], []
    for src in images:
        try:
            uri, info = zv.prepare_image(src)
        except zv.ImageError as e:
            raise zm.UserError(str(e)) from None
        sent.append(uri)
        infos.append(info)
    fp = sp.fingerprint(zv.MODEL, prompt, *[zv.image_id(s) for s in images], str(a.duration), res, ratio or "跟随图片")

    print(f"保存到：{folder}")
    print(f"模式：{mode}；{a.duration} 秒，{res}，比例 {ratio or '跟随图片'}")
    for i, info in enumerate(infos):
        role = "首帧" if i == 0 else "尾帧"
        if info["kind"] == "本地":
            w0, h0 = info["orig"]
            w, h = info["size"]
            note = f"（压缩到 {w}×{h}，{info['kb']} KB）" if (w, h) != (w0, h0) else f"（{info['kb']} KB）"
            print(f"  {role}：{info['src']}，{w0}×{h0}{note}")
        else:
            print(f"  {role}：{info['src']}")
    if len(infos) == 2 and all(zv.aspect(i) for i in infos):
        r1, r2 = zv.aspect(infos[0]), zv.aspect(infos[1])
        if abs(r1 - r2) / r1 > 0.05:
            print("  ⚠ 首帧和尾帧的长宽比不一样，生成的画面可能被拉伸或裁切；最好用同样比例的两张图")
    if ratio and images:
        print("  · 传了图又指定了比例：画面会按指定比例裁切；不写 --ratio 就跟随首帧")
    if prompt:
        print(f"  描述：{prompt}")

    # 已经做过 / 正在做
    rows = video_rows(led, fp)
    done = [r for r in rows if r.get("状态") == sp.OK and r.get("文件") and (base / r["文件"]).exists()]
    running = [p for p in pending(led) if p.get("指纹") == fp]
    if running:
        print(f"这个视频已经提交过（{running[-1]['时间']}），还在生成：直接接着等，不重新提交、不再扣费。")
        key = need_key()
        return finish(led, running[-1], key, None, folder)
    if done and not a.retry:
        print(f"同样的视频已经有了：{base / done[-1]['文件']}（没有调用、没有扣费）。")
        print("想对同一个描述再抽一次，请本人确认再花一次钱后，原命令加 --retry。")
        return 0
    last = rows[-1] if rows else None
    if last and last.get("状态") == sp.TIMEOUT and not a.retry:
        print(f"✗ 上次提交{last['状态']}（{last['时间']}）。可能已经提交并扣费，不会自动重来。")
        print("请本人到 Hopkit 控制台的「使用日志」看那次有没有扣费；确认要重新生成，原命令加 --retry。")
        return 3
    tries = len([r for r in rows if r.get("状态") in (sp.OK, sp.TIMEOUT)]) + 1
    if done and a.retry:
        print(f"这是同一个描述的第 {tries} 次。")
    if tries >= RETRY_WARN:
        print("  ⚠ 同一个描述已经做了好几次。再抽效果多半差不多：建议改描述（动作更小、镜头更简单），"
              "或者先用 frame 换一张首帧。")

    hi = zv.price(a.duration, res, len(images))
    print(f"报价：{zv.price_text(a.duration, res, len(images))}（{zv.PRICE_DATE} 价格，以实际扣费为准）")
    if res != "768P" or a.duration > 6:
        base_price = zv.price(5, "768P")
        print(f"  ⚠ 是默认 768P 5 秒（¥{base_price:.2f}）的 {hi / base_price:.1f} 倍，请单独跟本人说清楚价格")
    key = need_key()
    info = sp.account(sp.BASE_URL, key)
    if not a.confirm:
        show_balance(info)
        print("还没有生成，也没有扣费。请把模式、时长、清晰度和报价告诉本人；本人同意后，原命令加 --confirm 运行。")
        return 0
    if not sp.check(hi, True, info):
        return 0

    payload = {"model": zv.MODEL, "prompt": prompt, "duration": a.duration, "metadata": {"resolution": res}}
    if ratio:
        payload["metadata"]["ratio"] = ratio
    if sent:
        payload["images"] = sent
    print("提交任务…", flush=True)
    try:
        tid = zv.submit(payload, key)
    except sp.SpendError as e:
        led.add(STEP_VIDEO, zv.MODEL, 1, hi, e.status, "", fp, str(e)[:200])
        print(f"✗ 提交{e.status}：{e}")
        if e.status == sp.TIMEOUT:
            print("可能已经提交并扣费，不自动重来。请本人到 Hopkit 控制台「使用日志」看看；确认没扣费再加 --retry。")
        return 1
    note = {"task": tid, "mode": mode, "seconds": a.duration, "res": res, "ratio": ratio or "跟随图片",
            "images": [i["src"] for i in infos], "prompt": prompt}
    led.add(STEP_VIDEO, zv.MODEL, 1, hi, zv.SUBMITTED, "", fp, json.dumps(note, ensure_ascii=False))
    print(f"  已提交，任务 {tid}（已记账；中途断了运行 resume 接着等，不会重新扣费）")
    row = pending(led)[-1]
    return finish(led, row, key, info, folder)


def recorded(led: sp.Ledger, tid: str, folder: Path) -> bool:
    """这个任务是不是已经被别的窗口记了结果；是就告诉本人文件在哪。"""
    for r in video_rows(led):
        if r.get("状态") != zv.SUBMITTED and parse_note(r.get("说明", "")).get("task") == tid:
            if r.get("文件"):
                print(f"  ✓ 这个任务已经下载好了：{led.path.parent / r['文件']}（没有重复下载、没有重复记账）")
            else:
                print(f"  这个任务已经有结果了（{r.get('状态')}），见 {led.path}")
            return True
    return False


def finish(led: sp.Ledger, row: dict, key: str, info: dict | None, folder: Path) -> int:
    """等一个已提交的任务，完成后下载、记账。"""
    note = row["_note"]
    tid = note["task"]
    unit = float(row.get("单价") or 0)
    print(f"等待生成（通常 30–60 秒，每 10 秒查一次，最多等 {WAIT_LIMIT // 60} 分钟）…", flush=True)
    try:
        t = zv.wait(tid, key, WAIT_LIMIT)
    except sp.SpendError as e:
        print(f"✗ {e}")
        return 1
    st = t.get("status")
    # make 和 resume 可能同时在等同一个任务（Codex 会在 make 还没返回时又跑 resume），先到的记账，后到的不再下载、不再记账
    if st in ("SUCCESS", "FAILURE") and recorded(led, tid, folder):
        return 0
    if st not in ("SUCCESS", "FAILURE"):
        print(f"还没生成完（{zv.status_text(str(st))}）。任务已记账，过一两分钟运行 resume 接着等，不会重新扣费。")
        return 2
    if st == "FAILURE":
        reason = t.get("fail_reason") or "没有给出原因"
        led.add(STEP_VIDEO, zv.MODEL, 1, unit, sp.FAILED, "", row["指纹"],
                json.dumps({"task": tid, "reason": str(reason)[:200]}, ensure_ascii=False))
        print(f"✗ 生成失败：{reason}")
        print("失败的任务一般会退回预扣的费用，请到 Hopkit 控制台「使用日志」核对。")
        print("常见原因：描述里有敏感内容、照片里的人脸不清楚或是名人。改描述或换图后再试。")
        return 1
    url = t.get("result_url")
    if not url:
        print(f"✗ 任务完成了，但没拿到视频链接：{json.dumps(t, ensure_ascii=False)[:200]}")
        return 1
    stem = "片段-" + dt.datetime.now().strftime("%m%d")
    f = next_name(folder, stem, ".mp4")
    try:
        zv.download(url, f)
    except OSError as e:
        print(f"✗ {e}。视频还在平台上，运行 resume 再下载一次（不扣费）。链接有时效，请尽快。")
        return 1
    if recorded(led, tid, folder):
        f.unlink(missing_ok=True)
        return 0
    base = led.path.parent
    rel = os.path.relpath(f, base)
    meta ={**note, "file": f.name, "price": unit, "made": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "ai_label": "AI 生成（MiniMax-H3）"}
    f.with_suffix(".json").write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
    led.add(STEP_VIDEO, zv.MODEL, 1, unit, sp.OK, rel, row["指纹"], json.dumps({"task": tid}, ensure_ascii=False))
    print(f"  ✓ {f}")
    if info is not None:
        report_spent(key, info, led, True)
    else:
        ok, to = led.total()
        print(f"这个文件夹累计记账 {sp.money(ok)}，明细在 {led.path}。")
    print("请本人打开看一遍。发布时按平台要求标注「AI 生成」。")
    return 0


# ---------------------------------------------------------------- resume / list

def cmd_resume(a) -> int:
    folder = out_dir(a)
    led = sp.Ledger(ledger_dir(folder), SKILL)
    todo = pending(led)
    if not todo:
        print(f"{led.path.parent} 里没有还在生成的任务。")
        return 0
    key = need_key()
    code = 0
    for r in todo:
        n = r["_note"]
        print(f"任务 {n['task']}（{r['时间']} 提交，{n.get('mode', '')} {n.get('seconds', '')} 秒）")
        code = max(code, finish(led, r, key, None, folder))
    return code


def cmd_list(a) -> int:
    folder = out_dir(a)
    led = sp.Ledger(ledger_dir(folder), SKILL)
    rows = [r for r in led.rows() if r.get("技能") == SKILL]
    if not rows:
        print(f"{led.path.parent} 里还没有生成记录。")
        return 0
    for r in rows:
        n = parse_note(r.get("说明", ""))
        what = r.get("文件") or n.get("task") or r.get("说明", "")[:40]
        print(f"{r['时间']}  {r['步骤']}  {r['状态']}  ¥{float(r.get('金额') or 0):.2f}  {what}")
    ok, to = led.total()
    run = pending(led)
    print(f"累计记账 {sp.money(ok)}" + (f"，超时可能扣了的 {sp.money(to)}" if to else "")
          + (f"；还有 {len(run)} 个在生成，运行 resume 接着等" if run else ""))
    return 0


# ---------------------------------------------------------------- cli

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="video_clip.py", description="AI 视频片段（MiniMax-H3）")
    sub = p.add_subparsers(dest="command", required=True)
    s = sub.add_parser("doctor", help="检查环境、密钥、余额")
    s = sub.add_parser("frame", help="出首帧图（收费）")
    s.add_argument("--prompt", required=True, help="画面描述")
    s.add_argument("--ratio", default="9:16", help="9:16（默认）/ 16:9 / 1:1 / 3:4 / 4:3 / 21:9")
    s.add_argument("--model", help=f"{' / '.join(FRAME_MODELS)}，默认 {DEFAULT_FRAME_MODEL}")
    s.add_argument("--n", type=int, default=1, help="要几张（第一次只出 1 张样张）")
    s.add_argument("--confirm", action="store_true", help="本人同意报价后加上")
    s.add_argument("--retry", action="store_true", help="上次超时、本人看过使用日志后，确认要重新生成")
    s = sub.add_parser("make", help="生成视频（收费）")
    s.add_argument("--prompt", default="", help="画面、动作、镜头描述")
    s.add_argument("--image", action="append", help="首帧图（再写一次是尾帧）：本地图片或公网链接")
    s.add_argument("--duration", type=int, default=5, help="秒数 4–15，默认 5")
    s.add_argument("--resolution", default="768P", help="768P（默认）或 2K")
    s.add_argument("--ratio", help="不传图默认 9:16；传了图默认跟随图片")
    s.add_argument("--confirm", action="store_true", help="本人同意报价后加上")
    s.add_argument("--retry", action="store_true", help="同一个视频本人确认再花一次钱重新生成")
    sub.add_parser("resume", help="接着等没完成的任务、补下载")
    sub.add_parser("list", help="列出生成记录和花费")
    for name, sp_ in sub.choices.items():
        if name != "doctor":
            sp_.add_argument("--out", help="保存文件夹（默认当前文件夹下的「AI视频片段」；内容包存在 video/）")
    return p


def main(argv: list[str] | None = None) -> int:
    setup_stdout()
    a = build_parser().parse_args(argv)
    fn = {"doctor": cmd_doctor, "frame": cmd_frame, "make": cmd_make, "resume": cmd_resume, "list": cmd_list}[a.command]
    try:
        return fn(a)
    except zm.UserError as e:
        print(f"错误：{e}", file=sys.stderr)
        return 1
    except KeyboardInterrupt:
        print("\n中断了。已提交的任务记在账本里，运行 resume 接着等，不会重新扣费。")
        return 130


if __name__ == "__main__":
    sys.exit(main())
