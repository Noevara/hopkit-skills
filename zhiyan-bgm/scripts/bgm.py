#!/usr/bin/env python3
"""zhiyan-bgm：AI 配乐（Suno，收费）+ 给已有视频混音（本机，免费）。

子命令：
  doctor               检查音视频工具、密钥、余额
  make  --style …      生成 2 首纯音乐：不加 --confirm 只报价
  mix   --video …      把音乐混进视频：按视频长度截断、淡入淡出，人声响时音乐自动让开；本机做，不扣费
  resume               接着等没完成的任务、补下载（不会重新提交、不重复扣费）
  list                 列出这个文件夹里的配乐、混好的视频和花费

音乐、成片和 costs.csv 存在 --out 指定的文件夹（默认当前文件夹下的「AI配乐」，传内容包时存在内容包的 video/）。
"""
from __future__ import annotations

import argparse
import contextlib
import datetime as dt
import json
import os
import re
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import sv_music as sm  # noqa: E402
import zy_media as zm  # noqa: E402
import zy_spend as sp  # noqa: E402
import zy_video as zv  # noqa: E402

SKILL = "zhiyan-bgm"
DEFAULT_DIR = "AI配乐"
DEFAULT_STYLE = "轻快温暖的纯音乐，适合知识分享类短视频做背景，节奏平稳不抢戏，没有人声"
STEP = "配乐"
STYLE_MAX = 200
WAIT_LIMIT = 300  # 前台最多等 5 分钟，没完成就退出，之后用 resume 接着等
AUDIO_EXT = {".mp3", ".wav", ".m4a", ".aac", ".flac", ".ogg"}
VIDEO_EXT = {".mp4", ".mov", ".m4v", ".mkv", ".webm", ".avi"}
VOL_UNDER_SOUND, VOL_ALONE = 16, 70  # 音乐音量（%）：视频有声音时垫在下面；视频没声音时当主角
SILENT_DB = -45.0  # 比这还小算没有声音（AI 片段有时带一条几乎听不见的音轨）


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


def parse_note(note: str) -> dict:
    try:
        return json.loads(note) if note.startswith("{") else {}
    except ValueError:
        return {}


@contextlib.contextmanager
def single_run(folder: Path):
    """同一个文件夹只跑一个收费命令。锁是操作系统的，进程被杀自动释放。"""
    f = open(folder / ".bgm.lock", "a+b")
    try:
        try:
            if os.name == "nt":
                import msvcrt
                f.seek(0)
                msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl
                fcntl.flock(f.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError:
            raise zm.UserError("这个文件夹里有别的配乐命令在跑，等它结束再来（不用重新提交）。") from None
        yield
    finally:
        f.close()


# ---------------------------------------------------------------- 音视频工具

def ffmpeg_exe() -> str:
    try:
        import imageio_ffmpeg
        return imageio_ffmpeg.get_ffmpeg_exe()
    except Exception as e:  # noqa: BLE001
        raise zm.UserError(f"内置的音视频工具没有准备好（{e}），请用技能说明里的完整命令运行") from None


def _ff(*args: str) -> subprocess.CompletedProcess:
    return subprocess.run([ffmpeg_exe(), "-nostdin", "-hide_banner", *args], capture_output=True, text=True,
                          encoding="utf-8", errors="replace")


def probe(f: Path) -> dict:
    """时长、有没有画面、声音是不是单声道。"""
    r = _ff("-i", str(f)).stderr
    m = re.search(r"Duration: (\d+):(\d+):([\d.]+)", r)
    audio = re.search(r"Stream #.*?Audio: (.*)", r)
    return {"sec": int(m[1]) * 3600 + int(m[2]) * 60 + float(m[3]) if m else 0.0, "video": bool(re.search(r"Stream #.*?Video: ", r)),
            "audio": bool(audio), "mono": bool(audio and re.search(r"\bmono\b", audio[1]))}


def mean_db(f: Path) -> float:
    m = re.search(r"mean_volume: (-?[\d.]+) dB", _ff("-i", str(f), "-map", "0:a:0", "-af", "volumedetect", "-f", "null", "-").stderr)
    return float(m[1]) if m else -999.0


def mix_filter(dur: float, vol: float, keep: bool, mono: bool) -> str:
    """音乐按视频长度截断、淡入淡出；保留原声时人声响音乐就让开，原声音量不变。"""
    st = "aformat=sample_rates=44100:channel_layouts=stereo"
    fade_in, fade_out = min(1.0, dur / 4), min(2.0, dur / 3)
    music = (f"[1:a:0]aresample=44100,{st},volume={vol:.3f},atrim=duration={dur:.3f},"
             f"afade=t=in:d={fade_in:.3f},afade=t=out:st={dur - fade_out:.3f}:d={fade_out:.3f}")
    limit = "alimiter=limit=0.95:level=disabled"
    if not keep:
        return f"{music},{limit}[a]"
    # 单声道直接转立体声会小 3 dB，原声要两边都原样
    src = "aformat=sample_rates=44100:channel_layouts=mono,pan=stereo|c0=c0|c1=c0" if mono else st
    return (f"[0:a:0]aresample=44100,{src},apad,atrim=duration={dur:.3f},asplit=2[nv][sc];"
            f"{music}[bg];"
            f"[bg][sc]sidechaincompress=threshold=0.03:ratio=6:attack=20:release=400[duck];"
            f"[nv][duck]amix=inputs=2:duration=first:normalize=0,{limit}[a]")


# ---------------------------------------------------------------- doctor

def cmd_doctor(a) -> int:
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    try:
        ffmpeg_exe()
        print("  ✓ 音视频工具（自带，不用另装 ffmpeg）")
    except zm.UserError as e:
        ok = False
        print(f"  ✗ {e}")
    key = sp.resolve_key()
    if key:
        info = sp.account(sp.BASE_URL, key)
        print(f"  ✓ Hopkit 密钥已配置（取自{sp.KEY_FROM}）")
        if info:
            show_balance(info)
        else:
            print("  · 查不到余额：可能是网络不通。生成音乐要联网，沙箱不让联网时请对命令申请提权")
    else:
        ok = False
        print("  ✗ 没找到 Hopkit 密钥（只用自己的音乐混进视频不需要密钥）")
    print(f"  · 价格（{sm.PRICE_DATE}）：一次出 {sm.CLIPS} 首纯音乐，每首 ¥{sm.PRICE_PER_CLIP:.2f}，共 ¥{sm.PRICE:.2f}；混进视频在本机做，¥0")
    print(f"  · 默认保存到：{Path.cwd() / DEFAULT_DIR}（用 --out 换位置）")
    print("结论：" + ("可以生成。" if ok else "先按上面的 ✗ 处理。"))
    return 0 if ok else 1


# ---------------------------------------------------------------- make

def task_rows(led: sp.Ledger, fp: str | None = None) -> list[dict]:
    return [r for r in led.rows() if r.get("技能") == SKILL and r.get("步骤") == STEP and (fp is None or r.get("指纹") == fp)]


def pending(led: sp.Ledger) -> list[dict]:
    """提交了、还没有结果（成功 / 失败）的任务。"""
    rows = task_rows(led)
    done = {parse_note(r.get("说明", "")).get("task") for r in rows if r.get("状态") != zv.SUBMITTED}
    out = []
    for r in rows:
        n = parse_note(r.get("说明", ""))
        if r.get("状态") == zv.SUBMITTED and n.get("task") and n["task"] not in done:
            out.append({**r, "_note": n})
    return out


def gate(led: sp.Ledger, fp: str, retry: bool) -> int | None:
    """同样的音乐已有结果 / 在跑 / 上次超时：返回退出码；可以提交返回 None。"""
    rows = task_rows(led, fp)
    if any(p.get("指纹") == fp for p in pending(led)):
        print("同样的音乐已经提交过、还在生成：运行 resume 接着等，不重新提交、不再扣费。")
        return 0
    ok = [r for r in rows if r.get("状态") == sp.OK]
    if ok and not retry:
        print(f"同样的音乐已经有了：{ok[-1].get('文件')}（没有调用、没有扣费）。想再抽一次，本人确认后加 --retry。")
        return 0
    if rows and rows[-1].get("状态") == sp.TIMEOUT and not retry:
        print(f"✗ 上次提交{rows[-1]['状态']}（{rows[-1]['时间']}）。可能已经扣费，不会自动重来。")
        print("请本人到 Hopkit 控制台「使用日志」看看；确认要重新生成，原命令加 --retry。")
        return 3
    return None


def cmd_make(a) -> int:
    style = (a.style or DEFAULT_STYLE).strip()
    if len(style) > STYLE_MAX:
        raise zm.UserError(f"描述太长（{len(style)} 字），写到 {STYLE_MAX} 字以内：风格、情绪、节奏、乐器就够了")
    folder = out_dir(a)
    led = sp.Ledger(ledger_dir(folder), SKILL)
    fp = sp.fingerprint(sm.MODEL, style)
    code = gate(led, fp, a.retry)
    if code is not None:
        return code
    print(f"音乐描述：{style}")
    print(f"报价：一次出 {sm.CLIPS} 首纯音乐 × ¥{sm.PRICE_PER_CLIP:.2f} = ¥{sm.PRICE:.2f}（{sm.PRICE_DATE} 价格，以实际扣费为准）")
    print("  · 每首两三分钟，长度不能指定；混进视频时按视频长度截断、淡出")
    print("  · 本人有自己的音乐可以不花这笔钱：mix --video 视频 --music 音乐文件（用自己有权使用的）")
    key = need_key()
    info = sp.account(sp.BASE_URL, key)
    if not a.confirm:
        show_balance(info)
        print("还没有生成，也没有扣费。请把报价告诉本人；本人同意后，原命令加 --confirm 运行。")
        return 0
    if not sp.check(sm.PRICE, True, info):
        return 0
    with single_run(folder):
        print("提交…", flush=True)
        try:
            tid = sm.submit(style, key)
        except sp.SpendError as e:
            led.add(STEP, sm.MODEL, 1, sm.PRICE, e.status, "", fp, str(e)[:200])
            print(f"✗ 提交{e.status}：{e}")
            return 3 if e.status == sp.TIMEOUT else 1
        led.add(STEP, sm.MODEL, 1, sm.PRICE, zv.SUBMITTED, "", fp, json.dumps({"task": tid, "style": style}, ensure_ascii=False))
        print(f"  已提交，任务 {tid}（已记账；中途断了运行 resume 接着等，不会重新扣费）")
        return finish(led, pending(led)[-1], key, info, folder)


def finish(led: sp.Ledger, row: dict, key: str, info: dict | None, folder: Path) -> int:
    """等一个已提交的任务，完成后下载 2 首、记账。"""
    tid = row["_note"]["task"]
    unit = float(row.get("单价") or 0)
    print(f"等待生成（每 10 秒查一次，最多等 {WAIT_LIMIT // 60} 分钟）…", flush=True)
    try:
        t = sm.wait(tid, key, WAIT_LIMIT)
    except sp.SpendError as e:
        print(f"✗ {e}")
        return 1
    if t.get("status") == "FAILURE":
        reason = t.get("fail_reason") or "没有给出原因"
        led.add(STEP, sm.MODEL, 1, unit, sp.FAILED, "", row["指纹"], json.dumps({"task": tid, "reason": str(reason)[:200]}, ensure_ascii=False))
        print(f"✗ 生成失败：{reason}。失败的一般会退回预扣费用，请到 Hopkit 控制台「使用日志」核对。")
        print("描述里点名了歌手、歌名时常被拒，改成写风格和情绪再试。")
        return 1
    clips = sm.clips_of(t)
    if not clips:
        print("还没生成完。任务已记账，过一两分钟运行 resume 接着等，不会重新扣费。")
        return 2
    files = []
    print("生成好了，下载中（音乐文件有时下得慢，几分钟都正常，别关窗口）…", flush=True)
    for i, c in enumerate(clips, 1):
        f = zm.unique(folder / f"配乐-{dt.datetime.now():%m%d}-{i}.mp3")
        try:
            zv.download(c["audio_url"], f)
        except OSError as e:
            print(f"✗ 第 {i} 首{e}。运行 resume 再下载（不扣费）")
            break
        files.append(f)
    if len(files) < len(clips):  # 记了成功就续不了，没下全的这次不算
        for f in files:
            f.unlink(missing_ok=True)
        return 1
    rel = ";".join(os.path.relpath(f, led.path.parent) for f in files)
    led.add(STEP, sm.MODEL, 1, unit, sp.OK, rel, row["指纹"], json.dumps({"task": tid}, ensure_ascii=False))
    for f in files:
        print(f"  ✓ {f}（{probe(f)['sec']:.0f} 秒）")
    if info is not None:
        used = sp.spent(sp.BASE_URL, key, info, expect=True)
        if used is not None:
            print(f"这次实际扣费 {sp.money(used)}（按平台记账）。" if abs(used - unit) < 0.02 else
                  f"等待期间账户一共少了 {sp.money(used)}，配乐报价 {sp.money(unit)}，差额多半是同一时间的其他调用（比如 AI 对话）；明细看控制台「使用日志」。")
    ok, to = led.total()
    print(f"这个文件夹累计记账 {sp.money(ok)}" + (f"，另有超时可能扣了的 {sp.money(to)}" if to else "") + f"，明细在 {led.path}。")
    print("请本人听一下选一首；要混进视频运行 mix。发布时按平台要求标注 AI 生成。")
    return 0


# ---------------------------------------------------------------- mix

def latest_music(led: sp.Ledger) -> Path | None:
    for r in reversed(task_rows(led)):
        if r.get("状态") == sp.OK and r.get("文件"):
            f = led.path.parent / r["文件"].split(";")[0]
            if f.exists():
                return f
    return None


def cmd_mix(a) -> int:
    video = Path(a.video).expanduser()
    if not video.is_file():
        raise zm.UserError(f"找不到视频：{a.video}")
    if video.suffix.lower() not in VIDEO_EXT:
        raise zm.UserError(f"不是常见视频格式：{video.name}（支持 {' '.join(sorted(VIDEO_EXT))}）")
    v = probe(video)
    if not v["video"] or v["sec"] <= 0:
        raise zm.UserError(f"读不出画面或时长：{video.name}")
    if a.volume is not None and not 1 <= a.volume <= 100:
        raise zm.UserError("--volume 写 1～100（百分比）")
    folder = out_dir(a)
    led = sp.Ledger(ledger_dir(folder), SKILL)
    if a.music:
        music = Path(a.music).expanduser()
        if not music.is_file():
            raise zm.UserError(f"找不到音乐：{a.music}")
        if music.suffix.lower() not in AUDIO_EXT:
            raise zm.UserError(f"不是常见音频格式：{music.name}（支持 {' '.join(sorted(AUDIO_EXT))}）")
    else:
        music = latest_music(led)
        if not music:
            raise zm.UserError(f"{led.path.parent} 里还没有生成过配乐：先 make，或者用 --music 指定音乐文件（同一组要用同一个 --out）")
    m = probe(music)
    if not m["audio"] or m["sec"] <= 0:
        raise zm.UserError(f"读不出声音：{music.name}")
    if not 0 <= a.start < m["sec"]:
        raise zm.UserError(f"--start 要小于音乐长度（{m['sec']:.0f} 秒）")

    db = mean_db(video) if v["audio"] else -999.0
    keep = v["audio"] and not a.no_original and db > SILENT_DB
    pct = a.volume if a.volume is not None else (VOL_UNDER_SOUND if keep else VOL_ALONE)
    out = zm.unique(folder / f"{video.stem}-配乐.mp4")
    part = out.with_name(out.stem + ".part.mp4")
    print(f"视频 {v['sec']:.1f} 秒，音乐 {m['sec']:.0f} 秒" + ("（比视频短，循环接上）" if m["sec"] - a.start < v["sec"] else "（按视频长度截断、淡出）"))
    print("原声保留，音量不变，有人说话时音乐自动让开" if keep else
          ("去掉原声，只留音乐" if a.no_original and v["audio"] else "视频没有声音，只有音乐"))
    if keep and a.volume is None:
        print(f"  · 音乐音量 {pct}%，请本人听；嫌大或嫌小用 --volume 调。AI 片段自带的环境音不想要就加 --no-original")
    start = ["-ss", f"{a.start:.3f}"] if a.start else []
    args = ["-y", "-i", str(video), "-stream_loop", "-1", *start, "-i", str(music),
            "-filter_complex", mix_filter(v["sec"], pct / 100, keep, v["mono"]), "-map", "0:v:0", "-map", "[a]"]
    tail = ["-c:a", "aac", "-b:a", "192k", "-ar", "44100", "-movflags", "+faststart", "-t", f"{v['sec']:.3f}", str(part)]
    r = _ff(*args, "-c:v", "copy", *tail)
    if r.returncode != 0 or not part.exists():  # 这种画面编码放不进 mp4，才重新编码
        r = _ff(*args, "-c:v", "libx264", "-preset", "faster", "-crf", "20", "-pix_fmt", "yuv420p", *tail)
    if r.returncode != 0 or not part.exists():
        part.unlink(missing_ok=True)
        raise zm.UserError("混音失败：" + "\n".join((r.stderr or "").strip().splitlines()[-4:])[-500:])
    part.replace(out)
    print(f"  ✓ {out}（{out.stat().st_size / 1024 / 1024:.1f} MB）")
    print("本机做的，没有扣费。原视频没动。请本人打开听一遍；用了 AI 音乐的，发布时按平台要求标注 AI 生成。")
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
    with single_run(folder):
        for r in todo:
            print(f"任务 {r['_note']['task']}（{r['时间']} 提交）")
            code = max(code, finish(led, r, key, None, folder))
    return code


def cmd_list(a) -> int:
    folder = out_dir(a)
    led = sp.Ledger(ledger_dir(folder), SKILL)
    rows = task_rows(led)
    mixes = sorted(folder.glob("*-配乐*.mp4"))
    if not rows and not mixes:
        print(f"{led.path.parent} 里还没有配乐记录。")
        return 0
    for r in rows:
        n = parse_note(r.get("说明", ""))
        print(f"{r['时间']}  {r['状态']}  ¥{float(r.get('金额') or 0):.2f}  {r.get('文件') or n.get('task') or r.get('说明', '')[:40]}")
    for f in mixes:
        if not f.name.endswith(".part.mp4"):
            print(f"混好的视频：{f}")
    run = pending(led)
    ok = sum(float(r.get("金额") or 0) for r in rows if r.get("状态") == sp.OK)
    to = sum(float(r.get("金额") or 0) for r in rows if r.get("状态") == sp.TIMEOUT)
    print(f"累计记账 {sp.money(ok)}" + (f"，超时可能扣了的 {sp.money(to)}" if to else "")
          + (f"；还有 {len(run)} 个在生成，运行 resume 接着等" if run else ""))
    return 0


# ---------------------------------------------------------------- cli

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="bgm.py", description="AI 配乐（Suno）和本机混音")
    sub = p.add_subparsers(dest="command", required=True)
    sub.add_parser("doctor", help="检查环境、密钥、余额")
    s = sub.add_parser("make", help="生成 2 首纯音乐（收费）")
    s.add_argument("--style", help="风格、情绪、节奏、乐器；不写用默认的轻快纯音乐")
    s.add_argument("--confirm", action="store_true", help="本人同意报价后加上")
    s.add_argument("--retry", action="store_true", help="同样的描述本人确认再花一次钱重新生成")
    s = sub.add_parser("mix", help="把音乐混进视频（本机，免费）")
    s.add_argument("--video", required=True, help="视频文件")
    s.add_argument("--music", help="音乐文件；不写用这个文件夹最近生成的第 1 首")
    s.add_argument("--volume", type=int, help=f"音乐音量 1～100（%%），默认视频有声音 {VOL_UNDER_SOUND}、没声音 {VOL_ALONE}")
    s.add_argument("--start", type=float, default=0, help="从音乐第几秒开始，默认 0")
    s.add_argument("--no-original", action="store_true", help="去掉视频原来的声音")
    sub.add_parser("resume", help="接着等没完成的任务、补下载")
    sub.add_parser("list", help="列出配乐、混好的视频和花费")
    for name, sp_ in sub.choices.items():
        if name != "doctor":
            sp_.add_argument("--out", help="保存文件夹（默认当前文件夹下的「AI配乐」；内容包存在 video/）")
    return p


def main(argv: list[str] | None = None) -> int:
    setup_stdout()
    a = build_parser().parse_args(argv)
    fn = {"doctor": cmd_doctor, "make": cmd_make, "mix": cmd_mix, "resume": cmd_resume, "list": cmd_list}[a.command]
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
