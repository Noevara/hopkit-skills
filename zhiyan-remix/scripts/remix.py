"""卡点视频·混剪：本机找音乐的节拍，把一堆照片、视频按拍子剪成一条短片（ffmpeg，不联网、不要 Key、免费）。"""
from __future__ import annotations

import argparse
import os
import platform
import random
import re
import shutil
import subprocess
import sys
import tempfile
import time
import uuid
from pathlib import Path

import hk_route as hk

PICS = (".jpg", ".jpeg", ".png", ".webp")
VIDS = (".mp4", ".mov", ".m4v", ".webm", ".mkv", ".avi")
SONGS = (".mp3", ".wav", ".m4a", ".flac", ".aac", ".ogg")
FPS = 30
CANVAS = {"9:16": (1080, 1920), "16:9": (1920, 1080), "1:1": (1080, 1080), "3:4": (1080, 1440)}
SR, HOP, NFFT = 22050, 512, 2048
MIN_SHOT = 0.33
MAX_FILES = 200


def ffmpeg():
    try:
        import imageio_ffmpeg
        return imageio_ffmpeg.get_ffmpeg_exe()
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"内置的音视频工具没有准备好（{e}），请运行 doctor")


def probe(p):
    r = subprocess.run([ffmpeg(), "-hide_banner", "-i", str(p)], capture_output=True, text=True, encoding="utf-8", errors="replace")
    m = re.search(r"Duration:\s*(\d+):(\d+):(\d+(?:\.\d+)?)", r.stderr)
    v = re.search(r"Video:.*?(\d{2,5})x(\d{2,5})", r.stderr)
    rot = re.search(r"rotation of (-?\d+(?:\.\d+)?)|rotate\s*:\s*(-?\d+)", r.stderr)
    dur = int(m[1]) * 3600 + int(m[2]) * 60 + float(m[3]) if m else 0.0
    w, h = (int(v[1]), int(v[2])) if v else (0, 0)
    if rot and abs(float(rot[1] or rot[2])) % 180 == 90:
        w, h = h, w
    return dur, w, h, bool(re.search(r"Audio:", r.stderr))


def stamp(t):
    c = round(max(t, 0) * 100)
    return f"{c // 6000:02d}:{c // 100 % 60:02d}.{c % 100:02d}"


def secs_of(s):
    m = re.fullmatch(r"(?:(\d+):)?(\d+(?:\.\d+)?)", str(s).strip())
    if not m:
        raise hk.UserError(f"时间写成 15 或 0:15 这样：{s}")
    return int(m[1] or 0) * 60 + float(m[2])


class Tmp:
    """临时目录用普通 mkdir 建：Windows 上 tempfile 建的目录在沙箱里可能进不去"""
    def __enter__(self):
        base = Path(tempfile.gettempdir())
        while True:
            self.d = base / f"zy-remix-{uuid.uuid4().hex[:10]}"
            try:
                self.d.mkdir()
                return self.d
            except FileExistsError:
                continue

    def __exit__(self, *_):
        shutil.rmtree(self.d, ignore_errors=True)


# ---------------------------------------------------------------- 找节拍

def load_audio(p, start=0.0, dur=None):
    import numpy as np
    cmd = [ffmpeg(), "-hide_banner", "-loglevel", "error", "-ss", f"{start:.3f}", "-i", str(p)]
    if dur:
        cmd += ["-t", f"{dur:.3f}"]
    cmd += ["-ac", "1", "-ar", str(SR), "-f", "f32le", "-"]
    r = subprocess.run(cmd, capture_output=True)
    x = np.frombuffer(r.stdout, dtype=np.float32)
    if r.returncode != 0 or x.size < SR:
        raise hk.UserError(f"读不出 {Path(p).name} 的声音，或者不到 1 秒")
    return x


def onset_env(x):
    """谱通量：每一帧比上一帧响起来多少（对数幅度，只算变大的部分）"""
    import numpy as np
    n = 1 + (len(x) - NFFT) // HOP
    if n < 8:
        raise hk.UserError("音乐太短")
    win = np.hanning(NFFT).astype(np.float32)
    idx = np.arange(NFFT)[None, :] + HOP * np.arange(n)[:, None]
    spec = np.abs(np.fft.rfft(x[idx] * win, axis=1))
    # 按对数频带合并（像 mel）：不然高频的镲片占的频点太多，底鼓被压下去
    hz = np.fft.rfftfreq(NFFT, 1 / SR)
    edges = np.geomspace(30, 8000, 41)
    bands = np.stack([spec[:, (hz >= lo) & (hz < hi)].mean(axis=1) if ((hz >= lo) & (hz < hi)).any()
                      else np.zeros(n) for lo, hi in zip(edges[:-1], edges[1:])], axis=1)
    s = np.log1p(100 * bands)
    flux = np.maximum(np.diff(s, axis=0), 0).sum(axis=1)
    flux = np.concatenate([[0], flux])
    k = int(SR / HOP * 1.0)
    local = np.convolve(flux, np.ones(k) / k, mode="same")
    o = np.maximum(flux - local, 0)
    return o / (o.std() + 1e-9)


def tempo(o):
    """自相关挑一个拍长（帧），偏向 120 BPM 附近"""
    import numpy as np
    fr = SR / HOP
    lo, hi = int(fr * 60 / 200), int(fr * 60 / 60)
    ac = np.correlate(o - o.mean(), o - o.mean(), mode="full")[len(o) - 1:]
    lags = np.arange(lo, hi + 1)
    bpm = 60 * fr / lags
    w = np.exp(-0.5 * (np.log2(bpm / 120) / 1.0) ** 2)
    score = ac[lags] * w
    best = lags[int(np.argmax(score))]
    # 抛物线插值，拍长精确到小数帧
    if lo < best < hi:
        a, b, c = ac[best - 1], ac[best], ac[best + 1]
        d = (a - c) / (2 * (a - 2 * b + c)) if (a - 2 * b + c) else 0
        return best + max(-0.5, min(0.5, d))
    return float(best)


def track(o, period, tight=100.0):
    """动态规划找拍点：每一拍落在响的地方，相邻两拍的间隔尽量接近拍长"""
    import numpy as np
    n = len(o)
    score = o.copy()
    back = -np.ones(n, dtype=int)
    lo, hi = max(1, int(round(period / 2))), int(round(period * 2))
    steps = np.arange(lo, hi + 1)
    pen = -tight * np.log(steps / period) ** 2
    for t in range(lo, n):
        prev = t - steps
        ok = prev >= 0
        if not ok.any():
            continue
        cand = score[prev[ok]] + pen[ok]
        j = int(np.argmax(cand))
        if cand[j] > 0:
            score[t] = o[t] + cand[j]
            back[t] = prev[ok][j]
    tail = slice(max(0, n - int(period * 2)), n)
    t = tail.start + int(np.argmax(score[tail]))
    beats = []
    while t >= 0:
        beats.append(t)
        t = back[t]
    beats = beats[::-1]
    thr = 0.1 * np.median(o[beats]) if beats else 0
    while beats and o[beats[0]] < thr:  # 开头没声音的假拍去掉
        beats.pop(0)
    return np.array(beats)


def find_beats(song, start, dur):
    import numpy as np
    x = load_audio(song, start, dur)
    o = onset_env(x)
    p = tempo(o)
    b = track(o, p)
    fr = SR / HOP
    t = b * HOP / SR + NFFT / 2 / SR
    strength = o[b] if len(b) else np.array([])
    return 60 * fr / p, start + t, strength, len(x) / SR


def pick_cuts(beats, strength, every, total, start):
    """每 every 拍切一次；从哪一拍开始数，挑重拍（加起来最响的那组）"""
    import numpy as np
    if len(beats) < 2:
        return []
    if every > 1:
        best = max(range(every), key=lambda k: float(np.sum(strength[k::every])) / max(1, len(strength[k::every])))
        cuts = list(beats[best::every])
    else:
        cuts = list(beats)
    cuts = [c - start for c in cuts if 0.6 < c - start < total - 0.3]
    out = []
    for c in cuts:
        if (out[-1] if out else 0) + MIN_SHOT <= c:
            out.append(c)
    return out


def cmd_beats(a):
    song = hk.need_file(a.song, *SONGS)
    dur_all = probe(song)[0]
    start = secs_of(a.start)
    dur = secs_of(a.len) if a.len else None
    if start >= dur_all - 2:
        raise hk.UserError(f"音乐只有 {dur_all:.1f} 秒，--start 太靠后")
    bpm, beats, st, total = find_beats(song, start, dur)
    if len(beats) < 4:
        raise hk.UserError("没找到稳定的节拍（可能是没有鼓点的慢歌或者说话）。可以用 make --sec 1.5 按固定秒数切")
    step = (beats[-1] - beats[0]) / (len(beats) - 1)
    print(f"《{song.name}》从 {stamp(start)} 起 {total:.1f} 秒：大约 {bpm:.0f} BPM（每拍 {step:.2f} 秒），找到 {len(beats)} 拍，第一拍 {stamp(beats[0])}")
    for k in (1, 2, 4):
        n = len(pick_cuts(beats, st, k, total, start)) + 1
        print(f"  --every {k}：每 {k} 拍换一个镜头，约 {n} 个镜头，每个 {step * k:.2f} 秒")
    print("前几拍：" + "  ".join(stamp(t) for t in beats[:12]))
    print("节拍是程序估的：鼓点清楚的歌准，慢歌、没有鼓的可能差半拍。请本人看成片对一下。")
    return 0


# ---------------------------------------------------------------- 剪

def materials(a):
    files = []
    for x in a.files or []:
        files.append(hk.need_file(x))
    if a.dir:
        d = Path(a.dir).expanduser()
        if not d.is_dir():
            raise hk.UserError(f"找不到文件夹：{a.dir}")
        files += sorted(p for p in d.iterdir() if p.suffix.lower() in PICS + VIDS and not p.name.startswith("."))
    bad = [p.name for p in files if p.suffix.lower() not in PICS + VIDS]
    if bad:
        raise hk.UserError("只收 jpg、png、webp 图片和 mp4、mov 等视频：" + "、".join(bad[:5]) + "（HEIC 先转成 jpg）")
    if not files:
        raise hk.UserError("给素材：--dir 素材文件夹（按文件名顺序），或 --files 一个个列出来")
    if len(files) > MAX_FILES:
        raise hk.UserError(f"素材最多 {MAX_FILES} 个")
    out = []
    for p in files:
        if p.suffix.lower() in VIDS:
            d, w, h, _ = probe(p)
            if d < 0.3 or not w:
                print(f"  跳过 {p.name}：读不出画面")
                continue
            out.append({"p": p, "vid": True, "dur": d, "w": w, "h": h, "used": 0})
        else:
            from PIL import Image, ImageOps
            try:
                im = ImageOps.exif_transpose(Image.open(p))
                out.append({"p": p, "vid": False, "dur": 0, "w": im.width, "h": im.height, "used": 0})
            except Exception:  # noqa: BLE001
                print(f"  跳过 {p.name}：打不开")
    if not out:
        raise hk.UserError("素材都读不出来")
    return out


def still(p, W, H, out):
    """比例差不多的铺满裁边；差得多的放中间，模糊的原图垫底"""
    from PIL import Image, ImageEnhance, ImageFilter, ImageOps
    im = ImageOps.exif_transpose(Image.open(p)).convert("RGB")
    if abs(im.width / im.height - W / H) / (W / H) < 0.3:
        ImageOps.fit(im, (W, H), Image.LANCZOS).save(out)
        return
    bg = ImageOps.fit(im, (W // 4, H // 4), Image.LANCZOS).filter(ImageFilter.GaussianBlur(12))
    bg = ImageEnhance.Brightness(bg.resize((W, H), Image.LANCZOS)).enhance(0.55)
    fg = ImageOps.contain(im, (W, H), Image.LANCZOS)
    bg.paste(fg, ((W - fg.width) // 2, (H - fg.height) // 2))
    bg.save(out)


def vid_filter(m, W, H):
    if abs(m["w"] / m["h"] - W / H) / (W / H) < 0.3:
        return f"scale={W}:{H}:force_original_aspect_ratio=increase,crop={W}:{H}"
    return (f"split[a][b];[a]scale={W // 4}:{H // 4}:force_original_aspect_ratio=increase,crop={W // 4}:{H // 4},"
            f"boxblur=10,eq=brightness=-0.18,scale={W}:{H}[bg];[b]scale={W}:{H}:force_original_aspect_ratio=decrease[fg];"
            f"[bg][fg]overlay=(W-w)/2:(H-h)/2")


def clip_pos(m, L):
    """同一个视频用到第几次，就从片子的不同位置取，避开开头结尾"""
    k, d = m["used"], m["dur"]
    m["used"] += 1
    if d <= L:
        return 0.0
    frac = (0.25 + 0.618 * k) % 1.0
    return max(0.0, min(d - L - 0.05, 0.08 * d + frac * (0.84 * d - L)))


def render_shot(ff, m, frames, W, H, punch, flash, i, tmp):
    o = tmp / f"s{i:04d}.mp4"
    L = frames / FPS
    fx = []
    if punch:
        n = min(8, frames)
        fx.append(f"zoompan=z='if(lt(on,{n}),1.07-0.07*on/{n},1)':x='iw/2-(iw/zoom/2)':y='ih/2-(ih/zoom/2)':d=1:s={W}x{H}:fps={FPS}")
    if flash:
        fx.append(f"fade=t=in:st=0:d={min(0.12, L / 3):.3f}:color=white")
    tail = ("," + ",".join(fx)) if fx else ""
    enc = ["-frames:v", str(frames), "-an", "-r", str(FPS), "-c:v", "libx264", "-preset", "veryfast", "-crf", "20",
           "-pix_fmt", "yuv420p", "-video_track_timescale", "15360", str(o)]
    if m["vid"]:
        pos = clip_pos(m, L)
        loop = ["-stream_loop", "-1"] if m["dur"] < L + 0.1 else []
        g = f"[0:v]{vid_filter(m, W, H)},fps={FPS},setsar=1{tail},format=yuv420p[v]"
        cmd = [ff, "-hide_banner", "-loglevel", "error", "-y", *loop, "-ss", f"{pos:.3f}", "-i", str(m["p"]),
               "-filter_complex", g, "-map", "[v]", *enc]
    else:
        png = tmp / f"p{i:04d}.png"
        still(m["p"], W, H, png)
        g = f"[0:v]fps={FPS},setsar=1{tail},format=yuv420p[v]"
        cmd = [ff, "-hide_banner", "-loglevel", "error", "-y", "-loop", "1", "-framerate", str(FPS), "-i", str(png),
               "-filter_complex", g, "-map", "[v]", *enc]
    r = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
    if r.returncode != 0 or not o.exists():
        raise hk.UserError(f"剪 {m['p'].name} 失败：{(r.stderr or '').strip()[-300:]}")
    return o


def cmd_make(a):
    song = hk.need_file(a.song, *SONGS)
    if a.ratio not in CANVAS:
        raise hk.UserError("--ratio 可选 " + "、".join(CANVAS))
    W, H = CANVAS[a.ratio]
    all_dur = probe(song)[0]
    start = secs_of(a.start)
    if start >= all_dur - 3:
        raise hk.UserError(f"音乐只有 {all_dur:.1f} 秒，--start 太靠后")
    total = min(secs_of(a.len), all_dur - start) if a.len else all_dur - start
    if total > 600:
        raise hk.UserError("一次最多剪 10 分钟，用 --len 截一段（短视频一般 15～60 秒）")
    ms = materials(a)
    if a.shuffle:
        random.Random(a.seed).shuffle(ms)
    if a.sec:
        step = max(MIN_SHOT, float(a.sec))
        cuts = [step * k for k in range(1, int(total / step) + 1) if step * k < total - 0.15]
        how = f"每 {step:g} 秒换一个镜头"
    else:
        bpm, beats, st, _ = find_beats(song, start, total)
        if len(beats) < 4:
            raise hk.UserError("没找到稳定的节拍（可能是没有鼓点的慢歌）。加 --sec 1.5 按固定秒数切")
        every = a.every
        gap = (beats[-1] - beats[0]) / (len(beats) - 1)
        while gap * every < MIN_SHOT:
            every *= 2
        cuts = pick_cuts(beats, st, every, total, start)
        how = f"{bpm:.0f} BPM，每 {every} 拍换一个镜头"
    bounds = [0.0] + cuts + [total]
    fb = [round(t * FPS) for t in bounds]
    shots = [(fb[i], fb[i + 1] - fb[i]) for i in range(len(fb) - 1) if fb[i + 1] > fb[i]]
    if a.once and len(shots) > len(ms):
        shots = shots[:len(ms)]
        total = (shots[-1][0] + shots[-1][1]) / FPS
        print(f"素材只有 {len(ms)} 个，每个只用一次：成片到 {stamp(total)} 结束")
    out = Path(a.out).expanduser() if a.out else song.with_name(re.sub(r'[\\/:*?"<>|\s]+', "_", song.stem)[:30] + "_卡点.mp4")
    out = hk.new_path(out.with_suffix(".mp4"))
    nv = sum(m["vid"] for m in ms)
    print(f"《{song.name}》{stamp(start)} 起 {total:.1f} 秒，{how}，{len(shots)} 个镜头；素材 {len(ms)} 个（视频 {nv}、图片 {len(ms) - nv}），{a.ratio}")
    if len(shots) > len(ms) and not a.once:
        print(f"  镜头比素材多，素材会轮着重复用（视频每次取不同的一段）。不想重复加 --once，或用 --every 4 少切几刀")
    ff = ffmpeg()
    t0 = time.time()
    print("剪辑中……", flush=True)
    with Tmp() as tmp:
        parts = []
        for i, (f0, n) in enumerate(shots):
            m = ms[i % len(ms)]
            parts.append(render_shot(ff, m, n, W, H, not a.no_punch and not m["vid"] or a.punch, a.flash and i > 0, i, tmp))
            if (i + 1) % 20 == 0:
                print(f"  {i + 1}/{len(shots)}", flush=True)
        (tmp / "list.txt").write_text("".join(f"file '{p.name}'\n" for p in parts), encoding="utf-8")
        af = f"afade=t=out:st={max(0.0, total - 1.5):.3f}:d=1.5" + (",afade=t=in:st=0:d=0.3" if start > 0 else "")
        part = tmp / "out.mp4"
        cmd = [ff, "-hide_banner", "-loglevel", "error", "-y", "-f", "concat", "-safe", "0", "-i", "list.txt",
               "-ss", f"{start:.3f}", "-t", f"{total:.3f}", "-i", str(song.resolve()),
               "-map", "0:v", "-map", "1:a", "-c:v", "copy", "-af", af, "-c:a", "aac", "-b:a", "192k",
               "-movflags", "+faststart", "-t", f"{total:.3f}", str(part)]
        r = subprocess.run(cmd, cwd=tmp, capture_output=True, text=True, encoding="utf-8", errors="replace")
        if r.returncode != 0 or not part.exists():
            raise hk.UserError(f"合成失败：{(r.stderr or '').strip()[-400:]}")
        shutil.move(str(part), out)
    print(f"写好了：{out}（{out.stat().st_size / 1e6:.1f} MB，用了 {time.time() - t0:.0f} 秒）")
    print("请本人从头看一遍：换镜头的地方和鼓点合不合、有没有不想要的画面。不合拍可以换 --every，或者调 --start 换一段音乐。")
    print("用的音乐、照片、视频要是自己有权用的；照片里有别人的，发布前先问过本人。")
    return 0


def doctor():
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ff = ffmpeg()
    out = subprocess.run([ff, "-hide_banner", "-encoders"], capture_output=True, text=True, encoding="utf-8", errors="replace").stdout
    ok = "libx264" in out
    import numpy
    print(f"音视频工具：{'有' if ok else '有，但缺 H.264 编码器'}；numpy {numpy.__version__}")
    print("这个技能不联网、不用 Key。")
    print("结论：" + ("可以用。" if ok else "剪辑会失败，请把 doctor 的结果告诉我们"))
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="remix.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("beats", help="找音乐的节拍")
    c.add_argument("song"); c.add_argument("--start", default="0"); c.add_argument("--len")
    c = s.add_parser("make", help="按节拍把素材剪成片")
    c.add_argument("song"); c.add_argument("--dir"); c.add_argument("--files", nargs="+")
    c.add_argument("--every", type=int, default=2, choices=(1, 2, 4, 8)); c.add_argument("--sec", type=float)
    c.add_argument("--start", default="0"); c.add_argument("--len"); c.add_argument("--ratio", default="9:16")
    c.add_argument("--shuffle", action="store_true"); c.add_argument("--seed", type=int, default=7); c.add_argument("--once", action="store_true")
    c.add_argument("--flash", action="store_true"); c.add_argument("--punch", action="store_true"); c.add_argument("--no-punch", action="store_true")
    c.add_argument("--out")
    return hk.run(p, {"beats": cmd_beats, "make": cmd_make}, argv)


if __name__ == "__main__":
    sys.exit(main())
