"""助眠音乐·白噪音：本机合成白噪音、雨声、海浪、风声、篝火、颂钵、氛围长音，混在一起、循环到要的时长、
结尾慢慢变小（睡眠定时）；也能把这些声音垫在自己的音乐下面。不联网、不要 Key、免费。"""
from __future__ import annotations

import argparse
import platform
import re
import shutil
import subprocess
import sys
import tempfile
import time
import uuid
import wave
from pathlib import Path

import hk_route as hk

SR = 44100
LOOP = 120.0          # 循环片段多长（秒）
XF = 4.0              # 首尾交叉淡化（秒），接缝听不出来
SONGS = (".mp3", ".wav", ".m4a", ".flac", ".aac", ".ogg")
MAX_MIN = 600


def ffmpeg():
    try:
        import imageio_ffmpeg
        return imageio_ffmpeg.get_ffmpeg_exe()
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"内置的音视频工具没有准备好（{e}），请运行 doctor")


class Tmp:
    """临时目录用普通 mkdir 建：Windows 上 tempfile 建的目录在沙箱里可能进不去"""
    def __enter__(self):
        base = Path(tempfile.gettempdir())
        while True:
            self.d = base / f"zy-sleep-{uuid.uuid4().hex[:10]}"
            try:
                self.d.mkdir()
                return self.d
            except FileExistsError:
                continue

    def __exit__(self, *_):
        shutil.rmtree(self.d, ignore_errors=True)


# ---------------------------------------------------------------- 合成

def np_():
    import numpy as np
    return np


def shape(x, curve):
    """按频率给白噪音塑形：curve(频率数组) → 每个频率的幅度"""
    np = np_()
    X = np.fft.rfft(x)
    f = np.fft.rfftfreq(len(x), 1 / SR)
    X *= curve(np.maximum(f, 1.0))
    y = np.fft.irfft(X, len(x))
    return y / (np.sqrt(np.mean(y ** 2)) + 1e-12)


def band(lo, hi, slope=0.0):
    np = np_()

    def c(f):
        g = (f / 1000.0) ** (-slope / 2)
        g = g * (1 / np.sqrt(1 + (lo / f) ** 4)) * (1 / np.sqrt(1 + (f / hi) ** 4))
        return g
    return c


def smooth_walk(rng, n, rate_hz, lo=0.0, hi=1.0):
    """慢慢变化的包络：每秒变 rate_hz 次，线性插值，落在 lo～hi"""
    np = np_()
    k = max(3, int(n / SR * rate_hz) + 3)
    pts = rng.uniform(lo, hi, k)
    return np.interp(np.arange(n), np.linspace(0, n, k), pts)


def events(rng, n, per_sec, kernel_fn, amp_fn, kinds=8):
    """随机散布的短声音（雨滴、噼啪声、气泡）：分几种卷积核，各自 FFT 卷积再加起来"""
    np = np_()
    out = np.zeros(n)
    cnt = rng.poisson(per_sec * n / SR)
    pos = rng.integers(0, n, cnt)
    amp = amp_fn(rng, cnt)
    which = rng.integers(0, kinds, cnt)
    for k in range(kinds):
        sel = which == k
        if not sel.any():
            continue
        imp = np.zeros(n)
        np.add.at(imp, pos[sel], amp[sel])
        ker = kernel_fn(rng)
        m = 1 << int(np.ceil(np.log2(n + len(ker))))
        out += np.fft.irfft(np.fft.rfft(imp, m) * np.fft.rfft(ker, m), m)[:n]
    return out


def decay_noise(rng, ms, lo, hi, tau_ms):
    np = np_()
    L = max(8, int(SR * ms / 1000))
    t = np.arange(L) / SR
    k = shape(rng.standard_normal(L * 4), band(lo, hi))[:L]
    return k * np.exp(-t / (tau_ms / 1000))


def s_white(rng, n):
    return rng.standard_normal(n)


def s_pink(rng, n):
    return shape(rng.standard_normal(n), band(20, 16000, 1.0))


def s_brown(rng, n):
    return shape(rng.standard_normal(n), band(20, 6000, 2.0))


def s_rain(rng, n):
    np = np_()
    bed = shape(rng.standard_normal(n), band(400, 9000, 0.6)) * smooth_walk(rng, n, 0.15, 0.75, 1.0)
    drops = events(rng, n, 140, lambda r: decay_noise(r, 12, 1500, 9000, r.uniform(1.5, 4)),
                   lambda r, c: np.minimum(r.pareto(3.0, c) * 0.25, 0.8))
    drips = events(rng, n, 4, lambda r: decay_noise(r, 60, 300, 2500, r.uniform(8, 20)),
                   lambda r, c: r.uniform(0.3, 1.0, c), kinds=4)
    y = bed + drops / (np.std(drops) + 1e-9) * 0.35 + drips / (np.std(drips) + 1e-9) * 0.15
    return y


def s_ocean(rng, n):
    np = np_()
    low = shape(rng.standard_normal(n), band(40, 1500, 1.5))
    hiss = shape(rng.standard_normal(n), band(1500, 10000, 0.5))
    env = np.zeros(n)
    t = rng.uniform(0, 3)
    while t < n / SR + 10:
        rise, fall = rng.uniform(2.5, 4.5), rng.uniform(4, 7)
        amp = rng.uniform(0.6, 1.0)
        tt = np.arange(n) / SR - t
        e = np.where(tt < 0, 0, np.where(tt < rise, (tt / rise) ** 2, np.exp(-(tt - rise) / fall * 2.2)))
        env = np.maximum(env, amp * e)
        t += rng.uniform(7, 12)
    env = 0.12 + env
    wash = np.concatenate([np.full(int(SR * 0.8), env[0]), env[:-int(SR * 0.8)]])
    return low * env + 0.45 * hiss * wash ** 1.5


def s_wind(rng, n):
    np = np_()
    y = np.zeros(n)
    for lo, hi, rate in ((150, 500, 0.08), (350, 1100, 0.12), (900, 2500, 0.2)):
        y += shape(rng.standard_normal(n), band(lo, hi, 0.5)) * smooth_walk(rng, n, rate, 0.05, 1.0) ** 2
    return y


def s_stream(rng, n):
    np = np_()
    bed = shape(rng.standard_normal(n), band(800, 6000, 0.3)) * smooth_walk(rng, n, 12, 0.6, 1.0)

    def bubble(r):
        L = int(SR * r.uniform(0.01, 0.03))
        t = np.arange(L) / SR
        f0 = r.uniform(500, 1600)
        return np.sin(2 * np.pi * f0 * t * (1 + t * 30)) * np.exp(-t / (L / SR / 3))
    b = events(rng, n, 25, bubble, lambda r, c: r.uniform(0.2, 1.0, c))
    return bed + b / (np.std(b) + 1e-9) * 0.3


def s_fan(rng, n):
    np = np_()
    y = shape(rng.standard_normal(n), band(40, 900, 1.6))
    t = np.arange(n) / SR
    return y * (1 + 0.03 * np.sin(2 * np.pi * 14 * t)) + 0.05 * np.sin(2 * np.pi * 100 * t)


def s_fire(rng, n):
    np = np_()
    rumble = shape(rng.standard_normal(n), band(40, 500, 1.5)) * smooth_walk(rng, n, 0.6, 0.6, 1.0)
    crack = events(rng, n, 6, lambda r: decay_noise(r, 8, 800, 12000, r.uniform(0.4, 1.5)),
                   lambda r, c: np.minimum(r.pareto(2.0, c) * 0.3, 1.0))
    pops = events(rng, n, 0.5, lambda r: decay_noise(r, 40, 300, 6000, r.uniform(3, 8)),
                  lambda r, c: r.uniform(0.5, 1.0, c), kinds=3)
    return 0.6 * rumble + crack / (np.std(crack) + 1e-9) * 0.4 + pops / (np.std(pops) + 1e-9) * 0.2


def bowl(rng, f0, dur=14.0):
    """颂钵敲一下：几组不成整数倍的泛音，每组两条略微走音的正弦拍出「嗡嗡」声"""
    np = np_()
    t = np.arange(int(SR * dur)) / SR
    y = np.zeros(len(t))
    for ratio, amp, tau in ((1.0, 1.0, 6.0), (2.76, 0.5, 3.5), (5.4, 0.25, 2.0), (8.9, 0.12, 1.0)):
        d = rng.uniform(0.4, 1.6)
        f = f0 * ratio
        y += amp * (np.sin(2 * np.pi * f * t) + np.sin(2 * np.pi * (f + d) * t + rng.uniform(0, 6))) * np.exp(-t / tau)
    y *= np.minimum(1, t / 0.004)
    return y


def place(y, x, at):
    i = int(at)
    if i >= len(y):
        return
    k = min(len(x), len(y) - i)
    y[i:i + k] += x[:k]


def s_bowl(rng, n):
    np = np_()
    y = np.zeros(n)
    t = rng.uniform(0.5, 2)
    while t < n / SR:
        place(y, bowl(rng, rng.choice([174.6, 196.0, 220.0, 261.6]) * rng.uniform(0.995, 1.005)), t * SR)
        t += rng.uniform(14, 22)
    return y


def reverb(x, rng, sec=2.8):
    np = np_()
    L = int(SR * sec)
    ir = rng.standard_normal(L) * np.exp(-np.arange(L) / SR / (sec / 5))
    ir[0] = 0
    m = 1 << int(np.ceil(np.log2(len(x) + L)))
    w = np.fft.irfft(np.fft.rfft(x, m) * np.fft.rfft(ir, m), m)[:len(x)]
    return 0.6 * x + 0.4 * w / (np.std(w) + 1e-9) * (np.std(x) + 1e-9)


def s_pad(rng, n):
    """氛围长音：五声音阶里每次挑 3 个音，慢起慢收，叠起来再加混响"""
    np = np_()
    scale = [130.8, 146.8, 164.8, 196.0, 220.0, 261.6, 293.7, 329.6, 392.0, 440.0]
    y = np.zeros(n)
    t = 0.0
    while t < n / SR:
        dur = rng.uniform(9, 13)
        for f in rng.choice(scale, 3, replace=False):
            L = int(SR * (dur + 6))
            tt = np.arange(L) / SR
            env = np.minimum(1, tt / 3.0) * np.clip((dur + 6 - tt) / 6.0, 0, 1)
            vib = 1 + 0.002 * np.sin(2 * np.pi * rng.uniform(0.15, 0.3) * tt)
            tone = np.sin(2 * np.pi * f * vib * tt) + 0.15 * np.sin(4 * np.pi * f * vib * tt)
            place(y, tone * env * rng.uniform(0.5, 1.0), t * SR)
        t += dur
    return reverb(y, rng)


# 名字 → (说明, 合成函数, 默认音量)
SOUNDS = {
    "白噪音": ("全频段一样响的「沙沙」声，最常用来盖住环境噪音", s_white, 0.55),
    "粉噪音": ("比白噪音低沉柔和，像远处的瀑布", s_pink, 0.8),
    "褐噪音": ("更低沉的「呼呼」声，像飞机舱里", s_brown, 1.0),
    "雨声": ("细雨落在窗外，偶尔有屋檐的水滴", s_rain, 1.0),
    "海浪": ("海浪一阵一阵涌上来再退下去，每阵 7～12 秒", s_ocean, 1.0),
    "风声": ("风忽大忽小", s_wind, 1.0),
    "溪水": ("小溪流水，有一点水泡声", s_stream, 0.8),
    "风扇": ("老式电风扇的低沉嗡嗡声", s_fan, 1.0),
    "篝火": ("柴火噼啪响", s_fire, 1.0),
    "颂钵": ("十几秒敲一下的颂钵，冥想用", s_bowl, 0.8),
    "氛围长音": ("慢慢变化的柔和长音（五声音阶），冥想、放松、专注用", s_pad, 0.8),
}
TONAL = {"颂钵", "氛围长音"}
ALIAS = {"白噪声": "白噪音", "粉红噪音": "粉噪音", "棕噪音": "褐噪音", "布朗噪音": "褐噪音", "下雨": "雨声", "雨": "雨声",
         "海": "海浪", "海浪声": "海浪", "风": "风声", "流水": "溪水", "溪流": "溪水", "水声": "溪水", "电扇": "风扇",
         "火": "篝火", "壁炉": "篝火", "火堆": "篝火", "钵": "颂钵", "冥想音乐": "氛围长音", "长音": "氛围长音", "氛围": "氛围长音",
         "white": "白噪音", "pink": "粉噪音", "brown": "褐噪音", "rain": "雨声", "ocean": "海浪", "wind": "风声"}


def parse_layers(items):
    out = []
    for it in items:
        m = re.fullmatch(r"(.+?)(?:[:：](\d+(?:\.\d+)?))?", it.strip())
        name = ALIAS.get(m[1], m[1]) if m else it
        if name not in SOUNDS:
            raise hk.UserError(f"没有「{it}」这种声音。可选：" + "、".join(SOUNDS))
        v = float(m[2]) if m[2] else 1.0
        if not 0 < v <= 3:
            raise hk.UserError("音量写成 雨声:0.5 这样，0～3 之间")
        out.append((name, v))
    if not out:
        raise hk.UserError("至少写一种声音，比如 雨声")
    if len(out) > 5:
        raise hk.UserError("一次最多混 5 种")
    return out


def loop_audio(layers, seed):
    """合成一段能无缝循环的立体声：多做 XF 秒，把尾巴交叉淡化到开头"""
    np = np_()
    n, xf = int(SR * LOOP), int(SR * XF)
    mix = np.zeros((n + xf, 2))
    for k, (name, v) in enumerate(layers):
        _, fn, base = SOUNDS[name]
        for ch in range(2):
            if name in TONAL and ch == 1:  # 有音高的两边用同一份；噪音类左右各合成一份，听起来更宽
                mix[:, 1] += y * base * v
                continue
            rng = np.random.default_rng([seed, k, ch])
            y = fn(rng, n + xf)
            y = y / (np.sqrt(np.mean(y ** 2)) + 1e-12)
            y = 8 * np.tanh(y / 8)  # 偶尔特别响的一下压住，睡着了不会被吓醒
            mix[:, ch] += y * base * v
    head, tail = mix[:xf], mix[n:]
    w = np.sin(np.linspace(0, np.pi / 2, xf))[:, None]
    out = mix[:n].copy()
    out[:xf] = head * w + tail * np.cos(np.linspace(0, np.pi / 2, xf))[:, None]
    return out


def level(x, db):
    """调到目标响度（RMS，dBFS），峰值压到 -1 dB 以下"""
    np = np_()
    x = x * (10 ** (db / 20) / (np.sqrt(np.mean(x ** 2)) + 1e-12))
    peak = np.abs(x).max()
    if peak > 0.89:
        x = np.tanh(x / 0.89) * 0.89
    return x


def write_wav(p, x):
    np = np_()
    pcm = (np.clip(x, -1, 1) * 32767).astype("<i2")
    with wave.open(str(p), "wb") as w:
        w.setnchannels(2)
        w.setsampwidth(2)
        w.setframerate(SR)
        w.writeframes(pcm.tobytes())


def minutes_of(s):
    m = re.fullmatch(r"(?:(\d+(?:\.\d+)?)\s*(?:h|小时))?\s*(?:(\d+(?:\.\d+)?)\s*(?:m|min|分钟?)?)?", str(s).strip(), re.I)
    if not m or not (m[1] or m[2]):
        raise hk.UserError(f"时长写成 30、90、1h、2小时 这样：{s}")
    v = float(m[1] or 0) * 60 + float(m[2] or 0)
    if not 0.5 <= v <= MAX_MIN:
        raise hk.UserError(f"时长 0.5～{MAX_MIN} 分钟")
    return v


def bell_times(spec, total):
    """--bell 25 每 25 分钟响一下；--bell 25/5 番茄钟：专注 25 分钟、休息 5 分钟，开始和结束各响一下"""
    m = re.fullmatch(r"(\d+(?:\.\d+)?)(?:/(\d+(?:\.\d+)?))?", spec.strip())
    if not m or float(m[1]) < 1:
        raise hk.UserError("--bell 写成 25（每 25 分钟响一下）或 25/5（专注 25 分钟、休息 5 分钟）")
    a, b = float(m[1]) * 60, float(m[2] or 0) * 60
    out, t, work = [], 0.0, True
    while True:
        t += a if work or not b else b
        if t >= total - 1:
            break
        out.append(t)
        if b:
            work = not work
    return out


def name_for(layers):
    return "+".join(n for n, _ in layers)


def cmd_list(a):
    for k, (desc, _, _) in SOUNDS.items():
        print(f"- {k}：{desc}")
    print("\n可以混在一起：make 雨声 褐噪音:0.4（冒号后面是相对音量，默认 1）")
    return 0


def cmd_make(a):
    np = np_()
    layers = parse_layers(a.sounds)
    if a.loop:
        total = LOOP
    else:
        total = minutes_of(a.min) * 60
    fade = min(total / 3, (float(a.fade) if a.fade is not None else (5 if total >= 1200 else 0.5)) * 60)
    out_dir = Path(a.out).expanduser() if a.out else Path.cwd()
    label = f"{int(total // 60)}分钟" if total % 60 == 0 else f"{total / 60:.1f}分钟"
    out = hk.new_path(out_dir / f"{name_for(layers)}_{'循环片段' if a.loop else label}.{'wav' if a.loop else a.fmt}")
    bells = bell_times(a.bell, total) if a.bell else []
    mb = total / 60 * (128 if a.fmt == "mp3" else 96) * 60 / 8 / 1024
    print(f"要做：{'、'.join(f'{n}×{v:g}' if v != 1 else n for n, v in layers)}，"
          + ("2 分钟能无缝循环的片段（WAV，播放器开「单曲循环」）" if a.loop else f"{label}，最后 {fade / 60:.1f} 分钟慢慢变小")
          + (f"，响 {len(bells)} 次提示音" if bells else ""))
    if not a.loop and mb > 300:
        print(f"  文件会有 {mb:.0f} MB 左右。手机放不下可以用 --loop 只做 2 分钟的循环片段")
    t0 = time.time()
    print("合成中……", flush=True)
    x = level(loop_audio(layers, a.seed), -26 + a.vol)
    ff = ffmpeg()
    with Tmp() as tmp:
        if a.loop:
            write_wav(tmp / "loop.wav", x)
            shutil.move(str(tmp / "loop.wav"), out)
        else:
            write_wav(tmp / "loop.wav", x)
            args = ["-stream_loop", "-1", "-i", "loop.wav"]
            af = f"[0:a]atrim=0:{total:.3f},afade=t=in:d=8,afade=t=out:st={total - fade:.3f}:d={fade:.3f}"
            if bells:
                b = np.stack([bowl(np.random.default_rng(1), 261.6, 10.0)] * 2, axis=1)
                write_wav(tmp / "bell.wav", b / np.abs(b).max() * 10 ** ((-12 + a.vol) / 20))
                args += ["-i", "bell.wav"]
                g = af + "[bed];[1:a]asplit=" + str(len(bells)) + "".join(f"[b{i}]" for i in range(len(bells))) + ";"
                for i, t in enumerate(bells):
                    g += f"[b{i}]adelay={int(t * 1000)}|{int(t * 1000)}[d{i}];"
                g += "[bed]" + "".join(f"[d{i}]" for i in range(len(bells))) + f"amix=inputs={len(bells) + 1}:normalize=0:duration=first[a]"
            else:
                g = af + "[a]"
            codec = ["-c:a", "libmp3lame", "-b:a", "128k"] if a.fmt == "mp3" else ["-c:a", "aac", "-b:a", "96k"]
            part = tmp / f"out.{a.fmt}"
            r = subprocess.run([ff, "-hide_banner", "-loglevel", "error", "-y", *args, "-filter_complex", g, "-map", "[a]",
                                *codec, "-t", f"{total:.3f}", str(part)], cwd=tmp, capture_output=True, text=True,
                               encoding="utf-8", errors="replace")
            if r.returncode != 0 or not part.exists():
                raise hk.UserError(f"合成失败：{(r.stderr or '').strip()[-400:]}")
            shutil.move(str(part), out)
    print(f"写好了：{out}（{out.stat().st_size / 1e6:.1f} MB，用了 {time.time() - t0:.0f} 秒）")
    print("请本人先小声试听一下，觉得吵就 --vol -6 再做一份。睡觉时音量开小一点，别戴着耳机睡一整夜。")
    return 0


def music_rms_db(ff, p):
    np = np_()
    r = subprocess.run([ff, "-hide_banner", "-loglevel", "error", "-i", str(p), "-ac", "1", "-ar", "8000", "-f", "f32le", "-"],
                       capture_output=True)
    x = np.frombuffer(r.stdout, dtype=np.float32)
    if r.returncode != 0 or x.size < 8000:
        raise hk.UserError(f"读不出 {p.name} 的声音")
    dur = x.size / 8000
    return 20 * np.log10(np.sqrt(np.mean(x.astype(np.float64) ** 2)) + 1e-9), dur


def cmd_mix(a):
    music = hk.need_file(a.music, *SONGS).resolve()
    layers = parse_layers(a.sounds)
    ff = ffmpeg()
    mdb, mdur = music_rms_db(ff, music)
    total = minutes_of(a.min) * 60 if a.min else mdur
    rep = total > mdur + 0.5
    fade = min(total / 3, (float(a.fade) if a.fade is not None else (5 if total >= 1200 else 0.1)) * 60)
    out = hk.new_path(music.with_name(re.sub(r'[\\/:*?"<>|\s]+', "_", music.stem)[:30] + f"+{name_for(layers)}.mp3"))
    print(f"要做：《{music.name}》（{mdur / 60:.1f} 分钟）下面垫 {name_for(layers)}，比音乐小 {-a.level:g} dB"
          + (f"，音乐循环到 {total / 60:.0f} 分钟" if rep else "") + f"，最后 {fade / 60:.1f} 分钟慢慢变小")
    x = level(loop_audio(layers, a.seed), mdb + a.level)
    with Tmp() as tmp:
        write_wav(tmp / "loop.wav", x)
        args = (["-stream_loop", "-1"] if rep else []) + ["-i", str(music.resolve()), "-stream_loop", "-1", "-i", "loop.wav"]
        g = (f"[0:a]aresample={SR},aformat=channel_layouts=stereo[m];[1:a]atrim=0:{total:.3f}[b];"
             f"[m][b]amix=inputs=2:normalize=0:duration=longest,atrim=0:{total:.3f},"
             f"afade=t=out:st={total - fade:.3f}:d={fade:.3f},alimiter=limit=0.95[a]")
        part = tmp / "out.mp3"
        r = subprocess.run([ff, "-hide_banner", "-loglevel", "error", "-y", *args, "-filter_complex", g, "-map", "[a]",
                            "-c:a", "libmp3lame", "-b:a", "192k", "-t", f"{total:.3f}", str(part)], cwd=tmp,
                           capture_output=True, text=True, encoding="utf-8", errors="replace")
        if r.returncode != 0 or not part.exists():
            raise hk.UserError(f"合成失败：{(r.stderr or '').strip()[-400:]}")
        shutil.move(str(part), out)
    print(f"写好了：{out}（{out.stat().st_size / 1e6:.1f} MB）")
    print("请本人试听：垫的声音太大就 --level -18，太小就 --level -6。用的音乐要是自己有权用的。")
    return 0


def doctor():
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ff = ffmpeg()
    enc = subprocess.run([ff, "-hide_banner", "-encoders"], capture_output=True, text=True, encoding="utf-8", errors="replace").stdout
    ok = "libmp3lame" in enc
    import numpy
    print(f"音视频工具：{'有' if ok else '有，但不能出 mp3（用 --fmt m4a）'}；numpy {numpy.__version__}")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="sleep.py")
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    s.add_parser("sounds", help="列出能合成的声音")
    c = s.add_parser("make", help="合成助眠声音")
    c.add_argument("sounds", nargs="+"); c.add_argument("--min", default="30"); c.add_argument("--fade")
    c.add_argument("--vol", type=float, default=0.0); c.add_argument("--bell"); c.add_argument("--loop", action="store_true")
    c.add_argument("--fmt", default="mp3", choices=("mp3", "m4a")); c.add_argument("--seed", type=int, default=1); c.add_argument("--out")
    c = s.add_parser("mix", help="把声音垫在自己的音乐下面")
    c.add_argument("music"); c.add_argument("sounds", nargs="+"); c.add_argument("--level", type=float, default=-12.0)
    c.add_argument("--min"); c.add_argument("--fade"); c.add_argument("--seed", type=int, default=1)
    return hk.run(p, {"sounds": cmd_list, "make": cmd_make, "mix": cmd_mix}, argv)


if __name__ == "__main__":
    sys.exit(main())
