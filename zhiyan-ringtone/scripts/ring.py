"""手机铃声：从歌、视频里剪一段，淡入淡出、调响度，出 iPhone 的 m4r 和安卓的 mp3，附设置步骤。全部在本机做。"""
from __future__ import annotations

import argparse
import math
import os
import re
import subprocess
import sys
from pathlib import Path

import hk_route as hk
import ring_rules as R

UI_FONTS = ["/System/Library/Fonts/Hiragino Sans GB.ttc", "/System/Library/Fonts/STHeiti Light.ttc",
            os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts", "msyh.ttc"),
            os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts", "simhei.ttf"),
            "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc",
            "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc"]
SR = 8000          # 分析用的采样率
HOP = 0.25         # 每格多少秒


# ---------- 工具 ----------
def ffmpeg():
    try:
        import imageio_ffmpeg
        return imageio_ffmpeg.get_ffmpeg_exe()
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"内置的音视频工具没有准备好（{e}），请运行 doctor")


def run_ff(args):
    r = subprocess.run([ffmpeg(), "-hide_banner", "-loglevel", "error", "-y"] + args,
                       capture_output=True, text=True, encoding="utf-8", errors="replace")
    if r.returncode != 0:
        raise hk.UserError("处理音频出错：" + (r.stderr.strip().splitlines() or ["未知原因"])[-1][:200])
    return r


def ui_font(px):
    from PIL import ImageFont
    for p in UI_FONTS:
        if os.path.exists(p):
            return ImageFont.truetype(p, int(px))
    return ImageFont.load_default()


def parse_time(s, what="时间"):
    """1:05、65、1:05.5、00:01:05 → 秒"""
    if s is None:
        return None
    t = str(s).strip().replace("：", ":").replace("秒", "")
    m = re.fullmatch(r"(?:(\d+):)?(?:(\d+):)?(\d+(?:\.\d+)?)", t)
    if not m:
        raise hk.UserError(f"{what}「{s}」看不懂，写成 1:05 或 65（秒）")
    parts = [p for p in m.groups() if p is not None]
    v = 0.0
    for p in parts:
        v = v * 60 + float(p)
    return v


def mmss(x):
    x = max(0.0, x)
    m, s = divmod(x, 60)
    return f"{int(m)}:{s:04.1f}" if abs(s - round(s)) > 0.05 else f"{int(m)}:{int(round(s)):02d}"


def check_input(p):
    p = Path(p).expanduser()
    ext = p.suffix.lower()
    if ext in R.LOCKED:
        raise hk.UserError(f"{p.name} 是{R.LOCKED[ext]}下载的加密格式，只能在它自己的 App 里放，剪不了。"
                           "换成 mp3、m4a、flac 这类普通文件（买的数字专辑、自己录的、视频里的声音都行）")
    if not p.exists():
        raise hk.UserError(f"找不到文件：{p}")
    if ext not in R.AUDIO | R.VIDEO:
        raise hk.UserError(f"{p.name} 不是常见的音频、视频文件（能读 mp3、m4a、wav、flac、mp4、mov 等）")
    return p


def probe(p):
    r = subprocess.run([ffmpeg(), "-hide_banner", "-i", str(p)], capture_output=True, text=True,
                       encoding="utf-8", errors="replace")
    m = re.search(r"Duration:\s*(\d+):(\d+):(\d+(?:\.\d+)?)", r.stderr)
    if not m or not re.search(r"Stream #.*Audio:", r.stderr):
        raise hk.UserError(f"读不出 {p.name} 里的声音：文件可能坏了，或者这个视频没有声音")
    dur = int(m[1]) * 3600 + int(m[2]) * 60 + float(m[3])
    a = re.search(r"Stream #.*Audio:\s*([^,\n]+)", r.stderr)
    return {"dur": dur, "codec": re.sub(r"\s*\(.*", "", a[1]).strip() if a else "", "video": bool(re.search(r"Stream #.*Video:", r.stderr)
                                                                             and p.suffix.lower() in R.VIDEO)}


def envelope(p):
    """整首歌每 0.25 秒的响度（dB）"""
    import numpy as np
    r = subprocess.run([ffmpeg(), "-hide_banner", "-loglevel", "error", "-i", str(p), "-vn", "-ac", "1",
                        "-ar", str(SR), "-f", "s16le", "-"], capture_output=True)
    if r.returncode != 0 or not r.stdout:
        raise hk.UserError(f"读不出 {p.name} 里的声音")
    x = np.frombuffer(r.stdout, dtype=np.int16).astype(np.float32) / 32768.0
    n = int(SR * HOP)
    k = len(x) // n
    if k < 4:
        raise hk.UserError("这段声音太短了，不到 1 秒")
    fr = x[: k * n].reshape(k, n)
    rms = np.sqrt((fr ** 2).mean(axis=1) + 1e-10)
    return 20 * np.log10(rms)


def suggest(env, length, dur, top=3):
    """找最响、最饱满的几段（一般是副歌），开头挪到乐句起头的地方"""
    import numpy as np
    n = max(1, int(round(length / HOP)))
    if len(env) <= n + 2:
        return [0.0]
    e = np.clip(env, -60, 0)
    lin = 10 ** (e / 10)
    cs = np.concatenate([[0], np.cumsum(lin)])
    win = (cs[n:] - cs[:-n]) / n                      # 每个起点开始这一段的平均能量
    h = max(1, n // 3)                                 # 铃声开头几秒最要紧：前三分之一也要响
    head = (cs[h:len(win) + h] - cs[:len(win)]) / h
    score = 0.5 * 10 * np.log10(win + 1e-12) + 0.5 * 10 * np.log10(head + 1e-12)
    lo = int(min(len(score) - 1, max(0, 0.04 * dur / HOP)))   # 不从最开头的几秒起
    score[:lo] -= 6
    picks = []
    order = np.argsort(-score)
    for i in order:
        if all(abs(i - j) >= n * 0.8 for j in picks):
            picks.append(int(i))
        if len(picks) >= top:
            break
    out = []
    for i in picks:
        best, bv = i, -1e9
        for t in range(max(4, i - 8), min(len(e) - 4, i + 5)):   # 前 2 秒到后 1 秒里找声音突然起来的地方
            v = e[t:t + 4].mean() - e[t - 4:t].mean()
            if v > bv:
                best, bv = t, v
        out.append(round(max(0.0, min(best * HOP, dur - length)), 2))
    return out


def wave_png(env, dur, segs, out, title):
    """整首歌的波形，标出剪的那段 / 推荐的几段"""
    from PIL import Image, ImageDraw
    import numpy as np
    W, H, top, bot = 1400, 360, 70, 300
    im = Image.new("RGB", (W, H), (250, 249, 246))
    d = ImageDraw.Draw(im)
    d.text((30, 18), title, font=ui_font(26), fill=(40, 40, 40))
    x0, x1 = 30, W - 30
    px = lambda t: x0 + (x1 - x0) * t / max(dur, 0.01)  # noqa: E731
    cols = [(255, 214, 102), (160, 214, 180), (170, 196, 240)]
    for k, (s, L, lab) in enumerate(segs):
        d.rectangle([px(s), top - 6, px(min(dur, s + L)), bot + 6], fill=cols[k % 3])
        d.text((px(s) + 6, top - 2), lab, font=ui_font(20), fill=(60, 60, 60))
    e = np.clip(env, -60, 0)
    mid = (top + bot) / 2
    step = max(1, len(e) // (x1 - x0))
    for i in range(0, len(e), step):
        h = (e[i:i + step].max() + 60) / 60 * (bot - top) / 2
        x = px(i * HOP)
        d.line([x, mid - h, x, mid + h], fill=(70, 80, 110), width=1)
    gap = 10 if dur <= 90 else 30 if dur <= 360 else 60
    t = 0
    while t <= dur:
        d.line([px(t), bot + 8, px(t), bot + 16], fill=(150, 150, 150))
        d.text((px(t) - 14, bot + 20), mmss(t), font=ui_font(18), fill=(120, 120, 120))
        t += gap
    im.save(out)
    return out


def out_dir(a, src):
    d = Path(a.out).expanduser() if a.out else Path.cwd() / f"铃声-{src.stem[:30]}"
    d.mkdir(parents=True, exist_ok=True)
    return d


def safe_name(s):
    s = re.sub(r'[\\/:*?"<>|\r\n]+', "", s or "").strip()
    return s[:40] or "铃声"


# ---------- 命令 ----------
def cmd_info(a):
    src = check_input(a.input)
    info = probe(src)
    dur = info["dur"]
    L = parse_time(a.len, "长度") if a.len else R.KINDS[a.kind]["len"]
    L = min(L, dur)
    env = envelope(src)
    sug = suggest(env, L, dur)
    d = out_dir(a, src)
    png = wave_png(env, dur, [(s, L, f"推荐{i}") for i, s in enumerate(sug, 1)], hk.new_path(d / "波形图.png"),
                   f"{src.name}  共 {mmss(dur)}，推荐剪 {L:g} 秒的几段")
    print(f"✔ {src.name}：{mmss(dur)}，{'视频（只取声音）' if info['video'] else '音频'}，编码 {info['codec']}")
    print(f"按「{a.kind}」剪 {L:g} 秒，推荐从这几处开始（一般是副歌、最响的地方）：")
    for i, s in enumerate(sug, 1):
        print(f"  推荐{i}：{mmss(s)} → {mmss(s + L)}")
    print(f"波形图：{png}")
    print(f"\n用推荐1 直接出：make --in \"{src}\"" + (f" --kind {a.kind}" if a.kind != "来电" else "")
          + f"\n指定从哪开始：make --in \"{src}\" --start {mmss(sug[0])}")
    return 0


def cmd_make(a):
    src = check_input(a.input)
    info = probe(src)
    dur = info["dur"]
    kind = R.KINDS[a.kind]
    start = parse_time(a.start, "开始时间")
    end = parse_time(a.end, "结束时间")
    if a.len and end is not None:
        raise hk.UserError("--len 和 --end 只写一个")
    L = parse_time(a.len, "长度") if a.len else None
    env = None
    if start is None and end is not None:
        raise hk.UserError("写了结束时间，也要写开始时间：--start 1:05 --end 1:35")
    if start is None:
        L = L or kind["len"]
        env = envelope(src)
        start = suggest(env, min(L, dur), dur, top=1)[0]
        auto = True
    else:
        auto = False
        if start >= dur - 0.2:
            raise hk.UserError(f"开始时间 {mmss(start)} 超过了全长 {mmss(dur)}")
        if end is not None:
            if end <= start:
                raise hk.UserError("结束时间要比开始时间晚")
            L = end - start
        L = L or kind["len"]
    L = min(L, dur - start)
    if L < 0.5:
        raise hk.UserError("剪出来不到半秒，检查一下开始时间和长度")
    phones = {"both": ["iphone", "android"], "iphone": ["iphone"], "android": ["android"]}[a.phone]
    fi = kind["fade_in"] if a.fade_in is None else a.fade_in
    fo = kind["fade_out"] if a.fade_out is None else a.fade_out
    fi, fo = max(0.0, min(fi, L / 3)), max(0.0, min(fo, L / 3))
    d = out_dir(a, src)
    name = safe_name(a.name or f"{src.stem}-{a.kind}")
    notes = []

    def filt(length):
        f = []
        if fi > 0:
            f.append(f"afade=t=in:st=0:d={fi:.2f}")
        if fo > 0:
            f.append(f"afade=t=out:st={max(0.0, length - fo):.2f}:d={fo:.2f}")
        v = (a.volume or "auto").strip()
        if v in ("auto", "自动"):
            f.append(f"loudnorm=I={R.LOUD}:TP=-1.0:LRA=11")
        elif v not in ("0", "原样", "+0", "-0"):
            try:
                db = float(v.replace("dB", "").replace("db", ""))
            except ValueError:
                raise hk.UserError("--volume 写 auto（自动调到合适响度）、0（原样）或 +3、-2 这样的分贝数")
            f.append(f"volume={db:g}dB,alimiter=limit=0.97")
        return ",".join(f) or "anull"

    files = []
    if "iphone" in phones:
        Li = L
        if L > R.IPHONE_MAX:
            Li = R.IPHONE_MAX
            notes.append(f"iPhone 铃声最长 {R.IPHONE_MAX} 秒，m4r 只取了前 {R.IPHONE_MAX} 秒；mp3 是完整的 {L:g} 秒")
        f = hk.new_path(d / f"{name}.m4r")
        run_ff(["-ss", f"{start:.3f}", "-t", f"{Li:.3f}", "-i", str(src), "-vn", "-ac", "2", "-ar", "44100",
                "-af", filt(Li), "-c:a", "aac", "-b:a", "192k", "-f", "ipod", str(f)])
        files.append(("iPhone 铃声", f))
    # mp3 安卓用；iPhone 只用手机设铃声（库乐队）时也要用它
    f = hk.new_path(d / f"{name}.mp3")
    run_ff(["-ss", f"{start:.3f}", "-t", f"{L:.3f}", "-i", str(src), "-vn", "-ac", "2", "-ar", "44100",
            "-af", filt(L), "-c:a", "libmp3lame", "-b:a", "192k", "-id3v2_version", "3",
            "-metadata", f"title={name}", str(f)])
    files.append(("安卓铃声" if "android" in phones else "mp3（iPhone 用库乐队设铃声时用它）", f))
    if env is None:
        env = envelope(src)
    png = wave_png(env, dur, [(start, L, "剪这段")], hk.new_path(d / f"{name}-波形.png"),
                   f"{src.name}：{mmss(start)} → {mmss(start + L)}（{L:g} 秒）")
    for _, f in files:
        if not f.exists() or f.stat().st_size < 1000:
            raise hk.UserError(f"{f.name} 没有生成出来")
    print(f"✔ 剪了 {mmss(start)} → {mmss(start + L)}，共 {L:g} 秒" + ("（自动挑的最响的一段）" if auto else ""))
    print(f"  淡入 {fi:g} 秒、淡出 {fo:g} 秒；音量：" + ({"auto": "自动调到和音乐 App 差不多响"}.get(a.volume or "auto", a.volume)))
    for lab, f in files:
        print(f"  {lab}：{f}（{f.stat().st_size // 1024} KB）")
    print(f"  波形图：{png}")
    for n in notes:
        print("  提醒：" + n)
    print("\n怎么设成铃声：howto --phone iPhone（或 华为、小米、OPPO、vivo、荣耀、三星）")
    print("铃声只给自己的手机用，别把剪出来的歌发到网上或拿去卖。")
    return 0


def cmd_howto(a):
    ph = a.phone
    keys = list(R.HOWTO)
    if ph:
        hit = [k for k in keys if k.lower() in ph.lower() or ph.lower() in k.lower()]
        alias = {"苹果": "iPhone", "ios": "iPhone", "红米": "小米", "redmi": "小米", "一加": "OPPO", "真我": "OPPO",
                 "realme": "OPPO", "iqoo": "vivo", "samsung": "三星", "huawei": "华为", "honor": "荣耀",
                 "xiaomi": "小米", "oppo": "OPPO"}
        for k, v in alias.items():
            if k in ph.lower() and v not in hit:
                hit.append(v)
        if not hit:
            raise hk.UserError(f"没有「{ph}」的步骤，有：{'、'.join(keys)}；其他安卓手机和小米、华为差不多")
        keys = hit
    for k in keys:
        print(f"## {k}")
        for i, s in enumerate(R.HOWTO[k], 1):
            print(f"{i}. {s}")
        print()
    for s in R.HOWTO_TAIL:
        print("- " + s)
    return 0


def cmd_sample(a):
    """合成一首 60 秒的示例曲子（前奏轻、主歌中等、副歌最响），用来试一遍"""
    import numpy as np
    import wave
    sr = 44100
    d = Path(a.out).expanduser() if a.out else Path.cwd()
    d.mkdir(parents=True, exist_ok=True)
    notes = [0, 4, 7, 12, 7, 4, 2, 5, 9, 12, 9, 5]
    out = np.zeros(sr * 60, dtype=np.float32)
    beat = 0.5
    for i in range(120):
        t0 = i * beat
        sec = "前奏" if t0 < 8 else "主歌" if t0 < 30 else "副歌" if t0 < 50 else "尾声"
        amp = {"前奏": 0.08, "主歌": 0.2, "副歌": 0.55, "尾声": 0.12}[sec]
        f = 261.63 * 2 ** (notes[i % len(notes)] / 12) * (2 if sec == "副歌" else 1)
        n = int(beat * sr)
        t = np.arange(n) / sr
        tone = np.sin(2 * math.pi * f * t) + 0.4 * np.sin(2 * math.pi * f * 1.5 * t)
        env = np.minimum(1, t / 0.01) * np.exp(-t * 3)
        s = int(t0 * sr)
        out[s:s + n] += (amp * tone * env).astype(np.float32)
        if sec == "副歌" and i % 2 == 0:
            k = np.random.default_rng(i).standard_normal(int(0.08 * sr)).astype(np.float32)
            out[s:s + len(k)] += 0.15 * k * np.exp(-np.arange(len(k)) / sr * 40)
    out = np.clip(out, -1, 1)
    f = hk.new_path(d / "示例歌曲.wav")
    with wave.open(str(f), "wb") as w:
        w.setnchannels(1)
        w.setsampwidth(2)
        w.setframerate(sr)
        w.writeframes((out * 32000).astype(np.int16).tobytes())
    print(f"✔ 示例：{f}（60 秒，0:30–0:50 是副歌）")
    print(f"试一下：info --in \"{f}\"   然后   make --in \"{f}\"")
    return 0


def doctor():
    import platform
    print(f"Python {platform.python_version()}（{platform.system()}）")
    for m in ("numpy", "PIL"):
        try:
            __import__(m)
            print(f"  {m} 可以用")
        except ImportError:
            print(f"  ✘ 缺 {m}，运行环境没装好")
    ok = True
    try:
        ff = ffmpeg()
        enc = subprocess.run([ff, "-hide_banner", "-encoders"], capture_output=True, text=True,
                             encoding="utf-8", errors="replace").stdout
        for c, lab in (("aac", "m4r（iPhone）"), ("libmp3lame", "mp3（安卓）")):
            if re.search(rf"\s{c}\s", enc):
                print(f"  能出 {lab}")
            else:
                ok = False
                print(f"  ✘ 出不了 {lab}")
    except hk.UserError as e:
        ok = False
        print(f"  ✘ {e}")
    print("本技能不联网、不用 Key。")
    print("结论：可以用。" if ok else "结论：运行环境有问题，重新跑一次让它自动装。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="ring.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    kinds = list(R.KINDS)
    c = s.add_parser("info", help="看歌多长，推荐从哪剪（出波形图）")
    c.add_argument("--in", dest="input", required=True)
    c.add_argument("--kind", choices=kinds, default="来电")
    c.add_argument("--len")
    c.add_argument("--out")
    c = s.add_parser("make", help="剪铃声，出 m4r 和 mp3")
    c.add_argument("--in", dest="input", required=True, help="歌或视频文件")
    c.add_argument("--start", help="从哪开始，比如 1:05；不写就自动挑最响的一段")
    c.add_argument("--end", help="到哪结束")
    c.add_argument("--len", help="剪多长（秒）")
    c.add_argument("--kind", choices=kinds, default="来电", help="来电 30 秒、闹钟 30 秒（慢慢变响）、短信 5 秒、通知 3 秒")
    c.add_argument("--fade-in", type=float)
    c.add_argument("--fade-out", type=float)
    c.add_argument("--volume", help="auto（默认）、0（原样）、+3、-2（分贝）")
    c.add_argument("--phone", choices=["both", "iphone", "android"], default="both")
    c.add_argument("--name", help="铃声叫什么")
    c.add_argument("--out")
    c = s.add_parser("howto", help="各家手机怎么设铃声")
    c.add_argument("--phone")
    c = s.add_parser("sample", help="合成一首示例曲子来试")
    c.add_argument("--out")
    return hk.run(p, {"info": cmd_info, "make": cmd_make, "howto": cmd_howto, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
