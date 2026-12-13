"""AI 短剧合成（本机 ffmpeg，不花钱）：每个镜头先做成同规格的无声片段，拼接后烧字幕、混音、压低配乐。"""
from __future__ import annotations

import re
import shutil
import subprocess
import sys
import wave
from array import array
from pathlib import Path

import sv_render as sr

FPS = 30
RATE = 48000
LEAD, GAP, TAIL = 0.3, 0.25, 0.5
STILL_MIN = 2.5
ZOOM = 0.05
BGM_VOL = 0.18
CANVAS = {("9:16", False): (720, 1280), ("9:16", True): (1080, 1920),
          ("16:9", False): (1280, 720), ("16:9", True): (1920, 1080)}

RenderError = sr.RenderError


def canvas(ratio: str, hd: bool) -> tuple[int, int]:
    return CANVAS[(ratio, hd)]


def run(ff: str, args: list, cwd: Path | None = None) -> str:
    r = subprocess.run([ff, "-hide_banner", "-nostdin", "-y", *map(str, args)], cwd=cwd, capture_output=True,
                       text=True, encoding="utf-8", errors="replace")
    if r.returncode != 0:
        tail = "\n".join((r.stderr or "").strip().splitlines()[-5:])
        raise RenderError(f"合成失败：{tail[-500:]}")
    return r.stderr


def has_audio(ff: str, p: Path) -> bool:
    r = subprocess.run([ff, "-hide_banner", "-i", str(p)], capture_output=True, text=True, encoding="utf-8", errors="replace")
    return "Audio:" in r.stderr


def to_pcm(ff: str, src: Path, out: Path, norm: bool = True) -> float:
    """任意音频 / 视频的声音 → 48kHz 单声道 WAV；norm 时统一响度，让配音和原声音量接近。返回秒数。"""
    af = ["-af", "loudnorm=I=-18:TP=-2:LRA=11"] if norm else []
    run(ff, ["-i", src, "-vn", *af, "-ac", 1, "-ar", RATE, "-c:a", "pcm_s16le", out])
    with wave.open(str(out), "rb") as w:
        return w.getnframes() / w.getframerate()


def silences(ff: str, wav: Path, noise: str = "-32dB", dur: float = 0.2) -> list[tuple[float, float]]:
    err = run(ff, ["-i", wav, "-af", f"silencedetect=noise={noise}:d={dur}", "-f", "null", "-"])
    starts = [float(x) for x in re.findall(r"silence_start:\s*(-?[\d.]+)", err)]
    ends = [float(x) for x in re.findall(r"silence_end:\s*(-?[\d.]+)", err)]
    out = []
    for i, s in enumerate(starts):
        out.append((max(0.0, s), ends[i] if i < len(ends) else 1e9))
    return out


def mix(placements: list[tuple[Path, float]], total: float, out: Path) -> None:
    """把若干段 48kHz 单声道 WAV 叠到一条时间线上（相加，不覆盖），超出范围的截掉。"""
    n = int(total * RATE) + 1
    buf = array("i", bytes(4 * n))
    for p, start in placements:
        with wave.open(str(p), "rb") as w:
            data = array("h")
            data.frombytes(w.readframes(w.getnframes()))
        if sys.byteorder == "big":
            data.byteswap()
        off = max(0, int(start * RATE))
        m = min(len(data), n - off)
        for i in range(m):
            buf[off + i] += data[i]
    pcm = array("h", (32767 if v > 32767 else -32768 if v < -32768 else v for v in buf))
    if sys.byteorder == "big":
        pcm.byteswap()
    with wave.open(str(out), "wb") as w:
        w.setnchannels(1)
        w.setsampwidth(2)
        w.setframerate(RATE)
        w.writeframes(pcm.tobytes())


def still_segment(ff: str, img: Path, dur: float, size: tuple[int, int], out: Path, zoom_in: bool = True) -> None:
    W, H = size
    frames = max(1, round(dur * FPS))
    z = f"1+{ZOOM}*on/{frames}" if zoom_in else f"{1 + ZOOM}-{ZOOM}*on/{frames}"
    vf = (f"scale={W * 2}:{H * 2}:force_original_aspect_ratio=increase:out_range=tv,crop={W * 2}:{H * 2},"
          f"zoompan=z='{z}':x='iw/2-(iw/zoom/2)':y='ih/2-(ih/zoom/2)':d=1:s={W}x{H}:fps={FPS},setsar=1,format=yuv420p")
    run(ff, ["-loop", 1, "-framerate", FPS, "-t", f"{dur:.3f}", "-i", img, "-vf", vf, "-frames:v", frames,
             "-an", "-c:v", "libx264", "-preset", "faster", "-crf", 20, "-pix_fmt", "yuv420p", "-color_range", "tv", out])


def clip_segment(ff: str, clip: Path, clip_sec: float, dur: float, size: tuple[int, int], out: Path) -> None:
    """视频片段缩放裁成画布大小；dur 比片段长时最后一帧停住补齐。"""
    W, H = size
    vf = f"scale={W}:{H}:force_original_aspect_ratio=increase:out_range=tv,crop={W}:{H},setsar=1,fps={FPS},format=yuv420p"
    if dur > clip_sec + 0.02:
        vf += f",tpad=stop_mode=clone:stop_duration={dur - clip_sec + 0.1:.3f}"
    run(ff, ["-i", clip, "-vf", vf, "-t", f"{dur:.3f}", "-an", "-c:v", "libx264", "-preset", "faster", "-crf", 20,
             "-pix_fmt", "yuv420p", "-color_range", "tv", out])


def concat(ff: str, parts: list[Path], out: Path) -> None:
    lst = out.with_suffix(".txt")
    lst.write_text("".join(f"file '{p.name}'\n" for p in parts), encoding="utf-8")
    run(ff, ["-f", "concat", "-safe", 0, "-i", lst.name, "-c", "copy", out.name], cwd=out.parent)


def ass_text(size: tuple[int, int], cues: list[tuple[float, float, str, str]], title: str, total: float) -> str:
    """cues: (开始, 结束, 'Sub'|'Narr', 文字)。左上角固定「AI 生成内容」，开头 2.5 秒显示集标题。"""
    W, H = size
    k = W / 720 if W < H else H / 720
    sub, narr, tag, ttl = round(40 * k), round(38 * k), round(22 * k), round(46 * k)
    mv = round(H * (0.16 if W < H else 0.07))
    head = f"""[Script Info]
ScriptType: v4.00+
PlayResX: {W}
PlayResY: {H}
WrapStyle: 0
ScaledBorderAndShadow: yes

[V4+ Styles]
Format: Name, Fontname, Fontsize, PrimaryColour, SecondaryColour, OutlineColour, BackColour, Bold, Italic, Underline, StrikeOut, ScaleX, ScaleY, Spacing, Angle, BorderStyle, Outline, Shadow, Alignment, MarginL, MarginR, MarginV, Encoding
Style: Sub,{{FONT}},{sub},&H00FFFFFF,&H00FFFFFF,&H00000000,&H64000000,1,0,0,0,100,100,0,0,1,{3 * k:.1f},{1 * k:.1f},2,{round(40 * k)},{round(40 * k)},{mv},1
Style: Narr,{{FONT}},{narr},&H0080E0FF,&H00FFFFFF,&H00000000,&H64000000,1,0,0,0,100,100,0,0,1,{3 * k:.1f},{1 * k:.1f},2,{round(40 * k)},{round(40 * k)},{mv},1
Style: Tag,{{FONT}},{tag},&H40FFFFFF,&H00FFFFFF,&H80000000,&H00000000,0,0,0,0,100,100,0,0,1,{1.5 * k:.1f},0,7,{round(20 * k)},{round(20 * k)},{round(20 * k)},1
Style: Title,{{FONT}},{ttl},&H00FFFFFF,&H00FFFFFF,&H00000000,&H64000000,1,0,0,0,100,100,2,0,1,{3.5 * k:.1f},{1.5 * k:.1f},8,{round(40 * k)},{round(40 * k)},{round(H * 0.12)},1

[Events]
Format: Layer, Start, End, Style, Name, MarginL, MarginR, MarginV, Effect, Text
"""
    esc = lambda s: s.replace("{", "｛").replace("}", "｝").replace("\\", "＼")
    rows = [f"Dialogue: 0,{sr.ass_ts(a)},{sr.ass_ts(b)},{st},,0,0,0,,{esc(t)}" for a, b, st, t in cues]
    rows.append(f"Dialogue: 2,{sr.ass_ts(0)},{sr.ass_ts(total)},Tag,,0,0,0,,AI 生成内容")
    if title:
        rows.append(f"Dialogue: 1,{sr.ass_ts(0)},{sr.ass_ts(min(2.5, total))},Title,,0,0,0,,{{\\fad(200,400)}}{esc(title)}")
    return head + "\n".join(rows) + "\n"


def final(ff: str, video: Path, voice: Path, bgm: Path | None, ass: str, total: float, out: Path, tmp: Path) -> None:
    fontname, font_files = sr.font()
    (tmp / "subs.ass").write_text(ass.replace("{FONT}", fontname), encoding="utf-8")
    if font_files:
        (tmp / "fonts").mkdir(exist_ok=True)
        for f in font_files:
            shutil.copy(f, tmp / "fonts" / f.name)
    shutil.copy(video, tmp / "v.mp4")
    shutil.copy(voice, tmp / "a.wav")
    args = ["-i", "v.mp4", "-i", "a.wav"]
    g = "[0:v]ass=subs.ass" + (":fontsdir=fonts" if font_files else "") + "[v];"
    stereo = "aresample=44100,aformat=sample_rates=44100:channel_layouts=stereo"
    # 单声道直接转立体声会小 3 dB，配音要两边都原样
    voice_st = "aresample=44100,aformat=sample_rates=44100:channel_layouts=mono,pan=stereo|c0=c0|c1=c0"
    if bgm:
        shutil.copy(bgm, tmp / ("bgm" + bgm.suffix))
        args += ["-stream_loop", "-1", "-i", "bgm" + bgm.suffix]
        fade = max(0.0, total - 2.0)
        g += (f"[1:a]{voice_st},apad,atrim=duration={total:.3f},asplit=2[nv][sc];"
              f"[2:a]{stereo},volume={BGM_VOL},atrim=duration={total:.3f},afade=t=in:d=1,afade=t=out:st={fade:.3f}:d=2[bg];"
              f"[bg][sc]sidechaincompress=threshold=0.03:ratio=6:attack=20:release=400[duck];"
              f"[nv][duck]amix=inputs=2:duration=first:normalize=0,alimiter=limit=0.95[a]")
    else:
        g += f"[1:a]{voice_st},apad,atrim=duration={total:.3f}[a]"
    part = out.with_name(out.stem + ".part.mp4")
    try:
        run(ff, [*args, "-filter_complex", g, "-map", "[v]", "-map", "[a]", "-r", FPS, "-c:v", "libx264",
                 "-preset", "faster", "-crf", 20, "-pix_fmt", "yuv420p", "-color_range", "tv", "-c:a", "aac", "-b:a", "160k",
                 "-movflags", "+faststart", "-t", f"{total:.3f}", part.resolve()], cwd=tmp)
    except RenderError:
        part.unlink(missing_ok=True)
        raise
    part.replace(out)
