"""合成：分镜 + 配音 + 字幕 + 背景音乐 → MP4（ffmpeg，本机，不花钱）。"""
from __future__ import annotations

import contextlib
import os
import platform
import shutil
import subprocess
import tempfile
import uuid
import wave
from pathlib import Path

FPS = 30
XF = 0.35           # 画面之间交叉淡化的秒数
GAP = 0.22          # 同一画面里两段话之间的停顿
SCENE_GAP = 0.45    # 换画面时的停顿
LEAD, TAIL = 0.35, 1.0
EMPTY = 2.5         # 没有句子的画面停留多久
ZOOM = 0.035        # 每个画面慢慢放大的幅度
CANVAS = {"9:16": (1080, 1920), "3:4": (1080, 1440), "16:9": (1920, 1080)}
BGM_VOL = 0.16


class RenderError(Exception):
    pass


@contextlib.contextmanager
def work_tmp():
    """临时目录。Windows 上 Python 3.12.4 起 tempfile 建的目录只给本人账户访问，
    Codex 沙箱的受限令牌进不去（写字幕就报拒绝访问），所以用普通 mkdir 建。"""
    base = Path(tempfile.gettempdir())
    while True:
        d = base / f"zy-render-{uuid.uuid4().hex[:10]}"
        try:
            d.mkdir()
            break
        except FileExistsError:
            continue
    try:
        yield d
    finally:
        shutil.rmtree(d, ignore_errors=True)


def ffmpeg_exe() -> str:
    try:
        import imageio_ffmpeg
        return imageio_ffmpeg.get_ffmpeg_exe()
    except Exception as e:  # noqa: BLE001
        raise RenderError(f"内置的音视频工具没有准备好（{e}），请运行 doctor") from None


def has_ass(ff: str) -> bool:
    import re
    out = subprocess.run([ff, "-hide_banner", "-filters"], capture_output=True, text=True, encoding="utf-8",
                         errors="replace").stdout
    return bool(re.search(r"^\s*\S+\s+ass\s", out, re.M))


def media_seconds(ff: str, p: Path) -> float:
    import re
    r = subprocess.run([ff, "-hide_banner", "-i", str(p)], capture_output=True, text=True, encoding="utf-8", errors="replace")
    m = re.search(r"Duration:\s*(\d+):(\d+):(\d+(?:\.\d+)?)", r.stderr)
    if not m:
        raise RenderError(f"读不出 {p.name} 的时长，文件可能损坏")
    return int(m[1]) * 3600 + int(m[2]) * 60 + float(m[3])


def font() -> tuple[str, list[Path]]:
    """Windows 版 ffmpeg 按名字找不到系统字体，要把字体文件带进 fontsdir。"""
    sysname = platform.system()
    if sysname == "Darwin":
        return "PingFang SC", []
    if sysname == "Windows":
        fonts = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
        for files, name in ((("msyh.ttc", "msyhbd.ttc"), "Microsoft YaHei"), (("msyh.ttf", "msyhbd.ttf"), "Microsoft YaHei"),
                            (("simhei.ttf",), "SimHei")):
            if (fonts / files[0]).exists():
                return name, [fonts / f for f in files if (fonts / f).exists()]
        return "Microsoft YaHei", []
    return "Noto Sans CJK SC", []


# ---------------------------------------------------------------- 时间线

def timeline(scenes: list[dict], durs: dict[str, float], groups_of) -> tuple[list[dict], float]:
    """scenes[i]["lines"] 按 groups_of 分成连着念的段，每段对应 durs[段的键]。
    返回 [{start, end, image, utts: [{key, start, dur, lines: [(text, start, end)]}]}] 和总时长。"""
    t = LEAD
    out = []
    for si, sc in enumerate(scenes):
        start = 0.0 if si == 0 else t
        utts = []
        for g in groups_of(sc):
            d = durs[g["key"]]
            ws = [max(1, w) for w in g["weights"]]
            lines, acc = [], t
            for text, w in zip(g["shows"], ws):
                seg = d * w / sum(ws)
                lines.append((text, acc, acc + seg))
                acc += seg
            utts.append({"key": g["key"], "start": t, "dur": d, "lines": lines})
            t += d + GAP
        if not utts:
            t += EMPTY
        else:
            t += SCENE_GAP - GAP
        out.append({"start": start, "image": sc.get("path"), "region": sc.get("region"), "utts": utts})
    total = t - SCENE_GAP + TAIL if scenes[-1]["lines"] else t
    for i, sc in enumerate(out):
        sc["end"] = out[i + 1]["start"] if i + 1 < len(out) else total
    return out, total


def narration(tl: list[dict], wavs: dict[str, Path], total: float, out: Path, rate: int = 24000) -> None:
    buf = bytearray(int(total * rate) * 2)
    for sc in tl:
        for u in sc["utts"]:
            with wave.open(str(wavs[u["key"]]), "rb") as w:
                data = w.readframes(w.getnframes())
            pos = int(u["start"] * rate) * 2
            data = data[: max(0, len(buf) - pos)]
            buf[pos:pos + len(data)] = data
    with wave.open(str(out), "wb") as w:
        w.setnchannels(1)
        w.setsampwidth(2)
        w.setframerate(rate)
        w.writeframes(bytes(buf))


# ---------------------------------------------------------------- 画面

def layout(ratio: str) -> dict:
    W, H = CANVAS[ratio]
    if ratio == "9:16":
        # 3:4 的卡片放上面，下面留出字幕区
        box = (0, 150, W, 1440)
        return {"W": W, "H": H, "box": box, "sub_size": 60, "sub_margin": 190, "sub_box": True, "row": 15}
    if ratio == "16:9":
        # 横屏：图放上面，底下一条留给字幕
        return {"W": W, "H": H, "box": (80, 40, W - 160, 830), "sub_size": 52, "sub_margin": 48, "sub_box": True,
                "row": 30}
    # 卡片底部有页脚，字幕抬到页脚上面
    return {"W": W, "H": H, "box": (0, 0, W, H), "sub_size": 52, "sub_margin": 160, "sub_box": True, "row": 15}


def compose(img: Path | None, lay: dict, bg_color: str, out: Path, region=None) -> None:
    """一张图 → 画布大小的 PNG：模糊放大的原图做底，原图按比例放进卡片区。region=(x0,y0,x1,y1) 只用图的这一块。"""
    from PIL import Image, ImageEnhance, ImageFilter, ImageOps
    W, H = lay["W"], lay["H"]
    if img is None:
        Image.new("RGB", (W, H), bg_color).save(out)
        return
    if img.suffix.lower() in (".heic", ".heif"):
        import pillow_heif
        pillow_heif.register_heif_opener()
    im = ImageOps.exif_transpose(Image.open(img)).convert("RGB")
    edge = flat_edges(im)  # 放大局部时切口会穿过内容，按整张图的边缘判断
    if region:
        w, h = im.size
        im = im.crop((round(region[0] * w), round(region[1] * h), round(region[2] * w), round(region[3] * h)))
    x0, y0, bw, bh = lay["box"]
    fg = ImageOps.contain(im, (bw, bh), Image.LANCZOS)
    x = x0 + (bw - fg.width) // 2
    y = y0 + (bh - fg.height) // 2
    if edge:
        # 卡片类的图边缘是纯色，模糊铺底会变成一片灰；直接用边缘的颜色铺满，看不出接缝
        bg = Image.new("RGB", (W, H), edge)
        bg.paste(fg, (x, y))
        bg.save(out)
        return
    bg = ImageOps.fit(im, (W // 4, H // 4), Image.LANCZOS).filter(ImageFilter.GaussianBlur(12))
    bg = ImageEnhance.Brightness(bg.resize((W, H), Image.LANCZOS)).enhance(0.62)
    bg.paste(fg, (x, y))
    bg.save(out)


def flat_edges(im) -> tuple[int, int, int] | None:
    """四条边都是纯色时返回边缘的平均色，否则 None。"""
    from PIL import ImageStat
    w, h = im.size
    k = max(1, min(w, h) // 60)
    stats = [ImageStat.Stat(im.crop(b)) for b in ((0, 0, w, k), (0, h - k, w, h), (0, 0, k, h), (w - k, 0, w, h))]
    if any(max(s.stddev) >= 12 for s in stats):
        return None
    return tuple(round(sum(s.mean[c] for s in stats) / 4) for c in range(3))


def ass_ts(t: float) -> str:
    cs = int(round(max(t, 0) * 100))
    return f"{cs // 360000}:{cs // 6000 % 60:02d}:{cs // 100 % 60:02d}.{cs % 100:02d}"


def ass_text(lay: dict, cues: list[tuple[float, float, list[str]]], center: bool,
             labels: list[tuple[float, float, str]]) -> str:
    W, H, size = lay["W"], lay["H"], lay["sub_size"]
    if center:
        size = round(size * 1.35)
    box = lay["sub_box"] and not center
    border = "3" if box else "1"
    outc = "&H50000000" if box else "&H00000000"
    back = "&H78000000"
    outline = size * 0.22 if box else size * 0.07
    shadow = 0 if box else size * 0.03
    align = 5 if center else 2
    head = f"""[Script Info]
ScriptType: v4.00+
PlayResX: {W}
PlayResY: {H}
WrapStyle: 2
ScaledBorderAndShadow: yes

[V4+ Styles]
Format: Name, Fontname, Fontsize, PrimaryColour, SecondaryColour, OutlineColour, BackColour, Bold, Italic, Underline, StrikeOut, ScaleX, ScaleY, Spacing, Angle, BorderStyle, Outline, Shadow, Alignment, MarginL, MarginR, MarginV, Encoding
Style: Default,{{FONT}},{size},&H00FFFFFF,&H00FFFFFF,{outc},{back},1,0,0,0,100,100,1,0,{border},{outline:.1f},{shadow:.1f},{align},70,70,{lay['sub_margin']},1
Style: Label,{{FONT}},30,&H00FFFFFF,&H00FFFFFF,&H00000000,&H80000000,0,0,0,0,100,100,0,0,3,6,0,7,36,36,36,1

[Events]
Format: Layer, Start, End, Style, Name, MarginL, MarginR, MarginV, Effect, Text
"""
    esc = lambda s: s.replace("{", "｛").replace("}", "｝").replace("\\", "＼")
    rows = [f"Dialogue: 0,{ass_ts(s)},{ass_ts(e)},Default,,0,0,0,," + "\\N".join(esc(x) for x in lines)
            for s, e, lines in cues]
    rows += [f"Dialogue: 1,{ass_ts(s)},{ass_ts(e)},Label,,0,0,0,,{esc(t)}" for s, e, t in labels]
    return head + "\n".join(rows) + "\n"


def srt_text(cues: list[tuple[float, float, list[str]]]) -> str:
    def ts(t: float) -> str:
        ms = int(round(max(t, 0) * 1000))
        return f"{ms // 3600000:02d}:{ms // 60000 % 60:02d}:{ms // 1000 % 60:02d},{ms % 1000:03d}"
    return "\n".join(f"{i}\n{ts(s)} --> {ts(e)}\n" + "\n".join(lines) + "\n" for i, (s, e, lines) in enumerate(cues, 1))


def render(tl: list[dict], total: float, ratio: str, narr: Path, ass: str, out: Path, *, bg_color: str,
           motion: bool, bgm: Path | None, hook: Path | None, say=print) -> None:
    ff = ffmpeg_exe()
    lay = layout(ratio)
    W, H = lay["W"], lay["H"]
    fontname, font_files = font()
    with work_tmp() as tmp:
        (tmp / "subs.ass").write_text(ass.replace("{FONT}", fontname), encoding="utf-8")
        if font_files:
            (tmp / "fonts").mkdir()
            for f in font_files:
                shutil.copy(f, tmp / "fonts" / f.name)
        args, g = [], ""
        n = len(tl)
        for i, sc in enumerate(tl):
            a = sc["start"] - (XF / 2 if i else 0)
            b = sc["end"] + (XF / 2 if i + 1 < n else 0)
            L = b - a
            frames = max(1, round(L * FPS))
            png = tmp / f"s{i:02d}.png"
            compose(sc["image"], lay, bg_color, png, sc.get("region"))
            if i == 0 and hook:
                args += ["-stream_loop", "-1", "-t", f"{L:.3f}", "-i", str(hook)]
                # 循环 + 截断后帧率会变成未知，xfade 要求恒定帧率，所以 fps 放最后
                g += (f"[{i}:v]scale={W}:{H}:force_original_aspect_ratio=increase,crop={W}:{H},"
                      f"setsar=1,format=yuv420p,trim=duration={L:.3f},setpts=PTS-STARTPTS,fps={FPS}[s{i}];")
                continue
            args += ["-loop", "1", "-framerate", str(FPS), "-t", f"{L:.3f}", "-i", png.name]
            if motion and sc["image"] is not None:
                # 先放大 2 倍再缩小，避免逐帧放大时画面抖动
                z = f"1+{ZOOM}*on/{frames}"
                g += (f"[{i}:v]scale={W * 2}:{H * 2},zoompan=z='{z}':x='iw/2-(iw/zoom/2)':y='ih/2-(ih/zoom/2)'"
                      f":d=1:s={W}x{H}:fps={FPS},setsar=1,format=yuv420p[s{i}];")
            else:
                g += f"[{i}:v]fps={FPS},setsar=1,format=yuv420p[s{i}];"
        last = "s0"
        for i in range(1, n):
            off = tl[i]["start"] - XF / 2
            g += f"[{last}][s{i}]xfade=transition=fade:duration={XF}:offset={off:.3f}[x{i}];"
            last = f"x{i}"
        g += f"[{last}]ass=subs.ass" + (":fontsdir=fonts" if font_files else "") + f",trim=duration={total:.3f}[v];"
        ai = n
        args += ["-i", str(narr)]
        if bgm:
            args += ["-stream_loop", "-1", "-i", str(bgm)]
            fade = max(0.0, total - 2.0)
            st = "aformat=sample_rates=44100:channel_layouts=stereo"
            # 单声道直接转立体声会小 3 dB，配音要两边都原样
            mono2st = "aformat=sample_rates=44100:channel_layouts=mono,pan=stereo|c0=c0|c1=c0"
            g += (f"[{ai}:a]aresample=44100,{mono2st},asplit=2[nv][sc];"
                  f"[{ai + 1}:a]aresample=44100,{st},volume={BGM_VOL},atrim=duration={total:.3f},"
                  f"afade=t=in:d=1,afade=t=out:st={fade:.3f}:d=2[bg];"
                  f"[bg][sc]sidechaincompress=threshold=0.03:ratio=6:attack=20:release=400[duck];"
                  f"[nv][duck]amix=inputs=2:duration=first:normalize=0,alimiter=limit=0.95:level=disabled[a]")
        else:
            g += f"[{ai}:a]aresample=44100,apad,atrim=duration={total:.3f}[a]"
        part = out.with_name(out.stem + ".part.mp4")
        cmd = [ff, "-hide_banner", "-loglevel", "error", "-stats", "-y", *args, "-filter_complex", g,
               "-map", "[v]", "-map", "[a]", "-r", str(FPS), "-c:v", "libx264", "-preset", "faster", "-crf", "20",
               "-pix_fmt", "yuv420p", "-c:a", "aac", "-b:a", "160k", "-ar", "44100", "-movflags", "+faststart",
               "-t", f"{total:.3f}", str(part)]
        r = subprocess.run(cmd, cwd=tmp, capture_output=True, text=True, encoding="utf-8", errors="replace")
        if r.returncode != 0 or not part.exists():
            part.unlink(missing_ok=True)
            tail = "\n".join((r.stderr or "").strip().splitlines()[-6:])
            raise RenderError(f"合成失败：{tail[-600:]}")
        part.replace(out)


def poster(video: Path, t: float, out: Path) -> None:
    ff = ffmpeg_exe()
    subprocess.run([ff, "-hide_banner", "-loglevel", "error", "-y", "-ss", f"{t:.2f}", "-i", str(video),
                    "-frames:v", "1", str(out)], capture_output=True)
