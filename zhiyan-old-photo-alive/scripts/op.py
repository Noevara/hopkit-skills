"""老照片动起来（本机版）：老照片修复（裁边、去斑点划痕、去泛黄偏色、降噪、提亮、锐化，出前后对比图），
再做成镜头缓慢推近、平移、前后景有视差的短视频，可加老电影质感。全部在本机算，不上传照片、不花钱。"""
from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import json
import math
import re
import sys
import time
from pathlib import Path

import hk_route as hk

IMAGE_EXT = {".jpg", ".jpeg", ".png", ".webp", ".heic", ".heif", ".bmp", ".tif", ".tiff"}
MOVES = {"推近": "push_in", "拉远": "pull_out", "左移": "orbit_left", "右移": "orbit_right", "上升": "rise", "下降": "sink"}
LOOKS = ("老电影", "干净", "暖光")
RATIOS = {"9:16": (1080, 1920), "16:9": (1920, 1080), "1:1": (1080, 1080), "3:4": (1080, 1440), "4:3": (1440, 1080)}
FOLLOW = "跟随照片"
FIX_DIR, ALIVE_DIR = "老照片修复", "老照片动起来"


def ffmpeg_exe() -> str:
    try:
        import imageio_ffmpeg
        return imageio_ffmpeg.get_ffmpeg_exe()
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"内置的视频编码工具没有准备好（{type(e).__name__}），先跑 doctor") from None


def photos(items) -> list[Path]:
    out = []
    for x in items:
        p = Path(x).expanduser()
        if p.is_dir():
            out += sorted(f for f in p.iterdir() if f.suffix.lower() in IMAGE_EXT and not f.name.startswith(".")
                          and not re.search(r"_(修复|对比|预览)(_\d+)?$", f.stem))
        elif p.is_file():
            if p.suffix.lower() not in IMAGE_EXT:
                raise hk.UserError(f"{p.name} 不是照片（支持 {' / '.join(sorted(IMAGE_EXT))}）")
            out.append(p)
        else:
            raise hk.UserError(f"找不到：{x}")
    out = list(dict.fromkeys(out))
    if not out:
        raise hk.UserError("没找到照片：给照片文件，或者放照片的文件夹")
    return out


def check_opts(a):
    import op_fix
    for k in ("spots", "denoise"):
        if getattr(a, k) not in op_fix.LEVEL:
            raise hk.UserError(f"--{k} 只能是 关 / 轻 / 中 / 强")
    if a.tone not in op_fix.TONES:
        raise hk.UserError(f"--tone 只能是 {' / '.join(op_fix.TONES)}")


def repair(path: Path, a, log=print):
    import op_fix
    rgb = op_fix.load(path)
    if max(rgb.shape[:2]) > 4096:
        import cv2
        k = 4096 / max(rgb.shape[:2])
        rgb = cv2.resize(rgb, None, fx=k, fy=k, interpolation=cv2.INTER_AREA)
    out, steps, mono = op_fix.fix(rgb, crop=not a.no_crop, spots=a.spots, denoise=a.denoise, tone=a.tone,
                                  sharpen=not a.no_sharpen, upscale=not a.no_upscale, log=log)
    return rgb, out, steps, mono


# ---------- fix ----------

def cmd_fix(a):
    import op_fix
    import draw_util as U
    check_opts(a)
    files = photos(a.photos)
    folder = Path(a.out).expanduser() if a.out else Path.cwd() / FIX_DIR
    font = U.F("bold", 40)
    done = 0
    for f in files:
        t = time.time()
        try:
            before, after, steps, mono = repair(f, a)
        except hk.UserError as e:
            print(f"✘ {f.name}：{e}")
            continue
        p = op_fix.save(after, hk.new_path(folder / f"{f.stem}_修复.jpg"))
        c = op_fix.compare(before, after, hk.new_path(folder / f"{f.stem}_对比.jpg"), font)
        print(f"✔ {f.name}（{'黑白' if mono else '彩色'}，{time.time() - t:.0f} 秒）")
        for s in steps:
            print(f"    · {s}")
        print(f"    修复后：{p}\n    对比图：{c}")
        done += 1
    print(f"\n{done}/{len(files)} 张修好了，原照片没改动。")
    if done:
        print("请打开对比图看一眼：脸、眼睛、文字有没有被误当斑点抹掉。抹多了就 --spots 轻（或 关）；"
              "颜色不对就换 --tone（黑白 / 暖棕 / 保持）；觉得太“油画”就 --denoise 轻。")
        print("想让照片动起来：alive 照片（会先按同样的方法修复）。")
    return 0 if done else 2


# ---------- alive ----------

def parse_pair(s, name):
    try:
        x, y = (float(v) for v in s.replace("，", ",").split(","))
    except ValueError:
        raise hk.UserError(f"{name} 写成「横,竖」两个 0～1 的数，比如 0.5,0.35") from None
    if not (0 <= x <= 1 and 0 <= y <= 1):
        raise hk.UserError(f"{name} 的两个数都要在 0～1 之间（0 是左 / 上，1 是右 / 下）")
    return x, y


def pick_size(ratio, iw, ih, draft):
    if ratio == FOLLOW:
        ratio = min(RATIOS, key=lambda r: abs(math.log((RATIOS[r][0] / RATIOS[r][1]) / (iw / ih))))
    if ratio not in RATIOS:
        raise hk.UserError(f"--ratio 只能是 {FOLLOW} / {' / '.join(RATIOS)}")
    w, h = RATIOS[ratio]
    return (ratio, w // 2, h // 2) if draft else (ratio, w, h)


def film_look(look, w, h, mono, seed=7):
    """每一帧加上的质感：老电影 = 颗粒 + 轻微闪烁 + 暗角；暖光 = 暖色 + 暗角；干净 = 不加。"""
    import numpy as np
    if look == "干净":
        return None
    yy, xx = np.mgrid[0:h, 0:w].astype(np.float32)
    r = np.sqrt(((xx - w / 2) / (w / 2)) ** 2 + ((yy - h / 2) / (h / 2)) ** 2)
    vig = (1 - 0.28 * np.clip(r - 0.35, 0, None) ** 1.6)[..., None].astype(np.float32)
    rng = np.random.default_rng(seed)
    warm = np.array([1.04, 1.0, 0.92], np.float32)
    grain_n = 6
    grains = [rng.normal(0, 7.0, (h // 2, w // 2)).astype(np.float32) for _ in range(grain_n)]
    flick = rng.normal(0, 0.012, 4096).astype(np.float32)

    def post(frame, i):
        import cv2
        f = frame.astype(np.float32)
        if look == "暖光":
            f = f * warm * vig
        else:
            g = cv2.resize(grains[i % grain_n], (w, h), interpolation=cv2.INTER_LINEAR)[..., None]
            f = (f * (1 + flick[i % len(flick)] + 0.01 * math.sin(i * 0.9)) + g) * vig
            if not mono:
                f = f * 0.97 + f.mean(2, keepdims=True) * 0.03
        return np.clip(f, 0, 255).astype(np.uint8)
    return post


def ensure_model(log=print) -> bool:
    import op_depth
    if op_depth.model_ok():
        return True
    p = op_depth.model_path()
    if p.exists():
        p.unlink()
    log(f"第一次用，下载景深模型（{op_depth.MODEL_SIZE / 1e6:.0f} MB，只要一次）…")
    return op_depth.download(log=lambda s: log(s))


def cmd_alive(a):
    import numpy as np
    import op_depth
    import op_fix
    import op_render
    check_opts(a)
    if a.move not in MOVES:
        raise hk.UserError(f"--move 只能是 {' / '.join(MOVES)}")
    if a.look not in LOOKS:
        raise hk.UserError(f"--look 只能是 {' / '.join(LOOKS)}")
    if not 3 <= a.seconds <= 12:
        raise hk.UserError("--seconds 写 3～12 秒（老照片镜头慢，6 秒左右最舒服）")
    if not 0 <= a.parallax <= 0.06:
        raise hk.UserError("--parallax 写 0～0.06（默认 0.03；0 是不要前后景视差）")
    focus = parse_pair(a.focus, "--focus") if a.focus else None
    files = photos(a.photos)
    if len(files) > 1:
        raise hk.UserError("alive 一次做一张；多张先用 fix 批量修好，再一张张做")
    src = files[0]
    ff = ffmpeg_exe()
    t = time.time()
    if a.no_fix:
        rgb = op_fix.load(src)
        steps, mono = [], op_fix.is_mono(rgb)
    else:
        _, rgb, steps, mono = repair(src, a)
    ratio, w, h = pick_size(a.ratio, rgb.shape[1], rgb.shape[0], a.draft)
    depth = None
    if a.parallax > 0:
        if ensure_model():
            digest = hashlib.sha256(np.ascontiguousarray(rgb).tobytes()).hexdigest()[:16]
            depth = op_depth.depth_map(rgb, digest)
        else:
            print("⚠ 景深模型没下载下来（多半是没联网），这次只做整张推拉、平移，没有前后景视差。联网后跑 doctor 再做就有了。")
    if focus is None:
        focus = op_render.auto_focus(depth)
    folder = Path(a.out).expanduser() if a.out else Path.cwd() / ALIVE_DIR
    folder.mkdir(parents=True, exist_ok=True)
    stem = f"{src.stem}_动起来{'_试看' if a.draft else ''}"
    out = hk.new_path(folder / f"{stem}.mp4")
    preview = out.with_name(out.stem + "_预览.jpg")
    move = MOVES[a.move]
    amount = 0.09 if move in ("push_in", "pull_out") else 0.06
    print(f"出片：{a.move}，{a.seconds:g} 秒，{w}×{h}（{ratio}{'，试看版' if a.draft else ''}），{a.look}"
          f"，焦点 {focus[0]:g},{focus[1]:g}")
    for s in steps:
        print(f"  · {s}")
    info = op_render.render(rgb, depth, out, ffmpeg=ff, seconds=a.seconds, move=move, amount=amount,
                            parallax=a.parallax if depth is not None else 0.0, focus=focus, crop_zoom=a.zoom,
                            post=film_look(a.look, w, h, mono), w=w, h=h, preview=preview,
                            crf=24 if a.look == "老电影" else 20)
    used = time.time() - t
    if not a.no_fix:
        op_fix.save(rgb, hk.new_path(folder / f"{src.stem}_修复.jpg"))
    meta = {"照片": src.name, "运动": a.move, "秒数": a.seconds, "比例": ratio, "尺寸": f"{w}x{h}", "质感": a.look,
            "修复": not a.no_fix, "视差": a.parallax if depth is not None else 0, "焦点": list(focus),
            "试看版": a.draft, "用时秒": round(used, 1), "时间": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
    out.with_suffix(".json").write_text(json.dumps(meta, ensure_ascii=False, indent=1), encoding="utf-8")
    if info["crop"][2] < w * 0.55:
        print(f"⚠ 照片本身比较小（用到的部分宽 {info['crop'][2]} 像素，视频宽 {w}），画面会有点软；有更清楚的扫描件就换。")
    print(f"✔ 视频：{out}（用时 {used:.0f} 秒，没有声音，本机做的、不花钱）")
    print(f"  预览（开头、1/4、中间、3/4、结尾）：{preview}")
    print("  看预览：人物边缘（头发、肩膀）有没有被拉扯变形；有就 --parallax 0.015 或换「推近」「拉远」。")
    if a.draft:
        print("  这是试看版（一半分辨率）。满意了去掉 --draft 出正式版。")
    print("  想要人眨眼、微笑、转头这种真正的动作，要用 AI 视频（hopkit-video-clip，付费）。")
    return 0


def doctor():
    import cv2
    import numpy as np
    import op_depth
    print(f"Python {sys.version.split()[0]}，numpy {np.__version__}，opencv {cv2.__version__}")
    try:
        import onnxruntime
        print(f"✔ onnxruntime {onnxruntime.__version__}")
    except ImportError as e:
        if "DLL load failed" in str(e):
            print("✘ 景深组件加载失败：装一下微软的「Visual C++ 运行库」（vc_redist.x64.exe，微软官网下载）再跑 doctor")
        else:
            print(f"✘ 缺少组件：{e.name}，用技能说明里的命令运行（会自动准备环境）")
        return 1
    print(f"✔ 视频编码：{Path(ffmpeg_exe()).name}")
    if not ensure_model():
        print("⚠ 景深模型没下载成功：修复照片不受影响；动起来只能整张推拉，没有前后景视差。联网后再跑 doctor。")
        return 0
    print(f"✔ 景深模型：{op_depth.model_path()}")
    yy, xx = np.mgrid[0:518, 0:518]
    t = time.time()
    op_depth.infer(np.stack([xx % 256, yy % 256, (xx + yy) % 256], -1).astype(np.uint8))
    print(f"✔ 景深试算通过（{time.time() - t:.1f} 秒）")
    print("修复和动起来都在本机算，不上传照片、不花钱。\n结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="op.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    for name, hp in (("fix", "修复老照片（可以一次给多张或一个文件夹），出修复后的照片和前后对比图"),
                     ("alive", "老照片做成镜头缓慢运动、前后景有视差的短视频（先自动修复）")):
        c = s.add_parser(name, help=hp)
        c.add_argument("photos", nargs="+")
        c.add_argument("--spots", default="中", help="去斑点划痕：关 / 轻 / 中（默认）/ 强")
        c.add_argument("--denoise", default="中", help="去颗粒噪点：关 / 轻 / 中（默认）/ 强")
        c.add_argument("--tone", default="自动", help="颜色：自动（默认）/ 黑白 / 暖棕 / 保持")
        c.add_argument("--no-crop", action="store_true", help="不裁四周的白边、相纸边")
        c.add_argument("--no-sharpen", action="store_true", help="不锐化")
        c.add_argument("--no-upscale", action="store_true", help="小照片不放大")
        c.add_argument("--out", help="保存的文件夹")
    c = s.choices["alive"]
    c.add_argument("--no-fix", action="store_true", help="不修复，直接用原照片")
    c.add_argument("--move", default="推近", help=f"{' / '.join(MOVES)}，默认推近")
    c.add_argument("--seconds", type=float, default=6, help="3～12 秒，默认 6")
    c.add_argument("--ratio", default=FOLLOW, help=f"{FOLLOW}（默认）/ {' / '.join(RATIOS)}")
    c.add_argument("--look", default="老电影", help="老电影（默认，颗粒、轻微闪烁、暗角）/ 干净 / 暖光")
    c.add_argument("--parallax", type=float, default=0.03, help="前后景视差 0～0.06，默认 0.03；边缘被拉扯就调小")
    c.add_argument("--focus", help="焦点「横,竖」（0～1），默认自动放在人脸、主体上")
    c.add_argument("--zoom", type=float, default=1.0, help="1～2，越大裁得越紧，默认 1")
    c.add_argument("--draft", action="store_true", help="试看版：一半分辨率，出得快")
    return hk.run(p, {"fix": cmd_fix, "alive": cmd_alive}, argv)


if __name__ == "__main__":
    sys.exit(main())
