#!/usr/bin/env python3
"""zhiyan-photo-motion：照片动效（本机出片，不花钱）。

子命令：
  doctor            检查环境，下载并核对深度模型（约 27 MB，只需一次，要联网）
  make --image 图   一张照片做成镜头缓慢运动的视频：推近 / 拉远 / 左移 / 右移 / 上升 / 下降，前后景有视差，可加粒子
  list              列出这个文件夹里做过的动效

make 只在本机算，不联网、不上传照片。没有深度模型时退成整张图平移 / 推拉（没有前后景视差）。
"""
from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import json
import math
import sys
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

DEFAULT_DIR = "照片动效"
STEM = "动效"
MOVES = {"推近": "push_in", "拉远": "pull_out", "左移": "orbit_left", "右移": "orbit_right", "上升": "rise", "下降": "sink"}
PARTICLES = {"花瓣": "petals", "落叶": "leaves", "雪": "snow", "光斑": "light"}
RATIOS = {"9:16": (1080, 1920), "16:9": (1920, 1080), "1:1": (1080, 1080), "3:4": (1080, 1440), "4:3": (1440, 1080)}
FOLLOW = "跟随照片"
IMAGE_EXT = {".jpg", ".jpeg", ".png", ".webp", ".heic", ".heif", ".bmp"}
MAX_SIDE = 4096
DEFAULT_PARALLAX = 0.035


class UserError(Exception):
    pass


def setup_stdout() -> None:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass


def out_dir(a) -> Path:
    if a.out:
        p = Path(a.out).expanduser().resolve()
        if (p / "draft.md").exists() or (p / "brief.md").exists():  # 内容包：视频放 video/
            p = p / "video"
    else:
        p = Path.cwd() / DEFAULT_DIR
    return p


def ffmpeg_exe() -> str:
    try:
        import imageio_ffmpeg
        return imageio_ffmpeg.get_ffmpeg_exe()
    except Exception as e:  # noqa: BLE001
        raise UserError(f"内置的视频编码工具没有准备好（{e}），请运行 doctor") from None


# ---------------------------------------------------------------- doctor

def cmd_doctor(a) -> int:
    import pm_depth
    print(f"Python {sys.version.split()[0]}")
    try:
        import cv2
        import numpy
        import onnxruntime
        print(f"✓ numpy {numpy.__version__}、opencv {cv2.__version__}、onnxruntime {onnxruntime.__version__}")
    except ImportError as e:
        if "DLL load failed" in str(e):
            print(f"✗ 深度估计组件加载失败（{e}）。请安装微软的「Visual C++ 运行库」（搜索 vc_redist.x64.exe，从微软官网下载）后再运行 doctor")
        else:
            print(f"✗ 缺少依赖：{e.name}。请用技能说明里的命令运行（会自动准备环境）")
        return 1
    print(f"✓ 视频编码工具：{Path(ffmpeg_exe()).name}")

    p = pm_depth.model_path()
    if pm_depth.model_ok():
        print(f"✓ 深度模型已就绪：{p}")
    else:
        if p.exists():
            print("  深度模型文件不完整或核对不上，重新下载")
            p.unlink()
        print(f"  下载深度模型（{pm_depth.MODEL_SIZE / 1e6:.0f} MB，只需一次）…")
        if not pm_depth.download():
            print("⚠ 深度模型没下载成功。make 仍然能出片，但只有整张图平移 / 推拉，没有前后景视差。")
            print("  多半是没联网：Codex 沙箱里请对 doctor 申请在沙箱外运行（提权），或者换个网络再运行 doctor。")
            return 0
        print(f"✓ 深度模型已就绪：{p}")

    import numpy as np
    yy, xx = np.mgrid[0:518, 0:518]
    img = np.stack([xx % 256, yy % 256, (xx + yy) % 256], -1).astype(np.uint8)
    t = time.time()
    pm_depth.infer(img)
    print(f"✓ 深度估计试算通过（{time.time() - t:.1f} 秒）")
    print("可以运行 make 了：make 只在本机算，不联网、不花钱。")
    return 0


# ---------------------------------------------------------------- make

def parse_pair(s: str, name: str) -> tuple[float, float]:
    try:
        x, y = (float(v) for v in s.replace("，", ",").split(","))
    except ValueError:
        raise UserError(f"{name} 要写成「横,竖」两个 0～1 的数，例如 0.5,0.35") from None
    if not (0 <= x <= 1 and 0 <= y <= 1):
        raise UserError(f"{name} 的两个数都要在 0～1 之间（0 是左 / 上，1 是右 / 下）")
    return x, y


def load_image(path: Path):
    from PIL import Image, ImageOps
    import numpy as np
    if path.suffix.lower() in (".heic", ".heif"):
        try:
            import pillow_heif
            pillow_heif.register_heif_opener()
        except ImportError:
            raise UserError(f"{path.name} 是 iPhone 的 HEIC 格式，当前环境读不了；请在相册里导出为 JPG 再用") from None
    try:
        im = ImageOps.exif_transpose(Image.open(path)).convert("RGB")
    except Exception as e:  # noqa: BLE001
        raise UserError(f"打不开图片 {path.name}：{e}") from None
    if max(im.size) > MAX_SIDE:
        k = MAX_SIDE / max(im.size)
        im = im.resize((round(im.width * k), round(im.height * k)), Image.LANCZOS)
    return np.asarray(im)


def pick_size(ratio: str, iw: int, ih: int, draft: bool) -> tuple[str, int, int]:
    if ratio == FOLLOW:
        ratio = min(RATIOS, key=lambda r: abs(math.log((RATIOS[r][0] / RATIOS[r][1]) / (iw / ih))))
    if ratio not in RATIOS:
        raise UserError(f"--ratio 只能是 {FOLLOW} / {' / '.join(RATIOS)}")
    w, h = RATIOS[ratio]
    if draft:
        w, h = w // 2, h // 2
    return ratio, w, h


def next_name(folder: Path, stem: str, draft: bool) -> Path:
    k = 1
    while (folder / f"{stem}-{k:02d}.mp4").exists() or (folder / f"{stem}-{k:02d}-试看.mp4").exists():
        k += 1
    return folder / f"{stem}-{k:02d}{'-试看' if draft else ''}.mp4"


def cmd_make(a) -> int:
    src = Path(a.image).expanduser()
    if not src.is_file():
        raise UserError(f"找不到图片：{src}")
    if src.suffix.lower() not in IMAGE_EXT:
        raise UserError(f"{src.name} 不是支持的图片格式（{' / '.join(sorted(IMAGE_EXT))}）")
    if a.move not in MOVES:
        raise UserError(f"--move 只能是 {' / '.join(MOVES)}")
    if a.particles and a.particles not in PARTICLES:
        raise UserError(f"--particles 只能是 {' / '.join(PARTICLES)}（不加就是没有粒子）")
    if not 3 <= a.seconds <= 10:
        raise UserError("--seconds 要在 3～10 秒之间（再长镜头会显得拖）")
    if not 0 <= a.parallax <= 0.06:
        raise UserError("--parallax 要在 0～0.06 之间（默认 0.035；0 是没有视差）")
    if not 1 <= a.zoom <= 2:
        raise UserError("--zoom 要在 1～2 之间（1 是用整张照片，越大裁得越紧）")
    focus = parse_pair(a.focus, "--focus") if a.focus else None

    import pm_depth
    import pm_render
    ff = ffmpeg_exe()
    rgb = load_image(src)
    ih, iw = rgb.shape[:2]
    ratio, w, h = pick_size(a.ratio, iw, ih, a.draft)

    t = time.time()
    digest = hashlib.sha256(src.read_bytes()).hexdigest()[:16]
    depth = pm_depth.depth_map(rgb, digest) if a.parallax > 0 else None
    if focus is None:
        focus = pm_render.auto_focus(depth)
    flat = depth is None
    if flat and a.parallax > 0:
        print("⚠ 没有深度模型，这次只做整张图的平移 / 推拉，没有前后景视差。运行 doctor 下载模型后再做就有了。")

    folder = out_dir(a)
    folder.mkdir(parents=True, exist_ok=True)
    out = next_name(folder, STEM + "-" + dt.datetime.now().strftime("%m%d"), a.draft)
    preview = out.with_name(out.stem + "-预览.jpg")
    move = MOVES[a.move]
    amount = 0.08 if move in ("push_in", "pull_out") else 0.06
    print(f"出片：{a.move}，{a.seconds:g} 秒，{w}×{h}（{ratio}{'，试看版' if a.draft else ''}）"
          + (f"，{a.particles}" if a.particles else "") + f"，焦点 {focus[0]:g},{focus[1]:g}")
    info = pm_render.render(rgb, depth, out, ffmpeg=ff, seconds=a.seconds, move=move, amount=amount,
                            parallax=a.parallax, focus=focus, crop_zoom=a.zoom,
                            particles=PARTICLES.get(a.particles), seed=a.seed, w=w, h=h, preview=preview)
    used = time.time() - t

    cw = info["crop"][2]
    if cw < w * 0.6:
        print(f"⚠ 照片分辨率偏低（用到的部分宽 {cw} 像素，成片宽 {w}），画面会有点糊；有原图就换原图。")
    meta = {"source": src.name, "image_sha": digest, "move": a.move, "seconds": a.seconds, "ratio": ratio,
            "size": f"{w}x{h}", "particles": a.particles or "", "focus": list(focus), "parallax": a.parallax,
            "zoom": a.zoom, "seed": a.seed, "depth": "平面（没有深度模型）" if flat and a.parallax > 0 else
            ("不加视差" if a.parallax == 0 else "有"), "draft": a.draft, "file": out.name, "preview": preview.name,
            "render_seconds": round(used, 1), "made": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
    out.with_suffix(".json").write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"✓ 已出片：{out}（用时 {used:.0f} 秒，没有声音，不花钱）")
    print(f"  预览（开头、1/4、中间、3/4、结尾 5 帧）：{preview}")
    print("  请用看图工具看预览：主体边缘（头发、手指）有没有撕裂或拉伸；有就把 --parallax 调小（例如 0.02）或换「推近」「拉远」。")
    if a.draft:
        print("  这是试看版（一半分辨率）。满意后去掉 --draft，用同样的参数出正式版。")
    return 0


# ---------------------------------------------------------------- list

def cmd_list(a) -> int:
    folder = out_dir(a)
    files = sorted(folder.glob(f"{STEM}-*.mp4")) if folder.is_dir() else []
    files = [f for f in files if not f.name.endswith(".part.mp4")]
    if not files:
        print(f"{folder} 里还没有做过的动效。")
        return 0
    for f in files:
        try:
            m = json.loads(f.with_suffix(".json").read_text(encoding="utf-8"))
        except (OSError, ValueError):
            m = {}
        desc = "，".join(str(x) for x in (m.get("source"), m.get("move"), f"{m['seconds']:g} 秒" if "seconds" in m else None,
                                         m.get("size"), m.get("particles"), "试看版" if m.get("draft") else None) if x)
        print(f"{f.name}  {desc}")
    print(f"共 {len(files)} 条，都是本机做的，不花钱。")
    return 0


# ---------------------------------------------------------------- cli

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="photo_motion.py", description="照片动效（本机，免费）")
    sub = p.add_subparsers(dest="command", required=True)
    sub.add_parser("doctor", help="检查环境、下载深度模型")
    s = sub.add_parser("make", help="照片做成动效视频")
    s.add_argument("--image", required=True, help="本地照片（jpg / png / webp / heic）")
    s.add_argument("--move", default="推近", help=f"{' / '.join(MOVES)}，默认推近")
    s.add_argument("--seconds", type=float, default=5, help="3～10 秒，默认 5")
    s.add_argument("--ratio", default=FOLLOW, help=f"{FOLLOW}（默认，取最接近的常用比例）/ {' / '.join(RATIOS)}")
    s.add_argument("--particles", help=f"{' / '.join(PARTICLES)}，默认没有")
    s.add_argument("--focus", help="焦点「横,竖」（0～1），这一层不动、前后景围着它动；默认自动放在主体上")
    s.add_argument("--parallax", type=float, default=DEFAULT_PARALLAX, help="视差强度 0～0.06，默认 0.035；撕裂就调小，0 是不要视差")
    s.add_argument("--zoom", type=float, default=1.0, help="1～2，越大裁得越紧（默认 1，用整张照片）")
    s.add_argument("--seed", type=int, default=0, help="粒子的随机种子，换个数粒子位置就不同")
    s.add_argument("--draft", action="store_true", help="试看版：一半分辨率，出得快")
    sub.add_parser("list", help="列出做过的动效")
    for name in ("make", "list"):
        sub.choices[name].add_argument("--out", help="保存文件夹（默认当前文件夹下的「照片动效」；内容包存在 video/）")
    return p


def main(argv: list[str] | None = None) -> int:
    setup_stdout()
    a = build_parser().parse_args(argv)
    fn = {"doctor": cmd_doctor, "make": cmd_make, "list": cmd_list}[a.command]
    try:
        return fn(a)
    except UserError as e:
        print(f"错误：{e}", file=sys.stderr)
        return 1
    except Exception as e:  # noqa: BLE001
        from pm_render import RenderError
        if isinstance(e, RenderError):
            print(f"错误：{e}", file=sys.stderr)
            return 1
        raise
    except KeyboardInterrupt:
        print("\n中断了，没做完的视频已删掉。")
        return 130


if __name__ == "__main__":
    sys.exit(main())
