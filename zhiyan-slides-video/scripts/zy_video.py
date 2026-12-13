"""视频生成（MiniMax-H3）共用：报价、本地图片转 data URI、提交任务、查进度、下载。源文件在 _shared/zy_video.py。

平台接口（异步任务）：
  POST /v1/video/generations            {model, prompt, duration, images?, metadata: {resolution, ratio?}} → {task_id}
  GET  /v1/video/generations/{task_id}  → {data: {status, progress, result_url, fail_reason}}
H3 按阶梯计价，/api/pricing 查不到单价，报价按下面的公式在本地算；改价只改 PRICE_*。
依赖同目录 zy_spend.py；本地图片要 Pillow（HEIC 另要 pillow-heif）。密钥只发给平台，不打印。
"""
from __future__ import annotations

import base64
import hashlib
import io
import json
import socket
import time
import urllib.error
import urllib.request
from pathlib import Path

import zy_spend as sp

MODEL = "MiniMax-H3"
# 平台售价（2026-10-27）：每秒按分辨率计，每个任务另加固定费；图片前 5 张不另收
PRICE_DATE = "2026-10-27"
PRICE_PER_SECOND = {"768P": 0.18, "2K": 0.30}
PRICE_PER_TASK = 0.10
PRICE_PER_IMAGE_OVER5 = 0.10
RESOLUTIONS = tuple(PRICE_PER_SECOND)
RATIOS = ("9:16", "16:9", "1:1", "3:4", "4:3", "21:9")
MIN_SECONDS, MAX_SECONDS = 4, 15
MAX_IMAGES = 2  # 首帧 + 尾帧

# 本地图片：纠正方向、长边缩到 1600、存 JPEG 再转 base64；平台请求体上限 20MB，这里留足余量
LONG_EDGE = 1600
MAX_IMAGE_BYTES = 10 * 1024 * 1024
MIN_SHORT_SIDE = 300
MAX_ASPECT = 2.5  # 长边 / 短边，MiniMax 要求在 2:5 到 5:2 之间
IMAGE_EXT = {".jpg", ".jpeg", ".png", ".webp", ".heic", ".heif", ".bmp"}

SUBMITTED = "已提交（生成中）"
RUNNING = ("NOT_START", "SUBMITTED", "QUEUED", "IN_PROGRESS", "UNKNOWN", "")
POLL_INTERVAL = 10


def price(seconds: int, resolution: str, n_images: int = 0) -> float:
    return round(seconds * PRICE_PER_SECOND[resolution] + PRICE_PER_TASK
                 + max(n_images - 5, 0) * PRICE_PER_IMAGE_OVER5, 2)


def price_text(seconds: int, resolution: str, n_images: int = 0) -> str:
    s = f"{seconds} 秒 × ¥{PRICE_PER_SECOND[resolution]:.2f}（{resolution}）+ 每个任务 ¥{PRICE_PER_TASK:.2f}"
    if n_images > 5:
        s += f" + 超出的 {n_images - 5} 张图 × ¥{PRICE_PER_IMAGE_OVER5:.2f}"
    return s + f" = ¥{price(seconds, resolution, n_images):.2f}"


# ---------------------------------------------------------------- 图片

class ImageError(Exception):
    pass


def is_url(s: str) -> bool:
    return s.startswith(("http://", "https://"))


def image_id(src: str) -> str:
    """指纹用：本地图片按文件内容，链接按链接本身。"""
    if is_url(src):
        return src
    return hashlib.sha256(Path(src).expanduser().read_bytes()).hexdigest()[:16]


def _open(path: Path):
    try:
        from PIL import Image, ImageOps
    except ImportError:
        raise ImageError("缺少 Pillow，请用技能说明里的命令运行（会自动准备环境）") from None
    if path.suffix.lower() in (".heic", ".heif"):
        try:
            import pillow_heif
            pillow_heif.register_heif_opener()
        except ImportError:
            raise ImageError(f"{path.name} 是 iPhone 的 HEIC 格式，当前环境读不了；请在相册里导出为 JPG 再用") from None
    try:
        im = Image.open(path)
        im = ImageOps.exif_transpose(im)  # 手机照片按拍摄方向转正
    except Exception as e:  # noqa: BLE001
        raise ImageError(f"打不开图片 {path.name}：{e}") from None
    return im


def prepare_image(src: str) -> tuple[str, dict]:
    """返回 (发给平台的图片：链接原样 / 本地图片的 data URI, 说明)。本地图片不合格时抛 ImageError（还没提交，不扣费）。"""
    if is_url(src):
        return src, {"src": src, "kind": "链接"}
    path = Path(src).expanduser()
    if not path.is_file():
        raise ImageError(f"找不到图片：{src}")
    if path.suffix.lower() not in IMAGE_EXT:
        raise ImageError(f"{path.name} 不是常见图片格式（支持 jpg、png、webp、heic）")
    from PIL import Image
    im = _open(path)
    w0, h0 = im.size
    short, long_ = min(w0, h0), max(w0, h0)
    if short < MIN_SHORT_SIDE:
        raise ImageError(f"{path.name} 太小（{w0}×{h0}），短边至少 {MIN_SHORT_SIDE} 像素")
    if long_ / short > MAX_ASPECT:
        raise ImageError(f"{path.name} 太细长（{w0}×{h0}），长宽比不能超过 5:2，请先裁剪")
    if im.mode in ("RGBA", "LA", "P"):
        im = im.convert("RGBA")
        bg = Image.new("RGB", im.size, (255, 255, 255))
        bg.paste(im, mask=im.split()[-1])
        im = bg
    elif im.mode != "RGB":
        im = im.convert("RGB")
    if long_ > LONG_EDGE:
        im.thumbnail((LONG_EDGE, LONG_EDGE), Image.LANCZOS)
    for q in (90, 80, 70):
        buf = io.BytesIO()
        im.save(buf, "JPEG", quality=q)
        data = buf.getvalue()
        if len(data) * 4 / 3 <= MAX_IMAGE_BYTES:
            break
    else:
        raise ImageError(f"{path.name} 压缩后仍然太大，请换一张")
    info = {"src": str(path), "kind": "本地", "orig": (w0, h0), "size": im.size, "kb": len(data) // 1024}
    return "data:image/jpeg;base64," + base64.b64encode(data).decode("ascii"), info


def aspect(info: dict) -> float | None:
    s = info.get("size")
    return s[0] / s[1] if s else None


# ---------------------------------------------------------------- 接口

def submit(payload: dict, key: str) -> str:
    """提交任务，返回 task_id。失败抛 sp.SpendError（超时类错误的 status 是 TIMEOUT：可能已经提交并扣费）。"""
    d = sp._post("/video/generations", payload, key, timeout=120)
    tid = d.get("task_id") or d.get("id") or (d.get("data") or {}).get("task_id")
    if not tid:
        raise sp.SpendError(f"返回里没有任务 ID：{json.dumps(d, ensure_ascii=False)[:160]}", sp.TIMEOUT)
    return tid


def query(task_id: str, key: str) -> dict:
    """查一次任务。网络问题抛 OSError（调用方稍后再查）；任务不存在等明确错误抛 sp.SpendError。"""
    req = urllib.request.Request(f"{sp.BASE_URL}/video/generations/{task_id}", headers={
        "Authorization": f"Bearer {key}", "Accept": "application/json", "User-Agent": sp.UA})
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            d = json.loads(r.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        if e.code in (429, 500, 502, 503, 504):
            raise OSError(f"模型服务暂时没响应（{e.code}）") from None
        if e.code == 401:
            raise sp.SpendError("密钥无效或已过期（401）；查询任务要用提交时的同一个密钥") from None
        raise sp.SpendError(f"查不到任务 {task_id}（{e.code}）：{sp.error_text(e)}") from None
    except json.JSONDecodeError:
        raise OSError("返回内容不完整") from None
    except (TimeoutError, socket.timeout, urllib.error.URLError) as e:
        raise OSError(f"网络问题：{getattr(e, 'reason', e)}") from None
    return d.get("data") if isinstance(d.get("data"), dict) else d


def wait(task_id: str, key: str, limit: int, say=print) -> dict:
    """每 10 秒查一次，最多等 limit 秒。返回最后一次查到的任务（status 可能仍在生成中）。"""
    end = time.monotonic() + limit
    last, shown = {"status": ""}, ""
    while True:
        try:
            last = query(task_id, key)
        except OSError as e:
            say(f"  查询失败（{e}），稍后再查…")
        st = str(last.get("status") or "")
        if st in ("SUCCESS", "FAILURE"):
            return last
        line = f"  {status_text(st)} {last.get('progress') or ''}".rstrip()
        if line != shown:
            say(line)
            shown = line
        if time.monotonic() + POLL_INTERVAL > end:
            return last
        time.sleep(POLL_INTERVAL)


def status_text(st: str) -> str:
    return {"NOT_START": "排队中", "SUBMITTED": "排队中", "QUEUED": "排队中", "IN_PROGRESS": "生成中",
            "SUCCESS": "已完成", "FAILURE": "失败"}.get(st, "生成中")


DOWNLOAD_ROUNDS = 30


def download(url: str, out: Path, headers: dict | None = None, timeout: int = 120) -> None:
    """下载到 out。对方中途断开时 read 不报错，所以要核对长度；断了从断点接着下，有进展就不算失败。"""
    tmp = out.with_name(out.name + ".part")
    tmp.unlink(missing_ok=True)
    err, fails = None, 0
    for _ in range(DOWNLOAD_ROUNDS):
        have = tmp.stat().st_size if tmp.exists() else 0
        try:
            h = {"User-Agent": sp.UA, **(headers or {})}
            if have:
                h["Range"] = f"bytes={have}-"
            with urllib.request.urlopen(urllib.request.Request(url, headers=h), timeout=timeout) as r:
                resumed = have and r.status == 206
                left = r.headers.get("Content-Length")
                total = (have if resumed else 0) + int(left) if left and left.isdigit() else None
                with tmp.open("ab" if resumed else "wb") as f:
                    while chunk := r.read(1 << 16):
                        f.write(chunk)
            size = tmp.stat().st_size
            if total and size < total:
                raise OSError(f"没下完（{size}/{total} 字节）")
            if size < 1024:
                raise OSError("下载到的文件太小")
            tmp.replace(out)
            return
        except urllib.error.HTTPError as e:
            err = e
            if e.code == 416:  # 断点对不上，从头来
                tmp.unlink(missing_ok=True)
        except Exception as e:  # noqa: BLE001
            err = e
        if (tmp.stat().st_size if tmp.exists() else 0) <= have:
            fails += 1
            if fails >= 3:
                break
            time.sleep(3 * fails)
    tmp.unlink(missing_ok=True)
    raise OSError(f"下载失败：{err}")
