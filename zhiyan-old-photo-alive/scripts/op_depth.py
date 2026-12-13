"""深度图：Depth Anything V2 Small（Apache-2.0）int8 版，onnxruntime 在 CPU 上算。

模型约 27 MB，第一次用（或者 doctor）时下载到 zhiyan-env/models/ 并按 sha256 核对；之后只读本机的模型，不联网。
深度图按「图片内容 + 模型」缓存成 16 位 PNG，同一张图再做别的运动不用重算。
"""
from __future__ import annotations

import functools
import hashlib
import os
import sys
import time
import urllib.error
import urllib.request
from pathlib import Path

import numpy as np

# onnxruntime 要 msvcp140.dll；没装 VC++ 运行库的 Windows 用 msvc-runtime 包装进环境的那份，venv 目录默认不在 DLL 搜索路径里
_DLL_DIRS = []
if os.name == "nt":
    for _d in (sys.prefix, os.path.join(sys.prefix, "Scripts")):
        if os.path.isfile(os.path.join(_d, "msvcp140.dll")):
            _DLL_DIRS.append(os.add_dll_directory(_d))
            break

MODEL_FILE = "depth-anything-v2-small-int8.onnx"
MODEL_SHA256 = "01aa7a23de3f4a0ee1a2bb9997e6918104c85a9f95dea46d27b9b3fb0c6b9001"
MODEL_SIZE = 27258801

ENV_HOME = Path(os.environ.get("ZHIYAN_ENV_HOME") or Path.home() / ".hopkit" / "zhiyan-env")
MODEL_DIR = ENV_HOME / "models"
CACHE_DIR = ENV_HOME / "cache" / "depth"
SITE = os.environ.get("ZHIYAN_BASE_URL", "https://hopkit.ai/v1").rstrip("/").removesuffix("/v1")

SHORT_SIDE = 518
MEAN = np.array([0.485, 0.456, 0.406], np.float32)
STD = np.array([0.229, 0.224, 0.225], np.float32)


def model_path() -> Path:
    return MODEL_DIR / MODEL_FILE


def sources() -> list[str]:
    if os.environ.get("ZHIYAN_MODEL_URL"):
        return [os.environ["ZHIYAN_MODEL_URL"]]
    return [f"{SITE}/skills/models/{MODEL_FILE}"]


def file_sha256(p: Path) -> str:
    h = hashlib.sha256()
    with p.open("rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


@functools.cache
def model_ok() -> bool:
    p = model_path()
    return p.is_file() and p.stat().st_size == MODEL_SIZE and file_sha256(p) == MODEL_SHA256


def download(log=print) -> bool:
    """按顺序试各个下载源，核对 sha256 后放进 models/。返回是否成功。"""
    p = model_path()
    p.parent.mkdir(parents=True, exist_ok=True)
    part = p.with_name(p.name + ".part")
    tries = 5
    for url in sources():
        host = url.split("/")[2]
        t = time.time()
        for n in range(tries):
            have = part.stat().st_size if part.exists() else 0
            if have >= MODEL_SIZE:
                break
            headers = {"User-Agent": "zhiyan-skill/1.0"}
            if have:
                headers["Range"] = f"bytes={have}-"
            try:
                req = urllib.request.Request(url, headers=headers)
                with urllib.request.urlopen(req, timeout=30) as r:
                    resume = have and r.status == 206
                    with part.open("ab" if resume else "wb") as f:
                        while chunk := r.read(1 << 20):
                            f.write(chunk)
                break
            except (urllib.error.URLError, OSError, ValueError) as e:
                if getattr(e, "code", None) == 416:
                    part.unlink(missing_ok=True)
                reason = getattr(e, "reason", None) or getattr(e, "code", None) or e
                if n + 1 < tries:
                    got = part.stat().st_size if part.exists() else 0
                    log(f"  {host}：网络断了（{reason}），已下 {got / 1e6:.0f} MB，接着下…")
                else:
                    log(f"  {host}：下载失败（{reason}），下次再跑会接着下")
        if part.exists() and part.stat().st_size == MODEL_SIZE and file_sha256(part) == MODEL_SHA256:
            part.replace(p)
            model_ok.cache_clear()
            log(f"  从 {host} 下载完成（{MODEL_SIZE / 1e6:.0f} MB，{time.time() - t:.0f} 秒）")
            return True
        if part.exists() and part.stat().st_size >= MODEL_SIZE:
            log(f"  {host}：下载的文件核对不上（可能被改过），换下一个地址")
            part.unlink(missing_ok=True)
    return False


@functools.cache
def _session():
    import onnxruntime as ort
    opts = ort.SessionOptions()
    opts.log_severity_level = 3
    return ort.InferenceSession(model_path().read_bytes(), opts, providers=["CPUExecutionProvider"])


def infer(rgb: np.ndarray) -> np.ndarray:
    """原始深度（越近越大），模型分辨率。"""
    import cv2
    h, w = rgb.shape[:2]
    s = SHORT_SIDE / min(h, w)
    ih, iw = max(14, round(h * s / 14) * 14), max(14, round(w * s / 14) * 14)
    x = cv2.resize(rgb, (iw, ih), interpolation=cv2.INTER_AREA if s < 1 else cv2.INTER_CUBIC).astype(np.float32) / 255
    x = ((x - MEAN) / STD).transpose(2, 0, 1)[None]
    sess = _session()
    return sess.run(None, {sess.get_inputs()[0].name: x})[0][0].astype(np.float32)


def depth_map(rgb: np.ndarray, digest: str) -> np.ndarray | None:
    """近处 = 1、远处 = 0，和 rgb 同尺寸。没有模型返回 None（调用方退回平面推拉）。"""
    import cv2
    cache = CACHE_DIR / f"{digest}-{MODEL_SHA256[:8]}.png"
    # cv2.imread / imwrite 在 Windows 上不认中文路径（用户名可能是中文），走字节
    d16 = None
    if cache.is_file():
        d16 = cv2.imdecode(np.fromfile(cache, np.uint8), cv2.IMREAD_UNCHANGED)
    if d16 is None:
        if not model_ok():
            return None
        raw = infer(rgb)
        lo, hi = np.percentile(raw, [1, 99])
        d16 = (np.clip((raw - lo) / max(hi - lo, 1e-6), 0, 1) * 65535).astype(np.uint16)
        try:
            cache.parent.mkdir(parents=True, exist_ok=True)
            cache.write_bytes(cv2.imencode(".png", d16)[1].tobytes())
        except (OSError, cv2.error):
            pass
    d = d16.astype(np.float32) / 65535
    if d.shape[:2] != rgb.shape[:2]:
        d = cv2.resize(d, (rgb.shape[1], rgb.shape[0]), interpolation=cv2.INTER_LINEAR)
    return d
