"""生成类调用（出图、视频、配音）的费用控制：报价、样张、续跑、记账。源文件在 _shared/zy_spend.py。

- 报价：调用前列出张数、单价和合计；超过 ¥10 或超过余额先停下（zhiyan_cost.check）。
- 样张：同一件事第一次只出 1 张，本人看过再出更多；单次数量有上限。
- 续跑：每次调用按「指纹」（模型 + 提示词 + 尺寸）记账；已经成功的不再生成；
  上游超时可能已经扣费，不自动重试，要本人看过使用日志、加 --retry 才重来。
- 记账：每次调用写进 costs.csv（在内容包里），失败的也记。
依赖同目录 zhiyan_cost.py。密钥只发给平台，不打印。
"""
from __future__ import annotations

import base64
import csv
import datetime as dt
import hashlib
import json
import os
import socket
import urllib.error
import urllib.request
from pathlib import Path

import zhiyan_cost

BASE_URL = os.environ.get("ZHIYAN_BASE_URL", "https://hopkit.ai/v1").rstrip("/")
UA = "zhiyan-skill/1.0"
COSTS = "costs.csv"
HEAD = ["时间", "技能", "步骤", "模型", "数量", "单价", "金额", "状态", "文件", "指纹", "说明"]
OK, FAILED, TIMEOUT, SKIPPED = "成功", "失败（未扣费）", "超时（可能已扣费）", "跳过（已有）"
MAX_PER_RUN = 4
# 查不到平台标价时用的参考价（¥/张），以实际扣费为准
FALLBACK_PRICE = {"nano-banana-2": 0.4, "nano-banana-pro": 0.5, "seedream-5.0": 0.4, "gpt-image-2-count": 0.2}


class SpendError(Exception):
    def __init__(self, msg: str, status: str = FAILED):
        super().__init__(msg)
        self.status = status


KEY_FROM = ""


def resolve_key() -> str | None:
    """顺序：ZHIYAN_API_KEY → Codex 的 auth.json（Codex 接 Hopkit 用的就是它）→ OPENAI_API_KEY。
    OPENAI_API_KEY 放最后：不少人环境里留着 OpenAI 官方的密钥，拿它请求 Hopkit 会 401。"""
    global KEY_FROM
    if os.environ.get("ZHIYAN_API_KEY", "").strip():
        KEY_FROM = "环境变量 ZHIYAN_API_KEY"
        return os.environ["ZHIYAN_API_KEY"].strip()
    home = Path(os.environ.get("CODEX_HOME") or Path.home() / ".codex")
    try:
        k = (json.loads((home / "auth.json").read_text(encoding="utf-8")).get("OPENAI_API_KEY") or "").strip()
        if k:
            KEY_FROM = f"{home / 'auth.json'}"
            return k
    except (OSError, ValueError):
        pass
    if os.environ.get("OPENAI_API_KEY", "").strip():
        KEY_FROM = "环境变量 OPENAI_API_KEY"
        return os.environ["OPENAI_API_KEY"].strip()
    return None


def origin() -> str:
    return BASE_URL[:-3] if BASE_URL.endswith("/v1") else BASE_URL


def unit_price(model: str) -> tuple[float | None, str]:
    """(¥/次, 来源)。按次计费的模型从平台 /api/pricing 查。"""
    try:
        req = urllib.request.Request(origin() + "/api/pricing", headers={"User-Agent": UA, "Accept": "application/json"})
        with urllib.request.urlopen(req, timeout=10) as r:
            d = json.loads(r.read().decode("utf-8"))
        g = (d.get("group_ratio") or {}).get("default", 1)
        for m in d.get("data") or []:
            if m.get("model_name") == model and m.get("quota_type") == 1 and m.get("model_price"):
                return float(m["model_price"]) * g, "平台标价"
    except Exception:  # noqa: BLE001
        pass
    p = FALLBACK_PRICE.get(model)
    return p, "参考价（查不到平台标价）" if p is not None else ""


def _fmt(x: float) -> str:
    """配音这类按字计费的一次只有几厘钱，保留 4 位小数，免得记成 0。"""
    return f"{x:.2f}" if x == 0 or x >= 0.1 else f"{x:.4f}"


def fingerprint(*parts: str) -> str:
    return hashlib.sha256("\x1f".join(parts).encode("utf-8")).hexdigest()[:16]


class Ledger:
    """内容包里的 costs.csv。"""

    def __init__(self, folder: Path, skill: str):
        self.path = folder / COSTS
        self.skill = skill

    def rows(self) -> list[dict]:
        if not self.path.exists():
            return []
        with self.path.open(encoding="utf-8-sig", newline="") as f:
            return list(csv.DictReader(f))

    def last(self, fp: str) -> dict | None:
        rs = [r for r in self.rows() if r.get("指纹") == fp and r.get("状态") != SKIPPED]
        return rs[-1] if rs else None

    def done_files(self, fp: str, base: Path) -> list[Path]:
        return [base / r["文件"] for r in self.rows()
                if r.get("指纹") == fp and r.get("状态") == OK and r.get("文件") and (base / r["文件"]).exists()]

    def add(self, step: str, model: str, n: int, unit: float | None, status: str, file: str = "", fp: str = "", note: str = ""):
        new = not self.path.exists()
        amount = (unit or 0) * n if status in (OK, TIMEOUT) else 0
        with self.path.open("a", encoding="utf-8-sig" if new else "utf-8", newline="") as f:
            w = csv.writer(f)
            if new:
                w.writerow(HEAD)
            w.writerow([dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"), self.skill, step, model, n,
                        "" if unit is None else _fmt(unit), _fmt(amount), status, file, fp, note])

    def total(self) -> tuple[float, float]:
        """(成功的合计, 超时可能扣了的合计)，按记账时的单价。"""
        ok = sum(float(r.get("金额") or 0) for r in self.rows() if r.get("状态") == OK)
        to = sum(float(r.get("金额") or 0) for r in self.rows() if r.get("状态") == TIMEOUT)
        return ok, to


def error_text(e: urllib.error.HTTPError) -> str:
    """HTTP 错误的正文：JSON 取 error.message，网页（nginx 报错页）只留标题。"""
    try:
        raw = e.read().decode("utf-8", "replace")
    except Exception:  # noqa: BLE001
        return ""
    try:
        d = json.loads(raw)
        err = d.get("error") if isinstance(d.get("error"), dict) else d
        return str(err.get("message") or err.get("msg") or raw)[:300]
    except ValueError:
        pass
    if "<html" in raw.lower():
        import re
        m = re.search(r"<title>(.*?)</title>", raw, re.I | re.S)
        return m.group(1).strip() if m else "（网页报错）"
    return raw[:300]


def _post(path: str, payload: dict, key: str, timeout: int) -> dict:
    req = urllib.request.Request(BASE_URL + path, data=json.dumps(payload).encode("utf-8"), method="POST", headers={
        "Content-Type": "application/json", "Authorization": f"Bearer {key}", "User-Agent": UA})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            return json.loads(r.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        body = error_text(e)
        if e.code in (502, 504):
            raise SpendError(f"模型服务响应超时（{e.code}）", TIMEOUT) from None
        if e.code == 413:
            raise SpendError("请求太大（413）：图片太大，换一张小一点的图") from None
        if e.code == 401:
            raise SpendError(f"密钥无效或已过期（401，密钥取自{KEY_FROM or '未知'}），请到 Hopkit 控制台检查；"
                             "要指定 Hopkit 的密钥，设置环境变量 ZHIYAN_API_KEY") from None
        if e.code == 429:
            raise SpendError("请求太频繁（429），等一分钟再试") from None
        if e.code == 402 or "quota" in body.lower() or "余额" in body:
            raise SpendError("余额不足，请先充值") from None
        raise SpendError(f"请求失败（{e.code}）：{body}") from None
    except (TimeoutError, socket.timeout):
        raise SpendError(f"等了 {timeout} 秒没有返回", TIMEOUT) from None
    except urllib.error.URLError as e:
        if isinstance(e.reason, (TimeoutError, socket.timeout)):
            raise SpendError(f"等了 {timeout} 秒没有返回", TIMEOUT) from None
        raise SpendError(f"连不上模型服务：{e.reason}") from None
    except (ConnectionError, OSError) as e:
        raise SpendError(f"连接中断：{e}", TIMEOUT) from None


def file_data_uri(path: Path) -> str:
    """已经压好的参考图（≤ 1–2 MB 的 jpg / png）原样转 data URI；照片要先用 zy_video.prepare_image 压。"""
    mime = "image/png" if path.suffix.lower() == ".png" else "image/jpeg"
    return f"data:{mime};base64," + base64.b64encode(path.read_bytes()).decode("ascii")


def _image_bytes(item: dict) -> bytes | None:
    if item.get("b64_json"):
        return base64.b64decode(str(item["b64_json"]).split(";base64,", 1)[-1])
    if item.get("url"):
        req = urllib.request.Request(item["url"], headers={"User-Agent": UA})
        with urllib.request.urlopen(req, timeout=60) as r:
            return r.read()
    return None


def generate_images(model: str, prompt: str, size: str, key: str, timeout: int = 300,
                    refs: list[str] | None = None) -> list[bytes]:
    """请求 1 张。上游偶尔一次返回好几张，而且按返回的张数扣费，所以都交回来（最多 MAX_PER_RUN 张）：
    第一张照常用，其余的交给 keep_extras 存下、记账。refs：参考图（data URI 或链接），只有 seedream-5.0 验证过。"""
    payload = {"model": model, "prompt": prompt, "n": 1, "size": size, "response_format": "b64_json"}
    if refs:
        payload.update(image=list(refs), watermark=False, sequential_image_generation="disabled")
    d = _post("/images/generations", payload, key, timeout)
    items = [x for x in (d.get("data") or []) if isinstance(x, dict)][:MAX_PER_RUN]
    out: list[bytes] = []
    for i, item in enumerate(items):
        try:
            data = _image_bytes(item)
        except Exception:  # noqa: BLE001  第一张取不到照旧报错；多给的取不到就算了
            if i == 0:
                raise
            continue
        if data:
            out.append(data)
    if not out:
        raise SpendError(f"返回里没有图片：{json.dumps(d, ensure_ascii=False)[:160]}", TIMEOUT)
    return out


def generate_image(model: str, prompt: str, size: str, key: str, timeout: int = 300, refs: list[str] | None = None) -> bytes:
    """只要第一张。会多给的场合用 generate_images + keep_extras，多给的那几张也扣了费。"""
    return generate_images(model, prompt, size, key, timeout, refs)[0]


EXTRA_NOTE = "上游多给的一张，已按张扣费"


def keep_extras(extras: list[bytes], dest, led: "Ledger", step: str, model: str, unit: float | None, fp: str,
                base: Path, note: str = "") -> list[Path]:
    """把上游多给的图存到 dest(序号, 扩展名) 给的位置，每张记一行账（单独的指纹，不顶替要出的那张）。
    返回存下的文件；有就打印出来，让 AI 助手告诉本人。"""
    saved = []
    for k, data in enumerate(extras, 1):
        f = Path(dest(k, image_ext(data)))
        f.parent.mkdir(parents=True, exist_ok=True)
        f.write_bytes(data)
        rel = Path(os.path.relpath(f, base)).as_posix()
        led.add(step, model, 1, unit, OK, rel, fingerprint(fp, "多给", str(k)), f"{EXTRA_NOTE}｜{note}"[:200])
        saved.append(f)
        print(f"  + {rel}（{EXTRA_NOTE}，留给本人挑）", flush=True)
    return saved


def image_ext(b: bytes) -> str:
    if b[:2] == b"\xff\xd8":
        return ".jpg"
    if b[:4] == b"RIFF" and b[8:12] == b"WEBP":
        return ".webp"
    return ".png"


account = zhiyan_cost.account
check = zhiyan_cost.check
spent = zhiyan_cost.spent
money = zhiyan_cost.money
