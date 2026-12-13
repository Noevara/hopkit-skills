"""专利类技能共用（源文件在 skills/src/_shared/）：找密钥、调按次计费的专利模型、读技术方案、存文件。

服务报错、没结果时平台回 4xx / 5xx，不扣费；等结果时连接断了的可能已扣费，提示先看使用日志。
"""

from __future__ import annotations

import json
import os
import re
import time
from pathlib import Path

BASE_URL = os.environ.get("ZHIYAN_BASE_URL", "https://hopkit.ai/v1").rstrip("/")
UA = "zhiyan-patent/1.0"  # 各技能启动时改成自己的名字
CONNECT_PHASE = 20  # 这么快就断的，多半请求还没送到服务
TEXT_EXT = {".txt", ".md", ".docx"}


class UserError(Exception):
    pass


def resolve_key() -> tuple[str, str]:
    for env in ("ZHIYAN_API_KEY", "OPENAI_API_KEY"):
        if os.environ.get(env):
            return os.environ[env].strip(), f"环境变量 {env}"
    p = Path(os.environ.get("CODEX_HOME") or Path.home() / ".codex") / "auth.json"
    if p.exists():
        try:
            k = json.loads(p.read_text(encoding="utf-8")).get("OPENAI_API_KEY")
            if k:
                return k.strip(), "~/.codex/auth.json"
        except (OSError, ValueError):
            pass
    raise UserError("没有找到 Hopkit 密钥。请先让 Codex、Claude Code 或 OpenCode 接入 Hopkit，"
                    "或设置环境变量 ZHIYAN_API_KEY。")


def _keepalive_adapter():
    """连接几分钟没有数据时，路由器可能把它当成断了；打开 TCP 保活。"""
    import socket

    from requests.adapters import HTTPAdapter
    from urllib3.connection import HTTPConnection
    opts = list(HTTPConnection.default_socket_options) + [(socket.SOL_SOCKET, socket.SO_KEEPALIVE, 1)]
    idle = getattr(socket, "TCP_KEEPIDLE", None) or getattr(socket, "TCP_KEEPALIVE", None)
    with socket.socket() as probe:
        for name, val in ((idle, 30), (getattr(socket, "TCP_KEEPINTVL", None), 15), (getattr(socket, "TCP_KEEPCNT", None), 8)):
            try:
                if name is not None:
                    probe.setsockopt(socket.IPPROTO_TCP, name, val)
                    opts.append((socket.IPPROTO_TCP, name, val))
            except OSError:
                pass

    class KeepAlive(HTTPAdapter):
        def init_poolmanager(self, *a, **kw):
            kw["socket_options"] = opts
            super().init_poolmanager(*a, **kw)
    return KeepAlive()


def _session(key: str, long: bool):
    """要等几分钟的请求：系统开了代理、而直连也通的，这次直连（不少代理会掐断几分钟没数据的连接）。"""
    import requests
    s = requests.Session()
    s.headers.update({"Authorization": f"Bearer {key}", "User-Agent": UA})
    if long and requests.utils.get_environ_proxies(BASE_URL):
        s.trust_env = False
        try:
            s.get(f"{BASE_URL}/models", timeout=8).raise_for_status()
        except requests.RequestException:
            s.trust_env = True
    s.mount("https://", _keepalive_adapter())
    s.mount("http://", _keepalive_adapter())
    return s


def call(model: str, spec: dict, key: str, timeout: int) -> dict:
    """调一次按次计费的专利模型，返回解析好的结果。服务报错时不扣费。"""
    import requests
    payload = {"model": model, "stream": False,
               "messages": [{"role": "user", "content": json.dumps(spec, ensure_ascii=False)}]}
    t0 = time.monotonic()
    try:
        r = _session(key, timeout > 120).post(f"{BASE_URL}/chat/completions", json=payload, timeout=(15, timeout))
    except requests.RequestException as e:
        if isinstance(e, requests.ConnectTimeout) or time.monotonic() - t0 < CONNECT_PHASE:
            raise UserError(f"连不上 Hopkit（{type(e).__name__}），请检查网络或代理后再试。"
                            "请求没有送到，一般不会扣费。") from None
        raise UserError(f"等结果时连接断开了（{type(e).__name__}，已等 {int(time.monotonic() - t0)} 秒）。"
                        "可能已经扣费：先到 Hopkit 控制台「使用日志」看有没有这一笔，有的话请联系客服，"
                        "不要直接重跑（重跑会再扣一次）。") from None
    if r.status_code == 200:
        CHARGED.append(r.headers.get("X-Oneapi-Request-Id", ""))
        try:
            content = r.json()["choices"][0]["message"]["content"]
            return json.loads(content)
        except (ValueError, KeyError, IndexError, TypeError):
            raise UserError("服务返回的内容看不懂。请到 Hopkit 控制台「使用日志」看是否扣费，并联系客服。") from None
    try:
        err = r.json().get("error") or {}
        msg = err.get("message") if isinstance(err, dict) else str(err)
    except ValueError:
        msg = ""
    msg = str(msg or r.text[:200]).strip()
    if r.status_code == 401:
        raise UserError("Hopkit 密钥无效（401）。请检查接入的是不是 Hopkit 的密钥。")
    if r.status_code in (402, 403) or re.search(r"quota|余额|额度|insufficient", msg, re.I):
        raise UserError(f"Hopkit 余额不足或没有专利服务的权限（HTTP {r.status_code}）。请到 Hopkit 控制台充值后重试。")
    if r.status_code == 400:
        raise UserError(f"{msg or '参数不符合要求'}（没有扣费）")
    raise UserError(f"{msg or '专利服务暂时不可用'}（HTTP {r.status_code}，没有扣费），请过几分钟再试。")


CHARGED: list[str] = []  # 本次返回成功（会扣费）的请求 id，跑完按 id 到使用日志里对扣费
QUOTA_PER_YUAN = 500000


def _charges(key: str, ids: list[str]) -> float | None:
    """到这个密钥的使用日志里找这几笔请求，返回扣费合计（元）；找不全返回 None。"""
    import requests
    want = set(ids)
    origin = BASE_URL[:-3] if BASE_URL.endswith("/v1") else BASE_URL
    for wait in (1, 3, 6):  # 平台记账有几秒延迟
        time.sleep(wait)
        rows = None
        for direct in (False, True):  # 系统代理不通时再试直连
            s = requests.Session()
            s.trust_env = not direct
            try:
                r = s.get(f"{origin}/api/log/token", timeout=(10, 40),
                          headers={"Authorization": f"Bearer {key}", "User-Agent": UA, "Accept": "application/json"})
            except requests.RequestException:
                continue
            if r.status_code != 200:
                return None
            try:
                rows = r.json().get("data") or []
            except ValueError:
                return None
            break
        if rows is None:
            continue
        hit = {x["request_id"]: x.get("quota") or 0 for x in rows
               if isinstance(x, dict) and x.get("type") == 2 and x.get("request_id") in want}
        if len(hit) == len(want):
            return sum(hit.values()) / QUOTA_PER_YUAN
    return None


def report_cost(key: str, price: float) -> None:
    """跑完报本次扣费：只算本次这几笔请求，同一个密钥同时在用的对话费用不算进来。"""
    import zhiyan_cost
    n = len(CHARGED)
    if not n:
        print("本次没有扣费")
        return
    ids = [i for i in CHARGED if i]
    got = _charges(key, ids) if len(ids) == n else None
    times = f"（{n} 次）" if n > 1 else ""
    if got is not None:
        print(f"本次实际扣费 {zhiyan_cost.money(got)}{times}")
    else:
        print(f"本次按次计费{times}，约 {zhiyan_cost.money(price * n)}，实际以 Hopkit 控制台「使用日志」为准")


def doctor(models: dict[str, tuple[str, float]], modules) -> int:
    """models：模型 → (名称, 单价)；modules：(导入名, 包名, 用途)。只查询，不扣费。"""
    import platform
    from importlib.metadata import PackageNotFoundError, version

    import zhiyan_cost
    print(f"Python {platform.python_version()}（{platform.system()}）")
    ok = True
    for mod, pkg, use in modules:
        try:
            __import__(mod)
            print(f"  ✓ {pkg} {version(pkg)}：{use}")
        except (ImportError, PackageNotFoundError):
            ok = False
            print(f"  ✗ {pkg} 没有安装（{use}）。请让 Codex 用技能自带的方式运行，会自动安装")
    try:
        key, where = resolve_key()
        print(f"  ✓ 找到 Hopkit 密钥（来自 {where}）")
    except UserError as e:
        print(f"  ✗ {e}")
        print("结论：暂不可用，见上面的 ✗。")
        return 2
    import requests
    try:
        r = requests.get(f"{BASE_URL}/models", timeout=30, headers={"Authorization": f"Bearer {key}", "User-Agent": UA})
    except requests.RequestException as e:
        print(f"  ⚠ 连不上 Hopkit（{type(e).__name__}），请检查网络")
        print("检查只查询可用服务，不扣费。")
        return 0
    if r.status_code == 401:
        ok = False
        print("  ✗ 密钥无效（401）。请检查接入的是不是 Hopkit 的密钥")
    elif r.status_code == 200:
        ids = {m.get("id") for m in (r.json().get("data") or [])}
        for m, (name, price) in models.items():
            if m in ids:
                print(f"  ✓ 可以用{name}（约 {zhiyan_cost.money(price)} / 次）")
            else:
                ok = False
                print(f"  ✗ 密钥有效，但用不了{name}。请联系 Hopkit 客服开通")
    else:
        print(f"  ⚠ 检查时服务返回 HTTP {r.status_code}，使用时再看")
    print("检查只查询可用服务，不扣费。")
    print("结论：" + ("可以使用。" if ok else "暂不可用，见上面的 ✗。"))
    return 0 if ok else 2


def read_text(text: str | None, file: str | None) -> tuple[str, Path | None]:
    if text:
        return text.strip(), None
    if not file:
        raise UserError("请给出技术方案：--text \"方案文字\" 或 --file 方案.docx")
    p = Path(file).expanduser().resolve()
    if not p.is_file():
        raise UserError(f"找不到「{file}」。请告诉 Codex 文件的准确位置")
    if p.suffix.lower() not in TEXT_EXT:
        raise UserError(f"「{p.name}」不支持，请给 .txt、.md 或 .docx（PDF 请先复制文字到 txt 里）")
    if p.suffix.lower() == ".docx":
        import docx
        d = docx.Document(str(p))
        out = "\n".join(x.text for x in d.paragraphs if x.text.strip())
    else:
        raw = p.read_bytes()
        for enc in ("utf-8-sig", "utf-16", "gb18030"):
            try:
                out = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        else:
            raise UserError(f"「{p.name}」读不出文字，请另存为 UTF-8 的 txt 再试")
    return out.strip(), p


def safe_name(s: str, n: int = 40) -> str:
    s = re.sub(r'[\\/:*?"<>|\r\n\t]', "", s).strip() or "技术方案"
    return s[:n]


def unique(path: Path) -> Path:
    if not path.exists():
        return path
    i = 2
    while (p := path.with_name(f"{path.stem}_{i}{path.suffix}")).exists():
        i += 1
    return p


def cell(s) -> str:
    return str(s or "").replace("|", "／").replace("\n", " ").strip()
