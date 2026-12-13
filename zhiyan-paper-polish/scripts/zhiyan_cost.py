"""付费技能的费用把关（各技能共用，源文件在 skills/src/_shared/）。

预计最高费用超过 ¥10、或超过可用余额时先停下，请用户确认后加 --confirm 再跑；其余直接开始，跑完报实际花费。
余额和这个密钥的累计花费从平台 /zy/account/balance 查；密钥只发给平台，不打印。
"""
import json
import time
import urllib.error
import urllib.request

LIMIT = 10.0
UA = "zhiyan-skill/1.0"


def _origin(base_url: str) -> str:
    b = base_url.rstrip("/")
    return b[:-3] if b.endswith("/v1") else b


def account(base_url: str, key: str) -> dict | None:
    """{"balance": 还能花的元数, "scope": "account"|"key", "key_used": 这个密钥累计花费}；查不到返回 None。"""
    req = urllib.request.Request(
        _origin(base_url) + "/zy/account/balance",
        headers={"Authorization": f"Bearer {key}", "Accept": "application/json", "User-Agent": UA},
    )
    for direct in (False, True):
        opener = urllib.request.build_opener(urllib.request.ProxyHandler({})) if direct else urllib.request.build_opener()
        try:
            with opener.open(req, timeout=10) as r:
                d = json.loads(r.read().decode("utf-8")).get("data") or {}
            return {"balance": float(d["balance"]), "scope": d.get("scope", "account"), "key_used": float(d["key_used"])}
        except urllib.error.HTTPError:
            return None
        except Exception:  # noqa: BLE001  连不上：系统代理不通时再试直连
            continue
    return None


def money(x: float) -> str:
    return f"¥{x:.2f}" if x < 10 else f"¥{x:.1f}"


def check(hi: float, confirmed: bool, info: dict | None) -> bool:
    """打印把关结论。返回 True 可以开始；False 表示先停下请用户确认（没有扣费）。"""
    print("  以上费用是预估，实际以 Hopkit 扣费为准，做完会报实际花费。")
    bal = info["balance"] if info else None
    where = "这个密钥剩余额度" if info and info["scope"] == "key" else "账户余额"
    short = bal is not None and bal < hi
    if short:
        print(f"  ⚠ {where}约 {money(bal)}，少于预计最高费用 {money(hi)}，可能中途不够，建议先充值")
    elif bal is not None:
        print(f"  {where}约 {money(bal)}")
    if confirmed:
        return True
    if short or hi > LIMIT:
        why = f"{where}可能不够" if short else f"预计最高费用 {money(hi)}，超过 ¥{LIMIT:.0f}"
        print(f"{why}，先停下确认：还没有开始，也没有扣费。")
        print("请把预估费用告诉用户（讲明实际以扣费为准）；用户同意后，原命令加 --confirm 重新运行。")
        return False
    print(f"预计不超过 ¥{LIMIT:.0f}，直接开始。")
    return True


def spent(base_url: str, key: str, before: dict | None, expect: bool = True) -> float | None:
    """跑完后这个密钥多花了多少元。平台记账有几秒延迟，有用量时等它更新。拿不到返回 None。"""
    if not before:
        return None
    last = None
    for wait in (2, 4, 8) if expect else (0,):
        time.sleep(wait)
        now = account(base_url, key)
        if now is None:
            continue
        last = max(0.0, now["key_used"] - before["key_used"])
        if last > 0 or not expect:
            break
    return last
