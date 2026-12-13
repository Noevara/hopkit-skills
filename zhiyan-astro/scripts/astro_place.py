"""出生地 → 经纬度、时区；当地钟表时间 → 世界时（含中国 1986–1991 年夏令时）。"""
from __future__ import annotations

import json
import re
from datetime import datetime, timedelta, timezone
from pathlib import Path

try:
    from zoneinfo import ZoneInfo, ZoneInfoNotFoundError
except ImportError:  # Python 3.8
    ZoneInfo = None  # type: ignore
    ZoneInfoNotFoundError = Exception  # type: ignore

DATA = Path(__file__).resolve().parent / "data" / "cities.json"
CN_TZ = "Asia/Shanghai"
SUFFIX = re.compile(r"(特别行政区|维吾尔自治区|壮族自治区|回族自治区|自治区|自治州|自治县|自治旗|地区|新区|林区|省|市|区|县|盟|旗)$")
LEVEL_RANK = {"市": 0, "县": 1, "省": 2}  # 同名时优先地级市，其次区县，最后省


class PlaceError(Exception):
    pass


def _strip(s: str) -> str:
    s = s.strip()
    while True:
        t = SUFFIX.sub("", s)
        if t == s or len(t) < 2:
            return s
        s = t


def _gb(s: str) -> bool:
    try:
        s.encode("gb2312")
        return True
    except UnicodeEncodeError:
        return False


def _norm(s: str) -> str:
    return re.sub(r"[\s,，、·.()（）\-]+", "", s or "").lower()


_cache: dict = {}


def _load() -> dict:
    if _cache:
        return _cache
    d = json.loads(DATA.read_text(encoding="utf-8"))
    by_code = {r[0]: r for r in d["cn"]}
    places, keys = [], {}

    def add(key: str, idx: int) -> None:
        if key:
            lst = keys.setdefault(_norm(key), [])
            if idx not in lst:
                lst.append(idx)

    for code, name, lat, lon in d["cn"]:
        prov = by_code.get(code[:2] + "0000")
        city = by_code.get(code[:4] + "00")
        if code.endswith("0000"):
            level, path = "省", [name]
        elif code.endswith("00"):
            level, path = "市", [prov[1] if prov else "", name]
        else:
            level, path = "县", [prov[1] if prov else "", city[1] if city and city is not prov else "", name]
        path = [p for p in path if p]
        if path[0] in ("北京市", "天津市", "上海市", "重庆市") and len(path) > 1:
            path = [path[0]] + [p for p in path[1:] if p != path[0]]
        tz = d["港澳台时区"].get(code[:2], CN_TZ)
        idx = len(places)
        places.append({"name": "".join(path), "lat": lat, "lon": lon, "tz": tz, "level": level, "cc": "CN",
                       "pop": 0, "src": "cpca"})
        short = [_strip(p) for p in path]
        add(name, idx)
        add(_strip(name), idx)
        add("".join(path), idx)
        add("".join(short), idx)
        if len(short) >= 2:
            add(short[-2] + short[-1], idx)
            add(short[-2] + name, idx)
        if len(short) == 3:
            add(short[0] + short[2], idx)
            add(short[0] + name, idx)
    country = d["国家"]
    for en, cjk, lat, lon, tz, cc, pop in d["world"]:
        idx = len(places)
        cname = country.get(cc, "")
        zh = next((k for k in cjk if _gb(k)), "")  # 简体名（繁体字不在 GB2312 里）
        label = (zh or en) + f"（{cname + '，' if cname else ''}{en}）"
        places.append({"name": label, "lat": lat, "lon": lon, "tz": tz, "level": "市", "cc": cc, "pop": pop,
                       "src": "geonames"})
        for k in [en] + cjk:
            add(k, idx)
            if cname:
                add(cname + k, idx)
                add(k + cname, idx)
            add(k + cc, idx)
    _cache.update(places=places, keys=keys, country=country)
    return _cache


def find(text: str) -> list[dict]:
    """返回候选地点，按可信度排好；空表示没找到。"""
    d = _load()
    q = _norm(text)
    if not q:
        return []
    hit = d["keys"].get(q) or d["keys"].get(_norm(_strip(text))) or []
    if not hit:
        # 「Portland, US」「伦敦,英国」这类写法
        parts = [p for p in re.split(r"[\s,，、]+", text.strip()) if p]
        if len(parts) >= 2:
            hit = d["keys"].get(_norm(parts[-1] + parts[0])) or d["keys"].get(_norm(parts[0] + parts[-1])) or []
    out = [d["places"][i] for i in hit]
    out.sort(key=lambda p: (LEVEL_RANK[p["level"]], -p["pop"]))
    return out


def pick(text: str) -> tuple[dict, list[str]]:
    """选一个地点；同名的几个离得远、分不出来时报错，让人写得更具体。"""
    c = find(text)
    if not c:
        raise PlaceError(f"没找到出生地「{text}」：写到地级市或区县（如「成都」「成都双流」），国外写城市加国家"
                         f"（如「伦敦 英国」「Portland US」）；实在找不到就直接给 --lat 纬度 --lon 经度 --tz 时区")
    best = c[0]
    same = [p for p in c if p["level"] == best["level"] and p is not best]
    far = [p for p in c if p is not best and abs(p["lat"] - best["lat"]) + abs(p["lon"] - best["lon"]) > 1.0
           and (p in same or p["name"].startswith(("北京", "上海", "天津", "重庆")))]  # 直辖市的区和地级市一样常见
    if far and (best["src"] == "cpca" or not best["pop"] or best["pop"] < 5 * far[0]["pop"]):
        names = "、".join(p["name"] for p in [best] + far[:5])
        raise PlaceError(f"「{text}」有好几个地方：{names}。请写得更具体一些（加上省份或国家）")
    notes = []
    others = [p for p in c if p is not best and abs(p["lat"] - best["lat"]) + abs(p["lon"] - best["lon"]) > 1.0]
    if others:
        notes.append(f"出生地按「{best['name']}」算；如果是{'、'.join(p['name'] for p in others[:3])}，请写全名重排")
    return best, notes


def manual(lat: float, lon: float, tz: str) -> dict:
    if not -66.5 <= lat <= 66.5:
        pass  # 高纬度在排宫时处理
    if not (-90 <= lat <= 90 and -180 <= lon <= 180):
        raise PlaceError("纬度要在 -90～90，经度要在 -180～180（东经、北纬为正）")
    zone(tz)
    return {"name": f"自填坐标（{'北纬' if lat >= 0 else '南纬'} {abs(lat):.2f}°，{'东经' if lon >= 0 else '西经'} {abs(lon):.2f}°）",
            "lat": lat, "lon": lon, "tz": tz, "level": "市", "cc": "", "pop": 0, "src": "manual"}


def zone(tz: str):
    if re.fullmatch(r"(UTC)?[+-]\d{1,2}(:\d\d)?", tz or ""):
        sign = -1 if "-" in tz else 1
        h, _, m = tz.replace("UTC", "").lstrip("+-").partition(":")
        return timezone(sign * timedelta(hours=int(h), minutes=int(m or 0)))
    if ZoneInfo is None:
        raise PlaceError("这台电脑的 Python 太旧，没有时区库：时区请写成 UTC+8 这种格式")
    try:
        return ZoneInfo(tz)
    except (ZoneInfoNotFoundError, ValueError):
        raise PlaceError(f"不认识时区「{tz}」：写 Asia/Shanghai、America/New_York 这类名字，或 UTC+8") from None


def to_utc(local: datetime, tz: str, no_dst: bool = False) -> tuple[datetime, list[str], dict]:
    """当地钟表时间 → 世界时。返回 (UTC 时间, 提醒, 说明)。"""
    z = zone(tz)
    notes: list[str] = []
    a = local.replace(tzinfo=z, fold=0)
    b = local.replace(tzinfo=z, fold=1)
    off_a, off_b = a.utcoffset(), b.utcoffset()
    real = a.astimezone(timezone.utc).astimezone(z).replace(tzinfo=None)
    if real != local:
        notes.append(f"{local:%Y-%m-%d %H:%M} 这一刻在当地拨快时钟时被跳过了（不存在），按 {real:%H:%M} 算，请核对出生时间")
    elif off_a != off_b:
        notes.append(f"{local:%Y-%m-%d %H:%M} 当地拨回时钟，这个钟点出现了两次，按第一次（夏令时）算；如果是第二次，世界时要晚 1 小时")
    dst = a.dst() or timedelta(0)
    info = {"utc_offset": _fmt_off(off_a), "dst": bool(dst), "no_dst": False}
    if dst and no_dst:
        utc = (local - (off_a - dst)).replace(tzinfo=timezone.utc)  # 钟表是标准时，只减标准时差
        info.update(no_dst=True, utc_offset=_fmt_off(off_a - dst))
        notes.append(f"按你说的，出生时间是没拨快的标准时间（不是当时的夏令时钟点），按 UTC{_fmt_off(off_a - dst)} 算")
        return utc, notes, info
    if dst:
        std = local - dst
        place = "中国" if tz == CN_TZ else "当地"
        notes.append(f"出生这天{place}在用夏令时（时钟拨快了 {int(dst.total_seconds() // 60)} 分钟）：{local:%H:%M} 按夏令时算，"
                     f"相当于标准时 {std:%H:%M}。出生证、户口本一般记的是当时的钟表时间，已自动换算；"
                     f"如果家里说的是没拨快的标准时间，说一声就按标准时重排")
    return a.astimezone(timezone.utc), notes, info


def _fmt_off(off: timedelta) -> str:
    m = int(off.total_seconds() // 60)
    s = "+" if m >= 0 else "-"
    m = abs(m)
    return f"{s}{m // 60}" + (f":{m % 60:02d}" if m % 60 else "")
