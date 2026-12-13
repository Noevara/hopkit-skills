"""星盘计算：行星黄经、上升 / 天顶、宫位、相位、天象事件。

天文部分用 astronomy-engine（MIT，vendor/astronomy.py），精度约 1 角分，回归黄道（西方占星常用）。
这里只算事实，不做解读。
"""
from __future__ import annotations

import math
import sys
from datetime import datetime, timedelta, timezone
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "vendor"))
import astronomy as A  # noqa: E402

SIGNS = ["白羊", "金牛", "双子", "巨蟹", "狮子", "处女", "天秤", "天蝎", "射手", "摩羯", "水瓶", "双鱼"]
SIGN_EN = ["Aries", "Taurus", "Gemini", "Cancer", "Leo", "Virgo", "Libra", "Scorpio", "Sagittarius", "Capricorn",
           "Aquarius", "Pisces"]
ELEMENTS = ["火", "土", "风", "水"]
MODES = ["本位", "固定", "变动"]
# 守护星：现代 / 传统（天蝎、水瓶、双鱼不同）
RULER = ["mars", "venus", "mercury", "moon", "sun", "mercury", "venus", "pluto", "jupiter", "saturn", "uranus", "neptune"]
RULER_OLD = {7: "mars", 10: "saturn", 11: "jupiter"}

BODIES = [("sun", "太阳"), ("moon", "月亮"), ("mercury", "水星"), ("venus", "金星"), ("mars", "火星"),
          ("jupiter", "木星"), ("saturn", "土星"), ("uranus", "天王星"), ("neptune", "海王星"), ("pluto", "冥王星"),
          ("node", "北交点")]
NAME = dict(BODIES) | {"asc": "上升点", "mc": "天顶"}
_BODY = {"mercury": A.Body.Mercury, "venus": A.Body.Venus, "mars": A.Body.Mars, "jupiter": A.Body.Jupiter,
         "saturn": A.Body.Saturn, "uranus": A.Body.Uranus, "neptune": A.Body.Neptune, "pluto": A.Body.Pluto}
PERSONAL = ("sun", "moon", "mercury", "venus", "mars")

# 主要相位：角度、名称、基础容许度
ASPECTS = [(0, "合相", 8.0), (60, "六分相", 5.0), (90, "四分相", 7.0), (120, "三分相", 7.0), (180, "对分相", 8.0)]
ASPECT_NATURE = {0: "看两颗星的性质", 60: "和谐", 90: "紧张", 120: "和谐", 180: "紧张"}

HOUSE_THEME = {
    1: "自我形象、个人状态、给人的第一印象", 2: "收入、花钱习惯、自我价值感", 3: "沟通、学习、兄弟姐妹、短途出行",
    4: "家庭、居所、内心安全感", 5: "恋爱、创作、娱乐、子女", 6: "日常工作、作息习惯、照料他人",
    7: "伴侣、合作、一对一关系", 8: "共同财务、亲密与信任、深层改变", 9: "远行、深造、信念与视野",
    10: "事业、名声、社会角色", 11: "朋友、团体、长远愿望", 12: "独处、休息、潜意识与放下",
}


class AstroError(Exception):
    pass


# ---------------------------------------------------------------- 基础

def norm(x: float) -> float:
    return x % 360.0


def wrap(x: float) -> float:
    """折到 (-180, 180]。"""
    x = (x + 180.0) % 360.0 - 180.0
    return 180.0 if x == -180.0 else x


def atime(utc: datetime) -> A.Time:
    u = utc.astimezone(timezone.utc)
    return A.Time.Make(u.year, u.month, u.day, u.hour, u.minute, u.second + u.microsecond / 1e6)


def to_dt(t: A.Time) -> datetime:
    return datetime(2000, 1, 1, 12, tzinfo=timezone.utc) + timedelta(days=t.ut)


def lon(key: str, t: A.Time) -> float:
    if key == "sun":
        return A.SunPosition(t).elon
    if key == "moon":
        return norm(A.EclipticGeoMoon(t).lon)
    if key == "node":  # 平均北交点（Meeus）
        T = t.tt / 36525.0
        return norm(125.0445479 - 1934.1362891 * T + 0.0020754 * T * T + T ** 3 / 467441.0)
    return A.Ecliptic(A.GeoVector(_BODY[key], t, True)).elon


def speed(key: str, t: A.Time) -> float:
    """每天移动的度数，负数是逆行。"""
    h = 0.05 if key == "moon" else 0.5
    return wrap(lon(key, t.AddDays(h)) - lon(key, t.AddDays(-h))) / (2 * h)


def sign_of(x: float) -> int:
    return int(norm(x) // 30) % 12


def fmt_lon(x: float) -> str:
    x = norm(x)
    d = x % 30
    deg, minute = int(d), int(round((d - int(d)) * 60))
    if minute == 60:
        deg, minute = deg + 1, 0
    if deg == 30:
        return fmt_lon(x + 1e-6)
    return f"{SIGNS[sign_of(x)]} {deg}°{minute:02d}′"


def pos(x: float) -> dict:
    s = sign_of(x)
    return {"lon": round(norm(x), 3), "sign": SIGNS[s], "deg": round(norm(x) % 30, 2), "text": fmt_lon(x),
            "element": ELEMENTS[s % 4], "mode": MODES[s % 3]}


# ---------------------------------------------------------------- 上升、天顶、宫位

def angles(t: A.Time, lat: float, lon_e: float) -> dict:
    eps = math.radians(A._e_tilt(t).tobl)
    ramc = math.radians(norm(A.SiderealTime(t) * 15.0 + lon_e))
    phi = math.radians(lat)
    mc = norm(math.degrees(math.atan2(math.sin(ramc), math.cos(ramc) * math.cos(eps))))
    asc = norm(math.degrees(math.atan2(math.cos(ramc),
                                       -(math.sin(eps) * math.tan(phi) + math.cos(eps) * math.sin(ramc)))))
    return {"asc": asc, "mc": mc, "ramc": math.degrees(ramc), "eps": math.degrees(eps)}


def _ra_to_lon(ra: float, eps: float) -> float:
    r = math.radians(ra)
    return norm(math.degrees(math.atan2(math.sin(r), math.cos(r) * math.cos(eps))))


def placidus(ang: dict, lat: float) -> list[float] | None:
    eps, ramc, phi = math.radians(ang["eps"]), ang["ramc"], math.radians(lat)
    cusp = [0.0] * 13
    cusp[1], cusp[10] = ang["asc"], ang["mc"]

    def solve(f: float, below: bool) -> float | None:
        lam = norm(ramc + (180 if below else 0) + (-1 if below else 1) * f * 90)
        for _ in range(60):
            dec = math.asin(math.sin(eps) * math.sin(math.radians(lam)))
            x = -math.tan(phi) * math.tan(dec)
            if abs(x) > 1:
                return None
            dsa = math.degrees(math.acos(x))
            ra = ramc + f * dsa if not below else ramc + 180 - f * (180 - dsa)
            new = _ra_to_lon(ra, eps)
            if abs(wrap(new - lam)) < 1e-7:
                return new
            lam = new
        return lam

    for h, f, below in ((11, 1 / 3, False), (12, 2 / 3, False), (2, 2 / 3, True), (3, 1 / 3, True)):
        v = solve(f, below)
        if v is None:
            return None
        cusp[h] = v
    for h in (4, 5, 6, 7, 8, 9):
        cusp[h] = norm(cusp[h + 6 if h < 7 else h - 6] + 180)
    return cusp[1:]


def whole_sign(asc: float) -> list[float]:
    s = sign_of(asc) * 30.0
    return [norm(s + 30 * i) for i in range(12)]


def house_of(x: float, cusps: list[float]) -> int:
    for i in range(12):
        a, b = cusps[i], cusps[(i + 1) % 12]
        if norm(x - a) < norm(b - a) or (a == b):
            return i + 1
    return 12


# ---------------------------------------------------------------- 相位

def orb_for(a: str, b: str, base: float) -> float:
    if "node" in (a, b):
        return 3.0 if base == 8.0 else 0.0  # 北交点只看合相、对分
    if a in ("asc", "mc") or b in ("asc", "mc"):
        return min(base, 5.0)
    if a in ("sun", "moon") or b in ("sun", "moon"):
        return base
    return base - 2.0


def aspects(points: dict[str, float], pairs=None, speeds: dict | None = None, other: dict | None = None) -> list[dict]:
    """points / other：{键: 黄经}。other 给了就算两张盘之间（合盘、行运对本命）。"""
    out = []
    keys_a = list(points)
    keys_b = list(other) if other is not None else keys_a
    for i, a in enumerate(keys_a):
        for j, b in enumerate(keys_b):
            if other is None and j <= i:
                continue
            if other is None and {a, b} <= {"asc", "mc"}:
                continue
            if other is None and {a, b} == {"node", "node"}:
                continue
            d = abs(wrap(points[a] - (other or points)[b]))
            for ang, nm, base in ASPECTS:
                orb = orb_for(a, b, base)
                if orb and abs(d - ang) <= orb:
                    e = {"a": a, "b": b, "aspect": nm, "angle": ang, "orb": round(abs(d - ang), 2),
                         "nature": ASPECT_NATURE[ang]}
                    if speeds and other is None and a in speeds and b in speeds:
                        # 入相位：两星正在靠近精确角度
                        d2 = abs(wrap(points[a] + speeds[a] * 0.1 - points[b] - speeds[b] * 0.1))
                        e["applying"] = abs(d2 - ang) < abs(d - ang)
                    out.append(e)
    out.sort(key=lambda e: e["orb"])
    return out


def aspect_text(e: dict, who_a: str = "", who_b: str = "") -> str:
    s = f"{who_a}{NAME[e['a']]} {e['aspect']} {who_b}{NAME[e['b']]}（容许度 {e['orb']:.1f}°"
    if "applying" in e:
        s += "，入相位" if e["applying"] else "，出相位"
    return s + "）"


# ---------------------------------------------------------------- 本命盘

def chart(utc: datetime, lat: float | None, lon_e: float | None, house_system: str = "placidus",
          with_time: bool = True) -> dict:
    t = atime(utc)
    pts = {k: lon(k, t) for k, _ in BODIES}
    spd = {k: speed(k, t) for k, _ in BODIES if k != "node"}
    planets = []
    for k, nm in BODIES:
        p = {"key": k, "name": nm} | pos(pts[k])
        if k in spd:
            p["speed"] = round(spd[k], 3)
            p["retrograde"] = spd[k] < 0 and k not in ("sun", "moon")
        planets.append(p)
    out = {"utc": utc.astimezone(timezone.utc).strftime("%Y-%m-%d %H:%M"), "planets": planets, "notes": []}
    houses = None
    if with_time and lat is not None and lon_e is not None:
        ang = angles(t, lat, lon_e)
        hs = house_system
        cusps = placidus(ang, lat) if hs == "placidus" else None
        if hs == "placidus" and cusps is None:
            hs = "whole"
            out["notes"].append("出生地纬度太高，普拉西度分宫算不出来，改用整宫制")
        if hs == "whole":
            cusps = whole_sign(ang["asc"])
        elif hs == "equal":
            cusps = [norm(ang["asc"] + 30 * i) for i in range(12)]
        houses = {"system": {"placidus": "普拉西度制", "whole": "整宫制", "equal": "等宫制"}[hs],
                  "cusps": [{"house": i + 1} | pos(c) for i, c in enumerate(cusps)]}
        out["asc"] = pos(ang["asc"])
        out["mc"] = pos(ang["mc"])
        pts["asc"], pts["mc"] = ang["asc"], ang["mc"]
        for p in planets:
            p["house"] = house_of(p["lon"], cusps)
        asc_sign = sign_of(ang["asc"])
        ruler = RULER[asc_sign]
        rp = next(p for p in planets if p["key"] == ruler)
        out["chart_ruler"] = {"key": ruler, "name": NAME[ruler], "sign": rp["sign"], "house": rp["house"]}
        if asc_sign in RULER_OLD:
            out["chart_ruler"]["traditional"] = NAME[RULER_OLD[asc_sign]]
        out["houses"] = houses
    out["aspects"] = aspects(pts, speeds=spd)
    if not with_time:
        out["aspects"] = [e for e in out["aspects"] if "moon" not in (e["a"], e["b"]) or e["orb"] <= 3]
    # 元素、模式分布（太阳到土星 7 颗 + 有时间时的上升）
    count_e, count_m = {e: [] for e in ELEMENTS}, {m: [] for m in MODES}
    for p in planets[:7]:
        count_e[p["element"]].append(p["name"])
        count_m[p["mode"]].append(p["name"])
    if "asc" in out:
        count_e[out["asc"]["element"]].append("上升")
        count_m[out["asc"]["mode"]].append("上升")
    out["elements"] = count_e
    out["modes"] = count_m
    if houses:
        occ: dict[int, list[str]] = {}
        for p in planets[:10]:
            occ.setdefault(p["house"], []).append(p["name"])
        out["busy_houses"] = sorted(([h, v] for h, v in occ.items() if len(v) >= 3), key=lambda x: -len(x[1]))
    return out


def find_change(f, t0: A.Time, t1: A.Time, minutes: float = 1.0) -> A.Time:
    """f(t) 在 t0 为假、t1 为真，二分到分钟。"""
    a, b = t0, t1
    while (b.ut - a.ut) * 1440 > minutes:
        m = a.AddDays((b.ut - a.ut) / 2)
        if f(m):
            b = m
        else:
            a = m
    return b


def day_changes(key: str, start: datetime, end: datetime) -> list[tuple[datetime, int, int]]:
    """start～end 之间 key 换星座的时刻。"""
    t0, t1 = atime(start), atime(end)
    s0, s1 = sign_of(lon(key, t0)), sign_of(lon(key, t1))
    if s0 == s1:
        return []
    tc = find_change(lambda t: sign_of(lon(key, t)) != s0, t0, t1)
    return [(to_dt(tc), s0, sign_of(lon(key, tc)))]


# ---------------------------------------------------------------- 天象事件

SLOW = ("jupiter", "saturn", "uranus", "neptune", "pluto")
MOVERS = ("sun", "mercury", "venus", "mars") + SLOW


def _scan(keys, t0: A.Time, days: float, step: float) -> dict:
    n = max(2, int(math.ceil(days / step)) + 1)
    ts = [t0.AddDays(min(i * step, days)) for i in range(n)]
    return {"t": ts, "lon": {k: [lon(k, t) for t in ts] for k in keys}}


def ingresses(keys, t0: A.Time, days: float, step: float = 1.0, scan=None) -> list[dict]:
    sc = scan or _scan(keys, t0, days, step)
    out = []
    for k in keys:
        ls = sc["lon"][k]
        for i in range(len(ls) - 1):
            a, b = sign_of(ls[i]), sign_of(ls[i + 1])
            if a != b:
                tc = find_change(lambda t, k=k, a=a: sign_of(lon(k, t)) != a, sc["t"][i], sc["t"][i + 1])
                nb = sign_of(lon(k, tc))
                retro = wrap(ls[i + 1] - ls[i]) < 0
                out.append({"type": "ingress", "key": k, "name": NAME[k], "time": to_dt(tc), "from": SIGNS[a],
                            "to": SIGNS[nb], "sign_index": nb, "retrograde": retro})
    return out


def stations(keys, t0: A.Time, days: float) -> list[dict]:
    out = []
    keys = [k for k in keys if k not in ("sun", "moon", "node")]
    ts = [t0.AddDays(i) for i in range(int(days) + 2)]
    for k in keys:
        sp = [speed(k, t) for t in ts]
        for i in range(len(sp) - 1):
            if (sp[i] < 0) != (sp[i + 1] < 0):
                retro = sp[i + 1] < 0
                tc = find_change(lambda t, k=k, r=retro: (speed(k, t) < 0) == r, ts[i], ts[i + 1], minutes=30)
                x = lon(k, tc)
                out.append({"type": "station", "key": k, "name": NAME[k], "time": to_dt(tc),
                            "turn": "开始逆行" if retro else "恢复顺行", "at": fmt_lon(x), "sign_index": sign_of(x)})
    return out


def retro_now(keys, t: A.Time) -> list[dict]:
    """t 这一刻在逆行的星，以及这段逆行的起止。"""
    out = []
    for k in keys:
        if k in ("sun", "moon", "node") or speed(k, t) >= 0:
            continue
        a = b = t
        while speed(k, a) < 0 and t.ut - a.ut < 200:
            a = a.AddDays(-2)
        while speed(k, b) < 0 and b.ut - t.ut < 200:
            b = b.AddDays(2)
        ta = find_change(lambda x, k=k: speed(k, x) < 0, a, a.AddDays(2), minutes=60)
        tb = find_change(lambda x, k=k: speed(k, x) >= 0, b.AddDays(-2), b, minutes=60)
        out.append({"key": k, "name": NAME[k], "from": to_dt(ta), "to": to_dt(tb), "at": fmt_lon(lon(k, t))})
    return out


def lunations(t0: A.Time, days: float) -> list[dict]:
    out = []
    for phase, nm in ((0, "新月"), (180, "满月")):
        t = t0
        while True:
            r = A.SearchMoonPhase(phase, t, days - (t.ut - t0.ut) + 0.001)
            if r is None or r.ut > t0.ut + days:
                break
            x = lon("moon", r)
            out.append({"type": "lunation", "name": nm, "time": to_dt(r), "at": fmt_lon(x), "sign_index": sign_of(x)})
            t = r.AddDays(1)
            if t.ut > t0.ut + days:
                break
    return out


def eclipses(t0: A.Time, days: float) -> list[dict]:
    out = []
    kinds = {"penumbral": "半影月食", "partial": "月偏食", "total": "月全食"}
    t = t0
    while True:
        e = A.SearchLunarEclipse(t)
        if e.peak.ut > t0.ut + days:
            break
        x = lon("moon", e.peak)
        out.append({"type": "eclipse", "name": kinds.get(e.kind.name.lower() if hasattr(e.kind, "name") else str(e.kind),
                                                         "月食"), "time": to_dt(e.peak), "at": fmt_lon(x),
                    "sign_index": sign_of(x)})
        t = e.peak.AddDays(10)
    skinds = {"partial": "日偏食", "annular": "日环食", "total": "日全食", "hybrid": "全环食"}
    t = t0
    while True:
        e = A.SearchGlobalSolarEclipse(t)
        if e.peak.ut > t0.ut + days:
            break
        x = lon("sun", e.peak)
        out.append({"type": "eclipse", "name": skinds.get(e.kind.name.lower() if hasattr(e.kind, "name") else str(e.kind),
                                                          "日食"), "time": to_dt(e.peak), "at": fmt_lon(x),
                    "sign_index": sign_of(x)})
        t = e.peak.AddDays(10)
    return out


def exact_aspects(keys_a, t0: A.Time, days: float, step: float, fixed: dict | None = None,
                  keys_b=None, scan=None) -> list[dict]:
    """期间内精确成相的时刻。fixed 给了就是行运星对本命点（fixed={键: 黄经}）。"""
    sc = scan or _scan(keys_a, t0, days, step)
    ts = sc["t"]
    out = []
    if fixed is not None:
        pairs = [(a, b) for a in keys_a for b in fixed]
    else:
        ks = list(keys_b or keys_a)
        pairs = [(a, b) for i, a in enumerate(ks) for b in ks[i + 1:]]
    for a, b in pairs:
        la = sc["lon"][a]
        lb = [fixed[b]] * len(ts) if fixed is not None else sc["lon"][b]
        for ang, nm, _ in ASPECTS:
            for target in ({ang, -ang} if ang not in (0, 180) else {ang}):
                g = [wrap(la[i] - lb[i] - target) for i in range(len(ts))]
                for i in range(len(ts) - 1):
                    if g[i] == 0 or (g[i] < 0) != (g[i + 1] < 0):
                        if abs(g[i] - g[i + 1]) > 90:
                            continue
                        lb_at = (lambda t: fixed[b]) if fixed is not None else (lambda t, b=b: lon(b, t))
                        sgn = g[i] < 0
                        tc = find_change(lambda t, a=a, lb_at=lb_at, sgn=sgn, target=target:
                                         (wrap(lon(a, t) - lb_at(t) - target) < 0) != sgn, ts[i], ts[i + 1], 10)
                        out.append({"type": "aspect", "a": a, "b": b, "aspect": nm, "angle": ang, "time": to_dt(tc),
                                    "at": fmt_lon(lon(a, tc))})
    out.sort(key=lambda e: e["time"])
    return out
