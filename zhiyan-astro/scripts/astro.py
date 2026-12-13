"""星座 · 星盘 · 运程：排本命盘、合盘、个人行运、十二星座运程用的天象。

只输出算出来的事实（Markdown），解读交给模型。

  astro.py chart    --date 1990-06-15 --time 12:30 --place 北京
  astro.py synastry --date 1990-06-15 --time 12:30 --place 北京 --date2 1992-03-02 --place2 上海
  astro.py transit  --date 1990-06-15 --time 12:30 --place 北京 --period month --from 2026-11-01
  astro.py sky      --period week --from 2026-11-16 [--sign 白羊]
  astro.py place    波特兰
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))  # python -I 运行时脚本目录不在 sys.path 里
import astro_core as C  # noqa: E402
import astro_place as P  # noqa: E402

ADULT = 18
PERIODS = {"day": "日运", "week": "周运", "month": "月运", "year": "年运"}
EXIT_BAD, EXIT_BLOCKED = 2, 3


class Bad(Exception):
    pass


# ---------------------------------------------------------------- 输入

def parse_date(s: str) -> date:
    m = re.fullmatch(r"\s*(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?\s*", s or "")
    if not m:
        raise Bad(f"日期「{s}」看不懂：请写成 1990-06-15（阳历）")
    try:
        return date(*map(int, m.groups()))
    except ValueError:
        raise Bad(f"没有 {s} 这一天") from None


def parse_time(s: str | None) -> tuple[int, int] | None:
    if not s:
        return None
    m = re.fullmatch(r"\s*(\d{1,2})[:：点](\d{1,2})?分?\s*", s)
    if not m or int(m.group(1)) > 23 or int(m.group(2) or 0) > 59:
        raise Bad(f"时间「{s}」看不懂：请写成 24 小时制，如 08:30、21:05")
    return int(m.group(1)), int(m.group(2) or 0)


def where(place: str | None, lat, lon, tz) -> tuple[dict, list[str]]:
    if lat is not None or lon is not None:
        if lat is None or lon is None or not tz:
            raise Bad("自己填坐标时 --lat、--lon、--tz 三个都要给")
        return P.manual(lat, lon, tz), []
    if not place:
        raise Bad("缺出生地：写城市或区县（如「成都」「成都双流」），国外写城市加国家")
    return P.pick(place)


def birth(a, suffix: str = "") -> dict:
    g = lambda k: getattr(a, k + suffix, None)  # noqa: E731
    d = parse_date(g("date"))
    if not date(1900, 1, 1) <= d <= date.today():
        raise Bad("出生日期要在 1900 年到今天之间")
    age = date.today().year - d.year - ((date.today().month, date.today().day) < (d.month, d.day))
    if age < ADULT:
        raise Blocked("按规则不给未满 18 岁的人排星盘、看个人运势（可以看十二星座的公共运程）")
    hm = parse_time(g("time"))
    if g("place") or g("lat") is not None:
        pl, notes = where(g("place"), g("lat"), g("lon"), g("btz"))
    elif hm:
        raise Bad("有出生时间时要给出生地（算上升和宫位要用）；不知道出生地就去掉出生时间")
    else:
        pl, notes = {"name": "未提供（按北京时间算）", "lat": None, "lon": None, "tz": P.CN_TZ, "src": "none"}, []
    local = datetime(d.year, d.month, d.day, *(hm or (12, 0)))
    utc, n2, info = P.to_utc(local, pl["tz"], no_dst=bool(getattr(a, "no_dst" + suffix, False)))
    if hm:
        notes += n2
    return {"date": d, "time": hm, "local": local, "utc": utc, "place": pl, "notes": notes, "tz_info": info}


class Blocked(Exception):
    pass


def natal(b: dict, house: str) -> dict:
    pl = b["place"]
    ch = C.chart(b["utc"], pl["lat"], pl["lon"], house, with_time=b["time"] is not None and pl["lat"] is not None)
    ch["notes"] = b["notes"] + ch["notes"]
    if b["time"] is None:
        z = P.zone(pl["tz"])
        start = datetime(b["date"].year, b["date"].month, b["date"].day, tzinfo=z)
        end = start + timedelta(days=1)
        for key, nm in (("moon", "月亮"), ("sun", "太阳")):
            for tc, s0, s1 in C.day_changes(key, start, end):
                hm = tc.astimezone(z).strftime("%H:%M")
                ch["notes"].append(f"没有出生时间：这天{nm}在 {hm}（当地时间）从{C.SIGNS[s0]}进入{C.SIGNS[s1]}，"
                                   f"{hm} 以前出生是{nm}{C.SIGNS[s0]}，以后是{nm}{C.SIGNS[s1]}；"
                                   f"知道大概几点就能确定")
        m0, m1 = C.lon("moon", C.atime(start)), C.lon("moon", C.atime(end))
        ch["moon_range"] = f"{C.fmt_lon(m0)} ～ {C.fmt_lon(m1)}"
    return ch


# ---------------------------------------------------------------- 输出：本命

def _loc_line(b: dict) -> list[str]:
    pl, info = b["place"], b["tz_info"]
    t = f"{b['local']:%Y-%m-%d} " + (f"{b['local']:%H:%M}（当地时间，UTC{info['utc_offset']}{'，夏令时' if info['dst'] and not info['no_dst'] else ''}）" if b["time"]
                                      else "出生时间不详（按当天 12:00 算行星，不排上升和宫位）")
    out = [f"- 出生：{t}", f"- 世界时：{b['utc']:%Y-%m-%d %H:%M}"]
    if pl["lat"] is not None:
        out.append(f"- 出生地：{pl['name']}（{'北纬' if pl['lat'] >= 0 else '南纬'} {abs(pl['lat']):.2f}°，"
                   f"{'东经' if pl['lon'] >= 0 else '西经'} {abs(pl['lon']):.2f}°，时区 {pl['tz']}）")
    else:
        out.append(f"- 出生地：{pl['name']}")
    return out


def md_natal(b: dict, ch: dict, who: str = "") -> list[str]:
    P_ = {p["key"]: p for p in ch["planets"]}
    L = [f"## {who}输入", *_loc_line(b), "- 黄道：回归黄道（西方占星常用）；行星位置用 astronomy-engine 计算，精度约 1 角分"]
    if "houses" in ch:
        L.append(f"- 分宫：{ch['houses']['system']}")
    h = lambda p: f"，第 {p['house']} 宫" if "house" in p else ""  # noqa: E731
    L += ["", f"## {who}三要素",
          f"- 太阳：{P_['sun']['text']}{h(P_['sun'])}",
          f"- 月亮：{P_['moon']['text']}{h(P_['moon'])}" + (f"（这天月亮在 {ch['moon_range']} 之间移动）"
                                                       if "moon_range" in ch else "")]
    if "asc" in ch:
        r = ch["chart_ruler"]
        L += [f"- 上升：{ch['asc']['text']}；天顶：{ch['mc']['text']}",
              f"- 命主星（上升星座的守护星）：{r['name']}，在{r['sign']}、第 {r['house']} 宫"
              + (f"（传统守护星：{r['traditional']}）" if "traditional" in r else "")]
    else:
        L.append("- 上升、天顶、宫位：没有出生时间（或出生地），不排")
    L += ["", f"## {who}行星", "| 星 | 星座度数 | 宫位 | 状态 |", "|---|---|---|---|"]
    for p in ch["planets"]:
        st = "逆行" if p.get("retrograde") else ("平均交点" if p["key"] == "node" else "")
        L.append(f"| {p['name']} | {p['text']} | {p.get('house', '—')} | {st} |")
    if "houses" in ch:
        L += ["", f"## {who}宫头", "| 宫 | 宫头 | 宫内行星 |", "|---|---|---|"]
        for c in ch["houses"]["cusps"]:
            inside = "、".join(p["name"] for p in ch["planets"] if p.get("house") == c["house"]) or "—"
            L.append(f"| 第 {c['house']} 宫 | {c['text']} | {inside} |")
    L += ["", f"## {who}相位（主要相位，按容许度从紧到松）"]
    L += [f"- {C.aspect_text(e)}：{e['nature']}" for e in ch["aspects"]] or ["- 没有主要相位"]
    L += ["", f"## {who}元素与模式（太阳到土星{'，加上升' if 'asc' in ch else ''}）"]
    L.append("- " + "；".join(f"{k}：{len(v)}（{'、'.join(v) or '无'}）" for k, v in ch["elements"].items()))
    L.append("- " + "；".join(f"{k}：{len(v)}（{'、'.join(v) or '无'}）" for k, v in ch["modes"].items()))
    if ch.get("busy_houses"):
        L.append("- 星群：" + "；".join(f"第 {h_} 宫 {len(v)} 颗（{'、'.join(v)}）" for h_, v in ch["busy_houses"]))
    if ch["notes"]:
        L += ["", f"## {who}提醒", *[f"- {n}" for n in ch["notes"]]]
    return L


# ---------------------------------------------------------------- 期间

def period(a) -> tuple[datetime, datetime, str]:
    z = P.zone(a.tz)
    today = datetime.now(z).date()
    kind = a.period
    if a.start:
        d = parse_date(a.start + ("-01" if re.fullmatch(r"\d{4}-\d{1,2}", a.start) else ""))
    elif kind == "week":
        d = today - timedelta(days=today.weekday())
    elif kind == "month":
        d = today.replace(day=1)
    elif kind == "year":
        d = today.replace(month=1, day=1)
    else:
        d = today
    if not date(1900, 1, 1) <= d <= date(2100, 12, 31):
        raise Bad("运程日期要在 1900～2100 年之间")
    s = datetime(d.year, d.month, d.day, tzinfo=z)
    if kind == "day":
        e = s + timedelta(days=1)
    elif kind == "week":
        e = s + timedelta(days=7)
    elif kind == "month":
        y, m = (d.year + 1, 1) if d.month == 12 else (d.year, d.month + 1)
        e = datetime(y, m, min(d.day, 28) if d.day > 28 else d.day, tzinfo=z)
    else:
        e = datetime(d.year + 1, d.month, min(d.day, 28) if (d.month, d.day) == (2, 29) else d.day, tzinfo=z)
    label = f"{s:%Y-%m-%d} 至 {(e - timedelta(days=1)):%Y-%m-%d}" if kind != "day" else f"{s:%Y-%m-%d}"
    return s, e, label


def fmt_t(t: datetime, z) -> str:
    return t.astimezone(z).strftime("%m-%d %H:%M")


def sky_events(s: datetime, e: datetime, kind: str) -> list[dict]:
    t0, days = C.atime(s), (e - s).total_seconds() / 86400
    keys = C.MOVERS if kind != "year" else ("sun", "mars") + C.SLOW
    sc = C._scan(C.MOVERS, t0, days, 1.0 if days > 2 else 0.25)
    ev = C.ingresses(keys, t0, days, scan=sc)
    ev += [x for x in C.stations(C.MOVERS, t0.AddDays(-1), days + 1) if s <= x["time"] < e]
    ev += C.lunations(t0, days)
    ev += C.eclipses(t0, days)
    if kind == "year":
        ev += C.exact_aspects(C.SLOW, t0, days, 1.0, scan=sc)
    else:
        ev += C.exact_aspects(C.MOVERS, t0, days, 1.0 if days > 2 else 0.25, scan=sc)
    if kind in ("day", "week"):
        msc = C._scan(("moon",), t0, days, 0.1)
        ev += C.ingresses(("moon",), t0, days, scan=msc)
        if kind == "day":
            sc2 = C._scan(("moon",) + C.MOVERS, t0, days, 0.1)
            ev += [x for x in C.exact_aspects(("moon",), t0, days, 0.1, keys_b=("moon",) + C.MOVERS, scan=sc2)
                   if "moon" in (x["a"], x["b"])]
    # 日月食当天的新月 / 满月合并成一条
    ecl = [x for x in ev if x["type"] == "eclipse"]
    ev = [x for x in ev if not (x["type"] == "lunation" and any(abs((x["time"] - y["time"]).total_seconds()) < 86400
                                                                 for y in ecl))]
    ev.sort(key=lambda x: x["time"])
    return ev


def ev_text(x: dict, z) -> str:
    t = fmt_t(x["time"], z)
    if x["type"] == "ingress":
        return f"{t} {x['name']}{'（逆行）退回' if x['retrograde'] else '进入'}{x['to']}"
    if x["type"] == "station":
        return f"{t} {x['name']}在{x['at']}{x['turn']}"
    if x["type"] in ("lunation", "eclipse"):
        return f"{t} {x['name']}，在{x['at']}"
    if x["type"] == "aspect":
        return f"{t} {C.NAME[x['a']]} {x['aspect']} {C.NAME[x['b']]}"
    if x["type"] == "natal":
        return f"{t} 行运{C.NAME[x['a']]} {x['aspect']} 本命{C.NAME[x['b']]}（行运星在{x['at']}）"
    return t


def snapshot(t: datetime, z) -> list[str]:
    at = C.atime(t)
    L = ["| 星 | 星座度数 | 状态 |", "|---|---|---|"]
    for k, nm in C.BODIES[:10]:
        sp = C.speed(k, at)
        L.append(f"| {nm} | {C.fmt_lon(C.lon(k, at))} | {'逆行' if sp < 0 and k not in ('sun', 'moon') else ''} |")
    rn = C.retro_now(C.MOVERS, at)
    if rn:
        L.append("")
        L += [f"- {r['name']}逆行中：{r['from'].astimezone(z):%Y-%m-%d} 开始，{r['to'].astimezone(z):%Y-%m-%d} 恢复顺行"
              for r in rn]
    return L


# ---------------------------------------------------------------- 十二星座对照

def per_sign(s: datetime, e: datetime, kind: str, ev: list[dict], z, only: int | None) -> list[str]:
    t0, t1 = C.atime(s), C.atime(e)
    L = []
    signs = [only] if only is not None else range(12)
    slow = ("mars",) + C.SLOW if kind != "year" else C.SLOW
    for sg in signs:
        H = lambda i: (i - sg) % 12 + 1  # noqa: E731
        L += ["", f"### {C.SIGNS[sg]}（{C.SIGN_EN[sg]}）"]
        sun_s = {C.sign_of(C.lon("sun", t0)), C.sign_of(C.lon("sun", t1.AddDays(-0.01)))}
        if sg in sun_s:
            L.append("- 太阳在本星座：生日季，个人能量、形象相关的事更显眼")
        for x in ev:
            if kind == "year" and (x["type"] == "lunation" or x.get("key") == "sun"):
                continue  # 年运只看日月食、慢行星和逆行，每月的新月满月、太阳换座太琐碎
            if x["type"] in ("lunation", "eclipse"):
                h = H(x["sign_index"])
                L.append(f"- {fmt_t(x['time'], z)} {x['name']}在{C.SIGNS[x['sign_index']]} → 第 {h} 宫（{C.HOUSE_THEME[h]}）")
            elif x["type"] == "ingress" and x["key"] != "moon":
                h = H(x["sign_index"])
                L.append(f"- {fmt_t(x['time'], z)} {x['name']}{'退回' if x['retrograde'] else '进入'}{x['to']} → "
                         f"第 {h} 宫（{C.HOUSE_THEME[h]}）")
            elif x["type"] == "station":
                h = H(x["sign_index"])
                L.append(f"- {fmt_t(x['time'], z)} {x['name']}{x['turn']}，在第 {h} 宫（{C.HOUSE_THEME[h]}）")
        if kind in ("day", "week"):
            seq = [(s, C.sign_of(C.lon("moon", t0)))] + [(x["time"], x["sign_index"]) for x in ev
                                                          if x["type"] == "ingress" and x["key"] == "moon"]
            L.append("- 月亮经过：" + " → ".join(
                (f"{fmt_t(t, z)} 起" if i else "期初") + f"第 {H(i_)} 宫" for i, (t, i_) in enumerate(seq)))
        stay = []
        for k in slow:
            i0, i1 = C.sign_of(C.lon(k, t0)), C.sign_of(C.lon(k, t1))
            seg = f"第 {H(i0)} 宫" + (f"→第 {H(i1)} 宫" if i1 != i0 else "")
            stay.append(f"{C.NAME[k]}{seg}")
            if i0 == sg or i1 == sg:
                L.append(f"- {C.NAME[k]}在本星座（第 1 宫）")
            elif (i0 - sg) % 12 in (3, 6, 9):
                L.append(f"- {C.NAME[k]}在{C.SIGNS[i0]}，和本星座成{'对分' if (i0 - sg) % 12 == 6 else '四分'}（压力、调整）")
            elif (i0 - sg) % 12 in (4, 8):
                L.append(f"- {C.NAME[k]}在{C.SIGNS[i0]}，和本星座成三分（顺势、助力）")
        L.append("- 慢行星所在宫位：" + "；".join(stay))
    return L


# ---------------------------------------------------------------- 命令

def cmd_chart(a) -> str:
    b = birth(a)
    ch = natal(b, a.house)
    return "\n".join(["# 本命星盘", "", *md_natal(b, ch)])


def cmd_synastry(a) -> str:
    b1, b2 = birth(a), birth(a, "2")
    c1, c2 = natal(b1, a.house), natal(b2, a.house)
    n1, n2 = a.name or "甲", a.name2 or "乙"
    L = ["# 合盘（比较盘）", "", *md_natal(b1, c1, n1 + "："), "", *md_natal(b2, c2, n2 + "：")]
    p1 = {p["key"]: p["lon"] for p in c1["planets"]}
    p2 = {p["key"]: p["lon"] for p in c2["planets"]}
    for c, p in ((c1, p1), (c2, p2)):
        if "asc" in c:
            p["asc"], p["mc"] = c["asc"]["lon"], c["mc"]["lon"]
    if b1["time"] is None:
        p1.pop("moon")
    if b2["time"] is None:
        p2.pop("moon")
    inner = set(C.PERSONAL) | {"asc", "mc"}
    # 天王星、海王星、冥王星之间的相位同龄人都有，不算两人之间的特点
    asp = [x for x in C.aspects(p1, other=p2) if x["a"] in inner or x["b"] in inner][:30]
    L += ["", f"## 双方相位（{n1}的星 对 {n2}的星，按容许度从紧到松）"]
    L += [f"- {C.aspect_text(e, n1, n2)}：{e['nature']}" for e in asp] or ["- 没有主要相位"]
    for (na, ca), (nb, cb) in (((n1, c1), (n2, c2)), ((n2, c2), (n1, c1))):
        if "houses" in cb:
            cusps = [x["lon"] for x in cb["houses"]["cusps"]]
            L += ["", f"## {na}的星落在{nb}的宫位"]
            L += [f"- {na}{p['name']} → {nb}第 {C.house_of(p['lon'], cusps)} 宫" for p in ca["planets"][:10]
                  if not (p["key"] == "moon" and (b1 if ca is c1 else b2)["time"] is None)]
    if b1["time"] is None or b2["time"] is None:
        L += ["", "## 提醒", "- 有一方没有出生时间：这一方的月亮不参与比较，也没有宫位落点"]
    return "\n".join(L)


def cmd_transit(a) -> str:
    b = birth(a)
    ch = natal(b, a.house)
    z = P.zone(a.tz)
    s, e, label = period(a)
    t0, days = C.atime(s), (e - s).total_seconds() / 86400
    fixed = {p["key"]: p["lon"] for p in ch["planets"] if p["key"] in C.PERSONAL + ("jupiter", "saturn")}
    if b["time"] is None:
        fixed.pop("moon")
    if "asc" in ch:
        fixed["asc"], fixed["mc"] = ch["asc"]["lon"], ch["mc"]["lon"]
    movers = {"day": ("moon",) + C.MOVERS, "week": C.MOVERS, "month": C.MOVERS, "year": C.SLOW}[a.period]
    step = 0.1 if a.period == "day" else 1.0
    sc = C._scan(movers, t0, days, step)
    hits = C.exact_aspects(movers, t0, days, step, fixed=fixed, scan=sc)
    for x in hits:
        x["type"] = "natal"
    # 期间内一直在容许度里的慢行星相位（没有精确成相也算）
    mid = t0.AddDays(days / 2)
    ongoing = C.aspects({k: C.lon(k, mid) for k in C.SLOW}, other=fixed)
    ongoing = [o for o in ongoing if o["orb"] <= (1.5 if a.period != "year" else 1.0)]
    L = ["# 个人行运", "", *md_natal(b, ch, "本命："), "", f"## 期间（{PERIODS[a.period]}）",
         f"- {label}（时间按 {a.tz}）", "", "## 期初天空", *snapshot(s, z), "",
         "## 行运对本命的精确相位（按时间）"]
    L += [f"- {ev_text(x, z)}" for x in hits] or ["- 这段时间没有精确成相"]
    L += ["", "## 期间一直起作用的慢行星相位（容许度 1.5° 内）"]
    L += [f"- 行运{C.NAME[o['a']]} {o['aspect']} 本命{C.NAME[o['b']]}（容许度 {o['orb']:.1f}°）" for o in ongoing] \
        or ["- 没有"]
    big = [x for x in sky_events(s, e, "year" if a.period == "year" else "month")
           if x["type"] in ("eclipse", "station") or (x["type"] == "lunation" and a.period != "year")]
    L += ["", "## 期间天象"]
    if "houses" in ch:
        cusps = [x["lon"] for x in ch["houses"]["cusps"]]
        for x in big:
            at = C.lon("moon" if x["type"] != "station" else x["key"], C.atime(x["time"]))
            if x["type"] == "eclipse" and "日" in x["name"]:
                at = C.lon("sun", C.atime(x["time"]))
            L.append(f"- {ev_text(x, z)} → 本命第 {C.house_of(at, cusps)} 宫")
        L += ["", "## 行运慢行星所在的本命宫位（期中）"]
        L += [f"- {C.NAME[k]} {C.fmt_lon(C.lon(k, mid))} → 第 {C.house_of(C.lon(k, mid), cusps)} 宫"
              for k in ("mars",) + C.SLOW]
    else:
        sun = C.sign_of(ch["planets"][0]["lon"])
        L += [f"- {ev_text(x, z)} → 以太阳星座为第 1 宫算是第 {(x['sign_index'] - sun) % 12 + 1} 宫" for x in big]
        L.append("- 没有出生时间，宫位按太阳星座当第 1 宫（太阳宫位制）粗看")
    return "\n".join(L)


def cmd_sky(a) -> str:
    z = P.zone(a.tz)
    s, e, label = period(a)
    only = None
    if a.sign:
        nm = a.sign.strip().rstrip("座")
        if nm not in C.SIGNS:
            raise Bad(f"星座「{a.sign}」不认识：写白羊、金牛……双鱼")
        only = C.SIGNS.index(nm)
    ev = sky_events(s, e, a.period)
    L = [f"# 十二星座{PERIODS[a.period]}天象", "", "## 期间", f"- {label}（时间按 {a.tz}）",
         "- 回归黄道；行星位置用 astronomy-engine 计算", "", "## 期初天空", *snapshot(s, z), "",
         "## 天象事件（按时间）"]
    main = [x for x in ev if not (x["type"] == "ingress" and x["key"] == "moon")]
    L += [f"- {ev_text(x, z)}" for x in main] or ["- 没有大的天象变化"]
    if a.period in ("day", "week"):
        moon = [x for x in ev if x["type"] == "ingress" and x["key"] == "moon"]
        L += ["", "## 月亮换星座",
              f"- 期初月亮在{C.SIGNS[C.sign_of(C.lon('moon', C.atime(s)))]}"]
        L += [f"- {fmt_t(x['time'], z)} 进入{x['to']}" for x in moon]
    L += ["", "## 十二星座对照（宫位从该星座数起：太阳星座看个大概，知道上升星座的用上升看更准）"]
    L += per_sign(s, e, a.period, ev, z, only)
    return "\n".join(L)


def cmd_place(a) -> str:
    c = P.find(a.text)
    if not c:
        raise Bad(f"没找到「{a.text}」")
    return "\n".join(f"- {p['name']}：{p['lat']:.3f}, {p['lon']:.3f}，{p['tz']}" for p in c[:10])


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="星座 · 星盘 · 运程")
    sub = ap.add_subparsers(dest="cmd", required=True)

    def person(p, sfx=""):
        p.add_argument("--date" + sfx, required=not sfx or None)
        p.add_argument("--time" + sfx)
        p.add_argument("--place" + sfx)
        p.add_argument("--lat" + sfx, type=float)
        p.add_argument("--lon" + sfx, type=float)
        p.add_argument("--tz" + sfx, dest="btz" + sfx, help="自填坐标时的时区")
        p.add_argument("--no-dst" + sfx, action="store_true")
        p.add_argument("--name" + sfx)

    p = sub.add_parser("chart")
    person(p)
    p = sub.add_parser("synastry")
    person(p)
    person(p, "2")
    p = sub.add_parser("transit")
    person(p)
    p = sub.add_parser("sky")
    p = sub.add_parser("place")
    p.add_argument("text")
    for name, sp in sub.choices.items():
        if name in ("transit", "sky"):
            sp.add_argument("--period", choices=list(PERIODS), default="week")
            sp.add_argument("--from", dest="start")
            sp.add_argument("--zone", dest="tz", default=P.CN_TZ, help="运程时间用哪个时区显示")
            sp.add_argument("--sign")
        if name in ("chart", "synastry", "transit"):
            sp.add_argument("--house", choices=["placidus", "whole", "equal"], default="placidus")
    a = ap.parse_args(argv)
    try:
        text = {"chart": cmd_chart, "synastry": cmd_synastry, "transit": cmd_transit, "sky": cmd_sky,
                "place": cmd_place}[a.cmd](a)
    except Blocked as e:
        print(json.dumps({"blocked": True, "message": str(e)}, ensure_ascii=False))
        return EXIT_BLOCKED
    except (Bad, P.PlaceError, C.AstroError) as e:
        print(f"错误：{e}", file=sys.stderr)
        return EXIT_BAD
    print(text)
    return 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
