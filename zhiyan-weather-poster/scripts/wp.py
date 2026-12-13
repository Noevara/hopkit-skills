"""天气画报·城市海报：按城市查当前天气和未来几天（Open-Meteo 免费接口，不用 Key），配上日期、
节气、穿衣和出行提醒，排成竖屏海报 PNG（1080×1440），可以出未来 7 天的表格。只把城市名发给
天气接口，不上传别的。AI 背景图转 hopkit-imagegen（收费）。"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
import urllib.error
import urllib.parse
import urllib.request
from datetime import date, datetime, timedelta

import hk_route as hk

GEO = "https://geocoding-api.open-meteo.com/v1/search"
WX = "https://api.open-meteo.com/v1/forecast"
UA = "hopkit-weather-poster/1.0 (mailto:hi@hopkit.ai)"

CODES = {
    0: ("晴", "sun"), 1: ("晴间多云", "sun"), 2: ("多云", "cloud"), 3: ("阴", "cloud"),
    45: ("雾", "fog"), 48: ("雾凇", "fog"),
    51: ("毛毛雨", "rain"), 53: ("毛毛雨", "rain"), 55: ("毛毛雨", "rain"),
    56: ("冻毛毛雨", "rain"), 57: ("冻毛毛雨", "rain"),
    61: ("小雨", "rain"), 63: ("中雨", "rain"), 65: ("大雨", "rain"),
    66: ("冻雨", "rain"), 67: ("冻雨", "rain"),
    71: ("小雪", "snow"), 73: ("中雪", "snow"), 75: ("大雪", "snow"), 77: ("雪粒", "snow"),
    80: ("阵雨", "rain"), 81: ("阵雨", "rain"), 82: ("强阵雨", "rain"),
    85: ("阵雪", "snow"), 86: ("阵雪", "snow"),
    95: ("雷阵雨", "storm"), 96: ("雷阵雨伴冰雹", "storm"), 99: ("雷阵雨伴冰雹", "storm"),
}
# 24 节气：月份、名称、21 世纪系数 C（day = int(Y*0.2422+C) - int(Y/4)，Y 是年份后两位）
TERMS = [(1, "小寒", 5.4055), (1, "大寒", 20.12), (2, "立春", 3.87), (2, "雨水", 18.73),
         (3, "惊蛰", 5.63), (3, "春分", 20.646), (4, "清明", 4.81), (4, "谷雨", 20.1),
         (5, "立夏", 5.52), (5, "小满", 21.04), (6, "芒种", 5.678), (6, "夏至", 21.37),
         (7, "小暑", 7.108), (7, "大暑", 22.83), (8, "立秋", 7.5), (8, "处暑", 23.13),
         (9, "白露", 7.646), (9, "秋分", 23.042), (10, "寒露", 8.318), (10, "霜降", 23.438),
         (11, "立冬", 7.438), (11, "小雪", 22.36), (12, "大雪", 7.18), (12, "冬至", 21.94)]

WIN = os.environ.get("WINDIR", r"C:\Windows") + "\\Fonts\\"
FONTS = {
    "bold": [("/System/Library/Fonts/Hiragino Sans GB.ttc", 2), ("/System/Library/Fonts/STHeiti Medium.ttc", 1),
             (WIN + "msyhbd.ttc", 0), (WIN + "simhei.ttf", 0), ("/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc", 2),
             ("/usr/share/fonts/noto-cjk/NotoSansCJK-Bold.ttc", 2)],
    "sans": [("/System/Library/Fonts/Hiragino Sans GB.ttc", 0), ("/System/Library/Fonts/STHeiti Light.ttc", 1),
             (WIN + "msyh.ttc", 0), (WIN + "simhei.ttf", 0), ("/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc", 2),
             ("/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc", 2)],
}
THEME = {
    "sun": ("#FDF0DC", "#F6C177", "#8A4B12"),
    "cloud": ("#EDF1F6", "#A9B7C6", "#2C3A4B"),
    "rain": ("#E6EEF6", "#7C9BB8", "#1F3A52"),
    "snow": ("#F4F8FC", "#BBD0E3", "#27405A"),
    "storm": ("#E8E8F0", "#8E86A8", "#312A4A"),
    "fog": ("#F1F1F0", "#B9B6B0", "#3A3833"),
}


def safe(s):
    return re.sub(r'[\\/:*?"<>|\s]+', "", s or "")[:20] or "天气"


def out_file(o, default):
    return hk.new_path(Path(o).expanduser() if o else Path.cwd() / default)


from pathlib import Path  # noqa: E402  (out_file 用)


def get(url, where):
    last = None
    for i in range(2):
        req = urllib.request.Request(url, headers={"User-Agent": UA, "Accept": "application/json"})
        try:
            with urllib.request.urlopen(req, timeout=20) as r:
                return json.loads(r.read().decode("utf-8"))
        except urllib.error.HTTPError as e:
            raise hk.UserError(f"{where}返回 HTTP {e.code}，过一会儿再试") from None
        except (urllib.error.URLError, TimeoutError, json.JSONDecodeError) as e:
            last = e
    raise hk.UserError(f"连不上{where}（{last}）；网络不通时可以用 make 手填天气直接出海报") from None


def geo(city):
    d = get(GEO + "?" + urllib.parse.urlencode({"name": city, "count": 1, "language": "zh", "format": "json"}), "城市查询")
    rows = d.get("results") or []
    if not rows:
        raise hk.UserError(f"没找到城市「{city}」；换一个写法，比如 北京、上海、杭州")
    r = rows[0]
    name = r.get("name") or city
    admin = r.get("admin1") or ""
    country = r.get("country") or ""
    label = name + (f"·{admin}" if admin and admin != name else "")
    return r["latitude"], r["longitude"], label, country


def weather(lat, lon, days=3):
    p = {"latitude": lat, "longitude": lon, "timezone": "auto", "forecast_days": max(2, days),
         "current": "temperature_2m,relative_humidity_2m,apparent_temperature,is_day,precipitation,weather_code,wind_speed_10m",
         "daily": "weather_code,temperature_2m_max,temperature_2m_min,precipitation_probability_max,sunrise,sunset"}
    return get(WX + "?" + urllib.parse.urlencode(p), "天气接口")


def wx_name(code):
    return CODES.get(code, ("未知天气", "cloud"))


def term_today(d=None, year=None):
    """今天或最近的一个节气；用 21 世纪通式，个别年份可能差一天"""
    d = d or date.today()
    out = []
    for m, name, c in TERMS:
        y = year or d.year
        yy = y % 100
        day = int(yy * 0.2422 + c) - int(yy / 4)
        try:
            out.append((date(y, m, day), name))
        except ValueError:
            continue
    out.sort()
    past = [x for x in out if x[0] <= d]
    nxt = [x for x in out if x[0] > d]
    return (past[-1] if past else None), (nxt[0] if nxt else None)


def tips(code, tmax, tmin, rain):
    name, kind = wx_name(code)
    out = []
    if kind in ("rain", "storm"):
        out.append("带伞，路面湿滑，骑车慢一点")
    if kind == "snow":
        out.append("穿防滑的鞋，骑车注意结冰")
    if kind == "fog":
        out.append("开车开雾灯，跟车远一点")
    if tmax is not None and tmax >= 33:
        out.append("很热，中午少出门，多喝水")
    elif tmax is not None and tmax >= 28:
        out.append("偏热，注意防晒")
    if tmin is not None and tmin <= -5:
        out.append("很冷，帽子手套都戴上")
    elif tmin is not None and tmin <= 5:
        out.append("早晚凉，加一件外套")
    if rain is not None and rain >= 60 and kind not in ("rain", "storm", "snow"):
        out.append(f"降水概率 {rain}%，出门带把伞")
    if not out:
        out.append("天气平稳，正常安排")
    return out


# ---------- 画海报 ----------

def font_of(kind, size):
    from PIL import ImageFont
    for p, i in FONTS[kind] + FONTS["sans"]:
        if os.path.exists(p):
            try:
                return ImageFont.truetype(p, size, index=i)
            except OSError:
                continue
    raise hk.UserError("电脑上没找到中文字体，用 --font 指定一个 .ttf / .ttc / .otf")


def draw_icon(d, kind, cx, cy, r, ink):
    """简单线描图标：太阳、云、雨、雪、雷、雾"""
    if kind == "sun":
        d.ellipse((cx - r * .45, cy - r * .45, cx + r * .45, cy + r * .45), outline=ink, width=max(2, r // 14))
        for i in range(8):
            a = i * 3.14159 / 4
            x1, y1 = cx + (r * .62) * __import__("math").cos(a), cy + (r * .62) * __import__("math").sin(a)
            x2, y2 = cx + (r * .95) * __import__("math").cos(a), cy + (r * .95) * __import__("math").sin(a)
            d.line((x1, y1, x2, y2), fill=ink, width=max(2, r // 16))
    elif kind == "cloud":
        for dx, dy, rr in ((-r * .35, 0, r * .42), (0, -r * .18, r * .55), (r * .38, 0, r * .38)):
            d.ellipse((cx + dx - rr, cy + dy - rr * .8, cx + dx + rr, cy + dy + rr * .8), outline=ink, width=max(2, r // 14))
        d.line((cx - r * .7, cy + r * .35, cx + r * .72, cy + r * .35), fill=ink, width=max(2, r // 14))
    elif kind == "rain":
        draw_icon(d, "cloud", cx, cy - r * .15, r, ink)
        for i, dx in enumerate((-r * .3, 0, r * .3)):
            d.line((cx + dx, cy + r * .5, cx + dx - r * .08, cy + r * .78), fill=ink, width=max(2, r // 16))
    elif kind == "snow":
        draw_icon(d, "cloud", cx, cy - r * .15, r, ink)
        for dx in (-r * .3, 0, r * .3):
            for a in (0, 1.05, 2.1):
                d.line((cx + dx - r * .07 * __import__("math").cos(a), cy + r * .62 - r * .07 * __import__("math").sin(a),
                        cx + dx + r * .07 * __import__("math").cos(a), cy + r * .62 + r * .07 * __import__("math").sin(a)),
                       fill=ink, width=max(2, r // 18))
    elif kind == "storm":
        draw_icon(d, "cloud", cx, cy - r * .15, r, ink)
        d.line((cx + r * .05, cy + r * .42, cx - r * .1, cy + r * .66, cx + r * .08, cy + r * .66,
                cx - r * .05, cy + r * .95), fill=ink, width=max(2, r // 14), joint="curve")
    else:  # fog
        for dy in (-r * .3, 0, r * .3):
            d.line((cx - r * .7, cy + dy, cx + r * .7, cy + dy), fill=ink, width=max(2, r // 12))


def poster(out, city, day, cur, daily, tips_list, theme_key, size=(1080, 1440)):
    from PIL import Image, ImageDraw
    w, h = size
    bg, mid, ink = THEME.get(theme_key, THEME["cloud"])
    im = Image.new("RGB", (w, h), bg)
    d = ImageDraw.Draw(im)
    # 顶部到中间一个柔和渐变（画很多条横线）
    top, bot = tuple(int(bg[i:i + 2], 16) for i in (1, 3, 5)), tuple(int(mid[i:i + 2], 16) for i in (1, 3, 5))
    for y in range(h):
        k = min(1, y / (h * .9)) ** .8
        c = tuple(round(top[i] * (1 - k) + bot[i] * k) for i in range(3))
        d.line((0, y, w, y), fill=c)
    f_city = font_of("bold", 54)
    f_date = font_of("sans", 30)
    f_temp = font_of("bold", 190)
    f_wx = font_of("bold", 46)
    f_sub = font_of("sans", 30)
    f_small = font_of("sans", 26)
    f_tip = font_of("sans", 30)
    m = 78
    d.text((m, 72), city, font=f_city, fill=ink)
    d.text((m, 146), day.strftime("%Y年%m月%d日") + " 周" + "一二三四五六日"[day.weekday()], font=f_date, fill=ink)
    # 温度
    t = cur.get("temperature_2m")
    tt = f"{round(t)}°" if t is not None else "--°"
    d.text((m - 6, 236), tt, font=f_temp, fill=ink)
    name, kind = wx_name(cur.get("weather_code"))
    draw_icon(d, kind, w - m - 120, 330, 92, ink)
    d.text((m, 470), name, font=f_wx, fill=ink)
    feel = cur.get("apparent_temperature")
    d.text((m + 8, 536), f"体感 {round(feel)}°" if feel is not None else "", font=f_sub, fill=ink)
    # 三列指标
    y0 = 640
    cols = [("湿度", f"{round(cur.get('relative_humidity_2m') or 0)}%"),
            ("风", f"{round(cur.get('wind_speed_10m') or 0)} km/h"),
            ("降水", f"{daily.get('precipitation_probability_max', [None])[0] or 0}%")]
    cw = (w - 2 * m) / 3
    for i, (k, v) in enumerate(cols):
        x = m + i * cw
        d.text((x, y0), k, font=f_small, fill=ink)
        d.text((x, y0 + 42), v, font=f_wx, fill=ink)
    d.line((m, y0 + 128, w - m, y0 + 128), fill=ink, width=2)
    # 明天
    if daily.get("temperature_2m_max") and len(daily["temperature_2m_max"]) > 1:
        d.text((m, y0 + 160), "明天", font=f_small, fill=ink)
        n_code = (daily.get("weather_code") or [None, None])[1]
        n_name = wx_name(n_code)[0] if n_code is not None else ""
        d.text((m, y0 + 200), f"{n_name}　{round(daily['temperature_2m_min'][1])}° / {round(daily['temperature_2m_max'][1])}°",
               font=f_wx, fill=ink)
    # 节气
    past, nxt = term_today(day)
    ty = h - 400
    if past and (day - past[0]).days <= 7:
        d.text((m, ty), f"{past[1]}　{(day - past[0]).days} 天前", font=f_small, fill=ink)
    elif nxt:
        d.text((m, ty), f"下一个节气 {nxt[1]}　{(nxt[0] - day).days} 天后", font=f_small, fill=ink)
    # 提醒
    ty += 44
    for line in tips_list[:3]:
        d.text((m, ty), "· " + line, font=f_tip, fill=ink)
        ty += 44
    d.text((m, h - 62), "天气数据 Open-Meteo，仅供参考", font=font_of("sans", 20), fill=ink)
    im.save(out, "PNG")
    return out


# ---------- 命令 ----------

def cmd_now(a):
    lat, lon, label, _ = geo(a.city)
    d = weather(lat, lon, 2)
    cur = d.get("current") or {}
    daily = d.get("daily") or {}
    code = cur.get("weather_code")
    kind = wx_name(code)[1]
    tl = tips(code, (daily.get("temperature_2m_max") or [None])[0],
              (daily.get("temperature_2m_min") or [None])[0],
              (daily.get("precipitation_probability_max") or [None])[0])
    day = date.today()
    out = out_file(a.out, f"天气_{safe(label)}.png")
    poster(out, label, day, cur, daily, tl, kind)
    print(f"{label}：{wx_name(code)[0]} {round(cur.get('temperature_2m') or 0)}°，"
          f"体感 {round(cur.get('apparent_temperature') or 0)}°，湿度 {round(cur.get('relative_humidity_2m') or 0)}%，"
          f"风 {round(cur.get('wind_speed_10m') or 0)} km/h")
    for x in tl:
        print(f"· {x}")
    print(f"\n已存：{out}")
    print("要 AI 画的背景：跑 prompt 出提示词，再转 hopkit-imagegen（收费，先报价）。")
    return 0


def cmd_week(a):
    lat, lon, label, _ = geo(a.city)
    d = weather(lat, lon, min(7, a.days))
    daily = d.get("daily") or {}
    days = daily.get("time") or []
    print(f"{label}　未来 {len(days)} 天\n")
    for i, t in enumerate(days):
        code = (daily.get("weather_code") or [None] * len(days))[i]
        nm = wx_name(code)[0]
        lo, hi = daily["temperature_2m_min"][i], daily["temperature_2m_max"][i]
        pr = (daily.get("precipitation_probability_max") or [None] * len(days))[i]
        tag = "今天" if i == 0 else ("明天" if i == 1 else t[5:])
        print(f"  {tag:<6}{nm:<8}{round(lo)}° ~ {round(hi)}°　降水 {pr if pr is not None else '--'}%")
    print("\n要海报：now；要背景提示词：prompt。")
    return 0


def cmd_prompt(a):
    lat, lon, label, _ = geo(a.city)
    d = weather(lat, lon, 2)
    cur = d.get("current") or {}
    nm, kind = wx_name(cur.get("weather_code"))
    month = date.today().month
    season = {12: "冬天", 1: "冬天", 2: "冬天", 3: "春天", 4: "春天", 5: "春天",
              6: "夏天", 7: "夏天", 8: "夏天", 9: "秋天", 10: "秋天", 11: "秋天"}[month]
    mood = {"sun": "晴朗、明亮、干净的天空", "cloud": "多云、柔和的光", "rain": "下雨、湿润的街道",
            "snow": "下雪、安静的白色", "storm": "雷雨、压低的云", "fog": "薄雾、远景朦胧"}[kind]
    p = (f"{label}的城市风景，{season}，{mood}，远处是这个城市的地标轮廓，"
         f"竖构图 3:4，上方留出写字的空白，色调柔和自然，照片质感，不要文字和水印")
    print(p)
    if a.out:
        path = out_file(a.out, f"背景提示词_{safe(label)}.md")
        path.write_text(f"# 天气画报背景提示词：{label}\n\n{p}\n\n天气：{nm}，{round(cur.get('temperature_2m') or 0)}°\n", encoding="utf-8")
        print(f"\n已存：{path}")
    print("\n拿去 hopkit-imagegen 生成（收费，先报价），再用画报覆盖文字。")
    return 0


def cmd_make(a):
    code = a.code
    if a.weather:
        for k, (nm, kind) in CODES.items():
            if nm == a.weather:
                code = k
                break
        else:
            raise hk.UserError("--weather 写：晴、多云、阴、小雨、中雨、大雨、小雪、中雪、大雪、阵雨、雷阵雨、雾")
    if code is None:
        raise hk.UserError("给 --weather（如 晴）或者 --code（天气代码）")
    try:
        day = datetime.strptime(a.date, "%Y-%m-%d").date() if a.date else date.today()
    except ValueError:
        raise hk.UserError("--date 写 2026-12-03 这样的日期") from None
    cur = {"temperature_2m": a.temp, "apparent_temperature": a.feel if a.feel is not None else a.temp,
           "relative_humidity_2m": a.hum, "wind_speed_10m": a.wind, "weather_code": code}
    daily = {"temperature_2m_min": [a.tmin if a.tmin is not None else a.temp - 3],
             "temperature_2m_max": [a.tmax if a.tmax is not None else a.temp + 3],
             "weather_code": [code, code],
             "precipitation_probability_max": [a.rain, a.rain]}
    tl = tips(code, daily["temperature_2m_max"][0], daily["temperature_2m_min"][0], a.rain)
    out = out_file(a.out, f"天气_{safe(a.city)}.png")
    poster(out, a.city, day, cur, daily, tl, wx_name(code)[1])
    print(f"{a.city}：{wx_name(code)[0]} {round(a.temp)}°，湿度 {a.hum}%，风 {a.wind} km/h")
    for x in tl:
        print(f"· {x}")
    print(f"\n已存：{out}")
    return 0


SAMPLE = {"city": "示例城市", "temp": 23, "feel": 22, "hum": 56, "wind": 12, "rain": 10,
          "code": 1, "tmin": 15, "tmax": 26, "ncode": 61, "ntmin": 14, "ntmax": 21}


def cmd_sample(a):
    cur = {"temperature_2m": SAMPLE["temp"], "apparent_temperature": SAMPLE["feel"],
           "relative_humidity_2m": SAMPLE["hum"], "wind_speed_10m": SAMPLE["wind"], "weather_code": SAMPLE["code"]}
    daily = {"temperature_2m_min": [SAMPLE["tmin"], SAMPLE["ntmin"]],
             "temperature_2m_max": [SAMPLE["tmax"], SAMPLE["ntmax"]],
             "weather_code": [SAMPLE["code"], SAMPLE["ncode"]],
             "precipitation_probability_max": [SAMPLE["rain"], 70]}
    out = out_file(a.out, "天气_示例.png")
    poster(out, SAMPLE["city"], date.today(), cur, daily, tips(SAMPLE["code"], 26, 15, 10), "sun")
    print(f"已存：{out}（示例数据，不联网）")
    return 0


def doctor():
    from PIL import Image
    print(f"Python {sys.version.split()[0]}，Pillow {getattr(Image, '__version__', '?')}")
    try:
        geo("北京")
        print("Open-Meteo：连得上（免费公开接口，不用注册、不用 Key）")
    except hk.UserError as e:
        print(f"Open-Meteo：连不上——{e}")
    print("这个技能只把城市名发给天气接口，不上传别的东西。")
    print("AI 背景要调模型（hopkit-imagegen，收费，先报价）。\n结论：联网就能用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="wp.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("now", help="查当前天气并出海报")
    c.add_argument("city")
    c.add_argument("--out")
    c = s.add_parser("week", help="未来几天")
    c.add_argument("city")
    c.add_argument("--days", type=int, default=7)
    c = s.add_parser("prompt", help="出 AI 背景提示词")
    c.add_argument("city")
    c.add_argument("--out")
    c = s.add_parser("make", help="手填天气，直接出海报（不联网）")
    c.add_argument("--city", default="我的城市")
    c.add_argument("--temp", type=float, required=True, help="气温，如 5")
    c.add_argument("--weather", help="晴、多云、阴、小雨、中雨、大雨、小雪、中雪、大雪、阵雨、雷阵雨、雾")
    c.add_argument("--code", type=int, help="天气代码（知道的话直接给）")
    c.add_argument("--feel", type=float, help="体感温度")
    c.add_argument("--hum", type=float, default=50, help="湿度 %")
    c.add_argument("--wind", type=float, default=10, help="风速 km/h")
    c.add_argument("--rain", type=float, default=0, help="降水概率 %")
    c.add_argument("--tmin", type=float, help="最低温")
    c.add_argument("--tmax", type=float, help="最高温")
    c.add_argument("--date", help="日期 2026-12-03，不写用本机今天")
    c.add_argument("--out")
    c = s.add_parser("sample", help="出一张示例海报（不联网）")
    c.add_argument("--out")
    return hk.run(p, {"now": cmd_now, "week": cmd_week, "prompt": cmd_prompt,
                      "make": cmd_make, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
