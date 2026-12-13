"""旅行规划：行程检查、酒店对比、行程 HTML / PDF（带点位地图）、用高德补坐标。

  check 行程.json                写「行程检查.md」（和「酒店对比.md」）；退出码 0 没问题，2 有要改或要确认的
  render 行程.json [--no-pdf]    写「行程.html」，有 Chrome / Edge 时再打印「行程.pdf」
  geo 行程.json                  用高德地点搜索补坐标（Key 放环境变量 AMAP_KEY 或 ~/.zhiyan/amap_key.txt；不打印 Key）

行程.json 的写法见 SKILL.md。花费：项目的 cost 是每人；酒店 price 是每间每晚；大交通 transport 的 per_person 说明是否按人算。
"""
from __future__ import annotations

import argparse
import datetime as _dt
import html
import itertools
import json
import math
import os
import re
import shutil
import subprocess
import sys
import urllib.parse
import urllib.request
from pathlib import Path

HERE = Path(__file__).resolve().parent
PACE = {"relaxed": (420, 3, "轻松"), "normal": (540, 4, "正常"), "packed": (660, 6, "紧凑")}
WEEK = "一二三四五六日"
STALE_DAYS = 30
COLORS = ["#d9480f", "#1971c2", "#2b8a3e", "#9c36b5", "#e67700", "#0b7285", "#c2255c"]


class UserError(Exception):
    pass


def today() -> _dt.date:
    return _dt.date.today()


def load(p: Path) -> dict:
    try:
        return json.loads(p.read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as e:
        raise UserError(f"行程.json 写法不对（第 {e.lineno} 行）：{e.msg}")


def pdate(s) -> _dt.date | None:
    m = re.search(r"(\d{4})\s*[-./年]\s*(\d{1,2})\s*[-./月]\s*(\d{1,2})", str(s or ""))
    if not m:
        return None
    try:
        return _dt.date(int(m[1]), int(m[2]), int(m[3]))
    except ValueError:
        return None


def hm(s) -> int | None:
    m = re.match(r"^\s*(\d{1,2})[:：](\d{2})\s*$", str(s or ""))
    return int(m[1]) * 60 + int(m[2]) if m else None


def fmt_hm(m: int) -> str:
    return f"{m // 60:02d}:{m % 60:02d}"


def num(v, default=0.0) -> float:
    try:
        return float(v) if v not in (None, "") else default
    except (TypeError, ValueError):
        return default


def km(a, b) -> float:
    lat1, lng1, lat2, lng2 = map(math.radians, (a[0], a[1], b[0], b[1]))
    h = math.sin((lat2 - lat1) / 2) ** 2 + math.cos(lat1) * math.cos(lat2) * math.sin((lng2 - lng1) / 2) ** 2
    return 6371.0 * 2 * math.asin(math.sqrt(h))


def coord(x) -> tuple[float, float] | None:
    try:
        lat, lng = float(x.get("lat")), float(x.get("lng"))
    except (TypeError, ValueError, AttributeError):
        return None
    if not (3 < lat < 54 and 73 < lng < 136):
        return None
    return lat, lng


def is_move(it) -> bool:
    return str(it.get("type") or "") == "交通"


def cost_unknown(it) -> bool:
    return (str(it.get("type") or "") in ("景点", "活动", "体验", "演出", "餐饮")
            and it.get("cost") in (None, ""))


def path_len(pts) -> float:
    return sum(km(pts[i], pts[i + 1]) for i in range(len(pts) - 1))


# ================================================================ 检查

def _open_range(s):
    m = re.search(r"(\d{1,2}[:：]\d{2})\s*[-—~至到]\s*(\d{1,2}[:：]\d{2})", str(s or ""))
    return (hm(m[1]), hm(m[2])) if m else None


def schedule(day: dict) -> list[dict]:
    """按顺序算每一项的开始、结束时间。写了 time 的以 time 为准。"""
    t = hm(day.get("start")) or 9 * 60
    out = []
    for it in day.get("items") or []:
        fixed = hm(it.get("time"))
        if fixed is not None:
            t = fixed
        dur = int(num(it.get("minutes") if is_move(it) else it.get("stay_min"), 0))
        out.append({"it": it, "start": t, "end": t + dur, "dur": dur, "fixed": fixed is not None})
        t += dur
    return out


def hotel_by_name(plan: dict, name) -> dict | None:
    for h in plan.get("hotels") or []:
        if name and str(h.get("name") or "").strip() == str(name).strip():
            return h
    return None


def audit(plan: dict, now: _dt.date | None = None) -> dict:
    now = now or today()
    issues, notes = [], []
    days = plan.get("days") or []
    people = max(1, int(num(plan.get("people"), 1)))
    pace_key = plan.get("pace") or ("relaxed" if set(plan.get("with") or []) & {"老人", "小孩", "孕妇", "宝宝"} else "normal")
    limit, max_spots, pace_name = PACE.get(pace_key, PACE["normal"])
    if not 1 <= len(days) <= 10:
        issues.append(f"一共 {len(days)} 天；本技能按国内 3～7 天自由行设计，天数太多建议分段做")
    elif not 3 <= len(days) <= 7:
        notes.append(f"一共 {len(days)} 天，不在常见的 3～7 天范围，照常检查")
    start = pdate(plan.get("start")) or (pdate(days[0].get("date")) if days else None)
    if start and start < now:
        issues.append(f"出发日期 {start.isoformat()} 已经过了，核对一下")
    per_day, volatile, routes = [], [], []
    cost_items, unknown, priced = 0.0, [], []
    for di, day in enumerate(days):
        d = pdate(day.get("date")) or (start + _dt.timedelta(days=di) if start else None)
        if start and pdate(day.get("date")) and d != start + _dt.timedelta(days=di):
            issues.append(f"第 {di + 1} 天的日期 {d.isoformat()} 和出发日期对不上（应为 {(start + _dt.timedelta(days=di)).isoformat()}）")
        sch = schedule(day)
        label = f"第 {di + 1} 天" + (f"（{d.month}/{d.day} 周{WEEK[d.weekday()]}）" if d else "")
        busy = sum(s["dur"] for s in sch)
        spots = [s for s in sch if str(s["it"].get("type") or "") in ("景点", "活动", "体验", "演出")]
        dc = sum(num(s["it"].get("cost")) for s in sch)
        cost_items += dc * people
        unknown += [f"{label}「{s['it'].get('name') or '（没写名字）'}」" for s in sch if cost_unknown(s["it"])]
        priced += [(num(s["it"].get("cost")) * people, s["it"].get("name") or "（没写名字）") for s in sch if num(s["it"].get("cost")) > 0]
        if busy > limit:
            issues.append(f"{label}：游玩加路上约 {busy / 60:.1f} 小时，超过「{pace_name}」节奏的 {limit // 60} 小时，建议删一两个点或挪到别的天")
        if len(spots) > max_spots:
            issues.append(f"{label}：安排了 {len(spots)} 个景点 / 活动，「{pace_name}」节奏一天 {max_spots} 个左右比较从容")
        for a, b in zip(sch, sch[1:]):
            if b["fixed"] and b["start"] < a["end"]:
                issues.append(f"{label}：「{a['it'].get('name')}」到 {fmt_hm(a['end'])} 才结束，赶不上 {fmt_hm(b['start'])} 的「{b['it'].get('name')}」")
        if sch and sch[-1]["end"] > 22 * 60:
            issues.append(f"{label}：排到 {fmt_hm(sch[-1]['end'])} 才结束，太晚了")
        meal = any(str(s["it"].get("type") or "") == "餐饮" for s in sch)
        if sch and sch[0]["start"] < 12 * 60 < sch[-1]["end"] and not meal:
            notes.append(f"{label}：中午没安排吃饭的地方，可以在路线附近找一家")
        for s in sch:
            it = s["it"]
            nm = it.get("name") or "（没写名字）"
            rng = _open_range(it.get("open"))
            if rng and not is_move(it):
                if s["start"] < rng[0]:
                    issues.append(f"{label}：「{nm}」{fmt_hm(rng[0])} 才开门，安排在 {fmt_hm(s['start'])} 到")
                elif s["end"] > rng[1]:
                    issues.append(f"{label}：「{nm}」{fmt_hm(rng[1])} 关门，按安排要待到 {fmt_hm(s['end'])}")
            closed = str(it.get("closed") or "")
            if d and closed and re.search(f"周{WEEK[d.weekday()]}|星期{WEEK[d.weekday()]}", closed):
                issues.append(f"{label}：「{nm}」{closed}，这天正好是周{WEEK[d.weekday()]}")
            if (num(it.get("cost")) > 0 or it.get("open") or it.get("closed") or it.get("reserve")) and not is_move(it):
                volatile.append((label, nm, it))
        # 路线
        hotel_prev = hotel_by_name(plan, days[di - 1].get("hotel")) if di > 0 else None
        hotel_now = hotel_by_name(plan, day.get("hotel"))
        base = coord(hotel_prev) if hotel_prev else None
        pts = [(s["it"].get("name"), coord(s["it"])) for s in sch if not is_move(s["it"])]
        located = [(n, c) for n, c in pts if c]
        if pts and len(located) < len(pts):
            notes.append(f"{label}：{len(pts) - len(located)} 个地点没有坐标，路线只按有坐标的算")
        for i in range(len(sch) - 1):
            a, b = sch[i]["it"], sch[i + 1]["it"]
            ca, cb = coord(a), coord(b)
            if ca and cb and not is_move(a) and not is_move(b) and km(ca, cb) > 8:
                issues.append(f"{label}：「{a.get('name')}」到「{b.get('name')}」直线约 {km(ca, cb):.0f} 公里，中间没安排交通，补上怎么去、要多久")
        route = {"label": label, "pts": located, "base": base, "len": None, "better": None}
        seq = ([base] if base else []) + [c for _, c in located]
        if len(seq) >= 2:
            cur = path_len(seq)
            route["len"] = cur
            if 3 <= len(located) <= 8 and not any(s["fixed"] for s in sch[1:]):
                head, rest = seq[:1], list(range(1, len(seq)))
                best, best_len = None, cur
                for perm in itertools.permutations(rest):
                    ln = path_len(head + [seq[i] for i in perm])
                    if ln < best_len - 1e-9:
                        best, best_len = perm, ln
                if best and best_len < cur * 0.75 and cur - best_len > 3:
                    off = 1 if base else 0
                    names = [located[i - off][0] for i in best]
                    if not base:
                        names = [located[0][0]] + names
                    route["better"] = (best_len, names)
                    issues.append(f"{label}：路线有点绕（直线合计约 {cur:.0f} 公里），换成「{' → '.join(map(str, names))}」约 {best_len:.0f} 公里"
                                  "；有预约时间的别挪")
        routes.append(route)
        per_day.append({"label": label, "date": d, "busy": busy, "cost": dc, "sch": sch, "hotel": hotel_now})
    # 来源和查询日期
    no_src, stale = [], []
    for label, nm, it in volatile:
        ck = pdate(it.get("checked"))
        if not it.get("source") or not ck:
            no_src.append(f"{label}「{nm}」")
        elif (now - ck).days > STALE_DAYS:
            stale.append(f"{label}「{nm}」（{ck.isoformat()} 查的）")
    if no_src:
        issues.append("门票、开放时间、预约这些会变的信息没写来源或查询日期：" + "、".join(no_src[:12]) + ("等" if len(no_src) > 12 else ""))
    if unknown:
        notes.append(f"{len(unknown)} 项没写花费，预算合计没算它们：" + "、".join(unknown[:12]) + ("等" if len(unknown) > 12 else "")
                     + "；免费的写 \"cost\": 0，要花钱的查到后补上")
    if stale:
        notes.append(f"查询日期超过 {STALE_DAYS} 天的，出发前再查一次：" + "、".join(stale[:12]))
    for h in plan.get("hotels") or []:
        if num(h.get("price")) > 0 and (not h.get("source") or not pdate(h.get("checked"))):
            issues.append(f"酒店「{h.get('name')}」的价格没写来源或查询日期")
    # 预算
    rooms = max(1, int(num((plan.get("hotel_needs") or {}).get("rooms"), math.ceil(people / 2))))
    nights: dict[str, int] = {}
    for day in days[:-1] if len(days) > 1 else days:
        if day.get("hotel"):
            nights[str(day["hotel"]).strip()] = nights.get(str(day["hotel"]).strip(), 0) + 1
    n_nights = max(0, len(days) - 1)
    hotel_cost, hotel_note = 0.0, ""
    for name, n in nights.items():
        h = hotel_by_name(plan, name)
        if h:
            hotel_cost += num(h.get("price")) * n * rooms
        else:
            issues.append(f"住的「{name}」不在 hotels 里，没法算房费")
    unbooked = n_nights - sum(nights.values())
    cap = num((plan.get("hotel_needs") or {}).get("max_price"))
    if unbooked > 0 and cap:
        hotel_cost += cap * unbooked * rooms
        hotel_note = f"有 {unbooked} 晚还没定酒店，按每晚上限 {cap:g} 元估"
    elif unbooked > 0:
        hotel_note = f"有 {unbooked} 晚还没定酒店，房费没算进去"
    trans = 0.0
    for t in plan.get("transport") or []:
        trans += num(t.get("cost")) * (people if t.get("per_person", True) else 1)
        if num(t.get("cost")) > 0 and (not t.get("source") or not pdate(t.get("checked"))):
            issues.append(f"大交通「{t.get('name')}」的价格没写来源或查询日期")
    total = cost_items + hotel_cost + trans
    budget = num(plan.get("budget_total"))
    over = budget and total > budget
    if over:
        parts = sorted([(hotel_cost, "住宿"), (cost_items, "门票、吃饭等"), (trans, "大交通")], reverse=True)
        where = "、".join(f"{n} {v:,.0f} 元" for v, n in parts if v > 0)
        top = "、".join(f"「{n}」{v:,.0f} 元" for v, n in sorted(priced, key=lambda x: -x[0])[:3])
        issues.append(f"预计 {total:,.0f} 元，超出预算 {budget:,.0f} 元 {total - budget:,.0f} 元。钱主要花在：{where}"
                      + (f"（单项最贵的是{top}）" if top else "")
                      + "。先和用户确认：加预算、删项目，还是换便宜的酒店；确认前不改行程")
    hotels = compare_hotels(plan, routes, rooms, max(1, n_nights))
    return {"issues": issues, "notes": notes, "days": per_day, "routes": routes, "people": people, "rooms": rooms,
            "cost": {"items": cost_items, "hotel": hotel_cost, "hotel_note": hotel_note, "transport": trans, "total": total,
                     "budget": budget, "unknown": unknown}, "hotels": hotels, "pace": pace_name, "limit": limit}


def compare_hotels(plan, routes, rooms, nights) -> list[dict]:
    needs = plan.get("hotel_needs") or {}
    cap = num(needs.get("max_price"))
    must = [str(x) for x in needs.get("must") or []]
    anchors = [(a.get("name"), coord(a)) for a in needs.get("near") or [] if isinstance(a, dict) and coord(a)]
    centers = [(r["label"], (sum(c[0] for _, c in r["pts"]) / len(r["pts"]), sum(c[1] for _, c in r["pts"]) / len(r["pts"])))
               for r in routes if r["pts"]]
    out = []
    for h in plan.get("hotels") or []:
        c = coord(h)
        text = " ".join(str(x) for x in [h.get("notes", ""), *(h.get("tags") or [])])
        row = {"h": h, "price": num(h.get("price")), "total": num(h.get("price")) * rooms * nights,
               "over": bool(cap and num(h.get("price")) > cap),
               "must": [(m, m in text) for m in must],
               "near": [(n, km(c, a)) for n, a in anchors] if c else [],
               "avg": (sum(km(c, x) for _, x in centers) / len(centers)) if c and centers else None}
        out.append(row)
    return out


def write_check(plan: dict, res: dict, out_dir: Path) -> list[Path]:
    md = [f"# 行程检查：{plan.get('title') or '未命名行程'}", "",
          f"{res['people']} 人，{len(res['days'])} 天，节奏「{res['pace']}」（一天游玩加路上不超过 {res['limit'] // 60} 小时）。检查日期：{today().isoformat()}。", ""]
    if res["issues"]:
        md += [f"## 要改或要确认的（{len(res['issues'])} 处）", ""] + [f"- {x}" for x in res["issues"]] + [""]
    else:
        md += ["## 没发现要改的地方", ""]
    if res["notes"]:
        md += ["## 提醒", ""] + [f"- {x}" for x in res["notes"]] + [""]
    md += ["## 每天", "", "| 天 | 游玩加路上 | 每人花费 | 直线路程 |", "|---|---|---|---|"]
    for d, r in zip(res["days"], res["routes"]):
        md.append(f"| {d['label']} | {d['busy'] / 60:.1f} 小时 | {d['cost']:,.0f} 元 | {'' if r['len'] is None else '约 %.0f 公里' % r['len']} |")
    c = res["cost"]
    md += ["", "直线路程只是地图上的直线距离，实际路程更长，只用来看路线顺不顺。", "",
           "## 预算", "", "| 项 | 金额 |", "|---|---|",
           f"| 门票、吃饭、市内交通（{res['people']} 人） | {c['items']:,.0f} 元 |",
           f"| 住宿（{res['rooms']} 间） | {c['hotel']:,.0f} 元 |",
           f"| 往返大交通 | {c['transport']:,.0f} 元 |",
           f"| **合计** | **{c['total']:,.0f} 元** |"]
    if c["budget"]:
        md.append(f"| 预算 | {c['budget']:,.0f} 元 |")
    if c["hotel_note"]:
        md += ["", c["hotel_note"] + "。"]
    if c["unknown"]:
        md += ["", f"另有 {len(c['unknown'])} 项没写花费（花费待查），合计里没算。"]
    md += ["", "价格按行程里写的、查询当天的数字算，出发前以平台和官方渠道为准。", ""]
    out_dir.mkdir(parents=True, exist_ok=True)
    p = out_dir / "行程检查.md"
    p.write_text("\n".join(md), encoding="utf-8")
    files = [p]
    if res["hotels"]:
        files.append(write_hotels(plan, res, out_dir))
    return files


def write_hotels(plan, res, out_dir) -> Path:
    needs = plan.get("hotel_needs") or {}
    nights = max(1, len(res["days"]) - 1)
    md = ["# 酒店对比", "", f"{res['rooms']} 间 × {nights} 晚。价格是查询当天平台上的价格，会变；下单请在平台上自己操作。", ""]
    cond = []
    if needs.get("max_price"):
        cond.append(f"每晚不超过 {num(needs['max_price']):g} 元")
    if needs.get("near"):
        cond.append("靠近 " + "、".join(str(a.get("name") if isinstance(a, dict) else a) for a in needs["near"]))
    if needs.get("must"):
        cond.append("要有 " + "、".join(map(str, needs["must"])))
    if cond:
        md += ["**在平台上可以这样筛**：" + "；".join(cond) + "。", ""]
    anchors = [a.get("name") for a in needs.get("near") or [] if isinstance(a, dict) and coord(a)]
    head = ["酒店", "位置", "每晚", f"{nights} 晚合计"] + [f"到{a}" for a in anchors] + ["离每天景点平均"] + \
           [str(m) for m in needs.get("must") or []] + ["来源 / 查询日期", "链接"]
    md += ["| " + " | ".join(head) + " |", "|" + "---|" * len(head)]
    for r in res["hotels"]:
        h = r["h"]
        cells = [str(h.get("name") or ""), str(h.get("area") or ""),
                 f"{r['price']:g} 元" + ("（超上限）" if r["over"] else ""), f"{r['total']:,.0f} 元"]
        near = dict(r["near"])
        cells += [f"约 {near[a]:.1f} 公里" if a in near else "" for a in anchors]
        cells.append("" if r["avg"] is None else f"约 {r['avg']:.1f} 公里")
        cells += ["有" if ok else "没写" for _, ok in r["must"]]
        cells.append(f"{h.get('source') or '没写'} {h.get('checked') or ''}".strip())
        link = str(h.get("link") or "")
        cells.append(f"[打开]({link})" if link.startswith(("http://", "https://")) else "")
        md.append("| " + " | ".join(c.replace("|", "／") for c in cells) + " |")
    md += ["", "距离都是直线距离。「没写」表示酒店信息里没提到，不代表没有，下单前在平台上问清楚。", ""]
    p = out_dir / "酒店对比.md"
    p.write_text("\n".join(md), encoding="utf-8")
    return p

# ================================================================ HTML / PDF


def dur_text(m: int) -> str:
    if m < 60:
        return f"{m} 分钟"
    return f"{m // 60} 小时" + (f" {m % 60} 分" if m % 60 else "")


def amap_link(it, city="") -> str:
    c = coord(it)
    name = str(it.get("name") or "")
    if c:
        q = urllib.parse.urlencode({"position": f"{c[1]:.6f},{c[0]:.6f}", "name": name, "coordinate": "gaode", "callnative": "1"})
        return "https://uri.amap.com/marker?" + q
    q = urllib.parse.urlencode({"keyword": name, "city": city, "callnative": "1"})
    return "https://uri.amap.com/search?" + q


def svg_map(routes, hotels, w=680, h=360) -> str:
    pts = [c for r in routes for _, c in r["pts"]] + [coord(x) for x in hotels if coord(x)]
    if len(pts) < 2:
        return ""
    lat0 = sum(p[0] for p in pts) / len(pts)
    kx = math.cos(math.radians(lat0))
    xs = [p[1] * kx for p in pts]
    ys = [p[0] for p in pts]
    minx, maxx, miny, maxy = min(xs), max(xs), min(ys), max(ys)
    span = max(maxx - minx, (maxy - miny) * w / h, 1e-4)
    pad = 36
    sc = (w - 2 * pad) / span
    cx, cy = (minx + maxx) / 2, (miny + maxy) / 2

    def xy(c):
        return w / 2 + (c[1] * kx - cx) * sc, h / 2 - (c[0] - cy) * sc

    out = [f'<svg viewBox="0 0 {w} {h}" width="100%" xmlns="http://www.w3.org/2000/svg" class="map">',
           f'<rect width="{w}" height="{h}" fill="#f8f9fa" rx="8"/>']
    for k, r in enumerate(routes):
        col = COLORS[k % len(COLORS)]
        seq = [xy(c) for _, c in r["pts"]]
        if len(seq) > 1:
            out.append(f'<polyline points="{" ".join(f"{x:.1f},{y:.1f}" for x, y in seq)}" fill="none" stroke="{col}" '
                       f'stroke-width="2" stroke-dasharray="5 4" opacity=".7"/>')
        for i, (x, y) in enumerate(seq, 1):
            out.append(f'<circle cx="{x:.1f}" cy="{y:.1f}" r="9" fill="{col}"/>'
                       f'<text x="{x:.1f}" y="{y + 3.5:.1f}" font-size="10" text-anchor="middle" fill="#fff">{k + 1}-{i}</text>')
    for hh in hotels:
        c = coord(hh)
        if c:
            x, y = xy(c)
            out.append(f'<rect x="{x - 8:.1f}" y="{y - 8:.1f}" width="16" height="16" fill="#343a40" rx="3"/>'
                       f'<text x="{x:.1f}" y="{y + 4:.1f}" font-size="11" text-anchor="middle" fill="#fff">住</text>')
    # 比例尺
    kmpx = 1 / (sc / 111.32)
    bar = next((b for b in (0.5, 1, 2, 5, 10, 20, 50, 100) if b / kmpx > 60), 100)
    bl = bar / kmpx
    out.append(f'<line x1="16" y1="{h - 16}" x2="{16 + bl:.1f}" y2="{h - 16}" stroke="#495057" stroke-width="2"/>'
               f'<text x="16" y="{h - 22}" font-size="10" fill="#495057">{bar:g} 公里</text>')
    out.append("</svg>")
    return "".join(out)


def render_html(plan: dict, res: dict) -> str:
    e = html.escape
    city = str(plan.get("city") or "")
    used_hotels = [h for h in plan.get("hotels") or [] if any(str(d.get("hotel") or "").strip() == str(h.get("name") or "").strip()
                                                               for d in plan.get("days") or [])]
    css = """@page{size:A4;margin:14mm 12mm}body{font-family:"PingFang SC","Microsoft YaHei","Noto Sans CJK SC",sans-serif;color:#212529;font-size:12px;line-height:1.55;margin:0;padding:0 2px}
h1{font-size:22px;margin:0 0 4px}h2{font-size:16px;margin:18px 0 6px;border-left:4px solid #d9480f;padding-left:8px}
.sub{color:#495057;margin-bottom:10px}table{border-collapse:collapse;width:100%;table-layout:fixed;margin:6px 0}th,td{border:1px solid #dee2e6;padding:4px 6px;text-align:left;vertical-align:top}
th{background:#f1f3f5}.day{page-break-inside:avoid;margin-bottom:10px}.muted{color:#868e96;font-size:11px}a{color:#1971c2;text-decoration:none}
.warn{background:#fff4e6;border:1px solid #ffd8a8;padding:6px 10px;border-radius:6px}.map{margin:6px 0}"""
    c = res["cost"]
    hd = [f"<h1>{e(str(plan.get('title') or '行程'))}</h1>",
          f"<div class='sub'>{e(city)}　{len(res['days'])} 天　{res['people']} 人　预计 {c['total']:,.0f} 元"
          + (f"（预算 {c['budget']:,.0f} 元）" if c["budget"] else "") + f"　整理日期 {today().isoformat()}</div>"]
    mp = svg_map(res["routes"], used_hotels)
    if mp:
        hd += ["<h2>地图</h2>", mp, "<div class='muted'>示意图，不是真实地图；圆点编号是「第几天-第几站」，方块是住的地方。点下面各站的「地图」链接在高德里看。</div>"]
    body = []
    for k, d in enumerate(res["days"]):
        col = COLORS[k % len(COLORS)]
        rows = []
        stop = 0
        for s in d["sch"]:
            it = s["it"]
            if is_move(it):
                rows.append(f"<tr class='muted'><td>{fmt_hm(s['start'])}</td><td colspan='2'>↓ {e(str(it.get('name') or '交通'))}"
                            f"{('，约 %d 分钟' % s['dur']) if s['dur'] else ''}</td><td>{num(it.get('cost')):g}</td><td></td></tr>")
                continue
            stop += 1
            src = " ".join(x for x in (str(it.get("source") or ""), str(it.get("checked") or "")) if x)
            extra = "；".join(x for x in (str(it.get("open") or ""), str(it.get("closed") or ""), str(it.get("reserve") or ""),
                                          str(it.get("note") or "")) if x)
            rows.append(f"<tr><td>{fmt_hm(s['start'])}</td><td><b style='color:{col}'>{k + 1}-{stop}</b> {e(str(it.get('name') or ''))}"
                        f"<br><a href='{e(amap_link(it, city))}'>地图</a></td><td>{dur_text(s['dur'])}</td>"
                        f"<td>{'待查' if cost_unknown(it) else format(num(it.get('cost')), 'g')}</td><td>{e(extra)}{('<br><span class=muted>来源：' + e(src) + '</span>') if src else ''}</td></tr>")
        hot = d["hotel"]
        tail = f"<div class='muted'>当晚住：{e(str(hot.get('name')))}（{e(str(hot.get('area') or ''))}）</div>" if hot else ""
        body.append(f"<div class='day'><h2 style='border-color:{col}'>{e(d['label'])}</h2>"
                    "<table><tr><th style='width:48px'>时间</th><th style='width:26%'>地点</th><th style='width:84px'>停留</th><th style='width:70px'>每人（元）</th><th>开放时间 / 预约 / 备注</th></tr>"
                    + "".join(rows) + f"</table><div class='muted'>这天游玩加路上约 {d['busy'] / 60:.1f} 小时，每人约 {d['cost']:,.0f} 元</div>{tail}</div>")
    bud = ["<h2>预算</h2><table>",
           f"<tr><td>门票、吃饭、市内交通（{res['people']} 人）</td><td>{c['items']:,.0f} 元</td></tr>",
           f"<tr><td>住宿（{res['rooms']} 间）</td><td>{c['hotel']:,.0f} 元</td></tr>",
           f"<tr><td>往返大交通</td><td>{c['transport']:,.0f} 元</td></tr>",
           f"<tr><th>合计</th><th>{c['total']:,.0f} 元</th></tr></table>"]
    if c["hotel_note"]:
        bud.append(f"<div class='muted'>{e(c['hotel_note'])}</div>")
    if c["unknown"]:
        bud.append(f"<div class='muted'>另有 {len(c['unknown'])} 项花费待查，合计里没算。</div>")
    tips = [str(x) for x in plan.get("tips") or []]
    tail = []
    if tips:
        tail += ["<h2>出发前</h2><ul>"] + [f"<li>{e(t)}</li>" for t in tips] + ["</ul>"]
    if res["issues"]:
        tail += ["<div class='warn'><b>还没处理的问题：</b><ul>"] + [f"<li>{e(x)}</li>" for x in res["issues"]] + ["</ul></div>"]
    tail.append(f"<p class='muted'>{e(str(plan.get('disclaimer') or '票价、开放时间、交通和天气都会变，以出发前官方渠道查到的为准；本技能不代订、不代付。'))}</p>")
    return ("<!doctype html><html lang='zh-CN'><head><meta charset='utf-8'><title>" + e(str(plan.get("title") or "行程")) +
            f"</title><style>{css}</style></head><body>" + "".join(hd + body + bud + tail) + "</body></html>")


def to_pdf(html_path: Path, pdf_path: Path) -> str | None:
    """返回 None 表示成功，否则返回原因。"""
    node = os.environ.get("ZHIYAN_NODE") or shutil.which("node")
    if not node:
        return "找不到 node"
    job = html_path.parent / "_render-job.json"
    job.write_text(json.dumps({"pages": [{"html": str(html_path), "pdf": str(pdf_path), "width": 794, "height": 1123}]},
                              ensure_ascii=False), encoding="utf-8")
    try:
        r = subprocess.run([node, str(HERE / "zy_render.mjs"), "render", str(job)], capture_output=True, text=True,
                           encoding="utf-8", errors="replace", timeout=180)
    except (OSError, subprocess.TimeoutExpired) as ex:
        return str(ex)
    finally:
        job.unlink(missing_ok=True)
    if r.returncode != 0 or not pdf_path.exists():
        return (r.stderr or r.stdout).strip().removeprefix("错误：")[:200] or "生成 PDF 失败"
    return None

# ================================================================ 高德


def amap_key() -> str | None:
    k = os.environ.get("AMAP_KEY", "").strip()
    if k:
        return k
    f = Path.home() / ".zhiyan" / "amap_key.txt"
    if f.exists():
        raw = f.read_bytes()
        # Windows PowerShell 5.1 的 `>` 存成 UTF-16，Set-Content -Encoding UTF8 带 BOM
        text = raw.decode("utf-16") if raw[:2] in (b"\xff\xfe", b"\xfe\xff") else raw.decode("utf-8-sig", errors="ignore")
        return text.strip() or None
    return None


def amap_search(name: str, city: str, key: str, opener=None) -> dict | None:
    q = urllib.parse.urlencode({"keywords": name, "city": city, "citylimit": "true" if city else "false",
                                "offset": 1, "page": 1, "key": key, "output": "JSON"})
    opener = opener or urllib.request.urlopen
    with opener("https://restapi.amap.com/v3/place/text?" + q, timeout=15) as r:
        data = json.loads(r.read().decode("utf-8"))
    if str(data.get("status")) != "1":
        raise UserError("高德返回错误：" + str(data.get("info") or "未知") + "（检查 Key 是否开通了 Web 服务、额度是否用完）")
    pois = data.get("pois") or []
    if not pois:
        return None
    p = pois[0]
    lng, lat = (float(x) for x in str(p.get("location")).split(","))
    return {"lat": lat, "lng": lng, "amap_name": p.get("name"), "amap_address": p.get("address") if isinstance(p.get("address"), str) else ""}


def _similar(a: str, b: str) -> bool:
    a, b = re.sub(r"\W", "", a or ""), re.sub(r"\W", "", b or "")
    return bool(a and b) and (a in b or b in a or len(set(a) & set(b)) >= max(2, math.ceil(min(len(a), len(b)) * 0.8)))


def cmd_geo(p: Path, opener=None) -> int:
    key = amap_key()
    if not key:
        print("没有高德 Key：坐标可以先不补，行程照样能排，只是没有地图和路线检查。\n"
              "想补的话，请你自己在高德开放平台申请 Web 服务 Key，写进 ~/.zhiyan/amap_key.txt（只写 Key 一行），不要发到对话里。")
        return 1
    plan = load(p)
    city = str(plan.get("city") or "")
    todo = [it for d in plan.get("days") or [] for it in d.get("items") or [] if not is_move(it) and not coord(it)]
    todo += [h for h in plan.get("hotels") or [] if not coord(h)]
    todo += [a for a in (plan.get("hotel_needs") or {}).get("near") or [] if isinstance(a, dict) and not coord(a)]
    if not todo:
        print("所有地点都有坐标了。")
        return 0
    backup = p.with_name(p.stem + "_补坐标前.json")
    if not backup.exists():
        shutil.copy2(p, backup)
    stamp = today().isoformat()
    found, miss, check = 0, [], []
    for it in todo:
        nm = str(it.get("name") or "")
        try:
            r = amap_search(nm, city, key, opener)
        except UserError as ex:
            print(ex)
            break
        except OSError as ex:
            print(f"连不上高德：{ex}")
            break
        if not r:
            miss.append(nm)
            continue
        it.update({"lat": round(r["lat"], 6), "lng": round(r["lng"], 6), "geo": f"高德地点搜索 {stamp}：{r['amap_name']}"})
        found += 1
        if not _similar(nm, r["amap_name"]):
            check.append(f"「{nm}」→ 高德找到的是「{r['amap_name']}」{r['amap_address']}")
    p.write_text(json.dumps(plan, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"补上 {found} 个坐标（原文件备份在 {backup.name}）。")
    if miss:
        print("没找到：" + "、".join(miss) + "。换个更完整的名字（加上区名或全称）再试。")
    if check:
        print("名字对不太上，核对一下是不是同一个地方：\n  " + "\n  ".join(check))
    return 2 if miss or check else 0

# ================================================================ 命令行


def main(argv=None) -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass
    ap = argparse.ArgumentParser(prog="trip_tool.py")
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("check").add_argument("file")
    r = sub.add_parser("render")
    r.add_argument("file")
    r.add_argument("--no-pdf", action="store_true")
    sub.add_parser("geo").add_argument("file")
    a = ap.parse_args(argv)
    p = Path(a.file).expanduser()
    if not p.exists():
        print(f"找不到：{p.name}")
        return 1
    try:
        if a.cmd == "geo":
            return cmd_geo(p)
        plan = load(p)
        res = audit(plan)
        if a.cmd == "check":
            files = write_check(plan, res, p.parent)
            print(files[0].read_text(encoding="utf-8"))
            for f in files:
                print(f"已写：{f}")
            if res["issues"]:
                print(f"\n回复用户时，上面「要改或要确认的」{len(res['issues'])} 处每一处都要说到"
                      + ("；超预算的说清超多少、钱主要花在哪，再问用户怎么处理" if res["cost"]["budget"] and res["cost"]["total"] > res["cost"]["budget"] else "")
                      + "。")
            return 2 if res["issues"] else 0
        out = p.parent / "行程.html"
        out.write_text(render_html(plan, res), encoding="utf-8")
        print(f"已写：{out}")
        if res["issues"]:
            print(f"注意：还有 {len(res['issues'])} 处没处理（已写在行程最后），先跑 check 看一下。")
        if not a.no_pdf:
            pdf = p.parent / "行程.pdf"
            why = to_pdf(out, pdf)
            if why:
                print(f"没生成 PDF（{why}）。可以用浏览器打开 行程.html，选「打印 → 存储为 PDF」。")
            else:
                print(f"已写：{pdf}")
        return 0
    except UserError as ex:
        print(ex)
        return 1


if __name__ == "__main__":
    sys.exit(main())
