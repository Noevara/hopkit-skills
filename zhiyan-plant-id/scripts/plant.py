"""养花：常见 110 多种花草的养护卡片（光照、浇水、温度、施肥、换盆、对猫狗孩子的毒性），
按城市气候和摆放位置排一年的养护日历（Excel + 能导入手机日历的 .ics 提醒），核对家里的植物对宠物、孩子安不安全，
按症状（黄叶、烂根、焦边、掉叶、不开花、虫害……）列可能原因和处理办法。本机运行，免费，不联网。"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import difflib
import re
import sys
import uuid
from pathlib import Path

import hk_route as hk
import plant_data as D
import plant_rules as R

FILL = "FCE4D6"
WHO = ("猫", "狗", "孩子")
LEVEL = {0: "没有已知毒性", 1: "轻度（口腔刺痛、呕吐）", 2: "有毒，吃了去医院", 3: "剧毒，少量就可能致命"}
SEASON = ("春", "夏", "秋", "冬")
SPLIT = re.compile(r"[,，、;；\n/]+")


class Plant:
    def __init__(self, row, generic=False):
        (self.name, al, self.cat, self.light, self.water, self.days, self.tmin, fert, self.fweeks, repot, self.ryears,
         self.tox, self.toxin, self.tip) = row
        self.alias = [a for a in al.split("|") if a]
        self.fert = months(fert)
        self.repot = months(repot)
        self.generic = generic


def months(s):
    out = []
    for part in str(s or "").split(","):
        m = re.match(r"^\s*(\d+)\s*(?:-\s*(\d+))?\s*$", part)
        if not m:
            continue
        a, b = int(m[1]), int(m[2] or m[1])
        while True:
            out.append(a)
            if a == b:
                break
            a = a % 12 + 1
    return out


def mtext(ms):
    if not ms:
        return "—"
    got = set(ms)
    ms = sorted(got)
    if len(ms) < 12:
        k = next(i for i, m in enumerate(ms) if (m - 2) % 12 + 1 not in got)
        ms = ms[k:] + ms[:k]
    runs, cur = [], [ms[0]]
    for m in ms[1:]:
        if m == cur[-1] % 12 + 1:
            cur.append(m)
        else:
            runs.append(cur)
            cur = [m]
    runs.append(cur)
    return "、".join(f"{r[0]} 月" if len(r) == 1 else f"{r[0]}~{r[-1]} 月" for r in runs)


PLANTS = [Plant(r) for r in D.PLANTS]


def bare(s):
    return re.sub(r"[（(].*?[)）]", "", s).strip()


def index():
    idx = {}
    for p in PLANTS:
        for rank, key in [(0, p.name), (2, bare(p.name))] + [(1, a) for a in p.alias] + [(2, bare(a)) for a in p.alias]:
            if key:
                idx.setdefault(key.lower(), []).append((rank, p))
    return idx


IDX = index()


def lookup(q):
    """返回 (植物列表, 说明)。列表为空就是没认出来；多于一个就是有歧义。"""
    q = re.sub(r"\s+", "", str(q)).strip()
    if not q:
        return [], ""
    hits = IDX.get(q.lower())
    if hits:
        best = min(r for r, _ in hits)
        ps = []
        for r, p in hits:
            if r == best and p not in ps:
                ps.append(p)
        return ps, ""
    keys = sorted((k for k in IDX if len(k) >= 2 and k in q.lower()), key=len, reverse=True)
    if keys:
        ps = [p for _, p in sorted(IDX[keys[0]], key=lambda x: x[0])]
        return ps[:1], f"「{q}」按「{ps[0].name}」算"
    owners = {id(p): p for k, v in IDX.items() if q.lower() in k for _, p in v}
    if len(owners) == 1:
        p = next(iter(owners.values()))
        return [p], f"「{q}」按「{p.name}」算"
    return [], ""


def suggest(q):
    near = difflib.get_close_matches(q, list(IDX), n=4, cutoff=0.4)
    names = []
    for k in near:
        n = IDX[k][0][1].name
        if n not in names:
            names.append(n)
    return names


def generic(name, cat):
    if cat not in D.GENERIC:
        raise hk.UserError(f"类别写 {'、'.join(D.GENERIC)} 之一（不认识「{cat}」）")
    light, water, days, tmin, fert, fw, repot, ry = D.GENERIC[cat]
    return Plant((name, "", cat, light, water, days, tmin, fert, fw, repot, ry, (None, None, None), "",
                  f"没收录这种植物，按「{cat}」的一般做法排；查到它的具体习性再改"), generic=True)


# ---------------------------------------------------------------- 气候和日程

def zone_of(city):
    s = re.sub(r"[市省区县]|自治区|特别行政区", "", str(city or "").strip())
    if not s:
        return None
    if s in R.ZONES:
        return s
    for z, (_, _, _, cities) in R.ZONES.items():
        if s in cities.split():
            return z
    for w, z in R.ZONE_WORDS.items():
        if w in s or s in w:
            return z
    raise hk.UserError(f"不认识城市「{city}」：写省会或附近的大城市，或者写 东北 / 华北 / 西北 / 长江 / 华南 / 西南 / 云南")


def month_state(p, zone, m, where):
    """某个月的情况：(季节, 几天摸一次土, 放哪, 估计最低温)。"""
    _, lows, heat, _ = R.ZONES[zone]
    low = lows[m - 1]
    hot = low >= 21
    moved = False
    if where in ("阳台", "室外"):
        t = low + (3 if where == "阳台" else 0)
        if p.tmin is not None and t < p.tmin + 2:
            moved = True
    if where == "室内" or moved:
        heated = m in heat
        t = 18 if heated else low + 7
        cold = t < 12
    else:
        heated = False
        cold = t < 8
    if heated:
        sp, w = p.days[0], p.days[3]
        days = sp if w == 0 else round((sp + w) / 2)
        season = "暖气"
    elif cold:
        days, season = p.days[3], "冬"
    elif hot:
        days, season = p.days[1], "夏"
    else:
        days, season = (p.days[0], "春") if m <= 6 else (p.days[2], "秋")
    place = "屋里" if moved else where
    return season, days, place, t


def pot_factor(cm):
    if not cm:
        return 1.0
    return max(0.7, min(1.6, (cm / 15) ** 0.5))


def schedule(item, zone, start):
    """item：dict(plant, where, pot)。返回 12 个月：(年, 月, 季节, 天数, 放哪, 施肥, 换盆, 最低温)。"""
    p, out = item["plant"], []
    y, m = start
    for _ in range(12):
        season, days, place, t = month_state(p, zone, m, item["where"])
        if days:
            days = max(1, round(days * pot_factor(item["pot"])))
        fert = m in p.fert and days > 0 and season != "冬"
        repot = bool(p.repot) and m == p.repot[0]
        out.append((y, m, season, days, place, fert, repot, t))
        y, m = (y + 1, 1) if m == 12 else (y, m + 1)
    return out


def cell_text(s):
    _, _, season, days, place, fert, repot, _ = s
    bits = [("每天摸土" if days == 1 else f"{days} 天摸土") if days else "基本不浇"]
    if fert:
        bits.append("施肥")
    if repot:
        bits.append("换盆")
    if place == "屋里":
        bits.append("搬进屋")
    if season == "暖气":
        bits.append("暖气")
    return "\n".join(bits)


# ---------------------------------------------------------------- 读植物清单

def norm_where(s):
    s = str(s or "").strip()
    if not s:
        return "室内"
    if re.search(r"阳台|窗台外|露台", s):
        return "阳台"
    if re.search(r"室外|院|露天|屋顶|花园|楼顶", s):
        return "室外"
    return "室内"


def num(v):
    m = re.search(r"\d+(?:\.\d+)?", str(v or ""))
    return float(m[0]) if m else None


def read_rows(path):
    f = hk.need_file(path, ".xlsx", ".csv", ".txt")
    if f.suffix.lower() == ".xlsx":
        import openpyxl
        ws = openpyxl.load_workbook(f, data_only=True).active
        rows = [[("" if c is None else str(c).strip()) for c in r] for r in ws.iter_rows(values_only=True)]
    elif f.suffix.lower() == ".csv":
        with open(f, encoding="utf-8-sig", newline="") as fh:
            rows = [[c.strip() for c in r] for r in csv.reader(fh)]
    else:
        rows = [[x] for x in SPLIT.split(hk.read_text(f)) if x.strip()]
    rows = [r for r in rows if any(r)]
    if not rows:
        raise hk.UserError(f"{f.name} 是空的")
    head = rows[0]
    col = {}
    for i, h in enumerate(head):
        for key, words in (("name", ("植物", "名称", "品种", "花名", "名字")), ("where", ("位置", "摆放", "放在", "地方")),
                           ("pot", ("盆径", "盆", "口径")), ("cat", ("类别", "类型", "分类")), ("note", ("备注", "说明"))):
            if key not in col and any(w in h for w in words):
                col[key] = i
    if "name" not in col:
        col, body = {"name": 0}, rows
    else:
        body = rows[1:]
    out = []
    for r in body:
        g = lambda k: (r[col[k]] if k in col and col[k] < len(r) else "")
        if g("name"):
            out.append({"name": g("name"), "where": g("where"), "pot": g("pot"), "cat": g("cat")})
    return out


def read_items(arg, where=None, lenient=False):
    p = Path(str(arg)).expanduser()
    if p.suffix.lower() in (".xlsx", ".csv", ".txt") or p.exists():
        raw = read_rows(p)
    else:
        raw = [{"name": x.strip(), "where": "", "pot": "", "cat": ""} for x in SPLIT.split(str(arg)) if x.strip()]
    if not raw:
        raise hk.UserError("没读到植物：写植物名，多个用逗号隔开，或者给一份清单（sample 出一份照着填）")
    items, issues, unknown = [], [], []
    for r in raw:
        ps, note = lookup(r["name"])
        if note:
            issues.append(("提醒", note, ""))
        if len(ps) > 1:
            issues.append(("提醒", f"「{r['name']}」可能是 {'、'.join(p.name for p in ps)}", f"先按「{ps[0].name}」排，不对就把名字写具体"))
        if ps:
            plant = ps[0]
        elif r["cat"]:
            plant = generic(r["name"], r["cat"].strip())
            issues.append(("提醒", f"「{r['name']}」没收录", f"按「{plant.cat}」的一般做法排"))
        elif lenient:
            plant = generic(r["name"], "观叶")
        else:
            near = suggest(r["name"])
            unknown.append(f"「{r['name']}」" + (f"（是不是 {'、'.join(near)}）" if near else ""))
            continue
        items.append({"plant": plant, "label": r["name"] if r["name"] != plant.name else plant.name,
                      "where": norm_where(where or r["where"]), "pot": num(r["pot"])})
    if unknown:
        raise hk.UserError(f"没认出 {'、'.join(unknown)}：改个常用名，或者在清单加一列「类别」，"
                           "写 观叶 / 多肉 / 开花 / 球根 / 兰花 / 蕨类 / 香草蔬菜 / 木本 / 水生，按一般做法排")
    return items, issues


def show(issues, indent="  "):
    for lv, msg, tip in issues:
        print(f"{indent}{lv} {msg}" + (f"：{tip}" if tip else ""))


def tox_line(p, who=WHO):
    if p.tox[0] is None:
        return "没收录，查不到毒性"
    lv = dict(zip(WHO, p.tox))
    parts = [f"{w}{'没毒' if lv[w] == 0 else ('轻度' if lv[w] == 1 else ('有毒' if lv[w] == 2 else '剧毒'))}" for w in who]
    extra = D.TOXIN.get(p.toxin, "")
    return "、".join(parts) + (f"（{extra}）" if extra and max(lv[w] for w in who) > 0 or p.toxin == "刺" else "")


# ---------------------------------------------------------------- care

def cmd_care(a):
    names = [x for x in SPLIT.split(" ".join(a.names)) if x.strip()]
    zone = zone_of(a.city) if a.city else None
    bad = 0
    for q in names:
        ps, note = lookup(q)
        if not ps and a.like:
            ps = [generic(q, a.like)]
        if not ps:
            near = suggest(q)
            print(f"\n✘ 没收录「{q}」" + (f"，是不是：{'、'.join(near)}" if near else ""))
            print("  可以加 --like 观叶 / 多肉 / 开花 / 球根 / 兰花 / 蕨类 / 香草蔬菜 / 木本 / 水生，按一般做法给")
            bad = 1
            continue
        if len(ps) > 1:
            print(f"\n「{q}」有 {len(ps)} 种可能：{'、'.join(p.name for p in ps)}，下面都列出来，看叶子对照")
        for p in ps:
            card(p, zone, a.where, note)
    return bad


def card(p, zone, where, note=""):
    print(f"\n【{p.name}】" + (f"（又叫 {'、'.join(bare(x) for x in p.alias[:5])}）" if p.alias else "") + f"  {p.cat}")
    if note:
        print(f"  {note}")
    print(f"  光照：{p.light}，{R.LIGHT[p.light]}")
    d = "、".join(f"{s}{'不浇' if x == 0 else f' {x} 天'}" for s, x in zip(SEASON, p.days))
    print(f"  浇水：{p.water}，{R.WATER[p.water]}")
    print(f"        多久摸一次土（15 cm 盆）：{d}；盆大的间隔长一点，盆小、陶盆短一点")
    print(f"  温度：最低能扛 {p.tmin} °C" + ("，冬天要进屋" if p.tmin is not None and p.tmin >= 0 else "，比较耐寒"))
    print(f"  施肥：{mtext(p.fert)}" + (f"，{p.fweeks} 周一次薄肥（按说明再兑稀一倍）" if p.fert else "，不用特意施肥"))
    print(f"  换盆：{mtext(p.repot)}" + (f"，{p.ryears} 年左右一次，根从盆底钻出来、浇水很快流走就该换" if p.repot else ""))
    print(f"  毒性：{tox_line(p)}")
    print(f"  要点：{p.tip}")
    if zone:
        where = norm_where(where)
        y = dt.date.today().year
        sch = schedule({"plant": p, "where": where, "pot": None}, zone, (y, 1))
        mv = [s[1] for s in sch if s[4] == "屋里"]
        print(f"  {R.ZONES[zone][0]}一带（{zone}）放{where}：" + "，".join(
            f"{s[1]} 月{'不浇' if not s[3] else f' {s[3]} 天'}" for s in sch))
        if mv:
            print(f"        {mtext(mv)}太冷，要搬进屋")


# ---------------------------------------------------------------- plan：一年的养护日历

COLOR = {"冬": "DDEBF7", "暖气": "FFF2CC", "夏": "FCE4D6", "春": "E2EFDA", "秋": "E2EFDA"}


def parse_start(s):
    if not s:
        t = dt.date.today()
        return (t.year, t.month)
    m = re.match(r"^\s*(\d{4})\D+(\d{1,2})", str(s))
    if not m or not 1 <= int(m[2]) <= 12:
        raise hk.UserError(f"--start 写成 2026-12（不认识「{s}」）")
    return int(m[1]), int(m[2])


def write_xlsx(path, items, scheds, zone, city):
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "养护日历"
    first = scheds[0]
    ws.append(["植物", "放哪"] + [f"{y}-{m:02d}" for y, m, *_ in first])
    for it, sch in zip(items, scheds):
        ws.append([it["label"], it["where"]] + [cell_text(s) for s in sch])
        r = ws.max_row
        for j, s in enumerate(sch):
            c = ws.cell(r, 3 + j)
            c.fill = PatternFill("solid", fgColor="D9D9D9" if not s[3] else COLOR[s[2]])
            c.alignment = Alignment(wrap_text=True, vertical="top")
            if s[4] == "屋里":
                c.font = Font(bold=True, color="7030A0")
    ws.append([])
    ws.append(["颜色", "绿：春秋生长期；红：夏天，浇得勤；蓝：冬天，少浇；黄：开暖气的屋里，盆土干得快；灰：休眠，基本不浇；紫字：太冷要搬进屋"])
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 8
    for j in range(12):
        ws.column_dimensions[openpyxl.utils.get_column_letter(3 + j)].width = 11
    ws.freeze_panes = "C2"
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0

    w2 = wb.create_sheet("每月要做")
    w2.append(["月份", "植物", "要做的事"])
    for j, (y, m, *_) in enumerate(first):
        for it, sch in zip(items, scheds):
            s = sch[j]
            prev = sch[j - 1] if j else month_state(it["plant"], zone, (m - 2) % 12 + 1, it["where"])
            todo = []
            if s[4] == "屋里" and prev[2 if j == 0 else 4] != "屋里":
                low = R.ZONES[zone][1][m - 1] + (3 if it["where"] == "阳台" else 0)
                todo.append(f"夜里最低约 {low} °C，低于它能扛的 {it['plant'].tmin + 2} °C，搬进屋，放亮处")
            if j and s[4] != "屋里" and sch[j - 1][4] == "屋里":
                todo.append("回暖了，搬回原处（先放半阴处适应一周）")
            if not s[3] and (j == 0 or sch[j - 1][3]):
                todo.append("进入休眠，基本不浇水")
            if s[5]:
                todo.append(f"施肥，{it['plant'].fweeks} 周一次薄肥")
            if s[6]:
                todo.append(f"看要不要换盆（{it['plant'].ryears} 年左右一次）")
            if todo:
                w2.append([f"{y}-{m:02d}", it["label"], "；".join(todo)])
    w2.column_dimensions["A"].width = 10
    w2.column_dimensions["B"].width = 14
    w2.column_dimensions["C"].width = 60

    w3 = wb.create_sheet("植物卡片")
    w3.append(["植物", "类别", "光照", "浇水", "春夏秋冬几天摸一次土", "最低温 °C", "施肥", "换盆", "猫", "狗", "孩子", "要点"])
    for it in items:
        p = it["plant"]
        tox = ["没收录" if x is None else ("没毒" if x == 0 else ("轻度" if x == 1 else ("有毒" if x == 2 else "剧毒"))) for x in p.tox]
        w3.append([it["label"], p.cat, p.light, p.water, " / ".join("不浇" if d == 0 else str(d) for d in p.days), p.tmin,
                   mtext(p.fert) + (f"，{p.fweeks} 周一次" if p.fert else ""), mtext(p.repot), *tox,
                   p.tip + ("；" + D.TOXIN[p.toxin] if p.toxin and p.toxin != "刺" else "")])
        for k, x in enumerate(p.tox):
            if x and x >= 2:
                w3.cell(w3.max_row, 9 + k).fill = PatternFill("solid", fgColor="FF9999")
    for col, wd in zip("ABCDEFGHIJKL", (14, 8, 8, 10, 18, 9, 22, 12, 7, 7, 7, 70)):
        w3.column_dimensions[col].width = wd

    w4 = wb.create_sheet("说明")
    for row in [("城市", f"{city}（按{R.ZONES[zone][0]}一带的{zone}气候估）"),
                ("摸土", "到了日子先摸土，按各植物的浇水方式决定浇不浇，不是到日子就浇"),
                ("盆大小", "按 15 cm 盆估；清单里写了盆径的已经按盆大小调过"),
                ("屋里", "有暖气的月份按室温 18 °C 估；没暖气的按室外最低温 +7 °C 估"),
                ("阳台", "按比室外暖 3 °C 估；封闭阳台更暖、开放阳台和室外差不多"),
                ("提醒", "同目录的 .ics 导入手机日历，到日子提醒摸土、施肥、搬进屋")]:
        w4.append(row)
    w4.column_dimensions["A"].width = 10
    w4.column_dimensions["B"].width = 80
    for w in (ws, w2, w3):
        for c in w[1]:
            c.fill = PatternFill("solid", fgColor=FILL)
            c.font = Font(bold=True)
    wb.save(path)


def fold(line):
    out, cur = [], b""
    for ch in line:
        b = ch.encode("utf-8")
        if len(cur) + len(b) > (75 if not out else 74):
            out.append(cur)
            cur = b""
        cur += b
    out.append(cur)
    return b"\r\n ".join(out) + b"\r\n"


def esc(s):
    return str(s).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,").replace("\n", "\\n")


def month_last(y, m):
    return (dt.date(y + (m == 12), m % 12 + 1, 1) - dt.timedelta(days=1))


def ics_events(items, scheds, merge, begin):
    """返回事件：(日期, 标题, 说明, RRULE 或 None)。"""
    ev = []
    if merge:
        due = {}
        for it, sch in zip(items, scheds):
            nxt = None
            for y, m, season, days, place, *_ in sch:
                d0, d1 = max(dt.date(y, m, 1), begin), month_last(y, m)
                if not days:
                    nxt = None
                    continue
                if nxt is None or nxt < d0:
                    nxt = d0
                while nxt <= d1:
                    due.setdefault(nxt, []).append(it["label"])
                    nxt += dt.timedelta(days=days)
        for d in sorted(due):
            ev.append((d, "摸土：" + "、".join(due[d]), "表土干了再浇，按各自的浇水方式；托盘积水倒掉", None))
    else:
        for it, sch in zip(items, scheds):
            p, seg = it["plant"], []
            for s in sch:
                if seg and seg[-1][3] == s[3]:
                    seg[-1] = seg[-1][:3] + (s[3], s[0], s[1])
                else:
                    seg.append((max(dt.date(s[0], s[1], 1), begin), None, None, s[3], s[0], s[1]))
            for d0, _, _, days, y, m in seg:
                until = month_last(y, m)
                if days:
                    ev.append((d0, f"摸土：{it['label']}（{'每天' if days == 1 else f'{days} 天一次'}）", f"{p.water}：{R.WATER[p.water]}",
                               f"FREQ=DAILY;INTERVAL={days};UNTIL={until:%Y%m%d}T235959"))
                else:
                    ev.append((d0, f"{it['label']}进入休眠，基本不浇水", p.tip, None))
    for it, sch in zip(items, scheds):
        p = it["plant"]
        runs = []
        for j, s in enumerate(sch):
            if s[5]:
                if runs and runs[-1][1] == j - 1:
                    runs[-1][1] = j
                else:
                    runs.append([j, j])
        for j0, j1 in runs:
            d = max(dt.date(sch[j0][0], sch[j0][1], 1), begin)
            ev.append((d, f"施肥：{it['label']}", f"{p.fweeks} 周一次薄肥，按说明再兑稀一倍；盆土微湿时施",
                       f"FREQ=WEEKLY;INTERVAL={p.fweeks};UNTIL={month_last(sch[j1][0], sch[j1][1]):%Y%m%d}T235959"))
        for j, (y, m, season, days, place, fert, repot, t) in enumerate(sch):
            d = max(dt.date(y, m, 1), begin)
            if repot:
                ev.append((d, f"看看{it['label']}要不要换盆", f"根从盆底钻出来、浇水很快流走就换；{p.ryears} 年左右一次", None))
            if place == "屋里" and (j == 0 or sch[j - 1][4] != "屋里"):
                ev.append((d - dt.timedelta(days=7) if d - dt.timedelta(days=7) >= begin else d,
                           f"{it['label']}该搬进屋了", f"能扛的最低温 {p.tmin} °C，夜里快到了；放屋里亮处", None))
            if j and place != "屋里" and sch[j - 1][4] == "屋里":
                ev.append((d, f"{it['label']}可以搬回{it['where']}", "先放半阴处适应一周再晒", None))
    return ev


def write_ics(path, events):
    now = dt.datetime.now(dt.timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//plant-care//CN", "CALSCALE:GREGORIAN", "METHOD:PUBLISH",
             "X-WR-CALNAME:养花提醒"]
    for d, what, note, rule in events:
        lines += ["BEGIN:VEVENT", f"UID:{uuid.uuid4()}", f"DTSTAMP:{now}", f"DTSTART:{d:%Y%m%d}T090000",
                  f"DTEND:{d:%Y%m%d}T091500", f"SUMMARY:{esc(what)}", f"DESCRIPTION:{esc(note)}"]
        if rule:
            lines.append(f"RRULE:{rule}")
        lines += ["BEGIN:VALARM", "ACTION:DISPLAY", f"DESCRIPTION:{esc(what)}", "TRIGGER:PT0M", "END:VALARM", "END:VEVENT"]
    lines.append("END:VCALENDAR")
    path.write_bytes(b"".join(fold(x) for x in lines))


def cmd_plan(a):
    zone = zone_of(a.city)
    items, issues = read_items(a.plants, a.where)
    start = parse_start(a.start)
    today = dt.date.today()
    begin = max(dt.date(*start, 1), today) if start == (today.year, today.month) else dt.date(*start, 1)
    scheds = [schedule(it, zone, start) for it in items]
    src = Path(str(a.plants)).expanduser()
    out = (Path(a.out).expanduser() if a.out else (src.parent if src.exists() else Path.cwd())).resolve()
    out.mkdir(parents=True, exist_ok=True)
    x = hk.new_path(out / "养花日历.xlsx")
    write_xlsx(x, items, scheds, zone, a.city)
    ev = ics_events(items, scheds, a.merge, begin)
    g = hk.new_path(out / "养花提醒.ics")
    write_ics(g, ev)
    print(f"{a.city}（{zone}，按{R.ZONES[zone][0]}的气温估），{len(items)} 盆，从 {start[0]}-{start[1]:02d} 起排 12 个月")
    show(issues)
    for it, sch in zip(items, scheds):
        p = it["plant"]
        mv = [s[1] for s in sch if s[4] == "屋里"]
        line = "，".join(f"{s[1]}月{s[3] or '停'}" for s in sch)
        print(f"\n  {it['label']}（放{it['where']}，{p.water}）每几天摸一次土：{line}")
        if mv:
            print(f"    {mtext(mv)}太冷（最低能扛 {p.tmin} °C），搬进屋")
        if p.tox[0] is not None and max(p.tox) >= 2:
            print(f"    毒性：{tox_line(p)}")
    print(f"\n日历：{x}")
    print(f"提醒：{g}（{len(ev)} 条{'，每天一条合并' if a.merge else '，每盆一组重复提醒'}；导入手机日历，到日子先摸土再决定浇不浇）")
    return 0


# ---------------------------------------------------------------- pets：对猫狗孩子安不安全

def parse_who(s):
    if not s:
        return WHO
    out = []
    for w in SPLIT.split(s.replace(" ", ",")):
        w = w.strip()
        if not w:
            continue
        k = "猫" if "猫" in w else ("狗" if "狗" in w or "犬" in w else ("孩子" if re.search(r"孩|娃|宝宝|小朋友|儿童|婴", w) else None))
        if not k:
            raise hk.UserError(f"--who 写 猫、狗、孩子（不认识「{w}」）")
        if k not in out:
            out.append(k)
    return tuple(out)


def cmd_pets(a):
    who = parse_who(a.who)
    items, issues = read_items(a.plants, lenient=True)
    show(issues)
    bad, rows = 0, []
    for it in items:
        p = it["plant"]
        if p.tox[0] is None:
            rows.append(("提醒", it["label"], "没收录，查不到毒性", "先放到够不着的地方，查清楚再说"))
            continue
        lv = dict(zip(WHO, p.tox))
        worst = max(lv[w] for w in who)
        hit = "；".join("、".join(w for w in who if lv[w] == k) + {1: "轻度", 2: "有毒", 3: "剧毒"}[k]
                       for k in (3, 2, 1) if any(lv[w] == k for w in who))
        what = D.TOXIN.get(p.toxin, "")
        if worst >= 2:
            bad = 1
            tip = "别养在家里" if worst == 3 else "放到它们够不着的地方，或者换一盆"
            rows.append(("✘", it["label"], hit + (f"：{what}" if what else ""), tip))
        elif worst == 1:
            rows.append(("提醒", it["label"], hit + (f"：{what}" if what else ""), "放高处，咬了一般漱口、观察就行，严重了去医院"))
        else:
            rows.append(("✔", it["label"], "对" + "、".join(who) + "没有已知毒性" + (f"；{what}" if what else ""), ""))
    print(f"按 {'、'.join(who)} 核对 {len(items)} 种：")
    for lv, name, msg, tip in sorted(rows, key=lambda r: {"✘": 0, "提醒": 1, "✔": 2}[r[0]]):
        print(f"  {lv} {name}：{msg}" + (f"。{tip}" if tip else ""))
    if bad:
        print("\n误食了：带上植物（或拍照）马上去医院，别自己催吐；猫碰了百合不管多少都要去")
    return bad


# ---------------------------------------------------------------- sick：按症状找原因

def cmd_sick(a):
    text = " ".join(a.text)
    plant = None
    if a.plant:
        ps, _ = lookup(a.plant)
        plant = ps[0] if ps else None
        if not plant:
            print(f"提醒 没收录「{a.plant}」，按一般情况列")
    hits = [s for s in R.SYMPTOMS if any(k in text for k in s[0])]
    if not hits:
        print("没对上症状，能认的有：" + " / ".join(s[1] for s in R.SYMPTOMS))
        print("换个说法再试，比如：叶子发黄、叶尖焦、烂根、掉叶、发蔫、徒长、不开花、白粉、黑斑、蚜虫、红蜘蛛、介壳虫、小飞虫")
        return 0
    for _, title, causes in hits:
        if plant:
            pref = "干" if plant.water in ("干透浇透", "宁干勿湿") else ("湿" if plant.water == "保持微湿" else "")
            causes = sorted(causes, key=lambda c: 0 if pref and c[3] == pref else 1)
        print(f"\n【{title}】" + (f"（{plant.name}，{plant.water}）" if plant else "") + " 可能原因，按常见程度：")
        for i, (why, see, do, _) in enumerate(causes, 1):
            print(f"  {i}. {why}\n     怎么看：{see}\n     怎么办：{do}")
    if plant:
        print(f"\n{plant.name}的要点：{plant.tip}")
        print(f"浇水：{R.WATER[plant.water]}")
    print(f"\n{R.SYMPTOM_TIP}")
    return 0


# ---------------------------------------------------------------- sample、doctor

def cmd_sample(a):
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    out = Path(a.out).expanduser() if a.out else Path.cwd()
    out.mkdir(parents=True, exist_ok=True)
    f = hk.new_path(out / "示例-植物清单.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "植物清单"
    ws.append(["植物", "位置", "盆径 (cm)", "类别（没收录的才填）", "备注"])
    for r in [("绿萝", "室内", 15, "", "客厅书架"), ("龟背竹", "室内", 25, "", ""), ("发财树", "室内", 30, "", ""),
              ("多肉", "阳台", 10, "", "一盆拼盘"), ("月季", "阳台", 25, "", ""), ("茉莉", "阳台", 20, "", ""),
              ("百合", "室内", 18, "", "朋友送的"), ("薄荷", "阳台", 15, "", ""), ("金边虎皮兰", "室内", 18, "", ""),
              ("鸟巢蕨", "室内", 15, "", "卫生间")]:
        ws.append(list(r))
    for c in ws[1]:
        c.fill = PatternFill("solid", fgColor=FILL)
        c.font = Font(bold=True)
    for col, w in zip("ABCDE", (14, 8, 10, 20, 14)):
        ws.column_dimensions[col].width = w
    wb.save(f)
    print(f"示例清单：{f}")
    print("一行一盆：位置写 室内 / 阳台 / 室外；盆径不知道可以空着；没收录的植物在「类别」填 观叶、多肉、开花……")
    return 0


def doctor():
    import openpyxl
    print(f"Python {sys.version.split()[0]}，openpyxl {openpyxl.__version__}")
    print(f"收录 {len(PLANTS)} 种植物、{len(R.ZONES)} 个气候区、{len(R.SYMPTOMS)} 类症状")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    ap = argparse.ArgumentParser(prog="plant.py", description=__doc__)
    s = ap.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("care", help="查养护卡片")
    c.add_argument("names", nargs="+", help="植物名，多个用逗号隔开")
    c.add_argument("--city", help="城市，给出每个月多久摸一次土、哪几个月要搬进屋")
    c.add_argument("--where", default="室内", help="室内 / 阳台 / 室外")
    c.add_argument("--like", help="没收录时按哪一类算：观叶、多肉、开花……")
    c = s.add_parser("plan", help="排一年的养护日历（Excel + 日历提醒）")
    c.add_argument("plants", help="植物清单（xlsx / csv / txt），或者直接写植物名，逗号隔开")
    c.add_argument("--city", required=True)
    c.add_argument("--where", help="所有植物都放在：室内 / 阳台 / 室外（清单里写了的以清单为准时不要加）")
    c.add_argument("--start", help="从哪个月开始，默认本月：2026-12")
    c.add_argument("--merge", action="store_true", help="每天合并成一条提醒")
    c.add_argument("--out")
    c = s.add_parser("pets", help="核对植物对猫、狗、孩子安不安全")
    c.add_argument("plants")
    c.add_argument("--who", help="猫、狗、孩子，默认全看")
    c = s.add_parser("sick", help="按症状找原因")
    c.add_argument("text", nargs="+", help="症状描述，比如 叶子发黄 叶尖焦")
    c.add_argument("--plant", help="是什么植物")
    c = s.add_parser("sample", help="出示例植物清单")
    c.add_argument("--out")
    return hk.run(ap, {"care": cmd_care, "plan": cmd_plan, "pets": cmd_pets, "sick": cmd_sick, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
