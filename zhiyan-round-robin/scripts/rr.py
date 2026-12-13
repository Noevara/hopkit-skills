"""循环赛赛程编排：读参赛队名单和场地，按圆桌法排单循环/双循环赛程（奇数队每轮补轮空），
分配日期、时段、场地，主客场次尽量均衡；读比分表算积分榜（胜平负、净胜球、相互战绩排序）；
出赛程 Excel、积分榜 Excel 和赛程日历。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import hashlib
import random
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("赛程只按名单和所填的比分算：主客场安排、场地档期、弃权判负以办赛规程和组委会确认为准；"
            "积分榜是管理参考，最终名次以赛会公布为准。")

BYE = "轮空"
DEFAULT_SLOTS = ["09:00", "10:30", "14:00", "15:30"]
DEFAULT_POINTS = (3, 1, 0)
MINUTES = 90

ALIASES = {
    "team": ("队伍", "队名", "参赛队", "参赛队伍", "球队", "队伍名称", "名称", "参赛单位", "单位"),
    "no": ("序号", "编号", "序", "号码"),
    "note": ("备注", "说明", "联系人"),
}
VENUE_ALIASES = {
    "venue": ("场地", "场地名称", "球场", "场馆", "比赛场地", "场地编号"),
    "cap": ("容量", "可容纳", "座位", "备注"),
}
SCORE_ALIASES = {
    "round": ("轮次", "轮", "第几轮", "轮数"),
    "home": ("主队", "主队名称", "主队球队", "主场"),
    "away": ("客队", "客队名称", "客队球队", "客场"),
    "hs": ("主队得分", "主队比分", "主队进球", "主队分数", "主队得分数", "主分"),
    "as": ("客队得分", "客队比分", "客队进球", "客队分数", "客队得分数", "客分"),
}

DATE_RE = re.compile(r"(?P<y4>\d{4})[-/.年](?P<m4>\d{1,2})[-/.月](?P<d4>\d{1,2})日?|(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})")


# ---------- 表头 ----------


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect(headers, aliases, order):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in order:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in aliases[role]:
                found[role] = i
                used.add(i)
                break
    cand = []
    for ri, role in enumerate(order):
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            hit = [a for a in aliases[role] if len(a) > 1 and a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def find_header(rows, aliases, order, must):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect(r, aliases, order)
        sc = len(cols) + sum(3 for m in must if m in cols)
        if sc > best[0]:
            best = (sc, i, cols)
    if best[1] is None or any(m not in best[2] for m in must):
        return None, {}
    return best[1], best[2]


def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        import csv
        import io
        return [("CSV", [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)])]
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密、不是 .xls 改了后缀")
    try:
        if sheet:
            if sheet not in wb.sheetnames:
                raise hk.UserError(f"没有叫「{sheet}」的表；这个文件里有：{'、'.join(wb.sheetnames)}")
            names = [sheet]
        else:
            names = list(wb.sheetnames)
        out = []
        for name in names:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if rows:
                out.append((name, rows[:20000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


# ---------- 取值 ----------


def cell_str(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace(" ", "")
    if re.fullmatch(r"-?\d+(?:\.\d+)?", s):
        return float(s)
    return None


def to_score(v):
    """比分：整数就返回 int，方便显示 2-1 而不是 2.0-1.0"""
    x = to_num(v)
    if x is None:
        return None
    return int(x) if x == int(x) else x


def parse_date(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)):
        x = int(v)
        if 19000101 <= x <= 21001231:
            try:
                return date(x // 10000, x // 100 % 100, x % 100)
            except ValueError:
                return None
        return None
    m = DATE_RE.search(str(v))
    if not m:
        return None
    try:
        if m.group("y4"):
            return date(int(m.group("y4")), int(m.group("m4")), int(m.group("d4")))
        return date(int(m.group("y8")), int(m.group("m8")), int(m.group("d8")))
    except ValueError:
        return None


# ---------- 圆桌法 ----------


def circle_rounds(n):
    """圆桌法：返回 [[(主队下标, 客队下标), …], …]；奇数 n 时 None 表示轮空。
    1 号位固定，其余逆时针转；主场按轮次交替，保证各队主客场次差不超过 1。"""
    if n < 2:
        raise hk.UserError("至少要 2 支队伍才能排赛程")
    idx = list(range(n))
    if n % 2:
        idx.append(None)
    m = len(idx)
    fixed, rot, k = idx[-1], idx[:-1], m - 1
    rounds = []
    for r in range(k):
        pairs = [(rot[r % k], fixed) if r % 2 == 0 else (fixed, rot[r % k])]
        for i in range(1, m // 2):
            x, y = rot[(r + i) % k], rot[(r - i) % k]
            pairs.append((x, y) if i % 2 == 1 else (y, x))
        rounds.append(pairs)
    return rounds


def build_matches(names, double=False):
    """names 是队名列表；返回 [(轮次, 主队, 客队), …]，轮次从 1 开始。"""
    rounds = circle_rounds(len(names))
    out = []
    for r, pairs in enumerate(rounds, 1):
        for h, a in pairs:
            if h is None or a is None:
                continue
            out.append((r, names[h], names[a]))
    if double:
        k = len(rounds)
        for r, pairs in enumerate(rounds, 1):
            for h, a in pairs:
                if h is None or a is None:
                    continue
                out.append((r + k, names[a], names[h]))   # 第二循环主客互换
    return out


def round_byes(names, double=False):
    rounds = circle_rounds(len(names))
    k = len(rounds)
    out = []
    for r, pairs in enumerate(rounds, 1):
        for h, a in pairs:
            if h is None or a is None:
                out.append((r, names[h if a is None else a]))
        if double:
            for h, a in pairs:
                if h is None or a is None:
                    out.append((r + k, names[h if a is None else a]))
    return out


# ---------- 积分榜 ----------


def blank_stat():
    return {"p": 0, "w": 0, "d": 0, "l": 0, "gf": 0, "ga": 0, "gd": 0, "pts": 0}


def stats_of(teams, played, pts=DEFAULT_POINTS):
    st = {t: blank_stat() for t in teams}
    for h, a, hs, as_ in played:
        if h not in st or a not in st:
            continue
        for t, gf, ga in ((h, hs, as_), (a, as_, hs)):
            s = st[t]
            s["p"] += 1
            s["gf"] += gf
            s["ga"] += ga
            s["gd"] = s["gf"] - s["ga"]
            if gf > ga:
                s["w"] += 1
                s["pts"] += pts[0]
            elif gf == ga:
                s["d"] += 1
                s["pts"] += pts[1]
            else:
                s["l"] += 1
                s["pts"] += pts[2]
    return st


TB_NAMES = {"h2h": "相互战绩", "gd": "净胜球", "gf": "进球", "w": "胜场"}
DEFAULT_TB = ("h2h", "gd", "gf")


def parse_tiebreak(text):
    if not text:
        return DEFAULT_TB
    rev = {v: k for k, v in TB_NAMES.items()}
    out = []
    for p in re.split(r"[,，、>→\s]+", text.strip()):
        if not p:
            continue
        k = rev.get(p, p.lower())
        if k not in TB_NAMES:
            raise hk.UserError(f"--tiebreak 里「{p}」认不出：可选 h2h（相互战绩）、gd（净胜球）、gf（进球）、w（胜场）")
        out.append(k)
    return tuple(out)


def order_teams(teams, played, pts=DEFAULT_POINTS, tiebreak=DEFAULT_TB):
    """先按积分；同分的再按 tiebreak 依次比（默认 相互战绩 → 净胜球 → 进球）。
    相互战绩 = 只算同分这几队之间的比赛的积分；比完还相同的继续往下比，全相同按队名。"""
    st = stats_of(teams, played, pts)

    def h2h(grp):
        mini = {t: 0 for t in grp}
        for h, a, hs, as_ in played:
            if h in mini and a in mini:
                if hs > as_:
                    mini[h] += pts[0]
                    mini[a] += pts[2]
                elif hs < as_:
                    mini[a] += pts[0]
                    mini[h] += pts[2]
                else:
                    mini[h] += pts[1]
                    mini[a] += pts[1]
        return mini

    def resolve(grp, keys):
        if len(grp) <= 1:
            return list(grp)
        if not keys:
            return sorted(grp)
        k = keys[0]
        val = h2h(grp) if k == "h2h" else {t: st[t][k] for t in grp}
        out = []
        for v in sorted({val[t] for t in grp}, reverse=True):
            out += resolve([t for t in grp if val[t] == v], keys[1:])
        return out

    out = []
    for v in sorted({st[t]["pts"] for t in teams}, reverse=True):
        out += resolve([t for t in teams if st[t]["pts"] == v], list(tiebreak))
    return out, st


# ---------- 读表 ----------


def read_teams(sheets, sheet=None):
    for name, rows in sheets:
        if sheet and name != sheet:
            continue
        hrow, cols = find_header(rows, ALIASES, ["team", "no", "note"], ["team"])
        if hrow is None:
            continue
        teams, rows_no = [], []
        for i in range(hrow + 1, len(rows)):
            v = rows[i][cols["team"]] if cols["team"] < len(rows[i]) else None
            t = cell_str(v)
            if not t or t.startswith(("合计", "小计", "共", "总计")):
                continue
            teams.append(t)
            rows_no.append(i + 1)
        if teams:
            return name, teams, rows_no
    raise hk.UserError("没认出队伍名单：要有一列队名（表头写 队伍 / 队名 / 参赛队），表头放在前几行，别合并单元格")


def read_venues(sheets, skip=None):
    for name, rows in sheets:
        if name == skip:
            continue
        hrow, cols = find_header(rows, VENUE_ALIASES, ["venue", "cap"], ["venue"])
        if hrow is None:
            continue
        out = []
        for i in range(hrow + 1, len(rows)):
            v = rows[i][cols["venue"]] if cols["venue"] < len(rows[i]) else None
            t = cell_str(v)
            if t and not t.startswith(("合计", "小计", "总计")):
                out.append(t)
        if out:
            return name, out
    return None, []


def read_scores(sheets, skip=()):
    for name, rows in sheets:
        if name in skip:
            continue
        hrow, cols = find_header(rows, SCORE_ALIASES, ["round", "home", "away", "hs", "as"],
                                 ["home", "away", "hs", "as"])
        if hrow is None:
            continue
        res = []
        for i in range(hrow + 1, len(rows)):
            row = rows[i]

            def g(role):
                j = cols.get(role)
                return row[j] if j is not None and j < len(row) else None
            h, a = cell_str(g("home")), cell_str(g("away"))
            hs, as_ = to_score(g("hs")), to_score(g("as"))
            if not h or not a or hs is None or as_ is None:
                continue
            res.append((cell_str(g("round")), h, a, hs, as_, i + 1))
        if res:
            return name, res
    return None, []


# ---------- 打印 ----------


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


def print_table(head, rows):
    widths = [max([dw(h)] + [dw(r[i]) for r in rows]) for i, h in enumerate(head)]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,.]+", str(v)) is not None))
                       for i, v in enumerate(r)))


# ---------- Excel ----------


def _styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="BFBFBF")
    return {"head": PatternFill("solid", fgColor="DCE6F1"), "alt": PatternFill("solid", fgColor="F2F2F2"),
            "bye": PatternFill("solid", fgColor="EDEDED"), "top3": PatternFill("solid", fgColor="E2EFDA"),
            "bold": Font(bold=True), "title": Font(bold=True, size=14),
            "center": Alignment(horizontal="center", vertical="center"), "border": Border(
                left=thin, right=thin, top=thin, bottom=thin)}


def _head(ws, row, head, st):
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = st["bold"]
        c.fill = st["head"]
        c.alignment = st["center"]
        c.border = st["border"]


def write_schedule(out, sched, teams, venues, slots, meta, scores):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "赛程"
    head = ["轮次", "日期", "时段", "场地", "主队", "客队", "主队得分", "客队得分", "结果", "备注"]
    _head(ws, 1, head, st)
    for i, m in enumerate(sched, 2):
        sc = scores.get((m["home"], m["away"]))
        vals = [m["round"], m["date"], m["slot"], m["venue"], m["home"], m["away"],
                None if sc is None else sc[0], None if sc is None else sc[1],
                "" if sc is None else ("主胜" if sc[0] > sc[1] else ("客胜" if sc[0] < sc[1] else "平")), ""]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            c.border = st["border"]
        if i % 2 == 0:
            for j in range(1, len(head) + 1):
                ws.cell(i, j).fill = st["alt"]
    for j, w in enumerate([6, 12, 8, 12, 14, 14, 9, 9, 8, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"
    n = len(sched) + 3
    for k, line in enumerate(meta):
        ws.cell(n + k, 1, line)

    ws2 = wb.create_sheet("对阵矩阵")
    _head(ws2, 1, ["队伍"] + teams, st)
    pair_round = {}
    for m in sched:
        pair_round[frozenset((m["home"], m["away"]))] = pair_round.get(frozenset((m["home"], m["away"])), [])
        pair_round[frozenset((m["home"], m["away"]))].append(m["round"])
    for i, t in enumerate(teams, 2):
        c = ws2.cell(i, 1, t)
        c.font = st["bold"]
        c.border = st["border"]
        for j, u in enumerate(teams, 2):
            if u == t:
                v = "—"
            else:
                rs = pair_round.get(frozenset((t, u)))
                v = "、".join(f"第{r}轮" for r in rs) if rs else ""
            c = ws2.cell(i, j, v)
            c.alignment = st["center"]
            c.border = st["border"]
    ws2.column_dimensions["A"].width = 14
    for j in range(2, len(teams) + 2):
        ws2.column_dimensions[get_column_letter(j)].width = 12
    ws2.freeze_panes = "B2"

    ws3 = wb.create_sheet("按队伍")
    _head(ws3, 1, ["队伍", "轮次", "日期", "时段", "场地", "对手", "主客", "比分"], st)
    r = 2
    for t in teams:
        mine = [m for m in sched if m["home"] == t or m["away"] == t or m.get("bye") == t]
        mine.sort(key=lambda m: (m["round"], m["slot"]))
        for m in mine:
            if m.get("bye") == t:
                vals = [t, m["round"], m["date"], "", "", BYE, "", ""]
            else:
                sc = scores.get((m["home"], m["away"]))
                vals = [t, m["round"], m["date"], m["slot"], m["venue"],
                        m["away"] if m["home"] == t else m["home"],
                        "主" if m["home"] == t else "客",
                        "" if sc is None else (f"{sc[0]:g}-{sc[1]:g}" if m["home"] == t else f"{sc[1]:g}-{sc[0]:g}")]
            for j, v in enumerate(vals, 1):
                c = ws3.cell(r, j, v)
                c.border = st["border"]
                if m.get("bye") == t:
                    c.fill = st["bye"]
            r += 1
    for j, w in enumerate([14, 6, 12, 8, 12, 14, 6, 8], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))


def write_standings(out, teams, played, order, st, pts, meta, matches):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    stl = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "积分榜"
    head = ["名次", "队伍", "场次", "胜", "平", "负", "进球", "失球", "净胜球", "积分", "胜率", "备注"]
    _head(ws, 1, head, stl)
    for i, t in enumerate(order, 2):
        s = st[t]
        rate = f"{s['w'] / s['p'] * 100:.0f}%" if s["p"] else "—"
        vals = [i - 1, t, s["p"], s["w"], s["d"], s["l"], s["gf"], s["ga"], s["gd"], s["pts"], rate, ""]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            c.border = stl["border"]
            if j == 9:
                c.number_format = "+0;-0;0"
            if i - 1 <= 3:
                c.fill = stl["top3"]
    for j, w in enumerate([6, 16, 6, 6, 6, 6, 6, 6, 8, 6, 8, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    n = len(order) + 3
    for k, line in enumerate(meta):
        ws.cell(n + k, 1, line)

    ws2 = wb.create_sheet("赛果")
    _head(ws2, 1, ["轮次", "日期", "场地", "主队", "比分", "客队", "结果"], stl)
    for i, m in enumerate(matches, 2):
        if m.get("sc") is None:
            continue
        hs, as_ = m["sc"]
        res = "主胜" if hs > as_ else ("客胜" if hs < as_ else "平")
        for j, v in enumerate([m["round"], m["date"], m["venue"], m["home"], f"{hs:g}-{as_:g}", m["away"], res], 1):
            c = ws2.cell(i, j, v)
            c.border = stl["border"]
            if j not in (4, 6):
                c.alignment = stl["center"]
    for j, w in enumerate([6, 12, 12, 14, 9, 14, 7], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))


# ---------- 日历 ----------


def ics_esc(s):
    return (str(s).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,")
            .replace("\r\n", "\\n").replace("\n", "\\n"))


def ics_fold(line):
    if len(line.encode("utf-8")) <= 75:
        return line
    out, cur, n = [], "", 0
    for ch in line:
        bl = len(ch.encode("utf-8"))
        if n + bl > 73:
            out.append(cur)
            cur, n = "", 1
        cur += ch
        n += bl
    out.append(cur)
    return "\r\n ".join(out)


def write_ics(out, sched):
    stamp = datetime.now().strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Hopkit//循环赛赛程//CN",
             "CALSCALE:GREGORIAN", "METHOD:PUBLISH", "X-WR-CALNAME:循环赛赛程"]
    for m in sched:
        if not m["home"]:
            continue  # 轮空不进日历
        title = f"第{m['round']}轮 {m['home']} vs {m['away']}"
        d = m["date_d"]
        hh, mm = (int(x) for x in m["slot"].split(":"))
        start = datetime(d.year, d.month, d.day, hh, mm)
        end = start + timedelta(minutes=MINUTES)
        uid = hashlib.md5(f"{m['round']}|{m['home']}|{m['away']}|{m['date']}|{m['slot']}"
                          .encode("utf-8")).hexdigest()[:24] + "@hopkit"
        lines += [
            "BEGIN:VEVENT",
            f"UID:{uid}",
            f"DTSTAMP:{stamp}",
            f"DTSTART:{start.strftime('%Y%m%dT%H%M%S')}",
            f"DTEND:{end.strftime('%Y%m%dT%H%M%S')}",
            "SUMMARY:" + ics_esc(title),
            "LOCATION:" + ics_esc(m["venue"]),
            "DESCRIPTION:" + ics_esc(f"{title}　{m['home']}（主）— {m['away']}（客）　场地：{m['venue']}　时段：{m['slot']}"),
            "TRANSP:TRANSPARENT",
            "BEGIN:VALARM",
            "ACTION:DISPLAY",
            "TRIGGER:-PT2H",
            "DESCRIPTION:" + ics_esc(title + " 2 小时后开始"),
            "END:VALARM",
            "END:VEVENT",
        ]
    lines.append("END:VCALENDAR")
    out.write_bytes(("\r\n".join(ics_fold(x) for x in lines) + "\r\n").encode("utf-8"))


# ---------- 命令 ----------


def parse_slots(text):
    out = []
    for p in re.split(r"[,，、\s]+", text or ""):
        p = p.strip()
        if not p:
            continue
        m = re.fullmatch(r"(\d{1,2})(?::(\d{2}))?", p)
        if not m:
            raise hk.UserError(f"--slots 里「{p}」认不出：写成 09:00,10:30,14:00")
        h, mi = int(m.group(1)), int(m.group(2) or 0)
        if not (0 <= h <= 23 and 0 <= mi <= 59):
            raise hk.UserError(f"--slots 里「{p}」不是合法时间")
        out.append(f"{h:02d}:{mi:02d}")
    if not out:
        raise hk.UserError("--slots 至少要有一个时段，如 09:00,10:30")
    return out


def parse_venues(text):
    out = [x.strip() for x in re.split(r"[,，、;；]", text or "") if x.strip()]
    if not out:
        raise hk.UserError("--venues 写法：--venues 1号场,2号场")
    return out


def parse_points(text):
    if not text:
        return DEFAULT_POINTS
    nums = re.findall(r"-?\d+(?:\.\d+)?", text)
    if len(nums) != 3:
        raise hk.UserError("--points 要写三个数：胜,平,负，如 3,1,0")
    return tuple(float(x) for x in nums)


def base_date(a):
    if getattr(a, "start", None):
        d = parse_date(a.start)
        if d is None:
            raise hk.UserError(f"日期「{a.start}」认不出：写成 2026-03-01")
        return d
    return date.today()


def cmd_schedule(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f, getattr(a, "sheet", None))
    tsheet, teams, _ = read_teams(sheets, getattr(a, "sheet", None))
    if len(teams) < 2:
        raise hk.UserError(f"只读到 {len(teams)} 支队伍，至少要 2 支")
    dup = {t for t in teams if teams.count(t) > 1}
    if dup:
        raise hk.UserError(f"队名重复：{'、'.join(sorted(dup))}；同一个队名只能出现一次")

    vsheet, file_venues = read_venues(sheets, skip=tsheet)
    venues = parse_venues(a.venues) if a.venues else (file_venues or ["主场"])
    slots = parse_slots(a.slots) if a.slots else list(DEFAULT_SLOTS)
    pts = parse_points(a.points)
    tb = parse_tiebreak(a.tiebreak)
    double = a.double
    start = base_date(a)
    interval = a.interval

    sched = build_matches(teams, double)
    cap = len(slots) * len(venues)
    per_round = {}
    for r, h, aw in sched:
        per_round.setdefault(r, []).append((h, aw))
    over = {r: len(v) for r, v in per_round.items() if len(v) > cap}
    if over:
        r = min(over)
        raise hk.UserError(
            f"第 {r} 轮有 {over[r]} 场，但 {len(slots)} 个时段 × {len(venues)} 个场地只放得下 {cap} 场："
            f"用 --slots 加时段、--venues 加场地，或分到不同的比赛日")

    rows = []
    rmap = {}
    for r, h, aw in sched:
        i = len(rmap.get(r, []))
        rmap.setdefault(r, []).append((h, aw))
        slot = slots[i // len(venues)]
        venue = venues[(i + r) % len(venues)]
        d = start + timedelta(days=(r - 1) * interval)
        rows.append({"round": r, "date": d.isoformat(), "date_d": d, "slot": slot,
                     "venue": venue, "home": h, "away": aw, "bye": ""})
    # 轮空的队也排进「按队伍」表
    for r, t in (round_byes(teams, double) if len(teams) % 2 else []):
        d = start + timedelta(days=(r - 1) * interval)
        if r in rmap:
            rows.append({"round": r, "date": d.isoformat(), "date_d": d, "slot": "", "venue": "",
                         "home": "", "away": "", "bye": t})

    sname, score_rows = read_scores(sheets, skip=(tsheet, vsheet))
    scores, used_rows = {}, []
    pending = {}
    for _, h, aw, hs, as_, rn in score_rows:
        pending.setdefault((h, aw), []).append((hs, as_, rn))
    for m in rows:
        if not m["home"]:
            continue
        key = (m["home"], m["away"])
        rev = (m["away"], m["home"])
        if pending.get(key):
            hs, as_, rn = pending[key].pop(0)
            scores[key] = (hs, as_)
            used_rows.append(rn)
        elif pending.get(rev):
            as_, hs, rn = pending[rev].pop(0)
            scores[key] = (hs, as_)
            used_rows.append(rn)
        m["sc"] = scores.get(key)

    order, st = order_teams(teams, [(m["home"], m["away"], *scores[(m["home"], m["away"])])
                                    for m in rows if m["home"] and (m["home"], m["away"]) in scores], pts, tb)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "赛程.xlsx")
    x2 = hk.new_path(out_dir / "积分榜.xlsx")
    ics = hk.new_path(out_dir / "赛程.ics")
    meta = [f"数据来源：{f.name}（队伍表「{tsheet}」）" + (f"，场地表「{vsheet}」" if vsheet else "，没场地表"),
            f"{len(teams)} 支队，{'双' if double else '单'}循环 {len(rmap)} 轮 {sum(len(v) for v in rmap.values())} 场，"
            f"首轮 {start.isoformat()}，每轮间隔 {interval} 天",
            f"积分：胜 {pts[0]:g} 分、平 {pts[1]:g} 分、负 {pts[2]:g} 分；排序：积分 → "
            + " → ".join(TB_NAMES[k] for k in tb),
            DISCLAIM]
    write_schedule(x1, rows, teams, venues, slots, meta, scores)
    write_standings(x2, teams, None, order, st, pts, meta, rows)
    write_ics(ics, rows)

    print(f"读队：{f.name}（工作表「{tsheet}」）　{len(teams)} 支队：" + "、".join(teams))
    print(f"场地 {'、'.join(venues)}（{len(venues)} 个）　时段 {'、'.join(slots)}　"
          f"{'双' if double else '单'}循环")
    print(f"\n一、赛程（{len(rmap)} 轮，{sum(len(v) for v in rmap.values())} 场"
          + (f"，{len(teams)} 支队每轮有一队轮空" if len(teams) % 2 else "") + "）")
    for r in sorted(rmap):
        d = start + timedelta(days=(r - 1) * interval)
        print(f"  第 {r} 轮　{d.isoformat()}")
        for h, aw in rmap[r]:
            sc = scores.get((h, aw))
            tail = f"　{sc[0]:g}-{sc[1]:g}" if sc else ""
            print(f"     {h}（主）— {aw}（客）{tail}")
        for rr, t in round_byes(teams, double):
            if rr == r:
                print(f"     {t} 轮空")

    if score_rows:
        print(f"\n二、积分榜（按比分表「{sname}」"
              f"里能对上的 {len(used_rows)} 场）")
        rows2 = [[i, t, st[t]["p"], st[t]["w"], st[t]["d"], st[t]["l"], st[t]["gf"], st[t]["ga"],
                  f"{st[t]['gd']:+g}" if st[t]["gd"] else "0", f"{st[t]['pts']:g}"] for i, t in enumerate(order, 1)]
        print_table(["名次", "队伍", "场", "胜", "平", "负", "进", "失", "净", "积分"], rows2)
        if len(used_rows) < sum(len(v) for v in rmap.values()):
            print(f"  还有 {sum(len(v) for v in rmap.values()) - len(used_rows)} 场没填比分，积分榜是暂定的。")
        print("  同分时按：" + " → ".join(TB_NAMES[k] for k in tb))
        un = [(h, aw) for _, h, aw, _, _, rn in score_rows if rn not in used_rows]
        if un:
            print(f"  ⚠ 比分表里有 {len(un)} 行对不上赛程（队名不一致或多出来的场次），没算进积分榜：跑 check 看")
    else:
        print("\n二、积分榜：比分表还没填（或没有比分表），先把比分填进「比分」表再跑 standings 赛程.xlsx")

    print("\n已生成：")
    print(f"  {x1}")
    print("    3 张表：赛程（轮次、日期、时段、场地、主客队、比分）、对阵矩阵（每两队在第几轮碰）、按队伍")
    print(f"  {x2}")
    print("    2 张表：积分榜（胜平负、进失球、净胜、积分、前 3 名标绿）、赛果")
    print(f"  {ics}")
    print(f"    {len(rows) - sum(1 for m in rows if not m['home'])} 条日历：每场一条，比赛前 2 小时提醒")
    print("\n" + DISCLAIM)
    return 0


def cmd_standings(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f, getattr(a, "sheet", None))
    sname, rows, cols = None, [], {}
    for name, rr in sheets:
        hrow, c = find_header(rr, SCORE_ALIASES, ["round", "home", "away", "hs", "as"],
                              ["home", "away", "hs", "as"])
        if hrow is not None:
            sname, rows, cols = name, rr[hrow + 1:], c
            break
    if sname is None:
        raise hk.UserError("没认出赛程表：要有 主队、客队、主队得分、客队得分 四列")
    pts = parse_points(a.points)
    tb = parse_tiebreak(a.tiebreak)
    teams, played, detail = [], [], []
    for i, row in enumerate(rows, 1):

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None
        h, aw = cell_str(g("home")), cell_str(g("away"))
        hs, as_ = to_score(g("hs")), to_score(g("as"))
        if not h or not aw:
            continue
        for t in (h, aw):
            if t not in teams:
                teams.append(t)
        if hs is None or as_ is None:
            continue
        played.append((h, aw, hs, as_))
        detail.append((cell_str(g("round")), h, aw, hs, as_))
    if not teams:
        raise hk.UserError("赛程表里一行比赛也没读到")
    order, st = order_teams(teams, played, pts, tb)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x = hk.new_path(out_dir / "积分榜.xlsx")
    meta = [f"数据来源：{f.name}（工作表「{sname}」），{len(played)} 场有比分",
            f"积分：胜 {pts[0]:g} 分、平 {pts[1]:g} 分、负 {pts[2]:g} 分；排序：积分 → "
            + " → ".join(TB_NAMES[k] for k in tb),
            DISCLAIM]
    write_standings(x, teams, played, order, st, pts, meta, [
        {"round": r, "date": "", "venue": "", "home": h, "away": aw, "sc": (hs, as_)} for r, h, aw, hs, as_ in detail])
    print(f"读表：{f.name}（工作表「{sname}」）　{len(teams)} 支队，{len(played)} 场有比分")
    rows2 = [[i, t, st[t]["p"], st[t]["w"], st[t]["d"], st[t]["l"], st[t]["gf"], st[t]["ga"],
              f"{st[t]['gd']:+g}" if st[t]["gd"] else "0", f"{st[t]['pts']:g}"] for i, t in enumerate(order, 1)]
    print_table(["名次", "队伍", "场", "胜", "平", "负", "进", "失", "净", "积分"], rows2)
    print("同分时按：" + " → ".join(TB_NAMES[k] for k in tb))
    print(f"\n已生成：{x}")
    return 0


def selftest():
    ok, n = True, 0

    def eq(what, got, want):
        nonlocal ok, n
        n += 1
        good = got == want
        print(f"  {'✔' if good else '✘'} {what}：{got}（应为 {want}）")
        ok = ok and good

    print("例 1：4 支队单循环")
    names = ["甲", "乙", "丙", "丁"]
    ms = build_matches(names)
    eq("轮数", len({r for r, _, _ in ms}), 3)
    eq("场数", len(ms), 6)
    pairs = [frozenset((h, a)) for _, h, a in ms]
    eq("每对恰好一次", (len(set(pairs)), len(pairs)), (6, 6))
    per = {}
    for r, h, a in ms:
        per.setdefault(r, []).append((h, a))
    eq("每轮 2 场", [len(v) for v in per.values()], [2, 2, 2])
    eq("每队每轮最多一场", all(len({t for p in v for t in p}) == 2 * len(v) for v in per.values()), True)

    print("例 2：4 支队双循环")
    ms2 = build_matches(names, double=True)
    eq("场数", len(ms2), 12)
    eq("轮数", len({r for r, _, _ in ms2}), 6)
    eq("每对主客各一次", (len(ms2), len({(h, a) for _, h, a in ms2})), (12, 12))
    eq("第二轮主客互换", all((a, h) in {(x, y) for _, x, y in ms2} for _, h, a in ms2[:6]), True)

    print("例 3：5 支队（奇数补轮空）单循环")
    five = ["A", "B", "C", "D", "E"]
    ms5 = build_matches(five)
    eq("轮数", len({r for r, _, _ in ms5}), 5)
    eq("场数（10 场）", len(ms5), 10)
    byes = round_byes(five)
    eq("每轮一队轮空", [len([1 for r, _ in byes if r == k]) for k in range(1, 6)], [1, 1, 1, 1, 1])
    eq("每队轮空一次", sorted(t for _, t in byes), sorted(five))
    p5 = [frozenset((h, a)) for _, h, a in ms5]
    eq("每对恰好一次", (len(set(p5)), len(p5)), (10, 10))
    per5 = {}
    for r, h, a in ms5:
        per5.setdefault(r, []).append((h, a))
    eq("每轮 2 场", [len(v) for v in per5.values()], [2, 2, 2, 2, 2])

    print("例 4：2–12 支队，主客场次差 ≤ 1")
    for k in range(2, 13):
        tn = [f"T{i}" for i in range(k)]
        mk = build_matches(tn)
        home, away = {}, {}
        for _, h, a in mk:
            home[h] = home.get(h, 0) + 1
            away[a] = away.get(a, 0) + 1
        diff = max(abs(home.get(t, 0) - away.get(t, 0)) for t in tn)
        eq(f"{k} 支队主客场次差", diff <= 1, True)

    print("例 5：积分榜，胜 3 平 1 负 0，同分看相互战绩")
    teams = ["甲", "乙", "丙", "丁"]
    played = [("甲", "乙", 1, 0), ("丙", "甲", 1, 0), ("甲", "丁", 1, 0),
              ("乙", "丙", 6, 0), ("乙", "丁", 5, 0), ("丁", "丙", 1, 0)]
    order, st = order_teams(teams, played)
    eq("积分 甲/乙/丙/丁", [st[t]["pts"] for t in teams], [6, 6, 3, 3])
    eq("净胜球 甲/乙/丙/丁", [st[t]["gd"] for t in teams], [1, 10, -6, -5])
    eq("甲乙同 6 分，甲赢过乙 → 甲在前（乙净胜球多也没用）；丙丁同 3 分，丁赢过丙", order, ["甲", "乙", "丁", "丙"])
    order2, _ = order_teams(teams, played, tiebreak=("gd", "gf", "h2h"))
    eq("改成 净胜球 优先 → 乙在前", order2[:2], ["乙", "甲"])
    eq("总积分（6 场没有平局 = 6×3）", sum(st[t]["pts"] for t in teams), 18)

    print("例 5b：三队同分循环相克，相互战绩相同再比净胜球")
    played3 = [("甲", "乙", 1, 0), ("乙", "丙", 3, 0), ("丙", "甲", 2, 0)]
    o3, s3 = order_teams(["甲", "乙", "丙"], played3)
    eq("三队各 3 分，按净胜球 乙(+2) 丙(+1) 甲(-1)", o3, ["乙", "丙", "甲"])

    print("例 6：平局与自定义积分")
    o2, s2 = order_teams(["甲", "乙"], [("甲", "乙", 2, 2)])
    eq("2:2 平局各 1 分", (s2["甲"]["pts"], s2["乙"]["pts"]), (1, 1))
    o4, s4 = order_teams(["甲", "乙", "丙"], [("甲", "乙", 2, 0), ("丙", "乙", 1, 1)], (2, 1, 0))
    eq("胜 2 平 1 负 0：甲 2、丙 1、乙 1", (s4["甲"]["pts"], s4["丙"]["pts"], s4["乙"]["pts"]), (2, 1, 1))
    print(f"\n{n} 项，{'全部通过' if ok else '有不通过的，算法有问题'}。")
    return ok


def cmd_check(a):
    ok = selftest()
    if not a.file:
        print("\n要查自己的名单：check 循环赛.xlsx")
        return 0 if ok else 1
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f, getattr(a, "sheet", None))
    prob = []
    try:
        tsheet, teams, rows_no = read_teams(sheets, getattr(a, "sheet", None))
    except hk.UserError as e:
        print(f"\n✘ {e}")
        return 1
    print(f"\n名单检查：{f.name}（工作表「{tsheet}」）　{len(teams)} 支队")
    if len(teams) < 2:
        prob.append(("✘", f"只有 {len(teams)} 支队", "至少要 2 支队才能排赛程"))
    seen = {}
    for t, rn in zip(teams, rows_no):
        seen.setdefault(t.strip(), []).append(rn)
        if t != t.strip():
            prob.append(("⚠", f"第 {rn} 行「{t}」前后有空格", "删掉空格，不然会和同名队伍算成两队"))
    for t, rs in seen.items():
        if len(rs) > 1:
            prob.append(("✘", f"队名「{t}」在第 {'、'.join(map(str, rs))} 行重复", "一个队名只留一行"))
    vsheet, venues = read_venues(sheets, skip=tsheet)
    print(f"场地表：" + (f"「{vsheet}」{len(venues)} 个：{'、'.join(venues)}" if venues else "没有（默认用「主场」一个场地）"))
    sname, scores = read_scores(sheets, skip=(tsheet, vsheet))
    if sname:
        print(f"比分表：「{sname}」{len(scores)} 行有比分")
        known = set(teams)
        for rnd, h, aw, hs, as_, rn in scores:
            if h not in known:
                prob.append(("⚠", f"第 {rn} 行主队「{h}」不在名单里", "队名要和名单完全一致，包括空格和全半角"))
            if aw not in known:
                prob.append(("⚠", f"第 {rn} 行客队「{aw}」不在名单里", "队名要和名单完全一致"))
            if h == aw:
                prob.append(("✘", f"第 {rn} 行主客队都是「{h}」", "一场比赛不能自己打自己"))
            if hs < 0 or as_ < 0:
                prob.append(("⚠", f"第 {rn} 行比分是负数", "比分不能为负"))
            if hs != int(hs) or as_ != int(as_):
                prob.append(("·", f"第 {rn} 行比分 {hs:g}-{as_:g} 不是整数", "按规程如果允许半分可以不改"))
    else:
        print("比分表：没有（只有排好赛程、填了比分，才算得出积分榜）")
    for lv, head in (("✘", "必须改"), ("⚠", "留意"), ("·", "说明")):
        items = [p for p in prob if p[0] == lv]
        print(f"\n{lv} {head}（{len(items)}）")
        for i, (_, what, fix) in enumerate(items[:40], 1):
            print(f"  {i}. {what}")
            print(f"     怎么改：{fix}")
    nb = sum(1 for p in prob if p[0] == "✘")
    print("\n" + ("先把 ✘ 改掉，再排赛程。" if nb else "✘ 没有；可以跑 schedule 排赛程。"))
    return 0 if ok else 1


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    rnd = random.Random(15)
    if a.out and Path(a.out).suffix.lower() == ".xlsx":
        out = hk.new_path(Path(a.out).expanduser())
    else:
        out = hk.new_path((Path(a.out).expanduser() if a.out else Path.cwd()) / "循环赛.xlsx")
    teams = ["东城飞鹰", "西岭雄狮", "南湖蛟龙", "北港猎豹", "中原铁骑", "江畔猛虎"]
    venues = ["1 号场", "2 号场"]
    ms = build_matches(teams)
    scores = []
    for r, h, aw in ms:
        hs, as_ = rnd.choice([(2, 1), (3, 0), (1, 1), (0, 2), (2, 2), (4, 1), (1, 0), (0, 0)])
        scores.append((r, h, aw, hs, as_))

    def head(ws, cols):
        for j, h in enumerate(cols, 1):
            c = ws.cell(1, j, h)
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="DCE6F1")

    wb = Workbook()
    ws = wb.active
    ws.title = "队伍"
    head(ws, ["序号", "队伍", "联系人"])
    for i, t in enumerate(teams, 2):
        ws.cell(i, 1, i - 1)
        ws.cell(i, 2, t)
        ws.cell(i, 3, "组委会")
    for j, w in enumerate([6, 16, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("场地")
    head(ws2, ["场地", "备注"])
    for i, v in enumerate(venues, 2):
        ws2.cell(i, 1, v)
        ws2.cell(i, 2, "标准场地")
    for j, w in enumerate([14, 14], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("比分")
    head(ws3, ["轮次", "主队", "客队", "主队得分", "客队得分"])
    for i, (r, h, aw, hs, as_) in enumerate(scores, 2):
        for j, v in enumerate([r, h, aw, hs, as_], 1):
            ws3.cell(i, j, v)
    for j, w in enumerate([6, 16, 16, 10, 10], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    print(f"已存：{out}（3 张表：队伍 {len(teams)} 支队、场地 {len(venues)} 个、比分 {len(scores)} 场）")
    print("单循环 5 轮 15 场，全部比分都填好了，可以直接看积分榜；也可以把比分改成自己的。")
    print("可以试：双循环加 --double；改 --start 2026-03-01 定首轮日期；--slots \"09:00,10:30\" 改时段。")
    print(f"\n接着跑：schedule {out.name}　→　改比分　→　standings 赛程.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读队伍名单、能写赛程和积分榜 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("日历 .ics 是手写的，只用标准库，不需要额外装包；本技能不需要 Word。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="rr.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("schedule", help="排赛程：出赛程 Excel、积分榜 Excel 和赛程日历")
    c.add_argument("file")
    c.add_argument("--sheet", help="队伍表在哪张工作表")
    c.add_argument("--double", action="store_true", help="排双循环（主客各一场）")
    c.add_argument("--start", help="首轮日期，如 2026-03-01（默认今天）")
    c.add_argument("--interval", type=int, default=7, help="每轮间隔几天（默认 7）")
    c.add_argument("--slots", help="每天几个时段，如 09:00,10:30,14:00（默认 4 个）")
    c.add_argument("--venues", help="场地，如 1号场,2号场（默认读场地表，没有就用「主场」）")
    c.add_argument("--points", help="积分：胜,平,负（默认 3,1,0）")
    c.add_argument("--tiebreak", help="同分怎么排，如 h2h,gd,gf（默认：相互战绩 → 净胜球 → 进球）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("standings", help="按赛程表里的比分重算积分榜")
    c.add_argument("file")
    c.add_argument("--sheet")
    c.add_argument("--points", help="积分：胜,平,负（默认 3,1,0）")
    c.add_argument("--tiebreak", help="同分怎么排，如 gd,gf,h2h（默认 h2h,gd,gf）")
    c.add_argument("--out-dir")
    c = s.add_parser("check", help="自检排程算法（内置例子）；带上名单时再查队名、比分问题")
    c.add_argument("file", nargs="?")
    c.add_argument("--sheet")
    c = s.add_parser("sample", help="造示例：6 支队、2 个场地、比分填好的「循环赛.xlsx」")
    c.add_argument("--out", help="存到哪个目录或文件")
    return hk.run(p, {"schedule": cmd_schedule, "standings": cmd_standings,
                      "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
