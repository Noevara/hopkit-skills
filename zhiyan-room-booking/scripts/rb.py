"""会议室预约管理：读会议室表（会议室、容量、设备、可预约时段）和预约记录（会议室、日期、起止时间、
申请人、人数、用途、状态），查时间冲突、超容量、超出可约时段、重复申请和起止时间错误，按会议室和日期算
利用率（冲突时段不重复计）、列空档清单，按会议室和 ISO 周汇总利用率；出预约管理 Excel（预约明细、
冲突清单、逐日利用率、空档清单、按周汇总、异常清单）。

全部在本机算，不联网、不调模型、不上传数据。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from datetime import date, datetime, time, timedelta
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("利用率和空档按表里的预约算：取消的、时间写错的、会议室不在表里的，不计入占用；"
            "超出可约时段的只算和可约时段重叠的那一段。会议室临时借出、设备维修、打扫时间表里没写，"
            "实际能不能用还要看行政和物业的通知。")

WEEKDAYS = ("周一", "周二", "周三", "周四", "周五", "周六", "周日")
DEFAULT_OPEN, DEFAULT_CLOSE = 9 * 60, 18 * 60

# ---------- 表头 ----------

ROOM_ALIASES = {
    "room": ("会议室", "会议室名称", "房间", "房间号", "场地", "名称"),
    "cap": ("容量", "人数上限", "可容纳", "容纳人数", "座位数", "座位", "可坐人数"),
    "equip": ("设备", "设施", "配置", "设备设施"),
    "open": ("开放起", "可约起", "开放时间起", "上班时间", "开始", "起"),
    "close": ("开放止", "可约止", "开放时间止", "下班时间", "结束", "止"),
    "span": ("可预约时段", "开放时段", "可约时段", "时段", "时间段"),
    "note": ("备注", "说明"),
}
ROOM_ORDER = ["room", "cap", "equip", "open", "close", "span", "note"]

BOOK_ALIASES = {
    "room": ("会议室", "会议室名称", "房间", "房间号", "场地"),
    "date": ("日期", "预约日期", "使用日期", "会议日期"),
    "start": ("开始", "开始时间", "起始时间", "预约开始", "起", "从"),
    "end": ("结束", "结束时间", "截止时间", "预约结束", "止", "到", "至"),
    "span": ("时段", "时间段", "预约时段", "会议时间", "时间"),
    "who": ("申请人", "预订人", "预约人", "经办人", "联系人", "姓名"),
    "people": ("人数", "参会人数", "参会人员", "到场人数"),
    "use": ("用途", "会议主题", "事由", "内容", "主题"),
    "status": ("状态", "预约状态"),
}
BOOK_ORDER = ["room", "date", "start", "end", "span", "who", "people", "use", "status"]

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)
SPAN_RE = re.compile(r"\s*(?:-|~|～|—|–|至|到)\s*")


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers, aliases, order):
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
            hit = [a for a in aliases[role] if a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def best_header(rows, aliases, order):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = len(cols) + (4 if "room" in cols else 0)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet 之类的参数")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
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


# ---------- 日期、时间、数字 ----------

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
        if 20000 <= x <= 80000:
            return EXCEL_EPOCH + timedelta(days=x)
        return None
    s = str(v).strip()
    m = DATE_RE.search(s)
    if not m:
        return None
    try:
        if m.group("y4"):
            return date(int(m.group("y4")), int(m.group("m4")), int(m.group("d4")))
        if m.group("y8"):
            return date(int(m.group("y8")), int(m.group("m8")), int(m.group("d8")))
    except ValueError:
        return None
    return None


def parse_time(v):
    """返回从 0 点起的分钟数；认不出返回 None"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.hour * 60 + v.minute
    if isinstance(v, time):
        return v.hour * 60 + v.minute
    if isinstance(v, (int, float)):
        x = float(v)
        if 0 <= x < 1:
            return int(round(x * 1440))
        if 1 <= x <= 24:
            return int(round(x * 60))
        return None
    s = str(v).strip().replace("：", ":").replace("．", ".").replace("　", " ").strip()
    if not s:
        return None
    m = re.fullmatch(r"(\d{1,2})\s*[点时時]\s*半", s)
    if m and int(m.group(1)) <= 24:
        return int(m.group(1)) * 60 + 30
    for pat in (r"(\d{1,2})\s*[:：]\s*(\d{1,2})", r"(\d{1,2})\s*[点时時]\s*(\d{1,2})\s*分?",
                r"(\d{1,2})\s*\.\s*(\d{1,2})", r"(\d{1,2})\s*[点时時]", r"(\d{3,4})"):
        m = re.fullmatch(pat, s)
        if not m:
            continue
        h = int(m.group(1))
        mi = int(m.group(2)) if m.lastindex and m.lastindex >= 2 else 0
        if m.lastindex == 1 and len(m.group(1)) in (3, 4):
            h, mi = int(m.group(1)[:-2]), int(m.group(1)[-2:])
        if 0 <= h <= 24 and 0 <= mi < 60:
            return h * 60 + mi
        return None
    return None


def parse_span(v):
    """「09:00-10:30」拆成 (start, end)；拆不开返回 (None, None)"""
    if v is None:
        return None, None
    s = str(v).strip()
    parts = SPAN_RE.split(s)
    if len(parts) != 2:
        return None, None
    return parse_time(parts[0]), parse_time(parts[1])


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "")
    s = s.replace("（", "(").replace("）", ")").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    for unit in ("人", "位", "个"):
        s = s.replace(unit, "")
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)", s)
    if not m:
        return None
    return float(m.group(1))


def fmt_d(d):
    return "" if d is None else d.isoformat()


def fmt_t(m):
    return "" if m is None else f"{m // 60:02d}:{m % 60:02d}"


def hm(m):
    return "" if m is None else f"{m / 60:.1f}"


def p1(x):
    if x is None:
        return None
    return float(Decimal(str(x)).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))


def txt(v):
    return re.sub(r"\s+", " ", str(v if v is not None else "")).strip()


def week_of(d):
    y, w, _ = d.isocalendar()
    return y, w


# ---------- 解析 ----------

def parse_rooms(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        name = txt(g("room"))
        if not name or re.match(r"^(合计|小计|总计)", name):
            continue
        if cols.get("span") is not None or ("open" not in cols and "close" not in cols):
            s, e = parse_span(g("span")) if "span" in cols else (None, None)
        else:
            s = e = None
        op = parse_time(g("open")) if "open" in cols else None
        cl = parse_time(g("close")) if "close" in cols else None
        op = op if op is not None else s
        cl = cl if cl is not None else e
        out.append({"row": i + 1, "name": name, "cap": to_num(g("cap")) if "cap" in cols else None,
                    "equip": txt(g("equip")) if "equip" in cols else "",
                    "open": op if op is not None else DEFAULT_OPEN,
                    "close": cl if cl is not None else DEFAULT_CLOSE,
                    "open_raw": "" if op is not None else "没填，按 09:00",
                    "close_raw": "" if cl is not None else "没填，按 18:00"})
    return out


def parse_books(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        name = txt(g("room"))
        nz = [str(v).strip() for v in row if str(v if v is not None else "").strip()]
        if not nz:
            continue
        if re.match(r"^(合计|小计|总计)", nz[0]):
            continue
        s_raw, e_raw = g("start"), g("end")
        start, end = parse_time(s_raw), parse_time(e_raw)
        span_raw = txt(g("span")) if "span" in cols else ""
        if "span" in cols and (start is None or end is None):
            s2, e2 = parse_span(g("span"))
            start = start if start is not None else s2
            end = end if end is not None else e2
        st_raw, en_raw = txt(s_raw), txt(e_raw)
        if start is not None and not st_raw:
            st_raw = txt(fmt_t(start))
        if end is not None and not en_raw:
            en_raw = txt(fmt_t(end))
        out.append({"row": i + 1, "room": name,
                    "date_raw": txt(g("date")), "date": parse_date(g("date")),
                    "start": start, "end": end,
                    "start_raw": st_raw or span_raw, "end_raw": en_raw or span_raw,
                    "who": txt(g("who")), "people": to_num(g("people")),
                    "use": txt(g("use")), "status": txt(g("status"))})
    return out


def score_sheet(cols, kind):
    s = 2 if "room" in cols else 0
    if kind == "rooms":
        s += 3 if "cap" in cols else 0
        s += 2 if ("open" in cols or "close" in cols or "span" in cols) else 0
    else:
        s += 3 if "date" in cols else 0
        s += 2 if (("start" in cols and "end" in cols) or "span" in cols) else 0
        s += 1 if "who" in cols else 0
    return s


def pick_sheets(sheets, a):
    kinds = {"rooms": (ROOM_ALIASES, ROOM_ORDER, a.rooms_sheet),
             "books": (BOOK_ALIASES, BOOK_ORDER, a.books_sheet)}
    if a.rooms:  # 会议室表单独给了，就不在主文件里找了
        kinds.pop("rooms")
    found, used = {}, set()
    for kind, (aliases, order, want) in kinds.items():
        if want:
            hit = [s for s in sheets if s[0] == want]
            if not hit:
                raise hk.UserError(f"没有叫「{want}」的表；这个文件里有："
                                   + "、".join(s[0] for s in sheets))
            hrow, cols = best_header(hit[0][1], aliases, order)
            if hrow is None:
                raise hk.UserError(f"「{want}」这张表里找不到表头")
            found[kind] = (hit[0][0], hit[0][1], hrow, cols)
            used.add(hit[0][0])
    for kind, words in (("rooms", ("会议室", "房间", "场地")), ("books", ("预约", "预定", "预订"))):
        if kind in found:
            continue
        for name, rows in sheets:
            if name in used:
                continue
            if any(w in name for w in words):
                aliases, order, _ = kinds[kind]
                hrow, cols = best_header(rows, aliases, order)
                if hrow is not None and "room" in cols:
                    found[kind] = (name, rows, hrow, cols)
                    used.add(name)
                    break
    for kind, (aliases, order, _) in kinds.items():
        if kind in found:
            continue
        best = (-1, None, None, None)
        for name, rows in sheets:
            if name in used:
                continue
            hrow, cols = best_header(rows, aliases, order)
            if hrow is None:
                continue
            sc = score_sheet(cols, kind)
            if sc > best[0]:
                best = (sc, name, rows, (hrow, cols))
        if best[1] is not None and best[0] > 0:
            found[kind] = (best[1], best[2], best[3][0], best[3][1])
            used.add(best[1])
    if "books" not in found:
        raise hk.UserError("没找到预约记录表：给的表里要有「会议室」「日期」和开始、结束时间，"
                           "或者用 --books-sheet 指定是哪张表")
    if "rooms" not in found and not a.rooms:
        raise hk.UserError("没找到会议室表：要有「会议室」「容量」和可预约时段，"
                           "或者用 --rooms 指定单独的文件")
    return found


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f)
    p = pick_sheets(sheets, a)
    if a.rooms:
        rf = hk.need_file(a.rooms, ".xlsx", ".xlsm", ".csv")
        rsheets = open_book(rf, a.rooms_sheet)
        rh, rc = best_header(rsheets[0][1], ROOM_ALIASES, ROOM_ORDER)
        if rh is None:
            raise hk.UserError(f"{rf.name} 里找不到会议室表头")
        rooms = parse_rooms(rsheets[0][1], rh, rc)
        rname = f"{rf.name}（{rsheets[0][0]}）"
    else:
        _, rrows, rhrow, rcols = p["rooms"]
        rooms = parse_rooms(rrows, rhrow, rcols)
        rname = f"{f.name}（{p['rooms'][0]}）"
    if not rooms:
        raise hk.UserError("会议室表里没读到数据：确认表头下面有房间")
    books = parse_books(p["books"][1], p["books"][2], p["books"][3])
    if not books:
        raise hk.UserError("预约记录里没读到数据：确认表头下面有记录、会议室那列没空着")
    return {"f": f, "rooms": rooms, "books": books,
            "rcols": p["rooms"][3] if p.get("rooms") else {},
            "bcols": p["books"][3], "rname": rname,
            "bname": f"{f.name}（{p['books'][0]}）"}


# ---------- 计算 ----------

def analyze(rooms, books):
    idx = {}
    for i, r in enumerate(rooms):
        idx.setdefault(r["name"], i)
    for b in books:
        b["idx"] = idx.get(b["room"])
        b["cancel"] = ("取消" in b["status"]) or ("作废" in b["status"])
        b["prob"] = []
        if b["idx"] is None:
            b["prob"].append("会议室不在表里")
        if b["date"] is None:
            b["prob"].append("日期认不出")
        if b["start"] is None or b["end"] is None:
            b["prob"].append("时间认不出")
        elif b["start"] == b["end"]:
            b["prob"].append("起止相同")
        elif b["end"] < b["start"]:
            b["prob"].append("结束早于开始")
        b["valid"] = (b["idx"] is not None and b["date"] is not None
                      and b["start"] is not None and b["end"] is not None
                      and b["start"] < b["end"] and not b["cancel"])
        if not b["cancel"] and b["valid"]:
            r = rooms[b["idx"]]
            if b["start"] < r["open"] or b["end"] > r["close"]:
                b["prob"].append(f"超出可约时段（{fmt_t(r['open'])}–{fmt_t(r['close'])}）")
            if b["people"] is not None and r["cap"] and b["people"] > r["cap"]:
                b["prob"].append(f"超容量（{r['cap']:g} 人）")
        elif b["cancel"]:
            b["prob"].append("已取消，不计")

    # 重复申请：同会议室、同一天、起止完全相同
    seen = {}
    for b in books:
        if b["valid"]:
            seen.setdefault((b["idx"], b["date"], b["start"], b["end"]), []).append(b)
    dups = [v for v in seen.values() if len(v) > 1]
    for grp in dups:
        rows_ = [x["row"] for x in grp]
        for b in grp:
            b["prob"].append("重复申请")
            b["dup_rows"] = rows_
            b["dup_first"] = min(rows_)

    # 时间冲突
    groups = {}
    for b in books:
        if b["valid"]:
            groups.setdefault((b["idx"], b["date"]), []).append(b)
    conflicts = []
    for (ri, d), bs in groups.items():
        bs = sorted(bs, key=lambda x: (x["start"], x["end"]))
        for i in range(len(bs)):
            for j in range(i + 1, len(bs)):
                a1, a2 = bs[i], bs[j]
                if a1["start"] == a2["start"] and a1["end"] == a2["end"]:
                    continue  # 完全相同的记「重复申请」，不再当冲突报一次
                ov = min(a1["end"], a2["end"]) - max(a1["start"], a2["start"])
                if ov > 0:
                    conflicts.append({"idx": ri, "date": d, "a": a1, "b": a2, "overlap": ov,
                                     "start": max(a1["start"], a2["start"]),
                                     "end": min(a1["end"], a2["end"])})
                    a1.setdefault("clash", []).append(a2)
                    a2.setdefault("clash", []).append(a1)
    for b in books:
        if b.get("clash"):
            for o in b["clash"]:
                b["prob"].append(f"与第 {o['row']} 行 {o['who'] or '?'} "
                                 f"{fmt_t(max(b['start'], o['start']))}–{fmt_t(min(b['end'], o['end']))} 冲突")

    # 每天每间的占用（并集，冲突不重复计）和空档
    days = {}
    for b in books:
        if b["valid"]:
            days.setdefault((b["idx"], b["date"]), []).append(b)
    day_stats = []
    for (ri, d), bs in sorted(days.items(), key=lambda x: (x[0][0], x[0][1])):
        r = rooms[ri]
        ivs = []
        for b in bs:
            s, e = max(b["start"], r["open"]), min(b["end"], r["close"])
            b["occupy"] = max(0, e - s)
            if e > s:
                ivs.append((s, e))
        ivs.sort()
        merged = []
        for s, e in ivs:
            if merged and s <= merged[-1][1]:
                merged[-1] = (merged[-1][0], max(merged[-1][1], e))
            else:
                merged.append((s, e))
        occ = sum(e - s for s, e in merged)
        span = max(0, r["close"] - r["open"])
        gaps = []
        cur = r["open"]
        for s, e in merged:
            if s > cur:
                gaps.append((cur, s))
            cur = max(cur, e)
        if cur < r["close"]:
            gaps.append((cur, r["close"]))
        day_stats.append({"idx": ri, "date": d, "span": span, "occ": occ,
                          "util": p1(occ / span * 100) if span else None,
                          "gaps": gaps, "n": len(bs), "merged": merged})
    for b in books:
        b.setdefault("occupy", 0)

    # 按会议室、按 ISO 周汇总：分母是当周有预约的那些天的可约时长
    weeks = {}
    for st in day_stats:
        key = (st["idx"],) + week_of(st["date"])
        w = weeks.setdefault(key, {"idx": st["idx"], "y": key[1], "w": key[2], "n": 0,
                                   "span": 0, "occ": 0, "dates": set()})
        w["n"] += st["n"]
        w["span"] += st["span"]
        w["occ"] += st["occ"]
        w["dates"].add(st["date"])
        w["days"] = len(w["dates"])
    week_stats = []
    for w in weeks.values():
        week_stats.append({"idx": w["idx"], "y": w["y"], "w": w["w"], "n": w["n"],
                           "span": w["span"], "occ": w["occ"], "days": w["days"],
                           "util": p1(w["occ"] / w["span"] * 100) if w["span"] else None})
    week_stats.sort(key=lambda x: (x["idx"], x["y"], x["w"]))
    return {"days": day_stats, "weeks": week_stats, "conflicts": conflicts, "dups": dups,
            "books": books}


def room_issues(rooms):
    out = []
    for r in rooms:
        if r["close"] <= r["open"]:
            out.append(("会议室时段写反", r["name"], "", "",
                        f"{fmt_t(r['open'])}–{fmt_t(r['close'])}", "", "可预约结束要晚于开始，改了重跑"))
        if r["open_raw"] or r["close_raw"]:
            out.append(("会议室没填时段", r["name"], "", "",
                        f"按 {fmt_t(r['open'])}–{fmt_t(r['close'])} 算", "",
                        "在会议室表里补上可预约的起止时间"))
    return out


def issue_rows(rooms, books, R):
    """把预约上的问题摊成异常清单的行"""
    out = []
    for b in books:
        if b["cancel"]:
            continue
        for p in b["prob"]:
            if p.startswith("与第"):
                continue
            kind = ("重复申请" if p == "重复申请" else
                    "超容量" if p.startswith("超容量") else
                    "超出可约时段" if p.startswith("超出可约时段") else
                    "会议室不在表里" if p == "会议室不在表里" else
                    "时间认不出" if p == "时间认不出" else
                    "日期认不出" if p == "日期认不出" else
                    "起止相同" if p == "起止相同" else
                    "结束早于开始" if p == "结束早于开始" else "其他")
            fix = {
                "重复申请": "同一间、同一天、起止完全一样：退掉一条，别占两个名额",
                "超容量": "换个大的会议室，或者分批、改线上",
                "超出可约时段": "改到可约时段内，或者先跟行政申请延长开放",
                "会议室不在表里": "会议室名写成表里有的名字，或者先在会议室表里加这间",
                "时间认不出": "开始、结束写成 09:00、14:30 这样，或者用 Excel 的时间格式",
                "日期认不出": "日期带上年份，写 2026-12-07",
                "起止相同": "开始和结束不能一样：要么填错，要么是占位，删掉或补时长",
                "结束早于开始": "结束时间要晚于开始，跨天另开一条",
            }.get(kind, "按提示改一下重跑")
            if kind == "重复申请":
                if b.get("dup_first") != b["row"]:
                    continue
                p = f"同一间同一天起止完全相同，共 {len(b.get('dup_rows') or [])} 条（第 " \
                    + "、".join(str(x) for x in (b.get("dup_rows") or [])) + " 行）"
            if b["start"] is not None and b["end"] is not None:
                span = f"{fmt_t(b['start'])}–{fmt_t(b['end'])}"
            elif b["start_raw"] == b["end_raw"]:
                span = b["start_raw"]
            else:
                span = f"{b['start_raw']}–{b['end_raw']}"
            if kind == "超容量":
                cap = rooms[b["idx"]]["cap"] if b["idx"] is not None else None
                p = f"预约 {b['people']:g} 人，容量 {cap:g} 人" if cap else f"预约 {b['people']:g} 人"
            out.append((kind, b["room"], fmt_d(b["date"]), span, b["who"] or "", p, fix))
    return out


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,.]+", str(v))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def write_book(out, rooms, books, R, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    grey = PatternFill("solid", fgColor="EDEDED")
    green = PatternFill("solid", fgColor="E2EFDA")
    wb = Workbook()

    def sheet(ws, title, head, rows_, widths, fills=None, note=None):
        ws["A1"] = title
        ws["A1"].font = Font(bold=True, size=13)
        for j, h in enumerate(head, 1):
            c = ws.cell(3, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for i, r in enumerate(rows_):
            for j, v in enumerate(r, 1):
                c = ws.cell(4 + i, j, v)
                c.alignment = Alignment(vertical="top", wrap_text=isinstance(v, str) and len(v) > 16)
                if fills and i < len(fills) and fills[i]:
                    c.fill = fills[i]
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = "A4"
        if note:
            ws.cell(5 + len(rows_), 1, note).font = Font(italic=True, color="808080")

    # 预约明细
    body, fills = [], []
    for b in sorted(books, key=lambda x: (x["idx"] if x["idx"] is not None else 99,
                                          x["date"] or date(1900, 1, 1),
                                          x["start"] if x["start"] is not None else 0, x["row"])):
        r = rooms[b["idx"]] if b["idx"] is not None else None
        dur = (b["end"] - b["start"]) / 60 if (b["start"] is not None and b["end"] is not None) else None
        body.append([b["row"], b["room"], fmt_d(b["date"]),
                     WEEKDAYS[b["date"].weekday()] if b["date"] else "",
                     fmt_t(b["start"]), fmt_t(b["end"]), round(dur, 1) if dur is not None else None,
                     round(b["occupy"] / 60, 1) if b.get("occupy") else 0,
                     b["who"], b["people"], r["cap"] if r else None, b["use"],
                     b["status"] or "正常", "；".join(b["prob"])])
        fl = None
        if b["cancel"]:
            fl = grey
        elif any(p.startswith(("超容量", "起止相同", "结束早于开始", "时间认不出", "日期认不出",
                               "会议室不在表里", "重复申请")) for p in b["prob"]):
            fl = red
        elif b.get("clash") or any(p.startswith("超出可约时段") for p in b["prob"]):
            fl = yellow
        fills.append(fl)
    ws = wb.active
    ws.title = "预约明细"
    sheet(ws, f"预约明细（{len(books)} 条）",
          ["原表行号", "会议室", "日期", "星期", "开始", "结束", "时长h", "计入占用h", "申请人", "人数",
           "容量", "用途", "状态", "冲突/异常"],
          body, [6, 12, 12, 7, 8, 8, 7, 10, 10, 6, 6, 22, 10, 46], fills, note=DISCLAIM)

    # 冲突清单
    body, fills = [], []
    for c in sorted(R["conflicts"], key=lambda x: (x["idx"], x["date"], x["start"])):
        body.append([rooms[c["idx"]]["name"], fmt_d(c["date"]), WEEKDAYS[c["date"].weekday()],
                     f"{fmt_t(c['a']['start'])}–{fmt_t(c['a']['end'])}", c["a"]["who"] or "—",
                     f"{fmt_t(c['b']['start'])}–{fmt_t(c['b']['end'])}", c["b"]["who"] or "—",
                     f"{fmt_t(c['start'])}–{fmt_t(c['end'])}", c["overlap"],
                     "约同一间：改一间或错开时间，定好谁让"])
        fills.append(red)
    sheet(wb.create_sheet("冲突清单"), f"时间冲突（{len(R['conflicts'])} 处）",
          ["会议室", "日期", "星期", "时段A", "申请人A", "时段B", "申请人B", "重叠时段", "重叠分钟", "怎么办"],
          body or [["—", "没有冲突", "", "", "", "", "", "", "", ""]],
          [12, 12, 7, 14, 10, 14, 10, 14, 10, 40], fills or None)

    # 逐日利用率
    body, fills = [], []
    for st in R["days"]:
        r = rooms[st["idx"]]
        body.append([r["name"], fmt_d(st["date"]), WEEKDAYS[st["date"].weekday()],
                     f"{fmt_t(r['open'])}–{fmt_t(r['close'])}", round(st["span"] / 60, 1),
                     round(st["occ"] / 60, 1), st["util"], st["n"], len(st["gaps"]),
                     "；".join(f"{fmt_t(s)}–{fmt_t(e)}" for s, e in st["gaps"])])
        u = st["util"] or 0
        fills.append(green if u >= 80 else (yellow if u >= 50 else None))
    sheet(wb.create_sheet("逐日利用率"), "逐日利用率（已占时长 ÷ 可预约时长，冲突不重复计）",
          ["会议室", "日期", "星期", "可预约时段", "可预约h", "已占h", "利用率%", "预约数", "空档数", "空档"],
          body or [["—", "没有有效预约", "", "", "", "", "", "", "", ""]],
          [12, 12, 7, 14, 10, 9, 9, 8, 8, 52], fills or None)

    # 空档清单
    body = []
    for st in R["days"]:
        r = rooms[st["idx"]]
        for s, e in st["gaps"]:
            body.append([r["name"], fmt_d(st["date"]), WEEKDAYS[st["date"].weekday()],
                         fmt_t(s), fmt_t(e), round((e - s) / 60, 1), r["cap"]])
    sheet(wb.create_sheet("空档清单"), f"空档（{len(body)} 段，可以往外放的时间）",
          ["会议室", "日期", "星期", "空档起", "空档止", "时长h", "容量"],
          body or [["—", "没有空档", "", "", "", "", ""]], [12, 12, 7, 9, 9, 9, 7])

    # 按周汇总
    body = []
    for w in R["weeks"]:
        body.append([rooms[w["idx"]]["name"], f"{w['y']} 年第 {w['w']} 周", w["days"],
                     round(w["span"] / 60, 1), round(w["occ"] / 60, 1), w["util"], w["n"]])
    sheet(wb.create_sheet("按周汇总"), "按会议室、按周汇总（分母是当周有预约的那些天）",
          ["会议室", "周", "有约天数", "可预约h", "已占h", "利用率%", "预约数"],
          body or [["—", "没有预约", "", "", "", "", ""]], [12, 16, 10, 10, 9, 9, 9])

    # 异常清单
    body = []
    for kind, room, d, span, who, what, fix in room_issues(rooms) + issue_rows(rooms, books, R):
        body.append([kind, room, d, span, who, what, fix])
    fills = []
    for row in body:
        fills.append(grey if row[0] == "会议室没填时段" else red)
    sheet(wb.create_sheet("异常清单"), f"异常清单（{len(body)} 条）",
          ["类型", "会议室", "日期", "时段/数值", "申请人", "说明", "怎么改"],
          body or [["—", "没有异常", "", "", "", "", ""]], [16, 12, 12, 20, 10, 34, 44], fills or None)

    wb.save(str(out))


# ---------- 命令 ----------

def cmd_audit(a):
    d = load(a)
    rooms, books = d["rooms"], d["books"]
    R = analyze(rooms, books)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out = hk.new_path(out_dir / "会议室预约管理.xlsx")
    meta = [f"会议室 {d['rname']}：{len(rooms)} 间",
            f"预约 {d['bname']}：{len(books)} 条"]
    write_book(out, rooms, books, R, meta)

    ncancel = sum(1 for b in books if b["cancel"])
    print(f"读到会议室 {len(rooms)} 间（{d['rname']}）、预约 {len(books)} 条（{d['bname']}），"
          f"其中已取消 {ncancel} 条。")

    print(f"\n一、时间冲突（{len(R['conflicts'])} 处）")
    if R["conflicts"]:
        print_table(["会议室", "日期", "时段A", "申请人A", "时段B", "申请人B", "重叠时段", "重叠分钟"],
                    [[rooms[c["idx"]]["name"], fmt_d(c["date"]),
                      f"{fmt_t(c['a']['start'])}–{fmt_t(c['a']['end'])}", c["a"]["who"] or "—",
                      f"{fmt_t(c['b']['start'])}–{fmt_t(c['b']['end'])}", c["b"]["who"] or "—",
                      f"{fmt_t(c['start'])}–{fmt_t(c['end'])}", c["overlap"]]
                     for c in R["conflicts"][:10]])
        if len(R["conflicts"]) > 10:
            print(f"  （共 {len(R['conflicts'])} 处，其余见 Excel「冲突清单」）")
    else:
        print("  没有时间重叠。")

    issues = issue_rows(rooms, books, R)
    over = [x for x in issues if x[0] == "超容量"]
    print(f"\n二、超容量（{len(over)} 条）")
    for x in over:
        print(f"  ✘ {x[1]} {x[2]} {x[3]}：{x[4]}，{x[5]}")
    if not over:
        print("  没有超容量的预约。")

    ri = room_issues(rooms)
    bad = [x for x in issues if x[0] in ("起止相同", "结束早于开始", "时间认不出", "日期认不出",
                                         "会议室不在表里", "超出可约时段")]
    print(f"\n三、时间和时段不对（{len(bad) + len(ri)} 条）")
    for x in ri:
        print(f"  ✘ {x[0]}：{x[1]}（{x[4]}）")
    for x in bad:
        print(f"  ✘ {x[0]}：{x[1]} {x[2]} {x[3]}" + (f"，{x[4]}" if x[4] else ""))
    if not bad:
        print("  起止时间、会议室名和可约时段都没问题。")

    print(f"\n四、重复申请（{len(R['dups'])} 组）")
    for grp in R["dups"]:
        b = grp[0]
        print(f"  ✘ {b['room']} {fmt_d(b['date'])} {fmt_t(b['start'])}–{fmt_t(b['end'])}："
              f"{len(grp)} 条一模一样（第 {'、'.join(str(x['row']) for x in grp)} 行）")
    if not R["dups"]:
        print("  没有重复申请。")

    print("\n五、逐日利用率（已占 ÷ 可约，冲突不重复计）")
    print_table(["会议室", "日期", "可预约h", "已占h", "利用率%", "预约", "空档数"],
                [[rooms[st["idx"]]["name"], fmt_d(st["date"]), round(st["span"] / 60, 1),
                  round(st["occ"] / 60, 1), st["util"], st["n"], len(st["gaps"])]
                 for st in R["days"][:12]])
    if len(R["days"]) > 12:
        print(f"  （共 {len(R['days'])} 个会议室-日，其余见 Excel「逐日利用率」）")

    print("\n六、按周汇总（分母是当周有预约的那些天）")
    print_table(["会议室", "周", "有约天数", "可预约h", "已占h", "利用率%"],
                [[rooms[w["idx"]]["name"], f"{w['y']} 年第 {w['w']} 周", w["days"],
                  round(w["span"] / 60, 1), round(w["occ"] / 60, 1), w["util"]] for w in R["weeks"]])

    gaps = [(rooms[st["idx"]]["name"], st["date"], s, e) for st in R["days"] for s, e in st["gaps"]]
    print(f"\n七、空档（{len(gaps)} 段）")
    for room, d, s, e in gaps[:8]:
        print(f"  · {room} {fmt_d(d)} {fmt_t(s)}–{fmt_t(e)}（{(e - s) / 60:.1f} 小时）")
    if len(gaps) > 8:
        print(f"  （共 {len(gaps)} 段，全部见 Excel「空档清单」）")

    print("\n已生成：")
    print(f"  {out}")
    print("    6 张表：预约明细（冲突和异常标色）、冲突清单、逐日利用率、空档清单、按周汇总、异常清单")
    return 0


def cmd_check(a):
    print("一、内置算例自检（冲突、利用率、空档、异常都要对上）")
    fails, stat = [], {"n": 0}

    def eq(what, got, want):
        stat["n"] += 1
        ok = got == want
        print(f"  {'✔' if ok else '✘'} {what}：{got}" + ("" if ok else f"（应为 {want}）"))
        if not ok:
            fails.append(what)

    def Rm(name, cap, op="09:00", cl="18:00"):
        return {"row": 0, "name": name, "cap": cap, "equip": "", "open": parse_time(op),
                "close": parse_time(cl), "open_raw": "", "close_raw": ""}

    def B(room, d, s, e, who="", people=None, status="", row=0, use=""):
        return {"row": row, "room": room, "date_raw": d, "date": parse_date(d) if isinstance(d, str) else d,
                "start": parse_time(s), "end": parse_time(e), "start_raw": s, "end_raw": e,
                "who": who, "people": people, "use": use, "status": status}

    rooms = [Rm("A", 10), Rm("B", 6), Rm("C", 20, "09:00", "17:30")]
    d1 = date(2026, 12, 7)
    books = [B("A", d1, "09:00", "10:30", "张三", 8, row=2),
             B("A", d1, "10:00", "12:00", "李四", 12, row=3)]
    R = analyze(rooms, books)
    eq("A 当日冲突 1 处", len(R["conflicts"]), 1)
    eq("冲突重叠 10:00–10:30", (fmt_t(R["conflicts"][0]["start"]), fmt_t(R["conflicts"][0]["end"])),
       ("10:00", "10:30"))
    eq("冲突时长 30 分钟", R["conflicts"][0]["overlap"], 30)
    eq("李四 12 人超容量 10 人", any("超容量" in p for p in books[1]["prob"]), True)
    eq("张三 8 人没超容量", any("超容量" in p for p in books[0]["prob"]), False)
    st = R["days"][0]
    eq("A 已占 3 小时（冲突不重复计）", st["occ"], 180)
    eq("A 利用率 33.3%", st["util"], 33.3)
    eq("A 空档 1 段", len(st["gaps"]), 1)
    eq("A 空档 12:00–18:00 共 6 小时",
       (fmt_t(st["gaps"][0][0]), fmt_t(st["gaps"][0][1]), (st["gaps"][0][1] - st["gaps"][0][0]) / 60),
       ("12:00", "18:00", 6.0))

    # 并集：09:00-10:00 + 09:30-11:00 = 2 小时，不重复算
    R2 = analyze(rooms, [B("A", d1, "09:00", "10:00", "甲", 3, row=2),
                         B("A", d1, "09:30", "11:00", "乙", 3, row=3)])
    eq("重叠预约并集 2 小时", R2["days"][0]["occ"], 120)
    eq("并集利用率 22.2%", R2["days"][0]["util"], 22.2)
    eq("并集后空档 11:00–18:00 7 小时",
       (fmt_t(R2["days"][0]["gaps"][0][0]), fmt_t(R2["days"][0]["gaps"][0][1]),
        (R2["days"][0]["gaps"][0][1] - R2["days"][0]["gaps"][0][0]) / 60), ("11:00", "18:00", 7.0))

    # 起止相同、结束早于开始
    R3 = analyze(rooms, [B("B", d1, "09:00", "09:00", "甲", 3, row=2),
                         B("B", d1, "15:00", "14:00", "乙", 3, row=3)])
    eq("起止相同：报出来", any("起止相同" in p for p in R3["books"][0]["prob"]), True)
    eq("结束早于开始：报出来", any("结束早于开始" in p for p in R3["books"][1]["prob"]), True)
    eq("起止错误的预约不计占用", len(R3["days"]), 0)

    # 超出可约时段：08:00-09:00 全在窗口外，16:00-18:00 在 C（17:30 关）只算到 17:30
    R4 = analyze(rooms, [B("A", d1, "08:00", "09:00", "甲", 3, row=2),
                         B("C", d1, "16:00", "18:00", "乙", 5, row=3)])
    eq("08:00 预约报超出可约时段", any("超出可约时段" in p for p in R4["books"][0]["prob"]), True)
    eq("全在窗口外不占时长", R4["books"][0]["occupy"], 0)
    eq("16:00–18:00 只算窗口内的 90 分钟", R4["books"][1]["occupy"], 90)
    cst = [x for x in R4["days"] if rooms[x["idx"]]["name"] == "C"][0]
    eq("C 当日利用率 17.6%", cst["util"], 17.6)
    eq("C 空档只剩 09:00–16:00", (fmt_t(cst["gaps"][0][0]), fmt_t(cst["gaps"][0][1])), ("09:00", "16:00"))

    # 重复申请：同一间同一天起止完全一样
    R5 = analyze(rooms, [B("B", d1, "10:00", "11:00", "甲", 3, row=2),
                         B("B", d1, "10:00", "11:00", "甲", 3, row=3)])
    eq("重复申请 1 组", len(R5["dups"]), 1)
    eq("两条都标重复", [("重复申请" in x["prob"]) for x in R5["books"]], [True, True])
    eq("重复不重复计占用 1 小时", R5["days"][0]["occ"], 60)

    # 满员不算超、取消不占时段、会议室不存在
    R6 = analyze(rooms, [B("B", d1, "10:00", "11:00", "甲", 6, row=2),
                         B("B", d1, "11:00", "12:00", "乙", 3, row=3, status="已取消"),
                         B("D", d1, "10:00", "11:00", "丙", 3, row=4)])
    eq("人数正好等于容量不报超", any("超容量" in p for p in R6["books"][0]["prob"]), False)
    eq("取消的标记已取消", "已取消，不计" in R6["books"][1]["prob"], True)
    eq("取消的不占时段（只剩第一条约 1 小时）", R6["days"][0]["occ"], 60)
    eq("会议室不存在报出来", "会议室不在表里" in R6["books"][2]["prob"], True)
    eq("会议室不在表里的预约不算", len(R6["days"]), 1)

    # 按周汇总：A 周一 3 小时、周二 1 小时 → 240 分钟 ÷（540 × 2）
    R7 = analyze(rooms, [B("A", d1, "09:00", "12:00", "甲", 5, row=2),
                         B("A", date(2026, 12, 8), "09:00", "10:00", "乙", 5, row=3)])
    eq("同一周两天有约", R7["weeks"][0]["days"], 2)
    eq("周可预约 18 小时", R7["weeks"][0]["span"], 1080)
    eq("周已占 4 小时", R7["weeks"][0]["occ"], 240)
    eq("周利用率 22.2%", R7["weeks"][0]["util"], 22.2)

    # 时间写法
    eq("9:00 认成 540", parse_time("9:00"), 540)
    eq("9点30 认成 570", parse_time("9点30"), 570)
    eq("13:00-14:30 拆开", parse_span("13:00-14:30"), (780, 870))
    eq("日期 2026/12/7 认得出", parse_date("2026/12/7"), date(2026, 12, 7))
    eq("1 小时 ÷ 9 小时 = 11.1%", p1(60 / 540 * 100), 11.1)

    # 表头识别
    cols = detect_columns(["会议室", "日期", "开始时间", "结束时间", "申请人", "人数", "用途"],
                          BOOK_ALIASES, BOOK_ORDER)
    eq("预约表头认出货", (cols.get("room"), cols.get("date"), cols.get("start"), cols.get("end"),
                         cols.get("people")), (0, 1, 2, 3, 5))
    rcols = detect_columns(["会议室", "容量", "设备", "可预约时段"], ROOM_ALIASES, ROOM_ORDER)
    eq("会议室表头认出货", (rcols.get("room"), rcols.get("cap"), rcols.get("span")), (0, 1, 3))

    print("\n二、示例提醒")
    print("  示例：A 容量 10 人、可约 09:00–18:00；张三 09:00–10:30（8 人）、李四 10:00–12:00（12 人）→ "
          "冲突 10:00–10:30，李四超容量。")
    print("  A 当日被占 09:00–12:00 共 3 小时 → 3 ÷ 9 = 33.3%；空档 12:00–18:00 共 6 小时。")
    print("  起止相同、结束早于开始、超出可约时段各列一条异常；同间同日起止完全一样标「重复申请」。")
    print()
    if fails:
        print(f"✘ 自检没通过：{len(fails)} 项对不上（{'、'.join(fails)}）")
        return 2
    print(f"✔ 自检通过：{stat['n']} 项算例都对")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_dir.mkdir(parents=True, exist_ok=True)
    path = hk.new_path(out_dir / "会议室预约示例.xlsx")

    rooms = [
        ("A", 10, "投影、白板", "09:00-18:00"),
        ("B", 6, "白板", "09:00-18:00"),
        ("C", 20, "电视、视频会议", "09:00-17:30"),
    ]
    books = [
        ("A", "2026-12-07", "09:00", "10:30", "张三", 8, "周例会", "已确认"),
        ("A", "2026-12-07", "10:00", "12:00", "李四", 12, "客户沟通", "已确认"),
        ("B", "2026-12-07", "09:30", "11:00", "赵六", 5, "部门周会", "已确认"),
        ("B", "2026-12-07", "09:30", "11:00", "赵六", 5, "部门周会", "已确认"),
        ("B", "2026-12-07", "13:00", "13:00", "钱七", 3, "快递交接", "已确认"),
        ("B", "2026-12-07", "15:00", "14:00", "孙八", 4, "面试", "已确认"),
        ("C", "2026-12-07", "08:00", "09:00", "周九", 5, "晨会", "已确认"),
        ("C", "2026-12-07", "16:00", "18:00", "吴十", 15, "培训", "已确认"),
        ("A", "2026-12-08", "09:00", "10:00", "张三", 6, "项目复盘", "已确认"),
        ("A", "2026-12-08", "14:00", "15:00", "王五", 4, "内部讨论", "已取消"),
        ("B", "2026-12-09", "10:00", "12:00", "郑十一", 6, "供应商洽谈", "已确认"),
        ("A", "2026-12-11", "13:00", "16:30", "李四", 10, "年度规划", "已确认"),
    ]

    wb = Workbook()
    head_fill = PatternFill("solid", fgColor="DCE6F1")

    def put(ws, title, head, rows, widths):
        ws["A1"] = title
        ws["A1"].font = Font(bold=True, size=12)
        for j, h in enumerate(head, 1):
            c = ws.cell(2, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center")
        for i, r in enumerate(rows):
            for j, v in enumerate(r, 1):
                ws.cell(3 + i, j, v)
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[chr(64 + j)].width = w
        ws.freeze_panes = "A3"

    ws = wb.active
    ws.title = "会议室"
    put(ws, "会议室表（一行一间；可预约时段写 09:00-18:00）",
        ["会议室", "容量", "设备", "可预约时段"], rooms, [10, 8, 18, 16])
    put(wb.create_sheet("预约"), "预约记录（一行一条；同间同日起止完全一样算重复申请）",
        ["会议室", "日期", "开始", "结束", "申请人", "人数", "用途", "状态"], books,
        [10, 12, 8, 8, 10, 6, 16, 10])
    wb.save(str(path))

    print(f"造好了：{path}")
    print("  3 间会议室、12 条预约；故意留了：1 处时间冲突 + 1 条超容量（李四 12 人）、"
          "1 组重复申请、1 条起止相同、1 条结束早于开始、2 条超出可约时段、1 条已取消。")
    print("\n接着跑：check　和　audit 会议室预约示例.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            can = "能读写 Excel"
        except Exception:  # noqa: BLE001
            can, ok = "能 import，但写不了文件", False
        print(f"openpyxl {openpyxl.__version__}：{can}")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import hk_route as _hk
        mod = Path(getattr(_hk, "__file__", ""))
        print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
        for fn in ("UserError", "new_path", "need_file", "run"):
            if not hasattr(_hk, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    print("CSV 用标准库读，Excel 用 openpyxl；不需要 Word。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="rb.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("audit", help="查预约：出预约管理 Excel（明细、冲突、利用率、空档、按周、异常）")
    c.add_argument("file", help="会议室和预约记录放在一个 Excel 里")
    c.add_argument("--rooms", help="会议室表在单独的文件里时指定")
    c.add_argument("--rooms-sheet", help="会议室表是哪一张（默认自动认）")
    c.add_argument("--books-sheet", help="预约记录是哪一张（默认自动认）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="自检：内置算例断言冲突、利用率、空档和异常判定都对")

    c = s.add_parser("sample", help="造示例：会议室预约示例.xlsx（会议室、预约两张表，故意留问题）")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")
    return hk.run(p, {"audit": cmd_audit, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
