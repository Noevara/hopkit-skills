"""开标日历：读投标项目节点表，在本机算每个项目的截止倒计时、排开标日历、查撞期和材料缺口，
出《开标日历.ics》和《投标节点表.xlsx》。全部本机算，不联网、不调模型、不上传数据。"""
from __future__ import annotations

import argparse
import csv
import hashlib
import io
import re
import sys
import unicodedata
from datetime import date, datetime, time as dtime, timedelta, timezone
from pathlib import Path

import hk_route as hk

DEFAULT_TIME = dtime(9, 0)          # 只写日期、没写时间的，按 09:00 排
EXCEL_EPOCH = datetime(1899, 12, 30)  # Excel 序列号的起点
SERIAL_MIN, SERIAL_MAX = 20000, 80000  # 约 1954 — 2119 年；超出就不当日期
TZID = "Asia/Shanghai"
UID_DOMAIN = "hopkit-bid-calendar"

# 表头别名；匹配时按「完全相同 > 前缀 > 包含」和别名长度取最好的那个
ALIAS = {
    "name": ("项目名称", "项目名", "项目", "标段", "工程名称", "标的名称", "采购项目", "项目/标段"),
    "buyer": ("采购单位", "招标单位", "采购人", "招标人", "业主", "建设单位", "采购机构", "需求单位"),
    "publish": ("发布日", "发布日期", "公告日期", "招标公告日期", "发布时间", "挂网日期", "公告时间"),
    "reg": ("报名截止", "报名截止时间", "投标报名截止", "报名时间", "报名截止日期", "报名结束"),
    "bid": ("投标截止", "投标截止时间", "递交截止", "递交截止时间", "标书递交截止",
            "响应文件截止", "投标文件递交截止", "投标截止日期", "递交时间"),
    "open": ("开标时间", "开标日期", "开标", "开标时间（北京时间）"),
    "dep_amt": ("保证金金额", "投标保证金", "保证金", "保证金金额(元)", "保证金(元)"),
    "dep_due": ("保证金截止", "保证金截止时间", "保证金缴纳截止", "保证金递交截止",
                "缴纳截止", "保证金到账时间", "保证金截止日期"),
    "copies": ("标书份数", "投标文件份数", "份数", "正本副本", "标书"),
    "owner": ("负责人", "项目负责人", "联系人", "责任人", "跟进人", "项目经理"),
    "status": ("状态", "进度", "阶段", "当前状态", "投标状态"),
}
FIELD_CN = {"name": "项目名称", "buyer": "采购单位", "publish": "发布日", "reg": "报名截止",
            "bid": "投标截止", "open": "开标时间", "dep_amt": "保证金金额", "dep_due": "保证金截止",
            "copies": "标书份数", "owner": "负责人", "status": "状态"}

FW = str.maketrans("０１２３４５６７８９．／－：", "0123456789./-:")

# 日期 + 可选时间；只认数字时间，「下午3点」这种故意认不出
_DATE_RE = re.compile(
    r"^\s*(?:"
    r"(?P<y>20\d{2})\s*[-/.年]\s*(?P<m>\d{1,2})\s*[-/.月]\s*(?P<d>\d{1,2})\s*日?"
    r"|(?P<m2>\d{1,2})\s*[-/.月]\s*(?P<d2>\d{1,2})\s*日?"
    r")"
    r"(?:\s*T?\s*(?P<hh>\d{1,2})\s*[:：时点]\s*(?P<mm>\d{1,2})?\s*分?(?:[:：]\d{2})?)?"
    r"\s*(?:[（(]?\s*北京时间\s*[）)]?)?\s*$"
)
_TIME_ONLY_RE = re.compile(r"^\s*(\d{1,2})\s*[:：时点]\s*(\d{1,2})?\s*分?\s*$")


# ---------- 日期 ----------

def _from_number(x: float):
    """Excel 日期序列号，或 20261205 这种 8 位写法。"""
    if 20000000 <= x <= 22000000 and float(x).is_integer():
        n = int(x)
        try:
            return datetime(n // 10000, n // 100 % 100, n % 100, 9, 0), False
        except ValueError:
            raise ValueError(f"日期不存在：{n}")
    if SERIAL_MIN <= x <= SERIAL_MAX:
        d0 = EXCEL_EPOCH + timedelta(days=x)
        if abs(x - round(x)) > 1e-9:
            return d0.replace(microsecond=0), True
        return datetime.combine(d0.date(), DEFAULT_TIME), False
    raise ValueError("数字既不是 Excel 日期序列号，也不是 20261205 这种写法")


def parse_dt(v, year=None):
    """把一个单元格解析成 (datetime, 有没有写具体时间)。认不出就 ValueError（中文原因）。"""
    if v is None or (isinstance(v, str) and not v.strip()):
        return None, False
    if isinstance(v, datetime):
        if v.time() == dtime(0, 0) and v.year >= 1900:
            return datetime.combine(v.date(), DEFAULT_TIME), False
        return v.replace(tzinfo=None), True
    if isinstance(v, date):
        return datetime.combine(v, DEFAULT_TIME), False
    if isinstance(v, (dtime, timedelta)):
        raise ValueError("只有时点没有日期")
    if isinstance(v, bool):
        raise ValueError("这是是/否，不是日期")
    if isinstance(v, (int, float)):
        return _from_number(float(v))

    s = str(v).strip().translate(FW).replace("\u3000", " ").replace("\u200b", "")
    if not s:
        return None, False
    if _TIME_ONLY_RE.match(s):
        raise ValueError("只有时点没有日期")
    if re.fullmatch(r"\d{8}", s) or (re.fullmatch(r"\d{5}(?:\.\d+)?", s)
                                     and SERIAL_MIN <= float(s) <= SERIAL_MAX):
        return _from_number(float(s))
    m = _DATE_RE.match(s)
    if not m:
        if re.search(r"[上午下午早中晚凌晨]", s):
            raise ValueError("「上午/下午 + 几点」认不出，请写成 15:00 这种 24 小时制")
        raise ValueError("不是能认的日期写法")
    y = int(m["y"]) if m["y"] else (year or date.today().year)
    mo = int(m["m"] or m["m2"])
    dd = int(m["d"] or m["d2"])
    if m["hh"] is not None:
        hh, mi = int(m["hh"]), int(m["mm"] or 0)
        has = True
    else:
        hh, mi, has = 9, 0, False
    try:
        return datetime(y, mo, dd, hh, mi), has
    except ValueError:
        raise ValueError(f"日期不存在：{y}年{mo}月{dd}日 {hh:02d}:{mi:02d}")


def time_only(v):
    """单元格只是时点（14:30 / 14时30分）时返回 time，否则 None。"""
    if isinstance(v, dtime):
        return v.replace(tzinfo=None)
    if isinstance(v, timedelta):
        total = int(v.total_seconds())
        return dtime(total // 3600 % 24, total // 60 % 60)
    if isinstance(v, str):
        m = _TIME_ONLY_RE.match(v.strip().translate(FW))
        if m:
            return dtime(int(m.group(1)) % 24, int(m.group(2) or 0))
    return None


def fmt_dt(d):
    return d.strftime("%Y-%m-%d %H:%M") if d else "—"


def fmt_d(d):
    return d.strftime("%Y-%m-%d") if d else "—"


# ---------- 读数 ----------

def norm_header(s):
    t = str(s or "").replace("\n", "").replace("\r", "")
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    return re.sub(r"[\s　]", "", t).replace("*", "").replace("＊", "")


def match_headers(cells):
    """一行表头 → {字段: 列号}，每个列只归一个字段。"""
    found = {}
    for j, raw in enumerate(cells):
        h = norm_header(raw)
        if not h:
            continue
        best, best_score, best_len = None, 0, 0
        for key, names in ALIAS.items():
            for a in names:
                if h == a:
                    score = 3
                elif len(a) >= 2 and h.startswith(a):
                    score = 2
                elif len(a) >= 2 and a in h:
                    score = 1
                else:
                    continue
                if (score, len(a)) > (best_score, best_len):
                    best, best_score, best_len = key, score, len(a)
        if best and best not in found:
            found[best] = j
    return found


def detect_header(rows):
    """在前 15 行里找表头：必须有项目名称，且至少有投标截止或开标时间。"""
    best = None
    for i, r in enumerate(rows[:15]):
        cols = match_headers(r)
        if "name" not in cols or not ({"bid", "open"} & set(cols)):
            continue
        score = len(cols) + (3 if "bid" in cols else 0) + (2 if "open" in cols else 0)
        if best is None or score > best[0]:
            best = (score, i, cols)
    return (best[1], best[2]) if best else None


def load_rows(f, sheet=None):
    """读 .xlsx / .csv，返回 (rows, 来源名, 表头行号, 列映射)。"""
    if f.suffix.lower() == ".csv":
        raw = f.read_bytes()
        text = None
        for enc in ("utf-8-sig", "gb18030", "utf-8"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                pass
        if text is None:
            text = raw.decode("utf-8", "replace")
        rows = [list(r) for r in csv.reader(io.StringIO(text))]
        hit = detect_header(rows)
        if not hit:
            raise hk.UserError(_no_header_msg(f.name))
        return rows, f.name, hit[0], hit[1]

    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。只支持 .xlsx 和 .csv")
    names = wb.sheetnames
    if sheet:
        if sheet not in names:
            raise hk.UserError(f"{f.name} 里没有「{sheet}」这个工作表；现有：" + "、".join(names))
        names = [sheet]
    best = None
    for nm in names:
        rows = [list(r) for r in wb[nm].iter_rows(values_only=True)]
        hit = detect_header(rows)
        if not hit:
            continue
        if best is None or len(hit[1]) > len(best[3]):
            best = (nm, rows, hit[0], hit[1])
    wb.close()
    if not best:
        raise hk.UserError(_no_header_msg(f.name))
    return best[1], best[0], best[2], best[3]


def _no_header_msg(name):
    return (f"{name} 里没认出表头。第一行写「项目名称」「投标截止」「开标时间」就行，"
            f"采购单位、报名截止、保证金金额、保证金截止、标书份数、负责人、状态有就写；"
            f"没有示例表可以先跑 bc sample")


def cell(r, j):
    return r[j] if j is not None and j < len(r) else None


def money(v):
    """保证金金额：8万 / 80,000 元 / 80000 都认；空返回 None，明确不收返回 0。"""
    if v is None or v == "":
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().translate(FW).replace(",", "").replace("，", "").replace(" ", "")
    s = s.replace("元", "").replace("¥", "").replace("￥", "")
    mult = 1.0
    if s.endswith("万元"):
        s, mult = s[:-2], 10000.0
    elif s.endswith("万"):
        s, mult = s[:-1], 10000.0
    if s in ("", "-", "—", "–", "/", "不填"):
        return None
    if s in ("无", "不收", "免收", "0"):
        return 0.0
    try:
        return float(s) * mult
    except ValueError:
        raise ValueError(f"「{v}」不是金额")


def text_of(v):
    if v is None:
        return None
    s = str(v).strip()
    return s or None


def read_projects(rows, hi, cols, year_hint, explicit_year, dep_unit):
    """解析数据行；返回 (能排期的, 有问题的行)。"""
    good, bad = [], []
    start = hi + 1
    for idx in range(start, len(rows)):
        r = rows[idx]
        row_no = idx + 1
        if not any(v not in (None, "", " ") for v in r):
            continue
        name = text_of(cell(r, cols.get("name")))
        if name and name in ("合计", "小计", "总计", "累计"):
            continue
        if name and name.startswith(("合计", "小计", "总计")):
            continue

        errors, warns = [], []
        if not name:
            errors.append("缺项目名称")

        def dt_of(key, label, yh):
            raw = cell(r, cols.get(key))
            if raw in (None, ""):
                return None, False
            try:
                return parse_dt(raw, yh)
            except ValueError as e:
                errors.append(f"{label}认不出「{raw}」：{e}")
                return None, False

        pub, _ = dt_of("publish", "发布日", year_hint)
        # 这一行的无年份日期优先按本行的发布年补；--year 给了就听 --year
        row_year = year_hint if (explicit_year or not pub) else pub.year
        reg, _ = dt_of("reg", "报名截止", row_year)
        bid, bid_has = dt_of("bid", "投标截止", row_year)

        # 开标时间只写了 14:30 时，借投标截止那天的日期
        open_raw = cell(r, cols.get("open")) if "open" in cols else None
        t_open = time_only(open_raw) if open_raw not in (None, "") else None
        if t_open is not None:
            opn, open_has = None, False
        else:
            opn, open_has = dt_of("open", "开标时间", row_year)
        if t_open is not None:
            if bid is not None:
                opn, open_has = datetime.combine(bid.date(), t_open), True
            else:
                errors.append("开标时间只写了时点、没写日期，请补上哪一天")

        dep_raw = cell(r, cols.get("dep_amt"))
        dep_amt = None
        if "dep_amt" in cols:
            try:
                dep_amt = money(dep_raw)
                if dep_amt is not None:
                    dep_amt *= dep_unit
                    if dep_amt < 0:
                        warns.append(f"保证金金额是负数（{dep_amt:,.0f}），先按待补算")
                        dep_amt = None
                    elif dep_amt > 100000000:
                        warns.append("保证金金额超过 1 亿，像是单位写错（万元要 ×10000），先按待补算")
                        dep_amt = None
            except ValueError as e:
                warns.append(f"保证金金额{e}，先按待补算")

        dep_due, _ = dt_of("dep_due", "保证金截止", row_year)
        copies = text_of(cell(r, cols.get("copies")))
        owner = text_of(cell(r, cols.get("owner")))
        status = text_of(cell(r, cols.get("status"))) or "未填"

        if bid is None and opn is None and not errors:
            errors.append("投标截止和开标时间都没有，排不了期")

        p = {
            "row": row_no, "name": name or f"第 {row_no} 行", "buyer": text_of(cell(r, cols.get("buyer"))),
            "owner": owner, "status": status, "pub": pub, "reg": reg, "bid": bid, "bid_has": bid_has,
            "open": opn, "open_has": open_has, "open_derived": False,
            "dep_amount": dep_amt, "dep_due": dep_due, "copies": copies,
            "errors": errors, "warns": warns,
            "main": None, "days": None, "label": "—", "priority": "待修", "notes": errors, "gaps": [],
        }
        if errors:
            bad.append(p)
        else:
            good.append(p)
    return good, bad


# ---------- 分析 ----------

def countdown(days):
    if days is None:
        return "—", "—"
    if days < 0:
        return "已过期", "已结束"
    if days <= 3:
        return "3 天内", "高"
    if days <= 7:
        return "7 天内", "中"
    if days <= 15:
        return "15 天内", "低"
    return "充足", "正常"


def analyze(ps, today):
    for p in ps:
        if p["open"] is None and p["bid"] is not None:
            p["open"] = p["bid"] + timedelta(minutes=30)
            p["open_derived"] = True
        p["main"] = p["bid"] or p["open"] or p["reg"]
        p["days"] = (p["main"].date() - today).days if p["main"] else None
        p["label"], p["priority"] = countdown(p["days"])
        p["gaps"] = []
        if not p["copies"]:
            p["gaps"].append("标书份数")
        if p["dep_amount"] is None:
            p["gaps"].append("保证金金额")
        if not p["owner"]:
            p["gaps"].append("负责人")
        notes = list(p["warns"])
        if p["open_derived"]:
            notes.append("开标时间按投标截止后 30 分钟推算")
        if p["bid"] is not None and not p["bid_has"]:
            notes.append("投标截止没写时间，按 09:00 排")
        elif p["open"] is not None and not p["open_has"] and not p["open_derived"]:
            notes.append("开标时间没写具体时间，按 09:00 排")
        p["notes"] = notes


def find_conflicts(ps):
    out = []

    def add(kind, when, items, detail, fix, rows):
        out.append({"type": kind, "date": when, "items": items, "detail": detail,
                    "fix": fix, "rows": rows})

    by_day, by_owner = {}, {}
    for p in ps:
        if p["open"]:
            by_day.setdefault(p["open"].date(), []).append(p)
        if p["owner"] and p["open"]:
            by_owner.setdefault((p["owner"], p["open"].date()), []).append(p)

    for d, items in sorted(by_day.items()):
        if len(items) > 1:
            add("同日开标", d, [p["name"] for p in items],
                f"同日开标：{fmt_d(d)} 有 {len(items)} 个项目同时开标："
                + "、".join(f"{p['name']}（{p['open']:%H:%M}）" for p in items),
                "确认能否同时参加；不能就提前安排代理人，或放弃一个", [p["row"] for p in items])

    for (owner, d), items in sorted(by_owner.items(), key=lambda x: (x[0][1], x[0][0])):
        if len(items) > 1:
            add("负责人撞期", d, [p["name"] for p in items],
                f"{owner} 在 {fmt_d(d)} 要同时跟 {len(items)} 个项目开标："
                + "、".join(p["name"] for p in items),
                "换一个负责人，或提前分工、安排其中一场由别人到场", [p["row"] for p in items])

    for p in ps:
        if p["dep_due"] and p["bid"] and p["dep_due"] > p["bid"]:
            add("保证金晚于投标", p["dep_due"].date(), [p["name"]],
                f"{p['name']}：保证金截止 {fmt_dt(p['dep_due'])} 晚于投标截止 {fmt_dt(p['bid'])}",
                "核实保证金到账时间，通常应早于投标截止，晚了会被判无效", [p["row"]])
        if p["dep_due"] and p["pub"] and p["dep_due"].date() < p["pub"].date():
            add("保证金早于发布", p["dep_due"].date(), [p["name"]],
                f"{p['name']}：保证金截止 {fmt_d(p['dep_due'])} 早于发布日 {fmt_d(p['pub'])}，"
                f"差了 {(p['pub'].date() - p['dep_due'].date()).days} 天",
                "大概率是年份或日期填错，回招标公告核对", [p["row"]])
        if p["open"] and p["bid"] and p["open"] < p["bid"]:
            add("开标早于截止", p["open"].date(), [p["name"]],
                f"{p['name']}：开标 {fmt_dt(p['open'])} 早于投标截止 {fmt_dt(p['bid'])}",
                "开标一般在截止之后，核对两个时间", [p["row"]])
        if p["reg"] and p["bid"] and p["reg"] > p["bid"]:
            add("报名晚于截止", p["reg"].date(), [p["name"]],
                f"{p['name']}：报名截止 {fmt_dt(p['reg'])} 晚于投标截止 {fmt_dt(p['bid'])}",
                "核对报名时间，别错过报名", [p["row"]])
    return out


def gaps_of(ps):
    out = []
    for p in ps:
        if p["gaps"]:
            out.append({"row": p["row"], "name": p["name"], "owner": p["owner"] or "—",
                        "bid": p["bid"], "missing": p["gaps"]})
    return out


# ---------- .ics ----------

def ics_esc(s):
    return (str(s).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,")
            .replace("\r\n", "\\n").replace("\n", "\\n").replace("\r", ""))


def fold_line(line):
    """按 RFC 5545 折行：首行 ≤75 字节，续行以空格开头、含空格 ≤75 字节。"""
    data = line.encode("utf-8")
    parts, first = [], True
    while data:
        limit = 75 if first else 74
        cut = min(len(data), limit)
        while 0 < cut < len(data) and (data[cut] & 0xC0) == 0x80:
            cut -= 1
        parts.append((b"" if first else b" ") + data[:cut])
        data = data[cut:]
        first = False
    return b"\r\n".join(parts or [b""])


def build_events(ps, today):
    events = []
    for p in ps:
        base = [f"采购单位：{p['buyer'] or '未填'}", f"负责人：{p['owner'] or '未填'}",
                f"状态：{p['status']}"]
        if p["bid"]:
            desc = base + [f"投标截止：{fmt_dt(p['bid'])}", f"开标：{fmt_dt(p['open'])}",
                           f"保证金：{fmt_amount(p['dep_amount'])}",
                           f"保证金截止：{fmt_dt(p['dep_due'])}", f"距基准日：{p['days']} 天"]
            events.append({
                "kind": "投标截止", "start": p["bid"], "minutes": 30, "p": p,
                "summary": f"【投标截止】{p['name']}", "desc": "\n".join(desc), "loc": p["buyer"],
                "alarms": [("-P3D", "投标截止还有 3 天"), ("-P1D", "投标截止还有 1 天"),
                           ("-PT2H", "投标截止还有 2 小时")],
            })
        if p["open"]:
            desc = base + [f"开标：{fmt_dt(p['open'])}", f"投标截止：{fmt_dt(p['bid'])}",
                           f"保证金：{fmt_amount(p['dep_amount'])}"]
            if p["open_derived"]:
                desc.append("（开标时间按投标截止后 30 分钟推算）")
            events.append({
                "kind": "开标", "start": p["open"], "minutes": 60, "p": p,
                "summary": f"【开标】{p['name']}", "desc": "\n".join(desc), "loc": p["buyer"],
                "alarms": [("-PT1H", "开标还有 1 小时")],
            })
        if p["dep_due"]:
            desc = base + [f"保证金：{fmt_amount(p['dep_amount'])}",
                           f"保证金截止：{fmt_dt(p['dep_due'])}", f"投标截止：{fmt_dt(p['bid'])}"]
            events.append({
                "kind": "保证金", "start": p["dep_due"], "minutes": 30, "p": p,
                "summary": f"【保证金】{p['name']}", "desc": "\n".join(desc), "loc": p["buyer"],
                "alarms": [("-P1D", "保证金截止还有 1 天")],
            })
    events.sort(key=lambda e: (e["start"], e["kind"]))
    return events


def write_ics(out, events):
    now = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//hopkit//bid-calendar//CN",
             "CALSCALE:GREGORIAN", "METHOD:PUBLISH", "X-WR-CALNAME:开标日历",
             f"X-WR-TIMEZONE:{TZID}",
             "BEGIN:VTIMEZONE", f"TZID:{TZID}", "BEGIN:STANDARD", "DTSTART:19700101T000000",
             "TZOFFSETFROM:+0800", "TZOFFSETTO:+0800", "TZNAME:CST", "END:STANDARD",
             "END:VTIMEZONE"]
    for e in events:
        p = e["p"]
        uid = hashlib.sha1(f"{e['kind']}|{p['name']}|{e['start']}|{p['row']}".encode("utf-8")).hexdigest()[:20]
        lines += ["BEGIN:VEVENT",
                  f"UID:{uid}@{UID_DOMAIN}",
                  f"DTSTAMP:{now}",
                  f"DTSTART;TZID={TZID}:{e['start']:%Y%m%dT%H%M%S}",
                  f"DTEND;TZID={TZID}:{(e['start'] + timedelta(minutes=e['minutes'])):%Y%m%dT%H%M%S}",
                  "SUMMARY:" + ics_esc(e["summary"]),
                  "DESCRIPTION:" + ics_esc(e["desc"]),
                  "LOCATION:" + ics_esc(e["loc"] or ""),
                  "CATEGORIES:" + ics_esc(e["kind"]),
                  "TRANSP:OPAQUE"]
        for trig, text in e["alarms"]:
            lines += ["BEGIN:VALARM", "ACTION:DISPLAY", f"TRIGGER:{trig}",
                      "DESCRIPTION:" + ics_esc(f"{text}：{p['name']}"), "END:VALARM"]
        lines.append("END:VEVENT")
    lines.append("END:VCALENDAR")
    data = b"\r\n".join(fold_line(x) for x in lines) + b"\r\n"
    Path(out).write_bytes(data)


def fmt_amount(x):
    if x is None:
        return "未填"
    if x == 0:
        return "不收"
    return f"{x:,.0f} 元"


# ---------- Excel ----------

def write_xlsx(out, ps, bad, conflicts, gaps, today, src):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    hdr_fill = PatternFill("solid", fgColor="DCE6F1")
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    PAINT = {"高": "F8CBAD", "中": "FFE699", "低": "FFF2CC", "正常": "E2EFDA",
             "已结束": "D9D9D9", "待修": "F4B6B6"}

    def sheet_head(ws, title, sub, heads, widths):
        ws.cell(1, 1, title).font = Font(bold=True, size=13)
        ws.cell(2, 1, sub).font = Font(size=9, color="787878")
        for j, h in enumerate(heads, 1):
            c = ws.cell(4, j, h)
            c.font = Font(bold=True)
            c.fill = hdr_fill
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = border
        ws.row_dimensions[4].height = 30
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = "A5"

    wb = Workbook()
    ws = wb.active
    ws.title = "节点表"
    heads = ["序号", "项目名称", "采购单位", "负责人", "状态", "报名截止", "投标截止", "开标时间",
             "保证金（元）", "保证金截止", "标书份数", "距今天数", "倒计时", "优先级", "备注"]
    widths = [6, 36, 22, 9, 11, 18, 18, 18, 14, 18, 18, 9, 10, 8, 42]
    sheet_head(ws, "投标节点表", f"基准日 {fmt_d(today)}　｜　来源 {src}　｜　倒计时按投标截止算"
               f"（没有就按开标时间）", heads, widths)
    for i, p in enumerate(ps + bad, 5):
        vals = [i - 4, p["name"], p["buyer"], p["owner"], p["status"], p["reg"], p["bid"],
                p["open"], p["dep_amount"], p["dep_due"], p["copies"], p["days"],
                p["label"], p["priority"],
                "；".join(p["notes"] + [f"待补：{'、'.join(p['gaps'])}"] if p["gaps"] else p["notes"])]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            c.border = border
            c.alignment = Alignment(vertical="top", wrap_text=j in (2, 3, 11, 15))
            if j in (6, 7, 8, 10) and v is not None:
                c.number_format = "yyyy-mm-dd hh:mm"
            if j == 9 and v is not None:
                c.number_format = "#,##0"
            if j == 12 and v is not None:
                c.number_format = "0"
        ws.cell(i, 14).fill = PatternFill("solid", fgColor=PAINT.get(p["priority"], "FFFFFF"))
        ws.cell(i, 13).fill = PatternFill("solid", fgColor=PAINT.get(p["priority"], "FFFFFF"))

    ws2 = wb.create_sheet("冲突清单")
    heads2 = ["序号", "类型", "日期", "涉及项目/负责人", "说明", "建议"]
    sheet_head(ws2, "冲突清单", f"共 {len(conflicts)} 处；同日开标和负责人撞期要优先处理", heads2,
               [6, 18, 14, 30, 62, 40])
    if conflicts:
        for i, c in enumerate(conflicts, 5):
            for j, v in enumerate([i - 4, c["type"], fmt_d(c["date"]), "、".join(c["items"]),
                                   c["detail"], c["fix"]], 1):
                cell = ws2.cell(i, j, v)
                cell.border = border
                cell.alignment = Alignment(vertical="top", wrap_text=j in (4, 5, 6))
            ws2.cell(i, 2).fill = PatternFill("solid", fgColor="FCE4D6")
    else:
        ws2.cell(5, 1, "没有发现撞期和时点问题。").font = Font(color="548235")

    ws3 = wb.create_sheet("待补清单")
    heads3 = ["序号", "项目名称", "负责人", "投标截止", "缺什么", "怎么补"]
    sheet_head(ws3, "待补清单", f"共 {len(gaps)} 个项目有材料没填", heads3, [6, 36, 10, 18, 24, 46])
    if gaps:
        for i, g in enumerate(gaps, 5):
            how = "、".join(f"{x}联系项目组或翻招标文件补上" for x in g["missing"])
            for j, v in enumerate([i - 4, g["name"], g["owner"], g["bid"],
                                   "、".join(g["missing"]), how], 1):
                cell = ws3.cell(i, j, v)
                cell.border = border
                cell.alignment = Alignment(vertical="top", wrap_text=j in (2, 5, 6))
                if j == 4 and v is not None:
                    cell.number_format = "yyyy-mm-dd hh:mm"
    else:
        ws3.cell(5, 1, "标书份数、保证金、负责人都填齐了。").font = Font(color="548235")

    wb.save(str(out))


# ---------- 输出小工具 ----------

def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = str(s)
    gap = max(0, n - dw(s))
    return (" " * gap + s) if right else (s + " " * gap)


def clip(s, n):
    s = str(s)
    if dw(s) <= n:
        return s
    out = ""
    for ch in s:
        if dw(out + ch) > n - 1:
            break
        out += ch
    return out + "…"


def head_row(cols, widths):
    print("  ".join(pad(c, w) for c, w in zip(cols, widths)))
    print("  ".join("-" * w for w in widths))


def row_out(cells, widths, rights):
    print("  ".join(pad(clip(c, w), w, r) for c, w, r in zip(cells, widths, rights)))


# ---------- 命令 ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "投标项目示例.xlsx")
    t = date.today()

    def d(n):
        return t + timedelta(days=n)

    y = t.year

    def dt_(n, hh, mm=0):
        x = d(n)
        return datetime(x.year, x.month, x.day, hh, mm)

    rows = [
        # 名称, 采购单位, 发布日, 报名截止, 投标截止, 开标时间, 保证金, 保证金截止, 份数, 负责人, 状态
        ("市第一人民医院智慧病房系统采购", "市第一人民医院", d(-5), dt_(3, 17), dt_(12, 9, 30),
         dt_(12, 10), 80000, dt_(9, 17), "正本 1 份、副本 4 份", "陈立", "编制中"),
        ("区教育局多媒体教室改造", "区教育局", d(-6), dt_(5, 17), f"{d(12):%Y/%m/%d} 14:00",
         dt_(12, 14, 30), 30000, dt_(10, 17), "正本 1 份、副本 3 份", "王敏", "报名中"),
        ("城投集团办公楼物业管理服务", "城投集团", d(-1), dt_(8, 17), f"{d(20):%Y.%m.%d}",
         dt_(20, 10), 50000, dt_(-8, 17), "正本 1 份、副本 2 份", "李强", "待报名"),
        ("县水利局河道清淤工程", "县水利局", d(-4), dt_(2, 17), f"{d(9):%Y-%m-%d} 下午3点",
         dt_(9, 15), 120000, dt_(7, 17), "正本 1 份、副本 5 份", "赵磊", "编制中"),
        ("公交集团新能源车充电桩采购", "公交集团", d(-3), dt_(4, 17), dt_(25, 9),
         dt_(25, 9, 30), 200000, dt_(22, 17), "正本 1 份、副本 6 份", "陈立", "跟进"),
        ("职业技术学院实训设备采购", "职业技术学院", d(-2), dt_(6, 17),
         f"{d(18):%Y}年{d(18).month}月{d(18).day}日 13时30分", dt_(18, 14), 45000, dt_(15, 17),
         "正本 1 份、副本 3 份", "王敏", "编制中"),
        ("街道办垃圾分类设备采购", "街道办", d(-5), dt_(1, 17), dt_(5, 9), dt_(5, 9, 30),
         10000, dt_(3, 17), "正本 1 份、副本 2 份", "孙悦", "报名中"),
        ("省档案馆纸质档案数字化加工", "省档案馆", d(-6), dt_(7, 17), dt_(30, 10),
         dt_(30, 10, 30), 60000, dt_(27, 17), "正本 1 份、副本 4 份", "周涛", "待启动"),
        ("中医院医疗设备维保服务", "中医院", d(-10), dt_(-3, 17), dt_(2, 9), dt_(2, 9, 30),
         25000, dt_(-1, 17), "正本 1 份、副本 2 份", "李强", "已递交"),
    ]
    head = ["项目名称", "采购单位", "发布日", "报名截止", "投标截止", "开标时间",
            "保证金金额", "保证金截止", "标书份数", "负责人", "状态"]

    wb = Workbook()
    ws = wb.active
    ws.title = "投标项目"
    ws["A1"] = "示例：9 个投标项目的节点（日期是按今天排的，数字是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, row in enumerate(rows, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if isinstance(v, datetime):
                c.number_format = "yyyy-mm-dd hh:mm"
            elif isinstance(v, date):
                c.number_format = "yyyy-mm-dd"
            if j == 7:
                c.number_format = "#,##0"
            c.alignment = Alignment(vertical="top", wrap_text=j in (1, 9))
    for j, w in enumerate([34, 20, 13, 18, 20, 18, 14, 18, 20, 9, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"

    ws2 = wb.create_sheet("填表说明")
    for i, txt in enumerate([
        "表头写「项目名称」「投标截止」「开标时间」，脚本就能认出；其余列有就写。",
        "日期可以写 2026-12-05 14:30、2026/12/5、2026年12月5日 14时30分；只写日期按 09:00 排。",
        "只写「12月5日」也行，年份按命令行 --year 或发布日补。",
        "保证金金额填元；写「8万」也认。标书份数、保证金、负责人空着会被列进待补清单。",
        "这份示例故意留了 3 处问题，跑 check / calendar 会报出来。",
    ], 1):
        ws2.cell(i, 1, txt)
    ws2.column_dimensions["A"].width = 90
    wb.save(str(out))

    print(f"已存：{out}")
    print("9 个项目，故意留了 3 处：")
    print(f"  · 市第一人民医院智慧病房系统采购 和 区教育局多媒体教室改造 同在 {d(12):%Y-%m-%d} 开标")
    print(f"  · 城投集团办公楼物业管理服务：保证金截止 {d(-8):%Y-%m-%d} 早于发布日 {d(-1):%Y-%m-%d}")
    print(f"  · 县水利局河道清淤工程：投标截止写成「{d(9):%Y-%m-%d} 下午3点」，认不出")
    print("\n接着跑：check 投标项目示例.xlsx　和　calendar 投标项目示例.xlsx")
    return 0


def resolve_today(s):
    if not s:
        return date.today()
    try:
        v, _ = parse_dt(s, None)
    except ValueError as e:
        raise hk.UserError(f"--today 认不出「{s}」：{e}；写成 2026-12-04 这种")
    if v is None:
        raise hk.UserError("--today 要写一个日期，比如 2026-12-04")
    return v.date()


def load_input(a):
    if a.year is not None and not 2000 <= a.year <= 2100:
        raise hk.UserError(f"--year 要写 2000–2100 之间的四位年份（现在是 {a.year}），比如 2027")
    f = hk.need_file(a.file, ".xlsx", ".csv") if a.file else None
    if f is None:
        for name in ("投标项目示例.xlsx", "投标项目表.xlsx"):
            cand = Path.cwd() / name
            if cand.is_file():
                f = cand
                break
    if f is None:
        raise hk.UserError("给我一张投标项目表（.xlsx 或 .csv）；没有的话先跑 bc sample 造一份")
    rows, src, hi, cols = load_rows(f, getattr(a, "sheet", None))
    pub_col = cols.get("publish")
    pub_year = None
    if pub_col is not None:
        for r in rows[hi + 1:hi + 4]:
            raw = cell(r, pub_col)
            if raw in (None, ""):
                continue
            try:
                v, _ = parse_dt(raw, a.year or date.today().year)
                pub_year = v.year if v else None
            except ValueError:
                pub_year = None
            break
    year_hint = a.year or pub_year or date.today().year
    dep_unit = 10000.0 if "万元" in str(cell(rows[hi], cols.get("dep_amt")) or "") else 1.0
    ps, bad = read_projects(rows, hi, cols, year_hint, bool(a.year), dep_unit)
    return f, (f.name if src == f.name else f"{f.name}（{src} 页）"), ps, bad


def cmd_calendar(a):
    today = resolve_today(a.today)
    f, origin, ps, bad = load_input(a)
    if not ps:
        raise hk.UserError(f"{f.name} 里 {len(bad)} 行都排不了期，先改表：\n" + _bad_lines(bad))
    analyze(ps, today)
    ps.sort(key=lambda p: (p["main"], p["name"]))
    conflicts = find_conflicts(ps)
    gaps = gaps_of(ps)

    print(f"开标日历｜基准日 {fmt_d(today)}｜来源 {origin}｜{len(ps)} 个项目")
    print("（本机运行：不联网、不用 Key、不上传数据）\n")
    widths = [30, 18, 17, 5, 9, 7, 8, 9]
    head_row(["项目", "采购单位", "投标截止", "距今", "倒计时", "优先级", "负责人", "状态"], widths)
    for p in ps:
        row_out([p["name"], p["buyer"] or "—", fmt_dt(p["main"]), str(p["days"]),
                 p["label"], p["priority"], p["owner"] or "待补", p["status"]], widths,
                [0, 0, 0, 1, 0, 0, 0, 0])

    print(f"\n【冲突】{len(conflicts)} 处")
    if conflicts:
        for c in conflicts:
            print(f"  ⚠ {c['detail']}")
            print(f"     建议：{c['fix']}")
    else:
        print("  · 没有发现同一天撞期和保证金时点问题。")

    print(f"\n【待补】{len(gaps)} 项")
    if gaps:
        for g in gaps:
            print(f"  · {g['name']}：缺 {'、'.join(g['missing'])}"
                  + ("（负责人也没填）" if not g["owner"] else ""))
    else:
        print("  · 标书份数、保证金、负责人都填齐了。")

    if bad:
        print(f"\n【解析失败】{len(bad)} 行（没有算进日历）")
        print(_bad_lines(bad))

    d = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_ics = hk.new_path(d / "开标日历.ics")
    out_x = hk.new_path(d / "投标节点表.xlsx")
    write_ics(out_ics, build_events(ps, today))
    write_xlsx(out_x, ps, bad, conflicts, gaps, today, origin)
    print(f"\n已存：{out_ics}")
    print(f"已存：{out_x}")
    return 2 if bad else 0


def _bad_lines(bad):
    out = []
    for p in bad:
        out.append(f"  ✘ 第 {p['row']} 行（{p['name']}）：" + "；".join(p["errors"]))
    return "\n".join(out)


def cmd_check(a):
    if not a.file:
        return selftest()
    today = resolve_today(a.today)
    f, origin, ps, bad = load_input(a)
    analyze(ps, today)
    ps.sort(key=lambda p: (p["main"], p["name"]))
    conflicts = find_conflicts(ps)
    gaps = gaps_of(ps)
    rows_with_conflict = {r for c in conflicts for r in c["rows"]}
    gaps_by_row = {g["row"]: g for g in gaps}

    print(f"检查 {origin}：{len(ps) + len(bad)} 行\n")
    for p in sorted(ps + bad, key=lambda p: p["row"]):
        tag = f"第 {p['row']} 行（{p['name']}）"
        if p["errors"]:
            print(f"  ✘ {tag}：" + "；".join(p["errors"]))
            continue
        issues = list(p["warns"])
        if p["row"] in rows_with_conflict:
            issues += [c["detail"] for c in conflicts if p["row"] in c["rows"]]
        if p["row"] in gaps_by_row:
            g = gaps_by_row[p["row"]]
            issues.append("待补：" + "、".join(g["missing"]))
        if issues:
            print(f"  ⚠ {tag}：" + "；".join(issues))
        else:
            print(f"  · {tag}：投标截止 {fmt_dt(p['main'])}，还有 {p['days']} 天（{p['label']}）")

    print(f"\n【冲突】{len(conflicts)} 处")
    for c in conflicts:
        print(f"  ⚠ {c['detail']}")
    print(f"【待补】{len(gaps)} 项")
    for g in gaps:
        print(f"  · {g['name']}：缺 {'、'.join(g['missing'])}")

    bad_n = len(bad)
    warn_n = len(rows_with_conflict | set(gaps_by_row) | {p["row"] for p in ps if p["warns"]})
    if not bad_n and not warn_n:
        print("\n结论：都能排期，没有撞期，材料也齐。可以 calendar。")
        return 0
    print(f"\n结论：{bad_n} 行认不出、{warn_n} 行要处理（冲突或待补），改完再 calendar。")
    return 2


SELFTEST = [
    ("2026-12-05 14:30", (2026, 12, 5, 14, 30), True),
    ("2026/12/5", (2026, 12, 5, 9, 0), False),
    ("2026.12.5", (2026, 12, 5, 9, 0), False),
    ("2026年12月5日", (2026, 12, 5, 9, 0), False),
    ("2026年12月5日 14时30分", (2026, 12, 5, 14, 30), True),
    ("2026-12-05T14:30:00", (2026, 12, 5, 14, 30), True),
    ("2026-12-05 14:30（北京时间）", (2026, 12, 5, 14, 30), True),
    ("12月5日 14:30", (2026, 12, 5, 14, 30), True),
    ("12/5", (2026, 12, 5, 9, 0), False),
    ("2026-12-05 14点", (2026, 12, 5, 14, 0), True),
    ("20261205", (2026, 12, 5, 9, 0), False),
    (20261205, (2026, 12, 5, 9, 0), False),
    (datetime(2026, 12, 5, 14, 30), (2026, 12, 5, 14, 30), True),
    (date(2026, 12, 5), (2026, 12, 5, 9, 0), False),
    (46361, (2026, 12, 5, 9, 0), False),
    (46361 + 14.5 / 24, (2026, 12, 5, 14, 30), True),
]
SELFTEST_BAD = ["2026-12-18 下午3点", "明天上午", "待定", "2026-13-05", "14:30"]


def selftest():
    print("开标日历自检：日期解析与 .ics 折行\n")
    bad = 0
    for raw, want, want_has in SELFTEST:
        try:
            got, has = parse_dt(raw, 2026)
            ok = got.timetuple()[:5] == want and has == want_has
            if ok:
                print(f"  · {str(raw):<26} → {fmt_dt(got)}" + ("（有时点）" if has else ""))
            else:
                print(f"  ✘ {str(raw):<26} → {fmt_dt(got)}，应为 {want}")
                bad += 1
        except ValueError as e:
            print(f"  ✘ {str(raw):<26} → 报错：{e}")
            bad += 1
    for raw in SELFTEST_BAD:
        try:
            got, _ = parse_dt(raw, 2026)
            print(f"  ✘ 故意认不出的「{raw}」却解析成 {fmt_dt(got)}")
            bad += 1
        except ValueError:
            print(f"  · 故意认不出的「{raw}」→ 按预期报错")
    long_line = "DESCRIPTION:" + "某" * 80
    folded = fold_line(long_line)
    parts = folded.split(b"\r\n")
    if max(len(x) for x in parts) <= 75 and len(parts) > 1:
        print(f"  · 长行 {len(long_line.encode('utf-8'))} 字节 → 折成 {len(parts)} 行，最长 "
              f"{max(len(x) for x in parts)} 字节")
    else:
        print("  ✘ .ics 折行不对")
        bad += 1
    if bad:
        print(f"\n结论：{bad} 个用例不对，先别用。")
        return 2
    print(f"\n结论：{len(SELFTEST)} 个日期写法、{len(SELFTEST_BAD)} 个错误写法、折行，全部符合预期，可以 calendar。")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读 .xlsx、能写投标节点表")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx  # noqa: F401
        print(f"python-docx {getattr(docx, '__version__', '?')}：本技能不生成 Word，列在 requirements 里备用")
    except ImportError:
        print("python-docx 没装：不影响本技能（不生成 Word）")
    print("支持 .xlsx 和 .csv；.ics 用系统日历打开（Outlook、苹果日历、企业微信都能导入）")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺 openpyxl，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="bc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    def add_common(c):
        c.add_argument("file", nargs="?", help="投标项目表（.xlsx / .csv；不给就用当前目录的 投标项目示例.xlsx）")
        c.add_argument("--year", type=int, help="没有年份的日期按这一年补（默认按发布日，没发布日按今天）")
        c.add_argument("--today", help="倒计时基准日，写成 2026-12-04（默认系统今天）")
        c.add_argument("--sheet", help="Excel 有多个工作表时指定读哪个")

    c = s.add_parser("calendar", help="排开标日历：出 .ics 和投标节点表.xlsx")
    add_common(c)
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录，同名不覆盖）")

    c = s.add_parser("check", help="逐行校验表和日期写法（不带文件就跑内置自检）")
    add_common(c)

    c = s.add_parser("sample", help="造一份 9 个项目的示例表，故意留 3 处问题")
    c.add_argument("--out")

    return hk.run(p, {"calendar": cmd_calendar, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
