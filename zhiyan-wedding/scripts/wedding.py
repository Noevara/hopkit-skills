"""婚礼策划：看日子（星期、农历、节假日调休、民俗和热门日子提醒）、按婚期倒排筹备清单（Excel + 手机日历提醒）、
按桌数和城市算预算（Excel 带公式）、排当天流程表（几点几分、谁负责，Excel + Word）、按宾客名单排座位和桌卡。
全部在本机算，不联网、不要 Key、免费。"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import io
import math
import re
import sys
import uuid
from pathlib import Path

import hk_route as hk
import wd_rules as R

WEEK = "一二三四五六日"
DAY = dt.timedelta(days=1)


# ---------- 日子 ----------
def parse_day(s, what="日期"):
    m = re.fullmatch(r"\s*(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*[日号]?\s*", s or "")
    if not m:
        raise hk.UserError(f"{what}写成 2027-05-20：{s}")
    try:
        return dt.date(int(m[1]), int(m[2]), int(m[3]))
    except ValueError:
        raise hk.UserError(f"没有这一天：{s}") from None


def parse_month(s):
    m = re.fullmatch(r"\s*(\d{4})\s*[-/.年]\s*(\d{1,2})\s*月?\s*", s or "")
    if m and 1 <= int(m[2]) <= 12:
        return int(m[1]), int(m[2])
    return None


def parse_time(s):
    m = re.fullmatch(r"\s*(\d{1,2})\s*[:：点]\s*(\d{1,2})?\s*分?\s*", s or "")
    if not m or int(m[1]) > 23 or int(m[2] or 0) > 59:
        raise hk.UserError(f"时间写成 11:58 或 18:18：{s}")
    return int(m[1]) * 60 + int(m[2] or 0)


def hm(minutes):
    minutes %= 24 * 60
    return f"{minutes // 60:02d}:{minutes % 60:02d}"


def lunar(d):
    from lunar_python import Solar
    return Solar.fromYmd(d.year, d.month, d.day).getLunar()


def lunar_text(d, year=True):
    lu = lunar(d)
    return "农历" + (lu.getYearInGanZhi() + "年" if year else "") + lu.getMonthInChinese() + "月" + lu.getDayInChinese()


def date_text(d):
    return f"{d.year} 年 {d.month} 月 {d.day} 日（星期{WEEK[d.weekday()]}）"


def holiday(d):
    """(节假日名, 是不是调休上班)；没有返回 ("", False)"""
    try:
        from lunar_python.util import HolidayUtil
        h = HolidayUtil.getHoliday(d.year, d.month, d.day)
        if h:
            return h.getName(), bool(h.isWork())
    except Exception:  # noqa: BLE001
        pass
    return "", False


def festivals(d):
    from lunar_python import Solar
    lu = lunar(d)
    out = list(lu.getFestivals()) + list(Solar.fromYmd(d.year, d.month, d.day).getFestivals())
    jq = lu.getJieQi()
    if jq:
        out.append(jq)
    return out


def has_holiday_data(year):
    try:
        from lunar_python.util import HolidayUtil
        return bool(HolidayUtil.getHoliday(year, 10, 1))
    except Exception:  # noqa: BLE001
        return False


def day_notes(d, today=None):
    """一个日子的提醒：[(级别, 文字)]，级别 好 / 提醒 / 注意"""
    out = []
    name, work = holiday(d)
    if work:
        out.append(("注意", f"这天是{name}调休上班日，亲友要请假才能来"))
    elif name:
        out.append(("好", f"{name}放假，亲友有空，但酒店更紧张、更贵"))
    elif d.weekday() >= 5:
        out.append(("好", "周末，亲友方便来"))
    else:
        out.append(("提醒", f"星期{WEEK[d.weekday()]}是工作日，外地和上班的亲友不好来"))
    fs = festivals(d)
    for f in fs:
        for k, v in R.FEST_NOTE.items():
            if k in f:
                out.append(("注意", v))
    lu = lunar(d)
    m = abs(lu.getMonth())
    if m in R.LUNAR_NOTE:
        out.append(("提醒", R.LUNAR_NOTE[m]))
    if lu.getMonth() < 0:
        out.append(("提醒", "这个月是农历闰月，有的地方老人讲究"))
    if (d.month, d.day) in R.HOT:
        out.append(("提醒", R.HOT[(d.month, d.day)]))
    if (d.month, d.day) in R.EXAM:
        out.append(("提醒", R.EXAM[(d.month, d.day)]))
    if d.month in (7, 8):
        out.append(("提醒", "七八月天热，户外仪式和接亲要防暑，婚纱穿着辛苦"))
    if d.month in (12, 1, 2) and d.day:
        out.append(("提醒", "冬天户外拍照冷，婚纱外面备好披肩"))
    if today:
        left = (d - today).days
        if left < 0:
            out.append(("注意", "这个日子已经过了"))
        elif left < 90:
            out.append(("注意", f"离现在只有 {left} 天，酒店、婚庆可能订不到，抓紧"))
        elif left < 180:
            out.append(("提醒", f"离现在 {left} 天，时间偏紧，场地和婚庆这两周就要定"))
    yi = lu.getDayYi()
    ji = lu.getDayJi()
    if "嫁娶" in yi:
        out.append(("好", "黄历这天宜嫁娶（民俗说法，看家里在不在意）"))
    elif "嫁娶" in ji:
        out.append(("提醒", "黄历这天忌嫁娶（民俗说法，家里在意就换一天）"))
    return out


def cmd_date(a):
    today = parse_day(a.today, "--today") if a.today else dt.date.today()
    ym = parse_month(a.when)
    if ym:
        return month_days(ym[0], ym[1], a, today)
    d = parse_day(a.when)
    print(f"{date_text(d)}  {lunar_text(d)}")
    left = (d - today).days
    if left >= 0:
        print(f"离今天 {left} 天" + (f"（约 {left // 30} 个月）" if left >= 60 else ""))
    if not has_holiday_data(d.year):
        print(f"（{d.year} 年的放假安排还没公布，节假日和调休要等国务院通知出来再核对）")
    fs = festivals(d)
    if fs:
        print("当天：" + "、".join(fs))
    print()
    mark = {"好": "✔", "提醒": "△", "注意": "✘"}
    for lv, t in day_notes(d, today):
        print(f"{mark[lv]} {t}")
    near = [d + DAY * i for i in range(-7, 8) if i and (d + DAY * i).weekday() >= 5 and not holiday(d + DAY * i)[1]]
    if near:
        print("\n前后一周的周末：" + "、".join(f"{x.month}/{x.day}（{WEEK[x.weekday()]}，{lunar_text(x, False)[2:]}）" for x in near))
    print("\n民俗说法仅供参考；定日子主要看场地档期、两家方便、亲友能不能到。")
    return 0


def month_days(y, mo, a, today):
    d = dt.date(y, mo, 1)
    print(f"{y} 年 {mo} 月" + ("的周末和假期" if not a.all else "") + "：")
    if not has_holiday_data(y):
        print(f"（{y} 年的放假安排还没公布，下面只按周六日列）")
    hit = 0
    month_notes = set()
    while d.month == mo:
        name, work = holiday(d)
        off = (d.weekday() >= 5 and not work) or (name and not work)
        if a.all or off:
            notes = [t for lv, t in day_notes(d) if lv != "好" and not any(
                k in t for k in ("工作日", "天热", "冬天", "嫁娶", "农历"))]
            month_notes.update(t for lv, t in day_notes(d) if "农历" in t)
            lu = lunar(d)
            yi = "宜嫁娶" if "嫁娶" in lu.getDayYi() else ("忌嫁娶" if "嫁娶" in lu.getDayJi() else "")
            tag = f"[{name}{'调休上班' if work else '放假'}]" if name else ""
            print(f"  {mo:>2} 月 {d.day:>2} 日 星期{WEEK[d.weekday()]}  {lunar_text(d, False)[2:]:<6} {tag} {yi}".rstrip()
                  + ("  △ " + "；".join(n.split("：")[0] for n in notes) if notes else ""))
            hit += 1
        d += DAY
    if not hit:
        print("  （没有符合的日子）")
    for t in sorted(month_notes):
        print("\n△ 这个月有的日子：" + t)
    left = (dt.date(y, mo, 1) - today).days
    if left < 180:
        print(f"\n离这个月不到半年（{max(left, 0)} 天），热门周末的酒店可能已经订满，先打电话问档期。")
    print("\n「宜嫁娶」是黄历的民俗说法，仅供参考。看某一天的详细提醒：date 2027-05-22")
    return 0


# ---------- 输出 ----------
def out_dir(a, name):
    if a.out:
        f = Path(a.out).expanduser()
        f.mkdir(parents=True, exist_ok=True)
        return f
    f = hk.new_path(Path(name))
    f.mkdir(parents=True, exist_ok=True)
    return f


HEAD_FILL = "F6D5D9"


def xl_table(ws, header, rows, widths, fills=None):
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="DDDDDD")
    ws.append(header)
    for c in ws[ws.max_row]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center")
    top = ws.max_row
    for i, r in enumerate(rows):
        ws.append(list(r))
        color = fills[i] if fills else None
        for c in ws[ws.max_row]:
            c.alignment = Alignment(vertical="center", wrap_text=True)
            c.border = Border(bottom=thin)
            if color:
                c.fill = PatternFill("solid", fgColor=color)
    for i, w in enumerate(widths):
        ws.column_dimensions[chr(65 + i)].width = w
    ws.freeze_panes = ws.cell(row=top + 1, column=1)
    return top


def save_wb(wb, path):
    try:
        wb.save(str(path))
    except PermissionError:
        raise hk.UserError(f"存不进去，文件可能正开着：{path}") from None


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


def write_ics(path, events):
    """events: [(日期, 标题, 说明)]，全天事件，前一天早上 9 点提醒"""
    now = dt.datetime.now(dt.timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//wedding-plan//CN", "CALSCALE:GREGORIAN", "METHOD:PUBLISH"]
    for d, title, note in events:
        lines += ["BEGIN:VEVENT", f"UID:{uuid.uuid4()}", f"DTSTAMP:{now}",
                  f"DTSTART;VALUE=DATE:{d:%Y%m%d}", f"DTEND;VALUE=DATE:{d + DAY:%Y%m%d}",
                  f"SUMMARY:{esc(title)}", f"DESCRIPTION:{esc(note)}",
                  "BEGIN:VALARM", "ACTION:DISPLAY", f"DESCRIPTION:{esc(title)}", "TRIGGER:-PT15H", "END:VALARM",
                  "END:VEVENT"]
    lines.append("END:VCALENDAR")
    path.write_bytes(b"".join(fold(x) for x in lines))


# ---------- 筹备清单 ----------
def schedule(wed, today, skip=()):
    """[(日期, 状态, 类别, 事项, 说明)]；来不及的挤到前面，按原来顺序"""
    left = (wed - today).days
    longest = max(t[0] for t in R.TASKS)
    out = []
    for days, cat, item, note in R.TASKS:
        if any(s in item or s == cat for s in skip):
            continue
        due = wed - DAY * days
        state = ""
        if days >= 0 and due < today:
            frac = (longest - days) / max(longest - left, 1)
            due = today + DAY * round(frac * left * 0.4)
            state = "抓紧"
        out.append((due, state, cat, item, note))
    out.sort(key=lambda x: x[0])
    return out


def cmd_todo(a):
    import openpyxl
    wed = parse_day(a.date)
    today = parse_day(a.today, "--today") if a.today else dt.date.today()
    if wed <= today:
        raise hk.UserError(f"婚期 {wed} 不在今天之后；--today 可以改今天的日期")
    skip = []
    if a.no_honeymoon:
        skip.append("蜜月")
    if a.no_pickup:
        skip.append("婚车")
    if a.has_license:
        skip.append("领证")
    if a.has_photos:
        skip.append("婚纱照")
    items = schedule(wed, today, skip)
    folder = out_dir(a, f"婚礼筹备-{wed:%Y%m%d}")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "筹备清单"
    rows, fills = [], []
    for i, (d, st, cat, item, note) in enumerate(items, 1):
        rows.append([i, d, f"周{WEEK[d.weekday()]}", (wed - d).days, cat, item, note, "", "", st])
        fills.append("FDECEC" if st else ("FFF4D6" if d == wed else None))
    xl_table(ws, ["序号", "日期", "星期", "离婚礼几天", "类别", "事项", "要点", "谁负责", "办完打勾", "状态"],
             rows, [6, 12, 6, 10, 9, 28, 52, 10, 9, 8], fills)
    from openpyxl.worksheet.datavalidation import DataValidation
    dv = DataValidation(type="list", formula1='"✔,进行中"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"I2:I{ws.max_row}")
    for r in range(2, ws.max_row + 1):
        ws.cell(row=r, column=2).number_format = "yyyy-mm-dd"
    ws2 = wb.create_sheet("说明")
    for r in ([f"婚期：{date_text(wed)}　{lunar_text(wed)}"], [f"做表这天：{today}，离婚礼 {(wed - today).days} 天"],
              ["红色「抓紧」：按常规早该办了，排到了最近这段时间，先办这些"],
              ["「办完打勾」那列点一下可以选 ✔；「谁负责」写上名字，两家分工更清楚"],
              ["日历提醒：把 筹备提醒.ics 发到手机打开（或用邮件发给自己），每件事前一天早上 9 点提醒"]):
        ws2.append(r)
    ws2.column_dimensions["A"].width = 90
    xlsx = folder / "筹备清单.xlsx"
    save_wb(wb, xlsx)
    ics = folder / "筹备提醒.ics"
    write_ics(ics, [(d, ("【抓紧】" if st else "") + "婚礼筹备：" + item, note) for d, st, cat, item, note in items])
    print(f"婚期 {date_text(wed)}，{lunar_text(wed)}，离今天 {(wed - today).days} 天，共 {len(items)} 件事")
    late = [x for x in items if x[1]]
    if late:
        print(f"\n✘ 按常规有 {len(late)} 件事已经该办了，排在最前面（{late[0][0]} ~ {late[-1][0]}）：")
        for d, st, cat, item, note in late[:8]:
            print(f"  {d:%m-%d} {item}")
    soon = [x for x in items if x[0] <= today + DAY * 45][:10]
    print("\n最近一个半月要办的：" if soon else "\n接下来的几件事：")
    soon = soon or items[:5]
    for d, st, cat, item, note in soon:
        print(f"  {d:%m-%d} 周{WEEK[d.weekday()]}  {item}" + ("（抓紧）" if st else "") + f"\n      {note}")
    print(f"\n清单：{xlsx}\n日历提醒：{ics}（发到手机打开，导进日历）")
    name, work = holiday(wed)
    if work:
        print(f"\n注意：婚期是{name}调休上班日")
    return 0


# ---------- 预算 ----------
def parse_money(s):
    if not s:
        return None
    t = str(s).replace(",", "").replace("，", "").replace("元", "").strip()
    m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*(万|w|W|k|K|千)?", t)
    if not m:
        raise hk.UserError(f"金额写成 200000 或 20万：{s}")
    v = float(m[1]) * {"万": 10000, "w": 10000, "W": 10000, "k": 1000, "K": 1000, "千": 1000}.get(m[2] or "", 1)
    return int(round(v))


def city_col(s):
    s = (s or "二线").replace("城市", "")
    for k, v in R.CITY.items():
        if k in s:
            return v
    raise hk.UserError(f"城市写 一线、新一线、二线、三线、四线、县城：{s}")


def head_count(a):
    guests = a.guests
    tables = a.tables
    if not tables and not guests:
        raise hk.UserError("写上桌数（--tables 20）或人数（--guests 200）")
    if not tables:
        tables = math.ceil(guests * 1.1 / a.per)
    if not guests:
        guests = tables * a.per
    return tables, guests


def round_price(v):
    if v >= 1000:
        return int(round(v / 100) * 100)
    if v >= 100:
        return int(round(v / 10) * 10)
    return int(round(v))


def budget_rows(a):
    col = city_col(a.city)
    lv = R.LEVEL.get(a.level)
    if lv is None:
        raise hk.UserError("档次写 " + "、".join(R.LEVEL))
    tables, guests = head_count(a)
    qty = {"tables": tables, "one": 1, "guests": guests, "invites": math.ceil(guests / 2), "helpers": a.helpers}
    drop = set(a.drop or [])
    if a.no_honeymoon:
        drop.add("蜜月旅行")
    if a.no_photos:
        drop.add("婚纱照")
    if a.no_pickup:
        drop.add("婚车")
    rows = []
    for name, unit, p1, p2, p3, q, note in R.BUDGET:
        if any(d in name for d in drop):
            continue
        rows.append([name, unit, round_price((p1, p2, p3)[col] * lv), qty[q], note])
    return rows, tables, guests


def cmd_budget(a):
    import openpyxl
    from openpyxl.styles import Font, PatternFill
    rows, tables, guests = budget_rows(a)
    total = parse_money(a.total)
    folder = out_dir(a, "婚礼预算")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "预算"
    data = [[n, u, p, q, None, None, None, note] for n, u, p, q, note in rows]
    top = xl_table(ws, ["项目", "单位", "单价（元）", "数量", "预计（元）", "实际花了", "超出（实际-预计）", "说明"],
                   data, [14, 6, 11, 7, 12, 11, 15, 40])
    first, last = top + 1, top + len(data)
    for r in range(first, last + 1):
        ws.cell(row=r, column=5).value = f"=C{r}*D{r}"
        ws.cell(row=r, column=7).value = f'=IF(F{r}="","",F{r}-E{r})'
        for c in (3, 5, 6, 7):
            ws.cell(row=r, column=c).number_format = "#,##0"
    bold = Font(bold=True)
    fill = PatternFill("solid", fgColor="FFF4D6")
    sums = [("小计", f"=SUM(E{first}:E{last})", f"=SUM(F{first}:F{last})"),
            (f"备用金（{int(R.RESERVE * 100)}%）", f"=ROUND(E{last + 1}*{R.RESERVE},-2)", ""),
            ("总计", f"=E{last + 1}+E{last + 2}", f"=F{last + 1}"),
            ("每桌摊下来", f"=ROUND(E{last + 3}/{tables},0)", ""),
            ("每位宾客摊下来", f"=ROUND(E{last + 3}/{guests},0)", "")]
    if total:
        sums.append(("心里的总预算", total, ""))
        sums.append(("还剩（负数是超了）", f"=E{last + 6}-E{last + 3}", ""))
    for i, (k, e, f) in enumerate(sums):
        r = last + 1 + i
        ws.cell(row=r, column=1, value=k).font = bold
        ws.cell(row=r, column=5, value=e).number_format = "#,##0"
        if f:
            ws.cell(row=r, column=6, value=f).number_format = "#,##0"
        for c in range(1, 9):
            ws.cell(row=r, column=c).fill = fill
    ws2 = wb.create_sheet("说明")
    for t in (f"按 {tables} 桌、约 {guests} 位宾客、{a.city}城市、{a.level}档次估的，2026 年大致行情，各地差得多。",
              "单价、数量直接改，预计会自己重算；花了多少填进「实际花了」，看哪项超了。",
              "备用金留着应付加菜、加桌、临时加项。",
              "去问价时按这张表一项一项问，同一项至少比三家。"):
        ws2.append([t])
    ws2.column_dimensions["A"].width = 90
    path = folder / "预算.xlsx"
    save_wb(wb, path)
    sub = sum(p * q for _, _, p, q, _ in rows)
    reserve = round(sub * R.RESERVE / 100) * 100
    allsum = sub + reserve
    print(f"按 {tables} 桌、约 {guests} 人、{a.city}、{a.level}估（2026 年大致行情）：\n")
    w = max(len(r[0]) for r in rows)
    for n, u, p, q, note in sorted(rows, key=lambda r: -r[2] * r[3]):
        print(f"  {n}{'　' * (w - len(n))}  {p:>7,} × {q:<4}{u}  = {p * q:>9,}")
    print(f"\n  小计 {sub:,}，备用金 {reserve:,}，总计约 {allsum:,} 元"
          f"（每桌摊 {allsum // tables:,}，每位宾客摊 {allsum // guests:,}）")
    feast = next((p * q for n, _, p, q, _ in rows if n == "婚宴酒席"), 0)
    if feast:
        print(f"  酒席占 {feast * 100 // allsum}%")
    if total:
        diff = total - allsum
        if diff >= 0:
            print(f"\n✔ 心里的预算 {total:,}，还剩 {diff:,}")
        else:
            print(f"\n✘ 心里的预算 {total:,}，超了 {-diff:,}（{-diff * 100 // total}%）。能省的地方：")
            tips = [("婚庆布置", "布置换成简约款、只做仪式区，或找工作室不找大公司"),
                    ("婚宴酒席", "少几桌（名单再筛一遍）、换中档菜单、避开节假日"),
                    ("蜜月旅行", "改国内或推迟到淡季"), ("婚纱照", "选基础套餐，不加精修"),
                    ("当天摄影摄像", "只要摄影不要摄像，或单机位"), ("婚车", "头车加两三辆跟车就够"),
                    ("婚纱礼服", "婚纱租、敬酒服买")]
            names = {r[0] for r in rows}
            for k, t in tips:
                if k in names:
                    print(f"  · {k}：{t}")
            lower = [k for k, v in R.LEVEL.items() if v < R.LEVEL[a.level]]
            if lower:
                print(f"  · 整体换成「{lower[-1]}」档再算一遍：--level {lower[-1]}")
    print(f"\n预算表：{path}（单价、数量能改，带公式自动算）")
    print("参考价各地差得多，按这张表去问三家报价再定。")
    return 0


# ---------- Word ----------
def docx_new():
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name = "Microsoft YaHei"
    st.font.size = Pt(10.5)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
    for s in doc.sections:
        s.left_margin = s.right_margin = Cm(1.8)
        s.top_margin = s.bottom_margin = Cm(1.6)
    return doc


def docx_cn(run, size=None, bold=None, color=None):
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor
    run.font.name = "Microsoft YaHei"
    run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "微软雅黑")
    if size:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    return run


def docx_table(doc, header, rows, widths_cm):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm
    t = doc.add_table(rows=1, cols=len(header))
    t.style = "Table Grid"
    for i, h in enumerate(header):
        cell = t.rows[0].cells[i]
        cell.text = ""
        docx_cn(cell.paragraphs[0].add_run(h), bold=True)
        sh = OxmlElement("w:shd")
        sh.set(qn("w:val"), "clear")
        sh.set(qn("w:fill"), HEAD_FILL)
        cell._tc.get_or_add_tcPr().append(sh)
    for r in rows:
        cells = t.add_row().cells
        for i, v in enumerate(r):
            cells[i].text = ""
            docx_cn(cells[i].paragraphs[0].add_run(str(v)))
    t.autofit = False
    for i, w in enumerate(widths_cm):
        t.columns[i].width = Cm(w)
    for row in t.rows:
        for i, w in enumerate(widths_cm):
            row.cells[i].width = Cm(w)
    return t


def save_doc(doc, path):
    try:
        doc.save(str(path))
    except PermissionError:
        raise hk.UserError(f"存不进去，文件可能正开着：{path}") from None


# ---------- 当天流程 ----------
BRING = ["结婚证（有的地方仪式上要展示）、双方身份证", "婚戒（交给伴郎，仪式前再确认）", "手捧花、胸花",
         "红包：接亲、开门、改口、司机、化妆师、摄影、司仪（提前写好名字分好）", "礼金簿、签到笔、收礼金的包",
         "喜糖、喜烟、伴手礼（提前送到酒店）", "敬酒服、秀禾、换的鞋", "充电宝、纸巾、湿巾、针线包、双面胶、创可贴",
         "流程表打印几份：司仪、婚庆、摄影、伴郎伴娘、双方父母", "所有供应商的电话表"]


def flow_steps(a):
    pre = R.PICKUP if not a.no_pickup else R.NO_PICKUP
    skip = a.skip or []
    pre = [s for s in pre if not any(k in s[0] for k in skip)]
    cer = [s for s in R.CEREMONY if not any(k in s[0] for k in skip)]
    start = parse_time(a.start)
    rows = []
    t = start
    for name, mins, who, what in reversed(pre):
        m = a.drive if mins == "drive" else mins
        t -= m
        rows.insert(0, [t, m, name, who, what])
    # 新娘化妆和新郎准备、车队去新娘家同时进行：化妆在接亲开始前做完
    mk = next((r for r in rows if r[2].startswith("新娘化妆")), None)
    pick = next((r for r in rows if r[2].startswith("接亲")), None)
    if mk and pick:
        mk[0] = pick[0] - mk[1]
        rows.sort(key=lambda r: r[0])
    t = start
    tables = a.tables or 20
    for name, mins, who, what in cer:
        m = tables * R.TOAST_PER_TABLE if mins == "toast" else mins
        if mins == "toast":
            what = f"{tables} 桌约 {m} 分钟；" + what
        rows.append([t, m, name, who, what])
        t += m
    return rows, start, t


def cmd_flow(a):
    import openpyxl
    rows, start, end = flow_steps(a)
    d = parse_day(a.date) if a.date else None
    first = rows[0][0]
    folder = out_dir(a, f"婚礼当天流程-{d:%Y%m%d}" if d else "婚礼当天流程")
    title = "婚礼当天流程" + (f"　{date_text(d)}" if d else "")
    table = [[f"{hm(t)}-{hm(t + m)}" if m else hm(t), f"{m} 分钟" if m else "", n, who, what] for t, m, n, who, what in rows]
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "当天流程"
    hit = [i for i, r in enumerate(rows) if r[2].startswith("仪式")]
    fills = ["FFF4D6" if i in hit else None for i in range(len(rows))]
    xl_table(ws, ["时间", "多久", "环节", "谁负责", "要点"], table, [14, 9, 30, 22, 52], fills)
    ws2 = wb.create_sheet("要带的东西")
    xl_table(ws2, ["东西", "谁拿", "带了"], [[x, "", ""] for x in BRING], [60, 12, 8])
    ws3 = wb.create_sheet("联系电话")
    xl_table(ws3, ["谁", "名字", "电话"], [[x, "", ""] for x in ("司仪", "婚庆负责人", "酒店宴会经理", "摄影", "摄像",
                                                               "化妆师", "婚车车队", "伴郎", "伴娘", "记账人")], [16, 14, 18])
    xlsx = folder / "当天流程.xlsx"
    save_wb(wb, xlsx)
    doc = docx_new()
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    docx_cn(p.add_run(title), size=18, bold=True, color="B03A48")
    info = f"仪式 {hm(start)} 开始，全天 {hm(first)} ~ {hm(end)}" + (f"；{lunar_text(d)}" if d else "")
    if a.place:
        info += f"；地点：{a.place}"
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    docx_cn(p.add_run(info), size=10, color="666666")
    docx_table(doc, ["时间", "环节", "谁负责", "要点"], [[r[0], r[2], r[3], r[4]] for r in table], [2.8, 4.6, 3.6, 6.6])
    from docx.shared import Pt
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    docx_cn(p.add_run("要带的东西"), size=13, bold=True)
    for x in BRING:
        docx_cn(doc.add_paragraph().add_run("□ " + x))
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(14)
    docx_cn(p.add_run("联系电话"), size=13, bold=True)
    docx_table(doc, ["谁", "名字", "电话"], [[x, "", ""] for x in ("司仪", "婚庆负责人", "酒店宴会经理", "摄影", "化妆师",
                                                               "婚车车队", "伴郎", "伴娘", "记账人")], [4, 5, 6])
    docpath = folder / "当天流程.docx"
    save_doc(doc, docpath)
    print(title)
    print(f"仪式 {hm(start)} 开始；最早 {hm(first)} 起（{rows[0][2]}），{hm(end)} 左右结束\n")
    for r in table:
        print(f"  {r[0]:<12} {r[2]}" + (f"（{r[3]}）" if r[3] else ""))
    warn = []
    if first < 5 * 60:
        warn.append(f"最早 {hm(first)} 就要开始，太早了：接亲路上少算点时间（--drive）、或把仪式往后挪")
    if end > 24 * 60 or (start >= 17 * 60 and end > 22 * 60 + 30):
        warn.append(f"结束要到 {hm(end)}，晚宴偏晚，敬酒可以只敬主桌和长辈桌，其他桌一起敬")
    if (a.tables or 20) * R.TOAST_PER_TABLE > 90:
        warn.append("桌数多，一桌一桌敬要一个半小时以上，可以按区域几桌一起敬")
    if d:
        name, work = holiday(d)
        if work:
            warn.append(f"婚期是{name}调休上班日")
    for w in warn:
        print("\n△ " + w)
    print(f"\nExcel：{xlsx}\nWord（打印发给司仪、婚庆、伴郎伴娘）：{docpath}")
    print("时间按常见的流程估的，各地习俗不同，跟婚庆、司仪对一遍再定稿。")
    return 0


# ---------- 宾客和座位 ----------
SIDE_WORDS = {"男方": "男方", "新郎": "男方", "男": "男方", "女方": "女方", "新娘": "女方", "女": "女方", "共同": "共同", "双方": "共同"}
COUNT_RX = re.compile(r"[（(]\s*(\d+)\s*人?\s*[)）]$|[×xX*]\s*(\d+)$|\+\s*(\d+)$")


def side_of(s):
    for k, v in SIDE_WORDS.items():
        if s == k or s.startswith(k):
            return v
    return ""


def name_count(s):
    s = s.strip()
    m = COUNT_RX.search(s)
    if not m:
        return s, 1
    n = int(m[1] or m[2] or 0) if not m[3] else int(m[3]) + 1
    return s[:m.start()].strip(), max(n, 1)


def read_guests(src):
    """[(姓名, 哪方, 分组, 人数, 备注)]"""
    f = hk.need_file(src, ".txt", ".md", ".csv", ".xlsx", ".docx")
    rows = []
    if f.suffix.lower() in (".csv", ".xlsx"):
        if f.suffix.lower() == ".xlsx":
            from openpyxl import load_workbook
            ws = load_workbook(str(f), read_only=True, data_only=True).active
            table = [["" if v is None else str(v).strip() for v in r] for r in ws.iter_rows(values_only=True)]
        else:
            raw = f.read_bytes()
            text = next((raw.decode(e) for e in ("utf-8-sig", "gb18030") if _ok(raw, e)), raw.decode("utf-8", "ignore"))
            table = [[c.strip() for c in r] for r in csv.reader(io.StringIO(text))]
        table = [r for r in table if any(r)]
        if not table:
            raise hk.UserError(f"名单是空的：{f}")
        head = table[0]
        def col(*keys):
            return next((i for i, h in enumerate(head) if any(k in h for k in keys)), None)
        ci = {"name": col("姓名", "名字", "宾客", "客人"), "side": col("哪方", "男方", "女方", "方", "邀请人"),
              "group": col("分组", "关系", "类别", "组"), "n": col("人数", "几人", "几位"), "note": col("备注", "说明", "特殊")}
        body = table[1:] if ci["name"] is not None else table
        if ci["name"] is None:
            ci = {"name": 0, "side": 1 if len(head) > 1 else None, "group": 2 if len(head) > 2 else None,
                  "n": 3 if len(head) > 3 else None, "note": 4 if len(head) > 4 else None}
        get = lambda r, k: (r[ci[k]] if ci[k] is not None and ci[k] < len(r) else "")  # noqa: E731
        for r in body:
            name = get(r, "name")
            if not name:
                continue
            n = get(r, "n")
            try:
                n = max(int(float(n)), 1) if n else 1
            except ValueError:
                n = 1
            rows.append((name, side_of(get(r, "side")) or get(r, "side"), get(r, "group"), n, get(r, "note")))
        return rows
    text = hk.read_text(f)
    side, group = "", ""
    for line in text.splitlines():
        raw = line.strip()
        line = raw.lstrip("#-*· ").strip()
        if not line:
            continue
        if raw.startswith("#") and (len(line) > 15 or re.search(r"[，。「」！？]", line)):
            continue  # 说明文字
        m = re.match(r"^([^：:]{1,20})[：:](.*)$", line)
        if m:
            head, rest = m[1].strip(), m[2].strip()
            parts = re.split(r"[\s·/、，,]+", head)
            sd = next((side_of(x) for x in parts if side_of(x)), "")
            gp = " ".join(x for x in parts if not side_of(x))
            if not rest:
                side, group = sd or side, gp
                continue
            for nm in re.split(r"[、，,；;\s]+", rest):
                if nm:
                    nm, n = name_count(nm)
                    rows.append((nm, sd or side, gp or group, n, ""))
            continue
        toks = [t for t in re.split(r"[\s,，\t]+", line) if t]
        nm, n = name_count(toks[0])
        sd, gp, note = side, group, ""
        for t in toks[1:]:
            if side_of(t):
                sd = side_of(t)
            elif re.fullmatch(r"\d+人?", t):
                n = int(re.sub(r"\D", "", t))
            elif not gp or gp == group:
                gp = t
            else:
                note = (note + " " + t).strip()
        rows.append((nm, sd, gp, n, note))
    if not rows:
        raise hk.UserError(f"名单里没认出名字：{f}")
    return rows


def _ok(raw, enc):
    try:
        raw.decode(enc)
        return True
    except UnicodeDecodeError:
        return False


def is_main(name, group):
    if any(k in group for k in R.MAIN):
        return True
    return not group and any(k in name for k in R.MAIN)


def arrange(guests, per):
    """[(桌名, 哪方, [(姓名, 人数, 分组)])]"""
    main = [g for g in guests if is_main(g[0], g[2])]
    rest = [g for g in guests if not is_main(g[0], g[2])]
    tables = []
    if main:
        main = [("新人", "共同", "主桌", 2, "")] + main
        n = sum(g[3] for g in main)
        if n <= per:
            tables.append(["主桌", "共同", [(g[0], g[3], g[2], g[4]) for g in main]])
        else:
            for sd in ("男方", "女方", "共同", ""):
                part = [g for g in main if (g[1] or "") == sd]
                if part:
                    tables += pack(part, per, f"主桌（{sd}）" if sd else "主桌", sd)
    order = {"男方": 0, "女方": 1, "共同": 2}
    sides = sorted({g[1] or "" for g in rest}, key=lambda s: order.get(s, 3))
    for sd in sides:
        tables += pack([g for g in rest if (g[1] or "") == sd], per, "", sd)
    out = []
    no = 1
    for name, sd, people in tables:
        if not name:
            name = f"{no} 号桌"
            no += 1
        out.append((name, sd, people))
    return out


def pack(guests, per, name, side):
    groups = {}
    for g in guests:
        groups.setdefault(g[2] or "其他", []).append(g)
    chunks = []
    for gname, items in groups.items():
        size = sum(g[3] for g in items)
        cap = math.ceil(size / math.ceil(size / per)) if size > per else per
        cur, n = [], 0
        for g in items:
            if n + g[3] > cap and cur and (n + g[3] > per or n >= cap - 1):
                chunks.append(cur)
                cur, n = [], 0
            cur.append(g)
            n += g[3]
        chunks.append(cur)
    chunks.sort(key=lambda c: -sum(g[3] for g in c))
    tabs = []
    for c in chunks:
        size = sum(g[3] for g in c)
        for t in tabs:
            if t[0] + size <= per:
                t[0] += size
                t[1] += c
                break
        else:
            tabs.append([size, list(c)])
    return [[name, side, [(g[0], g[3], g[2], g[4]) for g in t[1]]] for t in tabs]


def cmd_seat(a):
    import openpyxl
    guests = read_guests(a.file)
    tables = arrange(guests, a.per)
    total = sum(g[3] for g in guests)
    spare = max(1, math.ceil(len(tables) * 0.1))
    folder = out_dir(a, "婚礼座位")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "按桌"
    rows, fills = [], []
    for name, sd, people in tables:
        groups = "、".join(dict.fromkeys(p[2] for p in people if p[2]))
        rows.append([name, sd, sum(p[1] for p in people), groups,
                     "、".join(p[0] + (f"（{p[1]}人）" if p[1] > 1 else "") for p in people),
                     "；".join(f"{p[0]}：{p[3]}" for p in people if p[3])])
        fills.append("FFF4D6" if name.startswith("主桌") else ("EAF2FB" if sd == "男方" else "FDECEC" if sd == "女方" else None))
    xl_table(ws, ["桌", "哪方", "人数", "都是谁", "坐的人", "要留意"], rows, [12, 7, 7, 22, 60, 30], fills)
    ws2 = wb.create_sheet("查桌号")
    who = sorted(((p[0], name, sd, p[1], p[2], p[3]) for name, sd, people in tables for p in people), key=lambda x: x[0])
    xl_table(ws2, ["姓名", "桌", "哪方", "几位", "分组", "备注"], who, [14, 12, 7, 6, 18, 24])
    ws2.auto_filter.ref = f"A1:F{ws2.max_row}"
    xlsx = folder / "座位表.xlsx"
    save_wb(wb, xlsx)
    doc = docx_new()
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt
    for i, (name, sd, people) in enumerate(tables):
        if i:
            doc.add_page_break()
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(150)
        docx_cn(p.add_run(a.title or ""), size=16, color="B03A48")
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        docx_cn(p.add_run(name), size=60, bold=True, color="B03A48")
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        docx_cn(p.add_run("　".join(x[0] for x in people)), size=16)
    card = folder / "桌卡.docx"
    save_doc(doc, card)
    sides = {}
    for g in guests:
        k = "主桌" if is_main(g[0], g[2]) else (g[1] or "没写哪方")
        sides[k] = sides.get(k, 0) + g[3]
    print(f"名单 {len(guests)} 条，共 {total} 人（" + "，".join(f"{k} {v}" for k, v in sides.items()) + f"），每桌 {a.per} 人" + ("，主桌另加新人 2 位" if "主桌" in sides else "") + "\n")
    for r in rows:
        print(f"  {r[0]:<8} {r[1] or '':<3} {r[2]:>2} 人  {r[3]}")
    print(f"\n共 {len(tables)} 桌，建议另备 {spare} 桌（临时多来的人），跟酒店订 {len(tables)}+{spare} 桌、保底按 {len(tables)} 桌谈")
    notes = [f"{r[0]}　{r[5]}" for r in rows if r[5]]
    if notes:
        print("\n要留意（素食、小孩、行动不便等，提前告诉酒店）：\n  " + "\n  ".join(notes))
    thin = [r[0] for r in rows if r[2] <= a.per - 4 and not r[0].startswith("主桌")]
    if thin:
        print("△ 这几桌人少：" + "、".join(thin) + "，可以和同一方别的桌并，或安排工作人员、司机坐")
    if not any(r[0].startswith("主桌") for r in rows):
        print("△ 没认出主桌的人：在分组里写「主桌」或「父母」「证婚人」就会单独排")
    if "没写哪方" in sides:
        print("△ 有人没写男方还是女方，排在最后；补上「男方」「女方」会和同一方坐一起")
    print(f"\n座位表：{xlsx}（「查桌号」那页按名字排，迎宾时查）\n桌卡：{card}（一桌一页，打印放桌上）")
    return 0


# ---------- 示例和检查 ----------
SAMPLE = """# 每行一个人或一家，也可以「分组：名字、名字」一起写；（3）表示一家来 3 位
主桌：新郎父母（2）、新娘父母（2）、证婚人王老师、新郎爷爷奶奶（2）

男方 亲戚：大伯一家（3）、二姑一家（4）、小舅一家（3）、表哥（2）、堂姐一家（3）
男方 大学同学：张伟、李强、王磊（2）、刘洋、陈杰、赵鹏（2）、孙浩
男方 同事：周敏、吴昊、郑凯、冯涛、何静、许亮（2）、马超
女方 亲戚：大姨一家（3）、舅舅一家（4）、姑姑一家（3）、表妹、外婆家亲戚（5）
女方 闺蜜：林小雨、陈思思、黄婷婷（2）、杨柳、宋佳
女方 同事：钱多多、唐糖、韩梅、曹颖（2）、彭丽、高原、蒋薇
共同 朋友：老周夫妇（2）、阿杰一家（3）
"""


def cmd_sample(a):
    folder = Path(a.out or "婚礼示例").expanduser()
    folder.mkdir(parents=True, exist_ok=True)
    f = folder / "宾客名单.txt"
    f.write_text(SAMPLE, encoding="utf-8")
    print(f"示例名单：{f}")
    print("名单写法：每行「哪方 分组：名字、名字（几位）」，主桌的人写在「主桌：」后面；也可以用 Excel，列：姓名、哪方、分组、人数、备注。")
    print(f'试一下：seat "{f}"　｜　todo --date 2027-05-22　｜　budget --tables 20 --city 二线　｜　flow --start 11:58 --tables 20')
    return 0


def doctor():
    import docx  # noqa: F401
    import lunar_python  # noqa: F401
    import openpyxl
    print(f"Python {sys.version.split()[0]}，openpyxl {openpyxl.__version__}，python-docx 可用，lunar_python 可用")
    years = [y for y in range(dt.date.today().year, dt.date.today().year + 3) if has_holiday_data(y)]
    print("法定节假日和调休数据：" + ("、".join(map(str, years)) + " 年" if years else "没有（只按周六日算）"))
    print("预算参考价是 2026 年大致行情，各地差得多。")
    print("这个技能不联网、不用 Key。")
    print("结论：可以用。")
    return 0


def main(argv=None):
    p = argparse.ArgumentParser(prog="wedding.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("date", help="看日子：某一天（2027-05-22）或某个月（2027-05）")
    c.add_argument("when", help="2027-05-22 或 2027-05")
    c.add_argument("--all", action="store_true", help="列整个月，不只周末")
    c.add_argument("--today", help="按哪天算离婚礼还有几天，默认今天")
    c = s.add_parser("todo", help="按婚期倒排筹备清单（Excel + 日历提醒）")
    c.add_argument("--date", required=True, help="婚期 2027-05-22")
    c.add_argument("--today", help="从哪天开始排，默认今天")
    c.add_argument("--no-honeymoon", action="store_true", help="不去蜜月")
    c.add_argument("--no-pickup", action="store_true", help="不接亲、不要婚车")
    c.add_argument("--has-license", action="store_true", help="已经领证")
    c.add_argument("--has-photos", action="store_true", help="婚纱照已经拍了")
    c.add_argument("--out")
    c = s.add_parser("budget", help="按桌数、城市、档次算预算（Excel 带公式）")
    c.add_argument("--tables", type=int, help="桌数")
    c.add_argument("--guests", type=int, help="宾客人数（没写桌数时按每桌人数算桌数）")
    c.add_argument("--per", type=int, default=10, help="每桌几人，默认 10")
    c.add_argument("--city", default="二线", help="一线、新一线、二线、三线、四线、县城")
    c.add_argument("--level", default="中档", help="、".join(R.LEVEL))
    c.add_argument("--total", help="心里的总预算，比如 20万")
    c.add_argument("--helpers", type=int, default=4, help="伴郎伴娘一共几位，默认 4")
    c.add_argument("--no-honeymoon", action="store_true")
    c.add_argument("--no-photos", action="store_true", help="婚纱照已拍或不拍")
    c.add_argument("--no-pickup", action="store_true", help="不要婚车")
    c.add_argument("--drop", nargs="+", help="去掉某几项，比如 司仪 婚戒")
    c.add_argument("--out")
    c = s.add_parser("flow", help="当天流程表：按仪式开始时间往前往后排（Excel + Word）")
    c.add_argument("--start", default="11:58", help="仪式开始时间，默认 11:58")
    c.add_argument("--date", help="婚期，写上会印在表头")
    c.add_argument("--place", help="酒店和厅名")
    c.add_argument("--tables", type=int, help="桌数，算敬酒要多久，默认 20")
    c.add_argument("--drive", type=int, default=30, help="接亲路上单程几分钟，默认 30")
    c.add_argument("--no-pickup", action="store_true", help="不接亲，直接在酒店")
    c.add_argument("--skip", nargs="+", help="去掉某几个环节，比如 新郎家 换敬酒服")
    c.add_argument("--out")
    c = s.add_parser("seat", help="按宾客名单排座位、出桌卡")
    c.add_argument("file", help="名单 .txt / .xlsx / .csv / .docx")
    c.add_argument("--per", type=int, default=10, help="每桌几人，默认 10")
    c.add_argument("--title", help="桌卡上方的一行字，比如 张三 & 李四 婚礼")
    c.add_argument("--out")
    c = s.add_parser("sample", help="出示例宾客名单")
    c.add_argument("--out")
    return hk.run(p, {"date": cmd_date, "todo": cmd_todo, "budget": cmd_budget, "flow": cmd_flow,
                      "seat": cmd_seat, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
