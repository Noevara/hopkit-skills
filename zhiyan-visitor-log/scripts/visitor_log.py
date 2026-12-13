"""访客登记台账：读访客记录（日期、姓名、单位、电话、被访人、部门、事由、进入时间、离开时间、
证件类型、证件号、随行人数、是否预约），算来访时长、未签退、超时（默认 4 小时）、预约率，
按部门和被访人汇总接待人次（含随行），查离开早于进入、手机号不是 11 位、证件号缺失、
同一人同日重复登记；输出里证件号和电话一律脱敏。
出访客台账、接待汇总、异常清单三份 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from datetime import date, datetime, time, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("访客台账只按登记表里的记录算：时长按进入、离开时间相减，跨零点的按同一天算；"
            "证件号、电话在输出里一律脱敏，原始值不写进任何文件。")

MAX_HOURS = Decimal("4")       # 来访超过几小时算超时

# ---------- 表头 ----------

VIS_ALIASES = {
    "date": ("日期", "来访日期", "登记日期", "到访日期", "进入日期", "接待日期", "登记时间"),
    "name": ("姓名", "访客姓名", "来访人", "来访人姓名", "访客", "客人姓名"),
    "org": ("单位", "访客单位", "来访单位", "工作单位", "公司", "所属单位", "所在单位"),
    "phone": ("电话", "手机", "手机号", "手机号码", "联系电话", "联系方式", "电话号码", "电话号"),
    "host": ("被访人", "被访人姓名", "接待人", "受访人", "约见人", "会见人", "被访者", "接待人员"),
    "dept": ("部门", "被访部门", "接待部门", "受访部门", "所属部门", "接待单位"),
    "reason": ("事由", "来访事由", "来访目的", "目的", "事项", "事由说明", "来访事项"),
    "enter": ("进入时间", "进入", "来访时间", "入场时间", "入厂时间", "签到时间", "到达时间", "进门时间"),
    "leave": ("离开时间", "离开", "签退时间", "离场时间", "出厂时间", "出门时间", "结束时间"),
    "idtype": ("证件类型", "证件种类", "证件类别", "证件"),
    "idno": ("证件号", "证件号码", "身份证号", "身份证号码", "证件编号", "身份证", "证件编码"),
    "comp": ("随行人数", "随行", "同行人数", "陪同人数", "随行人", "随行人员", "同行"),
    "booked": ("是否预约", "预约", "预约情况", "有无预约", "已预约", "提前预约"),
    "note": ("备注", "说明", "备注说明", "情况说明"),
}
VIS_ORDER = ["date", "name", "org", "phone", "host", "dept", "reason", "enter", "leave",
             "idtype", "idno", "comp", "booked", "note"]
VIS_NAME = {"date": "日期", "name": "姓名", "org": "单位", "phone": "电话", "host": "被访人",
            "dept": "部门", "reason": "事由", "enter": "进入时间", "leave": "离开时间",
            "idtype": "证件类型", "idno": "证件号", "comp": "随行人数", "booked": "是否预约",
            "note": "备注"}

BOOKED_YES = ("是", "已预约", "有", "预约", "y", "yes", "true", "1", "√", "对", "已约", "已登记")
BOOKED_NO = ("否", "未预约", "无", "没", "n", "no", "false", "0", "×", "未约", "没预约", "未登记")

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
TIME_RE = re.compile(r"(?<!\d)(?P<h>\d{1,2})\s*[:：]\s*(?P<mi>\d{2})(?:\s*[:：]\s*(?P<s>\d{2}))?(?!\d)")
EXCEL_EPOCH = date(1899, 12, 30)

# 备注里可能被顺手写进去的手机号、身份证号，输出前一起打星
MOBILE_RE = re.compile(r"(?<!\d)(?P<p>1[3-9]\d{9})(?!\d)")
IDCARD_RE = re.compile(r"(?<![0-9A-Za-z])(?P<i>\d{17}[\dXx])(?![0-9A-Za-z])")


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


def score_vis(cols):
    if "date" not in cols or "name" not in cols or "enter" not in cols:
        return -1
    return (len(cols) + (2 if "leave" in cols else 0) + (2 if "host" in cols else 0)
            + (2 if "phone" in cols else 0))


def find_vis_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, VIS_ALIASES, VIS_ORDER)
        sc = score_vis(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


# ---------- 读文件 ----------

def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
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
    m = DATE_RE.search(str(v).strip())
    if not m:
        return None
    try:
        if m.group("y4"):
            return date(int(m.group("y4")), int(m.group("m4")), int(m.group("d4")))
        return date(int(m.group("y8")), int(m.group("m8")), int(m.group("d8")))
    except ValueError:
        return None


def parse_dt(v, base):
    """进入 / 离开时间。只有时刻的（09:15、Excel 时间）按登记日期补日期；
    带日期的按写的日期算，跨零点就写「2026-12-05 01:20」这种。"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v
    if isinstance(v, time):
        return datetime.combine(base, v) if base else None
    if isinstance(v, date):
        return None            # 只有日期没有时刻
    if isinstance(v, (int, float)):
        x = float(v)
        if 0 <= x < 1:
            if base is None:
                return None
            return datetime.combine(base, time()) + timedelta(seconds=int(round(x * 86400)))
        if 20000 <= x <= 80000:
            return datetime(1899, 12, 30) + timedelta(days=x)
        return None
    s = str(v).strip()
    if not s:
        return None
    d = parse_date(s)
    m = TIME_RE.search(s)
    if m:
        try:
            hh, mi = int(m.group("h")), int(m.group("mi"))
            ss = int(m.group("s") or 0)
            t = time(hh, mi, ss)
        except ValueError:
            return None
        if d is not None:
            return datetime.combine(d, t)
        if base is not None:
            return datetime.combine(base, t)
        return None
    if d is not None:
        return None            # 日期有了，时刻缺
    return None


def parse_int(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, int):
        return v
    if isinstance(v, float):
        return int(v) if float(v).is_integer() else None
    s = str(v).strip()
    if re.fullmatch(r"[+-]?\d+", s):
        return int(s)
    return None


def parse_booked(v):
    if v is None:
        return None
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return bool(v)
    t = norm(v)
    if not t:
        return None
    if t in BOOKED_NO or "未预约" in t or "没预约" in t:
        return False
    if t in BOOKED_YES:
        return True
    if "预约" in t:
        return True
    return None


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def fmt_d(d):
    return "" if d is None else d.isoformat()


def fmt_t(dt):
    return "" if dt is None else dt.strftime("%Y-%m-%d %H:%M") if dt.hour or dt.minute else dt.strftime("%Y-%m-%d")


def fmt_min(m):
    if m is None:
        return "—"
    if m < 60:
        return f"{m} 分钟"
    return f"{m // 60} 小时 {m % 60} 分"


def mask_id(s):
    """证件号：保留前 3 后 4，中间逐位打星；不足 8 位的只留首尾各 1 位。"""
    s = re.sub(r"\s+", "", str(s or ""))
    n = len(s)
    if n == 0:
        return ""
    if n >= 8:
        return s[:3] + "*" * (n - 7) + s[-4:]
    if n >= 3:
        return s[:1] + "*" * (n - 2) + s[-1:]
    return "*" * n


def mask_phone(s):
    """电话：11 位手机号打星第 4–7 位（138****5678）；其他长度保留前 3 后 4，中间打星。"""
    d = re.sub(r"\D", "", str(s or ""))
    n = len(d)
    if n == 0:
        return ""
    if n >= 8:
        return d[:3] + "*" * (n - 7) + d[-4:]
    if n >= 4:
        return d[:1] + "*" * (n - 2) + d[-1:]
    return "*" * n


def scrub(s):
    """备注、事由里顺手写进去的手机号、身份证号也打星。"""
    t = str(s or "")
    t = MOBILE_RE.sub(lambda m: mask_phone(m.group("p")), t)
    t = IDCARD_RE.sub(lambda m: mask_id(m.group("i")), t)
    return t


# ---------- 解析 ----------

def parse_visitors(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        name = str(g("name") or "").strip()
        if name.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        d = parse_date(g("date"))
        enter = parse_dt(g("enter"), d)
        if d is None and enter is not None:
            d = enter.date()
        leave = parse_dt(g("leave"), d)
        if leave is not None and enter is not None and leave.date() != enter.date() and d is None:
            d = enter.date()
        rec = {
            "row": i + 1,
            "date": d,
            "name": name,
            "org": str(g("org") or "").strip(),
            "phone": str(g("phone") or "").strip(),
            "host": str(g("host") or "").strip(),
            "dept": str(g("dept") or "").strip(),
            "reason": str(g("reason") or "").strip(),
            "enter": enter,
            "leave": leave,
            "idtype": str(g("idtype") or "").strip(),
            "idno": str(g("idno") or "").strip(),
            "comp_raw": str(g("comp") or "").strip(),
            "booked": parse_booked(g("booked")),
            "note": str(g("note") or "").strip(),
            "raw_date": str(g("date") or "").strip(),
            "raw_enter": str(g("enter") or "").strip(),
            "raw_leave": str(g("leave") or "").strip(),
        }
        out.append(rec)
    return out


# ---------- 计算 ----------

def analyze(rows, max_hours):
    recs = []
    problems = []

    def add(lv, who, row, what, fix):
        problems.append({"lv": lv, "who": who or "访客", "row": row, "what": what, "fix": fix})

    limit_min = int((Decimal(str(max_hours)) * Decimal(60)).quantize(Decimal("1"), ROUND_HALF_UP))

    for r in rows:
        e = dict(r)
        e["status"] = set()
        e["minutes"] = None
        e["persons"] = 1

        if e["date"] is None:
            add("✘", e["name"], e["row"],
                f"日期认不出：{e.get('raw_date') or '（空）'}",
                "改成 2026-12-05、2026/12/5、2026年12月5日、20261205 或 Excel 日期；"
                "日期用来分组和查重复登记，不能空着")
        if not e["name"]:
            add("✘", e["name"], e["row"], "缺访客姓名", "补上姓名：同一人同日重复登记也靠姓名查")

        # 随行人数
        comp = parse_int(e.get("comp_raw"))
        if e.get("comp_raw") and comp is None:
            add("✘", e["name"], e["row"], f"随行人数认不出：{e['comp_raw']}",
                "填 0 或正整数；没有随行就写 0，别写「无」「两人」")
            comp = 0
        if comp is None:
            comp = 0
        if comp < 0:
            add("✘", e["name"], e["row"], f"随行人数是 {comp}，不能为负", "填 0 或正整数")
            comp = 0
        e["comp"] = comp
        e["persons"] = 1 + comp

        # 进入 / 离开
        if e["enter"] is None:
            add("✘", e["name"], e["row"],
                f"进入时间认不出或为空：{e.get('raw_enter') or '（空）'}",
                "写 09:15 或 2026-12-05 09:15；只有日期没有几点也算缺")
        elif e["leave"] is None:
            e["status"].add("未签退")
            add("⚠", e["name"], e["row"], "没填离开时间（未签退）",
                "访客离开时补上离开时间；当天没走完的，第二天补签退，别一直挂着")
        else:
            secs = (e["leave"] - e["enter"]).total_seconds()
            if secs < 0:
                e["status"].add("时间倒挂")
                add("✘", e["name"], e["row"],
                    f"离开 {fmt_t(e['leave'])} 早于进入 {fmt_t(e['enter'])}（时间倒挂）",
                    "按同一天算的：如果确实跨零点（夜访、值守），把离开写成带日期的 "
                    "「2026-12-06 01:20」；否则就是时间填反了")
            elif secs == 0:
                e["minutes"] = 0
                add("⚠", e["name"], e["row"], "进入和离开时间相同（0 分钟）",
                    "核对是不是只登记了进门、离开时间还没填")
            else:
                e["minutes"] = int((Decimal(int(secs)) / Decimal(60)).quantize(
                    Decimal("1"), ROUND_HALF_UP))
                if e["minutes"] > limit_min:
                    e["status"].add("超时")
                    add("⚠", e["name"], e["row"],
                        f"来访 {fmt_min(e['minutes'])}，超过 {max_hours} 小时（{limit_min} 分钟）",
                        "超过阈值的访客要确认是不是还在园区；长期驻场的办临时出入证，别按访客记")

        # 电话、证件
        digits = re.sub(r"\D", "", e["phone"])
        e["phone_mask"] = mask_phone(e["phone"])
        if not digits:
            add("⚠", e["name"], e["row"], "缺联系电话",
                "补上 11 位手机号：临时找不到人、事后追溯都靠它")
        elif len(digits) != 11:
            add("⚠", e["name"], e["row"],
                f"电话是 {len(digits)} 位，不是 11 位手机号",
                "核对是不是漏写或多写；座机请写成「区号-号码」并在备注注明")

        e["idno_mask"] = mask_id(e["idno"])
        if not e["idno"]:
            add("⚠", e["name"], e["row"], "缺证件号",
                "补上身份证号或其他证件号；输出里会脱敏，只留前 3 后 4")

        if not e["host"]:
            add("⚠", e["name"], e["row"], "缺被访人",
                "补上被访人：访客是来找谁的，接待汇总和事后追溯都靠这一列")
        if not e["dept"]:
            add("·", e["name"], e["row"], "缺被访部门", "补上被访部门，按部门汇总接待量才完整")
        if not e["reason"]:
            add("·", e["name"], e["row"], "缺来访事由", "写清楚来做什么（洽谈、送货、面试、维修……）")
        if e["booked"] is None:
            e["booked"] = False
            add("·", e["name"], e["row"], "是否预约没填，按未预约算",
                "填「是 / 否」；预约率按这一列算")

        recs.append(e)

    # 同一人同日重复登记
    seen = {}
    for e in recs:
        if not e["name"] or e["date"] is None:
            continue
        key = (norm(e["name"]), e["date"])
        if key in seen:
            first = seen[key]
            e["status"].add("重复登记")
            add("⚠", e["name"], e["row"],
                f"与第 {first['row']} 行同名同日重复登记（{e['date'].isoformat()}）",
                "同一天进出多次的合成一条写总时长，或者补写事由区分；"
                "确实来了两次的，在备注写清第二次来做什么")
        else:
            seen[key] = e

    # 同一天同一手机号、姓名不同
    by_phone = {}
    for e in recs:
        d = re.sub(r"\D", "", e["phone"])
        if len(d) != 11 or e["date"] is None or not e["name"]:
            continue
        by_phone.setdefault((d, e["date"]), []).append(e)
    for (_d, _day), es in by_phone.items():
        names = {norm(x["name"]) for x in es}
        if len(names) > 1:
            add("⚠", es[-1]["name"], es[-1]["row"],
                f"同一手机号当天登记了 {len(names)} 个不同姓名（第 "
                f"{'、'.join(str(x['row']) for x in es)} 行）",
                "核对是不是一个人用了别人的号，或者姓名写错；访客身份要和证件对得上")

    for e in recs:
        if not e["status"]:
            e["status"].add("正常")

    signed = [e for e in recs if e["minutes"] is not None]
    total = len(recs)
    persons = sum(e["persons"] for e in recs)
    unsigned = [e for e in recs if "未签退" in e["status"]]
    overtime = [e for e in recs if "超时" in e["status"]]
    inverted = [e for e in recs if "时间倒挂" in e["status"]]
    dup = [e for e in recs if "重复登记" in e["status"]]
    booked = [e for e in recs if e["booked"]]
    avg_min = (sum(e["minutes"] for e in signed) / len(signed)) if signed else None
    max_min = max((e["minutes"] for e in signed), default=None)

    def group(key, empty):
        g = {}
        for e in recs:
            k = e[key] or empty
            s = g.setdefault(k, {"n": 0, "persons": 0, "signed": 0, "unsigned": 0,
                                 "overtime": 0, "minutes": 0, "booked": 0, "dept": set()})
            s["n"] += 1
            s["persons"] += e["persons"]
            if e["minutes"] is not None:
                s["signed"] += 1
                s["minutes"] += e["minutes"]
            if "未签退" in e["status"]:
                s["unsigned"] += 1
            if "超时" in e["status"]:
                s["overtime"] += 1
            if e["booked"]:
                s["booked"] += 1
            if e["dept"]:
                s["dept"].add(e["dept"])
        return g

    by_dept = group("dept", "未填部门")
    by_host = group("host", "未填被访人")

    order = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: (order[p["lv"]], p["row"] or 0))

    return {
        "rows": recs, "problems": problems, "total": total, "persons": persons,
        "signed": len(signed), "unsigned": len(unsigned), "overtime": len(overtime),
        "inverted": len(inverted), "duplicate": len(dup), "booked": len(booked),
        "book_rate": (Decimal(len(booked)) / Decimal(total)) if total else Decimal("0"),
        "avg_min": avg_min, "max_min": max_min, "limit_min": limit_min,
        "by_dept": by_dept, "by_host": by_host,
        "cap": sum(e["persons"] for e in recs),
    }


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+", str(v)))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def _head(ws, row, head, fill, border, center, bold=True):
    from openpyxl.styles import Font
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=bold)
        c.fill = fill
        c.alignment = center
        c.border = border


def build_ledger(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "访客明细"
    head = ["序号", "日期", "姓名", "单位", "电话（脱敏）", "被访人", "部门", "事由",
            "进入时间", "离开时间", "来访时长（分钟）", "来访时长", "随行人数", "接待人次",
            "证件类型", "证件号（脱敏）", "是否预约", "状态", "备注"]
    ws.append([f"访客登记台账（共 {res['total']} 条，接待 {res['persons']} 人次；"
               f"证件号、电话已脱敏）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _head(ws, 3, head, head_fill, box, center, bold=True)
    r0 = 4
    for i, e in enumerate(res["rows"], 1):
        ws.append([i, fmt_d(e["date"]), scrub(e["name"]), scrub(e["org"]), e["phone_mask"],
                   scrub(e["host"]), scrub(e["dept"]), scrub(e["reason"]),
                   e["enter"].strftime("%H:%M") if e["enter"] else "",
                   e["leave"].strftime("%H:%M") if e["leave"] else "",
                   e["minutes"], fmt_min(e["minutes"]), e["comp"], e["persons"],
                   scrub(e["idtype"]), e["idno_mask"], "是" if e["booked"] else "否",
                   "、".join(sorted(e["status"])),
                   scrub(e["note"])])
        r = r0 + i - 1
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = box
        if "时间倒挂" in e["status"] or e["enter"] is None or e["date"] is None:
            fill = red
        elif "未签退" in e["status"] or "超时" in e["status"]:
            fill = yellow
        else:
            fill = None
        if fill:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = fill
    tot = r0 + len(res["rows"])
    ws.cell(tot, 1, "合计").font = Font(bold=True)
    ws.cell(tot, 2, f"{res['total']} 条").font = Font(bold=True)
    ws.cell(tot, 13, sum(e["comp"] for e in res["rows"])).font = Font(bold=True)
    ws.cell(tot, 14, res["persons"]).font = Font(bold=True)
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).font = Font(bold=True)
        ws.cell(tot, j).fill = green
        ws.cell(tot, j).border = box
    for j, w in enumerate([6, 11, 10, 20, 15, 10, 10, 18, 9, 9, 12, 13, 9, 9,
                           10, 20, 9, 14, 18], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("口径说明")
    ws2["A1"] = "这份台账怎么算的"
    ws2["A1"].font = Font(bold=True, size=12)
    notes = [
        ("来访时长", "离开时间 − 进入时间，按分钟四舍五入；只有时刻的按登记日期补日期"),
        ("未签退", "离开时间为空；记录标黄，第二天补签退"),
        ("超时", f"来访时长超过 {meta['max_hours']} 小时（{res['limit_min']} 分钟，--max-hours 可改）"),
        ("时间倒挂", "离开早于进入；按同一天算，跨零点请把离开写成带日期的时间"),
        ("接待人次", "1 + 随行人数：一条登记至少 1 人"),
        ("预约率", "是否预约=是 的登记条数 ÷ 总登记条数"),
        ("重复登记", "同一姓名、同一天出现多次，后出现的标出来"),
        ("脱敏", "证件号保留前 3 后 4，中间打星；11 位手机号打星第 4–7 位；备注里的手机号、身份证号也一起打星"),
        ("口径", "只统计登记表里的记录，没登记的不算；访客实际在园时间以门禁记录为准"),
    ]
    for i, (k, v) in enumerate(notes, 3):
        ws2.cell(i, 1, k).font = Font(bold=True)
        ws2.cell(i, 2, v)
        ws2.cell(i, 1).border = box
        ws2.cell(i, 2).border = box
        ws2.cell(i, 2).alignment = Alignment(vertical="top", wrap_text=True)
    ws2.column_dimensions["A"].width = 14
    ws2.column_dimensions["B"].width = 78

    wb.save(str(out))
    return len(res["rows"])


def build_reception(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "总览"
    ws.append(["项目", "数值", "说明"])
    _head(ws, 1, ["项目", "数值", "说明"], head_fill, box, center)
    overview = [
        ("登记条数", res["total"], "表里的访客记录数"),
        ("接待人次", res["persons"], "条数 + 随行人数合计"),
        ("已签退", res["signed"], "有离开时间、能算出时长的记录"),
        ("未签退", res["unsigned"], "离开时间为空，要补"),
        ("超时", res["overtime"], f"来访超过 {meta['max_hours']} 小时"),
        ("时间倒挂", res["inverted"], "离开早于进入，要核对"),
        ("重复登记", res["duplicate"], "同名同日出现多次"),
        ("预约条数", res["booked"], "是否预约=是"),
        ("预约率", float(res["book_rate"]), "预约条数 ÷ 登记条数"),
        ("平均来访时长（分钟）", None if res["avg_min"] is None else round(res["avg_min"], 1),
         "只算已签退且时间正常的记录"),
        ("最长来访（分钟）", res["max_min"], "已签退记录里的最大值"),
        ("涉及部门", len(res["by_dept"]), "含「未填部门」"),
        ("涉及被访人", len(res["by_host"]), "含「未填被访人」"),
    ]
    for i, (k, v, note) in enumerate(overview, 2):
        ws.cell(i, 1, k).border = box
        c = ws.cell(i, 2, v)
        c.border = box
        if k == "预约率":
            c.number_format = "0.0%"
        ws.cell(i, 3, note).border = box
        ws.cell(i, 1).font = Font(bold=(k == "接待人次"))
    for j, w in enumerate([20, 12, 40], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    def sheet(name, data, keyname, extra_dept=False):
        s = wb.create_sheet(name)
        head = [keyname] + (["部门"] if extra_dept else []) + \
               ["登记条数", "接待人次", "已签退", "未签退", "超时", "平均来访时长（分钟）",
                "预约条数", "预约率"]
        s.append(head)
        _head(s, 1, head, head_fill, box, center)
        items = sorted(data.items(), key=lambda kv: (-kv[1]["persons"], kv[0]))
        for i, (k, v) in enumerate(items, 2):
            avg = round(v["minutes"] / v["signed"], 1) if v["signed"] else None
            row = [k] + (["、".join(sorted(v["dept"])) if v["dept"] else ""] if extra_dept else []) + \
                  [v["n"], v["persons"], v["signed"], v["unsigned"], v["overtime"], avg,
                   v["booked"], (v["booked"] / v["n"]) if v["n"] else 0]
            for j, val in enumerate(row, 1):
                c = s.cell(i, j, val)
                c.border = box
                if j == len(head):
                    c.number_format = "0.0%"
        tr = len(items) + 2
        s.cell(tr, 1, "合计").font = Font(bold=True)
        s.cell(tr, len(head) - 7, res["total"]).font = Font(bold=True)
        s.cell(tr, len(head) - 6, res["persons"]).font = Font(bold=True)
        s.cell(tr, len(head) - 5, res["signed"]).font = Font(bold=True)
        s.cell(tr, len(head) - 4, res["unsigned"]).font = Font(bold=True)
        s.cell(tr, len(head) - 3, res["overtime"]).font = Font(bold=True)
        if res["avg_min"] is not None:
            s.cell(tr, len(head) - 2, round(res["avg_min"], 1)).font = Font(bold=True)
        s.cell(tr, len(head) - 1, res["booked"]).font = Font(bold=True)
        c = s.cell(tr, len(head), float(res["book_rate"]))
        c.number_format = "0.0%"
        c.font = Font(bold=True)
        for j in range(1, len(head) + 1):
            s.cell(tr, j).fill = green
            s.cell(tr, j).border = box
        s.column_dimensions["A"].width = 18
        for j in range(2, len(head) + 1):
            s.column_dimensions[get_column_letter(j)].width = 13

    sheet("按部门", res["by_dept"], "部门")
    sheet("按被访人", res["by_host"], "被访人", extra_dept=True)

    wb.save(str(out))
    return len(res["by_dept"]) + len(res["by_host"])


def build_issues(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "异常清单"
    head = ["级别", "行号", "对象", "问题", "怎么改"]
    ws.append(head)
    _head(ws, 1, head, head_fill, box, center)
    for i, p in enumerate(res["problems"], 2):
        ws.append([p["lv"], p["row"] or "", p["who"], p["what"], p["fix"]])
        fill = red if p["lv"] == "✘" else (yellow if p["lv"] == "⚠" else None)
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = box
            ws.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
            if fill:
                ws.cell(i, j).fill = fill
    for j, w in enumerate([6, 7, 14, 46, 54], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("统计")
    ws2.append(["级别", "条数", "说明"])
    _head(ws2, 1, ["级别", "条数", "说明"], head_fill, box, center)
    lv_desc = {"✘": "必须改：算不出时长或者算错了", "⚠": "留意：要补登记或核实", "·": "看一眼：不影响合计"}
    for i, lv in enumerate(("✘", "⚠", "·"), 2):
        n = sum(1 for p in res["problems"] if p["lv"] == lv)
        ws2.cell(i, 1, lv).border = box
        ws2.cell(i, 2, n).border = box
        ws2.cell(i, 3, lv_desc[lv]).border = box
    ws2.cell(5, 1, "合计").font = Font(bold=True)
    ws2.cell(5, 2, len(res["problems"])).font = Font(bold=True)
    ws2.cell(5, 3, "行号是原表里的行号，从 1 数").font = Font(bold=True)
    ws2.column_dimensions["A"].width = 8
    ws2.column_dimensions["B"].width = 8
    ws2.column_dimensions["C"].width = 46

    wb.save(str(out))
    return len(res["problems"])


def build_summary(res, meta):
    print(f"登记 {res['total']} 条，接待 {res['persons']} 人次；"
          f"已签退 {res['signed']}、未签退 {res['unsigned']}、超时 {res['overtime']}、"
          f"时间倒挂 {res['inverted']}、重复登记 {res['duplicate']}")
    print(f"预约 {res['booked']} 条，预约率 {float(res['book_rate']) * 100:.1f}%；"
          + (f"平均来访 {fmt_min(round(res['avg_min']))}，最长 {fmt_min(res['max_min'])}"
             if res["avg_min"] is not None else "没有能算出时长的记录"))

    print("\n一、按部门接待量")
    rows = []
    for k, v in sorted(res["by_dept"].items(), key=lambda kv: (-kv[1]["persons"], kv[0]))[:8]:
        avg = fmt_min(round(v["minutes"] / v["signed"])) if v["signed"] else "—"
        rows.append([k, v["n"], v["persons"], v["unsigned"], v["overtime"], avg])
    if rows:
        print_table(["部门", "条数", "人次", "未签退", "超时", "平均时长"], rows)

    print("\n二、按被访人接待量")
    rows = []
    for k, v in sorted(res["by_host"].items(), key=lambda kv: (-kv[1]["persons"], kv[0]))[:8]:
        rows.append([k, "、".join(sorted(v["dept"])) or "—", v["n"], v["persons"]])
    if rows:
        print_table(["被访人", "部门", "条数", "人次"], rows)

    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    print(f"\n三、数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    for p in res["problems"][:8]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where}　{p['what']}")
    if len(res["problems"]) > 8:
        print(f"  （还有 {len(res['problems']) - 8} 条，见「异常清单」）")
    if not res["problems"]:
        print("  没发现问题。")


# ---------- 命令 ----------

def load_book(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, a.sheet)
    if a.sheet:
        name, rows = sheets[0]
    else:
        best = (-1, None)
        for nm, rows in sheets:
            _, _, sc = find_vis_header(rows)
            if sc > best[0]:
                best = (sc, (nm, rows))
        if best[0] < 0:
            raise hk.UserError("没找到访客登记表：表头里要有「日期」「姓名」「进入时间」三列")
        name, rows = best[1]
    hrow, cols, sc = find_vis_header(rows)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到访客表头：需要「日期」「姓名」「进入时间」，"
                           "表头放在前几行，别合并单元格")
    return f, name, rows, hrow, cols


def cmd_report(a):
    try:
        max_hours = Decimal(str(a.max_hours))
    except (InvalidOperation, ValueError):
        raise hk.UserError(f"--max-hours 要写数字（比如 4 或 2.5）：{a.max_hours}")
    if max_hours <= 0:
        raise hk.UserError("--max-hours 要大于 0")
    f, sheet, rows, hrow, cols = load_book(a)
    visitors = parse_visitors(rows, hrow, cols)
    if not visitors:
        raise hk.UserError(f"「{sheet}」里只有表头，没有访客记录；先跑 sample 看看表该怎么填")
    res = analyze(visitors, max_hours)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls1 = hk.new_path(out_dir / "访客台账.xlsx")
    xls2 = hk.new_path(out_dir / "接待汇总.xlsx")
    xls3 = hk.new_path(out_dir / "异常清单.xlsx")
    meta = {
        "max_hours": max_hours,
        "note": (f"数据来源：{f.name}（工作表「{sheet}」）；超时阈值 {max_hours} 小时；"
                 "证件号、电话已脱敏。访客实际在园时间以门禁记录为准。"),
    }
    build_ledger(xls1, res, meta)
    build_reception(xls2, res, meta)
    build_issues(xls3, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(VIS_NAME[r] for r in VIS_ORDER if r in cols))
    build_summary(res, meta)
    print("\n已生成：")
    print(f"  {xls1}")
    print("    访客明细（逐条时长、状态）+ 口径说明")
    print(f"  {xls2}")
    print("    总览 + 按部门 + 按被访人（接待人次含随行）")
    print(f"  {xls3}")
    print("    异常清单 + 统计（✘ 必须改、⚠ 留意、· 看一眼）")
    print("\n输出里的证件号和电话已经脱敏；原始表里的号码不会写进任何文件。"
          "改过登记表之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    """内置小例子自检：算得对不对，不依赖任何文件"""
    print("内置例子自检（访客登记台账）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    D = date(2026, 11, 3)

    def R(row, name, enter, leave, comp=0, booked=True, phone="13812345678",
          idno="110101199001011234", host="李强", dept="采购部", typ="身份证", date_=D):
        hh, mm = [int(x) for x in enter.split(":")]
        en = datetime.combine(date_, time(hh, mm))
        lv = None
        if leave:
            h2, m2 = [int(x) for x in leave.split(":")]
            lv = datetime.combine(date_, time(h2, m2))
        return {"row": row, "date": date_, "name": name, "org": "某公司", "phone": phone,
                "host": host, "dept": dept, "reason": "洽谈", "enter": en, "leave": lv,
                "idtype": typ, "idno": idno, "comp_raw": str(comp), "booked": booked,
                "note": "", "raw_date": date_.isoformat(), "raw_enter": enter,
                "raw_leave": leave or ""}

    print("\n例子 1：3 条登记，一条超时、一条未签退、一条带 2 名随行")
    rows = [
        R(4, "张伟", "09:00", "11:30", comp=2, booked=True),
        R(5, "王芳", "10:00", "15:00", comp=0, booked=False),
        R(6, "刘洋", "14:00", "", comp=1, booked=True),
    ]
    r = analyze(rows, Decimal("4"))
    ok(r["total"] == 3, f"登记 3 条（实际 {r['total']}）")
    ok(r["persons"] == 6, f"接待人次 = (1+2)+(1+0)+(1+1) = {r['persons']}（应 6）")
    ok(r["signed"] == 2 and r["unsigned"] == 1,
       f"已签退 {r['signed']}、未签退 {r['unsigned']}（应 2 / 1）")
    ok(r["overtime"] == 1, f"超时 1 条（4 小时 = 240 分钟，300 分钟那条超时，实际 {r['overtime']}）")
    ok(abs(float(r["avg_min"]) - 225) < 1e-9,
       f"平均来访 = (150 + 300) ÷ 2 = {r['avg_min']:.1f} 分钟（应 225）")
    ok(abs(float(r["book_rate"]) - 2 / 3) < 1e-9,
       f"预约率 = 2 ÷ 3 = {float(r['book_rate']) * 100:.1f}%（应 66.7%）")

    print("\n例子 2：离开早于进入（时间倒挂）")
    r2 = analyze([R(4, "周杰", "15:00", "10:00")], Decimal("4"))
    ok(any(p["lv"] == "✘" and "时间倒挂" in p["what"] for p in r2["problems"]),
       "15:00 进、10:00 出 → 报 ✘ 时间倒挂")
    ok(r2["rows"][0]["minutes"] is None, "倒挂的记录不算时长，也不进平均时长")

    print("\n例子 3：手机号不是 11 位、证件号缺失")
    r3 = analyze([R(4, "陈明", "09:00", "10:00", phone="1371234567", idno="")], Decimal("4"))
    ok(any(p["lv"] == "⚠" and "不是 11 位" in p["what"] for p in r3["problems"]),
       "10 位手机号 → 报 ⚠")
    ok(any(p["lv"] == "⚠" and "缺证件号" in p["what"] for p in r3["problems"]),
       "证件号空 → 报 ⚠")

    print("\n例子 4：同名同日重复登记")
    r4 = analyze([R(4, "郑爽", "09:20", "10:10"), R(5, "郑爽", "09:25", "10:15")], Decimal("4"))
    ok(any(p["lv"] == "⚠" and "重复登记" in p["what"] and p["row"] == 5 for p in r4["problems"]),
       "同名同日第二条 → 报 ⚠，行号指到第 5 行")

    print("\n例子 5：超时阈值可配")
    r5 = analyze([R(4, "张伟", "09:00", "11:30")], Decimal("2"))
    ok(r5["overtime"] == 1, "--max-hours 2 时，150 分钟算超时")
    r5b = analyze([R(4, "张伟", "09:00", "11:30")], Decimal("4"))
    ok(r5b["overtime"] == 0, "--max-hours 4 时，同样一条不算超时")

    print("\n例子 6：按部门 / 按被访人汇总接待人次（含随行）")
    r6 = analyze([
        R(4, "张伟", "09:00", "10:00", comp=2, host="李强", dept="采购部"),
        R(5, "王芳", "10:00", "11:00", comp=0, host="李强", dept="采购部"),
        R(6, "刘洋", "14:00", "15:00", comp=1, host="赵敏", dept="工程部"),
    ], Decimal("4"))
    ok(r6["by_dept"]["采购部"]["persons"] == 4,
       f"采购部人次 = 3 + 1 = {r6['by_dept']['采购部']['persons']}（应 4）")
    ok(r6["by_host"]["赵敏"]["persons"] == 2, "赵敏的人次 = 1 + 1 名随行 = 2")
    ok(r6["by_dept"]["采购部"]["n"] == 2, "采购部登记 2 条")

    print("\n例子 7：脱敏（输出里不留原号码）")
    ok(mask_phone("13812345678") == "138****5678",
       f"11 位手机号 → {mask_phone('13812345678')}（应 138****5678）")
    ok(mask_id("110101199001011234") == "110***********1234",
       f"18 位身份证 → {mask_id('110101199001011234')}（应 110***********1234）")
    ok(mask_phone("057188889999") == "057*****9999",
       f"12 位座机号 → {mask_phone('057188889999')}（保留前 3 后 4，中间 5 位打星）")
    ok(mask_id("GZ-2024-7788").startswith("GZ-") and "2024" not in mask_id("GZ-2024-7788"),
       f"其他证件号 → {mask_id('GZ-2024-7788')}（中间也打星）")
    ok("138****5678" in scrub("电话 13812345678 找张伟"),
       "备注里顺手写的手机号也打星")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：人次（含随行）、已签退/未签退、超时、平均时长、预约率、倒挂、"
          "手机号位数、证件号缺失、重复登记、阈值可配、脱敏都对。")
    return 0


SAMPLE_ROWS = [
    # (天数偏移, 姓名, 单位, 电话, 被访人, 部门, 事由, 进入, 离开, 证件类型, 证件号, 随行, 预约, 备注)
    (-1, "张伟", "华信科技", "13812345678", "李强", "采购部", "洽谈合同", "09:00", "10:30",
     "身份证", "110101199001011234", 0, "是", ""),
    (-1, "王芳", "顺达物流", "13900002222", "李强", "采购部", "送样品", "10:10", "11:05",
     "身份证", "320102198805062345", 1, "否", ""),
    (-1, "刘洋", "个人", "1371234567", "", "", "咨询合作", "14:00", "",
     "身份证", "", 0, "否", "故意留问题：电话少一位、没被访人、没证件号、未签退"),
    (-2, "陈明", "恒远建设", "13600003333", "赵敏", "工程部", "现场勘查", "08:30", "13:10",
     "身份证", "310101197703104567", 2, "是", "故意留问题：来访 280 分钟，超 4 小时"),
    (-2, "周婷", "蓝海广告", "13500004444", "赵敏", "工程部", "方案汇报", "13:30", "14:40",
     "身份证", "440106199211203456", 0, "是", ""),
    (-2, "吴刚", "市供电公司", "13400005555", "钱峰", "设备部", "设备检修", "15:00", "16:20",
     "工作证", "GZ-2024-7788", 1, "否", ""),
    (-3, "郑爽", "天元咨询", "13300006666", "孙丽", "财务部", "审计沟通", "15:00", "10:00",
     "身份证", "510104198909091234", 0, "是", "故意留问题：离开早于进入"),
    (-3, "郑爽", "天元咨询", "13300006666", "孙丽", "财务部", "审计沟通（补登）", "09:25", "10:15",
     "身份证", "510104198909091234", 0, "是", "故意留问题：同名同日重复登记"),
    (-3, "冯雪", "优品商贸", "13200007777", "孙丽", "财务部", "对账", "14:00", "15:00",
     "身份证", "330102199505054321", 0, "否", ""),
    (-4, "许静", "启明软件", "13100008888", "李强", "采购部", "系统演示", "10:00", "",
     "身份证", "110108199408081111", 0, "是", "故意留问题：未签退"),
    (-4, "何军", "中通快递", "13000009999", "周敏", "行政部", "送件", "11:20", "11:35",
     "身份证", "420106198812120987", 0, "否", ""),
    (-4, "高翔", "大成律所", "18900001111", "孙丽", "财务部", "合同审核", "09:00", "14:30",
     "身份证", "370102198003034567", 1, "是", "故意留问题：来访 330 分钟，超 4 小时"),
    (-5, "罗琳", "市监局", "18800002222", "周敏", "行政部", "检查", "09:30", "10:20",
     "工作证", "SCJG-0456", 2, "否", ""),
    (-5, "马超", "远东机械", "18700003333", "钱峰", "设备部", "设备验收", "13:00", "15:00",
     "身份证", "320502199107071234", 0, "是", ""),
    (-5, "白洁", "新元印务", "18600004444", "周敏", "行政部", "送印刷品", "15:30", "15:50",
     "身份证", "130102199302024321", 1, "否", ""),
    (-6, "曹阳", "中软国际", "18500005555", "李强", "采购部", "技术交流", "09:10", "12:00",
     "身份证", "440301198905051111", 3, "是", ""),
    (-6, "邓丽", "鸿运搬家", "18400006666", "周敏", "行政部", "搬办公家具", "13:20", "17:40",
     "身份证", "430102199009092222", 4, "否", "超 4 小时属正常作业，备注说明"),
    (-6, "谢峰", "安泰保险", "18300007777", "孙丽", "财务部", "保单对接", "10:00", "10:45",
     "身份证", "210102198707073333", 0, "是", ""),
    (-7, "韩雪", "华信科技", "18200008888", "赵敏", "工程部", "图纸确认", "09:00", "10:20",
     "身份证", "110105199511114444", 0, "是", ""),
    (-7, "曾勇", "个体", "18100009999", "钱峰", "设备部", "维修空调", "14:00", "",
     "身份证", "360102198206065555", 0, "否", "故意留问题：未签退"),
    (-7, "彭涛", "市自来水公司", "18000001111", "周敏", "行政部", "查表", "11:00", "11:25",
     "工作证", "ZLS-0312", 0, "否", ""),
    (-8, "吕芳", "博雅教育", "17700002222", "李强", "采购部", "培训合作", "09:40", "11:10",
     "身份证", "510107199203036666", 1, "是", ""),
    (-8, "苏航", "德邦物流", "17600003333", "周敏", "行政部", "提货", "13:10", "13:55",
     "身份证", "410105199712127777", 2, "否", ""),
    (-8, "卢伟", "金诚会计", "17500004444", "孙丽", "财务部", "年审沟通", "15:00", "16:30",
     "身份证", "120103198504048888", 0, "是", ""),
    (-9, "蒋敏", "市消防支队", "17300005555", "周敏", "行政部", "消防检查", "09:20", "10:50",
     "工作证", "XF-1109", 2, "否", ""),
    (-9, "蔡明", "瑞丰包装", "17200006666", "李强", "采购部", "样品确认", "10:30", "11:40",
     "身份证", "350102199108089999", 0, "是", ""),
    (-9, "潘峰", "中远海运", "17100007777", "赵敏", "工程部", "项目对接", "14:20", "16:00",
     "身份证", "310104198809091010", 1, "是", ""),
    (-10, "田甜", "青年报社", "17000008888", "周敏", "行政部", "采访", "09:50", "11:20",
     "记者证", "JZ-2024-1123", 0, "否", ""),
    (-10, "董强", "华夏装饰", "16900009999", "钱峰", "设备部", "装修测量", "13:00", "14:10",
     "身份证", "110112199404041212", 1, "是", ""),
    (-10, "袁媛", "美年体检", "16800001111", "孙丽", "财务部", "体检对接", "15:10", "16:00",
     "身份证", "320106199606063434", 0, "否", ""),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = parse_date(a.today) or date.today()
    out = Path(a.out).expanduser() if a.out else Path.cwd() / "访客登记表.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "访客登记表.xlsx"
    out = hk.new_path(out)

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "访客登记"
    ws["A1"] = "访客登记表（示例，人名、电话、证件号都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["日期", "姓名", "单位", "电话", "被访人", "部门", "事由", "进入时间",
            "离开时间", "证件类型", "证件号", "随行人数", "是否预约", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE_ROWS, 4):
        off, name, org, phone, host, dept, reason, enter, leave, typ, idno, comp, booked, note = r
        d = today + timedelta(days=off)
        for j, v in enumerate([d, name, org, phone, host, dept, reason, enter, leave,
                               typ, idno, comp, booked, note], 1):
            c = ws.cell(i, j, v)
            if j == 1:
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([12, 10, 16, 14, 10, 10, 18, 10, 10, 10, 22, 9, 9, 30], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "30 条登记，10 天，每天 3 条；预约率、超时、未签退、倒挂、重复都能跑出来。",
        "未签退 3 条：刘洋、许静、曾勇（离开时间空着）。",
        "超时 3 条：陈明 280 分钟、高翔 330 分钟、邓丽 260 分钟（默认 4 小时 = 240 分钟）。",
        "时间倒挂 1 条：郑爽 15:00 进、10:00 出。",
        "重复登记 1 条：郑爽同一天登记了两次。",
        "电话不是 11 位 1 条：刘洋（10 位）。证件号缺失 1 条：刘洋。",
        "跑 report 访客登记表.xlsx 看异常清单；改 --max-hours 2 能看出更多超时。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 76

    wb.save(str(out))
    print(f"已存：{out}（访客登记 30 条 + 说明）")
    print("故意留的：未签退 3 条、超时 3 条、时间倒挂 1 条、重复登记 1 条、"
          "电话不是 11 位 1 条、缺证件号 1 条。")
    print("\n接着跑：report 访客登记表.xlsx　（默认 4 小时算超时）")
    print("　　　　report 访客登记表.xlsx --max-hours 2　（2 小时算超时）")
    print("　　　　check（内置例子自检）")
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
    try:
        from decimal import Decimal as _D
        if _D("0.1") + _D("0.2") != _D("0.3"):
            ok = False
            print("Decimal 算得不对，Python 环境有问题")
    except Exception:  # noqa: BLE001
        ok = False
        print("标准库 decimal 用不了")
    print("只用 openpyxl 和标准库，不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="visitor_log.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("report", help="出访客台账、接待汇总、异常清单三份 Excel")
    c.add_argument("file", help="访客登记表（xlsx/csv）")
    c.add_argument("--sheet", help="登记表在 Excel 的第几张表")
    c.add_argument("--max-hours", default=str(MAX_HOURS),
                   help="来访超过几小时算超时，默认 4，可以写 2.5")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="内置小例子自检：人次、时长、超时、预约率、重复、脱敏算得对不对")

    c = s.add_parser("sample", help="造示例：30 条访客登记，含未签退、超时、倒挂、重复")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--today", help="示例日期按哪天往前排（默认今天）")
    return hk.run(p, {"report": cmd_report, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
