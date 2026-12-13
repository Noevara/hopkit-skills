"""危险作业票核查：读作业票台账（票号、作业类型、地点、作业内容、申请人、监护人、审批人、
申请/审批/开始/结束/关票时间、有效期、气体检测结果、安全措施、关闭状态），查超时未关闭、
逾期未关闭、气体检测缺失或超限、监护人缺失或与申请人同名、审批早于申请、票号重复、安全措施缺项，
按作业类型和区域统计，出核查 Excel、不合规清单和整改建议。
全部在本机算，不联网、不调模型；只做记录核查提醒，不替代现场审批和现场安全确认。"""
from __future__ import annotations

import argparse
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

DISCLAIM = ("这里只核对作业票上的时间、签字和气体读数，不判断现场能不能作业："
            "能不能开工以企业安全管理制度、审批权限和现场确认（隔离、置换、通风、监护、检测）为准。")

VALID_HOURS = 8.0     # 一张作业票默认有效期（小时），动火票常见 8 小时
O2_MIN = 19.5         # 氧气下限 %
O2_MAX = 23.5         # 氧气上限 %
LEL_MAX = 10.0        # 可燃气上限 %LEL
CO_MAX = 30.0         # 一氧化碳上限 ppm
H2S_MAX = 10.0        # 硫化氢上限 ppm
MIN_MEASURES = 3      # 安全措施至少几项
GAS_TYPES = ("受限空间", "动火")   # 这两类必须填气体检测

# ---------- 表头 ----------

ALIASES = {
    "no": ("作业票号", "作业票编号", "票号", "编号", "单号"),
    "type": ("作业类型", "作业类别", "危险作业类型", "类型"),
    "area": ("作业区域", "区域", "分区", "片区"),
    "place": ("作业地点", "地点", "作业位置", "位置", "场所"),
    "content": ("作业内容", "工作内容", "作业项目", "内容"),
    "applicant": ("申请人", "作业负责人", "申请单位负责人", "负责人"),
    "guardian": ("监护人", "监火人", "监护人员", "安全监护人"),
    "approver": ("审批人", "批准人", "审核人", "审批"),
    "apply": ("申请时间", "申请日期", "提交时间", "申请"),
    "approve": ("审批时间", "批准时间", "审批日期"),
    "start": ("开始时间", "作业开始时间", "开票时间", "开工时间", "开始作业时间"),
    "end": ("计划结束时间", "作业结束时间", "预计结束时间", "结束时间", "收工时间"),
    "close": ("关票时间", "实际关闭时间", "关闭时间", "终结时间", "实际结束时间"),
    "status": ("关闭状态", "票据状态", "终结状态", "状态"),
    "valid": ("有效期小时", "有效期", "作业时长", "有效期时长"),
    "o2": ("氧气", "氧含量", "o2"),
    "lel": ("可燃气", "可燃气体", "lel", "可燃气体浓度"),
    "co": ("一氧化碳", "co"),
    "h2s": ("硫化氢", "h2s"),
    "measure": ("安全措施", "防护措施", "安全措施项", "措施"),
    "note": ("备注", "说明"),
}

ROLE_ORDER = ["no", "type", "area", "place", "content", "applicant", "guardian", "approver",
              "apply", "approve", "start", "end", "close", "status", "valid",
              "o2", "lel", "co", "h2s", "measure", "note"]

ROLE_NAME = {
    "no": "票号", "type": "作业类型", "area": "区域", "place": "地点", "content": "作业内容",
    "applicant": "申请人", "guardian": "监护人", "approver": "审批人", "apply": "申请时间",
    "approve": "审批时间", "start": "开始时间", "end": "计划结束时间", "close": "关票时间",
    "status": "关闭状态", "valid": "有效期", "o2": "氧气", "lel": "可燃气", "co": "一氧化碳",
    "h2s": "硫化氢", "measure": "安全措施", "note": "备注",
}

DATE_FIELDS = {"apply": "申请时间", "approve": "审批时间", "start": "开始时间",
               "end": "计划结束时间", "close": "关票时间"}

TYPE_RULES = (
    ("受限空间", ("受限空间", "有限空间", "密闭空间", "进入设备", "清罐", "入罐")),
    ("动火", ("动火", "焊接", "切割", "明火", "气割")),
    ("高处", ("高处", "登高", "临边", "悬空")),
    ("临时用电", ("临时用电", "临电", "接电", "临时电源")),
    ("吊装", ("吊装", "起重", "吊运")),
    ("动土", ("动土", "挖掘", "基坑")),
    ("断路", ("断路", "占道", "封路")),
)

CLOSED_WORDS = ("已关闭", "关闭", "已终结", "终结", "已验收", "归档", "已作废", "作废")
OPEN_WORDS = ("未关闭", "未终结", "作业中", "进行中", "施工中", "未完成", "有效")

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
TIME_RE = re.compile(r"(?<!\d)(\d{1,2})\s*[:：时]\s*(\d{1,2})(?!\d)")
EXCEL_EPOCH = date(1899, 12, 30)


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers, aliases=None, order=None):
    aliases = aliases or ALIASES
    order = order or ROLE_ORDER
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


def score_ticket(cols):
    return (len(cols) + (4 if "no" in cols else 0) + (3 if "type" in cols else 0)
            + (2 if "start" in cols else 0) + (1 if "guardian" in cols else 0))


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r)
        sc = score_ticket(cols)
        if sc > best[0]:
            best = (sc, i, cols)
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


# ---------- 日期和数字 ----------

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


def parse_dt(v):
    """日期 + 可选时间；只写日期的按 00:00 算"""
    if isinstance(v, datetime):
        return v
    d = parse_date(v)
    if d is None:
        return None
    hh = mm = 0
    m = TIME_RE.search(str(v))
    if m:
        hh, mm = int(m.group(1)), int(m.group(2))
        if hh > 23 or mm > 59:
            hh = mm = 0
    return datetime(d.year, d.month, d.day, hh, mm)


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    s = s.replace("%", "").replace("ppm", "").replace("小时", "").replace("h", "")
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)", s)
    return float(m.group(1)) if m else None


def type_kind(s):
    t = norm(s)
    if not t:
        return ""
    for name, words in TYPE_RULES:
        if t == norm(name) or any(w in t for w in words):
            return name
    return "?"


def close_kind(s):
    t = norm(s)
    if not t:
        return ""
    # 「未关闭」「未终结」里也含「关闭」「终结」，所以先认否定的
    if any(w in t for w in OPEN_WORDS):
        return "open"
    if any(w in t for w in CLOSED_WORDS):
        return "closed"
    return "?"


def fmt_dt(d):
    return "" if d is None else d.strftime("%Y-%m-%d %H:%M")


def fmt_h(x):
    if x is None:
        return "—"
    return f"{round(x, 1):g}"


def fmt_span(hours):
    if hours >= 24:
        return f"{hours / 24:.1f} 天"
    return f"{hours:g} 小时"


def derive_area(place):
    if not place:
        return ""
    m = re.match(r"^([A-Za-z0-9一-龥]{1,6}?区)", place)
    return m.group(1) if m else ""


# ---------- 解析 ----------

def parse_tickets(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        no = str(g("no") or "").strip()
        if no in ("合计", "小计", "总计") or no.startswith("合计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        rec = {"row": i + 1, "baddates": []}
        for role in ("no", "area", "place", "content", "applicant", "guardian", "approver",
                     "status", "measure", "note"):
            rec[role] = str(g(role) or "").strip()
        rec["type_raw"] = str(g("type") or "").strip()
        rec["type"] = type_kind(rec["type_raw"])
        for role, label in DATE_FIELDS.items():
            v = g(role)
            rec[role] = parse_dt(v)
            raw = str(v if v is not None else "").strip()
            if raw and rec[role] is None:
                rec["baddates"].append((role, raw))
        rec["valid"] = to_num(g("valid"))
        rec["gas"] = {k: to_num(g(k)) for k in ("o2", "lel", "co", "h2s")}
        rec["gas_raw"] = {k: str(g(k) or "").strip() for k in ("o2", "lel", "co", "h2s")}
        if not rec["area"]:
            rec["area"] = derive_area(rec["place"])
        out.append(rec)
    return out


# ---------- 计算 ----------

def gas_text(d):
    parts = []
    labels = (("o2", "O2", "%"), ("lel", "LEL", "%LEL"), ("co", "CO", "ppm"), ("h2s", "H2S", "ppm"))
    for k, label, unit in labels:
        v = d["gas"].get(k)
        if v is not None:
            parts.append(f"{label} {v:g}{unit}")
    return "｜".join(parts)


def gas_over(d, cfg):
    """返回超限项的文字说明，没超返回空"""
    bad = []
    o2 = d["gas"].get("o2")
    if o2 is not None and (o2 < cfg["o2_min"] or o2 > cfg["o2_max"]):
        bad.append(f"氧气 {o2:g}%（应在 {cfg['o2_min']:g}–{cfg['o2_max']:g}%）")
    lel = d["gas"].get("lel")
    if lel is not None and lel > cfg["lel_max"]:
        bad.append(f"可燃气 {lel:g}%LEL（上限 {cfg['lel_max']:g}）")
    co = d["gas"].get("co")
    if co is not None and co > cfg["co_max"]:
        bad.append(f"一氧化碳 {co:g}ppm（上限 {cfg['co_max']:g}）")
    h2s = d["gas"].get("h2s")
    if h2s is not None and h2s > cfg["h2s_max"]:
        bad.append(f"硫化氢 {h2s:g}ppm（上限 {cfg['h2s_max']:g}）")
    return bad


def measures_n(text):
    if not text:
        return 0
    parts = [p for p in re.split(r"[、；;，,/\n]+", text) if p.strip()]
    return len(parts)


def enrich(rec, now, cfg):
    d = dict(rec)
    d["valid_used"] = d["valid"] if (d["valid"] is not None and d["valid"] > 0) else cfg["valid_hours"]
    d["kind"] = close_kind(d["status"])
    d["closed"] = d["close"] is not None or d["kind"] == "closed"

    d["duration"] = None
    d["overtime"] = None
    if d["start"] and d["close"]:
        d["duration"] = (d["close"] - d["start"]).total_seconds() / 3600
        if d["closed"]:
            d["overtime"] = d["duration"] - d["valid_used"]

    d["overdue_h"] = None
    if not d["closed"] and d["end"] and d["end"] < now:
        d["overdue_h"] = (now - d["end"]).total_seconds() / 3600

    d["gas_blank"] = all(d["gas"].get(k) is None for k in ("o2", "lel", "co", "h2s"))
    d["gas_need"] = d["type"] in GAS_TYPES
    d["gas_missing"] = d["gas_need"] and d["gas_blank"]
    d["gas_over"] = [] if d["gas_blank"] else gas_over(d, cfg)

    d["guard_missing"] = not d["guardian"]
    d["guard_same"] = bool(d["guardian"] and d["applicant"] and d["guardian"] == d["applicant"])
    d["approve_before"] = bool(d["apply"] and d["approve"] and d["approve"] < d["apply"])
    d["approve_missing"] = not d["approver"]
    d["measures"] = measures_n(d["measure"])
    d["measures_short"] = d["measures"] < cfg["min_measures"]

    flags = []
    if d["closed"] and d["overtime"] is not None and d["overtime"] > 1e-6:
        flags.append(f"超时未关闭（超 {fmt_h(d['overtime'])} 小时）")
    if d["overdue_h"] is not None:
        flags.append(f"逾期未关闭（已过结束时间 {fmt_span(d['overdue_h'])}）")
    if d["gas_missing"]:
        flags.append("气体检测缺失")
    if d["gas_over"]:
        flags.append("气体检测超限")
    if d["guard_same"]:
        flags.append("监护人异常")
    if d["guard_missing"]:
        flags.append("监护人缺失")
    if d["approve_before"]:
        flags.append("审批顺序异常")
    if d["approve_missing"]:
        flags.append("审批人缺失")
    if d["measures_short"]:
        flags.append(f"安全措施不足（{d['measures']} 项）")
    d["flags"] = flags
    d["bad"] = bool(flags)
    return d


def by_type(items):
    """按票号去重后统计，一张票只算一次"""
    seen, out = set(), []
    for d in items:
        if d["no"] in seen:
            continue
        seen.add(d["no"])
        out.append(d)
    return out


def type_stat(rows):
    return {
        "n": len(rows),
        "closed": sum(1 for d in rows if d["closed"]),
        "open": sum(1 for d in rows if not d["closed"]),
        "overtime": sum(1 for d in rows if d["overtime"] is not None and d["overtime"] > 1e-6),
        "overdue": sum(1 for d in rows if d["overdue_h"] is not None),
        "gas_missing": sum(1 for d in rows if d["gas_missing"]),
        "gas_over": sum(1 for d in rows if d["gas_over"]),
        "guard": sum(1 for d in rows if d["guard_same"] or d["guard_missing"]),
        "approve": sum(1 for d in rows if d["approve_before"]),
        "measures": sum(1 for d in rows if d["measures_short"]),
        "bad": sum(1 for d in rows if d["bad"]),
    }


def validate(items, now, cfg):
    """数据质量 + 不合规，一起出：✘ 数据错、⚠ 流程问题、· 提醒"""
    prob = []

    def add(lv, cat, d, detail, fix):
        prob.append((lv, cat, d["no"] or "（没写票号）", d["row"], detail, fix))

    seen = {}
    for d in items:
        if d["no"]:
            seen.setdefault(d["no"], []).append(d)

    for d in items:
        for role, raw in d["baddates"]:
            add("✘", "时间认不出", d, f"「{DATE_FIELDS[role]}」认不出：{raw}",
                "改成 2026-12-05 09:00 这样（写日期不写时间按 0 点算）")
        if not d["no"]:
            add("✘", "缺票号", d, "缺票号", "每张票都要有票号，按票号核对和归档都靠它")
        elif len(seen.get(d["no"], [])) > 1 and d["row"] != seen[d["no"]][0]["row"]:
            rows = "、".join(str(x["row"]) for x in seen[d["no"]])
            add("✘", "票号重复", d, f"票号「{d['no']}」重复（第 {rows} 行）",
                "一票一行：重复录入的删掉；确实是一票多张（延期票）的给新票号并注明原票号")
        if d["type"] == "?":
            add("✘", "类型认不出", d, f"作业类型写的是「{d['type_raw']}」，认不出",
                "只能写：动火、受限空间、高处、临时用电（吊装、动土、断路也认）")
        if not d["type"]:
            add("⚠", "未填类型", d, "作业类型空着", "补上作业类型：不同类型对应不同的气体检测和安全措施要求")
        if d["kind"] == "?":
            add("⚠", "状态认不出", d, f"关闭状态写的是「{d['status']}」，认不出",
                "只能写：已关闭 / 未关闭（终结、归档、作业中也认）")
        if d["closed"] and d["start"] and d["close"] and d["close"] < d["start"]:
            add("✘", "时间倒挂", d, f"关票时间 {fmt_dt(d['close'])} 早于开始时间 {fmt_dt(d['start'])}",
                "关票不可能早于开工：多半是日期或上下午写错，改对之后时长才算得准")
        if d["closed"] and d["close"] is None and "作废" not in d["status"]:
            add("⚠", "缺关票时间", d, "状态是已关闭，但没填关票时间",
                "补上实际关闭时间：作业时长和是否超时都按它算；还没关票的把状态改成未关闭")
        if d["start"] and d["end"] and d["end"] < d["start"]:
            add("✘", "时间倒挂", d, f"计划结束 {fmt_dt(d['end'])} 早于开始 {fmt_dt(d['start'])}",
                "结束时间要晚于开始时间；跨夜的作业票按实际跨天写")
        for role in ("apply", "approve", "start", "end", "close"):
            if d[role] and d[role] > now + timedelta(hours=1):
                add("⚠", "时间在未来", d, f"{DATE_FIELDS[role]} {fmt_dt(d[role])} 晚于现在",
                    "还没发生的时间填进来，超时和逾期会算错；计划时间别填进实际时间列")

        if d["overtime"] is not None and d["overtime"] > 1e-6:
            add("⚠", "超时未关闭", d,
                f"{fmt_dt(d['start'])} 开工、{fmt_dt(d['close'])} 关票，作业 {fmt_h(d['duration'])} 小时，"
                f"有效期 {fmt_h(d['valid_used'])} 小时，超时 {fmt_h(d['overtime'])} 小时",
                "超时未关闭：查一下是作业真的超时，还是关票补录太晚；超时要按制度办延期票或重新办票")
        if d["overdue_h"] is not None:
            add("⚠", "逾期未关闭", d,
                f"计划 {fmt_dt(d['end'])} 结束，到现在还没关票（已过 {fmt_span(d['overdue_h'])}）",
                "当天确认作业是否已经结束；结束的补关票，还在干的办延期并重新确认现场")
        if d["gas_missing"]:
            add("⚠", "气体检测缺失", d, f"{d['type']}作业票没有填任何气体检测结果",
                "受限空间、动火作业必须先检测再作业：补上 O2、可燃气（LEL）、CO、H2S 的检测值和检测时间")
        if d["gas_over"]:
            add("⚠", "气体检测超限", d, "；".join(d["gas_over"]),
                "超限不能作业：先通风、置换、隔离，重新检测合格并记录后再开工")
        if d["guard_same"]:
            add("⚠", "监护人异常", d, f"监护人和申请人是同一人（{d['guardian']}）",
                "监护人不能由作业人本人担任：换一名经培训合格的监护人并签字")
        if d["guard_missing"]:
            add("⚠", "监护人缺失", d, "监护人没填", "受限空间、动火、高处作业必须指定监护人并签字")
        if d["approve_before"]:
            add("⚠", "审批顺序异常", d,
                f"审批时间 {fmt_dt(d['approve'])} 早于申请时间 {fmt_dt(d['apply'])}",
                "先申请后审批：核对是不是补录时把时间填反了，审批时间不能早于申请")
        if d["approve_missing"]:
            add("⚠", "审批人缺失", d, "审批人没填", "补上审批人：作业票要经有权审批人签字才生效")
        if d["measures_short"]:
            add("·", "安全措施不足", d, f"安全措施只写了 {d['measures']} 项（至少 {cfg['min_measures']} 项）",
                "按作业类型补齐：动火要有清理可燃物、灭火器材、监火人；受限空间要有隔离、通风、检测、监护")
        if d["gas_need"] and not d["gas_missing"] and not d["gas_over"] and not d["gas_blank"]:
            add("·", "气体检测正常", d, gas_text(d), "读数在限值内；作业中按制度定时复测并记录")

    order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (order[p[0]], p[3]))
    return prob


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

def write_xlsx(out, items, now, meta, cfg):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")

    wb = Workbook()
    ws = wb.active
    ws.title = "明细"
    ws["A1"] = f"危险作业票核查（基准时间 {now.strftime('%Y-%m-%d %H:%M')}）"
    ws["A1"].font = Font(bold=True, size=13)
    unique = by_type(items)
    st_all = type_stat(unique)
    types = {t: sum(1 for d in unique if d["type"] == t)
             for t in dict.fromkeys(d["type"] or "（未填）" for d in unique)}
    lines = [
        f"共 {len(items)} 行，按票号去重后 {len(unique)} 张票：" +
        "、".join(f"{t} {n}" for t, n in types.items()),
        f"关闭情况：已关闭 {st_all['closed']}、未关闭 {st_all['open']}；"
        f"有问题 {st_all['bad']} 张（超时 {st_all['overtime']}、逾期未关闭 {st_all['overdue']}、"
        f"气体缺失 {st_all['gas_missing']}、气体超限 {st_all['gas_over']}、"
        f"监护人 {st_all['guard']}、审批顺序 {st_all['approve']}）",
        f"口径：默认有效期 {cfg['valid_hours']:g} 小时；气体限值 O2 {cfg['o2_min']:g}–{cfg['o2_max']:g}%、"
        f"可燃气 ≤{cfg['lel_max']:g}%LEL、CO ≤{cfg['co_max']:g}ppm、H2S ≤{cfg['h2s_max']:g}ppm",
    ]
    if meta:
        lines += list(meta)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["序号", "票号", "作业类型", "区域", "地点", "作业内容", "申请人", "监护人", "审批人",
            "申请时间", "审批时间", "开始时间", "计划结束", "关票时间", "关闭状态",
            "有效期(h)", "作业时长(h)", "超时(h)", "气体检测", "措施项数", "异常标记"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 4)
    for j, w in enumerate([5, 17, 10, 8, 18, 24, 8, 8, 8, 16, 16, 16, 16, 16, 9, 8, 9, 7, 30, 8, 40], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    rows = sorted(items, key=lambda d: (d["start"] or datetime(2000, 1, 1)))
    for r, d in enumerate(rows, hrow + 1):
        vals = [r - hrow, d["no"], d["type"] or d["type_raw"], d["area"], d["place"], d["content"],
                d["applicant"], d["guardian"], d["approver"], d["apply"], d["approve"],
                d["start"], d["end"], d["close"],
                d["status"] or ("已关闭" if d["closed"] else "未关闭"),
                d["valid_used"], d["duration"],
                d["overtime"] if (d["overtime"] or 0) > 1e-6 else None,
                gas_text(d) or ("缺失" if d["gas_missing"] else ""),
                d["measures"], "；".join(d["flags"])]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (10, 11, 12, 13, 14):
                c.number_format = "yyyy-mm-dd hh:mm"
            elif j in (1, 16, 17, 18, 20):
                c.alignment = Alignment(horizontal="center")
        if d["overtime"] is not None and d["overtime"] > 1e-6:
            for j in (12, 13, 14, 18):
                ws.cell(r, j).fill = red
        if d["overdue_h"] is not None:
            for j in (13, 15):
                ws.cell(r, j).fill = red
        if d["gas_over"]:
            ws.cell(r, 19).fill = red
        if d["gas_missing"]:
            ws.cell(r, 19).fill = yellow
        if d["closed"] and (d["overtime"] is None or d["overtime"] <= 1e-6):
            ws.cell(r, 15).fill = green

    # 按类型
    sh = wb.create_sheet("按类型")
    head_t = ["作业类型", "票数", "已关闭", "未关闭", "超时未关闭", "逾期未关闭", "气体缺失",
              "气体超限", "监护人异常", "审批顺序异常", "问题票数"]
    for j, h in enumerate(head_t, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "B2"
    for j, w in enumerate([12, 8, 8, 8, 10, 10, 9, 9, 10, 12, 9], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    r = 2
    for t in dict.fromkeys(d["type"] or "（未填）" for d in unique):
        g = [d for d in unique if (d["type"] or "（未填）") == t]
        s = type_stat(g)
        vals = [t, s["n"], s["closed"], s["open"], s["overtime"], s["overdue"], s["gas_missing"],
                s["gas_over"], s["guard"], s["approve"], s["bad"]]
        for j, v in enumerate(vals, 1):
            c = sh.cell(r, j, v)
            if j > 1:
                c.alignment = Alignment(horizontal="center")
            if j == 11 and v:
                c.fill = yellow
        r += 1
    for j, v in enumerate(["合计", st_all["n"], st_all["closed"], st_all["open"], st_all["overtime"],
                           st_all["overdue"], st_all["gas_missing"], st_all["gas_over"],
                           st_all["guard"], st_all["approve"], st_all["bad"]], 1):
        c = sh.cell(r + 1, j, v)
        c.font = Font(bold=True)
        if j > 1:
            c.alignment = Alignment(horizontal="center")

    # 按区域
    sh = wb.create_sheet("按区域")
    head_a = ["区域", "票数", "已关闭", "未关闭", "超时未关闭", "逾期未关闭", "气体异常",
              "监护人异常", "审批顺序异常", "问题票数"]
    for j, h in enumerate(head_a, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "B2"
    for j, w in enumerate([10, 8, 8, 8, 10, 10, 9, 10, 12, 9], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    areas = list(dict.fromkeys(d["area"] or "（未填）" for d in unique))
    for i, a in enumerate(areas, 2):
        g = [d for d in unique if (d["area"] or "（未填）") == a]
        s = type_stat(g)
        vals = [a, s["n"], s["closed"], s["open"], s["overtime"], s["overdue"],
                s["gas_missing"] + s["gas_over"], s["guard"], s["approve"], s["bad"]]
        for j, v in enumerate(vals, 1):
            c = sh.cell(i, j, v)
            if j > 1:
                c.alignment = Alignment(horizontal="center")

    # 问题清单
    sh = wb.create_sheet("问题清单")
    head_p = ["序号", "票号", "作业类型", "区域", "地点", "问题类别", "具体情况", "整改建议", "严重度"]
    for j, h in enumerate(head_p, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "C2"
    for j, w in enumerate([5, 17, 10, 8, 18, 12, 46, 46, 7], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    level = {"超时未关闭": "高", "逾期未关闭": "高", "气体检测缺失": "高", "气体检测超限": "高",
             "监护人异常": "高", "监护人缺失": "高", "票号重复": "高", "时间倒挂": "高",
             "审批顺序异常": "中", "审批人缺失": "中", "安全措施不足": "中", "类型认不出": "中"}
    by_no = {d["no"]: d for d in items}
    rows_p = [p for p in validate(items, now, cfg) if p[0] in ("✘", "⚠")]
    for i, (lv, cat, no, row, detail, fix) in enumerate(rows_p, 2):
        d = by_no.get(no) or {}
        vals = [i - 1, no, d.get("type") or d.get("type_raw") or "", d.get("area") or "",
                d.get("place") or "", cat, detail, fix, level.get(cat, "中")]
        for j, v in enumerate(vals, 1):
            c = sh.cell(i, j, v)
            if j == 9:
                c.alignment = Alignment(horizontal="center")
                c.fill = red if v == "高" else yellow
    if not rows_p:
        sh.cell(2, 1, "—")
        sh.cell(2, 2, "没有查出问题")

    wb.save(str(out))
    return {"st": st_all, "unique": len(unique), "types": types, "rows_p": len(rows_p)}


# ---------- 命令 ----------

def base_now(a):
    s = getattr(a, "now", None)
    if not s:
        return datetime.now().replace(second=0, microsecond=0)
    d = parse_dt(s)
    if d is None:
        raise hk.UserError("--now 要写成 2026-12-05 09:00 这样")
    return d


def cfg_of(a):
    return {
        "valid_hours": float(a.valid_hours) if getattr(a, "valid_hours", None) else VALID_HOURS,
        "o2_min": float(a.o2_min) if getattr(a, "o2_min", None) is not None else O2_MIN,
        "o2_max": float(a.o2_max) if getattr(a, "o2_max", None) is not None else O2_MAX,
        "lel_max": float(a.lel_max) if getattr(a, "lel_max", None) is not None else LEL_MAX,
        "co_max": float(a.co_max) if getattr(a, "co_max", None) is not None else CO_MAX,
        "h2s_max": float(a.h2s_max) if getattr(a, "h2s_max", None) is not None else H2S_MAX,
        "min_measures": int(a.min_measures) if getattr(a, "min_measures", None) is not None else MIN_MEASURES,
    }


def load(a, now):
    cfg = cfg_of(a)
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f, getattr(a, "sheet", None))
    best = None
    for name, rows in sheets:
        hrow, cols = find_header(rows)
        if hrow is None or "no" not in cols:
            continue
        sc = score_ticket(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    if best is None:
        raise hk.UserError("没认出作业票台账：表头至少要有 票号 和 作业类型 两列，表头放在前几行，别合并单元格")
    _, sheet, rows, hrow, cols = best
    recs = parse_tickets(rows, hrow, cols)
    if not recs:
        raise hk.UserError("表头认出来了，但一张票也没读到：检查是不是从表头下面就开始空着")
    items = [enrich(r, now, cfg) for r in recs]
    prob = validate(items, now, cfg)
    return f, sheet, cols, items, prob, cfg


def cmd_audit(a):
    now = base_now(a)
    f, sheet, cols, items, prob, cfg = load(a, now)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "作业票核查.xlsx")

    meta = [f"数据来源：{f.name}（工作表「{sheet}」）；按 {now.strftime('%Y-%m-%d %H:%M')} 核对，"
            "表改过之后重新跑一次。"]
    res = write_xlsx(xls, items, now, meta, cfg)
    st = res["st"]
    unique = by_type(items)
    bad_x = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]

    print(f"读表：{f.name}（工作表「{sheet}」）　{len(items)} 行，按票号去重后 {len(unique)} 张票")
    print(f"基准时间 {now.strftime('%Y-%m-%d %H:%M')}　默认有效期 {cfg['valid_hours']:g} 小时")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))

    print("\n一、按作业类型统计")
    rows = []
    for t in dict.fromkeys(d["type"] or "（未填）" for d in unique):
        g = [d for d in unique if (d["type"] or "（未填）") == t]
        s = type_stat(g)
        rows.append([t, s["n"], s["closed"], s["open"], s["overtime"], s["overdue"],
                     s["gas_missing"], s["gas_over"], s["guard"], s["approve"]])
    print_table(["类型", "票数", "已关闭", "未关闭", "超时", "逾期", "气体缺失", "气体超限", "监护人", "审批顺序"], rows)
    print(f"  合计 {st['n']} 张：已关闭 {st['closed']}、未关闭 {st['open']}，有问题 {st['bad']} 张")

    cats = {}
    for lv, cat, no, row, detail, fix in prob:
        if lv in ("✘", "⚠"):
            cats.setdefault(cat, []).append(no)
    print(f"\n二、不合规汇总（{sum(len(v) for v in cats.values())} 条）")
    if cats:
        rows = [[c, len(v), "、".join(v[:4]) + ("…" if len(v) > 4 else "")] for c, v in cats.items()]
        print_table(["问题类别", "条数", "涉及票号"], rows)
    else:
        print("  没查出问题。")

    print("\n三、重点问题明细")
    show = [p for p in prob if p[0] in ("✘", "⚠")][:10]
    if show:
        for i, (lv, cat, no, row, detail, fix) in enumerate(show, 1):
            print(f"  {i}. {no}（第 {row} 行）【{cat}】{detail}")
            print(f"     怎么改：{fix}")
        if len([p for p in prob if p[0] in ("✘", "⚠")]) > 10:
            print("     （更多见「问题清单」表）")
    else:
        print("  没有 ✘ 和 ⚠。")

    od = [d for d in unique if d["overdue_h"] is not None]
    print(f"\n四、逾期未关闭清单（{len(od)} 张）")
    if od:
        for d in od:
            print(f"  {d['no']} {d['type']}｜{d['place'] or '—'}｜计划 {fmt_dt(d['end'])} 结束"
                  f"｜已过 {fmt_span(d['overdue_h'])}｜申请人 {d['applicant'] or '—'}")
    else:
        print("  没有未关闭又过了结束时间的票。")

    print(f"\n数据检查：✘ {len(bad_x)} 条，⚠ {len(warn)} 条")
    print(f"\n已生成：{xls}")
    print("    4 张表：明细（一票一行，带时长、超时、气体检测、异常标记）、按类型、按区域、问题清单（带整改建议和严重度）")
    print("\n" + DISCLAIM)
    return 0


def cmd_check(a):
    """内置小例子自检：把 SKILL.md 里写的手算场景跑一遍，断言结果对得上"""
    cfg = {"valid_hours": 8.0, "o2_min": 19.5, "o2_max": 23.5, "lel_max": 10.0,
           "co_max": 30.0, "h2s_max": 10.0, "min_measures": 3}
    now = datetime(2026, 12, 6, 15, 0)
    fails = []

    def want(label, got, expect):
        good = got == expect
        if not good:
            fails.append(label)
        print(f"  {'✔' if good else '✘'} {label}：{got}" + ("" if good else f"（应为 {expect}）"))

    def mk(**kw):
        rec = {"row": 2, "baddates": [], "no": "DH-001", "type": "动火", "type_raw": "动火作业",
               "area": "A区", "place": "A区-1F 管道", "content": "焊接", "applicant": "张伟",
               "guardian": "李强", "approver": "王敏", "status": "已关闭", "measure": "清理可燃物；灭火器；监火人",
               "note": "",
               "apply": datetime(2026, 12, 5, 8, 40), "approve": datetime(2026, 12, 5, 8, 55),
               "start": datetime(2026, 12, 5, 9, 0), "end": datetime(2026, 12, 5, 17, 0),
               "close": datetime(2026, 12, 5, 18, 0), "valid": None,
               "gas": {"o2": 20.9, "lel": 2.0, "co": 3.0, "h2s": 0.0},
               "gas_raw": {}}
        rec.update(kw)
        return enrich(rec, now, cfg)

    print("危险作业票核查自检（基准时间 2026-12-06 15:00）")

    print("\n1. 动火票有效期 8 小时：09:00 开票、18:00 关票 → 超时 1 小时")
    d = mk()
    want("作业时长", fmt_h(d["duration"]), "9")
    want("超时", fmt_h(d["overtime"]), "1")
    want("标记", any("超时未关闭" in f for f in d["flags"]), True)
    d8 = mk(close=datetime(2026, 12, 5, 17, 0))
    want("整 8 小时关票不算超时", any("超时未关闭" in f for f in d8["flags"]), False)
    want("有效期可配成 10 小时", any("超时未关闭" in f for f in mk(close=datetime(2026, 12, 5, 18, 0),
                                                              valid=10.0)["flags"]), False)

    print("\n2. 气体检测：O2 19.0% 低于 19.5% 下限 → 超限；阈值可配")
    want("O2 19.0 → 超限", bool(mk(gas={"o2": 19.0})["gas_over"]), True)
    want("O2 19.5 正好在下限 → 不超", bool(mk(gas={"o2": 19.5})["gas_over"]), False)
    want("O2 24.0 超上限 → 超限", bool(mk(gas={"o2": 24.0})["gas_over"]), True)
    want("可燃气 12%LEL → 超限", bool(mk(gas={"lel": 12.0})["gas_over"]), True)
    cfg2 = dict(cfg)
    cfg2["o2_min"] = 19.0
    want("下限改成 19.0 后 O2 19.0 不超",
         bool(enrich({"row": 2, "baddates": [], "no": "T", "type": "受限空间", "type_raw": "",
                      "area": "A区", "place": "", "content": "", "applicant": "", "guardian": "李强",
                      "approver": "王敏", "status": "已关闭", "measure": "隔离；通风；检测；监护", "note": "",
                      "apply": now, "approve": now, "start": datetime(2026, 12, 5, 9, 0),
                      "end": datetime(2026, 12, 5, 12, 0), "close": datetime(2026, 12, 5, 12, 0),
                      "valid": None, "gas": {"o2": 19.0}, "gas_raw": {}}, now, cfg2)["gas_over"]), False)

    print("\n3. 受限空间票没填气体检测 → 气体检测缺失；高处作业不强制")
    want("受限空间缺气体", mk(type="受限空间", gas={"o2": None, "lel": None, "co": None, "h2s": None})["gas_missing"], True)
    want("动火缺气体", mk(gas={"o2": None, "lel": None, "co": None, "h2s": None})["gas_missing"], True)
    want("高处不填气体不算缺失", mk(type="高处", gas={"o2": None, "lel": None, "co": None, "h2s": None})["gas_missing"], False)

    print("\n4. 监护人 = 申请人 → 监护人异常；监护人空 → 缺失")
    want("同名", any("监护人异常" in f for f in mk(guardian="张伟")["flags"]), True)
    want("不同名", any("监护人异常" in f for f in mk(guardian="李强")["flags"]), False)
    want("为空", any("监护人缺失" in f for f in mk(guardian="")["flags"]), True)

    print("\n5. 审批时间早于申请时间 → 审批顺序异常")
    want("审批 08:55 早于申请 09:10",
         any("审批顺序异常" in f for f in mk(apply=datetime(2026, 12, 5, 9, 10),
                                             approve=datetime(2026, 12, 5, 8, 55))["flags"]), True)
    want("审批晚于申请", any("审批顺序异常" in f for f in mk()["flags"]), False)

    print("\n6. 票号重复 1 条；未关闭且过了结束时间 → 逾期清单")
    rows = [mk(no="DH-001", row=2), mk(no="DH-001", row=3)]
    prob = validate(rows, now, cfg)
    want("票号重复条数", sum(1 for p in prob if p[1] == "票号重复"), 1)
    d3 = mk(no="DH-003", status="未关闭", close=None, end=datetime(2026, 12, 5, 17, 0))
    want("逾期未关闭", any("逾期未关闭" in f for f in d3["flags"]), True)
    want("逾期小时数", round(d3["overdue_h"]), 22)
    want("已关闭的不进逾期", any("逾期未关闭" in f for f in mk()["flags"]), False)

    print("\n7. 作业类型认得出常见写法")
    want("动火作业", type_kind("动火作业"), "动火")
    want("登高作业", type_kind("登高作业"), "高处")
    want("有限空间作业", type_kind("有限空间作业"), "受限空间")
    want("临时用电", type_kind("临时用电"), "临时用电")
    want("吊装作业", type_kind("吊装作业"), "吊装")
    want("乱写", type_kind("特殊作业"), "?")

    print("\n8. 按作业类型统计：动火 5、受限空间 3、高处 2、临时用电 1")
    rows = ([mk(no=f"DH-{i:03d}") for i in range(5)]
            + [mk(no=f"SX-{i:03d}", type="受限空间") for i in range(3)]
            + [mk(no=f"GC-{i:03d}", type="高处") for i in range(2)]
            + [mk(no="YD-001", type="临时用电")])
    u = by_type(rows)
    cnt = {t: sum(1 for d in u if d["type"] == t) for t in ("动火", "受限空间", "高处", "临时用电")}
    want("票数", len(u), 11)
    want("动火 / 受限空间 / 高处 / 临时用电",
         "/".join(str(cnt[t]) for t in ("动火", "受限空间", "高处", "临时用电")), "5/3/2/1")

    print()
    if fails:
        print(f"✘ 自检没通过：{len(fails)} 项不对 —— " + "、".join(fails))
        print("计算口径改过就要同步改这里，别让示例和代码对不上。")
        return 2
    print("✔ 自检通过：8 组核对都对得上，可以放心用。")
    print("手算场景见 SKILL.md「怎么算的」，示例数据跑 sample 就能复现。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    now = base_now(a)
    day = now.date() - timedelta(days=1)

    def t(days, hh, mm=0):
        return datetime(*(day + timedelta(days=days)).timetuple()[:3], hh, mm)

    def dt_(hh, mm=0):
        return t(0, hh, mm)

    # 票号, 类型, 区域, 地点, 内容, 申请人, 监护人, 审批人, 申请, 审批, 开始, 计划结束, 关票, 状态,
    # O2, LEL, CO, H2S, 安全措施
    rows = [
        ("DH-2026-001", "动火作业", "A区", "A区-1F 蒸汽管道", "管道补焊", "张伟", "李强", "王敏",
         dt_(8, 40), dt_(8, 55), dt_(9, 0), dt_(17, 0), dt_(18, 0), "已关闭",
         20.9, 2, 3, 0, "清理可燃物；配备灭火器；指定监火人；动火证公示"),
        ("DH-2026-002", "动火作业", "B区", "B区-2F 检修平台", "支架切割", "陈勇", "刘洋", "王敏",
         dt_(12, 30), dt_(12, 45), dt_(13, 0), dt_(16, 0), dt_(16, 30), "已关闭",
         20.8, 0, 5, 0, "清理可燃物；配备灭火器；指定监火人"),
        ("DH-2026-003", "动火作业", "C区", "C区-1F 料仓", "料仓打磨", "赵磊", "孙倩", "王敏",
         dt_(8, 20), dt_(8, 35), dt_(9, 0), dt_(17, 0), None, "未关闭",
         20.7, 1, 2, 0, "清理可燃物；配备灭火器；指定监火人"),
        ("DH-2026-004", "动火作业", "A区", "A区-3F 风机房", "法兰焊接", "王磊", "王磊", "王敏",
         dt_(7, 40), dt_(7, 55), dt_(8, 0), dt_(12, 0), dt_(11, 50), "已关闭",
         20.9, 0, 0, 0, "清理可燃物；配备灭火器；指定监火人"),
        ("DH-2026-005", "动火作业", "D区", "D区-2F 泵房", "阀门熔接", "周涛", "吴敏", "王敏",
         dt_(13, 10), dt_(13, 5), dt_(13, 30), dt_(17, 0), dt_(16, 50), "已关闭",
         20.9, 0, 4, 0, "清理可燃物；配备灭火器；指定监火人"),
        ("SX-2026-011", "受限空间作业", "B区", "B区-1F 污水池", "池底清淤", "李刚", "郑华", "王敏",
         dt_(8, 10), dt_(8, 25), dt_(8, 30), dt_(16, 30), dt_(16, 20), "已关闭",
         None, None, None, None, "隔离；通风；监护；检测合格后进入"),
        ("SX-2026-012", "受限空间作业", "C区", "C区-2F 储罐", "罐内检查", "孙磊", "钱伟", "王敏",
         dt_(7, 50), dt_(8, 5), dt_(8, 10), dt_(12, 0), dt_(11, 55), "已关闭",
         19.0, 0, 0, 0, "隔离；通风；监护；检测合格后进入"),
        ("SX-2026-013", "受限空间作业", "A区", "A区-1F 地沟", "地沟清理", "胡军", "林芳", "王敏",
         dt_(8, 45), dt_(9, 0), dt_(9, 5), dt_(15, 0), dt_(14, 50), "已关闭",
         20.9, 0, 2, 0, "隔离；通风；监护；检测合格后进入"),
        ("GC-2026-021", "高处作业", "B区", "B区 外墙 5 米", "外墙修补", "马强", "刘洋", "王敏",
         t(-3, 8, 0), t(-3, 8, 15), t(-3, 8, 20), t(-3, 17, 0), t(-3, 15, 50), "已关闭",
         None, None, None, None, "系安全带；搭脚手架；设警戒区；专人监护"),
        ("GC-2026-022", "高处作业", "C区", "C区 灯杆 8 米", "路灯更换", "何军", "孙倩", "王敏",
         t(-2, 9, 0), t(-2, 9, 10), t(-2, 9, 15), t(-2, 16, 0), t(-2, 15, 50), "已关闭",
         None, None, None, None, "系安全带；升降车；设警戒区；专人监护"),
        ("YD-2026-031", "临时用电", "D区", "D区 检修区", "临时配电箱接电", "杨帆", "周涛", "王敏",
         t(-2, 10, 0), t(-2, 10, 10), t(-2, 10, 20), t(-2, 12, 0), t(-2, 11, 50), "已关闭",
         None, None, None, None, "漏电保护；接地；线路架空；专人检查"),
    ]
    # 故意留的问题：DH-2026-002 重复录了一次
    rows.append(rows[1])

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "作业票示例.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "作业票示例.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "作业票"
    ws["A1"] = "示例危险作业票台账（票号、人员、时间都是编的，只用来试 check / audit）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["票号", "作业类型", "区域", "作业地点", "作业内容", "申请人", "监护人", "审批人",
            "申请时间", "审批时间", "开始时间", "计划结束时间", "关票时间", "关闭状态",
            "氧气(%)", "可燃气(%LEL)", "一氧化碳(ppm)", "硫化氢(ppm)", "安全措施"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, r in enumerate(rows, 4):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j in (9, 10, 11, 12, 13):
                c.number_format = "yyyy-mm-dd hh:mm"
    for j, w in enumerate([15, 12, 8, 18, 18, 8, 8, 8, 16, 16, 16, 16, 16, 9, 9, 11, 12, 11, 36], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    wb.save(str(out))

    print(f"已存：{out}（{len(rows)} 行作业票，11 张有效票 + 1 行重复）")
    print("这份示例按 SKILL.md 的手算场景造的，跑 audit 应该得到：")
    print("  1. 动火 5、受限空间 3、高处 2、临时用电 1（按票号去重后 11 张）")
    print("  2. DH-2026-001：09:00 开到 18:00 关，有效期 8 小时 → 超时 1 小时，「超时未关闭」")
    print("  3. SX-2026-011：受限空间票没填气体检测 → 「气体检测缺失」")
    print("  4. SX-2026-012：O2 19.0% 低于 19.5% 下限 → 「气体检测超限」")
    print("  5. DH-2026-004：监护人 = 申请人（王磊） → 「监护人异常」")
    print("  6. DH-2026-005：审批 13:05 早于申请 13:10 → 「审批顺序异常」")
    print("  7. DH-2026-002 重复录了一次 → 「票号重复」")
    print("  8. DH-2026-003：未关闭且已过计划结束时间 → 进逾期清单")
    print("\n接着跑：check（自检）　和　audit 作业票示例.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读作业票、能写核查 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("这个技能只出 Excel，不需要 Word，也不需要额外装包。")
    print("在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="pt.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("audit", help="核查作业票，出核查 Excel、不合规清单和整改建议")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--now", help="按哪个时间算（默认现在），写成 2026-12-05 09:00")
    c.add_argument("--valid-hours", type=float, help="作业票默认有效期（小时），默认 8")
    c.add_argument("--o2-min", type=float, help="氧气下限 %%，默认 19.5")
    c.add_argument("--o2-max", type=float, help="氧气上限 %%，默认 23.5")
    c.add_argument("--lel-max", type=float, help="可燃气上限 %%LEL，默认 10")
    c.add_argument("--co-max", type=float, help="一氧化碳上限 ppm，默认 30")
    c.add_argument("--h2s-max", type=float, help="硫化氢上限 ppm，默认 10")
    c.add_argument("--min-measures", type=int, help="安全措施至少几项，默认 3")

    c = s.add_parser("check", help="自检：内置小例子断言计算正确，不用传文件")
    c = s.add_parser("sample", help="造一份 12 行作业票的示例表")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    c.add_argument("--now", help="按哪个时间算（默认现在）")

    return hk.run(p, {"audit": cmd_audit, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
