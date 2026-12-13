"""工装夹具台账：读工装台账（编号、名称、适用产品/工序、设计寿命 模次或次数、已使用次数、
上次保养日、保养周期、状态 在用/停用/报废、存放位置）和使用记录（日期、工装编号、领用人、
使用次数/模次增量、异常描述），算剩余寿命＝设计寿命−累计使用，分「已超寿命 / 低于 5% /
低于 10% / 正常」四档，按保养周期算下次保养日和超期，查账实不符（记录里有、台账里没有的编号）
和累计次数对不上；出台账 Excel（台账、寿命预警、保养计划、异常记录）和预警清单 Markdown。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

DISCLAIM = ("寿命和保养只按台账里的设计寿命、已用次数和保养周期推算；设计寿命以工装图纸、"
            "验收单为准，保养周期以工装管理制度和保养规程为准。剩余寿命是排产参考，"
            "不能代替首件检验和末件确认。")

HEAD_FILL = "DCE6F1"
WARN_FILL = "FFF2CC"
BAD_FILL = "F8CBAD"
GREY_FILL = "EDEDED"

LIFE_WARN = 0.10        # 剩余低于 10% 预警
LIFE_URGE = 0.05        # 剩余低于 5% 加急
SERVICE_WARN = 30       # 保养剩余多少天内算「快到期」
SERVICE_URGE = 7        # 保养剩余多少天内算「马上到期」
TOL_DEFAULT = 0         # 台账已用次数和记录加总的允许差异

LEDGER_ALIASES = {
    "no": ("工装编号", "夹具编号", "模具编号", "工装号", "图号", "编号"),
    "name": ("工装名称", "夹具名称", "模具名称", "工装夹具名称", "名称"),
    "prod": ("适用产品", "对应产品", "适用产品/工序", "产品/工序", "适用机型", "产品"),
    "proc": ("适用工序", "使用工序", "适用工位", "工序", "工位"),
    "life": ("设计寿命模次", "设计寿命次数", "设计寿命", "额定寿命", "设计模次", "设计次数",
             "寿命模次", "寿命"),
    "unit": ("寿命单位", "计量单位", "单位"),
    "used": ("已使用次数", "已用次数", "累计使用次数", "累计模次", "已使用模次", "累计使用",
             "已使用", "累计次数", "使用次数"),
    "last_service": ("上次保养日期", "上次保养日", "最近保养日", "上次维护日", "上次保养",
                     "保养日期"),
    "cycle": ("保养周期(天)", "保养周期", "保养间隔", "维护周期", "保养频次"),
    "status": ("工装状态", "使用状态", "状态"),
    "loc": ("存放位置", "存放地点", "库位", "位置"),
}
LEDGER_ORDER = ["no", "name", "prod", "proc", "life", "unit", "used", "last_service",
                "cycle", "status", "loc"]
LEDGER_NAME = {
    "no": "编号", "name": "名称", "prod": "适用产品", "proc": "适用工序", "life": "设计寿命",
    "unit": "寿命单位", "used": "已使用次数", "last_service": "上次保养日",
    "cycle": "保养周期", "status": "状态", "loc": "存放位置",
}

LOG_ALIASES = {
    "date": ("使用日期", "领用日期", "记录日期", "日期"),
    "no": ("工装编号", "工装号", "编号"),
    "who": ("领用人", "使用人", "操作人", "使用人员", "责任人", "领用"),
    "inc": ("使用次数/模次", "使用模次", "使用次数", "本次模次", "本次次数", "模次", "增量", "次数"),
    "abn": ("异常描述", "异常情况", "问题描述", "异常", "备注", "说明"),
}
LOG_ORDER = ["date", "no", "who", "inc", "abn"]
LOG_NAME = {"date": "日期", "no": "工装编号", "who": "领用人", "inc": "使用次数",
            "abn": "异常描述"}

EXCLUDE = ("合计", "小计", "总计", "序号", "备注", "说明")

ACTIVE = ("在用", "使用中", "在产", "正常", "在用中", "投产")
IDLE = ("停用", "暂停", "封存", "闲置", "待修", "维修中", "待报废")
SCRAP = ("报废", "已报废", "作废", "淘汰", "已淘汰")

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)

LVL_ORDER = {"已超寿命": 0, "低于 5%": 1, "低于 10%": 2, "无法计算": 3, "正常": 4}


# ---------- 通用小工具 ----------

def sval(v):
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = str(s)
    k = max(0, n - dw(s))
    return (" " * k + s) if right else (s + " " * k)


def print_table(head, rows):
    widths = [max(dw(h), *(dw(r[i]) if i < len(r) else 0 for r in rows)) if rows else dw(h)
              for i, h in enumerate(head)]
    print("  ".join(pad(h, w) for h, w in zip(head, widths)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(r[i] if i < len(r) else "", w) for i, w in enumerate(widths)))


def num(x, nd=2):
    if x is None:
        return ""
    v = round(float(x), nd)
    if v == int(v):
        return str(int(v))
    return f"{v:.{nd}f}".rstrip("0").rstrip(".")


def fmt_pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def clip(s, n):
    s = str(s or "")
    return s if dw(s) <= n else s[:max(1, n - 1)] + "…"


def fmt_d(d):
    return "" if d is None else d.isoformat()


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
    s = str(v).strip().replace("　", " ")
    if not s:
        return None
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


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--"):
        return None
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)(?:模次|次|件)?", s)
    return float(m.group(1)) if m else None


def to_days(v):
    """保养周期换算成天。返回 (天数, 是否认得出, 提示)。
    认：30、30天、1个月、3个月、半年、1周、每周、每月、每季。"""
    if v is None or isinstance(v, bool):
        return None, True, ""
    if isinstance(v, (int, float)):
        return int(round(float(v))), True, ""
    s = str(v).strip().replace("　", " ").replace(" ", "")
    if not s:
        return None, True, ""
    if s in ("半年", "每半年"):
        return 182, True, ""
    if s in ("每季", "每季度", "季度"):
        return 90, True, ""
    m = re.fullmatch(r"每?(\d+(?:\.\d+)?)?(个)?(周|星期|礼拜|月|季度|天|日|年)?", s)
    if not m:
        return None, False, ""
    x = float(m.group(1)) if m.group(1) else 1.0
    unit = m.group(3) or ""
    if unit in ("周", "星期", "礼拜"):
        return int(round(x * 7)), True, "周期按周写的，已折算成天"
    if unit == "月":
        return int(round(x * 30)), True, "周期按月写的，已按 30 天 = 1 个月折算"
    if unit == "季度":
        return int(round(x * 90)), True, "周期按季写的，已按 90 天 = 1 季折算"
    if unit == "年":
        return int(round(x * 365)), True, "周期按年写的，已按 365 天折算"
    return int(round(x)), True, ""


def status_kind(v):
    s = str(v or "").strip()
    if not s:
        return "unknown"
    if any(k in s for k in SCRAP):
        return "scrap"
    if any(k in s for k in IDLE):
        return "idle"
    if any(k in s for k in ACTIVE):
        return "active"
    return "unknown"


# ---------- 表头 ----------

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
            if i in used or not h or any(t in h for t in EXCLUDE):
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


def find_header(rows, aliases, order, key_roles):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        score = len(cols) + 2 * sum(1 for k in key_roles if k in cols)
        if score > best[0]:
            best = (score, i, cols)
    return best[1], best[2]


def read_book(f, sheets=None):
    if f.suffix.lower() in (".xls",):
        raise hk.UserError("老的 .xls 打不开：用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    try:
        from openpyxl import load_workbook
        wb = load_workbook(str(f), data_only=True, read_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开（{type(e).__name__}）：确认没加密，"
                           f"也没有密码保护；只支持 .xlsx、.xlsm")
    try:
        names = list(wb.sheetnames)
        if sheets:
            for s in sheets:
                if s and s not in names:
                    raise hk.UserError(f"没有叫「{s}」的工作表；这个文件里有：{'、'.join(names)}")
        out = []
        for name in (sheets or names):
            if name is None:
                out.append((None, []))
                continue
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            out.append((name, rows[:20000]))
        return out, names
    finally:
        wb.close()


def cell(r, j):
    return r[j] if j is not None and j < len(r) else None


# ---------- 记录 ----------

def parse_ledger(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(sval(c) for c in r):
            continue
        if any(t in sval(cell(r, cols[k])) for t in EXCLUDE
               for k in ("no", "name") if k in cols):
            continue
        raw_life = cell(r, cols.get("life"))
        raw_used = cell(r, cols.get("used"))
        raw_cyc = cell(r, cols.get("cycle"))
        life = to_num(raw_life)
        used = to_num(raw_used)
        cyc, cyc_ok, cyc_note = to_days(raw_cyc)
        unit = sval(cell(r, cols.get("unit")))
        if not unit:
            head = sval(cell(rows[hrow], cols.get("life"))) if "life" in cols else ""
            unit = "模次" if "模次" in head else "次"
        out.append({
            "row": i + 1,
            "no": sval(cell(r, cols.get("no"))),
            "name": sval(cell(r, cols.get("name"))),
            "prod": sval(cell(r, cols.get("prod"))),
            "proc": sval(cell(r, cols.get("proc"))),
            "life": life,
            "life_ok": not (sval(raw_life) and life is None),
            "raw_life": raw_life,
            "unit": unit,
            "used": used,
            "used_ok": not (sval(raw_used) and used is None),
            "raw_used": raw_used,
            "raw_cycle": raw_cyc,
            "cycle": cyc,
            "cycle_ok": cyc_ok,
            "cycle_note": cyc_note,
            "raw_service": cell(r, cols.get("last_service")),
            "last_service": parse_date(cell(r, cols.get("last_service"))),
            "status": sval(cell(r, cols.get("status"))),
            "status_kind": status_kind(cell(r, cols.get("status"))),
            "loc": sval(cell(r, cols.get("loc"))),
        })
    return out


def parse_log(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(sval(c) for c in r):
            continue
        if any(t in sval(cell(r, cols[k])) for t in EXCLUDE
               for k in ("no",) if k in cols):
            continue
        raw_inc = cell(r, cols.get("inc"))
        inc = to_num(raw_inc)
        out.append({
            "row": i + 1,
            "raw_date": cell(r, cols.get("date")),
            "date": parse_date(cell(r, cols.get("date"))),
            "no": sval(cell(r, cols.get("no"))),
            "who": sval(cell(r, cols.get("who"))),
            "inc": inc,
            "inc_ok": not (sval(raw_inc) and inc is None),
            "raw_inc": raw_inc,
            "abn": sval(cell(r, cols.get("abn"))),
        })
    return out


# ---------- 计算 ----------

def label(t):
    a, b = t["no"], t["name"]
    return f"{a} {b}".strip() or "（没填编号）"


def prod_text(t):
    a, b = t["prod"], t["proc"]
    if a and b:
        return f"{a} / {b}"
    return a or b


def life_level(left, pct):
    if left is None or pct is None:
        return "无法计算"
    if left <= 0:
        return "已超寿命"
    if pct < LIFE_URGE:
        return "低于 5%"
    if pct < LIFE_WARN:
        return "低于 10%"
    return "正常"


def service_status(next_d, today):
    if next_d is None:
        return "无法计算", None
    left = (next_d - today).days
    if left < 0:
        return "已超期", left
    if left <= SERVICE_URGE:
        return f"{SERVICE_URGE} 天内", left
    if left <= SERVICE_WARN:
        return f"{SERVICE_WARN} 天内", left
    return "正常", left


def enrich(tools, logs, today, tol):
    by_no = {}
    for lg in logs:
        if lg["no"]:
            by_no.setdefault(norm(lg["no"]), []).append(lg)
    for t in tools:
        rs = by_no.get(norm(t["no"]), []) if t["no"] else []
        incs = [x["inc"] for x in rs if x["inc"] is not None]
        ds = sorted(x["date"] for x in rs if x["date"])
        t["log_n"] = len(rs)
        t["log_sum"] = round(sum(incs), 2) if rs and incs else (0.0 if rs else None)
        t["log_last"] = ds[-1] if ds else None
        t["used_eff"] = t["used"] if t["used"] is not None else t["log_sum"]
        t["left"] = (t["life"] - t["used_eff"]) if (t["life"] is not None
                                                    and t["used_eff"] is not None) else None
        t["pct"] = (t["left"] / t["life"]) if (t["life"] not in (None, 0)
                                               and t["left"] is not None) else None
        t["lvl"] = life_level(t["left"], t["pct"])
        t["diff"] = (round(t["used"] - t["log_sum"], 2)
                     if (t["used"] is not None and t["log_sum"] is not None) else None)
        t["diff_bad"] = t["diff"] is not None and abs(t["diff"]) > tol
        if t["last_service"] is not None and t["cycle"] is not None:
            t["next_service"] = t["last_service"] + timedelta(days=t["cycle"])
        else:
            t["next_service"] = None
        t["service_status"], t["service_left"] = service_status(t["next_service"], today)
        t["in_plan"] = t["status_kind"] != "scrap"
    return tools


def unknown_nos(tools, logs):
    known = {norm(t["no"]) for t in tools if t["no"]}
    out = {}
    for lg in logs:
        if lg["no"] and norm(lg["no"]) not in known:
            e = out.setdefault(lg["no"], {"no": lg["no"], "n": 0, "last": None, "rows": []})
            e["n"] += 1
            e["rows"].append(lg["row"])
            if lg["date"] and (e["last"] is None or lg["date"] > e["last"]):
                e["last"] = lg["date"]
    return sorted(out.values(), key=lambda x: (-x["n"], x["no"]))


def counts(tools, today):
    c = {}
    for lv in ("已超寿命", "低于 5%", "低于 10%"):
        c[lv] = sum(1 for t in tools if t["lvl"] == lv)
    c["正常"] = sum(1 for t in tools if t["lvl"] == "正常")
    c["无法计算"] = sum(1 for t in tools if t["lvl"] == "无法计算")
    c["active"] = sum(1 for t in tools if t["status_kind"] == "active")
    c["idle"] = sum(1 for t in tools if t["status_kind"] == "idle")
    c["scrap"] = sum(1 for t in tools if t["status_kind"] == "scrap")
    c["svc_over"] = sum(1 for t in tools if t["in_plan"] and t["service_status"] == "已超期")
    c["svc_soon"] = sum(1 for t in tools if t["in_plan"] and t["service_status"].endswith("天内"))
    return c


# ---------- 数据检查 ----------

def validate(tools, logs, cols, log_cols, today, tol):
    out = []

    def add(lv, who, row, what, fix):
        out.append((lv, who, row, what, fix))

    seen = {}
    for t in tools:
        who = label(t)
        if not t["no"]:
            add("✘", t["name"] or "（没编号）", t["row"], "编号空着",
                "填上工装编号，和铭牌、图纸号一致；没有编号的和对不上使用记录")
        else:
            seen.setdefault(norm(t["no"]), []).append(t)
        if not t["name"]:
            add("✘", t["no"], t["row"], "名称空着",
                "填上工装名称（如「车门内板冲压模」），预警清单和保养计划都要用它")
        if not t["life_ok"]:
            add("✘", who, t["row"],
                f"设计寿命写的是「{clip(sval(t['raw_life']), 14)}」，不是数字",
                "填数字，如 50000；单位写在「寿命单位」列（模次 / 次），没这一列就按次数算")
        elif t["life"] is None:
            add("✘", who, t["row"], "设计寿命空着",
                "按工装图纸或验收单填设计寿命；不填就算不出剩余寿命，这台会从寿命预警里漏掉")
        elif t["life"] <= 0:
            add("✘", who, t["row"], f"设计寿命是 {num(t['life'])} {t['unit']}",
                "设计寿命要写正数；0 或负数算不出剩余比例，也没法判断什么时候该换")
        if not t["used_ok"]:
            add("✘", who, t["row"],
                f"已使用次数写的是「{clip(sval(t['raw_used']), 14)}」，不是数字",
                "填数字，和累计的使用记录对得上；空着的话按使用记录的加总算")
        elif t["used"] is not None and t["used"] < 0:
            add("✘", who, t["row"], f"已使用次数是 {num(t['used'])}，是负数",
                "改成实际累计次数；负数多半是把报废重置、或者手滑多打了一个减号")
        if t["life"] is not None and t["used_eff"] is not None and t["used_eff"] > t["life"]:
            lv = "✘" if t["status_kind"] == "active" else "⚠"
            add(lv, who, t["row"],
                f"已经用了 {num(t['used_eff'])} {t['unit']}，超过设计寿命 "
                f"{num(t['life'])}（超 {num(t['used_eff'] - t['life'])}）",
                "超过设计寿命的工装不能再按原用途投产：换新、降级使用或报废，"
                "台账里的状态跟着改，别让它在产线上继续跑")
        if t["raw_service"] in (None, "") or (isinstance(t["raw_service"], str)
                                             and not t["raw_service"].strip()):
            add("⚠", who, t["row"], "上次保养日空着",
                "填上一次实际保养的日期；空着就排不出下次保养，这台会从保养计划里漏掉")
        elif t["last_service"] is None:
            add("✘", who, t["row"],
                f"上次保养日写的是「{clip(sval(t['raw_service']), 16)}」，认不出",
                "改成 2026-03-15 这样的年月日；只写「3月15日」没有年份的认不出")
        elif t["last_service"] > today:
            add("⚠", who, t["row"],
                f"上次保养日在未来（{t['last_service']:%Y-%m-%d}）",
                "多半是年份写错；对着保养记录改过来，不然下次保养日会往后推，超期的被当成正常")
        if not t["cycle_ok"]:
            add("✘", who, t["row"],
                f"保养周期写的是「{clip(sval(t['raw_cycle']), 14)}」，认不出",
                "按天填整数，如 30、90；也可以写「1个月」「3个月」「半年」，脚本会折算成天")
        elif t["cycle"] is None:
            add("✘", who, t["row"], "保养周期空着",
                "填保养间隔天数（常用 30、90、180），按保养规程填")
        elif t["cycle"] <= 0:
            add("✘", who, t["row"], f"保养周期是 {num(t['cycle'])} 天",
                "周期要写正数；0 或负数排不出下次保养日")
        elif t["cycle_note"]:
            add("⚠", who, t["row"], t["cycle_note"] + f"（{t['cycle']} 天）",
                "确认折算对得上保养规程；能直接写天数就写天数")
        if not t["status"]:
            add("⚠", who, t["row"], "状态空着",
                "填「在用」「停用」或「报废」；状态空着的按在用处理，报废的会被算进寿命预警")
        elif t["status_kind"] == "unknown":
            add("⚠", who, t["row"],
                f"状态写的是「{clip(t['status'], 10)}」，认不出是在用、停用还是报废",
                "统一写「在用」「停用」「报废」三种之一，维修中可以写「待修」")
        if not t["loc"]:
            add("⚠", who, t["row"], "存放位置空着",
                "填存放位置或库位（如「模具库 B-12」），找工装、盘库都靠它")

        if t["diff_bad"]:
            add("✘", who, t["row"],
                f"台账已用 {num(t['used'])}，使用记录加总 {num(t['log_sum'])}，差 "
                f"{num(t['diff'])} {t['unit']}",
                "两张表对一遍：要么台账漏登，要么记录漏填/多填。整月对账时以领用单为准，"
                "改完两边一致再出预警（差异容忍可以加 --tol）")
        if t["status_kind"] == "scrap" and t["log_n"]:
            add("✘", who, t["row"],
                f"状态是报废，使用记录里还有 {t['log_n']} 次使用"
                + (f"，最近一次 {t['log_last']:%Y-%m-%d}" if t["log_last"] else ""),
                "报废的工装不能再领用：核对是不是报废后又被拿去用，或者编号写错、"
                "报废状态没同步；确认报废的把这台从领用清单里摘掉，工装上挂牌")
        if t["status_kind"] == "idle" and t["log_n"]:
            add("⚠", who, t["row"],
                f"状态是停用，使用记录里还有 {t['log_n']} 次使用"
                + (f"，最近一次 {t['log_last']:%Y-%m-%d}" if t["log_last"] else ""),
                "停用的工装临时启用的，在记录里写清原因和批准人；长期不同时，把状态改回在用")

    for k, rs in seen.items():
        if len(rs) < 2:
            continue
        rows = "、".join(str(r["row"]) for r in rs)
        names = "、".join(r["name"] or "（没名称）" for r in rs[:3])
        add("✘", rs[0]["no"], None,
            f"编号重复 {len(rs)} 次（第 {rows} 行：{names}）",
            "一件工装一个编号：重复登记的把两条并成一条；翻新过、改过型的，"
            "编号后面加 -01、-02 并写明改型记录")

    for u in unknown_nos(tools, logs):
        add("✘", u["no"], None,
            f"使用记录里有这个编号，台账里没有（{u['n']} 条，第 "
            + "、".join(str(x) for x in u["rows"][:6]) + " 行）",
            "账实不符：要么台账漏登了这件工装（补登），要么记录里编号写错（对照领用单改）；"
            "不补的话这台的使用次数永远算不进寿命")

    if log_cols:
        for lg in logs:
            who = lg["no"] or "（没编号）"
            if lg["raw_date"] in (None, "") or (isinstance(lg["raw_date"], str)
                                                and not lg["raw_date"].strip()):
                add("✘", who, lg["row"], "使用记录的日期空着",
                    "填领用/使用的日期，写成 2026-03-15；日期空着的记录排不进时间线")
            elif lg["date"] is None:
                add("✘", who, lg["row"],
                    f"使用记录的日期写的是「{clip(sval(lg['raw_date']), 16)}」，认不出",
                    "改成 2026-03-15 这样的年月日")
            elif lg["date"] > today:
                add("⚠", who, lg["row"],
                    f"使用记录日期在未来（{lg['date']:%Y-%m-%d}）",
                    "多半是年份写错；改成实际领用日期")
            if not lg["inc_ok"]:
                add("✘", who, lg["row"],
                    f"这次的使用次数写的是「{clip(sval(lg['raw_inc']), 12)}」，不是数字",
                    "填数字（这次用了多少次/多少模次）；保养、维修那几行填 0，别留空")
            elif lg["inc"] is None:
                add("⚠", who, lg["row"], "这次的使用次数空着",
                    "填这次的增量；保养、维修、借出没生产的那几行填 0，"
                    "留空的话累计加总会偏小")
            elif lg["inc"] < 0:
                add("⚠", who, lg["row"], f"这次的使用次数是 {num(lg['inc'])}，是负数",
                    "增量不能为负；返修后重新计数的，在异常描述里写清，另起一行记 0")
            if not lg["who"]:
                add("⚠", who, lg["row"], "领用人空着",
                    "填上领用人，出异常、追责任时要能找到人")

    return out


# ---------- Excel ----------

def sheet_head(ws, head, widths, row=1):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.row_dimensions[row].height = 30


def title(ws, text, span=8, size=14):
    from openpyxl.styles import Font
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=size)
    if span > 1:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
    ws.row_dimensions[1].height = 26


def lvl_fill(lvl):
    return {"已超寿命": BAD_FILL, "低于 5%": BAD_FILL, "低于 10%": WARN_FILL}.get(lvl)


def write_ledger_xlsx(out, tools, logs, today, src, tol):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    thin = Side(style="thin", color="B4B4B4")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    c = counts(tools, today)
    wb = Workbook()

    # --- 台账 ---
    ws = wb.active
    ws.title = "台账"
    title(ws, "工装夹具台账", 17)
    ws["A2"] = (f"来源：{src}　基准日：{today:%Y-%m-%d}　共 {len(tools)} 件（在用 {c['active']}、"
                f"停用 {c['idle']}、报废 {c['scrap']}）　寿命预警 {c['已超寿命'] + c['低于 5%'] + c['低于 10%']} 件、"
                f"保养超期 {c['svc_over']} 件")
    ws["A2"].font = Font(size=10, color="555555")
    head = ["编号", "名称", "适用产品/工序", "设计寿命", "单位", "已使用", "剩余寿命", "剩余比例",
            "寿命状态", "使用状态", "上次保养日", "保养周期(天)", "下次保养日", "保养剩余天数",
            "保养状态", "存放位置", "记录加总", "差异"]
    sheet_head(ws, head, [13, 20, 20, 10, 7, 9, 9, 9, 11, 9, 12, 11, 12, 11, 11, 15, 9, 8], row=4)
    r = 5
    for t in sorted(tools, key=lambda x: (LVL_ORDER.get(x["lvl"], 9),
                                          x["left"] if x["left"] is not None else 9e9, x["no"])):
        vals = [t["no"], t["name"], prod_text(t), t["life"], t["unit"], t["used"], t["left"],
                fmt_pct(t["pct"]), t["lvl"], t["status"] or "（未填）", t["last_service"],
                t["cycle"], t["next_service"], t["service_left"], t["service_status"],
                t["loc"], t["log_sum"], t["diff"]]
        for j, v in enumerate(vals, 1):
            cv = ws.cell(r, j, v)
            cv.border = border
            if j in (11, 13) and v:
                cv.number_format = "yyyy-mm-dd"
            if j in (4, 6, 7, 12, 14, 17, 18):
                cv.alignment = Alignment(horizontal="right")
        fill = lvl_fill(t["lvl"])
        if fill:
            ws.cell(r, 9).fill = PatternFill("solid", fgColor=fill)
        if t["service_status"] == "已超期":
            ws.cell(r, 15).fill = PatternFill("solid", fgColor=BAD_FILL)
        elif t["service_status"].endswith("天内"):
            ws.cell(r, 15).fill = PatternFill("solid", fgColor=WARN_FILL)
        if t["status_kind"] == "scrap":
            ws.cell(r, 10).fill = PatternFill("solid", fgColor=GREY_FILL)
        if t["diff_bad"]:
            ws.cell(r, 18).fill = PatternFill("solid", fgColor=BAD_FILL)
        r += 1
    ws.freeze_panes = "B5"

    # --- 寿命预警 ---
    ws = wb.create_sheet("寿命预警")
    title(ws, "寿命预警（剩余寿命低于 10%、低于 5%、已超设计寿命）", 10)
    head = ["等级", "编号", "名称", "适用产品/工序", "设计寿命", "已使用", "剩余寿命", "剩余比例",
            "使用状态", "建议"]
    sheet_head(ws, head, [11, 13, 20, 20, 10, 9, 9, 9, 9, 34], row=3)
    r = 4
    warn = sorted([t for t in tools if t["lvl"] in ("已超寿命", "低于 5%", "低于 10%")],
                  key=lambda x: (LVL_ORDER[x["lvl"]], x["pct"] if x["pct"] is not None else 0))
    for t in warn:
        if t["lvl"] == "已超寿命":
            tip = "不能按原用途投产：换新、降级或报废，状态跟着改"
        elif t["lvl"] == "低于 5%":
            tip = "排产前确认备件/新工装到货时间，这次用完即换"
        else:
            tip = "排产时留出更换时间，下次保养时一并评估"
        if t["status_kind"] == "scrap":
            tip = "已报废，确认没有在产线上继续使用"
        vals = [t["lvl"], t["no"], t["name"], prod_text(t), t["life"], t["used_eff"],
                t["left"], fmt_pct(t["pct"]), t["status"] or "（未填）", tip]
        for j, v in enumerate(vals, 1):
            cv = ws.cell(r, j, v)
            cv.border = border
            if j in (5, 6, 7):
                cv.alignment = Alignment(horizontal="right")
            if j == 10:
                cv.alignment = Alignment(wrap_text=True, vertical="top")
        fill = lvl_fill(t["lvl"])
        if fill:
            ws.cell(r, 1).fill = PatternFill("solid", fgColor=fill)
        r += 1
    if not warn:
        ws.cell(4, 1, "没有低于 10% 的，寿命都还宽裕。")
    ws.freeze_panes = "A4"

    # --- 保养计划 ---
    ws = wb.create_sheet("保养计划")
    title(ws, "保养计划（报废的不排，按下次保养日排）", 9)
    ws["A2"] = (f"基准日 {today:%Y-%m-%d}；已超期 {c['svc_over']} 件、"
                f"{SERVICE_WARN} 天内 {c['svc_soon']} 件")
    ws["A2"].font = Font(size=10, color="555555")
    head = ["编号", "名称", "存放位置", "使用状态", "上次保养日", "保养周期(天)", "下次保养日",
            "剩余天数", "状态"]
    sheet_head(ws, head, [13, 20, 16, 10, 12, 11, 12, 9, 11], row=4)
    r = 5
    plan = sorted([t for t in tools if t["in_plan"] and t["next_service"] is not None],
                  key=lambda x: x["next_service"])
    for t in plan:
        vals = [t["no"], t["name"], t["loc"], t["status"] or "（未填）", t["last_service"],
                t["cycle"], t["next_service"], t["service_left"], t["service_status"]]
        for j, v in enumerate(vals, 1):
            cv = ws.cell(r, j, v)
            cv.border = border
            if j in (5, 7) and v:
                cv.number_format = "yyyy-mm-dd"
            if j in (6, 8):
                cv.alignment = Alignment(horizontal="right")
        if t["service_status"] == "已超期":
            ws.cell(r, 9).fill = PatternFill("solid", fgColor=BAD_FILL)
        elif t["service_status"].endswith("天内"):
            ws.cell(r, 9).fill = PatternFill("solid", fgColor=WARN_FILL)
        r += 1
    if not plan:
        ws.cell(5, 1, "没有可排的（缺上次保养日或保养周期，先跑 check）。")
    ws.freeze_panes = "A5"

    # --- 异常记录 ---
    ws = wb.create_sheet("异常记录")
    abns = sorted([lg for lg in logs if lg["abn"]],
                  key=lambda x: (x["date"] or date.min), reverse=True)
    title(ws, f"异常记录（使用记录里写了异常的，{len(abns)} 条）", 6)
    head = ["日期", "工装编号", "工装名称", "领用人", "本次次数", "异常描述"]
    sheet_head(ws, head, [12, 13, 20, 10, 9, 46], row=3)
    by_no = {}
    for t in tools:
        if t["no"]:
            by_no.setdefault(norm(t["no"]), t)
    r = 4
    for lg in abns:
        t = by_no.get(norm(lg["no"]))
        vals = [lg["date"], lg["no"], t["name"] if t else "（台账里没有）", lg["who"], lg["inc"],
                lg["abn"]]
        for j, v in enumerate(vals, 1):
            cv = ws.cell(r, j, v)
            cv.border = border
            if j == 1 and v:
                cv.number_format = "yyyy-mm-dd"
            if j == 6:
                cv.alignment = Alignment(wrap_text=True, vertical="top")
        r += 1
    if not abns:
        ws.cell(4, 1, "使用记录里没有写异常的。")
    ws.freeze_panes = "A4"
    wb.save(str(out))


# ---------- Markdown ----------

def report_md(tools, logs, today, src, tol, unknown):
    c = counts(tools, today)
    warn = sorted([t for t in tools if t["lvl"] in ("已超寿命", "低于 5%", "低于 10%")],
                  key=lambda x: (LVL_ORDER[x["lvl"]], x["pct"] if x["pct"] is not None else 0))
    over = sorted([t for t in tools if t["in_plan"] and t["service_status"] == "已超期"],
                  key=lambda x: x["service_left"])
    soon = sorted([t for t in tools if t["in_plan"] and t["service_status"].endswith("天内")
                   and t["service_status"] != "已超期"], key=lambda x: x["service_left"])
    abns = sorted([lg for lg in logs if lg["abn"]], key=lambda x: (x["date"] or date.min), reverse=True)
    bad_use = [t for t in tools if t["status_kind"] == "scrap" and t["log_n"]]
    diff = [t for t in tools if t["diff_bad"]]

    lines = [f"# 工装预警清单（{today:%Y-%m-%d}）", "",
             f"- 来源：{src}",
             f"- 台账 {len(tools)} 件：在用 {c['active']}、停用 {c['idle']}、报废 {c['scrap']}",
             f"- 寿命预警 {len(warn)} 件：已超寿命 {c['已超寿命']}、低于 5% {c['低于 5%']}、"
             f"低于 10% {c['低于 10%']}",
             f"- 保养：超期 {c['svc_over']} 件、{SERVICE_WARN} 天内 {c['svc_soon']} 件",
             f"- 使用记录 {len(logs)} 条：异常 {len(abns)} 条、账实不符 {len(unknown)} 个编号",
             "", "## 一、寿命预警", "",
             "| 等级 | 编号 | 名称 | 产品/工序 | 设计寿命 | 已使用 | 剩余 | 剩余比例 | 建议 |",
             "|---|---|---|---|---|---|---|---|---|"]
    if warn:
        for t in warn:
            if t["lvl"] == "已超寿命":
                tip = "不能按原用途投产：换新、降级或报废"
            elif t["lvl"] == "低于 5%":
                tip = "排产前确认新工装到货，这次用完即换"
            elif t["status_kind"] == "scrap":
                tip = "已报废，确认没在产线上继续用"
            else:
                tip = "排产留更换时间，下次保养一并评估"
            lines.append(f"| {t['lvl']} | {t['no']} | {t['name']} | {prod_text(t) or '—'} | "
                         f"{num(t['life'])} {t['unit']} | {num(t['used_eff'])} | {num(t['left'])} | "
                         f"{fmt_pct(t['pct'])} | {tip} |")
    else:
        lines.append("| — | — | — | — | — | — | — | — | 没有低于 10% 的 |")

    lines += ["", "## 二、保养计划", "", "### 已超期（先做）", "",
              "| 编号 | 名称 | 位置 | 上次保养 | 周期(天) | 下次保养 | 超期天数 |",
              "|---|---|---|---|---|---|---|"]
    if over:
        for t in over:
            lines.append(f"| {t['no']} | {t['name']} | {t['loc'] or '—'} | "
                         f"{fmt_d(t['last_service'])} | {t['cycle']} | {fmt_d(t['next_service'])} | "
                         f"{-t['service_left']} |")
    else:
        lines.append("| — | — | — | — | — | — | 没有超期的 |")
    lines += ["", f"### {SERVICE_WARN} 天内到期", "",
              "| 编号 | 名称 | 位置 | 下次保养 | 剩余天数 |", "|---|---|---|---|---|"]
    if soon:
        for t in soon:
            lines.append(f"| {t['no']} | {t['name']} | {t['loc'] or '—'} | "
                         f"{fmt_d(t['next_service'])} | {t['service_left']} |")
    else:
        lines.append("| — | — | — | — | 没有 |")

    lines += ["", "## 三、异常记录", "", "| 日期 | 编号 | 名称 | 领用人 | 次数 | 异常描述 |",
              "|---|---|---|---|---|---|"]
    if abns:
        by_no = {norm(t["no"]): t for t in tools if t["no"]}
        for lg in abns[:40]:
            t = by_no.get(norm(lg["no"]))
            lines.append(f"| {fmt_d(lg['date'])} | {lg['no']} | {t['name'] if t else '（台账里没有）'} | "
                         f"{lg['who'] or '—'} | {num(lg['inc'])} | {lg['abn']} |")
    else:
        lines.append("| — | — | — | — | — | 没有 |")

    lines += ["", "## 四、账实不符和累计差异", ""]
    if unknown:
        lines += ["| 记录里的编号 | 条数 | 最近一次 | 怎么处理 |", "|---|---|---|---|"]
        for u in unknown:
            lines.append(f"| {u['no']} | {u['n']} | {fmt_d(u['last']) or '—'} | "
                         "台账补登，或改记录里的编号 |")
    else:
        lines.append("- 使用记录里的编号都能在台账里找到。")
    if diff:
        lines += ["", "| 编号 | 名称 | 台账已用 | 记录加总 | 差异 |", "|---|---|---|---|---|"]
        for t in diff:
            lines.append(f"| {t['no']} | {t['name']} | {num(t['used'])} | {num(t['log_sum'])} | "
                         f"{num(t['diff'])} |")
    else:
        lines.append(f"- 台账已用次数和使用记录加总一致（允许差异 {num(tol)}）。")
    if bad_use:
        lines += ["", "**报废了还在用：** " + "、".join(
            f"{t['no']} {t['name']}（最近 {fmt_d(t['log_last']) or '—'}）" for t in bad_use)]

    lines += ["", "## 五、口径", "",
              "- 累计使用 = 台账里的已使用次数；台账没填的，按使用记录里的增量加总。",
              "- 剩余寿命 = 设计寿命 − 累计使用；剩余比例 = 剩余寿命 ÷ 设计寿命。",
              f"- 预警分档：剩余 < {int(LIFE_WARN * 100)}% 预警、< {int(LIFE_URGE * 100)}% 加急、"
              "≤ 0 已超寿命。",
              f"- 下次保养日 = 上次保养日 + 保养周期（天）；超过基准日还没保养算超期，"
              f"提前 {SERVICE_WARN} 天进计划。报废的工装不排保养。",
              f"- 累计差异的容忍度 {num(tol)}（--tol 可调）；差异不是错误，但要对上账。",
              "", f"> {DISCLAIM}"]
    return "\n".join(lines) + "\n"


# ---------- 命令 ----------

def guess_sheets(book, a):
    """台账表：编号+设计寿命/已用+保养；记录表：日期+编号+领用人/次数。"""
    hits = []
    for name, rows in book:
        if not rows:
            hits.append(None)
            continue
        h1, c1 = find_header(rows, LEDGER_ALIASES, LEDGER_ORDER,
                             ("no", "life", "used", "cycle", "last_service", "status"))
        h2, c2 = find_header(rows, LOG_ALIASES, LOG_ORDER, ("date", "no", "who", "inc", "abn"))
        s1 = sum(1 for k in ("no", "name", "life", "used", "last_service", "cycle", "status", "loc")
                 if k in c1) + (3 if "life" in c1 or "used" in c1 else 0)
        s2 = sum(1 for k in ("date", "no", "who", "inc", "abn") if k in c2) \
            + (3 if "date" in c2 and "inc" in c2 else 0)
        hits.append((name, rows, (h1, c1, s1), (h2, c2, s2)))

    led = log = None
    if a.ledger_sheet:
        led = next((x for x in hits if x and x[0] == a.ledger_sheet), None)
    if led is None:
        cands = [x for x in hits if x and x[2][2] >= 3]
        led = max(cands, key=lambda x: x[2][2]) if cands else None
    names = [x[0] for x in hits if x]
    if a.log_sheet:
        log = next((x for x in hits if x and x[0] == a.log_sheet), None)
    else:
        cands = [x for x in hits if x and x is not led and x[3][2] >= 3
                 and "date" in x[3][1] and "no" in x[3][1]]
        if cands:
            log = max(cands, key=lambda x: x[3][2])
    if led is None:
        raise hk.UserError("没认出工装台账：第一行要有「工装编号」「名称」「设计寿命」「已使用次数」；"
                           f"这个文件里有工作表：{'、'.join(names) if names else '（空）'}。"
                           "没有台账可以先跑 sample 造一份")
    return led, log


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".xls")
    book, names = read_book(f)
    for s in (getattr(a, "ledger_sheet", None), getattr(a, "log_sheet", None)):
        if s and s not in names:
            raise hk.UserError(f"没有叫「{s}」的工作表；这个文件里有：{'、'.join(names)}")
    led, log = guess_sheets(book, a)
    hrow, cols, _ = led[2]
    if "no" not in cols:
        raise hk.UserError("台账里没认出「工装编号」列：表头写成 编号 / 工装编号")
    if "life" not in cols and "used" not in cols:
        raise hk.UserError("台账里没认出「设计寿命」和「已使用次数」列：剩余寿命靠这两列算")
    tools = parse_ledger(led[1], hrow, cols)
    if not tools:
        raise hk.UserError("台账表头认出来了，但一件工装也没读到：检查是不是表头下面就开始空着")
    logs, log_cols, log_name = [], {}, None
    if log is not None:
        lhrow, lcols, _ = log[3]
        logs = parse_log(log[1], lhrow, lcols)
        log_cols, log_name = lcols, log[0]
    today = base_date(a)
    tol = float(getattr(a, "tol", TOL_DEFAULT) or 0)
    tools = enrich(tools, logs, today, tol)
    unknown = unknown_nos(tools, logs)
    prob = validate(tools, logs, cols, log_cols, today, tol)
    return f, led[0], log_name, cols, log_cols, tools, logs, prob, today, tol, unknown


def base_date(a):
    t = getattr(a, "today", None)
    if t:
        d = parse_date(t)
        if d is None:
            raise hk.UserError("--today 要写成 2026-06-30 这样")
        return d
    return date.today()


def cmd_ledger(a):
    f, lname, gname, cols, log_cols, tools, logs, prob, today, tol, unknown = load(a)
    c = counts(tools, today)
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(outdir / "工装台账.xlsx")
    md = hk.new_path(outdir / "工装预警.md")

    print(f"读表：{f.name}（台账「{lname}」{len(tools)} 件"
          + (f"、使用记录「{gname}」{len(logs)} 条" if gname else "、没有使用记录表") + "）")
    print(f"基准日 {today:%Y-%m-%d}　累计差异容忍 {num(tol)}")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(LEDGER_NAME[k] for k in LEDGER_ORDER if k in cols))
    if log_cols:
        print("记录表认出 " + str(len(log_cols)) + " 列："
              + "、".join(LOG_NAME[k] for k in LOG_ORDER if k in log_cols))

    print(f"\n一、台账：在用 {c['active']}、停用 {c['idle']}、报废 {c['scrap']}")
    warn = sorted([t for t in tools if t["lvl"] in ("已超寿命", "低于 5%", "低于 10%")],
                  key=lambda x: (LVL_ORDER[x["lvl"]], x["pct"] if x["pct"] is not None else 0))
    print(f"\n二、寿命预警（{len(warn)} 件：已超 {c['已超寿命']}、低于 5% {c['低于 5%']}、"
          f"低于 10% {c['低于 10%']}）")
    if warn:
        print_table(["等级", "编号", "名称", "设计寿命", "已用", "剩余", "比例"],
                    [[t["lvl"], t["no"], clip(t["name"], 16),
                      f"{num(t['life'])} {t['unit']}", num(t["used_eff"]),
                      num(t["left"]), fmt_pct(t["pct"])] for t in warn[:10]])
        if len(warn) > 10:
            print(f"  另有 {len(warn) - 10} 件，见工装台账.xlsx 的「寿命预警」页")
    else:
        print("  没有低于 10% 的。")

    over = sorted([t for t in tools if t["in_plan"] and t["service_status"] == "已超期"],
                  key=lambda x: x["service_left"])
    soon = [t for t in tools if t["in_plan"] and t["service_status"].endswith("天内")
            and t["service_status"] != "已超期"]
    print(f"\n三、保养：超期 {len(over)} 件、{SERVICE_WARN} 天内 {len(soon)} 件")
    if over:
        print_table(["编号", "名称", "位置", "上次保养", "下次保养", "超期天数"],
                    [[t["no"], clip(t["name"], 16), clip(t["loc"], 12), fmt_d(t["last_service"]),
                      fmt_d(t["next_service"]), -t["service_left"]] for t in over[:10]])
        if len(over) > 10:
            print(f"  另有 {len(over) - 10} 件，见「保养计划」页")
    else:
        print("  没有超期的。")

    abns = [lg for lg in logs if lg["abn"]]
    print(f"\n四、使用记录：{len(logs)} 条，写了异常 {len(abns)} 条"
          + (f"、账实不符 {len(unknown)} 个编号" if unknown else ""))
    for u in unknown[:5]:
        print(f"  · 记录里的 {u['no']} 在台账里没有（{u['n']} 条，最近 {fmt_d(u['last']) or '—'}）")
    for t in [x for x in tools if x["diff_bad"]][:5]:
        print(f"  · {t['no']} 台账已用 {num(t['used'])}，记录加总 {num(t['log_sum'])}，"
              f"差 {num(t['diff'])}")
    for t in [x for x in tools if x["status_kind"] == "scrap" and x["log_n"]][:5]:
        print(f"  · {t['no']} {t['name']} 已报废，记录里还有 {t['log_n']} 次使用"
              f"（最近 {fmt_d(t['log_last']) or '—'}）")

    bad = sum(1 for p in prob if p[0] == "✘")
    warn_n = sum(1 for p in prob if p[0] == "⚠")
    print(f"\n数据检查：✘ {bad} 条，⚠ {warn_n} 条" + ("（先跑 check 看怎么改）" if bad else ""))

    write_ledger_xlsx(xls, tools, logs, today, f"{f.name} · {lname}", tol)
    md.write_text(report_md(tools, logs, today, f"{f.name} · {lname}", tol, unknown),
                  encoding="utf-8")

    print("\n已生成：")
    print(f"  {xls}")
    print("    4 张表：台账（一行一件，剩余寿命/比例/状态、保养、记录差异）、寿命预警、保养计划、异常记录")
    print(f"  {md}")
    print("    预警清单：寿命预警、保养计划（超期 / 30 天内）、异常记录、账实不符和累计差异、口径")
    print(f"\n{len(warn)} 件寿命要盯、{len(over)} 件保养超期；先把已超寿命和报废还在用的处理掉，"
          "再排更换和保养。")
    print("\n" + DISCLAIM)
    return 0


def cmd_check(a):
    f, lname, gname, cols, log_cols, tools, logs, prob, today, tol, unknown = load(a)
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    info = [p for p in prob if p[0] == "·"]

    print(f"工装数据检查：{f.name}")
    print(f"  台账「{lname}」{len(tools)} 件"
          + (f"；使用记录「{gname}」{len(logs)} 条" if gname else "；没有找到使用记录表"))
    print(f"基准日 {today:%Y-%m-%d}　累计差异容忍 {num(tol)}")
    print("台账认出 " + str(len(cols)) + " 列：" + "、".join(LEDGER_NAME[k] for k in LEDGER_ORDER if k in cols))
    if log_cols:
        print("记录表认出 " + str(len(log_cols)) + " 列："
              + "、".join(LOG_NAME[k] for k in LOG_ORDER if k in log_cols))
    for role in ("no", "life", "used", "last_service", "cycle"):
        if role not in cols:
            print(f"  ⚠ 台账缺列：{LEDGER_NAME[role]}（缺了这项算不出来）")
    if not log_cols:
        print("  ⚠ 没有使用记录表：账实不符、累计差异、报废仍在用这几项查不了；"
              "同一工作簿里放一张「使用记录」表就能查")
    print()

    def dump(items_, tag, head):
        if not items_:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items_)}）")
        for i, (lv, who, rn, what, fix) in enumerate(items_, 1):
            where = f"（第 {rn} 行）" if rn else ""
            print(f"  {i}. {who}{where}　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话寿命预警、保养计划和账实关系都会错")
    print()
    dump(warn, "⚠", "留意：数据缺口，不影响出表但要补")
    print()
    dump(info, "·", "看情况：提醒一下，不算错")

    print(f"\n合计：台账 {len(tools)} 件、记录 {len(logs)} 条，✘ {len(bad)} 条，⚠ {len(warn)} 条，"
          f"· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 ledger；设计寿命、已用次数、编号对不上，剩余寿命就不可信。")
    else:
        print("✘ 没有；可以跑 ledger 出台账、寿命预警、保养计划和异常记录。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = base_date(a)

    def d(days):
        return today - timedelta(days=days)

    ledger = [
        # 编号, 名称, 产品, 工序, 设计寿命, 单位, 已用, 上次保养, 周期, 状态, 位置
        ["GZ-001", "车门内板冲压模", "A 平台车门", "冲压", 50000, "模次", 48000, d(45), 30, "在用", "模具库 A-01"],
        ["GZ-002", "前盖翻边模", "A 平台前盖", "冲压", 80000, "模次", 79000, d(60), "3个月", "在用", "模具库 A-02"],
        ["GZ-003", "侧围焊接夹具", "B 平台侧围", "焊装", 20000, "次", 21500, d(5), 30, "在用", "焊装线 3 号工位"],
        ["GZ-004", "前门总成检具", "A 平台车门", "检验", 100000, "次", 30000, d(200), 180, "在用", "检具间 C-1"],
        ["GZ-005", "副车架钻孔夹具", "底盘", "机加", 30000, "次", 27000, d(50), 60, "在用", "机加二线"],
        ["GZ-006", "后盖折弯模", "B 平台后盖", "冲压", 60000, "模次", 52000, d(10), 90, "在用", "模具库 A-05"],
        ["GZ-007", "仪表台装配夹具", "C 平台内饰", "总装", 15000, "次", 14000, d(20), 30, "在用", "总装一线"],
        ["GZ-008", "老款翼子板铣夹具", "退市车型", "机加", 5000, "次", 6000, d(400), 30, "报废", "废料区"],
        ["GZ-009", "试制用焊接夹具", "样车", "焊装", 2000, "次", 100, d(100), 90, "停用", "试制车间"],
        ["GZ-010", "保险杠打磨工装", "D 平台保险杠", "涂装", 40000, "次", 12000, d(30), 120, "在用", "涂装二线"],
    ]
    logs = [
        ["2026-09-02", "GZ-004", "刘建国", 10000, ""],
        ["2026-10-08", "GZ-004", "刘建国", 12000, "定位销松动，已紧固"],
        ["2026-11-20", "GZ-004", "陈立", 8000, ""],
        ["2026-09-15", "GZ-007", "王芳", 5000, ""],
        ["2026-10-15", "GZ-007", "王芳", 6000, "夹爪磨损，换了一副"],
        ["2026-11-18", "GZ-007", "李强", 3000, ""],
        ["2026-08-30", "GZ-008", "赵磊", 3000, ""],
        ["2026-09-28", "GZ-008", "赵磊", 3000, "最后一模，型面拉毛，申请报废"],
        ["2026-10-12", "GZ-009", "周敏", 100, "试制借出，用完归还"],
        ["2026-09-20", "GZ-010", "孙浩", 4000, ""],
        ["2026-10-22", "GZ-010", "孙浩", 3850, "顶针断裂，更换后继续"],
        ["2026-11-25", "GZ-010", "孙浩", 4000, ""],
        ["2026-11-26", "GZ-099", "钱伟", 1200, "台账里没有这个编号，账实不符"],
    ]
    # 日期按今天往回排，跨年也说得通：统一换成今天之前的第 N 天
    for i, k in enumerate((88, 60, 20, 80, 50, 22, 95, 70, 40, 75, 40, 8, 6)):
        logs[i][0] = d(k)

    wb = Workbook()
    ws = wb.active
    ws.title = "工装台账"
    head = ["工装编号", "工装名称", "适用产品", "适用工序", "设计寿命", "寿命单位",
            "已使用次数", "上次保养日", "保养周期(天)", "状态", "存放位置"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    r = 2
    for vals in ledger:
        for j, v in enumerate(vals, 1):
            if isinstance(v, date):
                ws.cell(r, j, v).number_format = "yyyy-mm-dd"
            else:
                ws.cell(r, j, v)
        r += 1
    for j, w in enumerate([12, 20, 16, 10, 10, 9, 10, 13, 13, 8, 16], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"

    ws2 = wb.create_sheet("使用记录")
    head2 = ["日期", "工装编号", "领用人", "使用次数", "异常描述"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center")
    r = 2
    for vals in logs:
        for j, v in enumerate(vals, 1):
            if isinstance(v, date):
                ws2.cell(r, j, v).number_format = "yyyy-mm-dd"
            else:
                ws2.cell(r, j, v)
        r += 1
    for j, w in enumerate([13, 12, 10, 10, 36], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A2"

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx = hk.new_path(outdir / "工装信息.xlsx")
    wb.save(str(xlsx))

    print(f"已存：{xlsx}（两张表：工装台账 {len(ledger)} 件、使用记录 {len(logs)} 条，日期相对今天往前排）")
    print("这份示例故意留了几处问题，用来试 check 能不能找出来：")
    print("  · GZ-001 设计寿命 50000、已用 48000，剩 2000（4%），低于 5%")
    print("  · GZ-003 已用 21500，超过设计寿命 20000（已超寿命仍在用）")
    print("  · GZ-008 已经报废，使用记录里还有使用")
    print("  · GZ-010 台账已用 12000，使用记录加总 11850，对不上")
    print("  · GZ-099 使用记录里有，台账里没有（账实不符）")
    print("  · GZ-001、GZ-004、GZ-009 保养超期（GZ-009 是停用的，防锈保养也要排）")
    print("\n接着跑：check 工装信息.xlsx　→　ledger 工装信息.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            print(f"openpyxl {openpyxl.__version__}：能读工装台账、能写台账 Excel")
        except Exception:  # noqa: BLE001
            ok = False
            print(f"openpyxl {openpyxl.__version__}：能 import，但写不了文件")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import importlib
        m = importlib.import_module("hk_route")
        mod = Path(getattr(m, "__file__", ""))
        print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
        for fn in ("UserError", "new_path", "need_file", "run", "read_text"):
            if not hasattr(m, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    print("预警清单是 Markdown 手写的，只用标准库，不需要额外装包。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺东西，先按上面的提示处理。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="tl.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("ledger", help="出台账 Excel（台账/寿命预警/保养计划/异常记录）和预警清单")
    c.add_argument("file")
    c.add_argument("--ledger-sheet", help="台账在哪张工作表")
    c.add_argument("--log-sheet", help="使用记录在哪张工作表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算（默认今天），试数据时用")
    c.add_argument("--tol", type=float, default=TOL_DEFAULT,
                   help="台账已用次数和记录加总的允许差异（默认 0）")

    c = s.add_parser("check", help="查台账和使用记录：设计寿命、日期、编号、账实不符、累计差异")
    c.add_argument("file")
    c.add_argument("--ledger-sheet")
    c.add_argument("--log-sheet")
    c.add_argument("--today", help="按哪天算（默认今天）")
    c.add_argument("--tol", type=float, default=TOL_DEFAULT)

    c = s.add_parser("sample", help="造一份 10 件工装、13 条记录，故意留 5 处问题")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算（默认今天）")

    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
