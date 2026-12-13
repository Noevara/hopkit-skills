"""运动数据复盘：读训练记录（日期、运动类型、时长、距离、平均/最大心率、配速、卡路里、
RPE、静息心率、睡眠）和个人参数（最大心率、静息心率基准），按最大心率百分比分 Z1–Z5，
算训练负荷（时长 ×（平均心率 ÷ 最大心率）² × 100）、周跑量/骑行量、同类型同距离段的配速波动，
标连续 3 天高负荷、睡眠不足、静息心率偏高等恢复预警；查最大心率小于平均心率、时长为 0、
距离为负、日期重复或缺失、RPE 越界、配速和「时长÷距离」差超过 20%。
本机出周报、负荷明细、预警清单三份 Excel。不联网、不调模型、不上传数据。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from datetime import date, datetime, time as dtime, timedelta
from decimal import Decimal, InvalidOperation
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = "运动数据只做记录复盘，不是医疗或教练诊断，身体不适请就医。"

ZONES = ["Z1", "Z2", "Z3", "Z4", "Z5"]
ZONE_RANGE = {"Z1": (0.50, 0.60), "Z2": (0.60, 0.70), "Z3": (0.70, 0.80),
              "Z4": (0.80, 0.90), "Z5": (0.90, 1.00)}
ZONE_SAY = {
    "Z1": "50–60%：热身、拉伸、恢复",
    "Z2": "60–70%：轻松有氧，能正常聊天",
    "Z3": "70–80%：节奏跑，呼吸变深",
    "Z4": "80–90%：乳酸阈值附近，说话费劲",
    "Z5": "90–100%：冲刺、间歇，只能撑很短",
}
TYPES = ("跑步", "骑行", "游泳", "力量", "其他")

LOAD_ALERT = 300.0     # 连续 3 天单日负荷超过这个数算高负荷
SLEEP_ALERT = 6.0      # 睡眠少于几小时算不足
REST_GAP = 5           # 静息心率比基准高几拍算偏高
PACE_GAP = 20.0        # 表里配速和「时长÷距离」差多少百分比算对不上

# ---------- 表头 ----------

REC_ALIASES = {
    "date": ("日期", "训练日期", "运动日期", "日期时间", "训练日"),
    "type": ("运动类型", "类型", "项目", "运动项目", "训练类型", "运动方式"),
    "minutes": ("时长分钟", "时长", "训练时长", "运动时长", "分钟", "用时"),
    "dist": ("距离公里", "距离", "里程", "公里", "运动距离"),
    "avghr": ("平均心率", "平均心率bpm", "心率均值", "平均心跳", "平均心率次分"),
    "maxhr": ("最大心率", "最高心率", "最大心率bpm", "峰值心率"),
    "pace": ("平均配速", "配速", "平均配速分秒公里", "配速分秒公里"),
    "kcal": ("卡路里", "消耗卡路里", "热量", "消耗热量", "千卡", "能量"),
    "rpe": ("主观疲劳rpe", "rpe", "主观疲劳", "疲劳度", "自感疲劳", "主观疲劳程度"),
    "resthr": ("静息心率", "静息心率bpm", "晨起心率", "安静心率", "晨脉"),
    "sleep": ("睡眠时长小时", "睡眠时长", "睡眠小时", "睡眠", "睡眠时间"),
}
REC_ORDER = ["date", "type", "minutes", "dist", "avghr", "maxhr", "pace",
             "kcal", "rpe", "resthr", "sleep"]
REC_NAME = {"date": "日期", "type": "运动类型", "minutes": "时长分钟", "dist": "距离公里",
            "avghr": "平均心率", "maxhr": "最大心率", "pace": "平均配速",
            "kcal": "卡路里", "rpe": "主观疲劳 RPE", "resthr": "静息心率",
            "sleep": "睡眠时长小时"}

PARAM_ALIASES = {
    "maxhr": ("最大心率", "最大心率bpm", "个人最大心率", "最高心率"),
    "resthr": ("静息心率基准", "静息心率", "基准静息心率", "静息基准", "晨脉基准"),
}
PARAM_ORDER = ["maxhr", "resthr"]


# ---------- 通用 ----------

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


def find_header(rows, aliases, order, must=()):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = len(cols) + (3 * sum(1 for m in must if m in cols))
        if sc > best[0]:
            best = (sc, i, cols)
    if best[1] is None or best[0] < 2 or any(m not in best[2] for m in must):
        return None, {}
    return best[1], best[2]


def read_sheets(f, sheet=None):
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


def cell(row, i):
    return row[i] if i is not None and i < len(row) else None


def blank(v):
    return v is None or (isinstance(v, str) and not v.strip())


def iter_rows_after(rows, hrow):
    for idx in range(hrow + 1, len(rows)):
        r = rows[idx]
        if any(not blank(c) for c in r):
            yield idx + 1, r


# ---------- 日期、数字、配速 ----------

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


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


def parse_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "")
    s = re.sub(r"[^\d.+-]", "", s)
    if not re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def parse_int(v):
    x = parse_num(v)
    if x is None or not float(x).is_integer():
        return None
    return int(x)


def parse_type(v):
    s = norm(v)
    if not s:
        return None
    if any(k in s for k in ("跑步", "慢跑", "越野", "跑步机", "跑")):
        return "跑步"
    if any(k in s for k in ("骑行", "骑车", "单车", "自行车", "动感单车")):
        return "骑行"
    if any(k in s for k in ("游泳", "泳池", "泳")):
        return "游泳"
    if any(k in s for k in ("力量", "健身", "器械", "撸铁", "抗阻")):
        return "力量"
    if any(k in s for k in ("其他", "拉伸", "瑜伽", "散步", "放松", "走路")):
        return "其他"
    return None


def parse_pace(v):
    """平均配速，返回每公里秒数。5:30、5'30"、26:40、Excel 时间都认。"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, dtime):
        if v.hour == 0 and v.minute > 0 and v.second > 0:
            return v.minute * 60 + v.second
        return v.hour * 60 + v.minute + v.second / 60.0
    if isinstance(v, (int, float)):
        x = float(v)
        if 0 < x < 1:
            return int(round(x * 86400))
        if 1 <= x <= 120:
            return int(round(x * 60))
        return None
    s = str(v).strip()
    if not s:
        return None
    m = re.search(r"(\d{1,3})\s*[:：'′分]\s*(\d{1,2})(?:\s*[:：'\"″秒]\s*(\d{1,2}))?", s)
    if m:
        sec = int(m.group(1)) * 60 + int(m.group(2)) + int(m.group(3) or 0)
        return sec if sec > 0 else None
    x = parse_num(s)
    if x is not None and 1 <= x <= 120:
        return int(round(x * 60))
    return None


def fmt_pace(sec):
    if sec is None:
        return "—"
    sec = int(round(sec))
    return f"{sec // 60}:{sec % 60:02d}"


# ---------- 读记录 ----------

def parse_record(row, cols, rowno):
    out = {"row": rowno, "issues": []}
    issues = out["issues"]

    def get(role):
        return cell(row, cols.get(role))

    d = parse_date(get("date"))
    if d is None:
        issues.append((rowno, "✘", f"日期缺失或认不出（{get('date')}）",
                       "写 2026-11-09、2026/11/9、2026年11月9日 或 Excel 日期"))
    out["date"] = d

    typ = parse_type(get("type"))
    if typ is None:
        issues.append((rowno, "✘", f"运动类型认不出（{get('type')}）",
                       "写 跑步 / 骑行 / 游泳 / 力量 / 其他"))
    out["type"] = typ

    minutes = parse_num(get("minutes"))
    if minutes is None:
        issues.append((rowno, "✘", f"时长认不出（{get('minutes')}）", "写分钟数，比如 60"))
    elif minutes <= 0:
        issues.append((rowno, "✘", f"时长不是正数（{get('minutes')}）", "时长要大于 0 分钟"))
    out["minutes"] = minutes

    dist = parse_num(get("dist"))
    if dist is None:
        if not blank(get("dist")):
            issues.append((rowno, "✘", f"距离认不出（{get('dist')}）", "写公里数，比如 10"))
        else:
            issues.append((rowno, "⚠", "距离空着，按 0 公里算", "力量、其他可以留空；跑步、骑行、游泳要填"))
            dist = 0.0
    elif dist < 0:
        issues.append((rowno, "✘", f"距离是负数（{get('dist')}）", "距离不能小于 0"))
    out["dist"] = dist

    avghr = parse_num(get("avghr"))
    if avghr is None or avghr <= 0:
        issues.append((rowno, "✘", f"平均心率缺失或不是正数（{get('avghr')}）", "写 1 以上的心率"))
    out["avghr"] = avghr

    maxhr = parse_num(get("maxhr"))
    if maxhr is None or maxhr <= 0:
        issues.append((rowno, "✘", f"最大心率缺失或不是正数（{get('maxhr')}）", "写这条记录的最高心率"))
    elif avghr is not None and avghr > 0 and maxhr < avghr:
        issues.append((rowno, "✘", f"最大心率 {maxhr:g} 小于平均心率 {avghr:g}",
                       "两条弄反了，或最高心率漏记"))
    out["maxhr"] = maxhr

    pace = parse_pace(get("pace"))
    if pace is None and not blank(get("pace")):
        issues.append((rowno, "⚠", f"配速写法认不出（{get('pace')}）", "写 5:30 这种分:秒"))
    out["pace"] = pace

    kcal = parse_num(get("kcal"))
    if kcal is not None and kcal < 0:
        issues.append((rowno, "⚠", f"卡路里是负数（{kcal:g}）", "按实际消耗填正数"))
    out["kcal"] = kcal

    rpe = parse_int(get("rpe"))
    if rpe is None:
        if blank(get("rpe")):
            issues.append((rowno, "⚠", "RPE 空着", "按 1–10 填主观疲劳"))
        else:
            issues.append((rowno, "✘", f"RPE 不是整数（{get('rpe')}）", "按 1–10 填整数"))
    elif not 1 <= rpe <= 10:
        issues.append((rowno, "✘", f"RPE 越界（{rpe}）", "RPE 只能 1–10"))
    out["rpe"] = rpe

    rest = parse_num(get("resthr"))
    if rest is not None and rest <= 0:
        issues.append((rowno, "⚠", f"静息心率不是正数（{rest:g}）", "按晨脉填 1 以上"))
    out["resthr"] = rest

    sleep = parse_num(get("sleep"))
    if sleep is not None and not 0 <= sleep <= 24:
        issues.append((rowno, "⚠", f"睡眠时长不像小时数（{sleep:g}）", "按小时填，比如 7.5"))
    out["sleep"] = sleep

    if dist is not None and dist > 0 and minutes is not None and minutes > 0:
        calc = minutes * 60.0 / dist
        if pace is not None and abs(pace - calc) / calc * 100.0 > PACE_GAP:
            issues.append((rowno, "⚠",
                           f"表里配速 {fmt_pace(pace)}，时长÷距离 {fmt_pace(calc)}，"
                           f"差 {abs(pace - calc) / calc * 100:.0f}%",
                           "核对距离和时长；配速按哪个口径记的统一一下"))
    return out


def mark_duplicates(records):
    seen = {}
    for r in records:
        if r["date"] is None:
            continue
        if r["date"] in seen:
            r["issues"].append((r["row"], "⚠", f"日期重复（{r['date']} 第 {seen[r['date']]} 行已有）",
                                "同一天多次训练合并成一条，或确认是不是重复导入"))
        else:
            seen[r["date"]] = r["row"]


def load_records(f, sheet=None):
    sheets = read_sheets(f, sheet)
    chosen = None
    for name, rows in sheets:
        hrow, cols = find_header(rows, REC_ALIASES, REC_ORDER, must=("date", "type"))
        if hrow is not None:
            chosen = (name, rows, hrow, cols)
            break
    if chosen is None:
        raise hk.UserError("没找到训练记录表：表头里要有「日期」「运动类型」，表头放在前几行，别合并单元格")
    name, rows, hrow, cols = chosen
    missing = [REC_NAME[r] for r in ("date", "type", "minutes", "dist", "avghr", "maxhr")
               if r not in cols]
    if missing:
        raise hk.UserError(f"「{name}」缺这些列：{'、'.join(missing)}；表头放在前几行，别合并单元格")
    records = [parse_record(r, cols, i) for i, r in iter_rows_after(rows, hrow)]
    if not records:
        raise hk.UserError(f"「{name}」只有表头，没有训练记录；先跑 sample 看看表该怎么填")
    mark_duplicates(records)
    return name, records


def all_issues(items):
    return [i for c in items for i in c["issues"]]


def hard_issues(items):
    return [i for i in all_issues(items) if i[1] == "✘"]


def raise_if_bad(name, items):
    bad = hard_issues(items)
    if not bad:
        return
    lines = [f"第 {r} 行：{w}（{fx}）" if r else f"{w}（{fx}）" for r, _, w, fx in bad[:6]]
    more = f"；还有 {len(bad) - 6} 处" if len(bad) > 6 else ""
    raise hk.UserError(f"「{name}」有 {len(bad)} 处要改：" + "；".join(lines) + more)


# ---------- 参数 ----------

def load_params(f, sheet=None):
    sheets = read_sheets(f, sheet)
    for name, rows in sheets:
        hrow, cols = find_header(rows, PARAM_ALIASES, PARAM_ORDER, must=("maxhr",))
        if hrow is not None:
            maxhr = rest = None
            for _, r in iter_rows_after(rows, hrow):
                if maxhr is None:
                    maxhr = parse_num(cell(r, cols.get("maxhr")))
                if rest is None:
                    rest = parse_num(cell(r, cols.get("resthr")))
                if maxhr is not None:
                    break
            if maxhr is not None:
                return _check_params(name, maxhr, rest)
        # 一格一项的写法：最大心率 | 185
        vals = {}
        for r in rows:
            cells = [c for c in r if not blank(c)]
            if len(cells) < 2:
                continue
            key = norm(cells[0])
            for role, aliases in PARAM_ALIASES.items():
                if key in aliases and role not in vals:
                    vals[role] = parse_num(cells[1])
        if vals.get("maxhr"):
            return _check_params(name, vals["maxhr"], vals.get("resthr"))
    raise hk.UserError("个人参数表里找不到「最大心率」：表头或一格一项都行，先跑 sample 看看")


def _check_params(name, maxhr, rest):
    if maxhr is None or not 100 <= maxhr <= 250:
        raise hk.UserError(f"「{name}」里的最大心率不像人（{maxhr}）：填 100–250 之间，比如 185")
    if rest is None or not 30 <= rest <= 120:
        raise hk.UserError(f"「{name}」里的静息心率基准要填 30–120，比如 55")
    return {"max_hr": float(maxhr), "rest_base": float(rest), "sheet": name}


# ---------- 计算 ----------

def zone_of(ratio):
    if ratio < 0.60:
        return "Z1"
    if ratio < 0.70:
        return "Z2"
    if ratio < 0.80:
        return "Z3"
    if ratio < 0.90:
        return "Z4"
    return "Z5"


def alert(d, kind, what, advice):
    return {"date": d, "kind": kind, "what": what, "advice": advice}


def analyze(records, params, load_alert=LOAD_ALERT, sleep_min=SLEEP_ALERT, rest_gap=REST_GAP):
    max_hr = params["max_hr"]
    base = params["rest_base"]
    alerts = []

    for r in records:
        ratio = (float(r["avghr"]) / max_hr) if r["avghr"] else 0.0
        r["ratio"] = ratio
        r["zone"] = zone_of(ratio)
        r["load"] = round(float(r["minutes"]) * ratio * ratio * 100.0, 1)
        r["pace_calc"] = (int(round(float(r["minutes"]) * 60.0 / float(r["dist"])))
                          if r["dist"] and r["dist"] > 0 else None)
        r["pace_diff"] = None
        r["flags"] = []
        if r["pace"] and r["pace_calc"]:
            diff = abs(r["pace"] - r["pace_calc"]) / r["pace_calc"] * 100.0
            r["pace_diff"] = diff
            if diff > PACE_GAP:
                r["flags"].append("配速对不上")
                alerts.append(alert(r["date"], "数据",
                                    f"配速对不上：表里 {fmt_pace(r['pace'])}，时长÷距离 "
                                    f"{fmt_pace(r['pace_calc'])}，差 {diff:.0f}%",
                                    "核对距离和时长，配速按哪个口径记的统一一下"))
        if r["sleep"] is not None and float(r["sleep"]) < float(sleep_min):
            r["flags"].append("睡眠不足")
            alerts.append(alert(r["date"], "睡眠",
                                f"睡眠 {float(r['sleep']):g} 小时，低于 {sleep_min:g} 小时",
                                "当晚早点睡；连续几天都这样，训练量往下调"))
        if r["resthr"] is not None and float(r["resthr"]) - base >= rest_gap:
            r["flags"].append("静息心率偏高")
            alerts.append(alert(r["date"], "静息心率",
                                f"静息心率 {float(r['resthr']):g}，比基准 {base:g} 高 "
                                f"{float(r['resthr']) - base:g}",
                                "可能没恢复好或身体不适，降强度、多睡一天"))
        if r["avghr"] and float(r["avghr"]) > max_hr:
            r["flags"].append("心率超个人最大值")
            alerts.append(alert(r["date"], "数据",
                                f"平均心率 {float(r['avghr']):g} 超过个人最大心率 {max_hr:g}",
                                "核对个人最大心率或这条记录的心率"))

    daily = {}
    for r in records:
        d = daily.setdefault(r["date"], {"load": 0.0, "minutes": 0.0, "n": 0,
                                         "sleep": [], "rest": [], "types": []})
        d["load"] += r["load"]
        d["minutes"] += float(r["minutes"])
        d["n"] += 1
        d["types"].append(r["type"])
        if r["sleep"] is not None:
            d["sleep"].append(float(r["sleep"]))
        if r["resthr"] is not None:
            d["rest"].append(float(r["resthr"]))

    streak = set()
    for d in sorted(daily):
        days = (d, d - timedelta(days=1), d - timedelta(days=2))
        if all(x in daily for x in days) and all(daily[x]["load"] > float(load_alert) for x in days):
            streak.add(d)
            alerts.append(alert(d, "连续负荷",
                                f"连续 3 天训练负荷都超过 {load_alert:g}"
                                f"（{days[2]}、{days[1]}、{days[0]}）",
                                "安排一天完全休息，或只做拉伸、散步"))
    for d, v in daily.items():
        v["streak"] = d in streak

    weeks = {}
    for r in records:
        iso = r["date"].isocalendar()
        key = (iso[0], iso[1])
        w = weeks.setdefault(key, {"start": r["date"] - timedelta(days=r["date"].weekday()),
                                   "n": 0, "minutes": 0.0, "load": 0.0,
                                   "km": {t: 0.0 for t in TYPES},
                                   "zone": {z: 0.0 for z in ZONES},
                                   "rpe": [], "sleep": [], "rest": []})
        w["n"] += 1
        w["minutes"] += float(r["minutes"])
        w["load"] += r["load"]
        w["km"][r["type"]] += float(r["dist"] or 0)
        w["zone"][r["zone"]] += float(r["minutes"])
        if r["rpe"] is not None:
            w["rpe"].append(float(r["rpe"]))
        if r["sleep"] is not None:
            w["sleep"].append(float(r["sleep"]))
        if r["resthr"] is not None:
            w["rest"].append(float(r["resthr"]))
    for w in weeks.values():
        w["end"] = w["start"] + timedelta(days=6)
        w["avg_rpe"] = sum(w["rpe"]) / len(w["rpe"]) if w["rpe"] else None
        w["avg_sleep"] = sum(w["sleep"]) / len(w["sleep"]) if w["sleep"] else None
        w["avg_rest"] = sum(w["rest"]) / len(w["rest"]) if w["rest"] else None
        w["load"] = round(w["load"], 1)

    zone_total = {z: 0.0 for z in ZONES}
    for r in records:
        zone_total[r["zone"]] += float(r["minutes"])
    total_min = sum(zone_total.values())

    groups = {}
    for r in records:
        if r["dist"] and r["dist"] > 0 and r["pace_calc"]:
            seg = int(round(float(r["dist"])))
            if seg >= 1:
                groups.setdefault((r["type"], seg), []).append(r["pace_calc"])
    pace_groups = []
    for (typ, seg), paces in sorted(groups.items()):
        if len(paces) < 2:
            continue
        fast, slow = min(paces), max(paces)
        pace_groups.append({"type": typ, "seg": seg, "n": len(paces),
                            "fast": fast, "slow": slow,
                            "diff": slow - fast,
                            "rate": (slow - fast) / fast * 100.0})

    alerts.sort(key=lambda x: ((x["date"] or date.min), x["kind"]))
    return {"rows": records, "alerts": alerts, "daily": daily, "weeks": weeks,
            "zone_total": zone_total, "total_min": total_min,
            "pace_groups": pace_groups,
            "total_load": round(sum(r["load"] for r in records), 1),
            "max_hr": max_hr, "rest_base": base}


# ---------- 屏幕输出 ----------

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

def _styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B0B0B0")
    return {
        "head": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "box": Border(left=thin, right=thin, top=thin, bottom=thin),
        "center": Alignment(horizontal="center", vertical="center"),
        "wrap": Alignment(vertical="top", wrap_text=True),
        "font": Font,
    }


def _head(ws, row, head, st):
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = st["font"](bold=True)
        c.fill = st["head"]
        c.alignment = st["center"]
        c.border = st["box"]


def write_weekly(out, res, params):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "按周汇总"
    head = ["周次", "起止", "训练次数", "总时长（分钟）", "训练负荷合计",
            "跑步（公里）", "骑行（公里）", "游泳（公里）", "其他（公里）",
            "Z1（分钟）", "Z2（分钟）", "Z3（分钟）", "Z4（分钟）", "Z5（分钟）",
            "平均 RPE", "平均睡眠（小时）", "平均静息心率"]
    ws.append([f"训练周报（最大心率 {params['max_hr']:g}，静息心率基准 {params['rest_base']:g}）"])
    ws["A1"].font = st["font"](bold=True, size=12)
    ws.append([DISCLAIM])
    ws.append(head)
    _head(ws, 3, head, st)
    for i, (key, w) in enumerate(sorted(res["weeks"].items()), 4):
        ws.append([f"{key[0]}-W{key[1]:02d}", f"{w['start']} ~ {w['end']}", w["n"],
                   round(w["minutes"], 0), round(w["load"], 1),
                   round(w["km"]["跑步"], 1), round(w["km"]["骑行"], 1),
                   round(w["km"]["游泳"], 1), round(w["km"]["其他"], 1)]
                  + [round(w["zone"][z], 0) for z in ZONES]
                  + [None if w["avg_rpe"] is None else round(w["avg_rpe"], 1),
                     None if w["avg_sleep"] is None else round(w["avg_sleep"], 1),
                     None if w["avg_rest"] is None else round(w["avg_rest"], 1)])
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = st["box"]
    tot = 4 + len(res["weeks"])
    ws.cell(tot, 1, "合计").font = st["font"](bold=True)
    ws.cell(tot, 3, sum(w["n"] for w in res["weeks"].values())).font = st["font"](bold=True)
    ws.cell(tot, 4, round(res["total_min"], 0)).font = st["font"](bold=True)
    ws.cell(tot, 5, res["total_load"]).font = st["font"](bold=True)
    for j in range(1, 15):
        ws.cell(tot, j).fill = st["green"]
        ws.cell(tot, j).border = st["box"]
    for j, w in enumerate([10, 24, 9, 13, 13, 11, 11, 11, 11,
                           10, 10, 10, 10, 10, 10, 14, 13], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("心率区间")
    head2 = ["区间", "心率范围（次/分）", "时长（分钟）", "占比", "说明"]
    ws2.append([f"全期心率区间分布（按个人最大心率 {params['max_hr']:g} 的百分比）"])
    ws2["A1"].font = st["font"](bold=True, size=12)
    ws2.append(head2)
    _head(ws2, 2, head2, st)
    for i, z in enumerate(ZONES, 3):
        lo, hi = ZONE_RANGE[z]
        mins = res["zone_total"][z]
        pct = mins / res["total_min"] * 100 if res["total_min"] else 0
        ws2.append([z, f"{round(params['max_hr'] * lo):d}–{round(params['max_hr'] * hi):d}",
                    round(mins, 0), f"{pct:.1f}%", ZONE_SAY[z]])
        for j in range(1, 6):
            ws2.cell(i, j).border = st["box"]
    i = 3 + len(ZONES)
    ws2.append(["合计", "", round(res["total_min"], 0), "100.0%", "按各条记录的平均心率归区间，时长累加"])
    for j in range(1, 6):
        ws2.cell(i, j).font = st["font"](bold=True)
        ws2.cell(i, j).fill = st["green"]
        ws2.cell(i, j).border = st["box"]
    for j, w in enumerate([8, 18, 13, 9, 40], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("配速波动")
    head3 = ["运动类型", "距离段（公里）", "次数", "最快配速", "最慢配速", "快慢差（秒）", "波动率"]
    ws3.append(["同类型、同距离段的快慢差（距离按四舍五入到整公里分组）"])
    ws3["A1"].font = st["font"](bold=True, size=12)
    ws3.append(head3)
    _head(ws3, 2, head3, st)
    if res["pace_groups"]:
        for i, g in enumerate(res["pace_groups"], 3):
            ws3.append([g["type"], g["seg"], g["n"], fmt_pace(g["fast"]), fmt_pace(g["slow"]),
                        g["diff"], f"{g['rate']:.1f}%"])
            for j in range(1, 8):
                ws3.cell(i, j).border = st["box"]
    else:
        ws3.append(["—", "—", 0, "—", "—", "—", "没有同类型同距离段的两次以上记录"])
    for j, w in enumerate([12, 14, 8, 12, 12, 14, 12], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    ws4 = wb.create_sheet("口径说明")
    ws4["A1"] = "这些数怎么算的"
    ws4["A1"].font = st["font"](bold=True, size=12)
    notes = [
        ("心率区间", "平均心率 ÷ 个人最大心率，Z1 50–60%、Z2 60–70%、Z3 70–80%、Z4 80–90%、Z5 90–100%"),
        ("区间归法", "每条记录只按平均心率归一个区间，整条时长算进那个区间；不是逐秒心率曲线"),
        ("训练负荷", "时长（分钟）×（平均心率 ÷ 最大心率）² × 100，四舍五入到 0.1"),
        ("周跑量/骑行量", "按自然周（周一到周日）汇总距离，游泳、其他单列"),
        ("配速", "表里的配速是分:秒/公里；没填就按 时长 ÷ 距离 反推"),
        ("配速波动", "同运动类型、距离四舍五入到同一整公里，至少两条才比，快慢差 = 最慢 − 最快"),
        ("恢复预警", f"睡眠 < {SLEEP_ALERT:g} 小时、静息心率比基准高 {REST_GAP} 次以上、"
                    f"连续 3 天单日负荷 > {LOAD_ALERT:g}"),
        ("口径", DISCLAIM),
    ]
    for i, (k, v) in enumerate(notes, 3):
        ws4.cell(i, 1, k).font = st["font"](bold=True)
        ws4.cell(i, 2, v)
        ws4.cell(i, 1).border = st["box"]
        ws4.cell(i, 2).border = st["box"]
        ws4.cell(i, 2).alignment = st["wrap"]
    ws4.column_dimensions["A"].width = 16
    ws4.column_dimensions["B"].width = 96
    wb.save(str(out))


def write_detail(out, res, params):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "负荷明细"
    head = ["序号", "日期", "星期", "运动类型", "时长（分钟）", "距离（公里）",
            "平均心率", "最大心率", "心率区间", "训练负荷", "配速（表里）",
            "配速（时长÷距离）", "配速偏差", "RPE", "睡眠（小时）", "静息心率", "备注"]
    ws.append([f"逐条负荷（最大心率 {params['max_hr']:g}，静息心率基准 {params['rest_base']:g}）"])
    ws["A1"].font = st["font"](bold=True, size=12)
    ws.append([DISCLAIM])
    ws.append(head)
    _head(ws, 3, head, st)
    weekdays = ["一", "二", "三", "四", "五", "六", "日"]
    for i, r in enumerate(res["rows"], 4):
        ws.append([i - 3, r["date"], "周" + weekdays[r["date"].weekday()], r["type"],
                   float(r["minutes"]), float(r["dist"]), float(r["avghr"]), float(r["maxhr"]),
                   r["zone"], r["load"], fmt_pace(r["pace"]), fmt_pace(r["pace_calc"]),
                   None if r["pace_diff"] is None else f"{r['pace_diff']:.0f}%",
                   r["rpe"], r["sleep"], r["resthr"], "、".join(r["flags"]) or ""])
        for j in range(1, len(head) + 1):
            c = ws.cell(i, j)
            c.border = st["box"]
            if j == 1:
                c.number_format = "0"
            if j == 2:
                c.number_format = "yyyy-mm-dd"
        if r["flags"]:
            ws.cell(i, 17).fill = st["yellow"]
    for j, w in enumerate([6, 11, 7, 10, 11, 11, 9, 9, 9, 10, 11, 14, 10, 7, 11, 9, 22], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "D4"

    ws2 = wb.create_sheet("每日负荷")
    head2 = ["日期", "星期", "训练次数", "当日时长（分钟）", "当日负荷", "睡眠（小时）",
             "静息心率", "连续高负荷", "备注"]
    ws2.append(["按天汇总（连续 3 天单日负荷超过 "
                f"{LOAD_ALERT:g} 会标出来）"])
    ws2["A1"].font = st["font"](bold=True, size=12)
    ws2.append(head2)
    _head(ws2, 2, head2, st)
    for i, d in enumerate(sorted(res["daily"]), 3):
        v = res["daily"][d]
        ws2.append([d, "周" + weekdays[d.weekday()], v["n"], round(v["minutes"], 0),
                    round(v["load"], 1),
                    round(min(v["sleep"]), 1) if v["sleep"] else None,
                    round(max(v["rest"]), 0) if v["rest"] else None,
                    "是" if v["streak"] else "否",
                    "、".join(dict.fromkeys(v["types"]))])
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = st["box"]
        ws2.cell(i, 1).number_format = "yyyy-mm-dd"
        if v["streak"]:
            for j in range(1, len(head2) + 1):
                ws2.cell(i, j).fill = st["yellow"]
    for j, w in enumerate([11, 7, 9, 15, 11, 12, 10, 11, 24], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("口径说明")
    ws3["A1"] = "这些数怎么算的"
    ws3["A1"].font = st["font"](bold=True, size=12)
    notes = [
        ("训练负荷", "时长（分钟）×（平均心率 ÷ 最大心率）² × 100，四舍五入到 0.1"),
        ("心率区间", "平均心率 ÷ 个人最大心率，50% 以下算 Z1，100% 以上算 Z5"),
        ("配速偏差", "|表里配速 − 时长÷距离| ÷（时长÷距离），超过 20% 标黄并写进预警"),
        ("静息心率", "表里逐条填的是当天晨脉，和基准比；不是连续监测值"),
        ("联系", "训练负荷高、睡眠少、晨脉高，三个一起看，比单看一个准"),
        ("口径", DISCLAIM),
    ]
    for i, (k, v) in enumerate(notes, 3):
        ws3.cell(i, 1, k).font = st["font"](bold=True)
        ws3.cell(i, 2, v)
        ws3.cell(i, 1).border = st["box"]
        ws3.cell(i, 2).border = st["box"]
        ws3.cell(i, 2).alignment = st["wrap"]
    ws3.column_dimensions["A"].width = 14
    ws3.column_dimensions["B"].width = 90
    wb.save(str(out))


def write_alerts(out, res, params):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "预警清单"
    head = ["序号", "日期", "类型", "问题", "建议"]
    ws.append(["恢复与异常预警"])
    ws["A1"].font = st["font"](bold=True, size=12)
    ws.append([DISCLAIM])
    ws.append(head)
    _head(ws, 3, head, st)
    if res["alerts"]:
        for i, a in enumerate(res["alerts"], 4):
            ws.append([i - 3, a["date"], a["kind"], a["what"], a["advice"]])
            for j in range(1, 6):
                ws.cell(i, j).border = st["box"]
            ws.cell(i, 2).number_format = "yyyy-mm-dd"
            if a["kind"] == "连续负荷":
                fill = st["red"]
            elif a["kind"] in ("睡眠", "静息心率"):
                fill = st["yellow"]
            else:
                fill = None
            if fill:
                for j in range(1, 6):
                    ws.cell(i, j).fill = fill
    else:
        ws.append(["—", "—", "—", "没发现预警", "保持作息和训练节奏"])
    for j, w in enumerate([6, 11, 12, 62, 48], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("统计")
    from collections import Counter
    kinds = Counter(a["kind"] for a in res["alerts"])
    ws2.append(["项目", "数值"])
    _head(ws2, 1, ["项目", "数值"], st)
    rows = [("预警条数", len(res["alerts"]))]
    for k in ("睡眠", "静息心率", "连续负荷", "数据"):
        rows.append((k, kinds.get(k, 0)))
    for i, (k, v) in enumerate(rows, 2):
        ws2.cell(i, 1, k).font = st["font"](bold=True)
        ws2.cell(i, 2, v)
        ws2.cell(i, 1).border = st["box"]
        ws2.cell(i, 2).border = st["box"]
    ws2.column_dimensions["A"].width = 16
    ws2.column_dimensions["B"].width = 10

    ws3 = wb.create_sheet("声明")
    ws3["A1"] = DISCLAIM
    ws3["A1"].font = st["font"](bold=True, size=12)
    ws3["A3"] = ("这里的预警只看表里的睡眠、静息心率、训练负荷三个数，不能代替医生或教练的判断。"
                 "持续疲劳、胸闷、心悸、关节疼、失眠，先停训并找医生。")
    ws3["A3"].alignment = st["wrap"]
    ws3.column_dimensions["A"].width = 96
    wb.save(str(out))


# ---------- 体检 ----------

def write_health(out, title, issues):
    from openpyxl import Workbook
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "体检表"
    ws.append([title])
    ws["A1"].font = st["font"](bold=True, size=12)
    head = ["行号", "级别", "问题", "怎么改"]
    ws.append(head)
    _head(ws, 2, head, st)
    if not issues:
        ws.append(["—", "✔", "没发现问题", "可以直接跑主命令"])
    for i, (row, lv, what, fix) in enumerate(issues, 3):
        ws.append([row or "—", lv, what, fix])
        fill = st["red"] if lv == "✘" else st["yellow"]
        for j in range(1, 5):
            ws.cell(i, j).border = st["box"]
            ws.cell(i, j).fill = fill
    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 8
    ws.column_dimensions["C"].width = 52
    ws.column_dimensions["D"].width = 50
    wb.save(str(out))


def validate_file(f):
    sheets = read_sheets(f)
    for name, rows in sheets:
        hrow, cols = find_header(rows, REC_ALIASES, REC_ORDER, must=("date", "type"))
        if hrow is not None:
            missing = [REC_NAME[r] for r in ("date", "type", "minutes", "dist", "avghr", "maxhr")
                       if r not in cols]
            if missing:
                raise hk.UserError(f"「{name}」缺这些列：{'、'.join(missing)}")
            records = [parse_record(r, cols, i) for i, r in iter_rows_after(rows, hrow)]
            mark_duplicates(records)
            return f"训练记录表「{name}」（{len(records)} 条）", all_issues(records), len(records)
    raise hk.UserError("这个文件不像训练记录表：表头里要有「日期」「运动类型」")


# ---------- 命令 ----------

def cmd_report(a):
    rec_f = hk.need_file(a.records, ".xlsx", ".xlsm", ".csv")
    par_f = hk.need_file(a.params, ".xlsx", ".xlsm", ".csv")
    rec_sheet, records = load_records(rec_f, a.rec_sheet)
    raise_if_bad(rec_sheet, records)
    params = load_params(par_f, a.param_sheet)
    res = analyze(records, params, float(a.load_alert))

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls1 = hk.new_path(out_dir / "周报.xlsx")
    xls2 = hk.new_path(out_dir / "负荷明细.xlsx")
    xls3 = hk.new_path(out_dir / "预警清单.xlsx")
    write_weekly(xls1, res, params)
    write_detail(xls2, res, params)
    write_alerts(xls3, res, params)

    print(f"读记录：{rec_f.name}（工作表「{rec_sheet}」，{len(records)} 条）")
    print(f"个人参数：{par_f.name}（最大心率 {params['max_hr']:g}，"
          f"静息心率基准 {params['rest_base']:g}）")
    dates = sorted(r["date"] for r in records)
    print(f"周期：{dates[0]} – {dates[-1]}，{len(res['weeks'])} 周")
    print(f"总时长 {res['total_min']:.0f} 分钟，总负荷 {res['total_load']:.1f}")
    print("\n按周：")
    rows = []
    for (y, wk), w in sorted(res["weeks"].items()):
        rows.append([f"{y}-W{wk:02d}", w["n"], f"{w['minutes']:.0f}", f"{w['load']:.1f}",
                     f"{w['km']['跑步']:.1f}", f"{w['km']['骑行']:.1f}",
                     f"{w['km']['游泳']:.1f}", f"{w['zone']['Z4'] + w['zone']['Z5']:.0f}"])
    print_table(["周次", "次数", "时长", "负荷", "跑步km", "骑行km", "游泳km", "Z4+Z5"], rows)
    kinds = {}
    for x in res["alerts"]:
        kinds[x["kind"]] = kinds.get(x["kind"], 0) + 1
    tail = "、".join(f"{k} {v}" for k, v in sorted(kinds.items())) or "无"
    print(f"\n预警 {len(res['alerts'])} 条：{tail}")
    for x in res["alerts"][:6]:
        print(f"  ⚠ {x['date']}　{x['kind']}：{x['what']}")
    if len(res["alerts"]) > 6:
        print(f"  （还有 {len(res['alerts']) - 6} 条，见预警清单）")
    print("\n已生成：")
    print(f"  {xls1}\n    按周汇总 + 心率区间 + 配速波动 + 口径说明")
    print(f"  {xls2}\n    逐条负荷与区间 + 每日负荷")
    print(f"  {xls3}\n    预警清单 + 统计 + 声明")
    print(f"\n{DISCLAIM}")
    print("同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    if a.file:
        f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
        title, issues, count = validate_file(f)
        out = hk.new_path((Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()) / "体检表.xlsx")
        write_health(out, f"{title} 体检", issues)
        bad = [i for i in issues if i[1] == "✘"]
        warn = [i for i in issues if i[1] == "⚠"]
        print(f"体检：{f.name} —— {title}")
        if issues:
            for row, lv, what, fix in issues[:12]:
                where = f"第 {row} 行" if row else "表"
                print(f"  {lv} {where}　{what}（{fix}）")
            if len(issues) > 12:
                print(f"  （还有 {len(issues) - 12} 条，见体检表）")
        print(f"\n✘ {len(bad)} 条，⚠ {len(warn)} 条。体检表：{out}")
        if bad:
            print("✘ 必须先改，主命令才跑得动；⚠ 可以先跑，报表里会标出来。")
        else:
            print("没有 ✘，可以直接跑主命令。")
        return 0

    print("内置例子自检（运动数据复盘）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def R(day, typ="跑步", minutes=60, dist=10, avghr=148, maxhr=185, pace=None,
          rpe=5, rest=55, sleep=7.0, row=2):
        return {"row": row, "date": day, "type": typ, "minutes": float(minutes),
                "dist": float(dist), "avghr": float(avghr), "maxhr": float(maxhr),
                "pace": pace, "kcal": 500, "rpe": rpe, "resthr": rest,
                "sleep": float(sleep), "issues": []}

    params = {"max_hr": 185.0, "rest_base": 55.0}

    print("\n例子 1：训练负荷与心率区间")
    r1 = analyze([R(date(2026, 11, 9), minutes=60, avghr=148)], params)
    ok(abs(r1["rows"][0]["load"] - 3840.0) < 1e-9,
       f"负荷 = 60 ×（148÷185）² × 100 = {r1['rows'][0]['load']:.1f}（应 3840.0，148÷185 = 0.8）")
    ok(zone_of(0.59) == "Z1" and zone_of(0.60) == "Z2" and zone_of(0.70) == "Z3",
       "59% → Z1，60% → Z2，70% → Z3（区间左闭右开）")
    ok(zone_of(0.80) == "Z4" and zone_of(0.90) == "Z5" and zone_of(1.02) == "Z5",
       "80% → Z4，90% → Z5，超过 100% 也算 Z5")

    print("\n例子 2：区间时长与按周汇总")
    recs = [R(date(2026, 11, 9), minutes=60, avghr=148, dist=10),
            R(date(2026, 11, 11), minutes=30, avghr=120, dist=5, rpe=4),
            R(date(2026, 11, 16), minutes=45, avghr=150, dist=8, rpe=6)]
    r2 = analyze(recs, params)
    ok(r2["zone_total"]["Z4"] == 105 and r2["zone_total"]["Z2"] == 30,
       f"区间时长：Z4 60+45 = {r2['zone_total']['Z4']:.0f} 分钟、Z2 {r2['zone_total']['Z2']:.0f} 分钟（应 105 / 30）")
    wk = r2["weeks"]
    key1 = tuple(date(2026, 11, 9).isocalendar()[:2])
    key2 = tuple(date(2026, 11, 16).isocalendar()[:2])
    ok(wk[key1]["n"] == 2 and wk[key1]["km"]["跑步"] == 15,
       f"第一周 2 次、跑步 10+5 = {wk[key1]['km']['跑步']:.0f} 公里（应 2 次 / 15 公里）")
    ok(wk[key2]["n"] == 1 and wk[key2]["km"]["跑步"] == 8, "第二周 1 次、8 公里")

    print("\n例子 3：配速与配速波动")
    ok(parse_pace("5:30") == 330 and parse_pace("26:40") == 1600 and fmt_pace(330) == "5:30",
       "5:30 → 330 秒，26:40 → 1600 秒，再转回 5:30")
    p1 = analyze([R(date(2026, 11, 9), minutes=30, dist=5, pace=330, avghr=148)], params)
    ok(abs(p1["rows"][0]["pace_diff"] - 8.3333) < 0.01,
       f"30 分钟 5 公里 = 6:00，表里 5:30，差 {p1['rows'][0]['pace_diff']:.1f}%（应 8.3%）")
    ok(not any(x["kind"] == "数据" for x in p1["alerts"]), "差 8.3% 不报预警")
    p2 = analyze([R(date(2026, 11, 10), minutes=30, dist=5, pace=240, avghr=148)], params)
    ok(any("配速对不上" in x["what"] for x in p2["alerts"]), "表里 4:00 对 6:00，差 33% → 报预警")
    p3 = analyze([R(date(2026, 11, 9), minutes=50, dist=10, avghr=148),
                  R(date(2026, 11, 10), minutes=60, dist=10, avghr=148)], params)
    ok(len(p3["pace_groups"]) == 1 and p3["pace_groups"][0]["diff"] == 60
       and abs(p3["pace_groups"][0]["rate"] - 20.0) < 1e-9,
       "两次 10 公里 5:00 / 6:00 → 快慢差 60 秒、波动 20.0%")

    print("\n例子 4：恢复预警")
    r4 = analyze([R(date(2026, 11, 9), minutes=10, avghr=185),
                  R(date(2026, 11, 10), minutes=10, avghr=185),
                  R(date(2026, 11, 11), minutes=10, avghr=185)], params)
    ok(any(x["kind"] == "连续负荷" and x["date"] == date(2026, 11, 11) for x in r4["alerts"]),
       "11-09 到 11-11 连续 3 天、每天负荷 1000（>300）→ 11-11 报连续负荷")
    r4b = analyze([R(date(2026, 11, 9), minutes=10, avghr=185),
                   R(date(2026, 11, 10), minutes=10, avghr=185)], params)
    ok(not any(x["kind"] == "连续负荷" for x in r4b["alerts"]), "只有 2 天 → 不报")
    r5 = analyze([R(date(2026, 11, 12), sleep=5.5, rest=61)], params)
    ok(any(x["kind"] == "睡眠" for x in r5["alerts"]), "睡眠 5.5 小时 < 6 → 报睡眠")
    ok(any(x["kind"] == "静息心率" for x in r5["alerts"]), "静息 61 比基准 55 高 6 → 报静息心率")
    r5b = analyze([R(date(2026, 11, 12), sleep=6.5, rest=59)], params)
    ok(not any(x["kind"] in ("睡眠", "静息心率") for x in r5b["alerts"]),
       "睡眠 6.5、静息 59（+4）→ 都不报")

    print("\n例子 5：校验能拦住坏数据")
    cols = {name: i for i, name in enumerate(REC_ORDER)}

    def row(vals):
        return [vals.get(k) for k in REC_ORDER]

    bad1 = parse_record(row({"date": "2026-11-09", "type": "跑步", "minutes": 60, "dist": 10,
                             "avghr": 190, "maxhr": 180, "rpe": 5}), cols, 4)
    ok(any("大于平均心率" in i[2] for i in bad1["issues"]) or
       any("小于平均心率" in i[2] for i in bad1["issues"]),
       "平均 190、最高 180（最大 < 平均）→ 报 ✘")
    bad2 = parse_record(row({"date": "2026-11-09", "type": "跑步", "minutes": 0, "dist": 10,
                             "avghr": 150, "maxhr": 180, "rpe": 5}), cols, 5)
    ok(any("时长不是正数" in i[2] for i in bad2["issues"]), "时长 0 → 报 ✘")
    bad3 = parse_record(row({"date": "2026-11-09", "type": "跑步", "minutes": 60, "dist": -1,
                             "avghr": 150, "maxhr": 180, "rpe": 5}), cols, 6)
    ok(any("距离是负数" in i[2] for i in bad3["issues"]), "距离 −1 → 报 ✘")
    bad4 = parse_record(row({"date": "2026-11-09", "type": "跑步", "minutes": 60, "dist": 10,
                             "avghr": 150, "maxhr": 180, "rpe": 11}), cols, 7)
    ok(any("RPE 越界" in i[2] for i in bad4["issues"]), "RPE 11 → 报 ✘")
    bad5 = parse_record(row({"date": "", "type": "跑步", "minutes": 60, "dist": 10,
                             "avghr": 150, "maxhr": 180, "rpe": 5}), cols, 8)
    ok(any("日期缺失" in i[2] for i in bad5["issues"]), "日期空 → 报 ✘")
    dup = [R(date(2026, 11, 9), row=4), R(date(2026, 11, 9), row=5)]
    mark_duplicates(dup)
    ok(any("日期重复" in i[2] for i in dup[1]["issues"]), "同一天两条 → 第二条报 ⚠ 日期重复")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：负荷公式、区间边界、区间时长、按周汇总、配速换算与偏差、"
          "配速波动、连续负荷、睡眠和静息心率预警、坏数据拦截都对。")
    return 0


SAMPLE_PARAMS = (185, 55)
SAMPLE_ROWS = [
    # (日期, 类型, 时长, 距离, 平均心率, 最大心率, 配速, 卡路里, RPE, 静息心率, 睡眠)
    ("2026-11-09", "跑步", 50, 10.0, 150, 172, "5:00", 620, 6, 54, 7.5),
    ("2026-11-10", "力量", 45, 0, 115, 140, "", 300, 5, 55, 7.0),
    ("2026-11-12", "跑步", 60, 12.0, 160, 178, "5:00", 780, 7, 56, 6.5),
    ("2026-11-13", "骑行", 90, 35.0, 135, 165, "2:34", 900, 5, 57, 7.0),
    ("2026-11-15", "游泳", 40, 1.5, 130, 155, "26:40", 400, 4, 55, 8.0),
    ("2026-11-16", "跑步", 35, 6.0, 145, 170, "5:50", 400, 4, 54, 8.5),
    ("2026-11-18", "跑步", 55, 11.0, 158, 175, "5:00", 700, 7, 55, 6.0),
    ("2026-11-19", "跑步", 45, 9.0, 162, 180, "5:00", 600, 8, 58, 5.5),
    ("2026-11-21", "骑行", 120, 45.0, 140, 168, "2:40", 1100, 6, 57, 5.8),
    ("2026-11-22", "力量", 50, 0, 120, 145, "", 320, 6, 56, 6.2),
    ("2026-11-24", "跑步", 70, 14.0, 165, 182, "5:00", 950, 9, 60, 5.0),
    ("2026-11-25", "游泳", 45, 1.8, 132, 158, "25:00", 450, 4, 58, 7.5),
    ("2026-11-27", "跑步", 30, 6.0, 150, 172, "5:00", 360, 5, 56, 8.0),
    ("2026-11-28", "其他", 30, 0, 105, 125, "", 160, 2, 54, 8.5),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out).expanduser() if a.out else Path.cwd()
    if out_dir.suffix.lower() == ".xlsx":
        out_dir = out_dir.parent
    rec_out = hk.new_path(out_dir / "训练记录.xlsx")
    par_out = hk.new_path(out_dir / "个人参数.xlsx")

    head_fill = PatternFill("solid", fgColor="DCE6F1")

    wb = Workbook()
    ws = wb.active
    ws.title = "训练记录"
    ws["A1"] = "训练记录（示例，3 周、隔天练，参数都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["日期", "运动类型", "时长分钟", "距离公里", "平均心率", "最大心率",
            "平均配速", "卡路里", "主观疲劳RPE", "静息心率", "睡眠时长小时"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE_ROWS, 4):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 1:
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([12, 10, 10, 10, 10, 10, 10, 9, 13, 10, 13], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "示例里故意放的情况"
    ws2["A1"].font = Font(bold=True, size=12)
    for i, t in enumerate([
        "3 周 14 次训练，隔天练：周一到周三不排满，避免演示数据一上手就全是连续高负荷。",
        "睡眠不足 3 条：11-19（5.5 小时）、11-21（5.8）、11-24（5.0）。",
        "静息心率偏高 1 条：11-24 静息 60，比基准 55 高 5。",
        "配速波动：11-16 和 11-27 都是 6 公里，5:50 对 5:00，快慢差 50 秒。",
        "心率区间：跑步多在 Z3–Z4，力量和游泳在 Z1–Z3，占比如实反映训练结构。",
        "所有数字都是编的，只用来演示；真实训练按手表或 APP 导出的数据填。",
    ], 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 92
    wb.save(str(rec_out))

    wb = Workbook()
    ws = wb.active
    ws.title = "个人参数"
    ws["A1"] = "个人参数（按自己的手表或体检数据改）"
    ws["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["最大心率", "静息心率基准"], 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    ws.cell(4, 1, SAMPLE_PARAMS[0])
    ws.cell(4, 2, SAMPLE_PARAMS[1])
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 16

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这两个数怎么填"
    ws2["A1"].font = Font(bold=True, size=12)
    for i, t in enumerate([
        "最大心率：实测峰值最准（跑坡冲刺、间歇最后一段），没有就用 220 − 年龄粗估。",
        "静息心率基准：连续几天早上醒来躺着测，取平均；感冒、熬夜那几天别算进去。",
        "两个数只影响心率区间和训练负荷的相对值，填个大致准的就能看趋势。",
    ], 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 86
    wb.save(str(par_out))

    print(f"已存：{rec_out}（训练记录 {len(SAMPLE_ROWS)} 条）")
    print(f"已存：{par_out}（最大心率 {SAMPLE_PARAMS[0]}，静息心率基准 {SAMPLE_PARAMS[1]}）")
    print("\n接着跑：")
    print(f"  sport.py report \"{rec_out.name}\" \"{par_out.name}\"")
    print("  sport.py check（内置例子自检）")
    print("  sport.py check 训练记录.xlsx（体检并出体检表）")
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
    print("只用 openpyxl 和标准库，不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="sport.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("report", help="出周报、负荷明细、预警清单三份 Excel")
    c.add_argument("records", help="训练记录表（xlsx/csv），工作表「训练记录」")
    c.add_argument("params", help="个人参数表（xlsx/csv），工作表「个人参数」")
    c.add_argument("--rec-sheet", help="训练记录在 Excel 的第几张表")
    c.add_argument("--param-sheet", help="个人参数在 Excel 的第几张表")
    c.add_argument("--load-alert", default=str(LOAD_ALERT),
                   help=f"连续 3 天单日负荷超过多少算高负荷（默认 {LOAD_ALERT:g}）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件=内置例子自检；带文件=体检并出体检表")
    c.add_argument("file", nargs="?", help="要体检的 xlsx/csv（训练记录表）")
    c.add_argument("--out-dir", help="体检表输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造示例：训练记录 14 条 + 个人参数")
    c.add_argument("--out", help="存到哪个目录（默认当前目录）")
    return hk.run(p, {"report": cmd_report, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
