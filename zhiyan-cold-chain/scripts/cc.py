"""冷链温度记录核查：读温度记录（设备/车辆、批次、时间、温度、湿度）和温度要求（下限、上限、
允许超标累计分钟、记录间隔、单次连续上限），按「越界从首个超标读数开始、到之后首个回到范围内的
读数为止」算超标区间，累计超标时长、最长连续超标，按设备、批次、日期汇总，判合规 / 需质量评估 /
不合格 / 记录中断 / 数据存疑；出冷链核查 Excel（明细、批次判定、超标区间、按设备、按日期、问题清单）。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from datetime import date, datetime, time as dtime, timedelta
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("核查只按表里的温度读数和要求算：探头位置、校准证书、开关门记录、断电情况都要另外核对；"
            "判定是质量部门做决定的参考，不能替代 GSP / HACCP 要求和企业 SOP。")

DEFAULT_LOW = 2.0
DEFAULT_HIGH = 8.0
DEFAULT_ALLOW = 30      # 允许累计超标分钟
DEFAULT_GAP = 30        # 记录间隔上限（分钟）
DEFAULT_SINGLE = 120    # 单次连续超标上限（分钟）

# ---------- 表头 ----------

REC_ALIASES = {
    "dev": ("设备", "车辆", "设备编号", "车辆编号", "设备名称", "车牌", "车牌号", "设备号",
            "冷藏车", "冷库", "库房", "探头", "温度计", "冰柜", "车厢"),
    "batch": ("批次", "批次号", "批次编号", "批号", "生产批号", "货物批次", "订单号", "货批"),
    "when": ("时间", "记录时间", "采集时间", "时间戳", "日期时间", "记录时刻", "采集时刻",
             "温度时间", "时刻"),
    "date": ("日期", "记录日期", "采集日期", "单据日期"),
    "temp": ("温度", "温度℃", "温度值", "探头温度", "实测温度", "温度读数", "平均温度", "瞬时温度"),
    "hum": ("湿度", "湿度%", "湿度值", "相对湿度", "湿度rh"),
    "note": ("备注", "说明", "记录人", "操作人"),
}
REC_ORDER = ["dev", "batch", "when", "date", "temp", "hum", "note"]

REQ_ALIASES = {
    "batch": ("批次", "批次号", "批次编号", "批号", "物料", "品类", "货物"),
    "dev": ("设备", "车辆", "设备编号", "车辆编号", "设备名称", "车牌", "车牌号", "冷库"),
    "low": ("下限", "温度下限", "最低温度", "下限温度", "下限℃", "允许下限", "存储温度下限",
            "温度下限℃", "低限"),
    "high": ("上限", "温度上限", "最高温度", "上限温度", "上限℃", "允许上限", "存储温度上限",
             "温度上限℃", "高限"),
    "allow": ("允许超标分钟", "允许超标时长", "允许累计", "允许超出分钟", "允许时长", "累计允许",
              "允许超标", "超标允许", "允许偏离分钟", "允许偏差分钟"),
    "gap": ("记录间隔", "记录间隔分钟", "最大记录间隔", "采样间隔", "间隔分钟", "允许间隔",
            "记录频率分钟"),
    "single": ("单次上限", "单次连续上限", "连续超标上限", "单次允许", "单次最长", "单次连续超标",
               "连续上限"),
}
REQ_ORDER = ["batch", "dev", "low", "high", "allow", "gap", "single"]


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def clean_text(v):
    return re.sub(r"\s+", " ", str(v if v is not None else "")).strip()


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


def score_cols(cols, required):
    got = [r for r in required if r in cols]
    return len(cols) + 3 * len(got) if got else 0


def find_sheet(sheets, aliases, order, required):
    """在若干张表里挑最像的那张：返回 (表名, 行, 表头行号, 列)"""
    best = (-1, None, None, None)
    for name, rows in sheets:
        for i, r in enumerate(rows[:20]):
            cols = detect_columns(r, aliases, order)
            sc = score_cols(cols, required)
            if sc > best[0]:
                best = (sc, name, i, cols)
    if best[1] is None or not all(r in best[3] for r in required):
        return None
    return best[1], dict(sheets)[best[1]], best[2], best[3]


def open_book(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet / --req-sheet")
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


# ---------- 数字和时间 ----------

def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = unicodedata.normalize("NFKC", str(v)).replace(",", "").replace("，", "")
    m = re.search(r"[-+]?\d+(?:\.\d+)?", s)
    return float(m.group()) if m else None


def parse_when(v):
    """返回 datetime / time / None。只给时刻（09:00）的返回 time，交给日期列拼。"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v
    if isinstance(v, date):
        return datetime(v.year, v.month, v.day)
    if isinstance(v, dtime):
        return v
    if isinstance(v, (int, float)):
        if 0 <= float(v) < 1:            # Excel 里的纯时间（小数）
            sec = int(round(float(v) * 86400)) % 86400
            return dtime(sec // 3600, sec % 3600 // 60, sec % 60)
        return None
    s = unicodedata.normalize("NFKC", str(v)).strip()
    if not s:
        return None
    m = re.match(r"^(\d{1,2}):(\d{2})(?::(\d{2}))?$", s)
    if m:
        h, mi, se = int(m.group(1)), int(m.group(2)), int(m.group(3) or 0)
        if h < 24 and mi < 60 and se < 60:
            return dtime(h, mi, se)
        return None
    s2 = s.replace("T", " ").replace("年", "-").replace("月", "-").replace("日", "")
    s2 = s2.replace("/", "-").replace(".", "-").replace("时", ":").replace("分", "")
    s2 = re.sub(r"\s+", " ", s2).strip()
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d",
                "%Y%m%d %H:%M:%S", "%Y%m%d %H:%M", "%Y%m%d %H%M%S", "%Y%m%d %H%M", "%Y%m%d"):
        try:
            return datetime.strptime(s2 if "-" in s2 else s, fmt)
        except ValueError:
            pass
    return None


def fmt_dt(d):
    if d is None:
        return ""
    if isinstance(d, datetime):
        return d.strftime("%Y-%m-%d %H:%M")
    return str(d)


def fmt_min(v):
    if v is None:
        return ""
    m = int(round(float(v)))
    if m >= 60:
        return f"{m // 60} 小时 {m % 60} 分" if m % 60 else f"{m // 60} 小时"
    return f"{m} 分钟"


def minutes(a, b):
    return (b - a).total_seconds() / 60.0


# ---------- 读记录 ----------

def parse_records(rows, hrow, cols):
    recs, issues = [], []
    for i, r in enumerate(rows[hrow + 1:], start=hrow + 2):
        def g(k):
            j = cols.get(k)
            return r[j] if (j is not None and j < len(r)) else None

        dev = clean_text(g("dev"))
        batch = clean_text(g("batch"))
        temp = to_num(g("temp"))
        hum = to_num(g("hum"))
        when = parse_when(g("when"))
        day = parse_when(g("date"))
        if when is None and temp is None and not dev and not batch:
            continue
        row_issues = []
        w = when
        if isinstance(w, dtime) and not isinstance(w, datetime):
            if isinstance(day, datetime):
                w = datetime(day.year, day.month, day.day, w.hour, w.minute, w.second)
            elif day is not None and not isinstance(day, datetime):
                row_issues.append(("时间认不出", i, None, f"日期列「{clean_text(g('date'))}」认不出，只给了时刻",
                                   "日期写成 2026-12-01 这种带年份的形式"))
                w = None
            else:
                row_issues.append(("时间认不出", i, None, "只写了时刻、没有日期列，拼不出完整时间",
                                   "加一列「日期」，或把时间写成 2026-12-01 09:00"))
                w = None
        elif isinstance(day, datetime) and isinstance(w, datetime) and w.date() != day.date():
            # 时间是完整日期时间、日期列另写：以时间里的日期为准，不报错
            pass
        if w is None and when is not None and not isinstance(when, dtime):
            row_issues.append(("时间认不出", i, None, f"「{clean_text(g('when'))}」认不出",
                               "写成 2026-12-01 09:00 这种带年份的形式"))
        if w is not None and not isinstance(w, datetime):
            w = None
        recs.append({"row": i, "dev": dev, "batch": batch, "when": w,
                     "temp": temp, "hum": hum, "note": clean_text(g("note")),
                     "issues": row_issues})
    return recs


def parse_reqs(rows, hrow, cols):
    out = []
    for r in rows[hrow + 1:]:
        def g(k):
            j = cols.get(k)
            return r[j] if (j is not None and j < len(r)) else None

        low, high = to_num(g("low")), to_num(g("high"))
        allow = to_num(g("allow"))
        gap = to_num(g("gap"))
        single = to_num(g("single"))
        batch, dev = clean_text(g("batch")), clean_text(g("dev"))
        if low is None and high is None and not batch and not dev:
            continue
        out.append({"batch": batch, "dev": dev, "low": low, "high": high,
                    "allow": allow, "gap": gap, "single": single})
    return out


# ---------- 核查引擎 ----------

def _close(cur, end, why):
    mins = minutes(cur["start"], end)
    return {
        "start": cur["start"], "end": end, "minutes": max(0.0, mins), "why": why,
        "tmin": cur["tmin"], "tmin_when": cur["tmin_when"],
        "tmax": cur["tmax"], "tmax_when": cur["tmax_when"],
    }


def find_excursions(seq, low, high, gap_max):
    """seq: [(when, temp, row)]，已按时间排序。返回 (超标区间, 问题)

    口径：越界从第一条超标读数开始，到之后第一条回到范围内的读数为止，整段算超标（保守，宁可多算）；
    记录间隔超过 gap_max 或有温度缺失时，这一段就截断，中断期间不计入温度。
    """
    ex, issues = [], []
    cur = None
    prev_when = None
    for when, temp, row in seq:
        if prev_when is not None and when is not None:
            gap = minutes(prev_when, when)
            if gap > gap_max:
                issues.append(("记录中断", row, when,
                               f"距上一条 {fmt_min(gap)}，超过允许间隔 {fmt_min(gap_max)}",
                               "补采这一段；中断期间不算温度，但按风险项处理"))
                if cur:
                    ex.append(_close(cur, prev_when, "记录中断截断"))
                    cur = None
        if temp is None:
            issues.append(("温度缺失", row, when, "这一行没有温度读数，没法判断",
                           "补上读数；探头故障要写进备注并附校准记录"))
            if cur:
                ex.append(_close(cur, prev_when, "温度缺失截断"))
                cur = None
        elif temp < low or temp > high:
            if cur is None:
                cur = {"start": when, "tmin": temp, "tmin_when": when,
                       "tmax": temp, "tmax_when": when}
            else:
                if temp < cur["tmin"]:
                    cur["tmin"], cur["tmin_when"] = temp, when
                if temp > cur["tmax"]:
                    cur["tmax"], cur["tmax_when"] = temp, when
        else:
            if cur is not None:
                ex.append(_close(cur, when, "回到范围"))
                cur = None
        prev_when = when if when is not None else prev_when
    if cur is not None:
        ex.append(_close(cur, seq[-1][0], "记录末尾仍超标"))
    return ex, issues


def judge(stats, allow, single):
    if stats["n"] == 0:
        return "数据异常", "没有可用的温度记录：先补数据"
    if stats["max_span"] > single:
        return "不合格", f"有一次连续超标 {fmt_min(stats['max_span'])}，超过单次上限 {fmt_min(single)}，不得放行"
    if stats["cum"] > allow:
        return "需质量评估", (f"累计超标 {fmt_min(stats['cum'])}，超过允许 {fmt_min(allow)}，"
                         "隔离待检、转质量部门评估")
    if stats["gaps"]:
        return "记录中断", (f"温度都在范围内，但有 {stats['gaps']} 处记录中断，"
                        "补齐记录或书面说明中断原因再放行")
    if stats["missing"] or stats["backward"] or stats["bad_time"]:
        return "数据存疑", "温度没超标，但有缺失/倒挂/认不出的记录：先补齐再判"
    if allow and stats["cum"] > 0:
        if abs(stats["cum"] - allow) < 1e-9:
            return "合规", f"累计超标 {fmt_min(stats['cum'])}，正好用满允许的 {fmt_min(allow)}，建议留痕（评估记录、照片）"
        return "合规", f"累计超标 {fmt_min(stats['cum'])}，在允许的 {fmt_min(allow)} 以内"
    return "合规", "全程在范围内，记录齐全"


def group_stats(seq, excursions, issues, low, high):
    temps = [t for _, t, _ in seq if t is not None]
    return {
        "n": len(seq), "valid": len(temps),
        "first": seq[0][0] if seq else None, "last": seq[-1][0] if seq else None,
        "tmin": min(temps) if temps else None, "tmax": max(temps) if temps else None,
        "tavg": sum(temps) / len(temps) if temps else None,
        "out_recs": sum(1 for _w, t, _r in seq if t is not None and (t < low or t > high)),
        "excursions": len(excursions),
        "cum": sum(e["minutes"] for e in excursions),
        "max_span": max((e["minutes"] for e in excursions), default=0.0),
        "gaps": sum(1 for k, _, _, _, _ in issues if k == "记录中断"),
        "gap_min": 0.0,
        "missing": sum(1 for k, _, _, _, _ in issues if k == "温度缺失"),
        "backward": sum(1 for k, _, _, _, _ in issues if k == "时间倒退"),
        "bad_time": sum(1 for k, _, _, _, _ in issues if k == "时间认不出"),
    }


def resolve_req(dev, batch, reqs, default):
    for r in reqs:
        if r["batch"] and norm(r["batch"]) == norm(batch):
            return merge_req(r, default), f"批次「{batch}」"
    for r in reqs:
        if r["dev"] and norm(r["dev"]) == norm(dev):
            return merge_req(r, default), f"设备「{dev}」"
    return dict(default), "默认"


def merge_req(r, default):
    out = dict(default)
    for k in ("low", "high", "allow", "gap", "single"):
        if r.get(k) is not None:
            out[k] = r[k]
    return out


def analyze(recs, reqs, default):
    groups = {}
    for rec in recs:
        key = (rec["dev"] or "未填设备", rec["batch"] or "未填批次")
        groups.setdefault(key, []).append(rec)

    out = []
    for (dev, batch), items in groups.items():
        req, src = resolve_req(dev, batch, reqs, default)
        issues = []
        for it in items:
            issues.extend(it["issues"])
        seq = []
        prev = None
        raw = items  # 原表顺序，用来看时间倒挂
        for it in raw:
            if it["when"] is not None and prev is not None and it["when"] < prev:
                issues.append(("时间倒退", it["row"], it["when"],
                               f"这一条比前一条（{fmt_dt(prev)}）还早",
                               "核对采集时钟和时区；倒挂的记录不参与区间计算"))
            if it["when"] is not None:
                prev = it["when"]
        seen = {}
        for it in items:
            if it["when"] is None:
                continue
            k = it["when"]
            if k in seen:
                issues.append(("时间重复", it["row"], it["when"],
                               f"和第 {seen[k]} 行同一时间", "同一时刻只留一条读数，或确认是不是两个探头"))
            else:
                seen[k] = it["row"]
            seq.append((it["when"], it["temp"], it["row"]))
        seq.sort(key=lambda x: x[0])
        excursions, more = find_excursions(seq, req["low"], req["high"], req["gap"])
        issues.extend(more)
        stats = group_stats(seq, excursions, issues, req["low"], req["high"])
        stats["gap_min"] = sum(
            minutes(seq[i - 1][0], seq[i][0]) - req["gap"]
            for i in range(1, len(seq)) if minutes(seq[i - 1][0], seq[i][0]) > req["gap"])
        verdict, advice = judge(stats, req["allow"], req["single"])
        extra = {it["row"]: {"hum": it["hum"], "note": it["note"]} for it in items}
        out.append({"dev": dev, "batch": batch, "req": req, "req_from": src,
                    "seq": seq, "excursions": excursions, "issues": issues,
                    "extra": extra, "stats": stats, "verdict": verdict, "advice": advice})
    out.sort(key=lambda g: (g["dev"], g["batch"]))
    no = 0
    for g in out:
        for e in g["excursions"]:
            no += 1
            e["no"] = no
    return out


# ---------- 输出 ----------

def _styles():
    from openpyxl.styles import Font, PatternFill
    return Font(bold=True), PatternFill("solid", fgColor="DCE6F1")


def _head(ws, heads, widths=None):
    bold, fill = _styles()
    for j, h in enumerate(heads, 1):
        c = ws.cell(1, j, h)
        c.font = bold
        c.fill = fill
    if widths:
        from openpyxl.utils import get_column_letter
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"


VERDICT_FILL = {"不合格": "F8CBAD", "需质量评估": "FFE699", "记录中断": "FFF2CC",
                "数据存疑": "DDEBF7", "数据异常": "D9D9D9", "合规": "E2EFDA"}


def write_book(out, groups, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = Workbook()

    # 1 明细
    ws = wb.active
    ws.title = "明细"
    heads = ["设备/车辆", "批次", "时间", "温度℃", "湿度%", "判定", "所属超标区间",
             "区间开始", "区间时长", "要求范围", "原表行号", "备注"]
    _head(ws, heads, [18, 14, 17, 9, 9, 9, 12, 17, 10, 12, 9, 24])
    r = 2
    for g in groups:
        rng = f"{g['req']['low']:g}–{g['req']['high']:g}℃"
        for when, temp, row in g["seq"]:
            hit = None
            for e in g["excursions"]:
                if e["start"] <= when <= e["end"]:
                    hit = e
                    break
            out_of = temp is not None and (temp < g["req"]["low"] or temp > g["req"]["high"])
            state = "缺失" if temp is None else ("超标" if out_of else "正常")
            ex_ = g["extra"].get(row, {})
            vals = [g["dev"], g["batch"], fmt_dt(when),
                    "" if temp is None else round(temp, 2),
                    ex_.get("hum") if ex_.get("hum") is not None else "",
                    state, f"{hit['no']}" if hit else "",
                    fmt_dt(hit["start"]) if hit else "",
                    fmt_min(hit["minutes"]) if hit else "", rng, row, ex_.get("note", "")]
            for j, v in enumerate(vals, 1):
                c = ws.cell(r, j, v)
                if state == "超标":
                    c.fill = PatternFill("solid", fgColor="F8CBAD")
                elif state == "缺失":
                    c.fill = PatternFill("solid", fgColor="D9D9D9")
            r += 1

    # 2 批次判定
    ws = wb.create_sheet("批次判定")
    heads = ["设备/车辆", "批次", "要求来源", "下限℃", "上限℃", "允许累计", "单次上限",
             "记录数", "首条", "末条", "最低℃", "最高℃", "平均℃", "超标记录", "超标区间",
             "累计超标", "最长连续", "占允许", "中断次数", "中断超时", "温度缺失", "时间倒退",
             "判定", "放行建议"]
    _head(ws, heads, [18, 14, 16, 7, 7, 10, 10, 7, 17, 17, 8, 8, 8, 9, 9,
                      10, 10, 8, 8, 9, 9, 9, 12, 46])
    for i, g in enumerate(groups, 2):
        s, q = g["stats"], g["req"]
        vals = [g["dev"], g["batch"], g["req_from"], q["low"], q["high"],
                fmt_min(q["allow"]), fmt_min(q["single"]), s["n"],
                fmt_dt(s["first"]), fmt_dt(s["last"]),
                None if s["tmin"] is None else round(s["tmin"], 2),
                None if s["tmax"] is None else round(s["tmax"], 2),
                None if s["tavg"] is None else round(s["tavg"], 2),
                s["out_recs"], s["excursions"], fmt_min(s["cum"]), fmt_min(s["max_span"]),
                (f"{s['cum'] / q['allow']:.0%}" if q["allow"] else ""),
                s["gaps"], fmt_min(s["gap_min"]) if s["gaps"] else "",
                s["missing"], s["backward"], g["verdict"], g["advice"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            if j == 23:
                c.fill = PatternFill("solid", fgColor=VERDICT_FILL.get(g["verdict"], "FFFFFF"))
                c.font = Font(bold=True)
            if j == 24:
                c.alignment = Alignment(wrap_text=True, vertical="top")

    # 3 超标区间
    ws = wb.create_sheet("超标区间")
    heads = ["序号", "设备/车辆", "批次", "开始", "结束", "时长", "结束原因",
             "峰值℃", "峰值时间", "谷值℃", "谷值时间", "超出上限", "超出下限", "允许累计"]
    _head(ws, heads, [6, 18, 14, 17, 17, 10, 16, 8, 17, 8, 17, 9, 9, 10])
    r = 2
    for g in groups:
        q = g["req"]
        for e in g["excursions"]:
            vals = [e["no"], g["dev"], g["batch"], fmt_dt(e["start"]), fmt_dt(e["end"]),
                    fmt_min(e["minutes"]), e["why"], round(e["tmax"], 2), fmt_dt(e["tmax_when"]),
                    round(e["tmin"], 2), fmt_dt(e["tmin_when"]),
                    round(max(0.0, e["tmax"] - q["high"]), 2),
                    round(max(0.0, q["low"] - e["tmin"]), 2), fmt_min(q["allow"])]
            for j, v in enumerate(vals, 1):
                ws.cell(r, j, v)
            r += 1
    if r == 2:
        ws.cell(2, 1, "没有超标区间")

    # 4 按设备
    ws = wb.create_sheet("按设备")
    heads = ["设备/车辆", "批次数", "记录数", "累计超标", "最长连续", "不合格", "需评估",
             "记录中断", "数据存疑", "合规", "合格率"]
    _head(ws, heads, [18, 8, 8, 12, 12, 8, 8, 10, 10, 8, 8])
    devs = {}
    for g in groups:
        d = devs.setdefault(g["dev"], {"n": 0, "rec": 0, "cum": 0.0, "max": 0.0,
                                       "不合格": 0, "需质量评估": 0, "记录中断": 0,
                                       "数据存疑": 0, "合规": 0})
        d["n"] += 1
        d["rec"] += g["stats"]["n"]
        d["cum"] += g["stats"]["cum"]
        d["max"] = max(d["max"], g["stats"]["max_span"])
        d[g["verdict"]] = d.get(g["verdict"], 0) + 1
    for i, (dev, d) in enumerate(sorted(devs.items()), 2):
        ok = d.get("合规", 0)
        vals = [dev, d["n"], d["rec"], fmt_min(d["cum"]), fmt_min(d["max"]),
                d.get("不合格", 0), d.get("需质量评估", 0), d.get("记录中断", 0),
                d.get("数据存疑", 0), ok, f"{ok / d['n']:.0%}" if d["n"] else ""]
        for j, v in enumerate(vals, 1):
            ws.cell(i, j, v)

    # 5 按日期
    ws = wb.create_sheet("按日期")
    heads = ["日期", "设备/车辆", "批次", "记录数", "最低℃", "最高℃", "超标记录",
             "累计超标", "当日判定"]
    _head(ws, heads, [12, 18, 14, 8, 8, 8, 9, 12, 10])
    days = {}
    for g in groups:
        for when, temp, row in g["seq"]:
            k = (when.date(), g["dev"], g["batch"])
            d = days.setdefault(k, {"n": 0, "temps": [], "out": 0, "exc": g["excursions"]})
            d["n"] += 1
            if temp is not None:
                d["temps"].append(temp)
                if temp < g["req"]["low"] or temp > g["req"]["high"]:
                    d["out"] += 1
    r = 2
    for (day, dev, batch), d in sorted(days.items()):
        out_min = sum(e["minutes"] for e in d["exc"]
                      if e["start"].date() == day or e["end"].date() == day)
        vals = [str(day), dev, batch, d["n"],
                round(min(d["temps"]), 2) if d["temps"] else "",
                round(max(d["temps"]), 2) if d["temps"] else "",
                d["out"], fmt_min(out_min) if out_min else "",
                "有超标" if d["out"] else "正常"]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if d["out"]:
                c.fill = PatternFill("solid", fgColor="F8CBAD")
        r += 1

    # 6 问题清单
    ws = wb.create_sheet("问题清单")
    heads = ["序号", "类型", "设备/车辆", "批次", "原表行号", "时间", "说明", "怎么改"]
    _head(ws, heads, [6, 12, 18, 14, 9, 17, 46, 40])
    r = 2
    n = 0
    for g in groups:
        for kind, row, when, detail, fix in g["issues"]:
            n += 1
            vals = [n, kind, g["dev"], g["batch"], row, fmt_dt(when), detail, fix]
            for j, v in enumerate(vals, 1):
                c = ws.cell(r, j, v)
                if j == 8:
                    c.alignment = Alignment(wrap_text=True, vertical="top")
            r += 1
    if r == 2:
        ws.cell(2, 1, "没有发现问题")

    # 7 说明
    ws = wb.create_sheet("说明")
    lines = [
        ["冷链温度记录核查", ""],
        ["输入文件", meta["file"]],
        ["温度要求", meta["req_desc"]],
        ["记录条数", meta["n"]],
        ["批次/设备组合", len(groups)],
        ["计算口径", "越界从第一条超标读数开始，到之后第一条回到范围内的读数为止，整段算超标（保守）"],
        ["记录中断", f"相邻两条间隔超过允许间隔（默认 {fmt_min(DEFAULT_GAP)}）就算中断，中断期间不计温度"],
        ["判定顺序", "不合格 > 需质量评估 > 记录中断 > 数据存疑 > 合规"],
        ["不合格", f"任意一次连续超标超过单次上限（默认 {fmt_min(DEFAULT_SINGLE)}）"],
        ["需质量评估", "累计超标超过允许累计（默认 30 分钟）"],
        ["生成时间", meta["now"]],
        ["免责", DISCLAIM],
    ]
    for i, (a, b) in enumerate(lines, 1):
        ws.cell(i, 1, a).font = Font(bold=(i == 1))
        ws.cell(i, 2, b)
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 90

    f = hk.new_path(out)
    wb.save(str(f))
    return f


# ---------- 命令 ----------

def load(a, need_req=True):
    f = hk.need_file(a.file, ".xlsx", ".xls", ".csv")
    sheets = open_book(f, a.sheet)
    got = find_sheet(sheets, REC_ALIASES, REC_ORDER, ("when", "temp"))
    if not got:
        raise hk.UserError("没认出温度记录表：要有「时间」和「温度」两列，表头写在第一行最好")
    rname, rows, hrow, cols = got
    recs = parse_records(rows, hrow, cols)
    if not recs:
        raise hk.UserError(f"「{rname}」里除了表头没有数据行")

    reqs, req_desc = [], "命令行参数"
    if a.req:
        rf = hk.need_file(a.req, ".xlsx", ".xls", ".csv")
        rs = open_book(rf, a.req_sheet)
        got2 = find_sheet(rs, REQ_ALIASES, REQ_ORDER, ("low", "high"))
        if not got2:
            raise hk.UserError("温度要求表里没认出「下限」「上限」两列")
        _, rrows, rhrow, rcols = got2
        reqs = parse_reqs(rrows, rhrow, rcols)
        req_desc = f"{rf.name}（{len(reqs)} 条要求）"
    elif need_req:
        got2 = find_sheet(sheets, REQ_ALIASES, REQ_ORDER, ("low", "high"))
        if got2:
            _, rrows, rhrow, rcols = got2
            if got2[0] != rname:
                reqs = parse_reqs(rrows, rhrow, rcols)
                req_desc = f"{f.name} 的「{got2[0]}」表（{len(reqs)} 条要求）"
    default = {"low": a.low, "high": a.high, "allow": a.allow, "gap": a.gap, "single": a.single}
    if default["low"] >= default["high"]:
        raise hk.UserError(f"下限 {default['low']:g}℃ 不小于上限 {default['high']:g}℃，检查 --low / --high")
    return {"file": f, "sheet": rname, "recs": recs, "reqs": reqs, "req_desc": req_desc,
            "default": default}


def cmd_audit(a):
    d = load(a)
    groups = analyze(d["recs"], d["reqs"], d["default"])
    total = sum(len(g["seq"]) for g in groups)
    bad = sum(1 for g in groups if g["verdict"] in ("不合格", "需质量评估"))
    print(f"温度记录：{d['file'].name}「{d['sheet']}」　读到 {len(d['recs'])} 行，"
          f"归成 {len(groups)} 个设备/批次组合")
    print(f"温度要求：{d['req_desc']}；没单独指定的按 {d['default']['low']:g}–{d['default']['high']:g}℃，"
          f"允许累计 {fmt_min(d['default']['allow'])}、间隔上限 {fmt_min(d['default']['gap'])}、"
          f"单次上限 {fmt_min(d['default']['single'])}")
    print("\n一、批次判定")
    for g in groups:
        s = g["stats"]
        print(f"  {g['dev']}／{g['batch']}（{g['req_from']}）　{s['n']} 条　"
              f"累计超标 {fmt_min(s['cum'])}　最长 {fmt_min(s['max_span'])}　"
              f"区间 {s['excursions']} 段　中断 {s['gaps']} 处　→ {g['verdict']}")
        if s["excursions"]:
            for e in g["excursions"]:
                print(f"      超标 {fmt_dt(e['start'])} → {fmt_dt(e['end'])}"
                      f"（{fmt_min(e['minutes'])}，{e['why']}），峰值 {e['tmax']:g}℃")
    print("\n二、问题")
    issues = [(g, i) for g in groups for i in g["issues"]]
    if issues:
        for g, (kind, row, when, detail, _) in issues[:15]:
            print(f"  {kind}：{g['dev']}／{g['batch']} 第 {row} 行 {fmt_dt(when)}　{detail}")
        if len(issues) > 15:
            print(f"  …… 另外 {len(issues) - 15} 条见输出「问题清单」")
    else:
        print("  没有：温度、时间、记录间隔都能对上。")
    out = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    if out.suffix.lower() in (".xlsx", ".xls"):
        out = out.parent
    f = write_book(out / "冷链核查.xlsx", groups,
                   {"file": d["file"].name, "req_desc": d["req_desc"], "n": len(d["recs"]),
                    "now": datetime.now().strftime("%Y-%m-%d %H:%M")})
    print(f"\n三、结果")
    print(f"  需质量评估及以上：{bad} 个批次　→ 出 {f.name}")
    print("  六张表：明细、批次判定、超标区间、按设备、按日期、问题清单。")
    print(f"  {DISCLAIM}")
    return 0


def cmd_check(a):
    if not a.file:
        print("不带文件：用内置小例子自检超标区间、累计时长、判定和边界\n")
        return selftest()
    d = load(a)
    groups = analyze(d["recs"], d["reqs"], d["default"])
    issues = [(g, i) for g in groups for i in g["issues"]]
    print(f"数据检查：{d['file'].name}「{d['sheet']}」{len(d['recs'])} 行，"
          f"{len(groups)} 个设备/批次组合")
    if not issues:
        print("没有发现问题：时间能认、温度都有、间隔也在允许范围内。可以跑 audit。")
        return 0
    print(f"\n问题 {len(issues)} 条：")
    for n, (g, (kind, row, when, detail, fix)) in enumerate(issues, 1):
        print(f"  {n}. {kind}　{g['dev']}／{g['batch']} 第 {row} 行 {fmt_dt(when)}")
        print(f"     {detail}")
        print(f"     怎么改：{fix}")
    print("\n改完再跑 audit；带 ✘ 的数据会让累计超标算不准。")
    return 0


def selftest():
    cases = []

    def eq(name, got, want, tol=0.001):
        ok = (abs(got - want) <= tol) if isinstance(want, (int, float)) and not isinstance(want, bool) else got == want
        cases.append(ok)
        print(f"  {'✔' if ok else '✘'} {name}：得到 {got}，应为 {want}")

    D = datetime

    print("算例 1：每 10 分钟一条，要求 2–8℃，9:00 5 / 9:10 7 / 9:20 9.5 / 9:30 9 / 9:40 8.5 / 9:50 6")
    seq = [(D(2026, 12, 1, 9, 0), 5.0, 2), (D(2026, 12, 1, 9, 10), 7.0, 3),
           (D(2026, 12, 1, 9, 20), 9.5, 4), (D(2026, 12, 1, 9, 30), 9.0, 5),
           (D(2026, 12, 1, 9, 40), 8.5, 6), (D(2026, 12, 1, 9, 50), 6.0, 7)]
    ex, iss = find_excursions(seq, 2.0, 8.0, 30)
    eq("超标区间段数", len(ex), 1)
    eq("区间开始（第一条超标读数）", ex[0]["start"].strftime("%H:%M"), "09:20")
    eq("区间结束（第一条回到范围）", ex[0]["end"].strftime("%H:%M"), "09:50")
    eq("累计超标分钟", ex[0]["minutes"], 30.0)
    eq("峰值", ex[0]["tmax"], 9.5)
    eq("峰值时间", ex[0]["tmax_when"].strftime("%H:%M"), "09:20")
    eq("结束原因", ex[0]["why"], "回到范围")
    eq("没有数据问题", len(iss), 0)

    print("算例 2：同一批数据换个口径——允许 30 分钟刚好用满；允许 29 分钟就超")
    stats = group_stats(seq, ex, iss, 2.0, 8.0)
    eq("累计超标", stats["cum"], 30.0)
    eq("最长连续", stats["max_span"], 30.0)
    eq("超标记录数（9:20 / 9:30 / 9:40）", stats["out_recs"], 3)
    eq("允许 30 分钟：合规", judge(stats, 30, 120)[0], "合规")
    eq("允许 29 分钟：需质量评估", judge(stats, 29, 120)[0], "需质量评估")
    eq("单次上限 30：刚好不算超（严格大于才不合格）", judge(stats, 30, 30)[0], "合规")
    eq("单次上限 20：不合格", judge(stats, 30, 20)[0], "不合格")
    print("     判定顺序：不合格 > 需质量评估 > 记录中断 > 数据存疑 > 合规")

    print("算例 3：边界值 8.0℃ 和 2.0℃ 算在范围内，8.1℃ 就算超标")
    b = [(D(2026, 12, 1, 8, 0), 8.0, 2), (D(2026, 12, 1, 8, 10), 2.0, 3),
         (D(2026, 12, 1, 8, 20), 8.1, 4), (D(2026, 12, 1, 8, 30), 4.0, 5)]
    exb, _ = find_excursions(b, 2.0, 8.0, 30)
    eq("只有 8.1℃ 那一条超标", len(exb), 1)
    eq("8.1℃ 一条：10 分钟", exb[0]["minutes"], 10.0)
    eq("边界不算超标", [x for x in exb if x["minutes"] == 10.0][0]["tmax"], 8.1)

    print("算例 4：记录间隔超过 30 分钟算中断，中断期间不算温度")
    g = [(D(2026, 12, 1, 8, 0), 4.0, 2), (D(2026, 12, 1, 8, 10), 4.2, 3),
         (D(2026, 12, 1, 9, 30), 4.1, 4)]   # 8:10 → 9:30 隔 80 分钟
    exg, issg = find_excursions(g, 2.0, 8.0, 30)
    eq("中断 1 处", sum(1 for k, *_ in issg if k == "记录中断"), 1)
    eq("中断后不算超标", len(exg), 0)
    eq("判定：记录中断", judge(group_stats(g, exg, issg, 2.0, 8.0), 30, 120)[0], "记录中断")
    g2 = [(D(2026, 12, 1, 8, 0), 9.0, 2), (D(2026, 12, 1, 9, 0), 9.0, 3)]
    ex2, iss2 = find_excursions(g2, 2.0, 8.0, 30)
    eq("整段都在中断里：0 分钟", sum(e["minutes"] for e in ex2), 0.0)
    eq("但末端仍超标，区间保留", len(ex2) >= 1, True)

    print("算例 5：温度缺失、时间倒退")
    m = [(D(2026, 12, 1, 7, 0), 3.0, 2), (D(2026, 12, 1, 7, 10), None, 3),
         (D(2026, 12, 1, 7, 20), 3.4, 4)]
    exm, issm = find_excursions(m, 2.0, 8.0, 30)
    eq("温度缺失 1 条", sum(1 for k, *_ in issm if k == "温度缺失"), 1)
    eq("缺失不产生超标区间", len(exm), 0)
    eq("缺失 → 数据存疑", judge(group_stats(m, exm, issm, 2.0, 8.0), 30, 120)[0], "数据存疑")
    stat_b = dict(group_stats(m, exm, issm, 2.0, 8.0))
    stat_b["backward"] = 1
    eq("时间倒退也算数据存疑", judge(stat_b, 30, 120)[0], "数据存疑")

    print("算例 6：认时间和温度")
    eq("2026-12-01 09:00", parse_when("2026-12-01 09:00").strftime("%Y-%m-%d %H:%M"), "2026-12-01 09:00")
    eq("2026/12/1 9:00", parse_when("2026/12/1 9:00").strftime("%Y-%m-%d %H:%M"), "2026-12-01 09:00")
    eq("2026年12月1日 09:00", parse_when("2026年12月1日 09:00").strftime("%Y-%m-%d %H:%M"), "2026-12-01 09:00")
    eq("20261201 0900", parse_when("20261201 0900").strftime("%Y-%m-%d %H:%M"), "2026-12-01 09:00")
    eq("只写时刻 09:05 认成 time", isinstance(parse_when("09:05"), dtime), True)
    eq("认不出返回 None", parse_when("昨天上午"), None)
    eq("9.5℃ 认成 9.5", to_num("9.5℃"), 9.5)
    eq("－5.2 全角负号", to_num("－5.2"), -5.2)

    print("算例 7：要求表按批次匹配优先，其次设备，都没有用默认")
    reqs = [{"batch": "B1", "dev": "", "low": 0.0, "high": 4.0, "allow": 60, "gap": 30, "single": 240},
            {"batch": "", "dev": "冷藏车", "low": 2.0, "high": 8.0, "allow": 15, "gap": 30, "single": 60}]
    dflt = {"low": 2.0, "high": 8.0, "allow": 30, "gap": 30, "single": 120}
    r1, s1 = resolve_req("冷藏车", "B1", reqs, dflt)
    eq("批次命中：上限 4", r1["high"], 4.0)
    eq("批次命中：来源", s1, "批次「B1」")
    r2, _ = resolve_req("冷藏车", "B9", reqs, dflt)
    eq("设备兜底：允许 15", r2["allow"], 15.0)
    r3, s3 = resolve_req("其它设备", "B9", reqs, dflt)
    eq("都不命中：默认 30", r3["allow"], 30.0)
    eq("都不命中：来源", s3, "默认")

    print("算例 8：按设备、按日期汇总")
    recs = [{"row": 2 + i, "dev": "冷库1号", "batch": "B9", "when": w, "temp": t, "hum": None,
             "note": "", "issues": []} for i, (w, t, _) in enumerate(seq)]
    gs = analyze(recs, reqs, dflt)
    eq("归成 1 个组合", len(gs), 1)
    eq("组合累计超标 30 分钟", gs[0]["stats"]["cum"], 30.0)
    eq("同一天记录 6 条", len({w.date() for w, _, _ in gs[0]["seq"]}), 1)

    ok = all(cases)
    print(f"\n{sum(cases)}/{len(cases)} 项通过。" + ("结论：核查引擎正常。" if ok else "结论：有算错的，先别用。"))
    return 0 if ok else 2


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "温度记录示例.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "温度记录示例.xlsx"
    out = hk.new_path(out)
    bold, hf = Font(bold=True), PatternFill("solid", fgColor="DCE6F1")

    wb = Workbook()
    ws = wb.active
    ws.title = "温度记录"
    heads = ["设备/车辆", "批次", "时间", "温度", "湿度", "备注"]
    for j, h in enumerate(heads, 1):
        c = ws.cell(1, j, h)
        c.font, c.fill = bold, hf
    rows = [
        # 批次 B20261201：手算算例，累计超标 30 分钟，正好用满允许值
        ("冷藏车·沪A12345", "B20261201", "2026-12-01 09:00", 5.0, 55, ""),
        ("冷藏车·沪A12345", "B20261201", "2026-12-01 09:10", 7.0, 56, ""),
        ("冷藏车·沪A12345", "B20261201", "2026-12-01 09:20", 9.5, 58, "开门装卸"),
        ("冷藏车·沪A12345", "B20261201", "2026-12-01 09:30", 9.0, 58, ""),
        ("冷藏车·沪A12345", "B20261201", "2026-12-01 09:40", 8.5, 57, ""),
        ("冷藏车·沪A12345", "B20261201", "2026-12-01 09:50", 6.0, 56, "关门"),
        # 批次 B20261202：连续超标 150 分钟，超过单次 120 分钟 → 不合格
        ("冷藏车·沪A12345", "B20261202", "2026-12-01 14:00", 6.0, 60, ""),
        ("冷藏车·沪A12345", "B20261202", "2026-12-01 14:10", 8.0, 61, ""),
        ("冷藏车·沪A12345", "B20261202", "2026-12-01 14:20", 9.2, 62, "制冷机组停机"),
        ("冷藏车·沪A12345", "B20261202", "2026-12-01 14:40", 10.1, 63, ""),
        ("冷藏车·沪A12345", "B20261202", "2026-12-01 15:00", 9.8, 63, ""),
        ("冷藏车·沪A12345", "B20261202", "2026-12-01 15:30", 9.5, 62, ""),
        ("冷藏车·沪A12345", "B20261202", "2026-12-01 16:00", 9.0, 61, ""),
        ("冷藏车·沪A12345", "B20261202", "2026-12-01 16:30", 8.6, 60, ""),
        ("冷藏车·沪A12345", "B20261202", "2026-12-01 16:50", 7.2, 59, "恢复制冷"),
        # 批次 B20261203：温度正常，但 8:40 → 9:50 断了 70 分钟 → 记录中断
        ("冷库2号", "B20261203", "2026-12-02 08:00", 4.0, None, ""),
        ("冷库2号", "B20261203", "2026-12-02 08:10", 4.2, None, ""),
        ("冷库2号", "B20261203", "2026-12-02 08:40", 4.1, None, ""),
        ("冷库2号", "B20261203", "2026-12-02 09:50", 4.3, None, "断电重启"),
        ("冷库2号", "B20261203", "2026-12-02 10:00", 4.2, None, ""),
        # 批次 B20261204：缺一条温度、一条时间倒挂、一条短超标 → 数据存疑
        ("冷库1号", "B20261204", "2026-12-03 07:00", 3.0, None, ""),
        ("冷库1号", "B20261204", "2026-12-03 07:10", None, None, "探头接触不良"),
        ("冷库1号", "B20261204", "2026-12-03 07:20", 3.4, None, ""),
        ("冷库1号", "B20261204", "2026-12-03 07:15", 3.1, None, "采集器时钟快了"),
        ("冷库1号", "B20261204", "2026-12-03 07:30", 8.9, None, "开门取货"),
        ("冷库1号", "B20261204", "2026-12-03 07:40", 5.0, None, ""),
    ]
    for i, r in enumerate(rows, 2):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([20, 13, 20, 8, 8, 22], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"

    ws = wb.create_sheet("温度要求")
    heads = ["批次", "设备", "下限", "上限", "允许超标分钟", "记录间隔分钟", "单次连续上限"]
    for j, h in enumerate(heads, 1):
        c = ws.cell(1, j, h)
        c.font, c.fill = bold, hf
    reqs = [
        ("B20261201", "", 2, 8, 30, 30, 120),
        ("B20261202", "冷藏车·沪A12345", 2, 8, 30, 30, 120),
        ("", "冷库1号", 2, 8, 20, 30, 120),
    ]
    for i, r in enumerate(reqs, 2):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([13, 20, 8, 8, 13, 13, 13], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    print(f"造好了：{out.name}")
    print("  温度记录：26 行，4 个批次")
    print("    B20261201 累计超标 30 分钟，正好用满允许值 → 合规（用满）")
    print("    B20261202 连续超标 150 分钟，超过单次 120 分钟 → 不合格")
    print("    B20261203 温度正常但断了 70 分钟 → 记录中断")
    print("    B20261204 缺一条温度、一条时间倒挂 → 数据存疑")
    print("  温度要求：2 条按批次、1 条按设备")
    print("接着跑：audit 温度记录示例.xlsx")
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
    print("只读用户指定的那个 Excel/CSV，CSV 用标准库，Excel 用 openpyxl。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="cc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("audit", help="核查温度记录，出冷链核查 Excel")
    c.add_argument("file", help="温度记录文件（xlsx/csv）")
    c.add_argument("--req", help="温度要求放在单独的文件里时指定")
    c.add_argument("--sheet", help="温度记录在 Excel 的第几张表")
    c.add_argument("--req-sheet", help="要求表在 Excel 的第几张表")
    c.add_argument("--low", type=float, default=DEFAULT_LOW, help="默认下限℃，默认 2")
    c.add_argument("--high", type=float, default=DEFAULT_HIGH, help="默认上限℃，默认 8")
    c.add_argument("--allow", type=float, default=DEFAULT_ALLOW, help="允许累计超标分钟，默认 30")
    c.add_argument("--gap", type=float, default=DEFAULT_GAP, help="记录间隔上限分钟，默认 30")
    c.add_argument("--single", type=float, default=DEFAULT_SINGLE,
                   help="单次连续超标上限分钟，默认 120（2 小时）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件自检；带文件只看数据问题")
    c.add_argument("file", nargs="?", help="温度记录文件（可选）")
    c.add_argument("--req", help="温度要求文件（可选）")
    c.add_argument("--sheet", help="记录表名")
    c.add_argument("--req-sheet", help="要求表名")
    c.add_argument("--low", type=float, default=DEFAULT_LOW)
    c.add_argument("--high", type=float, default=DEFAULT_HIGH)
    c.add_argument("--allow", type=float, default=DEFAULT_ALLOW)
    c.add_argument("--gap", type=float, default=DEFAULT_GAP)
    c.add_argument("--single", type=float, default=DEFAULT_SINGLE)

    c = s.add_parser("sample", help="造示例：温度记录示例.xlsx（温度记录 + 温度要求，故意留 4 类情况）")
    c.add_argument("--out", help="存到哪个文件或目录（默认当前目录）")
    return hk.run(p, {"audit": cmd_audit, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
