"""故障与事故台账：读故障记录（发生时间、设备或区域、现象、原因分类、处理人、响应时间、恢复时间、
损失金额或停机分钟、严重度可选），算响应时长、恢复时长、SLA 达成率（按严重度设响应/恢复目标，如
P1 30 分钟响应、4 小时恢复）、MTTR、MTBF（有运行时长时），按原因和设备做分布、按月份看趋势，
标出重复发生项（同设备同原因 30 天内 ≥2 次）和超 SLA 项，出《故障台账.xlsx》《故障分析报告.md》和
《整改跟踪表.xlsx》。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

hk.ROOT = Path(__file__).resolve().parent.parent  # 开发态和打包后都指到技能目录

DISCLAIM = ("台账只按记录里的时间和分类算：SLA 目标用的是本技能默认值或你给的目标，"
            "停机分钟优先取表里的「停机分钟」，没有才按恢复时长折算；MTBF 没有「运行时长」列时"
            "按统计期日历小时估算。故障等级、损失金额和整改责任以公司和客户的实际约定为准。")

HEAD_FILL = "DCE6F1"
WARN_FILL = "FFF2CC"
BAD_FILL = "F8CBAD"
OK_FILL = "E2EFDA"
GREY_FILL = "F2F2F2"

EXCEL_EPOCH = datetime(1899, 12, 30)
SERIAL_MIN, SERIAL_MAX = 20000, 90000
FW = str.maketrans("０１２３４５６７８９．／－：　，", "0123456789./-: ,")

DEFAULT_SLA = {"P1": (30.0, 4.0), "P2": (120.0, 8.0), "P3": (480.0, 24.0), "P4": (1440.0, 72.0)}
SEV_ORDER = ["P1", "P2", "P3", "P4"]
SEV_CN = {"P1": "P1 最严重", "P2": "P2 较严重", "P3": "P3 一般", "P4": "P4 轻微", "": "未分级"}

SEV_MAP = {
    "P1": ("p1", "p-1", "s1", "s-1", "一级", "1级", "Ⅰ级", "严重", "重大", "特别严重", "特别重大",
           "紧急", "特急", "高", "很高", "critical", "sev1"),
    "P2": ("p2", "p-2", "s2", "二级", "2级", "Ⅱ级", "较重", "重要", "较高", "中", "major", "sev2"),
    "P3": ("p3", "p-3", "s3", "三级", "3级", "Ⅲ级", "一般", "普通", "低", "minor", "sev3"),
    "P4": ("p4", "p-4", "s4", "四级", "4级", "Ⅳ级", "轻微", "很低", "最低", "提示", "trivial", "sev4"),
}

ORDER = ["occ", "day", "resp", "recover", "dev", "phen", "cause", "who", "sev",
         "down", "loss", "runtime", "note"]
ALIASES = {
    "occ": ("发生时间", "故障发生时间", "开始时间", "报警时间", "故障时间", "事件时间", "发生时刻", "发生"),
    "day": ("日期", "故障日期", "发生日期", "统计日期", "日报日期"),
    "resp": ("响应时间", "到场时间", "接单时间", "开始处理时间", "响应时刻", "响应"),
    "recover": ("恢复时间", "修复时间", "结束时间", "闭环时间", "恢复时刻", "修复完成时间", "恢复"),
    "dev": ("设备或区域", "设备名称", "设备", "区域", "系统", "产线", "位置", "对象", "机台"),
    "phen": ("故障现象", "现象", "问题描述", "故障描述", "事件描述", "情况", "描述"),
    "cause": ("原因分类", "故障原因", "原因类别", "原因", "根因", "类别", "故障类别"),
    "who": ("处理人", "责任人", "维修人", "处理人员", "负责人", "工程师", "经办人"),
    "sev": ("严重度", "严重级别", "优先级", "级别", "等级", "影响程度", "影响级别"),
    "down": ("停机分钟", "停机时长", "停机时间", "中断时长", "影响时长", "停机", "中断分钟"),
    "loss": ("损失金额", "经济损失", "损失", "金额", "损失（元）"),
    "runtime": ("运行时长", "运行小时", "设备运行时长", "累计运行小时", "运行时间", "运行小时数"),
    "note": ("备注", "说明", "补充说明", "处理经过", "措施"),
}
CN = {"occ": "发生时间", "day": "日期", "resp": "响应时间", "recover": "恢复时间", "dev": "设备或区域",
      "phen": "现象", "cause": "原因分类", "who": "处理人", "sev": "严重度", "down": "停机分钟",
      "loss": "损失金额", "runtime": "运行时长", "note": "备注"}

MEASURES = [
    (("电气", "电源", "跳闸", "短路", "ups", "配电"), "检查供电回路、端子和保险，UPS 做切换测试，加装浪涌保护；常用保险和模块备件常备"),
    (("网络", "通讯", "通信", "断网", "网关", "交换机", "网线"), "排查交换机和网线，关键链路做双上行或环网，网络中断加告警和自动切换"),
    (("轴承", "磨损", "异响", "振动"), "按保养周期润滑和更换轴承，加振动/温度监测，超阈值提前停机换件"),
    (("漏", "密封", "渗油", "渗水", "液压"), "更换密封件并检漏，记录漏点，备件设安全库存，接头定期紧固"),
    (("软件", "程序", "系统", "卡死", "宕机", "数据库"), "复盘版本变更，补日志和回滚方案，关键服务做双机或主备，变更走审批"),
    (("人为", "操作", "误操作", "违规"), "补操作培训和双人复核，SOP 上墙，权限收口，误操作纳入考核"),
    (("温度", "过热", "冷却", "风扇", "空调"), "清洁散热通道，检查风扇和冷却水，加温度告警并设联锁"),
    (("物料", "卡料", "堵塞", "缺料"), "调整送料和挡料机构，卡料点加检测，换批物料先试机"),
]


# ---------- 通用小工具 ----------

def sval(v):
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d %H:%M")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


def norm(s):
    t = str(s or "").replace("\n", "").replace("\r", "")
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    return re.sub(r"[\s　]", "", t).lower().replace("*", "").replace("＊", "")


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = str(s)
    k = max(0, n - dw(s))
    return (" " * k + s) if right else (s + " " * k)


def print_table(head, rows):
    rows = [[("" if v is None else v) for v in r] for r in rows]
    widths = [max([dw(h)] + [dw(r[i]) if i < len(r) else 0 for r in rows]) for i, h in enumerate(head)]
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
    if x is None:
        return "—"
    return f"{x * 100:.{nd}f}%"


def qty(x):
    """金额显示：千分位 + 两位小数（整数不带小数）。"""
    if x is None:
        return ""
    v = round(float(x), 2)
    if v == int(v):
        return f"{int(v):,}"
    return f"{v:,.2f}"


def dur_cn(minutes):
    """分钟数说成人话：20 分钟 / 2 小时 / 1 天 3 小时。"""
    if minutes is None:
        return "—"
    m = float(minutes)
    if abs(m) < 60:
        return f"{num(m, 0)} 分钟"
    h = m / 60
    if abs(h) < 48:
        return f"{num(h, 1)} 小时"
    d = int(h // 24)
    rest = h - d * 24
    return f"{d} 天 {num(rest, 1)} 小时" if rest else f"{d} 天"


# ---------- 时间 ----------

def parse_dt(v, day=None):
    """返回 (datetime, 是否认得出)。只写时间（09:00）时用 day 补日期。"""
    if v is None or (isinstance(v, str) and not v.strip()):
        return None, True
    if isinstance(v, datetime):
        return v, True
    if isinstance(v, date):
        d = datetime(v.year, v.month, v.day)
        return (datetime.combine(day, d.time()) if day else d), True
    if isinstance(v, bool):
        return None, False
    if isinstance(v, (int, float)):
        f = float(v)
        if SERIAL_MIN <= f <= SERIAL_MAX:
            return EXCEL_EPOCH + timedelta(days=f), True
        if 190001010000 <= int(f) <= 209912312359:
            s = str(int(f))
            try:
                return datetime(int(s[:4]), int(s[4:6]), int(s[6:8]), int(s[8:10]), int(s[10:12])), True
            except (ValueError, IndexError):
                return None, False
        return None, False
    s = str(v).strip().translate(FW)
    s = s.replace("年", "-").replace("月", "-").replace("日", " ").replace("点", ":")
    s = s.replace("时", ":").replace("分", "").replace("秒", "").replace("T", " ").strip()
    s = re.sub(r"\s+", " ", s)
    tm = re.fullmatch(r"(\d{1,2}):(\d{2})(?::(\d{2}))?", s)
    if tm:
        if not day:
            return None, False
        return datetime(day.year, day.month, day.day, int(tm.group(1)), int(tm.group(2)),
                        int(tm.group(3) or 0)), True
    m = re.fullmatch(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?: (\d{1,2}):(\d{2})(?::(\d{2}))?)?", s)
    if not m:
        m2 = re.fullmatch(r"(\d{4})(\d{2})(\d{2})(?: (\d{1,2}):(\d{2}))?", s)
        if m2:
            g = m2.groups()
        else:
            return None, False
    else:
        g = m.groups()
    try:
        return datetime(int(g[0]), int(g[1]), int(g[2]), int(g[3] or 0), int(g[4] or 0),
                        int(g[5] or 0)), True
    except ValueError:
        return None, False


# ---------- 数值、严重度、SLA ----------

def parse_num(v):
    if v is None:
        return None, True
    if isinstance(v, bool):
        return None, False
    if isinstance(v, (int, float)):
        return float(v), True
    s = str(v).strip().translate(FW)
    if not s:
        return None, True
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    s = re.sub(r"[^\d.\-+]", "", s)
    if s in ("", "-", "+", ".", "-."):
        return None, False
    try:
        x = float(s)
    except ValueError:
        return None, False
    return (-x if neg else x), True


def parse_sev(v):
    """返回 (P1–P4 或 '', 是否认得出)。空着算未分级。"""
    s = norm(v)
    if not s:
        return "", True
    for sev in SEV_ORDER:
        for k in SEV_MAP[sev]:
            k = norm(k)
            if s == k or (len(s) <= 4 and k in s) or (len(k) >= 2 and s.startswith(k)):
                return sev, True
    return "", False


def parse_sla(text):
    sla = dict(DEFAULT_SLA)
    if not text:
        return sla
    for part in re.split(r"[;；]+", str(text).strip()):
        if not part.strip():
            continue
        m = re.fullmatch(r"\s*(P[1-4])\s*[=:：]\s*([\d.]+)\s*[/,，]\s*([\d.]+)\s*", part, re.I)
        if not m:
            raise hk.UserError(f"--sla 要写成 P1=30/4;P2=120/8（响应分钟/恢复小时），认不出「{part}」")
        sla[m.group(1).upper()] = (float(m.group(2)), float(m.group(3)))
    return sla


# ---------- 读表 ----------

def read_book(f, sheet=None):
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
        return [list(r) for r in csv.reader(io.StringIO(text))], f.name

    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。只支持 .xlsx、.xlsm、.csv")
    names = wb.sheetnames
    if sheet:
        if sheet not in names:
            raise hk.UserError(f"{f.name} 里没有「{sheet}」这个工作表；现有：" + "、".join(names))
        names = [sheet]
    best = None
    for nm in names:
        rows = [list(r) for r in wb[nm].iter_rows(values_only=True)]
        hit = detect_header(rows)
        if hit and (best is None or len(hit[1]) > len(best[2])):
            best = (nm, rows, hit[1], hit[0])
    if best is None:
        wb.close()
        raise hk.UserError(f"{f.name} 里没认出表头。第一行至少要写「发生时间」「设备或区域」「故障现象」，"
                           f"再带上「响应时间」「恢复时间」「原因分类」；没有示例表可以先跑 sample 造一份。")
    wb.close()
    return best[1], best[0]


def match_headers(cells):
    found, used = {}, set()
    for j, raw in enumerate(cells):
        h = norm(raw)
        if not h:
            continue
        best, best_score, best_len = None, 0, 0
        for field in ORDER:
            for a in ALIASES[field]:
                a = norm(a)
                if not a:
                    continue
                if h == a:
                    score = 3
                elif len(a) >= 2 and h.startswith(a):
                    score = 2
                elif len(a) >= 2 and a in h:
                    score = 1
                else:
                    continue
                if (score, len(a)) > (best_score, best_len):
                    best, best_score, best_len = field, score, len(a)
        if best and best not in found and j not in used:
            found[best] = j
            used.add(j)
    return found


def detect_header(rows):
    best = None
    for i, r in enumerate(rows[:15]):
        cols = match_headers(r)
        if len(cols) < 3:
            continue
        if not ({"occ", "day"} & set(cols)) or not ({"dev", "phen", "cause"} & set(cols)):
            continue
        score = len(cols) + (3 if "occ" in cols else 0) + (2 if "recover" in cols else 0) \
            + (1 if "dev" in cols else 0)
        if best is None or score > best[0]:
            best = (score, cols, i)
    return (best[2], best[1]) if best else None


def cell(r, j):
    return r[j] if j is not None and j < len(r) else None


def load_records(file, sheet):
    f = hk.need_file(file, ".xlsx", ".xlsm", ".csv")
    rows, sheetname = read_book(f, sheet)
    hit = detect_header(rows)
    if not hit:
        raise hk.UserError(f"{f.name} 里没认出表头。第一行至少写「发生时间」「设备或区域」「故障现象」；"
                           f"没有示例表可以先跑 sample。")
    hrow, cols = hit
    miss = []
    if "occ" not in cols and "day" not in cols:
        miss.append("「发生时间」列")
    if "dev" not in cols:
        miss.append("「设备或区域」列")
    if miss:
        raise hk.UserError(f"{f.name} 没认出 " + "、".join(miss) + "。表头放在前几行、别合并单元格。")

    recs, badrow = [], []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        day = parse_dt(cell(r, cols.get("day")))[0] if "day" in cols else None
        occ, ok1 = parse_dt(cell(r, cols.get("occ")), day)
        resp, ok2 = parse_dt(cell(r, cols.get("resp")), day or (occ.date() if occ else None))
        rec, ok3 = parse_dt(cell(r, cols.get("recover")), day or (occ.date() if occ else None))
        dev = sval(cell(r, cols.get("dev")))
        phen = sval(cell(r, cols.get("phen")))
        if not any([occ, resp, rec, dev, phen]):
            continue
        if norm(dev) in ("合计", "小计", "总计", "汇总"):
            continue
        sev, sev_ok = parse_sev(cell(r, cols.get("sev")))
        down, down_ok = parse_num(cell(r, cols.get("down")))
        loss, loss_ok = parse_num(cell(r, cols.get("loss")))
        run, run_ok = parse_num(cell(r, cols.get("runtime")))
        recs.append({
            "row": i + 1, "occ": occ, "occ_ok": ok1, "resp": resp, "resp_ok": ok2,
            "recover": rec, "rec_ok": ok3, "dev": dev, "phen": phen,
            "cause": sval(cell(r, cols.get("cause"))), "who": sval(cell(r, cols.get("who"))),
            "sev": sev, "sev_ok": sev_ok, "sev_raw": sval(cell(r, cols.get("sev"))),
            "down": down, "down_ok": down_ok, "loss": loss, "loss_ok": loss_ok,
            "runtime": run, "run_ok": run_ok, "note": sval(cell(r, cols.get("note"))),
            "day": day,
        })
    if not recs:
        raise hk.UserError(f"{f.name} 里表头在第 {hrow + 1} 行，下面一条记录都没有。一行写一次故障；"
                           f"没有表先跑 sample。")
    return f, sheetname, hrow, cols, recs


# ---------- 指标 ----------

def enrich(recs, sla, daily_hours):
    recs.sort(key=lambda r: (r["occ"] or datetime.min))
    for n, r in enumerate(recs, 1):
        r["no"] = n
        tgt = sla.get(r["sev"]) if r["sev"] else None
        r["tgt_resp"], r["tgt_rec"] = (tgt if tgt else (None, None))
        r["resp_min"] = ((r["resp"] - r["occ"]).total_seconds() / 60) if (r["occ"] and r["resp"]) else None
        r["rec_min"] = ((r["recover"] - r["occ"]).total_seconds() / 60) if (r["occ"] and r["recover"]) else None
        r["proc_min"] = ((r["recover"] - r["resp"]).total_seconds() / 60) if (r["resp"] and r["recover"]) else None
        r["down_min"] = r["down"] if r["down"] is not None else r["rec_min"]
        r["month"] = r["occ"].strftime("%Y-%m") if r["occ"] else ""
        if tgt and r["resp_min"] is not None:
            r["resp_ok"] = r["resp_min"] <= r["tgt_resp"]
        elif tgt:
            r["resp_ok"] = False
        else:
            r["resp_ok"] = None
        if tgt and r["rec_min"] is not None:
            r["rec_ok"] = r["rec_min"] <= r["tgt_rec"] * 60
        elif tgt:
            r["rec_ok"] = False
        else:
            r["rec_ok"] = None
        r["sla_ok"] = (r["resp_ok"] and r["rec_ok"]) if tgt else None
    return recs


def period(recs):
    ds = [r["occ"] for r in recs if r["occ"]]
    return (min(ds), max(ds)) if ds else (None, None)


def mttr(recs):
    vals = [r["rec_min"] for r in recs if r["rec_min"] is not None]
    return (sum(vals) / len(vals)) if vals else None


def mtbf(recs, daily_hours):
    """有「运行时长」就按运行小时算；没有就按设备的统计期日历小时估算。"""
    a, b = period(recs)
    out = {}
    groups = {}
    for r in recs:
        groups.setdefault(norm(r["dev"]) or "（未填设备）", []).append(r)
    for k, rs in groups.items():
        run = [x["runtime"] for x in rs if x["runtime"] is not None]
        if run:
            out[k] = {"val": sum(run) / len(rs), "est": False}
        else:
            ds = [x["occ"] for x in rs if x["occ"]]
            days = ((max(ds) - min(ds)).days + 1) if ds else ((b - a).days + 1 if a else 1)
            out[k] = {"val": days * daily_hours / len(rs), "est": True}
    total_run = [x["runtime"] for x in recs if x["runtime"] is not None]
    if total_run:
        overall = sum(total_run) / len(recs)
        est = False
    else:
        days = ((b - a).days + 1) if a else 1
        overall = days * daily_hours / len(recs)
        est = True
    return out, {"val": overall, "est": est}


def sev_stats(recs, sla):
    out = []
    for sev in SEV_ORDER + [""]:
        rs = [r for r in recs if r["sev"] == sev]
        if not rs:
            continue
        graded = [r for r in rs if r["sev"]]
        resp_ok = [r for r in graded if r["resp_ok"]]
        rec_ok = [r for r in graded if r["rec_ok"]]
        both = [r for r in graded if r["sla_ok"]]
        rv = [r["resp_min"] for r in rs if r["resp_min"] is not None]
        cv = [r["rec_min"] for r in rs if r["rec_min"] is not None]
        tgt = sla.get(sev) if sev else None
        out.append({
            "sev": sev, "n": len(rs), "graded": len(graded),
            "tgt_resp": tgt[0] if tgt else None, "tgt_rec": tgt[1] if tgt else None,
            "resp_ok": len(resp_ok), "rec_ok": len(rec_ok), "both": len(both),
            "resp_rate": len(resp_ok) / len(graded) if graded else None,
            "rec_rate": len(rec_ok) / len(graded) if graded else None,
            "sla_rate": len(both) / len(graded) if graded else None,
            "avg_resp": sum(rv) / len(rv) if rv else None,
            "avg_rec": sum(cv) / len(cv) if cv else None,
            "over": sum(1 for r in graded if not r["sla_ok"]),
        })
    return out


def dist(recs, key):
    groups = {}
    for r in recs:
        k = r.get(key) or "（未填）"
        groups.setdefault(k, []).append(r)
    out = []
    n = len(recs) or 1
    for k, rs in groups.items():
        rv = [x["resp_min"] for x in rs if x["resp_min"] is not None]
        cv = [x["rec_min"] for x in rs if x["rec_min"] is not None]
        graded = [x for x in rs if x["sev"]]
        sla_ok = [x for x in graded if x["sla_ok"]]
        out.append({
            "key": k, "n": len(rs), "share": len(rs) / n,
            "p1": sum(1 for x in rs if x["sev"] == "P1"),
            "down": sum(x["down_min"] or 0 for x in rs),
            "loss": sum(x["loss"] or 0 for x in rs if x["loss"] is not None),
            "avg_resp": sum(rv) / len(rv) if rv else None,
            "avg_rec": sum(cv) / len(cv) if cv else None,
            "sla_rate": len(sla_ok) / len(graded) if graded else None,
            "recs": rs,
        })
    out.sort(key=lambda e: (-e["n"], -e["down"], e["key"]))
    return out


def monthly(recs):
    groups = {}
    for r in recs:
        if r["month"]:
            groups.setdefault(r["month"], []).append(r)
    out = []
    for m in sorted(groups):
        rs = groups[m]
        graded = [x for x in rs if x["sev"]]
        both = [x for x in graded if x["sla_ok"]]
        cv = [x["rec_min"] for x in rs if x["rec_min"] is not None]
        rv = [x["resp_min"] for x in rs if x["resp_min"] is not None]
        out.append({"month": m, "n": len(rs), "p1": sum(1 for x in rs if x["sev"] == "P1"),
                    "resp": sum(rv) / len(rv) if rv else None,
                    "rec": sum(cv) / len(cv) if cv else None,
                    "sla_rate": len(both) / len(graded) if graded else None,
                    "down": sum(x["down_min"] or 0 for x in rs),
                    "loss": sum(x["loss"] or 0 for x in rs if x["loss"] is not None)})
    return out


def find_repeats(recs, days, n):
    groups = {}
    for r in recs:
        if r["dev"] and r["cause"] and r["occ"]:
            groups.setdefault((norm(r["dev"]), norm(r["cause"])), []).append(r)
    out = []
    for (dk, ck), rs in groups.items():
        rs.sort(key=lambda x: x["occ"])
        chain = []
        for r in rs:
            if chain and (r["occ"] - chain[-1]["occ"]).total_seconds() / 86400 > days:
                if len(chain) >= n:
                    out.append(chain)
                chain = []
            chain.append(r)
        if len(chain) >= n:
            out.append(chain)
    out.sort(key=lambda ch: (-len(ch), ch[-1]["occ"]))
    for i, ch in enumerate(out, 1):
        for r in ch:
            r["repeat"] = f"R{i}"
    res = []
    for i, ch in enumerate(out, 1):
        res.append({"id": f"R{i}", "dev": ch[0]["dev"], "cause": ch[0]["cause"], "n": len(ch),
                    "first": ch[0]["occ"], "last": ch[-1]["occ"],
                    "span": (ch[-1]["occ"] - ch[0]["occ"]).days, "recs": ch})
    return res


def over_sla(recs):
    return [r for r in recs if r["sev"] and not r["sla_ok"]]


def measure_for(cause):
    c = norm(cause)
    for keys, m in MEASURES:
        if any(k in c for k in keys):
            return m
    return "组织原因分析（5Why / 鱼骨图），落实纠正措施并验证效果，更新点检计划和备件储备"


# ---------- Excel 小工具 ----------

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


def note(ws, row, text, span=10):
    from openpyxl.styles import Font
    ws.cell(row, 1, text).font = Font(size=10, color="555555")
    if span > 1:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=span)


def fill(c, color):
    from openpyxl.styles import PatternFill
    c.fill = PatternFill("solid", fgColor=color)


# ---------- 台账 Excel ----------

def ledger_xlsx(out, recs, ctx):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, Side

    thin = Side(style="thin", color="B4B4B4")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    a, b = ctx["a"], ctx["b"]
    wb = Workbook()

    # 明细
    ws = wb.active
    ws.title = "明细"
    title(ws, "故障与事故台账·明细", 15)
    note(ws, 2, f"来源：{ctx['src']}　期间：{a:%Y-%m-%d} ~ {b:%Y-%m-%d}　{len(recs)} 条　"
                f"SLA：P1 {num(ctx['sla']['P1'][0],0)} 分钟响应/{num(ctx['sla']['P1'][1],0)} 小时恢复，"
                f"P2 {num(ctx['sla']['P2'][0],0)}/{num(ctx['sla']['P2'][1],0)}，"
                f"P3 {num(ctx['sla']['P3'][0],0)}/{num(ctx['sla']['P3'][1],0)}，"
                f"P4 {num(ctx['sla']['P4'][0],0)}/{num(ctx['sla']['P4'][1],0)}", 15)
    head = ["序号", "发生时间", "设备或区域", "现象", "原因分类", "严重度", "响应时间", "恢复时间",
            "响应时长（分钟）", "恢复时长（小时）", "处置时长（小时）", "响应目标（分钟）",
            "恢复目标（小时）", "响应达成", "恢复达成", "停机分钟", "损失金额（元）", "重复发生",
            "处理人", "备注"]
    sheet_head(ws, head, [6, 17, 16, 26, 12, 8, 17, 17, 13, 13, 12, 12, 12, 9, 9, 10, 12, 9, 9, 20], row=4)
    r = 5
    for x in recs:
        vals = [x["no"], x["occ"], x["dev"], x["phen"], x["cause"], x["sev"] or "未分级",
                x["resp"], x["recover"], round(x["resp_min"], 1) if x["resp_min"] is not None else None,
                round(x["rec_min"] / 60, 2) if x["rec_min"] is not None else None,
                round(x["proc_min"] / 60, 2) if x["proc_min"] is not None else None,
                x["tgt_resp"], x["tgt_rec"],
                ("达成" if x["resp_ok"] else ("超时" if x["resp_ok"] is False else "—")),
                ("达成" if x["rec_ok"] else ("超时" if x["rec_ok"] is False else "—")),
                round(x["down_min"], 0) if x["down_min"] is not None else None,
                round(x["loss"], 2) if x["loss"] is not None else None,
                x.get("repeat", ""), x["who"], x["note"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j in (2, 7, 8):
                c.number_format = "yyyy-mm-dd hh:mm"
            if j in (9, 12, 16):
                c.number_format = "#,##0"
            if j in (10, 11, 13):
                c.number_format = "0.00"
            if j == 17:
                c.number_format = "#,##0.00"
            c.alignment = Alignment(vertical="center", wrap_text=j in (4, 20))
            if j in (6, 14, 15, 18):
                c.alignment = Alignment(horizontal="center", vertical="center")
        if x["resp_ok"] is False:
            fill(ws.cell(r, 14), BAD_FILL)
        if x["rec_ok"] is False:
            fill(ws.cell(r, 15), BAD_FILL)
        if x["sev"] == "P1":
            fill(ws.cell(r, 6), BAD_FILL)
        if x.get("repeat"):
            fill(ws.cell(r, 18), WARN_FILL)
        if x["recover"] is None:
            fill(ws.cell(r, 8), GREY_FILL)
        r += 1
    ws.freeze_panes = "C5"

    # 按设备
    ws = wb.create_sheet("按设备")
    title(ws, "按设备统计", 11)
    note(ws, 2, "MTBF 有「运行时长」列时按运行小时算，没有就按统计期日历小时估算（口径见报告末尾）", 11)
    head = ["设备或区域", "次数", "占比", "P1 次数", "平均响应（分钟）", "平均恢复（小时）",
            "SLA 达成率", "停机合计（分钟）", "损失合计（元）", "MTBF（小时）", "MTBF 口径"]
    sheet_head(ws, head, [18, 8, 8, 9, 14, 14, 11, 14, 14, 12, 12], row=4)
    r = 5
    mt = ctx["mtbf_dev"]
    for e in dist(recs, "dev"):
        k = norm(e["key"]) or "（未填设备）"
        m = mt.get(k, {"val": None, "est": True})
        vals = [e["key"], e["n"], e["share"], e["p1"],
                round(e["avg_resp"], 1) if e["avg_resp"] is not None else None,
                round(e["avg_rec"] / 60, 2) if e["avg_rec"] is not None else None,
                e["sla_rate"], round(e["down"], 0), round(e["loss"], 2),
                round(m["val"], 1) if m["val"] is not None else None,
                "估算" if m["est"] else "运行时长"]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j == 3 or j == 7:
                c.number_format = "0.0%"
            c.alignment = Alignment(horizontal="center" if j in (2, 4) else "right")
        r += 1

    # 按原因
    ws = wb.create_sheet("按原因")
    title(ws, "按原因分类统计", 9)
    note(ws, 2, "次数最多、停机最长的原因排前面；「建议措施」只是通用做法，具体原因还要现场确认", 9)
    head = ["原因分类", "次数", "占比", "P1 次数", "平均响应（分钟）", "平均恢复（小时）",
            "SLA 达成率", "停机合计（分钟）", "损失合计（元）"]
    sheet_head(ws, head, [18, 8, 8, 9, 14, 14, 11, 14, 14], row=4)
    r = 5
    for e in dist(recs, "cause"):
        vals = [e["key"], e["n"], e["share"], e["p1"],
                round(e["avg_resp"], 1) if e["avg_resp"] is not None else None,
                round(e["avg_rec"] / 60, 2) if e["avg_rec"] is not None else None,
                e["sla_rate"], round(e["down"], 0), round(e["loss"], 2)]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j == 3 or j == 7:
                c.number_format = "0.0%"
            c.alignment = Alignment(horizontal="center" if j in (2, 4) else "right")
        r += 1

    # SLA 统计
    ws = wb.create_sheet("SLA统计")
    title(ws, "SLA 达成统计（按严重度）", 10)
    note(ws, 2, "响应达成 = 响应时长 ≤ 目标；恢复达成 = 恢复时长 ≤ 目标；综合达成 = 两个都达成。"
                "缺响应或恢复时间的算未达成，并单独在报告里列出。", 10)
    head = ["严重度", "次数", "响应目标（分钟）", "恢复目标（小时）", "响应达成", "响应达成率",
            "恢复达成", "恢复达成率", "综合达成率", "平均响应（分钟）", "平均恢复（小时）", "超 SLA 项"]
    sheet_head(ws, head, [14, 8, 13, 13, 9, 11, 9, 11, 11, 14, 14, 10], row=4)
    r = 5
    for e in ctx["sev_stats"]:
        vals = [SEV_CN.get(e["sev"], e["sev"]), e["n"], e["tgt_resp"], e["tgt_rec"],
                e["resp_ok"] if e["graded"] else "—",
                e["resp_rate"] if e["graded"] else "—",
                e["rec_ok"] if e["graded"] else "—",
                e["rec_rate"] if e["graded"] else "—",
                e["sla_rate"] if e["graded"] else "—",
                round(e["avg_resp"], 1) if e["avg_resp"] is not None else None,
                round(e["avg_rec"] / 60, 2) if e["avg_rec"] is not None else None,
                e["over"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j in (6, 8, 9) and isinstance(v, float):
                c.number_format = "0.0%"
        r += 1
    tot = ctx["overall"]
    vals = ["合计", tot["n"], "", "", tot["resp_ok"], tot["resp_rate"], tot["rec_ok"],
            tot["rec_rate"], tot["sla_rate"], round(tot["avg_resp"], 1) if tot["avg_resp"] is not None else None,
            round(tot["avg_rec"] / 60, 2) if tot["avg_rec"] is not None else None, tot["over"]]
    for j, v in enumerate(vals, 1):
        c = ws.cell(r, j, v)
        c.border = border
        c.font = Font(bold=True)
        if j in (6, 8, 9) and isinstance(v, float):
            c.number_format = "0.0%"

    # 月度趋势
    ws = wb.create_sheet("月度趋势")
    title(ws, "月度趋势", 9)
    head = ["月份", "次数", "P1 次数", "平均响应（分钟）", "平均恢复（小时）", "SLA 达成率",
            "停机合计（分钟）", "损失合计（元）"]
    sheet_head(ws, head, [10, 8, 9, 14, 14, 11, 14, 14], row=4)
    r = 5
    for e in ctx["monthly"]:
        vals = [e["month"], e["n"], e["p1"],
                round(e["resp"], 1) if e["resp"] is not None else None,
                round(e["rec"] / 60, 2) if e["rec"] is not None else None,
                e["sla_rate"], round(e["down"], 0), round(e["loss"], 2)]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j == 6:
                c.number_format = "0.0%"
        r += 1

    # 重复发生
    ws = wb.create_sheet("重复发生")
    title(ws, f"重复发生项（同设备同原因 {ctx['repeat_days']} 天内 ≥{ctx['repeat_n']} 次）", 8)
    head = ["编号", "设备或区域", "原因分类", "次数", "首次发生", "最近发生", "跨度（天）", "涉及记录序号"]
    sheet_head(ws, head, [7, 18, 16, 7, 17, 17, 10, 18], row=3)
    r = 4
    for g in ctx["repeats"]:
        vals = [g["id"], g["dev"], g["cause"], g["n"], g["first"], g["last"], g["span"],
                "、".join(str(x["no"]) for x in g["recs"])]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j in (5, 6):
                c.number_format = "yyyy-mm-dd hh:mm"
        r += 1
    if not ctx["repeats"]:
        ws.cell(4, 1, f"没有重复发生项（{ctx['repeat_days']} 天内同设备同原因没有 ≥{ctx['repeat_n']} 次）。")

    # 超 SLA
    ws = wb.create_sheet("超SLA")
    title(ws, "超 SLA 项", 9)
    note(ws, 2, "按超时程度从大到小排；「超出」是响应或恢复超出目标的分钟数，取大的那个", 9)
    head = ["序号", "发生时间", "设备或区域", "严重度", "现象", "响应时长（分钟）", "恢复时长（小时）",
            "超出（分钟）", "主要超时环节"]
    sheet_head(ws, head, [6, 17, 16, 8, 26, 13, 13, 11, 12], row=4)
    r = 5
    over = sorted(ctx["over"], key=lambda x: -over_minutes(x))
    for x in over:
        om, part = over_info(x)
        vals = [x["no"], x["occ"], x["dev"], x["sev"], x["phen"],
                round(x["resp_min"], 1) if x["resp_min"] is not None else None,
                round(x["rec_min"] / 60, 2) if x["rec_min"] is not None else None,
                round(om, 0) if om is not None else "未恢复", part]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j == 2:
                c.number_format = "yyyy-mm-dd hh:mm"
            if j == 4:
                c.alignment = Alignment(horizontal="center")
        r += 1
    if not over:
        ws.cell(5, 1, "没有超 SLA 的项。")

    wb.save(str(out))


def over_minutes(x):
    v = over_info(x)[0]
    return 1e9 if v is None else v


def over_info(x):
    """返回 (超出分钟数或 None（缺时间，按未完成算）, 主要超时环节)。"""
    best, part = 0.0, ""
    if x["resp_ok"] is False:
        v = (x["resp_min"] - x["tgt_resp"]) if x["resp_min"] is not None else None
        if v is None:
            return None, "响应"
        if v >= best:
            best, part = v, "响应"
    if x["rec_ok"] is False:
        v = (x["rec_min"] - x["tgt_rec"] * 60) if x["rec_min"] is not None else None
        if v is None:
            return None, "恢复"
        if v > best:
            best, part = v, "恢复"
    return best, part


# ---------- 报告 Markdown ----------

def md_table(head, rows):
    out = ["| " + " | ".join(str(h) for h in head) + " |",
           "| " + " | ".join("---" for _ in head) + " |"]
    for r in rows:
        out.append("| " + " | ".join("" if v is None else str(v) for v in r) + " |")
    return "\n".join(out)


def report_md(out, recs, ctx):
    a, b = ctx["a"], ctx["b"]
    st = ctx["overall"]
    devs = dist(recs, "dev")
    causes = dist(recs, "cause")
    lines = []
    lines.append("# 故障与事故分析报告\n")
    lines.append(f"- 数据来源：{ctx['src']}")
    lines.append(f"- 统计期间：{a:%Y-%m-%d} 至 {b:%Y-%m-%d}（{ctx['days']} 天）")
    lines.append(f"- 记录条数：{len(recs)} 条，涉及 {len(devs)} 个设备/区域、{len(causes)} 类原因")
    lines.append(f"- SLA 目标：" + "；".join(
        f"{s} 响应 {num(ctx['sla'][s][0], 0)} 分钟 / 恢复 {num(ctx['sla'][s][1], 0)} 小时" for s in SEV_ORDER))
    lines.append(f"- 分级口径：{ctx['sev_src']}；MTBF 口径：{ctx['mtbf_src']}\n")

    lines.append("## 一、总体情况\n")
    rows = [
        ["记录条数", len(recs)],
        ["P1 / P2 / P3 / P4 / 未分级", " / ".join(str(sum(1 for r in recs if r["sev"] == s))
                                                  for s in SEV_ORDER + [""])],
        ["已恢复", sum(1 for r in recs if r["rec_min"] is not None)],
        ["未闭环（缺恢复时间）", sum(1 for r in recs if r["recover"] is None)],
        ["平均响应时长", dur_cn(st["avg_resp"])],
        ["MTTR（平均恢复时长）", dur_cn(st["avg_rec"])],
        ["停机合计", f"{qty(st['down'])} 分钟（{dur_cn(st['down'])}）"],
        ["损失合计", f"{qty(st['loss'])} 元"],
        ["SLA 综合达成率", fmt_pct(st["sla_rate"])],
        ["超 SLA 项", f"{st['over']} 项"],
        ["重复发生组", f"{len(ctx['repeats'])} 组，共 {sum(g['n'] for g in ctx['repeats'])} 次"],
        ["MTBF（整体）", f"{num(ctx['mtbf_all']['val'], 1)} 小时" + ("（估算）" if ctx["mtbf_all"]["est"] else "")],
    ]
    lines.append(md_table(["指标", "数值"], rows))

    lines.append("\n## 二、SLA 达成（按严重度）\n")
    rows = []
    for e in ctx["sev_stats"]:
        rows.append([SEV_CN.get(e["sev"], e["sev"]), e["n"],
                     "—" if not e["graded"] else f"{num(e['tgt_resp'],0)} 分钟 / {num(e['tgt_rec'],0)} 小时",
                     "—" if not e["graded"] else fmt_pct(e["resp_rate"]),
                     "—" if not e["graded"] else fmt_pct(e["rec_rate"]),
                     "—" if not e["graded"] else fmt_pct(e["sla_rate"]),
                     dur_cn(e["avg_resp"]), dur_cn(e["avg_rec"]), e["over"]])
    lines.append(md_table(["严重度", "次数", "目标", "响应达成率", "恢复达成率", "综合达成率",
                           "平均响应", "平均恢复", "超 SLA"], rows))

    lines.append("\n## 三、MTTR / MTBF\n")
    lines.append(f"- MTTR（平均恢复时长）：{dur_cn(st['avg_rec'])}")
    lines.append(f"- MTBF（整体）：{num(ctx['mtbf_all']['val'], 1)} 小时"
                 + ("（按统计期日历小时估算）" if ctx["mtbf_all"]["est"] else "（按运行时长）"))
    rows = []
    mt = ctx["mtbf_dev"]
    for e in devs:
        k = norm(e["key"]) or "（未填设备）"
        m = mt.get(k, {"val": None, "est": True})
        rows.append([e["key"], e["n"], dur_cn(e["avg_rec"]),
                     f"{num(m['val'], 1)}" + ("（估算）" if m["est"] else "")])
    lines.append("")
    lines.append(md_table(["设备或区域", "次数", "平均恢复", "MTBF（小时）"], rows))

    lines.append("\n## 四、按设备分布\n")
    rows = [[e["key"], e["n"], fmt_pct(e["share"]), e["p1"], dur_cn(e["avg_rec"]),
             fmt_pct(e["sla_rate"]), qty(e["down"]), qty(e["loss"])] for e in devs[:10]]
    lines.append(md_table(["设备或区域", "次数", "占比", "P1", "平均恢复", "SLA 达成率",
                           "停机（分钟）", "损失（元）"], rows))

    lines.append("\n## 五、按原因分布\n")
    rows = [[e["key"], e["n"], fmt_pct(e["share"]), e["p1"], dur_cn(e["avg_rec"]),
             fmt_pct(e["sla_rate"]), qty(e["down"]), qty(e["loss"])] for e in causes]
    lines.append(md_table(["原因分类", "次数", "占比", "P1", "平均恢复", "SLA 达成率",
                           "停机（分钟）", "损失（元）"], rows))

    lines.append("\n## 六、月度趋势\n")
    rows = [[e["month"], e["n"], e["p1"], dur_cn(e["resp"]), dur_cn(e["rec"]),
             fmt_pct(e["sla_rate"]), qty(e["down"]), qty(e["loss"])] for e in ctx["monthly"]]
    lines.append(md_table(["月份", "次数", "P1", "平均响应", "平均恢复", "SLA 达成率",
                           "停机（分钟）", "损失（元）"], rows))

    lines.append("\n## 七、重复发生\n")
    if ctx["repeats"]:
        rows = [[g["id"], g["dev"], g["cause"], g["n"], f"{g['first']:%Y-%m-%d %H:%M}",
                 f"{g['last']:%Y-%m-%d %H:%M}", g["span"],
                 "、".join(str(x["no"]) for x in g["recs"])] for g in ctx["repeats"]]
        lines.append(f"同设备同原因 {ctx['repeat_days']} 天内发生 ≥{ctx['repeat_n']} 次的，算重复发生：\n")
        lines.append(md_table(["编号", "设备或区域", "原因分类", "次数", "首次", "最近", "跨度（天）", "记录序号"], rows))
    else:
        lines.append(f"没有：{ctx['repeat_days']} 天内同设备同原因没有出现 ≥{ctx['repeat_n']} 次。")

    lines.append("\n## 八、超 SLA 项\n")
    if ctx["over"]:
        rows = []
        for x in sorted(ctx["over"], key=lambda r: -over_minutes(r))[:20]:
            om, part = over_info(x)
            rows.append([x["no"], f"{x['occ']:%Y-%m-%d %H:%M}", x["dev"], x["sev"], x["phen"],
                         dur_cn(x["resp_min"]), dur_cn(x["rec_min"]),
                         "未恢复" if om is None else f"{num(om,0)} 分钟", part])
        lines.append(md_table(["序号", "发生时间", "设备或区域", "严重度", "现象", "响应", "恢复", "超出", "环节"], rows))
    else:
        lines.append("没有超 SLA 的项。")

    lines.append("\n## 九、结论与建议\n")
    for s in conclusions(recs, ctx):
        lines.append(f"- {s}")

    lines.append("\n## 十、口径与没算的\n")
    lines.append("- 响应时长 = 响应时间 − 发生时间；恢复时长 = 恢复时间 − 发生时间；处置时长 = 恢复时间 − 响应时间。")
    lines.append("- 恢复时长按「从发生到恢复」算，不是从响应开始算；有的公司按从响应算，口径不同要说明。")
    lines.append("- 缺响应或恢复时间的记录，SLA 一律算未达成，并在「未闭环」里单列。")
    lines.append("- 停机分钟优先取表里的「停机分钟」；没有就用恢复时长折算，前者更准。")
    lines.append("- MTBF：有「运行时长」列时按运行小时 ÷ 次数；没有就按统计期日历小时（--daily-hours，默认 24）估算，"
                 "只能看趋势，不能对外承诺。")
    lines.append("- 损失金额只把表里填了的加总，没填的按 0 算，不等于没有损失。")
    lines.append(f"- {DISCLAIM}")
    Path(out).write_text("\n".join(lines) + "\n", encoding="utf-8")
    return len(lines)


def conclusions(recs, ctx):
    out = []
    st = ctx["overall"]
    if st["sla_rate"] is not None:
        if st["sla_rate"] < 0.8:
            out.append(f"整体 SLA 达成率 {fmt_pct(st['sla_rate'])}，低于 80%，先把超 SLA 最多的设备挑出来逐条复盘")
        else:
            out.append(f"整体 SLA 达成率 {fmt_pct(st['sla_rate'])}，基本达标；超时的 {st['over']} 项单独看")
    p1 = [r for r in recs if r["sev"] == "P1"]
    if p1:
        bad = [r for r in p1 if not r["sla_ok"]]
        if bad:
            out.append(f"P1 共 {len(p1)} 次，其中 {len(bad)} 次没达到响应/恢复目标，建议把 P1 的备件和值班表单独过一遍")
        else:
            out.append(f"P1 共 {len(p1)} 次，全部达到响应和恢复目标")
    devs = dist(recs, "dev")
    if devs and devs[0]["share"] >= 0.3:
        out.append(f"故障集中在「{devs[0]['key']}」：{devs[0]['n']} 次，占 {fmt_pct(devs[0]['share'])}，"
                   f"建议做专项排查或更新设备")
    causes = dist(recs, "cause")
    if causes and causes[0]["share"] >= 0.3:
        out.append(f"「{causes[0]['key']}」是最主要原因（{causes[0]['n']} 次，{fmt_pct(causes[0]['share'])}），"
                   f"整改措施优先落在这里")
    if ctx["repeats"]:
        out.append(f"有 {len(ctx['repeats'])} 组重复发生（同设备同原因 {ctx['repeat_days']} 天内 ≥{ctx['repeat_n']} 次），"
                   f"说明上次的整改没治到根上，建议按根因重新做一次分析")
    open_ = [r for r in recs if r["recover"] is None]
    if open_:
        out.append(f"还有 {len(open_)} 条没写恢复时间，台账不闭环；先把恢复时间和处理经过补齐")
    if st["avg_rec"] is not None and st["avg_rec"] > 240:
        out.append(f"MTTR 为 {dur_cn(st['avg_rec'])}，偏长；看是响应慢还是备件/技术支持慢，分开治")
    if st["loss"]:
        out.append(f"记录到的损失合计 {qty(st['loss'])} 元，停机 {qty(st['down'])} 分钟；"
                   f"没填损失金额的记录要补，不然算不出真实影响")
    return out[:8]


# ---------- 整改跟踪表 ----------

def action_xlsx(out, recs, ctx, today):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, Side

    thin = Side(style="thin", color="808080")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    wb = Workbook()
    ws = wb.active
    ws.title = "整改跟踪"
    title(ws, "故障整改跟踪表", 13, size=16)
    note(ws, 2, "来源：重复发生项和超 SLA 项；「建议措施」按原因关键词给的通用做法，责任人和期限请按实际填。"
                "状态填 未开始 / 进行中 / 已完成 / 已验证。", 13)

    items = []
    for g in ctx["repeats"]:
        items.append({
            "src": f"重复发生 {g['id']}", "dev": g["dev"], "phen": "、".join(dict.fromkeys(x["phen"] for x in g["recs"] if x["phen"]))[:60],
            "cause": g["cause"], "n": g["n"], "first": g["first"], "last": g["last"],
            "measure": measure_for(g["cause"]),
        })
    seen = {(norm(g["dev"]), norm(g["cause"])) for g in ctx["repeats"]}
    for x in sorted(ctx["over"], key=lambda r: -over_minutes(r)):
        k = (norm(x["dev"]), norm(x["cause"]))
        if k in seen:
            continue
        seen.add(k)
        om, part = over_info(x)
        items.append({
            "src": "超 SLA", "dev": x["dev"], "phen": x["phen"], "cause": x["cause"], "n": 1,
            "first": x["occ"], "last": x["occ"],
            "measure": (("未恢复，按超时处理。" if om is None else f"{part}超时 {num(om,0)} 分钟。")
                        if part else "") + measure_for(x["cause"]),
        })

    head = ["序号", "来源", "设备或区域", "问题描述", "原因分类", "涉及次数", "首次发生", "最近发生",
            "建议措施", "责任人", "计划完成日期", "状态", "验证方式", "验证人", "关闭日期", "备注"]
    sheet_head(ws, head, [6, 13, 16, 30, 14, 9, 17, 17, 44, 10, 13, 9, 18, 9, 12, 16], row=4)
    r = 5
    for i, it in enumerate(items, 1):
        due = it["last"] + timedelta(days=14) if it["last"] else None
        vals = [i, it["src"], it["dev"], it["phen"], it["cause"], it["n"], it["first"], it["last"],
                it["measure"], "", due, "未开始", "连续 30 天不再复发 / 复测达标", "", "", ""]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j in (7, 8, 11, 15):
                c.number_format = "yyyy-mm-dd"
            c.alignment = Alignment(vertical="center", wrap_text=j in (4, 9))
        r += 1
    if not items:
        ws.cell(5, 1, "没有需要整改的项：没有重复发生，也没有超 SLA 的记录。")
        ws.merge_cells(start_row=5, start_column=1, end_row=5, end_column=16)
    else:
        r += 1
        ws.cell(r, 1, f"共 {len(items)} 项：重复发生 {len(ctx['repeats'])} 项，超 SLA {len(items) - len(ctx['repeats'])} 项。"
                      f"计划完成日期默认是最近发生日 +14 天。").font = Font(bold=True)
    ws.freeze_panes = "C5"
    wb.save(str(out))
    return len(items)


# ---------- 命令 ----------

def cmd_report(a):
    sla = parse_sla(a.sla)
    if a.daily_hours <= 0:
        raise hk.UserError("--daily-hours 要大于 0（设备每天运行几小时）")
    f, sheetname, hrow, cols, recs = load_records(a.file, a.sheet)
    if not any(r["occ"] for r in recs):
        raise hk.UserError(f"{f.name} 里没有一条记录的发生时间是认得出的，先跑 check 看时间格式。")
    recs = enrich(recs, sla, a.daily_hours)
    a0, b0 = period(recs)
    days = (b0 - a0).days + 1
    repeats = find_repeats(recs, a.repeat_days, a.repeat_n)
    sev_src = "表里的「严重度」列" if "sev" in cols else "表里没有严重度列，全部按未分级处理"
    mt_dev, mt_all = mtbf(recs, a.daily_hours)
    ctx = {
        "src": f"{f.name}（工作表「{sheetname}」）", "a": a0, "b": b0, "days": days,
        "sla": sla, "sev_stats": sev_stats(recs, sla), "overall": overall_stats(recs, sla),
        "monthly": monthly(recs), "repeats": repeats, "over": over_sla(recs),
        "repeat_days": a.repeat_days, "repeat_n": a.repeat_n,
        "mtbf_dev": mt_dev, "mtbf_all": mt_all,
        "mtbf_src": "按「运行时长」算" if "runtime" in cols else f"按统计期日历小时（每天 {num(a.daily_hours,0)} 小时）估算",
        "sev_src": sev_src,
    }
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx = hk.new_path(outdir / "故障台账.xlsx")
    ledger_xlsx(xlsx, recs, ctx)
    md = hk.new_path(outdir / "故障分析报告.md")
    report_md(md, recs, ctx)
    act = hk.new_path(outdir / "整改跟踪表.xlsx")
    n_act = action_xlsx(act, recs, ctx, date.today())

    st = ctx["overall"]
    print(f"读表：{f.name}（工作表「{sheetname}」）　{len(recs)} 条　"
          f"期间 {a0:%Y-%m-%d} ~ {b0:%Y-%m-%d}（{days} 天）")
    print("认出：" + "、".join(CN[k] for k in ORDER if k in cols) +
          ("" if "sev" in cols else "（没有严重度列）"))
    print(f"分级：P1 {sum(1 for r in recs if r['sev'] == 'P1')}　P2 {sum(1 for r in recs if r['sev'] == 'P2')}　"
          f"P3 {sum(1 for r in recs if r['sev'] == 'P3')}　P4 {sum(1 for r in recs if r['sev'] == 'P4')}　"
          f"未分级 {sum(1 for r in recs if not r['sev'])}")
    print(f"SLA：响应达成 {fmt_pct(st['resp_rate'])}　恢复达成 {fmt_pct(st['rec_rate'])}　"
          f"综合 {fmt_pct(st['sla_rate'])}　超 SLA {st['over']} 项")
    print(f"时长：平均响应 {dur_cn(st['avg_resp'])}　MTTR {dur_cn(st['avg_rec'])}　"
          f"停机合计 {qty(st['down'])} 分钟　损失 {qty(st['loss'])} 元")
    print(f"MTBF：{num(mt_all['val'], 1)} 小时" + ("（估算）" if mt_all["est"] else "") +
          f"　重复发生 {len(repeats)} 组")
    print()
    rows = [[SEV_CN.get(e["sev"], e["sev"]), e["n"],
             "—" if not e["graded"] else fmt_pct(e["sla_rate"]),
             dur_cn(e["avg_resp"]), dur_cn(e["avg_rec"]), e["over"]] for e in ctx["sev_stats"]]
    print_table(["严重度", "次数", "综合达成", "平均响应", "平均恢复", "超SLA"], rows)
    print(f"\n已存：{xlsx}（明细、按设备、按原因、SLA统计、月度趋势、重复发生、超SLA）")
    print(f"已存：{md}（分析报告，含结论和建议）")
    print(f"已存：{act}（整改跟踪 {n_act} 项）")
    if any(r["recover"] is None for r in recs):
        print(f"⚠ 有 {sum(1 for r in recs if r['recover'] is None)} 条还没写恢复时间，台账没闭环；"
              f"这些按未达成算，补上再跑一次。")
    if any(not r["sev"] and r["sev_raw"] for r in recs):
        print("⚠ 有严重度认不出的记录（按未分级处理），跑 check 看是哪几行。")
    return 0


def overall_stats(recs, sla):
    graded = [r for r in recs if r["sev"]]
    both = [r for r in graded if r["sla_ok"]]
    rv = [r["resp_min"] for r in recs if r["resp_min"] is not None]
    cv = [r["rec_min"] for r in recs if r["rec_min"] is not None]
    return {
        "n": len(recs), "graded": len(graded),
        "resp_ok": sum(1 for r in graded if r["resp_ok"]),
        "rec_ok": sum(1 for r in graded if r["rec_ok"]),
        "resp_rate": sum(1 for r in graded if r["resp_ok"]) / len(graded) if graded else None,
        "rec_rate": sum(1 for r in graded if r["rec_ok"]) / len(graded) if graded else None,
        "sla_rate": len(both) / len(graded) if graded else None,
        "avg_resp": sum(rv) / len(rv) if rv else None,
        "avg_rec": sum(cv) / len(cv) if cv else None,
        "down": sum(r["down_min"] or 0 for r in recs),
        "loss": sum(r["loss"] or 0 for r in recs if r["loss"] is not None),
        "over": sum(1 for r in graded if not r["sla_ok"]),
    }


def cmd_check(a):
    sla = parse_sla(a.sla)
    issues = []

    def add(kind, level, where, msg):
        issues.append({"kind": kind, "level": level, "where": where, "msg": msg})

    f, sheetname, hrow, cols, recs = load_records(a.file, a.sheet)
    print(f"检查：{f.name}（工作表「{sheetname}」，表头第 {hrow + 1} 行，{len(recs)} 条）")
    print("认出：" + "、".join(CN[k] for k in ORDER if k in cols))
    for k in ("resp", "recover", "cause", "sev"):
        if k not in cols:
            print(f"提示：没有「{CN[k]}」列，" +
                  ("响应时长算不了" if k == "resp" else "恢复时长和 SLA 算不了" if k == "recover"
                   else "原因分布看不了" if k == "cause" else "全部按未分级处理，SLA 统计为空"))

    for x in recs:
        w = f"第 {x['row']} 行"
        tag = x["dev"] or "（无设备）"
        if x["occ"] is None:
            if x["occ_ok"]:
                add("time", "✘", w, f"{tag} 的发生时间空着：时间格式要写成 2026-11-03 09:00")
            else:
                add("time", "✘", w, f"{tag} 的发生时间认不出：时间格式要写成 2026-11-03 09:00，"
                                      f"只写 09:00 时还要有「日期」列")
        if not x["resp_ok"]:
            add("time", "✘", w, f"{tag} 的响应时间认不出：时间格式要写成 2026-11-03 09:20")
        if not x["rec_ok"]:
            add("time", "✘", w, f"{tag} 的恢复时间认不出：时间格式要写成 2026-11-03 11:00")
        if x["occ"] and x["resp"] and x["resp"] < x["occ"]:
            add("order", "✘", w, f"{tag} 的响应时间早于发生时间：响应只会在发生之后，查一下日期是不是写错")
        if x["occ"] and x["recover"] and x["recover"] < x["occ"]:
            add("order", "✘", w, f"{tag} 的恢复时间早于发生时间：恢复只会在发生之后，查一下日期是不是写错")
        if x["resp"] and x["recover"] and x["recover"] < x["resp"]:
            add("order", "✘", w, f"{tag} 的恢复时间早于响应时间：先响应后恢复，顺序倒了")
        if x["recover"] is None:
            add("unclosed", "⚠", w, f"{tag} 没写恢复时间：台账没闭环，SLA 会按未达成算；"
                                    f"还在处理的可以写预计恢复时间并加备注")
        if not x["sev_ok"]:
            add("sev", "✘", w, f"{tag} 的严重度「{x['sev_raw']}」认不出：写 P1–P4，或者 一级/二级/三级/四级、"
                                   f"严重/较重/一般/轻微")
        if not x["cause"]:
            add("cause", "⚠", w, f"{tag} 的原因分类空着：查清原因再补，不然分布和整改都没法做")
        if not x["dev"]:
            add("dev", "⚠", w, f"{tag} 没写设备或区域：按设备统计会漏掉这条")
        if not x["phen"]:
            add("phen", "⚠", w, f"{tag} 没写现象：复盘时要靠它还原现场")
        if not x["down_ok"]:
            add("num", "✘", w, f"{tag} 的停机分钟不是数字")
        if not x["loss_ok"]:
            add("num", "✘", w, f"{tag} 的损失金额不是数字")
        if x["down"] is not None and x["down"] < 0:
            add("num", "✘", w, f"{tag} 的停机分钟是负数（{num(x['down'])}）")
        if x["loss"] is not None and x["loss"] < 0:
            add("num", "✘", w, f"{tag} 的损失金额是负数（{num(x['loss'])}）")
    # 重复录入
    seen = {}
    for x in recs:
        if x["occ"] and x["dev"]:
            k = (norm(x["dev"]), norm(x["phen"]), x["occ"])
            seen.setdefault(k, []).append(x["row"])
    for k, rws in seen.items():
        if len(rws) > 1:
            add("dup", "⚠", "第 " + "、".join(str(v) for v in rws) + " 行",
                f"{k[0]} 同一时间同一现象有 {len(rws)} 条：是重复录入还是同一故障的多条工单？留一条")

    if not issues:
        print("\n没发现问题：时间都认得出、顺序对、严重度和原因都填了。")
    else:
        cur = None
        for it in issues:
            if it["kind"] != cur:
                cur = it["kind"]
                print(f"\n{it['level']} {it['where']}｜{it['msg']}")
            else:
                print(f"   {it['level']} {it['where']}｜{it['msg']}")
    nbad = sum(1 for x in issues if x["level"] == "✘")
    nwarn = sum(1 for x in issues if x["level"] == "⚠")
    print(f"\n汇总：{len(recs)} 条记录；✘ {nbad} 条，⚠ {nwarn} 条")
    if nbad:
        print("先改 ✘ 的（时间认不出、恢复早于发生、严重度认不出、数字不对），改完再 report，统计才准。")
    elif issues:
        print("只有提醒项，可以接着 report；原因和恢复时间补上，报告会更有用。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    wb = Workbook()
    ws = wb.active
    ws.title = "故障记录"
    head = ["发生时间", "设备或区域", "现象", "原因分类", "处理人", "响应时间", "恢复时间",
            "严重度", "停机分钟", "损失金额", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center")
    d = lambda m, dd, hh, mm: datetime(2026, m, dd, hh, mm)
    rows = [
        (d(9, 3, 8, 10), "空压机 1#", "压力骤降，报警停机", "设备老化", "张工", d(9, 3, 8, 22), d(9, 3, 9, 40), "P2", 90, 3000),
        (d(9, 12, 14, 0), "注塑机 A", "液压压力不稳", "液压泄漏", "李工", d(9, 12, 14, 15), d(9, 12, 16, 30), "P3", 150, 4500),
        (d(9, 20, 10, 5), "注塑机 A", "液压油位低，压力不足", "液压泄漏", "李工", d(9, 20, 10, 12), d(9, 20, 11, 50), "P3", 105, 3200),
        (d(9, 26, 21, 30), "WMS 系统", "扫码入库无响应", "软件异常", "王工", d(9, 26, 21, 38), d(9, 26, 23, 55), "P1", 145, 12000),
        (d(10, 5, 9, 15), "输送线 2#", "皮带跑偏卡料", "机械磨损", "赵工", d(10, 5, 9, 40), d(10, 5, 11, 20), "P3", 125, 2000),
        (d(10, 14, 15, 20), "配电房", "低压柜跳闸", "电气故障", "张工", d(10, 14, 15, 35), d(10, 14, 18, 10), "P1", 170, 25000),
        (d(10, 22, 3, 5), "空压机 1#", "高温报警停机", "温度过高", "张工", d(10, 22, 3, 50), d(10, 22, 6, 0), "P2", 175, 6000),
        (d(11, 2, 11, 0), "注塑机 B", "模具温控失灵", "电气故障", "李工", d(11, 2, 11, 20), d(11, 2, 13, 10), "P3", 130, 2600),
        (d(11, 9, 16, 45), "WMS 系统", "打印标签乱码", "软件异常", "王工", d(11, 9, 18, 30), d(11, 9, 19, 15), "P3", 150, 900),
        (d(11, 18, 8, 30), "输送线 2#", "皮带跑偏卡料", "机械磨损", "赵工", d(11, 18, 8, 45), d(11, 18, 10, 5), "P3", 95, 1800),
        (d(11, 24, 13, 10), "注塑机 A", "液压压力跌到下限", "液压泄漏", "李工", d(11, 24, 13, 30), d(11, 24, 15, 20), "P2", 130, 3600),
        (d(11, 30, 22, 0), "空压机 2#", "启动后异响", "轴承磨损", "张工", d(11, 30, 22, 12), None, "P2", None, None, "等备件，未恢复"),
    ]
    for i, r in enumerate(rows, 2):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j in (1, 6, 7) and isinstance(v, datetime):
                c.number_format = "yyyy-mm-dd hh:mm"
    for j, w in enumerate([17, 16, 26, 12, 8, 17, 17, 8, 10, 12, 20], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"
    p = hk.new_path(outdir / "故障记录.xlsx")
    wb.save(str(p))
    print(f"已存：{p}（12 条，2026-09 到 2026-11，7 个设备/区域、7 类原因）")
    print("这份示例故意留了几处，用来试 check 和 report 能不能看出来：")
    print("  · 注塑机 A 的「液压泄漏」在 9-12、9-20 反复出现（同设备同原因 30 天内 2 次，算重复发生）")
    print("  · 11-30 空压机 2# 没写恢复时间（未闭环，SLA 按未达成算，会进超 SLA 项）")
    print("\n接着跑：report 故障记录.xlsx　→　check 故障记录.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            can_write = "能读故障记录、能写台账和整改跟踪表"
        except Exception:  # noqa: BLE001
            can_write = "能 import，但写不了文件"
            ok = False
        print(f"openpyxl {openpyxl.__version__}：{can_write}")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import importlib
        m = importlib.import_module("hk_route")
        mod = Path(getattr(m, "__file__", ""))
        print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
        for fn in ("UserError", "new_path", "need_file", "run"):
            if not hasattr(m, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
        print(f"工程目录识别：{mod.parent.parent.name}（find / list 靠它找同目录的技能）")
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺东西，先按上面的提示处理。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="il.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("report", help="算时长、SLA、MTTR/MTBF，出台账 Excel、分析报告和整改跟踪表")
    c.add_argument("file")
    c.add_argument("--sla", help='按严重度设目标，默认 "P1=30/4;P2=120/8;P3=480/24;P4=1440/72"（响应分钟/恢复小时）')
    c.add_argument("--repeat-days", type=int, default=30, help="重复发生的时间窗，默认 30 天")
    c.add_argument("--repeat-n", type=int, default=2, help="时间窗内几次算重复，默认 2 次")
    c.add_argument("--daily-hours", type=float, default=24, help="没有运行时长列时，估算 MTBF 每天按几小时，默认 24")
    c.add_argument("--sheet")
    c.add_argument("--out-dir")

    c = s.add_parser("check", help="查时间格式、恢复早于发生、严重度认不出、原因空")
    c.add_argument("file")
    c.add_argument("--sla")
    c.add_argument("--sheet")

    c = s.add_parser("sample", help="造一份示例故障记录")
    c.add_argument("--out-dir")

    return hk.run(p, {"report": cmd_report, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
