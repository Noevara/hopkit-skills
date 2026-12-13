"""质量控制图：读检验数据表（批次/时间 + 子组号 + 样本值，或宽表每列一个样本），按子组大小自动选
Xbar-R（2–9）、I-MR（1）、Xbar-S（10 以上）控制图，算中心线和控制限，用 8 条判异规则标出异常点，
算 CP / CPK / PP / PPK 和过程能力等级，出离线 HTML 控制图、控制图数据 Excel 和改进建议 Markdown。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import math
import re
import statistics
import sys
import unicodedata
from datetime import date, datetime
from html import escape
from pathlib import Path

import hk_route as hk

DISCLAIM = ("控制图只用表里的检验数据算：控制限按子组内变异估计，过程能力按规格上下限算；"
            "异常点提示的是「去看一眼」，是不是真异常、要不要停线，以现场核实和工艺文件为准。")

HEAD_FILL = "DCE6F1"
WARN_FILL = "FFF2CC"
BAD_FILL = "F8D7DA"
OK_FILL = "E2EFDA"

FIELD_ORDER = ["batch", "sub", "value", "unit", "usl", "lsl", "target"]

FIELD_CN = {"batch": "批次/时间", "sub": "子组号", "value": "样本值", "unit": "单位",
            "usl": "规格上限", "lsl": "规格下限", "target": "目标值"}

ALIASES = {
    "batch": ("批次", "批号", "检验批", "批次号", "生产批号", "批", "时间", "日期", "检验日期",
              "生产日期", "样本时间", "取样时间", "班次"),
    "sub": ("子组号", "子组", "组号", "组别", "子组编号", "样本组", "子组序号", "组序号", "组"),
    "value": ("样本值", "测量值", "观测值", "检测值", "检验值", "测量结果", "检测结果",
              "数值", "数据", "值", "尺寸", "结果", "实测值"),
    "unit": ("单位", "计量单位", "测量单位", "单位名称"),
    "usl": ("规格上限", "上限", "USL", "上公差", "公差上限", "上限值"),
    "lsl": ("规格下限", "下限", "LSL", "下公差", "公差下限", "下限值"),
    "target": ("目标值", "中心值", "名义值", "标准值", "目标", "Target"),
}

SAMPLE_RE = re.compile(
    r"^(?:样本|样品|测量值|测量|检测值|检测|测点|子样|数值|值|sample|s|x|v)?\.?(\d+)$")

KINDS = [
    ("nan", "✘", "样本值不是数字"),
    ("empty", "✘", "样本值空着"),
    ("size", "✘", "子组大小不一致"),
    ("small", "⚠", "子组太小"),
    ("unit", "⚠", "单位缺失或不一致"),
    ("flat", "✘", "所有数据都一样，算不出控制限"),
    ("spec", "⚠", "规格上下限缺失"),
]

EXCEL_EPOCH = datetime(1899, 12, 30)
FW = str.maketrans("０１２３４５６７８９．／－：，", "0123456789./-:,")
WEEK = ("周一", "周二", "周三", "周四", "周五", "周六", "周日")

# ---- 控制图系数（GB/T 4091 / ISO 7870，n = 2…25）----
D2 = {2: 1.128, 3: 1.693, 4: 2.059, 5: 2.326, 6: 2.534, 7: 2.704, 8: 2.847, 9: 2.970,
      10: 3.078, 11: 3.173, 12: 3.258, 13: 3.336, 14: 3.407, 15: 3.472, 16: 3.532,
      17: 3.588, 18: 3.640, 19: 3.689, 20: 3.735, 21: 3.778, 22: 3.819, 23: 3.858,
      24: 3.895, 25: 3.931}
A2 = {2: 1.880, 3: 1.023, 4: 0.729, 5: 0.577, 6: 0.483, 7: 0.419, 8: 0.373, 9: 0.337,
      10: 0.308, 11: 0.285, 12: 0.266, 13: 0.249, 14: 0.235, 15: 0.223, 16: 0.212,
      17: 0.203, 18: 0.194, 19: 0.187, 20: 0.180, 21: 0.173, 22: 0.167, 23: 0.162,
      24: 0.157, 25: 0.153}
D3 = {2: 0.0, 3: 0.0, 4: 0.0, 5: 0.0, 6: 0.0, 7: 0.076, 8: 0.136, 9: 0.184,
      10: 0.223, 11: 0.256, 12: 0.283, 13: 0.307, 14: 0.328, 15: 0.347, 16: 0.363,
      17: 0.378, 18: 0.391, 19: 0.403, 20: 0.415, 21: 0.425, 22: 0.434, 23: 0.443,
      24: 0.451, 25: 0.459}
D4 = {2: 3.267, 3: 2.574, 4: 2.282, 5: 2.114, 6: 2.004, 7: 1.924, 8: 1.864, 9: 1.816,
      10: 1.777, 11: 1.744, 12: 1.717, 13: 1.693, 14: 1.672, 15: 1.653, 16: 1.637,
      17: 1.622, 18: 1.608, 19: 1.597, 20: 1.585, 21: 1.575, 22: 1.565, 23: 1.557,
      24: 1.548, 25: 1.541}
A3 = {2: 2.659, 3: 1.954, 4: 1.628, 5: 1.427, 6: 1.287, 7: 1.182, 8: 1.099, 9: 1.032,
      10: 0.975, 11: 0.927, 12: 0.886, 13: 0.850, 14: 0.817, 15: 0.789, 16: 0.763,
      17: 0.739, 18: 0.718, 19: 0.698, 20: 0.680, 21: 0.663, 22: 0.647, 23: 0.633,
      24: 0.619, 25: 0.606}
B3 = {2: 0.0, 3: 0.0, 4: 0.0, 5: 0.0, 6: 0.030, 7: 0.118, 8: 0.185, 9: 0.239,
      10: 0.284, 11: 0.321, 12: 0.354, 13: 0.382, 14: 0.406, 15: 0.428, 16: 0.448,
      17: 0.466, 18: 0.482, 19: 0.497, 20: 0.510, 21: 0.523, 22: 0.534, 23: 0.545,
      24: 0.555, 25: 0.565}
B4 = {2: 3.267, 3: 2.568, 4: 2.266, 5: 2.089, 6: 1.970, 7: 1.882, 8: 1.815, 9: 1.761,
      10: 1.716, 11: 1.679, 12: 1.646, 13: 1.618, 14: 1.594, 15: 1.572, 16: 1.552,
      17: 1.534, 18: 1.518, 19: 1.503, 20: 1.490, 21: 1.477, 22: 1.466, 23: 1.455,
      24: 1.445, 25: 1.435}
C4 = {2: 0.7979, 3: 0.8862, 4: 0.9213, 5: 0.9400, 6: 0.9515, 7: 0.9594, 8: 0.9650,
      9: 0.9693, 10: 0.9727, 11: 0.9754, 12: 0.9776, 13: 0.9794, 14: 0.9810,
      15: 0.9823, 16: 0.9835, 17: 0.9845, 18: 0.9854, 19: 0.9862, 20: 0.9869,
      21: 0.9876, 22: 0.9882, 23: 0.9887, 24: 0.9892, 25: 0.9896}

RULES = [
    (1, "1 点超出 3σ", "有单个点落在控制限以外",
     "先确认是不是测量、录入、抄错；数据没问题再查来料批次、设备、刀具、操作人。单点异常多为特殊原因，"
     "不要为了「好看」去改控制限或删数据。"),
    (2, "连续 9 点在中心线同侧", "连续 9 个点都在中心线同一侧",
     "过程均值已经偏移了。查换批、换模、换人、设备参数调整、温度或环境变化；偏移量大就停线调机。"),
    (3, "连续 6 点递增或递减", "连续 6 个点单调上升或下降",
     "典型趋势性原因：刀具磨损、模具老化、温度漂移、药液浓度变化。查趋势开始的那一炉/那一批。"),
    (4, "连续 14 点交替上下", "相邻点一个上一个下，连续 14 个",
     "常见于两台设备、两个班次、两种来料交替生产。按设备/班次/来料分层重新画图，就会现形。"),
    (5, "连续 3 点中 2 点超 2σ", "3 个点里有 2 个在同侧 2σ 以外",
     "过程开始偏移，幅度还不大。先看这一小段有没有人机料法环的变动，别等超 3σ 才动。"),
    (6, "连续 5 点中 4 点超 1σ", "5 个点里有 4 个在同侧 1σ 以外",
     "比第 5 条更早的预警。适合在批量报废之前拦下来，先核这一段的首件和参数。"),
    (7, "连续 15 点在 1σ 内", "15 个点都挤在 1σ 以内",
     "数据太整齐，反而不正常：可能是控制限算大了（混了不同产品/不同规格）、数据被修约或抄录，先核实数据真实性。"),
    (8, "连续 8 点在 1σ 外", "连续 8 个点都在 1σ 以外（两侧都算）",
     "过程波动变大，或者混了两个分布（两台设备、两批来料）。分层看，再决定是调机还是分开建图。"),
]
RULE_CN = {n: s for n, s, _, _ in RULES}

GRADES = [(1.00, "不足", "先做全检或加严检验，同时查波动来源，别急着放宽公差。"),
          (1.33, "勉强", "维持现状可以，但要盯着；还有改善空间，优先减小普通原因波动。"),
          (1.67, "充足", "保持，按现行频次抽检即可。"),
          (None, "过剩", "可以考虑放宽检验频次或公差，别让质量成本白花。")]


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
    widths = [max([dw(h)] + [dw(r[i]) if i < len(r) else 0 for r in rows]) for i, h in enumerate(head)]
    print("  ".join(pad(h, w) for h, w in zip(head, widths)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(r[i] if i < len(r) else "", w) for i, w in enumerate(widths)))


def num(x, nd=3):
    if x is None:
        return "—"
    v = round(float(x), nd)
    if v == int(v) and abs(v) < 1e15:
        return str(int(v))
    return f"{v:.{nd}f}".rstrip("0").rstrip(".")


def clip(s, n):
    s = str(s or "")
    return s if dw(s) <= n else s[:max(1, n - 1)] + "…"


def to_num(v):
    if v is None:
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        f = float(v)
        if math.isnan(f) or math.isinf(f):
            return None
        return f
    s = str(v).strip().translate(FW).replace(" ", "").replace(",", "")
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def mean(xs):
    return sum(xs) / len(xs)


def stdev(xs):
    return statistics.stdev(xs) if len(xs) > 1 else 0.0


def grade_of(cpk):
    if cpk is None:
        return ("—", "没有规格限或样本不足，不判等级")
    for lim, name, tip in GRADES:
        if lim is None or cpk < lim:
            return (name, tip)
    return ("过剩", GRADES[-1][2])


# ---------- 读表 ----------

def read_book(f, sheet=None):
    """返回 (rows, 工作表名, 全部工作表 rows 字典)"""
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
        return rows, f.name, {f.name: rows}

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
    allrows = {nm: [list(r) for r in wb[nm].iter_rows(values_only=True)] for nm in names}
    wb.close()
    best = None
    for nm, rows in allrows.items():
        hit = detect_header(rows)
        if hit and (best is None or hit[0] > best[0]):
            best = (hit[0], nm, rows, hit[1])
    if best is None:
        raise hk.UserError(no_header_msg(f.name))
    return best[2], best[1], allrows


def match_cols(cells):
    cols, samples, used = {}, [], set()
    for j, raw in enumerate(cells):
        h = norm(raw)
        if not h or j in used:
            continue
        best, bs, bl = None, 0, 0
        for field in FIELD_ORDER:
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
                if (score, len(a)) > (bs, bl):
                    best, bs, bl = field, score, len(a)
        if best and best not in cols:
            cols[best] = j
            used.add(j)
            continue
        m = SAMPLE_RE.match(h)
        if m and 1 <= int(m.group(1)) <= 100:
            samples.append((int(m.group(1)), j))
    samples.sort()
    return cols, samples


def detect_header(rows):
    best = None
    for i, r in enumerate(rows[:15]):
        cols, samples = match_cols(r)
        if "value" in cols:
            score = 10 + len(cols)
            fmt = "long"
        elif len(samples) >= 2:
            score = 6 + len(samples) * 0.5 + len(cols)
            fmt = "wide"
        else:
            continue
        if best is None or score > best[0]:
            best = (score, i, cols, samples, fmt)
    return (best[1], best[2], best[3], best[4]) if best else None


def no_header_msg(name):
    return (f"{name} 里没认出表头。两种写法都行："
            f"① 长表——「批次」「子组号」「样本值」三列，一行一个测量值；"
            f"② 宽表——每列一个样本（样本1、样本2…），一行一个子组。"
            f"没有示例表可以先跑 sample 造一份。")


def cell(r, j):
    return r[j] if j is not None and j < len(r) else None


def parse_data(rows, hrow, cols, samples, fmt):
    """返回 (子组列表, 数据问题列表)"""
    groups, index, issues = [], {}, []
    unit_col = cols.get("unit")

    def new_group(label, batch, sub, rowno):
        g = {"label": label, "batch": batch, "sub": sub, "vals": [], "unit": "", "rows": []}
        groups.append(g)
        index[label] = g
        return g

    if fmt == "long":
        for i in range(hrow + 1, len(rows)):
            r = rows[i]
            rowno = i + 1
            if not any(sval(x) for x in r):
                continue
            raw = cell(r, cols.get("value"))
            batch = sval(cell(r, cols.get("batch")))
            sub = sval(cell(r, cols.get("sub")))
            unit = sval(cell(r, unit_col)) if unit_col is not None else ""
            if batch or sub:
                label = f"{batch}-{sub}" if batch and sub else (batch or f"组{sub}")
            else:
                label = f"第{len(groups) + 1}组"
            x = to_num(raw)
            if raw is None or sval(raw) == "":
                issues.append({"kind": "empty", "row": rowno,
                               "text": f"{label} 的样本值空着", "fix": "补上实测值；还没测就别先放进来，空值会把子组均值算歪"})
                continue
            if x is None:
                issues.append({"kind": "nan", "row": rowno,
                               "text": f"{label} 的样本值写的是「{clip(sval(raw), 14)}」，不是数字",
                               "fix": "改成一个数（如 20.02）；带单位、带「约」「＜」的，把单位放到「单位」列，数值单独写"})
                continue
            g = index.get(label)
            if g is None:
                g = new_group(label, batch, sub, rowno)
            g["vals"].append(x)
            g["rows"].append(rowno)
            if unit and not g["unit"]:
                g["unit"] = unit
            if not unit and unit_col is not None:
                issues.append({"kind": "unit", "row": rowno, "text": f"{label} 没写单位",
                               "fix": "在「单位」列补上 mm、g、℃ 之类；同一张表所有行单位要一致"})
    else:
        for i in range(hrow + 1, len(rows)):
            r = rows[i]
            rowno = i + 1
            if not any(sval(x) for x in r):
                continue
            batch = sval(cell(r, cols.get("batch")))
            sub = sval(cell(r, cols.get("sub")))
            label = f"{batch}-{sub}" if batch and sub else (batch or sub or f"第{len(groups) + 1}组")
            vals, bad = [], []
            for _, j in samples:
                raw = cell(r, j)
                if raw is None or sval(raw) == "":
                    continue
                x = to_num(raw)
                if x is None:
                    bad.append((j, sval(raw)))
                else:
                    vals.append(x)
            if bad:
                cells = "、".join(f"第 {j + 1} 列「{clip(v, 10)}」" for j, v in bad)
                issues.append({"kind": "nan", "row": rowno,
                               "text": f"{label} 的{cells}不是数字",
                               "fix": "改成一个数；这一行按缺测处理，只保留能认出的样本"})
            if not vals:
                issues.append({"kind": "empty", "row": rowno,
                               "text": f"{label} 整行的样本值都是空的",
                               "fix": "补上实测值，或者删掉这一行"})
                continue
            g = new_group(label, batch, sub, rowno)
            g["vals"] = vals
            g["rows"].append(rowno)
            unit = sval(cell(r, unit_col)) if unit_col is not None else ""
            g["unit"] = unit
            if not unit:
                issues.append({"kind": "unit", "row": rowno, "text": f"{label} 没写单位",
                               "fix": "在「单位」列补上；同一张表单位要一致"})

    groups = [g for g in groups if g["vals"]]
    return groups, issues


def scan_spec(allrows, primary, hrow, cols):
    """从「规格」工作表或表头上方的标签格子里找规格上下限"""
    found = {}
    for field in ("usl", "lsl", "target"):
        j = cols.get(field)
        if j is None:
            continue
        for rows in allrows.values():
            for i in range(hrow + 1, len(rows)):
                v = to_num(cell(rows[i], j))
                if v is not None:
                    found[field] = v
                    break
            if field in found:
                break
    labels = {norm(a): f for f in ("usl", "lsl", "target") for a in ALIASES[f]}
    for nm, rows in allrows.items():
        for i, r in enumerate(rows):
            if nm == primary and i > hrow:
                continue
            for j, v in enumerate(r):
                f = labels.get(norm(v))
                if not f or f in found:
                    continue
                for k in range(j + 1, min(j + 3, len(r))):
                    x = to_num(r[k])
                    if x is not None:
                        found[f] = x
                        break
    return found.get("usl"), found.get("lsl"), found.get("target")


# ---------- 分析 ----------

def analyze(groups):
    sizes = [len(g["vals"]) for g in groups]
    n = max(sorted(set(sizes)), key=sizes.count)
    k = len(groups)
    means = [mean(g["vals"]) for g in groups]
    ranges = [max(g["vals"]) - min(g["vals"]) for g in groups]
    sds = [stdev(g["vals"]) for g in groups]
    grand = mean(means)
    nn = min(n, 25)
    out = {"k": k, "n": n, "sizes": sizes, "means": means, "ranges": ranges, "sds": sds,
           "grand": grand, "labels": [g["label"] for g in groups], "groups": groups}

    if n == 1:
        xs = [g["vals"][0] for g in groups]
        mrs = [abs(xs[i] - xs[i - 1]) for i in range(1, k)]
        mrbar = mean(mrs) if mrs else 0.0
        sigma = mrbar / D2[2] if mrbar else 0.0
        out["type"] = "I-MR"
        out["sigma"] = sigma
        out["loc"] = {"name": "I 图（单值）", "pts": xs, "labels": out["labels"], "cl": grand,
                      "ucl": grand + 3 * sigma, "lcl": grand - 3 * sigma, "bar": mrbar}
        out["disp"] = {"name": "MR 图（移动极差）", "pts": mrs, "labels": out["labels"][1:] if k > 1 else [],
                       "cl": mrbar, "ucl": D4[2] * mrbar, "lcl": 0.0, "bar": mrbar}
        out["sigma"] = sigma
        out["note"] = "子组只有 1 个值，按单值-移动极差（I-MR）算"
    elif n <= 9:
        rbar = mean(ranges)
        sigma = rbar / D2[nn] if rbar else 0.0
        out["type"] = "Xbar-R"
        out["sigma"] = sigma
        out["loc"] = {"name": "Xbar 图（子组均值）", "pts": means, "labels": out["labels"], "cl": grand,
                      "ucl": grand + A2[nn] * rbar, "lcl": grand - A2[nn] * rbar, "bar": rbar}
        out["disp"] = {"name": "R 图（子组极差）", "pts": ranges, "labels": out["labels"], "cl": rbar,
                       "ucl": D4[nn] * rbar, "lcl": D3[nn] * rbar, "bar": rbar}
    else:
        sbar = mean(sds)
        sigma = sbar / C4[nn] if sbar else 0.0
        out["type"] = "Xbar-S"
        out["sigma"] = sigma
        out["loc"] = {"name": "Xbar 图（子组均值）", "pts": means, "labels": out["labels"], "cl": grand,
                      "ucl": grand + A3[nn] * sbar, "lcl": grand - A3[nn] * sbar, "bar": sbar}
        out["disp"] = {"name": "S 图（子组标准差）", "pts": sds, "labels": out["labels"], "cl": sbar,
                       "ucl": B4[nn] * sbar, "lcl": B3[nn] * sbar, "bar": sbar}
        out["note"] = (f"子组大小 {n}，超过 9，按 Xbar-S 算" if n <= 25 else
                       f"子组大小 {n}，超过 25，系数按 n=25 近似，建议把子组控制在 4–5 个")

    if out.get("sigma", 0) <= 0:
        raise hk.UserError("所有子组的均值和极差都一样，算不出控制限：确认样本值是不是复制粘贴错了，"
                           "或者这批数据精度不够（只测到整数），换高精度量具再测。")
    if n > 25:
        out["note"] = (out.get("note") or "") + f"（子组 {n} 个值，超过 25，系数按 25 取）"
    return out


def find_violations(vals, cl, sigma, labels, chart):
    k = len(vals)
    if not sigma or k == 0:
        return [], {}
    z = [(v - cl) / sigma for v in vals]
    idx = {r: set() for r, _, _, _ in RULES}

    idx[1] |= {i for i in range(k) if abs(z[i]) > 3}
    for i in range(k - 8):
        seg = z[i:i + 9]
        if all(v > 0 for v in seg) or all(v < 0 for v in seg):
            idx[2] |= set(range(i, i + 9))
    for i in range(k - 5):
        seg = z[i:i + 6]
        if all(seg[j + 1] > seg[j] for j in range(5)) or all(seg[j + 1] < seg[j] for j in range(5)):
            idx[3] |= set(range(i, i + 6))
    for i in range(k - 13):
        d = [z[i + j + 1] - z[i + j] for j in range(13)]
        if all(x != 0 for x in d) and all((d[j] > 0) != (d[j + 1] > 0) for j in range(12)):
            idx[4] |= set(range(i, i + 14))
    for i in range(k - 2):
        seg = z[i:i + 3]
        if sum(1 for v in seg if v > 2) >= 2 or sum(1 for v in seg if v < -2) >= 2:
            idx[5] |= set(range(i, i + 3))
    for i in range(k - 4):
        seg = z[i:i + 5]
        if sum(1 for v in seg if v > 1) >= 4 or sum(1 for v in seg if v < -1) >= 4:
            idx[6] |= set(range(i, i + 5))
    for i in range(k - 14):
        if all(abs(v) < 1 for v in z[i:i + 15]):
            idx[7] |= set(range(i, i + 15))
    for i in range(k - 7):
        if all(abs(v) > 1 for v in z[i:i + 8]):
            idx[8] |= set(range(i, i + 8))

    hits, out = {}, []
    for r in sorted(idx):
        runs = []
        for i in sorted(idx[r]):
            if runs and i == runs[-1][-1] + 1:
                runs[-1].append(i)
            else:
                runs.append([i])
        for run in runs:
            hits.setdefault(r, 0)
            hits[r] += 1
            out.append({"chart": chart, "rule": r, "idx": run,
                        "start": labels[run[0]], "end": labels[run[-1]],
                        "points": "、".join(labels[i] for i in run[:8]) + ("…" if len(run) > 8 else ""),
                        "count": len(run), "z": max(abs(z[i]) for i in run)})
    hit_map = {}
    for rec in out:
        for i in rec["idx"]:
            hit_map.setdefault(i, set()).add(rec["rule"])
    return out, hit_map


def capability(grand, sigma_w, allvals, usl, lsl):
    cap = {"usl": usl, "lsl": lsl, "mean": grand, "sigma_w": sigma_w,
           "sigma_o": stdev(allvals) if len(allvals) > 1 else None}
    so = cap["sigma_o"]
    cap["cp"] = ((usl - lsl) / (6 * sigma_w)) if (usl is not None and lsl is not None) else None
    cap["pp"] = ((usl - lsl) / (6 * so)) if (usl is not None and lsl is not None and so) else None
    cap["cpu"] = ((usl - grand) / (3 * sigma_w)) if usl is not None else None
    cap["cpl"] = ((grand - lsl) / (3 * sigma_w)) if lsl is not None else None
    cap["cpk"] = min([x for x in (cap["cpu"], cap["cpl"]) if x is not None]) if (cap["cpu"] is not None or cap["cpl"] is not None) else None
    cap["ppu"] = ((usl - grand) / (3 * so)) if (usl is not None and so) else None
    cap["ppl"] = ((grand - lsl) / (3 * so)) if (lsl is not None and so) else None
    cap["ppk"] = min([x for x in (cap["ppu"], cap["ppl"]) if x is not None]) if (cap["ppu"] is not None or cap["ppl"] is not None) else None
    cap["grade"], cap["grade_tip"] = grade_of(cap["cpk"])
    return cap


# ---------- 检查 ----------

def audit(groups, sizes, issues, spec, n):
    out = list(issues)
    uniq = sorted(set(sizes))
    if len(uniq) > 1:
        detail = "、".join(f"{g['label']} 有 {len(g['vals'])} 个" for g in groups[:8])
        out.append({"kind": "size", "row": None,
                    "text": f"子组大小不一致：{detail}（共 {len(groups)} 个子组，" +
                            "、".join(f"{s} 个值的有 {sizes.count(s)} 组" for s in uniq) + "）",
                    "fix": "控制图要求同一个子组大小；多测的删掉、少测的补齐，或者按子组大小分开建图"})
    one = [g for g in groups if len(g["vals"]) == 1]
    if one and n > 1:
        rows = "、".join(g["label"] for g in one[:6])
        out.append({"kind": "small", "row": None,
                    "text": f"{len(one)} 个子组只有 1 个值：{rows}",
                    "fix": "子组里至少 2 个值才能看组内波动；补齐同一子组的重复测量，补不了就把它们单独按 I-MR 处理"})
    if len(groups) < 15:
        out.append({"kind": "small", "row": None,
                    "text": f"子组数只有 {len(groups)} 个，控制限不稳",
                    "fix": "一般要 15 个以上子组才定得住控制限，20–25 个最稳；先按现有数据看趋势，定稿前再攒几批"})
    if not any(g.get("unit") for g in groups):
        out.append({"kind": "unit", "row": None,
                    "text": "整张表都没有单位",
                    "fix": "在表头或「单位」列写上 mm、g、℃ 之类；控制图纵轴和报告都要用"})
    else:
        units = sorted({g["unit"] for g in groups if g.get("unit")})
        if len(units) > 1:
            out.append({"kind": "unit", "row": None,
                        "text": "单位不统一：" + "、".join(units),
                        "fix": "换算成同一个单位再算，不然均值和极差没有意义"})
    vals = [v for g in groups for v in g["vals"]]
    if len(set(vals)) <= 1 and vals:
        out.append({"kind": "flat", "row": None, "text": "所有样本值完全一样",
                    "fix": "确认是不是复制粘贴错了；确实一样的话，控制图算不出控制限，也没有信息量"})
    if spec.get("usl") is None or spec.get("lsl") is None:
        missing = "、".join(name for name, key in (("规格上限", "usl"), ("规格下限", "lsl"))
                           if spec.get(key) is None)
        out.append({"kind": "spec", "row": None, "text": f"没找到{missing}，算不了 CP/CPK",
                    "fix": "在表里加一列「规格上限」「规格下限」，或者加一张「规格」工作表，"
                           "跑命令时也可以加 --usl 20.10 --lsl 19.90"})
    return out


def kind_level(kind):
    return dict((k, lv) for k, lv, _ in KINDS).get(kind, "✘")


def kind_label(kind):
    return dict((k, s) for k, _, s in KINDS).get(kind, kind)


def print_issues(issues, limit=8):
    for key, lv, label in KINDS:
        items = [i for i in issues if i["kind"] == key]
        if not items:
            continue
        print(f"\n{lv} {label}（{len(items)} 条）")
        for it in items[:limit]:
            where = f"第 {it['row']} 行｜" if it.get("row") else ""
            print(f"  · {where}{it['text']}")
            print(f"      → {it['fix']}")
        if len(items) > limit:
            print(f"  …另有 {len(items) - limit} 条，改完这几条重跑一遍")


def issue_count(issues):
    return (sum(1 for i in issues if kind_level(i["kind"]) == "✘"),
            sum(1 for i in issues if kind_level(i["kind"]) == "⚠"))


# ---------- 输入 ----------

def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    rows, sheet, allrows = read_book(f, getattr(a, "sheet", None))
    hit = detect_header(rows)
    if not hit:
        raise hk.UserError(no_header_msg(f.name))
    hrow, cols, samples, fmt = hit
    groups, issues = parse_data(rows, hrow, cols, samples, fmt)
    usl, lsl, target = scan_spec(allrows, sheet, hrow, cols)
    if getattr(a, "usl", None) is not None:
        usl = a.usl
    if getattr(a, "lsl", None) is not None:
        lsl = a.lsl
    if getattr(a, "target", None) is not None:
        target = a.target
    if not groups:
        raise hk.UserError(f"{f.name} 里没有可用的样本值：检查「样本值」列是不是空的，或者先跑 sample 造一份示例")
    sizes = [len(g["vals"]) for g in groups]
    found = {"usl": usl, "lsl": lsl, "target": target}
    issues = audit(groups, sizes, issues, found, max(sorted(set(sizes)), key=sizes.count))
    meta = {"file": f, "sheet": sheet, "rows": rows, "hrow": hrow, "cols": cols,
            "samples": samples, "fmt": fmt, "allrows": allrows, "spec": found}
    return meta, groups, issues


def context(meta, groups, issues):
    info = analyze(groups)
    allvals = [v for g in groups for v in g["vals"]]
    cap = capability(info["grand"], info["sigma"], allvals, meta["spec"]["usl"], meta["spec"]["lsl"])
    if cap["cpk"] is None:
        cap["grade"], cap["grade_tip"] = grade_of(None)
    viol, hit_map = [], {}
    loc_name = "Xbar" if info["type"].startswith("Xbar") else "I"
    disp_name = {"Xbar-R": "R", "Xbar-S": "S", "I-MR": "MR"}[info["type"]]
    for key, chart in (("loc", loc_name), ("disp", disp_name)):
        v, h = find_violations(info[key]["pts"], info[key]["cl"],
                               (info[key]["ucl"] - info[key]["cl"]) / 3, info[key]["labels"], chart)
        viol += v
        if key == "loc":
            hit_map = h
    return {"info": info, "cap": cap, "viol": viol, "hit_map": hit_map, "allvals": allvals,
            "issues": issues, "meta": meta}


def summary_lines(ctx):
    info, cap, meta = ctx["info"], ctx["cap"], ctx["meta"]
    out = [f"数据：{meta['file'].name}（工作表「{meta['sheet']}」）",
           f"子组：{info['k']} 个，子组大小 {info['n']}"
           + ("（不一致，按最多的算）" if len(set(info["sizes"])) > 1 else ""),
           f"图型：{info['type']}" + (f"　{info['note']}" if info.get("note") else ""),
           f"Xbar 中心线 {num(info['loc']['cl'])}，控制限 {num(info['loc']['lcl'])} ～ {num(info['loc']['ucl'])}",
           f"{info['disp']['name']} 中心线 {num(info['disp']['cl'])}，"
           f"控制限 {num(info['disp']['lcl'])} ～ {num(info['disp']['ucl'])}"]
    if cap["cpk"] is not None:
        out.append(f"过程能力：CPK {num(cap['cpk'], 2)}（{cap['grade']}）"
                   + (f"，CP {num(cap['cp'], 2)}" if cap["cp"] is not None else ""))
    else:
        out.append("过程能力：没有规格上下限，没算 CP/CPK")
    return out


# ---------- 命令 ----------

def cmd_check(a):
    meta, groups, issues = load(a)
    nbad, nwarn = issue_count(issues)
    print(f"数据检查：{meta['file'].name}（工作表「{meta['sheet']}」）")
    sizes = [len(g["vals"]) for g in groups]
    n = max(sorted(set(sizes)), key=sizes.count)
    size_txt = str(n) if len(set(sizes)) == 1 else f"{min(sizes)}–{max(sizes)}（不一致，按 {n} 算）"
    print(f"读到 {len(groups)} 个子组，子组大小 {size_txt}，样本值 {sum(sizes)} 个")
    print("认出：" + "、".join(FIELD_CN[k] for k in FIELD_ORDER if k in meta["cols"]))
    if meta["spec"]["usl"] is not None or meta["spec"]["lsl"] is not None:
        print(f"规格：下限 {num(meta['spec']['lsl'])}、上限 {num(meta['spec']['usl'])}"
              + (f"、目标 {num(meta['spec']['target'])}" if meta["spec"]["target"] is not None else ""))
    if not nbad and not nwarn:
        print("\n没查出问题：样本值都是数字、子组大小一致、单位齐、规格限齐，可以直接出图。")
    else:
        print(f"\n✘ {nbad} 条、⚠ {nwarn} 条：")
        print_issues(issues)
        print("\n改完重跑一次 check，再出图和报告。")
    return 0


def cmd_chart(a):
    meta, groups, issues = load(a)
    ctx = context(meta, groups, issues)
    info, cap, viol = ctx["info"], ctx["cap"], ctx["viol"]
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()

    print(f"读表：{meta['file'].name}（工作表「{meta['sheet']}」）")
    for line in summary_lines(ctx)[1:]:
        print(line)

    if viol:
        nloc = len({i for v in viol if v["chart"] in ("Xbar", "I") for i in v["idx"]})
        print(f"\n判异：{len(viol)} 段命中（均值图 {nloc} 个点在异常区间）")
        print_table(["图", "规则", "子组范围", "点数", "最大偏离"],
                    [[v["chart"], f"{v['rule']} {RULE_CN[v['rule']]}",
                      f"{v['start']}～{v['end']}" if v["start"] != v["end"] else v["start"],
                      str(v["count"]), f"{v['z']:.1f}σ"] for v in viol[:12]])
        if len(viol) > 12:
            print(f"  …另有 {len(viol) - 12} 段，全部在「判异明细」表和 HTML 里")
    else:
        print("\n判异：8 条规则都没命中，过程受控。")

    nbad, nwarn = issue_count(issues)
    if nbad or nwarn:
        print(f"\n数据问题：✘ {nbad} 条、⚠ {nwarn} 条（先跑 check 看怎么改，改完再出一遍）")

    html = hk.new_path(outdir / "控制图.html")
    xlsx = hk.new_path(outdir / "控制图数据.xlsx")
    md = hk.new_path(outdir / "改进建议.md")
    html.write_text(build_html(ctx), encoding="utf-8")
    write_xlsx(xlsx, ctx)
    md.write_text(build_md(ctx), encoding="utf-8")

    print("\n已生成：")
    print(f"  {html}（离线单文件，浏览器直接打开，控制限和异常点标色）")
    print(f"  {xlsx}（子组数据、判异明细、能力指数、控制限、未纳入数据）")
    print(f"  {md}（按命中的规则说可能原因和下一步）")
    if viol:
        print("\n下一步：先按「判异明细」逐条核实异常点，再决定停线、调机还是加严检验；"
              "不要为了图好看去删点或改控制限。")
    print("\n" + DISCLAIM)
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()

    wig = [0.006, -0.004, 0.010, -0.002, 0.002, -0.008, 0.008, -0.006, 0.004, -0.010]
    shift = {7, 8, 9, 10, 11, 12, 13, 14, 15}          # 第 7–15 组整体偏高，做连续 9 点同侧
    groups = []
    for i in range(1, 21):
        vals = []
        for j in range(4):
            v = 20.000 + (0.021 if i in shift else 0.0) + wig[(i * 4 + j) % len(wig)]
            if i == 17 and j == 1:
                v = 20.310                              # 单个测量值异常，Xbar 和 R 图都会报警
            vals.append(round(v, 3))
        bi, si = (i - 1) // 4 + 1, (i - 1) % 4 + 1
        groups.append((f"B{bi:02d}", f"2026-11-{2 + (bi - 1) * 2:02d}", f"G{si}", vals))

    wb = Workbook()
    ws = wb.active
    ws.title = "检验数据"
    head = ["批次", "检验日期", "子组号", "样本值", "单位"]
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center")
    r = 2
    for batch, day, sub, vals in groups:
        for v in vals:
            ws.cell(r, 1, batch)
            ws.cell(r, 2, day)
            ws.cell(r, 3, sub)
            ws.cell(r, 4, v).number_format = "0.000"
            ws.cell(r, 5, "mm")
            r += 1
    for j, w in enumerate([12, 12, 10, 10, 8], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"

    ws2 = wb.create_sheet("规格")
    ws2["A1"] = "规格上限"
    ws2["B1"] = 20.10
    ws2["A2"] = "规格下限"
    ws2["B2"] = 19.90
    ws2["A3"] = "目标值"
    ws2["B3"] = 20.00
    ws2["A4"] = "说明"
    ws2["B4"] = "轴径（mm），只是示例；换成你自己的规格"
    ws2.column_dimensions["A"].width = 12
    ws2.column_dimensions["B"].width = 36

    xlsx = hk.new_path(outdir / "检验数据.xlsx")
    wb.save(str(xlsx))
    print(f"已存：{xlsx}（5 个批次 × 4 个子组 × 4 个样本 = 80 个测量值，长表格式）")
    print("工作表「检验数据」是批次、检验日期、子组号、样本值、单位；「规格」放规格上限 20.10、下限 19.90。")
    print("这份示例故意留了两处异常，用来试判异规则：")
    print("  · 第 7–15 组整体偏高 0.021 mm（连续 9 点在中心线同侧，命中第 2 条规则）")
    print("  · 第 17 组第 2 个样本写成 20.310（超出 3σ，命中第 1 条；R 图同时报警）")
    print("\n接着跑：check 检验数据.xlsx　→　chart 检验数据.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        from openpyxl import Workbook
        try:
            Workbook()
            print(f"openpyxl {openpyxl.__version__}：能读检验数据，能写控制图数据 Excel")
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
        for fn in ("UserError", "new_path", "need_file", "run"):
            if not hasattr(m, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
        print(f"工程目录识别：{mod.parent.parent.name}（find / list 靠它找同目录的技能）")
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    print("控制图 HTML 是内联 SVG，不用联网、不用浏览器插件，也不需要装绘图库。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺东西，先按上面的提示处理。"))
    return 0 if ok else 2


# ---------- HTML ----------

CSS = """
:root { --ink:#1f2d3d; --dim:#5b6b7b; --line:#e3e8ec; --accent:#1f6f8b; --red:#c0392b; --amber:#d68910; }
* { box-sizing: border-box; }
body { margin:0; padding:32px 28px 56px; background:#f6f8fa; color:var(--ink);
  font: 14px/1.6 -apple-system, "PingFang SC", "Microsoft YaHei", "Segoe UI", sans-serif; }
.wrap { max-width: 1040px; margin: 0 auto; }
h1 { font-size: 22px; margin: 0 0 4px; letter-spacing: .5px; }
h2 { font-size: 16px; margin: 34px 0 12px; padding-left: 10px; border-left: 4px solid var(--accent); }
.sub { color: var(--dim); font-size: 13px; margin-bottom: 22px; }
.cards { display:flex; flex-wrap:wrap; gap:12px; margin: 18px 0 6px; }
.card { background:#fff; border:1px solid var(--line); border-radius:10px; padding:12px 16px; min-width:150px; flex:1 1 150px; }
.card .k { color:var(--dim); font-size:12px; }
.card .v { font-size:20px; font-weight:600; margin-top:2px; }
.card .v small { font-size:12px; font-weight:400; color:var(--dim); }
.panel { background:#fff; border:1px solid var(--line); border-radius:12px; padding:14px 12px 8px; margin-bottom:14px; }
.cap { color:var(--dim); font-size:12.5px; padding: 0 8px 8px; }
table { width:100%; border-collapse: collapse; background:#fff; border:1px solid var(--line); border-radius:10px; overflow:hidden; }
th, td { padding: 8px 10px; border-bottom:1px solid var(--line); text-align:left; font-size:13px; vertical-align:top; }
th { background:#eef3f6; font-weight:600; color:#33475b; }
tr:last-child td { border-bottom:none; }
td.n, th.n { text-align:right; font-variant-numeric: tabular-nums; }
.bad { color:var(--red); font-weight:600; }
.warn { color:var(--amber); font-weight:600; }
.ok { color:#217a4b; font-weight:600; }
.tag { display:inline-block; padding:1px 7px; border-radius:20px; font-size:12px; background:#eef3f6; color:#33475b; }
.note { background:#fff; border:1px solid var(--line); border-left:4px solid var(--amber); border-radius:8px; padding:10px 14px; color:#4a3a15; font-size:13px; }
ul { margin: 6px 0 6px 18px; padding:0; }
li { margin: 3px 0; }
.foot { margin-top:34px; color:var(--dim); font-size:12px; border-top:1px dashed var(--line); padding-top:12px; }
"""


def fmt_y(v, span):
    nd = 3 if span < 0.5 else (2 if span < 10 else 1)
    return f"{v:.{nd}f}"


def svg_panel(panel, hit_map, unit, bands=False):
    pts, labels = panel["pts"], panel["labels"]
    cl, ucl, lcl = panel["cl"], panel["ucl"], panel["lcl"]
    k = len(pts)
    W, H = 960, 300
    ml, mr, mt, mb = 76, 30, 40, 46
    pw, ph = W - ml - mr, H - mt - mb
    ys = list(pts) + [ucl, lcl]
    lo, hi = min(ys), max(ys)
    if hi - lo < 1e-9:
        hi = lo + 1.0
    pad = (hi - lo) * 0.12
    lo -= pad
    hi += pad
    if lcl <= 0 and lo < 0:
        lo = 0.0
    span = hi - lo

    def X(i):
        return ml + pw * ((i + 0.5) / k) if k else ml + pw / 2

    def Y(v):
        return mt + ph * (hi - v) / span

    out = [f'<svg viewBox="0 0 {W} {H}" width="100%" role="img" '
           f'aria-label="{escape(panel["name"])}">']
    out.append(f'<rect x="0" y="0" width="{W}" height="{H}" fill="#ffffff"/>')
    if bands:
        sigma = (ucl - cl) / 3
        for m, col in ((2, "#fdf3e3"), (1, "#eef6f2")):
            y1, y2 = Y(cl + m * sigma), Y(cl - m * sigma)
            if y2 > y1:
                out.append(f'<rect x="{ml}" y="{y1:.1f}" width="{pw}" height="{y2 - y1:.1f}" fill="{col}"/>')
    for t in range(6):
        v = lo + span * t / 5
        y = Y(v)
        out.append(f'<line x1="{ml}" y1="{y:.1f}" x2="{ml + pw}" y2="{y:.1f}" stroke="#e8edf1" stroke-width="1"/>')
        out.append(f'<text x="{ml - 8}" y="{y + 4:.1f}" font-size="11" fill="#7a8a99" text-anchor="end">'
                   f'{fmt_y(v, span)}</text>')
    for v, col, dash, lab in ((ucl, "#c0392b", "6 4", "UCL"), (cl, "#2c3e50", "0", "CL"),
                              (lcl, "#c0392b", "6 4", "LCL")):
        y = Y(v)
        out.append(f'<line x1="{ml}" y1="{y:.1f}" x2="{ml + pw}" y2="{y:.1f}" stroke="{col}" '
                   f'stroke-width="{1.6 if lab == "CL" else 1.3}" stroke-dasharray="{dash}"/>')
        out.append(f'<text x="{ml + 4}" y="{y - 5:.1f}" font-size="11" fill="{col}">'
                   f'{lab} {fmt_y(v, span)}</text>')
    if k > 1:
        poly = " ".join(f"{X(i):.1f},{Y(pts[i]):.1f}" for i in range(k))
        out.append(f'<polyline points="{poly}" fill="none" stroke="#9fb2bf" stroke-width="1.1"/>')
    for i, v in enumerate(pts):
        rules = hit_map.get(i, set())
        x, y = X(i), Y(v)
        tip = f'第 {i + 1} 点 {escape(labels[i] if i < len(labels) else "")}：{fmt_y(v, span)}'
        if rules:
            tip += "　命中规则 " + "、".join(str(r) for r in sorted(rules))
        if 1 in rules:
            out.append(f'<g><title>{tip}</title><circle cx="{x:.1f}" cy="{y:.1f}" r="5.2" fill="#c0392b" '
                       f'stroke="#ffffff" stroke-width="1.4"/></g>')
        elif rules:
            out.append(f'<g><title>{tip}</title><polygon points="{x:.1f},{y - 6:.1f} {x - 5.6:.1f},{y + 4:.1f} '
                       f'{x + 5.6:.1f},{y + 4:.1f}" fill="#d68910" stroke="#ffffff" stroke-width="1"/></g>')
        else:
            out.append(f'<g><title>{tip}</title><circle cx="{x:.1f}" cy="{y:.1f}" r="3.4" '
                       f'fill="#1f6f8b"/></g>')
    step = max(1, math.ceil(k / 13))
    for i in range(k):
        if i % step and i != k - 1:
            continue
        lab = labels[i] if i < len(labels) else str(i + 1)
        out.append(f'<text x="{X(i):.1f}" y="{mt + ph + 18}" font-size="10" fill="#7a8a99" '
                   f'text-anchor="end" transform="rotate(-28 {X(i):.1f} {mt + ph + 18})">'
                   f'{escape(clip(lab, 12))}</text>')
    title = escape(panel["name"]) + (f"（单位：{escape(unit)}）" if unit else "")
    out.append(f'<text x="{ml}" y="22" font-size="13" font-weight="600" fill="#1f2d3d">{title}</text>')
    legend = (("#1f6f8b", "正常", "o"), ("#d68910", "命中 2–8 号", "t"), ("#c0392b", "超出 3σ", "o"))
    widths = [dw(lab) * 5.8 + 18 for _, lab, _ in legend]
    x = ml + pw - sum(widths)
    for (col, lab, shape), w in zip(legend, widths):
        cy = 16
        if shape == "o":
            out.append(f'<circle cx="{x}" cy="{cy}" r="4" fill="{col}"/>')
        else:
            out.append(f'<polygon points="{x},{cy - 6} {x - 5},{cy + 5} {x + 5},{cy + 5}" fill="{col}"/>')
        out.append(f'<text x="{x + 9}" y="{cy + 4}" font-size="10.5" fill="#5b6b7b">{lab}</text>')
        x += w
    out.append("</svg>")
    return "\n".join(out)


def build_html(ctx):
    meta, info, cap, viol = ctx["meta"], ctx["info"], ctx["cap"], ctx["viol"]
    unit = next((g["unit"] for g in info["groups"] if g.get("unit")), "")
    hit_loc = {}
    for rec in viol:
        if rec["chart"] in ("Xbar", "I"):
            for i in rec["idx"]:
                hit_loc.setdefault(i, set()).add(rec["rule"])
    hit_disp = {}
    for rec in viol:
        if rec["chart"] not in ("Xbar", "I"):
            for i in rec["idx"]:
                hit_disp.setdefault(i, set()).add(rec["rule"])

    cards = [("图型", info["type"]), ("子组数", str(info["k"])), ("子组大小", str(info["n"])),
             ("判异段数", str(len(viol))),
             ("CPK", num(cap["cpk"], 2) + (f" <small>{escape(cap['grade'])}</small>" if cap["cpk"] is not None else ""))]
    html = [f'<!DOCTYPE html><html lang="zh-CN"><head><meta charset="utf-8">'
            f'<meta name="viewport" content="width=device-width, initial-scale=1">'
            f'<title>控制图 · {escape(meta["file"].stem)}</title><style>{CSS}</style></head><body><div class="wrap">']
    html.append(f'<h1>质量控制图 · {escape(meta["file"].stem)}</h1>')
    html.append(f'<div class="sub">数据源：{escape(meta["file"].name)}（工作表「{escape(meta["sheet"])}」）'
                f'　生成时间：{datetime.now():%Y-%m-%d %H:%M}</div>')
    html.append('<div class="cards">')
    for k, v in cards:
        html.append(f'<div class="card"><div class="k">{k}</div><div class="v">{v}</div></div>')
    html.append("</div>")
    if cap["cpk"] is not None:
        html.append(f'<div class="note" style="border-left-color:#1f6f8b">过程能力 {escape(cap["grade"])}：'
                    f'CPK {num(cap["cpk"], 2)}，{escape(cap["grade_tip"])}</div>')
        if cap["ppk"] is not None and cap["cpk"] - cap["ppk"] > 0.3:
            html.append(f'<div class="note">CPK {num(cap["cpk"], 2)} 比 PPK {num(cap["ppk"], 2)} 高得多：'
                        f'CPK 只看组内波动，把批与批之间的偏移算进长期波动，能力就下来了。'
                        f'先处理上面列出的偏移段和异常点，再谈过程能力。</div>')
    else:
        html.append('<div class="note">表里没给规格上下限，只画控制图，没算 CP/CPK。要算能力，'
                    '加「规格上限」「规格下限」两列或跑命令时加 --usl / --lsl。</div>')

    for key, hits in (("loc", hit_loc), ("disp", hit_disp)):
        panel = info[key]
        html.append('<div class="panel">')
        html.append(svg_panel(panel, hits, unit, bands=(key == "loc")))
        html.append(f'<div class="cap">{escape(panel["name"])}：CL {num(panel["cl"])}，'
                    f'UCL {num(panel["ucl"])}，LCL {num(panel["lcl"])}；'
                    f'本图命中 {sum(1 for r in viol if (r["chart"] in ("Xbar", "I")) == (key == "loc"))} 段异常。</div>')
        html.append("</div>")

    html.append("<h2>判异明细</h2>")
    if viol:
        html.append('<table><tr><th>图</th><th>规则</th><th>子组范围</th><th class="n">点数</th>'
                    '<th class="n">最大偏离</th><th>怎么处理</th></tr>')
        for rec in viol:
            advice = dict((n, a) for n, _, _, a in RULES)[rec["rule"]]
            cls = "bad" if rec["rule"] == 1 else "warn"
            rng = rec["start"] if rec["start"] == rec["end"] else f'{rec["start"]} ～ {rec["end"]}'
            html.append(f'<tr><td>{escape(rec["chart"])}</td><td class="{cls}">{rec["rule"]} '
                        f'{escape(RULE_CN[rec["rule"]])}</td><td>{escape(rng)}</td>'
                        f'<td class="n">{rec["count"]}</td><td class="n">{rec["z"]:.1f}σ</td>'
                        f'<td>{escape(advice)}</td></tr>')
        html.append("</table>")
    else:
        html.append('<p class="ok">8 条判异规则都没有命中，过程受控。</p>')

    html.append("<h2>8 条判异规则</h2><table><tr><th class=\"n\">编号</th><th>规则</th><th>本轮</th><th>说明</th></tr>")
    for n, short, desc, _ in RULES:
        seg = sum(1 for r in viol if r["rule"] == n)
        hit = f'<span class="warn">命中 {seg} 段</span>' if seg else '<span class="ok">未命中</span>'
        html.append(f'<tr><td class="n">{n}</td><td>{escape(short)}</td><td>{hit}</td><td>{escape(desc)}</td></tr>')
    html.append("</table>")

    html.append("<h2>过程能力</h2>")
    if cap["cpk"] is not None or cap["cp"] is not None:
        rows = []
        for name, key, note in (("CP", "cp", "潜在能力，只看组内波动"), ("CPK", "cpk", "实际能力，兼看偏离中心"),
                                ("PP", "pp", "整体能力，看全部数据的波动"), ("PPK", "ppk", "长期实际能力")):
            v = cap.get(key)
            cls = "ok" if (v is not None and v >= 1.33) else ("warn" if (v is not None and v >= 1.0) else "bad")
            rows.append(f'<tr><td>{name}</td><td class="n {cls}">{num(v, 2)}</td><td>{escape(note)}</td></tr>')
        html.append("<table><tr><th>指标</th><th class=\"n\">数值</th><th>说明</th></tr>" + "".join(rows))
        html.append(f'<tr><td>过程能力等级</td><td class="n">{escape(cap["grade"])}</td>'
                    f'<td>{escape(cap["grade_tip"])}</td></tr>')
        html.append(f'<tr><td>规格 / 均值</td><td class="n">—</td><td>下限 {num(cap["lsl"])}，'
                    f'上限 {num(cap["usl"])}，均值 {num(cap["mean"])}</td></tr></table>')
        html.append('<p class="cap">等级口径：CPK &lt; 1 不足，1–1.33 勉强，1.33–1.67 充足，&gt; 1.67 过剩。</p>')
    else:
        html.append('<p class="cap">没有规格上下限，未计算过程能力。</p>')

    html.append(f'<div class="foot">{escape(DISCLAIM)}<br>本文件是离线单文件，图表为内联 SVG，'
                f'不引用外部资源、不联网；用浏览器直接打开或转发都可以。</div>')
    html.append("</div></body></html>")
    return "\n".join(html)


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
    ws.row_dimensions[row].height = 28


def write_xlsx(path, ctx):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    info, cap, viol, meta = ctx["info"], ctx["cap"], ctx["viol"], ctx["meta"]
    wb = Workbook()

    ws = wb.active
    ws.title = "控制限"
    sheet_head(ws, ["图", "中心线 CL", "上限 UCL", "下限 LCL", "系数/公式"], [22, 14, 14, 14, 46])
    r = 2
    if info["type"] == "I-MR":
        formulas = [("I 图（单值）", "Xbar ± 3 × MRbar / 1.128"),
                    ("MR 图（移动极差）", "MRbar，UCL = 3.267 × MRbar，LCL = 0")]
    elif info["type"] == "Xbar-R":
        formulas = [("Xbar 图（子组均值）", f"Xbarbar ± A2({info['n']}) × Rbar"),
                    ("R 图（子组极差）", f"Rbar，UCL = D4({info['n']}) × Rbar，LCL = D3({info['n']}) × Rbar")]
    else:
        formulas = [("Xbar 图（子组均值）", f"Xbarbar ± A3({info['n']}) × Sbar"),
                    ("S 图（子组标准差）", f"Sbar，UCL = B4({info['n']}) × Sbar，LCL = B3({info['n']}) × Sbar")]
    for key, (name, formula) in zip(("loc", "disp"), formulas):
        p = info[key]
        ws.cell(r, 1, name)
        ws.cell(r, 2, round(p["cl"], 6))
        ws.cell(r, 3, round(p["ucl"], 6))
        ws.cell(r, 4, round(p["lcl"], 6))
        ws.cell(r, 5, formula)
        r += 1
    ws.cell(r + 1, 1, "子组数").font = Font(bold=True)
    ws.cell(r + 1, 2, info["k"])
    ws.cell(r + 2, 1, "子组大小").font = Font(bold=True)
    ws.cell(r + 2, 2, info["n"])
    ws.cell(r + 3, 1, "组内标准差 σ").font = Font(bold=True)
    ws.cell(r + 3, 2, round(info["sigma"], 6))
    ws.cell(r + 4, 1, "说明").font = Font(bold=True)
    ws.cell(r + 4, 2, info.get("note", ""))

    ws = wb.create_sheet("子组数据")
    ncol = max((len(g["vals"]) for g in info["groups"]), default=0)
    head = ["序号", "批次", "子组号", "样本数"] + [f"样本{j}" for j in range(1, ncol + 1)] + \
           ["均值", "极差 R", "标准差 S", "异常", "命中规则"]
    sheet_head(ws, head, [6, 12, 10, 8] + [9] * ncol + [10, 10, 10, 8, 22])
    hit_by = {}
    for rec in viol:
        if rec["chart"] in ("Xbar", "I"):
            for i in rec["idx"]:
                hit_by.setdefault(i, set()).add(rec["rule"])
    for i, g in enumerate(info["groups"], 1):
        row = i + 1
        ws.cell(row, 1, i)
        ws.cell(row, 2, g["batch"])
        ws.cell(row, 3, g["sub"])
        ws.cell(row, 4, len(g["vals"]))
        for j, v in enumerate(g["vals"], 1):
            ws.cell(row, 4 + j, round(v, 6))
        ws.cell(row, 5 + ncol, round(mean(g["vals"]), 6))
        ws.cell(row, 6 + ncol, round(max(g["vals"]) - min(g["vals"]), 6))
        ws.cell(row, 7 + ncol, round(stdev(g["vals"]), 6))
        rules = hit_by.get(i - 1, set())
        ws.cell(row, 8 + ncol, "异常" if rules else "")
        ws.cell(row, 9 + ncol, "、".join(str(x) for x in sorted(rules)))
        if rules:
            for j in range(1, 10 + ncol):
                ws.cell(row, j).fill = PatternFill("solid", fgColor=BAD_FILL if 1 in rules else WARN_FILL)
    ws.freeze_panes = "A2"

    ws = wb.create_sheet("判异明细")
    sheet_head(ws, ["图", "规则号", "规则", "子组起", "子组止", "点数", "最大偏离(σ)", "涉及点", "怎么处理"],
               [10, 8, 26, 12, 12, 8, 12, 30, 60])
    if viol:
        for i, rec in enumerate(viol, 2):
            advice = dict((n, a) for n, _, _, a in RULES)[rec["rule"]]
            vals = [rec["chart"], rec["rule"], RULE_CN[rec["rule"]], rec["start"], rec["end"],
                    rec["count"], round(rec["z"], 2), rec["points"], advice]
            for j, v in enumerate(vals, 1):
                ws.cell(i, j, v)
            ws.cell(i, 3).fill = PatternFill("solid", fgColor=BAD_FILL if rec["rule"] == 1 else WARN_FILL)
    else:
        ws.cell(2, 1, "—")
        ws.cell(2, 3, "8 条规则都没有命中")
    ws.freeze_panes = "A2"

    ws = wb.create_sheet("能力指数")
    sheet_head(ws, ["指标", "数值", "判定", "说明"], [18, 14, 12, 64])
    rows = [
        ("规格下限 LSL", cap["lsl"], "", "来自「规格」表或 --lsl"),
        ("规格上限 USL", cap["usl"], "", "来自「规格」表或 --usl"),
        ("过程均值", round(cap["mean"], 6), "", "各子组均值的平均"),
        ("组内标准差 σ", round(cap["sigma_w"], 6), "", "由 Rbar/d2（或 Sbar/c4、MRbar/1.128）估计"),
        ("整体标准差 σ", round(cap["sigma_o"], 6) if cap["sigma_o"] else None, "", "全部测量值的样本标准差"),
        ("CP", cap["cp"], "潜在能力", "(USL − LSL) / (6 × 组内σ)，只看组内波动"),
        ("CPK", cap["cpk"], "实际能力", "min(CPU, CPL)，同时看偏离中心"),
        ("CPU", cap["cpu"], "", "(USL − 均值) / (3 × 组内σ)"),
        ("CPL", cap["cpl"], "", "(均值 − LSL) / (3 × 组内σ)"),
        ("PP", cap["pp"], "整体能力", "(USL − LSL) / (6 × 整体σ)"),
        ("PPK", cap["ppk"], "长期能力", "min(PPU, PPL)，用整体σ"),
        ("过程能力等级", cap["grade"], "", cap["grade_tip"]),
    ]
    for i, (a_, b_, c_, d_) in enumerate(rows, 2):
        ws.cell(i, 1, a_)
        if isinstance(b_, float):
            b_ = round(b_, 4)
        ws.cell(i, 2, b_)
        ws.cell(i, 3, c_)
        ws.cell(i, 4, d_)
        if a_ in ("CP", "CPK", "PP", "PPK") and isinstance(b_, float):
            ws.cell(i, 2).fill = PatternFill("solid", fgColor=OK_FILL if b_ >= 1.33 else
                                             (WARN_FILL if b_ >= 1.0 else BAD_FILL))
    ws.cell(16, 1, "等级口径").font = Font(bold=True)
    ws.cell(16, 2, "<1 不足；1–1.33 勉强；1.33–1.67 充足；>1.67 过剩")

    ws = wb.create_sheet("未纳入数据")
    sheet_head(ws, ["类别", "行号", "说明", "怎么改"], [22, 8, 46, 60])
    issues = [i for i in ctx["issues"] if i["kind"] in ("nan", "empty", "unit")]
    if issues:
        for i, it in enumerate(issues, 2):
            ws.cell(i, 1, kind_label(it["kind"]))
            ws.cell(i, 2, it.get("row"))
            ws.cell(i, 3, it["text"])
            ws.cell(i, 4, it["fix"])
    else:
        ws.cell(2, 1, "—")
        ws.cell(2, 3, "没有需要剔除的数据")

    wb.save(str(path))


# ---------- Markdown ----------

def build_md(ctx):
    info, cap, viol, meta = ctx["info"], ctx["cap"], ctx["viol"], ctx["meta"]
    unit = next((g["unit"] for g in info["groups"] if g.get("unit")), "")
    L = []
    L.append(f"# 质量控制图 · 改进建议\n")
    L.append(f"- 数据源：{meta['file'].name}（工作表「{meta['sheet']}」）")
    L.append(f"- 生成时间：{datetime.now():%Y-%m-%d %H:%M}")
    L.append(f"- 子组：{info['k']} 个，子组大小 {info['n']}，图型 {info['type']}")
    L.append(f"- 规格：下限 {num(cap['lsl'])}、上限 {num(cap['usl'])}" +
             (f"、目标 {num(meta['spec']['target'])}" if meta["spec"]["target"] is not None else "") +
             (f"，单位 {unit}" if unit else ""))
    L.append("")

    L.append("## 一、结论\n")
    npt = len({i for rec in viol if rec["chart"] in ("Xbar", "I") for i in rec["idx"]})
    nseg = len(viol)
    if viol:
        top = sorted({rec["rule"] for rec in viol})
        L.append(f"本轮共 **{nseg} 段判异**，命中 {len(top)} 条规则（" +
                 "、".join(f"第 {r} 条「{RULE_CN[r]}」" for r in top) + "）。")
        if 1 in top:
            L.append("有超出 3σ 的点，先核实数据再查特殊原因，**这一批不要直接放行**。")
        if 2 in top:
            L.append("有连续 9 点在中心线同侧，过程均值已经偏移，按偏移段往前查换批、换模、换人。")
    else:
        L.append("8 条判异规则都没有命中，过程处于统计受控状态。受控不等于合格，还要看 CPK。")
    if cap["cpk"] is not None:
        L.append(f"过程能力 CPK {num(cap['cpk'], 2)}，等级「{cap['grade']}」：{cap['grade_tip']}")
    else:
        L.append("没有规格上下限，本轮没算 CP/CPK。")
    L.append("")

    L.append("## 二、控制限\n")
    L.append("| 图 | 中心线 CL | 上限 UCL | 下限 LCL | 怎么来的 |")
    L.append("|---|---:|---:|---:|---|")
    if info["type"] == "I-MR":
        f1, f2 = "Xbar ± 3 × MRbar / 1.128", "UCL = 3.267 × MRbar，LCL = 0"
    elif info["type"] == "Xbar-R":
        f1, f2 = f"Xbarbar ± A2({info['n']}) × Rbar", f"UCL = D4 × Rbar，LCL = D3 × Rbar"
    else:
        f1, f2 = f"Xbarbar ± A3({info['n']}) × Sbar", f"UCL = B4 × Sbar，LCL = B3 × Sbar"
    L.append(f"| {info['loc']['name']} | {num(info['loc']['cl'])} | {num(info['loc']['ucl'])} | "
             f"{num(info['loc']['lcl'])} | {f1} |")
    L.append(f"| {info['disp']['name']} | {num(info['disp']['cl'])} | {num(info['disp']['ucl'])} | "
             f"{num(info['disp']['lcl'])} | {f2} |")
    L.append("")
    if info.get("note"):
        L.append(f"> {info['note']}。")
        L.append("")

    L.append("## 三、判异明细\n")
    if viol:
        L.append("| 图 | 规则 | 子组范围 | 点数 | 最大偏离 |")
        L.append("|---|---|---|---:|---:|")
        for rec in viol:
            rng = rec["start"] if rec["start"] == rec["end"] else f'{rec["start"]} ～ {rec["end"]}'
            L.append(f"| {rec['chart']} | {rec['rule']} {RULE_CN[rec['rule']]} | {rng} | {rec['count']} | {rec['z']:.1f}σ |")
    else:
        L.append("没有命中任何规则。")
    L.append("")

    L.append("## 四、可能原因与对策\n")
    if viol:
        for n in sorted({rec["rule"] for rec in viol}):
            segs = [rec for rec in viol if rec["rule"] == n]
            rngs = "、".join(f"{r['chart']} {r['start']}～{r['end']}" if r["start"] != r["end"]
                            else f"{r['chart']} {r['start']}" for r in segs[:4])
            L.append(f"### 规则 {n}：{RULE_CN[n]}\n")
            L.append(f"- 位置：{rngs}" + (f" 等 {len(segs)} 段" if len(segs) > 4 else ""))
            L.append(f"- 现象：{dict((x, d) for x, _, d, _ in RULES)[n]}")
            L.append(f"- 可能原因与对策：{dict((x, a) for x, _, _, a in RULES)[n]}")
            L.append("")
    else:
        L.append("没有命中的规则，按下面的日常动作维持即可：按频次抽检、定期重算控制限、变更（人机料法环）后重新建图。")
        L.append("")

    L.append("## 五、过程能力\n")
    if cap["cpk"] is not None:
        L.append("| 指标 | 数值 | 说明 |")
        L.append("|---|---:|---|")
        for name, key, note in (("CP", "cp", "潜在能力，只看组内波动"), ("CPK", "cpk", "实际能力，兼看偏离中心"),
                                ("PP", "pp", "整体能力，看全部数据波动"), ("PPK", "ppk", "长期实际能力")):
            L.append(f"| {name} | {num(cap.get(key), 2)} | {note} |")
        L.append("")
        L.append(f"过程能力等级：**{cap['grade']}**（CPK {num(cap['cpk'], 2)}）。{cap['grade_tip']}")
        cp, cpk = cap["cp"], cap["cpk"]
        if cp is not None and cpk is not None and cp - cpk > 0.4:
            L.append(f"CP {num(cp, 2)} 比 CPK {num(cpk, 2)} 高 {num(cp - cpk, 2)}：过程本身波动不大，"
                     "但**均值没对准规格中心**，先调中心再谈减小波动，成本最低。")
        if cap["ppk"] is not None and cpk - cap["ppk"] > 0.3:
            L.append(f"CPK {num(cpk, 2)} 比 PPK {num(cap['ppk'], 2)} 高得多：短期只看组内波动显得好，"
                     "长期把批与批之间的偏移算进来就下来了。别只拿 CPK 交差，先处理命中的偏移段和异常点。")
        if cpk < 1.0:
            L.append("能力不足时，先加严检验或全检兜住，同时做波动源分析；不要靠放宽规格把 CPK「做上去」。")
    else:
        L.append("没有规格上下限，未计算 CP/CPK。补上「规格上限」「规格下限」两列，或跑命令时加 `--usl`、`--lsl`。")
    L.append("")

    L.append("## 六、下一步\n")
    steps = []
    if viol:
        steps.append("按「判异明细」逐条核实异常点：先看测量和录入，再看设备、来料、人员、方法、环境。")
        steps.append("命中第 1 条的先隔离对应批次，确认是测量问题还是产品问题，再决定放行、返工或报废。")
        steps.append("命中第 2、5、6 条这类偏移的，往前找到偏移开始的那一批，查当时的变更记录。")
        steps.append("命中第 7、8 条这类「太整齐/太散」的，先分层（按设备、班次、来料）重画，再判断是不是数据问题。")
    steps.append("把这一轮的控制限固定下来，下一批复用同一组控制限；不要每批都重算，否则永远发现不了偏移。")
    steps.append("人机料法环有变更时重新建图（重新采集 20–25 个子组），并在图上标注变更时间。")
    if cap["cpk"] is not None and cap["cpk"] < 1.33:
        steps.append("安排一次减小波动的改善（夹具、刀具、参数、来料一致性），目标 CPK ≥ 1.33。")
    for i, s in enumerate(steps, 1):
        L.append(f"{i}. {s}")
    L.append("")

    L.append("## 七、口径和没算的\n")
    L.append("- 控制限按子组内变异估计：Xbar-R 用 Rbar/d2，Xbar-S 用 Sbar/c4，I-MR 用 MRbar/1.128；"
             "不剔除异常点重算（先看异常，再决定要不要剔除并写明理由）。")
    L.append("- CP/CPK 用组内 σ（短期），PP/PPK 用全部测量值的整体 σ（长期）；两者口径不同，不要混着比。")
    L.append("- 8 条判异规则按西方电气（Western Electric）常用定义：1 点超 3σ、连续 9 点同侧、连续 6 点递增递减、"
             "连续 14 点交替、3 点中 2 点超 2σ、5 点中 4 点超 1σ、连续 15 点在 1σ 内、连续 8 点在 1σ 外。")
    L.append("- 子组大小不一致时按出现最多的子组大小取系数，结果只能参考；正式建图前先把子组大小统一。")
    L.append("- 控制图只管「过程稳不稳」，不管「产品合不合格」；合格率看规格限和检验结果。")
    L.append("")
    L.append(f"> {DISCLAIM}")
    L.append("")
    return "\n".join(L)


def main(argv=None):
    p = argparse.ArgumentParser(prog="spc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("check", help="查检验数据：非数字、空值、子组大小、子组太小、单位、规格限")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--usl", type=float, help="规格上限（表里没有时用）")
    c.add_argument("--lsl", type=float, help="规格下限（表里没有时用）")
    c.add_argument("--target", type=float, help="目标值（可选）")

    c = s.add_parser("chart", help="出控制图 HTML、控制图数据 Excel 和改进建议")
    c.add_argument("file")
    c.add_argument("--sheet")
    c.add_argument("--usl", type=float)
    c.add_argument("--lsl", type=float)
    c.add_argument("--target", type=float)
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造一份示例检验数据，故意留两处异常")
    c.add_argument("--out-dir")

    return hk.run(p, {"check": cmd_check, "chart": cmd_chart, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
