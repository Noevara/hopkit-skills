"""产线平衡分析：读工序表（工序号、工序名、设备、标准工时（秒/件）、人数、良率、前置工序），
算单位工时、节拍、瓶颈、平衡率、平衡损失、平滑指数、理论产能和有效产能，按订单量算需要几班、
要不要加班，给瓶颈转移和低负荷工序合并的建议，出平衡分析 Excel（含柱状图）和改善建议 Word。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import math
import re
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

DISCLAIM = ("平衡分析只按表里的标准工时、人数和良率算：标准工时以工艺文件为准，良率以近期实际统计为准；"
            "改善建议是按算法推的，上产线前要做试产验证。")

ALIASES = {
    "no": ("工序号", "工序编号", "工序代码", "工位号", "序号", "编号", "工序"),
    "name": ("工序名", "工序名称", "名称", "作业名称", "工步名称", "工作内容", "工步"),
    "machine": ("设备", "设备名称", "机台", "设备号", "机台号", "工位", "工装"),
    "time": ("标准工时", "工时", "标准时间", "单件工时", "节拍时间", "标准作业时间", "s.t", "秒每件"),
    "people": ("人数", "操作人数", "定员", "人员数", "配置人数", "作业人数"),
    "yield": ("良率", "合格率", "良品率", "一次合格率", "直通率", "fpy", "良率百分比"),
    "prev": ("前置工序", "前道工序", "上道工序", "前置", "前工序", "紧前工序", "前置工位"),
}

ROLE_ORDER = ["no", "name", "machine", "time", "people", "yield", "prev"]
ROLE_NAME = {"no": "工序号", "name": "工序名", "machine": "设备", "time": "标准工时",
             "people": "人数", "yield": "良率", "prev": "前置工序"}


# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in ROLE_ORDER:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in ALIASES[role]:
                found[role] = i
                used.add(i)
                break
    cand = []
    for ri, role in enumerate(ROLE_ORDER):
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            hit = [a for a in ALIASES[role] if a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def score(cols):
    return len(cols) + (6 if "no" in cols else 0) + (6 if "time" in cols else 0) \
        + (3 if "people" in cols else 0)


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r)
        sc = score(cols)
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


# ---------- 数字 ----------

def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "")
    s = s.replace("（", "(").replace("）", ")").replace("%", "").replace(" ", "").replace("　", "")
    s = s.replace("秒", "").replace("件", "").replace("人", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?", s)
    if not m:
        return None
    x = float(m.group(1)) * {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


def norm_yield(v):
    """0.95 和 95 都认成 95%；写 1 或 1.0 算 100%；Excel 百分比格里的 1.05 就是 105%，会被查出来"""
    x = to_num(v)
    if x is None:
        return None
    return x if x <= 1.5 else x / 100.0


def pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def sec(x, nd=1):
    return "—" if x is None else f"{x:.{nd}f}"


# ---------- 解析 ----------

def parse(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        no = str(g("no") if g("no") is not None else "").strip()
        name = str(g("name") if g("name") is not None else "").strip()
        if no in ("合计", "小计", "总计") or name in ("合计", "小计", "总计"):
            continue
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        rec = {"row": i + 1, "bad": []}
        rec["no"] = no
        rec["name"] = name
        rec["machine"] = str(g("machine") if g("machine") is not None else "").strip()
        rec["prev"] = str(g("prev") if g("prev") is not None else "").strip()

        tv = g("time")
        rec["time"] = to_num(tv)
        traw = str(tv if tv is not None else "").strip()
        rec["time_raw"] = traw
        if traw and rec["time"] is None:
            rec["bad"].append(("time", traw))

        pv = g("people")
        rec["people"] = to_num(pv)
        praw = str(pv if pv is not None else "").strip()
        rec["people_raw"] = praw
        if praw and rec["people"] is None:
            rec["bad"].append(("people", praw))

        yv = g("yield")
        rec["yield"] = norm_yield(yv)
        yraw = str(yv if yv is not None else "").strip()
        rec["yield_raw"] = yraw
        if yraw and rec["yield"] is None:
            rec["bad"].append(("yield", yraw))
        out.append(rec)
    return out


def valid(rec):
    return (rec["time"] is not None and rec["time"] > 0
            and rec["people"] is not None and rec["people"] > 0)


def unit_time(rec):
    return rec["time"] / rec["people"]


# ---------- 计算 ----------

def metrics(tis):
    n = len(tis)
    if n == 0:
        return None
    ct = max(tis)
    total = sum(tis)
    if ct <= 0:
        return None
    bal = total / (n * ct)
    si = math.sqrt(sum((ct - t) ** 2 for t in tis) / n)
    return {"n": n, "ct": ct, "sum": total, "balance": bal, "loss": 1 - bal, "si": si}


def best_transfer(items):
    """瓶颈工序把一部分作业转给相邻工序，转多少让两边刚好持平"""
    if len(items) < 2:
        return None
    idx = max(range(len(items)), key=lambda i: items[i]["ti"])
    b = items[idx]
    best = None
    for j in (idx - 1, idx + 1):
        if j < 0 or j >= len(items):
            continue
        nb = items[j]
        pb, pn = b["people"], nb["people"]
        x = (b["time"] * pn - nb["time"] * pb) / (pb + pn)
        if x is None or x <= 0 or x >= b["time"]:
            continue
        x = round(x, 1)
        if x <= 0 or x >= b["time"]:
            continue
        tis = [it["ti"] for it in items]
        tis[idx] = (b["time"] - x) / pb
        tis[j] = (nb["time"] + x) / pn
        m = metrics(tis)
        cand = (m["ct"], -m["balance"], j, x, tis, m)
        if best is None or cand[:2] < best[:2]:
            best = cand
    if best is None:
        return None
    _, _, j, x, tis, m = best
    k = max(range(len(tis)), key=lambda t: tis[t])
    return {"bottleneck": b, "target": items[j], "x": x, "tis": tis, "m": m,
            "ti_b": tis[idx], "ti_n": tis[j], "new_bn": items[k],
            "new_bn_ti": tis[k]}


def do_merges(tis, names, ratio):
    """单位工时低于 阈值（ratio × 平均工时）的工序并入相邻里负荷更低的那个"""
    units = [{"name": n, "ti": t} for n, t in zip(names, tis)]
    plan = []
    changed = True
    while changed and len(units) > 2:
        changed = False
        avg = sum(u["ti"] for u in units) / len(units)
        thr = ratio * avg
        for i, u in enumerate(units):
            if u["ti"] >= thr:
                continue
            cands = [k for k in (i - 1, i + 1) if 0 <= k < len(units)]
            if not cands:
                continue
            j = min(cands, key=lambda k: units[k]["ti"])
            plan.append({"low": u["name"], "low_ti": u["ti"], "into": units[j]["name"],
                         "into_ti": units[j]["ti"], "after": u["ti"] + units[j]["ti"],
                         "threshold": thr})
            units[j]["ti"] += u["ti"]
            del units[i]
            changed = True
            break
    return [u["ti"] for u in units], plan


def capacity(avail_sec, m, rty, order=None, ot_limit=2.0):
    if m is None:
        return None
    theo = avail_sec / m["ct"]
    eff = theo * rty
    out = {"theo": theo, "eff": eff, "rty": rty, "avail": avail_sec, "shift_h": avail_sec / 3600}
    if order is not None:
        if eff <= 0:
            out.update({"shifts": None, "last_h": None, "ot": None})
        else:
            full = int(math.floor(order / eff))
            rem = order - full * eff
            if rem <= 1e-9:
                out.update({"shifts": max(full, 0), "last_h": 0.0, "rem": 0.0})
                out["ot"] = "不用加班：正好整班数走完"
            else:
                shifts = full + 1
                last_h = rem / eff * out["shift_h"]
                out.update({"shifts": shifts, "last_h": last_h, "rem": rem})
                if last_h <= ot_limit:
                    out["ot"] = (f"建议用加班消化：最后一班只要 {last_h:.1f} 小时，"
                                 f"不值得单开一班（宽限 {ot_limit:g} 小时）")
                else:
                    out["ot"] = f"最后一班要 {last_h:.1f} 小时，正常开班（超过 {ot_limit:g} 小时宽限）"
    return out


# ---------- 检查 ----------

def validate(recs, cols):
    prob = []

    def add(lv, no, row, what, fix):
        prob.append((lv, no, row, what, fix))

    seen = {}
    for r in recs:
        if r["no"]:
            seen.setdefault(r["no"], []).append(r)

    nos = {r["no"] for r in recs if r["no"]}
    edges = {}
    for r in recs:
        for role, raw in r["bad"]:
            if role == "time":
                add("✘", r["no"], r["row"], f"标准工时认不出：{raw}",
                    "填数字，单位秒/件，比如 42、58.5；写「约 40 秒」认不出，「40秒」认得出")
            elif role == "people":
                add("✘", r["no"], r["row"], f"人数认不出：{raw}",
                    "填数字，比如 1、2；人多的工位按实际投入人数填")
            else:
                add("✘", r["no"], r["row"], f"良率认不出：{raw}",
                    "填 95 或 0.95 都认（=95%）；写 1 或 1.0 算 100%")

    for r in recs:
        if not r["no"]:
            add("✘", "（没写工序号）", r["row"], "缺工序号",
                "每道工序都要有工序号：平衡表排序、前置工序引用、改善建议都靠它")
        elif len(seen.get(r["no"], [])) > 1:
            rows = "、".join(str(x["row"]) for x in seen[r["no"]])
            add("✘", r["no"], r["row"], f"工序号「{r['no']}」重复（第 {rows} 行）",
                "一道工序一行：同一个工序号出现两次，单位工时会被算两遍，节拍和平衡率都会偏")
        if r["time"] is not None and r["time"] <= 0:
            add("✘", r["no"], r["row"], f"标准工时是 {r['time']:g} 秒，不是正数",
                "标准工时必须大于 0：0 或负数的工序不参与平衡计算，算出来整个产线都是空的")
        if r["people"] is not None and r["people"] <= 0:
            add("✘", r["no"], r["row"], f"人数是 {r['people']:g}，不是正数",
                "人数至少填 1：0 人的工位算不出单位工时，这道工序会被跳过")
        if r["yield"] is not None and (r["yield"] <= 0 or r["yield"] > 1):
            raw = r["yield_raw"] or f"{r['yield']:.2f}"
            add("✘", r["no"], r["row"],
                f"良率算出来是 {r['yield'] * 100:.0f}%，超出 0–100%（表里填的是 {raw}）",
                "良率要大于 0 且不超过 100%：写 95 或 0.95 都行；超过 100% 的多半是小数位点错了")
        if not r["yield_raw"] and r["yield"] is None:
            add("⚠", r["no"], r["row"], "缺良率",
                "补上良率（95 或 0.95）：不填按 100% 算，有效产能会偏高")
        if not r["machine"]:
            add("⚠", r["no"], r["row"], "设备是空的",
                "补上设备/工位名称：改善建议里「转移作业」要知道这两道工序是不是同一台设备、能不能拆")
        if not r["name"]:
            add("⚠", r["no"], r["row"], "缺工序名",
                "补上工序名，报告和建议里全靠它指代工序")
        if r["prev"]:
            if r["prev"] not in nos:
                add("✘", r["no"], r["row"], f"前置工序「{r['prev']}」在表里找不到",
                    "前置工序要填表里存在的工序号（有前置工序编号列的写编号）；第一道工序留空")
            else:
                edges.setdefault(r["no"], []).append(r["prev"])

    # 前置工序成环
    state = {}

    def dfs(node, path):
        if state.get(node) == 1:
            cyc = path[path.index(node):] + [node] if node in path else []
            if cyc:
                add("⚠", cyc[0], seen[cyc[0]][0]["row"] if seen.get(cyc[0]) else 0,
                    "前置工序成环：" + " → ".join(cyc),
                    "工艺流程不可能绕回自己：多半是前置工序填错了，改掉才能排出先后顺序")
            return
        if state.get(node) == 2:
            return
        state[node] = 1
        for nx in edges.get(node, []):
            dfs(nx, path + [node])
        state[node] = 2

    for n in list(edges):
        if state.get(n, 0) == 0:
            dfs(n, [])

    good = [r for r in recs if valid(r)]
    if len(good) < 2:
        add("✘", "（整表）", 0, f"能参与计算的工序只有 {len(good)} 道",
            "平衡率和平滑指数至少要两道算得出单位工时的工序：先把工时和人数补对")
    elif len(good) < len(recs):
        add("·", "（整表）", 0,
            f"{len(recs) - len(good)} 道工序因为工时或人数无效没参与计算",
            "这些工序不参与节拍和平衡率；改好之后再跑一次，结果会更接近真实产线")

    order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (order[p[0]], p[2]))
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

def write_xlsx(out, recs, items, m0, tr, mg_plan, m_mg, combo_tis, m_combo,
               cap, cap_mg, cap_combo, params, meta):
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, LineChart, Reference
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    grey = PatternFill("solid", fgColor="EDEDED")

    wb = Workbook()
    ws = wb.active
    ws.title = "工序负荷表"
    ws["A1"] = "产线平衡分析（工序负荷表）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"参与计算 {m0['n']} 道工序（表里 {len(recs)} 行）：节拍 CT = {sec(m0['ct'])} 秒，"
        f"平衡率 {pct(m0['balance'])}，平衡损失 {pct(m0['loss'])}，平滑指数 SI = {m0['si']:.2f}",
        f"可用工时 {params['avail']:,.0f} 秒/班（{params['shift']:g} 小时 − 休息 {params['break']:g} 分钟），"
        f"综合良率 {pct(cap['rty'])}：理论产能 {cap['theo']:.0f} 件/班，有效产能 {cap['eff']:.0f} 件/班",
    ]
    if meta:
        lines += list(meta)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["序号", "工序号", "工序名", "设备", "标准工时(秒/件)", "人数", "单位工时 ti(秒/件)",
            "良率", "负荷率 ti/CT", "与节拍差(秒)", "前置工序", "判断", "备注", "节拍 CT(秒)"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 3)
    for j, w in enumerate([5, 9, 16, 12, 12, 6, 14, 8, 10, 10, 10, 16, 34, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    thr = params["merge_ratio"] * (sum(it["ti"] for it in items) / len(items)) if items else 0
    r = hrow + 1
    order = [it["no"] for it in items]
    for i, rec in enumerate(recs, 1):
        ok = valid(rec)
        ti = unit_time(rec) if ok else None
        if ok:
            judge = "瓶颈" if ti >= m0["ct"] - 1e-9 else ("偏闲" if ti < thr else "正常")
        else:
            judge = "未参与计算"
        note = ""
        if not ok:
            note = "工时或人数无效，没算进节拍和平衡率"
        elif ti < thr:
            note = f"单位工时低于阈值 {thr:.1f} 秒，建议并入相邻工序"
        elif judge == "瓶颈":
            note = "决定整条线的节拍，优先改善这道"
        vals = [i, rec["no"], rec["name"], rec["machine"], rec["time"], rec["people"], ti,
                rec["yield"] if rec["yield"] is not None else None,
                (ti / m0["ct"]) if ti is not None else None,
                (ti - m0["ct"]) if ti is not None else None,
                rec["prev"], judge, note, m0["ct"] if ok else None]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j in (7, 5, 14):
                c.number_format = "0.0"
            elif j == 8:
                c.number_format = "0.0%"
            elif j == 9:
                c.number_format = "0.0%"
            elif j == 10:
                c.number_format = "0.0"
            if j in (1, 2, 6, 8, 11, 12):
                c.alignment = Alignment(horizontal="center")
            if j == 13:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        if not ok:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = grey
        elif judge == "瓶颈":
            for j in (7, 9, 12):
                ws.cell(r, j).fill = red
        elif judge == "偏闲":
            for j in (7, 12):
                ws.cell(r, j).fill = yellow
        r += 1

    last = r - 1
    if m0["n"] >= 2:
        bc = BarChart()
        bc.type = "col"
        bc.title = "各工序单位工时与节拍（秒/件）"
        bc.y_axis.title = "秒/件"
        bc.height, bc.width = 8.5, 20
        bc.add_data(Reference(ws, min_col=7, min_row=hrow, max_row=last), titles_from_data=True)
        bc.set_categories(Reference(ws, min_col=2, min_row=hrow + 1, max_row=last))
        lc = LineChart()
        lc.add_data(Reference(ws, min_col=14, min_row=hrow, max_row=last), titles_from_data=True)
        bc += lc
        ws.add_chart(bc, f"B{last + 2}")

    # 改善建议
    sh = wb.create_sheet("改善建议")
    head2 = ["类型", "工序", "现状", "建议", "预计效果"]
    for j, h in enumerate(head2, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "B2"
    for j, w in enumerate([10, 18, 44, 46, 40], 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    r = 2
    if tr:
        b, t = tr["bottleneck"], tr["target"]
        after = f"节拍 {sec(m0['ct'])} → {sec(tr['m']['ct'])} 秒，平衡率 {pct(m0['balance'])} → {pct(tr['m']['balance'])}"
        vals = ["瓶颈转移", f"{b['no']} {b['name']}",
                f"单位工时 {sec(b['ti'])} 秒，是节拍的 100%（第二高的是 {sec(max(it['ti'] for it in items if it is not b))} 秒）",
                f"把 {tr['x']:g} 秒作业转移给相邻的 {t['no']} {t['name']}（它现在只有 {sec(t['ti'])} 秒），"
                f"转移后这两道是 {sec(tr['ti_b'])} / {sec(tr['ti_n'])} 秒，新节拍落在 "
                f"{tr['new_bn']['no']} {tr['new_bn']['name']} 的 {sec(tr['new_bn_ti'])} 秒",
                after]
        for j, v in enumerate(vals, 1):
            c = sh.cell(r, j, v)
            c.alignment = Alignment(wrap_text=True, vertical="top")
        for j in (1, 2):
            sh.cell(r, j).fill = red
        r += 1
    else:
        sh.cell(r, 1, "瓶颈转移")
        sh.cell(r, 2, "—")
        sh.cell(r, 3, "瓶颈工序和相邻工序已经比较接近，或者相邻工序转不进更多作业")
        sh.cell(r, 4, "先看能不能加人、改设备、拆工序，再考虑转移")
        sh.cell(r, 5, "—")
        r += 1
    for p in mg_plan:
        vals = ["合并工序", p["low"],
                f"单位工时 {sec(p['low_ti'])} 秒，低于阈值 {sec(p['threshold'])} 秒（{params['merge_ratio']:g} × 平均工时）",
                f"并入相邻负荷更低的 {p['into']}（原 {sec(p['into_ti'])} 秒），合并后 {sec(p['after'])} 秒",
                f"工序数 {m0['n']} → {m_mg['n']}，平衡率 {pct(m0['balance'])} → {pct(m_mg['balance'])}"]
        for j, v in enumerate(vals, 1):
            c = sh.cell(r, j, v)
            c.alignment = Alignment(wrap_text=True, vertical="top")
        for j in (1, 2):
            sh.cell(r, j).fill = yellow
        r += 1
    if not mg_plan:
        sh.cell(r, 1, "合并工序")
        sh.cell(r, 2, "—")
        sh.cell(r, 3, f"没有单位工时低于阈值 {sec(thr)} 秒的工序")
        sh.cell(r, 4, "工序已经拆得比较均衡，合并帮不上忙，看瓶颈那道")
        sh.cell(r, 5, "—")
        r += 1
    tips = [
        ["ECRS-取消", "全流程", "每道工序都在做", "先问这一步能不能不做：重复检验、二次搬运、临时返修都是常见的可取消项", "工序数减少，节拍不变时平衡率上升"],
        ["ECRS-重排", "全流程", "工序按现有顺序排", "把一部分作业挪到前面或后面负荷低的工序，和瓶颈转移一起做", "看「改善前后对比」里的转移后一列"],
        ["ECRS-简化", "瓶颈工序", "靠人工完成的部分作业", "上工装、改夹具、把动作合并，压缩单件工时", "瓶颈工时每降 1 秒，整线节拍跟着降 1 秒"],
    ]
    for t in tips:
        for j, v in enumerate(t, 1):
            c = sh.cell(r, j, v)
            c.alignment = Alignment(wrap_text=True, vertical="top")
        r += 1

    # 改善前后对比
    sh = wb.create_sheet("改善前后对比")
    head3 = ["指标", "现状", "转移后", "合并后", "转移+合并后", "怎么算"]
    for j, h in enumerate(head3, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "B2"
    for j, w in enumerate([16, 14, 14, 14, 14, 52], 1):
        sh.column_dimensions[get_column_letter(j)].width = w

    def row_of(label, vals, how, fmt="0.0", bold=False):
        nonlocal r2
        data = [label] + list(vals) + [how]
        for j, v in enumerate(data, 1):
            c = sh.cell(r2, j, v)
            if j == 6:
                c.alignment = Alignment(wrap_text=True, vertical="top")
            elif j > 1:
                c.number_format = fmt
                c.alignment = Alignment(horizontal="center")
            if bold:
                c.font = Font(bold=True)
        r2 += 1

    r2 = 2
    v1 = {"ct": m0["ct"], "bn": m0["balance"], "n": m0["n"]}
    v2 = {"ct": tr["m"]["ct"] if tr else m0["ct"], "bn": tr["m"]["balance"] if tr else m0["balance"],
          "n": tr["m"]["n"] if tr else m0["n"]}
    v3 = {"ct": m_mg["ct"], "bn": m_mg["balance"], "n": m_mg["n"]}
    v4 = {"ct": m_combo["ct"], "bn": m_combo["balance"], "n": m_combo["n"]}
    vs = [v1, v2, v3, v4]
    row_of("工序数", [m["n"] for m in (m0, tr["m"] if tr else m0, m_mg, m_combo)],
           "参与计算的工序道数", "0")
    row_of("瓶颈工序单位工时(秒)", [m["ct"] for m in (m0, tr["m"] if tr else m0, m_mg, m_combo)],
           "节拍 CT = 各工序单位工时里的最大值", "0.0")
    row_of("平衡率", [m["balance"] for m in (m0, tr["m"] if tr else m0, m_mg, m_combo)],
           "Σti ÷ (n × CT)", "0.0%", True)
    row_of("平衡损失", [m["loss"] for m in (m0, tr["m"] if tr else m0, m_mg, m_combo)],
           "100% − 平衡率", "0.0%")
    row_of("平滑指数 SI", [m["si"] for m in (m0, tr["m"] if tr else m0, m_mg, m_combo)],
           "√(Σ(CT − ti)² ÷ n)，越小越均衡", "0.00")
    caps = [cap, cap_combo if tr else cap, cap_mg, cap_combo]
    row_of("理论产能(件/班)", [c["theo"] for c in (cap, cap_combo, cap_mg, cap_combo)],
           "可用秒数 ÷ CT", "0.0")
    row_of("有效产能(件/班)", [c["eff"] for c in (cap, cap_combo, cap_mg, cap_combo)],
           "理论产能 × 综合良率", "0.0")
    sh.cell(r2 + 1, 1, "说明：转移和合并分别按「只做这一项」算，「转移+合并后」是先转移、再按新的平均工时找低负荷工序合并。")
    sh.cell(r2 + 2, 1, "平衡率按 n 道工序算，合并会减少工序数，所以合并后平衡率上升不代表产能上升——看节拍和有效产能。")

    # 参数与产能
    sh = wb.create_sheet("参数与产能")
    sh.column_dimensions["A"].width = 24
    sh.column_dimensions["B"].width = 60
    rows_p = [
        ("班次时长（小时）", f"{params['shift']:g}"),
        ("休息（分钟）", f"{params['break']:g}"),
        ("可用秒数/班", f"{params['avail']:,.0f}"),
        ("节拍 CT（秒/件）", f"{m0['ct']:.1f}"),
        ("综合良率", f"{cap['rty'] * 100:.2f}%（各工序良率连乘）"),
        ("理论产能（件/班）", f"{cap['theo']:.1f}"),
        ("有效产能（件/班）", f"{cap['eff']:.1f}"),
    ]
    if "order" in params and params["order"] is not None:
        rows_p += [
            ("订单量（件）", f"{params['order']:g}"),
            ("需要班数", f"{cap['shifts']}"),
            ("末班工时（小时）", f"{cap['last_h']:.2f}"),
            ("加班建议", cap["ot"]),
            ("改善后需要班数", f"{cap_combo['shifts']}"),
            ("改善后末班工时（小时）", f"{cap_combo['last_h']:.2f}"),
        ]
    for i, (k, v) in enumerate([("项目", "数值")] + rows_p, 1):
        c1 = sh.cell(i, 1, k)
        c2 = sh.cell(i, 2, v)
        if i == 1:
            c1.font = c2.font = Font(bold=True)
            c1.fill = c2.fill = head_fill
        c2.alignment = Alignment(wrap_text=True, vertical="top")

    wb.save(str(out))
    return {"thr": thr}


# ---------- Word ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.2)
        sec.left_margin = sec.right_margin = Cm(2.4)

    def run(self, p, text, size=11, font="宋体", bold=False, color=None):
        from docx.oxml.ns import qn
        from docx.shared import Pt, RGBColor
        r = p.add_run("" if text is None else str(text))
        r.font.name = "Times New Roman"
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        r.font.size = Pt(size)
        r.bold = bold
        if color:
            r.font.color.rgb = RGBColor(*color)
        return r

    def p(self, text="", size=11, font="宋体", bold=False, center=False, before=0, after=2, color=None):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt
        q = self.d.add_paragraph()
        f = q.paragraph_format
        f.line_spacing = 1.4
        f.space_before, f.space_after = Pt(before), Pt(after)
        if center:
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            self.run(q, text, size, font, bold, color)
        return q

    def h(self, text, size=13):
        q = self.p(text, size, "黑体", True, before=10, after=4)
        q.paragraph_format.keep_with_next = True
        return q

    def hint(self, text):
        return self.p(text, 9, color=(120, 120, 120))

    def table(self, head, rows, widths, size=9.5):
        from docx.shared import Cm
        allr = ([head] if head else []) + rows
        t = self.d.add_table(rows=len(allr), cols=len(widths))
        t.style = "Table Grid"
        t.autofit = False
        for i, row in enumerate(allr):
            hd = bool(head) and i == 0
            for j, v in enumerate(row):
                c = t.cell(i, j)
                c.width = Cm(widths[j])
                c.paragraphs[0].text = ""
                self.run(c.paragraphs[0], v, size, "黑体" if hd else "宋体", hd)
        for j, w in enumerate(widths):
            t.columns[j].width = Cm(w)
        self.p(after=4)
        return t

    def save(self, out):
        self.d.save(str(out))


def report_docx(out, ctx):
    d = Doc()
    d.p("产线平衡改善建议", 20, "黑体", True, center=True, after=2)
    d.p(f"{ctx['source']}　｜　参与计算 {ctx['n']} 道工序　｜　可用 {ctx['avail']:,.0f} 秒/班",
        9.5, color=(110, 110, 110), center=True, after=10)

    d.h("一、现状")
    d.p(f"这条线一共 {ctx['n']} 道工序参与计算，单件制造周期（Σti）是 {ctx['sum']:.1f} 秒，"
        f"节拍 CT 由「{ctx['bn_name']}」决定，为 {ctx['ct']:.1f} 秒。", after=3)
    d.p(f"平衡率 {ctx['balance'] * 100:.1f}%，平衡损失 {ctx['loss'] * 100:.1f}%，平滑指数 SI {ctx['si']:.2f}。"
        f"平滑指数越接近 0 越均衡，现在这个数说明各工序负荷差得很开。", after=3)
    d.table(["工序号", "工序名", "标准工时(秒)", "人数", "单位工时 ti(秒)", "负荷率", "判断"],
            ctx["rows"], [2.2, 3.4, 2.8, 1.5, 3.0, 2.0, 2.1])
    d.p(f"产能：可用 {ctx['avail']:,.0f} 秒/班，理论产能 {ctx['theo']:.0f} 件/班，"
        f"综合良率 {ctx['rty'] * 100:.1f}%，有效产能 {ctx['eff']:.0f} 件/班。", after=3)

    d.h("二、瓶颈在哪")
    d.p(f"瓶颈是「{ctx['bn_no']} {ctx['bn_name']}」：单位工时 {ctx['bn_ti']:.1f} 秒，"
        f"比第二高的「{ctx['second_no']} {ctx['second_name']}」（{ctx['second_ti']:.1f} 秒）"
        f"高出 {ctx['gap']:.1f} 秒，比平均单位工时（{ctx['avg']:.1f} 秒）高出 {ctx['bn_ti'] - ctx['avg']:.1f} 秒。",
        after=3)
    d.p("整条线的产出被这一道卡住：其它工序再快，一分钟也只能出 "
        f"{60 / ctx['ct']:.1f} 件；理论上把节拍降到 {ctx['second_ti']:.1f} 秒，产能能提 "
        f"{(ctx['ct'] / ctx['second_ti'] - 1) * 100:.0f}%。", after=3)

    d.h("三、建议")
    if ctx["transfer"]:
        t = ctx["transfer"]
        d.p(f"3.1 瓶颈转移：把「{ctx['bn_no']} {ctx['bn_name']}」的 {t['x']:g} 秒作业"
            f"转给相邻的「{t['to_no']} {t['to_name']}」（它现在只有 {t['to_ti']:.1f} 秒，"
            f"是这个瓶颈最宽裕的邻居）。转移后这两道是 {t['ti_b']:.1f} 秒和 {t['ti_n']:.1f} 秒，"
            f"新节拍落在「{t['new_bn']}」的 {t['new_bn_ti']:.1f} 秒：节拍从 {ctx['ct']:.1f} 降到 "
            f"{t['ct']:.1f} 秒，平衡率从 {ctx['balance'] * 100:.1f}% 到 {t['balance'] * 100:.1f}%。", after=3)
        d.p("注意：转移的前提是这两道工序能用同一台设备、同一个工装，或者作业本身可以拆开。"
            "拆不动就先按 3.3 的简化思路压工时。", 10, color=(90, 90, 90), after=6)
    else:
        d.p("3.1 瓶颈转移：瓶颈和相邻工序的负荷已经比较接近，没有可以转移的余量，"
            "重点放在加人、改设备、拆工序上。", after=6)
    if ctx["merges"]:
        d.p("3.2 合并低负荷工序：", after=2)
        for p in ctx["merges"]:
            d.p(f"·「{p['low']}」单位工时 {p['low_ti']:.1f} 秒，低于阈值 {p['threshold']:.1f} 秒，"
                f"并入相邻的「{p['into']}」（原 {p['into_ti']:.1f} 秒），合并后 {p['after']:.1f} 秒。", after=2)
        d.p(f"合并后工序数从 {ctx['n']} 道减到 {ctx['mg_n']} 道，平衡率到 {ctx['mg_balance'] * 100:.1f}%。"
            "合并省的是人和工位，不直接提节拍——节拍还是由瓶颈决定。", after=6)
    else:
        d.p("3.2 合并：没有单位工时明显偏低的工序，不需要合并。", after=6)
    d.p("3.3 简化瓶颈动作：在瓶颈工序上做工装、合并取放动作、把等待和走动剔掉。"
        "瓶颈每降 1 秒，整线节拍就降 1 秒，这是投入产出最高的一项。", after=3)
    d.p("3.4 重排：如果瓶颈前有等待、瓶颈后堆积，检查是否要加缓冲位，避免瓶颈被上游断料拖住。", after=6)

    d.h("四、预期效果")
    d.table(["指标", "现状", "转移后", "转移+合并后"],
            ctx["compare"],
            [4.2, 3.8, 3.8, 4.2])
    d.p(f"按最理想的一档算：节拍 {ctx['ct']:.1f} → {ctx['combo_ct']:.1f} 秒，"
        f"平衡率 {ctx['balance'] * 100:.1f}% → {ctx['combo_balance'] * 100:.1f}%，"
        f"有效产能 {ctx['eff']:.0f} → {ctx['combo_eff']:.0f} 件/班"
        + (f"；原来 {ctx['order']:g} 件要 {ctx['shifts']} 班，改善后要 {ctx['combo_shifts']} 班"
           if ctx.get("shifts") else "") + "。", after=3)
    d.p("以上都是按表里的标准工时推的，没算换型、停机和人员熟练度差异；"
        "真要动线，先小批量试产两三天，用实测工时把表更新一遍再算。", 10, color=(90, 90, 90), after=3)
    d.hint("产线平衡分析只按表里的工时、人数和良率算：标准工时以工艺文件为准，良率以近期统计为准，"
           "改善建议是算法推的，上产线前要做试产验证。")
    d.save(out)


# ---------- 读取和命令 ----------

def parse_shift(v):
    s = str(v or "").strip().lower().replace("小时", "h").replace("钟头", "h")
    m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*(h|hr|m|分钟)?", s)
    if not m:
        return None
    x = float(m.group(1))
    if m.group(2) in ("m", "分钟"):
        return x / 60.0
    return x


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f, getattr(a, "sheet", None))
    best = None
    for name, rows in sheets:
        hrow, cols = find_header(rows)
        if hrow is None:
            continue
        sc = score(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    if best is None:
        raise hk.UserError("没认出工序表：表头至少要有 工序号 和 标准工时 两列，放在前几行，别合并单元格")
    _, sheet, rows, hrow, cols = best
    if "time" not in cols:
        raise hk.UserError("没认出「标准工时」列：表头写成 标准工时 / 工时 / 单件工时")
    if "no" not in cols:
        raise hk.UserError("没认出「工序号」列：表头写上 工序号 / 工序编号 / 序号")
    recs = parse(rows, hrow, cols)
    if not recs:
        raise hk.UserError("表头认出来了，但一道工序也没读到：检查是不是从表头下面就开始空着")

    shift = parse_shift(getattr(a, "shift", "8h"))
    if shift is None or shift <= 0:
        raise hk.UserError("--shift 要写成 8h 或 7.5h 这样，且大于 0")
    brk = to_num(getattr(a, "break_min", "60"))
    if brk is None or brk < 0:
        raise hk.UserError("--break 要写成放假休息的分钟数，比如 60")
    avail = shift * 3600 - brk * 60
    if avail <= 0:
        raise hk.UserError(f"班次 {shift:g} 小时减掉休息 {brk:g} 分钟后没有可用工时了，改一下 --shift 或 --break")
    ratio = to_num(getattr(a, "merge", "0.3"))
    if ratio is None or ratio <= 0 or ratio >= 1:
        raise hk.UserError("--merge 是阈值倍数，要写 0 到 1 之间的小数，比如 0.3（= 平均工时的 30%）")
    ot = to_num(getattr(a, "ot", "2"))
    if ot is None or ot <= 0:
        raise hk.UserError("--ot 是加班宽限小时数，写 2 这样的大于 0 的数")
    order = None
    if getattr(a, "order", None) is not None:
        order = to_num(a.order)
        if order is None or order <= 0:
            raise hk.UserError("--order 订单量要写正数，比如 2000")

    prob = validate(recs, cols)
    items = [{"rec": r, "no": r["no"], "name": r["name"], "time": r["time"],
              "people": r["people"], "ti": unit_time(r)} for r in recs if valid(r)]
    return f, sheet, cols, recs, items, prob, {"shift": shift, "break": brk, "avail": avail,
                                               "merge_ratio": ratio, "order": order, "ot": ot}


def analyze(items, params):
    tis = [it["ti"] for it in items]
    m0 = metrics(tis)
    tr = best_transfer(items)
    names = [f"{it['no']} {it['name']}".strip() for it in items]
    mg_tis, mg_plan = do_merges(tis, names, params["merge_ratio"])
    m_mg = metrics(mg_tis) if mg_tis else m0

    combo_tis = list(tr["tis"]) if tr else list(tis)
    combo_names = names
    combo_tis2, combo_plan = do_merges(combo_tis, combo_names, params["merge_ratio"])
    m_combo = metrics(combo_tis2) if combo_tis2 else m0

    def rty_of(recs):
        ys = []
        for r in recs:
            if not valid(r):
                continue
            y = r["yield"]
            ys.append(y if (y is not None and 0 < y <= 1) else 1.0)
        if not ys:
            return 1.0
        out = 1.0
        for y in ys:
            out *= y
        return out

    rty = rty_of([it["rec"] for it in items])
    cap = capacity(params["avail"], m0, rty, params["order"], params["ot"])
    cap_tr = capacity(params["avail"], tr["m"], rty, params["order"], params["ot"]) if tr else cap
    cap_mg = capacity(params["avail"], m_mg, rty, params["order"], params["ot"])
    cap_combo = capacity(params["avail"], m_combo, rty, params["order"], params["ot"])
    return {"m0": m0, "tr": tr, "mg_tis": mg_tis, "mg_plan": mg_plan, "m_mg": m_mg,
            "combo_tis": combo_tis2, "combo_plan": combo_plan, "m_combo": m_combo,
            "cap": cap, "cap_tr": cap_tr, "cap_mg": cap_mg, "cap_combo": cap_combo,
            "rty": rty, "names": names}


def cmd_balance(a):
    f, sheet, cols, recs, items, prob, params = load(a)
    if len(items) < 2:
        raise hk.UserError(f"能参与计算的工序只有 {len(items)} 道，平衡率算不出来：先把工时和人数补对")
    R = analyze(items, params)
    m0, tr, m_mg, m_combo = R["m0"], R["tr"], R["m_mg"], R["m_combo"]

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "平衡分析.xlsx")
    doc = hk.new_path(out_dir / "改善建议.docx")

    meta = [f"数据来源：{f.name}（工作表「{sheet}」），{len(recs)} 行里 {len(items)} 道参与计算；"
            f"表改过之后要重新跑。"]
    write_xlsx(xls, recs, items, m0, tr, R["mg_plan"], m_mg, R["combo_tis"], m_combo,
               R["cap"], R["cap_mg"], R["cap_combo"], params, meta)

    merge_thr = params["merge_ratio"] * (m0["sum"] / m0["n"])
    bn = max(items, key=lambda it: it["ti"])
    second = max((it for it in items if it is not bn), key=lambda it: it["ti"], default=bn)
    ctx = {
        "source": f"{f.name}（{sheet}）", "n": m0["n"], "avail": params["avail"],
        "sum": m0["sum"], "ct": m0["ct"], "balance": m0["balance"], "loss": m0["loss"], "si": m0["si"],
        "bn_no": bn["no"], "bn_name": bn["name"], "bn_ti": bn["ti"],
        "second_no": second["no"], "second_name": second["name"], "second_ti": second["ti"],
        "gap": bn["ti"] - second["ti"], "avg": m0["sum"] / m0["n"],
        "theo": R["cap"]["theo"], "eff": R["cap"]["eff"], "rty": R["rty"],
        "mg_n": m_mg["n"], "mg_balance": m_mg["balance"],
        "combo_ct": m_combo["ct"], "combo_balance": m_combo["balance"], "combo_eff": R["cap_combo"]["eff"],
        "order": params["order"],
        "shifts": R["cap"].get("shifts"), "combo_shifts": R["cap_combo"].get("shifts"),
        "rows": [[it["no"], it["name"], f"{it['time']:g}", f"{it['people']:g}", f"{it['ti']:.1f}",
                  f"{it['ti'] / m0['ct'] * 100:.0f}%",
                  "瓶颈" if it["ti"] >= m0["ct"] - 1e-9 else ("偏闲" if it["ti"] < merge_thr else "正常")]
                 for it in items],
        "transfer": None,
        "merges": R["mg_plan"],
        "compare": [
            ["节拍 CT(秒)", f"{m0['ct']:.1f}", f"{(tr['m']['ct'] if tr else m0['ct']):.1f}", f"{m_combo['ct']:.1f}"],
            ["平衡率", f"{m0['balance'] * 100:.1f}%", f"{(tr['m']['balance'] if tr else m0['balance']) * 100:.1f}%",
             f"{m_combo['balance'] * 100:.1f}%"],
            ["平滑指数 SI", f"{m0['si']:.2f}", f"{(tr['m']['si'] if tr else m0['si']):.2f}", f"{m_combo['si']:.2f}"],
            ["有效产能(件/班)", f"{R['cap']['eff']:.0f}", f"{R['cap_tr']['eff']:.0f}", f"{R['cap_combo']['eff']:.0f}"],
        ],
    }
    if tr:
        nb = tr["new_bn"]
        ctx["transfer"] = {"x": tr["x"], "to_no": tr["target"]["no"], "to_name": tr["target"]["name"],
                           "to_ti": tr["target"]["ti"], "ti_b": tr["ti_b"], "ti_n": tr["ti_n"],
                           "new_bn": f"{nb['no']} {nb['name']}", "new_bn_ti": tr["new_bn_ti"],
                           "ct": tr["m"]["ct"], "balance": tr["m"]["balance"]}
    report_docx(doc, ctx)

    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]

    print(f"读表：{f.name}（工作表「{sheet}」）　{len(recs)} 行工序，参与计算 {m0['n']} 道"
          + (f"（{len(recs) - m0['n']} 道工时或人数无效没参与）" if len(recs) > m0["n"] else ""))
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    print(f"可用工时 {params['avail']:,.0f} 秒/班（{params['shift']:g} 小时 − 休息 {params['break']:g} 分钟），"
          f"综合良率 {pct(R['rty'], 2)}")

    print(f"\n一、平衡现状：节拍 CT {sec(m0['ct'])} 秒（{bn['no']} {bn['name']}）"
          f"　平衡率 {pct(m0['balance'])}　平衡损失 {pct(m0['loss'])}　平滑指数 {m0['si']:.2f}")
    rows = [[it["no"], it["name"][:12], f"{it['time']:g}", f"{it['people']:g}", f"{it['ti']:.1f}",
             f"{it['ti'] / m0['ct'] * 100:.0f}%", "瓶颈" if it is bn else ""] for it in items]
    print_table(["工序号", "工序名", "工时", "人数", "ti(秒)", "负荷率", "判断"], rows)

    print(f"\n二、产能：理论 {R['cap']['theo']:.0f} 件/班，有效 {R['cap']['eff']:.0f} 件/班"
          f"（理论 ÷ 节拍，再乘综合良率）")
    if params["order"]:
        c = R["cap"]
        print(f"    订单 {params['order']:g} 件：要 {c['shifts']} 班，末班 {c['last_h']:.1f} 小时。{c['ot']}")

    print("\n三、改善建议")
    if tr:
        print(f"  瓶颈转移：{bn['no']} {bn['name']}（{bn['ti']:.1f} 秒）→ 把 {tr['x']:g} 秒转给相邻的 "
              f"{tr['target']['no']} {tr['target']['name']}（{tr['target']['ti']:.1f} 秒）")
        print(f"    转移后这两道是 {tr['ti_b']:.1f} / {tr['ti_n']:.1f} 秒，新节拍落在 "
              f"{tr['new_bn']['no']} {tr['new_bn']['name']} 的 {tr['new_bn_ti']:.1f} 秒："
              f"CT {m0['ct']:.1f} → {tr['m']['ct']:.1f} 秒，平衡率 {pct(m0['balance'])} → {pct(tr['m']['balance'])}")
    else:
        print("  瓶颈转移：瓶颈和相邻工序差不多，没有可转的量，改成加人、改设备或拆工序")
    if R["mg_plan"]:
        for p in R["mg_plan"]:
            print(f"  合并：{p['low']}（{p['low_ti']:.1f} 秒，低于阈值 {p['threshold']:.1f} 秒）"
                  f"并入相邻的 {p['into']}（{p['into_ti']:.1f} 秒），合并后 {p['after']:.1f} 秒")
    else:
        print("  合并：没有单位工时明显偏低的工序")

    print("\n四、改善前后对比")
    rows = [["节拍 CT(秒)", f"{m0['ct']:.1f}", f"{(tr['m']['ct'] if tr else m0['ct']):.1f}", f"{m_mg['ct']:.1f}", f"{m_combo['ct']:.1f}"],
            ["平衡率", pct(m0["balance"]), pct((tr["m"]["balance"] if tr else m0["balance"])),
             pct(m_mg["balance"]), pct(m_combo["balance"])],
            ["平滑指数", f"{m0['si']:.2f}", f"{(tr['m']['si'] if tr else m0['si']):.2f}",
             f"{m_mg['si']:.2f}", f"{m_combo['si']:.2f}"],
            ["有效产能(件/班)", f"{R['cap']['eff']:.0f}", f"{R['cap_tr']['eff']:.0f}",
             f"{R['cap_mg']['eff']:.0f}", f"{R['cap_combo']['eff']:.0f}"]]
    print_table(["指标", "现状", "转移后", "合并后", "转移+合并"], rows)

    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条" + ("（先跑 check 看怎么改）" if bad else ""))
    print("\n已生成：")
    print(f"  {xls}")
    print("    4 张表：工序负荷表（含柱状图）、改善建议、改善前后对比、参数与产能")
    print(f"  {doc}")
    print("    改善建议：现状、瓶颈、建议（转移/合并/简化/重排）、预期效果")
    print("\n合并会减少工序数，平衡率上升不等于产能上升——看节拍和有效产能那一列。")
    return 0


def cmd_check(a):
    f, sheet, cols, recs, items, prob, params = load(a)
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    info = [p for p in prob if p[0] == "·"]

    print(f"工序数据检查：{f.name}（工作表「{sheet}」）　{len(recs)} 行　"
          f"参与计算 {len(items)} 道　可用 {params['avail']:,.0f} 秒/班")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    for role in ("time", "no"):
        if role not in cols:
            print(f"  ✘ 缺列：{ROLE_NAME[role]}")
    print()

    def dump(items_, tag, head):
        if not items_:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items_)}）")
        for i, (lv, no, rn, what, fix) in enumerate(items_, 1):
            where = f"（第 {rn} 行）" if rn else ""
            print(f"  {i}. {no}{where}　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话节拍、平衡率和产能都会算歪")
    print()
    dump(warn, "⚠", "留意：能算，但结果可能不是你想要的")
    print()
    dump(info, "·", "看情况：提前知道比算出来才发现好")

    print(f"\n合计：{len(recs)} 行工序，✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 balance；不然节拍和平衡率不可信。")
    else:
        print("✘ 没有；可以跑 balance 出平衡分析和改善建议。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    rows = [
        ("OP10", "上料", "上料机", 42, 1, 0.99, ""),
        ("OP20", "组装", "组装台", 58, 1, 0.98, "OP10"),
        ("OP30", "焊接", "回流焊", 0, 1, 0.97, "OP20"),
        ("OP40", "调试", "测试台", 120, 1, 0.96, "OP30"),
        ("OP50", "包装", "包装线", 36, 0, 0.99, "OP40"),
        ("OP60", "贴标", "贴标机", 12, 1, 1.05, "OP50"),
        ("OP70", "检验", "检验台", 60, 1, 0.98, "OP60"),
        ("OP80", "入库", "提升机", 30, 1, 1.00, "OP95"),
        ("OP70", "检验", "检验台", 60, 1, 0.98, "OP60"),
        ("OP90", "清洗", "", 45, 1, 0.97, "OP80"),
        ("OP100", "待检", "暂存台", 10, 1, 0.98, "OP90"),
    ]

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "产线工序表.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "产线工序表.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "工序"
    ws["A1"] = "示例工序表（工序号、工时不代表真实产线，只用来试 check / balance）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["工序号", "工序名", "设备", "标准工时(秒/件)", "人数", "良率", "前置工序"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(rows, 3):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 6:
                c.number_format = "0%"
    for j, w in enumerate([10, 12, 12, 16, 8, 8, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"

    wb.save(str(out))

    print(f"已存：{out}（工作表「工序」）")
    print(f"这份示例有 {len(rows)} 行工序，故意留了 6 处问题，用来试 check 能不能找出来：")
    print("  1. OP30 焊接：标准工时填 0")
    print("  2. OP50 包装：人数填 0")
    print("  3. OP60 贴标：良率填 105%（超过 100%）")
    print("  4. OP80 入库：前置工序写 OP95，表里没有这道")
    print("  5. OP70 检验出现两次（工序号重复，整行重复录入）")
    print("  6. OP90 清洗：设备空着")
    print("  另：OP40 调试 120 秒是瓶颈，OP60、OP100 单位工时明显偏低，会出现在改善建议里。")
    print("\n接着跑：check 产线工序表.xlsx　和　balance 产线工序表.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能写平衡分析 Excel 和柱状图")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '已装')}：能写改善建议 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="lb.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("balance", help="算节拍、瓶颈、平衡率、产能，出平衡分析 Excel 和改善建议 Word")
    c.add_argument("file")
    c.add_argument("--shift", default="8h", help="班次时长，比如 8h、7.5h（默认 8h）")
    c.add_argument("--break", dest="break_min", default="60", help="每班休息分钟数（默认 60）")
    c.add_argument("--order", help="订单量（件），给了才算需要几班、要不要加班")
    c.add_argument("--merge", default="0.3", help="合并阈值：低于 平均工时 × 这个倍数 就算低负荷（默认 0.3）")
    c.add_argument("--ot", default="2", help="加班宽限小时数，末班工时不超过它就用加班消化（默认 2）")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="查工序表：工时、人数、工序号重复、良率、前置工序、设备")
    c.add_argument("file")
    c.add_argument("--sheet")
    c = s.add_parser("sample", help="造一份 11 行工序的示例表，故意留 6 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"balance": cmd_balance, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
