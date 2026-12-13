"""设备综合效率 OEE：读设备运行记录（日期、设备、班次、计划运行时间、实际运行时间、停机时间及
原因、理论节拍或理论产能、总产量、良品数），算可用率、性能、良率和 OEE，按设备、班次、停机原因
做损失帕累托，归到六大损失并标改善优先级，出 OEE Excel 和说明 Markdown。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

DISCLAIM = ("OEE 只按表里的时间、节拍和数量算：可用率 = 实际运行 ÷ 计划运行，性能 = 理论运行时间 ÷ 实际运行，"
            "良率 = 良品 ÷ 总产量，OEE = 三者相乘。理论节拍要按设备的额定能力填，"
            "换型、试产、调机时间算不算计划时间，按公司口径统一，别这次算下次不算。")

HEAD_FILL = "DCE6F1"
WARN_FILL = "FFF2CC"
BAD_FILL = "FCE4E4"
GOOD_FILL = "E2EFDA"

CATS = ("设备故障", "换型调整", "空转与短暂停机", "速度降低", "质量缺陷与返工", "启动与良率损失")
OTHER = "其他（未分类）"

CAT_KEYWORDS = {
    "设备故障": ("故障", "损坏", "维修", "修理", "电气", "机械", "液压", "气路", "轴承", "卡死",
                 "报警", "烧", "跳闸", "漏", "断"),
    "换型调整": ("换型", "换模", "换线", "换刀", "换料", "调机", "调试", "清线", "切换", "准备",
                 "首件调试", "试模", "对刀"),
    "空转与短暂停机": ("空转", "小停", "短暂", "堵料", "卡料", "缺料", "待料", "待机", "等人",
                       "等检", "临时停", "清理"),
    "速度降低": ("降速", "速度", "慢", "节拍不达标", "跑不满", "限速"),
    "质量缺陷与返工": ("不良", "返工", "报废", "质量", "缺陷", "尺寸", "毛刺", "划伤", "色差"),
    "启动与良率损失": ("启动", "预热", "开机", "暖机", "试产", "首件"),
}

CAT_ADVICE = {
    "设备故障": ("做 TPM：日常点检表落到班次、定期保养排进计划；关键设备必备件设安全库存；"
                 "重复故障（同一台一个月两次以上）单独立项分析根因。", "故障停机分钟/周、MTBF"),
    "换型调整": ("上 SMED：换型拆成内部/外部作业，外部作业提前备好（模具、工装、物料、参数）；"
                 "换型 SOP 贴到机台；定换型时间目标并每周复盘。", "平均换型时间（分钟/次）"),
    "空转与短暂停机": ("缺料、堵料、卡料单独计数：物料齐套提前到班前确认，堵料点做小改造，"
                       "短停超过 2 分钟就记一次，别只记大停机。", "短停次数/班、缺料等待分钟"),
    "速度降低": ("复核理论节拍是不是额定值；把降速的原因（物料、模具、参数、人员）分开记；"
                 "参数标准化，同一产品同一参数表。", "实际节拍 ÷ 理论节拍"),
    "质量缺陷与返工": ("首件检验 + 巡检 + SPC 关键尺寸；不良按原因分类做到 Top3 可追；"
                       "返工时间单独立账，别混在停机里。", "良率、返工分钟/周"),
    "启动与良率损失": ("开机预热和首件确认做成清单；启动参数固化到程序里；试产单独排计划时间。",
                       "启动报废件数/次"),
    OTHER: ("把停机原因补全并归到六大损失，原因写得越细，帕累托越有用；"
            "「其他」超过总停机 10% 就说明分类规则要重定。", "未分类停机占比"),
}

KINDS = [
    ("bad_date", "✘", "日期认不出"),
    ("plan", "✘", "计划运行时间缺失或 ≤0"),
    ("run", "✘", "实际运行时间缺失，也算不出来"),
    ("run_over", "✘", "实际运行时间大于计划运行时间"),
    ("sum", "✘", "停机 + 实际运行 ≠ 计划运行"),
    ("good_over", "✘", "良品数大于总产量"),
    ("cycle", "✘", "理论节拍（或理论产能）缺失"),
    ("output", "✘", "总产量缺失或 ≤0"),
    ("good_missing", "✘", "良品数缺失（也没有不良数可倒推）"),
    ("reason", "⚠", "有停机但停机原因为空"),
    ("perf", "⚠", "性能超过 100%"),
    ("dup", "⚠", "同设备同班次同日期重复行"),
    ("unknown_reason", "⚠", "停机原因不在六大损失映射里"),
]

EXCEL_EPOCH = datetime(1899, 12, 30)
SERIAL_MIN, SERIAL_MAX = 20000, 80000
FW = str.maketrans("０１２３４５６７８９．／－：，", "0123456789./-:,")
EXCLUDE = ("合计", "小计", "总计", "汇总", "平均")

ALIASES = {
    "date": ("日期", "生产日期", "班次日期", "统计日期", "日"),
    "equip": ("设备名称", "设备编号", "设备", "机台", "机器", "机床", "产线", "工位"),
    "shift": ("班次", "班别", "班次名称", "班"),
    "plan": ("计划运行时间", "计划时间", "计划运行", "计划工时", "计划运转时间", "计划开机时间"),
    "run": ("实际运行时间", "实际运行", "运行时间", "实际运转时间", "实际开机时间", "运转时间"),
    "down": ("停机时间", "停机", "停机分钟", "故障停机时间", "停机时长"),
    "reason": ("停机原因", "原因分类", "停机原因分类", "原因", "异常原因", "停机类别"),
    "cycle": ("理论节拍", "节拍", "标准节拍", "单件节拍", "理论单件时间"),
    "capacity": ("理论产能", "标准产能", "理论产量", "额定产能", "理论产出"),
    "output": ("总产量", "产量", "生产数量", "实际产量", "产出数量", "总产出"),
    "good": ("良品数", "良品", "良品数量", "合格数", "合格品数", "良品产量", "合格产量"),
    "defect": ("不良数", "不良品数", "废品数", "不良数量", "不良品", "报废数"),
    "remark": ("备注", "说明", "情况说明"),
}
ORDER = ["date", "equip", "shift", "plan", "run", "down", "reason", "cycle", "capacity",
         "output", "good", "defect", "remark"]
FIELD_CN = {"date": "日期", "equip": "设备", "shift": "班次", "plan": "计划运行时间",
            "run": "实际运行时间", "down": "停机时间", "reason": "停机原因", "cycle": "理论节拍",
            "capacity": "理论产能", "output": "总产量", "good": "良品数", "defect": "不良数",
            "remark": "备注"}
NEED = {"equip": "「设备」列（表头写 设备 / 机台 / 设备名称）",
        "plan": "「计划运行时间」列（表头写 计划运行时间 / 计划时间）",
        "cycle": "「理论节拍」或「理论产能」列（写其中一个就行）",
        "output": "「总产量」列（表头写 总产量 / 产量）",
        "good": "「良品数」列（表头写 良品数 / 合格数；或者给「不良数」列，用总产量减出来）"}


# ---------- 小工具 ----------

def sval(v):
    if v is None:
        return ""
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


def norm(s):
    t = str(s or "").replace("\n", "").replace("\r", "")
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    return re.sub(r"[\s　]", "", t).lower().replace("*", "")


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


def num(x, nd=1):
    if x is None:
        return "—"
    v = round(float(x), nd)
    if v == int(v):
        return str(int(v))
    return f"{v:.{nd}f}".rstrip("0").rstrip(".")


def pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def clip(s, n):
    s = str(s or "")
    return s if dw(s) <= n else s[:max(1, n - 1)] + "…"


def parse_date(v):
    if v is None:
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        f = float(v)
        if SERIAL_MIN <= f <= SERIAL_MAX:
            return (EXCEL_EPOCH + timedelta(days=f)).date()
        if 19000101 <= int(f) <= 20991231:
            s = str(int(f))
            try:
                return date(int(s[:4]), int(s[4:6]), int(s[6:]))
            except ValueError:
                return None
        return None
    s = str(v).strip().translate(FW).strip()
    if not s:
        return None
    s = s.split("T")[0].split(" ")[0]
    m = re.fullmatch(r"(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?", s)
    if not m:
        m = re.fullmatch(r"(\d{4})(\d{2})(\d{2})", s)
        if not m:
            return None
    try:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def to_num(v):
    """数字/文本都能认：480、'480 分钟'、'1,200'、'82.5%'；认不出返回 (None, False)"""
    if v is None:
        return None, True
    if isinstance(v, bool):
        return None, False
    if isinstance(v, (int, float)):
        return float(v), True
    s = str(v).strip().translate(FW)
    if not s:
        return None, True
    s = s.replace(",", "").replace("，", "")
    is_pct = s.endswith("%")
    s = re.sub(r"(分钟|分|小时|小时数|秒钟|秒|件/小时|件每小时|件|个|台|h|H|min|s|pcs)$", "", s).strip()
    try:
        val = float(s)
    except ValueError:
        return None, False
    return (val / 100 if is_pct else val), True


def header_unit(h):
    """从表头文字认单位（要看括号里的字，所以不用 norm）：写「（小时）」就 ×60"""
    t = str(h or "").replace(" ", "").replace("　", "").lower()
    if "小时" in t or "工时" in t or "(h)" in t or "（h）" in t:
        return 60.0
    return 1.0


def header_unit_cycle(h):
    """理论节拍默认秒/件；写「（分/件）」就 ×60"""
    t = str(h or "").replace(" ", "").lower()
    if "分/件" in t or "分每件" in t:
        return 60.0
    return 1.0


def header_unit_cap(h):
    """理论产能默认件/小时；写「件/分」就按分钟折算"""
    t = str(h or "").replace(" ", "").lower()
    if "/分" in t or "每分" in t:
        return 1 / 60.0
    return 1.0


# ---------- 读表 ----------

def read_book(f, sheet=None):
    if f.suffix.lower() == ".csv":
        import csv
        import io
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
    wb.close()
    if best is None:
        raise hk.UserError(f"{f.name} 里没认出表头：第一行要写「设备」「计划运行时间」「总产量」，"
                           f"再加「理论节拍」或「理论产能」；没有示例表先跑 sample 造一份。")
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
        if not ({"equip", "output"} <= set(cols)) or not ({"plan", "run"} & set(cols)):
            continue
        score = len(cols) * 2 + (3 if "cycle" in cols or "capacity" in cols else 0) \
            + (2 if "plan" in cols else 0)
        if best is None or score > best[0]:
            best = (score, cols, i, [sval(c) for c in r])
    return (best[2], best[1], best[3]) if best else None


def cell(r, j):
    return r[j] if j is not None and j < len(r) else None


def parse_records(rows, hrow, cols, hdr):
    recs = []
    u_plan = header_unit(hdr[cols["plan"]]) if "plan" in cols else 1.0
    u_run = header_unit(hdr[cols["run"]]) if "run" in cols else u_plan
    u_down = header_unit(hdr[cols["down"]]) if "down" in cols else u_plan
    u_cycle = header_unit_cycle(hdr[cols["cycle"]]) if "cycle" in cols else 1.0
    u_cap = header_unit_cap(hdr[cols["capacity"]]) if "capacity" in cols else 1.0
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(sval(c) for c in r):
            continue
        if any(t in sval(cell(r, cols.get(k))) for t in EXCLUDE
               for k in ("equip", "date") if k in cols):
            continue
        plan, plan_ok = to_num(cell(r, cols.get("plan")))
        run, run_ok = to_num(cell(r, cols.get("run")))
        down, down_ok = to_num(cell(r, cols.get("down")))
        cycle, cycle_ok = to_num(cell(r, cols.get("cycle")))
        cap, cap_ok = to_num(cell(r, cols.get("capacity")))
        out, out_ok = to_num(cell(r, cols.get("output")))
        good, good_ok = to_num(cell(r, cols.get("good")))
        defect, _ = to_num(cell(r, cols.get("defect")))
        rec = {
            "row": i + 1,
            "date": parse_date(cell(r, cols.get("date"))) if "date" in cols else None,
            "date_raw": cell(r, cols.get("date")),
            "equip": sval(cell(r, cols.get("equip"))) or "（未填设备）",
            "shift": sval(cell(r, cols.get("shift"))) or "（未填班次）",
            "plan": None if plan is None else plan * u_plan,
            "run": None if run is None else run * u_run,
            "down": None if down is None else down * u_down,
            "reason": sval(cell(r, cols.get("reason"))),
            "cycle": None if cycle is None else cycle * u_cycle,
            "capacity": None if cap is None else cap / u_cap if u_cap else cap,
            "output": out,
            "good": good,
            "defect": defect,
            "remark": sval(cell(r, cols.get("remark"))),
            "ok": {"plan": plan_ok, "run": run_ok, "down": down_ok, "cycle": cycle_ok,
                   "cap": cap_ok, "output": out_ok, "good": good_ok},
        }
        rec["has_date_col"] = "date" in cols
        recs.append(rec)
    return recs


# ---------- 计算 ----------

def loss_cat(reason, mode="keyword"):
    t = str(reason or "")
    if not t.strip():
        return OTHER
    for cat, words in CAT_KEYWORDS.items():
        if any(w in t for w in words):
            return cat
    return OTHER


def compute(rec):
    plan, run, down = rec["plan"], rec["run"], rec["down"]
    out, good = rec["output"], rec["good"]
    if good is None and out is not None and rec["defect"] is not None:
        good = out - rec["defect"]
        rec["good_from_defect"] = True
    if run is None and plan is not None and down is not None:
        run = plan - down
    if down is None and plan is not None and run is not None:
        down = plan - run

    theo = None
    if rec["cycle"] and out is not None:
        theo = rec["cycle"] * out / 60.0                 # 秒/件 × 件 ÷ 60 = 分钟
    elif rec["capacity"] and out is not None:
        theo = out / rec["capacity"] * 60.0              # 件 ÷ (件/小时) × 60 = 分钟

    avail = run / plan if (plan and plan > 0 and run is not None) else None
    perf = theo / run if (run and run > 0 and theo is not None) else None
    qual = good / out if (out and out > 0 and good is not None) else None
    oee = (avail * perf * qual) if None not in (avail, perf, qual) else None

    down_loss = (plan - run) if (plan is not None and run is not None) else None
    speed_loss = (run - theo) if (run is not None and theo is not None) else None
    qual_loss = (theo * (1 - qual)) if (theo is not None and qual is not None) else None
    eff = (theo - qual_loss) if (theo is not None and qual_loss is not None) else None

    rec.update({"run2": run, "down2": down, "good2": good, "theo": theo, "avail": avail,
                "perf": perf, "qual": qual, "oee": oee, "down_loss": down_loss,
                "speed_loss": speed_loss, "qual_loss": qual_loss, "eff": eff,
                "cat": loss_cat(rec["reason"])})
    return rec


def valid(rec):
    return rec["oee"] is not None


# ---------- 检查 ----------

def audit(recs):
    issues = []

    def add(kind, row, equip, text, fix):
        issues.append({"kind": kind, "row": row, "equip": equip, "text": text, "fix": fix})

    seen = {}
    for r in recs:
        tag = r["equip"]
        when = f"第 {r['row']} 行｜{r['date']:%m-%d}｜" if r["date"] else f"第 {r['row']} 行｜"
        if r["has_date_col"] and r["date"] is None:
            add("bad_date", r["row"], tag,
                when + f"日期写的是「{clip(sval(r['date_raw']) or '（空）', 14)}」，认不出",
                "改成 2026-12-01 这样带年份的写法，或者用 Excel 日期格式")
        if not r["ok"]["plan"]:
            add("plan", r["row"], tag, when + "计划运行时间不是数字", "填分钟数，例如 480；按小时填的要在表头写「（小时）」")
        elif r["plan"] is None:
            add("plan", r["row"], tag, when + "计划运行时间空着", "填这一班计划运行多少分钟，例如 480")
        elif r["plan"] <= 0:
            add("plan", r["row"], tag, when + f"计划运行时间 {num(r['plan'])} 分钟", "改成这一班实际计划的开机时长")
        if not r["ok"]["run"]:
            add("run", r["row"], tag, when + "实际运行时间不是数字",
                "填分钟数；不确定就空着、把停机时间填上，脚本会用「计划 − 停机」倒推")
        if r["plan"] and r["run2"] is not None:
            if r["run2"] > r["plan"] + 1e-9:
                add("run_over", r["row"], tag,
                    when + f"实际运行 {num(r['run2'])} 分钟 > 计划 {num(r['plan'])} 分钟",
                    "实际运行不能超过计划：要么计划时间少算了（含换型、班前会），要么运行时间多填了")
            if r["down2"] is not None and abs(r["run2"] + r["down2"] - r["plan"]) > 0.5:
                diff = r["run2"] + r["down2"] - r["plan"]
                add("sum", r["row"], tag,
                    when + f"停机 {num(r['down2'])} + 运行 {num(r['run2'])} = {num(r['run2'] + r['down2'])}，"
                           f"比计划 {num(r['plan'])} 多 {num(abs(diff))} 分钟" if diff > 0 else
                    when + f"停机 {num(r['down2'])} + 运行 {num(r['run2'])} = {num(r['run2'] + r['down2'])}，"
                           f"比计划 {num(r['plan'])} 少 {num(abs(diff))} 分钟",
                    "计划时间 = 运行 + 停机，中间不能有缺口：要么漏记了一段停机（换型、待料、开会），"
                    "要么计划时间里含了非生产时间")
        if r["output"] is None:
            add("output", r["row"], tag, when + "总产量空着", "填这一班产出的总件数（含不良）")
        elif r["output"] <= 0:
            add("output", r["row"], tag, when + "总产量是 0", "填实际产量；真没生产就把这一行删掉，别留 0 行")
        if r["good2"] is None and r["output"] is not None:
            add("good_missing", r["row"], tag, when + "良品数空着，也没有不良数可以倒推",
                "填良品数（合格品数），或者加一列「不良数」，脚本会用总产量减出来")
        if r["output"] and r["good2"] is not None and r["good2"] > r["output"] + 1e-9:
            add("good_over", r["row"], tag,
                when + f"良品 {num(r['good2'])} > 总产量 {num(r['output'])}",
                "良品不可能比总产量多：多半是把良品和不良填反了，或者总产量只填了良品数")
        if r["cycle"] is None and r["capacity"] is None:
            add("cycle", r["row"], tag, when + "理论节拍和理论产能都没填",
                "填「理论节拍（秒/件）」或「理论产能（件/小时）」，性能才算得出来；"
                "同一台设备同一产品的节拍应该一样")
        if r["down2"] and r["down2"] > 0 and not r["reason"].strip():
            add("reason", r["row"], tag,
                when + f"停机 {num(r['down2'])} 分钟，但原因为空",
                "写清原因（设备故障 / 换型调整 / 缺料待机……），帕累托和六大损失都靠它")
        elif r["reason"].strip() and r["cat"] == OTHER:
            add("unknown_reason", r["row"], tag,
                when + f"停机原因「{clip(r['reason'], 14)}」没归到六大损失",
                "换个写法（故障/换型/待料/降速/不良/启动），或者用 --loss-map 指定映射表")
        if r["perf"] is not None and r["perf"] > 1.05:
            add("perf", r["row"], tag,
                when + f"性能 {pct(r['perf'])}，超过 100%",
                "理论节拍填快了，或者产量里含了返工数：节拍按额定能力填，产量按实际产出填")
        if r["date"] is not None:
            key = (r["equip"], r["shift"], r["date"])
        else:
            key = (r["equip"], r["shift"], r["row"])
        seen.setdefault(key, []).append(r)

    for (equip, shift, when), rs in seen.items():
        if len(rs) < 2:
            continue
        rows = "、".join(str(x["row"]) for x in rs)
        add("dup", None, equip,
            f"{when}｜{shift} 有 {len(rs)} 行（第 {rows} 行）",
            "同设备同班次同一天应该只有一行；拆成多行（比如按小时）的话，计划时间会被重复计算，合并成一行")
    return issues


def issue_count(issues):
    lv = dict((k, l) for k, l, _ in KINDS)
    return (sum(1 for i in issues if lv.get(i["kind"]) == "✘"),
            sum(1 for i in issues if lv.get(i["kind"]) == "⚠"))


def print_issues(issues, limit=8):
    for key, lv, label in KINDS:
        items = [i for i in issues if i["kind"] == key]
        if not items:
            continue
        print(f"\n{lv} {label}（{len(items)} 条）")
        for it in items[:limit]:
            print(f"  · {it['equip']}｜{it['text']}")
            print(f"      → {it['fix']}")
        if len(items) > limit:
            print(f"  …另有 {len(items) - limit} 条，改完重跑一遍")


# ---------- 汇总 ----------

def agg(rows, key):
    """按设备/班次汇总：只把三率算得全的记录放进分子分母，保证 OEE = 有效时间 ÷ 计划时间"""
    out = {}
    for r in rows:
        k = r[key]
        e = out.setdefault(k, {"key": k, "n": 0, "val": 0, "plan": 0.0, "run": 0.0,
                               "down": 0.0, "downl": 0.0, "theo": 0.0, "output": 0.0,
                               "good": 0.0})
        e["n"] += 1
        if not valid(r):
            continue
        e["val"] += 1
        e["plan"] += r["plan"] or 0.0
        e["run"] += r["run2"] or 0.0
        e["down"] += r["down2"] or 0.0
        e["downl"] += max(0.0, r["down_loss"] or 0.0)
        e["theo"] += r["theo"] or 0.0
        e["output"] += r["output"] or 0.0
        e["good"] += r["good2"] or 0.0
    for e in out.values():
        e["avail"] = e["run"] / e["plan"] if e["plan"] else None
        e["perf"] = e["theo"] / e["run"] if e["run"] else None
        e["qual"] = e["good"] / e["output"] if e["output"] else None
        e["oee"] = (e["avail"] * e["perf"] * e["qual"]) \
            if None not in (e["avail"], e["perf"], e["qual"]) else None
    return out


def pareto(vals):
    by = {}
    for r in vals:
        if not r["down_loss"]:
            continue
        e = by.setdefault(r["reason"].strip() or "（未填原因）",
                          {"reason": r["reason"].strip() or "（未填原因）", "loss": 0.0,
                           "n": 0, "cat": r["cat"]})
        e["loss"] += max(0.0, r["down_loss"])
        e["n"] += 1
    items = sorted(by.values(), key=lambda x: -x["loss"])
    total = sum(x["loss"] for x in items) or 0.0
    cum = 0.0
    for i, e in enumerate(items, 1):
        e["share"] = e["loss"] / total if total else 0.0
        cum += e["share"]
        e["cum"] = cum
        e["rank"] = i
        e["prio"] = "P1" if (cum <= 0.80 or e["share"] >= 0.20) else ("P2" if cum <= 0.95 else "P3")
    return items, total


def six_losses(vals, par):
    out = {}
    for cat in CATS:
        out[cat] = {"cat": cat, "loss": 0.0, "from": []}
    for e in par:
        c = e["cat"] if e["cat"] in out else OTHER
        e["cat"] = c
        out.setdefault(c, {"cat": c, "loss": 0.0, "from": []})
        out[c]["loss"] += e["loss"]
        out[c]["from"].append(e["reason"])
    speed = sum(max(0.0, r["speed_loss"] or 0.0) for r in vals)
    qual = sum(max(0.0, r["qual_loss"] or 0.0) for r in vals)
    if speed > 0:
        out["速度降低"]["loss"] += speed
        out["速度降低"]["from"].append("（按理论节拍算出来的速度差）")
    if qual > 0:
        out["质量缺陷与返工"]["loss"] += qual
        out["质量缺陷与返工"]["from"].append("（不良品应耗时间）")
    total = sum(v["loss"] for v in out.values()) or 0.0
    rows = sorted(out.values(), key=lambda x: -x["loss"])
    for e in rows:
        e["share"] = e["loss"] / total if total else 0.0
    return rows, total


def suggestions(par, six, total_plan):
    out = []
    for e in par:
        if e["prio"] == "P3" and len(out) >= 6:
            continue
        act, metric = CAT_ADVICE.get(e["cat"], CAT_ADVICE[OTHER])
        out.append({
            "prio": e["prio"], "target": f"停机原因：{e['reason']}",
            "cat": e["cat"], "loss": e["loss"],
            "share": e["share"],
            "share_plan": e["loss"] / total_plan if total_plan else None,
            "cum": e["cum"], "act": act, "metric": metric,
            "due": {"P1": "本月内动手，两周内看到变化", "P2": "本季度排进改善计划",
                    "P3": "排期，先观察是否重复发生"}[e["prio"]],
        })
    if not out:
        for e in six:
            if e["loss"] <= 0:
                continue
            act, metric = CAT_ADVICE.get(e["cat"], CAT_ADVICE[OTHER])
            out.append({"prio": "P2", "target": f"六大损失：{e['cat']}", "cat": e["cat"],
                        "loss": e["loss"], "share": e["share"],
                        "share_plan": e["loss"] / total_plan if total_plan else None,
                        "cum": None, "act": act, "metric": metric, "due": "本季度排进改善计划"})
    return out


def lost_time(vals):
    return {
        "down": sum(max(0.0, r["down_loss"] or 0.0) for r in vals),
        "speed": sum(max(0.0, r["speed_loss"] or 0.0) for r in vals),
        "quality": sum(max(0.0, r["qual_loss"] or 0.0) for r in vals),
        "effective": sum(max(0.0, r["eff"] or 0.0) for r in vals),
    }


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


def sheet_title(ws, text, span=8):
    from openpyxl.styles import Font
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=14)
    if span > 1:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
    ws.row_dimensions[1].height = 26


def write_xlsx(out, ctx):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B4B4B4")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    vals, recs = ctx["vals"], ctx["recs"]
    wb = Workbook()

    # --- 总览 ---
    ws = wb.active
    ws.title = "总览"
    sheet_title(ws, "设备综合效率 OEE·总览", 10)
    ws["A2"] = (f"来源：{ctx['src']}　期间：{ctx['span']}　{ctx['n_equip']} 台设备、"
                f"{ctx['n_shift']} 个班次、{len(recs)} 条记录（参与计算 {len(vals)} 条）")
    ws["A2"].font = Font(size=10, color="555555")
    lt = ctx["lost"]
    plan = sum(r["plan"] or 0 for r in vals) or 1
    head = ["指标", "数值", "占计划时间", "说明"]
    sheet_head(ws, head, [18, 14, 14, 70], row=4)
    rows = [
        ["可用率", pct(ctx["avail"]), pct(ctx["avail"]), "实际运行 ÷ 计划运行：停机损失 = 计划 − 实际"],
        ["性能", pct(ctx["perf"]), pct(ctx["perf"]), "理论运行时间 ÷ 实际运行：速度损失 = 实际 − 理论"],
        ["良率", pct(ctx["qual"]), pct(ctx["qual"]), "良品 ÷ 总产量：质量损失 = 理论运行 × 不良率"],
        ["OEE", pct(ctx["oee"]), pct(ctx["oee"]), "可用率 × 性能 × 良率，也等于有效时间 ÷ 计划时间"],
        ["计划时间合计", f"{num(plan)} 分钟", "100%", "参与计算的记录的计划运行时间合计"],
        ["停机损失", f"{num(lt['down'])} 分钟", pct(lt["down"] / plan), "按原因分的帕累托见「损失帕累托」"],
        ["速度损失", f"{num(lt['speed'])} 分钟", pct(lt["speed"] / plan), "理论节拍 × 产量跑到实际运行里应有的时间差"],
        ["质量损失", f"{num(lt['quality'])} 分钟", pct(lt["quality"] / plan), "不良品按理论节拍应耗的时间"],
        ["有效时间", f"{num(lt['effective'])} 分钟", pct(lt["effective"] / plan), "真正产出良品的时间"],
    ]
    r = 5
    for row in rows:
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v)
            c.border = border
            c.alignment = Alignment(vertical="center", wrap_text=True)
        if row[0] == "OEE":
            for j in range(1, 5):
                ws.cell(r, j).font = Font(bold=True)
                ws.cell(r, j).fill = PatternFill("solid", fgColor=GOOD_FILL)
        r += 1
    ws.freeze_panes = "A5"

    # --- 明细 ---
    ws = wb.create_sheet("明细")
    sheet_title(ws, "明细（每条运行记录的三率损失分解）", 20)
    head = ["行号", "日期", "设备", "班次", "计划(分)", "实际运行(分)", "停机(分)", "停机原因",
            "理论节拍(秒/件)", "理论运行(分)", "总产量", "良品数", "可用率", "性能", "良率", "OEE",
            "停机损失(分)", "速度损失(分)", "质量损失(分)", "六大损失"]
    sheet_head(ws, head, [6, 11, 12, 9, 10, 11, 9, 16, 12, 11, 9, 9, 8, 8, 8, 8, 11, 11, 11, 14], row=3)
    r = 4
    for rec in recs:
        vals_ = [rec["row"], rec["date"], rec["equip"], rec["shift"], rec["plan"], rec["run2"],
                 rec["down2"], rec["reason"], rec["cycle"], rec["theo"], rec["output"],
                 rec["good2"], rec["avail"], rec["perf"], rec["qual"], rec["oee"],
                 rec["down_loss"], rec["speed_loss"], rec["qual_loss"], rec["cat"]]
        for j, v in enumerate(vals_, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j == 2:
                c.number_format = "yyyy-mm-dd"
                c.alignment = Alignment(horizontal="center")
            elif j in (13, 14, 15, 16):
                c.number_format = "0.0%"
            elif j >= 5:
                c.number_format = "0.0"
        if rec["oee"] is None:
            for j in range(1, 21):
                ws.cell(r, j).fill = PatternFill("solid", fgColor=BAD_FILL)
        r += 1
    ws.freeze_panes = "D4"

    # --- 按设备 ---
    ws = wb.create_sheet("按设备")
    sheet_title(ws, "按设备", 12)
    head = ["设备", "记录数", "计划(分)", "实际运行(分)", "停机损失(分)", "总产量", "良品数",
            "可用率", "性能", "良率", "OEE", "主要损失"]
    sheet_head(ws, head, [14, 8, 11, 12, 10, 10, 10, 9, 9, 9, 9, 26], row=3)
    r = 4
    for e in sorted(ctx["by_equip"].values(), key=lambda x: (x["oee"] if x["oee"] is not None else 9)):
        top = ctx["top_by_equip"].get(e["key"], "")
        row = [e["key"], e["n"], round(e["plan"], 1), round(e["run"], 1), round(e["downl"], 1),
               round(e["output"]), round(e["good"]), e["avail"], e["perf"], e["qual"], e["oee"], top]
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j in (8, 9, 10, 11):
                c.number_format = "0.0%"
        if e["oee"] is not None:
            fill = GOOD_FILL if e["oee"] >= 0.85 else (WARN_FILL if e["oee"] >= 0.65 else BAD_FILL)
            ws.cell(r, 11).fill = PatternFill("solid", fgColor=fill)
        r += 1
    ws.freeze_panes = "B4"

    # --- 按班次 ---
    ws = wb.create_sheet("按班次")
    sheet_title(ws, "按班次", 10)
    head = ["班次", "记录数", "计划(分)", "实际运行(分)", "停机损失(分)", "产量", "良品",
            "可用率", "性能", "良率", "OEE"]
    sheet_head(ws, head, [12, 8, 11, 12, 10, 10, 10, 9, 9, 9, 9], row=3)
    r = 4
    for e in sorted(ctx["by_shift"].values(), key=lambda x: (x["oee"] if x["oee"] is not None else 9)):
        row = [e["key"], e["n"], round(e["plan"], 1), round(e["run"], 1), round(e["downl"], 1),
               round(e["output"]), round(e["good"]), e["avail"], e["perf"], e["qual"], e["oee"]]
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j in (8, 9, 10, 11):
                c.number_format = "0.0%"
        r += 1
    ws.freeze_panes = "B4"

    # --- 损失帕累托 ---
    ws = wb.create_sheet("损失帕累托")
    sheet_title(ws, "停机损失帕累托（按原因）", 8)
    head = ["排名", "停机原因", "六大损失", "损失(分)", "占比", "累计占比", "记录数", "优先级"]
    sheet_head(ws, head, [7, 26, 16, 11, 9, 10, 8, 9], row=3)
    r = 4
    for e in ctx["par"]:
        row = [e["rank"], e["reason"], e["cat"], round(e["loss"], 1), e["share"], e["cum"],
               e["n"], e["prio"]]
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j in (5, 6):
                c.number_format = "0.0%"
        if e["prio"] == "P1":
            ws.cell(r, 8).fill = PatternFill("solid", fgColor=BAD_FILL)
        elif e["prio"] == "P2":
            ws.cell(r, 8).fill = PatternFill("solid", fgColor=WARN_FILL)
        r += 1
    ws.cell(r + 1, 2, "读法：按损失从大到小排，累计占比到 80% 的那几条就是主要损失（P1），"
                      "先把这几条打掉，OEE 才有明显变化。").font = Font(size=10, color="555555")
    ws.freeze_panes = "A4"

    # --- 六大损失 ---
    ws = wb.create_sheet("六大损失")
    sheet_title(ws, "六大损失（停机原因映射 + 速度损失 + 质量损失）", 7)
    head = ["损失类别", "损失(分)", "占比（占计划时间）", "来源原因", "改善方向", "验证指标"]
    sheet_head(ws, head, [18, 11, 16, 40, 52, 22], row=3)
    plan = sum(r["plan"] or 0 for r in vals) or 0
    r = 4
    for e in ctx["six"]:
        act, metric = CAT_ADVICE.get(e["cat"], CAT_ADVICE[OTHER])
        row = [e["cat"], round(e["loss"], 1), (e["loss"] / plan if plan else None),
               "、".join(dict.fromkeys(str(x) for x in e["from"])) or "—", act, metric]
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v)
            c.border = border
            c.alignment = Alignment(vertical="top", wrap_text=True)
            if j == 3:
                c.number_format = "0.0%"
        ws.row_dimensions[r].height = 46
        r += 1
    ws.freeze_panes = "A4"

    # --- 改善建议 ---
    ws = wb.create_sheet("改善建议")
    sheet_title(ws, "改善建议（按损失排序，P1 先做）", 9)
    head = ["优先级", "针对", "损失类别", "损失(分)", "占停机损失", "占计划时间",
            "建议动作", "验证指标", "时间"]
    sheet_head(ws, head, [8, 26, 16, 10, 12, 12, 60, 20, 22], row=3)
    r = 4
    for s in ctx["sug"]:
        row = [s["prio"], s["target"], s["cat"], round(s["loss"], 1), s["share"],
               s["share_plan"], s["act"], s["metric"], s["due"]]
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v)
            c.border = border
            c.alignment = Alignment(vertical="top", wrap_text=True)
            if j in (5, 6):
                c.number_format = "0.0%"
        ws.row_dimensions[r].height = 52
        if s["prio"] == "P1":
            ws.cell(r, 1).fill = PatternFill("solid", fgColor=BAD_FILL)
        r += 1
    if not ctx["sug"]:
        ws.cell(4, 1, "没有明确的损失项，先把记录填全（计划时间、停机原因、理论节拍、良品数）。")
    ws.freeze_panes = "A4"
    wb.save(str(out))


# ---------- 说明 Markdown ----------

def report_md(ctx):
    vals, recs = ctx["vals"], ctx["recs"]
    plan = sum(r["plan"] or 0 for r in vals) or 1
    lt = ctx["lost"]
    L = [f"# OEE 说明（{ctx['span']}）", "",
         f"- 来源：{ctx['src']}",
         f"- 记录：{len(recs)} 条，参与计算 {len(vals)} 条"
         + (f"，{len(recs) - len(vals)} 条因数据问题不参与" if len(recs) > len(vals) else ""),
         f"- 设备 {ctx['n_equip']} 台，班次 {ctx['n_shift']} 个，计划时间合计 {num(plan)} 分钟",
         f"- OEE：**{pct(ctx['oee'])}**（可用率 {pct(ctx['avail'])} × 性能 {pct(ctx['perf'])} "
         f"× 良率 {pct(ctx['qual'])}）",
         "", "## 公式", "",
         "| 指标 | 公式 | 在本表里怎么取数 |", "|---|---|---|",
         "| 可用率 | 实际运行时间 ÷ 计划运行时间 | 两个都填了就用表里的；缺一个就用「计划 − 停机」或「计划 − 运行」倒推 |",
         "| 性能 | 理论运行时间 ÷ 实际运行时间 | 理论运行时间 = 理论节拍（秒/件）× 总产量 ÷ 60；"
         "或者 = 总产量 ÷ 理论产能（件/小时）× 60 |",
         "| 良率 | 良品数 ÷ 总产量 | 良品数没填但有不良数的，用总产量 − 不良数 |",
         "| OEE | 可用率 × 性能 × 良率 | 也等于「良品对应的理论时间 ÷ 计划时间」，两条路结果一致 |",
         "",
         "## 损失怎么拆", "",
         "计划时间拆成四段，加起来正好等于计划时间：",
         "",
         "```",
         "计划时间 = 停机损失 + 速度损失 + 质量损失 + 有效时间",
         "停机损失 = 计划运行 − 实际运行          （可用率损失）",
         "速度损失 = 实际运行 − 理论运行时间      （性能损失，理论运行超过实际时可能是负的）",
         "质量损失 = 理论运行时间 × (1 − 良率)    （不良品按理论节拍应耗的时间）",
         "有效时间 = 理论运行时间 × 良率          （OEE = 有效时间 ÷ 计划时间）",
         "```",
         "",
         f"本表实际：停机 {num(lt['down'])} 分（{pct(lt['down'] / plan)}）、"
         f"速度 {num(lt['speed'])} 分（{pct(lt['speed'] / plan)}）、"
         f"质量 {num(lt['quality'])} 分（{pct(lt['quality'] / plan)}）、"
         f"有效 {num(lt['effective'])} 分（{pct(lt['effective'] / plan)}）。",
         "",
         "### 算一遍（用一条记录核对）", "",
         "计划 480 分钟、实际运行 400 分钟、停机 80 分钟、理论节拍 2 秒/件、总产量 11000 件、良品 10560 件：",
         "",
         "- 可用率 = 400 ÷ 480 = **83.3%**",
         "- 理论运行时间 = 2 秒 × 11000 件 ÷ 60 = 366.7 分钟；性能 = 366.7 ÷ 400 = **91.7%**",
         "- 良率 = 10560 ÷ 11000 = **96.0%**",
         "- OEE = 83.3% × 91.7% × 96.0% = **73.3%**（也 = 366.7 × 96% ÷ 480）",
         "- 损失：停机 80 分 + 速度 33.3 分 + 质量 14.7 分 + 有效 352 分 = 480 分",
         "",
         "## 口径（先说清楚，不然后面对不上）", "",
         "1. **计划运行时间**是这一班「应该开机生产」的时间：含计划内的换型、班前会、保养吗？各厂口径不同，"
         "但同一份报告里必须一致；换型算进计划时间的，换型损失进可用率；算计划外的，换型时间要单独记。",
         "2. **停机时间**按「计划 − 实际」算损失，保证三段损失加起来等于计划时间；表里另填的停机时间只用来核对，"
         "两者差得多说明有漏记（换型、待料、开会）或计划时间含了非生产时间。",
         "3. **理论节拍**按设备的额定能力填，不要用「历史最好」或「平均」，更不要为了好看调快——"
         "性能超过 105% 就是数据有问题。",
         "4. **总产量**含不良；良品数填合格品。返工品算不算良品按公司质量口径，但同一份报告里要一致。",
         "5. **六大损失映射**：停机原因按关键词归到设备故障、换型调整、空转与短暂停机、速度降低、"
         "质量缺陷与返工、启动与良率损失；关键词认不出的归「其他（未分类）」，用 --loss-map 可以自己指定映射表。",
         "6. **优先级**：按损失从大到小累加，累计到 80% 的算 P1（本月做），到 95% 的算 P2（本季度），"
         "剩下的是 P3（排期观察）；单条占比超过 20% 的直接进 P1。",
         "",
         "## 主要损失和改善优先级", "",
         "| 排名 | 停机原因 | 损失(分) | 占比 | 累计 | 优先级 |", "|---|---|---|---|---|---|"]
    if ctx["par"]:
        for e in ctx["par"][:10]:
            L.append(f"| {e['rank']} | {e['reason']} | {num(e['loss'])} | {pct(e['share'])} | "
                     f"{pct(e['cum'])} | {e['prio']} |")
    else:
        L.append("| — | 没有停机损失记录 | — | — | — | — |")
    L += ["", "## 按设备", "", "| 设备 | 计划(分) | 停机损失(分) | 可用率 | 性能 | 良率 | OEE | 主要损失 |",
          "|---|---|---|---|---|---|---|---|"]
    for e in sorted(ctx["by_equip"].values(), key=lambda x: (x["oee"] if x["oee"] is not None else 9)):
        L.append(f"| {e['key']} | {num(e['plan'])} | {num(e['downl'])} | {pct(e['avail'])} | "
                 f"{pct(e['perf'])} | {pct(e['qual'])} | {pct(e['oee'])} | "
                 f"{ctx['top_by_equip'].get(e['key'], '—')} |")
    L += ["", "## 改善建议", ""]
    if ctx["sug"]:
        for s in ctx["sug"]:
            L.append(f"- **{s['prio']}｜{s['target']}**（损失 {num(s['loss'])} 分，"
                     f"占停机损失 {pct(s['share'])}、占计划时间 {pct(s['share_plan'])}）："
                     f"{s['act']}验证指标：{s['metric']}。{s['due']}。")
    else:
        L.append("- 没有明确的损失项：先把计划时间、停机原因、理论节拍、良品数填全。")
    L += ["", "## 数据问题", ""]
    if ctx["issues_bad"] or ctx["issues_warn"]:
        for it in ctx["issues"][:12]:
            mark = "✘" if it["kind"] in [k for k, lv, _ in KINDS if lv == "✘"] else "⚠"
            L.append(f"- {mark} {it['equip']}｜{it['text']} → {it['fix']}")
        if len(ctx["issues"]) > 12:
            L.append(f"- …另有 {len(ctx['issues']) - 12} 条，跑 check 看全部")
    else:
        L.append("- 没发现问题。")
    L += ["", "## 没算的", "",
          "- 设备日历时间、班次外的待机：OEE 只从计划运行时间算起，不把下班、节假日算成损失。",
          "- 换型时间要不要算进计划时间、返工算不算良品、多台设备并线怎么分摊，按公司口径定，脚本不替你定。",
          "- 没有做停机原因之间的关联分析（同一原因跨设备、跨班次的时间分布看「按设备」「按班次」两张表）。",
          "", f"> {DISCLAIM}"]
    return "\n".join(L) + "\n"


# ---------- 命令 ----------

def load_loss_map(path):
    if not path:
        return {}
    f = hk.need_file(path, ".xlsx", ".xlsm", ".csv")
    from openpyxl import load_workbook
    wb = load_workbook(str(f), read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    wb.close()
    if not rows:
        raise hk.UserError(f"{f.name} 是空的：第一行写「停机原因」「损失类别」，下面一行一条")
    cols = match_headers(rows[0])
    jr = cols.get("reason")
    jc = None
    for j, h in enumerate(rows[0]):
        if re.search(r"类别|分类|六大|损失类型", norm(h)) and j != jr:
            jc = j
            break
    if jr is None or jc is None:
        raise hk.UserError(f"{f.name} 表头要有「停机原因」和「损失类别」两列")
    out = {}
    for r in rows[1:]:
        reason = sval(cell(r, jr)).strip()
        cat = sval(cell(r, jc)).strip()
        if not reason or not cat:
            continue
        cat = next((c for c in CATS if c == cat), None) or \
            next((c for c in CATS if c[:2] in cat or cat[:2] in c), None) or OTHER
        out[reason] = cat
    return out


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    rows, sheet = read_book(f, getattr(a, "sheet", None))
    hit = detect_header(rows)
    if not hit:
        raise hk.UserError(f"{f.name} 里没认出表头。第一行至少要写「设备」「计划运行时间」「总产量」，"
                           f"再加「理论节拍」或「理论产能」；没有示例表先跑 sample 造一份。")
    hrow, cols, hdr = hit
    miss = [NEED[k] for k in ("equip", "plan", "output") if k not in cols]
    if not ({"cycle", "capacity"} & set(cols)):
        miss.append(NEED["cycle"])
    if "good" not in cols and "defect" not in cols:
        miss.append(NEED["good"])
    if miss:
        raise hk.UserError("没认出 " + "；".join(miss) + "。表头放在前几行、别合并单元格；"
                           "没有表可以先跑 sample 造一份示例。")
    recs = parse_records(rows, hrow, cols, hdr)
    if not recs:
        raise hk.UserError(f"{f.name} 表头在第 {hrow + 1} 行，下面一条数据都没有；没有记录先跑 sample。")
    lmap = load_loss_map(getattr(a, "loss_map", None))
    for rec in recs:
        if lmap:
            hit_cat = lmap.get(rec["reason"].strip())
            if hit_cat:
                rec["cat_fixed"] = hit_cat
        compute(rec)
        if lmap and rec.get("cat_fixed"):
            rec["cat"] = rec["cat_fixed"]
    return f, sheet, hrow, cols, recs, lmap


def context(f, sheet, hrow, cols, recs, lmap):
    vals = [r for r in recs if valid(r)]
    issues = audit(recs)
    by_equip = agg(vals, "equip")
    by_shift = agg(vals, "shift")
    par, down_total = pareto(vals)
    six, six_total = six_losses(vals, par)
    plan_total = sum(r["plan"] or 0 for r in vals) or 0
    dates = sorted({r["date"] for r in recs if r["date"]})
    span = f"{dates[0]:%Y-%m-%d} ~ {dates[-1]:%Y-%m-%d}" if dates else "日期认不出"
    oee_all = (sum(r["eff"] or 0 for r in vals) / plan_total) if plan_total else None
    top = {}
    for r in vals:
        if r["down_loss"] and r["down_loss"] > 0:
            cur = top.get(r["equip"])
            if cur is None or r["down_loss"] > cur[1]:
                top[r["equip"]] = (r["reason"] or "（未填原因）", r["down_loss"])
    nbad, nwarn = issue_count(issues)
    ctx = {
        "src": f"{f.name}（工作表「{sheet}」）", "recs": recs, "vals": vals,
        "avail": (sum(r["run2"] or 0 for r in vals) / plan_total) if plan_total else None,
        "perf": (sum(r["theo"] or 0 for r in vals) / sum(r["run2"] or 0 for r in vals))
        if sum(r["run2"] or 0 for r in vals) else None,
        "qual": (sum(r["good2"] or 0 for r in vals) / sum(r["output"] or 0 for r in vals))
        if sum(r["output"] or 0 for r in vals) else None,
        "oee": oee_all, "by_equip": by_equip, "by_shift": by_shift,
        "par": par, "six": six, "span": span,
        "lost": lost_time(vals), "issues": issues, "issues_bad": nbad, "issues_warn": nwarn,
        "n_equip": len({r["equip"] for r in recs}), "n_shift": len({r["shift"] for r in recs}),
        "top_by_equip": {k: (f"{v[0]} {num(v[1])} 分") for k, v in top.items()},
    }
    ctx["sug"] = suggestions(par, six, plan_total or 1)
    return ctx


def cmd_check(a):
    f, sheet, hrow, cols, recs, lmap = load(a)
    print(f"检查：{f.name}（工作表「{sheet}」，表头第 {hrow + 1} 行，数据 {len(recs)} 行）")
    print("认出：" + "、".join(FIELD_CN[k] for k in ORDER if k in cols))
    if lmap:
        print(f"损失映射：{len(lmap)} 条自定义映射（--loss-map）")
    ctx = context(f, sheet, hrow, cols, recs, lmap)
    if not ctx["vals"]:
        print("\n没有一条记录能把三率算全，先看下面的问题。")
    if not ctx["issues"]:
        print("\n没发现问题：计划时间、运行、停机、节拍、产量、良品都对得上，也没有重复行。")
    else:
        print_issues(ctx["issues"])
    nbad, nwarn = ctx["issues_bad"], ctx["issues_warn"]
    print(f"\n汇总：{len(recs)} 条记录，参与计算 {len(ctx['vals'])} 条；✘ {nbad} 条，⚠ {nwarn} 条")
    if nbad:
        print("先改 ✘ 的（计划/运行/停机对不上、良品大于总产量、节拍缺失），改完再跑一遍 check，再 report。")
    elif nwarn:
        print("只有提醒项，可以直接 report；原因为空的那几条补上，帕累托才准。")
    return 0


def cmd_report(a):
    f, sheet, hrow, cols, recs, lmap = load(a)
    ctx = context(f, sheet, hrow, cols, recs, lmap)
    if not ctx["vals"]:
        raise hk.UserError("没有一条记录能把可用率、性能、良率算全：先跑 check 看哪些字段缺了。")
    print(f"读表：{f.name}（工作表「{sheet}」）　{len(recs)} 条记录，参与计算 {len(ctx['vals'])} 条")
    print(f"期间：{ctx['span']}　设备 {ctx['n_equip']} 台　班次 {ctx['n_shift']} 个")
    print("认出：" + "、".join(FIELD_CN[k] for k in ORDER if k in cols)
          + (f"　损失映射 {len(lmap)} 条" if lmap else ""))
    print(f"\nOEE {pct(ctx['oee'])}（可用率 {pct(ctx['avail'])} × 性能 {pct(ctx['perf'])} "
          f"× 良率 {pct(ctx['qual'])}）")
    lt, plan = ctx["lost"], sum(r["plan"] or 0 for r in ctx["vals"]) or 1
    print(f"损失：停机 {num(lt['down'])} 分（{pct(lt['down'] / plan)}）、"
          f"速度 {num(lt['speed'])} 分（{pct(lt['speed'] / plan)}）、"
          f"质量 {num(lt['quality'])} 分（{pct(lt['quality'] / plan)}）")

    print("\n按设备：")
    print_table(["设备", "计划(分)", "停机损失(分)", "可用率", "性能", "良率", "OEE"],
                [[e["key"], num(e["plan"]), num(e["downl"]), pct(e["avail"]), pct(e["perf"]),
                  pct(e["qual"]), pct(e["oee"])]
                 for e in sorted(ctx["by_equip"].values(),
                                 key=lambda x: (x["oee"] if x["oee"] is not None else 9))])
    if len(ctx["by_shift"]) > 1:
        print("\n按班次：")
        print_table(["班次", "计划(分)", "停机损失(分)", "可用率", "性能", "良率", "OEE"],
                    [[e["key"], num(e["plan"]), num(e["downl"]), pct(e["avail"]), pct(e["perf"]),
                      pct(e["qual"]), pct(e["oee"])]
                     for e in sorted(ctx["by_shift"].values(),
                                     key=lambda x: (x["oee"] if x["oee"] is not None else 9))])
    if ctx["par"]:
        print("\n停机损失帕累托（前 5）：")
        print_table(["排名", "原因", "损失(分)", "占比", "累计", "优先级"],
                    [[e["rank"], clip(e["reason"], 22), num(e["loss"]), pct(e["share"]),
                      pct(e["cum"]), e["prio"]] for e in ctx["par"][:5]])

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx = hk.new_path(outdir / "OEE分析.xlsx")
    md = hk.new_path(outdir / "OEE说明.md")
    write_xlsx(xlsx, ctx)
    md.write_text(report_md(ctx), encoding="utf-8")
    print("\n已生成：")
    print(f"  {xlsx}")
    print("    7 张表：总览、明细（三率和损失分解）、按设备、按班次、损失帕累托、六大损失、改善建议")
    print(f"  {md}（公式、损失怎么拆、口径、算例、优先级）")
    nbad, nwarn = ctx["issues_bad"], ctx["issues_warn"]
    if nbad or nwarn:
        print(f"\n数据问题：✘ {nbad} 条、⚠ {nwarn} 条（先跑 check 看怎么改，改完再出一遍）")
    if ctx["sug"]:
        p1 = [s for s in ctx["sug"] if s["prio"] == "P1"]
        if p1:
            print("\nP1（本月先做）：" + "、".join(clip(s["target"], 18) for s in p1[:4]))
    print("\n下一步：把「损失帕累托」发给设备主管，P1 的那几条定人定时间；"
          "口径（换型算不算计划时间、返工算不算良品）先在会上统一，再对比不同月的数据。")
    print("\n" + DISCLAIM)
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()

    head = ["日期", "设备", "班次", "计划运行时间(分钟)", "实际运行时间(分钟)", "停机时间(分钟)",
            "停机原因", "理论节拍(秒/件)", "总产量(件)", "良品数(件)", "备注"]
    days = [date(2026, 12, 1), date(2026, 12, 2), date(2026, 12, 3)]
    equip = [("CNC-01", 2.0), ("CNC-02", 3.4), ("注塑机-A", 11.5)]
    reasons = ["设备故障停机", "换型调整", "缺料待机", "模具卡料", "设备故障停机", "换模调机"]
    downs = [40, 25, 12, 30, 60, 18]
    rows = []
    # 第一条是标定行：480 / 400 / 80 / 2 秒 / 11000 / 10560
    rows.append([days[0], "CNC-01", "白班", 480, 400, 80, "设备故障停机", 2.0, 11000, 10560,
                 "标定行：可用率 83.3%、性能 91.7%、良率 96%、OEE 73.3%"])
    i = 1
    for d in days:
        for e, cyc in equip:
            for sh in ("白班", "夜班"):
                if (d, e, sh) == (days[0], "CNC-01", "白班"):
                    continue
                down = downs[i % len(downs)]
                run = 480 - down
                out = int(run * 60 / cyc * 0.93)
                good = int(out * (0.94 + 0.01 * (i % 4)))
                rows.append([d, e, sh, 480, run, down, reasons[i % len(reasons)], cyc, out, good, ""])
                i += 1
    # 故意留的问题（放在 12-04，是补录的异常记录，和正常记录不重复）
    d4 = date(2026, 12, 4)
    rows.append([d4, "注塑机-A", "夜班", 480, 470, 10, "模具卡料", 11.5, 2380, 2420,
                 "故意填错：良品比总产量还多"])
    rows.append([d4, "CNC-02", "白班", 480, 445, 35, "换型调整", None, 7200, 6900,
                 "故意留空：理论节拍没填"])
    rows.append([d4, "CNC-01", "夜班", 480, 440, 50, "缺料待机", 2.0, 11800, 11200,
                 "故意填错：停机+运行=490，比计划多 10 分钟"])

    wb = Workbook()
    ws = wb.active
    ws.title = "运行记录"
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, r in enumerate(rows, 2):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 1:
                c.number_format = "yyyy-mm-dd"
                c.alignment = Alignment(horizontal="center")
    for j, w in enumerate([12, 12, 8, 18, 18, 14, 16, 16, 12, 12, 42], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"
    xlsx = hk.new_path(outdir / "设备运行记录.xlsx")
    wb.save(str(xlsx))

    print(f"已存：{xlsx}（{len(rows)} 行：3 台设备 × 2 个班次 × 3 天，再加 12-04 的 3 条异常补录）")
    print("  第一条是标定行：计划 480、实际 400、停机 80、节拍 2 秒/件、产量 11000、良品 10560，")
    print("  应该是 可用率 83.3%、性能 91.7%、良率 96%、OEE 73.3%，可以直接拿计算器核对。")
    print("这份示例故意留了几处问题，用来试 check 能不能找出来：")
    print("  · 注塑机-A 夜班 12-04：良品 2420 > 总产量 2380（填反了）")
    print("  · CNC-02 白班 12-04：理论节拍空着（性能算不出来）")
    print("  · CNC-01 夜班 12-04：停机 50 + 运行 440 = 490，比计划 480 多 10 分钟")
    print("\n接着跑：check 设备运行记录.xlsx　→　report 设备运行记录.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            print(f"openpyxl {openpyxl.__version__}：能读运行记录、能写 OEE 表")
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
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    # 用标定数据自检一遍算法
    rec = {"plan": 480.0, "run": None, "down": 80.0, "reason": "设备故障停机", "cycle": 2.0,
           "capacity": None, "output": 11000.0, "good": 10560.0, "defect": None}
    compute(rec)
    got = (rec["avail"], rec["perf"], rec["qual"], rec["oee"])
    want = (400 / 480, (2 * 11000 / 60) / 400, 10560 / 11000,
            (400 / 480) * ((2 * 11000 / 60) / 400) * (10560 / 11000))
    good = all(abs(a - b) < 1e-9 for a, b in zip(got, want))
    print(f"算法自检：可用率 {pct(got[0])}、性能 {pct(got[1])}、良率 {pct(got[2])}、"
          f"OEE {pct(got[3])}（标定值 83.3% / 91.7% / 96.0% / 73.3%）")
    if not good:
        ok = False
        print("算法自检没对上，本文件的 compute 被改过？")
    print("这个技能在本机运行：不联网、不用 Key、不上传设备数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺东西，先按上面的提示处理。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="oe.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    for name, help_ in (("check", "检查运行记录：时间对不对、良品是否超产量、节拍缺没缺"),
                        ("report", "出 OEE Excel 和说明 Markdown")):
        c = s.add_parser(name, help=help_)
        c.add_argument("file")
        c.add_argument("--sheet", help="Excel 里第几张表")
        c.add_argument("--loss-map", help="停机原因 → 六大损失的映射表（可选）")
        if name == "report":
            c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造一份示例运行记录，故意留几处问题")
    c.add_argument("--out-dir")

    return hk.run(p, {"check": cmd_check, "report": cmd_report, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
