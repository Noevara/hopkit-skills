"""计量器具校准计划：读器具台账（编号、名称、型号、精度/量程、使用部门、存放位置、上次校准日、
校准周期月数、校准方式 内校/外校、校准机构、预计费用），算下次到期日（上次校准日 + 周期月数，
月末按当月最后一天收口）、剩余天数和状态（正常 / 30 天内 / 已超期），按月份排未来 12 个月的
送检计划（每月多少台、内校多少、外校多少），出计划 Excel（台账、按月份计划、超期清单、送检清单）、
到期提醒 .ics（到期前 30 天和 7 天）和校准记录表 Word（每台一页，留给校准机构填）。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import hashlib
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

DISCLAIM = ("计划只按台账里的上次校准日和周期推算，校准周期以公司计量管理制度和器具检定规程"
            "（JJG / JJF）为准；到期日算出来是「最晚该校准的那一天」，实际送检要留出外校机构的"
            "排队和证书出具时间（一般提前 2–4 周）。")

WARN_DAYS = 30          # 到期前多少天算「30 天内」
URGE_DAYS = 7           # 日历里再提前 7 天提醒一次
MONTHS_AHEAD = 12       # 月度计划排多少个月

HEAD_FILL = "DCE6F1"
WARN_FILL = "FFF2CC"
BAD_FILL = "F8CBAD"
OK_FILL = "E2EFDA"

ALIASES = {
    "no": ("器具编号", "计量编号", "设备编号", "仪器编号", "器具号", "资产编号", "编号"),
    "name": ("器具名称", "计量器具名称", "设备名称", "仪器名称", "名称", "器具"),
    "model": ("型号规格", "规格型号", "型号", "规格"),
    "spec": ("精度等级", "准确度等级", "精度", "准确度", "分度值", "最小读数", "最小分度值"),
    "range": ("测量范围", "量程", "范围"),
    "dept": ("使用部门", "所属部门", "使用单位", "部门", "使用车间", "车间"),
    "loc": ("存放位置", "存放地点", "安装位置", "存放处", "位置", "使用地点"),
    "last": ("上次校准日期", "上次校准日", "上次检定日期", "上次检定日", "最近校准日期",
             "校准日期", "检定日期", "上次校准", "上次检定"),
    "cycle": ("校准周期月数", "检定周期月数", "校准周期(月)", "检定周期(月)", "校准周期",
              "检定周期", "周期月数", "周期"),
    "mode": ("校准方式", "检定方式", "校准类型", "校准类别", "方式"),
    "org": ("校准机构", "检定机构", "校准单位", "检定单位", "计量机构", "检测机构", "机构"),
    "fee": ("预计费用", "校准费用", "检定费用", "费用", "单价", "金额", "预算"),
}

ROLE_ORDER = ["no", "name", "model", "spec", "range", "dept", "loc", "last", "cycle",
              "mode", "org", "fee"]

ROLE_NAME = {
    "no": "编号", "name": "名称", "model": "型号", "spec": "精度", "range": "量程",
    "dept": "使用部门", "loc": "存放位置", "last": "上次校准日", "cycle": "周期(月)",
    "mode": "校准方式", "org": "校准机构", "fee": "预计费用",
}

EXCLUDE = ("合计", "小计", "总计", "序号", "备注", "说明")

IN_HOUSE = ("内校", "内部校准", "内部检定", "自校", "自检", "自己校准", "内部")
OUTSIDE = ("外校", "外部校准", "外部检定", "委外", "外委", "送检", "外检", "第三方", "外部")

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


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
    s = re.sub(r"[\s\u00a0]+", "", s)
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


def money(x):
    return "—" if x is None else f"{x:,.0f}"


def clip(s, n):
    s = str(s or "")
    return s if dw(s) <= n else s[:max(1, n - 1)] + "…"


def fmt_d(d):
    return "" if d is None else d.isoformat()


# ---------- 日期 ----------

def parse_date(v):
    """认日期：datetime、Excel 日期序列号、2026-01-15、2026/1/15、2026年1月15日、20260115"""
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


def last_day(y, m):
    if m == 12:
        return date(y, 12, 31)
    return date(y, m + 1, 1) - timedelta(days=1)


def add_months(d, n):
    """加减整月：月末按当月最后一天收口（1 月 31 日 + 1 个月 = 2 月 28/29 日）。
    返回 (日期, 是否收口)。"""
    y, m0 = divmod(d.month - 1 + int(n), 12)
    y += d.year
    m = m0 + 1
    day = min(d.day, last_day(y, m).day)
    return date(y, m, day), day != d.day


def base_date(a):
    t = getattr(a, "today", None)
    if t:
        d = parse_date(t)
        if d is None:
            raise hk.UserError("--today 要写成 2026-06-30 这样")
        return d
    return date.today()


# ---------- 表头 ----------

def detect_columns(headers):
    """先精确匹配，再按最长别名匹配，避免「上次校准日」被「校准周期」抢走"""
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
            if i in used or not h or any(t in h for t in EXCLUDE):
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


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r)
        score = len(cols) + (3 if "no" in cols else 0) + (2 if "name" in cols else 0) \
            + (2 if "last" in cols else 0)
        if score > best[0]:
            best = (score, i, cols)
    return best[1], best[2]


def read_rows(f, sheet=None):
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        import csv
        import io
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)], "CSV"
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
        best = None
        for name in names:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if not rows:
                continue
            if len(rows) > 20000:
                rows = rows[:20000]
            _, cols = find_header(rows)
            score = len(cols) + (3 if "no" in cols else 0) + (2 if "name" in cols else 0) \
                + (2 if "last" in cols else 0)
            if best is None or score > best[0]:
                best = (score, name, rows)
        if best is None:
            raise hk.UserError("这个 Excel 是空的")
        return best[2], best[1]
    finally:
        wb.close()


# ---------- 数值 ----------

def cell(r, j):
    return r[j] if j is not None and j < len(r) else None


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "")
    s = s.replace("¥", "").replace("元", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)", s)
    return float(m.group(1)) if m else None


def to_months(v):
    """校准周期换算成整月。返回 (月数, 是否认得出, 提示)。
    认：12、12个月、1年、半年、2季度；写天数的按 30 天 = 1 个月折算并提示。"""
    if v is None or isinstance(v, bool):
        return None, True, ""
    if isinstance(v, (int, float)):
        return int(round(float(v))), True, ""
    s = str(v).strip().replace("　", " ").replace(" ", "")
    if not s:
        return None, True, ""
    if s in ("半年",):
        return 6, True, ""
    if "季度" in s or "季" in s:
        m = re.search(r"(\d+(?:\.\d+)?)", s)
        q = float(m.group(1)) if m else 1.0
        return int(round(q * 3)), True, ""
    m = re.fullmatch(r"(\d+(?:\.\d+)?)(个?)(月|年|天|日)?", s)
    if not m:
        return None, False, ""
    x = float(m.group(1))
    unit = m.group(3) or ""
    if unit == "年":
        return int(round(x * 12)), True, ""
    if unit in ("天", "日"):
        return int(round(x / 30)), True, "周期写的是天数，已按 30 天 = 1 个月折算"
    return int(round(x)), True, ""


def mode_kind(v):
    s = str(v or "").strip()
    if not s:
        return "unknown"
    if any(k in s for k in IN_HOUSE):
        return "inner"
    if any(k in s for k in OUTSIDE):
        return "outer"
    return "unknown"


# ---------- 记录 ----------

def parse_rows(rows, hrow, cols):
    recs = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(sval(c) for c in r):
            continue
        if any(t in sval(cell(r, cols[k])) for t in EXCLUDE
               for k in ("no", "name") if k in cols):
            continue
        raw_cycle = cell(r, cols.get("cycle"))
        cyc, cyc_ok, cyc_note = to_months(raw_cycle)
        raw_fee = cell(r, cols.get("fee"))
        fee, fee_ok = to_num(raw_fee), True
        if raw_fee is not None and sval(raw_fee).strip() and fee is None:
            fee_ok = False
        recs.append({
            "row": i + 1,
            "no": sval(cell(r, cols.get("no"))),
            "name": sval(cell(r, cols.get("name"))),
            "model": sval(cell(r, cols.get("model"))),
            "spec": sval(cell(r, cols.get("spec"))),
            "range": sval(cell(r, cols.get("range"))),
            "dept": sval(cell(r, cols.get("dept"))),
            "loc": sval(cell(r, cols.get("loc"))),
            "raw_last": cell(r, cols.get("last")),
            "last": parse_date(cell(r, cols.get("last"))),
            "raw_cycle": raw_cycle,
            "cycle": cyc,
            "cycle_ok": cyc_ok,
            "cycle_note": cyc_note,
            "mode": sval(cell(r, cols.get("mode"))),
            "mode_kind": mode_kind(cell(r, cols.get("mode"))),
            "org": sval(cell(r, cols.get("org"))),
            "raw_fee": raw_fee,
            "fee": fee,
            "fee_ok": fee_ok,
        })
    return recs


def enrich(rec, today):
    it = dict(rec)
    it["due"] = None
    it["clamped"] = False
    it["left"] = None
    it["status"] = "无法排期"
    if it["last"] is not None and it["cycle"] is not None and it["cycle"] > 0:
        due, clamped = add_months(it["last"], it["cycle"])
        it["due"] = due
        it["clamped"] = clamped
        it["left"] = (due - today).days
        if it["left"] < 0:
            it["status"] = "已超期"
        elif it["left"] <= WARN_DAYS:
            it["status"] = "30 天内"
        else:
            it["status"] = "正常"
    return it


def label(it):
    a, b = it["no"], it["name"]
    return f"{a} {b}".strip() or "（没填编号）"


def spec_text(it):
    a, b = it["spec"], it["range"]
    if a and b:
        return f"{a} / {b}"
    return a or b


# ---------- 数据检查 ----------

def validate(items, cols, today):
    """返回 [(✘/⚠/·, 是哪个器具, 第几行, 什么问题, 怎么改)]"""
    out = []

    def add(lv, who, row, what, fix):
        out.append((lv, who, row, what, fix))

    seen = {}
    for it in items:
        who = label(it)
        if not it["no"]:
            add("✘", it["name"] or "（没编号）", it["row"], "编号空着",
                "填上器具编号，和铭牌、校准证书上的编号一致；没有编号的器具排不进计划、也对不上证书")
        else:
            seen.setdefault(norm(it["no"]), []).append(it)
        if not it["name"]:
            add("✘", it["no"], it["row"], "名称空着",
                "填上器具名称（如「数显卡尺」），送检清单和记录表都要用它")
        if it["raw_last"] in (None, "") or (isinstance(it["raw_last"], str)
                                           and not it["raw_last"].strip()):
            add("✘", who, it["row"], "上次校准日空着",
                "填上次校准（检定）的日期，写成 2026-01-15；新买还没校准过的，先按送检日期填，"
                "并在备注写明「新购未校准」")
        elif it["last"] is None:
            add("✘", who, it["row"],
                f"上次校准日写的是「{clip(sval(it['raw_last']), 16)}」，认不出",
                "改成 2026-01-15 这样的年月日；只写「1月15日」没有年份的认不出，补上年份")
        elif it["last"] > today:
            add("✘", who, it["row"],
                f"上次校准日是 {it['last']:%Y-%m-%d}，比基准日还晚",
                "多半是年份写错；对着校准证书上的日期改过来。不改的话到期日会往后推，"
                "超期的器具被当成正常")
        if not it["cycle_ok"]:
            add("✘", who, it["row"],
                f"校准周期写的是「{clip(sval(it['raw_cycle']), 14)}」，认不出",
                "周期按月填整数，如 6、12、24；也可以写「1年」「半年」，脚本会折算")
        elif it["cycle"] is None:
            add("✘", who, it["row"], "校准周期空着",
                "填周期月数（常用 6、12、24），按检定规程或公司计量管理制度上的周期填")
        elif it["cycle"] <= 0:
            add("✘", who, it["row"], f"校准周期是 {num(it['cycle'])} 个月",
                "周期要写正数：0 或负数排不出到期日，这台器具会从计划里漏掉。"
                "周期性校准的一般写 6 或 12，一次性检定的写「首次」并停用")
        elif it["cycle_note"]:
            add("⚠", who, it["row"], it["cycle_note"] + f"（按 {it['cycle']} 个月算）",
                "确认折算对得上规程要求；能直接写月数就写月数，免得后面看混")
        if not it["mode"]:
            add("⚠", who, it["row"], "校准方式空着",
                "填「内校」或「外校」：内校的排本厂计量室，外校的要上送检清单、占预算")
        elif it["mode_kind"] == "unknown":
            add("⚠", who, it["row"],
                f"校准方式写的是「{clip(it['mode'], 12)}」，既不是内校也不是外校",
                "改成「内校」或「外校」；委外、送检、第三方统一写「外校」")
        if it["mode_kind"] == "outer" and not it["org"]:
            add("✘", who, it["row"], "是外校，但没写校准机构",
                "填上送哪家（如省计量院、市计量所）；外校没机构就没法预约、没法比价，"
                "证书回来也对不上号")
        if not it["fee_ok"]:
            add("⚠", who, it["row"],
                f"预计费用写的是「{clip(sval(it['raw_fee']), 12)}」，不是数字",
                "填数字（元），如 180；不确定的留空，别写「待定」，留空在送检清单里会标「待询价」")
        if not spec_text(it):
            add("⚠", who, it["row"], "精度和量程都空着",
                "补上精度等级和量程（如 0.01mm、0-150mm）；校准结果合不合格要拿它判，"
                "记录表上也要写")

    for k, rs in seen.items():
        if len(rs) < 2:
            continue
        rows = "、".join(str(r["row"]) for r in rs)
        names = "、".join(r["name"] or "（没名称）" for r in rs[:3])
        add("✘", rs[0]["no"], None,
            f"编号重复 {len(rs)} 次（第 {rows} 行：{names}）",
            "一台器具一个编号。同一台重复登记的把两条并成一条；确实不同的（比如同型号买了两把），"
            "在编号后面加序号 -01、-02，和铭牌一起改")
    return out


# ---------- 汇总 ----------

def month_window(today):
    out, y, m = [], today.year, today.month
    for _ in range(MONTHS_AHEAD):
        out.append((y, m))
        m += 1
        if m > 12:
            y, m = y + 1, 1
    return out


def month_plan(items, today):
    keys = month_window(today)
    agg = {k: {"total": 0, "inner": 0, "outer": 0, "unknown": 0, "items": []} for k in keys}
    for it in items:
        if it["due"] is None:
            continue
        k = (it["due"].year, it["due"].month)
        if k not in agg:
            continue
        a = agg[k]
        a["total"] += 1
        a["items"].append(it)
        a[it["mode_kind"]] += 1
    return [(k, agg[k]) for k in keys]


def window_end(today):
    y, m = month_window(today)[-1]
    return last_day(y, m)


def counts(items):
    c = {"正常": 0, "30 天内": 0, "已超期": 0, "无法排期": 0}
    for it in items:
        c[it["status"]] = c.get(it["status"], 0) + 1
    return c


def outer_list(items, today):
    end = window_end(today)
    return sorted([it for it in items if it["mode_kind"] == "outer" and it["due"] is not None
                   and it["due"] <= end], key=lambda x: (x["due"], x["no"]))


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


def title(ws, text, span=8, size=14):
    from openpyxl.styles import Font
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=size)
    if span > 1:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
    ws.row_dimensions[1].height = 26


def status_fill(status):
    return {"已超期": BAD_FILL, "30 天内": WARN_FILL, "正常": OK_FILL}.get(status)


def write_plan_xlsx(out, items, today, src):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    thin = Side(style="thin", color="B4B4B4")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    c = counts(items)
    wb = Workbook()

    # --- 台账 ---
    ws = wb.active
    ws.title = "台账"
    title(ws, "计量器具校准台账", 15)
    ws["A2"] = (f"来源：{src}　基准日：{today:%Y-%m-%d}　共 {len(items)} 台（正常 {c['正常']}、"
                f"30 天内 {c['30 天内']}、已超期 {c['已超期']}、无法排期 {c['无法排期']}）")
    ws["A2"].font = Font(size=10, color="555555")
    head = ["编号", "名称", "型号", "精度/量程", "使用部门", "存放位置", "上次校准日",
            "周期(月)", "校准方式", "校准机构", "下次到期日", "剩余天数", "状态", "预计费用", "周期调整"]
    sheet_head(ws, head, [14, 20, 14, 20, 12, 16, 12, 8, 10, 18, 12, 9, 10, 10, 12], row=4)
    r = 5
    for it in sorted(items, key=lambda x: (x["status"] != "已超期", x["status"] != "30 天内",
                                           x["due"] or date.max, x["no"])):
        vals = [it["no"], it["name"], it["model"], spec_text(it), it["dept"], it["loc"],
                it["last"], it["cycle"], it["mode"] or "（未填）", it["org"], it["due"],
                it["left"], it["status"], it["fee"],
                "月末收口" if it["clamped"] else ""]
        for j, v in enumerate(vals, 1):
            cv = ws.cell(r, j, v)
            cv.border = border
            if j in (7, 11) and v:
                cv.number_format = "yyyy-mm-dd"
            if j in (8, 12):
                cv.alignment = Alignment(horizontal="right")
        fill = status_fill(it["status"])
        if fill:
            ws.cell(r, 13).fill = PatternFill("solid", fgColor=fill)
        r += 1
    ws.freeze_panes = "B5"

    # --- 按月份计划 ---
    ws = wb.create_sheet("按月份计划")
    plan = month_plan(items, today)
    title(ws, f"未来 {MONTHS_AHEAD} 个月校准计划（按到期月份）", 7)
    ws["A2"] = (f"基准日 {today:%Y-%m-%d}；只按到期月份统计，已超期但到期月份不在窗口内的看「超期清单」")
    ws["A2"].font = Font(size=10, color="555555")
    head = ["月份", "合计(台)", "内校", "外校", "方式未定", "到期器具（编号 名称）", "说明"]
    sheet_head(ws, head, [12, 10, 8, 8, 10, 52, 18], row=4)
    r = 5
    tot = [0, 0, 0, 0]
    for (y, m), a in plan:
        names = "；".join(f"{it['no']} {it['name']}" for it in sorted(a["items"], key=lambda x: x["no"]))
        note = ""
        if (y, m) == (today.year, today.month):
            note = "本月"
        vals = [f"{y}-{m:02d}", a["total"], a["inner"], a["outer"], a["unknown"],
                clip(names, 80) if names else "—", note]
        for j, v in enumerate(vals, 1):
            cv = ws.cell(r, j, v)
            cv.border = border
            if j in (2, 3, 4, 5):
                cv.alignment = Alignment(horizontal="right")
        tot[0] += a["total"]
        tot[1] += a["inner"]
        tot[2] += a["outer"]
        tot[3] += a["unknown"]
        r += 1
    for j, v in enumerate(["合计", tot[0], tot[1], tot[2], tot[3], "", ""], 1):
        cv = ws.cell(r, j, v)
        cv.font = Font(bold=True)
        cv.border = border
    r += 2
    ws.cell(r, 1, f"另：已超期 {c['已超期']} 台，周期有问题排不进计划 {c['无法排期']} 台"
                  "（见「超期清单」和台账里的状态）。").font = Font(size=10, color="B00000")
    ws.freeze_panes = "A5"

    # --- 超期清单 ---
    ws = wb.create_sheet("超期清单")
    over = sorted([it for it in items if it["status"] == "已超期"], key=lambda x: x["left"])
    title(ws, "已超期器具（按超期天数从多到少）", 8)
    head = ["编号", "名称", "使用部门", "存放位置", "下次到期日", "超期天数", "校准方式", "校准机构"]
    sheet_head(ws, head, [14, 20, 12, 16, 12, 10, 10, 18], row=3)
    r = 4
    for it in over:
        vals = [it["no"], it["name"], it["dept"], it["loc"], it["due"], -it["left"],
                it["mode"] or "（未填）", it["org"]]
        for j, v in enumerate(vals, 1):
            cv = ws.cell(r, j, v)
            cv.border = border
            if j == 5 and v:
                cv.number_format = "yyyy-mm-dd"
        ws.cell(r, 6).alignment = Alignment(horizontal="right")
        r += 1
    if not over:
        ws.cell(4, 1, "没有超期的。")
    ws.freeze_panes = "A4"

    # --- 送检清单 ---
    ws = wb.create_sheet("送检清单")
    outs = outer_list(items, today)
    end = window_end(today)
    title(ws, f"外校送检清单（到期日在 {today:%Y-%m-%d} 至 {end:%Y-%m-%d} 之间，含已超期）", 9)
    head = ["编号", "名称", "型号", "校准机构", "预计费用", "下次到期日", "剩余天数", "使用部门", "存放位置"]
    sheet_head(ws, head, [14, 20, 14, 20, 10, 12, 9, 12, 16], row=3)
    r = 4
    fee_sum = 0.0
    missing = 0
    for it in outs:
        if it["fee"] is not None:
            fee_sum += it["fee"]
        else:
            missing += 1
        vals = [it["no"], it["name"], it["model"], it["org"] or "（没写机构）",
                it["fee"] if it["fee"] is not None else "待询价", it["due"], it["left"],
                it["dept"], it["loc"]]
        for j, v in enumerate(vals, 1):
            cv = ws.cell(r, j, v)
            cv.border = border
            if j == 6 and v:
                cv.number_format = "yyyy-mm-dd"
            if j in (5, 7):
                cv.alignment = Alignment(horizontal="right")
        r += 1
    if not outs:
        ws.cell(4, 1, "这段时间没有要外校的。")
    else:
        for j, v in enumerate(["合计", f"{len(outs)} 台", "", "", round(fee_sum, 2), "", "", "",
                               f"另有 {missing} 台没填费用" if missing else ""], 1):
            cv = ws.cell(r, j, v)
            cv.font = Font(bold=True)
            cv.border = border
    ws.freeze_panes = "A4"
    wb.save(str(out))


# ---------- 日历 ----------

def ics_esc(s):
    return (str(s).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,")
            .replace("\r\n", "\\n").replace("\n", "\\n"))


def ics_fold(line):
    """按 75 字节折行（UTF-8 一个汉字 3 字节），续行以一个空格开头"""
    if len(line.encode("utf-8")) <= 75:
        return line
    out, cur, n = [], "", 0
    for ch in line:
        bl = len(ch.encode("utf-8"))
        if n + bl > 73:
            out.append(cur)
            cur, n = "", 1  # 续行的空格由 join 加
        cur += ch
        n += bl
    out.append(cur)
    return "\r\n ".join(out)


def ics_uid(no, day, gap):
    raw = f"{no}|{day.isoformat()}|{gap}"
    return hashlib.md5(raw.encode("utf-8")).hexdigest()[:24] + "@hopkit"


def build_events(items, today):
    """到期前 30 天、7 天各一条；提醒日已经过去但还没到期的，提醒日落在今天，
    两个窗口撞到同一天的只留一条（写还剩几天）。"""
    ev, seen = [], set()
    for it in items:
        if it["due"] is None or it["left"] is None or it["left"] < 0:
            continue
        for gap, tag in ((URGE_DAYS, "7 天"), (WARN_DAYS, "30 天")):
            rd = it["due"] - timedelta(days=gap)
            if rd < today:
                rd = today
            key = (it["no"], rd)
            if key in seen:
                continue
            seen.add(key)
            ev.append({
                "kind": tag, "no": it["no"], "date": rd,
                "summary": (f"校准到期提醒（{tag}）：{it['name'] or it['no']} 还剩 {it['left']} 天"),
                "desc": (f"编号 {it['no']}｜{it['dept'] or '部门没填'}｜{it['loc'] or '位置没填'}｜"
                         f"到期 {it['due']:%Y-%m-%d}，还剩 {it['left']} 天。"
                         f"方式：{it['mode'] or '没填'}"
                         + (f"，机构：{it['org']}" if it["org"] else "")
                         + "。内校的排本厂计量室；外校的提前联系机构、留出证书时间。"),
            })
    ev.sort(key=lambda x: (x["date"], x["no"]))
    return ev


def write_ics(out, events):
    stamp = datetime.now().strftime("%Y%m%dT%H%M%SZ")
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Hopkit//计量器具 校准到期提醒//CN",
             "CALSCALE:GREGORIAN", "METHOD:PUBLISH", "X-WR-CALNAME:计量器具校准提醒"]
    for ev in events:
        d = ev["date"]
        lines += [
            "BEGIN:VEVENT",
            f"UID:{ics_uid(ev['no'], d, ev['kind'])}",
            f"DTSTAMP:{stamp}",
            f"DTSTART;VALUE=DATE:{d:%Y%m%d}",
            f"DTEND;VALUE=DATE:{(d + timedelta(days=1)):%Y%m%d}",
            f"SUMMARY:{ics_esc(ev['summary'])}",
            f"DESCRIPTION:{ics_esc(ev['desc'])}",
            f"CATEGORIES:{ics_esc('校准到期 ' + ev['kind'])}",
            "TRANSP:TRANSPARENT",
            "BEGIN:VALARM",
            "ACTION:DISPLAY",
            "TRIGGER:PT9H",
            f"DESCRIPTION:{ics_esc(ev['summary'])}",
            "END:VALARM",
            "END:VEVENT",
        ]
    lines.append("END:VCALENDAR")
    out.write_bytes(("\r\n".join(ics_fold(x) for x in lines) + "\r\n").encode("utf-8"))


# ---------- Word ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.0)
        sec.left_margin = sec.right_margin = Cm(2.2)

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
        f.line_spacing = 1.35
        f.space_before, f.space_after = Pt(before), Pt(after)
        if center:
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            self.run(q, text, size, font, bold, color)
        return q

    def hint(self, text):
        return self.p(text, 9, color=(120, 120, 120))

    def h(self, text, size=12):
        q = self.p(text, size, "黑体", True, before=8, after=3)
        q.paragraph_format.keep_with_next = True
        return q

    def table(self, head, rows, widths, size=10):
        from docx.shared import Cm
        allr = ([head] if head else []) + rows
        t = self.d.add_table(rows=len(allr), cols=len(widths))
        t.style = "Table Grid"
        t.autofit = False
        for i, r in enumerate(allr):
            hd = bool(head) and i == 0
            for j, v in enumerate(r):
                c = t.cell(i, j)
                c.width = Cm(widths[j])
                c.paragraphs[0].text = ""
                self.run(c.paragraphs[0], v, size, "黑体" if hd else "宋体", hd)
        for j, w in enumerate(widths):
            t.columns[j].width = Cm(w)
        self.p(after=3)
        return t

    def save(self, out):
        self.d.save(str(out))


def record_docx(out, items, today, src):
    d = Doc()
    d.p("计量器具校准记录表", 17, "黑体", True, center=True, after=2)
    d.hint(f"来源：{src}　共 {len(items)} 台，每台一页　填表日期基准：{today:%Y-%m-%d}")
    d.hint("深色字是台账带出来的；空白的由校准机构现场填写，签字后一联留计量室、一联随器具。")

    for i, it in enumerate(items):
        if i:
            d.d.add_page_break()
        d.p(f"第 {i + 1} / {len(items)} 页　编号 {it['no'] or '（没填）'}", 9,
            color=(120, 120, 120), after=6)
        d.h("一、器具信息")
        d.table(None, [
            ["器具编号", it["no"], "器具名称", it["name"]],
            ["型号规格", it["model"], "精度 / 量程", spec_text(it)],
            ["使用部门", it["dept"], "存放位置", it["loc"]],
            ["校准方式", it["mode"], "校准机构", it["org"]],
            ["上次校准日", fmt_d(it["last"]), "上次结论", ""],
        ], [3.2, 5.0, 3.2, 5.0])
        d.h("二、本次校准（校准机构填写）")
        d.table(None, [
            ["校准日期", "", "证书 / 报告编号", ""],
            ["校准依据（规程号）", "", "标准器名称及编号", ""],
            ["环境温度（℃）", "", "相对湿度（%）", ""],
            ["示值误差", "", "最大允许误差", ""],
            ["校准结论", "□ 合格　□ 限用　□ 停用", "建议下次校准日期", ""],
        ], [3.6, 4.6, 3.6, 4.6])
        d.table(None, [
            ["校准员（签字）", "", "审核（签字）", ""],
            ["校准机构盖章", "", "器具使用人确认", ""],
        ], [3.6, 4.6, 3.6, 4.6])
        d.p("备注（限用范围、修理情况、偏离说明）：", 10, after=2)
        for _ in range(2):
            d.p("_" * 46, 10, color=(150, 150, 150), after=8)

    d.save(out)


# ---------- 命令 ----------

def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    rows, sheet = read_rows(f, getattr(a, "sheet", None))
    hrow, cols = find_header(rows)
    if hrow is None or "no" not in cols:
        raise hk.UserError("没认出「编号」列：表头写上 器具编号 / 设备编号 / 编号，表头放在前几行，"
                           "别合并单元格；没有台账可以先跑 sample 造一份")
    if "last" not in cols:
        raise hk.UserError("没认出「上次校准日」列：到期日靠它算，表头写成 上次校准日 / 上次检定日期")
    if "cycle" not in cols:
        raise hk.UserError("没认出「校准周期」列：表头写成 校准周期 / 周期(月) / 检定周期")
    recs = parse_rows(rows, hrow, cols)
    if not recs:
        raise hk.UserError("表头认出来了，但一台器具也没读到：检查是不是表头下面就开始空着")
    today = base_date(a)
    items = [enrich(r, today) for r in recs]
    prob = validate(items, cols, today)
    return f, sheet, cols, items, prob, today


def cmd_plan(a):
    f, sheet, cols, items, prob, today = load(a)
    c = counts(items)
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(outdir / "校准计划.xlsx")
    ics = hk.new_path(outdir / "校准到期提醒.ics")
    doc = hk.new_path(outdir / "校准记录表.docx")

    print(f"读表：{f.name}（工作表「{sheet}」）　{len(items)} 台")
    print(f"基准日 {today:%Y-%m-%d}　提醒：到期前 {WARN_DAYS} 天和 {URGE_DAYS} 天")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    print(f"\n一、整体：正常 {c['正常']}、{WARN_DAYS} 天内 {c['30 天内']}、已超期 {c['已超期']}、"
          f"无法排期 {c['无法排期']}")

    soon = sorted([it for it in items if it["status"] == "30 天内"], key=lambda x: x["left"])
    print(f"\n二、{WARN_DAYS} 天内到期（{len(soon)} 台）")
    if soon:
        print_table(["编号", "名称", "部门", "到期日", "剩余", "方式", "机构"],
                    [[it["no"], clip(it["name"], 16), it["dept"] or "—", fmt_d(it["due"]),
                      it["left"], it["mode"] or "—", clip(it["org"], 14)] for it in soon[:10]])
        if len(soon) > 10:
            print(f"  另有 {len(soon) - 10} 台，见校准计划.xlsx 的「台账」页")
    else:
        print("  没有。")

    over = sorted([it for it in items if it["status"] == "已超期"], key=lambda x: x["left"])
    print(f"\n三、已超期（{len(over)} 台）")
    if over:
        print_table(["编号", "名称", "部门", "到期日", "超期", "方式", "机构"],
                    [[it["no"], clip(it["name"], 16), it["dept"] or "—", fmt_d(it["due"]),
                      -it["left"], it["mode"] or "—", clip(it["org"], 14)] for it in over[:10]])
        if len(over) > 10:
            print(f"  另有 {len(over) - 10} 台，见「超期清单」页")
        print("  超期的先停用或挂「限用」标识，别继续出数据；校准合格再解。")
    else:
        print("  没有。")

    plan = month_plan(items, today)
    print(f"\n四、未来 {MONTHS_AHEAD} 个月（按到期月份）")
    print_table(["月份", "合计", "内校", "外校", "未定"],
                [[f"{y}-{m:02d}", a["total"], a["inner"], a["outer"], a["unknown"]]
                 for (y, m), a in plan])

    outs = outer_list(items, today)
    fee = sum(it["fee"] for it in outs if it["fee"] is not None)
    miss = sum(1 for it in outs if it["fee"] is None)
    print(f"\n五、外校送检（{MONTHS_AHEAD} 个月内含已超期）：{len(outs)} 台，"
          f"预计费用 {money(fee)} 元" + (f"，{miss} 台没填费用" if miss else ""))

    bad = sum(1 for p in prob if p[0] == "✘")
    warn = sum(1 for p in prob if p[0] == "⚠")
    print(f"\n数据检查：✘ {bad} 条，⚠ {warn} 条" + ("（先跑 check 看怎么改）" if bad else ""))

    write_plan_xlsx(xls, items, today, f"{f.name} · {sheet}")
    events = build_events(items, today)
    write_ics(ics, events)
    record_docx(doc, items, today, f"{f.name} · {sheet}")

    print("\n已生成：")
    print(f"  {xls}")
    print("    4 张表：台账（一行一台，到期日/剩余天数/状态）、按月份计划（每月合计、内校、外校）、"
          "超期清单、送检清单（外校，带机构和预计费用）")
    print(f"  {ics}")
    print(f"    {len(events)} 条日历：到期前 {WARN_DAYS} 天 {sum(1 for e in events if e['kind'] == '30 天')} 条、"
          f"{URGE_DAYS} 天 {sum(1 for e in events if e['kind'] == '7 天')} 条")
    print(f"  {doc}")
    print(f"    每台一页（{len(items)} 页），器具信息已带出，校准结果留给校准机构填")
    print(f"\n{len(items)} 台里 {c['已超期']} 台已超期、{c['30 天内']} 台 {WARN_DAYS} 天内到期，"
          "先处理这两批；外校的提前联系机构，留出证书时间。")
    print("\n" + DISCLAIM)
    return 0


def cmd_check(a):
    f, sheet, cols, items, prob, today = load(a)
    bad = [p for p in prob if p[0] == "✘"]
    warn = [p for p in prob if p[0] == "⚠"]
    info = [p for p in prob if p[0] == "·"]

    print(f"校准台账检查：{f.name}（工作表「{sheet}」）　{len(items)} 台　基准日 {today:%Y-%m-%d}")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    for role in ("no", "last", "cycle"):
        if role not in cols:
            print(f"  ✘ 缺列：{ROLE_NAME[role]}")
    if "mode" not in cols:
        print("  ⚠ 没有「校准方式」列：分不出内校和外校，送检清单做不了，按未定处理")
    if "org" not in cols:
        print("  ⚠ 没有「校准机构」列：外校的送检清单里机构会空着")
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

    dump(bad, "✘", "必须改：不改的话到期日、剩余天数和送检计划都会错")
    print()
    dump(warn, "⚠", "留意：数据缺口，不影响推算但要补")
    print()
    dump(info, "·", "看情况：提醒一下，不算错")

    print(f"\n合计：{len(items)} 台，✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 plan；周期为 0、日期认不出的器具现在排不进计划。")
    else:
        print("✘ 没有；可以跑 plan 出计划表、日历和校准记录表。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = base_date(a)

    def d(days):
        return today - timedelta(days=days)

    rows = [
        ["JL-001", "数显卡尺", "0-150mm", "0.01mm", "机加工车间", "工具室 A-3", d(353), 12, "内校", "", 0],
        ["JL-002", "外径千分尺", "0-25mm", "0.001mm", "机加工车间", "工具室 A-3", d(275), 12, "内校", "", 0],
        ["JL-003", "游标卡尺", "0-300mm", "0.02mm", "冲压车间", "工具室 B-1", d(383), 12, "外校", "省计量院", 180],
        ["JL-003", "游标卡尺", "0-300mm", "0.02mm", "冲压车间", "工具室 B-1", d(195), 12, "外校", "市计量所", 260],
        ["JL-004", "电子天平", "0-2kg", "0.1g", "质检部", "理化室", d(30), 12, "外校", "省计量院", 420],
        ["JL-005", "压力表", "0-1.6MPa", "1.6 级", "动力车间", "空压站", d(157), 6, "内校", "", 0],
        ["JL-006", "温湿度计", "-20~60℃", "±0.5℃", "质检部", "理化室", d(305), 12, "外校", "", 0],
        ["JL-007", "百分表", "0-10mm", "0.01mm", "机加工车间", "工具室 A-4", d(165), 12, "内校", "", 0],
        ["JL-009", "数字万用表", "0-1000V", "0.5 级", "设备部", "电修间", d(100), 0, "内校", "", 0],
        ["JL-010", "洛氏硬度计", "HRC 20-70", "±1.5HRC", "质检部", "理化室", d(330), 24, "外校", "省计量院", 800],
        ["JL-011", "电子台秤", "0-150kg", "50g", "仓储部", "原料库", today + timedelta(days=20), 12,
         "外校", "市计量所", 150],
        ["JL-012", "量块", "0.5-100mm", "1 级", "质检部", "理化室", d(115), 12, "内校", "", 0],
    ]
    head = ["器具编号", "器具名称", "型号规格", "精度", "使用部门", "存放位置",
            "上次校准日期", "校准周期(月)", "校准方式", "校准机构", "预计费用"]

    wb = Workbook()
    ws = wb.active
    ws.title = "器具台账"
    for j, h in enumerate(head, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    r = 2
    for vals in rows:
        for j, v in enumerate(vals, 1):
            if isinstance(v, date):
                ws.cell(r, j, v).number_format = "yyyy-mm-dd"
            else:
                ws.cell(r, j, v)
        r += 1
    for j, w in enumerate([12, 16, 14, 12, 12, 14, 13, 13, 10, 14, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx = hk.new_path(outdir / "器具台账.xlsx")
    wb.save(str(xlsx))

    print(f"已存：{xlsx}（{len(rows)} 台，日期是相对今天往前推的，明天跑仍然对）")
    print("这份示例故意留了几处问题，用来试 check 能不能找出来：")
    print("  · JL-003 登记了两次（编号重复）")
    print("  · JL-009 的校准周期写成 0（排不出到期日，不进计划）")
    print("  · JL-011 的上次校准日在未来（今天往后 20 天）")
    print("  · JL-006 是外校，但没写校准机构")
    print("  · JL-003 和 JL-005 已经超期，JL-001、JL-005 在 30 天内到期")
    print("\n接着跑：check 器具台账.xlsx　→　plan 器具台账.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            print(f"openpyxl {openpyxl.__version__}：能读器具台账、能写计划 Excel")
        except Exception:  # noqa: BLE001
            ok = False
            print(f"openpyxl {openpyxl.__version__}：能 import，但写不了文件")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写校准记录表 Word")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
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
    print("日历 .ics 是手写的，只用标准库，不需要额外装包。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺东西，先按上面的提示处理。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="cal.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("plan", help="出校准计划 Excel、到期提醒日历和校准记录表 Word")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算（默认今天），试数据时用")

    c = s.add_parser("check", help="查台账：周期、日期、编号重复、未来日期、外校没机构")
    c.add_argument("file")
    c.add_argument("--sheet")
    c.add_argument("--today", help="按哪天算（默认今天）")

    c = s.add_parser("sample", help="造一份 12 台的示例台账，故意留 4 处问题")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算（默认今天）")

    return hk.run(p, {"plan": cmd_plan, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
