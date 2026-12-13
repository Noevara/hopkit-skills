"""KA 连锁联合生意计划（JBP）：读门店基线（系统/连锁名、门店数、单店月均销量、单店月均销售额）
和年度计划（月份、目标销量、费用类型、金额、实际执行金额），算全年目标、同比、按月分解、
单店月产出、费用合计、费用率、投入产出比、按费用类型汇总；查目标为负、月份缺失或重复、
费用超预算、返利比例超约定、门店数对不上、费用类型不在枚举。
出目标分解表、费用与 ROI、月度追踪三份 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

D = Decimal
TOL = D("0.005")
DEFAULT_REBATE_CAP = D("0.05")
MAX_STORES = 100000

# 费用类型枚举（写进去的就是这五类）
FTYPES = ("进场费", "陈列", "促销", "地推", "返利")
FTYPE_ALIAS = {
    "进场费": ("进场费", "进店费", "进场", "进店", "条码费", "开户费", "入场费"),
    "陈列": ("陈列", "陈列费", "货架费", "堆头", "端架", "陈列协议"),
    "促销": ("促销", "促销费", "活动费", "买赠", "折扣", "促销活动"),
    "地推": ("地推", "地推费", "推广费", "路演", "试吃", "临促", "导购"),
    "返利": ("返利", "返点", "返佣", "返利费", "销售返利", "年返", "月返"),
}

ALIAS_STORE = {
    "store": ("系统", "连锁", "系统名称", "连锁名称", "客户", "客户名称", "系统/连锁名", "连锁名",
              "系统名", "商家", "零售商", "渠道"),
    "count": ("门店数", "门店数量", "店铺数", "店数", "门店", "家数", "网点数"),
    "vol": ("单店月均销量", "单店月销量", "店均月销量", "单店平均销量", "月均单店销量", "单店销量"),
    "amt": ("单店月均销售额", "单店月销售额", "店均月销售额", "单店平均销售额", "月均单店销售额",
            "单店销售额", "单店月均金额"),
}
ORDER_STORE = ["store", "count", "vol", "amt"]

ALIAS_PLAN = {
    "month": ("月份", "月", "月度", "计划月份", "所属月份", "月别"),
    "target": ("目标销量", "销量目标", "月度目标", "目标数", "计划销量", "目标箱数", "销量"),
    "ftype": ("费用类型", "费用类别", "费用项目", "投入类型", "类型", "费用名称"),
    "plan": ("金额", "计划金额", "预算金额", "费用金额", "投入金额", "预算"),
    "actual": ("实际执行金额", "实际执行", "实际金额", "实际发生", "实付金额", "执行金额"),
    "stores": ("门店数", "门店数量", "店铺数"),
}
ORDER_PLAN = ["month", "target", "ftype", "plan", "actual", "stores"]

REQ_STORE = ("store", "count")
REQ_PLAN = ("month", "target", "ftype", "plan")

ROLE_CN = {"store": "门店基线", "plan": "年度计划"}
COL_CN = {
    "store": {"store": "系统/连锁名", "count": "门店数", "vol": "单店月均销量", "amt": "单店月均销售额"},
    "plan": {"month": "月份", "target": "目标销量", "ftype": "费用类型", "plan": "金额",
             "actual": "实际执行金额", "stores": "门店数"},
}

MONTH_RE = re.compile(r"(?<!\d)(\d{1,2})\s*月?$")


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s　]+", "", s)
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


def find_header(rows, role, cols_alias, order, req, limit=12):
    best = (-1, None, {})
    for i, r in enumerate(rows[:limit]):
        cols = detect_columns(r, cols_alias, order)
        if not all(k in cols for k in req):
            continue
        sc = len(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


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


# ---------- 数字 / 月份 ----------

NUM_RE = re.compile(r"^[+-]?\d{1,3}(?:,\d{3})*(?:\.\d+)?$|^[+-]?\d+(?:\.\d+)?$")


def parse_num(v):
    """数字；带「万」的按一万算（30万 = 300000），带「元」「件」的后缀去掉。"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return D(str(v))
    s = str(v).strip().replace("，", ",").replace(" ", "")
    if not s:
        return None
    mult = D(1)
    if s.endswith("万元"):
        mult, s = D(10000), s[:-2]
    elif s.endswith("万"):
        mult, s = D(10000), s[:-1]
    elif s.endswith("元") or s.endswith("件") or s.endswith("箱"):
        s = s[:-1]
    elif s.endswith("亿"):
        mult, s = D(100000000), s[:-1]
    s = s.replace(",", "")
    if not NUM_RE.match(s):
        return None
    try:
        return D(s) * mult
    except InvalidOperation:
        return None


def parse_month(v):
    """月份：1 / 1月 / 01 / 2026-01 / 2026年1月 / 一月。返回 (月, 说明)。"""
    if v is None or isinstance(v, bool):
        return None, ""
    if isinstance(v, (int, float)):
        x = int(v) if float(v).is_integer() else None
        if x is None:
            return None, ""
        if 1 <= x <= 12:
            return x, ""
        if 190001 <= x <= 210012:
            m = x % 100
            return (m, "") if 1 <= m <= 12 else (None, f"月份认不出：{v}")
        return None, f"月份不在 1–12：{v}"
    s = str(v).strip()
    if not s:
        return None, ""
    m = re.search(r"(?:20\d{2})\s*[-/.年]\s*(\d{1,2})", s)
    if m:
        x = int(m.group(1))
        return (x, "") if 1 <= x <= 12 else (None, f"月份认不出：{s}")
    m = re.fullmatch(r"(\d{1,2})\s*月?", s)
    if m:
        x = int(m.group(1))
        if 1 <= x <= 12:
            return x, ""
        return None, f"月份不在 1–12：{s}"
    cn = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6,
          "七": 7, "八": 8, "九": 9, "十": 10, "十一": 11, "十二": 12,
          "正": 1, "腊": 12, "冬": 11}
    t = s.replace("月", "").replace("份", "").strip()
    if t in cn:
        return cn[t], ""
    return None, f"月份认不出：{s}"


def parse_ftype(v):
    t = norm(v)
    if not t:
        return None
    for key, aliases in FTYPE_ALIAS.items():
        for a in aliases:
            if a in t:
                return key
    return "?" + str(v).strip()


# ---------- 解析 ----------

def read_stores(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        name = str(g("store") or "").strip()
        if name.startswith(("合计", "小计", "总计")):
            continue
        out.append({
            "row": i + 1, "store": name,
            "count": parse_num(g("count")),
            "vol": parse_num(g("vol")),
            "amt": parse_num(g("amt")),
            "raw_count": g("count"),
        })
    return out


def read_plan(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        ftype_raw = g("ftype")
        first = str(g("month") or "").strip()
        if first.startswith(("合计", "小计", "总计")):
            continue
        month, mnote = parse_month(g("month"))
        out.append({
            "row": i + 1,
            "month": month,
            "raw_month": first,
            "month_note": mnote,
            "target": parse_num(g("target")),
            "raw_target": g("target"),
            "ftype": parse_ftype(ftype_raw),
            "raw_ftype": str(ftype_raw or "").strip(),
            "plan": parse_num(g("plan")),
            "raw_plan": g("plan"),
            "actual": parse_num(g("actual")) if cols.get("actual") is not None else None,
            "raw_actual": g("actual"),
            "stores": parse_num(g("stores")) if cols.get("stores") is not None else None,
        })
    return out


def find_sheets(book, kind):
    """kind = store / plan。返回 (sheet 名, rows, 表头行, 列)。"""
    req = REQ_STORE if kind == "store" else REQ_PLAN
    alias = ALIAS_STORE if kind == "store" else ALIAS_PLAN
    order = ORDER_STORE if kind == "store" else ORDER_PLAN
    best = (-1, None)
    for name, rows in book:
        hrow, cols, sc = find_header(rows, kind, alias, order, req)
        if hrow is not None and sc > best[0]:
            best = (sc, (name, rows, hrow, cols))
    if best[1] is None:
        if kind == "store":
            raise hk.UserError("没找到门店基线：表头要有「系统/连锁名」和「门店数」两列，"
                               "建议再带「单店月均销量」「单店月均销售额」")
        raise hk.UserError("没找到年度计划：表头要有「月份」「目标销量」「费用类型」「金额」四列")
    return best[1]


# ---------- 月度权重 ----------

def parse_weights(s):
    if s is None:
        return [D(1)] * 12
    parts = [p for p in re.split(r"[,，\s]+", str(s).strip()) if p]
    if len(parts) != 12:
        raise hk.UserError(f"--weights 要 12 个数（1 月到 12 月），现在给了 {len(parts)} 个："
                           f"{s}；不想分就整个选项去掉，默认均分")
    out = []
    for p in parts:
        try:
            v = D(p)
        except InvalidOperation:
            raise hk.UserError(f"--weights 里有认不出的数：{p}")
        if v <= 0:
            raise hk.UserError(f"--weights 每个数都要大于 0：{p}")
        out.append(v)
    return out


def breakdown(total, weights):
    """把全年目标按权重拆到 12 个月，四舍五入到整数，差额落在最后一个月。"""
    s = sum(weights)
    out, acc = [], D(0)
    for i, w in enumerate(weights):
        if i < len(weights) - 1:
            v = int((total * w / s).quantize(D("1"), rounding=ROUND_HALF_UP))
            out.append(v)
            acc += v
        else:
            out.append(int(total) - int(acc))
    return out


# ---------- 计算 ----------

def analyze(stores, plan, opt):
    problems = []

    def add(lv, where, what, fix):
        problems.append({"lv": lv, "where": where, "what": what, "fix": fix})

    # --- 门店基线 ---
    seen, uniq = {}, []
    for s in stores:
        name = s["store"] or "（没写系统名）"
        if not s["store"]:
            add("⚠", f"第 {s['row']} 行", "门店基线里有行没写系统/连锁名", "补上连锁名，不然汇总时分不清是谁")
        if s["count"] is None:
            add("✘", f"第 {s['row']} 行", f"{name} 的门店数认不出：{s['raw_count']}",
                "填整数（120、80）；空着或者写「约100家」都算认不出")
            continue
        if s["count"] < 0 or s["count"] > MAX_STORES:
            add("✘", f"第 {s['row']} 行", f"{name} 的门店数是 {num(s['count'], 0)}，不像门店数",
                "填合理的门店数；超过 10 万或者负数一般是单位写错了")
            continue
        if s["count"] == 0:
            add("✘", f"第 {s['row']} 行", f"{name} 的门店数是 0", "0 店就不该进基线；确实没进店的先删掉")
        key = norm(s["store"])
        if key in seen:
            first = seen[key]
            if first["count"] != s["count"]:
                add("⚠", f"第 {s['row']} 行",
                    f"门店数对不上：{name} 出现 2 行，门店数 {num(first['count'], 0)} / {num(s['count'], 0)}"
                    f"（第 {first['row']} 行 / 第 {s['row']} 行）",
                    f"先确认哪个对；这份报表按第一行 {num(first['count'], 0)} 家算，重复行不计入合计")
            else:
                add("·", f"第 {s['row']} 行", f"{name} 重复登记（门店数一样）", "删掉重复行")
            continue
        seen[key] = s
        uniq.append(s)
    if not uniq:
        raise hk.UserError("门店基线里没有一行能用：检查「门店数」是不是填了整数")

    total_stores = sum((s["count"] or D(0)) for s in uniq)
    month_vol = sum(((s["count"] or D(0)) * (s["vol"] or D(0))) for s in uniq)
    month_amt = sum(((s["count"] or D(0)) * (s["amt"] or D(0))) for s in uniq)
    price = (month_amt / month_vol) if month_vol > 0 else None
    for s in uniq:
        if s["vol"] is None:
            add("⚠", f"第 {s['row']} 行", f"{s['store']} 没填单店月均销量", "补上，月均销量和单店产出靠它")
        if s["amt"] is None:
            add("⚠", f"第 {s['row']} 行", f"{s['store']} 没填单店月均销售额", "补上，费用率和 ROI 靠它")

    # --- 年度计划 ---
    months = {}
    for p in plan:
        where = f"第 {p['row']} 行"
        if p["month"] is None:
            add("✘", where, f"月份认不出：{p['raw_month'] or '（空）'}" + (f"（{p['month_note']}）" if p["month_note"] else ""),
                "写成 1、2、…、12，或者「3月」「2026-03」")
            continue
        m = months.setdefault(p["month"], {"targets": [], "rows": []})
        m["rows"].append(p)
        if p["target"] is not None:
            m["targets"].append((p["row"], p["target"], p["raw_target"]))

    for m in range(1, 13):
        if m not in months:
            add("✘", "全年", f"月份 {m} 缺失：计划表里没有 {m} 月",
                "补上这一行；缺月份全年目标会少算，按月追踪也断一截")
    targets = {}
    for m, info in months.items():
        vals = info["targets"]
        if not vals:
            add("⚠", f"月份 {m}", f"{m} 月没填目标销量", "补上；不填就按 0 算，全年目标偏低")
            targets[m] = D(0)
            continue
        bad = [(r, v) for r, v, _ in vals if v < 0]
        if bad:
            r, v = bad[0]
            add("✘", f"第 {r} 行（{m} 月）", f"目标销量是负数（{num(v, 0)}）",
                f"改成 0 或正数；这一行按 0 计入全年目标")
        distinct = {v for _, v, _ in vals}
        if len(distinct) > 1:
            add("✘", f"月份 {m}",
                "月份重复：同一个月的目标销量写了不止一个数（" +
                " / ".join(num(v, 0) for v in sorted(distinct)) + "）",
                "一个月只留一个目标；重复的多半是复制行没改月份，删掉或改成真正的月份")
        pos = [v for v in distinct if v >= 0]
        targets[m] = max(pos) if pos else D(0)

    year_target = sum(targets.values(), D(0))
    eff_months = sum(1 for m, v in targets.items() if v > 0)
    annualized = (year_target / D(eff_months) * D(12)) if eff_months else D(0)
    target_sales = (year_target * price) if price is not None else D(0)

    # --- 费用 ---
    fee_rows, fee_by_type = [], {}
    unknown = set()
    unknown_rows = 0
    for p in plan:
        if p["ftype"] is None:
            if p["plan"] is not None or p["actual"] is not None:
                add("✘", f"第 {p['row']} 行", "费用行没写费用类型", "填 进场费 / 陈列 / 促销 / 地推 / 返利")
            continue
        if isinstance(p["ftype"], str) and p["ftype"].startswith("?"):
            unknown.add(p["raw_ftype"])
            unknown_rows += 1
            add("✘", f"第 {p['row']} 行", f"费用类型「{p['raw_ftype']}」不在枚举里",
                "只能是 进场费 / 陈列 / 促销 / 地推 / 返利；别的先并到这五类里，或者在表里加备注")
            continue
        if p["plan"] is None:
            add("⚠", f"第 {p['row']} 行", f"{p['ftype']} 的金额认不出：{p['raw_plan']}",
                "填数字；这一行不计入费用合计")
            continue
        actual = p["actual"]
        if actual is None:
            actual = p["plan"]
        if p["plan"] < 0 or actual < 0:
            add("✘", f"第 {p['row']} 行", f"{p['ftype']} 的金额是负数（计划 {num(p['plan'], 0)} / "
                                            f"实际 {num(actual, 0)}）", "费用写正数；冲减单独记")
        fee_rows.append({"row": p["row"], "month": p["month"], "ftype": p["ftype"],
                         "plan": p["plan"], "actual": actual})
        b = fee_by_type.setdefault(p["ftype"], {"plan": D(0), "actual": D(0), "n": 0})
        b["plan"] += p["plan"]
        b["actual"] += actual
        b["n"] += 1
        if actual > p["plan"] + TOL:
            over = actual - p["plan"]
            rate = (over / p["plan"]) if p["plan"] > 0 else None
            add("⚠", f"第 {p['row']} 行（{p['month']} 月）",
                f"费用超预算：{p['ftype']} 计划 {num(p['plan'], 0)}，实际 {num(actual, 0)}，"
                f"超 {num(over, 0)}" + (f"（{pct(rate)}）" if rate is not None else ""),
                "超支要补审批；没审批的按计划数记，别直接写实际数")

    plan_total = sum((f["plan"] for f in fee_rows), D(0))
    actual_total = sum((f["actual"] for f in fee_rows), D(0))
    fee_rate = (plan_total / target_sales) if target_sales > 0 else None
    fee_rate_act = (actual_total / target_sales) if target_sales > 0 else None

    last_year = opt.get("last_year")
    last_vol = opt.get("last_year_volume")
    growth = ((target_sales - last_year) / last_year) if (last_year and last_year > 0) else None
    incr = (target_sales - last_year) if last_year else None
    roi = (incr / plan_total) if (incr is not None and plan_total > 0) else None
    roi_act = (incr / actual_total) if (incr is not None and actual_total > 0) else None
    vol_growth = None
    if last_vol:
        if last_vol > 0:
            vol_growth = (year_target - last_vol) / last_vol
        else:
            add("⚠", "--last-year-volume", "去年销量是 0，同比增长算不了", "去掉这个参数或者填真实值")

    rebate = fee_by_type.get("返利", {}).get("plan", D(0))
    rebate_pct = (rebate / target_sales) if target_sales > 0 else None
    cap = opt["rebate_cap"]
    if rebate_pct is not None:
        if rebate_pct > cap + D("0.0005"):
            add("⚠", "费用", f"返利比例 {pct(rebate_pct)}，超过约定上限 {pct(cap)}"
                            f"（返利 {num(rebate, 0)} ÷ 销售额 {num(target_sales, 0)}）",
                f"返利压到 {num(target_sales * cap, 0)} 以内，或者先跟客户重谈返利条款")
        elif rebate_pct > cap - D("0.005"):
            add("·", "费用", f"返利比例 {pct(rebate_pct)}，贴着上限 {pct(cap)}",
                "留点余量，别一有追加就超")

    # --- 单店产出 ---
    per_store_month = (year_target / (total_stores * D(12))) if total_stores > 0 else None
    per_store_amt = (target_sales / (total_stores * D(12))) if total_stores > 0 else None
    base_per_store = (month_vol / total_stores) if total_stores > 0 else None

    if opt.get("plan_stores") is not None and total_stores > 0:
        if abs(opt["plan_stores"] - total_stores) > TOL:
            add("⚠", "年度计划", f"门店数对不上：年度计划写 {num(opt['plan_stores'], 0)} 家，"
                                f"门店基线合计 {num(total_stores, 0)} 家",
                "两边用同一个口径；关店/新开店要在基线里更新")

    order = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: order[p["lv"]])
    return {
        "stores": uniq, "total_stores": total_stores, "month_vol": month_vol,
        "month_amt": month_amt, "price": price, "months": months, "targets": targets,
        "year_target": year_target, "eff_months": eff_months, "annualized": annualized,
        "target_sales": target_sales, "fees": fee_rows, "fee_by_type": fee_by_type,
        "plan_total": plan_total, "actual_total": actual_total,
        "fee_rate": fee_rate, "fee_rate_act": fee_rate_act,
        "growth": growth, "incr": incr, "roi": roi, "roi_act": roi_act, "vol_growth": vol_growth,
        "rebate": rebate, "rebate_pct": rebate_pct,
        "per_store_month": per_store_month, "per_store_amt": per_store_amt,
        "base_per_store": base_per_store,
        "problems": problems,
        "counts": {k: sum(1 for p in problems if p["lv"] == k) for k in ("✘", "⚠", "·")},
        "unknown_types": sorted(unknown), "unknown_rows": unknown_rows,
    }


# ---------- 建议 ----------

def suggest(res, opt):
    out = []
    if res["growth"] is not None:
        if res["growth"] < 0:
            out.append(("目标", f"全年目标比去年低 {pct(-res['growth'])}",
                        "先确认是不是缺月份或目标写漏了；真要下调就把缺口写进计划说明"))
        elif res["growth"] > 0.5:
            out.append(("目标", f"同比 +{pct(res['growth'])}，比行业常规增幅高",
                        "核对单店月均销量和门店数是不是重复算了；这个增幅要额外的铺货和陈列支撑"))
    if res["eff_months"] and res["eff_months"] < 12:
        out.append(("目标", f"只有 {res['eff_months']} 个月有正目标，全年目标 {num(res['year_target'], 0)}",
                    f"按有效月份年化约 {num(res['annualized'], 0)}，对比去年时要注意口径"))
    m = res["months"]
    missing = [i for i in range(1, 13) if i not in m]
    if missing:
        out.append(("目标", "缺 " + "、".join(f"{i} 月" for i in missing),
                    "补齐月份，或者把缺的月份按相邻月份的目标填上再做分解"))
    for t, b in sorted(res["fee_by_type"].items(), key=lambda kv: -kv[1]["actual"]):
        if b["plan"] > 0 and b["actual"] > b["plan"]:
            out.append(("费用", f"{t} 实际比计划多 {num(b['actual'] - b['plan'], 0)}",
                        f"把 {t} 的预算调到 {num(b['actual'], 0)}，或者压回计划数并补审批"))
    if res["rebate_pct"] is not None and res["rebate_pct"] > opt["rebate_cap"]:
        need = res["target_sales"] * opt["rebate_cap"]
        out.append(("费用", f"返利 {num(res['rebate'], 0)}，占销售额 {pct(res['rebate_pct'])}",
                    f"按 {pct(opt['rebate_cap'])} 上限只能给 {num(need, 0)}，"
                    f"要砍 {num(res['rebate'] - need, 0)}"))
    if res["roi"] is not None and res["roi"] < 1:
        out.append(("ROI", f"投入产出比 {float(res['roi']):.2f}，不到 1",
                    "增量销售额还没盖住费用：要么砍费用，要么把目标往上提"))
    if res["fee_rate"] is not None and res["fee_rate"] > 0.15:
        out.append(("费用", f"费用率 {pct(res['fee_rate'])}，偏高", "看返利和促销哪块真正带来增量"))
    return out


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.%]+", str(v)))))
                       for i, v in enumerate(r)))


def num(x, nd=2):
    if x is None:
        return "—"
    q = x.quantize(D("1." + "0" * nd) if nd else D("1"), rounding=ROUND_HALF_UP)
    return f"{q:,}"


def pct(x, nd=2):
    if x is None:
        return "—"
    return f"{float(x) * 100:.{nd}f}%"


# ---------- Excel ----------

def _styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    return {
        "head_fill": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "box": Border(left=Side(style="thin", color="B0B0B0"), right=Side(style="thin", color="B0B0B0"),
                      top=Side(style="thin", color="B0B0B0"), bottom=Side(style="thin", color="B0B0B0")),
        "center": Alignment(horizontal="center", vertical="center"),
        "wrap": Alignment(vertical="top", wrap_text=True),
        "Font": Font,
    }


def _head(ws, row, head, st):
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = st["Font"](bold=True)
        c.fill = st["head_fill"]
        c.alignment = st["center"]
        c.border = st["box"]


def build_target(out, res, months, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "总览"
    ws.append(["KA 联合生意计划 · 目标（数据来源：" + meta["src"] + "）"])
    ws["A1"].font = st["Font"](bold=True, size=12)
    ws.append([meta["note"]])
    head = ["指标", "数值", "说明"]
    ws.append(head)
    _head(ws, 3, head, st)
    r = res
    items = [
        ("门店数", r["total_stores"], "门店基线里各系统门店数合计（重复行只算第一行）"),
        ("月均销量（基线）", r["month_vol"], "门店数 × 单店月均销量，一个月")
        , ("月均销售额（基线）", r["month_amt"], "门店数 × 单店月均销售额，一个月"),
        ("单件均价", r["price"], "月均销售额 ÷ 月均销量（元/件）"),
        ("全年目标销量", r["year_target"], "计划表 12 个月目标销量合计（负数按 0）"),
        ("有目标的月份", r["eff_months"], "目标销量大于 0 的月份数"),
        ("年化目标销量", r["annualized"], "全年目标 ÷ 有目标的月份 × 12，仅供参考"),
        ("全年目标销售额", r["target_sales"], "全年目标销量 × 单件均价"),
        ("去年销售额", meta.get("last_year"), "--last-year 传的去年全年销售额"),
        ("同比增幅", r["growth"], "（本年 − 去年）÷ 去年"),
        ("增量销售额", r["incr"], "本年 − 去年，ROI 的分子"),
        ("单店月产出", r["per_store_month"], "全年目标 ÷（门店数 × 12），件/店/月"),
        ("单店月销售额", r["per_store_amt"], "全年目标销售额 ÷（门店数 × 12），元/店/月"),
        ("基线单店月销量", r["base_per_store"], "月均销量 ÷ 门店数，和上面对比看增幅"),
    ]
    for i, (k, v, note) in enumerate(items, 4):
        ws.cell(i, 1, k).border = st["box"]
        c = ws.cell(i, 2, float(v) if isinstance(v, Decimal) else v)
        c.border = st["box"]
        if k in ("同比增幅",):
            c.number_format = "0.00%"
        elif isinstance(v, (int, float, Decimal)):
            c.number_format = "#,##0.00"
        ws.cell(i, 3, note).border = st["box"]
        ws.cell(i, 3).alignment = st["wrap"]
        if k in ("全年目标销量", "同比增幅"):
            for j in range(1, 4):
                ws.cell(i, j).fill = st["green"]
    for j, w in enumerate([18, 20, 52], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("按月分解")
    head2 = ["月份", "权重", "权重占比", "目标销量", "目标销售额", "累计目标", "累计占比"]
    ws2.append(head2)
    _head(ws2, 1, head2, st)
    wsum = sum(months["weights"])
    cum, i = D(0), 2
    for k, n in enumerate(months["values"], 1):
        cum += D(n)
        row = [f"{k} 月", float(months["weights"][k - 1]), float(months["weights"][k - 1] / wsum),
               n, float(D(n) * r["price"]) if r["price"] is not None else None,
               int(cum), float(cum / r["year_target"]) if r["year_target"] else None]
        for j, v in enumerate(row, 1):
            c = ws2.cell(i, j, v)
            c.border = st["box"]
            if j == 3:
                c.number_format = "0.00%"
            if j == 7:
                c.number_format = "0.0%"
            if j in (4, 6):
                c.number_format = "#,##0"
            if j == 5:
                c.number_format = "#,##0.00"
        if k in res["months"] and res["months"][k]["targets"]:
            pass
        i += 1
    ws2.cell(i, 1, "合计").font = st["Font"](bold=True)
    ws2.cell(i, 2, float(wsum)).font = st["Font"](bold=True)
    ws2.cell(i, 3, 1.0).font = st["Font"](bold=True)
    ws2.cell(i, 4, int(r["year_target"])).font = st["Font"](bold=True)
    ws2.cell(i, 5, float(r["target_sales"])).font = st["Font"](bold=True)
    ws2.cell(i, 3).number_format = "0.00%"
    ws2.cell(i, 4).number_format = "#,##0"
    ws2.cell(i, 5).number_format = "#,##0.00"
    for j in range(1, len(head2) + 1):
        ws2.cell(i, j).fill = st["green"]
        ws2.cell(i, j).border = st["box"]
    for j, w in enumerate([8, 8, 10, 12, 16, 13, 10], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("门店基线")
    head3 = ["系统/连锁名", "门店数", "单店月均销量", "单店月均销售额", "月销量", "月销售额", "备注"]
    ws3.append(head3)
    _head(ws3, 1, head3, st)
    for i, s in enumerate(r["stores"], 2):
        vol = (s["count"] or D(0)) * (s["vol"] or D(0))
        amt = (s["count"] or D(0)) * (s["amt"] or D(0))
        note = ""
        if s["count"] == 0:
            note = "门店数为 0，不计入合计"
        for j, v in enumerate([s["store"], s["count"], s["vol"], s["amt"], vol, amt, note], 1):
            c = ws3.cell(i, j, float(v) if isinstance(v, Decimal) else v)
            c.border = st["box"]
            if j >= 2:
                c.number_format = "#,##0.00"
    tr = len(r["stores"]) + 2
    ws3.cell(tr, 1, "合计").font = st["Font"](bold=True)
    ws3.cell(tr, 2, float(r["total_stores"])).font = st["Font"](bold=True)
    ws3.cell(tr, 5, float(r["month_vol"])).font = st["Font"](bold=True)
    ws3.cell(tr, 6, float(r["month_amt"])).font = st["Font"](bold=True)
    for j in range(1, len(head3) + 1):
        ws3.cell(tr, j).fill = st["green"]
        ws3.cell(tr, j).border = st["box"]
    for j, w in enumerate([18, 10, 14, 16, 14, 16, 24], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))
    return len(items) + 12 + len(r["stores"])


def build_fee(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "费用总览"
    head = ["指标", "数值", "说明"]
    ws.append(head)
    _head(ws, 1, head, st)
    r = res
    items = [
        ("计划费用合计", r["plan_total"], "计划表「金额」合计（五类费用）"),
        ("实际费用合计", r["actual_total"], "计划表「实际执行金额」合计（没填按计划算）"),
        ("差异", r["actual_total"] - r["plan_total"], "实际 − 计划，正数是超支"),
        ("执行率", (r["actual_total"] / r["plan_total"]) if r["plan_total"] > 0 else None,
         "实际 ÷ 计划"),
        ("费用率（计划）", r["fee_rate"], "计划费用 ÷ 全年目标销售额"),
        ("费用率（实际）", r["fee_rate_act"], "实际费用 ÷ 全年目标销售额"),
        ("增量销售额", r["incr"], "本年目标销售额 − 去年销售额（--last-year）"),
        ("投入产出比（计划）", r["roi"], "增量销售额 ÷ 计划费用"),
        ("投入产出比（实际）", r["roi_act"], "增量销售额 ÷ 实际费用"),
        ("返利金额", r["rebate"], "费用类型=返利 的计划金额合计"),
        ("返利比例", r["rebate_pct"], f"返利 ÷ 销售额；上限 {pct(meta['rebate_cap'])}"),
        ("未计入（类型不认识）", r["unknown_rows"],
         ("有 " + "、".join(r["unknown_types"]) + " 不在五类里，金额没算进上面的合计") if r["unknown_rows"] else "没有"),
    ]
    for i, (k, v, note) in enumerate(items, 2):
        ws.cell(i, 1, k).border = st["box"]
        c = ws.cell(i, 2, float(v) if isinstance(v, Decimal) else v)
        c.border = st["box"]
        if k in ("执行率", "费用率（计划）", "费用率（实际）", "返利比例"):
            c.number_format = "0.00%"
        elif isinstance(v, (int, float, Decimal)):
            c.number_format = "#,##0.00"
        ws.cell(i, 3, note).border = st["box"]
        ws.cell(i, 3).alignment = st["wrap"]
        if k == "返利比例" and r["rebate_pct"] is not None and r["rebate_pct"] > meta["rebate_cap"]:
            for j in range(1, 4):
                ws.cell(i, j).fill = st["yellow"]
    for j, w in enumerate([20, 18, 52], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("按费用类型")
    head2 = ["费用类型", "笔数", "计划金额", "实际金额", "差异", "执行率", "占比", "费用率", "该类型 ROI"]
    ws2.append(head2)
    _head(ws2, 1, head2, st)
    i = 2
    for t in FTYPES:
        b = res["fee_by_type"].get(t)
        if not b:
            continue
        over = b["actual"] - b["plan"]
        share = (b["plan"] / res["plan_total"]) if res["plan_total"] > 0 else None
        fr = (b["plan"] / res["target_sales"]) if res["target_sales"] > 0 else None
        row = [t, b["n"], b["plan"], b["actual"], over,
               (b["actual"] / b["plan"]) if b["plan"] > 0 else None, share, fr,
               (res["incr"] / b["plan"]) if (res["incr"] is not None and b["plan"] > 0) else None]
        for j, v in enumerate(row, 1):
            c = ws2.cell(i, j, float(v) if isinstance(v, Decimal) else v)
            c.border = st["box"]
            if j in (6, 7, 8):
                c.number_format = "0.00%"
            if j == 9:
                c.number_format = "0.00"
            if j in (3, 4, 5):
                c.number_format = "#,##0.00"
        if over > TOL:
            for j in range(1, len(head2) + 1):
                ws2.cell(i, j).fill = st["yellow"]
        i += 1
    if i == 2:
        ws2.cell(2, 1, "没有认出任何费用行")
    else:
        ws2.cell(i, 1, "合计").font = st["Font"](bold=True)
        ws2.cell(i, 2, sum(b["n"] for b in res["fee_by_type"].values())).font = st["Font"](bold=True)
        ws2.cell(i, 3, float(res["plan_total"])).font = st["Font"](bold=True)
        ws2.cell(i, 4, float(res["actual_total"])).font = st["Font"](bold=True)
        ws2.cell(i, 5, float(res["actual_total"] - res["plan_total"])).font = st["Font"](bold=True)
        ws2.cell(i, 3).number_format = "#,##0.00"
        ws2.cell(i, 4).number_format = "#,##0.00"
        ws2.cell(i, 5).number_format = "#,##0.00"
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).fill = st["green"]
            ws2.cell(i, j).border = st["box"]
    for j, w in enumerate([10, 7, 14, 14, 12, 10, 9, 10, 12], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("费用明细")
    head3 = ["月份", "费用类型", "计划金额", "实际金额", "差异", "执行率", "备注"]
    ws3.append(head3)
    _head(ws3, 1, head3, st)
    for i, f in enumerate(sorted(res["fees"], key=lambda x: ((x["month"] or 99), x["ftype"])), 2):
        over = f["actual"] - f["plan"]
        row = [f"{f['month']} 月" if f["month"] else "", f["ftype"], f["plan"], f["actual"], over,
               (f["actual"] / f["plan"]) if f["plan"] > 0 else None,
               "超预算" if over > TOL else ""]
        for j, v in enumerate(row, 1):
            c = ws3.cell(i, j, float(v) if isinstance(v, Decimal) else v)
            c.border = st["box"]
            if j in (3, 4, 5):
                c.number_format = "#,##0.00"
            if j == 6:
                c.number_format = "0.00%"
        if over > TOL:
            for j in range(1, len(head3) + 1):
                ws3.cell(i, j).fill = st["yellow"]
    for j, w in enumerate([9, 10, 14, 14, 12, 10, 12], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))
    return len(items) + len(res["fee_by_type"]) + len(res["fees"])


def build_track(out, res, months, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "月度追踪"
    head = ["月份", "计划目标销量", "分解目标销量", "目标销售额（计划）", "计划费用", "实际费用",
            "差异", "执行率", "费用率", "累计实际费用"]
    ws.append(head)
    _head(ws, 1, head, st)
    fees_m = {}
    for f in res["fees"]:
        b = fees_m.setdefault(f["month"], {"plan": D(0), "actual": D(0)})
        b["plan"] += f["plan"]
        b["actual"] += f["actual"]
    cum_f, i = D(0), 2
    for k in range(1, 13):
        target = res["targets"].get(k, D(0))
        suggest_t = D(months["values"][k - 1]) if months and months.get("values") else D(0)
        fm = fees_m.get(k, {"plan": D(0), "actual": D(0)})
        cum_f += fm["actual"]
        sales = (target * res["price"]) if res["price"] is not None else None
        diff = fm["actual"] - fm["plan"]
        exec_rate = (fm["actual"] / fm["plan"]) if fm["plan"] > 0 else None
        fr = (fm["plan"] / sales) if (sales and sales > 0) else None
        row = [f"{k} 月", target, suggest_t, sales, fm["plan"], fm["actual"], diff, exec_rate, fr,
               cum_f]
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, float(v) if isinstance(v, Decimal) else v)
            c.border = st["box"]
            if j in (2, 3):
                c.number_format = "#,##0"
            if j in (4, 5, 6, 7, 10):
                c.number_format = "#,##0.00"
            if j in (8, 9):
                c.number_format = "0.00%"
        if k not in res["months"] or not res["months"][k]["targets"]:
            for j in range(1, len(head) + 1):
                ws.cell(i, j).fill = st["red"]
        elif diff > TOL:
            for j in range(1, len(head) + 1):
                ws.cell(i, j).fill = st["yellow"]
        i += 1
    ws.cell(i, 1, "合计").font = st["Font"](bold=True)
    ws.cell(i, 2, int(res["year_target"])).font = st["Font"](bold=True)
    ws.cell(i, 3, int(res["year_target"])).font = st["Font"](bold=True)
    ws.cell(i, 4, float(res["target_sales"])).font = st["Font"](bold=True)
    ws.cell(i, 5, float(res["plan_total"])).font = st["Font"](bold=True)
    ws.cell(i, 6, float(res["actual_total"])).font = st["Font"](bold=True)
    ws.cell(i, 7, float(res["actual_total"] - res["plan_total"])).font = st["Font"](bold=True)
    for j in range(1, len(head) + 1):
        ws.cell(i, j).fill = st["green"]
        ws.cell(i, j).border = st["box"]
    for j, w in enumerate([8, 12, 12, 16, 13, 13, 11, 10, 9, 14], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这张表怎么看的"
    ws2["A1"].font = st["Font"](bold=True, size=12)
    lines = [
        ("计划目标销量", "计划表里每个月的目标销量；缺月、目标为负的整行标红"),
        ("分解目标销量", "全年目标按权重均分到 12 个月的建议值，和计划数对比看月份节奏"),
        ("目标销售额", "计划目标销量 × 单件均价（月均销售额 ÷ 月均销量）"),
        ("计划费用", "该月五类费用「金额」合计"),
        ("实际费用", "该月「实际执行金额」合计；没填的按计划算"),
        ("执行率", "实际 ÷ 计划；超过 100% 的行标黄"),
        ("费用率", "计划费用 ÷ 该月目标销售额"),
        ("口径", "费用按计划表逐行统计，不做跨月摊分；返利在发生的月份一次性计入"),
    ]
    for i, (k, v) in enumerate(lines, 3):
        ws2.cell(i, 1, k).font = st["Font"](bold=True)
        ws2.cell(i, 2, v)
        ws2.cell(i, 1).border = st["box"]
        ws2.cell(i, 2).border = st["box"]
        ws2.cell(i, 2).alignment = st["wrap"]
    ws2.column_dimensions["A"].width = 14
    ws2.column_dimensions["B"].width = 70
    wb.save(str(out))
    return 12


def build_issues(out, res, sug, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "异常清单"
    head = ["级别", "位置", "问题", "怎么改"]
    ws.append(head)
    _head(ws, 1, head, st)
    for i, p in enumerate(res["problems"], 2):
        ws.append([p["lv"], p["where"], p["what"], p["fix"]])
        fill = st["red"] if p["lv"] == "✘" else (st["yellow"] if p["lv"] == "⚠" else None)
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = st["box"]
            ws.cell(i, j).alignment = st["wrap"]
            if fill:
                ws.cell(i, j).fill = fill
    for j, w in enumerate([6, 22, 60, 58], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("调整建议")
    head2 = ["方向", "问题", "建议"]
    ws2.append(head2)
    _head(ws2, 1, head2, st)
    for i, (d, q, s) in enumerate(sug, 2):
        for j, v in enumerate([d, q, s], 1):
            ws2.cell(i, j, v).border = st["box"]
            ws2.cell(i, j).alignment = st["wrap"]
    if not sug:
        ws2.cell(2, 1, "没有需要调的地方。")
    for j, w in enumerate([10, 56, 62], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    wb.save(str(out))
    return len(res["problems"])


# ---------- 命令 ----------

def load_stores(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    book = open_book(f, getattr(a, "store_sheet", None))
    name, rows, hrow, cols = find_sheets(book, "store")
    data = read_stores(rows, hrow, cols)
    if not data:
        raise hk.UserError(f"「{name}」里只有表头，没有门店数据；先跑 sample 看看表该怎么填")
    return f, name, hrow, cols, data


def load_plan(a):
    f = hk.need_file(a.file2, ".xlsx", ".xlsm", ".csv")
    book = open_book(f, getattr(a, "plan_sheet", None))
    name, rows, hrow, cols = find_sheets(book, "plan")
    data = read_plan(rows, hrow, cols)
    if not data:
        raise hk.UserError(f"「{name}」里只有表头，没有计划数据；先跑 sample 看看表该怎么填")
    if cols.get("actual") is None:
        print("  · 年度计划里没有「实际执行金额」列，实际按计划算")
    return f, name, hrow, cols, data


def build_opt(a):
    try:
        cap = D(str(a.rebate_cap))
    except InvalidOperation:
        raise hk.UserError(f"--rebate-cap 要写小数，比如 0.05：{a.rebate_cap}")
    if not (0 <= cap < 1):
        raise hk.UserError(f"--rebate-cap 要在 0 到 1 之间（0.05 就是 5%）：{cap}")
    opt = {"rebate_cap": cap}
    if getattr(a, "last_year", None) is not None:
        v = parse_num(a.last_year)
        if v is None or v <= 0:
            raise hk.UserError(f"--last-year 要写去年销售额（正数）：{a.last_year}")
        opt["last_year"] = v
    if getattr(a, "last_year_volume", None) is not None:
        v = parse_num(a.last_year_volume)
        if v is None or v <= 0:
            raise hk.UserError(f"--last-year-volume 要写去年销量（正数）：{a.last_year_volume}")
        opt["last_year_volume"] = v
    opt["weights"] = parse_weights(getattr(a, "weights", None))
    return opt


def cmd_jbp(a):
    opt = build_opt(a)
    fs, sname, shrow, scols, stores = load_stores(a)
    fp, pname, phrow, pcols, plan = load_plan(a)
    if pcols.get("stores") is not None:
        first = next((p["stores"] for p in plan if p["stores"] is not None), None)
        if first is not None:
            opt["plan_stores"] = first

    res = analyze(stores, plan, opt)
    values = breakdown(res["year_target"], opt["weights"])
    months = {"weights": opt["weights"], "values": values}
    sug = suggest(res, opt)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "目标分解表.xlsx")
    x2 = hk.new_path(out_dir / "费用与ROI.xlsx")
    x3 = hk.new_path(out_dir / "月度追踪.xlsx")
    meta = {
        "src": f"{fs.name}（{sname}）+ {fp.name}（{pname}）",
        "rebate_cap": opt["rebate_cap"],
        "last_year": opt.get("last_year"),
        "note": (f"门店基线：{fs.name}；年度计划：{fp.name}；"
                 f"费用类型只认 进场费/陈列/促销/地推/返利，返利上限 {pct(opt['rebate_cap'])}。"),
    }
    build_target(x1, res, months, meta)
    build_fee(x2, res, meta)
    build_track(x3, res, months, meta)
    x4 = hk.new_path(out_dir / "异常与建议.xlsx")
    build_issues(x4, res, sug, meta)

    print(f"读表：{fs.name}（工作表「{sname}」，表头第 {shrow + 1} 行）、"
          f"{fp.name}（工作表「{pname}」，表头第 {phrow + 1} 行）")
    print("  认出门店列：" + "、".join(COL_CN["store"][k] for k in ORDER_STORE if k in scols))
    print("  认出计划列：" + "、".join(COL_CN["plan"][k] for k in ORDER_PLAN if k in pcols))

    print(f"\n一、盘子：{len(res['stores'])} 个系统，{num(res['total_stores'], 0)} 家门店；"
          f"月均销量 {num(res['month_vol'], 0)}，月均销售额 {num(res['month_amt'], 0)}，"
          f"均价 {num(res['price'], 2)} 元/件")
    print(f"  全年目标 {num(res['year_target'], 0)} 件（{res['eff_months']} 个月有目标），"
          f"目标销售额 {num(res['target_sales'], 0)}")
    if res["growth"] is not None:
        print(f"  去年 {num(opt['last_year'], 0)}，同比 {pct(res['growth'])}，"
              f"增量 {num(res['incr'], 0)}")
    else:
        print("  没传 --last-year，同比和 ROI 算不了（加 --last-year 去年销售额）")
    if res["per_store_month"] is not None:
        print(f"  单店月产出 {num(res['per_store_month'], 2)} 件，"
              f"基线 {num(res['base_per_store'], 2)} 件/店/月"
              + (f"（{pct(res['per_store_month'] / res['base_per_store'] - 1)}）"
                 if res["base_per_store"] else ""))

    print("\n二、按月分解（前 6 个月）")
    rows = []
    for k in range(1, 7):
        rows.append([f"{k} 月", num(D(values[k - 1]), 0),
                     num(D(values[k - 1]) * res["price"], 0) if res["price"] else "—"])
    print_table(["月份", "目标销量", "目标销售额"], rows)

    print("\n三、费用")
    print(f"  计划 {num(res['plan_total'], 0)}，实际 {num(res['actual_total'], 0)}，"
          f"差异 {num(res['actual_total'] - res['plan_total'], 0)}")
    if res["unknown_rows"]:
        print(f"  另有 {res['unknown_rows']} 笔费用类型不认识（{'、'.join(res['unknown_types'])}），"
              "没计入合计，先并到五类里")
    print(f"  费用率 {pct(res['fee_rate'])}（计划），返利 {num(res['rebate'], 0)}，"
          f"占销售额 {pct(res['rebate_pct'])}")
    if res["roi"] is not None:
        print(f"  投入产出比 {float(res['roi']):.2f}（增量 {num(res['incr'], 0)} ÷ 费用 {num(res['plan_total'], 0)}）")
    rows = []
    for t in FTYPES:
        b = res["fee_by_type"].get(t)
        if b:
            rows.append([t, num(b["plan"], 0), num(b["actual"], 0),
                         num(b["actual"] - b["plan"], 0)])
    if rows:
        print_table(["费用类型", "计划", "实际", "差异"], rows)

    c = res["counts"]
    print(f"\n四、检查：✘ {c['✘']} 条，⚠ {c['⚠']} 条，· {c['·']} 条（共 {len(res['problems'])} 条）")
    for p in res["problems"][:6]:
        print(f"  {p['lv']} {p['where']}　{p['what']}")
    if len(res["problems"]) > 6:
        print(f"  （还有 {len(res['problems']) - 6} 条，见「异常与建议.xlsx · 异常清单」）")

    print("\n已生成：")
    print(f"  {x1}")
    print("    总览（目标、同比、单店产出）+ 按月分解（权重、累计）+ 门店基线")
    print(f"  {x2}")
    print("    费用总览（费用率、ROI、返利比例）+ 按费用类型 + 费用明细（超预算标黄）")
    print(f"  {x3}")
    print("    月度追踪（目标、费用、执行率、累计）+ 说明")
    print(f"  {x4}")
    print("    异常清单（✘ 必须改、⚠ 留意、· 看一眼）+ 调整建议")
    print("\n改完表重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    if not getattr(a, "file", None):
        return self_test()
    opt = build_opt(a)
    fs, sname, shrow, scols, stores = load_stores(a)
    fp, pname, phrow, pcols, plan = load_plan(a)
    if pcols.get("stores") is not None:
        first = next((p["stores"] for p in plan if p["stores"] is not None), None)
        if first is not None:
            opt["plan_stores"] = first
    res = analyze(stores, plan, opt)
    print(f"检查 {fs.name}（{len(stores)} 行）+ {fp.name}（{len(plan)} 行）")
    print(f"  阈值：返利上限 {pct(opt['rebate_cap'])}；超预算按「实际 > 计划」算")
    print()
    if not res["problems"]:
        print("没发现问题。")
        return 0
    for p in res["problems"]:
        print(f"{p['lv']} {p['where']}　{p['what']}")
        print(f"   → {p['fix']}")
    c = res["counts"]
    print(f"\n共 {len(res['problems'])} 条：✘ {c['✘']} 条必须改，⚠ {c['⚠']} 条留意，"
          f"· {c['·']} 条看一眼。改完再跑 jbp 出正式的表。")
    return 0


def self_test():
    print("内置例子自检（KA 连锁联合生意计划）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    def S(row, name, count, vol, amt):
        return {"row": row, "store": name, "count": None if count is None else D(str(count)),
                "vol": None if vol is None else D(str(vol)),
                "amt": None if amt is None else D(str(amt)), "raw_count": count}

    def P(row, month, target, ftype, plan, actual=None, stores=None):
        return {"row": row, "month": month, "raw_month": str(month), "month_note": "",
                "target": None if target is None else D(str(target)), "raw_target": target,
                "ftype": parse_ftype(ftype), "raw_ftype": ftype,
                "plan": None if plan is None else D(str(plan)), "raw_plan": plan,
                "actual": None if actual is None else D(str(actual)), "raw_actual": actual,
                "stores": None if stores is None else D(str(stores))}

    opt = {"rebate_cap": D("0.05"), "weights": [D(1)] * 12}

    stores = [S(2, "华润", 100, 500, 50000), S(3, "永辉", 50, 400, 40000)]
    plan = []
    row = 2
    for m in range(1, 13):
        plan.append(P(row, m, 10000, "陈列", 20000, 20000))
        row += 1
    plan.append(P(row, 1, 10000, "进场费", 100000, 100000))
    plan.append(P(row + 1, 6, 10000, "返利", 500000, 500000))

    print("\n例子 1：门店基线（100 店 × 500 件 + 50 店 × 400 件）")
    r = analyze(stores, plan, opt)
    ok(r["total_stores"] == D("150"), f"门店数 = 100 + 50 = {num(r['total_stores'], 0)}（应 150）")
    ok(r["month_vol"] == D("70000"), f"月均销量 = 100×500 + 50×400 = {num(r['month_vol'], 0)}（应 70,000）")
    ok(r["month_amt"] == D("7000000"), f"月均销售额 = 100×50,000 + 50×40,000 = {num(r['month_amt'], 0)}")
    ok(r["price"] == D("100"), f"单件均价 = 7,000,000 ÷ 70,000 = {num(r['price'])}（应 100）")

    print("\n例子 2：全年目标、销售额、同比、增量")
    ok(r["year_target"] == D("120000"), f"全年目标 = 12 × 10,000 = {num(r['year_target'], 0)}")
    ok(r["target_sales"] == D("12000000"), f"目标销售额 = 120,000 × 100 = {num(r['target_sales'], 0)}")
    ok(r["eff_months"] == 12, f"有目标的月份 {r['eff_months']}（应 12）")
    opt2 = dict(opt, last_year=D("10000000"))
    r2 = analyze(stores, plan, opt2)
    ok(abs(r2["growth"] - D("0.2")) < D("0.0001"), f"同比 = (12,000,000 − 10,000,000) ÷ 10,000,000 = {pct(r2['growth'])}（应 20%）")
    ok(r2["incr"] == D("2000000"), f"增量 = {num(r2['incr'], 0)}（应 2,000,000）")

    print("\n例子 3：费用、费用率、ROI、返利")
    ok(r["plan_total"] == D("840000"), f"费用合计 = 240,000 陈列 + 100,000 进场费 + 500,000 返利 = {num(r['plan_total'], 0)}")
    ok(abs(r["fee_rate"] - D("0.07")) < D("0.0001"), f"费用率 = 840,000 ÷ 12,000,000 = {pct(r['fee_rate'])}（应 7%）")
    ok(abs(r2["roi"] - D("2000000") / D("840000")) < D("0.0001"),
       f"ROI = 2,000,000 ÷ 840,000 = {float(r2['roi']):.4f}（应 2.3810）")
    ok(abs(r["rebate_pct"] - D("500000") / D("12000000")) < D("0.000001"),
       f"返利比例 = 500,000 ÷ 12,000,000 = {pct(r['rebate_pct'])}（应 4.17%）")
    ok(not any("返利比例" in p["what"] for p in r["problems"]), "返利 4.17% 没超过 5% 上限，不报")
    over = [P(30, 2, 10000, "返利", 500000, 500000)] + plan[1:] + [P(31, 1, 10000, "进场费", 100000, 100000)]
    r3 = analyze(stores, over, opt)
    ok(any("返利比例" in p["what"] for p in r3["problems"]), "返利 500,000 分两行共 1,000,000 → 8.33%，报超上限")

    print("\n例子 4：按月分解（均分 / 带权重）")
    eq = breakdown(D("120000"), [D(1)] * 12)
    ok(eq == [10000] * 12, f"均分 120,000 → 每月 {eq[0]}（应 10,000）")
    wt = breakdown(D("32000"), [D(1), D(1), D(2)])
    ok(sum(wt) == 32000, f"加权合计还是 32,000（实际 {sum(wt)}）")
    ok(wt[0] == 8000 and wt[2] == 16000, f"权重 1:1:2 → 8,000 / 8,000 / 16,000（实际 {wt[0]} / {wt[1]} / {wt[2]}）")
    wt2 = breakdown(D("120000"), [D(1), D(1), D(2)] + [D(1)] * 9)
    ok(sum(wt2) == 120000 and wt2[2] == 2 * wt2[0],
       f"12 个月一组权重也守得住比例（1 月 {wt2[0]} / 3 月 {wt2[2]}，合计 {sum(wt2)}）")
    w33 = breakdown(D("10000"), [D(1)] * 12)
    ok(sum(w33) == 10000, f"10,000 均分仍凑得回整数（{w33[0]} × 11 + {w33[-1]}）")
    ok(parse_weights(None) == [D(1)] * 12, "--weights 不写就是 12 个月均分")
    ok(len(parse_weights("1,1,1,1,1,1,2,2,2,2,2,2")) == 12, "逗号分隔的 12 个数能读")

    print("\n例子 5：目标为负、缺月、重复月份")
    bad = []
    row = 2
    for m in range(1, 13):
        t = -5000 if m == 9 else 10000
        bad.append(P(row, m, t, "陈列", 20000, 20000))
        row += 1
    bad.append(P(row, 5, 8000, "陈列", 20000, 20000))
    r5 = analyze(stores, bad, opt)
    ok(any("负数" in p["what"] and "9 月" in p["where"] for p in r5["problems"]), "9 月目标 -5,000 → 报目标为负")
    ok(r5["year_target"] == D("110000"), f"负数按 0 计入：11 × 10,000 = {num(r5['year_target'], 0)}（应 110,000）")
    ok(any("月份重复" in p["what"] for p in r5["problems"]), "5 月写了两个不同目标 → 报月份重复")

    drop = [P(row, m, 10000, "陈列", 20000, 20000) for row, m in
            enumerate([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11], 2)]
    r5b = analyze(stores, drop, opt)
    ok(any("月份 12 缺失" in p["what"] for p in r5b["problems"]), "少了 12 月 → 报月份缺失")
    ok(r5b["year_target"] == D("110000"), "缺月时全年目标 = 11 × 10,000")
    ok(abs(r5b["annualized"] - D("120000")) < D("0.001"),
       f"年化 = 110,000 ÷ 11 × 12 = {num(r5b['annualized'], 0)}（应 120,000）")

    print("\n例子 6：费用超预算、费用类型不认识")
    r6 = analyze(stores, [P(2, 1, 10000, "促销", 100000, 130000)], opt)
    ok(any("费用超预算" in p["what"] for p in r6["problems"]), "促销计划 100,000 实际 130,000 → 报超预算")
    r6b = analyze(stores, [P(2, 1, 10000, "广告投放", 50000, 50000)], opt)
    ok(any("不在枚举" in p["what"] for p in r6b["problems"]), "费用类型「广告投放」→ 报不在枚举")
    ok(r6b["unknown_types"] == ["广告投放"], f"不认识的类型记下来：{r6b['unknown_types']}")
    ok(parse_ftype("返点") == "返利" and parse_ftype("陈列费") == "陈列"
       and parse_ftype("地推费") == "地推", "返点/陈列费/地推费 都归到五类里")
    ok(parse_ftype("进场费") == "进场费" and parse_ftype("进店费") == "进场费", "进场费 / 进店费 都认")

    print("\n例子 7：门店数为 0、门店数对不上")
    s7 = [S(2, "华润", 100, 500, 50000), S(3, "永辉", 0, 400, 40000)]
    r7 = analyze(s7, [P(2, 1, 10000, "陈列", 20000, 20000)], opt)
    ok(any("门店数是 0" in p["what"] for p in r7["problems"]), "门店数 0 → 报错")
    ok(r7["total_stores"] == D("100"), f"0 店不计入合计（{num(r7['total_stores'], 0)}）")
    s7b = [S(2, "永辉", 80, 650, 78000), S(3, "永辉", 75, 650, 78000)]
    r7b = analyze(s7b, [P(2, 1, 10000, "陈列", 20000, 20000)], opt)
    ok(any("门店数对不上" in p["what"] for p in r7b["problems"]), "同一连锁 80 / 75 → 报门店数对不上")
    ok(r7b["total_stores"] == D("80"), f"按第一行 80 家算（{num(r7b['total_stores'], 0)}）")

    print("\n例子 8：月份写法")
    ok(parse_month("3月") == (3, ""), "「3月」读成 3")
    ok(parse_month("2026-07") == (7, ""), "「2026-07」读成 7")
    ok(parse_month(11) == (11, ""), "数字 11 读成 11")
    ok(parse_month("十三")[0] is None, "「十三」认不出")
    ok(parse_month(13)[0] is None, "数字 13 不在 1–12")
    ok(parse_num("30万") == D("300000"), "「30万」读成 300,000")

    print(f"\n自检结果：{'全部通过' if not fails else str(len(fails)) + ' 条不通过'}")
    return 0 if not fails else 2


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    out = Path(a.out).expanduser() if a.out else Path.cwd()
    if out.suffix.lower() == ".xlsx":
        out = out.parent
    out.mkdir(parents=True, exist_ok=True)
    f1 = hk.new_path(out / "门店基线.xlsx")
    f2 = hk.new_path(out / "年度计划.xlsx")

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    def sheet(wb, title, head, rows, widths, first=False):
        ws = wb.active if first else wb.create_sheet(title)
        ws.title = title
        ws.append(head)
        for j, h in enumerate(head, 1):
            c = ws.cell(1, j)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = center
            c.border = box
        for i, row in enumerate(rows, 2):
            for j, v in enumerate(row, 1):
                ws.cell(i, j, v).border = box
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = "A2"

    wb = Workbook()
    stores = [
        ("华润万家", 120, 800, 96000),
        ("永辉", 80, 650, 78000),
        ("永辉", 75, 650, 78000),
        ("大润发", 60, 900, 108000),
        ("家乐福", 0, 700, 84000),
    ]
    sheet(wb, "门店基线", ["系统/连锁名", "门店数", "单店月均销量", "单店月均销售额"],
          stores, [16, 10, 14, 16], first=True)
    ws = wb.create_sheet("说明")
    ws["A1"] = "这份示例故意留了这些情况"
    ws["A1"].font = Font(bold=True, size=12)
    for i, t in enumerate([
        "永辉出现两行、门店数 80 / 75（门店数对不上），报表按第一行 80 家算。",
        "家乐福门店数是 0，会被标出来，也不计入合计。",
        "合计：260 家门店，月均销量 202,000，月均销售额 24,240,000，均价 120 元/件。",
    ], 3):
        ws.cell(i, 1, t)
    ws.column_dimensions["A"].width = 78
    wb.save(str(f1))

    wb2 = Workbook()
    rows = []
    targets = {1: 240000, 2: 240000, 3: 260000, 4: 240000, 5: 240000, 6: 240000,
               7: 240000, 8: 240000, 9: -10000, 10: 240000, 11: 240000}
    for m in range(1, 12):
        t = targets[m]
        rows.append((m, t, "陈列", 100000, 100000))
        rows.append((m, t, "促销", 150000, 180000 if m == 3 else 150000))
        if 3 <= m <= 8:
            rows.append((m, t, "地推", 80000, 95000 if m == 7 else 80000))
        rows.append((m, t, "返利", 1600000, 1600000))
    rows.insert(0, (1, 240000, "进场费", 300000, 300000))
    rows.append((5, 220000, "陈列", 20000, 20000))
    rows.append((4, 240000, "广告投放", 50000, 50000))
    sheet(wb2, "年度计划", ["月份", "目标销量", "费用类型", "金额", "实际执行金额"],
          rows, [8, 12, 12, 14, 14], first=True)
    ws = wb2.create_sheet("说明")
    ws["A1"] = "这份示例故意留了这些情况"
    ws["A1"].font = Font(bold=True, size=12)
    for i, t in enumerate([
        "只有 1–11 月，12 月整月缺失。",
        "9 月目标销量 -10,000（目标为负，按 0 计入合计）。",
        "5 月出现两次、目标销量 240,000 / 220,000（月份重复，追加的那笔陈列 20,000）。",
        "4 月有一笔「广告投放」50,000，不在 进场费/陈列/促销/地推/返利 五类里。",
        "3 月促销实际 180,000（超预算 30,000），7 月地推实际 95,000（超预算 15,000）。",
        "返利 11 个月 × 1,600,000 = 17,600,000，占销售额 6.06%，超过 5% 的约定上限。",
        "全年目标：9 × 240,000 + 260,000 = 2,420,000 件（9 月按 0）。",
    ], 3):
        ws.cell(i, 1, t)
    ws.column_dimensions["A"].width = 82
    wb2.save(str(f2))

    print(f"已存：{f1}（门店基线 5 行）、{f2}（年度计划 {len(rows)} 行）")
    print("故意留的：永辉重复且门店数对不上、家乐福 0 店、12 月缺失、9 月目标为负、"
          "5 月重复、广告投放类型不认识、3 月和 7 月费用超预算、返利 6.06% 超 5% 上限。")
    print("\n接着跑：jbp 门店基线.xlsx 年度计划.xlsx --last-year 260000000")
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
    p = argparse.ArgumentParser(prog="jbp.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("jbp", help="读门店基线和年度计划，出目标分解、费用与 ROI、月度追踪")
    c.add_argument("file", help="门店基线.xlsx（系统/连锁名、门店数、单店月均销量、单店月均销售额）")
    c.add_argument("file2", help="年度计划.xlsx（月份、目标销量、费用类型、金额、实际执行金额）")
    c.add_argument("--store-sheet", help="门店基线在 Excel 的第几张表")
    c.add_argument("--plan-sheet", help="年度计划在 Excel 的第几张表")
    c.add_argument("--last-year", help="去年全年销售额，用于同比和 ROI")
    c.add_argument("--last-year-volume", help="去年全年销量（可选），用于销量同比")
    c.add_argument("--weights", help="月度权重，12 个数用逗号隔开，比如 0.7,0.8,0.9,...；默认均分")
    c.add_argument("--rebate-cap", default=str(DEFAULT_REBATE_CAP), help="返利占销售额上限，默认 0.05")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件=内置自检；带两个文件=检查门店基线和年度计划")
    c.add_argument("file", nargs="?", help="门店基线.xlsx（不填就自检）")
    c.add_argument("file2", nargs="?", help="年度计划.xlsx")
    c.add_argument("--store-sheet", help="门店基线在 Excel 的第几张表")
    c.add_argument("--plan-sheet", help="年度计划在 Excel 的第几张表")
    c.add_argument("--last-year", help="去年全年销售额")
    c.add_argument("--last-year-volume", help="去年全年销量")
    c.add_argument("--weights", help="月度权重（check 用不到，留着不报错）")
    c.add_argument("--rebate-cap", default=str(DEFAULT_REBATE_CAP), help="返利占销售额上限，默认 0.05")

    c = s.add_parser("sample", help="造示例：门店基线 5 行 + 年度计划 11 个月，预埋问题")
    c.add_argument("--out", help="存到哪个目录（默认当前目录）")
    return hk.run(p, {"jbp": cmd_jbp, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
