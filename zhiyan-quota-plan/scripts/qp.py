"""销售目标分解：读年度目标、去年区域/销售/月度业绩和今年实际业绩，按历史占比、等分或增长率加权
把年度目标拆到区域、人员和月份，算达成率、缺口和全年预测；出分解表、达成看板和缺口清单。
全部在本机算，不联网、不调模型。"""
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

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("目标分解只按你给的历史业绩和年度目标算：历史数据口径（含税/不含税、签单/回款）要和今年保持一致；"
            "预测是线性外推，不代替业务判断。")

WAN = 10000.0
MONTHS = list(range(1, 13))
ELAPSED_LABEL = {0: "还没填实际业绩"}

# 达成状态的阈值：累计达成率
LEAD, HIT, SLOW = 1.10, 1.00, 0.80

# ---------- 表头 ----------

HIST_ALIASES = {
    "period": ("期间", "月份", "月", "日期", "年月", "业绩月份", "统计月份", "销售月份", "发生月份"),
    "region": ("区域", "大区", "地区", "片区", "省区", "区域名称", "销售区域", "事业部", "部门"),
    "person": ("销售", "销售人员", "业务员", "负责人", "姓名", "销售员", "客户经理",
               "业务代表", "销售代表", "销售姓名"),
    "amount": ("金额", "业绩", "销售额", "销售金额", "营业收入", "收入", "合同额", "回款额",
               "业绩金额", "销售业绩"),
    "customer": ("客户", "客户名称", "客户名"),
    "product": ("产品", "产品名称", "品名", "型号"),
}
TGT_ALIASES = {
    "region": ("区域", "大区", "地区", "片区", "省区", "区域名称", "销售区域", "事业部", "部门"),
    "target": ("年度目标", "目标", "目标金额", "年度销售目标", "销售目标", "年度目标金额", "目标值"),
}
HIST_ORDER = ["period", "region", "person", "amount", "customer", "product"]
TGT_ORDER = ["region", "target"]
NAME = {"period": "期间", "region": "区域", "person": "销售", "amount": "金额",
        "customer": "客户", "product": "产品", "target": "年度目标"}

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]?\s*(?:(?P<d4>\d{1,2})\s*日?)?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
    r"|(?<!\d)(?P<y6>\d{4})(?P<m6>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers, aliases, order):
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in order:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in aliases.get(role, ()):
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
            hit = [a for a in aliases.get(role, ()) if a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def find_header(rows, aliases, order, need):
    best = (-1, 0, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = len(cols) + sum(4 for k in need if k in cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def score_cols(cols, need):
    return len(cols) + sum(4 for k in need if k in cols)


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
                out.append((name, rows[:50000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


def pick_sheets(sheets, shist=None, sact=None, stgt=None):
    """按表名和表头找目标、历史、实际三张表；找不到就按顺序推断"""
    tgt = hist = act = None
    for name, rows in sheets:
        _, c = find_header(rows, TGT_ALIASES, TGT_ORDER, ["region", "target"])
        if stgt and name == stgt:
            tgt = (name, rows, *find_header(rows, TGT_ALIASES, TGT_ORDER, ["region", "target"]))
        elif (shist or sact) and name in (shist, sact):
            pass
        elif not stgt and ("目标" in name) and "target" in c:
            tgt = (name, rows, *find_header(rows, TGT_ALIASES, TGT_ORDER, ["region", "target"]))
    for name, rows in sheets:
        if (tgt and name == tgt[0]):
            continue
        if stgt and stgt == name:
            continue
        hrow, c = find_header(rows, HIST_ALIASES, HIST_ORDER, ["region", "amount"])
        if score_cols(c, ["region", "amount"]) < 10:
            continue
        item = (name, rows, hrow, c)
        if shist and name == shist:
            hist = item
        elif sact and name == sact:
            act = item
        elif "历史" in name or "去年" in name or "上年" in name or "同期" in name:
            hist = hist or item
        elif "实际" in name or "今年" in name or "本年" in name or "达成" in name:
            act = act or item
    rest = []
    for name, rows in sheets:
        if tgt and name == tgt[0]:
            continue
        if hist and name == hist[0]:
            continue
        if act and name == act[0]:
            continue
        hrow, c = find_header(rows, HIST_ALIASES, HIST_ORDER, ["region", "amount"])
        if score_cols(c, ["region", "amount"]) >= 10:
            rest.append((name, rows, hrow, c))
    for item in rest:
        if hist is None:
            hist = item
        elif act is None:
            act = item
    return tgt, hist, act


# ---------- 数值和日期 ----------

def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = unicodedata.normalize("NFKC", str(v)).strip()
    s = s.replace(",", "").replace("，", "").replace("￥", "").replace("¥", "").replace(" ", "").replace("%", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    s = s.replace("元", "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(亿|万|千)?", s)
    if not m:
        return None
    x = float(m.group(1)) * {"亿": 1e8, "万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    return -x if neg else x


def to_amount(v, unit_factor):
    """空值返回 None；带「万/亿」后缀的按后缀换算，不带后缀的按 --unit 换算"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v) * unit_factor
    s = unicodedata.normalize("NFKC", str(v)).strip()
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    has_scale = any(k in s for k in ("亿", "万", "千"))
    x = to_num(s)
    if x is None:
        return None
    return x if has_scale else x * unit_factor


def parse_period(v, default_year):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return (v.year, v.month)
    if isinstance(v, date):
        return (v.year, v.month)
    if isinstance(v, (int, float)):
        x = int(v)
        if 20000 <= x <= 80000:
            d = EXCEL_EPOCH + timedelta(days=x)
            return (d.year, d.month)
        if 19000101 <= x <= 21001231:
            return (x // 10000, x // 100 % 100)
        if 190001 <= x <= 210012:
            return (x // 100, x % 100)
        if 1 <= x <= 12:
            return (default_year, x)
        return None
    s = unicodedata.normalize("NFKC", str(v)).strip()
    if not s:
        return None
    s = re.sub(r"[-/.\s]+$", "", s.replace("月", "-").replace("日", ""))
    m = re.match(r"(\d{4})[-/.年](\d{1,2})(?:[-/.](\d{1,2}))?", s)
    if m:
        y, mo = int(m.group(1)), int(m.group(2))
    else:
        m = re.fullmatch(r"(\d{4})(\d{2})(\d{2})?", s)
        if m:
            y, mo = int(m.group(1)), int(m.group(2))
        else:
            m = re.fullmatch(r"(\d{1,2})", s)
            if not m:
                return None
            y, mo = default_year, int(m.group(1))
    if not (1 <= mo <= 12):
        return None
    return (y, mo)


def fmt_money(x):
    return "—" if x is None else f"{x:,.2f}"


def wan(x):
    return "—" if x is None else f"{x / WAN:,.2f}"


def pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def fmt_p(p):
    return "" if p is None else f"{p[0]}-{p[1]:02d}"


# ---------- 解析 ----------

def parse_rows(rows, hrow, cols, unit_factor, default_year):
    out, bad = [], []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        region = str(g("region") or "").strip()
        vals = [str(v if v is not None else "").strip() for v in row]
        if any(v in ("合计", "小计", "总计") for v in vals[:3]):
            continue
        if not any(vals):
            continue
        amt = to_amount(g("amount"), unit_factor)
        if not region:
            bad.append((i + 1, "缺区域", "补上区域名称：目标要按区域拆，没有区域就归不了口"))
            continue
        if amt is None:
            bad.append((i + 1, f"「{NAME.get('amount')}」认不出数字：{g('amount')}",
                        "填数字（可以带千分位、万元后缀），空行留给备注，别写「待定」"))
            continue
        rec = {"row": i + 1, "region": region,
               "person": str(g("person") or "").strip(),
               "customer": str(g("customer") or "").strip(),
               "product": str(g("product") or "").strip(),
               "amount": round(amt, 2)}
        p = parse_period(g("period"), default_year)
        rec["y"], rec["m"] = (p if p else (None, None))
        if g("period") not in (None, "") and p is None:
            bad.append((i + 1, f"「{NAME['period']}」认不出：{g('period')}",
                        "写成 2026-11、2026年11月、202611 或 11 月；只有年度数据就把这列留空"))
        out.append(rec)
    return out, bad


def parse_target(rows, hrow, cols, unit_factor):
    """返回 (per_region: dict, total: float|None, issues)"""
    per, total, issues = {}, None, []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        region = str(g("region") or "").strip()
        t = to_amount(g("target"), unit_factor)
        vals = [str(v if v is not None else "").strip() for v in row]
        if not any(vals):
            continue
        if t is None:
            if any(vals):
                issues.append((i + 1, f"年度目标认不出数字：{g('target')}", "填数字，单位按表头或 --unit"))
            continue
        if t < 0:
            issues.append((i + 1, f"年度目标是负数：{t:,.2f} 元", "目标改成正数；退货、折扣不要从目标里扣"))
            continue
        if not region or region in ("合计", "小计", "总计", "全部"):
            total = round(t, 2)
        else:
            per[region] = per.get(region, 0.0) + t
    return per, total, issues


# ---------- 分配 ----------

def allocate(total, weights):
    """按权重把 total 分到分，四舍五入的差额给权重最大的一项，保证合计不差分"""
    total = round(total, 2)
    n = len(weights)
    if n == 0:
        return []
    if sum(weights) <= 0:
        weights = [1.0] * n
    s = sum(weights)
    vals = [round(total * w / s, 2) for w in weights]
    diff = round(total - sum(vals), 2)
    if diff:
        i = max(range(n), key=lambda k: weights[k])
        vals[i] = round(vals[i] + diff, 2)
    return vals


def split_regions(total, hist, regions, method="share", growth=None, fixed=None):
    """把年度目标拆到区域；返回 (targets, weights, notes)"""
    growth = growth or {}
    fixed = fixed or {}
    notes = []
    if not regions:
        return {}, {}, ["没有区域：历史业绩和目标里都没有区域列"]
    base = {}
    for r in regions:
        h = float(hist.get(r, 0.0) or 0.0)
        if method == "equal":
            base[r] = 1.0
        elif method == "growth":
            base[r] = max(h * (1 + float(growth.get(r, 0.0))), 0.0)
        else:
            base[r] = max(h, 0.0)
    known = [r for r in regions if base[r] > 0]
    unknown = [r for r in regions if base[r] <= 0]
    if not known:
        notes.append("所有区域都没有历史业绩，按等分处理")
        vals = allocate(total, [1.0] * len(regions))
        return dict(zip(regions, vals)), {r: 1.0 / len(regions) for r in regions}, notes
    if unknown and not fixed:
        avg = sum(base[r] for r in known) / len(known)
        for r in unknown:
            base[r] = avg
        notes.append(f"{'、'.join(unknown)} 没有历史业绩，按平均份额参与分配（无历史区域之间等分）")
    targets = {}
    if fixed:
        used = 0.0
        for r, p in fixed.items():
            if r in regions and p > 0:
                targets[r] = round(total * p, 2)
                used += p
        if used >= 1:
            raise hk.UserError("--weight 里各区域加起来超过 100%，没法分")
        rest = [r for r in regions if r not in targets]
        if rest:
            w = [base[r] if base[r] > 0 else (sum(base.values()) / len(base)) for r in rest]
            vals = allocate(total - sum(targets.values()), w)
            for r, v in zip(rest, vals):
                targets[r] = v
        notes.append("有区域用 --weight 指定了占比，其余区域按剩余目标分配")
    else:
        vals = allocate(total, [base[r] for r in regions])
        targets = dict(zip(regions, vals))
    return targets, base, notes


def split_months(region_target, monthly):
    """把区域年度目标拆到 12 个月：有 6 个月以上的月度历史按各月占比，否则 12 等分；
    只给年度数据、或只给了季度/几个月的，都按 12 等分，免得把几个月的比例放大到全年"""
    if monthly and len(monthly) >= 6 and sum(monthly.values()) > 0:
        w = [float(monthly.get(m, 0.0)) for m in MONTHS]
    else:
        w = [1.0] * 12
    return allocate(region_target, w)


def status_of(rate):
    if rate is None:
        return "无计划"
    if rate >= LEAD:
        return "领先"
    if rate >= HIT:
        return "达标"
    if rate >= SLOW:
        return "偏慢"
    return "落后"


def dashboard(target, plan_months, actual, elapsed):
    plan_ytd = round(sum(plan_months[:elapsed]), 2) if elapsed else 0.0
    rate = (actual / plan_ytd) if plan_ytd else None
    proj = round(actual / elapsed * 12, 2) if elapsed else None
    gap = round(target - proj, 2) if proj is not None else None
    annual_rate = (proj / target) if (proj is not None and target) else None
    need = round((target - actual) / (12 - elapsed), 2) if (elapsed and elapsed < 12) else None
    return {"plan_ytd": plan_ytd, "actual": round(actual, 2), "rate": rate,
            "status": status_of(rate), "proj": proj, "gap": gap,
            "annual_rate": annual_rate, "need": need}


# ---------- 装载 ----------

def base_year(hist, act, year_arg):
    if year_arg:
        return int(year_arg)
    ys = [r["y"] for r in act if r["y"]]
    if ys:
        return max(ys)
    ys = [r["y"] for r in hist if r["y"]]
    return max(ys) + 1 if ys else date.today().year


def load(a):
    unit_factor = WAN if "万" in (a.unit or "万元") else 1.0
    f = hk.need_file(a.file)
    book = open_book(f)
    tgt_item, hist_item, act_item = pick_sheets(book, a.sheet_history, a.sheet_actual, a.sheet_target)
    issues = []

    if a.history_file:
        hf = hk.need_file(a.history_file)
        hbook = open_book(hf)
        _, hist_item, _ = pick_sheets(hbook, None, None, None)
        if hist_item is None:
            raise hk.UserError(f"{hf.name} 里没认出历史业绩表：表头要有 区域 和 金额")
    if a.actual_file:
        af = hk.need_file(a.actual_file)
        abook = open_book(af)
        _, _, act_item = pick_sheets(abook, None, None, None)
        if act_item is None:
            raise hk.UserError(f"{af.name} 里没认出实际业绩表：表头要有 区域 和 金额")

    target_per, target_total, tbad = ({}, None, [])
    if tgt_item:
        tname, trows, throw, tcols = tgt_item
        target_per, target_total, tbad = parse_target(trows, throw, tcols, unit_factor)
        issues += [(r, w, fx) for r, w, fx in tbad]
    if a.target is not None:
        target_total = round(float(a.target) * unit_factor, 2)
        if target_per:
            issues.append((0, "命令行 --target 和「目标」表里的分区域目标同时给了，以 --target 为总额",
                           "两者选一个：只用总额就让目标表只留一行合计"))
    if target_total is None and target_per:
        target_total = round(sum(target_per.values()), 2)
    if target_total is None or target_total <= 0:
        raise hk.UserError("没有年度目标：在表里加一张「目标」表（区域、年度目标），或者加 --target 1200（万元）")

    if hist_item is None:
        raise hk.UserError("没认出历史业绩表：表头要有 区域 和 金额（表名叫「历史业绩」更稳）")
    hname, hrows, hhrow, hcols = hist_item
    hist_recs, hbad = parse_rows(hrows, hhrow, hcols, unit_factor, None)
    issues += [(r, w, fx) for r, w, fx in hbad]
    if not hist_recs:
        raise hk.UserError("历史业绩表里没有能用的行：检查区域和金额两列")

    act_recs, abad = [], []
    if act_item:
        aname, arows, ahrow, acols = act_item
        act_recs, abad = parse_rows(arows, ahrow, acols, unit_factor, None)
        issues += [(r, w, fx) for r, w, fx in abad]

    year = base_year(hist_recs, act_recs, a.year)
    hist_recs = [r for r in hist_recs if not r["y"] or r["y"] < year]
    hy = [r["y"] for r in hist_recs if r["y"]]
    hist_year = max(hy) if hy else None
    if hist_year:
        # 历史跨了好几年时只取最近一年，别把前几年加在一起当「去年」
        hist_recs = [r for r in hist_recs if not r["y"] or r["y"] == hist_year]
    act_recs = [r for r in act_recs if not r["y"] or r["y"] == year]

    act_regions = {r["region"] for r in act_recs}
    hist_regions = list(dict.fromkeys(r["region"] for r in hist_recs))
    if target_per:
        regions = list(dict.fromkeys(list(target_per.keys()) +
                                     [r for r in hist_regions if r not in target_per] +
                                     [r for r in act_regions if r not in target_per]))
    else:
        regions = list(dict.fromkeys(hist_regions + [r for r in act_regions if r not in hist_regions]))

    return {"file": f, "hfile": f, "afile": f,
            "hname": hname, "aname": act_item[0] if act_item else "",
            "tname": tgt_item[0] if tgt_item else "",
            "unit": "万元" if unit_factor == WAN else "元",
            "unit_factor": unit_factor, "year": year, "hist_year": hist_year,
            "hist_recs": hist_recs, "act_recs": act_recs,
            "target_per": target_per, "target_total": round(target_total, 2),
            "regions": regions, "issues": issues,
            "hist_cols": hcols, "act_cols": act_item[3] if act_item else {},
            "tgt_cols": tgt_item[3] if tgt_item else {}}


def build(ctx, method="share", growth=None, fixed=None):
    hist = {}
    monthly = {}
    persons = {}
    for r in ctx["hist_recs"]:
        hist[r["region"]] = hist.get(r["region"], 0.0) + r["amount"]
        if r["m"]:
            monthly.setdefault(r["region"], {})
            monthly[r["region"]][r["m"]] = monthly[r["region"]].get(r["m"], 0.0) + r["amount"]
        p = r["person"] or "未分配"
        persons.setdefault(r["region"], {})
        persons[r["region"]][p] = persons[r["region"]].get(p, 0.0) + r["amount"]
    hist = {k: round(v, 2) for k, v in hist.items()}

    # 区域目标：目标表给了分区域目标的，以它为准；没给的用总额按方法拆
    if ctx["target_per"]:
        targets = {}
        for r in ctx["regions"]:
            targets[r] = round(ctx["target_per"].get(r, 0.0), 2)
        miss = round(ctx["target_total"] - sum(targets.values()), 2)
        if abs(miss) >= 0.01 and ctx["target_per"]:
            # 目标表有分区域目标但合计和总额对不上：按比例校正到总额
            vals = allocate(ctx["target_total"], [max(targets[r], 0.01) for r in ctx["regions"]])
            targets = dict(zip(ctx["regions"], vals))
        weights, notes = {}, ["区域目标按「目标」表填的分区域目标，合计校准到年度总额"]
        for r in ctx["regions"]:
            weights[r] = (targets[r] / ctx["target_total"]) if ctx["target_total"] else 0.0
    else:
        targets, weights, notes = split_regions(ctx["target_total"], hist, ctx["regions"],
                                                method, growth, fixed)
        weights = {r: (targets[r] / ctx["target_total"]) if ctx["target_total"] else 0.0
                   for r in ctx["regions"]}

    month_plan = {}
    month_mode = {}
    for r in ctx["regions"]:
        mm = monthly.get(r) or {}
        month_plan[r] = split_months(targets[r], mm)
        month_mode[r] = "share" if len(mm) >= 6 else ("partial" if mm else "annual")

    # 实际业绩：只算目标年度
    ytd, byperson, amonths = {}, {}, set()
    for r in ctx["act_recs"]:
        if r["m"] is None:
            continue
        amonths.add(r["m"])
        ytd[r["region"]] = ytd.get(r["region"], 0.0) + r["amount"]
        key = (r["region"], r["person"] or "未分配")
        byperson[key] = byperson.get(key, 0.0) + r["amount"]
    elapsed = max(amonths) if amonths else 0

    rows = {}
    for r in ctx["regions"]:
        rows[r] = dashboard(targets[r], month_plan[r], ytd.get(r, 0.0), elapsed)
        rows[r]["target"] = targets[r]
        rows[r]["weight"] = weights.get(r, 0.0)
        rows[r]["hist"] = hist.get(r, 0.0)
        rows[r]["months"] = month_plan[r]

    # 人员目标：同一区域多人时按去年各人占比再拆；没有人员列的归「未分配」
    prows = []
    for r in ctx["regions"]:
        ppl = persons.get(r) or {}
        names = list(ppl.keys()) or ["未分配"]
        w = [ppl.get(n, 0.0) for n in names]
        if sum(w) <= 0:
            w = [1.0] * len(names)
        pt = allocate(targets[r], w)
        pmonths = {}
        for n in names:
            pmonths[n] = []
        for m in range(12):
            vals = allocate(month_plan[r][m], w)
            for n, v in zip(names, vals):
                pmonths[n].append(v)
        for n, t in zip(names, pt):
            plan_ytd = round(sum(pmonths[n][:elapsed]), 2) if elapsed else 0.0
            actual = round(byperson.get((r, n), 0.0), 2)
            rate = (actual / plan_ytd) if plan_ytd else None
            proj = round(actual / elapsed * 12, 2) if elapsed else None
            prows.append({"region": r, "person": n, "hist": round(ppl.get(n, 0.0), 2),
                          "target": t, "plan_ytd": plan_ytd, "actual": actual,
                          "rate": rate, "status": status_of(rate), "proj": proj,
                          "gap": round(t - proj, 2) if proj is not None else None})
    known = {(p["region"], p["person"]) for p in prows}
    for (r, n), v in byperson.items():
        if (r, n) not in known:
            prows.append({"region": r, "person": n, "hist": 0.0, "target": 0.0,
                          "plan_ytd": 0.0, "actual": round(v, 2), "rate": None,
                          "status": "无历史数据", "proj": None, "gap": 0.0, "extra": True})
    for p in prows:
        p.setdefault("extra", False)

    total = dashboard(ctx["target_total"],
                      [sum(month_plan[r][i] for r in ctx["regions"]) for i in range(12)],
                      sum(ytd.values()), elapsed)
    total["target"] = ctx["target_total"]
    total["hist"] = round(sum(hist.values()), 2)
    total["weight"] = 1.0
    nohist = [r for r in ctx["regions"] if hist.get(r, 0.0) <= 0]
    return {"targets": targets, "weights": weights, "months": month_plan,
            "month_mode": month_mode,
            "rows": rows, "persons": prows, "total": total, "elapsed": elapsed,
            "ytd": ytd, "notes": notes, "nohist": nohist, "hist": hist,
            "persons_hist": persons, "monthly": monthly}


# ---------- 控制台 ----------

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
        print("  ".join(pad(v, widths[i], right=(i > 0 and re.fullmatch(r"-?[\d,.%]+", str(v))))
                       for i, v in enumerate(r)))


def cmd_plan(a):
    ctx = load(a)
    method = a.method
    growth = parse_pairs(a.growth, percent=True)
    fixed = parse_pairs(a.weight, percent=True)
    res = build(ctx, method, growth, fixed)
    t = res["total"]

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "销售目标分解.xlsx")
    write_xlsx(xls, ctx, res, method, growth, fixed)

    print(f"读表：{ctx['file'].name}"
          + (f"（历史业绩「{ctx['hname']}」{len(ctx['hist_recs'])} 行" if ctx["hname"] else "")
          + (f"，实际业绩「{ctx['aname']}」{len(ctx['act_recs'])} 行）" if ctx["aname"] else "）")
          + (f"　目标表「{ctx['tname']}」" if ctx["tname"] else ""))
    print(f"目标年度 {ctx['year']}　年度目标 {wan(ctx['target_total'])} 万　"
          f"方法：{ {'share': '按历史占比', 'equal': '等分', 'growth': '增长率加权'}[method] }"
          f"　历史业绩合计 {wan(t['hist'])} 万"
          + (f"（{ctx['hist_year']} 年）" if ctx["hist_year"] else "（未标年份）"))
    if res["notes"]:
        print("　" + "；".join(res["notes"]))

    print("\n一、区域年度分解（万元）")
    rows = []
    for r in ctx["regions"]:
        d = res["rows"][r]
        rows.append([r, wan(d["hist"]), pct(d["weight"]), wan(d["target"]),
                     wan(d["months"][0]), wan(d["months"][1]), wan(d["months"][2]),
                     wan(sum(d["months"][:3])), "无历史" if d["hist"] <= 0 else ""])
    rows.append(["合计", wan(t["hist"]), "100.0%", wan(t["target"]),
                 wan(sum(res["months"][r][0] for r in ctx["regions"])),
                 wan(sum(res["months"][r][1] for r in ctx["regions"])),
                 wan(sum(res["months"][r][2] for r in ctx["regions"])),
                 wan(sum(sum(res["months"][r][:3]) for r in ctx["regions"])), ""])
    print_table(["区域", "历史", "占比", "年度目标", "1月", "2月", "3月", "Q1合计", "备注"], rows)

    if res["elapsed"]:
        print(f"\n二、达成看板（截至 {ctx['year']}-{res['elapsed']:02d}，累计计划 vs 累计实际，万元）")
        rows = []
        for r in ctx["regions"]:
            d = res["rows"][r]
            rows.append([r, wan(d["target"]), wan(d["plan_ytd"]), wan(d["actual"]),
                         pct(d["rate"]), d["status"], wan(d["proj"]), pct(d["annual_rate"]),
                         wan(d["gap"])])
        rows.append(["合计", wan(t["target"]), wan(t["plan_ytd"]), wan(t["actual"]),
                     pct(t["rate"]), t["status"], wan(t["proj"]), pct(t["annual_rate"]),
                     wan(t["gap"])])
        print_table(["区域", "年度目标", "累计计划", "累计实际", "达成率", "状态",
                     "全年预测", "预测达成", "缺口"], rows)
        print(f"  全年预测 = 累计实际 ÷ {res['elapsed']} × 12（线性外推）；缺口 = 年度目标 − 全年预测。")

        print("\n三、缺口清单（按缺口从大到小）")
        gaps = sorted([r for r in ctx["regions"] if (res["rows"][r]["gap"] or 0) > 0],
                      key=lambda r: -res["rows"][r]["gap"])
        if gaps:
            for i, r in enumerate(gaps, 1):
                d = res["rows"][r]
                print(f"  {i}. {r}　缺 {wan(d['gap'])} 万（预测达成 {pct(d['annual_rate'])}）"
                      + (f"，剩余 {12 - res['elapsed']} 个月每月需多做 {wan(d['need'])} 万" if d["need"] else ""))
        else:
            print("  没有缺口：按当前节奏都能完成。")
    else:
        print("\n二、达成看板：实际业绩里没有本年度数据，先补「实际业绩」表再跑。")

    if res["nohist"]:
        tail = "（目标表直接指定）" if ctx["target_per"] else "（无历史区域之间等分）"
        print(f"\n四、无历史数据（{len(res['nohist'])} 个）："
              + "、".join(res["nohist"]) + tail)
    else:
        print("\n四、无历史数据：没有。")
    bad = [x for x in ctx["issues"] if x[0]]
    print(f"\n数据问题：{len(bad)} 条" + ("（先跑 check 看怎么改）" if bad else ""))

    print("\n已生成：")
    print(f"  {xls}")
    print("    6 张表：汇总、区域月度分解、人员分解、达成看板、缺口清单、口径说明")
    print("\n提醒：预测是线性外推，Q1 的节奏不能代表全年；按月看实际进度再调整。")
    return 0


def parse_pairs(text, percent=False):
    """解析 A=20%,B=10% 这种"""
    out = {}
    if not text:
        return out
    for part in re.split(r"[,，;；]", text):
        part = part.strip()
        if not part:
            continue
        if "=" not in part and "＝" not in part:
            raise hk.UserError(f"「{part}」要写成 名称=数值，例如 A=20%")
        k, v = re.split(r"[=＝]", part, maxsplit=1)
        n = to_num(v)
        if n is None:
            raise hk.UserError(f"「{part}」里的数值认不出")
        if percent:
            if "%" in v or abs(n) > 1.5:
                n = n / 100.0
        out[k.strip()] = n
    return out


# ---------- Excel ----------

STATUS_FILL = {"领先": "C6EFCE", "达标": "C6EFCE", "偏慢": "FFEB9C", "落后": "FFC7CE",
               "无计划": "EDEDED", "无历史数据": "EDEDED"}


def write_xlsx(out, ctx, res, method, growth, fixed):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    hf = PatternFill("solid", fgColor="DCE6F1")
    bold = Font(bold=True)

    def head(ws, names, row=2, widths=None):
        for j, h in enumerate(names, 1):
            c = ws.cell(row, j, h)
            c.font = bold
            c.fill = hf
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        if widths:
            for j, w in enumerate(widths, 1):
                ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = ws.cell(row + 1, 1)

    def money(c):
        c.number_format = "#,##0.00"

    def rate(c):
        c.number_format = "0.0%"

    def status(cell, st):
        fill = STATUS_FILL.get(st)
        if fill:
            cell.fill = PatternFill("solid", fgColor=fill)

    wb = Workbook()
    t = res["total"]
    y = ctx["year"]

    # 汇总
    ws = wb.active
    ws.title = "汇总"
    ws["A1"] = f"销售目标分解（{y} 年）"
    ws["A1"].font = Font(bold=True, size=14)
    info = [
        ("目标年度", y, ""),
        ("年度目标（元）", ctx["target_total"], "表里的金额按「%s」读入，输出统一换成元" % ctx["unit"]),
        ("历史业绩合计（元）", t["hist"],
         f"来自「{ctx['hname']}」{len(ctx['hist_recs'])} 行"
         + (f"，取 {ctx['hist_year']} 年" if ctx["hist_year"] else "，未标年份")),
        ("分解方法", {"share": "按历史占比", "equal": "等分", "growth": "增长率加权"}[method],
         "增长率：" + ("、".join(f"{k}={v * 100:.1f}%" for k, v in growth.items()) if growth else "无")),
        ("已过月数", res["elapsed"] or "未填实际", "按实际业绩里最大的月份"),
        ("累计计划（元）", t["plan_ytd"], "1 月到已过月数的计划合计"),
        ("累计实际（元）", t["actual"], f"来自「{ctx['aname'] or '实际业绩'}」{len(ctx['act_recs'])} 行"),
        ("累计达成率", t["rate"], "累计实际 ÷ 累计计划"),
        ("状态", t["status"], "≥110% 领先，100–110% 达标，80–100% 偏慢，<80% 落后"),
        ("全年预测（元）", t["proj"], "累计实际 ÷ 已过月数 × 12"),
        ("预测达成率", t["annual_rate"], "全年预测 ÷ 年度目标"),
        ("预测缺口（元）", t["gap"], "年度目标 − 全年预测，正数是缺口"),
    ]
    for i, (k, v, note) in enumerate(info, 3):
        ws.cell(i, 1, k).font = bold
        c = ws.cell(i, 2, v)
        if isinstance(v, float):
            if "率" in k or k in ("预测达成率",):
                rate(c)
            else:
                money(c)
        ws.cell(i, 3, note)
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 62
    r0 = len(info) + 5
    ws.cell(r0, 1, "无历史数据的区域").font = bold
    ws.cell(r0, 2, "、".join(res["nohist"]) if res["nohist"] else "没有")
    ws.cell(r0 + 1, 1, "说明").font = bold
    ws.cell(r0 + 1, 2, "；".join(res["notes"]) if res["notes"] else "无")
    ws.cell(r0 + 1, 2).alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells(start_row=r0 + 1, start_column=2, end_row=r0 + 1, end_column=3)

    # 区域月度分解
    ws = wb.create_sheet("区域月度分解")
    ws["A1"] = f"{y} 年区域月度目标（元；方法：{ {'share': '历史占比', 'equal': '等分', 'growth': '增长率加权'}[method] }）"
    ws["A1"].font = Font(bold=True, size=12)
    names = ["区域", "去年业绩", "占比", "年度目标"] + [f"{m}月" for m in MONTHS] + ["合计", "备注"]
    head(ws, names, widths=[10, 13, 8, 13] + [11] * 12 + [13, 12])
    rownum = 3
    for r in ctx["regions"]:
        d = res["rows"][r]
        ws.cell(rownum, 1, r)
        money(ws.cell(rownum, 2, d["hist"]))
        rate(ws.cell(rownum, 3, d["weight"]))
        money(ws.cell(rownum, 4, d["target"]))
        for m in range(12):
            money(ws.cell(rownum, 5 + m, d["months"][m]))
        money(ws.cell(rownum, 17, round(sum(d["months"]), 2)))
        note = "无历史数据，按无历史区域等分" if d["hist"] <= 0 else ""
        mode = res["month_mode"].get(r)
        if d["hist"] > 0 and mode == "annual":
            note = "只给年度数据，按月 12 等分"
        elif d["hist"] > 0 and mode == "partial":
            note = f"去年只有 {len(res['monthly'].get(r) or {})} 个月数据，按月 12 等分"
        ws.cell(rownum, 18, note)
        rownum += 1
    ws.cell(rownum, 1, "合计").font = bold
    money(ws.cell(rownum, 2, t["hist"]))
    rate(ws.cell(rownum, 3, 1.0))
    money(ws.cell(rownum, 4, ctx["target_total"]))
    for m in range(12):
        money(ws.cell(rownum, 5 + m, round(sum(res["months"][r][m] for r in ctx["regions"]), 2)))
    money(ws.cell(rownum, 17, round(sum(sum(res["months"][r]) for r in ctx["regions"]), 2)))

    # 人员分解
    ws = wb.create_sheet("人员分解")
    ws["A1"] = "人员目标与达成（元；同一区域多人按去年各人占比拆）"
    ws["A1"].font = Font(bold=True, size=12)
    head(ws, ["区域", "销售", "去年业绩", "占比", "年度目标", "累计计划", "累计实际",
              "达成率", "状态", "全年预测", "缺口/超额", "备注"],
         widths=[10, 12, 12, 8, 12, 12, 12, 9, 8, 12, 12, 20])
    rownum = 3
    for p in res["persons"]:
        ws.cell(rownum, 1, p["region"])
        ws.cell(rownum, 2, p["person"])
        money(ws.cell(rownum, 3, p["hist"]))
        rate(ws.cell(rownum, 4, (p["target"] / res["rows"][p["region"]]["target"])
                     if res["rows"][p["region"]]["target"] else 0))
        money(ws.cell(rownum, 5, p["target"]))
        money(ws.cell(rownum, 6, p["plan_ytd"]))
        money(ws.cell(rownum, 7, p["actual"]))
        rate(ws.cell(rownum, 8, p["rate"]))
        c = ws.cell(rownum, 9, p["status"])
        status(c, p["status"])
        money(ws.cell(rownum, 10, p["proj"]))
        money(ws.cell(rownum, 11, p["gap"]))
        ws.cell(rownum, 12, "实际有业绩、历史没有" if p.get("extra") else "")
        rownum += 1

    # 达成看板
    ws = wb.create_sheet("达成看板")
    ws["A1"] = f"{y} 年累计达成与全年预测（元；截至 {res['elapsed'] or '—'} 月）"
    ws["A1"].font = Font(bold=True, size=12)
    head(ws, ["区域", "年度目标", "累计计划", "累计实际", "累计达成率", "状态",
              "全年预测", "预测达成率", "缺口", "剩余月需月均"],
         widths=[10, 13, 13, 13, 12, 8, 13, 12, 13, 14])
    rownum = 3
    for r in ctx["regions"] + [None]:
        d = t if r is None else res["rows"][r]
        ws.cell(rownum, 1, "合计" if r is None else r).font = bold if r is None else Font()
        money(ws.cell(rownum, 2, d["target"]))
        money(ws.cell(rownum, 3, d["plan_ytd"]))
        money(ws.cell(rownum, 4, d["actual"]))
        rate(ws.cell(rownum, 5, d["rate"]))
        c = ws.cell(rownum, 6, d["status"])
        status(c, d["status"])
        money(ws.cell(rownum, 7, d["proj"]))
        rate(ws.cell(rownum, 8, d["annual_rate"]))
        money(ws.cell(rownum, 9, d["gap"]))
        money(ws.cell(rownum, 10, d["need"]))
        rownum += 1

    # 缺口清单
    ws = wb.create_sheet("缺口清单")
    ws["A1"] = "缺口清单（按缺口从大到小；缺口 = 年度目标 − 全年预测）"
    ws["A1"].font = Font(bold=True, size=12)
    head(ws, ["序", "区域", "年度目标", "累计实际", "全年预测", "缺口", "预测达成率", "状态", "建议"],
         widths=[6, 10, 13, 13, 13, 13, 12, 8, 46])
    items = sorted(ctx["regions"], key=lambda r: -(res["rows"][r]["gap"] if res["rows"][r]["gap"] is not None else -1e18))
    rownum = 3
    for i, r in enumerate(items, 1):
        d = res["rows"][r]
        ws.cell(rownum, 1, i)
        ws.cell(rownum, 2, r)
        money(ws.cell(rownum, 3, d["target"]))
        money(ws.cell(rownum, 4, d["actual"]))
        money(ws.cell(rownum, 5, d["proj"]))
        money(ws.cell(rownum, 6, d["gap"]))
        rate(ws.cell(rownum, 7, d["annual_rate"]))
        c = ws.cell(rownum, 8, d["status"])
        status(c, d["status"])
        if d["proj"] is None:
            tip = "本年度还没有实际业绩：先补「实际业绩」表再算预测"
        elif (d["gap"] or 0) > 0 and d["need"] is not None:
            tip = f"剩余 {12 - res['elapsed']} 个月，每月至少做 {d['need'] / WAN:,.2f} 万才能补齐"
        elif (d["gap"] or 0) > 0:
            tip = "已经到 12 月，缺口只能在最后一个月补"
        else:
            tip = "按当前节奏可完成，保持并防止年底压单"
        ws.cell(rownum, 9, tip)
        rownum += 1

    # 口径说明
    ws = wb.create_sheet("口径说明")
    lines = [
        f"目标年度：{y}；年度目标 {ctx['target_total']:,.2f} 元（{wan(ctx['target_total'])} 万元）。",
        f"读入单位：{ctx['unit']}；表里写「600万」「600万元」会按万换算，写纯数字按 --unit 换算。",
        "分解口径（三选一）：",
        "  · 历史占比（默认）：按去年各区域业绩占比分，A 600 万、B 360 万、C 240 万 → 目标 A 600、B 360、C 240 万。",
        "  · 等分：不看历史，每个区域拿一样的份额。",
        "  · 增长率加权：权重 = 去年业绩 ×（1 + 该区域增长率），增长率用 --growth 指定。",
        "没给去年数据的区域：列入「无历史数据」，默认把无历史区域当作一个平均区域，在无历史区域之间等分，已知区域按历史占比分剩下的；"
        "也可以用 --weight 指定它占全年目标的百分比（例如 西北=10%）。",
        "按月分解：有去年各月数据就按各月占比；只有年度数据就 12 等分（A 600 万 → 每月 50 万）。",
        "人员分解：同一区域多人时，按去年各人业绩占比再拆；没有人员列或没有历史，归「未分配」。",
        "达成率：累计实际 ÷ 累计计划（1 月到实际数据最大月份的计划）。",
        "状态：≥110% 领先，100–110% 达标，80–100% 偏慢，<80% 落后。",
        "全年预测：累计实际 ÷ 已过月数 × 12（线性外推）；缺口 = 年度目标 − 全年预测。",
        "剩余月需月均 =（年度目标 − 累计实际）÷（12 − 已过月数）。",
        "金额一律四舍五入到分；区域、月份、人员的分配合计都校准到目标，不会差一分钱。",
        "预测只是按当前节奏外推，不代替业务判断；季节性强的行业请按月看实际进度。",
    ]
    for i, line in enumerate(lines, 1):
        ws.cell(i, 1, line)
    ws.column_dimensions["A"].width = 110

    wb.save(str(out))


# ---------- 检查 ----------

def validate(ctx):
    issues = list(ctx["issues"])
    seen = {}
    for r in ctx["hist_recs"]:
        key = (r["region"], r["person"], r["y"], r["m"], r["customer"], r["product"])
        if key in seen:
            issues.append((r["row"], f"历史业绩重复：{r['region']}/{r['person'] or '未分配'}/"
                                     f"{fmt_p((r['y'], r['m'])) if r['m'] else '年度'} 出现多次",
                           "多行会重复累加，合并成一行；不同月份就补上期间列"))
        seen[key] = True
        if r["amount"] < 0:
            issues.append((r["row"], f"历史业绩是负数：{r['amount']:,.2f} 元", "退货单独列，不要用负业绩冲抵目标基数"))
    for r in ctx["act_recs"]:
        if r["amount"] < 0:
            issues.append((r["row"], f"实际业绩是负数：{r['amount']:,.2f} 元", "退货单独说明；负业绩会让达成率和预测偏低"))
        if r["m"] and not (1 <= r["m"] <= 12):
            issues.append((r["row"], f"月份 {r['m']} 不合法", "期间写成 2026-11、11 月或 202611"))
    tp = ctx["target_per"]
    if tp and abs(sum(tp.values()) - ctx["target_total"]) > 0.01:
        issues.append((0, f"目标表分区域合计 {sum(tp.values()):,.2f} 元，和总额 {ctx['target_total']:,.2f} 元不一致",
                       "把总额改成各区域之和，或删掉合计行让脚本自己加"))
    for r in ctx["regions"]:
        if not any(h["region"] == r for h in ctx["hist_recs"]):
            issues.append((0, f"区域「{r}」没有去年业绩", "会按无历史数据处理（无历史区域之间等分）；有数据就补进历史表"))
    mons = {}
    for r in ctx["hist_recs"]:
        if r["m"]:
            mons.setdefault(r["region"], set()).add(r["m"])
    for reg, ms in mons.items():
        if len(ms) < 6:
            issues.append((0, f"区域「{reg}」去年只有 {len(ms)} 个月的数据",
                           "按月占比会失真，脚本按 12 等分处理；补齐 12 个月再跑更准"))
    if not ctx["act_recs"]:
        issues.append((0, "没有本年度实际业绩", "补一张「实际业绩」表（期间、区域、销售、金额），否则只能看分解、算不了达成"))
    return issues


def cmd_check(a):
    if not a.file:
        print("不带文件：用内置小例子自检分解、分配和达成算法\n")
        return selftest()
    ctx = load(a)
    issues = validate(ctx)
    print(f"销售目标数据检查：{ctx['file'].name}　目标年度 {ctx['year']}　"
          f"年度目标 {wan(ctx['target_total'])} 万　区域 {len(ctx['regions'])} 个")
    print(f"  历史业绩：{len(ctx['hist_recs'])} 行（「{ctx['hname']}」）")
    print(f"  实际业绩：{len(ctx['act_recs'])} 行" + (f"（「{ctx['aname']}」）" if ctx["aname"] else "（没有）"))
    if not issues:
        print("\n没有发现问题；可以跑 plan 出分解表和达成看板。")
        return 0
    print()
    for i, (row, what, fix) in enumerate(issues, 1):
        where = f"第 {row} 行" if row else "整表"
        print(f"  {i}. {where}　{what}")
        print(f"     怎么改：{fix}")
    bad = sum(1 for x in issues if x[0])
    print(f"\n合计 {len(issues)} 条（其中带行号的 {bad} 条）。改完再跑 plan。")
    return 0


def selftest():
    W = WAN
    cases = []

    def eq(name, got, want, tol=0.006):
        ok = abs(got - want) <= tol if isinstance(want, (int, float)) and not isinstance(want, bool) else got == want
        cases.append(ok)
        shown = f"{got:,.2f}" if isinstance(got, float) else str(got)
        print(f"  {'✔' if ok else '✘'} {name}：得到 {shown}，应为 {want}")

    print("算例 1：年度目标 1200 万，去年 A 600、B 360、C 240 万（占比 50%/30%/20%）")
    hist = {"A": 600 * W, "B": 360 * W, "C": 240 * W}
    t, w, _ = split_regions(1200 * W, hist, ["A", "B", "C"], "share")
    eq("A 目标（万元）", t["A"] / W, 600.0)
    eq("B 目标（万元）", t["B"] / W, 360.0)
    eq("C 目标（万元）", t["C"] / W, 240.0)
    eq("A 占比", w["A"] / sum(w.values()), 0.5)
    eq("合计", sum(t.values()) / W, 1200.0)

    print("算例 2：同一目标改用等分和增长率加权")
    t2, _, _ = split_regions(1200 * W, hist, ["A", "B", "C"], "equal")
    eq("等分 A（万元）", t2["A"] / W, 400.0)
    eq("等分 C（万元）", t2["C"] / W, 400.0)
    t3, _, _ = split_regions(1200 * W, hist, ["A", "B", "C"], "growth", {"A": 0.25})
    eq("增长率加权：A 600×1.25，总权重 1350，A 目标（万元）", t3["A"] / W, 1200 * 750 / 1350)
    eq("增长率加权：合计", sum(t3.values()) / W, 1200.0)

    print("算例 3：目标里有 D 400 万，去年没有 D 的业绩")
    t4, _, notes = split_regions(1200 * W, hist, ["A", "B", "C", "D"], "share")
    eq("D 按无历史区域等分拿 300 万", t4["D"] / W, 300.0)
    eq("A 变成 450 万", t4["A"] / W, 450.0)
    eq("合计仍然是 1200 万", sum(t4.values()) / W, 1200.0)
    eq("notes 里说明 D 没历史", any("D" in n and "没有历史" in n for n in notes), True)

    print("算例 4：--weight 指定 D 占 10%")
    t5, _, _ = split_regions(1200 * W, hist, ["A", "B", "C", "D"], "share", fixed={"D": 0.10})
    eq("D 目标（万元）", t5["D"] / W, 120.0)
    eq("A 分剩下的 90% 里的 50%", t5["A"] / W, 540.0)
    eq("合计", sum(t5.values()) / W, 1200.0)

    print("算例 5：按月分解（A 600 万，只有年度数据 → 12 等分）")
    am = split_months(600 * W, {})
    eq("A 每月（万元）", am[0] / W, 50.0)
    eq("A Q1 合计（万元）", sum(am[:3]) / W, 150.0)
    am2 = split_months(600 * W, {m: (60 * W if m == 1 else 40 * W if m == 2 else 0) for m in MONTHS})
    eq("有 12 个月历史时 1 月占 60%（万元）", am2[0] / W, 360.0)
    eq("有 12 个月历史时 2 月占 40%（万元）", am2[1] / W, 240.0)
    am3 = split_months(600 * W, {1: 60 * W, 2: 40 * W})
    eq("只有 2 个月历史：按 12 等分，1 月 50 万", am3[0] / W, 50.0)

    print("算例 6：Q1 实际 A 130、B 100、C 40 万（合计 270 万）")
    plan = {r: split_months(t[r], {}) for r in ("A", "B", "C")}
    actual = {"A": 130 * W, "B": 100 * W, "C": 40 * W}
    rows = {r: dashboard(t[r], plan[r], actual[r], 3) for r in ("A", "B", "C")}
    eq("A Q1 计划（万元）", rows["A"]["plan_ytd"] / W, 150.0)
    eq("C Q1 达成率", rows["C"]["rate"], 40 / 60)
    eq("C 状态", rows["C"]["status"], "落后")
    eq("A 状态（86.7%）", rows["A"]["status"], "偏慢")
    eq("B 状态（111.1%）", rows["B"]["status"], "领先")
    total_act = sum(actual.values())
    total_months = [sum(plan[r][i] for r in plan) for i in range(12)]
    tt = dashboard(1200 * W, total_months, total_act, 3)
    eq("合计 Q1 计划（万元）", tt["plan_ytd"] / W, 300.0)
    eq("合计达成率 270/300", tt["rate"], 0.9)
    eq("合计状态", tt["status"], "偏慢")
    eq("线性外推全年（万元）", tt["proj"] / W, 1080.0)
    eq("缺口（万元）", tt["gap"] / W, 120.0)
    eq("剩余 9 个月每月需（万元）", tt["need"] / W, 930 / 9)

    print("算例 7：同一区域多人按去年各人占比再拆")
    pv = allocate(600 * W, [360 * W, 240 * W])
    eq("A 区域张伟（万元）", pv[0] / W, 360.0)
    eq("A 区域李娜（万元）", pv[1] / W, 240.0)

    print("算例 8：分到分的四舍五入")
    v = allocate(100.0, [1, 1, 1])
    eq("100 元三等分合计", round(sum(v), 2), 100.0)
    eq("100 元三等分第一项", v[0], 33.34)
    v2 = allocate(0.03, [1, 1])
    eq("3 分两等分合计", round(sum(v2), 2), 0.03)

    print("算例 9：期间解析")
    eq("2026-11", parse_period("2026-11", 2027), (2026, 11))
    eq("2026年11月", parse_period("2026年11月", 2027), (2026, 11))
    eq("202611", parse_period("202611", 2027), (2026, 11))
    eq("11 月（补目标年度）", parse_period("11月", 2027), (2027, 11))
    eq("Excel 日期", parse_period(date(2026, 11, 5), 2027), (2026, 11))
    eq("认不出", parse_period("待定", 2027), None)

    ok = all(cases)
    print(f"\n{sum(cases)}/{len(cases)} 项通过。" + ("结论：计算引擎正常。" if ok else "结论：有算错的，别用，先查脚本。"))
    return 0 if ok else 2


# ---------- 示例 ----------

def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "销售目标示例.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "销售目标示例.xlsx"
    out = hk.new_path(out)
    hf = PatternFill("solid", fgColor="DCE6F1")
    bold = Font(bold=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "目标"
    ws["A1"] = "2027 年度销售目标（金额单位：万元；数据是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["区域", "年度目标"], 1):
        c = ws.cell(2, j, h)
        c.font = bold
        c.fill = hf
    ws.cell(3, 1, "合计")
    ws.cell(3, 2, 1200)
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 14

    ws = wb.create_sheet("历史业绩")
    for j, h in enumerate(["期间", "区域", "销售", "金额"], 1):
        c = ws.cell(1, j, h)
        c.font = bold
        c.fill = hf
    hist = {
        "A 华东": [("张伟", 30), ("李娜", 20)],
        "B 华南": [("王涛", 30)],
        "C 华北": [("赵敏", 20)],
    }
    r = 2
    for region, owners in hist.items():
        for m in range(1, 13):
            for person, monthly in owners:
                ws.cell(r, 1, f"2026-{m:02d}")
                ws.cell(r, 2, region)
                ws.cell(r, 3, person)
                ws.cell(r, 4, monthly)
                r += 1
    ws.column_dimensions["A"].width = 11
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 10
    ws.column_dimensions["D"].width = 12

    ws = wb.create_sheet("实际业绩")
    for j, h in enumerate(["期间", "区域", "销售", "金额"], 1):
        c = ws.cell(1, j, h)
        c.font = bold
        c.fill = hf
    actual = [
        ("2027-01", "A 华东", "张伟", 50), ("2027-01", "A 华东", "李娜", 30),
        ("2027-01", "B 华南", "王涛", 40), ("2027-01", "C 华北", "赵敏", 10),
        ("2027-02", "A 华东", "张伟", 30), ("2027-02", "A 华东", "李娜", 20),
        ("2027-02", "B 华南", "王涛", 30), ("2027-02", "C 华北", "赵敏", 15),
        ("2027-03", "A 华东", "张伟", 0), ("2027-03", "A 华东", "李娜", 0),
        ("2027-03", "B 华南", "王涛", 30), ("2027-03", "C 华北", "赵敏", 15),
    ]
    # A 华东 Q1 = 50+30+30+20 = 130；B = 40+30+30 = 100；C = 10+15+15 = 40
    for i, row in enumerate(actual, 2):
        for j, v in enumerate(row, 1):
            ws.cell(i, j, v)
    ws.column_dimensions["A"].width = 11
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 10
    ws.column_dimensions["D"].width = 12

    wb.save(str(out))
    print(f"已存：{out}（三张表：目标、历史业绩、实际业绩；金额单位万元，数据是编的）")
    print("这份示例就是手算场景：")
    print("  年度目标 1200 万；去年 A 600、B 360、C 240 万（50%/30%/20%）")
    print("  按历史占比分：A 600、B 360、C 240 万；A 每月 50 万，Q1 计划 150 万")
    print("  Q1 实际：A 130、B 100、C 40 万（合计 270 万）")
    print("  → 合计达成率 90%，C 40/60=66.7% 落后，线性外推全年 1080 万，缺口 120 万")
    print(f"\n接着跑：plan {out.name}　和　check {out.name}")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读目标/业绩表、能写分解 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("只用标准库算分解和达成率，不需要 numpy / pandas；CSV 也能读。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="qp.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("plan", help="主命令：拆目标、算达成率和全年预测，出分解表 Excel")
    c.add_argument("file", help="目标/历史业绩/实际业绩表（可以放在同一个 Excel 的不同工作表里）")
    c.add_argument("--history", dest="history_file", help="历史业绩在单独的文件里时指定")
    c.add_argument("--actual", dest="actual_file", help="实际业绩在单独的文件里时指定")
    c.add_argument("--sheet-history", help="历史业绩是哪一张工作表")
    c.add_argument("--sheet-actual", help="实际业绩是哪一张工作表")
    c.add_argument("--sheet-target", help="目标表是哪一张工作表")
    c.add_argument("--target", type=float, help="年度目标总额（默认按 --unit，万元）")
    c.add_argument("--year", type=int, help="目标年度（默认取实际业绩的年份，没有就取历史年份+1）")
    c.add_argument("--method", choices=("share", "equal", "growth"), default="share",
                   help="区域分解方法：share 历史占比（默认）、equal 等分、growth 增长率加权")
    c.add_argument("--growth", help="增长率加权用的各区域增长率，如 A=20%%,B=10%%")
    c.add_argument("--weight", help="直接指定某区域占全年目标的百分比，如 西北=10%%")
    c.add_argument("--unit", choices=("万元", "元"), default="万元",
                   help="表里的金额单位，默认万元")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="不带文件：内置小例子自检算法；带文件：查目标/业绩数据")
    c.add_argument("file", nargs="?")
    c.add_argument("--history", dest="history_file")
    c.add_argument("--actual", dest="actual_file")
    c.add_argument("--sheet-history")
    c.add_argument("--sheet-actual")
    c.add_argument("--sheet-target")
    c.add_argument("--target", type=float)
    c.add_argument("--year", type=int)
    c.add_argument("--unit", choices=("万元", "元"), default="万元")
    c = s.add_parser("sample", help="造一份目标+历史+实际业绩的示例表（对应手算场景）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"plan": cmd_plan, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
