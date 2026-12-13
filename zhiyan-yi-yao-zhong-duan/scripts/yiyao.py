"""医药终端市场潜力测算：读终端清单（终端名称、类型、床位或门诊量、覆盖状态、当前月销量）和
产品参数（目标患者数、渗透率、疗程天数、单日费用、单价、覆盖率），按终端规模把目标患者数分摊到
每个终端，算理论市场、可达市场、当前份额和潜力差额，按终端类型和覆盖状态汇总，
做渗透率 × 单价各 ±20% 的四象限敏感性；查终端数为负、渗透率超 100% 或为负、单价为空、
类型不在枚举、覆盖状态不在枚举、重复终端名。
出终端潜力测算、敏感性分析、汇总表三份 Excel。全部在本机算，不联网、不调模型。"""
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

DISCLAIM = ("潜力测算按「目标患者数 → 按终端规模分摊 → 渗透率 × 疗程 × 单日费用」推理论市场，"
            "再乘覆盖率得可达市场；当前份额按「月销量 × 单价 × 12」年化。是决策参考，不是财务承诺。")

Q2 = Decimal("0.01")
Q4 = Decimal("0.0001")
HUNDRED = Decimal("100")

# ---------- 枚举 ----------

TERM_TYPES = ["三甲", "二甲", "一级", "社区", "连锁药店", "单体药店"]
TYPE_ALIASES = {
    "三甲": ("三甲", "三级甲等", "三级甲等医院", "三甲医院", "3a", "3甲"),
    "二甲": ("二甲", "二级甲等", "二级甲等医院", "二甲医院", "2甲"),
    "一级": ("一级", "一级医院", "一级甲等", "一甲"),
    "社区": ("社区", "社区卫生服务中心", "社区卫生服务站", "社区医院", "社区中心", "乡镇卫生院"),
    "连锁药店": ("连锁药店", "连锁", "连锁药房", "连锁大药房", "全国连锁", "区域连锁"),
    "单体药店": ("单体药店", "单体", "单体药房", "独立药店", "个体药店", "零售药店"),
}
COVER_YES = ("已覆盖", "覆盖", "已开发", "已准入", "已进", "已铺货", "已有", "现有覆盖")
COVER_NO = ("未覆盖", "未开发", "未准入", "空白", "待开发", "没有覆盖", "无覆盖")

# ---------- 表头 ----------

TERM_ALIASES = {
    "name": ("终端名称", "终端", "医院名称", "机构名称", "门店名称", "客户名称", "名称", "终端店名"),
    "type": ("类型", "终端类型", "等级", "医院等级", "医疗机构类型", "终端类别", "机构类型"),
    "qty": ("床位或门诊量", "床位/门诊量", "床位或门诊", "床位数", "床位", "门诊量", "月门诊量",
            "终端数", "门店数", "规模", "数量"),
    "cover": ("覆盖状态", "是否覆盖", "覆盖", "开发状态", "准入状态", "覆盖情况"),
    "sales": ("当前月销量", "月销量", "当前销量", "销量", "本月销量", "月销售量", "当前月销售", "月销"),
}
TERM_ORDER = ["name", "type", "qty", "cover", "sales"]
TERM_NAME = {"name": "终端名称", "type": "类型", "qty": "床位/门诊量", "cover": "覆盖状态",
             "sales": "当前月销量"}

PARAM_ALIASES = {
    "patients": ("目标患者数", "目标患者", "患者数", "适应症患者数", "患病人数", "目标人群", "目标患者数量"),
    "rate": ("渗透率", "市场渗透率", "渗透比例", "渗透"),
    "days": ("疗程天数", "疗程", "平均疗程", "治疗天数", "用药天数"),
    "daily": ("单日费用", "日费用", "日均费用", "每日费用", "单日花费"),
    "price": ("单价", "零售单价", "盒单价", "单盒价格", "终端单价", "零售价", "价格"),
    "cover": ("覆盖率", "渠道覆盖率", "终端覆盖率", "可达率", "覆盖比例"),
}
PARAM_ORDER = ["patients", "rate", "days", "daily", "price", "cover"]
PARAM_NAME = {"patients": "目标患者数", "rate": "渗透率", "days": "疗程天数", "daily": "单日费用",
              "price": "单价", "cover": "覆盖率"}
PARAM_KEY_COL = ("参数名", "参数", "项目", "项目名称", "参数名称", "指标", "名称", "属性")
PARAM_VAL_COL = ("值", "数值", "取值", "参数值", "设定值", "值（数值）")


def _na(d):
    return {k: [norm(a) for a in v] for k, v in d.items()}


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


# ---------- 读文件 ----------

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


# ---------- 数字 ----------

def parse_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip().replace(",", "").replace("，", "")
    if not s:
        return None
    s = s.replace("¥", "").replace("￥", "").replace("元", "").strip()
    if s.endswith("%") or s.endswith("％"):
        try:
            return Decimal(s[:-1].strip()) / HUNDRED
        except InvalidOperation:
            return None
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)", s)
    if m:
        return Decimal(m.group(1)) * (Decimal("10000") if m.group(2) == "万" else Decimal("1000"))
    try:
        return Decimal(s)
    except InvalidOperation:
        return None


def parse_rate(v):
    """渗透率、覆盖率：60% → 0.6；0.6 → 0.6；60 → 0.6（大于 1 的数按百分数看）。"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, str) and ("%" in v or "％" in v):
        return parse_num(v)
    x = parse_num(v)
    if x is None:
        return None
    if x > 1:
        return (x / HUNDRED).quantize(Q4, rounding=ROUND_HALF_UP)
    return x


def d2(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(Q2, rounding=ROUND_HALF_UP)


def d4(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(Q4, rounding=ROUND_HALF_UP)


def div(a, b):
    if b is None or b == 0:
        return None
    return d4(Decimal(a) / Decimal(b))


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def pct(x):
    return "—" if x is None else f"{float(x) * 100:.1f}%"


# ---------- 表头识别 ----------

def detect_columns(headers, aliases, order):
    hs = [norm(h) for h in headers]
    na = _na(aliases)
    found, used = {}, set()
    for role in order:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in na[role]:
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
            hit = [a for a in na[role] if a and a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def score_term(cols):
    if "name" not in cols or "type" not in cols:
        return -1
    return (len(cols) + (2 if "qty" in cols else 0) + (2 if "sales" in cols else 0)
            + (2 if "cover" in cols else 0))


def find_term_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, TERM_ALIASES, TERM_ORDER)
        sc = score_term(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


def find_param_header(rows):
    """参数表：一格是参数名、旁边一格是值。返回 (表头行, 名在第几列, 值在第几列)。"""
    kn = [norm(a) for a in PARAM_KEY_COL]
    vn = [norm(a) for a in PARAM_VAL_COL]
    for i, r in enumerate(rows[:15]):
        hs = [norm(h) for h in r]
        ki = next((j for j, h in enumerate(hs) if h in kn), None)
        vi = next((j for j, h in enumerate(hs) if h in vn and j != ki), None)
        if ki is not None and vi is not None:
            return i, ki, vi
    return None, None, None


# ---------- 枚举归一 ----------

def pick_from(canon, aliases, raw):
    t = norm(raw)
    if not t:
        return None
    na = _na(aliases)
    for c in canon:
        if t == norm(c) or t in na[c]:
            return c
    cand = [(len(a), c) for c in canon for a in na[c] if a and a in t]
    return max(cand)[1] if cand else None


def pick_cover(raw):
    t = norm(raw)
    if not t:
        return None
    if t in [norm(x) for x in COVER_NO]:
        return "未覆盖"
    if t in [norm(x) for x in COVER_YES]:
        return "已覆盖"
    if "部分" in t or "半" in t or "part" in t or "pending" in t:
        return None
    if "未" in t or "没" in t or "待" in t or "空白" in t or "无" in t:
        return "未覆盖"
    if "覆盖" in t or "准入" in t or "开发" in t:
        return "已覆盖"
    return None


# ---------- 解析 ----------

def parse_terms(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        name = str(g("name") or "").strip()
        if name.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        raw_qty = str(g("qty") or "").strip()
        raw_sales = str(g("sales") or "").strip()
        cover_raw = str(g("cover") or "").strip()
        out.append({
            "row": i + 1,
            "name": name,
            "type_raw": str(g("type") or "").strip(),
            "type": pick_from(TERM_TYPES, TYPE_ALIASES, g("type")),
            "qty_raw": raw_qty,
            "qty": parse_num(g("qty")),
            "cover_raw": cover_raw,
            "cover": pick_cover(cover_raw),
            "sales_raw": raw_sales,
            "sales": parse_num(g("sales")),
        })
    return out


def parse_params(rows, hrow, ki, vi):
    got, unknown = {}, []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if ki >= len(row):
            continue
        key = str(row[ki] or "").strip()
        if not key:
            continue
        val = row[vi] if vi < len(row) else None
        role = None
        t = norm(key)
        na = _na(PARAM_ALIASES)
        for r in PARAM_ORDER:
            if t in na[r]:
                role = r
                break
        if role is None:
            for r in PARAM_ORDER:
                hit = [a for a in na[r] if a and a in t]
                if hit:
                    role = (max(hit, key=len), r)[1]
                    break
        if role is None:
            unknown.append(key)
            continue
        if role in got:
            continue
        got[role] = {"raw": str(val if val is not None else "").strip(),
                     "num": parse_rate(val) if role in ("rate", "cover") else parse_num(val),
                     "row": i + 1}
    return got, unknown


# ---------- 计算 ----------

def check_params(params):
    probs = []

    def add(lv, what, fix, row=None):
        probs.append({"lv": lv, "row": row, "who": "产品参数", "what": what, "fix": fix})

    need = {"patients": "目标患者数", "days": "疗程天数", "daily": "单日费用",
            "price": "单价", "cover": "覆盖率", "rate": "渗透率"}
    for role in PARAM_ORDER:
        if role not in params or params[role]["num"] is None:
            label = need[role]
            if role == "price":
                add("✘", "单价为空", "单价是「当前份额 = 月销量 × 单价」的乘数，空着就一分钱算不出来；填终端零售单价")
            else:
                add("✘", f"{label}没填或认不出",
                    f"在参数表里补一行「{label}」和它的值；数字要能认（120000、12万、8% 都行）")
    if "rate" in params and params["rate"]["num"] is not None:
        r = params["rate"]["num"]
        if r < 0:
            add("✘", f"渗透率为负：{float(r) * 100:.1f}%", "渗透率填 0%~100%；负数是填错了符号")
        elif r > 1:
            add("✘", f"渗透率超 100%：{float(r) * 100:.1f}%",
                "渗透率 = 用这个产品的患者占比，填 8% 或 0.08；超 100% 说明写成了别的数")
    if "cover" in params and params["cover"]["num"] is not None:
        c = params["cover"]["num"]
        if c < 0:
            add("✘", f"覆盖率为负：{float(c) * 100:.1f}%", "覆盖率填 0%~100%")
        elif c > 1:
            add("✘", f"覆盖率超 100%：{float(c) * 100:.1f}%", "覆盖率填 0%~100%，比如 65%")
    for role, label in (("days", "疗程天数"), ("daily", "单日费用")):
        if role in params and params[role]["num"] is not None and params[role]["num"] <= 0:
            add("✘", f"{label}是 {params[role]['num']}，要大于 0", f"{label}按产品说明书填正数")
    if "price" in params and params["price"]["num"] is not None and params["price"]["num"] <= 0:
        add("✘", f"单价是 {params['price']['num']}，要大于 0", "填终端零售单价（元）")
    if "patients" in params and params["patients"]["num"] is not None and params["patients"]["num"] <= 0:
        add("✘", f"目标患者数是 {params['patients']['num']}，要大于 0", "填适应症对应的目标患者总数（人/年）")
    return probs


def check_terms(terms):
    probs = []
    seen = {}
    for t in terms:
        r, who = t["row"], t["name"] or "（没写终端名称）"

        def add(lv, what, fix):
            probs.append({"lv": lv, "row": r, "who": who, "what": what, "fix": fix})

        if not t["name"]:
            add("✘", "缺终端名称", "补上医院或药店的名字；汇总和重复检查都靠它")
        if t["type"] is None:
            add("✘", f"类型不认识：{t['type_raw'] or '（空）'}",
                "只能填 " + " / ".join(TERM_TYPES) + "；别名也认（三级甲等=三甲、社区卫生服务中心=社区、连锁=连锁药店）")
        if t["qty"] is None:
            add("✘", f"床位或门诊量没填或认不出：{t['qty_raw'] or '（空）'}",
                "填一个代表规模的数：医院填床位数或月门诊量，药店填门店数；只填数字")
        elif t["qty"] < 0:
            add("✘", f"终端数为负：{t['qty']}",
                "床位/门诊量/门店数不能为负；填错了符号就改回来")
        if not t["cover_raw"]:
            add("⚠", "覆盖状态没填", "填 已覆盖 / 未覆盖；空着按未覆盖算，潜力差额会算成全部待开发")
        elif t["cover"] is None:
            add("✘", f"覆盖状态不认识：{t['cover_raw']}", "只能填 已覆盖 / 未覆盖（也认 覆盖、未开发、空白、待开发）")
        if t["sales"] is None and t["sales_raw"]:
            add("✘", f"当前月销量认不出：{t['sales_raw']}", "填数字，没有销量写 0")
        if t["sales"] is not None and t["sales"] < 0:
            add("✘", f"当前月销量为负：{t['sales']}", "销量不能为负")
        key = norm(t["name"])
        if key and key in seen:
            add("⚠", f"重复终端：和第 {seen[key]} 行同名",
                "同一终端只留一行，把它所有的销量并到一行里；重复会让理论市场重复分摊")
        elif key:
            seen[key] = r
        if t["cover"] == "未覆盖" and t["sales"] is not None and t["sales"] > 0:
            add("⚠", f"覆盖状态是未覆盖，却有月销量 {t['sales']}",
                "要么把覆盖状态改成已覆盖，要么销量清 0；未覆盖的终端当前份额应该为 0")
    return probs


def analyze(terms, params, term_probs):
    bad_rows = {p["row"] for p in term_probs if p["lv"] == "✘"}
    rows = []
    for t in terms:
        e = dict(t)
        e["ok"] = t["row"] not in bad_rows
        e["notes"] = [p["what"] for p in term_probs if p["row"] == t["row"]]
        e["sales"] = t["sales"] if t["sales"] is not None else Decimal(0)
        rows.append(e)

    good = [r for r in rows if r["ok"]]
    total_q = sum((r["qty"] for r in good), Decimal(0))
    res = {
        "rows": rows, "good": good, "total_q": total_q,
        "skipped": len(rows) - len(good),
        "patients": params["patients"]["num"],
        "rate": params["rate"]["num"],
        "days": params["days"]["num"],
        "daily": params["daily"]["num"],
        "price": params["price"]["num"],
        "cover": params["cover"]["num"],
        "by_type": {}, "by_cover": {}, "problems": term_probs,
    }
    if total_q <= 0:
        res["empty"] = True
        return res
    res["empty"] = False

    for e in good:
        # 分摊比例用不取整的数算，合计才能和「目标患者数 × 渗透率 × 疗程 × 单日费用」对上；
        # 显示时再四舍五入到 4 位。
        e["share_raw"] = Decimal(e["qty"]) / Decimal(total_q)
        e["share"] = d4(e["share_raw"])
        p_raw = e["share_raw"] * res["patients"]
        e["patients_i"] = d2(p_raw)
        e["theory"] = d2(p_raw * res["rate"] * res["days"] * res["daily"])
        e["reach"] = d2(e["theory"] * res["cover"])
        e["current"] = d2(e["sales"] * res["price"] * Decimal(12))
        e["gap"] = d2(e["reach"] - e["current"])
        e["done"] = div(e["current"], e["reach"])

    def agg(key):
        out = {}
        for e in good:
            k = e[key] or "未填"
            a = out.setdefault(k, {"n": 0, "cover_yes": 0, "cover_no": 0, "qty": Decimal(0),
                                   "theory": Decimal(0), "reach": Decimal(0),
                                   "current": Decimal(0), "gap": Decimal(0)})
            a["n"] += 1
            if e["cover"] == "已覆盖":
                a["cover_yes"] += 1
            elif e["cover"] == "未覆盖":
                a["cover_no"] += 1
            for f in ("qty", "theory", "reach", "current", "gap"):
                a[f] += e[f]
        for a in out.values():
            a["done"] = div(a["current"], a["reach"])
        return out

    res["by_type"] = agg("type")
    res["by_cover"] = agg("cover")
    res["sum"] = {f: sum((e[f] for e in good), Decimal(0))
                  for f in ("qty", "theory", "reach", "current", "gap")}
    res["sum"]["n"] = len(good)
    res["sum"]["done"] = div(res["sum"]["current"], res["sum"]["reach"])
    res["sales_total"] = sum((e["sales"] for e in good), Decimal(0))
    return res


def sensitivity(res):
    """渗透率、单价各 ±20%，四象限。渗透率乘完超过 100% 的按 100% 算。"""
    base = res["sum"]["gap"]
    out = []
    for pf in (Decimal("0.8"), Decimal("1.2")):
        for qf in (Decimal("0.8"), Decimal("1.2")):
            rate2 = res["rate"] * pf
            capped = rate2 > 1
            if capped:
                rate2 = Decimal(1)
            price2 = res["price"] * qf
            th = sum((e["share_raw"] * res["patients"] * rate2 * res["days"] * res["daily"]
                      for e in res["good"]), Decimal(0))
            theory = d2(th)
            reach = d2(theory * res["cover"])
            cur = d2(res["sales_total"] * price2 * Decimal(12))
            gap = d2(reach - cur)
            out.append({
                "rate_f": pf, "price_f": qf, "capped": capped,
                "rate": d4(rate2), "price": d2(price2),
                "theory": theory, "reach": reach, "current": cur, "gap": gap,
                "delta": d2(gap - base),
                "delta_rate": div(gap - base, base),
            })
    return {"base": base, "rows": out}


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"[-—\d,.%]+", str(v)))))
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
        "Font": Font,
    }


def _head(ws, row, head, st):
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = st["Font"](bold=True)
        c.fill = st["head"]
        c.alignment = st["center"]
        c.border = st["box"]


def _widths(ws, widths):
    from openpyxl.utils import get_column_letter
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def _note_sheet(wb, title, notes):
    st = _styles()
    ws = wb.create_sheet(title)
    ws["A1"] = title
    ws["A1"].font = st["Font"](bold=True, size=12)
    for i, (k, v) in enumerate(notes, 3):
        ws.cell(i, 1, k).font = st["Font"](bold=True)
        ws.cell(i, 2, v)
        ws.cell(i, 1).border = st["box"]
        ws.cell(i, 2).border = st["box"]
        ws.cell(i, 2).alignment = st["wrap"]
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 82
    return ws


def build_detail(out, res, meta):
    from openpyxl import Workbook
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "终端明细"
    head = ["序号", "终端名称", "类型", "覆盖状态", "床位/门诊量", "规模占比", "理论患者数",
            "理论市场（年）", "可达市场（年）", "当前份额（年）", "潜力差额（年）", "达成率", "备注"]
    ws.append([f"终端潜力测算（终端 {len(res['good'])} 个"
               + (f"，{res['skipped']} 行有 ✘ 未计入" if res["skipped"] else "") + "）"])
    ws["A1"].font = st["Font"](bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _head(ws, 3, head, st)
    r0 = 4
    for i, e in enumerate(res["good"], 1):
        ws.append([i, e["name"], e["type"], e["cover"] or "未填", float(e["qty"]),
                   float(e["share"]), float(e["patients_i"]), float(e["theory"]),
                   float(e["reach"]), float(e["current"]), float(e["gap"]),
                   None if e["done"] is None else float(e["done"]),
                   "；".join(e["notes"])])
        r = r0 + i - 1
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = st["box"]
        for j in (6, 12):
            ws.cell(r, j).number_format = "0.0%"
        for j in (7, 8, 9, 10, 11):
            ws.cell(r, j).number_format = "#,##0.00"
        if e["gap"] < 0:
            ws.cell(r, 11).fill = st["red"]
        elif e["cover"] == "未覆盖":
            ws.cell(r, 4).fill = st["yellow"]
    tot = r0 + len(res["good"])
    ws.cell(tot, 1, "合计").font = st["Font"](bold=True)
    ws.cell(tot, 2, f"{res['sum']['n']} 个").font = st["Font"](bold=True)
    vals = {5: res["sum"]["qty"], 7: sum((e["patients_i"] for e in res["good"]), Decimal(0)),
            8: res["sum"]["theory"], 9: res["sum"]["reach"], 10: res["sum"]["current"],
            11: res["sum"]["gap"]}
    for j, v in vals.items():
        ws.cell(tot, j, float(v))
        ws.cell(tot, j).number_format = "#,##0.00"
    ws.cell(tot, 12, None if res["sum"]["done"] is None else float(res["sum"]["done"]))
    ws.cell(tot, 12).number_format = "0.0%"
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).font = st["Font"](bold=True)
        ws.cell(tot, j).fill = st["green"]
        ws.cell(tot, j).border = st["box"]
    _widths(ws, [6, 22, 10, 10, 12, 10, 12, 15, 15, 15, 15, 10, 30])
    ws.freeze_panes = "C4"

    ws2 = wb.create_sheet("问题清单")
    ws2.append(["级别", "行号", "对象", "问题", "怎么改"])
    _head(ws2, 1, ["级别", "行号", "对象", "问题", "怎么改"], st)
    for i, p in enumerate(res["problems"] + meta.get("param_probs", []), 2):
        ws2.append([p["lv"], p["row"] or "", p["who"], p["what"], p["fix"]])
        for j in range(1, 6):
            ws2.cell(i, j).border = st["box"]
        if p["lv"] == "✘":
            for j in range(1, 6):
                ws2.cell(i, j).fill = st["red"]
        elif p["lv"] == "⚠":
            for j in range(1, 6):
                ws2.cell(i, j).fill = st["yellow"]
    if not (res["problems"] or meta.get("param_probs")):
        ws2.cell(2, 1, "没发现问题。")
    _widths(ws2, [7, 8, 22, 48, 56])

    _note_sheet(wb, "口径说明", meta["notes"])
    wb.save(str(out))
    return len(res["good"])


def build_sens(out, res, sens, meta):
    from openpyxl import Workbook
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "敏感性"
    head = ["场景", "渗透率变化", "单价变化", "渗透率", "单价", "理论市场（年）",
            "可达市场（年）", "当前份额（年）", "潜力差额（年）", "较基准变化", "变化率", "说明"]
    ws.append(["渗透率 × 单价 敏感性（四象限）"])
    ws["A1"].font = st["Font"](bold=True, size=12)
    ws.append([f"基准：渗透率 {pct(res['rate'])}、单价 {money(res['price'])}、"
               f"潜力差额 {money(sens['base'])}"])
    ws.append(head)
    _head(ws, 3, head, st)
    ws.append(["基准", "—", "—", float(res["rate"]), float(res["price"]),
               float(res["sum"]["theory"]), float(res["sum"]["reach"]),
               float(res["sum"]["current"]), float(sens["base"]), 0, 0.0,
               "现在这套参数算出来的数"])
    for i, r in enumerate(sens["rows"], 5):
        name = ("渗透率" + ("—20%" if r["rate_f"] < 1 else "+20%")
                + "／单价" + ("—20%" if r["price_f"] < 1 else "+20%"))
        note = "渗透率乘完超 100%，按 100% 算" if r["capped"] else ""
        ws.append([name, float(r["rate_f"] - 1), float(r["price_f"] - 1),
                   float(r["rate"]), float(r["price"]), float(r["theory"]), float(r["reach"]),
                   float(r["current"]), float(r["gap"]), float(r["delta"]),
                   None if r["delta_rate"] is None else float(r["delta_rate"]), note])
    for i in range(4, 5 + len(sens["rows"])):
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = st["box"]
        for j in (2, 3, 11):
            ws.cell(i, j).number_format = "0.0%"
        for j in (6, 7, 8, 9, 10):
            ws.cell(i, j).number_format = "#,##0.00"
        if i > 4 and ws.cell(i, 10).value is not None and ws.cell(i, 10).value < 0:
            ws.cell(i, 9).fill = st["red"]
    _widths(ws, [24, 11, 10, 10, 10, 16, 16, 16, 16, 14, 10, 26])

    _note_sheet(wb, "口径说明", [
        ("怎么做", "渗透率和单价各按 ±20% 变，两两组合成四象限；渗透率乘完超过 100% 的按 100% 算"),
        ("理论市场", "目标患者数 × 渗透率 × 疗程天数 × 单日费用，年口径"),
        ("可达市场", "理论市场 × 覆盖率"),
        ("当前份额", "月销量合计 × 单价 × 12，年口径；单价变了当前份额跟着变"),
        ("潜力差额", "可达市场 − 当前份额；负数说明实际卖超了理论值，先怀疑参数"),
        ("怎么读", "看哪一行差额掉得最多：渗透率敏感说明市场靠渗透，单价敏感说明靠价格"),
    ])
    wb.save(str(out))
    return len(sens["rows"])


def build_summary(out, res, meta):
    from openpyxl import Workbook
    st = _styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "总览"
    ws.append(["项目", "数值", "说明"])
    _head(ws, 1, ["项目", "数值", "说明"], st)
    s = res["sum"]
    items = [
        ("终端数", s["n"], f"删掉 {res['skipped']} 行 ✘ 后参与测算的终端"),
        ("规模合计（床位/门诊量/门店）", float(s["qty"]), "所有终端的规模相加，按它分摊目标患者数"),
        ("理论市场（年）", float(s["theory"]), "全部终端加起来的上限"),
        ("可达市场（年）", float(s["reach"]), f"理论市场 × 覆盖率 {pct(res['cover'])}"),
        ("当前份额（年）", float(s["current"]), "月销量 × 单价 × 12"),
        ("潜力差额（年）", float(s["gap"]), "可达市场 − 当前份额，要做的事都在这"),
        ("整体达成率", None if s["done"] is None else float(s["done"]), "当前份额 ÷ 可达市场"),
        ("已覆盖终端", sum(1 for e in res["good"] if e["cover"] == "已覆盖"), "覆盖状态=已覆盖"),
        ("未覆盖终端", sum(1 for e in res["good"] if e["cover"] == "未覆盖"), "覆盖状态=未覆盖，当前份额按填的数算"),
    ]
    for i, (k, v, note) in enumerate(items, 2):
        ws.cell(i, 1, k).font = st["Font"](bold=True)
        ws.cell(i, 2, v)
        ws.cell(i, 3, note)
        for j in range(1, 4):
            ws.cell(i, j).border = st["box"]
        if isinstance(v, float) and k.startswith("整体"):
            ws.cell(i, 2).number_format = "0.0%"
        elif isinstance(v, float):
            ws.cell(i, 2).number_format = "#,##0.00"
    _widths(ws, [26, 18, 52])

    def sheet(title, data, keyname):
        w2 = wb.create_sheet(title)
        head = [keyname, "终端数", "已覆盖", "未覆盖", "规模合计", "理论市场（年）",
                "可达市场（年）", "当前份额（年）", "潜力差额（年）", "达成率"]
        w2.append(head)
        _head(w2, 1, head, st)
        order = [k for k in (TERM_TYPES if keyname == "终端类型" else ("已覆盖", "未覆盖")) if k in data]
        order += [k for k in data if k not in order]
        for i, k in enumerate(order, 2):
            a = data[k]
            w2.append([k, a["n"], a["cover_yes"], a["cover_no"], float(a["qty"]),
                       float(a["theory"]), float(a["reach"]), float(a["current"]),
                       float(a["gap"]), None if a["done"] is None else float(a["done"])])
            for j in range(1, len(head) + 1):
                w2.cell(i, j).border = st["box"]
            w2.cell(i, 10).number_format = "0.0%"
            for j in (5, 6, 7, 8, 9):
                w2.cell(i, j).number_format = "#,##0.00"
            if a["gap"] < 0:
                w2.cell(i, 9).fill = st["red"]
        _widths(w2, [14, 9, 9, 9, 14, 16, 16, 16, 16, 10])

    sheet("按类型", res["by_type"], "终端类型")
    sheet("按覆盖状态", res["by_cover"], "覆盖状态")
    _note_sheet(wb, "口径说明", meta["notes"])
    wb.save(str(out))
    return res["by_type"]


# ---------- 命令 ----------

def load_terminal(f, sheet=None):
    sheets = open_book(f, sheet)
    if sheet:
        name, rows = sheets[0]
    else:
        best = (-1, None)
        for nm, rows in sheets:
            _, _, sc = find_term_header(rows)
            if sc > best[0]:
                best = (sc, (nm, rows))
        if best[0] < 0:
            raise hk.UserError("没找到终端清单：表头里要有「终端名称」和「类型」两列")
        name, rows = best[1]
    hrow, cols, sc = find_term_header(rows)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到终端表头：需要「终端名称」「类型」，"
                           "表头放在前几行，别合并单元格")
    return name, rows, hrow, cols


def load_params(f, sheet=None):
    sheets = open_book(f, sheet)
    best = None
    for nm, rows in sheets:
        hrow, ki, vi = find_param_header(rows)
        if hrow is not None:
            best = (nm, rows, hrow, ki, vi)
            break
    if best is None:
        raise hk.UserError("没找到产品参数表：要有一列「参数名」和一列「值」，"
                           "比如 目标患者数 | 120000")
    return best


def looks_like_params(f):
    try:
        sheets = open_book(f)
    except hk.UserError:
        return False
    for _, rows in sheets:
        if find_param_header(rows)[0] is not None:
            return True
    return False


def cmd_potential(a):
    f1 = hk.need_file(a.terminals, ".xlsx", ".xlsm", ".csv")
    f2 = hk.need_file(a.params, ".xlsx", ".xlsm", ".csv")
    if not looks_like_params(f2) and looks_like_params(f1):
        f1, f2 = f2, f1
        print("（两个文件顺序反了，已按内容自动换过来）")
    tname, trows, throw, tcols = load_terminal(f1, a.sheet)
    pname, prows, phrow, pki, pvi = load_params(f2, a.params_sheet)

    terms = [t for t in parse_terms(trows, throw, tcols)]
    if not terms:
        raise hk.UserError(f"「{tname}」里只有表头，没有终端；先跑 sample 看看表该怎么填")
    params, unknown = parse_params(prows, phrow, pki, pvi)
    tprobs = check_terms(terms)
    pprobs = check_params(params)
    bad_params = [p for p in pprobs if p["lv"] == "✘"]
    if bad_params:
        raise hk.UserError("产品参数有问题，先改再算：" +
                           "；".join(p["what"] for p in bad_params))
    if "rate" in params and params["rate"]["num"] is not None and params["rate"]["num"] < 0:
        raise hk.UserError("渗透率不能为负")

    res = analyze(terms, params, tprobs)
    if res["empty"]:
        raise hk.UserError("终端的床位/门诊量加起来是 0，没法按规模分摊目标患者数；"
                           "确认「床位或门诊量」这一列填了数字")
    if not res["good"]:
        raise hk.UserError("没有一行终端能算：先把「问题清单」里的 ✘ 改掉")
    sens = sensitivity(res)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls1 = hk.new_path(out_dir / "终端潜力测算.xlsx")
    xls2 = hk.new_path(out_dir / "敏感性分析.xlsx")
    xls3 = hk.new_path(out_dir / "汇总表.xlsx")
    meta = {
        "note": (f"数据来源：{f1.name}（「{tname}」）+ {f2.name}（「{pname}」）；"
                 f"目标患者数 {money(res['patients'])}、渗透率 {pct(res['rate'])}、"
                 f"疗程 {res['days']} 天、单日费用 {money(res['daily'])}、"
                 f"单价 {money(res['price'])}、覆盖率 {pct(res['cover'])}。"),
        "param_probs": pprobs,
        "notes": [
            ("理论患者数", "目标患者数 × 该终端规模占全部终端规模的比例（没填规模的终端不参与）"),
            ("理论市场", "理论患者数 × 渗透率 × 疗程天数 × 单日费用，年口径"),
            ("尾差", "每行按没取整的患者数算，合计和「目标患者数 × 渗透率 × 疗程 × 单日费用」对得上；"
                     "拿行里的理论患者数反算，可能有几分钱尾差"),
            ("可达市场", "理论市场 × 覆盖率；覆盖率是产品的渠道可达能力，所有终端同一口径"),
            ("当前份额", "当前月销量 × 单价 × 12，年化；未覆盖的终端填了销量会标出来"),
            ("潜力差额", "可达市场 − 当前份额；负数说明销量超过了可达市场，先核对参数"),
            ("达成率", "当前份额 ÷ 可达市场"),
            ("规模口径", "医院填床位数或月门诊量、药店填门店数；同一张表尽量用同一种口径，混用会按数值大小分摊"),
            ("敏感性", "渗透率和单价各 ±20% 四象限；渗透率乘完超过 100% 的按 100% 算"),
            ("不改数", "脚本不改用户的数；✘ 的行不参与测算，在「问题清单」里逐条列出来"),
        ],
    }
    build_detail(xls1, res, meta)
    build_sens(xls2, res, sens, meta)
    build_summary(xls3, res, meta)

    print(f"读表：{f1.name}（工作表「{tname}」）+ {f2.name}（工作表「{pname}」）")
    print("认出终端列：" + "、".join(TERM_NAME[r] for r in TERM_ORDER if r in tcols))
    if unknown:
        print("参数表里没认的行：" + "、".join(unknown[:6]) + "（不影响测算，留着当说明）")
    print(f"参数：目标患者数 {money(res['patients'])}；渗透率 {pct(res['rate'])}；"
          f"疗程 {res['days']} 天；单日费用 {money(res['daily'])}；"
          f"单价 {money(res['price'])}；覆盖率 {pct(res['cover'])}")
    print(f"\n终端 {len(res['rows'])} 个，参与测算 {len(res['good'])} 个"
          + (f"，✘ 跳过 {res['skipped']} 个" if res["skipped"] else "")
          + f"；规模合计 {res['sum']['qty']:,.0f}")
    bad = [p for p in tprobs if p["lv"] == "✘"]
    warn = [p for p in tprobs if p["lv"] == "⚠"]
    if bad:
        print(f"✘ 必须改 {len(bad)} 条（这 {len(bad)} 行没进测算）：")
        for p in bad[:8]:
            print(f"   第 {p['row']} 行　{p['who']}　{p['what']}")
    if warn:
        print(f"⚠ 留意 {len(warn)} 条：")
        for p in warn[:6]:
            print(f"   第 {p['row']} 行　{p['who']}　{p['what']}")
    print()
    rows = [["理论市场（年）", money(res["sum"]["theory"])],
            ["可达市场（年）", money(res["sum"]["reach"])],
            ["当前份额（年）", money(res["sum"]["current"])],
            ["潜力差额（年）", money(res["sum"]["gap"])],
            ["整体达成率", pct(res["sum"]["done"])]]
    print_table(["项目", "金额"], rows)
    print("\n按终端类型：")
    trows_ = []
    for k in [t for t in TERM_TYPES if t in res["by_type"]] + [t for t in res["by_type"] if t not in TERM_TYPES]:
        a = res["by_type"][k]
        trows_.append([k, str(a["n"]), money(a["theory"]), money(a["reach"]),
                       money(a["current"]), money(a["gap"]), pct(a["done"])])
    print_table(["类型", "终端数", "理论市场", "可达市场", "当前份额", "潜力差额", "达成率"], trows_)
    print("\n按覆盖状态：")
    crows = []
    for k in [t for t in ("已覆盖", "未覆盖", "未填") if t in res["by_cover"]] + \
             [t for t in res["by_cover"] if t not in ("已覆盖", "未覆盖", "未填")]:
        a = res["by_cover"][k]
        crows.append([k, str(a["n"]), money(a["theory"]), money(a["reach"]),
                      money(a["current"]), money(a["gap"]), pct(a["done"])])
    print_table(["覆盖状态", "终端数", "理论市场", "可达市场", "当前份额", "潜力差额", "达成率"], crows)

    print("\n敏感性（渗透率 × 单价各 ±20%）：")
    srows = [["基准", "—", money(sens["base"]), "—"]]
    for r in sens["rows"]:
        srows.append([("渗透率—20%" if r["rate_f"] < 1 else "渗透率+20%") + "/" +
                      ("单价—20%" if r["price_f"] < 1 else "单价+20%"),
                      money(r["gap"]), money(r["delta"]), pct(r["delta_rate"])])
    print_table(["场景", "潜力差额（年）", "较基准变化", "变化率"], srows)

    print("\n已生成：")
    print(f"  {xls1}\n    终端明细 + 问题清单 + 口径说明")
    print(f"  {xls2}\n    敏感性（四象限）+ 口径说明")
    print(f"  {xls3}\n    总览 + 按类型 + 按覆盖状态")
    print("\n改过表之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    if not getattr(a, "file", None):
        return 0 if selftest() else 1
    try:
        f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
        if looks_like_params(f):
            name, rows, hrow, ki, vi = load_params(f, a.sheet)
            params, unknown = parse_params(rows, hrow, ki, vi)
            print(f"参数检查：{f.name}（工作表「{name}」）　认出 {len(params)} 个参数")
            if unknown:
                print("没认的行：" + "、".join(unknown[:6]))
            prints(check_params(params), "产品参数", f.name)
        else:
            name, rows, hrow, cols = load_terminal(f, a.sheet)
            terms = parse_terms(rows, hrow, cols)
            print(f"终端检查：{f.name}（工作表「{name}」）　终端 {len(terms)} 个")
            print("认出列：" + "、".join(TERM_NAME[r] for r in TERM_ORDER if r in cols))
            prints(check_terms(terms), "终端清单", f.name)
        if a.params:
            pf = hk.need_file(a.params, ".xlsx", ".xlsm", ".csv")
            pname, prows, phrow, pki, pvi = load_params(pf, None)
            params, _ = parse_params(prows, phrow, pki, pvi)
            print(f"\n参数检查：{pf.name}（工作表「{pname}」）")
            prints(check_params(params), "产品参数", pf.name)
    except hk.UserError as e:
        print(f"✘ 表读不了：{e}")
        return 2
    return 0


def prints(probs, title, src):
    bad = [p for p in probs if p["lv"] == "✘"]
    warn = [p for p in probs if p["lv"] == "⚠"]
    print()
    if not probs:
        print(f"{title}：没发现问题。")
        return
    for tag, items, head in (("✘", bad, "必须改"), ("⚠", warn, "留意")):
        if not items:
            continue
        print(f"{tag} {head}（{len(items)}）")
        for i, p in enumerate(items, 1):
            where = f"第 {p['row']} 行　" if p.get("row") else ""
            print(f"  {i}. {where}{p['who']}　{p['what']}")
            print(f"     怎么改：{p['fix']}")
    print(f"\n合计：{src} ✘ {len(bad)} 条，⚠ {len(warn)} 条。")
    if bad:
        print("先把 ✘ 改掉，再跑 potential。")
    else:
        print("✘ 没有；可以跑 potential 出测算表。")


# ---------- 自检 ----------

def _p(patients, rate, days, daily, price, cover):
    return {
        "patients": {"num": Decimal(str(patients)), "raw": str(patients)},
        "rate": {"num": parse_rate(rate), "raw": str(rate)},
        "days": {"num": parse_rate(days) if isinstance(days, str) and "%" in days else Decimal(str(days)), "raw": str(days)},
        "daily": {"num": Decimal(str(daily)), "raw": str(daily)},
        "price": {"num": None if price is None else Decimal(str(price)), "raw": "" if price is None else str(price)},
        "cover": {"num": parse_rate(cover), "raw": str(cover)},
    }


def _t(row, name, typ, qty, cover, sales):
    return {"row": row, "name": name, "type_raw": typ, "type": pick_from(TERM_TYPES, TYPE_ALIASES, typ),
            "qty_raw": str(qty), "qty": parse_num(qty),
            "cover_raw": cover, "cover": pick_cover(cover),
            "sales_raw": str(sales), "sales": parse_num(sales)}


def selftest():
    print("内置例子自检（医药终端市场潜力测算）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    print("\n例子 1：4 个终端，规模 500/300/100/100，渗透率 10%、疗程 10 天、单日费用 5 元")
    terms = [
        _t(4, "市第一医院", "三甲", 500, "已覆盖", 100),
        _t(5, "县人民医院", "二甲", 300, "已覆盖", 30),
        _t(6, "城东社区", "社区", 100, "未覆盖", 0),
        _t(7, "康健连锁", "连锁药店", 100, "已覆盖", 50),
    ]
    params = _p(240000, "10%", 10, 5, 50, "60%")
    probs = check_terms(terms) + check_params(params)
    ok(not [p for p in probs if p["lv"] == "✘"], f"这 4 个终端和参数没有 ✘（实际 {len(probs)} 条提示）")
    res = analyze(terms, params, check_terms(terms))
    ok(res["sum"]["theory"] == Decimal("1200000.00"),
       f"理论市场 = 24 万 × 10% × 10 × 5 = {res['sum']['theory']:,.2f}（应 1,200,000.00）")
    ok(res["sum"]["reach"] == Decimal("720000.00"),
       f"可达市场 = 理论 × 60% = {res['sum']['reach']:,.2f}（应 720,000.00）")
    ok(res["sum"]["current"] == Decimal("108000.00"),
       f"当前份额 = (100+30+0+50) × 50 × 12 = {res['sum']['current']:,.2f}（应 108,000.00）")
    ok(res["sum"]["gap"] == Decimal("612000.00"),
       f"潜力差额 = 720,000 − 108,000 = {res['sum']['gap']:,.2f}（应 612,000.00）")
    ok(res["rows"][0]["share"] == Decimal("0.5000") and res["rows"][0]["theory"] == Decimal("600000.00"),
       f"市第一医院占 500/1000 = 50%、理论 {res['rows'][0]['theory']:,.2f}（应 600,000.00）")

    print("\n例子 2：按类型、按覆盖状态汇总")
    ok(res["by_type"]["三甲"]["n"] == 1 and res["by_type"]["连锁药店"]["gap"] == Decimal("42000.00"),
       f"连锁药店潜力差额 = 72,000 − 30,000 = {res['by_type']['连锁药店']['gap']:,.2f}（应 42,000.00）")
    ok(res["by_cover"]["已覆盖"]["gap"] == Decimal("540000.00"),
       f"已覆盖 3 个终端合计差额 {res['by_cover']['已覆盖']['gap']:,.2f}（应 540,000.00）")
    ok(res["by_cover"]["未覆盖"]["gap"] == Decimal("72000.00"),
       f"未覆盖 1 个终端差额 {res['by_cover']['未覆盖']['gap']:,.2f}（应 72,000.00）")

    print("\n例子 3：渗透率、单价各 ±20% 四象限")
    sens = sensitivity(res)
    got = {(str(r["rate_f"]), str(r["price_f"])): r for r in sens["rows"]}
    r = got[("0.8", "0.8")]
    ok(r["gap"] == Decimal("489600.00"),
       f"渗透—20%/单价—20%：可达 576,000 − 当前 86,400 = {r['gap']:,.2f}（应 489,600.00）")
    r = got[("0.8", "1.2")]
    ok(r["gap"] == Decimal("446400.00"),
       f"渗透—20%/单价+20%：可达 576,000 − 当前 129,600 = {r['gap']:,.2f}（应 446,400.00）")
    r = got[("1.2", "1.2")]
    ok(r["gap"] == Decimal("734400.00"),
       f"渗透+20%/单价+20%：可达 864,000 − 当前 129,600 = {r['gap']:,.2f}（应 734,400.00）")
    ok(got[("1.2", "0.8")]["delta_rate"] == Decimal("0.2706"),
       f"双升的差额变化率 = 165,600 ÷ 612,000 = {got[('1.2', '0.8')]['delta_rate'] * 100:.2f}%（应 27.06%）")
    ok(sens["base"] == Decimal("612000.00"), f"基准差额 {sens['base']:,.2f}（应 612,000.00）")

    print("\n例子 4：渗透率超 100%、单价为空")
    p4 = _p(240000, "120%", 10, 5, 50, "60%")
    pr = check_params(p4)
    ok(any(p["lv"] == "✘" and "渗透率超 100%" in p["what"] for p in pr),
       "渗透率 120% → 报 ✘ 渗透率超 100%")
    p4b = _p(240000, "10%", 10, 5, None, "60%")
    prb = check_params(p4b)
    ok(any(p["lv"] == "✘" and "单价为空" in p["what"] for p in prb), "单价空着 → 报 ✘ 单价为空")
    p4c = _p(240000, "-5%", 10, 5, 50, "60%")
    ok(any(p["lv"] == "✘" and "渗透率为负" in p["what"] for p in check_params(p4c)),
       "渗透率 −5% → 报 ✘ 渗透率为负")

    print("\n例子 5：类型不在枚举、覆盖状态不在枚举")
    t5 = [_t(4, "某医院", "三级乙等", 300, "已覆盖", 10)]
    probs5 = check_terms(t5)
    ok(any(p["lv"] == "✘" and "类型不认识" in p["what"] for p in probs5),
       "「三级乙等」→ 报 ✘ 类型不认识")
    t5b = [_t(4, "某药店", "单体药店", 30, "部分覆盖", 10)]
    ok(any(p["lv"] == "✘" and "覆盖状态不认识" in p["what"] for p in check_terms(t5b)),
       "「部分覆盖」→ 报 ✘ 覆盖状态不认识")

    print("\n例子 6：终端数为负、重复终端名")
    t6 = [_t(4, "市一院", "三甲", -50, "已覆盖", 10),
          _t(5, "市一院", "三甲", 300, "已覆盖", 10)]
    probs6 = check_terms(t6)
    ok(any(p["lv"] == "✘" and "终端数为负" in p["what"] for p in probs6), "床位 −50 → 报 ✘ 终端数为负")
    ok(any(p["lv"] == "⚠" and "重复终端" in p["what"] and p["row"] == 5 for p in probs6),
       "同名第二条 → 报 ⚠ 重复终端，行号指到第 5 行")
    res6 = analyze(t6, params, probs6)
    ok(res6["skipped"] == 1, f"✘ 的那一行不进测算（跳过 {res6['skipped']} 行）")

    print("\n例子 7：渗透率乘完超 100% 时按 100% 算")
    res7 = analyze(terms, _p(240000, "95%", 10, 5, 50, "60%"), [])
    s7 = sensitivity(res7)
    ok(any(r["capped"] and r["rate"] == Decimal("1.0000") for r in s7["rows"]),
       "渗透率 95% × 1.2 = 114% → 按 100% 算，并在表里注明")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return False
    print("自检全部通过：分摊、理论/可达/当前/差额、按类型和覆盖状态汇总、四象限敏感性、"
          "渗透率超 100%、单价为空、类型和覆盖状态枚举、终端数为负、重复终端都对。")
    return True


# ---------- 示例 ----------

SAMPLE_PARAMS = [
    ("目标患者数", 1800000, "区域内适应症的目标患者总数（人/年）"),
    ("渗透率", "8%", "用这个产品的患者占比，写 8% 或 0.08"),
    ("疗程天数", 14, "一个疗程的用药天数"),
    ("单日费用", 6.5, "患者每天的药费（元）"),
    ("单价", 118, "终端零售单价（元/盒）"),
    ("覆盖率", "65%", "渠道能触达的终端占比"),
]

SAMPLE_TERMS = [
    # (终端名称, 类型, 床位/门诊量/门店数, 覆盖状态, 当前月销量, 备注)
    ("市第一人民医院", "三甲", 1800, "已覆盖", 420, ""),
    ("市第二人民医院", "三甲", 1200, "已覆盖", 180, ""),
    ("市中医医院", "三甲", 900, "已覆盖", 150, ""),
    ("省肿瘤医院", "三甲", 800, "未覆盖", 0, ""),
    ("县人民医院", "二甲", 600, "已覆盖", 90, ""),
    ("县中医院", "二甲", 450, "已覆盖", 60, ""),
    ("区妇幼保健院", "二甲", 300, "未覆盖", 0, ""),
    ("钢铁厂职工医院", "二甲", 220, "已覆盖", 25, ""),
    ("市第三人民医院", "二甲", 500, "已覆盖", 70, ""),
    ("城北一级医院", "一级", 120, "已覆盖", 12, ""),
    ("城西一级医院", "一级", 100, "未覆盖", 0, ""),
    ("南湖一级医院", "一级", 80, "已覆盖", 8, ""),
    ("东城一级医院", "一级", 60, "未覆盖", 0, ""),
    ("城南社区卫生服务中心", "社区", 90, "已覆盖", 15, ""),
    ("城东社区卫生服务中心", "社区", 80, "未覆盖", 0, ""),
    ("高新区社区卫生服务中心", "社区", 70, "已覆盖", 9, ""),
    ("老城区社区卫生服务中心", "社区", 60, "未覆盖", 3, "故意留问题：未覆盖却有销量"),
    ("康健大药房（连锁）", "连锁药店", 260, "已覆盖", 520, ""),
    ("同仁堂连锁", "连锁药店", 180, "已覆盖", 260, ""),
    ("益丰连锁", "连锁药店", 140, "未覆盖", 0, ""),
    ("老百姓连锁", "连锁药店", 120, "已覆盖", 130, ""),
    ("仁和单体药店", "单体药店", 8, "已覆盖", 6, ""),
    ("济世单体药店", "单体药店", 6, "未覆盖", 0, ""),
    ("惠民单体药店", "单体药店", 5, "已覆盖", 4, ""),
    ("市第一人民医院", "三甲", 1800, "已覆盖", 420, "故意留问题：和第一行同名重复"),
    ("城西卫生院", "二级乙等", 70, "未覆盖", 0, "故意留问题：类型不认识"),
    ("康泰药房", "单体药店", 4, "部分覆盖", 2, "故意留问题：覆盖状态不认识"),
    ("新村社区卫生服务站", "社区", -200, "未覆盖", 0, "故意留问题：终端数为负"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out).expanduser() if a.out else Path.cwd()
    if out_dir.suffix.lower() == ".xlsx":
        out_dir = out_dir.parent
    term_x = hk.new_path(out_dir / "终端清单.xlsx")
    par_x = hk.new_path(out_dir / "产品参数.xlsx")

    head_fill = PatternFill("solid", fgColor="DCE6F1")

    wb = Workbook()
    ws = wb.active
    ws.title = "终端清单"
    ws["A1"] = "终端清单（示例，医院和药店都是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["终端名称", "类型", "床位或门诊量", "覆盖状态", "当前月销量"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE_TERMS, 4):
        for j, v in enumerate(r[:5], 1):
            ws.cell(i, j, v)
    for j, w in enumerate([26, 12, 14, 12, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        f"{len(SAMPLE_TERMS)} 行终端，覆盖三甲、二甲、一级、社区、连锁药店、单体药店六类。",
        "最后 4 行故意留了错：",
        "  · 「市第一人民医院」和第一行同名 → check 报 ⚠ 重复终端",
        "  · 城西卫生院类型写「二级乙等」→ ✘ 类型不认识（只认三甲/二甲/一级/社区/连锁药店/单体药店）",
        "  · 康泰药房覆盖状态写「部分覆盖」→ ✘ 覆盖状态不认识（只认已覆盖/未覆盖）",
        "  · 新村社区卫生服务站床位填 −200 → ✘ 终端数为负，这一行不进测算",
        "另外老城区社区「未覆盖」却有销量 3 → ⚠ 数据矛盾。",
        "接着跑：potential 终端清单.xlsx 产品参数.xlsx",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 92
    wb.save(str(term_x))

    wb2 = Workbook()
    w = wb2.active
    w.title = "产品参数"
    w["A1"] = "产品参数（示例）"
    w["A1"].font = Font(bold=True, size=12)
    for j, h in enumerate(["参数名", "值", "说明"], 1):
        c = w.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, (k, v, note) in enumerate(SAMPLE_PARAMS, 4):
        w.cell(i, 1, k)
        w.cell(i, 2, v)
        w.cell(i, 3, note)
    for j, wd in enumerate([16, 12, 46], 1):
        w.column_dimensions[get_column_letter(j)].width = wd

    w2 = wb2.create_sheet("说明")
    w2["A1"] = "六行就够，参数名写成别名也认"
    w2["A1"].font = Font(bold=True, size=12)
    lines2 = [
        "必填六项：目标患者数、渗透率、疗程天数、单日费用、单价、覆盖率。",
        "渗透率、覆盖率写 8% 或 0.08 都行；写 8 也按 8% 算（大于 1 的数当百分数看）。",
        "目标患者数可以写 120000，也可以写 12万。",
        "想试反例：把渗透率改成 120%，check 会报 ✘ 渗透率超 100%；把单价那行的值清空，check 会报 ✘ 单价为空。",
    ]
    for i, t in enumerate(lines2, 3):
        w2.cell(i, 1, t)
    w2.column_dimensions["A"].width = 88
    wb2.save(str(par_x))

    print(f"已存：{term_x}（终端 {len(SAMPLE_TERMS)} 行 + 说明）")
    print(f"已存：{par_x}（产品参数 6 项 + 说明）")
    print("故意留的：重复终端 1、类型不认识 1、覆盖状态不认识 1、终端数为负 1、未覆盖却有销量 1。")
    print("\n接着跑：potential 终端清单.xlsx 产品参数.xlsx")
    print("　　　　check（内置例子自检）")
    print("　　　　check 终端清单.xlsx（查这份表的数据质量）")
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
    p = argparse.ArgumentParser(prog="yiyao.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("potential", help="测算终端潜力，出终端潜力测算、敏感性分析、汇总表三份 Excel")
    c.add_argument("terminals", help="终端清单（xlsx/csv）")
    c.add_argument("params", help="产品参数（xlsx/csv，要有「参数名」「值」两列）")
    c.add_argument("--sheet", help="终端清单在 Excel 的第几张表")
    c.add_argument("--params-sheet", help="产品参数在第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件：内置小例子自检；带文件：体检终端清单或产品参数")
    c.add_argument("file", nargs="?", help="终端清单或产品参数（给参数表时只查参数）")
    c.add_argument("--params", help="产品参数表在另一个文件里时一起查")
    c.add_argument("--sheet", help="在第几张表")

    c = s.add_parser("sample", help="造示例：终端清单（含 5 处问题）+ 产品参数")
    c.add_argument("--out", help="存到哪个目录")
    return hk.run(p, {"potential": cmd_potential, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
