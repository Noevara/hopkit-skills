"""门店坪效与人效分析：读门店表（门店编号、店名、城市、营业面积、营业天数、月租金、员工数、
销售额、客流、成交单数）和可选的目标表（坪效目标、人效目标、租售比上限），算坪效、人效、
租售比、客单价、转化率（不足 30 天的按营业天数折算到 30 天并说明），对比目标算差距，
按坪效、人效、租售比排名，按坪效分四档；查面积为 0、员工为 0、客流小于成交单数、销售额为负、
租金缺失、门店编号重复、营业天数超过 31。出 门店效率表、排名达标表、问题清单三份 Excel。
只算指标和对比，不做预测、不给开店建议。全部在本机算，不联网、不调模型。"""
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

DAY_BASE = Decimal("30")          # 折算基准：一个月按 30 天算
MAX_DAYS = 31                     # 一个月最多 31 天
DISCLAIM = ("门店效率表只按表里的数算：面积、客流、成交单数怎么统计（含不含仓库、含不含线上到店）"
            "要以门店实际口径为准，坪效、人效目标以总部或老板核定为准；这里只算指标和对比，"
            "不做预测、不给开店建议。")
CENT = Decimal("0.01")
TINY = Decimal("0.0001")

TIERS = ("高效", "良好", "偏低", "预警")
TIER_RANGE = {"高效": "前 25%", "良好": "25%–50%", "偏低": "50%–75%", "预警": "后 25%"}

# ---------- 表头 ----------

STORES_ALIASES = {
    "id": ("门店编号", "门店编码", "门店代码", "店铺编号", "店号", "编号", "门店id", "门店ID"),
    "name": ("店名", "门店名称", "店铺名称", "门店名", "门店", "店铺", "名称"),
    "city": ("城市", "所在城市", "城市名称", "地区", "区域", "大区"),
    "area": ("营业面积", "经营面积", "使用面积", "营业面积㎡", "面积㎡", "面积", "㎡"),
    "days": ("营业天数", "经营天数", "营业日", "开门天数", "天数", "计租天数"),
    "rent": ("月租金", "月度租金", "月租", "房租", "租金", "租金元"),
    "staff": ("员工数", "员工人数", "店员数", "人数", "在职人数", "编制人数", "店员"),
    "sales": ("销售额", "营业收入", "营业额", "销售金额", "月销售额", "销售", "销售元"),
    "traffic": ("客流", "客流量", "进店人数", "到店人数", "客流人次", "客流数", "进店客流"),
    "deals": ("成交单数", "成交笔数", "成交单量", "订单数", "单量", "支付单数", "成交数"),
    "note": ("备注", "说明", "注释"),
}
STORES_ORDER = ["id", "name", "city", "area", "days", "rent", "staff", "sales",
                "traffic", "deals", "note"]
STORES_NAME = {"id": "门店编号", "name": "店名", "city": "城市", "area": "营业面积",
               "days": "营业天数", "rent": "月租金", "staff": "员工数", "sales": "销售额",
               "traffic": "客流", "deals": "成交单数", "note": "备注"}

TARGET_ALIASES = {
    "store": ("门店", "门店编号", "店名", "门店名称", "店铺", "店号", "门店号"),
    "peff": ("坪效目标", "目标坪效", "坪效", "坪效目标值", "坪效元"),
    "seff": ("人效目标", "目标人效", "人效", "人效目标值", "人效元"),
    "rmax": ("租售比上限", "租售比控制线", "租金占比上限", "租售比", "租金销售比上限"),
    "note": ("备注", "说明"),
}
TARGET_ORDER = ["store", "peff", "seff", "rmax", "note"]
TARGET_NAME = {"store": "门店", "peff": "坪效目标", "seff": "人效目标",
               "rmax": "租售比上限", "note": "备注"}

METRICS = (("peff", "坪效", "元/㎡/月", True),
           ("seff", "人效", "元/人/月", True),
           ("rentr", "租售比", "%", False))


# ---------- 读表 ----------

def norm(h):
    s = str(h if h is not None else "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "").replace("％", "%")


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
            hit = [a.lower() for a in aliases[role] if a.lower() in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def score_store(cols):
    if "sales" not in cols:
        return -1
    if "area" not in cols and "staff" not in cols:
        return -1
    return (len(cols) + (2 if "id" in cols else 0) + (2 if "name" in cols else 0)
            + (2 if "days" in cols else 0))


def score_target(cols):
    if "store" not in cols:
        return -1
    if not any(k in cols for k in ("peff", "seff", "rmax")):
        return -1
    return len(cols) + 2


def find_header(rows, aliases, order, score_fn):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = score_fn(cols)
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


# ---------- 数值 ----------

def to_dec(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, Decimal):
        return v
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip()
    for ch in ("￥", "¥", "元", "RMB", "rmb", ",", "，", " ", " ", "　"):
        s = s.replace(ch, "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--"):
        return None
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    try:
        x = Decimal(s)
    except InvalidOperation:
        return None
    return -x if neg else x


def pct_to_num(v):
    """租售比上限：10、10%、0.1 都按 10% 理解"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float, Decimal)):
        d = Decimal(str(v))
        return d * 100 if Decimal("0") < d <= Decimal("1") else d
    s = str(v).strip().replace("％", "%").replace(" ", "")
    if s.endswith("%"):
        return to_dec(s[:-1])
    x = to_dec(s)
    if x is None:
        return None
    return x * 100 if Decimal("0") < x <= Decimal("1") else x


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(CENT, rounding=ROUND_HALF_UP)


def q4(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(TINY, rounding=ROUND_HALF_UP)


def money(x):
    return "—" if x is None else f"{x:,.2f}"


def pct(x):
    return "—" if x is None else f"{x:.2f}%"


def txt(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def cell(r, i):
    return r[i] if i is not None and i < len(r) else None


# ---------- 解析 ----------

def parse_stores(rows, hrow, cols):
    out = []
    for i, r in enumerate(rows[hrow + 1:], hrow + 2):
        if not any(txt(v) for v in r):
            continue
        out.append({
            "row": i,
            "id": txt(cell(r, cols.get("id"))),
            "name": txt(cell(r, cols.get("name"))),
            "city": txt(cell(r, cols.get("city"))),
            "area": to_dec(cell(r, cols.get("area"))),
            "days": to_dec(cell(r, cols.get("days"))),
            "rent": to_dec(cell(r, cols.get("rent"))),
            "staff": to_dec(cell(r, cols.get("staff"))),
            "sales": to_dec(cell(r, cols.get("sales"))),
            "traffic": to_dec(cell(r, cols.get("traffic"))),
            "deals": to_dec(cell(r, cols.get("deals"))),
            "note": txt(cell(r, cols.get("note"))),
            "target": {}, "has_target": False, "cmp": {}, "issues": [],
        })
    return out


SKIP_STORE = ("合计", "总计", "小计", "平均", "均值", "备注", "说明", "汇总")


def parse_targets(rows, hrow, cols):
    out = []
    for i, r in enumerate(rows[hrow + 1:], hrow + 2):
        store = txt(cell(r, cols.get("store")))
        if not store or store in SKIP_STORE or len(store) > 30 or "。" in store:
            continue
        out.append({
            "row": i,
            "store": store,
            "peff": to_dec(cell(r, cols.get("peff"))),
            "seff": to_dec(cell(r, cols.get("seff"))),
            "rmax": pct_to_num(cell(r, cols.get("rmax"))),
            "note": txt(cell(r, cols.get("note"))),
        })
    return out


# ---------- 计算 ----------

def compute_store(s):
    sales, days = s["sales"], s["days"]
    area, staff = s["area"], s["staff"]
    rent, traffic, deals = s["rent"], s["traffic"], s["deals"]
    ok_days = days is not None and days > 0
    s["coeff"] = q4(DAY_BASE / days) if ok_days else None
    s["sales30"] = (sales * DAY_BASE / days).quantize(CENT, rounding=ROUND_HALF_UP) \
        if (sales is not None and ok_days) else None
    s["peff"] = q(s["sales30"] / area) if (s["sales30"] is not None and area and area > 0) else None
    s["seff"] = q(s["sales30"] / staff) if (s["sales30"] is not None and staff and staff > 0) else None
    s["rentr"] = (q(rent / s["sales30"] * 100)
                  if (rent is not None and s["sales30"] and s["sales30"] > 0) else None)
    s["atv"] = q(sales / deals) if (sales is not None and deals and deals > 0) else None
    s["conv"] = (q(deals / traffic * 100)
                 if (deals is not None and traffic and traffic > 0) else None)
    s["rank_peff"] = s["rank_seff"] = s["rank_rentr"] = None
    s["tier"] = "—"


def match_targets(records, targets):
    probs = []
    by_id, by_name = {}, {}
    for s in records:
        if s["id"]:
            by_id.setdefault(norm(s["id"]), []).append(s)
        if s["name"]:
            by_name.setdefault(norm(s["name"]), []).append(s)
    hit = set()
    seen_t = {}
    for t in targets:
        key = norm(t["store"])
        if key in seen_t:
            probs.append({"lv": "⚠", "row": t["row"], "who": t["store"],
                          "what": f"目标表里「{t['store']}」写了 2 次以上（第 {seen_t[key]} 行也写过），只有后面这条生效",
                          "fix": "一家店只留一条目标，重复的删掉"})
        else:
            seen_t[key] = t["row"]
        hits = by_id.get(key) or by_name.get(key) or []
        if not hits:
            probs.append({"lv": "⚠", "row": t["row"], "who": t["store"],
                          "what": f"目标表里的「{t['store']}」在门店表里找不到",
                          "fix": "门店那一列写门店编号或店名，和门店表保持一致；对不上的目标不参与对比"})
            continue
        bad_t = [f"{lbl} {t[k]}" for k, lbl in (("peff", "坪效目标"), ("seff", "人效目标"),
                                                 ("rmax", "租售比上限"))
                 if t[k] is not None and t[k] <= 0]
        if bad_t:
            probs.append({"lv": "⚠", "row": t["row"], "who": t["store"],
                          "what": f"目标不是正数：{'、'.join(bad_t)}，这一项按没设目标处理",
                          "fix": "目标填正数；暂时没定的就留空，别写 0"})
            for k in ("peff", "seff", "rmax"):
                if t[k] is not None and t[k] <= 0:
                    t[k] = None
        for s in hits:
            s["target"] = {"peff": t["peff"], "seff": t["seff"], "rmax": t["rmax"]}
            s["has_target"] = True
            hit.add(id(s))
        if len(hits) > 1:
            probs.append({"lv": "⚠", "row": t["row"], "who": t["store"],
                          "what": f"目标「{t['store']}」同时套到了 {len(hits)} 家门店（编号重号）",
                          "fix": "先把门店编号改成唯一，再按编号对目标"})
    return probs


def validate(records):
    probs = []
    seen_id = {}
    for s in records:
        r, who = s["row"], (s["name"] or s["id"] or f"第 {s['row']} 行")
        area, days, staff = s["area"], s["days"], s["staff"]
        rent, sales = s["rent"], s["sales"]
        traffic, deals = s["traffic"], s["deals"]

        if not s["id"]:
            probs.append({"lv": "⚠", "row": r, "who": who, "what": "没写门店编号",
                          "fix": "补上门店编号；排名和目标对齐都靠它"})
        else:
            k = norm(s["id"])
            if k in seen_id:
                first = seen_id[k]
                probs.append({"lv": "✘", "row": r, "who": who,
                              "what": f"门店编号 {s['id']} 和第 {first['row']} 行的「{first['name'] or first['id']}」重复",
                              "fix": "改成唯一编号；重号时排名会互相挤、目标也会同时套到两家"})
            else:
                seen_id[k] = s

        if area is None:
            probs.append({"lv": "✘", "row": r, "who": who, "what": "没填营业面积",
                          "fix": "补上营业面积（㎡），坪效算不了"})
        elif area <= 0:
            probs.append({"lv": "✘", "row": r, "who": who,
                          "what": f"营业面积 {money(area)}㎡，是 0 或负数",
                          "fix": "坪效算不了；核实面积后补填，别用 0 占位"})

        if days is None:
            probs.append({"lv": "✘", "row": r, "who": who, "what": "没填营业天数",
                          "fix": "补上本月实际营业天数，坪效和人效要按它折算到 30 天"})
        elif days <= 0:
            probs.append({"lv": "✘", "row": r, "who": who,
                          "what": f"营业天数 {days}，是 0 或负数",
                          "fix": "坪效和人效折算不了；核对该店本月开了几天门"})
        elif days > MAX_DAYS:
            probs.append({"lv": "✘", "row": r, "who": who,
                          "what": f"营业天数 {int(days)} 天，超过 {MAX_DAYS} 天",
                          "fix": "一个月最多 31 天；多半是把累计天数或跨月天数填进来了"})
        elif days < DAY_BASE:
            probs.append({"lv": "·", "row": r, "who": who,
                          "what": f"营业 {int(days)} 天，不满 30 天：坪效、人效、租售比已按 30 天折算（系数 {q4(DAY_BASE / days)}）",
                          "fix": "新店开业当月正常；横向比排名看的是折算后的数"})

        if staff is None:
            probs.append({"lv": "✘", "row": r, "who": who, "what": "没填员工数",
                          "fix": "补上本月在岗人数，人效算不了"})
        elif staff <= 0:
            probs.append({"lv": "✘", "row": r, "who": who,
                          "what": f"员工数 {staff}，是 0 或负数",
                          "fix": "人效算不了；按月末在岗人数填，别按编制填空岗"})

        if sales is None:
            probs.append({"lv": "✘", "row": r, "who": who, "what": "没填销售额",
                          "fix": "补上本月销售额（元），所有指标都要它"})
        elif sales < 0:
            probs.append({"lv": "✘", "row": r, "who": who,
                          "what": f"销售额 {money(sales)} 元，是负数",
                          "fix": "核实是不是退货冲销抵成了负数，或者符号写反了"})
        elif sales == 0:
            probs.append({"lv": "⚠", "row": r, "who": who, "what": "销售额是 0",
                          "fix": "确认是停业还是漏填；停业的店这次可以不放进对比"})

        if rent is None:
            probs.append({"lv": "⚠", "row": r, "who": who, "what": "没填月租金",
                          "fix": "租售比算不了；补上租金，免租的写 0 并在备注里注明"})
        elif rent < 0:
            probs.append({"lv": "✘", "row": r, "who": who,
                          "what": f"月租金 {money(rent)} 元，是负数",
                          "fix": "租金写正数；退租、减免写在备注里"})

        if traffic is None:
            probs.append({"lv": "⚠", "row": r, "who": who, "what": "没填客流",
                          "fix": "转化率算不了；补上进店客流（人次）"})
        elif traffic == 0:
            probs.append({"lv": "⚠", "row": r, "who": who, "what": "客流是 0",
                          "fix": "确认是停业还是客流统计坏了；转化率算不了"})

        if deals is None:
            probs.append({"lv": "⚠", "row": r, "who": who, "what": "没填成交单数",
                          "fix": "客单价和转化率算不了；补上 POS 成交笔数"})
        elif deals == 0:
            probs.append({"lv": "⚠", "row": r, "who": who, "what": "成交单数是 0",
                          "fix": "确认是没开单还是漏统计；客单价算不了"})

        if traffic is not None and deals is not None and traffic > 0 and deals > traffic:
            probs.append({"lv": "✘", "row": r, "who": who,
                          "what": f"客流 {int(traffic)} 人次，成交 {int(deals)} 单，成交比客流还多（转化率 {pct(deals / traffic * 100)}）",
                          "fix": "客流或单量必有一个填错口径（比如客流只记了进店、没记过路）；先核 POS 和客流计数器"})

        if not s["name"]:
            probs.append({"lv": "·", "row": r, "who": s["id"] or f"第 {r} 行",
                          "what": "没写店名", "fix": "补上店名，报表和汇报里看得懂"})

    for p in probs:
        for s in records:
            if s["row"] == p["row"]:
                s["issues"].append(p["lv"])
    order = {"✘": 0, "⚠": 1, "·": 2}
    probs.sort(key=lambda p: (order.get(p["lv"], 3), p["row"]))
    for s in records:
        if "✘" in s["issues"]:
            s["status"] = "✘ 待改"
        elif "⚠" in s["issues"]:
            s["status"] = "⚠ 待核实"
        elif s["issues"]:
            s["status"] = "· 注意"
        else:
            s["status"] = "✓ 正常"
    return probs


def avg(xs):
    xs = [x for x in xs if x is not None]
    return q(sum(xs, Decimal("0")) / len(xs)) if xs else None


def median(xs):
    xs = sorted(x for x in xs if x is not None)
    if not xs:
        return None
    n = len(xs)
    if n % 2:
        return q(xs[n // 2])
    return q((xs[n // 2 - 1] + xs[n // 2]) / 2)


def compute_stats(records):
    st = {}
    for key, _, _, _ in METRICS:
        vals = [s[key] for s in records if s[key] is not None]
        st[key] = {"avg": avg(vals), "med": median(vals), "n": len(vals)}
    st["sales"] = sum((s["sales"] for s in records if s["sales"] is not None), Decimal("0"))
    st["n"] = len(records)
    return st


def rank_stores(records):
    for key, _, _, desc in METRICS:
        vals = [s for s in records if s[key] is not None]
        vals.sort(key=(lambda s: (-s[key], s["id"], s["row"])) if desc
                  else (lambda s: (s[key], s["id"], s["row"])))
        for i, s in enumerate(vals, 1):
            s["rank_" + key] = i


def tier_of(rank, n):
    p = Decimal(rank) / Decimal(n)
    if p <= Decimal("0.25"):
        return "高效"
    if p <= Decimal("0.5"):
        return "良好"
    if p <= Decimal("0.75"):
        return "偏低"
    return "预警"


def assign_tiers(records):
    vals = [s for s in records if s["peff"] is not None]
    n = len(vals)
    if n < 4:
        for s in vals:
            s["tier"] = "样本不足"
        return n
    for s in vals:
        s["tier"] = tier_of(s["rank_peff"], n)
    return n


def compare_targets(records, stats):
    for s in records:
        t = s.get("target") or {}
        for key, label, unit, higher_better in METRICS:
            actual = s[key]
            mk = "rmax" if key == "rentr" else key
            target = t.get(mk)
            item = {"metric": label, "unit": unit, "actual": actual, "target": target,
                    "diff": None, "gap": None, "ok": None,
                    "avg": stats[key]["avg"], "med": stats[key]["med"],
                    "gap_avg": None, "gap_med": None, "verdict": ""}
            if actual is not None:
                if stats[key]["avg"] not in (None, Decimal("0")):
                    item["gap_avg"] = q((actual - stats[key]["avg"]) / stats[key]["avg"] * 100)
                if stats[key]["med"] not in (None, Decimal("0")):
                    item["gap_med"] = q((actual - stats[key]["med"]) / stats[key]["med"] * 100)
            if actual is None:
                item["verdict"] = "算不了（数据不全）"
            elif target is None:
                if item["gap_avg"] is None:
                    item["verdict"] = "无目标"
                elif item["gap_avg"] > 0:
                    item["verdict"] = f"无目标，比均值高 {item['gap_avg']:.2f}%"
                elif item["gap_avg"] < 0:
                    item["verdict"] = f"无目标，比均值低 {abs(item['gap_avg']):.2f}%"
                else:
                    item["verdict"] = "无目标，与均值持平"
            else:
                item["diff"] = q(actual - target)
                if target != 0:
                    item["gap"] = q((actual - target) / target * 100)
                item["ok"] = (actual >= target) if higher_better else (actual <= target)
                item["verdict"] = "达标" if item["ok"] else "未达标"
            s["cmp"][key] = item


def analyze(records, targets=None):
    for s in records:
        compute_store(s)
    probs = match_targets(records, targets or [])
    probs += validate(records)
    probs.sort(key=lambda p: ({"✘": 0, "⚠": 1, "·": 2}.get(p["lv"], 3), p["row"]))
    stats = compute_stats(records)
    rank_stores(records)
    tier_n = assign_tiers(records)
    compare_targets(records, stats)
    return {"stores": records, "stats": stats, "problems": probs, "tier_n": tier_n}


# ---------- 打印 ----------

def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + k * " "


def print_table(head, rows):
    widths = [max([dw(h)] + [dw(r[i]) for r in rows]) for i, h in enumerate(head)]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.%]+", str(v)))))
                       for i, v in enumerate(r)))


# ---------- 样式 ----------

def styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B0B0B0")
    return {
        "head": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "grey": PatternFill("solid", fgColor="F2F2F2"),
        "box": Border(left=thin, right=thin, top=thin, bottom=thin),
        "center": Alignment(horizontal="center", vertical="center"),
        "left": Alignment(vertical="top", wrap_text=True),
        "bold": Font(bold=True),
        "title": Font(bold=True, size=12),
    }


def put_head(ws, row, head, st):
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = st["bold"]
        c.fill = st["head"]
        c.alignment = st["center"]
        c.border = st["box"]
    for j in range(1, len(head) + 1):
        ws.cell(row, j).border = st["box"]


# ---------- 门店效率表 ----------

EFF_HEAD = ["序号", "门店编号", "店名", "城市", "营业面积(㎡)", "营业天数", "折算系数",
            "员工数", "销售额(元)", "折算销售额(元)", "月租金(元)", "客流", "成交单数",
            "坪效(元/㎡/月)", "人效(元/人/月)", "租售比(%)", "客单价(元)", "转化率(%)",
            "坪效档", "数据状态"]


def build_efficiency(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter

    st = styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "效率总表"
    ws["A1"] = f"门店效率表（{meta['n']} 家门店，销售额合计 {money(res['stats']['sales'])} 元）"
    ws["A1"].font = st["title"]
    ws["A2"] = meta["note"]
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(EFF_HEAD))
    ws["A2"].alignment = st["left"]
    put_head(ws, 3, EFF_HEAD, st)

    r0 = 4
    for i, s in enumerate(res["stores"], 1):
        ws.append([
            i, s["id"], s["name"], s["city"],
            float(s["area"]) if s["area"] is not None else None,
            float(s["days"]) if s["days"] is not None else None,
            float(s["coeff"]) if s["coeff"] is not None else None,
            float(s["staff"]) if s["staff"] is not None else None,
            float(s["sales"]) if s["sales"] is not None else None,
            float(s["sales30"]) if s["sales30"] is not None else None,
            float(s["rent"]) if s["rent"] is not None else None,
            float(s["traffic"]) if s["traffic"] is not None else None,
            float(s["deals"]) if s["deals"] is not None else None,
            float(s["peff"]) if s["peff"] is not None else None,
            float(s["seff"]) if s["seff"] is not None else None,
            float(s["rentr"]) if s["rentr"] is not None else None,
            float(s["atv"]) if s["atv"] is not None else None,
            float(s["conv"]) if s["conv"] is not None else None,
            s["tier"], s["status"],
        ])
        r = r0 + i - 1
        for j in range(1, len(EFF_HEAD) + 1):
            ws.cell(r, j).border = st["box"]
        for j in (5, 6, 8, 9, 10, 11, 12, 13):
            ws.cell(r, j).number_format = "#,##0.##"
        for j in (7,):
            ws.cell(r, j).number_format = "0.0000"
        for j in (14, 15, 17):
            ws.cell(r, j).number_format = "#,##0.00"
        for j in (16, 18):
            ws.cell(r, j).number_format = "0.00"
        if s["status"].startswith("✘"):
            for j in range(1, len(EFF_HEAD) + 1):
                ws.cell(r, j).fill = st["red"]
        elif s["tier"] == "预警":
            for j in range(1, len(EFF_HEAD) + 1):
                ws.cell(r, j).fill = st["yellow"]
        elif s["tier"] == "高效":
            for j in range(1, len(EFF_HEAD) + 1):
                ws.cell(r, j).fill = st["green"]

    # 合计 / 均值 / 中位数
    sst = res["stats"]
    lines = [
        ("合计", sst["sales"], sum((s["area"] for s in res["stores"] if s["area"] is not None), Decimal("0")),
         sum((s["staff"] for s in res["stores"] if s["staff"] is not None), Decimal("0")),
         sum((s["rent"] for s in res["stores"] if s["rent"] is not None), Decimal("0"))),
        ("均值", None, None, None, None),
        ("中位数", None, None, None, None),
    ]
    r = r0 + len(res["stores"])
    for label, sales_v, area_v, staff_v, rent_v in lines:
        ws.cell(r, 1, label).font = st["bold"]
        ws.cell(r, 3, f"{len(res['stores'])} 家" if label == "合计" else "").font = st["bold"]
        if label == "合计":
            ws.cell(r, 5, float(area_v)).number_format = "#,##0.##"
            ws.cell(r, 8, float(staff_v)).number_format = "#,##0.##"
            ws.cell(r, 9, float(sales_v)).number_format = "#,##0"
            ws.cell(r, 11, float(rent_v)).number_format = "#,##0"
            ws.cell(r, 12, float(sum((s["traffic"] for s in res["stores"] if s["traffic"] is not None), Decimal("0")))).number_format = "#,##0"
            ws.cell(r, 13, float(sum((s["deals"] for s in res["stores"] if s["deals"] is not None), Decimal("0")))).number_format = "#,##0"
        else:
            fn = lambda k: sst[k]["avg"] if label == "均值" else sst[k]["med"]
            for j, k, fmt in ((14, "peff", "#,##0.00"), (15, "seff", "#,##0.00"), (16, "rentr", "0.00")):
                v = fn(k)
                c = ws.cell(r, j, float(v) if v is not None else None)
                c.number_format = fmt
        for j in range(1, len(EFF_HEAD) + 1):
            ws.cell(r, j).border = st["box"]
            ws.cell(r, j).fill = st["grey"]
            ws.cell(r, j).font = st["bold"]
        r += 1

    for j, w in enumerate([5, 10, 10, 8, 11, 9, 9, 7, 13, 14, 11, 8, 9, 13, 13, 10, 10, 10, 8, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C4"

    # 分档汇总
    ws2 = wb.create_sheet("分档汇总")
    head2 = ["坪效档", "档位", "门店数", "门店", "坪效区间(元/㎡/月)", "平均坪效",
             "平均人效", "平均租售比(%)", "销售额合计(元)", "销售额占比(%)"]
    ws2["A1"] = "按坪效分四档（名次 ÷ 参与分档家数；少于 4 家不分档）"
    ws2["A1"].font = st["title"]
    put_head(ws2, 2, head2, st)
    total_sales = res["stats"]["sales"] or Decimal("0")
    r = 3
    groups = [(t, [s for s in res["stores"] if s["tier"] == t]) for t in TIERS + ("样本不足",)]
    groups.append(("未分档", [s for s in res["stores"] if s["peff"] is None]))
    for tier, group in groups:
        if not group:
            continue
        pv = [s["peff"] for s in group if s["peff"] is not None]
        gs = sum((s["sales"] for s in group if s["sales"] is not None), Decimal("0"))
        ws2.cell(r, 1, tier)
        ws2.cell(r, 2, TIER_RANGE.get(tier, "算不了坪效"))
        ws2.cell(r, 3, len(group))
        ws2.cell(r, 4, "、".join(s["name"] or s["id"] for s in group))
        ws2.cell(r, 5, f"{money(min(pv))} ~ {money(max(pv))}" if pv else "—")
        for j, v in ((6, avg(pv)), (7, avg([s["seff"] for s in group])),
                     (8, avg([s["rentr"] for s in group]))):
            c = ws2.cell(r, j, float(v) if v is not None else None)
            c.number_format = "#,##0.00" if j in (6, 7) else "0.00"
        ws2.cell(r, 9, float(gs)).number_format = "#,##0.00"
        c = ws2.cell(r, 10, float(q(gs / total_sales * 100)) if total_sales else None)
        c.number_format = "0.00"
        for j in range(1, len(head2) + 1):
            ws2.cell(r, j).border = st["box"]
        fill = {"高效": st["green"], "预警": st["yellow"]}.get(tier)
        if fill:
            for j in range(1, len(head2) + 1):
                ws2.cell(r, j).fill = fill
        r += 1
    note_r = r + 1
    ws2.cell(note_r, 1, "分档只看坪效；人效、租售比的强弱看「排名达标表」。坪效相同的门店按门店编号排先后，可能落在相邻两档。")
    ws2.merge_cells(start_row=note_r, start_column=1, end_row=note_r, end_column=len(head2))
    for j, w in enumerate([10, 11, 8, 32, 22, 11, 11, 12, 15, 13], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))


# ---------- 排名达标表 ----------

def build_ranking(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter

    st = styles()
    wb = Workbook()
    first = True
    for key, label, unit, desc in METRICS:
        ws = wb.active if first else wb.create_sheet()
        first = False
        ws.title = f"{label}排名"
        head = ["名次", "门店编号", "店名", "城市", f"{label}({unit})",
                "与均值差距", "与均值差距%", "与中位数差距", "与中位数差距%", "备注"]
        stat = res["stats"][key]
        ws["A1"] = (f"{label}排名（{'从高到低' if desc else '从低到高'}，全链 {meta['n']} 家，"
                    f"{stat['n']} 家参与排名）")
        ws["A1"].font = st["title"]
        ws["A2"] = meta["note"]
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(head))
        put_head(ws, 3, head, st)
        rows = sorted([s for s in res["stores"] if s[key] is not None],
                      key=lambda s: s["rank_" + key])
        r = 4
        for s in rows:
            v = s[key]
            da = (v - stat["avg"]) if stat["avg"] is not None else None
            dm = (v - stat["med"]) if stat["med"] is not None else None
            note = ""
            if key == "peff":
                note = s["tier"]
            elif key == "rentr" and s["target"].get("rmax") is not None:
                note = "在租售比上限内" if v <= s["target"]["rmax"] else "超过租售比上限"
            if s["status"].startswith("✘"):
                note = (note + "；" if note else "") + "数据待改"
            ws.append([s["rank_" + key], s["id"], s["name"], s["city"], float(v),
                       float(da) if da is not None else None,
                       float(q(da / stat["avg"] * 100)) if (da is not None and stat["avg"]) else None,
                       float(dm) if dm is not None else None,
                       float(q(dm / stat["med"] * 100)) if (dm is not None and stat["med"]) else None,
                       note])
            for j in range(1, len(head) + 1):
                ws.cell(r, j).border = st["box"]
            ws.cell(r, 5).number_format = "#,##0.00"
            for j in (6, 8):
                ws.cell(r, j).number_format = "#,##0.00"
            for j in (7, 9):
                ws.cell(r, j).number_format = "0.00"
            if key == "peff" and s["tier"] == "预警":
                for j in range(1, len(head) + 1):
                    ws.cell(r, j).fill = st["yellow"]
            if key == "peff" and s["tier"] == "高效":
                for j in range(1, len(head) + 1):
                    ws.cell(r, j).fill = st["green"]
            r += 1
        skip = [s for s in res["stores"] if s[key] is None]
        if skip:
            ws.cell(r, 1, f"没参与排名：{'、'.join((s['name'] or s['id']) + '（' + ('缺面积' if key == 'peff' else '缺租金' if key == 'rentr' else '缺人数') + '）' for s in skip)}")
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(head))
            ws.cell(r, 1).font = st["bold"]
        ws.cell(r + 1, 1, f"均值 {money(stat['avg']) if key != 'rentr' else pct(stat['avg'])}　中位数 "
                          f"{money(stat['med']) if key != 'rentr' else pct(stat['med'])}（{stat['n']} 家参与）")
        ws.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=len(head))
        for j, w in enumerate([7, 10, 10, 8, 15, 13, 13, 13, 13, 26], 1):
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.freeze_panes = "A4"

    # 达标情况
    ws = wb.create_sheet("达标情况")
    head = ["门店编号", "店名", "指标", "实际", "目标", "与目标差距", "与目标差距%",
            "全链均值", "与均值差距%", "全链中位数", "与中位数差距%", "结论"]
    ws["A1"] = "达标情况（坪效、人效 ≥ 目标为达标；租售比 ≤ 上限为达标；没目标就对比全链均值和中位数）"
    ws["A1"].font = st["title"]
    put_head(ws, 2, head, st)
    r = 3
    for s in res["stores"]:
        for key, label, unit, _ in METRICS:
            it = s["cmp"][key]
            ws.append([s["id"], s["name"], label,
                       float(it["actual"]) if it["actual"] is not None else None,
                       float(it["target"]) if it["target"] is not None else None,
                       float(it["diff"]) if it["diff"] is not None else None,
                       float(it["gap"]) if it["gap"] is not None else None,
                       float(it["avg"]) if it["avg"] is not None else None,
                       float(it["gap_avg"]) if it["gap_avg"] is not None else None,
                       float(it["med"]) if it["med"] is not None else None,
                       float(it["gap_med"]) if it["gap_med"] is not None else None,
                       it["verdict"]])
            for j in range(1, len(head) + 1):
                ws.cell(r, j).border = st["box"]
            for j in (4, 5, 6, 8, 10):
                ws.cell(r, j).number_format = "#,##0.00"
            for j in (7, 9, 11):
                ws.cell(r, j).number_format = "0.00"
            if it["ok"] is True:
                for j in range(1, len(head) + 1):
                    ws.cell(r, j).fill = st["green"]
            elif it["ok"] is False:
                for j in range(1, len(head) + 1):
                    ws.cell(r, j).fill = st["red"]
            r += 1
    for j, w in enumerate([10, 10, 8, 13, 13, 13, 13, 13, 13, 14, 15, 34], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"

    wb.save(str(out))


# ---------- 问题清单 ----------

def build_issues(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter

    st = styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "问题清单"
    head = ["级别", "行号", "门店", "问题", "怎么改"]
    ws["A1"] = f"问题清单（共 {len(res['problems'])} 条：✘ 必须改、⚠ 留意、· 看一眼）"
    ws["A1"].font = st["title"]
    put_head(ws, 2, head, st)
    r = 3
    for p in res["problems"]:
        ws.append([p["lv"], p["row"] or "", p["who"], p["what"], p["fix"]])
        fill = {"✘": st["red"], "⚠": st["yellow"]}.get(p["lv"])
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = st["box"]
            ws.cell(r, j).alignment = st["left"]
            if fill:
                ws.cell(r, j).fill = fill
        r += 1
    if not res["problems"]:
        ws.cell(3, 1, "没发现问题。")
    for j, w in enumerate([6, 7, 18, 52, 52], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"

    ws2 = wb.create_sheet("口径说明")
    ws2["A1"] = "口径和算法（这份表怎么算出来的）"
    ws2["A1"].font = st["title"]
    put_head(ws2, 2, ["项目", "说明"], st)
    rows = [
        ("折算销售额", "折算销售额 = 销售额 × 30 ÷ 营业天数。营业天数正好 30 天时系数 1.00，和原数一样；"
                       "新店、半月开业的店先折算再比，不然会被低估。"),
        ("坪效", "坪效 = 折算销售额 ÷ 营业面积，单位 元/㎡/月。面积按营业面积，不含仓库和办公区。"),
        ("人效", "人效 = 折算销售额 ÷ 员工数，单位 元/人/月。人数按月末在岗人数，不按编制。"),
        ("租售比", "租售比 = 月租金 ÷ 折算销售额 × 100%。营业 30 天的门店就是 月租金 ÷ 销售额。"),
        ("客单价", "客单价 = 销售额 ÷ 成交单数。两个数都是同一个营业期的，不用折算。"),
        ("转化率", "转化率 = 成交单数 ÷ 客流 × 100%。同样是同期两个数相除，不用折算。"),
        ("分档", "按坪效名次 ÷ 参与分档家数：≤25% 高效、25%–50% 良好、50%–75% 偏低、>75% 预警。"
                 "坪效相同按门店编号排先后；参与分档少于 4 家时不硬分档。"),
        ("排名", "坪效、人效从高到低排，租售比从低到高排（租售比越低越省租金）；算不出的门店不参与该指标排名。"),
        ("达标", "坪效、人效：实际 ≥ 目标为达标；租售比：实际 ≤ 上限为达标。"
                 "差距% = (实际 − 目标) ÷ 目标 × 100%，正数表示超过目标。"),
        ("没有目标", "目标表里没有这家店，就对比全部门店的平均数和中位数，看它站在哪一边。"),
        ("只算不算", "只算指标、排名和差距，不做预测、不给开店或关店建议。"),
    ]
    for i, (k, v) in enumerate(rows, 3):
        ws2.cell(i, 1, k).font = st["bold"]
        ws2.cell(i, 2, v).alignment = st["left"]
        ws2.cell(i, 1).border = st["box"]
        ws2.cell(i, 2).border = st["box"]
    ws2.column_dimensions["A"].width = 16
    ws2.column_dimensions["B"].width = 96

    wb.save(str(out))


# ---------- 命令 ----------

def load_stores(f, sheet=None):
    sheets = open_book(f, sheet)
    best = None
    for name, rows in sheets:
        hrow, cols, sc = find_header(rows, STORES_ALIASES, STORES_ORDER, score_store)
        if best is None or sc > best[3]:
            best = (name, rows, hrow, sc, cols)
    name, rows, hrow, sc, cols = best
    if sc < 0:
        raise hk.UserError(f"「{f.name}」里没认出门店表：至少要有「销售额」和「营业面积」或「员工数」列；"
                           "先跑 sample 看看表该怎么填")
    recs = parse_stores(rows, hrow, cols)
    if not recs:
        raise hk.UserError(f"「{name}」里只有表头，没有门店数据；先跑 sample 看看表该怎么填")
    return recs, cols, name


def load_targets(f, sheet=None):
    sheets = open_book(f, sheet)
    best = None
    for name, rows in sheets:
        hrow, cols, sc = find_header(rows, TARGET_ALIASES, TARGET_ORDER, score_target)
        if best is None or sc > best[3]:
            best = (name, rows, hrow, sc, cols)
    name, rows, hrow, sc, cols = best
    if sc < 0:
        raise hk.UserError(f"「{f.name}」里没认出目标表：至少要有「门店」和「坪效目标」「人效目标」"
                           "「租售比上限」其中一列")
    return parse_targets(rows, hrow, cols), name


def cmd_analyze(a):
    sf = hk.need_file(a.file or "stores.xlsx", ".xlsx", ".xlsm", ".csv")
    recs, cols, sheet = load_stores(sf, a.sheet)

    targets, tsrc, tsheet = [], None, None
    if a.targets:
        tf = hk.need_file(a.targets, ".xlsx", ".xlsm", ".csv")
        targets, tsheet = load_targets(tf, a.target_sheet)
        tsrc = tf.name
    elif a.file is None and Path("targets.xlsx").is_file():
        # 只有连门店文件都没指定（默认 stores.xlsx）时才顺手读同目录的 targets.xlsx；
        # 明确给了门店文件就不自作主张配目标
        targets, tsheet = load_targets(Path("targets.xlsx"), a.target_sheet)
        tsrc = "targets.xlsx"

    res = analyze(recs, targets)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    note = (f"数据来源：{sf.name}（工作表「{sheet}」）"
            + (f"、{tsrc}；" if tsrc else "；没给目标表，全部对比全链均值和中位数；")
            + "坪效、人效、租售比按营业天数折算到 30 天；"
            + "只算指标和对比，不做预测、不给开店建议。")
    meta = {"n": len(recs), "note": note, "src": sf.name, "sheet": sheet, "tsrc": tsrc}

    f1 = hk.new_path(out_dir / "门店效率表.xlsx")
    f2 = hk.new_path(out_dir / "排名达标表.xlsx")
    f3 = hk.new_path(out_dir / "问题清单.xlsx")
    build_efficiency(f1, res, meta)
    build_ranking(f2, res, meta)
    build_issues(f3, res, meta)

    st = res["stats"]
    print(f"读表：{sf.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(STORES_NAME[r] for r in STORES_ORDER if r in cols))
    if tsrc:
        with_t = [s for s in recs if s["has_target"]]
        without = [s for s in recs if not s["has_target"]]
        print(f"目标：{tsrc}，{len(targets)} 条，对上 {len(with_t)} 家门店"
              + (f"；{'、'.join(s['name'] or s['id'] for s in without)} 没有目标，按全链均值和中位数对比"
                 if without else ""))
    else:
        print("目标：没有目标表（用 --targets 指定；只有不写门店文件时才自动读当前目录的 targets.xlsx），"
              "全部对比全链均值和中位数")

    print("\n口径：坪效 = 折算销售额 ÷ 营业面积；折算销售额 = 销售额 × 30 ÷ 营业天数；")
    print("      人效 = 折算销售额 ÷ 员工数；租售比 = 月租金 ÷ 折算销售额；营业天数 30 天时不折算。")

    print(f"\n全链概况：{st['n']} 家门店，销售额合计 {money(st['sales'])} 元")
    for key, label, unit, _ in METRICS:
        s = st[key]
        if s["n"] == 0:
            print(f"  {label}　没有能算的门店（缺面积、缺人数或天数不对）")
            continue
        show = (lambda v: pct(v)) if key == "rentr" else (lambda v: money(v))
        tail = "" if key == "rentr" else f" {unit}"
        print(f"  {label}　均值 {show(s['avg'])}　中位数 {show(s['med'])}{tail}（{s['n']} 家参与）")

    ranked = sorted([s for s in recs if s["peff"] is not None], key=lambda s: s["rank_peff"])
    if ranked:
        print("\n坪效前三：" + "、".join(f"{s['name'] or s['id']} {money(s['peff'])}（{s['tier']}）"
                                         for s in ranked[:3]))
        if len(ranked) > 3:
            print("坪效后三：" + "、".join(f"{s['name'] or s['id']} {money(s['peff'])}（{s['tier']}）"
                                            for s in ranked[-3:]))

    if any(s["peff"] is not None for s in recs):
        print("\n分档：" + "、".join(f"{t} {sum(1 for s in recs if s['tier'] == t)} 家" for t in TIERS)
              + (f"；另有 {sum(1 for s in recs if s['tier'] == '样本不足')} 家样本不足（不足 4 家不分档）"
                 if any(s["tier"] == "样本不足" for s in recs) else ""))
    else:
        print("\n分档：没有能算坪效的门店（面积缺失或为 0），这次不分档。")

    print("\n达标（有目标的店）：")
    for key, label, _, _ in METRICS:
        items = [s["cmp"][key] for s in recs if s["has_target"]]
        can = [i for i in items if i["ok"] is not None]
        okn = sum(1 for i in can if i["ok"])
        no_t = sum(1 for i in items if i["target"] is None and i["actual"] is not None)
        na = sum(1 for i in items if i["actual"] is None)
        extra = "".join([f"，{no_t} 家这项没设目标" if no_t else "",
                         f"，{na} 家数据不全算不了" if na else ""])
        if not can:
            print(f"  {label}　没有能比的目标" + (f"（{extra[1:]}）" if extra else ""))
        else:
            print(f"  {label}　{okn}/{len(can)} 达标" + (f"（{extra[1:]}）" if extra else ""))

    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    for p in res["problems"][:8]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where}　{p['who']}　{p['what']}")
    if len(res["problems"]) > 8:
        print(f"  （还有 {len(res['problems']) - 8} 条，见「问题清单」）")
    if not res["problems"]:
        print("  没发现问题。")

    print("\n已生成：")
    print(f"  {f1}　效率总表（逐店指标和分档）+ 分档汇总")
    print(f"  {f2}　坪效排名、人效排名、租售比排名、达标情况")
    print(f"  {f3}　问题清单 + 口径说明")
    print("\n改过数据之后重新跑一次，同名文件不覆盖，会自动加 _2。")
    return 0


# ---------- 自检 ----------

def cmd_check(a):
    print("内置例子自检（门店坪效与人效）")

    def S(i, sid, name, area, days, rent, staff, sales, traffic, deals):
        return {"row": i, "id": sid, "name": name, "city": "—",
                "area": None if area is None else Decimal(str(area)),
                "days": None if days is None else Decimal(str(days)),
                "rent": None if rent is None else Decimal(str(rent)),
                "staff": None if staff is None else Decimal(str(staff)),
                "sales": None if sales is None else Decimal(str(sales)),
                "traffic": None if traffic is None else Decimal(str(traffic)),
                "deals": None if deals is None else Decimal(str(deals)),
                "note": "", "target": {}, "has_target": False, "cmp": {}, "issues": []}

    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    base = [S(2, "A01", "A店", 80, 30, 20000, 12, 240000, 4000, 1600)]
    r = analyze(base)
    s = r["stores"][0]
    print("\n例子 1：A 店 80㎡、营业 30 天、销售额 24 万、租金 2 万、12 人、客流 4000、成交 1600")
    ok(s["peff"] == Decimal("3000.00"), f"坪效 = 240000 ÷ 80 = {money(s['peff'])}（应 3,000.00）")
    ok(s["seff"] == Decimal("20000.00"), f"人效 = 240000 ÷ 12 = {money(s['seff'])}（应 20,000.00）")
    ok(s["rentr"] == Decimal("8.33"), f"租售比 = 20000 ÷ 240000 = {pct(s['rentr'])}（应 8.33%）")
    ok(s["atv"] == Decimal("150.00"), f"客单价 = 240000 ÷ 1600 = {money(s['atv'])}（应 150.00）")
    ok(s["conv"] == Decimal("40.00"), f"转化率 = 1600 ÷ 4000 = {pct(s['conv'])}（应 40.00%）")
    ok(s["coeff"] == Decimal("1.0000"), "营业 30 天，折算系数 1.0000，等于不折算")

    print("\n例子 2：H 店营业 26 天（销售额 10.4 万、面积 85㎡、租金 1.5 万、10 人），折算到 30 天")
    s2 = analyze([S(2, "A08", "H店", 85, 26, 15000, 10, 104000, 2600, 650)])["stores"][0]
    ok(s2["sales30"] == Decimal("120000.00"), f"折算销售额 = 104000 × 30 ÷ 26 = {money(s2['sales30'])}（应 120,000.00）")
    ok(s2["peff"] == Decimal("1411.76"), f"坪效 = 120000 ÷ 85 = {money(s2['peff'])}（应 1,411.76）")
    ok(s2["seff"] == Decimal("12000.00"), f"人效 = 120000 ÷ 10 = {money(s2['seff'])}（应 12,000.00）")
    ok(s2["rentr"] == Decimal("12.50"), f"租售比 = 15000 ÷ 120000 = {pct(s2['rentr'])}（应 12.50%）")
    ok(s2["atv"] == Decimal("160.00"), "客单价不受折算影响 = 104000 ÷ 650 = 160.00")

    print("\n例子 3：分档（4 家，坪效 3500 / 3000 / 2000 / 1000）")
    r3 = analyze([S(2, "A01", "A店", 80, 30, 20000, 12, 280000, 4000, 1600),
                  S(3, "A02", "B店", 80, 30, 20000, 12, 240000, 4000, 1600),
                  S(4, "A03", "C店", 80, 30, 20000, 12, 160000, 4000, 1600),
                  S(5, "A04", "D店", 80, 30, 20000, 12, 80000, 4000, 1600)])
    got = [(x["name"], x["rank_peff"], x["tier"]) for x in r3["stores"]]
    ok(got == [("A店", 1, "高效"), ("B店", 2, "良好"), ("C店", 3, "偏低"), ("D店", 4, "预警")],
       "4 家：名次 1–4 依次 高效、良好、偏低、预警（" + "、".join(f"{n}{rk}{t}" for n, rk, t in got) + "）")

    print("\n例子 4：排名（坪效从高到低、租售比从低到高）")
    r4 = analyze([S(2, "A01", "A店", 80, 30, 20000, 12, 240000, 4000, 1600),
                  S(3, "A02", "B店", 100, 30, 12000, 10, 240000, 4000, 1200),
                  S(4, "A03", "C店", 100, 30, 30000, 15, 200000, 3000, 900)])
    order_p = [x["name"] for x in r4["stores"] if x["rank_peff"]]
    order_p = [x["name"] for x in sorted(r4["stores"], key=lambda x: x["rank_peff"])]
    order_r = [x["name"] for x in sorted(r4["stores"], key=lambda x: x["rank_rentr"])]
    ok(order_p == ["A店", "B店", "C店"], f"坪效排名 A 3000 > B 2400 > C 2000：{'、'.join(order_p)}")
    ok(order_r == ["B店", "A店", "C店"],
       f"租售比 B 5.00% < A 8.33% < C 15.00%：{'、'.join(order_r)}（越低成本越低）")

    print("\n例子 5：达标与差距（坪效目标 2800，租售比上限 10%）")
    r5 = analyze([S(2, "A01", "A店", 80, 30, 20000, 12, 240000, 4000, 1600),
                  S(3, "A02", "B店", 120, 30, 36000, 15, 300000, 5000, 1500)],
                 [{"row": 2, "store": "A店", "peff": Decimal("2800"),
                   "seff": Decimal("18000"), "rmax": Decimal("10"), "note": ""},
                  {"row": 3, "store": "B店", "peff": Decimal("2600"),
                   "seff": Decimal("20000"), "rmax": Decimal("10"), "note": ""}])
    a5, b5 = r5["stores"]
    ok(a5["cmp"]["peff"]["ok"] is True and a5["cmp"]["peff"]["gap"] == Decimal("7.14"),
       f"A 店坪效 3000 对目标 2800：达标，高 {a5['cmp']['peff']['gap']}%（应 7.14%）")
    ok(a5["cmp"]["rentr"]["ok"] is True, "A 店租售比 8.33% ≤ 上限 10%：达标")
    ok(b5["cmp"]["peff"]["ok"] is False and b5["cmp"]["peff"]["gap"] == Decimal("-3.85"),
       f"B 店坪效 2500 对 2600：未达标，差 {b5['cmp']['peff']['gap']}%（应 -3.85%）")
    ok(b5["cmp"]["rentr"]["ok"] is False, "B 店租售比 12.00% > 上限 10%：未达标")

    print("\n例子 6：没有目标就对比全链均值和中位数")
    r6 = analyze([S(2, "A01", "A店", 80, 30, 20000, 12, 240000, 4000, 1600),
                  S(3, "A02", "B店", 80, 30, 20000, 12, 160000, 4000, 1600)])
    b6 = r6["stores"][1]
    ok(r6["stats"]["peff"]["avg"] == Decimal("2500.00"), f"坪效均值 = (3000 + 2000) ÷ 2 = {money(r6['stats']['peff']['avg'])}")
    ok(r6["stats"]["peff"]["med"] == Decimal("2500.00"), "坪效中位数 = 2500.00")
    ok("比均值低" in b6["cmp"]["peff"]["verdict"], f"没目标：{b6['cmp']['peff']['verdict']}")

    print("\n例子 7：数据校验")
    r7 = analyze([S(2, "A01", "A店", 0, 30, 20000, 12, 240000, 4000, 1600),
                  S(3, "A02", "B店", 80, 30, 20000, 0, 240000, 4000, 1600),
                  S(4, "A03", "C店", 80, 30, 20000, 12, 240000, 600, 720),
                  S(5, "A04", "D店", 80, 30, 20000, 12, -1000, 400, 100),
                  S(6, "A05", "E店", 80, 30, None, 12, 240000, 4000, 1600),
                  S(7, "A01", "F店", 80, 35, 20000, 12, 240000, 4000, 1600)])
    txt_all = " ".join(p["what"] for p in r7["problems"])
    ok(any(p["lv"] == "✘" and "营业面积" in p["what"] and "0" in p["what"] for p in r7["problems"]),
       "面积 0 → ✘")
    ok(any(p["lv"] == "✘" and "员工数" in p["what"] for p in r7["problems"]), "员工数 0 → ✘")
    ok(any(p["lv"] == "✘" and "成交比客流还多" in p["what"] for p in r7["problems"]), "客流 600 < 成交 720 → ✘")
    ok(any(p["lv"] == "✘" and "销售额" in p["what"] and "负数" in p["what"] for p in r7["problems"]), "销售额为负 → ✘")
    ok(any(p["lv"] == "⚠" and "月租金" in p["what"] for p in r7["problems"]), "租金缺失 → ⚠")
    ok(any(p["lv"] == "✘" and "重复" in p["what"] for p in r7["problems"]), "门店编号 A01 重复 → ✘")
    ok(any(p["lv"] == "✘" and "超过 31 天" in p["what"] for p in r7["problems"]), "营业天数 35 > 31 → ✘")
    ok(len(r7["problems"]) >= 7, f"一共报出 {len(r7['problems'])} 条问题")

    print("\n例子 8：合计和口径（销售额用 Decimal，不出现浮点尾巴）")
    r8 = analyze([S(2, "A01", "A店", 80, 30, 10000, 12, Decimal("0.10"), 4000, 0),
                  S(3, "A02", "B店", 80, 30, 10000, 12, Decimal("0.20"), 4000, 0)])
    ok(r8["stats"]["sales"] == Decimal("0.30"), f"销售额合计 0.10 + 0.20 = {r8['stats']['sales']}")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：坪效、人效、租售比、客单价、转化率、30 天折算、分档、排名、达标差距、均值中位数、7 类数据问题都对。")
    return 0


# ---------- 示例数据 ----------

SAMPLE = [
    # 编号, 店名, 城市, 面积, 天数, 月租金, 员工, 销售额, 客流, 成交, 备注
    ("A01", "A店", "上海", 80, 30, 20000, 12, 240000, 4000, 1600, "手算核对基准：坪效 3000、人效 20000、租售比 8.33%"),
    ("A02", "B店", "北京", 120, 30, 36000, 15, 300000, 5000, 1500, ""),
    ("A03", "C店", "广州", 95, 30, 19000, 10, 190000, 3800, 950, ""),
    ("A04", "D店", "深圳", 60, 30, 24000, 8, 210000, 3000, 1400, "小店高坪效"),
    ("A05", "E店", "杭州", 110, 30, 22000, 14, 165000, 4200, 1100, ""),
    ("A06", "F店", "成都", 75, 30, 12000, 9, 135000, 3600, 900, ""),
    ("A07", "G店", "武汉", 130, 30, None, 16, 130000, 3900, 650, "问题 1：月租金没填，租售比算不了"),
    ("A08", "H店", "西安", 85, 26, 15000, 10, 104000, 2600, 650, "营业 26 天，演示折算到 30 天（折算销售额 12 万）"),
    ("A09", "I店", "南京", 0, 30, 11000, 9, 128000, 3000, 780, "问题 2：营业面积 0，坪效算不了"),
    ("A10", "J店", "重庆", 70, 30, 10000, 8, 108000, 600, 720, "问题 3：客流 600 小于成交 720"),
    ("A03", "K店", "天津", 90, 30, 14000, 11, 150000, 3200, 800, "问题 4：门店编号和 C店 重复（都是 A03）"),
    ("A12", "L店", "苏州", 100, 35, 20000, 13, 175000, 4000, 1000, "问题 5：营业 35 天，超过 31 天"),
]

SAMPLE_TARGETS = [
    ("A店", 2800, 18000, "10%"),
    ("B店", 2600, 20000, "12%"),
    ("C店", 2200, 18000, "11%"),
    ("D店", 3200, 24000, "10%"),
    ("E店", 1600, 12000, "14%"),
    ("F店", 1800, 15000, "9%"),
    ("H店", 1500, 13000, "13%"),
    ("I店", 2200, 15000, "10%"),
    ("J店", 1600, 14000, "10%"),
    ("L店", 1600, 12000, "14%"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out).expanduser() if a.out else Path.cwd()
    if out_dir.suffix.lower() == ".xlsx":
        out_dir = out_dir.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    f1 = hk.new_path(out_dir / "stores.xlsx")
    f2 = hk.new_path(out_dir / "targets.xlsx")

    head_fill = PatternFill("solid", fgColor="DCE6F1")

    wb = Workbook()
    ws = wb.active
    ws.title = "门店"
    ws["A1"] = "门店销售数据（示例，数字是编的；一行一家店）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["门店编号", "店名", "城市", "营业面积（㎡）", "营业天数", "月租金", "员工数",
            "销售额", "客流", "成交单数", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, row in enumerate(SAMPLE, 4):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j in (4, 5, 7, 9, 10):
                c.number_format = "#,##0"
            if j in (6, 8):
                c.number_format = "#,##0"
    for j, w in enumerate([10, 8, 8, 13, 9, 10, 8, 11, 8, 10, 42], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("说明")
    tips = [
        "这张表直接跑 analyze 就能出三份报表。",
        "营业面积、营业天数、员工数、销售额、客流、成交单数六列必须有（缺了对应指标算不了）。",
        "月租金缺一家（G店）用来演示租售比缺失；面积 0（I店）、客流小于成交（J店）、",
        "门店编号重复（C店和 K店 都是 A03）、营业 35 天（L店）都是故意留的问题。",
        "H店 营业 26 天，演示按营业天数折算到 30 天：104000 × 30 ÷ 26 = 120000，坪效 120000 ÷ 85 = 1411.76。",
        "A店 30 天：坪效 = 240000 ÷ 80 = 3000 元/㎡/月，人效 = 240000 ÷ 12 = 20000 元/人/月，租售比 = 20000 ÷ 240000 = 8.33%。",
    ]
    for i, t in enumerate(tips, 1):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 110

    wb.save(str(f1))

    wb2 = Workbook()
    wt = wb2.active
    wt.title = "目标"
    wt["A1"] = "门店目标（可选；不给这张表就全部对比全链均值和中位数）"
    wt["A1"].font = Font(bold=True, size=12)
    thead = ["门店", "坪效目标（元/㎡/月）", "人效目标（元/人/月）", "租售比上限（%）", "备注"]
    for j, h in enumerate(thead, 1):
        c = wt.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, (store, pe, se, rr) in enumerate(SAMPLE_TARGETS, 4):
        wt.cell(i, 1, store)
        wt.cell(i, 2, pe).number_format = "#,##0"
        wt.cell(i, 3, se).number_format = "#,##0"
        wt.cell(i, 4, rr)
    wt.cell(2, 1, "G店、K店 故意没写目标，用来演示「没有目标就对比全链均值和中位数」。")
    wt.merge_cells(start_row=2, start_column=1, end_row=2, end_column=5)
    for j, w in enumerate([10, 20, 20, 16, 46], 1):
        wt.column_dimensions[get_column_letter(j)].width = w
    wb2.save(str(f2))

    print(f"已存：{f1}（12 家门店，含 5 处故意留的问题）")
    print(f"已存：{f2}（10 家门店的目标）")
    print("\n手算核对：A店 80㎡、30 天、销售额 24 万、租金 2 万、12 人 → 坪效 3000 元/㎡/月、"
          "人效 20000 元/人/月、租售比 8.33%。")
    print("H店 营业 26 天 → 折算销售额 104000 × 30 ÷ 26 = 120000，坪效 1411.76。")
    print("故意留的问题：面积为 0（I店）、客流小于成交（J店）、门店编号重复（C店/K店）、"
          "营业 35 天（L店）、租金缺失（G店）。")
    print("\n接着跑：analyze（默认读 stores.xlsx 和 targets.xlsx）　然后　check")
    return 0


# ---------- 环境 ----------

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
    print("只用 openpyxl 和标准库（decimal 做金额和比率），不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="store_efficiency.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("analyze", help="出 门店效率表、排名达标表、问题清单 三份 Excel")
    c.add_argument("file", nargs="?", help="门店数据文件（xlsx/csv），默认读当前目录的 stores.xlsx")
    c.add_argument("--targets", help="目标表文件；不给时，当前目录有 targets.xlsx 就自动读")
    c.add_argument("--sheet", help="门店数据在 Excel 的第几张表")
    c.add_argument("--target-sheet", help="目标在第几张表")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    s.add_parser("check", help="内置例子自检：坪效、折算、分档、排名、达标、数据校验算得对不对")

    c = s.add_parser("sample", help="造示例 stores.xlsx（12 家门店，含问题）和 targets.xlsx")
    c.add_argument("--out", help="存到哪个目录")
    return hk.run(p, {"analyze": cmd_analyze, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
