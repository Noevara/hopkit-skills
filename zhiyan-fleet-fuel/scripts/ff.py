"""车队油耗管理：读加油记录（车牌、日期、时间、里程表读数、加油升数、单价、金额、加油站、司机、是否加满）
和可选的车辆表（车牌、车型、油箱容量、额定百公里油耗、所属部门），按满油法或相邻区间法算百公里油耗，
出单车月度、按部门、按司机汇总，对比额定油耗，标里程倒退、超油箱、同日多次、金额不符、单价离谱等异常，
出油耗台账 Excel（带单车月度油耗趋势图）。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from collections import defaultdict
from datetime import date, datetime, time, timedelta
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("油耗按加油记录和里程表读数算：满油法比较准，没有加满标记时用相邻两次加油的区间法，只是近似；"
            "异常只是提示要去核对，不等于有人作弊，以加油小票、行车记录和 GPS 里程为准。")

AMT_TOL = 1.0      # 金额和 升数×单价 差超过 1 元算不符
PRICE_DEV = 0.15   # 单价偏离同月均价 15%

ALIASES = {
    "plate": ("车牌", "车牌号", "车牌号码", "车号", "车辆", "号牌"),
    "date": ("日期", "加油日期", "加油时间", "交易日期", "交易时间"),
    "time": ("时间", "加油时刻", "时刻"),
    "odo": ("里程表读数", "里程", "里程数", "表显里程", "仪表里程", "里程表", "公里数", "当前里程"),
    "litres": ("加油升数", "升数", "加油量", "油量", "数量", "加油数量", "升"),
    "price": ("单价", "油价", "价格", "每升单价"),
    "amount": ("金额", "加油金额", "实付金额", "消费金额", "应付金额", "总价"),
    "station": ("加油站", "油站", "站点", "加油站名称", "网点"),
    "driver": ("司机", "驾驶员", "加油人", "经办人", "驾驶人"),
    "full": ("是否加满", "加满", "满箱", "是否满箱", "加满标记"),
    "note": ("备注", "说明"),
}
ROLE_ORDER = ["plate", "date", "time", "odo", "litres", "price", "amount", "station", "driver", "full", "note"]
ROLE_NAME = {"plate": "车牌", "date": "日期", "time": "时间", "odo": "里程", "litres": "升数", "price": "单价",
             "amount": "金额", "station": "加油站", "driver": "司机", "full": "是否加满", "note": "备注"}

VEH_ALIASES = {
    "plate": ("车牌", "车牌号", "车牌号码", "车号", "号牌"),
    "model": ("车型", "品牌型号", "型号", "车辆型号", "车辆类型"),
    "tank": ("油箱容量", "油箱", "油箱容积", "容量"),
    "rated": ("额定百公里油耗", "额定油耗", "百公里油耗", "标准油耗", "定额油耗", "工信部油耗", "油耗定额"),
    "dept": ("所属部门", "部门", "使用部门", "归属部门", "车队", "使用单位"),
}
VEH_ORDER = ["plate", "model", "tank", "rated", "dept"]

PROV = "京津沪渝冀豫云辽黑湘皖鲁新苏浙赣鄂桂甘晋蒙陕吉闽贵粤青藏川宁琼"
PLATE_RE = re.compile(rf"^[{PROV}][A-HJ-NP-Z](?:[A-HJ-NP-Z0-9]{{5}}|[DF][A-HJ-NP-Z0-9]{{5}}|[0-9]{{5}}[DF]|[A-HJ-NP-Z0-9]{{4}}[挂学警港澳])$")

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
TIME_RE = re.compile(r"(\d{1,2})[:：时](\d{1,2})")
EXCEL_EPOCH = date(1899, 12, 30)


# ---------- 表头 ----------

def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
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


def score_fuel(c):
    return len(c) + (4 if "plate" in c else 0) + (3 if "litres" in c else 0) + (3 if "odo" in c else 0) \
        + (2 if "date" in c else 0)


def score_veh(c):
    if "plate" not in c or not ({"tank", "rated", "dept", "model"} & set(c)):
        return 0
    return len(c) + (2 if "tank" in c else 0) + (2 if "rated" in c else 0) - (6 if "litres" in c or "odo" in c else 0)


def find_header(rows, aliases, order, score):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = score(cols)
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
                out.append((name, rows[:50000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


# ---------- 值 ----------

def parse_date(v):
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
    m = DATE_RE.search(str(v).strip())
    if not m:
        return None
    try:
        if m.group("y4"):
            return date(int(m.group("y4")), int(m.group("m4")), int(m.group("d4")))
        return date(int(m.group("y8")), int(m.group("m8")), int(m.group("d8")))
    except ValueError:
        return None


def parse_time(v):
    if v is None or v == "":
        return None
    if isinstance(v, datetime):
        return v.time() if (v.hour or v.minute) else None
    if isinstance(v, time):
        return v
    if isinstance(v, float) and 0 <= v < 1:
        mins = round(v * 24 * 60)
        return time(mins // 60 % 24, mins % 60)
    m = TIME_RE.search(str(v))
    if m and int(m.group(1)) < 24 and int(m.group(2)) < 60:
        return time(int(m.group(1)), int(m.group(2)))
    return None


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "")
    s = re.sub(r"(元|升|l|L|km|KM|公里|千米|元/升|元/L)$", "", s.replace(" ", "").replace("　", ""))
    s = s.replace("元/", "")
    if not s or s in ("-", "—", "/", "无", "N/A", "--"):
        return None
    m = re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s)
    return float(s) if m else None


def parse_full(v):
    if v is None:
        return None
    if isinstance(v, bool):
        return v
    s = str(v).strip().lower()
    if not s:
        return None
    if s in ("是", "y", "yes", "满", "加满", "√", "✓", "1", "true", "满箱", "已加满", "full", "1.0"):
        return True
    if s in ("否", "n", "no", "未满", "没加满", "×", "x", "0", "false", "不满", "未加满", "0.0"):
        return False
    return None


def norm_plate(v):
    s = str(v or "").strip().upper()
    return re.sub(r"[\s·•.\-－—_]", "", s)


def fmt_d(d):
    return "" if d is None else d.isoformat()


def f1(x, nd=2):
    return "" if x is None else f"{x:,.{nd}f}"


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


def print_table(head, rows):
    widths = [max([dw(h)] + [dw(r[i]) for r in rows]) for i, h in enumerate(head)]
    print("  " + "  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  " + "  ".join("-" * w for w in widths))
    for r in rows:
        print("  " + "  ".join(pad(v, widths[i], right=(i > 1 and bool(re.match(r"^-?[\d,.]+≈?$", str(v)))))
                               for i, v in enumerate(r)))


# ---------- 读表 ----------

def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f, getattr(a, "sheet", None))
    best = None
    for name, rows in sheets:
        hrow, cols, sc = find_header(rows, ALIASES, ROLE_ORDER, score_fuel)
        if hrow is not None and "plate" in cols and (best is None or sc > best[0]):
            best = (sc, name, rows, hrow, cols)
    if best is None:
        raise hk.UserError("没认出加油记录：表头至少要有 车牌、日期、里程表读数、加油升数，表头放在前几行，别合并单元格")
    _, sheet, rows, hrow, cols = best
    for role in ("date", "odo", "litres"):
        if role not in cols:
            raise hk.UserError(f"没认出「{ROLE_NAME[role]}」列：表头写成 " +
                               {"date": "日期 / 加油日期", "odo": "里程表读数 / 里程", "litres": "加油升数 / 升数"}[role])

    # 车辆表
    veh, veh_src, vprob = {}, "", []
    vsheets = open_book(hk.need_file(a.vehicles, ".xlsx", ".xlsm", ".csv", ".xls")) if a.vehicles else \
        [(n, r) for n, r in sheets if n != sheet]
    vbest = None
    for name, rws in vsheets:
        hr, vc, sc = find_header(rws, VEH_ALIASES, VEH_ORDER, score_veh)
        if hr is not None and sc > 0 and (vbest is None or sc > vbest[0]):
            vbest = (sc, name, rws, hr, vc)
    if a.vehicles and vbest is None:
        raise hk.UserError("--vehicles 文件里没认出车辆表：表头要有 车牌，再加 油箱容量 / 额定油耗 / 部门 之一")
    if vbest:
        _, vname, rws, hr, vc = vbest
        veh_src = (Path(a.vehicles).name if a.vehicles else f.name) + f" · {vname}"
        for i in range(hr + 1, len(rws)):
            r = rws[i] or []

            def gv(role):
                j = vc.get(role)
                return r[j] if j is not None and j < len(r) else None

            p = norm_plate(gv("plate"))
            if not p:
                continue
            veh[p] = {"model": str(gv("model") or "").strip(), "tank": to_num(gv("tank")),
                      "rated": to_num(gv("rated")), "dept": str(gv("dept") or "").strip()}

    recs, prob = [], []
    seen = {}
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        rawp = str(g("plate") or "").strip()
        if rawp.startswith("合计") or rawp in ("小计", "总计"):
            continue
        rn = i + 1
        p = norm_plate(rawp)
        r = {"row": rn, "plate": p, "ok": True, "flags": []}
        if not p:
            prob.append(("✘", "", rn, "车牌没填", "每行都要写车牌"))
            r["ok"] = False
        elif not PLATE_RE.match(p):
            prob.append(("✘", p, rn, f"车牌格式认不出：「{rawp}」",
                         "普通车牌 7 位如 沪A12345，新能源 8 位如 粤BD12345 / 粤B12345F；字母 I、O 不用"))
            r["ok"] = False
        r["date"] = parse_date(g("date"))
        if r["date"] is None:
            prob.append(("✘", p, rn, f"日期认不出：「{g('date') if g('date') is not None else '空'}」",
                         "写成 2026-10-08 / 2026年10月8日，别只写月日，日期要真实存在"))
            r["ok"] = False
        r["time"] = parse_time(g("time")) or (parse_time(g("date")) if isinstance(g("date"), (datetime, str)) else None)
        r["odo"] = to_num(g("odo"))
        if r["odo"] is None:
            prob.append(("✘", p, rn, f"里程为空或认不出：「{g('odo') or '空'}」", "填加油时的里程表读数（km），百公里油耗全靠它"))
            r["ok"] = False
        r["litres"] = to_num(g("litres"))
        if r["litres"] is None or r["litres"] <= 0:
            prob.append(("✘", p, rn, f"升数 ≤ 0 或没填：「{g('litres') if g('litres') is not None else '空'}」",
                         "填这次加了多少升，要大于 0"))
            r["ok"] = False
        r["price"] = to_num(g("price"))
        r["amount"] = to_num(g("amount"))
        r["amount_raw"] = r["amount"]
        if r["ok"]:
            if r["amount"] is None and r["price"] is not None:
                r["amount"] = round(r["litres"] * r["price"], 2)
            if r["price"] is None and r["amount"] is not None:
                r["price"] = round(r["amount"] / r["litres"], 4)
            if r["amount"] is None:
                prob.append(("⚠", p, rn, "单价和金额都没填", "费用、每公里成本算不出来，补上其中一个"))
        r["station"] = str(g("station") or "").strip()
        r["driver"] = str(g("driver") or "").strip()
        r["full"] = parse_full(g("full"))
        r["note"] = str(g("note") or "").strip()
        if veh and p and p not in veh:
            prob.append(("⚠", p, rn, "车牌不在车辆表里", "车辆表补上这辆车（油箱容量、额定油耗、部门），或核对车牌写法"))
        key = (p, r["date"], r["time"], r["odo"], r["litres"])
        if r["date"] is not None and key in seen:
            prob.append(("✘", p, rn, f"和第 {seen[key]} 行重复（同车、同日期时间、同里程、同升数）",
                         "删掉重复的一行；台账里只算一次"))
            r["dup"] = True
            r["ok"] = False
        else:
            seen.setdefault(key, rn)
        recs.append(r)
    if not recs:
        raise hk.UserError("表头认出来了，但一条加油记录也没读到")
    return f, sheet, cols, recs, veh, veh_src, prob


# ---------- 计算 ----------

def analyze(recs, veh, over):
    """返回 intervals 和 anomalies；直接在 rec 上写 dist、l100、method、judge"""
    good = [r for r in recs if r["ok"]]
    by = defaultdict(list)
    for r in good:
        by[r["plate"]].append(r)
    intervals, anomalies = [], []

    def anom(r, kind, what):
        r["flags"].append(kind)
        anomalies.append({"plate": r["plate"], "date": r["date"], "row": r["row"], "driver": r["driver"],
                          "kind": kind, "what": what})

    # 同月均价（按升数加权）
    msum = defaultdict(lambda: [0.0, 0.0])
    for r in good:
        if r["price"] is not None:
            k = r["date"].strftime("%Y-%m")
            msum[k][0] += r["price"] * r["litres"]
            msum[k][1] += r["litres"]
    mavg = {k: v[0] / v[1] for k, v in msum.items() if v[1] > 0}

    for p, rs in by.items():
        rs.sort(key=lambda r: (r["date"], r["time"] or time(0, 0), r["odo"]))
        v = veh.get(p, {})
        rated, tank = v.get("rated"), v.get("tank")
        flag_mode = any(r["full"] is not None for r in rs)
        days = defaultdict(list)
        for r in rs:
            days[r["date"]].append(r)
        for d, xs in days.items():
            if len(xs) >= 2:
                for r in xs:
                    anom(r, "同日多次", f"{fmt_d(d)} 同一辆车加了 {len(xs)} 次")
        last_full = None
        pend_l = pend_a = 0.0
        pend_rows = []
        prev = None
        for r in rs:
            r["dist"] = r["l100"] = r["method"] = None
            r["judge"] = ""
            if tank and r["litres"] > tank + 0.5:
                anom(r, "超油箱容量", f"加了 {r['litres']:g} L，油箱只有 {tank:g} L")
            if r["amount_raw"] is not None and r["price"] is not None and r["amount_raw"] is not None:
                calc = r["litres"] * r["price"]
                if abs(calc - r["amount_raw"]) > AMT_TOL:
                    anom(r, "金额不符", f"金额 {r['amount_raw']:,.2f} ≠ 升数 {r['litres']:g} × 单价 {r['price']:g} = {calc:,.2f}")
            mk = r["date"].strftime("%Y-%m")
            if r["price"] is not None and mk in mavg and mavg[mk] > 0:
                dev = r["price"] / mavg[mk] - 1
                if abs(dev) > PRICE_DEV:
                    anom(r, "单价偏离", f"单价 {r['price']:g} 比 {mk} 均价 {mavg[mk]:.2f} {'高' if dev > 0 else '低'} {abs(dev):.0%}")
            broken = False
            if prev is not None:
                dist = r["odo"] - prev["odo"]
                r["dist"] = dist
                if dist < 0:
                    anom(r, "里程倒退", f"里程 {r['odo']:g} 比上次 {prev['odo']:g}（{fmt_d(prev['date'])}）少 {-dist:g} km")
                    broken = True
                elif dist == 0:
                    anom(r, "里程为 0", f"和上次加油（{fmt_d(prev['date'])}）之间里程没变")
                    broken = True
            if broken:
                # 链条断开：重新从这一条起算
                last_full = r if (not flag_mode or r["full"]) else None
                pend_l = pend_a = 0.0
                pend_rows = []
                r["method"] = "链条断开，从这次重新起算"
                prev = r
                continue
            if flag_mode:
                if r["full"]:
                    if last_full is not None:
                        dist = r["odo"] - last_full["odo"]
                        lit = pend_l + r["litres"]
                        amt = pend_a + (r["amount"] or 0)
                        iv = make_iv(r, dist, lit, amt, "满油法", last_full)
                        intervals.append(iv)
                        r["l100"] = iv["l100"]
                        r["method"] = f"满油法（{fmt_d(last_full['date'])} 加满起 {dist:g} km，{lit:g} L）"
                        for q in pend_rows:
                            q["method"] = f"未加满，并入 {fmt_d(r['date'])} 的满油区间"
                    else:
                        r["method"] = "第一次加满，作起点"
                        for q in pend_rows:
                            q["method"] = "在第一次加满之前，不计"
                    last_full = r
                    pend_l = pend_a = 0.0
                    pend_rows = []
                else:
                    if last_full is not None:
                        pend_l += r["litres"]
                        pend_a += r["amount"] or 0
                        pend_rows.append(r)
                        r["method"] = "未加满，等下一次加满"
                    else:
                        r["method"] = "在第一次加满之前，不计"
            else:
                if prev is not None:
                    iv = make_iv(r, r["dist"], r["litres"], r["amount"] or 0, "区间法（近似）", prev)
                    intervals.append(iv)
                    r["l100"] = iv["l100"]
                    r["method"] = "区间法（近似）：本次升数 ÷ 距上次里程 × 100"
                else:
                    r["method"] = "第一条，作起点"
            if r["l100"] is not None and rated:
                if r["l100"] > rated * (1 + over / 100):
                    r["judge"] = "偏高"
                    anom(r, "油耗偏高", f"区间油耗 {r['l100']:.2f} L/100km，额定 {rated:g}，高 {r['l100'] / rated - 1:.0%}")
                else:
                    r["judge"] = "正常"
            prev = r
    return intervals, anomalies, mavg


def make_iv(r, dist, lit, amt, method, start):
    return {"plate": r["plate"], "month": r["date"].strftime("%Y-%m"), "date": r["date"], "dist": dist,
            "litres": lit, "amount": amt, "method": method, "driver": r["driver"] or "未填",
            "l100": lit / dist * 100 if dist > 0 else None, "start": start["date"]}


def agg(ivs, fills):
    km = sum(x["dist"] for x in ivs)
    lit = sum(x["litres"] for x in ivs)
    amt = sum(x["amount"] for x in ivs)
    return {
        "n": len(fills), "fill_l": sum(r["litres"] for r in fills), "fill_a": sum(r["amount"] or 0 for r in fills),
        "km": km, "lit": lit, "amt": amt,
        "l100": lit / km * 100 if km > 0 else None, "cpk": amt / km if km > 0 else None,
        "approx": any("近似" in x["method"] for x in ivs),
    }


# ---------- Excel ----------

def write_xlsx(out, recs, veh, intervals, anomalies, over, meta):
    from openpyxl import Workbook
    from openpyxl.chart import LineChart, Reference
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    bold = Font(bold=True)
    wb = Workbook()

    def put(ws, title, head, rows, widths=None, fmt=None):
        ws.title = title
        ws.append(head)
        for c in ws[1]:
            c.font = bold
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for r in rows:
            ws.append(r)
        for i, h in enumerate(head, 1):
            ws.column_dimensions[get_column_letter(i)].width = (widths or {}).get(i) or max(10, len(str(h)) * 2 + 2)
        for col, nf in (fmt or {}).items():
            for rr in range(2, ws.max_row + 1):
                ws.cell(rr, col).number_format = nf
        ws.freeze_panes = "A2"
        return ws

    good = [r for r in recs if r["ok"]]
    good.sort(key=lambda r: (r["plate"], r["date"], r["time"] or time(0, 0), r["odo"]))
    rows = []
    for r in good:
        v = veh.get(r["plate"], {})
        rows.append([r["plate"], v.get("dept", ""), r["date"], r["time"].strftime("%H:%M") if r["time"] else "",
                     r["odo"], r["litres"], r["price"], r["amount"], r["station"], r["driver"],
                     {True: "是", False: "否", None: ""}[r["full"]], r.get("dist"),
                     round(r["l100"], 2) if r.get("l100") is not None else None, v.get("rated"),
                     r.get("judge", ""), r.get("method") or "", "、".join(dict.fromkeys(r["flags"]))])
    ws = put(wb.active, "明细", ["车牌", "部门", "日期", "时间", "里程表 km", "升数", "单价", "金额", "加油站", "司机",
                                 "加满", "距上次 km", "区间油耗 L/100km", "额定", "判定", "计算方法", "异常"],
             rows, {9: 16, 16: 44, 17: 26}, {3: "yyyy-mm-dd", 7: "0.00", 8: "#,##0.00"})
    for rr in range(2, ws.max_row + 1):
        if ws.cell(rr, 15).value == "偏高":
            ws.cell(rr, 13).fill = red
            ws.cell(rr, 15).fill = red
        if ws.cell(rr, 17).value:
            ws.cell(rr, 17).fill = yellow

    # 单车月度
    fills_pm = defaultdict(list)
    for r in good:
        fills_pm[(r["plate"], r["date"].strftime("%Y-%m"))].append(r)
    ivs_pm = defaultdict(list)
    for x in intervals:
        ivs_pm[(x["plate"], x["month"])].append(x)
    keys = sorted(set(fills_pm) | set(ivs_pm))
    mrows, trend = [], defaultdict(dict)
    for k in keys:
        s = agg(ivs_pm.get(k, []), fills_pm.get(k, []))
        v = veh.get(k[0], {})
        judge = ""
        if s["l100"] is not None and v.get("rated"):
            judge = "偏高" if s["l100"] > v["rated"] * (1 + over / 100) else "正常"
        if s["l100"] is not None:
            trend[k[0]][k[1]] = round(s["l100"], 2)
        mrows.append([k[0], v.get("dept", ""), v.get("model", ""), k[1], s["n"], round(s["fill_l"], 2),
                      round(s["fill_a"], 2), s["km"], round(s["lit"], 2), round(s["amt"], 2),
                      round(s["l100"], 2) if s["l100"] is not None else None,
                      round(s["cpk"], 3) if s["cpk"] is not None else None, v.get("rated"),
                      (round(s["l100"] / v["rated"] - 1, 4) if s["l100"] is not None and v.get("rated") else None),
                      judge, "区间法近似" if s["approx"] else ("满油法" if s["km"] else "")])
    ws = put(wb.create_sheet(), "单车月度",
             ["车牌", "部门", "车型", "月份", "加油次数", "加油升数", "加油金额", "行驶里程 km", "计入油耗升数",
              "计入金额", "百公里油耗", "每公里成本", "额定", "超额定", "判定", "口径"],
             mrows, fmt={7: "#,##0.00", 10: "#,##0.00", 12: "0.000", 14: "0%"})
    for rr in range(2, ws.max_row + 1):
        if ws.cell(rr, 15).value == "偏高":
            for c in (11, 14, 15):
                ws.cell(rr, c).fill = red

    def group_rows(keyf, fill_key):
        gi, gf = defaultdict(list), defaultdict(list)
        for x in intervals:
            gi[keyf(x)].append(x)
        for r in good:
            gf[fill_key(r)].append(r)
        out = []
        for k in sorted(set(gi) | set(gf)):
            s = agg(gi.get(k, []), gf.get(k, []))
            plates = sorted({r["plate"] for r in gf.get(k, [])})
            out.append([k, len(plates), s["n"], round(s["fill_l"], 2), round(s["fill_a"], 2), s["km"],
                        round(s["l100"], 2) if s["l100"] is not None else None,
                        round(s["cpk"], 3) if s["cpk"] is not None else None])
        return out

    dept = lambda p: veh.get(p, {}).get("dept") or "未分部门"  # noqa: E731
    head = ["", "车辆数", "加油次数", "加油升数", "加油金额", "行驶里程 km", "百公里油耗", "每公里成本"]
    put(wb.create_sheet(), "按部门", ["部门"] + head[1:], group_rows(lambda x: dept(x["plate"]), lambda r: dept(r["plate"])),
        fmt={5: "#,##0.00", 8: "0.000"})
    put(wb.create_sheet(), "按司机", ["司机"] + head[1:],
        group_rows(lambda x: x["driver"], lambda r: r["driver"] or "未填"), fmt={5: "#,##0.00", 8: "0.000"})

    arows = [[x["kind"], x["plate"], x["date"], x["driver"], x["row"], x["what"]]
             for x in sorted(anomalies, key=lambda x: (x["kind"], x["plate"], x["date"]))]
    put(wb.create_sheet(), "异常清单", ["类型", "车牌", "日期", "司机", "原表行", "说明"], arows, {6: 60},
        {3: "yyyy-mm-dd"})

    # 趋势图
    ws = wb.create_sheet("趋势图")
    months = sorted({m for d in trend.values() for m in d})
    plates = sorted(trend)
    ws.append(["月份"] + plates)
    for m in months:
        ws.append([m] + [trend[p].get(m) for p in plates])
    for c in ws[1]:
        c.font = bold
        c.fill = head_fill
    if months and plates:
        ch = LineChart()
        ch.title = "单车月度百公里油耗（L/100km）"
        ch.y_axis.title = "L/100km"
        ch.x_axis.title = "月份"
        ch.height, ch.width = 9, 18
        data = Reference(ws, min_col=2, max_col=1 + len(plates), min_row=1, max_row=1 + len(months))
        cats = Reference(ws, min_col=1, min_row=2, max_row=1 + len(months))
        ch.add_data(data, titles_from_data=True)
        ch.set_categories(cats)
        ws.add_chart(ch, f"{get_column_letter(len(plates) + 3)}2")

    ws = wb.create_sheet("说明")
    for t in [
        f"数据来源：{meta}",
        "排序：同一辆车按 日期 → 时间 → 里程 排。",
        "满油法：两次「加满」之间，百公里油耗 = 期间加油升数合计（不含起点那次、含终点那次）÷ 两次加满的里程差 × 100。",
        "区间法（这辆车没有任何加满标记时用）：百公里油耗 = 本次升数 ÷（本次里程 − 上次里程）× 100，是近似值。",
        "单车月度：行驶里程和计入升数按区间终点所在月份归集；每公里成本 = 计入金额 ÷ 行驶里程；加油升数/金额是当月全部加油。",
        f"偏高：百公里油耗超过额定油耗 {over:g}% 以上。",
        f"异常：里程倒退、里程为 0（链条从这一次重新起算）、超油箱容量、同车同日 2 次以上、金额与升数×单价差超 {AMT_TOL:g} 元、单价偏离同月加权均价超 {PRICE_DEV:.0%}。",
        DISCLAIM,
    ]:
        ws.append([t])
    ws.column_dimensions["A"].width = 120
    wb.save(str(out))
    return keys


# ---------- 命令 ----------

def cmd_report(a):
    f, sheet, cols, recs, veh, veh_src, prob = load(a)
    intervals, anomalies, mavg = analyze(recs, veh, a.over)
    good = [r for r in recs if r["ok"]]
    bad = [p for p in prob if p[0] == "✘"]
    print(f"读到 {len(recs)} 条加油记录（{f.name}「{sheet}」），能用 {len(good)} 条，{len({r['plate'] for r in good})} 辆车")
    print("认出列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    print(f"车辆表：{veh_src}（{len(veh)} 辆）" if veh else "车辆表：没有（超油箱、额定对比、部门汇总做不了；可加 --vehicles）")
    if bad:
        print(f"⚠ 跳过 {len(recs) - len(good)} 条有问题的记录，跑 check 看详情")

    by = defaultdict(list)
    for x in intervals:
        by[x["plate"]].append(x)
    print("\n一、单车油耗（全期）")
    head = ["车牌", "部门", "里程km", "升数", "金额", "L/100km", "元/km", "额定", "判定"]
    rows = []
    for p in sorted({r["plate"] for r in good}):
        s = agg(by.get(p, []), [r for r in good if r["plate"] == p])
        v = veh.get(p, {})
        j = ""
        if s["l100"] is not None and v.get("rated"):
            j = "偏高" if s["l100"] > v["rated"] * (1 + a.over / 100) else "正常"
        rows.append([p, v.get("dept", ""), f1(s["km"], 0), f1(s["lit"]), f1(s["amt"]),
                     (f1(s["l100"]) + ("≈" if s["approx"] else "")) if s["l100"] is not None else "—",
                     f1(s["cpk"], 3) if s["cpk"] is not None else "—", f1(v.get("rated"), 1), j])
    print_table(head, rows)
    print("（≈ 表示这辆车没有加满标记，用区间法近似）")

    kinds = defaultdict(int)
    for x in anomalies:
        kinds[x["kind"]] += 1
    print(f"\n二、异常 {len(anomalies)} 条：" + ("、".join(f"{k} {n}" for k, n in sorted(kinds.items())) or "无"))
    for x in anomalies[:12]:
        print(f"  {x['kind']}　{x['plate']}　{fmt_d(x['date'])}　{x['what']}")
    if len(anomalies) > 12:
        print(f"  ……其余见 Excel「异常清单」")

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out = hk.new_path(out_dir / "油耗台账.xlsx")
    write_xlsx(out, recs, veh, intervals, anomalies, a.over, f"{f.name} · {sheet}" + (f"；车辆表 {veh_src}" if veh else ""))
    print(f"\n✔ {out}（明细、单车月度、按部门、按司机、异常清单、趋势图、说明）")
    print(DISCLAIM)
    return 0


def cmd_check(a):
    f, sheet, cols, recs, veh, veh_src, prob = load(a)
    print(f"加油记录检查：{f.name}（工作表「{sheet}」）　{len(recs)} 条")
    print("认出列：" + "、".join(ROLE_NAME[r] for r in ROLE_ORDER if r in cols))
    for role, why in (("price", "单价"), ("amount", "金额"), ("full", "是否加满"), ("driver", "司机")):
        if role not in cols:
            print(f"  · 没有「{why}」列" + ("：只能用区间法近似算油耗" if role == "full" else ""))
    print(f"  车辆表：{veh_src}（{len(veh)} 辆）" if veh else "  · 没有车辆表：车牌不在车辆表、超油箱、额定对比查不了")
    print()
    for tag, head in (("✘", "必须改：这些行会被跳过或算重"), ("⚠", "留意")):
        xs = [p for p in prob if p[0] == tag]
        print(f"{tag} {head}（{len(xs)}）")
        for i, (_, p, rn, what, fix) in enumerate(xs, 1):
            print(f"  {i}. {p or '?'}（第 {rn} 行）　{what}")
            print(f"     怎么改：{fix}")
        print()
    nb = sum(1 for p in prob if p[0] == "✘")
    print(f"合计：✘ {nb} 条，⚠ {sum(1 for p in prob if p[0] == '⚠')} 条")
    print("里程倒退、超油箱、同日多次、金额不符、单价偏离这些业务异常，跑 report 后在「异常清单」里看。")
    print("先把 ✘ 改掉再跑 report。" if nb else "✘ 没有；可以跑 report。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "加油记录.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "加油记录.xlsx"
    out = hk.new_path(out)
    D = date.fromisoformat
    vehicles = [
        ("沪A12345", "依维柯厢式货车", 80, 11.0, "物流部"),
        ("沪B67890", "别克 GL8", 65, 9.5, "行政部"),
        ("苏E5K321", "长城炮皮卡", 80, 9.0, "工程部"),
        ("粤BF23456", "比亚迪 唐 DM-i", 53, 6.0, "销售部"),
        ("浙C88K66", "江铃轻卡", 90, 12.0, "物流部"),
    ]
    S = "中石化宝山站"
    T = "中石油嘉定站"
    rec = [
        # 车牌, 日期, 时间, 里程, 升数, 单价, 金额, 加油站, 司机, 加满
        # 苏E5K321：手算核对 10-01 10000 加满，10-08 10500 加满 40 L × 7.8 = 312
        ("苏E5K321", D("2026-10-01"), "08:30", 10000, 46, 7.8, 358.8, S, "王强", "是"),
        ("苏E5K321", D("2026-10-08"), "17:20", 10500, 40, 7.8, 312, S, "王强", "是"),
        ("苏E5K321", D("2026-11-03"), "10:05", 11100, 50, 7.7, 385, T, "王强", "是"),
        ("苏E5K321", D("2026-11-20"), "16:40", 11650, 47, 7.7, 361.9, T, "王强", "是"),
        # 沪A12345：中间有未加满；11 月一次超油箱
        ("沪A12345", D("2026-09-02"), "07:50", 52300, 60, 7.85, 471, S, "李军", "是"),
        ("沪A12345", D("2026-09-12"), "12:00", 52780, 30, 7.85, 235.5, T, "李军", "否"),
        ("沪A12345", D("2026-09-21"), "08:15", 53310, 32, 7.9, 252.8, S, "李军", "是"),
        ("沪A12345", D("2026-10-06"), "18:30", 53900, 66, 7.8, 514.8, S, "李军", "是"),
        ("沪A12345", D("2026-10-25"), "09:00", 54480, 65, 7.8, 507, S, "赵磊", "是"),
        ("沪A12345", D("2026-11-10"), "07:40", 55050, 86, 7.7, 662.2, T, "赵磊", "是"),
        ("沪A12345", D("2026-11-28"), "15:30", 55600, 62, 7.7, 477.4, S, "李军", "是"),
        # 沪B67890：没有加满标记 → 区间法；10-15 同日两次；11-05 金额不符
        ("沪B67890", D("2026-09-05"), "10:00", 30100, 50, 7.85, 392.5, S, "陈晨", None),
        ("沪B67890", D("2026-09-25"), "11:20", 30620, 49, 7.9, 387.1, S, "陈晨", None),
        ("沪B67890", D("2026-10-15"), "08:10", 31150, 30, 7.8, 234, T, "陈晨", None),
        ("沪B67890", D("2026-10-15"), "19:45", 31390, 22, 7.8, 171.6, T, "陈晨", None),
        ("沪B67890", D("2026-11-05"), "09:30", 31910, 48, 7.7, 396.6, S, "刘洋", None),
        ("沪B67890", D("2026-11-26"), "14:00", 32440, 50, 7.7, 385, S, "刘洋", None),
        # 粤BF23456（新能源 8 位）：10-28 单价离谱
        ("粤BF23456", D("2026-09-10"), "13:00", 8200, 30, 7.85, 235.5, S, "周敏", "是"),
        ("粤BF23456", D("2026-10-02"), "10:40", 8750, 33, 7.8, 257.4, S, "周敏", "是"),
        ("粤BF23456", D("2026-10-28"), "21:10", 9300, 32, 9.6, 307.2, "高速服务区", "周敏", "是"),
        ("粤BF23456", D("2026-11-22"), "09:15", 9860, 34, 7.7, 261.8, S, "周敏", "是"),
        # 浙C88K66：11-12 里程倒退；油耗偏高
        ("浙C88K66", D("2026-09-08"), "06:30", 120500, 70, 7.85, 549.5, T, "孙涛", "是"),
        ("浙C88K66", D("2026-09-29"), "06:50", 121050, 84, 7.9, 663.6, T, "孙涛", "是"),
        ("浙C88K66", D("2026-10-20"), "07:00", 121600, 82, 7.8, 639.6, T, "孙涛", "是"),
        ("浙C88K66", D("2026-11-12"), "06:40", 121200, 60, 7.7, 462, T, "孙涛", "是"),
        ("浙C88K66", D("2026-11-30"), "07:10", 121750, 80, 7.7, 616, T, "孙涛", "是"),
        # 故意留的数据问题（check 会报）
        ("沪A1234", D("2026-10-12"), "10:00", 20100, 40, 7.8, 312, S, "吴刚", "是"),          # 车牌少一位
        ("沪B67890", "2026-11-31", "10:00", 32000, 20, 7.7, 154, S, "刘洋", None),            # 日期不存在
        ("苏E5K321", D("2026-11-25"), "11:00", 11800, 0, 7.7, 0, T, "王强", "否"),             # 升数为 0
        ("沪A12345", D("2026-11-15"), "12:00", None, 25, 7.7, 192.5, S, "赵磊", "否"),         # 里程为空
        ("浙A9X876", D("2026-10-18"), "15:00", 66000, 45, 7.8, 351, S, "郑浩", "是"),          # 不在车辆表
        ("粤BF23456", D("2026-10-02"), "10:40", 8750, 33, 7.8, 257.4, S, "周敏", "是"),        # 重复记录
    ]
    wb = Workbook()
    ws = wb.active
    ws.title = "加油记录"
    ws.append(["车牌", "日期", "时间", "里程表读数（km）", "加油升数", "单价", "金额", "加油站", "司机", "是否加满"])
    for r in rec:
        ws.append(list(r))
    ws2 = wb.create_sheet("车辆表")
    ws2.append(["车牌", "车型", "油箱容量（L）", "额定百公里油耗", "所属部门"])
    for r in vehicles:
        ws2.append(list(r))
    for w in (ws, ws2):
        for c in w[1]:
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="DCE6F1")
        for i in range(1, w.max_column + 1):
            w.column_dimensions[get_column_letter(i)].width = 15
        for row in w.iter_rows(min_row=2):
            for c in row:
                if isinstance(c.value, date):
                    c.number_format = "yyyy-mm-dd"
    wb.save(str(out))
    print(f"✔ 示例表：{out}")
    print(f"  「加油记录」{len(rec)} 条、5 辆车 2026 年 9–11 月；「车辆表」5 辆（含新能源 8 位车牌 粤BF23456）。")
    print("  苏E5K321 是手算核对用：10-01 10000 km 加满，10-08 10500 km 加满 40 L × 7.8 → 8.0 L/100km、0.624 元/km。")
    print("  沪B67890 没有加满标记，走区间法；业务异常：沪B67890 同日两次、金额不符，沪A12345 超油箱，")
    print("  粤BF23456 单价偏离，浙C88K66 里程倒退、油耗偏高。")
    print("  故意留了 6 处数据问题：车牌 沪A1234 少一位、日期 2026-11-31 不存在、升数为 0、里程为空、")
    print("  浙A9X876 不在车辆表、粤BF23456 10-02 一条重复。")
    print("\n接着跑：check 加油记录.xlsx　和　report 加油记录.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读加油记录、能写油耗台账和趋势图")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("本技能不需要 Word；图表用 Excel 自带的折线图，打开就能看。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ff.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("report", help="算百公里油耗、单车月度、部门和司机汇总、异常，出油耗台账 Excel")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里哪张是加油记录")
    c.add_argument("--vehicles", help="单独的车辆表（车牌、车型、油箱容量、额定油耗、部门）")
    c.add_argument("--over", type=float, default=20, help="超额定油耗百分之几算偏高（默认 20）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="查加油记录：车牌、日期、升数、里程、车辆表、重复")
    c.add_argument("file")
    c.add_argument("--sheet")
    c.add_argument("--vehicles")
    c = s.add_parser("sample", help="造一份 5 辆车 3 个月的加油记录 + 车辆表，故意留 6 处问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"report": cmd_report, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
