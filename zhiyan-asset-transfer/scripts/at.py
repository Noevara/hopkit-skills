"""资产调拨台账：读资产台账（资产号、名称、原部门、原使用人、原值、购入日、折旧年限、净值）和
调拨单（调拨号、资产号、调出部门、调入部门、调出/调入人、调拨日、审批人、原因），校验资产存在、
调出部门与台账一致、审批完整、同一资产同日不重复调拨，按直线法算调拨时的累计折旧、净值，以及
调拨后新部门按剩余年限继续折旧的月折旧额；按部门和资产类别汇总调拨量和原值；出台账 Excel、
折旧衔接表、异常清单和可打印的调拨单。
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

DISCLAIM = ("折旧按直线法、无残值（或按台账残值率）算到调拨日，月折旧四舍五入到分；"
            "尾差留给财务在最后一期调整，脚本不替你改账。")

NET_TOL = 0.02   # 台账净值和算出来的净值差超过原值的 2% 才提示

# ---------- 表头 ----------

ASSET_ALIASES = {
    "no": ("资产号", "资产编号", "卡片号", "固定资产编号", "固定资产号", "设备编号", "编号"),
    "name": ("资产名称", "名称", "设备名称", "品名", "固定资产名称"),
    "dept": ("原部门", "使用部门", "所在部门", "管理部门", "部门", "资产部门"),
    "user": ("原使用人", "使用人", "保管人", "责任人", "领用人", "使用人姓名"),
    "cost": ("原值", "资产原值", "原价", "购置原值", "入账价值", "购置金额", "成本"),
    "buy": ("购入日", "购入日期", "购置日期", "启用日期", "入账日期", "开始使用日期", "取得日期"),
    "life": ("折旧年限", "使用年限", "折旧年数", "年限", "预计使用年限"),
    "residual": ("残值率", "预计净残值率", "净残值率", "残值比例"),
    "net": ("净值", "账面净值", "当前净值", "账面价值", "剩余价值"),
    "category": ("类别", "资产类别", "分类", "资产分类", "大类", "资产类型"),
    "model": ("规格型号", "型号", "规格"),
    "note": ("备注", "说明"),
}
ASSET_ORDER = ["no", "name", "category", "dept", "user", "cost", "buy", "life", "residual",
               "net", "model", "note"]

TRANSFER_ALIASES = {
    "tno": ("调拨号", "调拨单号", "单据号", "移交单号", "编号", "单号"),
    "asset": ("资产号", "资产编号", "卡片号", "固定资产编号", "设备编号"),
    "from_dept": ("调出部门", "拨出部门", "移交部门", "原部门", "转出部门"),
    "to_dept": ("调入部门", "接收部门", "新部门", "转入部门", "使用部门"),
    "from_user": ("调出人", "移交人", "原使用人", "交出人"),
    "to_user": ("调入人", "接收人", "新使用人", "领用人"),
    "date": ("调拨日", "调拨日期", "移交日期", "交接日期", "调拨时间"),
    "approver": ("审批人", "批准人", "审核人", "审批", "审批签字"),
    "reason": ("原因", "调拨原因", "事由", "用途", "说明"),
    "note": ("备注", "备注说明"),
}
TRANSFER_ORDER = ["tno", "asset", "from_dept", "to_dept", "from_user", "to_user", "date",
                  "approver", "reason", "note"]

ASSET_NAME = {"no": "资产号", "name": "名称", "category": "类别", "dept": "原部门", "user": "原使用人",
              "cost": "原值", "buy": "购入日", "life": "折旧年限", "residual": "残值率",
              "net": "净值", "model": "规格型号", "note": "备注"}
TRANSFER_NAME = {"tno": "调拨号", "asset": "资产号", "from_dept": "调出部门", "to_dept": "调入部门",
                 "from_user": "调出人", "to_user": "调入人", "date": "调拨日", "approver": "审批人",
                 "reason": "原因", "note": "备注"}

DATE_FIELDS = {"date": "调拨日"}

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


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


def score_asset(cols):
    return (len(cols) + (4 if "no" in cols else 0) + (3 if "cost" in cols else 0)
            + (2 if "dept" in cols else 0) + (2 if "buy" in cols else 0))


def score_transfer(cols):
    return (len(cols) + (4 if "asset" in cols else 0) + (3 if "from_dept" in cols else 0)
            + (3 if "to_dept" in cols else 0) + (2 if "date" in cols else 0))


def find_header(rows, kind):
    if kind == "asset":
        aliases, order, score = ASSET_ALIASES, ASSET_ORDER, score_asset
    else:
        aliases, order, score = TRANSFER_ALIASES, TRANSFER_ORDER, score_transfer
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = score(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def open_book(f):
    suffix = f.suffix.lower()
    if suffix == ".csv":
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
        out = []
        for name in wb.sheetnames:
            rows = [list(r) for r in wb[name].iter_rows(values_only=True)]
            if rows:
                out.append((name, rows[:20000]))
        if not out:
            raise hk.UserError("这个 Excel 是空的")
        return out
    finally:
        wb.close()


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
    s = str(v).strip()
    if s.isdigit() and 20000 <= int(s) <= 80000:
        return EXCEL_EPOCH + timedelta(days=int(s))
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


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace("￥", "").replace("¥", "")
    s = s.replace("（", "(").replace("）", ")").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定"):
        return None
    pct = s.endswith("%")
    s = s.rstrip("%").replace("元", "").replace("年", "")
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*(万|千)?", s)
    if not m:
        return None
    x = float(m.group(1)) * {"万": 1e4, "千": 1e3}.get(m.group(2) or "", 1)
    if pct:
        x = x / 100.0
    return -x if neg else x


def fmt_d(d):
    return "" if d is None else d.isoformat()


def money(x, dash="—"):
    return dash if x is None else f"{x:,.2f}"


def r2(x):
    return None if x is None else round(float(x) + 1e-9, 2)


def months_between(d1, d2):
    """完整月数：2023-01-15 → 2025-01-10 算 23 个月"""
    if not d1 or not d2 or d2 < d1:
        return 0
    m = (d2.year - d1.year) * 12 + (d2.month - d1.month)
    if d2.day < d1.day:
        m -= 1
    return max(m, 0)


# ---------- 解析 ----------

def parse_assets(rows, hrow, cols):
    out, dup = {}, []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        no = str(g("no") or "").strip()
        if no in ("合计", "小计", "总计") or not any(str(v if v is not None else "").strip() for v in row):
            continue
        if not no:
            continue
        residual = to_num(g("residual"))
        if residual is not None and residual > 1.5:
            residual = residual / 100.0
        rec = {
            "row": i + 1, "no": no,
            "name": str(g("name") or "").strip(),
            "category": str(g("category") or "").strip() or "未分类",
            "dept": str(g("dept") or "").strip(),
            "user": str(g("user") or "").strip(),
            "cost": to_num(g("cost")),
            "buy": parse_date(g("buy")),
            "life": to_num(g("life")),
            "residual": residual if residual is not None else 0.0,
            "net_ledger": to_num(g("net")),
            "model": str(g("model") or "").strip(),
            "note": str(g("note") or "").strip(),
        }
        if no in out:
            dup.append(no)
            continue
        out[no] = rec
    return out, dup


def parse_transfers(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        asset = str(g("asset") or "").strip()
        if asset in ("合计", "小计", "总计") or not any(str(v if v is not None else "").strip() for v in row):
            continue
        rec = {
            "row": i + 1, "tno": str(g("tno") or "").strip(), "asset_no": asset,
            "from_dept": str(g("from_dept") or "").strip(),
            "to_dept": str(g("to_dept") or "").strip(),
            "from_user": str(g("from_user") or "").strip(),
            "to_user": str(g("to_user") or "").strip(),
            "approver": str(g("approver") or "").strip(),
            "reason": str(g("reason") or "").strip(),
            "note": str(g("note") or "").strip(),
            "bad": [],
        }
        v = g("date")
        rec["date"] = parse_date(v)
        raw = str(v if v is not None else "").strip()
        if raw and rec["date"] is None:
            rec["bad"].append(("date", raw))
        out.append(rec)
    return out


# ---------- 计算 ----------

def depreciation(asset, at_date):
    """直线法：返回累计折旧、调拨日净值、剩余月数、调拨后月折旧/年折旧"""
    cost, buy, life = asset.get("cost"), asset.get("buy"), asset.get("life")
    if not cost or cost <= 0 or not buy or not life or life <= 0 or at_date is None:
        return None
    total = int(round(life * 12))
    if total <= 0:
        return None
    used = min(months_between(buy, at_date), total)
    residual = asset.get("residual") or 0.0
    base = cost * (1 - residual)
    acc = r2(base * used / total)
    net = r2(cost - acc)
    rem = total - used
    tail = r2(cost * residual)
    if rem > 0:
        monthly = r2((net - tail) / rem)
        annual = r2((net - tail) * 12 / rem)
    else:
        monthly = 0.0
        annual = 0.0
    return {"total_m": total, "used": used, "acc": acc, "net": net, "rem": rem,
            "monthly": monthly, "annual": annual, "residual_value": tail}


def compute(assets, transfers):
    out = []
    for rec in transfers:
        d = dict(rec)
        a = assets.get(rec["asset_no"])
        d["asset"] = a
        d["name"] = a["name"] if a else ""
        d["category"] = a["category"] if a else "（目录里没有）"
        d["cost"] = a["cost"] if a else None
        d["net_ledger"] = a["net_ledger"] if a else None
        d["dep"] = depreciation(a, rec["date"]) if a else None
        d["dup"] = False
        d["issues"] = []
        out.append(d)

    # 同一资产同一天两条调拨单
    seen = {}
    for d in out:
        if d["asset_no"] and d["date"] is not None:
            seen.setdefault((d["asset_no"], d["date"]), []).append(d)
    for k, lst in seen.items():
        if len(lst) > 1:
            for d in lst:
                d["dup"] = True

    # 按日期把调拨单逐笔走一遍，得到每笔调拨时台账上的「当前部门」：
    # 资产 A 调给 B 之后，下一笔的调出部门就该是 B，不能还拿台账的原部门去比。
    state = {no: a["dept"] for no, a in assets.items()}
    items = sorted(enumerate(out), key=lambda x: (x[1]["date"] or date(2100, 1, 1), x[0]))
    keys = [(d["asset_no"], d["date"]) for _, d in items]
    counts = {}
    for k in keys:
        counts[k] = counts.get(k, 0) + 1
    for k, (_, d) in zip(keys, items):
        d["dept_now"] = state.get(d["asset_no"], "")
        # 同一天同一个资产有多张单时不知道以哪张为准，部门状态先不动
        if counts[k] == 1 and d["date"] is not None:
            if d["from_dept"] and d["dept_now"] and norm(d["from_dept"]) == norm(d["dept_now"]) and d["to_dept"]:
                state[d["asset_no"]] = d["to_dept"]

    for d in out:
        add = d["issues"].append
        if not d["asset_no"]:
            add(("✘", "缺资产号", "每张调拨单都要写资产号，才能对上台账"))
        elif d["asset"] is None:
            add(("✘", f"资产号「{d['asset_no']}」在资产台账里不存在",
                 "核对资产号是不是写错；新资产先在台账里建卡，再办调拨"))
        if not d["tno"]:
            add(("⚠", "缺调拨号", "补上调拨单号：查重、打印调拨单都靠它"))
        if d["bad"]:
            for role, raw in d["bad"]:
                add(("✘", f"「{DATE_FIELDS[role]}」认不出日期：{raw}",
                     "改成 2025-01-01 这样（或 Excel 日期格式、2025年1月1日、20250101）"))
        elif d["date"] is None:
            add(("✘", "缺调拨日", "补上调拨日：折旧算到哪一天、按哪个部门算都靠它"))
        if not d["from_dept"]:
            add(("✘", "缺调出部门", "补上调出部门，才能和台账的账面部门核对"))
        if not d["to_dept"]:
            add(("✘", "缺调入部门", "补上调入部门，否则不知道资产去了哪"))
        if d["from_dept"] and d["to_dept"] and norm(d["from_dept"]) == norm(d["to_dept"]):
            add(("⚠", f"调出部门和调入部门都是「{d['to_dept']}」", "同部门不用调拨；核实是不是写错了一边"))
        if not d["approver"]:
            add(("✘", "缺审批人", "补上审批人：没有审批的调拨单不算数"))
        a = d["asset"]
        now = d.get("dept_now") or ""
        if a is not None and d["from_dept"] and now and d["date"] is not None \
                and norm(d["from_dept"]) != norm(now):
            if norm(now) == norm(a["dept"] or ""):
                what = f"账面调出部门是「{now}」，与调拨单的「{d['from_dept']}」不符"
            else:
                what = f"调拨单写调出「{d['from_dept']}」，但按前面的调拨记录，这个资产现在在「{now}」"
            add(("✘", what,
                 "要么先把以前没入账的调拨补上，要么把这一笔的调出部门改成台账上的部门"))
        if a is not None and not a["dept"]:
            add(("⚠", "台账里这个资产没写使用部门", "在台账里补上部门，才能核对调出部门"))
        if a is not None:
            if not a["cost"] or a["cost"] <= 0:
                add(("✘", "台账缺原值", "补上原值，折旧和净值都算不出来"))
            if not a["buy"]:
                add(("✘", "台账缺购入日", "补上购入日/启用日期，才能算已经提了多少折旧"))
            if not a["life"] or a["life"] <= 0:
                add(("✘", "台账缺折旧年限", "补上折旧年限（年）"))
            if a["buy"] and d["date"] and d["date"] < a["buy"]:
                add(("✘", f"调拨日 {fmt_d(d['date'])} 早于购入日 {fmt_d(a['buy'])}",
                     "日期倒挂了：调拨不可能早于购入，核对年份"))
        dep = d["dep"]
        if dep is not None:
            if dep["rem"] <= 0:
                add(("⚠", "调拨时折旧已经提足（净值只剩残值）", "按制度处理残值；不再计提折旧"))
            if d["net_ledger"] is not None and d["cost"] and abs(dep["net"] - d["net_ledger"]) > d["cost"] * NET_TOL:
                add(("·", f"台账净值 {money(d['net_ledger'])} 与按直线法算到调拨日的 {money(dep['net'])} 差 "
                          f"{money(dep['net'] - d['net_ledger'])}",
                     "台账净值可能是按今天算的：以财务账为准，这里只做衔接参考"))
        if d["dup"]:
            add(("✘", f"同一资产（{d['asset_no']}）{fmt_d(d['date'])} 有两张调拨单",
                 "重复调拨：留有效的那张，另一张作废；先确认资产到底在哪个部门"))
        d["ok"] = not any(lv == "✘" for lv, _, _ in d["issues"])

    # 按部门汇总（调出、调入各算一遍，含异常单）
    depts = {}

    def dept(name):
        return depts.setdefault(name, {"name": name, "out_n": 0, "out_cost": 0.0,
                                       "in_n": 0, "in_cost": 0.0,
                                       "bad_n": 0, "bad_cost": 0.0})

    for d in out:
        cost = d["cost"] or 0.0
        if d["from_dept"]:
            x = dept(d["from_dept"])
            x["out_n"] += 1
            x["out_cost"] += cost
        if d["to_dept"]:
            x = dept(d["to_dept"])
            x["in_n"] += 1
            x["in_cost"] += cost
        if not d["ok"]:
            for name in {d["from_dept"], d["to_dept"]}:
                if name:
                    x = dept(name)
                    x["bad_n"] += 1
                    x["bad_cost"] += cost
    dept_list = sorted(depts.values(),
                       key=lambda x: (-(x["out_cost"] + x["in_cost"]), x["name"]))

    cats = {}
    for d in out:
        c = cats.setdefault(d["category"], {"name": d["category"], "n": 0, "cost": 0.0,
                                            "net": 0.0, "bad_n": 0})
        c["n"] += 1
        c["cost"] += d["cost"] or 0.0
        if d["dep"]:
            c["net"] += d["dep"]["net"]
        if not d["ok"]:
            c["bad_n"] += 1
    cat_list = sorted(cats.values(), key=lambda x: (-x["cost"], x["name"]))

    anomalies = [(lv, d, what, fix) for d in out for lv, what, fix in d["issues"]]
    order = {"✘": 0, "⚠": 1, "·": 2}
    anomalies.sort(key=lambda x: (order[x[0]], x[1]["row"]))

    return {"transfers": out, "depts": dept_list, "cats": cat_list, "anomalies": anomalies,
            "ok_n": sum(1 for d in out if d["ok"]),
            "bad_n": sum(1 for d in out if not d["ok"]),
            "total_cost": r2(sum(d["cost"] or 0 for d in out)),
            "total_net": r2(sum(d["dep"]["net"] if d["dep"] else 0 for d in out))}


def validate_assets(assets, assets_dup):
    prob = []
    for a in assets.values():
        if not a["cost"] or a["cost"] <= 0:
            prob.append(("✘", a["no"], a["row"], "台账缺原值或原值不是正数", "补上原值"))
        if not a["dept"]:
            prob.append(("⚠", a["no"], a["row"], "台账没写使用部门", "补上部门：调拨要核对调出部门"))
        if not a["buy"]:
            prob.append(("⚠", a["no"], a["row"], "台账缺购入日", "补上购入日/启用日期"))
        if not a["life"] or a["life"] <= 0:
            prob.append(("⚠", a["no"], a["row"], "台账缺折旧年限", "补上折旧年限（年）"))
        if a["life"] and a["life"] > 50:
            prob.append(("·", a["no"], a["row"], f"折旧年限 {a['life']:g} 年，像不像写成了月数",
                         "折旧年限按年填（5 年就写 5）"))
    for no in dict.fromkeys(assets_dup):
        a = assets[no]
        prob.append(("⚠", no, a["row"], f"台账里资产号「{no}」出现多行", "一个资产一张卡，重复的合并"))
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

def table_sheet(wb, title, head, rows_, widths, money_cols=(), int_cols=(), date_cols=(),
                center_cols=()):
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter
    sh = wb.create_sheet(title)
    for j, h in enumerate(head, 1):
        c = sh.cell(1, j, h)
        c.font = Font(bold=True)
        from openpyxl.styles import PatternFill
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    sh.freeze_panes = "B2"
    for j, w in enumerate(widths, 1):
        sh.column_dimensions[get_column_letter(j)].width = w
    for r, vals in enumerate(rows_, 2):
        for j, v in enumerate(vals, 1):
            c = sh.cell(r, j, v)
            if j in date_cols:
                c.number_format = "yyyy-mm-dd"
            elif j in money_cols:
                c.number_format = "#,##0.00"
            elif j in int_cols:
                c.number_format = "#,##0"
            if j in center_cols:
                c.alignment = Alignment(horizontal="center")
    return sh


def ledger_xlsx(out, model, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")

    wb = Workbook()
    ws = wb.active
    ws.title = "调拨台账"
    ws["A1"] = "资产调拨台账（直线法折旧，按调拨日算净值）"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"调拨单 {len(model['transfers'])} 笔：通过 {model['ok_n']} 笔、异常 {model['bad_n']} 笔；"
        f"调拨资产原值合计 {money(model['total_cost'])} 元、调拨日净值合计 {money(model['total_net'])} 元",
        "折旧口径：累计折旧 = 原值 ×（1 − 残值率）× 已提月数 ÷ 折旧总月数；"
        "调拨后月折旧 =（调拨日净值 − 残值）÷ 剩余月数，四舍五入到分。",
    ]
    if meta:
        lines += list(meta)
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["序号", "调拨号", "调拨日", "资产号", "资产名称", "类别", "账面部门", "调出部门",
            "调入部门", "调出人", "调入人", "审批人", "原值(元)", "累计折旧(元)", "调拨日净值(元)",
            "剩余月数", "调拨后月折旧(元)", "校验", "异常说明", "原因"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 5)
    for j, w in enumerate([5, 12, 11, 11, 22, 10, 10, 10, 10, 9, 9, 9, 11, 12, 13, 8, 13, 7, 30, 18], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    rows = sorted(model["transfers"], key=lambda d: (d["date"] or date(2100, 1, 1), d["tno"]))
    for r, d in enumerate(rows, hrow + 1):
        dep = d["dep"] or {}
        bad = [f"{lv} {what}" for lv, what, _ in d["issues"] if lv != "·"]
        vals = [r - hrow, d["tno"], d["date"], d["asset_no"], d["name"], d["category"],
                d["asset"]["dept"] if d["asset"] else "", d["from_dept"], d["to_dept"],
                d["from_user"], d["to_user"], d["approver"], d["cost"], dep.get("acc"),
                dep.get("net"), dep.get("rem") if d["dep"] else None, dep.get("monthly"),
                "通过" if d["ok"] else "异常", "；".join(bad), d["reason"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            if j == 3:
                c.number_format = "yyyy-mm-dd"
            elif j in (13, 14, 15, 17):
                c.number_format = "#,##0.00"
            if j in (1, 16, 18):
                c.alignment = Alignment(horizontal="center")
        if not d["ok"]:
            for j in (18, 19):
                ws.cell(r, j).fill = red
        elif d["issues"]:
            ws.cell(r, 18).fill = yellow

    # 折旧衔接
    head2 = ["调拨号", "资产号", "资产名称", "原值(元)", "购入日", "折旧年限", "已提月数",
             "累计折旧(元)", "调拨日净值(元)", "剩余月数", "调拨后月折旧(元)", "调拨后年折旧(元)",
             "备注"]
    rows2 = []
    for d in sorted(model["transfers"], key=lambda x: (x["date"] or date(2100, 1, 1), x["tno"])):
        dep = d["dep"]
        if not dep:
            rows2.append([d["tno"], d["asset_no"], d["name"], d["cost"],
                          d["asset"]["buy"] if d["asset"] else None,
                          d["asset"]["life"] if d["asset"] else None,
                          None, None, None, None, None, None,
                          "台账缺原值/购入日/折旧年限，算不出来"])
            continue
        a = d["asset"]
        note = "调拨后由调入部门按剩余月数继续提折旧"
        if dep["rem"] <= 0:
            note = "调拨时已提足折旧，只剩残值"
        rows2.append([d["tno"], d["asset_no"], d["name"], a["cost"], a["buy"], a["life"],
                      dep["used"], dep["acc"], dep["net"], dep["rem"], dep["monthly"],
                      dep["annual"], note])
    sh = table_sheet(wb, "折旧衔接", head2, rows2,
                     [12, 11, 22, 11, 11, 9, 9, 12, 13, 8, 14, 14, 30],
                     money_cols=(4, 8, 9, 11, 12), date_cols=(5,), int_cols=(7, 10),
                     center_cols=(7, 10))

    table_sheet(wb, "按部门",
                ["部门", "调出笔数", "调出原值(元)", "调入笔数", "调入原值(元)", "净调入笔数",
                 "异常笔数", "异常原值(元)"],
                [[x["name"], x["out_n"], x["out_cost"], x["in_n"], x["in_cost"],
                  x["in_n"] - x["out_n"], x["bad_n"], x["bad_cost"]] for x in model["depts"]],
                [14, 9, 13, 9, 13, 10, 9, 13],
                money_cols=(3, 5, 8), int_cols=(2, 4, 6, 7), center_cols=(2, 4, 6, 7))

    table_sheet(wb, "按类别",
                ["类别", "调拨笔数", "原值合计(元)", "调拨日净值合计(元)", "异常笔数"],
                [[x["name"], x["n"], x["cost"], x["net"], x["bad_n"]] for x in model["cats"]],
                [14, 9, 14, 16, 9], money_cols=(3, 4), int_cols=(2, 5), center_cols=(2, 5))

    sh = table_sheet(wb, "异常清单",
                     ["序号", "级别", "调拨号", "资产号", "资产名称", "问题", "怎么改"],
                     [], [6, 6, 12, 11, 22, 44, 44], center_cols=(1, 2, 3, 4))
    for r, (lv, d, what, fix) in enumerate(model["anomalies"], 2):
        vals = [r - 1, lv, d["tno"] or "（没写）", d["asset_no"], d["name"], what, fix]
        for j, v in enumerate(vals, 1):
            sh.cell(r, j, v)
        if lv == "✘":
            for j in (2, 6):
                sh.cell(r, j).fill = red
        elif lv == "⚠":
            for j in (2, 6):
                sh.cell(r, j).fill = yellow
    if not model["anomalies"]:
        sh.cell(2, 1, "—")
        sh.cell(2, 3, "没有异常")

    sh = table_sheet(wb, "调拨单",
                     ["调拨号", "调拨日", "资产号", "资产名称", "原值(元)", "调拨日净值(元)",
                      "调出部门", "调入部门", "调出人", "调入人", "审批人",
                      "调出方签字", "调入方签字", "资产管理员", "备注"],
                     [], [12, 11, 11, 22, 11, 13, 10, 10, 9, 9, 9, 12, 12, 12, 22],
                     money_cols=(5, 6), date_cols=(2,), center_cols=(1, 3))
    for r, d in enumerate(sorted(model["transfers"], key=lambda x: (x["date"] or date(2100, 1, 1), x["tno"])), 2):
        vals = [d["tno"], d["date"], d["asset_no"], d["name"], d["cost"],
                d["dep"]["net"] if d["dep"] else None, d["from_dept"], d["to_dept"],
                d["from_user"], d["to_user"], d["approver"], "", "", "",
                "异常单，核对后再签" if not d["ok"] else "核对无误后签字，一式两份"]
        for j, v in enumerate(vals, 1):
            sh.cell(r, j, v)
    if not model["transfers"]:
        sh.cell(2, 1, "—")
        sh.cell(2, 4, "没有调拨单")

    wb.save(str(out))


# ---------- 命令 ----------

def pick_sheet(sheets, kind, skip=None):
    best = None
    for name, rows in sheets:
        if skip is not None and name == skip:
            continue
        hrow, cols = find_header(rows, kind)
        if hrow is None:
            continue
        sc = score_asset(cols) if kind == "asset" else score_transfer(cols)
        if kind == "transfer" and not ("asset" in cols and "from_dept" in cols and "to_dept" in cols):
            continue
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return best


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv", ".xls")
    sheets = open_book(f)
    ak = pick_sheet(sheets, "asset")
    if ak is None or "no" not in ak[4]:
        raise hk.UserError("没认出资产台账：表头至少要有 资产号 和 原值 两列，表头放在前几行，别合并单元格")
    _, asset_sheet, arows, ahrow, acols = ak
    assets, assets_dup = parse_assets(arows, ahrow, acols)
    if not assets:
        raise hk.UserError("资产台账表头认出来了，但一行资产也没读到")

    if getattr(a, "transfers", None):
        tf = hk.need_file(a.transfers, ".xlsx", ".xlsm", ".csv", ".xls")
        tk = pick_sheet(open_book(tf), "transfer")
        if tk is None:
            raise hk.UserError("--transfers 这个文件里没认出调拨单：表头要有 资产号、调出部门、调入部门、调拨日")
    else:
        tk = pick_sheet(sheets, "transfer", skip=asset_sheet)
        if tk is None:
            raise hk.UserError("没认出调拨单：同一个 Excel 里要有第二张表"
                               "（表头：调拨号、资产号、调出部门、调入部门、调拨日、审批人），"
                               "或者用 --transfers 指定调拨单文件")
    _, trans_sheet, trows, throw, tcols = tk
    transfers = parse_transfers(trows, throw, tcols)
    if not transfers:
        raise hk.UserError("调拨单表头认出来了，但一张单也没读到")
    model = compute(assets, transfers)
    aprob = validate_assets(assets, assets_dup)
    return f, asset_sheet, trans_sheet, assets, transfers, model, aprob, acols, tcols


def cmd_ledger(a):
    f, asset_sheet, trans_sheet, assets, transfers, model, aprob, acols, tcols = load(a)
    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "资产调拨台账.xlsx")

    meta = [f"数据来源：{f.name}（台账「{asset_sheet}」、调拨单「{trans_sheet}」）；"
            f"台账 {len(assets)} 项资产。"]
    ledger_xlsx(xls, model, meta)

    bad = [x for x in model["anomalies"] if x[0] == "✘"]
    warn = [x for x in model["anomalies"] if x[0] == "⚠"]
    print(f"读表：{f.name}（台账「{asset_sheet}」、调拨单「{trans_sheet}」）　"
          f"资产 {len(assets)} 项　调拨单 {len(transfers)} 笔")
    print("认出台账列：" + "、".join(ASSET_NAME[r] for r in ASSET_ORDER if r in acols))
    print("认出调拨列：" + "、".join(TRANSFER_NAME[r] for r in TRANSFER_ORDER if r in tcols))

    print(f"\n一、折旧衔接（调拨 {len(transfers)} 笔）")
    rows = []
    for d in sorted(model["transfers"], key=lambda x: (x["date"] or date(2100, 1, 1), x["tno"])):
        dep = d["dep"]
        rows.append([d["asset_no"], d["name"][:12], d["from_dept"], d["to_dept"], fmt_d(d["date"]),
                     money(d["cost"]), money(dep["acc"]) if dep else "—",
                     money(dep["net"]) if dep else "—",
                     dep["rem"] if dep else "", money(dep["monthly"]) if dep else "—",
                     money(dep["annual"]) if dep else "—"])
    if rows:
        print_table(["资产号", "名称", "调出", "调入", "调拨日", "原值", "累计折旧", "净值", "剩余月", "月折旧", "年折旧"],
                    rows)
    else:
        print("  没有调拨单。")

    print(f"\n二、按部门（调拨量、原值）")
    rows = [[x["name"], x["out_n"], money(x["out_cost"]), x["in_n"], money(x["in_cost"]),
             x["in_n"] - x["out_n"], x["bad_n"]] for x in model["depts"]]
    if rows:
        print_table(["部门", "调出笔", "调出原值", "调入笔", "调入原值", "净调入", "异常"], rows)
    else:
        print("  没有部门数据。")

    print(f"\n三、按类别")
    rows = [[x["name"], x["n"], money(x["cost"]), money(x["net"]), x["bad_n"]] for x in model["cats"]]
    if rows:
        print_table(["类别", "笔数", "原值合计", "净值合计", "异常"], rows)

    print(f"\n四、校验（通过 {model['ok_n']} 笔、异常 {model['bad_n']} 笔；✘ {len(bad)} 条、"
          f"⚠ {len(warn)} 条）")
    if model["anomalies"]:
        for i, (lv, d, what, fix) in enumerate(model["anomalies"][:14], 1):
            print(f"  {i}. {lv} {d['tno'] or '（没写调拨号）'} {d['asset_no']}　{what}")
        rest = len(model["anomalies"]) - 14
        if rest > 0:
            print(f"  （还有 {rest} 条，见「异常清单」）")
        if bad:
            print("  先处理 ✘：资产号不存在、调出部门不符、缺审批人、重复调拨，这些不解决台账就不可信。")
    else:
        print("  没有异常。")

    print("\n已生成：")
    print(f"  {xls}")
    print("    6 张表：调拨台账、折旧衔接、按部门、按类别、异常清单、调拨单（可打印签字）")
    print("\n调拨后由调入部门按剩余月数继续提折旧；月折旧四舍五入到分，尾差由财务最后一期调整。")
    return 0


def cmd_check(a):
    ok = selftest()
    if getattr(a, "file", None):
        print()
        try:
            f, asset_sheet, trans_sheet, assets, transfers, model, aprob, acols, tcols = load(a)
        except hk.UserError as e:
            print(f"✘ 表读不了：{e}")
            return 2
        bad = [x for x in model["anomalies"] if x[0] == "✘"]
        warn = [x for x in model["anomalies"] if x[0] == "⚠"]
        info = [x for x in model["anomalies"] if x[0] == "·"]
        print(f"调拨数据检查：{f.name}（台账「{asset_sheet}」、调拨单「{trans_sheet}」）　"
              f"资产 {len(assets)} 项　调拨单 {len(transfers)} 笔")
        print("认出台账列：" + "、".join(ASSET_NAME[r] for r in ASSET_ORDER if r in acols))
        print("认出调拨列：" + "、".join(TRANSFER_NAME[r] for r in TRANSFER_ORDER if r in tcols))
        print()

        def dump(items_, tag, head):
            if not items_:
                print(f"{tag} {head}（0）")
                return
            print(f"{tag} {head}（{len(items_)}）")
            for i, (lv, d, what, fix) in enumerate(items_, 1):
                print(f"  {i}. {d['tno'] or '（没写调拨号）'} {d['asset_no']}（第 {d['row']} 行）　{what}")
                print(f"     怎么改：{fix}")

        dump(bad, "✘", "必须改：不改的话折旧衔接和部门汇总都不可信")
        print()
        dump(warn, "⚠", "留意：部门、日期或台账数据对不上")
        print()
        dump(info, "·", "看情况：台账净值和算出来的净值不一致时，以财务账为准")

        print()
        if aprob:
            print(f"台账本身：{len(aprob)} 条")
            for i, (lv, no, rn, what, fix) in enumerate(aprob, 1):
                print(f"  {i}. {lv} {no}（第 {rn} 行）　{what}")
                print(f"     怎么改：{fix}")
        else:
            print("台账本身：没发现问题。")
        print(f"\n合计：{len(transfers)} 笔调拨，✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
        if bad:
            print("先把 ✘ 改掉，再跑 ledger。")
        else:
            print("✘ 没有；可以跑 ledger 出调拨台账和调拨单。")
    return 0 if ok else 2


def _assert(cond, label, fails):
    print(f"  {'✓' if cond else '✗'} {label}")
    if not cond:
        fails.append(label)
    return bool(cond)


def _asset(no, dept, cost=10000.0, buy=date(2023, 1, 1), life=5.0, name="笔记本电脑",
           category="电子设备", net=None, residual=0.0):
    return {"row": 1, "no": no, "name": name, "category": category, "dept": dept, "user": "",
            "cost": cost, "buy": buy, "life": life, "residual": residual,
            "net_ledger": net, "model": "", "note": ""}


def _tr(tno, asset, frm, to, day, approver="赵敏", from_user="张伟", to_user="李强"):
    return {"row": 1, "tno": tno, "asset_no": asset, "from_dept": frm, "to_dept": to,
            "from_user": from_user, "to_user": to_user, "approver": approver,
            "reason": "", "note": "", "date": day, "bad": []}


def selftest():
    print("内置自检：用固定的几组小例子验算（不看你的表）")
    fails = []
    D = date

    print("① 直线法折旧：原值 10000、5 年、无残值、已用 2 年")
    assets = {"A-1001": _asset("A-1001", "A", net=6000.0)}
    trs = [_tr("DB-001", "A-1001", "A", "B", D(2025, 1, 1))]
    m = compute(assets, trs)
    dep = m["transfers"][0]["dep"]
    _assert(dep["used"] == 24 and dep["acc"] == 4000.0 and dep["net"] == 6000.0,
            "累计折旧 4000.00、净值 6000.00", fails)
    _assert(dep["rem"] == 36, "剩余 36 个月（3 年）", fails)
    _assert(dep["monthly"] == 166.67 and dep["annual"] == 2000.0,
            "调拨后每月 166.67 元、每年 2000.00 元（6000 ÷ 36）", fails)

    print("② 三笔调拨：部门汇总与校验")
    assets = {f"A-100{i}": _asset(f"A-100{i}", "A", net=6000.0) for i in (1, 2, 3)}
    trs = [_tr("DB-001", "A-1001", "A", "B", D(2025, 1, 1)),
           _tr("DB-002", "A-1002", "A", "C", D(2025, 1, 1), approver=""),
           _tr("DB-003", "A-1003", "B", "D", D(2025, 1, 1))]
    m = compute(assets, trs)
    dp = {x["name"]: x for x in m["depts"]}
    _assert(dp["A"]["out_n"] == 2 and dp["A"]["out_cost"] == 20000.0,
            "调出 A 部门 2 笔、原值 20000.00", fails)
    _assert(dp["B"]["in_n"] == 1 and dp["B"]["in_cost"] == 10000.0,
            "调入 B 部门 1 笔、原值 10000.00", fails)
    _assert(dp["B"]["out_n"] == 1 and dp["C"]["in_n"] == 1 and dp["D"]["in_n"] == 1,
            "B 调出 1 笔、C 和 D 各调入 1 笔", fails)
    t2 = m["transfers"][1]
    _assert(any("缺审批人" in w for _, w, _ in t2["issues"]) and not t2["ok"],
            "DB-002 缺审批人 → 列异常", fails)
    t3 = m["transfers"][2]
    _assert(any("账面调出部门是「A」" in w for _, w, _ in t3["issues"]) and not t3["ok"],
            "DB-003 账面部门 A、调拨单写 B → 列异常", fails)
    _assert(m["transfers"][0]["ok"], "DB-001 审批齐全、部门一致 → 通过", fails)
    _assert(m["ok_n"] == 1 and m["bad_n"] == 2, "3 笔里通过 1 笔、异常 2 笔", fails)

    print("③ 资产号不存在")
    assets = {"A-1001": _asset("A-1001", "A")}
    m = compute(assets, [_tr("DB-009", "A-9999", "A", "B", D(2025, 1, 1))])
    _assert(any("不存在" in w for _, w, _ in m["transfers"][0]["issues"]) and not m["transfers"][0]["ok"],
            "A-9999 不在台账里 → 报「资产不存在」", fails)

    print("④ 同一资产同日两条调拨单")
    assets = {"A-1001": _asset("A-1001", "A")}
    m = compute(assets, [_tr("DB-011", "A-1001", "A", "B", D(2025, 3, 1)),
                         _tr("DB-012", "A-1001", "A", "C", D(2025, 3, 1))])
    _assert(all(d["dup"] for d in m["transfers"]) and m["bad_n"] == 2,
            "A-1001 同一天两张调拨单 → 都标「重复调拨」", fails)
    m = compute(assets, [_tr("DB-013", "A-1001", "A", "B", D(2025, 3, 1)),
                         _tr("DB-014", "A-1001", "A", "C", D(2025, 3, 2))])
    _assert(not any(d["dup"] for d in m["transfers"]), "隔一天的两张单不算重复调拨", fails)

    print("⑤ 月数按整月算、折旧提足封顶")
    assets = {"A-2001": _asset("A-2001", "A", buy=D(2023, 1, 15))}
    m = compute(assets, [_tr("DB-021", "A-2001", "A", "B", D(2025, 1, 10))])
    dep = m["transfers"][0]["dep"]
    _assert(dep["used"] == 23 and dep["acc"] == 3833.33 and dep["net"] == 6166.67,
            "2023-01-15 购入、2025-01-10 调拨 → 已提 23 个月、折旧 3833.33、净值 6166.67", fails)
    assets = {"A-2002": _asset("A-2002", "A", buy=D(2015, 1, 1))}
    m = compute(assets, [_tr("DB-022", "A-2002", "A", "B", D(2025, 1, 1))])
    dep = m["transfers"][0]["dep"]
    _assert(dep["used"] == 60 and dep["acc"] == 10000.0 and dep["net"] == 0.0
            and dep["rem"] == 0 and dep["monthly"] == 0.0,
            "用满 5 年才调拨 → 折旧提足 10000、净值 0、剩余 0 个月、月折旧 0", fails)

    print("⑥ 按类别汇总")
    assets = {"A-1001": _asset("A-1001", "A", category="电子设备"),
              "A-1002": _asset("A-1002", "A", category="办公家具")}
    m = compute(assets, [_tr("DB-031", "A-1001", "A", "B", D(2025, 1, 1)),
                         _tr("DB-032", "A-1002", "A", "B", D(2025, 1, 1))])
    cs = {x["name"]: x for x in m["cats"]}
    _assert(cs["电子设备"]["n"] == 1 and cs["电子设备"]["cost"] == 10000.0
            and cs["办公家具"]["net"] == 6000.0,
            "电子设备 1 笔 10000、办公家具净值 6000", fails)

    print(f"\n自检结果：{len(fails)} 项不通过" if fails else "\n自检结果：全部通过")
    return not fails


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    # 资产号, 名称, 类别, 原部门, 原使用人, 原值, 购入日, 年限, 净值
    assets = [
        ("A-1001", "笔记本电脑 ThinkPad T14", "电子设备", "行政部", "张伟", 10000, date(2023, 1, 1), 5, 6000),
        ("A-1002", "激光打印机", "电子设备", "行政部", "李娜", 10000, date(2023, 1, 1), 5, 6000),
        ("A-1003", "投影仪", "电子设备", "行政部", "王强", 10000, date(2023, 1, 1), 5, 6000),
        ("A-1004", "办公桌（1.4 米）", "办公家具", "市场部", "陈静", 3200, date(2022, 6, 1), 10, 2400),
        ("A-1005", "会议桌", "办公家具", "市场部", "陈静", 8000, date(2022, 6, 1), 10, 6000),
        ("A-1006", "服务器", "电子设备", "信息部", "刘洋", 48000, date(2021, 3, 1), 5, 9600),
        ("A-1007", "空调", "电器", "行政部", "周敏", 6000, date(2024, 1, 1), 8, 5250),
        ("A-1008", "复印机", "电子设备", "行政部", "周敏", 12000, date(2024, 1, 1), 5, 9600),
    ]
    # 调拨号, 资产号, 调出, 调入, 调出人, 调入人, 调拨日, 审批人, 原因
    transfers = [
        ("DB-001", "A-1001", "行政部", "市场部", "张伟", "陈静", date(2025, 1, 1), "赵敏", "岗位调整"),
        ("DB-002", "A-1002", "行政部", "市场部", "李娜", "陈静", date(2025, 1, 1), "", "部门借用"),
        ("DB-003", "A-1003", "市场部", "信息部", "陈静", "刘洋", date(2025, 2, 1), "赵敏", "会议室设备"),
        ("DB-004", "A-1004", "市场部", "行政部", "陈静", "周敏", date(2025, 3, 1), "赵敏", "旧家具调配"),
        ("DB-005", "A-1005", "市场部", "行政部", "陈静", "周敏", date(2025, 3, 1), "赵敏", "旧家具调配"),
        ("DB-006", "A-1006", "信息部", "信息部", "刘洋", "刘洋", date(2025, 4, 1), "赵敏", "机房搬迁"),
        ("DB-007", "A-1007", "行政部", "市场部", "周敏", "陈静", date(2025, 4, 1), "", "新办公室配置"),
        # 故意留的问题
        ("DB-008", "A-1001", "行政部", "信息部", "张伟", "刘洋", date(2025, 1, 1), "赵敏", "重复登记"),
        ("DB-009", "A-9999", "行政部", "市场部", "周敏", "陈静", date(2025, 5, 1), "赵敏", "资产号写错"),
        ("DB-010", "A-1008", "市场部", "行政部", "陈静", "周敏", date(2025, 6, 1), "赵敏", "调出部门写错"),
        ("DB-011", "A-1004", "行政部", "信息部", "周敏", "刘洋", date(2025, 7, 1), "", ""),
    ]

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "资产调拨.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "资产调拨.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "资产台账"
    ws["A1"] = "示例资产台账（资产号、人名都是编的，只用来试 check / ledger）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["资产号", "资产名称", "类别", "原部门", "原使用人", "原值（元）", "购入日",
            "折旧年限", "净值（元）"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(assets, 3):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 7:
                c.number_format = "yyyy-mm-dd"
            elif j in (6, 9):
                c.number_format = "#,##0.00"
    for j, w in enumerate([10, 26, 10, 10, 10, 12, 12, 9, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "C3"

    ws2 = wb.create_sheet("调拨单")
    head2 = ["调拨号", "资产号", "调出部门", "调入部门", "调出人", "调入人", "调拨日", "审批人", "原因"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(transfers, 2):
        for j, v in enumerate(r, 1):
            c = ws2.cell(i, j, v)
            if j == 7:
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([10, 10, 10, 10, 9, 9, 11, 9, 16], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A2"
    wb.save(str(out))

    print(f"已存：{out}（两张表：资产台账、调拨单）")
    print(f"台账 {len(assets)} 项资产，调拨单 {len(transfers)} 笔，故意留了这些问题：")
    print("  1. DB-001 和 DB-008 都是 A-1001、都是 2025-01-01（重复调拨）")
    print("  2. DB-002 缺审批人")
    print("  3. DB-003：A-1003 台账在行政部，调拨单写调出市场部（部门不符）")
    print("  4. DB-007 缺审批人")
    print("  5. DB-009 的 A-9999 台账里没有")
    print("  6. DB-010：A-1008 台账在行政部，调拨单写调出市场部（部门不符）")
    print("  7. DB-011 缺审批人、没写原因（A-1004 前面已经调到行政部，这笔调出行政部，部门是对得上的）")
    print("  另：DB-006 调出调入都是信息部（同部门调拨），会提示核实。")
    print("  正常单：DB-004、DB-005、DB-006（DB-001 因为和 DB-008 同日同资产，也会标重复调拨）。")
    print("\n接着跑：check 资产调拨.xlsx　和　ledger 资产调拨.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读资产台账和调拨单、能写调拨台账 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("本技能只用标准库和 openpyxl，不需要 Word，也不用装别的包。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="at.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("ledger", help="出调拨台账 Excel（6 张表，含折旧衔接和调拨单）")
    c.add_argument("file")
    c.add_argument("--transfers", help="调拨单在单独的文件里时指定它")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="内置自检（不算你的表）；带上文件时再查这个表的数据质量")
    c.add_argument("file", nargs="?")
    c.add_argument("--transfers", help="调拨单在单独的文件里时指定它")
    c = s.add_parser("sample", help="造一份示例资产台账 + 调拨单（故意留了 7 处问题）")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
