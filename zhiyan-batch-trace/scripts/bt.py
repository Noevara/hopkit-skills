"""批次追溯：读投料记录（成品批次、成品名称、原料批次、原料名称、用量、生产日期）和出货记录
（成品批次、客户、数量、发货日期），建原料批次 → 成品批次 → 客户的链路，支持正向、反向和
召回范围查询，查出链断点，出链路表 Excel、召回清单 Markdown 和溯源图 HTML。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import difflib
import html
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

DISCLAIM = ("追溯范围只按投料记录和出货记录里的批次号算：批次号写错、换批不换号、拼批或分装没有记录，"
            "都会让链路不准。召回是对外动作，发通知、下架、封存前要让质量负责人确认，"
            "并按公司的召回程序和监管要求执行。")

ALIASES_MAT = {
    "fg": ("成品批次", "成品批次号", "成品批号", "产品批次", "产品批号", "生产批次", "成品生产批次", "批次号"),
    "fgname": ("成品名称", "产品名称", "成品品名", "产品品名", "品名", "成品"),
    "rm": ("原料批次", "原料批次号", "原料批号", "物料批次", "物料批次号", "物料批号",
           "原材料批次", "原材料批号", "原料"),
    "rmname": ("原料名称", "物料名称", "原材料名称", "原料品名", "物料品名", "物料"),
    "qty": ("投料量", "用量", "领用量", "消耗量", "使用量", "投料数量", "数量"),
    "pdate": ("生产日期", "投产日期", "生产时间", "加工日期", "生产日", "日期"),
    "supplier": ("原料供应商", "供应商", "供货商", "厂商"),
}

ALIASES_SHIP = {
    "fg": ("成品批次", "成品批次号", "成品批号", "产品批次", "产品批号", "生产批次", "批次号"),
    "fgname": ("成品名称", "产品名称", "成品品名", "产品品名", "品名"),
    "customer": ("客户名称", "客户", "收货客户", "收货单位", "购货单位", "经销商", "客户名", "买方"),
    "qty": ("出货数量", "发货数量", "销售数量", "数量", "件数", "箱数", "重量"),
    "sdate": ("发货日期", "出货日期", "出库日期", "销售日期", "发运日期", "日期"),
}

MAT_ORDER = ["fg", "fgname", "rm", "rmname", "qty", "pdate", "supplier"]
SHIP_ORDER = ["fg", "fgname", "customer", "qty", "sdate"]

MAT_NAME = {"fg": "成品批次", "fgname": "成品名称", "rm": "原料批次", "rmname": "原料名称",
            "qty": "用量", "pdate": "生产日期", "supplier": "供应商"}
SHIP_NAME = {"fg": "成品批次", "fgname": "成品名称", "customer": "客户", "qty": "数量",
             "sdate": "发货日期"}

TOTAL_WORDS = ("合计", "小计", "总计", "累计")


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
        for a in aliases[role]:
            hit = False
            for i, h in enumerate(hs):
                if i in used or not h:
                    continue
                if h == norm(a):
                    found[role] = i
                    used.add(i)
                    hit = True
                    break
            if hit:
                break
    cand = []
    for ri, role in enumerate(order):
        if role in found:
            continue
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            hit = [a for a in aliases[role] if norm(a) and norm(a) in h]
            if hit:
                cand.append((-max(len(norm(a)) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def find_header(rows, aliases, order, kind):
    best = (-1e9, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        if kind == "mat":
            if not ({"fg", "rm"} <= set(cols)):
                continue
            sc = 3 + 3 + (1 if "qty" in cols else 0) + (1 if "pdate" in cols else 0) \
                + (1 if "fgname" in cols else 0) + (1 if "rmname" in cols else 0)
        else:
            if not ({"fg", "customer"} <= set(cols)):
                continue
            sc = 3 + 3 + (2 if "qty" in cols else 0) + (1 if "sdate" in cols else 0) \
                + (1 if "fgname" in cols else 0)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2]


def read_sheets(f):
    if f.suffix.lower() == ".xls":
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
            if len(rows) > 50000:
                rows = rows[:50000]
            out.append((name, rows))
        return out
    finally:
        wb.close()


# ---------- 日期和数字 ----------

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
EXCEL_EPOCH = date(1899, 12, 30)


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


def to_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "").replace("，", "").replace(" ", "").replace("　", "")
    if not s or s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--"):
        return None
    s = s.replace("kg", "").replace("KG", "").replace("千克", "").replace("公斤", "")
    s = s.replace("箱", "").replace("件", "").replace("个", "")
    m = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)", s)
    return float(m.group(1)) if m else None


def fmt_d(d):
    return "" if d is None else d.isoformat()


def num(x):
    return "" if x is None else (f"{x:g}" if isinstance(x, float) else str(x))


def key_of(s):
    """批次号统一比较：去空白、转大写；显示仍用第一次出现的原文"""
    return re.sub(r"[\s　]+", "", str(s or "")).upper()


def disp(s):
    return re.sub(r"\s+", " ", str(s or "")).strip()


# ---------- 解析 ----------

def parse_mat(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        fg = disp(g("fg"))
        rm = disp(g("rm"))
        if re.sub(r"[\s　]+", "", fg or rm) in TOTAL_WORDS:
            continue
        rec = {"row": i + 1, "fg": fg, "fgname": disp(g("fgname")), "rm": rm,
               "rmname": disp(g("rmname")), "supplier": disp(g("supplier")),
               "qty": to_num(g("qty")), "qty_raw": g("qty"),
               "pdate": parse_date(g("pdate")), "pdate_raw": g("pdate"), "bad": []}
        if str(g("qty") if g("qty") is not None else "").strip() and rec["qty"] is None:
            rec["bad"].append(("qty", str(rec["qty_raw"]).strip()))
        if str(g("pdate") if g("pdate") is not None else "").strip() and rec["pdate"] is None:
            rec["bad"].append(("pdate", str(rec["pdate_raw"]).strip()))
        if not fg and not rm and rec["qty"] is None:
            continue
        out.append(rec)
    return out


def parse_ship(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        fg = disp(g("fg"))
        cust = disp(g("customer"))
        if re.sub(r"[\s　]+", "", fg or cust) in TOTAL_WORDS:
            continue
        rec = {"row": i + 1, "fg": fg, "fgname": disp(g("fgname")), "customer": cust,
               "qty": to_num(g("qty")), "qty_raw": g("qty"),
               "sdate": parse_date(g("sdate")), "sdate_raw": g("sdate"), "bad": []}
        if str(g("qty") if g("qty") is not None else "").strip() and rec["qty"] is None:
            rec["bad"].append(("qty", str(rec["qty_raw"]).strip()))
        if str(g("sdate") if g("sdate") is not None else "").strip() and rec["sdate"] is None:
            rec["bad"].append(("sdate", str(rec["sdate_raw"]).strip()))
        if not fg and not cust and rec["qty"] is None:
            continue
        out.append(rec)
    return out


def pick_sheet(sheets, kind, only=None, skip=None):
    best = None
    for name, rows in sheets:
        if only and name != only:
            continue
        if skip and name == skip:
            continue
        hrow, cols = find_header(rows, ALIASES_MAT if kind == "mat" else ALIASES_SHIP,
                                 MAT_ORDER if kind == "mat" else SHIP_ORDER, kind)
        if hrow is None:
            continue
        sc = len(cols)
        if best is None or sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    return None if best is None else best[1:]


def build_model(mat_recs, ship_recs):
    raw, fg = {}, {}

    def add_name(d, name):
        if name:
            d["names"].add(name)

    for r in mat_recs:
        fk, rk = key_of(r["fg"]), key_of(r["rm"])
        if not fk or not rk:
            continue
        f = fg.setdefault(fk, {"key": fk, "batch": r["fg"], "names": set(), "pdates": set(),
                               "rows": [], "inputs": {}, "shipments": []})
        add_name(f, r["fgname"])
        f["rows"].append(r["row"])
        if r["pdate"]:
            f["pdates"].add(r["pdate"])
        f["inputs"][rk] = f["inputs"].get(rk, 0.0) + (r["qty"] or 0.0)
        m = raw.setdefault(rk, {"key": rk, "batch": r["rm"], "names": set(), "fgs": set(),
                                "rows": [], "suppliers": set(), "uses": 0, "qty": 0.0})
        add_name(m, r["rmname"])
        if r["supplier"]:
            m["suppliers"].add(r["supplier"])
        m["rows"].append(r["row"])
        m["fgs"].add(fk)
        m["uses"] += 1
        m["qty"] += r["qty"] or 0.0

    for s in ship_recs:
        fk = key_of(s["fg"])
        if not fk:
            continue
        rec = dict(s)
        f = fg.get(fk)
        if f is None:
            continue
        f["shipments"].append(rec)

    return {"mat": mat_recs, "ships": ship_recs, "raw": raw, "fg": fg}


def resolve(model, q, kind):
    pool = model["raw"] if kind == "rm" else model["fg"]
    k = key_of(q)
    if k in pool:
        return k
    cands = [x for x in pool if k and k in x]
    if len(cands) == 1:
        return cands[0]
    if len(cands) > 1:
        names = "、".join(pool[x]["batch"] for x in cands[:6])
        raise hk.UserError(f"「{q}」对上了多个批次：{names}；把批次号写全")
    close = difflib.get_close_matches(k, list(pool), n=3, cutoff=0.5)
    if close:
        names = "、".join(pool[x]["batch"] for x in close)
        raise hk.UserError(f"没有「{q}」这个批次；是不是：{names}")
    raise hk.UserError(f"没有「{q}」这个{'原料' if kind == 'rm' else '成品'}批次："
                       f"表里一共有 {len(pool)} 个，先跑 check 看看批次号有没有写错")


# ---------- 查询 ----------

def fg_dates(f):
    if not f["pdates"]:
        return ""
    return "、".join(d.isoformat() for d in sorted(f["pdates"]))


def fg_qty(f):
    return sum(s["qty"] or 0 for s in f["shipments"])


def fg_customers(f):
    out = []
    for s in sorted(f["shipments"], key=lambda x: (x["sdate"] or date.max, x["customer"])):
        if s["customer"] and s["customer"] not in out:
            out.append(s["customer"])
    return out


def sorted_fgs(model, keys):
    return sorted(keys, key=lambda k: (min(model["fg"][k]["pdates"]) if model["fg"][k]["pdates"]
                                       else date.max, model["fg"][k]["batch"]))


def forward_rows(model, rk):
    m = model["raw"][rk]
    rows = []
    for fk in sorted_fgs(model, m["fgs"]):
        f = model["fg"][fk]
        rows.append({"raw": m, "fg": f, "qty": f["inputs"].get(rk)})
    return rows


def backward_rows(model, fk):
    f = model["fg"][fk]
    rows = []
    for rk in sorted(f["inputs"], key=lambda x: model["raw"][x]["batch"]):
        rows.append({"raw": model["raw"][rk], "fg": f, "qty": f["inputs"][rk]})
    return rows


def recall_lines(model, rk):
    out = []
    for row in forward_rows(model, rk):
        f = row["fg"]
        if f["shipments"]:
            for s in sorted(f["shipments"], key=lambda x: (x["sdate"] or date.max, x["customer"])):
                out.append({"raw": row["raw"], "fg": f, "customer": s["customer"],
                            "qty": s["qty"], "date": s["sdate"], "priority": "高",
                            "note": "已出货"})
        else:
            out.append({"raw": row["raw"], "fg": f, "customer": "", "qty": None,
                        "date": None, "priority": "中", "note": "未出货，在库/在途"})
    return out


def recall_summary(model, rk):
    rows = forward_rows(model, rk)
    lines = recall_lines(model, rk)
    shipped = sum(x["qty"] or 0 for x in lines)
    custs = sorted({x["customer"] for x in lines if x["customer"]})
    high = sum(1 for x in lines if x["priority"] == "高")
    return {"rows": rows, "lines": lines, "shipped": shipped, "customers": custs,
            "n_fg": len(rows), "n_ship_lines": high,
            "priority": "高" if high else ("中" if rows else "低")}


def find_breaks(model):
    out = []
    for fk, f in model["fg"].items():
        if f["rows"] and not f["pdates"]:
            out.append({"type": "投料缺生产日期", "fg": f, "row": f["rows"][0],
                        "what": "投料里有这个成品批次，但生产日期全空：没法按日期圈定生产和出货窗口",
                        "fix": "补上生产日期；同一天投料的几行写同一个日期"})
    seen = set()
    for s in model["ships"]:
        fk = key_of(s["fg"])
        if not fk or fk in model["fg"] or fk in seen:
            continue
        seen.add(fk)
        out.append({"type": "出货缺投料记录", "fg": {"key": fk, "batch": s["fg"],
                                                  "names": {s["fgname"]} if s["fgname"] else set(),
                                                  "pdates": set(), "shipments": [s]},
                    "row": s["row"],
                    "what": f"出货记录里有 {s['fg']}，投料记录里找不到这个成品批次：原料来源不明",
                    "fix": "核对批次号是不是写错（大小写、横杠、年份）；确实是漏记的，补投料记录再追溯"})
    return out


def validate(model):
    prob = []
    mat, ships = model["mat"], model["ships"]
    raw, fg = model["raw"], model["fg"]

    def add(lv, where, row, what, fix):
        prob.append((lv, where, row, what, fix))

    fg_names, rm_names = {}, {}
    for r in mat:
        if r["fg"]:
            fg_names.setdefault(key_of(r["fg"]), []).append(r)
        if r["rm"]:
            rm_names.setdefault(key_of(r["rm"]), []).append(r)

    for r in mat:
        if not r["fg"]:
            add("✘", "投料", r["row"], "成品批次为空", "每一行投料都要有成品批次号；没有批次号就没法往下追到客户")
        if not r["rm"]:
            add("✘", "投料", r["row"], "原料批次为空", "每一行投料都要有原料批次号；原料没批次号，这批货出了问题圈不出来")
        for field, raw_v in r["bad"]:
            if field == "qty":
                add("✘", "投料", r["row"], f"用量不是数字：{raw_v}", "只填数字，不要写单位；没有用量的留空")
            else:
                add("✘", "投料", r["row"], f"生产日期认不出：{raw_v}",
                    "改成 2026-12-01 这样（也认 2026/12/1、2026年12月1日、20261201 和 Excel 日期格式）")
        if r["qty"] is not None and r["qty"] < 0:
            add("✘", "投料", r["row"], f"用量是负数：{num(r['qty'])}", "用量不能是负数；退料单独记，别冲成负用量")
        elif r["qty"] == 0:
            add("⚠", "投料", r["row"], "用量是 0", "确认是不是真的没用这个原料；没用就别记这一行，不然会多出一条链路")
        if r["fg"] and r["rm"] and (r["qty"] or 0) > 0:
            f = fg.get(key_of(r["fg"]))
            if f and f["pdates"] and r["pdate"] and r["pdate"] not in f["pdates"]:
                add("⚠", "投料", r["row"],
                    f"同一成品批次 {r['fg']} 出现了两个生产日期：{fmt_d(r['pdate'])} 和 "
                    f"{'、'.join(fmt_d(d) for d in sorted(f['pdates']))}",
                    "一个成品批次只能有一个生产日期：核对是不是批次号重复用了，或者日期写错")

    miss = {}
    for r in mat:
        if r["fg"] and not r["pdate"] and str(r["pdate_raw"] or "").strip() == "":
            miss.setdefault(key_of(r["fg"]), []).append(r)
    for k, rows in miss.items():
        has_date = fg.get(k, {}).get("pdates")
        rows_txt = "、".join(str(x["row"]) for x in rows)
        if has_date:
            add("⚠", "投料", rows[0]["row"],
                f"成品批次 {rows[0]['fg']} 有 {len(rows)} 行没写生产日期（第 {rows_txt} 行）",
                "同一批次的生产日期要写全；缺行会让按日期圈定的召回窗口不准")
        else:
            add("⚠", "投料", rows[0]["row"],
                f"成品批次 {rows[0]['fg']} 的生产日期全空（第 {rows_txt} 行）",
                "补上生产日期；没有日期的成品批次会列进链断点")

    for k, rows in fg_names.items():
        names = {x["fgname"] for x in rows if x["fgname"]}
        if len(names) > 1:
            add("✘", "投料", rows[0]["row"],
                f"同一成品批次 {rows[0]['fg']} 有两个名称：{'、'.join(sorted(names))}",
                "一个批次只能对应一个产品名称：名称写错或者批次号重复用了，改对再追溯")
    for k, rows in rm_names.items():
        names = {x["rmname"] for x in rows if x["rmname"]}
        if len(names) > 1:
            add("⚠", "投料", rows[0]["row"],
                f"同一原料批次 {rows[0]['rm']} 有两个名称：{'、'.join(sorted(names))}",
                "确认是同一原料还是批次号写重了；名称不同会让召回范围说不清")

    # 完全重复的投料行
    groups = {}
    for r in mat:
        if not r["fg"] or not r["rm"]:
            continue
        k = (key_of(r["fg"]), key_of(r["rm"]), r["qty"], r["pdate"])
        groups.setdefault(k, []).append(r)
    for k, rows in groups.items():
        if len(rows) > 1:
            add("⚠", "投料", rows[1]["row"],
                f"有两行完全一样（成品 {rows[0]['fg']}、原料 {rows[0]['rm']}、第 "
                f"{'、'.join(str(x['row']) for x in rows)} 行）",
                "确认是不是重复录入；重复会让用量翻倍，追溯时看起来用了两倍的料")

    seen_ship = {}
    for s in ships:
        if not s["fg"]:
            add("✘", "出货", s["row"], "成品批次为空", "补上成品批次号，否则不知道发的是哪批货")
        if not s["customer"]:
            add("⚠", "出货", s["row"], "客户为空", "补上客户名称；召回时要按客户通知停售")
        for field, raw_v in s["bad"]:
            if field == "qty":
                add("✘", "出货", s["row"], f"数量不是数字：{raw_v}", "只填数字，不要写单位；没有数量的留空")
            else:
                add("✘", "出货", s["row"], f"发货日期认不出：{raw_v}",
                    "改成 2026-12-03 这样（也认 2026/12/3、2026年12月3日、20261203 和 Excel 日期格式）")
        if s["qty"] is not None and s["qty"] < 0:
            add("✘", "出货", s["row"], f"数量是负数：{num(s['qty'])}", "退货单独记一张表，别在出货里冲负数")
        elif s["qty"] == 0:
            add("⚠", "出货", s["row"], "数量是 0", "确认是不是样品或赠品；0 数量的出货计入召回范围没有意义")
        if not s["sdate"] and str(s["sdate_raw"] or "").strip() == "":
            add("⚠", "出货", s["row"], "没写发货日期", "补上发货日期：召回时要按日期通知客户")
        if s["fg"] and s["customer"] and s["qty"] is not None and s["sdate"]:
            seen_ship.setdefault((key_of(s["fg"]), s["customer"], s["qty"], s["sdate"]), []).append(s)
        fk = key_of(s["fg"])
        f = fg.get(fk)
        if f and f["pdates"] and s["sdate"]:
            first = min(f["pdates"])
            if s["sdate"] < first:
                add("⚠", "出货", s["row"],
                    f"发货日期 {fmt_d(s['sdate'])} 早于生产日期 {fmt_d(first)}",
                    "核对日期：发货不可能早于生产；写错日期会让召回的时间窗口算错")
        if fk and fk not in fg:
            add("✘", "出货", s["row"],
                f"成品批次 {s['fg']} 在投料记录里没有：链断了",
                "核对批次号；确实是漏记投料的，补投料记录后再追溯")
    for k, rows in seen_ship.items():
        if len(rows) > 1:
            add("⚠", "出货", rows[1]["row"],
                f"有两行完全一样（成品 {rows[0]['fg']}、客户 {rows[0]['customer']}、第 "
                f"{'、'.join(str(x['row']) for x in rows)} 行）",
                "确认是不是重复录入；重复会让召回数量翻倍")

    # 原料批次只出现一次
    for k, m in raw.items():
        if m["uses"] == 1:
            add("⚠", "投料", m["rows"][0],
                f"原料批次 {m['batch']} 只出现一次",
                "只对应一个成品批次，追溯范围很窄，没法交叉核对：确认批次号没写错；"
                "如果是整批专用，在备注里说明")

    order = {"✘": 0, "⚠": 1, "·": 2}
    prob.sort(key=lambda p: (order[p[0]], p[2]))
    return prob


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".xls")
    sheets = read_sheets(f)
    want = getattr(a, "sheet", None)
    got = pick_sheet(sheets, "mat", only=want)
    if got is None:
        names = "、".join(n for n, _ in sheets)
        if want:
            raise hk.UserError(f"工作表「{want}」里没认出投料表：要有 成品批次 和 原料批次 两列；"
                               f"这个文件里有：{names}")
        raise hk.UserError("没认出投料表：要有 成品批次、原料批次 两列（最好还有 成品名称、原料名称、"
                           f"用量、生产日期）；这个文件里的工作表：{names}")
    mat_sheet, mat_rows, mat_hrow, mat_cols = got
    mat_recs = parse_mat(mat_rows, mat_hrow, mat_cols)

    if getattr(a, "ship", None):
        sf = hk.need_file(a.ship, ".xlsx", ".xlsm", ".xls")
        sgot = pick_sheet(read_sheets(sf), "ship")
        ship_file = sf
        if sgot is None:
            raise hk.UserError("出货记录里没认出表头：要有 成品批次、客户 两列"
                               "（最好还有 数量、发货日期）")
    else:
        sgot = pick_sheet(sheets, "ship", skip=mat_sheet)
        ship_file = f
        if sgot is None:
            raise hk.UserError("没认出出货表：用 --ship 指定出货记录文件，"
                               "或者把出货记录放在同一个 Excel 的另一张表里（要有 成品批次、客户 两列）")
    ship_sheet, ship_rows, ship_hrow, ship_cols = sgot
    ship_recs = parse_ship(ship_rows, ship_hrow, ship_cols)

    if not mat_recs:
        raise hk.UserError("表头认出来了，但一行投料也没读到：检查是不是从表头下面就开始空着")
    model = build_model(mat_recs, ship_recs)
    if not model["fg"]:
        raise hk.UserError("一个有效成品批次也没读到：成品批次和原料批次不能空着")
    model.update({"file": f, "mat_sheet": mat_sheet, "mat_cols": mat_cols,
                  "ship_file": ship_file, "ship_sheet": ship_sheet, "ship_cols": ship_cols,
                  "prob": validate(model)})
    return model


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


def tree_lines(model, focus_rm=None, focus_fg=None):
    out = []
    raws = sorted(model["raw"].values(), key=lambda m: m["batch"])
    for mi, m in enumerate(raws):
        if focus_rm and m["key"] != focus_rm:
            continue
        if focus_fg and focus_fg not in m["fgs"]:
            continue
        names = "、".join(sorted(m["names"])) or "（名称未填）"
        out.append(f"{m['batch']} {names}　投料 {m['uses']} 行 / 用量 {num(round(m['qty'], 3))}")
        fgs = sorted_fgs(model, m["fgs"])
        if focus_fg:
            fgs = [k for k in fgs if k == focus_fg]
        for fi, fk in enumerate(fgs):
            f = model["fg"][fk]
            branch = "└─" if fi == len(fgs) - 1 else "├─"
            fname = "、".join(sorted(f["names"])) or "（名称未填）"
            date_txt = fg_dates(f) or "生产日期缺失"
            q = fg_qty(f)
            tail = f"出货 {num(q)}" if f["shipments"] else "未出货"
            out.append(f"{branch} {f['batch']} {fname}（{date_txt}）　{tail}")
            pre = "   " if fi == len(fgs) - 1 else "│  "
            ss = sorted(f["shipments"], key=lambda x: (x["sdate"] or date.max, x["customer"]))
            for si, s in enumerate(ss):
                b2 = "└─" if si == len(ss) - 1 else "├─"
                out.append(f"{pre}{b2} {s['customer'] or '（客户未填）'}　{num(s['qty'])}"
                           f"　{fmt_d(s['sdate']) or '日期未填'}")
            if not ss:
                out.append(f"{pre}└─ （没有出货记录）")
    return out


# ---------- Excel ----------

def link_xlsx(out, model):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    wb = Workbook()
    breaks = find_breaks(model)
    custs = {s["customer"] for s in model["ships"] if s["customer"]}

    # 一、正向
    ws = wb.active
    ws.title = "正向"
    ws["A1"] = f"批次链路正向表（原料批次 → 成品批次 → 客户）：{model['file'].name}"
    ws["A1"].font = Font(bold=True, size=13)
    lines = [
        f"投料 {len(model['mat'])} 行、成品批次 {len(model['fg'])} 个、原料批次 {len(model['raw'])} 个；"
        f"出货 {len(model['ships'])} 行、客户 {len(custs)} 个",
        f"链断点 {len(breaks)} 处："
        + "；".join(f"{b['type']} {b['fg']['batch']}" for b in breaks) if breaks else "链断点 0 处",
    ]
    for i, t in enumerate(lines, 2):
        ws.cell(i, 1, t)
    hrow = 2 + len(lines) + 1
    head = ["原料批次", "原料名称", "成品批次", "成品名称", "生产日期", "原料用量",
            "出货数量", "客户数", "客户", "首次发货", "末次发货"]
    for j, h in enumerate(head, 1):
        c = ws.cell(hrow, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws.freeze_panes = ws.cell(hrow + 1, 1)
    for j, w in enumerate([16, 14, 16, 20, 11, 10, 10, 7, 34, 11, 11], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    r = hrow + 1
    for m in sorted(model["raw"].values(), key=lambda x: x["batch"]):
        for row in forward_rows(model, m["key"]):
            f = row["fg"]
            ss = sorted(f["shipments"], key=lambda x: (x["sdate"] or date.max, x["customer"]))
            vals = [m["batch"], "、".join(sorted(m["names"])), f["batch"],
                    "、".join(sorted(f["names"])), fg_dates(f), row["qty"], fg_qty(f),
                    len(fg_customers(f)), "、".join(fg_customers(f)),
                    ss[0]["sdate"] if ss else None, ss[-1]["sdate"] if ss else None]
            for j, v in enumerate(vals, 1):
                c = ws.cell(r, j, v)
                if j == 5:
                    c.number_format = "yyyy-mm-dd"
                elif j in (6, 7):
                    c.number_format = "#,##0.##"
                elif j in (10, 11):
                    c.number_format = "yyyy-mm-dd"
                if j in (1, 3, 8):
                    c.alignment = Alignment(horizontal="center")
                if j in (2, 4, 9):
                    c.alignment = Alignment(wrap_text=True, vertical="top")
            if not f["shipments"]:
                ws.cell(r, 7).fill = yellow
            if not f["pdates"]:
                ws.cell(r, 5).fill = red
            r += 1

    # 二、反向
    ws2 = wb.create_sheet("反向")
    head = ["成品批次", "成品名称", "生产日期", "原料批次数", "原料批次", "原料名称",
            "用量合计", "出货数量", "客户数", "客户"]
    for j, h in enumerate(head, 1):
        c = ws2.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws2.freeze_panes = "C2"
    for j, w in enumerate([16, 20, 11, 9, 28, 24, 10, 10, 7, 34], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    for r, fk in enumerate(sorted_fgs(model, model["fg"].keys()), 2):
        f = model["fg"][fk]
        rows = backward_rows(model, fk)
        vals = [f["batch"], "、".join(sorted(f["names"])), fg_dates(f), len(rows),
                "、".join(x["raw"]["batch"] for x in rows),
                "、".join("、".join(sorted(x["raw"]["names"])) for x in rows),
                sum((x["qty"] or 0) for x in rows), fg_qty(f), len(fg_customers(f)),
                "、".join(fg_customers(f))]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(r, j, v)
            if j == 3:
                c.number_format = "yyyy-mm-dd"
            elif j in (7, 8):
                c.number_format = "#,##0.##"
            if j in (1, 3, 4, 8, 9):
                c.alignment = Alignment(horizontal="center")
            if j in (2, 5, 6, 10):
                c.alignment = Alignment(wrap_text=True, vertical="top")
        if not f["pdates"]:
            ws2.cell(r, 3).fill = red
        if not f["shipments"]:
            ws2.cell(r, 8).fill = yellow

    # 三、客户
    ws3 = wb.create_sheet("客户")
    head = ["客户", "成品批次", "成品名称", "数量", "发货日期", "关联原料批次"]
    for j, h in enumerate(head, 1):
        c = ws3.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    ws3.freeze_panes = "A2"
    for j, w in enumerate([24, 16, 22, 10, 12, 40], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w
    ship_rows = []
    for fk, f in model["fg"].items():
        for s in f["shipments"]:
            ship_rows.append((s, f))
    ship_rows.sort(key=lambda x: (x[0]["customer"], x[0]["sdate"] or date.max, x[1]["batch"]))
    for r, (s, f) in enumerate(ship_rows, 2):
        raws = "、".join(x["raw"]["batch"] for x in backward_rows(model, f["key"]))
        vals = [s["customer"], f["batch"], "、".join(sorted(f["names"])), s["qty"],
                s["sdate"], raws]
        for j, v in enumerate(vals, 1):
            c = ws3.cell(r, j, v)
            if j == 5:
                c.number_format = "yyyy-mm-dd"
            elif j == 4:
                c.number_format = "#,##0.##"
            if j in (2, 4, 5):
                c.alignment = Alignment(horizontal="center")
            if j in (1, 3, 6):
                c.alignment = Alignment(wrap_text=True, vertical="top")

    # 四、召回范围
    ws4 = wb.create_sheet("召回范围")
    head = ["优先级", "原料批次", "原料名称", "成品批次", "成品名称", "生产日期",
            "客户", "数量", "发货日期", "状态"]
    for j, h in enumerate(head, 1):
        c = ws4.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws4.freeze_panes = "C2"
    for j, w in enumerate([7, 16, 14, 16, 20, 11, 22, 10, 11, 20], 1):
        ws4.column_dimensions[get_column_letter(j)].width = w
    r = 2
    for m in sorted(model["raw"].values(), key=lambda x: x["batch"]):
        for x in recall_lines(model, m["key"]):
            vals = [x["priority"], m["batch"], "、".join(sorted(m["names"])), x["fg"]["batch"],
                    "、".join(sorted(x["fg"]["names"])), fg_dates(x["fg"]), x["customer"],
                    x["qty"], x["date"], x["note"]]
            for j, v in enumerate(vals, 1):
                c = ws4.cell(r, j, v)
                if j in (6, 9):
                    c.number_format = "yyyy-mm-dd"
                elif j == 8:
                    c.number_format = "#,##0.##"
                if j in (1, 2, 4, 8):
                    c.alignment = Alignment(horizontal="center")
                if j in (3, 5, 7, 10):
                    c.alignment = Alignment(wrap_text=True, vertical="top")
            if x["priority"] == "高":
                ws4.cell(r, 1).fill = red
            else:
                ws4.cell(r, 1).fill = yellow
            r += 1

    # 五、断点
    ws5 = wb.create_sheet("断点")
    head = ["类型", "成品批次", "成品名称", "行号", "说明", "怎么补"]
    for j, h in enumerate(head, 1):
        c = ws5.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    ws5.freeze_panes = "A2"
    for j, w in enumerate([16, 16, 20, 7, 52, 46], 1):
        ws5.column_dimensions[get_column_letter(j)].width = w
    for r, b in enumerate(breaks, 2):
        vals = [b["type"], b["fg"]["batch"], "、".join(sorted(b["fg"]["names"])), b["row"],
                b["what"], b["fix"]]
        for j, v in enumerate(vals, 1):
            c = ws5.cell(r, j, v)
            if j in (1, 2, 4):
                c.alignment = Alignment(horizontal="center")
            if j in (3, 5, 6):
                c.alignment = Alignment(wrap_text=True, vertical="top")
        ws5.cell(r, 1).fill = red
    if not breaks:
        ws5.cell(2, 1, "—")
        ws5.cell(2, 5, "没查出断点")
    wb.save(str(out))


# ---------- Markdown ----------

def md(s):
    return str(s if s is not None else "").replace("|", "\\|").replace("\n", " ")


def recall_md(out, model, scope=None):
    breaks = find_breaks(model)
    today = date.today().isoformat()
    lines = ["# 召回清单" if scope else "# 召回范围总表", ""]
    if scope:
        m = model["raw"][scope]
        name = "、".join(sorted(m["names"])) or "（名称未填）"
        lines.append(f"- 原料批次：**{md(m['batch'])}**（{md(name)}）")
        lines.append(f"- 生成日期：{today}")
        lines.append("- 判定依据：投料记录 + 出货记录里的批次号，按批次号全等匹配")
        lines.append("")
    else:
        lines.append(f"- 生成日期：{today}")
        lines.append(f"- 范围：全部 {len(model['raw'])} 个原料批次（只列有投料记录的）")
        lines.append("- 判定依据：投料记录 + 出货记录里的批次号，按批次号全等匹配")
        lines.append("")

    scopes = [scope] if scope else sorted(model["raw"], key=lambda k: model["raw"][k]["batch"])
    for rk in scopes:
        m = model["raw"][rk]
        s = recall_summary(model, rk)
        name = "、".join(sorted(m["names"])) or "（名称未填）"
        lines.append(f"## {md(m['batch'])}　{md(name)}")
        lines.append("")
        lines.append(f"- 受影响成品批次：{s['n_fg']} 个（"
                     + "、".join(md(x["fg"]["batch"]) for x in s["rows"]) + "）")
        lines.append(f"- 涉及客户：{len(s['customers'])} 个（"
                     + ("、".join(md(c) for c in s["customers"]) if s["customers"] else "无") + "）")
        lines.append(f"- 已出货数量合计：{num(s['shipped'])}（数量口径同出货记录，不区分箱/件/重量）")
        lines.append(f"- 召回优先级：**{s['priority']}**"
                     + ("（已经流出到客户，立即通知停售）" if s["priority"] == "高"
                        else "（成品未出货，先封存）" if s["priority"] == "中" else "（没有投料记录）"))
        lines.append("")
        lines.append("| 优先级 | 成品批次 | 成品名称 | 生产日期 | 客户 | 数量 | 发货日期 | 状态 |")
        lines.append("|---|---|---|---|---|---|---|---|")
        for x in s["lines"]:
            lines.append("| " + " | ".join([
                x["priority"], md(x["fg"]["batch"]),
                md("、".join(sorted(x["fg"]["names"]))), md(fg_dates(x["fg"]) or "缺失"),
                md(x["customer"] or "—"), num(x["qty"]) if x["qty"] is not None else "—",
                md(fmt_d(x["date"]) or "—"), md(x["note"])]) + " |")
        lines.append("")
        if s["priority"] == "高":
            lines.append("**建议动作**：立即冻结同原料批次的库存和在制品；按上表通知客户停售、下架、"
                         "退回；留好通知时间和签收记录；同步排查同班次、同产线的其他批次。")
        elif s["priority"] == "中":
            lines.append("**建议动作**：成品还没出货，就地封存并挂待检标识；暂停该原料批次的投产；"
                         "等质量部门给出检验结论后再决定放行或报废。")
        else:
            lines.append("**建议动作**：这个原料批次没有投料记录，先核对批次号是不是写错，"
                         "再确认有没有漏记投料。")
        lines.append("")

    lines.append("## 链断点（不能纳入上面的召回范围）")
    lines.append("")
    if breaks:
        lines.append("| 类型 | 成品批次 | 成品名称 | 行号 | 说明 |")
        lines.append("|---|---|---|---|---|")
        for b in breaks:
            lines.append(f"| {md(b['type'])} | {md(b['fg']['batch'])} | "
                         f"{md('、'.join(sorted(b['fg']['names'])) or '—')} | {b['row']} | {md(b['what'])} |")
        lines.append("")
        lines.append("断点上的成品批次没有完整的原料或日期信息，召回范围可能被低估："
                     "先补记录，再按补好的链路重跑一遍。")
    else:
        lines.append("没有断点：投料和出货的成品批次都能对上，生产日期也齐全。")
    lines.append("")
    lines.append("## 口径")
    lines.append("")
    for t in [
        "召回范围 = 原料批次 → 投料记录里用到它的成品批次 → 出货记录里这些成品批次的客户。",
        "优先级：已经出货记「高」（已流出，立即通知）；成品未出货记「中」（封存待检）；"
        "没有投料记录记「低」。",
        "数量直接取出货记录的数字加总，不换算单位；同一成品批次分多次发货会分行列出。",
        "链断点：投料里没有生产日期的成品批次、出货里有但投料里没有的成品批次。",
        "只按批次号字面匹配（去空格、不分大小写）；换批不换号、拼批、分装没有记录的情况查不出来。",
    ]:
        lines.append(f"- {t}")
    lines.append("")
    lines.append("> " + DISCLAIM)
    out.write_text("\n".join(lines) + "\n", encoding="utf-8")


# ---------- HTML 溯源图 ----------

def svg_html(out, model, focus_rm=None, focus_fg=None):
    raws = sorted(model["raw"].values(), key=lambda m: m["batch"])
    fgs = sorted_fgs(model, model["fg"].keys())
    custs = sorted({s["customer"] for s in model["ships"] if s["customer"]})
    hot_raw, hot_fg, hot_cust = set(), set(), set()
    if focus_rm:
        hot_raw.add(focus_rm)
        for fk in model["raw"][focus_rm]["fgs"]:
            hot_fg.add(fk)
            hot_cust.update(fg_customers(model["fg"][fk]))
    if focus_fg:
        hot_fg.add(focus_fg)
        hot_raw.update(model["fg"][focus_fg]["inputs"].keys())
        hot_cust.update(fg_customers(model["fg"][focus_fg]))

    W, NW, GAP, TOP, RH = 1160, 280, 120, 128, 80
    X = (40, 40 + NW + GAP, 40 + 2 * (NW + GAP))
    H = TOP + max(len(raws), len(fgs), len(custs)) * RH + 60
    pos = {}
    for i, m in enumerate(raws):
        pos[("r", m["key"])] = (X[0], TOP + i * RH)
    for i, fk in enumerate(fgs):
        pos[("f", fk)] = (X[1], TOP + i * RH)
    for i, c in enumerate(custs):
        pos[("c", c)] = (X[2], TOP + i * RH)

    def esc(s):
        return html.escape(str(s), quote=True)

    def box(x, y, batch, name, sub, fill, stroke, hot=False):
        w = 2.5 if hot else 1.2
        parts = [f'<rect x="{x}" y="{y}" width="{NW}" height="58" rx="8" ry="8" '
                 f'fill="{fill}" stroke="{stroke}" stroke-width="{w}"/>',
                 f'<text x="{x + 12}" y="{y + 20}" class="b">{esc(batch)}</text>',
                 f'<text x="{x + 12}" y="{y + 36}" class="n">{esc(name)}</text>',
                 f'<text x="{x + 12}" y="{y + 50}" class="s">{esc(sub)}</text>']
        return "\n".join(parts)

    def edge(x1, y1, x2, y2, hot=False):
        c = "#d97706" if hot else "#b9c0c9"
        w = 2.4 if hot else 1.1
        mx = (x1 + x2) / 2
        return (f'<path d="M {x1} {y1} C {mx} {y1}, {mx} {y2}, {x2} {y2}" fill="none" '
                f'stroke="{c}" stroke-width="{w}" opacity="{0.95 if hot else 0.75}"/>')

    def anchor(kind, key, side):
        x, y = pos[(kind, key)]
        return (x + NW, y + 29) if side == "r" else (x, y + 29)

    edges_cold, edges_hot = [], []
    for m in raws:
        for fk in sorted(m["fgs"]):
            if ("f", fk) not in pos:
                continue
            p1, p2 = anchor("r", m["key"], "r"), anchor("f", fk, "l")
            hot = m["key"] in hot_raw and fk in hot_fg
            (edges_hot if hot else edges_cold).append(edge(*p1, *p2, hot=hot))
    for fk in fgs:
        f = model["fg"][fk]
        if ("f", fk) not in pos:
            continue
        for c in fg_customers(f):
            if ("c", c) not in pos:
                continue
            p1, p2 = anchor("f", fk, "r"), anchor("c", c, "l")
            hot = fk in hot_fg and c in hot_cust
            (edges_hot if hot else edges_cold).append(edge(*p1, *p2, hot=hot))

    boxes = []
    for m in raws:
        x, y = pos[("r", m["key"])]
        name = "、".join(sorted(m["names"])) or "（名称未填）"
        sub = f"投料 {m['uses']} 行　{len(m['fgs'])} 个成品批次"
        boxes.append(box(x, y, m["batch"], name, sub, "#e8f0fe", "#1a56db",
                         hot=m["key"] in hot_raw))
    for fk in fgs:
        f = model["fg"][fk]
        x, y = pos[("f", fk)]
        name = "、".join(sorted(f["names"])) or "（名称未填）"
        date_txt = fg_dates(f) or "生产日期缺失"
        sub = f"{date_txt}　出货 {num(round(fg_qty(f), 3))}"
        boxes.append(box(x, y, f["batch"], name, sub, "#e6f4ea", "#137333",
                         hot=fk in hot_fg))
    cust_stat = {}
    for fk in fgs:
        f = model["fg"][fk]
        for s in f["shipments"]:
            d = cust_stat.setdefault(s["customer"], {"qty": 0.0, "n": 0})
            d["qty"] += s["qty"] or 0
            d["n"] += 1
    for c in custs:
        x, y = pos[("c", c)]
        d = cust_stat.get(c, {"qty": 0, "n": 0})
        sub = f"收货 {num(round(d['qty'], 3))}　{d['n']} 次"
        boxes.append(box(x, y, c, "客户", sub, "#fff4e5", "#b06000", hot=c in hot_cust))

    title = "批次溯源图"
    note = ""
    if focus_rm:
        note = f"　｜　聚焦原料批次 {model['raw'][focus_rm]['batch']}"
    elif focus_fg:
        note = f"　｜　聚焦成品批次 {model['fg'][focus_fg]['batch']}"
    legend = (
        f'<rect x="40" y="54" width="14" height="14" rx="3" fill="#e8f0fe" stroke="#1a56db"/>'
        f'<text x="60" y="66" class="lg">原料批次 {len(raws)}</text>'
        f'<rect x="190" y="54" width="14" height="14" rx="3" fill="#e6f4ea" stroke="#137333"/>'
        f'<text x="210" y="66" class="lg">成品批次 {len(fgs)}</text>'
        f'<rect x="340" y="54" width="14" height="14" rx="3" fill="#fff4e5" stroke="#b06000"/>'
        f'<text x="360" y="66" class="lg">客户 {len(custs)}</text>'
        f'<text x="470" y="66" class="lg">灰色：普通链路　橙色：本次查询相关</text>'
    )
    html_doc = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<title>批次溯源图</title>
<style>
  body {{ margin: 0; background: #f6f7f9; font-family: -apple-system, "PingFang SC",
         "Microsoft YaHei", "Segoe UI", sans-serif; color: #1f2937; }}
  .wrap {{ padding: 20px; }}
  h1 {{ font-size: 20px; margin: 0 0 4px 0; }}
  .meta {{ color: #6b7280; font-size: 12px; margin-bottom: 12px; }}
  svg {{ background: #fff; border: 1px solid #e5e7eb; border-radius: 10px; }}
  text {{ font-family: -apple-system, "PingFang SC", "Microsoft YaHei", "Segoe UI", sans-serif; }}
  .b {{ font-size: 13px; font-weight: 600; fill: #111827; }}
  .n {{ font-size: 11.5px; fill: #374151; }}
  .s {{ font-size: 10.5px; fill: #6b7280; }}
  .lg {{ font-size: 12px; fill: #4b5563; }}
  .foot {{ color: #9ca3af; font-size: 12px; margin-top: 10px; }}
</style>
</head>
<body>
<div class="wrap">
<h1>{esc(title)}{esc(note)}</h1>
<div class="meta">来源：{esc(model['file'].name)} · {esc(model['mat_sheet'])}　｜
出货：{esc(model['ship_file'].name)} · {esc(model['ship_sheet'])}</div>
<svg width="{W}" height="{H}" viewBox="0 0 {W} {H}">
{legend}
{chr(10).join(edges_cold)}
{chr(10).join(edges_hot)}
{chr(10).join(boxes)}
</svg>
<div class="foot">生成日期 {date.today().isoformat()}　｜　本机生成，不联网、不上传数据　｜
批次号按去空格、不分大小写匹配</div>
</div>
</body>
</html>
"""
    out.write_text(html_doc, encoding="utf-8")


# ---------- 命令 ----------

def cmd_trace(a):
    model = load(a)
    fwd = resolve(model, a.forward, "rm") if getattr(a, "forward", None) else None
    bwd = resolve(model, a.backward, "fg") if getattr(a, "backward", None) else None
    rec = resolve(model, a.recall, "rm") if getattr(a, "recall", None) else None

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls = hk.new_path(out_dir / "批次链路.xlsx")
    mdf = hk.new_path(out_dir / "召回清单.md")
    htm = hk.new_path(out_dir / "溯源图.html")

    link_xlsx(xls, model)
    recall_md(mdf, model, scope=rec)
    svg_html(htm, model, focus_rm=rec or fwd, focus_fg=bwd)

    custs = {s["customer"] for s in model["ships"] if s["customer"]}
    breaks = find_breaks(model)
    print(f"投料：{model['file'].name}（工作表「{model['mat_sheet']}」）　"
          f"{len(model['mat'])} 行 / 成品批次 {len(model['fg'])} 个 / 原料批次 {len(model['raw'])} 个")
    print(f"出货：{model['ship_file'].name}（工作表「{model['ship_sheet']}」）　"
          f"{len(model['ships'])} 行 / 客户 {len(custs)} 个")
    print("认出投料列：" + "、".join(MAT_NAME[r] for r in MAT_ORDER if r in model["mat_cols"]))
    print("认出出货列：" + "、".join(SHIP_NAME[r] for r in SHIP_ORDER if r in model["ship_cols"]))

    if fwd:
        m = model["raw"][fwd]
        rows = forward_rows(model, fwd)
        s = recall_summary(model, fwd)
        print(f"\n正向查询：原料批次 {m['batch']}（{ '、'.join(sorted(m['names'])) or '名称未填'}）")
        print(f"  影响成品批次 {len(rows)} 个，客户 {len(s['customers'])} 个，"
              f"已出货合计 {num(s['shipped'])}")
        print_table(["成品批次", "成品名称", "生产日期", "用量", "出货数量", "客户"],
                    [[x["fg"]["batch"], "、".join(sorted(x["fg"]["names"])) or "—",
                      fg_dates(x["fg"]) or "缺失", num(x["qty"]) if x["qty"] is not None else "—",
                      num(fg_qty(x["fg"])), "、".join(fg_customers(x["fg"])) or "（未出货）"]
                     for x in rows])

    if bwd:
        f = model["fg"][bwd]
        rows = backward_rows(model, bwd)
        print(f"\n反向查询：成品批次 {f['batch']}（{ '、'.join(sorted(f['names'])) or '名称未填'}）")
        print(f"  生产日期 {fg_dates(f) or '缺失'}，用了 {len(rows)} 个原料批次，"
              f"已出货 {num(fg_qty(f))}，客户 {len(fg_customers(f))} 个")
        print_table(["原料批次", "原料名称", "用量", "供应商"],
                    [[x["raw"]["batch"], "、".join(sorted(x["raw"]["names"])) or "—",
                      num(x["qty"]), "、".join(sorted(x["raw"]["suppliers"])) or "—"]
                     for x in rows])
        print("  出货：" + ("；".join(f"{s['customer']} {num(s['qty'])}（{fmt_d(s['sdate']) or '日期未填'}）"
                                    for s in f["shipments"]) or "（未出货）"))

    if rec:
        m = model["raw"][rec]
        s = recall_summary(model, rec)
        print(f"\n召回范围：原料批次 {m['batch']}（{ '、'.join(sorted(m['names'])) or '名称未填'}）")
        print(f"  受影响成品批次 {s['n_fg']} 个，客户 {len(s['customers'])} 个，"
              f"已出货合计 {num(s['shipped'])}，优先级 {s['priority']}")
        print_table(["优先级", "成品批次", "成品名称", "生产日期", "客户", "数量", "发货日期"],
                    [[x["priority"], x["fg"]["batch"], "、".join(sorted(x["fg"]["names"])) or "—",
                      fg_dates(x["fg"]) or "缺失", x["customer"] or "—",
                      num(x["qty"]) if x["qty"] is not None else "—",
                      fmt_d(x["date"]) or "—"] for x in s["lines"]])
        if s["priority"] == "高":
            print("  动作：立即冻结库存，按上表通知客户停售、下架、退回，留好通知记录。")

    if not (fwd or bwd or rec):
        print("\n一、原料批次一览（正向：影响哪些成品和客户）")
        print_table(["原料批次", "原料名称", "成品批次", "客户", "已出货", "优先级"],
                    [[m["batch"], "、".join(sorted(m["names"])) or "—", len(m["fgs"]),
                      len(recall_summary(model, m["key"])["customers"]),
                      num(recall_summary(model, m["key"])["shipped"]),
                      recall_summary(model, m["key"])["priority"]]
                     for m in sorted(model["raw"].values(), key=lambda x: x["batch"])])
        print("\n二、成品批次一览（反向：用了哪些原料）")
        print_table(["成品批次", "成品名称", "生产日期", "原料批次", "出货数量", "客户"],
                    [[f["batch"], "、".join(sorted(f["names"])) or "—",
                      fg_dates(f) or "缺失", len(f["inputs"]), num(fg_qty(f)),
                      len(fg_customers(f))] for f in
                     [model["fg"][k] for k in sorted_fgs(model, model["fg"].keys())]])

    print(f"\n三、链断点（{len(breaks)}）")
    if breaks:
        print_table(["类型", "成品批次", "行号", "说明"],
                    [[b["type"], b["fg"]["batch"], b["row"], b["what"][:46]] for b in breaks])
    else:
        print("  没有断点：投料和出货的成品批次都能对上，生产日期也齐全。")

    print("\n四、溯源树")
    lines = tree_lines(model, focus_rm=rec or fwd, focus_fg=bwd)
    if len(lines) > 60:
        print("  （节点太多，这里只列前 20 行；完整图看 溯源图.html）")
        lines = lines[:20]
    for t in lines:
        print("  " + t)

    bad = [p for p in model["prob"] if p[0] == "✘"]
    warn = [p for p in model["prob"] if p[0] == "⚠"]
    print(f"\n数据检查：✘ {len(bad)} 条，⚠ {len(warn)} 条"
          + ("（先跑 check 看怎么改）" if bad else ""))

    print("\n已生成：")
    print(f"  {xls}")
    print("    5 张表：正向（原料→成品→客户）、反向（成品→原料）、客户、召回范围、断点")
    print(f"  {mdf}")
    print("    召回范围、数量、发货日期、优先级和链断点；带 --recall 时只写这一个原料批次")
    print(f"  {htm}")
    print("    内联 SVG 链路图，查询的批次会高亮；不引外部资源，双击就能看")
    return 0


def cmd_check(a):
    model = load(a)
    bad = [p for p in model["prob"] if p[0] == "✘"]
    warn = [p for p in model["prob"] if p[0] == "⚠"]
    info = [p for p in model["prob"] if p[0] == "·"]
    breaks = find_breaks(model)
    print(f"批次数据检查：投料 {model['file'].name}（工作表「{model['mat_sheet']}」）　"
          f"{len(model['mat'])} 行；出货 {model['ship_file'].name}"
          f"（工作表「{model['ship_sheet']}」）　{len(model['ships'])} 行")
    print("认出投料列：" + "、".join(MAT_NAME[r] for r in MAT_ORDER if r in model["mat_cols"]))
    print("认出出货列：" + "、".join(SHIP_NAME[r] for r in SHIP_ORDER if r in model["ship_cols"]))
    print(f"成品批次 {len(model['fg'])} 个、原料批次 {len(model['raw'])} 个、"
          f"客户 {len({s['customer'] for s in model['ships'] if s['customer']})} 个"
          f"；链断点 {len(breaks)} 处")
    print()

    def dump(items_, tag, head):
        if not items_:
            print(f"{tag} {head}（0）")
            return
        print(f"{tag} {head}（{len(items_)}）")
        for i, (lv, where, rn, what, fix) in enumerate(items_, 1):
            print(f"  {i}. {where}第 {rn} 行　{what}")
            print(f"     怎么改：{fix}")

    dump(bad, "✘", "必须改：不改的话链路和召回范围都不可信")
    print()
    dump(warn, "⚠", "留意：数据缺口和追溯盲区")
    print()
    dump(info, "·", "看情况：提醒一下，不算错")

    print(f"\n合计：投料 {len(model['mat'])} 行、出货 {len(model['ships'])} 行，"
          f"✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    if bad:
        print("先把 ✘ 改掉，再跑 trace；不然链路是断的，召回范围会算少。")
    else:
        print("✘ 没有；可以跑 trace 出链路表、召回清单和溯源图。")
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "投料记录"
    ws["A1"] = "投料记录（示例，批次号、客户、数量都是编的）"
    ws["A1"].font = Font(bold=True, size=13)
    mat_head = ["成品批次", "成品名称", "原料批次", "原料名称", "用量", "生产日期", "原料供应商"]
    for j, h in enumerate(mat_head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    mat = [
        ("FG2026-1201", "一级大豆油 5L", "RM2026-1101", "大豆原油", 520, date(2026, 12, 1), "北方油脂"),
        ("FG2026-1201", "一级大豆油 5L", "RM2026-1102", "5L 油瓶", 600, date(2026, 12, 1), "华东塑业"),
        ("FG2026-1202", "一级大豆油 5L", "RM2026-1101", "大豆原油", 515, date(2026, 12, 1), "北方油脂"),
        ("FG2026-1202", "一级大豆油 5L", "RM2026-1102", "5L 油瓶", 600, date(2026, 12, 1), "华东塑业"),
        ("FG2026-1203", "一级大豆油 5L", "RM2026-1101", "大豆原油", 505, None, "北方油脂"),
        ("FG2026-1203", "一级大豆油 5L", "RM2026-1102", "5L 油瓶", 600, None, "华东塑业"),
    ]
    for i, r in enumerate(mat, 4):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            if j == 6:
                c.number_format = "yyyy-mm-dd"
            if j in (1, 3, 5):
                c.alignment = Alignment(horizontal="center")
    for j, w in enumerate([16, 20, 16, 14, 8, 12, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("出货记录")
    ws2["A1"] = "出货记录（示例）"
    ws2["A1"].font = Font(bold=True, size=13)
    ship_head = ["成品批次", "客户", "数量", "发货日期"]
    for j, h in enumerate(ship_head, 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center")
    ship = [
        ("FG2026-1201", "华南粮油贸易", 480, date(2026, 12, 3)),
        ("FG2026-1201", "好邻居超市", 120, date(2026, 12, 4)),
        ("FG2026-1202", "华南粮油贸易", 300, date(2026, 12, 4)),
        ("FG2026-1203", "好邻居超市", 200, date(2026, 12, 5)),
        ("FG2026-1199", "好邻居超市", 20, date(2026, 12, 2)),
    ]
    for i, r in enumerate(ship, 4):
        for j, v in enumerate(r, 1):
            c = ws2.cell(i, j, v)
            if j == 4:
                c.number_format = "yyyy-mm-dd"
            if j in (1, 3):
                c.alignment = Alignment(horizontal="center")
    for j, w in enumerate([16, 20, 8, 12], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A4"

    out = Path(a.out).expanduser() if getattr(a, "out", None) else Path.cwd() / "投料记录.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "投料记录.xlsx"
    out = hk.new_path(out)
    wb.save(str(out))

    print(f"已存：{out}")
    print("两张表：投料记录 6 行、出货记录 5 行；2 个原料批次、3 个生产批次、2 个客户。")
    print("链路（手算对一下）：")
    print("  RM2026-1101 / RM2026-1102 → FG2026-1201、FG2026-1202、FG2026-1203")
    print("  FG2026-1201 → 华南粮油贸易 480（2026-12-03）、好邻居超市 120（2026-12-04）")
    print("  FG2026-1202 → 华南粮油贸易 300（2026-12-04）")
    print("  FG2026-1203 → 好邻居超市 200（2026-12-05）")
    print("正向 RM2026-1101：3 个成品批次、2 个客户、已出货 480+120+300+200 = 1100")
    print("反向 FG2026-1201：用了 RM2026-1101（520）、RM2026-1102（600），已出货 600")
    print("故意留了两处断点，用来试 check 和 trace：")
    print("  1. FG2026-1203 的投料没有生产日期")
    print("  2. FG2026-1199 只在出货里有（20 箱），投料里没有这个批次")
    print("\n接着跑：check 投料记录.xlsx　和　trace 投料记录.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读投料/出货表、能写链路 Excel")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    print("Markdown、HTML 和内联 SVG 都是手写的，只用标准库，不需要额外装包。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="bt.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("trace", help="建链路、出链路表 Excel、召回清单 Markdown 和溯源图")
    c.add_argument("file", help="投料记录 Excel（同一文件里有出货记录那张表就自动认）")
    c.add_argument("--ship", help="出货记录单独一个文件时指定")
    c.add_argument("--sheet", help="投料记录是第几张表")
    c.add_argument("--forward", help="正向查询：原料批次 → 影响哪些成品和客户")
    c.add_argument("--backward", help="反向查询：成品批次 → 用了哪些原料")
    c.add_argument("--recall", help="召回范围：原料批次 → 成品、客户、数量、发货日期")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c = s.add_parser("check", help="查批次表：批次号空/重复、数量负数、日期格式、追溯盲区")
    c.add_argument("file")
    c.add_argument("--ship")
    c.add_argument("--sheet")
    c = s.add_parser("sample", help="造一份投料 + 出货示例表，故意留两处断点")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"trace": cmd_trace, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
