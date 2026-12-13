"""运费计算助手：读发货明细（订单号、件数、长宽高、实重、目的地、渠道）和渠道价目表
（计费方式、首重续重、体积重系数、偏远加价、燃油附加、限长限重），算体积重、计费重、每票运费，
按可用渠道比价并推荐最便宜的，算按月/渠道/目的地/客户的汇总，查超尺寸、超重、目的地不在价目表、
体积重系数缺失，出《运费表.xlsx》和《运费说明.md》。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import math
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

import hk_route as hk

DISCLAIM = ("运费只按价目表里的首重续重、系数、附加费算，实际结算以承运商对账单为准；"
            "燃油附加只加在基础运费上，不加在偏远加价上。偏远地区、限长限重按价目表填的算。")

HEAD_FILL = "DCE6F1"
WARN_FILL = "FFF2CC"
BAD_FILL = "F8CBAD"
OK_FILL = "E2EFDA"

FW = str.maketrans("０１２３４５６７８９．，／－：％×＊　", "0123456789.,/-:%x* ")
EXCEL_EPOCH = datetime(1899, 12, 30)
SERIAL_MIN, SERIAL_MAX = 20000, 80000

ORDER_ALIASES = {
    "id": ("订单号", "订单编号", "单号", "运单号", "发货单号", "订单"),
    "customer": ("客户", "客户名称", "客户名", "收货客户", "店铺", "收件人"),
    "qty": ("件数", "数量", "箱数", "件"),
    "len": ("长", "长度", "长(cm)", "长cm", "长（cm）"),
    "wid": ("宽", "宽度", "宽(cm)", "宽cm", "宽（cm）"),
    "hgt": ("高", "高度", "高(cm)", "高cm", "高（cm）"),
    "size": ("尺寸", "规格", "外箱尺寸", "长宽高", "尺寸(cm)", "尺寸（cm）", "包装尺寸"),
    "weight": ("实重", "重量", "单件重量", "实际重量", "毛重", "实重kg", "重量(kg)",
               "重量（kg）", "单件实重"),
    "dest": ("目的地", "收货地址", "收货地", "地址", "目的地省市", "省市区", "城市", "省份"),
    "channel": ("渠道", "物流渠道", "快递", "快递公司", "承运商", "发货渠道", "实际渠道"),
    "date": ("发货日期", "日期", "出货日期", "发货时间", "下单日期"),
    "memo": ("备注", "说明", "备注说明"),
}
ORDER_ORDER = ["id", "customer", "qty", "len", "wid", "hgt", "size", "weight", "dest",
               "channel", "date", "memo"]

PRICE_ALIASES = {
    "channel": ("渠道", "渠道名称", "物流商", "快递公司", "承运商", "渠道编码"),
    "mode": ("计费方式", "计费", "计费类型", "方式"),
    "first_w": ("首重", "首重重量", "首重kg", "首重(kg)", "首重（kg）"),
    "first_p": ("首重价", "首重价格", "首重运费", "首重费", "首重金额"),
    "add_w": ("续重单位", "续重步长", "续重计费单位", "续重kg", "每档续重"),
    "add_p": ("续重价", "续重价格", "续重运费", "续重费", "续重单价", "按重单价"),
    "coef": ("体积重系数", "体积系数", "抛比", "计费系数", "体积除数", "体积重除数",
             "系数", "抛货系数"),
    "remote_p": ("偏远加价", "偏远地区加价", "偏远附加", "偏远费", "偏远附加费"),
    "remote_area": ("偏远地区", "偏远省份", "偏远范围", "偏远区域"),
    "fuel": ("燃油附加", "燃油附加费", "燃油费率", "燃油", "燃油%", "燃油比例"),
    "floor": ("最低一票", "最低收费", "最低运费", "起步价", "最低消费"),
    "cover": ("覆盖省份", "可达省份", "服务范围", "覆盖区域", "可达地区", "覆盖范围"),
    "max_side": ("限长", "最大边长", "限尺寸", "单边限长", "最长边", "边长上限"),
    "max_weight": ("限重", "单件限重", "最大重量", "单件最大重量", "重量上限"),
}
PRICE_ORDER = ["channel", "mode", "first_w", "first_p", "add_w", "add_p", "coef", "remote_p",
               "remote_area", "fuel", "floor", "cover", "max_side", "max_weight"]

PROVINCES = ["北京", "天津", "上海", "重庆", "河北", "山西", "辽宁", "吉林", "黑龙江", "江苏",
             "浙江", "安徽", "福建", "江西", "山东", "河南", "湖北", "湖南", "广东", "海南",
             "四川", "贵州", "云南", "陕西", "甘肃", "青海", "台湾", "内蒙古", "广西", "西藏",
             "宁夏", "新疆", "香港", "澳门"]
MAINLAND = {p for p in PROVINCES if p not in ("台湾", "香港", "澳门")}
CITY2PROV = {
    "深圳": "广东", "广州": "广东", "东莞": "广东", "佛山": "广东", "珠海": "广东",
    "杭州": "浙江", "宁波": "浙江", "温州": "浙江", "义乌": "浙江", "嘉兴": "浙江",
    "南京": "江苏", "苏州": "江苏", "无锡": "江苏", "昆山": "江苏", "常州": "江苏",
    "成都": "四川", "绵阳": "四川", "武汉": "湖北", "宜昌": "湖北", "西安": "陕西",
    "青岛": "山东", "济南": "山东", "烟台": "山东", "厦门": "福建", "福州": "福建",
    "泉州": "福建", "大连": "辽宁", "沈阳": "辽宁", "长沙": "湖南", "郑州": "河南",
    "合肥": "安徽", "昆明": "云南", "贵阳": "贵州", "南宁": "广西", "南昌": "江西",
    "太原": "山西", "石家庄": "河北", "哈尔滨": "黑龙江", "长春": "吉林", "兰州": "甘肃",
    "西宁": "青海", "银川": "宁夏", "乌鲁木齐": "新疆", "呼和浩特": "内蒙古",
    "拉萨": "西藏", "海口": "海南", "三亚": "海南",
}

KINDS = [
    ("size", "✘", "超尺寸（边长超过价目表限值）"),
    ("weight", "✘", "超重（单件超过价目表限重）"),
    ("dest", "✘", "目的地不在价目表"),
    ("coef", "✘", "价目表缺体积重系数"),
    ("channel", "⚠", "渠道不在价目表"),
    ("dim", "⚠", "尺寸缺失或认不出"),
    ("bad", "✘", "件数或实重不是数字／≤0"),
    ("nofit", "✘", "没有任何渠道能走"),
    ("price", "⚠", "价目表缺价格（首重价或按重单价）"),
]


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


def norm(s):
    t = str(s or "").replace("\n", "").replace("\r", "")
    t = re.sub(r"[（(][^）)]*[）)]", "", t)
    return re.sub(r"[\s　]", "", t).lower().replace("*", "").replace("＊", "")


def dw(s):
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = str(s)
    k = max(0, n - dw(s))
    return (" " * k + s) if right else (s + " " * k)


def print_table(head, rows, right=()):
    widths = [max([dw(h)] + [dw(r[i]) if i < len(r) else 0 for r in rows])
              for i, h in enumerate(head)]
    print("  ".join(pad(h, w) for h, w in zip(head, widths)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(r[i] if i < len(r) else "", widths[i], i in right)
                        for i in range(len(head))))


def num(x, nd=2):
    if x is None:
        return ""
    v = round(float(x), nd)
    if v == int(v):
        return str(int(v))
    return f"{v:.{nd}f}".rstrip("0").rstrip(".")


def money(x):
    if x is None:
        return ""
    return f"{float(x):,.2f}"


def fmt_pct(x, nd=1):
    return "—" if x is None else f"{x * 100:.{nd}f}%"


def clip(s, n):
    s = str(s or "")
    return s if dw(s) <= n else s[:max(1, n - 1)] + "…"


# ---------- 解析 ----------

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
    try:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return None


def to_num(v):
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
    s = re.sub(r"(kg|KG|Kg|公斤|千克|件|个|箱|元|cm|CM|厘米)$", "", s).strip()
    try:
        return float(s), True
    except ValueError:
        return None, False


def to_pct(v):
    if v is None:
        return 0.0
    if isinstance(v, bool):
        return 0.0
    if isinstance(v, (int, float)):
        x = float(v)
        return x / 100.0 if x > 1 else x
    s = str(v).strip().translate(FW)
    if not s:
        return 0.0
    pct = "%" in s
    s = s.replace("%", "").replace("％", "").strip()
    try:
        x = float(s)
    except ValueError:
        return 0.0
    if pct or x > 1:
        x = x / 100.0
    return x


def parse_size(text):
    s = str(text or "").translate(FW).replace("×", "x").replace("X", "x").replace("*", "x")
    m = re.findall(r"\d+(?:\.\d+)?", s)
    if len(m) < 3:
        return None
    try:
        return float(m[0]), float(m[1]), float(m[2])
    except ValueError:
        return None


def province_of(text):
    s = str(text or "")
    for p in PROVINCES:
        if p in s:
            return p
    for c, p in CITY2PROV.items():
        if c in s:
            return p
    return None


def province_set(text):
    s = str(text or "")
    if not s.strip():
        return set()
    out = {p for p in PROVINCES if p in s}
    return out


# ---------- 读表 ----------

def read_sheets(f):
    if f.suffix.lower() == ".csv":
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
        return [(f.stem, [list(r) for r in csv.reader(io.StringIO(text))])]

    from openpyxl import load_workbook
    try:
        wb = load_workbook(str(f), read_only=True, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"读不了 {f.name}：{e}。只支持 .xlsx、.xlsm、.csv")
    out = [(nm, [list(r) for r in wb[nm].iter_rows(values_only=True)]) for nm in wb.sheetnames]
    wb.close()
    return out


def match_headers(cells, aliases, order):
    found, used = {}, set()
    for j, raw in enumerate(cells):
        h = norm(raw)
        if not h:
            continue
        best, best_score, best_len = None, 0, 0
        for field in order:
            for a in aliases[field]:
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


def detect_header(rows, aliases, order, required):
    best = None
    for i, r in enumerate(rows[:15]):
        cols = match_headers(r, aliases, order)
        if not all(k in cols for k in required):
            continue
        score = len(cols) * 2
        if best is None or score > best[0]:
            best = (score, i, cols)
    return (best[1], best[2]) if best else None


def cell(r, j):
    return r[j] if j is not None and j < len(r) else None


def pick(sheets, aliases, order, required, hint, not_hint, explicit=None, what="表"):
    cands = []
    for nm, rows in sheets:
        if explicit and nm != explicit:
            continue
        hit = detect_header(rows, aliases, order, required)
        if not hit:
            continue
        hrow, cols = hit
        score = len(cols) * 2
        if any(k in nm for k in hint):
            score += 4
        if any(k in nm for k in not_hint):
            score -= 4
        cands.append((score, nm, rows, hrow, cols))
    if explicit and not cands:
        raise hk.UserError(f"「{explicit}」这张表里没认出{what}的表头")
    if not cands:
        return None
    best = max(cands, key=lambda x: x[0])
    return best[1:]


# ---------- 记录 ----------

def parse_orders(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(sval(c) for c in r):
            continue
        qty, qty_ok = to_num(cell(r, cols.get("qty")))
        weight, w_ok = to_num(cell(r, cols.get("weight")))
        L, W, H = None, None, None
        dim_ok = True
        if "len" in cols and "wid" in cols and "hgt" in cols:
            L, ok1 = to_num(cell(r, cols.get("len")))
            W, ok2 = to_num(cell(r, cols.get("wid")))
            H, ok3 = to_num(cell(r, cols.get("hgt")))
            dim_ok = ok1 and ok2 and ok3
        elif "size" in cols:
            L, W, H = (None, None, None)
            sp = parse_size(cell(r, cols.get("size")))
            if sp:
                L, W, H = sp
            dim_ok = sp is not None
        else:
            dim_ok = False
        dest = sval(cell(r, cols.get("dest")))
        out.append({
            "row": i + 1,
            "id": sval(cell(r, cols.get("id"))) or f"第 {i + 1} 行",
            "customer": sval(cell(r, cols.get("customer"))) or "（未填客户）",
            "qty": qty if qty and qty > 0 else (1.0 if qty is None else qty),
            "qty_ok": qty_ok and (qty is None or qty > 0),
            "weight": weight, "w_ok": w_ok and (weight is None or weight > 0),
            "L": L, "W": W, "H": H, "dim_ok": dim_ok,
            "dest": dest, "prov": province_of(dest),
            "channel": sval(cell(r, cols.get("channel"))),
            "date": parse_date(cell(r, cols.get("date"))) if "date" in cols else None,
            "memo": sval(cell(r, cols.get("memo"))),
        })
    return out


def parse_prices(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if not any(sval(c) for c in r):
            continue
        name = sval(cell(r, cols.get("channel")))
        if not name:
            continue
        first_w, _ = to_num(cell(r, cols.get("first_w")))
        first_p, _ = to_num(cell(r, cols.get("first_p")))
        add_w, _ = to_num(cell(r, cols.get("add_w")))
        add_p, _ = to_num(cell(r, cols.get("add_p")))
        coef, coef_ok = to_num(cell(r, cols.get("coef")))
        remote_p, _ = to_num(cell(r, cols.get("remote_p")))
        floor, _ = to_num(cell(r, cols.get("floor")))
        max_side, _ = to_num(cell(r, cols.get("max_side")))
        max_w, _ = to_num(cell(r, cols.get("max_weight")))
        mode_raw = sval(cell(r, cols.get("mode")))
        mode = "kg" if ("按重" in mode_raw or "每公斤" in mode_raw or "公斤" in mode_raw) else "first"
        cover_raw = sval(cell(r, cols.get("cover")))
        cover = None
        if cover_raw.strip():
            cover = set(MAINLAND) if ("全国" in cover_raw or "全境" in cover_raw) else province_set(cover_raw)
            if not cover:
                cover = None
        out.append({
            "row": i + 1, "name": name, "mode": mode,
            "first_w": first_w if first_w and first_w > 0 else 1.0,
            "first_p": first_p, "add_w": add_w if add_w and add_w > 0 else 1.0,
            "add_p": add_p, "coef": coef if coef_ok else None, "coef_ok": coef_ok,
            "remote_p": remote_p or 0.0, "remote_area": province_set(cell(r, cols.get("remote_area"))),
            "fuel": to_pct(cell(r, cols.get("fuel"))), "floor": floor or 0.0,
            "cover": cover, "max_side": max_side, "max_weight": max_w,
            "raw_coef": cell(r, cols.get("coef")),
        })
    return out


# ---------- 计算 ----------

def ceil_step(x, step):
    return round(math.ceil(round(x / step, 9)) * step, 4)


def volume_weight(order, ch):
    if not order["L"] or not order["W"] or not order["H"] or not ch["coef"]:
        return None
    return order["L"] * order["W"] * order["H"] / ch["coef"]


def billable_weight(order, ch, step):
    vol = volume_weight(order, ch)
    qty = order["qty"] or 1
    total_act = (order["weight"] or 0) * qty
    total_vol = (vol or 0) * qty
    raw = max(total_act, total_vol)
    return ceil_step(raw, step), vol


def why_unfit(order, ch, step):
    """返回不能走的原因，能走返回空串。"""
    if not ch["coef_ok"] or not ch["coef"]:
        return "价目表缺体积重系数"
    if ch["mode"] == "kg" and ch["add_p"] is None:
        return "价目表缺按重单价"
    if ch["mode"] == "first" and ch["first_p"] is None:
        return "价目表缺首重价"
    if order["dim_ok"] and order["L"] and order["W"] and order["H"]:
        side = max(order["L"], order["W"], order["H"])
        if ch.get("max_side") and side > ch["max_side"] + 1e-9:
            return f"超尺寸：最长边 {num(side)} cm，限 {num(ch['max_side'])} cm"
    if order["weight"] and ch.get("max_weight") and order["weight"] > ch["max_weight"] + 1e-9:
        return f"超重：单件 {num(order['weight'])} kg，限 {num(ch['max_weight'])} kg"
    if ch["cover"] is not None:
        if not order["prov"]:
            return "目的地不在价目表：认不出省份"
        if order["prov"] not in ch["cover"]:
            return f"目的地不在价目表：{order['prov']} 不在服务范围"
    return ""


def quote(order, ch, step):
    billable, vol = billable_weight(order, ch, step)
    reason = why_unfit(order, ch, step)
    if reason:
        return {"ch": ch["name"], "ok": False, "why": reason, "billable": billable, "vol": vol}
    base = 0.0
    if ch["mode"] == "kg":
        base = billable * (ch["add_p"] or 0)
    else:
        if billable <= ch["first_w"] + 1e-9:
            base = ch["first_p"] or 0
        else:
            n = math.ceil(round((billable - ch["first_w"]) / ch["add_w"], 9))
            base = (ch["first_p"] or 0) + n * (ch["add_p"] or 0)
    fuel = base * ch["fuel"]
    remote = ch["remote_p"] if (order["prov"] and order["prov"] in ch["remote_area"]) else 0.0
    total = base + fuel + remote
    floored = False
    if ch["floor"] and total < ch["floor"] - 1e-9:
        total = ch["floor"]
        floored = True
    return {"ch": ch["name"], "ok": True, "why": "", "billable": billable, "vol": vol,
            "base": round(base, 2), "fuel": round(fuel, 2), "remote": round(remote, 2),
            "total": round(total, 2), "floored": floored, "mode": ch["mode"]}


def compute(orders, prices, step):
    by_name = {p["name"]: p for p in prices}
    rows = []
    for o in orders:
        quotes = [quote(o, p, step) for p in prices]
        avail = [q for q in quotes if q["ok"]]
        best = min(avail, key=lambda q: q["total"]) if avail else None
        act = None
        if o["channel"] and o["channel"] in by_name:
            act = next((q for q in quotes if q["ch"] == o["channel"]), None)
        o2 = dict(o)
        o2["quotes"] = quotes
        o2["best"] = best
        o2["actual"] = act
        o2["save"] = (round(act["total"] - best["total"], 2)
                      if act and best and act["ok"] and act["ch"] != best["ch"] else None)
        rows.append(o2)
    return rows


# ---------- 检查 ----------

def audit(rows, prices):
    issues = []

    def add(kind, row, oid, text, fix):
        issues.append({"kind": kind, "row": row, "id": oid, "text": text, "fix": fix})

    for p in prices:
        if not p["coef_ok"] or not p["coef"]:
            add("coef", p["row"], p["name"],
                f"「{p['name']}」的体积重系数空着或不是数字（现在填的是「{clip(sval(p['raw_coef']), 10)}」）",
                "按承运商规则填 6000 或 8000（体积重 = 长×宽×高 ÷ 系数）；不填这条渠道就没法比价")
        if p["mode"] == "kg" and p["add_p"] is None:
            add("price", p["row"], p["name"], f"「{p['name']}」是按重计费，但没填按重单价",
                "在「续重价」列填 元/kg；或者把计费方式改成首重续重")
        if p["mode"] == "first" and p["first_p"] is None:
            add("price", p["row"], p["name"], f"「{p['name']}」没填首重价",
                "填上首重价（首重 1 kg 多少钱），不然这票算不出来")

    names = {p["name"] for p in prices}
    for o in rows:
        oid = o["id"]
        if not o["qty_ok"] or o["qty"] <= 0:
            add("bad", o["row"], oid, "件数不是数字或者 ≤0",
                "填正整数；散货按 1 件算，别留空")
        if not o["w_ok"] or not o["weight"] or o["weight"] <= 0:
            add("bad", o["row"], oid, "实重不是数字或者 ≤0",
                "按单件实际重量填 kg；体积重再大也要填实重，两边的 max 才算得出来")
        if not o["dim_ok"] or not (o["L"] and o["W"] and o["H"]):
            add("dim", o["row"], oid, "长宽高缺了或者认不出",
                "三个数分开填「长/宽/高」（单位 cm），或者一列写「40×30×20」；"
                "缺尺寸只能按实重计费，抛货会算少")
        if not o["dest"]:
            add("dest", o["row"], oid, "目的地空着，价目表里没有这个目的地",
                "填到省市，如「浙江杭州」「广东省深圳市」；认不出省份就算不出偏远加价")
        elif not o["prov"]:
            add("dest", o["row"], oid,
                f"目的地「{clip(o['dest'], 14)}」认不出是哪个省，价目表里没有",
                "改成标准省市写法（如 新疆乌鲁木齐、广东深圳）；港澳台和海外要单独报价")
        if o["channel"] and o["channel"] not in names:
            add("channel", o["row"], oid,
                f"实际渠道「{o['channel']}」不在价目表里",
                "改成价目表里的渠道名，或者在价目表补上这个渠道的报价")
        if o["prov"] and not [p for p in prices if p["cover"] is None or o["prov"] in p["cover"]]:
            add("dest", o["row"], oid,
                f"目的地「{clip(o['dest'], 12)}」（{o['prov']}）不在价目表的服务范围里",
                "价目表的「覆盖省份」里补上这个省，或者单列一条这个地区的报价；"
                "港澳台和海外要单独报价")
        if not [q for q in o["quotes"] if q["ok"]]:
            why = "；".join(sorted({q["why"] for q in o["quotes"]})) or "价目表是空的"
            add("nofit", o["row"], oid, f"没有任何渠道能走：{clip(why, 60)}",
                "拆票、换渠道（放宽限长限重）、或者补一条能走的渠道报价")
            continue
        if o["dim_ok"] and o["L"] and o["W"] and o["H"]:
            side = max(o["L"], o["W"], o["H"])
            hit = [p for p in prices if p.get("max_side") and side > p["max_side"] + 1e-9]
            if hit:
                add("size", o["row"], oid,
                    f"最长边 {num(side)} cm，超过 " + "、".join(
                        f"「{p['name']}」{num(p['max_side'])} cm" for p in hit) + " 的限长",
                    "换限长更宽的渠道（如大件渠道），或者拆成两件发")
        hit = [p for p in prices
               if o["weight"] and p.get("max_weight") and o["weight"] > p["max_weight"] + 1e-9]
        if hit:
            add("weight", o["row"], oid,
                f"单件 {num(o['weight'])} kg，超过 " + "、".join(
                    f"「{p['name']}」{num(p['max_weight'])} kg" for p in hit) + " 的限重",
                "拆件发，或者走限重更高的大件渠道")
    return issues


def issue_count(issues):
    return (sum(1 for i in issues if kind_level(i["kind"]) == "✘"),
            sum(1 for i in issues if kind_level(i["kind"]) == "⚠"))


def kind_level(kind):
    return dict((k, lv) for k, lv, _ in KINDS).get(kind, "✘")


def kind_label(kind):
    return dict((k, s) for k, _, s in KINDS).get(kind, kind)


def print_issues(issues, limit=8):
    for key, lv, label in KINDS:
        items = [i for i in issues if i["kind"] == key]
        if not items:
            continue
        print(f"\n{lv} {label}（{len(items)} 条）")
        for it in items[:limit]:
            where = f"第 {it['row']} 行｜" if it["row"] else ""
            print(f"  · {where}{it['id']}：{it['text']}")
            print(f"      → {it['fix']}")
        if len(items) > limit:
            print(f"  …另有 {len(items) - limit} 条，改完重跑 check 再看")


# ---------- 汇总 ----------

def group_stats(rows, keyfn):
    out = {}
    for o in rows:
        k = keyfn(o)
        g = out.setdefault(k, {"n": 0, "qty": 0.0, "bill": 0.0, "cost": 0.0})
        g["n"] += 1
        g["qty"] += o["qty"] or 0
        q = o["best"]
        if q:
            g["bill"] += q["billable"]
            g["cost"] += q["total"]
    return out


def overall(rows):
    qty = sum(o["qty"] or 0 for o in rows)
    bill = sum(o["best"]["billable"] for o in rows if o["best"])
    best_cost = sum(o["best"]["total"] for o in rows if o["best"])
    act_cost = sum(o["actual"]["total"] for o in rows if o["actual"] and o["actual"]["ok"])
    with_act = [o for o in rows if o["actual"] and o["actual"]["ok"]]
    save = sum(o["save"] for o in rows if o["save"] and o["save"] > 0)
    return {"n": len(rows), "qty": qty, "bill": bill, "best": best_cost,
            "actual": act_cost, "n_act": len(with_act), "save": save}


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
    ws.row_dimensions[row].height = 30


def title(ws, text, span=8, size=14):
    from openpyxl.styles import Font
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=size)
    if span > 1:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
    ws.row_dimensions[1].height = 26


def write_xlsx(out, rows, prices, issues, step, src):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    thin = Side(style="thin", color="B4B4B4")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    wb = Workbook()
    tot = overall(rows)

    # --- 明细 ---
    ws = wb.active
    ws.title = "明细"
    title(ws, "运费明细（每单一行的推荐结果）", 14)
    ws["A2"] = (f"来源：{src}　计费重进位：{num(step)} kg　{len(rows)} 单，{num(tot['qty'])} 件，"
                f"推荐总运费 {money(tot['best'])} 元（体积重、计费重按推荐渠道的系数算）")
    ws["A2"].font = Font(size=10, color="555555")
    head = ["订单号", "客户", "件数", "尺寸（cm）", "实重（kg）", "体积重（kg）", "计费重（kg）",
            "目的地", "省份", "推荐渠道", "推荐运费", "实际渠道", "实际运费", "可省", "备注"]
    sheet_head(ws, head, [13, 12, 7, 14, 9, 10, 10, 18, 8, 12, 10, 12, 10, 8, 24], row=4)
    r = 5
    for o in rows:
        b = o["best"]
        a = o["actual"]
        dim = (f"{num(o['L'])}×{num(o['W'])}×{num(o['H'])}"
               if (o["L"] and o["W"] and o["H"]) else "未填")
        memo = []
        if o["channel"] and not a:
            memo.append("实际渠道不在价目表")
        elif a and not a["ok"]:
            memo.append("实际渠道不可用")
        if not o["prov"]:
            memo.append("目的地认不出，偏远按 0 算")
        if o["save"] and o["save"] > 0:
            memo.append(f"换渠道可省 {money(o['save'])}")
        vals = [o["id"], o["customer"], (o["qty"] or 1), dim, o["weight"],
                round(b["vol"], 2) if b and b["vol"] is not None else "",
                b["billable"] if b else "",
                o["dest"], o["prov"] or "", b["ch"] if b else "无可用渠道",
                b["total"] if b else "", o["channel"],
                a["total"] if a and a["ok"] else "",
                o["save"] if o["save"] and o["save"] > 0 else "",
                "；".join(memo)]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            if j in (11, 13, 14):
                c.number_format = "#,##0.00"
            if j in (3, 5, 6, 7):
                c.number_format = "0.##"
        if not b:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = PatternFill("solid", fgColor=WARN_FILL)
        r += 1
    ws.freeze_panes = "A5"

    # --- 比价 ---
    ws = wb.create_sheet("比价")
    title(ws, "渠道比价（每单 × 每个渠道）", 10)
    ws["A2"] = "「可用」= 不可用 的那行写了原因；标黄的是这单最便宜的渠道。基础运费 = 首重价 + 续重档数 × 续重价（按重渠道 = 单价 × 计费重）。"
    ws["A2"].font = Font(size=10, color="555555")
    head = ["订单号", "目的地", "计费重（kg）", "渠道", "基础运费", "燃油附加", "偏远加价",
            "合计", "可用", "说明"]
    sheet_head(ws, head, [13, 16, 10, 12, 11, 10, 10, 10, 8, 36], row=4)
    r = 5
    for o in rows:
        for q in o["quotes"]:
            vals = [o["id"], o["dest"], q["billable"] if q["billable"] else "", q["ch"],
                    q.get("base") if q["ok"] else "",
                    q.get("fuel") if q["ok"] else "",
                    q.get("remote") if q["ok"] else "",
                    q["total"] if q["ok"] else "",
                    "可用" if q["ok"] else "不可用", q["why"] or ("已按最低一票" if q.get("floored") else "")]
            for j, v in enumerate(vals, 1):
                c = ws.cell(r, j, v)
                c.border = border
                if j in (5, 6, 7, 8):
                    c.number_format = "#,##0.00"
                if j == 3:
                    c.number_format = "0.##"
            if o["best"] and q["ok"] and q["ch"] == o["best"]["ch"]:
                ws.cell(r, 9).fill = PatternFill("solid", fgColor=OK_FILL)
            if not q["ok"]:
                ws.cell(r, 10).fill = PatternFill("solid", fgColor=WARN_FILL)
            r += 1
    ws.freeze_panes = "A5"

    # --- 月度汇总 ---
    ws = wb.create_sheet("月度汇总")
    title(ws, "月度汇总（按月份、渠道、目的地、客户）", 7)
    r = 3

    def block(tname, keyname, keyfn):
        nonlocal r
        ws.cell(r, 1, tname).font = Font(bold=True, size=12)
        r += 1
        sheet_head(ws, [keyname, "单数", "件数", "计费重（kg）", "运费（元）", "占运费", "客单价"],
                   [18, 8, 8, 12, 12, 9, 10], row=r)
        r += 1
        g = group_stats(rows, keyfn)
        total = sum(v["cost"] for v in g.values()) or 1
        for k, v in sorted(g.items(), key=lambda x: (-x[1]["cost"], str(x[0]))):
            vals = [k, v["n"], round(v["qty"], 2), round(v["bill"], 2), round(v["cost"], 2),
                    fmt_pct(v["cost"] / total), round(v["cost"] / v["n"], 2) if v["n"] else ""]
            for j, val in enumerate(vals, 1):
                c = ws.cell(r, j, val)
                c.border = border
                if j == 5:
                    c.number_format = "#,##0.00"
            r += 1
        vals = ["合计", len(rows), round(tot["qty"], 2), round(tot["bill"], 2), round(tot["best"], 2),
                "100%", round(tot["best"] / len(rows), 2) if rows else ""]
        for j, val in enumerate(vals, 1):
            c = ws.cell(r, j, val)
            c.font = Font(bold=True)
            c.border = border
            if j == 5:
                c.number_format = "#,##0.00"
        r += 3

    block("按月", "月份", lambda o: f"{o['date']:%Y-%m}" if o["date"] else "未填日期")
    block("按渠道（实际发的渠道，没填按推荐）", "渠道",
          lambda o: o["channel"] or (o["best"]["ch"] if o["best"] else "未指定"))
    block("按目的地（省）", "省份", lambda o: o["prov"] or "认不出")
    block("按客户", "客户", lambda o: o["customer"])

    # --- 异常清单 ---
    ws = wb.create_sheet("异常清单")
    title(ws, "异常清单（超尺寸、超重、目的地不在价目表、系数缺失）", 5)
    head = ["类型", "订单号/渠道", "说明", "怎么处理"]
    sheet_head(ws, head, [26, 18, 46, 46], row=3)
    r = 4
    for it in issues:
        vals = [kind_label(it["kind"]), it["id"], it["text"], it["fix"]]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v)
            c.border = border
            c.alignment = Alignment(wrap_text=True, vertical="top")
        if kind_level(it["kind"]) == "✘":
            ws.cell(r, 1).fill = PatternFill("solid", fgColor=BAD_FILL)
        r += 1
    if not issues:
        ws.cell(4, 1, "没有发现异常。")
    ws.freeze_panes = "A4"
    wb.save(str(out))


# ---------- 说明 Markdown ----------

def build_md(rows, prices, issues, step, src):
    tot = overall(rows)
    L = [f"# 运费说明（{tot['n']} 单 / {num(tot['qty'])} 件）", ""]
    L.append(f"- 数据来源：{src}")
    L.append(f"- 计费口径：体积重 = 长×宽×高 ÷ 体积重系数；计费重 = max(实重, 体积重) 按 "
             f"{num(step)} kg 向上取整；每票 = 首重价 + 续重档数 × 续重价 + 偏远加价，燃油附加加在基础运费上")
    L.append(f"- 计费重合计 {num(tot['bill'])} kg，按最便宜渠道算总运费 {money(tot['best'])} 元，"
             f"平均 {money(tot['best'] / tot['n'] if tot['n'] else 0)} 元/单")
    if tot["n_act"]:
        L.append(f"- 实际发的渠道合计 {money(tot['actual'])} 元；按推荐渠道可省 {money(tot['save'])} 元"
                 if tot["save"] > 0 else
                 f"- 实际发的渠道合计 {money(tot['actual'])} 元，已经是最便宜的走法")
    L.append("")

    L += ["## 一、各渠道报价汇总", "",
          "| 渠道 | 单数 | 计费重（kg） | 运费（元） | 占运费 |", "|---|---:|---:|---:|---:|"]
    g = group_stats(rows, lambda o: o["best"]["ch"] if o["best"] else "无可用渠道")
    for k, v in sorted(g.items(), key=lambda x: -x[1]["cost"]):
        L.append(f"| {k} | {v['n']} | {num(v['bill'])} | {money(v['cost'])} | "
                 f"{fmt_pct(v['cost'] / tot['best'] if tot['best'] else None)} |")
    L.append("")

    L += ["## 二、换渠道能省的（按可省金额排）", ""]
    savers = [o for o in rows if o["save"] and o["save"] > 0]
    if savers:
        L += ["| 订单号 | 目的地 | 实际渠道 | 实际运费 | 推荐渠道 | 推荐运费 | 可省 |",
              "|---|---|---|---:|---|---:|---:|"]
        for o in sorted(savers, key=lambda x: -x["save"])[:15]:
            L.append(f"| {o['id']} | {o['dest']} | {o['channel']} | {money(o['actual']['total'])} | "
                     f"{o['best']['ch']} | {money(o['best']['total'])} | {money(o['save'])} |")
        L.append("")
        L.append(f"全部换到最便宜渠道，这批一共能省 **{money(tot['save'])} 元**。")
    else:
        L.append("实际发的渠道都是这单最便宜的，没有可省空间。")
    L.append("")

    L += ["## 三、分客户", "", "| 客户 | 单数 | 件数 | 计费重（kg） | 运费（元） |", "|---|---:|---:|---:|---:|"]
    g = group_stats(rows, lambda o: o["customer"])
    for k, v in sorted(g.items(), key=lambda x: -x[1]["cost"]):
        L.append(f"| {k} | {v['n']} | {num(v['qty'])} | {num(v['bill'])} | {money(v['cost'])} |")
    L.append("")

    L += ["## 四、分目的地（省）", "", "| 省份 | 单数 | 计费重（kg） | 运费（元） |", "|---|---:|---:|---:|"]
    g = group_stats(rows, lambda o: o["prov"] or "认不出")
    for k, v in sorted(g.items(), key=lambda x: -x[1]["cost"]):
        L.append(f"| {k} | {v['n']} | {num(v['bill'])} | {money(v['cost'])} |")
    L.append("")

    L += ["## 五、异常", ""]
    if issues:
        L.append(f"共 {len(issues)} 条，其中 ✘ {issue_count(issues)[0]} 条、⚠ {issue_count(issues)[1]} 条：")
        for it in issues[:12]:
            L.append(f"- {kind_label(it['kind'])}｜{it['id']}：{it['text']} → {it['fix']}")
        if len(issues) > 12:
            L.append(f"- …另有 {len(issues) - 12} 条，见 Excel 的「异常清单」")
    else:
        L.append("没有异常。")
    L.append("")

    L += ["## 六、口径和没算的", "",
          "- 体积重按单件算，乘件数后再和总实重取大；计费重是一次取整，不是每件分别取整。",
          "- 首重续重按整票算：计费重不超过首重就只收首重价。",
          "- 燃油附加只加在基础运费上，不加在偏远加价和最低一票上。",
          "- 「按重」渠道按 元/kg × 计费重算，最低一票兜底。",
          "- 不算：保价费、代收货款、上楼费、退件费、异形件加价、节假日附加、月结折扣，"
          "这些按合同另计。",
          "",
          "> 运费是估算：实际以承运商对账单为准，偏远地区和限长限重以承运商当期规则为准。"]
    return "\n".join(L) + "\n"


# ---------- 命令 ----------

def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    osh = read_sheets(f)
    pick_o = pick(osh, ORDER_ALIASES, ORDER_ORDER, ("id", "weight"), ("明细", "发货", "订单"),
                  ("价目", "报价", "渠道", "规则"), getattr(a, "sheet", None), "发货明细")
    if pick_o is None:
        raise hk.UserError("没认出收货明细表：第一行至少要写「订单号」「实重」，再带上「件数」"
                           "「长/宽/高」或「尺寸」「目的地」「渠道」；没有示例数据可以先跑 sample。")
    oname, orows, ohrow, ocols = pick_o

    if getattr(a, "price", None):
        pf = hk.need_file(a.price, ".xlsx", ".xlsm", ".csv")
        psh = read_sheets(pf)
        src_p = f"{pf.name}"
    else:
        psh = osh
        src_p = f"{f.name}"
    pick_p = pick(psh, PRICE_ALIASES, PRICE_ORDER, ("channel", "first_p"), ("价目", "报价", "渠道"),
                  ("明细", "发货", "订单"), getattr(a, "price_sheet", None), "价目表")
    if pick_p is None:
        raise hk.UserError("没认出渠道价目表：第一行至少要写「渠道」「首重价」，再带上「续重价」"
                           "「体积重系数」「燃油附加」「限长」「限重」；可以单独一个文件当第二个参数传。")
    pname, prows, phrow, pcols = pick_p

    orders = parse_orders(orows, ohrow, ocols)
    prices = parse_prices(prows, phrow, pcols)
    if not prices:
        raise hk.UserError("价目表里没有有效渠道行：至少要有渠道名和首重价")
    step = a.step if getattr(a, "step", None) else 1.0
    if step not in (0.5, 1.0, 0.1):
        raise hk.UserError("--step 只支持 0.5、1 或 0.1（kg）")
    return {"src_o": f"{f.name}（工作表「{oname}」）",
            "src_p": f"{src_p}（工作表「{pname}」）",
            "ohrow": ohrow, "phrow": phrow, "orders": orders, "prices": prices, "step": step}


def print_read(ctx):
    print(f"读明细：{ctx['src_o']}（表头第 {ctx['ohrow'] + 1} 行，{len(ctx['orders'])} 单）")
    print(f"读价目：{ctx['src_p']}（表头第 {ctx['phrow'] + 1} 行，{len(ctx['prices'])} 条渠道）")
    print("计费口径：体积重 = 长×宽×高÷系数，计费重取 max(实重, 体积重) 按 "
          f"{num(ctx['step'])} kg 向上取整，燃油附加只加在基础运费上")


def cmd_check(a):
    ctx = load(a)
    print_read(ctx)
    rows = compute(ctx["orders"], ctx["prices"], ctx["step"])
    issues = audit(rows, ctx["prices"])
    tot = overall(rows)

    names = [p["name"] for p in ctx["prices"]]
    print("\n价目表：" + "、".join(names))
    if not issues:
        print("\n没发现问题：尺寸、重量、目的地、系数都齐，可以直接 calc 出表。")
    else:
        print_issues(issues)
    nbad, nwarn = issue_count(issues)
    print(f"\n汇总：{len(rows)} 单、{num(tot['qty'])} 件、计费重 {num(tot['bill'])} kg，"
          f"最省运费 {money(tot['best'])} 元；✘ {nbad} 条，⚠ {nwarn} 条")
    if nbad:
        print("先改 ✘ 的，再跑一遍 check；改完再 calc，比价才准。")
    return 0


def cmd_calc(a):
    ctx = load(a)
    print_read(ctx)
    rows = compute(ctx["orders"], ctx["prices"], ctx["step"])
    issues = audit(rows, ctx["prices"])
    tot = overall(rows)

    print("\n各单比价（只列最便宜的和实际发的）：")
    out = []
    for o in rows:
        b = o["best"]
        a_ = o["actual"]
        out.append([o["id"], clip(o["dest"], 12),
                    num(b["billable"]) if b else "—",
                    b["ch"] if b else "无可用渠道",
                    money(b["total"]) if b else "—",
                    o["channel"] or "—",
                    money(a_["total"]) if a_ and a_["ok"] else "—",
                    money(o["save"]) if o["save"] and o["save"] > 0 else ""])
    print_table(["订单号", "目的地", "计费重", "推荐渠道", "推荐运费", "实际渠道", "实际运费", "可省"],
                out, right=(2, 4, 6, 7))

    print(f"\n汇总：{tot['n']} 单、{num(tot['qty'])} 件、计费重 {num(tot['bill'])} kg；"
          f"最省总运费 {money(tot['best'])} 元（平均 {money(tot['best'] / tot['n'] if tot['n'] else 0)} 元/单）")
    if tot["n_act"]:
        print(f"      实际渠道合计 {money(tot['actual'])} 元，按推荐渠道可省 {money(tot['save'])} 元")
    risky = [o for o in rows if not o["best"]]
    if risky:
        print(f"      有 {len(risky)} 单没有任何渠道能走（看异常清单）")
    nbad, nwarn = issue_count(issues)
    if nbad or nwarn:
        print(f"异常：✘ {nbad} 条、⚠ {nwarn} 条（跑 check 看怎么处理）")

    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx = hk.new_path(outdir / "运费表.xlsx")
    md = hk.new_path(outdir / "运费说明.md")
    write_xlsx(xlsx, rows, ctx["prices"], issues, ctx["step"],
               f"{ctx['src_o']}；价目 {ctx['src_p']}")
    md.write_text(build_md(rows, ctx["prices"], issues, ctx["step"],
                           f"{ctx['src_o']}；价目 {ctx['src_p']}"), encoding="utf-8")
    print("\n已生成：")
    print(f"  {xlsx}")
    print("    4 张表：明细（每单推荐结果）、比价（每单×每渠道）、"
          "月度汇总（按月/渠道/目的地/客户）、异常清单")
    print(f"  {md}（汇总、可省金额、分客户/目的地、异常、口径）")
    print("\n下一步：先把异常清单里的超尺寸、超重、目的地不可达处理掉；"
          "换渠道能省的钱按客户核对一遍再执行。")
    print("\n" + DISCLAIM)
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()

    price_rows = [
        ("顺丰标快", "首重续重", 1, 12, 1, 2.0, 6000, 10, "新疆、西藏、青海、内蒙古、宁夏、甘肃",
         0.08, 12, "全国", 150, 30),
        ("中通快递", "首重续重", 1, 8, 1, 1.5, 8000, 8, "新疆、西藏、青海", 0, 8, "全国", 120, 20),
        ("德邦大件", "按重", 1, 0, 1, 2.2, 6000, 15, "新疆、西藏、内蒙古", 0, 30, "全国", 200, 60),
        ("极兔速递", "首重续重", 1, 7, 1, 1.2, None, 6, "新疆、西藏", 0, 7,
         "广东、浙江、江苏、上海", 100, 20),
    ]
    phead = ["渠道", "计费方式", "首重", "首重价", "续重单位", "续重价", "体积重系数", "偏远加价",
             "偏远地区", "燃油附加", "最低一票", "覆盖省份", "限长", "限重"]
    wb = Workbook()
    ws = wb.active
    ws.title = "渠道价目表"
    for j, h in enumerate(phead, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, row in enumerate(price_rows, 2):
        for j, v in enumerate(row, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([12, 10, 7, 9, 9, 9, 11, 9, 32, 9, 9, 26, 7, 7], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws = wb.create_sheet("发货明细")
    ohead = ["订单号", "发货日期", "客户", "件数", "长", "宽", "高", "实重", "目的地", "渠道"]
    for j, h in enumerate(ohead, 1):
        c = ws.cell(1, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor=HEAD_FILL)
        c.alignment = Alignment(horizontal="center", vertical="center")
    orders = [
        ("SO-1001", date(2026, 11, 3), "杭州云仓", 2, 40, 30, 20, 3, "浙江杭州", "中通快递"),
        ("SO-1002", date(2026, 11, 6), "深圳华强", 1, 60, 40, 30, 5, "广东深圳", "顺丰标快"),
        ("SO-1003", date(2026, 11, 11), "杭州云仓", 1, 50, 40, 30, 2, "新疆乌鲁木齐", "顺丰标快"),
        ("SO-1004", date(2026, 11, 15), "北京星光", 3, 20, 20, 20, 1, "北京朝阳", "中通快递"),
        ("SO-1005", date(2026, 12, 1), "深圳华强", 1, 180, 40, 30, 25, "江苏南京", "德邦大件"),
        ("SO-1006", date(2026, 12, 2), "北京星光", 1, 30, 20, 10, 1, "香港九龙", "顺丰标快"),
        ("SO-1007", date(2026, 12, 3), "杭州云仓", 1, 40, 30, 20, 3, "上海浦东", "极兔速递"),
        ("SO-1008", date(2026, 12, 4), "深圳华强", 2, 50, 50, 50, 40, "四川成都", "德邦大件"),
    ]
    for i, row in enumerate(orders, 2):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j == 2:
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([12, 12, 12, 7, 7, 7, 7, 8, 16, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    xlsx = hk.new_path(outdir / "发货与价目.xlsx")
    wb.save(str(xlsx))
    print(f"已存：{xlsx}")
    print("两张表：渠道价目表（4 条渠道）、发货明细（8 单，2026-11 到 2026-12）")
    print("这份示例故意留了几处问题，用来看 check 和异常清单：")
    print("  · 极兔速递的体积重系数空着（价目表要补 6000 或 8000）")
    print("  · SO-1005 最长边 180cm，超过顺丰（150）和中通（120）的限长")
    print("  · SO-1008 单件 40kg，超过顺丰（30）和中通（20）的限重")
    print("  · SO-1006 发香港，全国渠道不覆盖，要单独报价")
    print("  · SO-1007 实际发的是极兔，但极兔的体积重系数空着，比价里用不了")
    print("\n接着跑：check 发货与价目.xlsx　→　calc 发货与价目.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            can = "能读明细和价目表、能写运费 Excel"
        except Exception:  # noqa: BLE001
            can = "能 import，但写不了文件"
            ok = False
        print(f"openpyxl {openpyxl.__version__}：{can}")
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
        print(f"工程目录识别：{mod.parent.parent.name}（find / list 靠它找同目录的技能）")
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺东西，先按上面的提示处理。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="fc.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("check", help="数据检查：超尺寸、超重、目的地、系数、渠道")
    c.add_argument("file")
    c.add_argument("price", nargs="?", help="渠道价目表（不写就在同一个工作簿里找）")
    c.add_argument("--sheet", help="发货明细在第几张工作表")
    c.add_argument("--price-sheet", help="价目表在第几张工作表")
    c.add_argument("--step", type=float, help="计费重进位：1（默认）或 0.5 kg")

    c = s.add_parser("calc", help="算运费、比价，出运费表 Excel 和说明")
    c.add_argument("file")
    c.add_argument("price", nargs="?")
    c.add_argument("--sheet")
    c.add_argument("--price-sheet")
    c.add_argument("--step", type=float)
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("sample", help="造一份示例发货明细和价目表（故意留几处问题）")
    c.add_argument("--out-dir")

    return hk.run(p, {"check": cmd_check, "calc": cmd_calc, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
