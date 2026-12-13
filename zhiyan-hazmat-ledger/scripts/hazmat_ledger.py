"""危化品出入库台账：读危化品清单（品名、CAS 号、危险类别、临界量、存放库位、MSDS 编号、检验到期日）
和出入库记录（日期、品名、方向、数量、单位、经办人、用途、供应商或领用部门），按品名逐笔算库存
余额（单位统一换算成吨），期末库存对比临界量判超量存放；按危险类别汇总库存和出入库总量；查负库存、
无 MSDS 编号、检验到期在 30 天内或已过期、临界量为空、单位无法识别、同一品名 CAS 号不一致；
出危化品台账、库存平衡表、风险提示三个 Excel。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("危化品台账只按表里的清单和出入库记录算：库存数量以仓库实物和出入库单为准，临界量按本单位"
            "安全评价或备案的数值填；超量存放、检验到期只是提示，处置要按危化品管理制度和监管要求走。")

DEF_WARN_DAYS = 30     # 检验到期前多少天提醒
HAZ_FILE = "hazmat.xlsx"
MOVE_FILE = "movements.xlsx"
TON = Decimal("0.001")
CENT = Decimal("0.001")   # 吨保留三位（千克精度）
ZERO = Decimal("0")

# ---------- 表头 ----------

HAZ_ALIASES = {
    "name": ("品名", "危化品名称", "化学品名称", "名称", "物品名称", "危险化学品"),
    "cas": ("CAS 号", "CAS号", "CAS", "CAS 编号", "CAS登记号", "CAS No"),
    "cls": ("危险类别", "类别", "危险性类别", "危险货物类别", "火灾危险性", "危险品类别"),
    "limit": ("临界量", "临界量（吨）", "临界量吨", "储存临界量", "临界值", "临界储量"),
    "loc": ("存放库位", "库位", "存放位置", "存放地点", "仓位", "储存场所"),
    "msds": ("MSDS 编号", "MSDS编号", "MSDS", "安全技术说明书编号", "SDS 编号", "MSDS No"),
    "expiry": ("检验到期日", "检验到期", "检验日期", "定期检验到期日", "检验有效期", "复检日期"),
    "init": ("期初库存", "期初", "期初数量", "上期结存", "期初结存", "上月结存"),
    "note": ("备注", "说明", "备注说明"),
}
HAZ_ORDER = ["name", "cas", "cls", "limit", "loc", "msds", "expiry", "init", "note"]

MOVE_ALIASES = {
    "date": ("日期", "出入库日期", "入库日期", "出库日期", "发生日期", "业务日期", "时间"),
    "name": ("品名", "危化品名称", "化学品名称", "名称", "物品名称", "危险化学品"),
    "dir": ("方向", "出入库", "类型", "出入库类型", "业务类型", "收付", "增减"),
    "qty": ("数量", "入库数量", "出库数量", "本次数量", "变动数量"),
    "unit": ("单位", "计量单位", "数量单位"),
    "person": ("经办人", "经手人", "仓管员", "领用人", "操作人"),
    "use": ("用途", "事由", "使用用途", "领用用途", "用在哪"),
    "party": ("供应商或领用部门", "供应商", "领用部门", "供货单位", "供应单位",
              "使用部门", "领用单位", "往来单位"),
    "note": ("备注", "说明", "备注说明"),
}
MOVE_ORDER = ["date", "name", "dir", "qty", "unit", "person", "use", "party", "note"]

HAZ_NAME = {"name": "品名", "cas": "CAS 号", "cls": "危险类别", "limit": "临界量",
            "loc": "存放库位", "msds": "MSDS 编号", "expiry": "检验到期日",
            "init": "期初库存", "note": "备注"}
MOVE_NAME = {"date": "日期", "name": "品名", "dir": "方向", "qty": "数量", "unit": "单位",
             "person": "经办人", "use": "用途", "party": "供应商或领用部门", "note": "备注"}

DIR_IN = ("入库", "进库", "进货", "购入", "采购", "收入", "领入", "调入", "退回", "盘盈")
DIR_OUT = ("出库", "领用", "领料", "使用", "消耗", "发出", "调出", "销售", "盘亏", "报废")

# 单位 → 折吨系数（危化品按质量计，升、毫升这类体积单位要先乘密度，脚本不猜密度）
UNIT_FACTORS = {
    "吨": Decimal("1"), "t": Decimal("1"), "ton": Decimal("1"),
    "千克": TON, "公斤": TON, "kg": TON, "kgs": TON,
    "克": Decimal("0.000001"), "g": Decimal("0.000001"),
    "斤": Decimal("0.0005"),
}
UNIT_NAME = {"吨": "吨", "t": "吨", "ton": "吨", "千克": "千克", "公斤": "千克", "kg": "千克",
             "kgs": "千克", "克": "克", "g": "克", "斤": "斤"}

DATE_RE = re.compile(
    r"(?P<y4>\d{4})\s*[-/.年]\s*(?P<m4>\d{1,2})\s*[-/.月]\s*(?P<d4>\d{1,2})\s*日?"
    r"|(?<!\d)(?P<y8>\d{4})(?P<m8>\d{2})(?P<d8>\d{2})(?!\d)"
)
CAS_RE = re.compile(r"^\d{2,7}-\d{2}-\d$")
EXCEL_EPOCH = date(1899, 12, 30)


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


def detect_columns(headers, aliases, order):
    hs = [norm(h) for h in headers]
    # 别名也过一遍 norm：CAS 号、MSDS 编号这种带英文和空格的才认得出
    al = {role: tuple(norm(a) for a in names) for role, names in aliases.items()}
    found, used = {}, set()
    for role in order:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in al[role]:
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
            hit = [a for a in al[role] if a and a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def score_haz(cols):
    if "name" not in cols:
        return -1
    if not any(k in cols for k in ("limit", "cas", "msds", "cls")):
        return -1
    return len(cols) + (2 if "limit" in cols else 0) + (1 if "cas" in cols else 0)


def score_move(cols):
    if "name" not in cols:
        return -1
    if not any(k in cols for k in ("qty", "dir", "date")):
        return -1
    sc = len(cols) + (2 if "dir" in cols else 0) + (2 if "qty" in cols else 0)
    return sc + (2 if "unit" in cols else 0)


def find_header(rows, aliases, order, scorer):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, aliases, order)
        sc = scorer(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


# ---------- 读文件 ----------

def open_book(f, sheet=None):
    """一次读进所有工作表：清单和出入库记录常常就在同一个文件里"""
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        import csv
        import io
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


# ---------- 日期和数量 ----------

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


def to_dec(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, Decimal):
        return v
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).strip()
    for ch in ("￥", "¥", "元", "RMB", "rmb", ",", "，", " ", " ", "　"):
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


def q(x):
    return (x if isinstance(x, Decimal) else Decimal(str(x))).quantize(CENT, rounding=ROUND_HALF_UP)


def dsum(xs):
    return q(sum(xs, ZERO))


def ton(x):
    return "—" if x is None else f"{x:,.3f}"


def fmt_d(d):
    return "" if d is None else d.isoformat()


def dir_of(text):
    t = norm(text)
    if not t:
        return "?"
    if any(k in t for k in DIR_OUT):
        return "out"
    if any(k in t for k in DIR_IN):
        return "in"
    return "?"


def unit_of(text):
    """返回 (折吨系数, 标准单位名)；认不出返回 (None, 原文)"""
    t = norm(text)
    if not t:
        return None, ""
    if t in UNIT_FACTORS:
        return UNIT_FACTORS[t], UNIT_NAME[t]
    return None, str(text).strip()


# ---------- 解析 ----------

def parse_haz(rows, hrow, cols):
    items, probs = {}, []

    def g(row, role):
        j = cols.get(role)
        return row[j] if j is not None and j < len(row) else None

    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        name = str(g(row, "name") or "").strip()
        if not name or name.startswith(("合计", "小计", "总计", "本页合计")):
            if name:
                continue
            if any(str(v or "").strip() for v in row):
                probs.append(("⚠", "清单", i + 1, "这一行没有品名",
                              "品名必填：出入库记录按品名对清单，没有品名的行用不上"))
            continue
        key = norm(name)
        rec = {"row": i + 1, "name": name,
               "cas": str(g(row, "cas") or "").strip(),
               "cls": str(g(row, "cls") or "").strip() or "未分类",
               "loc": str(g(row, "loc") or "").strip(),
               "msds": str(g(row, "msds") or "").strip(),
               "note": str(g(row, "note") or "").strip(),
               "limit": to_dec(g(row, "limit")),
               "init": to_dec(g(row, "init")),
               "expiry": parse_date(g(row, "expiry"))}
        if rec["limit"] is not None:
            rec["limit"] = q(rec["limit"])
        if rec["init"] is not None:
            rec["init"] = q(rec["init"])
        if key in items:
            first = items[key]
            first.setdefault("dups", []).append(rec)
            if norm(first["cas"]) != norm(rec["cas"]) and (first["cas"] or rec["cas"]):
                probs.append(("✘", name, i + 1,
                              f"同一品名「{name}」的 CAS 号不一致："
                              f"第 {first['row']} 行是 {first['cas'] or '（空）'}，这一行是 {rec['cas'] or '（空）'}",
                              "同一种化学品只能有一个 CAS 号：核对哪个是抄错的并改正；"
                              "库存按第一次出现的那行算，临界量也按那一行"))
            if first["limit"] is not None and rec["limit"] is not None \
                    and first["limit"] != rec["limit"]:
                probs.append(("⚠", name, i + 1,
                              f"同一品名的临界量不一致：第 {first['row']} 行 {ton(first['limit'])} 吨，"
                              f"这一行 {ton(rec['limit'])} 吨",
                              "临界量按备案或者安全评价的数值统一填；脚本按第一行的算"))
            continue
        items[key] = rec
    return items, probs


def parse_moves(rows, hrow, cols):
    out = []

    def g(row, role):
        j = cols.get(role)
        return row[j] if j is not None and j < len(row) else None

    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []
        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        name = str(g(row, "name") or "").strip()
        if name.startswith(("合计", "小计", "总计", "本页合计")):
            continue
        out.append({"row": i + 1, "name": name,
                    "dir_raw": str(g(row, "dir") or "").strip(),
                    "unit_raw": str(g(row, "unit") or "").strip(),
                    "person": str(g(row, "person") or "").strip(),
                    "use": str(g(row, "use") or "").strip(),
                    "party": str(g(row, "party") or "").strip(),
                    "note": str(g(row, "note") or "").strip(),
                    "date": parse_date(g(row, "date")),
                    "qty": to_dec(g(row, "qty")),
                    "raw": {"date": g(row, "date"), "qty": g(row, "qty")}})
    return out


# ---------- 计算 ----------

def analyze(moves, haz, today, warn_days=DEF_WARN_DAYS, extra=None):
    rows = [dict(m) for m in moves]
    problems = list(extra or [])

    def add(lv, who, row, what, fix):
        problems.append({"lv": lv, "who": who, "row": row, "what": what, "fix": fix})

    # 清单本身的检查
    for key, h in haz.items():
        if h["limit"] is None:
            add("⚠", h["name"], h["row"], "（危化品清单）没有填临界量",
                "按危险化学品重大危险源辨识或本单位备案的临界量填上（吨）；"
                "没有临界量就判断不了超量存放")
        if not h["msds"]:
            add("✘", h["name"], h["row"], "（危化品清单）没有 MSDS 编号",
                "补上安全技术说明书编号（MSDS/SDS）：一企一档、监管检查都要查，"
                "没有 MSDS 的化学品不能入库")
        if h["cas"] and not CAS_RE.match(h["cas"]):
            add("⚠", h["name"], h["row"], f"（危化品清单）CAS 号格式不像标准格式：{h['cas']}",
                "标准写法是 7664-93-9（2–7 位数字-2 位-1 位校验位）")
        if h["expiry"] is not None:
            left = (h["expiry"] - today).days
            if left < 0:
                add("✘", h["name"], h["row"],
                    f"（危化品清单）检验已过期 {-left} 天（到期 {fmt_d(h['expiry'])}）",
                    "停用并安排检验：储存容器、安全阀、压力表这类定期检验过期的，"
                    "不能继续存放或使用")
            elif left <= warn_days:
                add("⚠", h["name"], h["row"],
                    f"（危化品清单）检验还有 {left} 天到期（{fmt_d(h['expiry'])}）",
                    f"{warn_days} 天内到期：提前联系检验机构排期，别等过期再停用")

    # 逐笔转换
    for m in rows:
        who = m["name"] or "记录"
        h = haz.get(norm(m["name"])) if m["name"] else None
        m["haz"] = h
        if not m["name"]:
            add("✘", who, m["row"], "没填品名", "品名必填：靠它对危化品清单")
        elif h is None:
            add("✘", who, m["row"], f"品名「{m['name']}」在危化品清单里找不到",
                "先在清单里补上这个化学品的 CAS、类别、临界量；清单里没有的，库存算不进平衡表")
        if m["date"] is None:
            add("✘", who, m["row"],
                f"日期认不出：{m['raw']['date'] if m['raw']['date'] is not None else '（空）'}",
                "改成 2026-12-05、2026/12/5、2026年12月5日、20261205 或 Excel 日期；逐笔余额按日期排序")
        d = dir_of(m["dir_raw"])
        m["dir"] = d
        if d == "?":
            add("✘", who, m["row"],
                f"方向认不出：{m['dir_raw'] or '（空）'}",
                "方向只能写入库或出库（也认 进货/购入、领用/使用/消耗）")
        qty = m["qty"]
        if qty is None:
            add("✘", who, m["row"],
                f"数量认不出：{m['raw']['qty'] if m['raw']['qty'] is not None else '（空）'}",
                "只写数字（2.5、600、1,200），别写「两吨半」「约 500」")
            qty = ZERO
        elif qty <= 0:
            add("✘", who, m["row"], f"数量是 {qty:,.3f}，不是正数",
                "入库、出库的数量都写正数，方向靠「方向」列区分；负数会把库存算反")
            qty = ZERO
        m["qty_s"] = qty
        factor, uname = unit_of(m["unit_raw"])
        m["factor"] = factor
        m["unit_n"] = uname
        if factor is None:
            if not str(m["unit_raw"]).strip():
                add("✘", who, m["row"], "没填单位",
                    "单位写吨、千克（公斤）、克或斤；没单位的记录没法折成吨，不计入库存")
            else:
                add("✘", who, m["row"],
                    f"单位「{m['unit_raw']}」认不出，折不成吨",
                    "危化品按质量折吨：吨 = 1、千克（公斤）= 0.001、克 = 0.000001、斤 = 0.0005。"
                    "升、毫升、桶这类体积单位要先按密度换算成质量再填")
            m["tons"] = None
        else:
            m["tons"] = q(qty * factor)

    usable = [m for m in rows if m["tons"] is not None and m["dir"] in ("in", "out")]
    usable.sort(key=lambda m: (m["date"] or date(1900, 1, 1), m["row"]))
    rows.sort(key=lambda m: (m["date"] or date(1900, 1, 1), m["row"]))
    # 台账按品名分组显示：同一个品名的余额挨着看才连贯；认不出品名的排在最后
    order_idx = {key: i for i, key in enumerate(haz)}
    last = len(haz) + 1
    rows.sort(key=lambda m: (order_idx.get(norm((m["haz"] or {}).get("name", "")), last),
                             m["date"] or date(1900, 1, 1), m["row"]))

    # 逐笔余额（按品名）
    bal = {}
    for key, h in haz.items():
        bal[key] = h["init"] if h["init"] is not None else ZERO
    peak = {key: bal[key] for key in haz}
    for m in rows:
        h = m["haz"]
        if h is None or m["tons"] is None or m["dir"] not in ("in", "out"):
            m["bal"] = None
            continue
        key = norm(h["name"])
        if m["dir"] == "in":
            bal[key] = q(bal[key] + m["tons"])
        else:
            bal[key] = q(bal[key] - m["tons"])
        m["bal"] = bal[key]
        if bal[key] > peak[key]:
            peak[key] = bal[key]
        if bal[key] < 0 and not m.get("_neg"):
            m["_neg"] = True
            add("✘", m["name"], m["row"],
                f"出库 {ton(m['tons'])} 吨后库存变成 {ton(bal[key])} 吨（负库存）",
                "出库超过了当时库存：核对是不是入库单漏记、数量抄错，或者同一批货重复出库；"
                "先把入库补齐再出库，负库存对不上账也过不了检查")

    # 汇总
    per_item = {}
    for key, h in haz.items():
        per_item[key] = {"h": h, "in": ZERO, "out": ZERO, "end": bal[key],
                         "peak": peak[key], "init": h["init"] if h["init"] is not None else ZERO,
                         "n": 0, "over": False, "excess": ZERO}
    for m in usable:
        h = m["haz"]
        if h is None:
            continue
        p = per_item[norm(h["name"])]
        p["n"] += 1
        if m["dir"] == "in":
            p["in"] = q(p["in"] + m["tons"])
        else:
            p["out"] = q(p["out"] + m["tons"])

    for key, p in per_item.items():
        h = p["h"]
        gap = q(p["init"] + p["in"] - p["out"] - p["end"])
        p["gap"] = gap
        if h["limit"] is not None and p["end"] > h["limit"]:
            p["over"] = True
            p["excess"] = q(p["end"] - h["limit"])
            add("✘", h["name"], h["row"],
                f"（危化品清单）期末库存 {ton(p['end'])} 吨，超过临界量 {ton(h['limit'])} 吨，"
                f"多出 {ton(p['excess'])} 吨",
                "超量存放就是重大危险源，按制度降库存或者办重大危险源备案；"
                "先停一批入库、尽快领用，别继续堆在库里")

    # 按危险类别
    per_cls = {}
    for key, p in per_item.items():
        h = p["h"]
        c = per_cls.setdefault(h["cls"], {"n": 0, "in": ZERO, "out": ZERO, "end": ZERO,
                                          "limit": ZERO, "over": 0, "items": []})
        c["n"] += 1
        c["in"] = q(c["in"] + p["in"])
        c["out"] = q(c["out"] + p["out"])
        c["end"] = q(c["end"] + p["end"])
        if h["limit"] is not None:
            c["limit"] = q(c["limit"] + h["limit"])
        if p["over"]:
            c["over"] += 1
        c["items"].append(h["name"])

    total_end = dsum(p["end"] for p in per_item.values())
    total_in = dsum(p["in"] for p in per_item.values())
    total_out = dsum(p["out"] for p in per_item.values())
    over_items = [p for p in per_item.values() if p["over"]]
    unknown_moves = [m for m in rows if m["haz"] is None]

    order = {"✘": 0, "⚠": 1, "·": 2}
    problems.sort(key=lambda p: (order[p["lv"]], p["row"] or 0))

    return {"rows": rows, "haz": haz, "per_item": per_item, "per_cls": per_cls,
            "problems": problems, "today": today, "warn_days": warn_days,
            "end": total_end, "in": total_in, "out": total_out,
            "over": over_items, "unknown": unknown_moves,
            "n_moves": len([m for m in rows if m["tons"] is not None and m["tons"] > 0
                            and m["dir"] in ("in", "out") and m["haz"] is not None])}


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
        print("  ".join(pad(v, widths[i], right=(i > 0 and bool(re.fullmatch(r"-?[\d,.]+", str(v)))))
                       for i, v in enumerate(r)))


# ---------- Excel ----------

def style_head(ws, row, n, fill):
    from openpyxl.styles import Alignment, Font
    for j in range(1, n + 1):
        c = ws.cell(row, j)
        c.font = Font(bold=True)
        c.fill = fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def build_ledger(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "出入库明细"
    head = ["序号", "日期", "品名", "CAS 号", "危险类别", "方向", "数量", "单位",
            "折吨系数", "数量（吨）", "库存余额（吨）", "经办人", "用途",
            "供应商/领用部门", "备注"]
    ws.append([f"危化品出入库明细（{meta['n_haz']} 种、{len(res['rows'])} 条记录，按品名分组，按 {meta['today']} 算）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    style_head(ws, 3, len(head), head_fill)
    r0 = 4
    for i, m in enumerate(res["rows"], 1):
        h = m["haz"] or {}
        note = m["note"]
        if m["tons"] is None:
            note = "单位认不出，未折成吨，不计入库存" + ("；" + note if note else "")
        elif h is None:
            note = "品名不在清单，不计入平衡表" + ("；" + note if note else "")
        ws.append([i, fmt_d(m["date"]), m["name"], h.get("cas", ""), h.get("cls", ""),
                   "入库" if m["dir"] == "in" else ("出库" if m["dir"] == "out" else "认不出"),
                   float(m["qty_s"]) if m["qty_s"] is not None else None,
                   m["unit_raw"], float(m["factor"]) if m["factor"] is not None else None,
                   float(m["tons"]) if m["tons"] is not None else None,
                   float(m["bal"]) if m["bal"] is not None else None,
                   m["person"], m["use"], m["party"], note])
        r = r0 + i - 1
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = box
        ws.cell(r, 7).number_format = "#,##0.###"
        ws.cell(r, 9).number_format = "#,##0.######"
        ws.cell(r, 10).number_format = "#,##0.000"
        ws.cell(r, 11).number_format = "#,##0.000;[Red]-#,##0.000"
        if m["bal"] is not None and m["bal"] < 0:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = red
        elif m["tons"] is None or h is None:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = yellow
    tot = r0 + len(res["rows"])
    ws.cell(tot, 1, "合计").font = Font(bold=True)
    ws.cell(tot, 3, f"共 {len(res['rows'])} 笔（入库 {ton(res['in'])} 吨 / 出库 {ton(res['out'])} 吨）"
            ).font = Font(bold=True)
    ws.cell(tot, 11, float(res["end"])).number_format = "#,##0.000"
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).font = Font(bold=True)
        ws.cell(tot, j).fill = green
        ws.cell(tot, j).border = box
    for j, w in enumerate([6, 11, 16, 13, 14, 7, 10, 8, 9, 11, 12, 9, 16, 18, 30], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "D4"

    # 口径说明
    ws2 = wb.create_sheet("口径说明")
    ws2["A1"] = "这份台账怎么算的"
    ws2["A1"].font = Font(bold=True, size=14)
    lines = [
        ("单位换算", "全部折成吨：吨 = 1、千克（公斤/kg）= 0.001、克 = 0.000001、斤 = 0.0005；"
                     "升、毫升、桶这类体积单位要先按密度换算成质量，脚本不猜密度"),
        ("逐笔余额", "按品名分组、按日期排序后逐笔滚动：入库加、出库减，期初库存没有就按 0 起"),
        ("期末库存", "该品名最后一笔的余额；平衡表里 期末 = 期初 + 入库合计 − 出库合计"),
        ("超量存放", "期末库存 > 临界量就标「超量存放」，超出量和倍数是期末 ÷ 临界量"),
        ("最大库存", "过程中出现过的最高余额，用来发现「曾经超量、后来领用掉了」的情况"),
        ("类别汇总", "按「危险类别」把品名的入库、出库、期末库存加总；没填类别的记「未分类」"),
        ("未计入", "单位认不出、方向认不出、品名不在清单的记录不进平衡表，只在台账和风险提示里列出来"),
        ("提醒", "超量存放、负库存、检验过期都是风险信号，处理要按危化品管理制度走，"
                "不是改完表就没事了"),
    ]
    for i, (k, v) in enumerate(lines, 3):
        ws2.cell(i, 1, k).font = Font(bold=True)
        ws2.cell(i, 1).border = box
        ws2.cell(i, 2, v).border = box
        ws2.cell(i, 2).alignment = Alignment(wrap_text=True, vertical="top")
        ws2.merge_cells(start_row=i, start_column=2, end_row=i, end_column=4)
    ws2.column_dimensions["A"].width = 12
    ws2.column_dimensions["B"].width = 46

    # 单位换算表
    ws3 = wb.create_sheet("单位换算")
    ws3.append(["单位", "折吨系数", "例子"])
    style_head(ws3, 1, 3, head_fill)
    for unit, f, eg in [("吨 / t", Decimal("1"), "2.5 吨 = 2.500 吨"),
                        ("千克 / 公斤 / kg", Decimal("0.001"), "600 千克 = 0.600 吨"),
                        ("克 / g", Decimal("0.000001"), "500000 克 = 0.500 吨"),
                        ("斤", Decimal("0.0005"), "2000 斤 = 1.000 吨"),
                        ("升 / 毫升 / 桶", None, "体积单位：先按密度换算成质量再填，脚本不猜密度")]:
        ws3.append([unit, float(f) if f is not None else "不支持", eg])
    for r in range(2, 7):
        for j in range(1, 4):
            ws3.cell(r, j).border = box
        ws3.cell(r, 2).number_format = "0.######"
        if r == 6:
            ws3.cell(r, 2).fill = red
    for j, w in enumerate([20, 14, 52], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))


def build_balance(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "按品名"
    head = ["品名", "CAS 号", "危险类别", "存放库位", "MSDS 编号", "检验到期日",
            "临界量（吨）", "期初（吨）", "入库合计（吨）", "出库合计（吨）", "期末库存（吨）",
            "最大库存（吨）", "是否超量", "超出量（吨）", "倍数", "平衡差额"]
    ws.append([f"库存平衡表·按品名（{meta['n_haz']} 种，按 {meta['today']} 算）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append(["期末 = 期初 + 入库 − 出库；是否超量按期末库存对比临界量，最大库存只做参考"])
    ws.append(head)
    style_head(ws, 3, len(head), head_fill)
    i = 0
    for key, p in res["per_item"].items():
        h = p["h"]
        i += 1
        if h["limit"] is None:
            flag = "未设临界量"
        elif p["over"]:
            flag = "超量存放"
        else:
            flag = "正常"
        ratio = f"{p['end'] / h['limit']:.2f} 倍" if h["limit"] and h["limit"] != 0 else ""
        ws.append([h["name"], h["cas"], h["cls"], h["loc"], h["msds"], fmt_d(h["expiry"]),
                   float(h["limit"]) if h["limit"] is not None else None,
                   float(p["init"]), float(p["in"]), float(p["out"]), float(p["end"]),
                   float(p["peak"]), flag,
                   float(p["excess"]) if p["over"] else None, ratio,
                   float(p["gap"]) if p["gap"] else None])
        r = 3 + i
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = box
        for j in (7, 8, 9, 10, 11, 12, 14, 16):
            ws.cell(r, j).number_format = "#,##0.000;[Red]-#,##0.000"
        if p["over"]:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = red
        elif h["limit"] is None:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = yellow
    tot = 4 + i
    ws.cell(tot, 1, "合计").font = Font(bold=True)
    ws.cell(tot, 8, float(dsum(p["init"] for p in res["per_item"].values()))).number_format = "#,##0.000"
    ws.cell(tot, 9, float(res["in"])).number_format = "#,##0.000"
    ws.cell(tot, 10, float(res["out"])).number_format = "#,##0.000"
    ws.cell(tot, 11, float(res["end"])).number_format = "#,##0.000"
    ws.cell(tot, 14, float(dsum(p["excess"] for p in res["per_item"].values()))).number_format = "#,##0.000"
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).font = Font(bold=True)
        ws.cell(tot, j).fill = green
        ws.cell(tot, j).border = box
    for j, w in enumerate([18, 13, 16, 10, 13, 12, 12, 11, 13, 13, 13, 13, 11, 12, 9, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "B4"

    # 按类别
    ws2 = wb.create_sheet("按类别")
    head2 = ["危险类别", "品名数", "入库合计（吨）", "出库合计（吨）", "期末库存（吨）",
             "临界量合计（吨）", "超量品名数", "品名"]
    ws2.append(head2)
    style_head(ws2, 1, len(head2), head_fill)
    rows2 = sorted(res["per_cls"].items(), key=lambda kv: (-kv[1]["end"], kv[0]))
    for i, (cls, c) in enumerate(rows2, 2):
        ws2.append([cls, c["n"], float(c["in"]), float(c["out"]), float(c["end"]),
                    float(c["limit"]), c["over"] or None, "、".join(c["items"])])
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = box
            ws2.cell(i, j).alignment = Alignment(vertical="top", wrap_text=(j == 8))
        for j in (3, 4, 5, 6):
            ws2.cell(i, j).number_format = "#,##0.000"
        if c["over"]:
            for j in range(1, len(head2) + 1):
                ws2.cell(i, j).fill = red
    tot2 = 2 + len(rows2)
    ws2.cell(tot2, 1, "合计").font = Font(bold=True)
    ws2.cell(tot2, 2, sum(c["n"] for _, c in rows2)).font = Font(bold=True)
    ws2.cell(tot2, 3, float(res["in"])).number_format = "#,##0.000"
    ws2.cell(tot2, 4, float(res["out"])).number_format = "#,##0.000"
    ws2.cell(tot2, 5, float(res["end"])).number_format = "#,##0.000"
    ws2.cell(tot2, 6, float(dsum(c["limit"] for _, c in rows2))).number_format = "#,##0.000"
    ws2.cell(tot2, 7, sum(c["over"] for _, c in rows2) or None).font = Font(bold=True)
    for j in range(1, len(head2) + 1):
        ws2.cell(tot2, j).font = Font(bold=True)
        ws2.cell(tot2, j).fill = green
        ws2.cell(tot2, j).border = box
    for j, w in enumerate([18, 8, 14, 14, 14, 14, 10, 40], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    # 平衡校验
    ws3 = wb.create_sheet("平衡校验")
    ws3.append(["品名", "期初 + 入库 − 出库（吨）", "期末库存（吨）", "差额", "结论"])
    style_head(ws3, 1, 5, head_fill)
    for i, (key, p) in enumerate(res["per_item"].items(), 2):
        h = p["h"]
        calc = q(p["init"] + p["in"] - p["out"])
        ws3.append([h["name"], float(calc), float(p["end"]), float(p["gap"]),
                    "对得上" if not p["gap"] else "对不上，查缺漏的单据"])
        for j in range(1, 6):
            ws3.cell(i, j).border = box
        for j in (2, 3, 4):
            ws3.cell(i, j).number_format = "#,##0.000"
        if p["gap"]:
            for j in range(1, 6):
                ws3.cell(i, j).fill = red
    for j, w in enumerate([18, 22, 16, 10, 24], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))


def build_risk(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    red = PatternFill("solid", fgColor="FFC7CE")
    yellow = PatternFill("solid", fgColor="FFEB9C")
    green = PatternFill("solid", fgColor="E2EFDA")
    thin = Side(style="thin", color="B0B0B0")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "风险清单"
    head = ["级别", "行号", "对象", "问题", "怎么改"]
    ws.append([f"风险提示（按 {meta['today']} 算，✘ 必须改、⚠ 留意、· 看一眼）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append(head)
    style_head(ws, 2, len(head), head_fill)
    for i, p in enumerate(res["problems"], 3):
        ws.append([p["lv"], p["row"] or "", p["who"], p["what"], p["fix"]])
        fill = red if p["lv"] == "✘" else (yellow if p["lv"] == "⚠" else None)
        for j in range(1, len(head) + 1):
            ws.cell(i, j).border = box
            ws.cell(i, j).alignment = Alignment(vertical="top", wrap_text=True)
            if fill:
                ws.cell(i, j).fill = fill
    for j, w in enumerate([6, 7, 20, 46, 54], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"

    # 超量存放
    ws2 = wb.create_sheet("超量存放")
    head2 = ["品名", "CAS 号", "危险类别", "存放库位", "临界量（吨）", "期末库存（吨）",
             "超出量（吨）", "倍数", "建议"]
    ws2.append([f"超量存放清单（共 {len(res['over'])} 种）"])
    ws2["A1"].font = Font(bold=True, size=12)
    ws2.append(head2)
    style_head(ws2, 2, len(head2), head_fill)
    if not res["over"]:
        ws2.cell(3, 1, "（没有超过临界量的品名）")
    for i, p in enumerate(sorted(res["over"], key=lambda x: -x["excess"]), 3):
        h = p["h"]
        ws2.append([h["name"], h["cas"], h["cls"], h["loc"], float(h["limit"]),
                    float(p["end"]), float(p["excess"]),
                    f"{p['end'] / h['limit']:.2f} 倍" if h["limit"] else "",
                    "立即降库存：暂停入库，按领用计划尽快消耗；超过临界量构成重大危险源的，"
                    "按规定评估、备案、设置监测"])
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).border = box
            ws2.cell(i, j).alignment = Alignment(vertical="top", wrap_text=(j == 9))
        for j in (5, 6, 7):
            ws2.cell(i, j).number_format = "#,##0.000"
        for j in range(1, len(head2) + 1):
            ws2.cell(i, j).fill = red
    for j, w in enumerate([18, 13, 16, 10, 12, 13, 12, 9, 52], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    # 检验到期
    ws3 = wb.create_sheet("检验到期")
    head3 = ["品名", "MSDS 编号", "检验到期日", "剩余天数", "状态", "存放库位"]
    ws3.append([f"检验到期情况（{res['warn_days']} 天内到期会提醒）"])
    ws3["A1"].font = Font(bold=True, size=12)
    ws3.append(head3)
    style_head(ws3, 2, len(head3), head_fill)
    i = 2
    for key, p in res["per_item"].items():
        h = p["h"]
        if h["expiry"] is None:
            continue
        i += 1
        left = (h["expiry"] - res["today"]).days
        st = "已过期" if left < 0 else ("即将到期" if left <= res["warn_days"] else "有效")
        ws3.append([h["name"], h["msds"], fmt_d(h["expiry"]), left, st, h["loc"]])
        for j in range(1, len(head3) + 1):
            ws3.cell(i, j).border = box
        ws3.cell(i, 4).number_format = "0"
        fill = red if left < 0 else (yellow if left <= res["warn_days"] else None)
        if fill:
            for j in range(1, len(head3) + 1):
                ws3.cell(i, j).fill = fill
    if i == 2:
        ws3.cell(3, 1, "（清单里都没填检验到期日）")
    for j, w in enumerate([18, 14, 13, 10, 11, 12], 1):
        ws3.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))


def build_summary(res, meta):
    print(f"危化品清单 {meta['n_haz']} 种　出入库记录 {len(res['rows'])} 条（计入库存 {res['n_moves']} 笔）　按 {meta['today']} 算")
    print("\n一、库存")
    print(f"  入库合计 {ton(res['in'])} 吨　出库合计 {ton(res['out'])} 吨　期末库存合计 {ton(res['end'])} 吨")
    if res["over"]:
        names = "、".join(f"{p['h']['name']} {ton(p['end'])}/{ton(p['h']['limit'])} 吨"
                         f"（{p['end'] / p['h']['limit']:.2f} 倍）" for p in res["over"])
        print(f"  超临界量 {len(res['over'])} 种：{names}")
    else:
        print("  没有超过临界量的品名。")

    print("\n二、按危险类别")
    rows = [[cls, c["n"], ton(c["end"]), ton(c["in"]), ton(c["out"]), c["over"] or ""]
            for cls, c in sorted(res["per_cls"].items(), key=lambda kv: -kv[1]["end"])]
    if rows:
        print_table(["危险类别", "品名数", "期末库存", "入库", "出库", "超量数"], rows)
    else:
        print("  没有可以汇总的记录。")

    bad = [p for p in res["problems"] if p["lv"] == "✘"]
    warn = [p for p in res["problems"] if p["lv"] == "⚠"]
    info = [p for p in res["problems"] if p["lv"] == "·"]
    print(f"\n三、风险提示：✘ {len(bad)} 条，⚠ {len(warn)} 条，· {len(info)} 条")
    for p in res["problems"][:8]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"  {p['lv']} {where}　{p['what']}")
    if len(res["problems"]) > 8:
        print(f"  （还有 {len(res['problems']) - 8} 条，见风险提示.xlsx）")
    if not res["problems"]:
        print("  没发现问题。")
    if res["unknown"]:
        names = "、".join(dict.fromkeys(m["name"] for m in res["unknown"] if m["name"]))
        print(f"\n注意：{names} 不在危化品清单里，这几笔没有计入平衡表，先补清单再算。")


# ---------- 命令 ----------

def pick_sheet(sheets, aliases, order, scorer):
    best = (-1, None)
    for name, rows in sheets:
        hrow, cols, sc = find_header(rows, aliases, order, scorer)
        if sc > best[0]:
            best = (sc, (name, rows, hrow, cols))
    return best[1] if best[0] >= 0 else None


def load_haz(a):
    p = a.file or HAZ_FILE
    f = hk.need_file(p, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, None)
    if a.sheet:
        pick = next(((n, rows) for n, rows in sheets if n == a.sheet), None)
        if pick is None:
            raise hk.UserError(f"没有叫「{a.sheet}」的表；这个文件里有："
                               f"{'、'.join(n for n, _ in sheets)}")
        name, rows = pick
        hrow, cols, sc = find_header(rows, HAZ_ALIASES, HAZ_ORDER, score_haz)
        if sc < 0:
            raise hk.UserError(f"「{name}」里没找到危化品清单表头：至少要有「品名」和「临界量」")
    else:
        got = pick_sheet(sheets, HAZ_ALIASES, HAZ_ORDER, score_haz)
        if got is None:
            raise hk.UserError("没找到危化品清单：表头里要有「品名」和「临界量」（或 CAS 号、MSDS 编号），"
                               "表头放在前几行，别合并单元格")
        name, rows, hrow, cols = got
    return f, name, rows, hrow, cols


def load_moves(a, haz_file, haz_sheets):
    sheets = haz_sheets
    lf = haz_file
    if a.movements:
        lf = hk.need_file(a.movements, ".xlsx", ".xlsm", ".csv")
        sheets = open_book(lf, None)
    elif pick_sheet(sheets, MOVE_ALIASES, MOVE_ORDER, score_move) is None:
        alt = Path(MOVE_FILE)
        if not alt.is_file():
            raise hk.UserError("没找到出入库记录：用 --movements 出入库记录.xlsx 指定，"
                               "或者把它放在危化品清单同一个 Excel 的另一张表里")
        lf = alt
        sheets = open_book(lf, None)
    got = pick_sheet(sheets, MOVE_ALIASES, MOVE_ORDER, score_move)
    if got is None:
        raise hk.UserError("出入库记录里没找到表头：至少要有「日期」「品名」「方向」「数量」；"
                           "表头放在前几行，别合并单元格")
    name, rows, hrow, cols = got
    return lf, name, rows, hrow, cols


def cmd_ledger(a):
    today = parse_date(a.today) or date.today()
    warn = int(a.warn_days)
    f, sheet, rows, hrow, cols = load_haz(a)
    haz, haz_probs = parse_haz(rows, hrow, cols)
    if not haz:
        raise hk.UserError(f"「{sheet}」里没有危化品：先跑 sample 看看表该怎么填")
    haz_sheets = open_book(f, None)
    mf, msheet, mrows, mhrow, mcols = load_moves(a, f, haz_sheets)
    moves = parse_moves(mrows, mhrow, mcols)
    if not moves:
        raise hk.UserError(f"「{msheet}」里只有表头，没有出入库记录；先跑 sample 看看表该怎么填")

    extra = [{"lv": lv, "who": who, "row": row, "what": what, "fix": fix}
             for lv, who, row, what, fix in haz_probs]
    res = analyze(moves, haz, today, warn, extra)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    x1 = hk.new_path(out_dir / "危化品台账.xlsx")
    x2 = hk.new_path(out_dir / "库存平衡表.xlsx")
    x3 = hk.new_path(out_dir / "风险提示.xlsx")
    meta = {"today": today.isoformat(), "n_haz": len(haz), "warn_days": warn,
            "note": f"数据来源：危化品清单 {f.name}（工作表「{sheet}」）、出入库记录 {mf.name}"
                    f"（工作表「{msheet}」）；数量统一折成吨，按 {today.isoformat()} 判断检验到期。"}
    build_ledger(x1, res, meta)
    build_balance(x2, res, meta)
    build_risk(x3, res, meta)

    print(f"读表：危化品清单 {f.name}（「{sheet}」）、出入库记录 {mf.name}（「{msheet}」）")
    print("清单认出 " + str(len(cols)) + " 列：" + "、".join(HAZ_NAME[r] for r in HAZ_ORDER if r in cols))
    print("记录认出 " + str(len(mcols)) + " 列：" + "、".join(MOVE_NAME[r] for r in MOVE_ORDER if r in mcols))
    build_summary(res, meta)
    print("\n已生成：")
    print(f"  {x1}")
    print("    3 张表：出入库明细（逐笔余额）、口径说明、单位换算")
    print(f"  {x2}")
    print("    3 张表：按品名（临界量对比）、按类别、平衡校验")
    print(f"  {x3}")
    print("    3 张表：风险清单、超量存放、检验到期")
    print("\n改过数据之后重新跑一次，同名文件不覆盖，会自动加 _2。")
    print("\n" + DISCLAIM)
    return 0


def cmd_check(a):
    """内置小例子自检：算得对不对，不依赖任何文件；给了文件就顺便查数据"""
    if a.file or a.movements:
        return check_file(a)

    print("内置例子自检（危化品出入库台账）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    today = date(2026, 12, 6)

    def H(name, cas, cls="第 8 类 腐蚀性", limit="2", msds="MSDS-001", exp=None, init=None, row=2):
        return {"row": row, "name": name, "cas": cas, "cls": cls,
                "loc": "K-01", "msds": msds, "note": "",
                "limit": None if limit is None else q(Decimal(limit)),
                "init": None if init is None else q(Decimal(init)),
                "expiry": date.fromisoformat(exp) if exp else None}

    def M(d, name, dr, qty, unit="吨", row=2):
        return {"row": row, "name": name, "dir_raw": dr, "unit_raw": unit,
                "person": "王磊", "use": "", "party": "", "note": "",
                "date": date.fromisoformat(d), "qty": Decimal(str(qty)), "raw": {}}

    haz = {"硫酸": H("硫酸", "7664-93-9"),
           "甲醇": H("甲醇", "67-56-1", "第 3 类 易燃液体", "20", "MSDS-004")}

    print("\n例子 1：单位换算 + 逐笔余额")
    r = analyze([M("2026-11-01", "硫酸", "入库", "2.5"),
                 M("2026-11-10", "硫酸", "出库", "600", "千克"),
                 M("2026-11-20", "硫酸", "入库", "500", "千克")], haz, today)
    ok(r["per_item"]["硫酸"]["end"] == Decimal("2.400"),
       f"2.5 吨 − 600 千克(0.6) + 500 千克(0.5) = {ton(r['per_item']['硫酸']['end'])} 吨（应 2.400）")
    ok(r["per_item"]["硫酸"]["in"] == Decimal("3.000") and r["per_item"]["硫酸"]["out"] == Decimal("0.600"),
       f"入库合计 {ton(r['per_item']['硫酸']['in'])}、出库合计 {ton(r['per_item']['硫酸']['out'])}")

    print("\n例子 2：超临界量")
    ok(r["per_item"]["硫酸"]["over"] is True,
       "期末 2.400 吨 > 临界量 2 吨 → 标超量存放")
    ok(r["per_item"]["硫酸"]["excess"] == Decimal("0.400"),
       f"超出量 = 2.400 − 2 = {ton(r['per_item']['硫酸']['excess'])} 吨")
    ok(any(p["lv"] == "✘" and "超过临界量" in p["what"] for p in r["problems"]),
       "超量存放报 ✘")

    print("\n例子 3：负库存")
    r3 = analyze([M("2026-11-01", "硫酸", "入库", "1"),
                  M("2026-11-05", "硫酸", "出库", "1.5")], haz, today)
    ok(r3["per_item"]["硫酸"]["end"] == Decimal("-0.500"),
       f"库存 1 出库 1.5 → 期末 {ton(r3['per_item']['硫酸']['end'])} 吨")
    ok(any(p["lv"] == "✘" and "负库存" in p["what"] for p in r3["problems"]), "负库存报 ✘")

    print("\n例子 4：单位认不出、品名不在清单、方向认不出")
    r4 = analyze([M("2026-11-01", "硫酸", "入库", "200", "升"),
                  M("2026-11-02", "硝酸", "入库", "1"),
                  M("2026-11-03", "硫酸", "调拨", "1")], haz, today)
    ok(any(p["lv"] == "✘" and "认不出" in p["what"] and "升" in p["what"] for p in r4["problems"]),
       "单位「升」认不出 → 报 ✘")
    ok(any(p["lv"] == "✘" and "找不到" in p["what"] for p in r4["problems"]),
       "品名「硝酸」不在清单 → 报 ✘")
    ok(any(p["lv"] == "✘" and "方向认不出" in p["what"] for p in r4["problems"]),
       "方向「调拨」认不出 → 报 ✘")
    ok(r4["per_item"]["硫酸"]["end"] == Decimal("0.000"),
       f"认不出的记录不计入库存，期末仍是 {ton(r4['per_item']['硫酸']['end'])}")

    print("\n例子 5：MSDS 缺失、临界量为空、检验到期")
    haz5 = {"乙炔": dict(H("乙炔", "74-86-2", "第 2.1 类 易燃气体", None, "",
                           exp="2026-12-20"), row=2),
            "丙酮": dict(H("丙酮", "67-64-1", "第 3 类 易燃液体", "10", "MSDS-005",
                           exp="2026-11-30"), row=3)}
    r5 = analyze([M("2026-11-01", "乙炔", "入库", "0.5")], haz5, today)
    ok(any(p["lv"] == "✘" and "MSDS" in p["what"] for p in r5["problems"]), "没有 MSDS 编号 → 报 ✘")
    ok(any(p["lv"] == "⚠" and "临界量" in p["what"] for p in r5["problems"]), "临界量为空 → 报 ⚠")
    ok(any(p["lv"] == "⚠" and "还有 14 天到期" in p["what"] for p in r5["problems"]),
       "12-20 到期，到 12-06 还有 14 天 → 30 天内报 ⚠")
    ok(any(p["lv"] == "✘" and "检验已过期" in p["what"] for p in r5["problems"]),
       "11-30 已过期 → 报 ✘")

    print("\n例子 6：同一品名 CAS 号不一致")
    rows_t = [["品名", "CAS 号", "危险类别", "临界量"],
              ["硫酸", "7664-93-9", "第 8 类", 2],
              ["硫酸", "7664-93-8", "第 8 类", 2]]
    got, probs = parse_haz(rows_t, 0, {"name": 0, "cas": 1, "cls": 2, "limit": 3})
    ok(any("CAS 号不一致" in p[3] for p in probs), "同名不同 CAS → 报 ✘")
    ok(len(got) == 1 and got["硫酸"]["cas"] == "7664-93-9", "库存只按第一次出现的那行算")

    print("\n例子 7：按危险类别汇总")
    r7 = analyze([M("2026-11-01", "硫酸", "入库", "1"),
                  M("2026-11-02", "甲醇", "入库", "5"),
                  M("2026-11-03", "甲醇", "出库", "2")], haz, today)
    ok(r7["per_cls"]["第 8 类 腐蚀性"]["end"] == Decimal("1.000"),
       f"腐蚀类期末 {ton(r7['per_cls']['第 8 类 腐蚀性']['end'])} 吨")
    ok(r7["per_cls"]["第 3 类 易燃液体"]["end"] == Decimal("3.000"),
       f"易燃液体期末 {ton(r7['per_cls']['第 3 类 易燃液体']['end'])} 吨")
    ok(r7["end"] == Decimal("4.000"), f"合计期末 {ton(r7['end'])} 吨（应 4.000）")

    print("\n例子 8：金额精度（Decimal，吨保留三位）")
    r8 = analyze([M("2026-11-01", "硫酸", "入库", "0.0005", "千克"),
                  M("2026-11-02", "硫酸", "入库", "0.0005", "千克")], haz, today)
    ok(r8["in"] == Decimal("0.000"), f"0.5 克 + 0.5 克 = 0.001 克 ≈ {ton(r8['in'])} 吨（四舍五入到 0.001 吨）")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：单位换算、逐笔余额、超临界量、负库存、单位认不出、品名对不上、"
          "方向认不出、MSDS 缺失、临界量为空、检验到期、CAS 不一致、类别汇总都对。")
    return 0


def check_file(a):
    today = parse_date(a.today) or date.today()
    f, sheet, rows, hrow, cols = load_haz(a)
    haz, haz_probs = parse_haz(rows, hrow, cols)
    haz_sheets = open_book(f, None)
    mf, msheet, mrows, mhrow, mcols = load_moves(a, f, haz_sheets)
    moves = parse_moves(mrows, mhrow, mcols)
    extra = [{"lv": lv, "who": who, "row": row, "what": what, "fix": fix}
             for lv, who, row, what, fix in haz_probs]
    res = analyze(moves, haz, today, int(a.warn_days), extra)
    print(f"读表：危化品清单 {f.name}（「{sheet}」{len(haz)} 种）、"
          f"出入库记录 {mf.name}（「{msheet}」{len(moves)} 笔）")
    print(f"检查结果：✘ {len([p for p in res['problems'] if p['lv'] == '✘'])} 条，"
          f"⚠ {len([p for p in res['problems'] if p['lv'] == '⚠'])} 条，"
          f"· {len([p for p in res['problems'] if p['lv'] == '·'])} 条")
    for p in res["problems"]:
        where = f"第 {p['row']} 行" if p["row"] else "汇总"
        print(f"\n{p['lv']} {where}　{p['who']}")
        print(f"    {p['what']}")
        print(f"    怎么改：{p['fix']}")
    if not res["problems"]:
        print("没发现问题。")
    print("\n要生成三个 Excel：ledger " + f.name + (" --movements " + mf.name if a.movements else ""))
    return 0


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    today = parse_date(a.today) or date.today()

    def d(n):
        return today + timedelta(days=int(n))

    out_dir = Path(a.out).expanduser() if a.out else Path.cwd()
    if out_dir.suffix.lower() == ".xlsx":
        out_dir = out_dir.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    haz_out = hk.new_path(out_dir / HAZ_FILE)
    mov_out = hk.new_path(out_dir / MOVE_FILE)

    head_fill = PatternFill("solid", fgColor="DCE6F1")

    haz = [
        ("硫酸（98%）", "7664-93-9", "第 8 类 腐蚀性", 2, "K-01 酸库", "MSDS-001", d(100), "重点监管"),
        ("盐酸（31%）", "7647-01-0", "第 8 类 腐蚀性", 7.5, "K-02 酸库", "MSDS-002", d(20), ""),
        ("氢氧化钠（片碱）", "1310-73-2", "第 8 类 腐蚀性", 5, "K-03 碱库", "", d(300), "MSDS 没编"),
        ("甲醇", "67-56-1", "第 3 类 易燃液体", 20, "K-04 甲类库", "MSDS-004", d(150), "重点监管"),
        ("丙酮", "67-64-1", "第 3 类 易燃液体", 10, "K-05 甲类库", "MSDS-005", d(90), ""),
        ("双氧水（27.5%）", "7722-84-1", "第 5.1 类 氧化性物质", 5, "K-06 氧化剂库", "MSDS-006", d(-5), "检验过期"),
        ("液氨", "7664-41-7", "第 2.3 类 毒性气体", 10, "K-07 氨区", "MSDS-007", d(200), "重点监管"),
        ("汽油", "86290-81-5", "第 3 类 易燃液体", 50, "K-08 油品库", "MSDS-008", d(400), ""),
        ("乙炔", "74-86-2", "第 2.1 类 易燃气体", None, "K-09 气瓶间", "MSDS-009", None, "临界量没填"),
        ("硫酸（98%）", "7664-93-8", "第 8 类 腐蚀性", 2, "K-01 酸库", "MSDS-001", d(100), "CAS 抄错"),
    ]
    # 日期, 品名, 方向, 数量, 单位, 经办人, 用途, 供应商或领用部门
    moves = [
        (d(-85), "硫酸（98%）", "入库", 2.5, "吨", "王磊", "采购入库", "华东化工"),
        (d(-59), "硫酸（98%）", "出库", 600, "千克", "李强", "生产投料", "生产一车间"),
        (d(-21), "硫酸（98%）", "入库", 500, "千克", "王磊", "补充库存", "华东化工"),
        (d(-77), "甲醇", "入库", 20, "吨", "王磊", "采购入库", "江北化工"),
        (d(-52), "甲醇", "入库", 8, "吨", "王磊", "采购入库", "江北化工"),
        (d(-26), "甲醇", "出库", 4, "吨", "李强", "清洗溶剂", "生产二车间"),
        (d(-79), "盐酸（31%）", "入库", 3, "吨", "王磊", "采购入库", "华东化工"),
        (d(-45), "盐酸（31%）", "入库", 2500, "千克", "王磊", "采购入库", "华东化工"),
        (d(-8), "盐酸（31%）", "出库", 700, "千克", "李强", "酸洗", "表面处理车间"),
        (d(-72), "氢氧化钠（片碱）", "入库", 2, "吨", "王磊", "采购入库", "江南碱业"),
        (d(-31), "氢氧化钠（片碱）", "出库", 0.5, "吨", "赵敏", "污水处理", "环保站"),
        (d(-67), "丙酮", "入库", 5, "吨", "王磊", "采购入库", "江北化工"),
        (d(-18), "丙酮", "入库", 3, "吨", "王磊", "采购入库", "江北化工"),
        (d(-5), "丙酮", "出库", 2, "吨", "赵敏", "清洗", "生产二车间"),
        (d(-65), "双氧水（27.5%）", "入库", 4, "吨", "王磊", "采购入库", "江南化工"),
        (d(-16), "双氧水（27.5%）", "出库", 4.8, "吨", "赵敏", "漂白", "造纸车间"),
        (d(-1), "双氧水（27.5%）", "入库", 4, "吨", "王磊", "补充库存", "江南化工"),
        (d(-61), "液氨", "入库", 5, "吨", "王磊", "采购入库", "江北气体"),
        (d(-11), "液氨", "出库", 1, "吨", "李强", "制冷", "冷库"),
        (d(-57), "汽油", "入库", 15, "吨", "王磊", "采购入库", "中石化"),
        (d(-3), "汽油", "出库", 3, "吨", "李强", "车辆加油", "车队"),
        (d(-55), "乙炔", "入库", 0.8, "吨", "王磊", "采购入库", "江北气体"),
        (d(-6), "乙炔", "出库", 200, "千克", "李强", "焊接", "机修车间"),
        (d(-24), "汽油", "出库", 200, "升", "李强", "车辆加油", "车队"),
        (d(-14), "硝酸（65%）", "入库", 0.5, "吨", "王磊", "采购入库", "华东化工"),
    ]

    wb = Workbook()
    ws = wb.active
    ws.title = "危化品清单"
    ws["A1"] = "危化品清单（示例数据，品名、CAS 都是真的，数量和临界量是编的，只用来试 check / ledger）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["品名", "CAS 号", "危险类别", "临界量（吨）", "存放库位", "MSDS 编号", "检验到期日", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, (name, cas, cls, limit, loc, msds, exp, note) in enumerate(haz, 4):
        for j, v in enumerate([name, cas, cls, limit, loc, msds, exp, note], 1):
            c = ws.cell(i, j, v)
            if j == 4:
                c.number_format = "0.###"
            if j == 7 and v is not None:
                c.number_format = "yyyy-mm-dd"
    for j, w in enumerate([20, 14, 18, 12, 13, 13, 12, 12], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "B4"

    wb2 = Workbook()
    ws2 = wb2.active
    ws2.title = "出入库记录"
    ws2["A1"] = "出入库记录（方向写 入库/出库；单位写 吨、千克、克、斤，升这类体积单位脚本不认）"
    ws2["A1"].font = Font(bold=True, size=12)
    head2 = ["日期", "品名", "方向", "数量", "单位", "经办人", "用途", "供应商或领用部门"]
    for j, h in enumerate(head2, 1):
        c = ws2.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(moves, 4):
        for j, v in enumerate(r, 1):
            c = ws2.cell(i, j, v)
            if j == 1:
                c.number_format = "yyyy-mm-dd"
            if j == 4:
                c.number_format = "#,##0.###"
    for j, w in enumerate([11, 20, 7, 9, 7, 9, 14, 18], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w
    ws2.freeze_panes = "A4"

    wb.save(str(haz_out))
    wb2.save(str(mov_out))

    print(f"已存：{haz_out}（10 行、9 种危化品）")
    print(f"已存：{mov_out}（25 笔出入库）")
    print("手算能对上的数：")
    print("  硫酸：2.5 吨 − 600 千克(0.6) + 500 千克(0.5) = 2.4 吨，临界量 2 吨 → 超量 0.4 吨（1.2 倍）")
    print("  甲醇：20 + 8 − 4 = 24 吨，临界量 20 吨 → 超量 4 吨（1.2 倍）")
    print("  入库合计 75.3 吨，出库合计 16.8 吨，期末合计 58.5 吨（75.3 − 16.8 = 58.5，对得上）")
    print("故意留了 6 类问题，用来试 check 能不能找出来：")
    print("  1. 硫酸 2.4 吨、甲醇 24 吨超过临界量（超量存放 ✘）")
    print("  2. 双氧水 11-20 出库 4.8 吨，当时只有 4 吨 → 负库存（✘）")
    print("  3. 氢氧化钠没有 MSDS 编号（✘）")
    print("  4. 双氧水检验已过期、盐酸还有 20 天到期（✘ / ⚠）")
    print("  5. 乙炔临界量没填（⚠）；汽油有一笔写「200 升」（单位认不出 ✘）")
    print("  6. 清单里硫酸写了两个 CAS 号（7664-93-9 / 7664-93-8，✘）；硝酸不在清单里（✘）")
    print("\n接着跑：ledger 和 check hazmat.xlsx --movements movements.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        try:
            from openpyxl import Workbook
            Workbook()
            can = "能读危化品清单、能写三个台账 Excel"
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
    print("只用 openpyxl 和标准库（decimal 做数量换算），不需要 pandas、numpy。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="hazmat_ledger.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("ledger", help="出危化品台账、库存平衡表、风险提示三个 Excel")
    c.add_argument("file", nargs="?", help=f"危化品清单文件（默认找当前目录的 {HAZ_FILE}）")
    c.add_argument("--movements", help="出入库记录文件（默认找同目录的 movements.xlsx，或清单文件里的另一张表）")
    c.add_argument("--sheet", help="危化品清单在哪张表（默认自动认）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--today", help="按哪天算检验到期（默认今天），试数据、做月末台账时用")
    c.add_argument("--warn-days", type=int, default=DEF_WARN_DAYS,
                   help="检验到期前多少天提醒，默认 30")
    c = s.add_parser("check", help="自检：不带文件跑内置例子断言口径；带文件就检查真实数据")
    c.add_argument("file", nargs="?", help="要检查的危化品清单文件（可不填）")
    c.add_argument("--movements", help="出入库记录文件")
    c.add_argument("--sheet", help="危化品清单在哪张表")
    c.add_argument("--today", help="按哪天算（默认今天）")
    c.add_argument("--warn-days", type=int, default=DEF_WARN_DAYS)
    c = s.add_parser("sample", help="造示例：hazmat.xlsx（9 种危化品）+ movements.xlsx（25 笔）")
    c.add_argument("--out", help="存到哪个目录")
    c.add_argument("--today", help="示例日期按哪天往前排（默认今天）")
    return hk.run(p, {"ledger": cmd_ledger, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
