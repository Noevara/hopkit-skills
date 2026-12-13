"""配电箱组价：读元件清单（类别、元件名称、规格型号、品牌、单位、数量、单价、损耗率），
算元件小计（含损耗）、柜体费、辅材费、人工费、管理费、成本合计、税金、报价和毛利率，
按类别汇总金额和占比；查数量/单价为负、损耗率超 20%、单价为 0、规格为空、重复元件、类别为空；
出组价表、成本构成、报价单三份 Excel。全部在本机算，不联网、不调模型、不上传数据。"""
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

DISCLAIM = ("组价只按元件清单上的数量、单价、损耗率算：报价 = (成本 + 税金) × (1 + 利润率)，"
            "元件价格以采购询价为准，柜体费、人工费以实际报价为准。")

LOSS_LIMIT = Decimal("0.20")   # 损耗率超过 20% 要提醒
Q2 = Decimal("0.01")

# ---------- 表头 ----------

COLS = {
    "cat": ("类别", "元件类别", "分类", "大类", "材料类别", "类别名称", "元件大类"),
    "name": ("元件名称", "名称", "元件", "材料名称", "设备名称", "品名", "货物名称", "元件名"),
    "spec": ("规格型号", "规格", "型号", "型号规格", "规格及型号", "技术参数", "规格参数"),
    "brand": ("品牌", "厂牌", "厂家", "厂商", "制造商", "生产厂家"),
    "unit": ("单位", "计量单位"),
    "qty": ("数量", "用量", "数目", "元件数量"),
    "price": ("单价", "含税单价", "综合单价", "价格", "单价元"),
    "loss": ("损耗率", "损耗", "损耗百分比", "损耗系数"),
}
ORDER = ["cat", "name", "spec", "brand", "unit", "qty", "price", "loss"]
CN = {"cat": "类别", "name": "元件名称", "spec": "规格型号", "brand": "品牌", "unit": "单位",
      "qty": "数量", "price": "单价", "loss": "损耗率"}


def norm(h):
    s = str(h if h is not None else "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "").replace("%", "").replace("％", "")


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


def score_cols(cols):
    if "name" not in cols or "qty" not in cols or "price" not in cols:
        return -1
    return len(cols) + (2 if "spec" in cols else 0) + (2 if "cat" in cols else 0) + 2


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, COLS, ORDER)
        sc = score_cols(cols)
        if sc > best[0]:
            best = (sc, i, cols)
    return best[1], best[2], best[0]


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
        raise hk.UserError(f"打不开 {f.name}：{type(e).__name__}：{e}")
    names = wb.sheetnames
    if sheet:
        if sheet not in names:
            raise hk.UserError(f"「{f.name}」里没有工作表「{sheet}」，有：{'、'.join(names)}")
        names = [sheet]
    out = []
    for nm in names:
        ws = wb[nm]
        out.append((nm, [list(r) for r in ws.iter_rows(values_only=True)]))
    wb.close()
    return out


# ---------- 数字 ----------

def parse_num(v):
    """'1,200.50'、'12 只'、'-85' → Decimal；认不出返回 None"""
    if v is None:
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float, Decimal)):
        return Decimal(str(v))
    s = str(v).strip().replace("，", "").replace(",", "").replace(" ", "")
    if not s:
        return None
    s = s.replace("。", ".")
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    return Decimal(m.group(0)) if m else None


def parse_loss(v):
    """损耗率：5% / 5 / 0.05 都当 5%；空 = 0；认不出返回 None"""
    if v is None:
        return Decimal("0")
    if isinstance(v, (int, float, Decimal)) and not isinstance(v, bool):
        d, pct = Decimal(str(v)), False
    else:
        s = str(v).strip().replace(" ", "")
        if not s:
            return Decimal("0")
        pct = "%" in s or "％" in s
        m = re.search(r"\d+(?:\.\d+)?", s)
        if not m:
            return None
        d = Decimal(m.group(0))
    if pct or d > 1:
        d = d / 100
    return d


def q(x):
    return Decimal(x).quantize(Q2, rounding=ROUND_HALF_UP)


def money(x):
    return f"{q(x):,.2f}"


def pct(x):
    return f"{float(x) * 100:.2f}%"


def rmb_upper(x):
    """金额转人民币大写：3745.16 → 叁仟柒佰肆拾伍元壹角陆分"""
    digits = "零壹贰叁肆伍陆柒捌玖"
    units = ["", "拾", "佰", "仟"]
    big = ["", "万", "亿", "万亿"]
    n = q(x)
    sign = "负" if n < 0 else ""
    cents = int((abs(n) * 100).to_integral_value(rounding=ROUND_HALF_UP))
    yuan, jiao, fen = cents // 100, (cents // 10) % 10, cents % 10

    def g4(v):
        s, zero = "", False
        for i in range(3, -1, -1):
            d = (v // 10 ** i) % 10
            if d == 0:
                zero = True
            else:
                if zero and s:
                    s += "零"
                s += digits[d] + units[i]
                zero = False
        return s

    if yuan:
        groups, v = [], yuan
        while v:
            groups.append(v % 10000)
            v //= 10000
        parts = []
        for idx in range(len(groups) - 1, -1, -1):
            g = groups[idx]
            if g == 0:
                if parts and not parts[-1].endswith("零"):
                    parts.append("零")
                continue
            seg = g4(g)
            if parts and g < 1000 and not parts[-1].endswith("零"):
                seg = "零" + seg
            parts.append(seg + big[idx])
        head = "".join(parts).rstrip("零") + "元"
    else:
        head = "零元"
    if jiao == 0 and fen == 0:
        tail = "整"
    else:
        tail = ""
        if jiao:
            tail += digits[jiao] + "角"
        elif yuan:
            tail += "零"
        if fen:
            tail += digits[fen] + "分"
    return sign + head + tail


# ---------- 解析 ----------

def parse_lines(rows, hrow, cols):
    out = []
    for i, r in enumerate(rows[hrow + 1:], hrow + 2):
        def g(role):
            j = cols.get(role)
            return r[j] if j is not None and j < len(r) else None

        name = str(g("name") or "").strip()
        qty_raw, price_raw = g("qty"), g("price")
        if not name and qty_raw in (None, "") and price_raw in (None, ""):
            continue
        if name and norm(name) in ("合计", "小计", "总计", "总合计"):
            continue
        out.append({
            "row": i,
            "cat": str(g("cat") or "").strip(),
            "name": name,
            "spec": str(g("spec") or "").strip(),
            "brand": str(g("brand") or "").strip(),
            "unit": str(g("unit") or "").strip(),
            "qty_raw": qty_raw, "price_raw": price_raw, "loss_raw": g("loss"),
            "qty": parse_num(qty_raw), "price": parse_num(price_raw), "loss": parse_loss(g("loss")),
        })
    return out


# ---------- 计算 ----------

def analyze(lines, p):
    rows, issues = [], []

    def add(lv, row, who, what, fix):
        issues.append({"lv": lv, "row": row, "who": who, "what": what, "fix": fix})

    seen = {}
    for ln in lines:
        qty, price, loss = ln["qty"], ln["price"], ln["loss"]
        sub, used, notes = None, True, []
        if not ln["name"]:
            add("✘", ln["row"], "（没写名称）", "元件名称是空的", "补上元件名称，否则认不出是什么")
        if qty is None or price is None:
            used = False
            notes.append("数量或单价认不出")
            add("✘", ln["row"], ln["name"] or "（没写名称）",
                f"数量「{ln['qty_raw']}」或单价「{ln['price_raw']}」认不出",
                "数量和单价写纯数字，别带单位（单位写到「单位」列）")
        if loss is None:
            notes.append("损耗率认不出，按 0 算")
            add("⚠", ln["row"], ln["name"], f"损耗率「{ln['loss_raw']}」认不出，按 0 算",
                "损耗率写 5% 或 5，别写「约 5 个点」")
            loss = Decimal("0")
        if qty is not None and qty < 0:
            used = False
            notes.append("数量负，不计入合计")
            add("✘", ln["row"], ln["name"], f"数量是负数（{qty}）", "退回数量改成正数，负数会把成本拉低")
        if price is not None and price < 0:
            used = False
            notes.append("单价负，不计入合计")
            add("✘", ln["row"], ln["name"], f"单价是负数（{price}）", "核对询价单，单价不能为负")
        if qty is not None and qty == 0:
            notes.append("数量 0")
            add("⚠", ln["row"], ln["name"], "数量是 0，不计入成本", "确认是不是备件；不要就删掉这行")
        if price is not None and price == 0:
            notes.append("单价 0")
            add("⚠", ln["row"], ln["name"], "单价是 0", "是甲供、赠品还是漏填？漏填会让报价偏低")
        if qty is not None and price is not None and not (qty < 0 or price < 0):
            sub = q(qty * price * (Decimal("1") + loss))
        if loss > LOSS_LIMIT:
            notes.append("损耗率超 20%")
            add("⚠", ln["row"], ln["name"], f"损耗率 {pct(loss)} 超过 20%",
                "复核是不是按米、按卷算的；常规 2%–5%，线缆取 5%–10%")
        if not ln["spec"]:
            notes.append("规格空")
            add("⚠", ln["row"], ln["name"], "规格型号是空的", "补上规格型号，同型号比价和采购都靠它")
        if not ln["cat"]:
            notes.append("类别空")
            add("⚠", ln["row"], ln["name"], "类别是空的", "补上类别（断路器、接触器、导线……），按类别汇总要用")
        key = (norm(ln["name"]), norm(ln["spec"]))
        if ln["name"] and key in seen and key != ("", ""):
            notes.append("重复元件")
            add("⚠", ln["row"], ln["name"], f"和清单里另一次出现重复（{ln['name']} / {ln['spec'] or '无规格'}）",
                f"和第 {seen[key]} 行同名同规格：确认是分两处用还是重复录入")
        else:
            seen.setdefault(key, ln["row"])
        rows.append({**ln, "loss": loss, "sub": sub, "used": used, "notes": notes})

    comp_total = q(sum((r["sub"] for r in rows if r["used"] and r["sub"] is not None), Decimal("0")))
    aux = q(comp_total * p["aux_rate"])
    base = comp_total + p["cabinet"] + aux + p["labor"]
    mgmt = q(base * p["mgmt_rate"])
    cost = q(comp_total + p["cabinet"] + aux + p["labor"] + mgmt)
    tax = q(cost * p["tax_rate"])
    quote = q((cost + tax) * (Decimal("1") + p["profit_rate"]))
    gross = q(quote - cost - tax)
    margin = (gross / quote) if quote else Decimal("0")

    cats = {}
    for r in rows:
        c = r["cat"] or "未填类别"
        e = cats.setdefault(c, {"cat": c, "n": 0, "amt": Decimal("0"), "skipped": 0})
        if r["used"] and r["sub"] is not None:
            e["n"] += 1
            e["amt"] += r["sub"]
        else:
            e["skipped"] += 1
    cat_rows = []
    for e in cats.values():
        e["amt"] = q(e["amt"])
        e["share"] = (e["amt"] / comp_total) if comp_total else Decimal("0")
        cat_rows.append(e)
    cat_rows.sort(key=lambda e: (-e["amt"], e["cat"]))

    return {
        "rows": rows, "issues": issues, "cat": cat_rows,
        "n_all": len(rows), "n_used": sum(1 for r in rows if r["used"] and r["sub"] is not None),
        "n_skip": sum(1 for r in rows if not r["used"]),
        "comp_total": comp_total, "aux": aux, "mgmt": mgmt, "cost": cost,
        "tax": tax, "quote": quote, "gross": gross, "margin": margin, "p": p,
    }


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


def print_issues(issues):
    sign = {"✘": "✘", "⚠": "⚠", "·": "·"}
    print("\n问题：")
    for it in issues:
        print(f"  {sign[it['lv']]} 第 {it['row']} 行 {it['who']}：{it['what']}")
        print(f"      → {it['fix']}")


# ---------- Excel ----------

def styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style="thin", color="B0B0B0")
    return {
        "head": PatternFill("solid", fgColor="DCE6F1"),
        "red": PatternFill("solid", fgColor="FFC7CE"),
        "yellow": PatternFill("solid", fgColor="FFEB9C"),
        "green": PatternFill("solid", fgColor="E2EFDA"),
        "box": Border(left=thin, right=thin, top=thin, bottom=thin),
        "center": Alignment(horizontal="center", vertical="center"),
        "top": Alignment(vertical="top", wrap_text=True),
        "bold": Font(bold=True),
    }


def _head(ws, row, head, st):
    from openpyxl.styles import Font
    for j, h in enumerate(head, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = st["head"]
        c.alignment = st["center"]
        c.border = st["box"]


def build_detail(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter

    st = styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "组价明细"
    head = ["序号", "类别", "元件名称", "规格型号", "品牌", "单位", "数量", "单价（元）",
            "损耗率", "元件小计（元）", "占元件合计", "备注"]
    ws.append([f"配电箱组价明细（共 {res['n_all']} 行，计入 {res['n_used']} 行；"
               f"元件合计 {money(res['comp_total'])} 元）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _head(ws, 3, head, st)
    r0 = 4
    for i, e in enumerate(res["rows"], 1):
        ws.append([i, e["cat"] or "未填类别", e["name"], e["spec"], e["brand"], e["unit"],
                   float(e["qty"]) if e["qty"] is not None else e["qty_raw"],
                   float(e["price"]) if e["price"] is not None else e["price_raw"],
                   float(e["loss"]), float(e["sub"]) if e["sub"] is not None else None,
                   float(e["sub"] / res["comp_total"]) if (e["sub"] is not None and res["comp_total"]) else 0,
                   "、".join(e["notes"])])
        r = r0 + i - 1
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = st["box"]
        ws.cell(r, 9).number_format = "0.00%"
        ws.cell(r, 11).number_format = "0.00%"
        ws.cell(r, 10).number_format = "#,##0.00"
        ws.cell(r, 12).alignment = st["top"]
        if not e["used"]:
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = st["red"]
        elif any(x in e["notes"] for x in ("损耗率超 20%", "单价 0", "规格空", "重复元件", "类别空")):
            for j in range(1, len(head) + 1):
                ws.cell(r, j).fill = st["yellow"]
    tot = r0 + len(res["rows"])
    ws.cell(tot, 1, "合计").font = Font(bold=True)
    ws.cell(tot, 2, f"计入 {res['n_used']} 行").font = Font(bold=True)
    ws.cell(tot, 10, float(res["comp_total"])).font = Font(bold=True)
    ws.cell(tot, 10).number_format = "#,##0.00"
    ws.cell(tot, 11, 1.0 if res["comp_total"] else 0).font = Font(bold=True)
    ws.cell(tot, 11).number_format = "0.00%"
    for j in range(1, len(head) + 1):
        ws.cell(tot, j).font = Font(bold=True)
        ws.cell(tot, j).fill = st["green"]
        ws.cell(tot, j).border = st["box"]
    for j, w in enumerate([6, 12, 20, 24, 12, 7, 8, 12, 9, 14, 12, 26], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "D4"

    ws2 = wb.create_sheet("类别汇总")
    head2 = ["类别", "计入行数", "金额（元）", "占元件合计", "未计入行数", "备注"]
    ws2.append(["按类别汇总（金额 = 该类别各行元件小计相加，占比按元件合计算）"])
    ws2["A1"].font = Font(bold=True, size=12)
    ws2.append(head2)
    _head(ws2, 2, head2, st)
    r = 3
    for e in res["cat"]:
        ws2.append([e["cat"], e["n"], float(e["amt"]), float(e["share"]), e["skipped"],
                    "有行被排除或未计入" if e["skipped"] else ""])
        ws2.cell(r, 3).number_format = "#,##0.00"
        ws2.cell(r, 4).number_format = "0.00%"
        for j in range(1, len(head2) + 1):
            ws2.cell(r, j).border = st["box"]
        r += 1
    ws2.append(["合计", res["n_used"], float(res["comp_total"]),
                1.0 if res["comp_total"] else 0, res["n_skip"], ""])
    ws2.cell(r, 3).number_format = "#,##0.00"
    ws2.cell(r, 4).number_format = "0.00%"
    for j in range(1, len(head2) + 1):
        ws2.cell(r, j).font = Font(bold=True)
        ws2.cell(r, j).fill = st["green"]
        ws2.cell(r, j).border = st["box"]
    for j, w in enumerate([16, 10, 14, 12, 11, 24], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("口径说明")
    ws3["A1"] = "这份组价表怎么算的"
    ws3["A1"].font = Font(bold=True, size=12)
    p = res["p"]
    notes = [
        ("元件小计", "数量 × 单价 × (1 + 损耗率)，逐行四舍五入到分"),
        ("损耗率", "写 5% 或 5 都按 5% 算；超过 20% 标黄提醒"),
        ("不计入合计", "数量为负、单价为负的行不进元件合计（明细里保留、标红）；数量为 0 的行小计为 0"),
        ("柜体费", f"按 {money(p['cabinet'])} 元一次计入（--cabinet）"),
        ("辅材费", f"元件合计 × {pct(p['aux_rate'])}（--aux-rate）"),
        ("人工费", f"按 {money(p['labor'])} 元一次计入（--labor）"),
        ("管理费", f"(元件合计 + 柜体 + 辅材 + 人工) × {pct(p['mgmt_rate'])}（--mgmt-rate）"),
        ("成本合计", "元件合计 + 柜体 + 辅材 + 人工 + 管理费"),
        ("税金", f"成本合计 × {pct(p['tax_rate'])}（--tax-rate）"),
        ("报价", f"(成本合计 + 税金) × (1 + {pct(p['profit_rate'])})（--profit-rate）"),
        ("毛利率", "(报价 − 成本合计 − 税金) ÷ 报价；不含税报价越高，毛利率越接近利润率"),
        ("口径", DISCLAIM),
    ]
    for i, (k, v) in enumerate(notes, 3):
        ws3.cell(i, 1, k).font = Font(bold=True)
        ws3.cell(i, 2, v)
        ws3.cell(i, 1).border = st["box"]
        ws3.cell(i, 2).border = st["box"]
        ws3.cell(i, 2).alignment = st["top"]
    ws3.column_dimensions["A"].width = 14
    ws3.column_dimensions["B"].width = 84

    wb.save(str(out))
    return res["n_used"]


def build_cost(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter

    st = styles()
    p = res["p"]
    wb = Workbook()
    ws = wb.active
    ws.title = "成本构成"
    head = ["项目", "算式", "费率", "金额（元）", "占成本"]
    ws.append(["配电箱成本构成"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _head(ws, 3, head, st)
    cost = res["cost"]

    def share(v):
        return float(v / cost) if cost else 0.0

    items = [
        ("元件合计", "各行 数量×单价×(1+损耗率) 相加", None, res["comp_total"], True),
        ("柜体费", "--cabinet 一次计入", None, p["cabinet"], True),
        ("辅材费", "元件合计 × 辅材费率", p["aux_rate"], res["aux"], True),
        ("人工费", "--labor 一次计入", None, p["labor"], True),
        ("管理费", "(元件+柜体+辅材+人工) × 管理费率", p["mgmt_rate"], res["mgmt"], True),
    ]
    r = 4
    for name, expr, rate, amt, in_cost in items:
        ws.cell(r, 1, name).font = Font(bold=True)
        ws.cell(r, 2, expr)
        ws.cell(r, 3, float(rate) if rate is not None else "—")
        ws.cell(r, 4, float(amt))
        ws.cell(r, 5, share(amt))
        ws.cell(r, 3).number_format = "0.00%"
        ws.cell(r, 4).number_format = "#,##0.00"
        ws.cell(r, 5).number_format = "0.00%"
        for j in range(1, 6):
            ws.cell(r, j).border = st["box"]
        r += 1
    ws.cell(r, 1, "成本合计").font = Font(bold=True)
    ws.cell(r, 2, "上五项相加")
    ws.cell(r, 3, "—")
    ws.cell(r, 4, float(cost))
    ws.cell(r, 5, 1.0 if cost else 0)
    ws.cell(r, 4).number_format = "#,##0.00"
    ws.cell(r, 5).number_format = "0.00%"
    for j in range(1, 6):
        ws.cell(r, j).font = Font(bold=True)
        ws.cell(r, j).fill = st["green"]
        ws.cell(r, j).border = st["box"]
    r += 2
    tail = [
        ("税金", "成本合计 × 税率", p["tax_rate"], res["tax"]),
        ("报价", "(成本合计 + 税金) × (1 + 利润率)", p["profit_rate"], res["quote"]),
        ("毛利额", "报价 − 成本合计 − 税金", None, res["gross"]),
    ]
    for name, expr, rate, amt in tail:
        ws.cell(r, 1, name).font = Font(bold=True)
        ws.cell(r, 2, expr)
        ws.cell(r, 3, float(rate) if rate is not None else "—")
        ws.cell(r, 4, float(amt))
        ws.cell(r, 3).number_format = "0.00%"
        ws.cell(r, 4).number_format = "#,##0.00"
        for j in range(1, 5):
            ws.cell(r, j).border = st["box"]
        r += 1
    ws.cell(r, 1, "毛利率").font = Font(bold=True)
    ws.cell(r, 2, "毛利额 ÷ 报价")
    ws.cell(r, 3, "—")
    ws.cell(r, 4, float(res["margin"]))
    ws.cell(r, 4).number_format = "0.00%"
    for j in range(1, 4):
        ws.cell(r, j).border = st["box"]
    for j, w in enumerate([14, 42, 10, 16, 11], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("参数")
    head2 = ["参数", "值", "说明"]
    ws2.append(head2)
    _head(ws2, 1, head2, st)
    for i, (k, v, d) in enumerate([
        ("柜体费", float(p["cabinet"]), "--cabinet，整柜一次计入"),
        ("辅材费率", float(p["aux_rate"]), "--aux-rate，乘元件合计"),
        ("人工费", float(p["labor"]), "--labor，整柜一次计入"),
        ("管理费率", float(p["mgmt_rate"]), "--mgmt-rate，乘前四项合计"),
        ("税率", float(p["tax_rate"]), "--tax-rate，乘成本合计"),
        ("利润率", float(p["profit_rate"]), "--profit-rate，乘成本加税金"),
    ], 2):
        ws2.cell(i, 1, k)
        ws2.cell(i, 2, v)
        ws2.cell(i, 3, d)
        if k.endswith("费率") or k in ("税率", "利润率"):
            ws2.cell(i, 2).number_format = "0.00%"
        else:
            ws2.cell(i, 2).number_format = "#,##0.00"
        for j in range(1, 4):
            ws2.cell(i, j).border = st["box"]
    ws2.column_dimensions["A"].width = 12
    ws2.column_dimensions["B"].width = 12
    ws2.column_dimensions["C"].width = 40

    wb.save(str(out))
    return True


def build_quote(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter

    st = styles()
    p = res["p"]
    wb = Workbook()
    ws = wb.active
    ws.title = "报价单"
    ws["A1"] = "配电箱组价报价单"
    ws["A1"].font = Font(bold=True, size=15)
    ws.merge_cells("A1:E1")
    ws["A1"].alignment = Alignment(horizontal="center")
    ws["A2"] = meta["note"]
    ws.merge_cells("A2:E2")
    ws["A2"].alignment = st["top"]

    ws["A4"] = "一、按类别"
    ws["A4"].font = Font(bold=True, size=12)
    head = ["序号", "类别", "金额（元）", "占比", "备注"]
    ws.append([])
    for j, h in enumerate(head, 1):
        c = ws.cell(5, j, h)
        c.font = Font(bold=True)
        c.fill = st["head"]
        c.alignment = st["center"]
        c.border = st["box"]
    r = 6
    for i, e in enumerate(res["cat"], 1):
        ws.cell(r, 1, i)
        ws.cell(r, 2, e["cat"])
        ws.cell(r, 3, float(e["amt"])).number_format = "#,##0.00"
        ws.cell(r, 4, float(e["share"])).number_format = "0.00%"
        ws.cell(r, 5, "含未计入行" if e["skipped"] else "")
        for j in range(1, 6):
            ws.cell(r, j).border = st["box"]
        r += 1
    ws.cell(r, 1, "")
    ws.cell(r, 2, "元件合计").font = Font(bold=True)
    ws.cell(r, 3, float(res["comp_total"])).number_format = "#,##0.00"
    ws.cell(r, 4, 1.0 if res["comp_total"] else 0).number_format = "0.00%"
    for j in range(1, 6):
        ws.cell(r, j).font = Font(bold=True)
        ws.cell(r, j).fill = st["green"]
        ws.cell(r, j).border = st["box"]

    r += 2
    ws.cell(r, 1, "二、费用合计").font = Font(bold=True, size=12)
    r += 1
    head2 = ["序号", "项目", "算式", "金额（元）", "说明"]
    for j, h in enumerate(head2, 1):
        c = ws.cell(r, j, h)
        c.font = Font(bold=True)
        c.fill = st["head"]
        c.alignment = st["center"]
        c.border = st["box"]
    r += 1
    items = [
        ("元件费", "见上表按类别合计", res["comp_total"], f"计入 {res['n_used']} 行，含损耗"),
        ("柜体费", "整柜一次计入", p["cabinet"], "--cabinet"),
        ("辅材费", f"元件费 × {pct(p['aux_rate'])}", res["aux"], "--aux-rate"),
        ("人工费", "整柜一次计入", p["labor"], "--labor"),
        ("管理费", f"(元件+柜体+辅材+人工) × {pct(p['mgmt_rate'])}", res["mgmt"], "--mgmt-rate"),
        ("成本合计", "元件+柜体+辅材+人工+管理费", res["cost"], ""),
        ("税金", f"成本合计 × {pct(p['tax_rate'])}", res["tax"], "--tax-rate"),
    ]
    for i, (name, expr, amt, note) in enumerate(items, 1):
        ws.cell(r, 1, i)
        ws.cell(r, 2, name).font = Font(bold=True)
        ws.cell(r, 3, expr)
        ws.cell(r, 4, float(amt)).number_format = "#,##0.00"
        ws.cell(r, 5, note)
        for j in range(1, 6):
            ws.cell(r, j).border = st["box"]
        if name == "成本合计":
            for j in range(1, 6):
                ws.cell(r, j).fill = st["yellow"]
        r += 1
    ws.cell(r, 1, "")
    ws.cell(r, 2, "报价合计").font = Font(bold=True, size=12)
    ws.cell(r, 3, f"(成本合计 + 税金) × (1 + {pct(p['profit_rate'])})")
    ws.cell(r, 4, float(res["quote"])).font = Font(bold=True, size=12)
    ws.cell(r, 4).number_format = "#,##0.00"
    ws.cell(r, 4).fill = st["green"]
    for j in range(1, 6):
        ws.cell(r, j).border = st["box"]
        ws.cell(r, j).fill = st["green"]
    r += 1
    ws.cell(r, 1, "")
    ws.cell(r, 2, "人民币大写").font = Font(bold=True)
    ws.cell(r, 3, rmb_upper(res["quote"]))
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=4)
    ws.cell(r, 5, f"毛利率 {pct(res['margin'])}")
    for j in range(1, 6):
        ws.cell(r, j).border = st["box"]

    r += 2
    ws.cell(r, 1, "三、说明").font = Font(bold=True, size=12)
    r += 1
    for t in [
        "1. 元件价格以采购询价为准，柜体费、人工费以实际施工口径为准。",
        f"2. 报价含 {pct(p['tax_rate'])} 增值税；如按不含税报价，税金一栏去掉再重算。",
        "3. 元件品牌、规格以组价明细为准，代换需甲方书面确认。",
        "4. 本报价不含运输、调试、验收和质保期外的服务费。",
        DISCLAIM,
    ]:
        ws.cell(r, 1, t)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
        r += 1

    r += 2
    for j, t in enumerate(["制表", "审核", "批准", "客户确认"], 1):
        ws.cell(r, j, t).font = Font(bold=True)
        ws.cell(r + 2, j, "签字：")
        ws.cell(r + 3, j, "日期：")
    for j, w in enumerate([10, 18, 34, 18, 30], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))
    return True


# ---------- 命令 ----------

def _rate_opt(name, raw, default):
    if raw is None:
        return default
    s = str(raw).strip()
    try:
        if s.endswith("%") or s.endswith("％"):
            d = Decimal(s[:-1].strip()) / 100
        else:
            d = Decimal(s)
            if d > 1:      # 只写 13 按 13% 算
                d = d / 100
    except (InvalidOperation, ValueError):
        raise hk.UserError(f"--{name} 要写小数或百分数（0.13 / 13% / 13）：{raw}")
    if d < 0:
        raise hk.UserError(f"--{name} 不能是负数：{raw}")
    if d > 1:
        raise hk.UserError(f"--{name} 超过 100%，核对一下：{raw}")
    return d


def _money_opt(name, raw):
    if raw is None:
        return Decimal("0")
    d = parse_num(raw)
    if d is None:
        raise hk.UserError(f"--{name} 要写数字（元）：{raw}")
    if d < 0:
        raise hk.UserError(f"--{name} 不能是负数：{raw}")
    return d


def params(a):
    g = lambda k: getattr(a, k, None)  # noqa: E731  check 子命令不带这些参数
    return {
        "cabinet": _money_opt("cabinet", g("cabinet")),
        "aux_rate": _rate_opt("aux-rate", g("aux_rate"), Decimal("0.08")),
        "labor": _money_opt("labor", g("labor")),
        "mgmt_rate": _rate_opt("mgmt-rate", g("mgmt_rate"), Decimal("0.05")),
        "tax_rate": _rate_opt("tax-rate", g("tax_rate"), Decimal("0.13")),
        "profit_rate": _rate_opt("profit-rate", g("profit_rate"), Decimal("0.10")),
    }


def load_list(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, a.sheet)
    if a.sheet:
        name, rows = sheets[0]
    else:
        best = (-1, None)
        for nm, rows in sheets:
            _, _, sc = find_header(rows)
            if sc > best[0]:
                best = (sc, (nm, rows))
        if best[0] < 0:
            raise hk.UserError("没找到元件清单：表头里要有「元件名称」「数量」「单价」三列")
        name, rows = best[1]
    hrow, cols, _ = find_header(rows)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到元件表头：需要「元件名称」「数量」「单价」，"
                           "表头放在前几行，别合并单元格")
    return f, name, rows, hrow, cols


def cmd_price(a):
    p = params(a)
    f, sheet, rows, hrow, cols = load_list(a)
    lines = parse_lines(rows, hrow, cols)
    if not lines:
        raise hk.UserError(f"「{sheet}」里只有表头，没有元件行；先跑 sample 看看表该怎么填")
    res = analyze(lines, p)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_dir.mkdir(parents=True, exist_ok=True)
    xls1 = hk.new_path(out_dir / "组价表.xlsx")
    xls2 = hk.new_path(out_dir / "成本构成.xlsx")
    xls3 = hk.new_path(out_dir / "报价单.xlsx")
    meta = {"note": (f"数据来源：{f.name}（工作表「{sheet}」）；"
                     f"柜体 {money(p['cabinet'])} 元、辅材 {pct(p['aux_rate'])}、"
                     f"人工 {money(p['labor'])} 元、管理费 {pct(p['mgmt_rate'])}、"
                     f"税 {pct(p['tax_rate'])}、利润 {pct(p['profit_rate'])}；{DISCLAIM}")}
    build_detail(xls1, res, meta)
    build_cost(xls2, res, meta)
    build_quote(xls3, res, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(CN[r] for r in ORDER if r in cols))
    print(f"元件 {res['n_all']} 行：计入 {res['n_used']} 行"
          + (f"，{res['n_skip']} 行不计入（数量或单价为负 / 认不出）" if res["n_skip"] else ""))

    print("\n一、成本构成")
    print_table(["项目", "算式", "金额（元）"], [
        ["元件合计", "数量×单价×(1+损耗率) 逐行相加", money(res["comp_total"])],
        ["柜体费", "--cabinet 一次计入", money(p["cabinet"])],
        ["辅材费", f"元件合计 × {pct(p['aux_rate'])}", money(res["aux"])],
        ["人工费", "--labor 一次计入", money(p["labor"])],
        ["管理费", f"前四项 × {pct(p['mgmt_rate'])}", money(res["mgmt"])],
        ["成本合计", "", money(res["cost"])],
        ["税金", f"成本 × {pct(p['tax_rate'])}", money(res["tax"])],
        ["报价", f"(成本+税金) × (1+{pct(p['profit_rate'])})", money(res["quote"])],
        ["毛利额", "报价 − 成本 − 税金", money(res["gross"])],
        ["毛利率", "毛利额 ÷ 报价", pct(res["margin"])],
    ])
    if not p["cabinet"]:
        print("  提示：没给 --cabinet，柜体费按 0 算；要算整柜就加 --cabinet 450")
    if not p["labor"]:
        print("  提示：没给 --labor，人工费按 0 算；要算装配人工就加 --labor 380")

    print("\n二、按类别")
    print_table(["类别", "行数", "金额（元）", "占元件合计"],
                [[e["cat"], e["n"], money(e["amt"]), pct(e["share"])] for e in res["cat"]]
                + [["合计", res["n_used"], money(res["comp_total"]),
                    pct(Decimal("1") if res["comp_total"] else Decimal("0"))]])

    if res["issues"]:
        print_issues(res["issues"])
    else:
        print("\n问题：没发现数量、单价、损耗率、规格、重复元件、类别的问题。")
    nbad = sum(1 for x in res["issues"] if x["lv"] == "✘")
    nwarn = sum(1 for x in res["issues"] if x["lv"] == "⚠")
    print(f"\n汇总：元件合计 {money(res['comp_total'])} 元 → 成本 {money(res['cost'])} 元 → "
          f"报价 {money(res['quote'])} 元，毛利率 {pct(res['margin'])}；✘ {nbad} 条、⚠ {nwarn} 条")
    print("\n已生成：")
    print(f"  {xls1}")
    print("    组价明细（逐行小计、占比、备注）+ 类别汇总 + 口径说明")
    print(f"  {xls2}")
    print("    成本构成（每项带算式和占成本）+ 参数")
    print(f"  {xls3}")
    print("    报价单（按类别 + 费用合计 + 大写金额 + 签字栏）")
    print("\n改过清单之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    """不带文件 = 内置例子自检；带文件 = 体检"""
    if not a.file:
        return check_self()
    f, sheet, rows, hrow, cols = load_list(a)
    lines = parse_lines(rows, hrow, cols)
    if not lines:
        raise hk.UserError(f"「{sheet}」里只有表头，没有元件行")
    res = analyze(lines, params(a))
    print(f"体检：{f.name}（工作表「{sheet}」）{res['n_all']} 行")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(CN[r] for r in ORDER if r in cols))
    if res["issues"]:
        print_issues(res["issues"])
    else:
        print("\n没发现问题：数量、单价、损耗率、规格、类别都齐，没有重复元件。")
    nbad = sum(1 for x in res["issues"] if x["lv"] == "✘")
    nwarn = sum(1 for x in res["issues"] if x["lv"] == "⚠")
    print(f"\n汇总：{res['n_all']} 行，计入 {res['n_used']} 行；元件合计 "
          f"{money(res['comp_total'])} 元；✘ {nbad} 条、⚠ {nwarn} 条")
    if nbad:
        print("先改 ✘ 的（数量、单价为负或认不出）再报价，不然成本是错的。")
    elif nwarn:
        print("只有提醒项；报价前把单价 0、规格空、重复元件这几行核一遍。")
    print("体检不改文件，也不出 Excel；要出三份表跑 price。")
    return 0


def check_self():
    print("内置例子自检（配电箱组价）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    p = {"cabinet": Decimal("400"), "aux_rate": Decimal("0.08"), "labor": Decimal("300"),
         "mgmt_rate": Decimal("0.05"), "tax_rate": Decimal("0.13"), "profit_rate": Decimal("0.10")}

    def L(row, cat, name, spec, qty, price, loss, unit="只"):
        return {"row": row, "cat": cat, "name": name, "spec": spec, "brand": "某牌",
                "unit": unit, "qty_raw": qty, "price_raw": price, "loss_raw": loss,
                "qty": parse_num(qty), "price": parse_num(price), "loss": parse_loss(loss)}

    print("\n例子 1：2 行元件，柜体 400、辅材 8%、人工 300、管理费 5%、税 13%、利润 10%")
    rows = [L(2, "断路器", "微型断路器", "DZ47 C16", 2, 100, "5%"),
            L(3, "导线", "铜芯线", "BV-2.5", 1, 50, "0%")]
    r = analyze(rows, p)
    ok(r["comp_total"] == Decimal("260.00"),
       f"元件小计 = 2×100×1.05 + 1×50 = 260.00（实际 {r['comp_total']}）")
    ok(r["aux"] == Decimal("20.80"),
       f"辅材 = 260 × 8% = 20.80（实际 {r['aux']}）")
    ok(r["mgmt"] == Decimal("49.04"),
       f"管理费 = (260+400+20.80+300) × 5% = 49.04（实际 {r['mgmt']}）")
    ok(r["cost"] == Decimal("1029.84"),
       f"成本 = 260+400+20.80+300+49.04 = 1029.84（实际 {r['cost']}）")
    ok(r["tax"] == Decimal("133.88"),
       f"税金 = 1029.84 × 13% = 133.88（实际 {r['tax']}）")
    ok(r["quote"] == Decimal("1280.09"),
       f"报价 = (1029.84+133.88) × 1.10 = 1280.09（实际 {r['quote']}）")
    ok(r["gross"] == Decimal("116.37"),
       f"毛利额 = 1280.09−1029.84−133.88 = 116.37（实际 {r['gross']}）")
    ok(pct(r["margin"]) == "9.09%",
       f"毛利率 = 116.37 ÷ 1280.09 = 9.09%（实际 {pct(r['margin'])}）")
    ok(r["cat"][0]["cat"] in ("断路器", "导线") and len(r["cat"]) == 2,
       f"按类别分 2 组（实际 {len(r['cat'])}）")
    ok(rmb_upper(Decimal("1280.09")) == "壹仟贰佰捌拾元零玖分",
       f"大写：1280.09 → {rmb_upper(Decimal('1280.09'))}")
    ok(rmb_upper(Decimal("10000")) == "壹万元整",
       f"大写：10000 → {rmb_upper(Decimal('10000'))}")

    print("\n例子 2：数量负、单价负、损耗率 25%、单价 0、规格空、重复元件、类别空")
    rows2 = [
        L(2, "断路器", "塑壳断路器", "NM1-100", -2, 210, "2%"),
        L(3, "接触器", "交流接触器", "CJX2-4011", 2, -85, "1%"),
        L(4, "导线", "铜芯线", "BV-6", 10, 5.8, "25%"),
        L(5, "端子", "接线端子", "UK-6", 40, 0, "2%"),
        L(6, "仪表", "电压表", "", 1, 45, "0%"),
        L(7, "断路器", "微型断路器", "DZ47 C16", 2, 19, "2%"),
        L(8, "端子", "接线端子", "UK-6", 5, 1.8, "2%"),
        L(9, "", "扎带", "4×200", 10, 8, "2%"),
    ]
    r2 = analyze(rows2, p)
    what = "；".join(x["what"] for x in r2["issues"])
    ok(any("数量是负数" in x["what"] for x in r2["issues"]), "报出数量为负")
    ok(any("单价是负数" in x["what"] for x in r2["issues"]), "报出单价为负")
    ok(any("损耗率 25.00% 超过 20%" in x["what"] for x in r2["issues"]), "报出损耗率超 20%")
    ok(any("单价是 0" in x["what"] for x in r2["issues"]), "报出单价 0")
    ok(any("规格型号是空" in x["what"] for x in r2["issues"]), "报出规格为空")
    ok(any("重复" in x["what"] for x in r2["issues"]), "报出重复元件（同名同规格）")
    ok(any("类别是空" in x["what"] for x in r2["issues"]), "报出类别为空")
    ok(r2["n_skip"] == 2 and r2["n_used"] == 6,
       f"负数量和负单价的 2 行不计入合计（计入 {r2['n_used']} 行、排除 {r2['n_skip']} 行）")
    ok(r2["comp_total"] == Decimal("247.04"),
       "元件合计 = 10×5.8×1.25 + 0 + 45 + 2×19×1.02 + 5×1.8×1.02 + 10×8×1.02 = 247.04"
       f"（实际 {r2['comp_total']}）")
    ok("未填类别" in [e["cat"] for e in r2["cat"]], "类别空的行落到「未填类别」")

    print("\n例子 3：损耗率写法 5 / 5% / 0.05 都当 5%")
    ok(parse_loss("5") == parse_loss("5%") == parse_loss("0.05") == Decimal("0.05"),
       "5、5%、0.05 都认成 0.05")

    print("\n" + ("全部通过：算法、界限、合计口径都对。" if not fails else f"有 {len(fails)} 项不对，先修。"))
    return 0 if not fails else 2


SAMPLE = [
    ("断路器", "微型断路器", "DZ47-63 C16 1P", "正泰", "只", 12, 18.5, "2%"),
    ("断路器", "微型断路器", "DZ47-63 C32 3P", "正泰", "只", 4, 68, "2%"),
    ("接触器", "交流接触器", "CJX2-2510", "正泰", "只", 3, 96, "1%"),
    ("接触器", "热继电器", "JRS1-25 4-6A", "德力西", "只", 3, 42, "0%"),
    ("导线", "铜芯线", "BV-2.5mm² 蓝色", "远东", "米", 200, 2.35, "5%"),
    ("导线", "铜芯线", "BV-4mm² 黄绿", "远东", "米", 120, 3.6, "5%"),
    ("端子", "接线端子", "UK-2.5", "菲尼克斯", "只", 60, 1.8, "3%"),
    ("仪表", "电流表", "6L2-A 100/5A", "天正", "只", 3, 38, "0%"),
    ("仪表", "电压表", "6L2-V 450V", "天正", "只", 1, 36, "0%"),
    ("断路器", "塑壳断路器", "NM1-100S/3300", "正泰", "只", -2, 210, "2%"),
    ("接触器", "交流接触器", "CJX2-4011", "德力西", "只", 2, -85, "1%"),
    ("导线", "铜芯线", "BV-6mm² 红色", "远东", "米", 50, 5.8, "25%"),
    ("端子", "接线端子", "UK-6", "菲尼克斯", "只", 40, 0, "2%"),
    ("仪表", "电压表", "", "天正", "只", 1, 45, "0%"),
    ("断路器", "微型断路器", "DZ47-63 C16 1P", "正泰", "只", 2, 19, "2%"),
    ("", "扎带", "4×200mm", "通用", "包", 10, 8, "2%"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_dir.mkdir(parents=True, exist_ok=True)
    out = hk.new_path(out_dir / "元件清单.xlsx")

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    wb = Workbook()
    ws = wb.active
    ws.title = "元件清单"
    ws["A1"] = "配电箱元件清单（示例，品牌、价格是编的，只用来试算）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["类别", "元件名称", "规格型号", "品牌", "单位", "数量", "单价", "损耗率%"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE, 4):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([12, 16, 24, 12, 7, 8, 9, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "16 行，5 个类别（断路器、接触器、导线、端子、仪表）外加 1 行没填类别。",
        "数量负 1 条：塑壳断路器 NM1-100S/3300 写 −2（不计入合计）。",
        "单价负 1 条：交流接触器 CJX2-4011 写 −85（不计入合计）。",
        "损耗率超 20% 1 条：BV-6mm² 红色写 25%。",
        "单价 0 1 条：接线端子 UK-6。",
        "规格空 1 条：电压表。",
        "重复元件 1 条：微型断路器 DZ47-63 C16 1P 出现两次。",
        "类别空 1 条：扎带。",
        "跑 price 元件清单.xlsx 看明细和三份表；不带 --cabinet / --labor 时按 0 算。",
        "手算核对：元件合计 2656.96 → 辅材 212.56 → 管理费 143.48 → 成本 3013.00 → "
        "税金 391.69 → 报价 3745.16，毛利率 9.09%。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 86

    wb.save(str(out))
    print(f"已存：{out}（元件清单 16 行 + 说明）")
    print("故意留的：数量负 1、单价负 1、损耗率超 20% 1、单价 0 1、规格空 1、重复元件 1、类别空 1。")
    print("\n接着跑：price 元件清单.xlsx　（柜体、人工按 0 算）")
    print("　　　　price 元件清单.xlsx --cabinet 450 --labor 380　（算上柜体和人工）")
    print("　　　　check（内置例子自检）　/　check 元件清单.xlsx（体检，不改文件）")
    return 0


def cmd_doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        from openpyxl import Workbook
        Workbook()
        print(f"openpyxl {openpyxl.__version__}：能读元件清单、能写组价表、成本构成、报价单")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    except Exception as e:  # noqa: BLE001
        ok = False
        print(f"openpyxl 能 import 但写不了文件：{e}")
    try:
        import importlib
        m = importlib.import_module("hk_route")
        mod = Path(getattr(m, "__file__", ""))
        print(f"公共库 hk_route 能 import：{mod.name}（{mod.parent.name}/）")
        for fn in ("UserError", "new_path", "need_file", "run"):
            if not hasattr(m, fn):
                ok = False
                print(f"公共库缺 {fn}，换一份新的 _common 再试")
    except ImportError as e:
        ok = False
        print(f"公共库 hk_route 没 import 到：{e}")
        print("在技能目录里跑时把 PYTHONPATH 指到 _common；打包后它就在 scripts 里。")
    from decimal import Decimal as _D
    if _D("0.1") + _D("0.2") != _D("0.3"):
        ok = False
        print("Decimal 算得不对，Python 环境有问题")
    print("金额全部用 Decimal 算，四舍五入到分，不用浮点数。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="pdxz.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = cmd_doctor

    c = s.add_parser("price", help="算元件小计、成本构成、税金、报价和毛利率，出三份 Excel")
    c.add_argument("file", help="元件清单（xlsx / csv）")
    c.add_argument("--sheet", help="Excel 里有多张表时指定哪一张是元件清单")
    c.add_argument("--cabinet", help="柜体费（元），整柜一次计入，默认 0")
    c.add_argument("--aux-rate", help="辅材费率，默认 0.08，也能写 8%% 或 8")
    c.add_argument("--labor", help="人工费（元），整柜一次计入，默认 0")
    c.add_argument("--mgmt-rate", help="管理费率，默认 0.05")
    c.add_argument("--tax-rate", help="税率，默认 0.13")
    c.add_argument("--profit-rate", help="利润率，默认 0.10")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件=内置例子自检；带文件=体检（只报问题，不改文件）")
    c.add_argument("file", nargs="?", help="要体检的元件清单")
    c.add_argument("--sheet")
    c.add_argument("--cabinet", help="柜体费（元），只影响汇总里显示的成本")
    c.add_argument("--aux-rate", help="辅材费率，默认 0.08")
    c.add_argument("--labor", help="人工费（元）")
    c.add_argument("--mgmt-rate", help="管理费率，默认 0.05")
    c.add_argument("--tax-rate", help="税率，默认 0.13")
    c.add_argument("--profit-rate", help="利润率，默认 0.10")

    c = s.add_parser("sample", help="造示例元件清单，故意留 7 类问题")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")

    return hk.run(p, {"price": cmd_price, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
