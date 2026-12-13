"""工程量清单计价：读清单项目 Excel（编码、名称、特征、单位、工程量、人材机单价、管理费率、利润率、风险费），
逐项算综合单价和合价，汇总分部分项，再按费率计措施费、规费、税金，出《清单计价.xlsx》和《计价说明.docx》。
全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import re
import sys
import unicodedata
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

DISCLAIM = ("本表按你表里的单价和费率算，是计价参考：综合单价的实际组价要以当地定额、企业定额、"
            "工程造价信息和合同约定为准；措施费、规费、税金的费率和计算基数也以当地计价规则和合同为准。"
            "计价参考，以定额和合同为准。")

DEFAULT_MEASURE = 0.08
DEFAULT_FEE = 0.025
DEFAULT_TAX = 0.09

ROLE_NAME = {"code": "项目编码", "name": "项目名称", "feature": "项目特征", "unit": "单位",
             "qty": "工程量", "labor": "人工单价", "material": "材料单价", "machine": "机械单价",
             "mgmt": "管理费率", "profit": "利润率", "risk": "风险费", "measure": "措施费率",
             "price": "综合单价", "amount": "合价"}

ALIASES = {
    "code": ["项目编码", "清单编码", "清单项目编码", "项目编号", "定额编号", "编码", "编号"],
    "name": ["项目名称", "清单项目名称", "分部分项工程名称", "子目名称", "工程名称", "名称", "项目"],
    "feature": ["项目特征", "项目特征描述", "特征描述", "工作内容", "特征", "做法"],
    "unit": ["计量单位", "单位"],
    "qty": ["工程量", "工程数量", "计算量", "数量"],
    "labor": ["人工费单价", "人工单价", "人工工日单价", "人工费", "人工"],
    "material": ["材料费单价", "材料单价", "主材单价", "材料费", "材料"],
    "machine": ["机械费单价", "机械单价", "机具费单价", "机械费", "机械", "机具费"],
    "mgmt": ["管理费率", "企业管理费率", "现场管理费率", "企业管理费", "管理费"],
    "profit": ["利润率", "利润"],
    "risk": ["风险费单价", "风险费用", "风险费", "风险"],
    "measure": ["措施费费率", "措施项目费率", "措施费率"],
    "price": ["综合单价", "除税单价", "含税单价", "全费用单价", "单价"],
    "amount": ["综合合价", "合计金额", "合价", "金额", "总价", "小计"],
}

TOTAL_WORDS = {"合计", "总计", "小计", "本页小计", "分部分项合计", "合计金额", "总合计",
               "含税合计", "不含税合计", "总价", "合计（元）"}

NUM_RE = re.compile(r"[-+]?(?:\d+(?:\.\d*)?|\.\d+)")


# ---------- 通用小工具 ----------

def dw(s):
    """显示宽度：中文算 2"""
    return sum(2 if unicodedata.east_asian_width(c) in "WF" else 1 for c in str(s))


def pad(s, n, right=False):
    s = "" if s is None else str(s)
    k = max(n - dw(s), 0)
    return " " * k + s if right else s + " " * k


def print_table(head, rows):
    widths = [max(dw(h), *(dw(r[i]) for r in rows)) if rows else dw(h) for i, h in enumerate(head)]
    print("  ".join(pad(h, widths[i]) for i, h in enumerate(head)))
    print("  ".join("-" * w for w in widths))
    for r in rows:
        print("  ".join(pad(v, widths[i], right=(i > 0)) for i, v in enumerate(r)))


def r2(x):
    """金额四舍五入到分（不用银行家舍入）"""
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def fm(x, nd=2):
    if x is None:
        return "—"
    return f"{x:,.{nd}f}"


def fp(r):
    return "—" if r is None else f"{r * 100:.2f}%"


def fq(x):
    if x is None:
        return "—"
    if abs(x - round(x)) < 1e-9:
        return f"{x:,.0f}"
    return f"{x:,.3f}".rstrip("0").rstrip(".")


def norm(s):
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", str(s or "")))


def clean_header(v):
    if v is None:
        return ""
    s = unicodedata.normalize("NFKC", str(v))
    s = re.sub(r"\([^)]*\)", "", s)
    s = re.sub(r"[\[\]【】]", "", s)
    s = re.sub(r"\s+", "", s)
    return s.replace("：", "").replace(":", "").strip()


def match_role(h):
    """表头 → 字段。先精确，再前后缀，最后包含；越长的别名越优先。"""
    h = clean_header(h)
    if not h or len(h) > 20:
        return None
    best = (0, None)
    for role, names in ALIASES.items():
        for n in names:
            if h == n:
                sc = 100 + len(n)
            elif h.startswith(n) or h.endswith(n):
                sc = 50 + len(n)
            elif n in h:
                sc = 20 + len(n)
            else:
                continue
            if sc > best[0]:
                best = (sc, role)
    return best[1]


def parse_num(v):
    """金额、数量：认 ¥1,234.50、120m³、85 元、1.2 万"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = unicodedata.normalize("NFKC", str(v)).strip()
    if not s:
        return None
    s = s.replace(",", "").replace("，", "").replace("¥", "").replace("￥", "").replace("$", "")
    m = NUM_RE.search(s)
    if not m:
        return None
    x = float(m.group())
    if "万" in s:
        x *= 10000
    elif "千" in s:
        x *= 1000
    return x


def parse_rate(v):
    """费率：8%、8、0.08 都认成 0.08；超过 100（如 150）认成 1.5，交给校验去报"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        n, pct = float(v), False
    else:
        s = unicodedata.normalize("NFKC", str(v)).strip()
        if not s:
            return None
        pct = "%" in s
        n = parse_num(s)
        if n is None:
            return None
    if pct or abs(n) > 1:
        return n / 100.0
    return n


def rate_arg(s):
    r = parse_rate(s)
    if r is None:
        raise argparse.ArgumentTypeError(f"费率认不出：{s}（写 8% 或 0.08 都行）")
    return r


# ---------- 读表 ----------

def load_book(f):
    if f.suffix.lower() not in (".xlsx", ".xlsm"):
        raise hk.UserError(f"{f.name} 不是 .xlsx / .xlsm：老的 .xls 或 .csv 先在 Excel 里另存为 .xlsx")
    try:
        from openpyxl import load_workbook
    except ImportError:
        raise hk.UserError("没装 openpyxl：pip install -r requirements.txt")
    try:
        wb = load_workbook(str(f), data_only=True)
    except Exception as e:  # noqa: BLE001
        raise hk.UserError(f"这个 Excel 打不开：{type(e).__name__}：{e}")
    return [(ws.title, [[c.value for c in row] for row in ws.iter_rows()]) for ws in wb.worksheets]


def best_header(rows):
    best = (0, None, {})
    for i, r in enumerate(rows[:12]):
        cols = {}
        for j, v in enumerate(r):
            role = match_role(v)
            if role and role not in cols:
                cols[role] = j
        score = len(cols) + (3 if "name" in cols else 0) + (3 if "qty" in cols else 0)
        if score > best[0]:
            best = (score, i, cols)
    return best[1], best[2]


def load_picked(f, want=None):
    sheets = load_book(f)
    if want:
        hit = [s for s in sheets if s[0] == want] or [s for s in sheets if want in s[0]]
        if not hit:
            raise hk.UserError(f"没有「{want}」这张表；这张工作簿里有：" + "、".join(s[0] for s in sheets))
        sheets = hit
    best = None
    for title, rows in sheets:
        hrow, cols = best_header(rows)
        if hrow is None or "name" not in cols or "qty" not in cols:
            continue
        n = sum(1 for r in rows[hrow + 1:] if any(v is not None and str(v).strip() for v in r))
        score = len(cols) * 10 + min(n, 200)
        if best is None or score > best[0]:
            best = (score, title, rows, hrow, cols)
    if best is None:
        allsheets = "、".join(s[0] for s in sheets)
        raise hk.UserError("没认出清单表头：要有一行写着「项目名称」和「工程量」（或「数量」），"
                           f"表头下面一行一个清单项，别合并单元格。看过的工作表：{allsheets}")
    return best[1], best[2], best[3], best[4]


def cell(r, cols, role):
    j = cols.get(role)
    if j is None or j >= len(r):
        return None
    return r[j]


def text_of(v):
    return "" if v is None else str(v).strip()


def parse_items(rows, hrow, cols):
    items, totals, skipped = [], [], []
    used_idx = set(cols.values())
    for i in range(hrow + 1, len(rows)):
        r = rows[i]
        if all(v is None or str(v).strip() == "" for v in r):
            continue
        if all((j not in used_idx) or v is None or str(v).strip() == "" for j, v in enumerate(r)):
            continue
        name = text_of(cell(r, cols, "name"))
        nm = norm(name)
        if nm in TOTAL_WORDS:
            totals.append({"row": i + 1, "label": nm,
                           "amount": parse_num(cell(r, cols, "amount")),
                           "qty": parse_num(cell(r, cols, "qty"))})
            continue
        it = {
            "row": i + 1,
            "code": text_of(cell(r, cols, "code")),
            "name": name,
            "feature": text_of(cell(r, cols, "feature")),
            "unit": text_of(cell(r, cols, "unit")),
            "qty": parse_num(cell(r, cols, "qty")),
            "labor": parse_num(cell(r, cols, "labor")),
            "material": parse_num(cell(r, cols, "material")),
            "machine": parse_num(cell(r, cols, "machine")),
            "mgmt": parse_rate(cell(r, cols, "mgmt")),
            "profit": parse_rate(cell(r, cols, "profit")),
            "risk": parse_num(cell(r, cols, "risk")),
            "measure": parse_rate(cell(r, cols, "measure")),
            "price_in": parse_num(cell(r, cols, "price")),
            "amount_in": parse_num(cell(r, cols, "amount")),
        }
        if (not name and it["qty"] is None and it["labor"] is None
                and it["material"] is None and it["machine"] is None):
            skipped.append(i + 1)
            continue
        items.append(it)
    return items, totals, skipped


# ---------- 计价 ----------

def compute_one(it):
    lab = it["labor"] or 0.0
    mat = it["material"] or 0.0
    mac = it["machine"] or 0.0
    base = lab + mat + mac
    mg = it["mgmt"] or 0.0
    pf = it["profit"] or 0.0
    risk = it["risk"] or 0.0
    s1 = base * (1 + mg)
    s2 = s1 * (1 + pf)
    up = r2(s2 + risk)
    qty = it["qty"]
    amt = r2(up * qty) if qty is not None else None
    return {"labor": lab, "material": mat, "machine": mac, "base": base,
            "mgmt": mg, "profit": pf, "risk": risk,
            "s1": s1, "s2": s2, "unit_price": up, "qty": qty, "amount": amt}


def validate(items, calc, totals, cols):
    issues = []
    seen = {}
    has_amount = "amount" in cols
    for it, c in zip(items, calc):
        row = it["row"]
        nm = it["name"] or "（未写项目名称）"
        q = it["qty"]
        if q is None:
            issues.append({"row": row, "level": "✘", "name": nm, "code": "qty",
                           "what": "工程量空着或是认不出的文字",
                           "fix": "补上工程量（只填数字，单位写在单位列）；「120m³」这种也能认，但别写成「按实结算」。"})
        elif q <= 0:
            issues.append({"row": row, "level": "✘", "name": nm, "code": "qty",
                           "what": f"工程量 {fq(q)}，是 0 或负数",
                           "fix": "工程量为 0 的项要么删掉、要么补数；负数只有在按负变更冲减时才成立，要附签证单并写清依据。"})

        vals = {"人工单价": it["labor"], "材料单价": it["material"], "机械单价": it["machine"]}
        if all(v is None for v in vals.values()):
            issues.append({"row": row, "level": "✘", "name": nm, "code": "price",
                           "what": "人工、材料、机械单价三个都是空的",
                           "fix": "至少填人工和材料单价；这一项甲供材料或只计人工的，写 0 并在项目特征里说明。"})
        for label, v in vals.items():
            if v is not None and v < 0:
                issues.append({"row": row, "level": "✘", "name": nm, "code": "price",
                               "what": f"{label}是负数（{fm(v)}）",
                               "fix": "单价不能为负；冲减要在合价层面做，不要靠负单价。"})

        code = norm(it["code"])
        if not code:
            issues.append({"row": row, "level": "⚠", "name": nm, "code": "nocode",
                           "what": "项目编码空着",
                           "fix": "补上 12 位清单编码（前 9 位是清单项目、后 3 位是顺序码），不然对不上招标清单。"})
        elif code in seen:
            issues.append({"row": row, "level": "✘", "name": nm, "code": "dup",
                           "what": f"项目编码 {it['code']} 和第 {seen[code]} 行重复",
                           "fix": "同一个编码只能出现一次；确实是两个部位，编码后三位要改，项目名称里也写清部位。"})
        else:
            seen[code] = row

        if not it["unit"]:
            issues.append({"row": row, "level": "⚠", "name": nm, "code": "unit",
                           "what": "单位空着",
                           "fix": "补上计量单位（m、m2、m3、t、樘、台、项）；单位缺了，合价没法核，也没法和别的表对。"})

        for key, label in (("mgmt", "管理费率"), ("profit", "利润率"), ("measure", "措施费率")):
            v = it.get(key)
            if v is None:
                continue
            if v > 1 or v < 0:
                issues.append({"row": row, "level": "✘", "name": nm, "code": "rate",
                               "what": f"{label} {fp(v)}，不在 0–100% 之间",
                               "fix": "费率填百分比数字（8）或小数（0.08）都行；填 150 会被当成 150%，要填 15% 就写 15 或 0.15。"})

        if has_amount and it["amount_in"] is not None and q:
            price = it["price_in"]
            if price is not None:
                exp = r2(price * q)
                diff = r2(it["amount_in"] - exp)
                if abs(diff) > max(1.0, abs(it["amount_in"]) * 0.005):
                    issues.append({"row": row, "level": "✘", "name": nm, "code": "rowsum",
                                   "what": (f"合价 {fm(it['amount_in'])} 和「综合单价 {fm(price)} × 工程量 "
                                            f"{fq(q)} = {fm(exp)}」对不上，差 {fm(diff)}"),
                                   "fix": "按综合单价 × 工程量重算合价；单价有小数位约定的按约定精度先定单价再乘。"})

    item_sum = r2(sum(c["amount"] or 0 for c in calc))
    if has_amount and any(it["amount_in"] is not None for it in items):
        detail_sum = r2(sum((it["amount_in"] if it["amount_in"] is not None else (c["amount"] or 0))
                            for it, c in zip(items, calc)))
        basis_txt = ("明细「合价」列相加" if all(it["amount_in"] is not None for it in items)
                     else "明细合价相加（缺合价的行按综合单价 × 工程量补）")
    else:
        detail_sum = item_sum
        basis_txt = "按「综合单价 × 工程量」逐项重算后相加"
    for t in totals:
        if t["amount"] is None:
            continue
        diff = r2(t["amount"] - detail_sum)
        if abs(diff) > max(1.0, abs(t["amount"]) * 0.005):
            issues.append({"row": t["row"], "level": "✘", "name": f"合计行「{t['label']}」", "code": "sumrow",
                           "what": f"合计写 {fm(t['amount'])}，{basis_txt}是 {fm(detail_sum)}，差 {fm(diff)}",
                           "fix": "合计行和明细必须一致；合计错了，后面措施费、规费、税金会跟着全错，先查有没有漏行。"})

    if items and all(it["mgmt"] is None and it["profit"] is None for it in items):
        extra = ""
        given = [(it, c) for it, c in zip(items, calc) if it["price_in"] is not None]
        if given:
            it0, c0 = given[0]
            extra = (f"；另外，表里已经有综合单价（如第 {it0['row']} 行 {fm(it0['price_in'])}），"
                     f"calc 会按 0 费率重算成 {fm(c0['unit_price'])}，两者不一致")
        issues.append({"row": None, "level": "⚠", "name": "全表", "code": "norate",
                       "what": "管理费率和利润率整列都是空的，综合单价等于人材机小计" + extra,
                       "fix": "把管理费率、利润率补上（清单计价一般管理费 3%–10%、利润 3%–7%），否则综合单价会偏低。"})
    if items and all(it["labor"] is None and it["material"] is None and it["machine"] is None for it in items):
        issues.append({"row": None, "level": "✘", "name": "全表", "code": "noprice",
                       "what": "整张表没认出人材机单价列，或者三列都是空的",
                       "fix": "表头写「人工单价」「材料单价」「机械单价」（可带单位，如「人工单价(元)」）；"
                              "单价按计量单位填，不是合价。"})
    issues.sort(key=lambda x: (x["row"] is None, x["row"] or 0))
    return issues, item_sum


def measure_plan(items, calc, default_rate):
    """措施费：按行填了措施费率的逐行算，没填的用 --measure-rate"""
    per_row = any(it["measure"] is not None for it in items)
    if not per_row:
        base = r2(sum(c["amount"] or 0 for c in calc))
        fee = r2(base * default_rate)
        return False, [{"rate": default_rate, "base": base, "fee": fee, "n": len(items)}], fee
    groups = {}
    for it, c in zip(items, calc):
        rate = it["measure"] if it["measure"] is not None else default_rate
        amt = c["amount"] or 0.0
        g = groups.setdefault(rate, {"rate": rate, "base": 0.0, "fee": 0.0, "n": 0})
        g["base"] += amt
        g["fee"] += r2(amt * rate)
        g["n"] += 1
    rows = sorted(groups.values(), key=lambda g: -g["rate"])
    for g in rows:
        g["base"] = r2(g["base"])
        g["fee"] = r2(g["fee"])
    return True, rows, r2(sum(g["fee"] for g in rows))


def material_top(rows, top=5):
    tot = r2(sum(r["material"] * (r["qty"] or 0) for r in rows))
    bucket = {}
    for r in rows:
        if not r["name"]:
            continue
        cost = r2(r["material"] * (r["qty"] or 0))
        b = bucket.setdefault(r["name"], {"name": r["name"], "cost": 0.0, "unit": r["unit"]})
        b["cost"] = r2(b["cost"] + cost)
    order = sorted(bucket.values(), key=lambda b: -b["cost"])[:top]
    return tot, order


def build_plan(items, calc, args):
    item_total = r2(sum(c["amount"] or 0 for c in calc))
    per_row, mrows, measure_total = measure_plan(items, calc, args.measure_rate)
    base_fee = r2(item_total + measure_total)
    fee = r2(base_fee * args.fee_rate)
    pre_tax = r2(item_total + measure_total + fee)
    tax = r2(pre_tax * args.tax_rate)
    total = r2(pre_tax + tax)
    area = args.area if (args.area and args.area > 0) else None
    unit_cost = r2(total / area) if area else None
    mat_total, mat_top = material_top(calc)
    return {"item_total": item_total, "measure_rows": mrows, "per_row_measure": per_row,
            "measure_total": measure_total, "fee": fee, "pre_tax": pre_tax, "tax": tax,
            "total": total, "area": area, "unit_cost": unit_cost,
            "material_total": mat_total, "material_top": mat_top,
            "params": {"measure": args.measure_rate, "fee": args.fee_rate, "tax": args.tax_rate}}


# ---------- Word ----------

class Doc:
    def __init__(self):
        from docx import Document
        from docx.shared import Cm
        self.d = Document()
        sec = self.d.sections[0]
        sec.page_width, sec.page_height = Cm(21), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.2)
        sec.left_margin = sec.right_margin = Cm(2.4)

    def run(self, p, text, size=11, font="宋体", bold=False, color=None):
        from docx.oxml.ns import qn
        from docx.shared import Pt, RGBColor
        r = p.add_run("" if text is None else str(text))
        r.font.name = "Times New Roman"
        r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), font)
        r.font.size = Pt(size)
        r.bold = bold
        if color:
            r.font.color.rgb = RGBColor(*color)
        return r

    def p(self, text="", size=11, font="宋体", bold=False, center=False, before=0, after=2, color=None):
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt
        q = self.d.add_paragraph()
        f = q.paragraph_format
        f.line_spacing = 1.4
        f.space_before, f.space_after = Pt(before), Pt(after)
        if center:
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if text:
            self.run(q, text, size, font, bold, color)
        return q

    def hint(self, text):
        return self.p(text, 9, color=(120, 120, 120))

    def h(self, text, size=13):
        q = self.p(text, size, "黑体", True, before=10, after=4)
        q.paragraph_format.keep_with_next = True
        return q

    def table(self, head, rows, widths, size=9.5):
        from docx.shared import Cm
        allr = ([head] if head else []) + rows
        t = self.d.add_table(rows=len(allr), cols=len(widths))
        t.style = "Table Grid"
        t.autofit = False
        for i, r in enumerate(allr):
            hd = bool(head) and i == 0
            for j, v in enumerate(r):
                c = t.cell(i, j)
                c.width = Cm(widths[j])
                c.paragraphs[0].text = ""
                self.run(c.paragraphs[0], v, size, "黑体" if hd else "宋体", hd)
        for j, w in enumerate(widths):
            t.columns[j].width = Cm(w)
        self.p(after=4)
        return t

    def save(self, out):
        self.d.save(str(out))


def report_docx(out, ctx):
    d = Doc()
    d.p("工程量清单计价说明", 20, "黑体", True, center=True, after=2)
    d.p(f"{ctx['file']}　｜　工作表：{ctx['sheet']}　｜　清单项目 {ctx['n']} 个", 9.5,
        color=(110, 110, 110), center=True, after=10)
    p = ctx["plan"]

    CN = "一二三四五六七八九十"
    sec_no = [0]

    def sec(text):
        sec_no[0] += 1
        return d.h(f"{CN[sec_no[0] - 1]}、{text}")

    sec("计价口径")
    for t in ctx["basis"]:
        d.p(t, 10.5, after=3)

    sec("综合单价怎么算")
    d.p("综合单价 =（人工费 + 材料费 + 机械费）×（1 + 管理费率）×（1 + 利润率）+ 风险费", 11, "黑体", True, after=4)
    d.p("表里填的人工、材料、机械单价都是「每个计量单位」的钱，所以人工费就是人工单价、材料费就是材料单价、"
        "机械费就是机械单价；工程量只在最后乘一次，不要在人材机单价里再乘。", 10.5, after=3)
    d.p("逐步算：① 人材机小计 = 人工 + 材料 + 机械；② 加管理费 = 人材机小计 ×（1 + 管理费率）；"
        "③ 加利润 = ② ×（1 + 利润率）；④ 加风险费 = ③ + 风险费，就是综合单价，保留两位小数；"
        "⑤ 合价 = 综合单价 × 工程量，保留两位小数。", 10.5, after=3)
    if ctx["example"]:
        d.p("拿合价最大的这一项验算：", 10.5, before=4)
        d.p(ctx["example"], 10.5, after=4)

    sec("措施费、规费、税金")
    d.table(["步骤", "公式", "本次数值"], [
        ["1 分部分项工程费", "Σ 各清单项合价（综合单价 × 工程量）", fm(p["item_total"])],
        ["2 措施项目费", ("Σ 各清单项合价 × 该行措施费率" if p["per_row_measure"]
                          else "分部分项工程费 × 措施费率"), fm(p["measure_total"])],
        ["3 规费", "（分部分项 + 措施项目）× 规费率", fm(p["fee"])],
        ["4 税前造价", "分部分项 + 措施项目 + 规费", fm(p["pre_tax"])],
        ["5 税金", "税前造价 × 税率", fm(p["tax"])],
        ["6 含税工程造价", "税前造价 + 税金", fm(p["total"])],
    ], [3.4, 8.2, 4.4])
    d.hint(f"本次费率：措施费 {fp(p['params']['measure'])}（{'按行内措施费率' if p['per_row_measure'] else '统一按此费率'}）、"
           f"规费 {fp(p['params']['fee'])}、税金 {fp(p['params']['tax'])}。"
           "规费以「分部分项 + 措施」为基数、税金以税前造价为基数，这是清单计价的常用口径；"
           "当地计价规则规定的基数不一样（有的把规费基数只算人工费），按当地规则改。")

    sec("费用汇总")
    tot = p["total"] or 1
    d.table(["费用名称", "金额（元）", "占含税造价", "计算式"], [
        ["分部分项工程费", fm(p["item_total"]), fp(p["item_total"] / tot), "见表「分部分项」合计"],
        ["措施项目费", fm(p["measure_total"]), fp(p["measure_total"] / tot),
         f"{fm(p['item_total'])} × {fp(p['params']['measure'])}" if not p["per_row_measure"]
         else "按行内措施费率逐项计"],
        ["规费", fm(p["fee"]), fp(p["fee"] / tot),
         f"({fm(p['item_total'])} + {fm(p['measure_total'])}) × {fp(p['params']['fee'])}"],
        ["税金（增值税）", fm(p["tax"]), fp(p["tax"] / tot),
         f"{fm(p['pre_tax'])} × {fp(p['params']['tax'])}"],
        ["含税工程造价", fm(p["total"]), "100.00%", f"{fm(p['pre_tax'])} + {fm(p['tax'])}"],
    ], [3.6, 3.8, 3.2, 5.4])

    sec("主要材料占比 Top 5")
    if p["material_top"]:
        rows = []
        for i, m in enumerate(p["material_top"], 1):
            share_m = m["cost"] / p["material_total"] if p["material_total"] else 0
            share_i = m["cost"] / p["item_total"] if p["item_total"] else 0
            rows.append([i, m["name"], fm(m["cost"]), fp(share_m), fp(share_i)])
        d.table(["排名", "清单项目（材料费口径）", "材料费（元）", "占材料费", "占分部分项"], rows,
                [1.4, 7.2, 3.4, 2.4, 2.6])
        d.hint(f"材料费按「材料单价 × 工程量」算，合计 {fm(p['material_total'])} 元，"
               f"占分部分项 {fp(p['material_total'] / p['item_total'] if p['item_total'] else 0)}；"
               "这里按清单项目汇总，不是按材料品种，要按品种看得另做材料分析表。")
    else:
        d.p("表里没填材料单价，算不出材料占比。")

    sec("单方造价")
    if p["unit_cost"] is not None:
        d.p(f"建筑面积 {fm(p['area'])} m2，含税工程造价 {fm(p['total'])} 元，"
            f"单方造价 {fm(p['unit_cost'])} 元/m2。", 11)
        d.hint("单方造价 = 含税工程造价 ÷ 建筑面积；只含本次清单范围内的费用，不含土地、前期、家具等。")
    else:
        d.p("没给建筑面积，没算单方造价；要算就加 --area（单位 m2）。", 10.5)
        d.hint("单方造价 = 含税工程造价 ÷ 建筑面积，是横向比对的粗指标，不能直接当结算依据。")

    if ctx["issues"]:
        sec("检查时发现的问题")
        for it in ctx["issues"]:
            where = "全表" if it["row"] is None else f"第 {it['row']} 行"
            d.p(f"{it['level']} {where} {it['name']}：{it['what']}", 10.5, after=1)
            d.p(f"　　改：{it['fix']}", 9.5, color=(90, 90, 90), after=3)

    sec("说明")
    for t in ctx["notes"]:
        d.p("· " + t, 10, after=2)
    d.p()
    d.hint(DISCLAIM)
    d.save(out)


# ---------- Excel ----------

def report_xlsx(out, ctx):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    head_fill = PatternFill("solid", fgColor="DCE6F1")
    tot_fill = PatternFill("solid", fgColor="F2F2F2")
    wb = Workbook()

    def head_row(ws, r, head, widths):
        for j, h in enumerate(head, 1):
            c = ws.cell(r, j, h)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w

    def title(ws, text, sub):
        ws["A1"] = text
        ws["A1"].font = Font(bold=True, size=14)
        ws["A2"] = sub
        ws["A2"].font = Font(size=9, color="666666")

    p = ctx["plan"]
    rows = ctx["rows"]

    # 1 分部分项
    ws = wb.active
    ws.title = "分部分项"
    title(ws, "分部分项工程量清单计价表",
          f"{ctx['file']}｜工作表：{ctx['sheet']}｜{len(rows)} 个清单项｜"
          "金额列是数值，最后一列写的是计算式，改数请按计算式重算")
    head = ["序号", "项目编码", "项目名称", "项目特征", "单位", "工程量", "人工单价", "材料单价",
            "机械单价", "人材机小计", "管理费率", "利润率", "风险费", "综合单价", "合价", "计算式（备注）"]
    head_row(ws, 4, head, [6, 15, 24, 34, 7, 11, 10, 10, 10, 12, 9, 8, 9, 12, 14, 46])
    for i, r in enumerate(rows, 5):
        qty = r["qty"]
        vals = [i - 4, r["code"], r["name"], r["feature"], r["unit"], qty,
                r["labor"] or None, r["material"] or None, r["machine"] or None, r2(r["base"]),
                r["mgmt"], r["profit"], r["risk"] or None, r["unit_price"], r["amount"],
                f"({r['labor']:g}+{r['material']:g}+{r['machine']:g})×(1+{fp(r['mgmt'])})×(1+{fp(r['profit'])})"
                f"+{r['risk']:g}={r['unit_price']:g}；×{fq(qty)}={fm(r['amount'])}"]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            c.alignment = Alignment(vertical="top", wrap_text=(j in (3, 4, 16)))
            if j == 6:
                c.number_format = "#,##0.###"
            elif j in (7, 8, 9, 10, 13, 14, 15):
                c.number_format = "#,##0.00"
            elif j in (11, 12):
                c.number_format = "0.00%"
    last = 5 + len(rows)
    ws.cell(last, 3, "分部分项合计").font = Font(bold=True)
    c = ws.cell(last, 15, p["item_total"])
    c.font = Font(bold=True)
    c.number_format = "#,##0.00"
    c.fill = tot_fill
    ws.cell(last, 16, "Σ 各清单项合价").font = Font(size=9, color="666666")
    ws.freeze_panes = "A5"

    # 2 措施项目
    ws2 = wb.create_sheet("措施项目")
    title(ws2, "措施项目费计算表",
          "安全文明施工费属不可竞争费用，必须按当地规定单列计取；本表按你给的措施费率估算")
    head_row(ws2, 4, ["序号", "措施项目", "计算基础", "费率", "金额（元）", "计算式（备注）"],
             [6, 26, 40, 9, 14, 44])
    r0 = 5
    for i, g in enumerate(p["measure_rows"], 1):
        base_txt = (f"分部分项中措施费率 {fp(g['rate'])} 的 {g['n']} 项合价合计"
                    if p["per_row_measure"] else f"分部分项工程费合计（{g['n']} 项）")
        vals = [i, f"措施项目费（费率 {fp(g['rate'])}）", base_txt, g["rate"], g["fee"],
                f"{fm(g['base'])} × {fp(g['rate'])} = {fm(g['fee'])}"]
        for j, v in enumerate(vals, 1):
            c = ws2.cell(r0 + i - 1, j, v)
            if j == 4:
                c.number_format = "0.00%"
            elif j == 5:
                c.number_format = "#,##0.00"
            c.alignment = Alignment(vertical="top", wrap_text=(j == 3))
    rr = r0 + len(p["measure_rows"])
    ws2.cell(rr, 2, "措施项目费合计").font = Font(bold=True)
    c = ws2.cell(rr, 5, p["measure_total"])
    c.font = Font(bold=True)
    c.number_format = "#,##0.00"
    c.fill = tot_fill
    ws2.cell(rr, 6, "Σ 各行措施费").font = Font(size=9, color="666666")

    # 3 规费税金
    ws3 = wb.create_sheet("规费税金")
    title(ws3, "规费、税金计算表",
          "规费以「分部分项 + 措施」为基数，税金以税前造价为基数；当地规则不同的按当地规则改")
    head_row(ws3, 4, ["序号", "费用名称", "计算基础", "费率", "金额（元）", "计算式（备注）"],
             [6, 22, 26, 9, 15, 52])
    fee_rows = [
        (1, "分部分项工程费", "明细合计", None, p["item_total"], "见表「分部分项」合计行"),
        (2, "措施项目费", "分部分项工程费", p["params"]["measure"] if not p["per_row_measure"] else None,
         p["measure_total"], f"{fm(p['item_total'])} × {fp(p['params']['measure'])}"
         if not p["per_row_measure"] else "见表「措施项目」合计行"),
        (3, "规费", "分部分项 + 措施项目", p["params"]["fee"], p["fee"],
         f"({fm(p['item_total'])} + {fm(p['measure_total'])}) × {fp(p['params']['fee'])}"),
        (4, "税前造价", "1 + 2 + 3", None, p["pre_tax"],
         f"{fm(p['item_total'])} + {fm(p['measure_total'])} + {fm(p['fee'])}"),
        (5, "税金（增值税）", "税前造价", p["params"]["tax"], p["tax"],
         f"{fm(p['pre_tax'])} × {fp(p['params']['tax'])}"),
        (6, "含税工程造价", "4 + 5", None, p["total"], f"{fm(p['pre_tax'])} + {fm(p['tax'])}"),
    ]
    for i, (n, name, base, rate, amt, f) in enumerate(fee_rows, 5):
        ws3.cell(i, 1, n)
        ws3.cell(i, 2, name)
        ws3.cell(i, 3, base)
        c = ws3.cell(i, 4, rate)
        if rate is not None:
            c.number_format = "0.00%"
        c = ws3.cell(i, 5, amt)
        c.number_format = "#,##0.00"
        ws3.cell(i, 6, f).alignment = Alignment(wrap_text=True, vertical="top")
        if n in (4, 6):
            ws3.cell(i, 2).font = Font(bold=True)
            ws3.cell(i, 5).font = Font(bold=True)
            ws3.cell(i, 5).fill = tot_fill

    # 4 汇总
    ws4 = wb.create_sheet("汇总")
    title(ws4, "工程量清单计价汇总",
          f"{ctx['file']}｜{len(rows)} 个清单项｜措施费 {fp(p['params']['measure'])}、"
          f"规费 {fp(p['params']['fee'])}、税金 {fp(p['params']['tax'])}")
    ws4.column_dimensions["A"].width = 26
    ws4.column_dimensions["B"].width = 18
    ws4.column_dimensions["C"].width = 14
    ws4.column_dimensions["D"].width = 46
    head_row(ws4, 4, ["项目", "数值", "占比", "计算式（备注）"], [26, 18, 14, 46])
    tot = p["total"] or 1
    body = [
        ("分部分项工程费", p["item_total"], p["item_total"] / tot, "Σ 清单项合价"),
        ("措施项目费", p["measure_total"], p["measure_total"] / tot,
         f"分部分项 × {fp(p['params']['measure'])}" if not p["per_row_measure"] else "按行内措施费率"),
        ("规费", p["fee"], p["fee"] / tot,
         f"(分部分项 + 措施) × {fp(p['params']['fee'])}"),
        ("税前造价", p["pre_tax"], p["pre_tax"] / tot, "分部分项 + 措施 + 规费"),
        ("税金（增值税）", p["tax"], p["tax"] / tot, f"税前造价 × {fp(p['params']['tax'])}"),
        ("含税工程造价", p["total"], 1.0, "税前造价 + 税金"),
    ]
    for i, (k, v, share, f) in enumerate(body, 5):
        ws4.cell(i, 1, k)
        c = ws4.cell(i, 2, v)
        c.number_format = "#,##0.00"
        c = ws4.cell(i, 3, share)
        c.number_format = "0.00%"
        ws4.cell(i, 4, f)
        if k in ("税前造价", "含税工程造价"):
            for j in (1, 2):
                ws4.cell(i, j).font = Font(bold=True)
            ws4.cell(i, 2).fill = tot_fill

    r = 5 + len(body) + 1
    ws4.cell(r, 1, "单方造价").font = Font(bold=True)
    if p["unit_cost"] is not None:
        c = ws4.cell(r, 2, p["unit_cost"])
        c.number_format = "#,##0.00"
        ws4.cell(r, 4, f"{fm(p['total'])} ÷ {fm(p['area'])} m2")
    else:
        ws4.cell(r, 2, "—")
        ws4.cell(r, 4, "没给建筑面积（--area），未算")

    r += 2
    ws4.cell(r, 1, "主要材料 Top 5（按清单项目）").font = Font(bold=True)
    head_row(ws4, r + 1, ["排名", "清单项目", "材料费（元）", "占材料费 / 占分部分项"], [26, 18, 14, 46])
    for i, m in enumerate(p["material_top"], 1):
        ws4.cell(r + 1 + i, 1, i)
        ws4.cell(r + 1 + i, 2, m["name"])
        c = ws4.cell(r + 1 + i, 3, m["cost"])
        c.number_format = "#,##0.00"
        ws4.cell(r + 1 + i, 4,
                 f"{fp(m['cost'] / p['material_total'] if p['material_total'] else 0)} / "
                 f"{fp(m['cost'] / p['item_total'] if p['item_total'] else 0)}")
    ws4.cell(r + 1 + len(p["material_top"]) + 1, 1, "材料费合计").font = Font(bold=True)
    c = ws4.cell(r + 1 + len(p["material_top"]) + 1, 3, p["material_total"])
    c.number_format = "#,##0.00"

    wb.save(str(out))


# ---------- 命令 ----------

def build_context(f, sheet, items, rows, issues, plan):
    basis = [
        f"计价范围：只计这张工作表里的 {len(rows)} 个清单项；总承包服务费、暂列金额、专业工程暂估价没算，"
        "要算的话先加成清单项再跑一遍。",
        "单价口径：人工、材料、机械单价按「元 / 计量单位」填，本表直接按你填的数计；"
        "如果表里的材料单价是含税价，税金会和第三部分重复，计价前先统一成不含税。",
        f"费率：管理费率、利润率逐行取表内值；措施费 {fp(plan['params']['measure'])}、"
        f"规费 {fp(plan['params']['fee'])}、税金 {fp(plan['params']['tax'])}"
        + ("（措施费按行内措施费率算）。" if plan["per_row_measure"] else "（措施费按分部分项合计计）。"),
        "金额一律保留两位小数，四舍五入到分；综合单价先定到分，再乘工程量得合价。",
    ]
    example = ""
    if rows:
        top = max(rows, key=lambda r: r["amount"] or 0)
        example = (f"第 {top['row']} 行「{top['name']}」：人工 {top['labor']:g} + 材料 {top['material']:g} + "
                   f"机械 {top['machine']:g} = {top['base']:g} 元/{top['unit'] or '单位'}；"
                   f"×(1+{fp(top['mgmt'])}) = {top['s1']:.2f}；×(1+{fp(top['profit'])}) = {top['s2']:.2f}；"
                   f"+ 风险费 {top['risk']:g} = 综合单价 {top['unit_price']:.2f}；"
                   f"× 工程量 {fq(top['qty'])} = 合价 {fm(top['amount'])} 元。")
    notes = [
        "风险费按「元 / 计量单位」填，是每个单位加多少；如果风险费是整笔金额，先除以工程量再填。",
        "管理费率、利润率填百分比数字（10）或小数（0.1）都认；填 150 会被当成 150%，表里会标出来。",
        "工程量、单价写成「120m³」「¥1,234.50」也能认，但单位列还是要单独填，不然核对时对不上。",
        "措施项目只算了费率型的（安全文明施工、夜间施工、二次搬运等按费率估）；脚手架、模板这类按量计的措施，"
        "在清单里单列成清单项更准。",
        "规费、税金的计算基数和费率各地不一样，本表用的是「规费以分部分项+措施为基数、税金以税前造价为基数」的常用口径。",
    ]
    return {"file": f.name, "sheet": sheet, "n": len(rows), "rows": rows, "plan": plan,
            "issues": issues, "basis": basis, "example": example, "notes": notes}


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "清单项目.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "清单"
    ws["A1"] = "示例办公楼装饰装修工程 工程量清单（数字是编的，只用来试 check / calc）"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A2"] = ("人材机单价是「元 / 计量单位」的不含税单价；管理费率、利润率填百分比；"
                "风险费填每单位加多少元。第 2、13、19 行的单元格故意写成了文本，用来试解析。")
    ws["A2"].font = Font(size=9, color="666666")

    head = ["序号", "项目编码", "项目名称", "项目特征", "单位", "工程量",
            "人工单价", "材料单价", "机械单价", "管理费率", "利润率", "风险费"]
    fill = PatternFill("solid", fgColor="DCE6F1")
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for i, row in enumerate(SAMPLE_ROWS, 5):
        ws.cell(i, 1, i - 4)
        for j, v in enumerate(row, 2):
            c = ws.cell(i, j, v)
            if j == 6:
                c.number_format = "#,##0.###"
            elif j in (7, 8, 9, 12) and isinstance(v, (int, float)):
                c.number_format = "#,##0.00"
            elif j in (10, 11) and isinstance(v, (int, float)):
                c.number_format = "0.00%"
            if j in (4,):
                c.alignment = Alignment(wrap_text=True, vertical="top")
    for j, w in enumerate([6, 15, 22, 40, 7, 11, 10, 10, 10, 10, 9, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A5"
    wb.save(str(out))

    print(f"已存：{out}")
    print(f"{len(SAMPLE_ROWS)} 个清单项（办公楼装饰装修，土建 + 装饰 + 安装），"
          "人材机单价不含税，管理费率 7%–10%、利润率 4%–6%。")
    print("有 3 个单元格故意写成了文本，用来试解析：第 2 行工程量「320m3」、"
          "第 13 行材料单价「¥95.00」、第 19 行管理费率「7%」。")
    print("\n接着跑：")
    print(f"  check {out.name}")
    print(f"  calc {out.name} --area 3200")
    return 0


SAMPLE_ROWS = [
    ("010101001001", "平整场地", "三类土，就地平整，含场内倒运 30m", "m2", 480, 1.20, 0.30, 0.50, 0.08, 0.05, 0.05),
    ("010101003001", "挖基坑土方", "三类土，挖深 2m 内，人工配合机械，含放坡", "m3", "320m3", 8.50, 1.00, 12.00, 0.09, 0.05, 0.20),
    ("010103001001", "回填方", "素土回填，分层夯实，压实系数 0.94", "m3", 260, 6.00, 2.50, 6.50, 0.08, 0.05, 0.15),
    ("010401001001", "砖基础", "MU10 页岩砖，M7.5 水泥砂浆砌筑，含防潮层", "m3", 45, 55.00, 210.00, 8.00, 0.10, 0.06, 3.00),
    ("010402001001", "砌块墙", "蒸压加气混凝土砌块 200 厚，M5 专用砂浆", "m3", 380, 48.00, 205.00, 6.00, 0.10, 0.06, 2.50),
    ("010502001001", "矩形柱", "C30 商品混凝土，泵送，柱高 3.6m 内", "m3", 62, 62.00, 430.00, 28.00, 0.09, 0.05, 3.50),
    ("010505001001", "有梁板", "C30 商品混凝土，泵送，板厚 120mm", "m3", 190, 58.00, 415.00, 26.00, 0.09, 0.05, 3.00),
    ("010515001001", "现浇构件钢筋", "HRB400，Φ10 以上为主，含制作安装", "t", 28, 420.00, 3650.00, 65.00, 0.09, 0.05, 60.00),
    ("010801001001", "木质门", "成品实木复合门，含门套、五金、油漆", "樘", 24, 65.00, 780.00, 8.00, 0.08, 0.05, 5.00),
    ("010802001001", "金属防盗门", "甲级防火防盗门，含闭门器", "樘", 8, 80.00, 1250.00, 12.00, 0.08, 0.05, 8.00),
    ("010807001001", "铝合金窗", "断桥铝 65 系列，6+12A+6 中空玻璃", "m2", 210, 55.00, 520.00, 10.00, 0.08, 0.05, 4.00),
    ("011101001001", "水泥砂浆楼地面", "20 厚 1:2 水泥砂浆，压光，含踢脚线基层", "m2", 1200, 18.00, 22.00, 1.50, 0.08, 0.05, 0.60),
    ("011102003001", "块料楼地面", "800×800 玻化砖，干铺，含勾缝", "m2", 860, 28.00, "¥95.00", 2.00, 0.08, 0.05, 1.20),
    ("011201001001", "墙面一般抹灰", "15+5 厚混合砂浆，分遍成活，含护角", "m2", 2400, 16.00, 9.00, 0.80, 0.08, 0.05, 0.40),
    ("011204003001", "块料墙面", "300×600 墙砖，卫生间、茶水间", "m2", 680, 32.00, 78.00, 1.50, 0.08, 0.05, 1.00),
    ("011302001001", "吊顶天棚", "轻钢龙骨，600×600 矿棉板，含检修口", "m2", 950, 26.00, 52.00, 1.20, 0.08, 0.05, 0.90),
    ("011407001001", "天棚喷刷涂料", "满刮腻子两遍，乳胶漆两遍", "m2", 950, 12.00, 6.00, 0.00, 0.08, 0.05, 0.30),
    ("011503001001", "金属扶手栏杆", "304 不锈钢，高 1.1m，含预埋件", "m", 120, 45.00, 180.00, 6.00, 0.08, 0.05, 3.00),
    ("011701001001", "综合脚手架", "钢管扣件式，檐高 24m 内", "m2", 3200, 6.00, 4.50, 1.20, "7%", 0.04, 0.25),
    ("030411001001", "配管", "JDG20 镀锌钢管，暗敷，含接线盒", "m", 1800, 6.50, 8.20, 0.60, 0.08, 0.05, 0.20),
    ("030412001001", "配线", "BV-2.5mm2 铜芯，管内穿线", "m", 4600, 1.20, 2.60, 0.10, 0.08, 0.05, 0.05),
    ("030404017001", "配电箱", "AL1 照明配电箱，含断路器、端子排", "台", 6, 120.00, 1850.00, 25.00, 0.09, 0.05, 20.00),
    ("030507001001", "监控摄像设备", "网络高清球机 200 万像素，含支架、调试", "台", 32, 85.00, 620.00, 15.00, 0.08, 0.05, 10.00),
    ("011105003001", "块料踢脚线", "100 高，同地面砖，水泥砂浆粘贴", "m", 980, 6.00, 18.00, 0.30, 0.08, 0.05, 0.30),
]


def cmd_check(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm")
    sheet, rows_raw, hrow, cols = load_picked(f, a.sheet)
    items, totals, skipped = parse_items(rows_raw, hrow, cols)
    if not items:
        raise hk.UserError("这张表里没读到项目行：表头下面一行一个清单项，要有项目名称和工程量；"
                           "空表先跑 sample 看格式")
    calc = [compute_one(it) for it in items]
    issues, item_sum = validate(items, calc, totals, cols)

    print(f"读到：{f.name}（工作表：{sheet}，表头第 {hrow + 1} 行，项目 {len(items)} 条）")
    print("认出：" + "　".join(f"{ROLE_NAME[r]}={rows_raw[hrow][cols[r]]}" for r in ROLE_NAME if r in cols))
    if skipped:
        print(f"跳过 {len(skipped)} 行：只有数字没有项目名称（第 {skipped[0]} 行起），没进检查。")
    print()

    if not issues:
        print("✔ 没查出问题：编码不重复、单位齐、工程量都大于 0、人材机单价填了、"
              "费率在 0–100% 之间、合计和明细对得上。")
        print("\n下一步：calc 这个文件，出计价表和计价说明。")
        return 0

    bad = [i for i in issues if i["level"] == "✘"]
    print(f"== 查出 {len(issues)} 处问题（✘ {len(bad)} 处要先改，⚠ {len(issues) - len(bad)} 处留意）==")
    for it in issues:
        where = "全表" if it["row"] is None else f"第 {it['row']} 行"
        print(f"{it['level']} {where} {it['name']}：{it['what']}")
        print(f"　　改：{it['fix']}")
    print()
    if bad:
        print(f"✘ 有 {len(bad)} 处必须先改，改完再跑 calc；确认无碍要硬算，calc 加 --force。")
    else:
        print("只有提醒项，可以直接跑 calc；提醒项会写进计价说明的「检查时发现的问题」。")
    return 1 if bad else 0


def cmd_calc(a):
    for name, v in (("措施费率", a.measure_rate), ("规费率", a.fee_rate), ("税率", a.tax_rate)):
        if v is None or v < 0 or v > 1:
            raise hk.UserError(f"{name} {fp(v)} 不在 0–100% 之间")
    if a.area is not None and a.area <= 0:
        raise hk.UserError("建筑面积要大于 0（单位 m2）；不传就不算单方造价")

    f = hk.need_file(a.file, ".xlsx", ".xlsm")
    sheet, rows_raw, hrow, cols = load_picked(f, a.sheet)
    items, totals, skipped = parse_items(rows_raw, hrow, cols)
    if not items:
        raise hk.UserError("这张表里没读到项目行：表头下面一行一个清单项，要有项目名称和工程量；"
                           "空表先跑 sample 看格式")
    calc = [compute_one(it) for it in items]
    for it, c in zip(items, calc):
        c.update({"code": it["code"], "name": it["name"], "feature": it["feature"],
                  "unit": it["unit"], "row": it["row"]})
    issues, item_sum = validate(items, calc, totals, cols)
    blocking = [i for i in issues if i["level"] == "✘"]
    if blocking and not a.force:
        head = "；".join(f"第 {i['row']} 行 {i['name']}：{i['what']}" if i["row"]
                        else f"{i['name']}：{i['what']}" for i in blocking[:3])
        raise hk.UserError(f"有 {len(blocking)} 处必须先改的问题，没开始计价（跑 check 看怎么改）：{head}"
                           + (f"；另外还有 {len(blocking) - 3} 处" if len(blocking) > 3 else "")
                           + "。确认无碍要硬算，加 --force。")

    plan = build_plan(items, calc, a)

    print(f"读到：{f.name}（工作表：{sheet}，表头第 {hrow + 1} 行，项目 {len(items)} 条）")
    print("认出：" + "　".join(f"{ROLE_NAME[r]}={rows_raw[hrow][cols[r]]}" for r in ROLE_NAME if r in cols))
    if skipped:
        print(f"跳过 {len(skipped)} 行：只有数字没有项目名称，没进计价。")
    print(f"计价参数：措施费 {fp(a.measure_rate)}"
          + ("（按行内措施费率）" if plan["per_row_measure"] else "")
          + f"　规费 {fp(a.fee_rate)}　税金 {fp(a.tax_rate)}")
    if issues:
        print(f"提醒：有 {len(issues)} 处问题没解决（{'、'.join(sorted({i['level'] for i in issues}))}），"
              "可能影响金额，详见计价说明第七部分。")
    print()
    print("== 计价 ==")
    print(f"分部分项工程费　{fm(plan['item_total']):>16} 元　（{len(items)} 项合价相加）")
    print(f"措施项目费　　　{fm(plan['measure_total']):>16} 元　"
          + ("按行内措施费率" if plan["per_row_measure"] else f"分部分项 × {fp(a.measure_rate)}"))
    print(f"规费　　　　　　{fm(plan['fee']):>16} 元　（分部分项 + 措施）× {fp(a.fee_rate)}")
    print(f"税前造价　　　　{fm(plan['pre_tax']):>16} 元")
    print(f"税金　　　　　　{fm(plan['tax']):>16} 元　税前造价 × {fp(a.tax_rate)}")
    print(f"含税工程造价　　{fm(plan['total']):>16} 元")
    if plan["unit_cost"] is not None:
        print(f"单方造价　　　　{fm(plan['unit_cost']):>16} 元/m2　（建筑面积 {fm(plan['area'])} m2）")

    if plan["material_top"]:
        print("\n== 主要材料 Top 5（按清单项目）==")
        rows = []
        for i, m in enumerate(plan["material_top"], 1):
            rows.append([i, m["name"], fm(m["cost"]),
                         fp(m["cost"] / plan["material_total"] if plan["material_total"] else 0),
                         fp(m["cost"] / plan["item_total"] if plan["item_total"] else 0)])
        print_table(["#", "清单项目", "材料费", "占材料费", "占分部分项"], rows)

    ctx = build_context(f, sheet, items, calc, issues, plan)
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx_out = hk.new_path(outdir / "清单计价.xlsx")
    docx_out = hk.new_path(outdir / "计价说明.docx")
    report_xlsx(xlsx_out, ctx)
    report_docx(docx_out, ctx)

    print("\n已出：")
    print(f"  {xlsx_out}")
    print(f"  {docx_out}")
    print("\n下一步：先在《清单计价.xlsx》「分部分项」页按最后一列的计算式抽两三行手算核对；"
          "要投标报价，把管理费率、利润率按企业实际调；要上会汇报，把《计价说明.docx》交给 hopkit-report-ppt。")
    print("\n" + DISCLAIM)
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读清单表、能写计价表")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写计价说明")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传清单，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="bq.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("sample", help="造一份 24 项的示例工程量清单 清单项目.xlsx")
    c.add_argument("--out", help="输出文件（默认当前目录的 清单项目.xlsx）")
    c = s.add_parser("check", help="检查清单表：工程量、单价、编码、单位、费率、合计")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里哪张表是清单（不指定就自动挑）")
    c = s.add_parser("calc", help="计价：综合单价、合价、措施费、规费、税金，出计价表和计价说明")
    c.add_argument("file")
    c.add_argument("--sheet", help="Excel 里哪张表是清单（不指定就自动挑）")
    c.add_argument("--measure-rate", type=rate_arg, default=DEFAULT_MEASURE, help="措施费率，默认 8%%")
    c.add_argument("--fee-rate", type=rate_arg, default=DEFAULT_FEE, help="规费率，默认 2.5%%")
    c.add_argument("--tax-rate", type=rate_arg, default=DEFAULT_TAX, help="税率，默认 9%%")
    c.add_argument("--area", type=float, help="建筑面积（m2），给了才算单方造价")
    c.add_argument("--out-dir", help="输出目录（默认当前目录）")
    c.add_argument("--force", action="store_true", help="有必须先改的问题也继续算（不建议）")
    return hk.run(p, {"sample": cmd_sample, "check": cmd_check, "calc": cmd_calc}, argv)


if __name__ == "__main__":
    sys.exit(main())
