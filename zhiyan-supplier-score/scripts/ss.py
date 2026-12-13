"""供应商评估·比价打分：读 Excel 里的供应商报价（供应商、物料、报价、交期天数、质量合格率、
服务响应、账期天数、起订量、备注），把五项归一到 0–100 分（价格按同物料最低价、交期按同物料
最短交期、质量按合格率、服务按同物料最高分、账期按同物料最长），按可调权重算综合分，逐物料
排名并标淘汰线（综合分低于 60 或报价高于最低价 30%），出《供应商评分表.xlsx》和《评估报告.docx》。
全部在本机算，不联网、不调模型、不上传数据。"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from pathlib import Path

import hk_route as hk

# 开发时 hk_route 从 _common 导入，ROOT 会指到上一级；routes.json 在本技能目录里，纠正一下
if not (hk.ROOT / "references" / "routes.json").exists():
    hk.ROOT = Path(__file__).resolve().parent.parent

DISCLAIM = ("评分是按表里报价算出来的相对结果，不代替样品检测、产能验厂和资质审核；"
            "谈判目标价是算出来的参考值，落地前按采购制度和合同条款确认。")

DIMS = ("price", "lead", "quality", "service", "payment")
DIM_INDEX = {d: i for i, d in enumerate(DIMS)}
DIM_NAME = {"price": "价格", "lead": "交期", "quality": "质量", "service": "服务", "payment": "账期"}
DIM_SHORT = {"price": "价分", "lead": "交分", "quality": "质分", "service": "服分", "payment": "账分"}
DEFAULT_W = (40.0, 20.0, 20.0, 10.0, 10.0)

ROLE_NAME = {"supplier": "供应商", "material": "物料", "price": "报价", "lead": "交期",
             "quality": "质量合格率", "service": "服务", "payment": "账期", "moq": "起订量", "note": "备注"}
ROLE_ORDER = ["supplier", "material", "price", "lead", "quality", "service", "payment", "moq", "note"]

ALIASES = {
    "supplier": ["供应商名称", "供应商全称", "供应商", "厂商", "供货商", "供方", "supplier", "vendor"],
    "material": ["物料名称", "物料描述", "产品名称", "物料", "品类", "产品", "品名", "material", "product"],
    "price": ["含税单价", "报价单价", "采购单价", "未税单价", "单价", "报价", "价格", "采购价", "price", "quote"],
    "lead": ["交期天数", "交货天数", "供货周期", "交货周期", "交期", "货期", "交货期", "leadtime", "lead time"],
    "quality": ["质量合格率", "一次合格率", "合格率", "良率", "质量", "品质", "quality", "yield"],
    "service": ["服务响应", "响应速度", "售后服务", "响应时效", "服务", "响应", "售后", "service"],
    "payment": ["账期天数", "付款账期", "月结天数", "账期", "付款周期", "payment", "terms"],
    "moq": ["最小起订量", "最小订购量", "起订数量", "起订量", "起订", "最小批量", "moq"],
    "note": ["备注说明", "备注", "说明", "注释", "note", "remark"],
}
EXCLUDE = {
    "supplier": ("联系人", "电话", "地址", "税号"),
    "material": ("编号", "编码", "代码", "单号", "数量", "库存"),
    "price": ("单号", "日期", "时间", "总价", "合计", "金额", "条款", "币种", "有效期", "折扣", "税率"),
    "lead": ("准时", "延迟", "评分"),
    "quality": ("问题", "投诉"),
    "service": ("费", "电话"),
    "payment": ("方式", "条件"),
}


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


def fp(x):
    """报价：最多 4 位小数，去掉尾零"""
    if x is None:
        return "—"
    s = f"{x:,.4f}".rstrip("0").rstrip(".")
    return s or "0"


def fg(x):
    """天数、服务分这类：整数就不带小数"""
    if x is None:
        return "—"
    return f"{x:g}"


def f1(x):
    return "—" if x is None else f"{x:.1f}"


def pct(x):
    return "—" if x is None else f"{x * 100:.1f}%"


def gapt(x):
    if x is None:
        return "—"
    return "最低价" if x <= 0.0005 else f"+{x * 100:.1f}%"


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "")


ALIASES = {k: [norm(a) for a in v] for k, v in ALIASES.items()}


def sval(v):
    if v is None:
        return ""
    return str(v).strip()


def num(v):
    """把「¥0.42」「12.8 元」「98.5%」「1.2万」这类写法转成数字；认不出返回 None"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    raw = str(v).strip()
    if not raw:
        return None
    s = raw.replace("，", "").replace(",", "").replace("￥", "").replace("¥", "").replace("$", "")
    s = s.replace("　", "").replace(" ", "")
    if s in ("-", "—", "–", "/", "无", "N/A", "n/a", "NA", "--", "待定", "面议"):
        return None
    s = s.split("/")[0]
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    is_neg = neg or s.startswith("负")
    s = s.lstrip("负")
    s = s.replace("约", "")
    s = s.rstrip("元天日分%％")
    mult = 1.0
    if s.endswith("万"):
        mult, s = 1e4, s[:-1]
    if not re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s):
        return None
    x = float(s) * mult
    return -x if is_neg else x


# ---------- 读表 ----------

def detect_columns(headers):
    """按表头认列：先精确匹配，再按最长别名匹配"""
    hs = [norm(h) for h in headers]
    found, used = {}, set()
    for role in ROLE_ORDER:
        for i, h in enumerate(hs):
            if i in used or not h:
                continue
            if h in ALIASES[role]:
                found[role] = i
                used.add(i)
                break
    cand = []
    for ri, role in enumerate(ROLE_ORDER):
        if role in found:
            continue
        bad = EXCLUDE.get(role, ())
        for i, h in enumerate(hs):
            if i in used or not h or any(t in h for t in bad):
                continue
            hit = [a for a in ALIASES[role] if a and a in h]
            if hit:
                cand.append((-max(len(a) for a in hit), ri, i, role))
    for _, _, i, role in sorted(cand):
        if role in found or i in used:
            continue
        found[role] = i
        used.add(i)
    return found


def find_header(rows):
    best = (0, None, {})
    for i, r in enumerate(rows[:12]):
        cols = detect_columns(r)
        score = len(cols) + (2 if "price" in cols else 0) + (1 if "supplier" in cols else 0) \
            + (1 if "material" in cols else 0)
        if score > best[0]:
            best = (score, i, cols)
    return best[1], best[2]


def read_rows(f, sheet=None):
    """读成二维表；返回 (行, sheet 名)"""
    suffix = f.suffix.lower()
    if suffix == ".csv":
        if sheet:
            raise hk.UserError("CSV 没有工作表，去掉 --sheet；Excel 才需要指定表名")
        text = hk.read_text(f)
        head = text[:4000]
        delim = "\t" if head.count("\t") > head.count(",") else ","
        return [list(r) for r in csv.reader(io.StringIO(text), delimiter=delim)], "CSV"
    if suffix == ".xls":
        raise hk.UserError("老的 .xls 打不开：先用 Excel 或 WPS 打开，另存为 .xlsx 再跑")
    if suffix not in (".xlsx", ".xlsm"):
        raise hk.UserError("只认 .xlsx、.xlsm、.csv；老的 .xls 先用 Excel 另存为 .xlsx")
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
        best = None
        for name in names:
            ws = wb[name]
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
            if len(rows) > 20000:
                rows = rows[:20000]
            if not rows:
                continue
            _, cols = find_header(rows)
            score = len(cols) + (2 if "price" in cols else 0) + (1 if "supplier" in cols else 0) \
                + (1 if "material" in cols else 0)
            if best is None or score > best[0]:
                best = (score, name, rows)
        if best is None:
            raise hk.UserError("这个 Excel 是空的")
        return best[2], best[1]
    finally:
        wb.close()


def load_table(f, sheet=None):
    rows, sheet_name = read_rows(f, sheet)
    hrow, cols = find_header(rows)
    if hrow is None or not cols:
        raise hk.UserError("没找到表头：第一行写列名（供应商、物料、报价、交期天数、质量合格率、"
                           "服务响应、账期天数），第二行开始写数")
    recs = build_recs(rows, hrow, cols)
    return rows, sheet_name, hrow, cols, recs


def build_recs(rows, hrow, cols):
    recs = []
    for idx in range(hrow + 1, len(rows)):
        r = rows[idx] or []
        if all(c is None or str(c).strip() == "" for c in r):
            continue
        raw = {role: (r[i] if i < len(r) else None) for role, i in cols.items()}
        supplier = sval(raw.get("supplier"))
        material = sval(raw.get("material"))
        if not supplier and not material:
            continue
        if re.match(r"^(合\s*计|总\s*计|小\s*计|平\s*均)", f"{supplier}{material}"):
            continue
        rec = {"row": idx + 1, "raw": raw, "supplier": supplier, "material": material}
        for role in ("price", "lead", "quality", "service", "payment", "moq"):
            rec[role] = num(raw.get(role))
        rec["note"] = sval(raw.get("note"))
        recs.append(rec)
    return recs


def scale_quality(recs):
    """整张表合格率都 ≤1（0.98 这种），按小数理解，×100"""
    qs = [r["quality"] for r in recs if r["quality"] is not None]
    if qs and max(qs) <= 1.0 and any(v < 1.0 for v in qs):
        for r in recs:
            if r["quality"] is not None:
                r["quality"] *= 100
        return True
    return False


# ---------- 权重和打分 ----------

def parse_weights(s):
    if not s:
        return list(DEFAULT_W), False
    parts = [p for p in re.split(r"[,，/、\s]+", str(s).strip()) if p]
    if len(parts) != 5:
        raise hk.UserError("--weights 要给 5 个数，按「价格,交期,质量,服务,账期」的顺序，"
                           "例如 --weights 40,20,20,10,10（默认就是这个）")
    vals = []
    for p in parts:
        try:
            v = float(p)
        except ValueError:
            raise hk.UserError(f"--weights 里「{p}」不是数字；写 5 个数，例如 40,20,20,10,10")
        if v < 0:
            raise hk.UserError("--weights 不能有负数")
        vals.append(v)
    total = sum(vals)
    if total <= 0:
        raise hk.UserError("--weights 不能全是 0；至少给一个维度正权重")
    eff = [v * 100.0 / total for v in vals]
    return eff, abs(total - 100.0) > 1e-6


def reason_bad(rec, active):
    if not rec["supplier"]:
        return "供应商空"
    if not rec["material"]:
        return "物料空"
    if rec["price"] is None:
        return "报价空或不是数字"
    if rec["price"] <= 0:
        return "报价是 0 或负数"
    labels = {"lead": "交期", "quality": "合格率", "service": "服务", "payment": "账期"}
    for d in active:
        if d == "price":
            continue
        v = rec[d]
        if v is None:
            return f"{labels[d]}空或不是数字"
        if d == "lead" and v <= 0:
            return "交期是 0 或负数"
        if d == "quality" and not (0 <= v <= 100):
            return "合格率不在 0–100"
        if d in ("service", "payment") and v < 0:
            return f"{labels[d]}是负数"
    return None


def compute_group(g, weights, active):
    """组内归一、加权、排名、标淘汰线"""
    mn = min(r["price"] for r in g)
    for r in g:
        r["s_price"] = 100.0 * mn / r["price"]
    if "lead" in active:
        ml = min(r["lead"] for r in g)
        for r in g:
            r["s_lead"] = 100.0 * ml / r["lead"]
    for r in g:
        r["s_quality"] = min(max(r["quality"], 0.0), 100.0)
    if "service" in active:
        mx = max(r["service"] for r in g)
        for r in g:
            r["s_service"] = 100.0 if mx <= 0 else 100.0 * r["service"] / mx
    if "payment" in active:
        mx = max(r["payment"] for r in g)
        for r in g:
            r["s_payment"] = 100.0 if mx <= 0 else 100.0 * r["payment"] / mx
    tot = sum(weights[DIM_INDEX[d]] for d in active) or 1.0
    for r in g:
        r["comp"] = round(sum(weights[DIM_INDEX[d]] * r["s_" + d] for d in active) / tot, 1)
        r["gap"] = r["price"] / mn - 1.0
        reasons = []
        if r["comp"] < 60.0 - 1e-9:
            reasons.append(f"综合分 {r['comp']:.1f} 低于 60")
        if r["gap"] > 0.30 + 1e-9:
            reasons.append(f"报价比最低价高 {r['gap'] * 100:.0f}%")
        r["reasons"] = reasons
        r["elim"] = bool(reasons)
    ranked = sorted(g, key=lambda r: (-r["comp"], r["price"], r["supplier"]))
    for i, r in enumerate(ranked, 1):
        r["rank"] = i
    return ranked


def verdict(r):
    if r["elim"]:
        return "淘汰"
    return "首选" if r["rank"] == 1 else "保留"


def anchors_of(g, active):
    a = {"min_price": min(r["price"] for r in g)}
    a["min_lead"] = min(r["lead"] for r in g) if "lead" in active else None
    a["max_quality"] = max(r["quality"] for r in g) if "quality" in active else None
    a["max_service"] = max(r["service"] for r in g) if "service" in active else None
    a["max_payment"] = max(r["payment"] for r in g) if "payment" in active else None
    return a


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


def write_docx(out, ctx):
    d = Doc()
    d.p("供应商评分与比价报告", 20, "黑体", True, center=True, after=2)
    d.p(ctx["sub"], 9.5, color=(110, 110, 110), center=True, after=10)

    d.h("一、结论摘要")
    for t in ctx["summary"]:
        d.p(t, 11, after=3)
    if ctx["first_rows"]:
        d.p("首选一览", 11, "黑体", True, before=4)
        d.table(["物料", "首选供应商", "综合分", "报价", "比最低价", "淘汰家数"],
                ctx["first_rows"], [4.0, 3.4, 1.8, 2.2, 2.2, 2.2])

    d.h("二、评估方法")
    d.p("五个维度都换算成 0–100 分，分数越高越好，再按权重加权成综合分。"
        "价格、交期、服务、账期都在同一物料内部横向比；质量直接用合格率，不参与组内归一。", 11)
    d.table(["维度", "权重", "打分规则", "算法"], ctx["method_rows"], [2.0, 1.6, 5.8, 6.8])
    d.p("各物料的归一基准：", 11, "黑体", True, before=6)
    d.table(ctx["anchor_head"], ctx["anchor_rows"], [5.2, 1.6, 2.4, 2.2, 2.2, 2.4])
    d.hint("归一都是同物料内部比：换一批供应商，分数会变。同一物料只有一家时，各项都是 100 分，没有比较意义。")

    d.h("三、排名（按物料）")
    d.table(ctx["rank_head"], ctx["rank_rows"], [3.4, 1.0, 2.6, 1.5, 1.9, 1.6, 1.2, 1.4, 1.3])
    d.hint("按综合分从高到低排；综合分一样时报价低的在前。结论：首选=第一名且没淘汰，保留=过线但不是第一，"
           "淘汰=触发淘汰线。综合分和排名是「表里这些报价」算出来的，不是供应商的绝对水平。")

    d.h("四、淘汰名单")
    if ctx["elim_rows"]:
        d.table(ctx["elim_head"], ctx["elim_rows"], [3.6, 3.0, 2.0, 2.0, 2.0, 3.6])
        d.hint("淘汰线：综合分低于 60，或报价高于同物料最低价 30%。这是筛查线，不是终审——"
               "淘汰的供应商可以要求整改后复评。")
    else:
        d.p("没有供应商触发淘汰线。")

    d.h("五、谈判建议")
    if ctx["general_advice"]:
        for t in ctx["general_advice"]:
            d.p("· " + t, 11, after=2)
        d.p()
    for mat, lines in ctx["advice"]:
        d.p(mat, 11, "黑体", True, before=6, after=2)
        for line in lines:
            d.p("· " + line, 11, after=2)

    d.h("六、要补的数据")
    for t in ctx["gaps"]:
        d.p("· " + t, 11, after=2)

    d.h("七、口径和没算的")
    for t in ctx["notes"]:
        d.p("· " + t, 11, after=2)
    d.p()
    d.hint(DISCLAIM)
    d.save(out)


# ---------- Excel ----------

def safe_sheet(name, used):
    base = re.sub(r"[\[\]:*?/\\]", " ", name).strip() or "物料"
    base = base[:28]
    cand, i = base, 2
    while cand in used:
        cand = f"{base[:26]}_{i}"
        i += 1
    used.add(cand)
    return cand


def write_xlsx(out, groups, weights, active, cols, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    head_fill = PatternFill("solid", fgColor="DCE6F1")
    warn_font = Font(bold=True, color="C00000")
    good_font = Font(bold=True, color="1F7A1F")

    def head_row(ws, row, keys, widths):
        for j, (key, title, fmt) in enumerate(keys, 1):
            c = ws.cell(row, j, title)
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = Alignment(horizontal="center", wrap_text=True)
            ws.column_dimensions[get_column_letter(j)].width = widths.get(key, 11)

    # 汇总
    ws = wb.active
    ws.title = "汇总"
    ws["A1"] = ("供应商评分汇总（权重：价格 %g / 交期 %g / 质量 %g / 服务 %g / 账期 %g；"
                "分数按物料各自归一，越高越好）" % tuple(weights))
    ws["A1"].font = Font(bold=True, size=12)
    keys = [("material", "物料", None), ("rank", "排名", None), ("supplier", "供应商", None),
            ("comp", "综合分", "0.0"), ("price", "报价", "#,##0.00"), ("gap", "与最低价差", "0.0%"),
            ("lead", "交期（天）", "#,##0.0"), ("quality", "合格率（%）", "0.0"),
            ("service", "服务", "0.0"), ("payment", "账期（天）", "#,##0"),
            ("moq", "起订量", "#,##0"), ("verdict", "结论", None), ("reason", "淘汰原因", None)]
    widths = {"material": 22, "rank": 6, "supplier": 16, "comp": 9, "price": 10, "gap": 11,
              "lead": 9, "quality": 10, "service": 7, "payment": 9, "moq": 10, "verdict": 7, "reason": 30}
    head_row(ws, 3, keys, widths)
    r = 4
    for mat, ranked in groups.items():
        for x in ranked:
            vals = {"material": mat, "rank": x["rank"], "supplier": x["supplier"],
                    "comp": round(x["comp"], 1), "price": round(x["price"], 4),
                    "gap": x["gap"], "lead": x.get("lead"), "quality": x.get("quality"),
                    "service": x.get("service"), "payment": x.get("payment"), "moq": x.get("moq"),
                    "verdict": verdict(x), "reason": "；".join(x["reasons"])}
            for j, (key, _, fmt) in enumerate(keys, 1):
                c = ws.cell(r, j, vals.get(key))
                if fmt and key not in ("material", "supplier", "verdict", "reason"):
                    c.number_format = fmt
                if key == "verdict":
                    c.font = warn_font if vals[key] == "淘汰" else (good_font if vals[key] == "首选" else Font())
            r += 1
    ws.freeze_panes = "A4"
    r += 1
    ws.cell(r, 1, "淘汰线：综合分低于 60，或报价高于同物料最低价 30%。"
                  "淘汰只是筛查，最终还要看样品、产能、资质和履约记录。").font = Font(italic=True, color="666666")

    # 权重与口径
    ws2 = wb.create_sheet("权重")
    ws2["A1"] = "权重和打分口径（改 B4:B8 的权重，物料页的分数公式会重算；排名和结论要重跑 score）"
    ws2["A1"].font = Font(bold=True, size=12)
    ws2.cell(3, 1, "维度").font = Font(bold=True)
    ws2.cell(3, 2, "权重（%）").font = Font(bold=True)
    ws2.cell(3, 3, "打分规则").font = Font(bold=True)
    ws2.cell(3, 4, "归一方法").font = Font(bold=True)
    for c in ws2[3][:4]:
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    rules = {
        "price": ("同物料最低价 ÷ 本家报价 × 100", "组内归一，最低价那家 100 分"),
        "lead": ("同物料最短交期 ÷ 本家交期 × 100", "组内归一，最快那家 100 分"),
        "quality": ("合格率直接当分（0–100）", "绝对值，不做组内归一"),
        "service": ("本家服务 ÷ 同物料最高服务 × 100", "组内归一，1–5 分制也能直接用"),
        "payment": ("本家账期 ÷ 同物料最长账期 × 100", "组内归一；都为 0 时都给 100 分"),
    }
    for i, d in enumerate(DIMS):
        row = 4 + i
        ws2.cell(row, 1, DIM_NAME[d])
        ws2.cell(row, 2, round(weights[i], 2)).number_format = "0.##"
        ws2.cell(row, 3, rules[d][0])
        ws2.cell(row, 4, rules[d][1])
    for col, w in zip("ABCD", (12, 11, 40, 40)):
        ws2.column_dimensions[col].width = w

    row = 11
    ws2.cell(row, 1, "各物料的归一基准").font = Font(bold=True)
    row += 1
    for j, h in enumerate(["物料", "家数", "最低价", "最短交期", "最高服务", "最长账期"], 1):
        c = ws2.cell(row, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    row += 1
    for mat, ranked in groups.items():
        a = ranked[0].get("_anchors", {})
        ws2.cell(row, 1, mat)
        ws2.cell(row, 2, len(ranked))
        ws2.cell(row, 3, round(a["min_price"], 4) if a else None).number_format = "#,##0.00"
        ws2.cell(row, 4, a.get("min_lead"))
        ws2.cell(row, 5, a.get("max_service"))
        ws2.cell(row, 6, a.get("max_payment"))
        row += 1
    row += 1
    for t in ("综合分 = Σ(权重 × 维度分) ÷ Σ权重；分数越高越好。",
              "同物料只有一家报价时，价格/交期/服务/账期都是 100 分，综合分没有比较意义。",
              "报价口径要统一：含税/不含税、含运费/不含运费、币种、单位；表里不区分时默认同口径。",
              "改权重单元格只会改分数列；排名、首选和淘汰结论要重跑 score 命令。"):
        ws2.cell(row, 1, "· " + t)
        row += 1

    # 每个物料一页
    used = set(wb.sheetnames)
    for mat, ranked in groups.items():
        name = safe_sheet(mat, used)
        ws3 = wb.create_sheet(name)
        a = ranked[0]["_anchors"]
        last = 3 + len(ranked)
        title = (f"物料：{mat}　｜　{len(ranked)} 家　｜　最低价 {fp(a['min_price'])}"
                 + (f"　｜　最短交期 {fg(a['min_lead'])} 天" if a.get("min_lead") is not None else "")
                 + (f"　｜　最高服务 {fg(a['max_service'])}" if a.get("max_service") is not None else "")
                 + (f"　｜　最长账期 {fg(a['max_payment'])} 天" if a.get("max_payment") is not None else ""))
        ws3["A1"] = title
        ws3["A1"].font = Font(bold=True, size=11)
        ws3["A2"] = ("权重：价格 %g / 交期 %g / 质量 %g / 服务 %g / 账期 %g；"
                     "淘汰线：综合分 < 60 或报价比最低价高 30%%" % tuple(weights))
        ws3["A2"].font = Font(size=9, color="666666")

        keys = [("rank", "排名", None), ("supplier", "供应商", None)]
        raw = [("price", "报价（元）", "#,##0.00"), ("lead", "交期（天）", "#,##0.0"),
               ("quality", "合格率（%）", "0.0"), ("service", "服务", "0.0"),
               ("payment", "账期（天）", "#,##0")]
        for key, title2, fmt in raw:
            if key in cols:
                keys.append((key, title2, fmt))
        if "moq" in cols:
            keys.append(("moq", "起订量", "#,##0"))
        score_dims = ["price"] + [d for d in active if d != "price"]
        for d in score_dims:
            keys.append((f"s_{d}", f"{DIM_NAME[d]}分", "0.0"))
        keys += [("comp", "综合分", "0.0"), ("gap", "与最低价差", "0.0%"), ("verdict", "结论", None)]
        if any(x["elim"] for x in ranked):
            keys.append(("reason", "淘汰原因", None))
        if "note" in cols:
            keys.append(("note", "备注", None))
        head_row(ws3, 3, keys, {"rank": 6, "supplier": 18, "price": 12, "lead": 10, "quality": 11,
                                "service": 8, "payment": 10, "moq": 11, "comp": 9, "gap": 11,
                                "verdict": 7, "reason": 32, "note": 36})
        letters = {key: get_column_letter(j) for j, (key, _, _) in enumerate(keys, 1)}
        rng = {}
        for d in DIMS:
            if d in cols:
                rng[d] = f"${letters[d]}$4:${letters[d]}${last}"

        for i, x in enumerate(ranked):
            row = 4 + i
            for j, (key, _, fmt) in enumerate(keys, 1):
                val = None
                if key == "rank":
                    val = x["rank"]
                elif key == "supplier":
                    val = x["supplier"]
                elif key in ("price", "lead", "quality", "service", "payment", "moq"):
                    val = x.get(key)
                elif key == "s_price":
                    val = f"=ROUND(MIN({rng['price']})/{letters['price']}{row}*100,1)"
                elif key == "s_lead":
                    val = f"=ROUND(MIN({rng['lead']})/{letters['lead']}{row}*100,1)"
                elif key == "s_quality":
                    val = f"=ROUND({letters['quality']}{row},1)"
                elif key == "s_service":
                    val = f"=ROUND({letters['service']}{row}/MAX({rng['service']})*100,1)"
                elif key == "s_payment":
                    val = f"=ROUND({letters['payment']}{row}/MAX({rng['payment']})*100,1)"
                elif key == "comp":
                    parts = []
                    for d in score_dims:
                        if weights[DIM_INDEX[d]] <= 0:
                            continue
                        parts.append(f"权重!$B${4 + DIM_INDEX[d]}*{letters['s_' + d]}{row}")
                    val = ("=ROUND((" + "+".join(parts) + ")/SUM(权重!$B$4:$B$8),1)"
                           if parts else 0)
                elif key == "gap":
                    val = f'=IF({letters["price"]}{row}=0,"",{letters["price"]}{row}/MIN({rng["price"]})-1)'
                elif key == "verdict":
                    val = verdict(x)
                elif key == "reason":
                    val = "；".join(x["reasons"])
                elif key == "note":
                    val = x.get("note") or ""
                c = ws3.cell(row, j, val)
                if fmt:
                    c.number_format = fmt
                if key == "verdict":
                    c.font = warn_font if val == "淘汰" else (good_font if val == "首选" else Font())
        ws3.freeze_panes = "A4"

        row = last + 2
        for t in ("分数怎么来的：价格=同物料最低价÷本家报价×100；交期=同物料最短交期÷本家交期×100；"
                  "质量=合格率直接当分；服务=本家服务÷同物料最高×100；账期=本家账期÷同物料最长×100。",
                  "综合分 = Σ(权重×分数)÷Σ权重。改「权重」页的权重，本页分数和综合分会重算；排名和结论要重跑 score。",
                  "同物料只有一家时各项都是 100 分，分数没有比较意义。"):
            ws3.cell(row, 1, t).font = Font(size=9, italic=True, color="666666")
            row += 1
    wb.save(str(out))


# ---------- 报告内容 ----------

def build_advice(mat, ranked, active):
    lines = []
    if len(ranked) == 1:
        x = ranked[0]
        if x["elim"]:
            return [f"只有 1 家报价（{x['supplier']}），综合分 {x['comp']:.1f}，已经触发淘汰线"
                    f"（{'；'.join(x['reasons'])}）；先补 2 家以上同规格报价，再决定留不留。"]
        return [f"只有 1 家报价（{x['supplier']}），没有比价空间；先补 2 家以上同规格报价，再谈价和账期。"]
    a = ranked[0]["_anchors"]
    best = ranked[0]
    cheapest = min(ranked, key=lambda r: r["price"])
    empty = [x for x in ranked if x["elim"]]
    used = {best["supplier"]}

    if best["gap"] > 0.005:
        target = a["min_price"] * 1.05
        lines.append(f"首选{best['supplier']}（{best['comp']:.1f} 分）报价 {fp(best['price'])}，"
                     f"比最低价 {fp(a['min_price'])} 高 {best['gap'] * 100:.1f}%；"
                     f"拿{cheapest['supplier']}的报价去压，目标 {fp(target)} 以内（最低价上浮 5%）。")
    else:
        lines.append(f"首选{best['supplier']}（{best['comp']:.1f} 分）已经是同物料最低价，"
                     "不要再压价；把重点放在交期、账期和质量条款上。")

    if "lead" in active:
        if best["lead"] > a["min_lead"] + 1e-9:
            lines.append(f"首选交期 {fg(best['lead'])} 天，比最快的 {fg(a['min_lead'])} 天慢 "
                         f"{fg(best['lead'] - a['min_lead'])} 天；谈缩短到 {fg(a['min_lead'])} 天，"
                         "或要求常用规格备货。")
        else:
            lines.append(f"首选交期 {fg(best['lead'])} 天，是同物料最快；把「{fg(a['min_lead'])} 天到货」"
                         "写进合同，并约定延期赔付。")

    if "payment" in active:
        if best["payment"] < a["max_payment"] - 1e-9:
            mid = (best["payment"] + a["max_payment"]) / 2
            lines.append(f"首选账期 {fg(best['payment'])} 天，比最长的 {fg(a['max_payment'])} 天少 "
                         f"{fg(a['max_payment'] - best['payment'])} 天；争取延到 {fg(mid)} 天左右。")
        else:
            lines.append(f"首选账期 {fg(best['payment'])} 天，是同物料最长；保持即可，"
                         "别为了再长几天把价格让回去。")

    if "quality" in active and best["quality"] < a["max_quality"] - 1e-9:
        lines.append(f"首选合格率 {fg(best['quality'])}%，比最高的 {fg(a['max_quality'])}% 低 "
                     f"{fg(a['max_quality'] - best['quality'])} 个点；加质量条款：批次不合格退换、超标扣款。")

    if len(ranked) > 1:
        second = ranked[1]
        if not second["elim"]:
            role = "价格最低，可当价格锚" if second["price"] <= a["min_price"] + 1e-9 else "综合分第二，可当备份"
            lines.append(f"第二供应商{second['supplier']}（{second['comp']:.1f} 分，{role}）："
                         "按同一质量标准小批量试单，避免独家。")
            used.add(second["supplier"])
        if cheapest["supplier"] not in used and not cheapest["elim"]:
            lines.append(f"{cheapest['supplier']}价格最低（{fp(cheapest['price'])}），"
                         f"但综合分 {cheapest['comp']:.1f}；可作为价格锚，重点谈交期和质量。")
            used.add(cheapest["supplier"])

    cap = a["min_price"] * 1.3
    for x in empty:
        lines.append(f"淘汰{x['supplier']}：{'；'.join(x['reasons'])}。"
                     f"要求报价降到 {fp(cap)} 以内、综合分到 60 以上再复评，否则移出合格供方。")
    return lines


def build_context(groups, weights, active, meta, bad, dups):
    nmat = len(groups)
    all_rows = [x for g in groups.values() for x in g]
    nsup = len({x["supplier"] for x in all_rows})
    nrow = len(all_rows)

    summary = [f"这次评估覆盖 {nmat} 个物料、{nsup} 家供应商、{nrow} 条有效报价；"
               f"权重是价格 {weights[0]:g}、交期 {weights[1]:g}、质量 {weights[2]:g}、"
               f"服务 {weights[3]:g}、账期 {weights[4]:g}。"]
    first_rows = []
    for mat, ranked in groups.items():
        best = ranked[0]
        n_elim = sum(1 for x in ranked if x["elim"])
        first_rows.append([mat, best["supplier"], f"{best['comp']:.1f}", fp(best["price"]),
                           "最低价" if best["gap"] <= 0.0005 else f"+{best['gap'] * 100:.1f}%",
                           f"{n_elim} / {len(ranked)}"])
        gap_txt = "就是同物料最低价" if best["gap"] <= 0.0005 else f"比最低价高 {best['gap'] * 100:.1f}%"
        summary.append(f"【{mat}】首选{best['supplier']}，综合分 {best['comp']:.1f}，"
                       f"报价 {fp(best['price'])}（{gap_txt}）；{len(ranked)} 家里淘汰 {n_elim} 家。")

    best_count = {}
    for ranked in groups.values():
        s = ranked[0]["supplier"]
        best_count[s] = best_count.get(s, 0) + 1
    multi = [(s, n) for s, n in best_count.items() if n >= 2]
    if multi:
        summary.append("首选集中：" + "、".join(f"{s}（{n} 个物料）" for s, n in multi)
                       + "。集中采购能换整体折扣，但要保留第二供应商，避免单一依赖。")
    total_elim = sum(1 for x in all_rows if x["elim"])
    elim_sups = len({x["supplier"] for x in all_rows if x["elim"]})
    if total_elim:
        summary.append(f"共有 {total_elim} 条报价触发淘汰线（来自 {elim_sups} 家供应商），名单和原因见第四部分；"
                       "淘汰前先确认报价口径（含税、运费、规格）是不是一致。")
    else:
        summary.append("没有供应商触发淘汰线。分数靠后的仍建议作为备选保留，不要只留一家。")

    method_rows = []
    rules = {
        "price": ("同物料最低价 ÷ 本家报价 × 100", "组内归一，最低价那家 100 分"),
        "lead": ("同物料最短交期 ÷ 本家交期 × 100", "组内归一，最快那家 100 分"),
        "quality": ("合格率直接当分（0–100）", "绝对值，不做组内归一"),
        "service": ("本家服务 ÷ 同物料最高服务 × 100", "组内归一，1–5 分制也能直接用"),
        "payment": ("本家账期 ÷ 同物料最长账期 × 100", "组内归一；都为 0 时都给 100 分"),
    }
    for i, d in enumerate(DIMS):
        method_rows.append([DIM_NAME[d], f"{weights[i]:g}", rules[d][0], rules[d][1]])

    anchor_rows = []
    for mat, ranked in groups.items():
        a = ranked[0]["_anchors"]
        anchor_rows.append([mat, str(len(ranked)), fp(a["min_price"]),
                            fg(a["min_lead"]) if a.get("min_lead") is not None else "—",
                            fg(a["max_service"]) if a.get("max_service") is not None else "—",
                            fg(a["max_payment"]) if a.get("max_payment") is not None else "—"])

    rank_rows = []
    for mat, ranked in groups.items():
        for x in ranked:
            rank_rows.append([mat, str(x["rank"]), x["supplier"], f"{x['comp']:.1f}",
                              fp(x["price"]), gapt(x["gap"]),
                              fg(x.get("lead")), fg(x.get("quality")) + "%", verdict(x)])

    elim_rows = []
    for mat, ranked in groups.items():
        for x in ranked:
            if x["elim"]:
                elim_rows.append([mat, x["supplier"], f"{x['comp']:.1f}", fp(x["price"]),
                                  gapt(x["gap"]), "；".join(x["reasons"])])

    advice = []
    for mat, ranked in groups.items():
        advice.append((mat, build_advice(mat, ranked, active)))

    general_advice = []
    if multi:
        general_advice.append("首选集中在" + "、".join(s for s, _ in multi)
                              + "：可以谈年度框架协议换整体折扣，但每个物料至少留一家备选，"
                                "防止断供和涨价。")
    general_advice.append("价格明显低于同行的报价先核实：是不是规格不同、少算了运费/税费，或者有账期和起订量附加条件。"
                          "低得离谱的报价不要直接当谈判锚。")
    if any(len(g) <= 2 for g in groups.values()):
        thin = [m for m, g in groups.items() if len(g) <= 2]
        general_advice.append("报价家数偏少的物料：" + "、".join(thin)
                              + "。只有 2 家时价格竞争不充分，谈价空间有限，先扩供应商池。")

    gaps = []
    if bad:
        items = "、".join(f"第 {x['row']} 行（{x['supplier'] or x['material'] or '无名称'}，{x['_bad']}）"
                          for x in bad[:6])
        more = " 等" if len(bad) > 6 else ""
        gaps.append(f"有 {len(bad)} 行没参加打分：{items}{more}。补全后重跑 score。")
    if dups:
        gaps.append("同一供应商同一物料有重复：" + "、".join(f"{x['supplier']} / {x['material']}" for x in dups[:6])
                    + "。打分只取了第一行，另一行跳过；确认哪次报价有效，删掉过期的。")
    zeros = [x for x in all_rows if x.get("moq") == 0]
    if zeros:
        gaps.append("起订量为 0：" + "、".join(f"{x['supplier']} / {x['material']}" for x in zeros[:6])
                    + "。确认是「不限起订量」还是漏填；改成 1 或写进备注，别留 0。")
    thin = [(m, len(g)) for m, g in groups.items() if len(g) < 3]
    if thin:
        gaps.append("报价少于 3 家的物料：" + "、".join(f"{m}（{n} 家）" for m, n in thin)
                    + "。补到 3 家以上，排名才有区分度。")
    if any(x.get("_quality_scaled") for x in all_rows):
        gaps.append("合格率看起来写成了小数（如 0.98），已按 ×100 当百分数算；建议表里直接写 98，避免下次误读。")

    if not gaps:
        gaps.append("表里的数据比较完整，暂时没有要补的；建议补上样品检测、产能、资质和历史履约这些表里没有的信息。")

    notes = [f"归一基准每次按表里这批报价重算：{meta['anchors_hint']}",
             "金额口径要统一：含税/不含税、含运费/不含运费、币种、计价单位；表里不区分时默认同口径，"
             "口径不一致的报价不能直接比。",
             "没考虑：样品检测和认证、产能与交期稳定性、财务风险、历史履约、模具费、包装和最小批量、"
             "质量体系审核。这些要另外补。",
             "淘汰线（综合分 < 60 或价格高于最低价 30%）是筛查线，不是终审；淘汰的供应商可以要求整改后复评。",
             "谈判建议里的目标价是按表里报价算的参考，不是承诺；落地前按采购制度和合同条款确认。",
             "数据只在本次运行里用：不联网、不上传、不调模型。"]
    return {"sub": f"{nmat} 个物料　｜　{nsup} 家供应商　｜　{nrow} 条有效报价　｜　数据来源：{meta['source']}",
            "summary": summary, "first_rows": first_rows,
            "method_rows": method_rows,
            "anchor_head": ["物料", "家数", "最低价", "最短交期", "最高服务", "最长账期"],
            "anchor_rows": anchor_rows,
            "rank_head": ["物料", "排名", "供应商", "综合分", "报价", "比最低价", "交期", "合格率", "结论"],
            "rank_rows": rank_rows,
            "elim_head": ["物料", "供应商", "综合分", "报价", "比最低价", "淘汰原因"],
            "elim_rows": elim_rows,
            "general_advice": general_advice, "advice": advice,
            "gaps": gaps, "notes": notes}


# ---------- 命令 ----------

def cmd_score(a):
    f = hk.need_file(a.file)
    rows, sheet, hrow, cols, recs = load_table(f, a.sheet)
    headers = rows[hrow]
    missing_core = [ROLE_NAME[r] for r in ("supplier", "material", "price") if r not in cols]
    if missing_core:
        names = "、".join(str(h) for h in headers if str(h or "").strip())[:160]
        raise hk.UserError(f"没认出{'、'.join(missing_core)}列。表头是：{names}。"
                           "把表头改成「供应商」「物料」「报价」（或单价/含税单价）再跑")
    weights, adjusted = parse_weights(a.weights)
    active = [d for d in DIMS if weights[DIM_INDEX[d]] > 0]
    missing_dims = [DIM_NAME[d] for d in active if d not in cols]
    if missing_dims:
        hint = "、".join(DIM_NAME[d] for d in active if d not in cols)
        raise hk.UserError(f"缺{'、'.join(missing_dims)}列，没法按这几项打分。"
                           f"要么补上这几列，要么把对应权重改成 0：--weights 价格,交期,质量,服务,账期，"
                           f"把「{hint}」的位置写 0")

    quality_scaled = scale_quality(recs)
    valid, bad = [], []
    for r in recs:
        why = reason_bad(r, active)
        if why:
            r["_bad"] = why
            bad.append(r)
        else:
            if quality_scaled:
                r["_quality_scaled"] = True
            valid.append(r)

    seen, deduped, dups = set(), [], []
    for r in valid:
        k = (r["supplier"], r["material"])
        if k in seen:
            r["_dup"] = True
            dups.append(r)
            continue
        seen.add(k)
        deduped.append(r)

    if not deduped:
        raise hk.UserError("没有一行能打分：报价、交期、质量、服务、账期至少要有完整的一行。先跑 check 看看缺什么")

    groups = {}
    for r in deduped:
        groups.setdefault(r["material"], []).append(r)
    for mat in groups:
        ranked = compute_group(groups[mat], weights, active)
        a_ = anchors_of(ranked, active)
        for x in ranked:
            x["_anchors"] = a_
        groups[mat] = ranked

    print(f"读到：{f.name}（sheet：{sheet}，表头第 {hrow + 1} 行，数据 {len(recs)} 行）")
    print("认出：" + "　".join(f"{ROLE_NAME[r]}={headers[cols[r]]}" for r in ROLE_ORDER if r in cols))
    if adjusted:
        print("权重合计不是 100，已按比例换算：" +
              "　".join(f"{DIM_NAME[d]} {weights[i]:g}" for i, d in enumerate(DIMS)))
    else:
        print("权重：" + "　".join(f"{DIM_NAME[d]} {weights[i]:g}" for i, d in enumerate(DIMS)))
    if bad:
        print(f"跳过 {len(bad)} 行：数据不全（例：第 {bad[0]['row']} 行，{bad[0]['_bad']}）")
    if dups:
        print(f"跳过 {len(dups)} 行重复：同一供应商同一物料只取第一行")
    if quality_scaled:
        print("提示：合格率都 ≤1，已按小数 ×100（0.98 → 98）")
    print(f"共 {len(groups)} 个物料、{len({r['supplier'] for r in deduped})} 家供应商、{len(deduped)} 条有效报价\n")

    for mat, ranked in groups.items():
        a_ = ranked[0]["_anchors"]
        print(f"== {mat}（{len(ranked)} 家，最低价 {fp(a_['min_price'])}"
              + (f"，最短交期 {fg(a_['min_lead'])} 天" if a_.get("min_lead") is not None else "")
              + f"）==")
        head = ["排名", "供应商", "报价"]
        spec = [lambda x: str(x["rank"]), lambda x: x["supplier"], lambda x: fp(x["price"])]
        for d, title in (("lead", "交期"), ("quality", "合格率"), ("service", "服务"), ("payment", "账期")):
            if d in cols:
                head.append(title)
                spec.append((lambda dd: (lambda x: fg(x.get(dd))))(d))
        head.append("价分")
        spec.append(lambda x: f1(x["s_price"]))
        for d in active:
            if d == "price":
                continue
            head.append(DIM_SHORT[d])
            spec.append((lambda dd: (lambda x: f1(x.get("s_" + dd))))(d))
        head += ["综合", "结论"]
        spec += [lambda x: f1(x["comp"]), lambda x: verdict(x)]
        print_table(head, [[fn(x) for fn in spec] for x in ranked])
        for x in ranked:
            if x["elim"]:
                print(f"  淘汰 {x['supplier']}：{'；'.join(x['reasons'])}")
        print()

    elim_rows = [x for g in groups.values() for x in g if x["elim"]]
    if elim_rows:
        print(f"淘汰线：综合分 < 60 或报价高于最低价 30%；共 {len(elim_rows)} 条报价触发"
              f"（{len({x['supplier'] for x in elim_rows})} 家供应商）。")
    else:
        print("淘汰线：综合分 < 60 或报价高于最低价 30%；没有报价触发。")

    meta = {"source": f"{f.name}（sheet：{sheet}）",
            "anchors_hint": "价格取同物料最低价，交期取最短，服务取最高，账期取最长；质量用合格率原值。"}
    ctx = build_context(groups, weights, active, meta, bad, dups)
    outdir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xlsx_out = hk.new_path(outdir / "供应商评分表.xlsx")
    docx_out = hk.new_path(outdir / "评估报告.docx")
    write_xlsx(xlsx_out, groups, weights, active, cols, meta)
    write_docx(docx_out, ctx)

    print("\n已出：")
    print(f"  {xlsx_out}")
    print(f"  {docx_out}")
    if ctx["gaps"]:
        print(f"\n要补的数据 {len(ctx['gaps'])} 条：")
        for t in ctx["gaps"]:
            print("  · " + t)
    print("\n下一步：谈判建议在报告第五部分；要汇报 PPT，把这份报告交给 hopkit-report-ppt。")
    print("\n" + DISCLAIM)
    return 0


def cmd_check(a):
    f = hk.need_file(a.file)
    rows, sheet = read_rows(f, a.sheet)
    hrow, cols = find_header(rows)
    if hrow is None or not cols:
        raise hk.UserError("没找到表头：第一行写列名（供应商、物料、报价、交期天数、质量合格率、"
                           "服务响应、账期天数），第二行开始写数")
    headers = rows[hrow]
    data_rows = [i for i in range(hrow + 1, len(rows))
                 if rows[i] and any(c is not None and str(c).strip() != "" for c in rows[i])]
    print(f"检查：{f.name}（sheet：{sheet}，表头第 {hrow + 1} 行，数据 {len(data_rows)} 行）")
    print("认出的列：" + ("　".join(f"{ROLE_NAME[r]}={headers[cols[r]]}" for r in ROLE_ORDER if r in cols)
                          or "一列都没认出来"))
    print()
    issues = []

    if hrow > 0:
        print(f"· 表头在第 {hrow + 1} 行，前面 {hrow} 行当作标题跳过了；如果是两行表头，合并成一行更稳。\n")

    core = [("supplier", "✘", "没认出供应商列",
             "加一列「供应商」，一行写一个供应商名称；同一供应商的写法要统一，别一会儿全称一会儿简称。"),
            ("material", "✘", "没认出物料列",
             "加一列「物料」或「物料名称」，同一物料写法要统一（规格、型号写全），否则会被分成两个物料比。"),
            ("price", "✘", "没认出报价列",
             "加一列「报价」或「含税单价」，写数字（0.42、0.42元 都行）；同一物料要同规格、同含税口径。")]
    for role, lv, title, fix in core:
        if role not in cols:
            issues.append((lv, title, fix))
    for role, why in (("lead", "没有交期列，算不了交期分"),
                      ("quality", "没有质量合格率列，算不了质量分"),
                      ("service", "没有服务列，算不了服务分"),
                      ("payment", "没有账期列，算不了账期分")):
        if role not in cols:
            issues.append(("⚠", why,
                           f"加一列「{ROLE_NAME[role]}」；不加的话，score 时把对应权重设成 0，"
                           "否则会因为缺列报错。"))
    if "moq" not in cols:
        issues.append(("·", "没有起订量列",
                       "加一列「起订量」或「MOQ」，只用于报告提示，不参与打分；不加也能跑。"))

    # 报价：空、非数字、0/负数
    if "price" in cols:
        i = cols["price"]
        blank, nonnum, nonpos = [], [], []
        for rn in data_rows:
            r = rows[rn]
            cell = r[i] if i < len(r) else None
            if cell is None or str(cell).strip() == "":
                blank.append(rn + 1)
            elif num(cell) is None:
                nonnum.append((rn + 1, str(cell)[:14]))
            elif num(cell) <= 0:
                nonpos.append((rn + 1, str(cell)[:14]))
        if blank:
            issues.append(("✘", f"报价列有 {len(blank)} 个空格子（第 "
                                 f"{'、'.join(str(x) for x in blank[:6])}{' 等' if len(blank) > 6 else ''} 行）",
                           "补上供应商报的价格；没报价的整行删掉或标「未报价」，不要留空。"))
        if nonnum:
            issues.append(("✘", f"报价列有 {len(nonnum)} 个不是数字（第 "
                                 f"{'、'.join(str(x[0]) for x in nonnum[:6])} 行，如「{nonnum[0][1]}」）",
                           "去掉「元」「/个」「约」「面议」这些字符，只留数字；或者让供应商按统一格式重报。"))
        if nonpos:
            issues.append(("✘", f"报价列有 {len(nonpos)} 个是 0 或负数（第 "
                                 f"{'、'.join(str(x[0]) for x in nonpos[:6])} 行，如「{nonpos[0][1]}」）",
                           "报价必须大于 0；0 会让「最低价÷本家报价」算不出来。赠送、免费样品单独写备注，不进比价。"))

    # 质量合格率
    if "quality" in cols:
        i = cols["quality"]
        nonnum, out = [], []
        qvals = []
        for rn in data_rows:
            r = rows[rn]
            cell = r[i] if i < len(r) else None
            if cell is None or str(cell).strip() == "":
                continue
            v = num(cell)
            if v is None:
                nonnum.append((rn + 1, str(cell)[:12]))
            else:
                qvals.append(v)
                if v < 0 or v > 100:
                    out.append((rn + 1, v))
        if nonnum:
            issues.append(("✘", f"合格率列有 {len(nonnum)} 个不是数字（第 "
                                 f"{'、'.join(str(x[0]) for x in nonnum[:6])} 行）",
                           "写 0–100 的数字，如 98 或 98%；不要写「优」「A 级」这种等级。"))
        if out:
            issues.append(("✘", f"合格率不在 0–100：第 "
                                 + "、".join(f"{x[0]} 行（{x[1]:g}）" for x in out[:6])
                                 + (" 等" if len(out) > 6 else ""),
                           "合格率是百分数，0–100；超过 100 或负数多半是把小数点、百分号弄混了。"
                           "写成 0.98 这种小数的，score 会自动 ×100，但最好直接写 98。"))
        if qvals and max(qvals) <= 1.0 and any(v < 1.0 for v in qvals):
            issues.append(("·", "合格率都 ≤1，看起来写成了小数（如 0.98）",
                           "score 会自动按 ×100 处理（0.98 → 98），结果不受影响；建议表里直接写 98，免得别人误读。"))

    # 同一供应商同物料重复
    if "supplier" in cols and "material" in cols:
        groups = {}
        for rn in data_rows:
            r = rows[rn]
            sup = sval(r[cols["supplier"]] if cols["supplier"] < len(r) else None)
            mat = sval(r[cols["material"]] if cols["material"] < len(r) else None)
            if not sup or not mat:
                continue
            groups.setdefault((sup, mat), []).append(rn + 1)
        dup = [(k, v) for k, v in groups.items() if len(v) > 1]
        if dup:
            issues.append(("✘", f"{len(dup)} 组「同一供应商同一物料」出现多行："
                                 + "；".join(f"{k[0]} / {k[1]}（第 {'、'.join(str(x) for x in v)} 行）"
                                            for k, v in dup[:5])
                                 + (" 等" if len(dup) > 5 else ""),
                           "同一供应商同一物料只留一行：不同规格拆成不同物料名，不同批次按最近一次报价；"
                           "两行都留会被当成两个候选，排名会重复。"))
        # 单一供应商物料
        mats = {}
        for (sup, mat) in groups:
            mats.setdefault(mat, set()).add(sup)
        single = [(m, next(iter(s))) for m, s in mats.items() if len(s) == 1]
        if single:
            issues.append(("⚠", f"{len(single)} 个物料只有 1 家报价："
                                 + "、".join(f"{m}（{who}）" for m, who in single[:5])
                                 + (" 等" if len(single) > 5 else ""),
                           "没有横向比价，分数都是 100，谈判没有价格锚。补 2 家以上同规格报价再评。"))

    # 起订量
    if "moq" in cols:
        i = cols["moq"]
        zeros = []
        for rn in data_rows:
            r = rows[rn]
            cell = r[i] if i < len(r) else None
            if cell is None or str(cell).strip() == "":
                continue
            if num(cell) == 0:
                zeros.append(rn + 1)
        if zeros:
            issues.append(("⚠", f"起订量有 {len(zeros)} 个是 0（第 {'、'.join(str(x) for x in zeros[:6])} 行）",
                           "确认是「不限起订量」还是漏填；改成 1 并在备注写「不限」，别留 0，"
                           "否则采购会以为不要起订量。"))

    # 交期、账期、服务负数
    for role, label, bad_zero in (("lead", "交期", True), ("payment", "账期", False), ("service", "服务", False)):
        if role not in cols:
            continue
        i = cols[role]
        badv = []
        for rn in data_rows:
            r = rows[rn]
            cell = r[i] if i < len(r) else None
            if cell is None or str(cell).strip() == "":
                continue
            v = num(cell)
            if v is None:
                badv.append((rn + 1, "不是数字"))
            elif v < 0:
                badv.append((rn + 1, f"负数 {v:g}"))
            elif bad_zero and v == 0:
                badv.append((rn + 1, "0 天"))
        if badv:
            fix = ("交期写 0 天：确认是不是现货/当天交货；0 没法按「最短交期÷本家交期」算，"
                   "score 会跳过这行。改成 1 或在备注说明。" if role == "lead"
                   else f"{label}写负数：核对是不是把返利、折扣填成了负数；{label}不能为负。")
            issues.append(("⚠", f"{label}列有 {len(badv)} 个值要确认（第 "
                                 + "、".join(f"{x[0]} 行（{x[1]}）" for x in badv[:6])
                                 + (" 等" if len(badv) > 6 else "") + "）", fix))

    # 完全重复行
    seen, dups = {}, []
    for rn in data_rows:
        key = tuple(str(c).strip() for c in rows[rn])
        if not any(key):
            continue
        if key in seen:
            dups.append((seen[key] + 1, rn + 1))
        else:
            seen[key] = rn
    if dups:
        issues.append(("⚠", f"{len(dups)} 行和前面的行完全一样（第 "
                             + "、".join(f"{a} 和 {b}" for a, b in dups[:4]) + " 行）",
                       "多半是复制粘贴或导入了两遍：删掉多余的那份，否则同一家会被算两次。"))

    # 服务分口径混用
    if "service" in cols:
        sv = [num(rows[rn][cols["service"]]) for rn in data_rows
              if cols["service"] < len(rows[rn]) and rows[rn][cols["service"]] is not None
              and str(rows[rn][cols["service"]]).strip()]
        sv = [v for v in sv if v is not None]
        if sv and min(sv) <= 5 and max(sv) > 5:
            issues.append(("⚠", f"服务列既有 ≤5 的分，也有 >5 的分（{fg(min(sv))}–{fg(max(sv))}）",
                           "像是 1–5 分制和 100 分制混用。打分按同物料最高分归一，混着会让分数失真；"
                           "同一物料里统一成一种口径。"))

    for lv, title, fix in issues:
        print(f"{lv} {title}")
        print(f"   怎么补：{fix}\n")
    if not issues:
        print("✔ 没查出明显问题，可以直接 score。")
    else:
        n_bad = sum(1 for x in issues if x[0] == "✘")
        if n_bad:
            print(f"共 {len(issues)} 条：✘ {n_bad} 条必须先改，其余留意。改完再跑：score {f.name}")
        else:
            print(f"共 {len(issues)} 条提示，都不影响直接 score；有则改之。")
    return 0


SAMPLE = [
    ("华锐精密", "不锈钢螺丝 M6×20", 0.42, 7, 99.2, 4.5, 45, 5000, "长期合作，价格稳定"),
    ("恒达实业", "不锈钢螺丝 M6×20", 0.38, 12, 97.5, 4.0, 30, 10000, "同物料最低价，交期偏长"),
    ("鑫泰金属", "不锈钢螺丝 M6×20", 0.45, 5, 98.6, 3.8, 15, 3000, "交期最快，账期短"),
    ("联和制造", "不锈钢螺丝 M6×20", 0.56, 20, 92.0, 3.0, 0, 2000, "小批量能接；现款，价格高"),
    ("恒达实业", "ABS 注塑外壳", 12.80, 15, 96.0, 4.2, 30, 500, "模具共用，可省模具费"),
    ("东盛电子", "ABS 注塑外壳", 11.50, 25, 98.0, 4.6, 60, 1000, "质量最好，账期最长"),
    ("明远新材料", "ABS 注塑外壳", 13.90, 18, 94.5, 3.5, 15, 0, "按需起订，最小批量待确认"),
    ("联和制造", "ABS 注塑外壳", 15.20, 22, 90.0, 2.8, 0, 200, "价格高，质量一般"),
    ("东盛电子", "锂电池 18650", 8.60, 20, 99.0, 4.4, 60, 2000, "含税，含运费"),
    ("明远新材料", "锂电池 18650", 9.20, 30, 96.5, 3.9, 45, 1000, "含税，走海运"),
    ("华锐精密", "锂电池 18650", 8.90, 25, 98.2, 4.0, 30, 1500, "贸易商，可拼单"),
    ("鑫泰金属", "锂电池 18650", 10.50, 35, 93.0, 2.5, 0, 500, "工厂直供，产能紧"),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    out = hk.new_path(Path(a.out).expanduser() if a.out else Path.cwd() / "供应商示例.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.title = "供应商明细"
    ws["A1"] = "示例供应商报价表（3 个物料、6 家供应商；数字是编的，只用来试 score / check）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["供应商", "物料", "报价（元）", "交期天数", "质量合格率（%）", "服务响应（1-5）",
            "账期天数", "起订量", "备注"]
    for j, h in enumerate(head, 1):
        c = ws.cell(2, j, h)
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="DCE6F1")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, row in enumerate(SAMPLE, 3):
        for j, v in enumerate(row, 1):
            c = ws.cell(i, j, v)
            if j == 3:
                c.number_format = "#,##0.00"
            elif j in (4, 7):
                c.number_format = "#,##0"
            elif j in (5, 6):
                c.number_format = "0.0"
            elif j == 8:
                c.number_format = "#,##0"
    for j, w in enumerate([14, 22, 12, 10, 15, 14, 10, 10, 40], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A3"
    wb.save(str(out))
    print(f"已存：{out}")
    print("这份示例有 3 个物料、6 家供应商、12 条报价：")
    print("  物料：不锈钢螺丝 M6×20、ABS 注塑外壳、锂电池 18650")
    print("  供应商：华锐精密、恒达实业、鑫泰金属、联和制造、东盛电子、明远新材料")
    print("  · 联和制造在螺丝和外壳上报价都高出最低价 30% 以上，会被淘汰线标出来")
    print("  · 明远新材料的外壳起订量写了 0，check 会提醒补（不影响 score）")
    print("\n接着跑：check 供应商示例.xlsx　和　score 供应商示例.xlsx")
    return 0


def doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        print(f"openpyxl {openpyxl.__version__}：能读报价表、能写评分表")
    except ImportError:
        ok = False
        print("openpyxl 没装：运行 pip install -r requirements.txt")
    try:
        import docx
        print(f"python-docx {getattr(docx, '__version__', '?')}：能写评估报告")
    except ImportError:
        ok = False
        print("python-docx 没装：运行 pip install -r requirements.txt")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="ss.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor
    c = s.add_parser("score", help="按物料打分排名，出评分 Excel 和评估报告")
    c.add_argument("file")
    c.add_argument("--weights", help="价格,交期,质量,服务,账期（默认 40,20,20,10,10）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")
    c.add_argument("--sheet", help="Excel 里第几张表")
    c = s.add_parser("check", help="数据质量检查：缺列、非数字、合格率越界、重复、起订量为 0")
    c.add_argument("file")
    c.add_argument("--sheet")
    c = s.add_parser("sample", help="出一份 3 个物料、6 家供应商的示例表")
    c.add_argument("--out")
    return hk.run(p, {"score": cmd_score, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
