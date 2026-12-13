"""高新技术企业认定指标自查：读企业指标表（年度、营业收入、总收入、高新技术产品收入、研发费用、
科技人员数、职工总数、I/II 类知识产权数、成立年限），算高新收入占比（≥60%）、研发费用占比
（按营业收入档：≤5000 万 5%、5000 万–2 亿 4%、>2 亿 3%）、科技人员占比（≥10%）、
知识产权（I≥1 或 II≥5）和成立年限（≥1 年），逐项判达标/临界/不达标，给总体结论。
出指标自查表、差距清单、结论三份 Excel。全部在本机算，不联网、不调模型。"""
from __future__ import annotations

import argparse
import csv
import io
import math
import re
import sys
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import hk_route as hk

# 开发时 PYTHONPATH 指向 _common（hk.ROOT 是 skills/），打包后 hk_route.py 就在 scripts/ 里；
# 两种放法都要能找到本技能的 references/routes.json。
_HERE = Path(__file__).resolve().parent
if not (hk.ROOT / "references" / "routes.json").is_file() and (_HERE.parent / "references" / "routes.json").is_file():
    hk.ROOT = _HERE.parent

DISCLAIM = ("高企自查只按企业指标表里的数字算，对照的是《高新技术企业认定管理办法》的常用口径；"
            "研发费用归集、知识产权权属、技术领域归属的最终认定以主管部门和专项审计为准，"
            "这里不是审计意见，也不能代替申报材料。")

HI_MIN = Decimal("0.60")          # 高新技术产品收入占同期总收入
STAFF_MIN = Decimal("0.10")       # 科技人员占职工总数
YEARS_MIN = Decimal("1")          # 成立年限
IP_I_MIN, IP_II_MIN = 1, 5        # I 类 ≥1 或 II 类 ≥5
NEAR = Decimal("0.90")            # 差 10% 以内算临界

TIERS = [(Decimal("5000"), Decimal("0.05"), "≤5000 万元"),
         (Decimal("20000"), Decimal("0.04"), "5000 万元–2 亿元"),
         (None, Decimal("0.03"), ">2 亿元")]

# ---------- 表头 ----------

ALIASES = {
    "year": ("年度", "年份", "会计年度", "认定年度", "所属年度", "申报年度", "报告期", "纳税年度"),
    "revenue": ("营业收入", "营收", "销售收入", "主营业务收入", "营业总收入", "收入"),
    "total": ("总收入", "收入总额", "企业总收入", "同期总收入", "总收入额"),
    "hi": ("高新技术产品收入", "高新技术服务收入", "高新技术产品收入合计", "高新收入",
           "高新产品收入", "高新技术收入", "高新产品服务收入"),
    "rd": ("研发费用", "研究开发费用", "研发投入", "研发支出", "研究开发费", "研发经费"),
    "tech": ("科技人员数", "科技人员", "科技人员人数", "科技人员数量", "技术人员数",
             "研发人员数", "研发人员"),
    "staff": ("职工总数", "员工总数", "职工人数", "员工人数", "从业人员数", "从业人员", "在职人数"),
    "ip1": ("i类知识产权数", "i类知识产权", "i类知识产权数量", "i类知产", "i类专利数",
            "一类知识产权数", "一类知识产权"),
    "ip2": ("ii类知识产权数", "ii类知识产权", "ii类知识产权数量", "ii类知产", "ii类专利数",
            "二类知识产权数", "二类知识产权"),
    "years": ("成立年限", "成立年数", "注册年限", "企业成立年限", "经营年限", "成立时间年限"),
}
ORDER = ["year", "revenue", "total", "hi", "rd", "tech", "staff", "ip1", "ip2", "years"]
LABEL = {"year": "年度", "revenue": "营业收入", "total": "总收入", "hi": "高新技术产品收入",
         "rd": "研发费用", "tech": "科技人员数", "staff": "职工总数",
         "ip1": "I 类知识产权数", "ip2": "II 类知识产权数", "years": "成立年限"}


def norm(h):
    s = str(h or "").replace("　", " ").strip().lower()
    s = s.replace("ⅰ", "i").replace("ⅱ", "ii")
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


def score_cols(cols):
    if any(k not in cols for k in ("year", "revenue", "rd")):
        return -1
    return len(cols) * 2 + (2 if "total" in cols else 0) + (2 if "hi" in cols else 0)


def find_header(rows):
    best = (-1, None, {})
    for i, r in enumerate(rows[:15]):
        cols = detect_columns(r, ALIASES, ORDER)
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


def parse_num(v):
    """金额按万元、数量按个；认 1,234、1.2亿、5000万、带「元」的字串。"""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float, Decimal)):
        return Decimal(str(v))
    s = str(v).strip().replace(",", "").replace("，", "").replace(" ", "")
    if not s:
        return None
    m = re.fullmatch(r"(?P<n>[+-]?\d+(?:\.\d+)?)(?P<u>万|亿)?(?:元)?", s)
    if not m:
        return None
    x = Decimal(m.group("n"))
    if m.group("u") == "亿":
        x *= Decimal("10000")
    return x


def parse_year(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, datetime):
        return v.year
    if isinstance(v, date):
        return v.year
    if isinstance(v, (int, float, Decimal)):
        x = int(v)
        return x if 1900 <= x <= 2100 else None
    s = str(v).strip()
    m = re.fullmatch(r"(19|20)\d{2}", s)
    if m:
        return int(s)
    m = re.search(r"(?<!\d)((?:19|20)\d{2})(?!\d)", s)
    return int(m.group(1)) if m else None


def parse_rows(rows, hrow, cols):
    out = []
    for i in range(hrow + 1, len(rows)):
        row = rows[i] or []

        def g(role):
            j = cols.get(role)
            return row[j] if j is not None and j < len(row) else None

        if not any(str(v if v is not None else "").strip() for v in row):
            continue
        first = str(row[0] if row else "").strip()
        if first.startswith(("合计", "小计", "总计", "平均")):
            continue
        rec = {"row": i + 1, "raw_year": str(g("year") or "").strip(), "year": parse_year(g("year"))}
        for k in ("revenue", "total", "hi", "rd", "tech", "staff", "ip1", "ip2", "years"):
            rec[k] = parse_num(g(k))
        out.append(rec)
    return out


def load(a):
    f = hk.need_file(a.file, ".xlsx", ".xlsm", ".csv")
    books = open_book(f, getattr(a, "sheet", None))
    best = (-1, None, None, None, {})
    for name, rows in books:
        hrow, cols, sc = find_header(rows)
        if sc > best[0]:
            best = (sc, name, rows, hrow, cols)
    sc, sheet, rows, hrow, cols = best
    if hrow is None:
        raise hk.UserError("没找到企业指标表头：表头里至少要有「年度」「营业收入」「研发费用」，"
                           "表头放在前几行，别合并单元格")
    miss = [LABEL[k] for k in ORDER if k not in cols]
    if miss:
        raise hk.UserError(f"「{sheet}」里缺这些列：{'、'.join(miss)}；"
                           "跑 sample 看示例表怎么填，列名对不上就改成示例里的写法")
    recs = parse_rows(rows, hrow, cols)
    if not recs:
        raise hk.UserError(f"「{sheet}」里只有表头，没有指标行；先跑 sample 看看表该怎么填")
    return f, sheet, recs, cols


# ---------- 口径 ----------

def tier_for(revenue):
    for bound, rate, label in TIERS:
        if bound is None or revenue <= bound:
            return rate, label
    return TIERS[-1][1], TIERS[-1][2]


def judge(value, need):
    """value、need 同量纲：≥need 达标；差 10% 以内临界；再低不达标。"""
    if value is None:
        return "缺数据"
    if value >= need:
        return "达标"
    if value >= need * NEAR:
        return "临界"
    return "不达标"


def judge_ip(i, ii, req_i, req_ii):
    if i >= req_i or ii >= req_ii:
        return "达标"
    best = Decimal(0)
    if req_i > 0:
        best = max(best, Decimal(i) / Decimal(req_i))
    if req_ii > 0:
        best = max(best, Decimal(ii) / Decimal(req_ii))
    return "临界" if best >= NEAR else "不达标"


def pct(x):
    return "—" if x is None else f"{(x * 100).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)}%"


def fmt(x):
    if x is None:
        return "—"
    return f"{x.quantize(Decimal('0.01'), rounding=ROUND_HALF_UP):,}"


def concl_of(items):
    bad = sum(1 for it in items if it["status"] == "不达标")
    crit = sum(1 for it in items if it["status"] == "临界")
    if bad:
        return "暂不符合", f"有 {bad} 项硬条件不达标，先把差距补上再报"
    if crit == 0:
        return "符合基本条件", "五项指标都达标，按申报要求准备材料即可"
    if crit <= 2:
        return "补强后可报", f"有 {crit} 项临界（差 10% 以内），补强后再报更稳"
    return "暂不符合", f"有 {crit} 项临界，偏弱的项太多，先整体补强"


def analyze(recs, req_i, req_ii):
    rows, problems = [], []

    def add(lv, rec, kind, what, fix):
        problems.append({"lv": lv, "year": rec.get("year"), "row": rec.get("row"),
                         "kind": kind, "what": what, "fix": fix})

    for r in recs:
        yr = f"{r['year']} 年" if r["year"] else "年度缺失"
        if r["year"] is None:
            add("✘", r, "年度缺失", f"年度认不出：{r['raw_year'] or '（空）'}",
                "填 2024 或 2024年；查重复年度、出分年结论都靠它")
        for k in ("revenue", "total", "hi", "rd", "tech", "staff", "ip1", "ip2", "years"):
            if r[k] is None:
                add("⚠", r, "缺数", f"{LABEL[k]}没填，按 0 算", f"补上{LABEL[k]}，空着会让这一项判成不达标")
                r[k] = Decimal(0)
        for k in ("revenue", "total", "hi", "rd", "tech", "staff", "ip1", "ip2", "years"):
            if r[k] < 0:
                add("✘", r, "数值为负", f"{LABEL[k]}是负数：{fmt(r[k])}",
                    "负数是填错了或方向写反了，改成实际正数；退库、冲销不要直接写负数")
        if r["staff"] == 0:
            add("✘", r, "职工总数为 0", "职工总数为 0，科技人员占比算不出来",
                "填实际在职职工总数；没有职工的企业报不了高企")
        if r["revenue"] == 0:
            add("✘", r, "占比不足", "营业收入为 0，研发费用占比算不出来", "填营业收入，研发费用占比按营业收入档算")
        if r["total"] == 0:
            add("✘", r, "总收入为 0", "总收入为 0，高新收入占比算不出来",
                "填同期总收入（收入总额 − 不征税收入），不能用营业收入顶替")
        if r["rd"] > r["revenue"]:
            add("✘", r, "研发费用超营业收入", f"研发费用 {fmt(r['rd'])} 万元 > 营业收入 {fmt(r['revenue'])} 万元",
                "研发费用不可能超过营业收入，多半是金额单位不对（元写成万元）或列填串了")
        if r["revenue"] > r["total"]:
            add("⚠", r, "收入档不匹配",
                f"营业收入 {fmt(r['revenue'])} 万元 > 总收入 {fmt(r['total'])} 万元，档位按哪个算会打架",
                "总收入 = 收入总额 − 不征税收入，应不小于营业收入；两个数按同一口径重填")
        if r["hi"] > r["total"]:
            add("⚠", r, "收入档不匹配", f"高新收入 {fmt(r['hi'])} 万元 > 总收入 {fmt(r['total'])} 万元",
                "高新收入是总收入的一部分，超过总收入说明口径不同或填串了")

    seen = {}
    for r in recs:
        if r["year"] is not None:
            seen.setdefault(r["year"], []).append(r)
    for yr, lst in seen.items():
        if len(lst) > 1:
            rows_txt = "、".join(str(x["row"]) for x in lst)
            add("⚠", lst[0], "年度重复", f"{yr} 年出现 {len(lst)} 次（第 {rows_txt} 行）",
                "同一企业同一认定年度只留一行；多主体申报就拆成不同文件，别混在一张表里")

    for r in recs:
        items = []

        hi_ratio = r["hi"] / r["total"] if r["total"] else None
        st = judge(hi_ratio, HI_MIN)
        gap = ""
        if st == "缺数据":
            st, gap = "不达标", "总收入为 0，算不出来，先补总收入"
        elif st in ("临界", "不达标"):
            gap = f"还差 {fmt(r['total'] * HI_MIN - r['hi'])} 万元高新收入"
        items.append({"k": "hi", "name": "高新技术产品收入占比", "value": pct(hi_ratio),
                      "need": "≥60%", "status": st, "gap": gap,
                      "fix": "把高新产品/服务收入归集完整，同时核对总收入口径，别为了凑比例乱调数"})

        rate, label = tier_for(r["revenue"])
        rd_ratio = r["rd"] / r["revenue"] if r["revenue"] else None
        st = judge(rd_ratio, rate)
        gap = ""
        if st == "缺数据":
            st, gap = "不达标", "营业收入为 0，算不出来，先补营业收入"
        elif st in ("临界", "不达标"):
            gap = f"还差 {fmt(r['revenue'] * rate - r['rd'])} 万元研发费用"
        items.append({"k": "rd", "name": "研发费用占比", "value": pct(rd_ratio),
                      "need": f"≥{pct(rate)}（{label}）", "need_plain": f"要求 ≥{pct(rate)}，{label}",
                      "status": st, "gap": gap,
                      "fix": "按研发项目辅助账归集人工、直接投入、折旧、设计费等，跨期和资本化的按口径调整"})

        tech_ratio = r["tech"] / r["staff"] if r["staff"] else None
        st = judge(tech_ratio, STAFF_MIN)
        gap = ""
        need_cnt = int(math.ceil(float(r["staff"]) * float(STAFF_MIN)))
        if st == "缺数据":
            st, gap = "不达标", "职工总数为 0，算不出来，先补职工总数"
        elif st in ("临界", "不达标"):
            gap = f"还差 {need_cnt - int(r['tech'])} 名科技人员（按职工总数 {fmt(r['staff'])} 人算）"
        items.append({"k": "tech", "name": "科技人员占比", "value": pct(tech_ratio),
                      "need": "≥10%", "status": st, "gap": gap,
                      "fix": "科技人员按累计实际工作 183 天以上算，补上研发岗、技术岗的劳动合同和考勤"})

        i1, i2 = int(r["ip1"]), int(r["ip2"])
        st = judge_ip(i1, i2, req_i, req_ii)
        gap = ""
        if st in ("临界", "不达标"):
            gap = (f"I 类还差 {max(0, req_i - i1)} 项，或 II 类还差 {max(0, req_ii - i2)} 项")
        items.append({"k": "ip", "name": "知识产权", "value": f"I 类 {i1} 项 / II 类 {i2} 项",
                      "need": f"I 类 ≥{req_i} 或 II 类 ≥{req_ii}", "status": st, "gap": gap,
                      "fix": "I 类指发明专利、植物新品种等；II 类指实用新型、软著等，权属要在本公司名下"})

        st = judge(r["years"], YEARS_MIN)
        gap = ""
        if st in ("临界", "不达标"):
            gap = f"还差 {fmt(YEARS_MIN - r['years'])} 年"
        items.append({"k": "years", "name": "成立年限", "value": f"{fmt(r['years'])} 年",
                      "need": "≥1 年", "status": st, "gap": gap,
                      "fix": "注册成立满 1 个会计年度再申报，当年新设的企业先备材料"})

        concl, advice = concl_of(items)
        rows.append({"rec": r, "items": items, "concl": concl, "advice": advice})

        for it in items:
            if it["status"] == "不达标":
                if it["k"] == "ip":
                    kind = "知识产权不足"
                elif it["k"] == "years":
                    kind = "年限不足"
                elif it["k"] in ("hi", "rd", "tech"):
                    kind = "占比不足"
                else:
                    kind = "不达标"
                add("✘", r, kind, f"{it['name']} {it['value']} < {it['need']}，{it['gap']}", it["fix"])
            elif it["status"] == "临界":
                add("⚠", r, "临界", f"{it['name']} {it['value']} 差一点（要求 {it['need']}），{it['gap']}", it["fix"])

    return rows, problems


# ---------- 输出 ----------

def _fill(x):
    from openpyxl.styles import PatternFill
    return PatternFill("solid", fgColor=x)


def _head(ws, row, n, widths=None):
    from openpyxl.styles import Alignment, Font
    for j in range(1, n + 1):
        c = ws.cell(row, j)
        c.font = Font(bold=True)
        c.fill = _fill("DCE6F1")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if widths:
        from openpyxl.utils import get_column_letter
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w


def _title(ws, text):
    from openpyxl.styles import Font
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=12)


def _paint(c, status):
    colors = {"达标": "E2EFDA", "临界": "FFF2CC", "不达标": "F8CBAD", "缺数据": "F8CBAD"}
    if status in colors:
        c.fill = _fill(colors[status])


def build_detail(path, rows, meta):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "指标自查"
    head = ["年度", "营业收入(万元)", "总收入(万元)", "高新收入(万元)", "高新收入占比", "要求", "判定",
            "研发费用(万元)", "研发费用占比", "营业收入档", "研发要求", "判定",
            "科技人员数", "职工总数", "科技人员占比", "要求", "判定",
            "I 类知识产权", "II 类知识产权", "知识产权要求", "判定",
            "成立年限", "判定", "达标项", "临界项", "不达标项", "总体结论"]
    _title(ws, "高新技术企业认定指标自查表（金额单位：万元）")
    ws.append([])
    ws.append(head)
    _head(ws, 3, len(head), [10, 14, 12, 13, 12, 20, 10, 13, 12, 18, 12, 10,
                             10, 10, 12, 10, 10, 13, 13, 22, 10, 10, 10, 8, 8, 9, 14])
    for r in rows:
        it = {x["k"]: x for x in r["items"]}
        rec = r["rec"]
        vals = [rec["year"] or "缺失", float(rec["revenue"]), float(rec["total"]), float(rec["hi"]),
                it["hi"]["value"], it["hi"]["need"], it["hi"]["status"],
                float(rec["rd"]), it["rd"]["value"], it["rd"]["need"].split("（")[-1].rstrip("）"),
                it["rd"]["need"].split("（")[0], it["rd"]["status"],
                float(rec["tech"]), float(rec["staff"]), it["tech"]["value"], it["tech"]["need"],
                it["tech"]["status"],
                int(rec["ip1"]), int(rec["ip2"]), it["ip"]["need"], it["ip"]["status"],
                float(rec["years"]), it["years"]["status"],
                sum(1 for x in r["items"] if x["status"] == "达标"),
                sum(1 for x in r["items"] if x["status"] == "临界"),
                sum(1 for x in r["items"] if x["status"] == "不达标"),
                r["concl"]]
        ws.append(vals)
        rr = ws.max_row
        for j in (7, 12, 17, 21, 23, 27):
            _paint(ws.cell(rr, j), ws.cell(rr, j).value)
    ws.freeze_panes = "B4"

    ws2 = wb.create_sheet("判定说明")
    _title(ws2, "判定口径")
    lines = [
        "金额单位统一按万元；知识产权按「项」、人员按「人」。",
        "高新技术产品收入占比 = 高新收入 ÷ 总收入，≥60% 达标。",
        "研发费用占比 = 研发费用 ÷ 营业收入，按营业收入档：" +
        "；".join(f"{lab} {pct(rate)}" for _, rate, lab in TIERS) + "。",
        "科技人员占比 = 科技人员数 ÷ 职工总数，≥10% 达标。",
        "知识产权：I 类 ≥1 项 或 II 类 ≥5 项（可用 --ip-rule 改）。",
        "成立年限 ≥1 年。",
        f"每项判三档：达到要求=达标；低于要求但差在 {int((1 - NEAR) * 100)}% 以内=临界；差得更多=不达标。",
        "总体结论：有一项不达标=暂不符合；没有不达标、临界≤2 项=补强后可报；临界 3 项及以上=暂不符合；全部达标=符合基本条件。",
        DISCLAIM,
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 96
    wb.save(str(path))


def build_gap(path, rows, meta):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "差距清单"
    head = ["年度", "指标", "现状", "要求", "差多少", "怎么补", "级别"]
    _title(ws, "差距清单（临界、不达标逐项列）")
    ws.append([])
    ws.append(head)
    _head(ws, 3, len(head), [10, 22, 24, 26, 34, 56, 10])
    n_bad = n_warn = 0
    rank = {"不达标": 0, "临界": 1}
    for r in rows:
        for it in sorted(r["items"], key=lambda x: rank.get(x["status"], 9)):
            if it["status"] not in ("临界", "不达标"):
                continue
            if it["status"] == "不达标":
                n_bad += 1
            else:
                n_warn += 1
            ws.append([r["rec"]["year"] or "缺失", it["name"], it["value"], it["need"],
                       it["gap"] or "—", it["fix"], it["status"]])
            _paint(ws.cell(ws.max_row, 7), it["status"])
    if n_bad + n_warn == 0:
        ws.append(["—", "五项指标全部达标", "—", "—", "无差距", "按申报要求准备材料", "达标"])
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("统计")
    _title(ws2, "统计")
    ws2.append(["项目", "数量"])
    ws2.append(["指标行数", len(rows)])
    ws2.append(["不达标项", n_bad])
    ws2.append(["临界项", n_warn])
    ws2.append(["差距合计", n_bad + n_warn])
    by = {}
    for r in rows:
        by[r["concl"]] = by.get(r["concl"], 0) + 1
    for k in ("符合基本条件", "补强后可报", "暂不符合"):
        ws2.append([f"结论：{k}", by.get(k, 0)])
    _head(ws2, 2, 2, [22, 10])
    wb.save(str(path))


def build_concl(path, rows, meta):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "结论"
    head = ["年度", "达标项", "临界项", "不达标项", "总体结论", "建议"]
    _title(ws, "高企认定指标自查结论")
    ws.append([])
    ws.append(head)
    _head(ws, 3, len(head), [10, 10, 10, 10, 16, 58])
    for r in rows:
        ws.append([r["rec"]["year"] or "缺失",
                   sum(1 for x in r["items"] if x["status"] == "达标"),
                   sum(1 for x in r["items"] if x["status"] == "临界"),
                   sum(1 for x in r["items"] if x["status"] == "不达标"),
                   r["concl"], r["advice"]])
        _paint(ws.cell(ws.max_row, 5), {"符合基本条件": "达标", "补强后可报": "临界",
                                        "暂不符合": "不达标"}.get(r["concl"], ""))
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("口径")
    _title(ws2, "说明")
    lines = [
        f"数据来源：{meta['file']}（工作表「{meta['sheet']}」），{len(rows)} 行指标。",
        "五项指标：高新收入占比 ≥60%、研发费用占比按营业收入档、科技人员占比 ≥10%、"
        "知识产权 I≥1 或 II≥5、成立年限 ≥1 年。",
        "临界 = 低于要求但差在 10% 以内；有一项不达标即暂不符合。",
        DISCLAIM,
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 98
    wb.save(str(path))


def cmd_assess(a):
    req_i, req_ii = parse_ip_rule(a.ip_rule)
    f, sheet, recs, cols = load(a)
    rows, problems = analyze(recs, req_i, req_ii)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    xls1 = hk.new_path(out_dir / "指标自查表.xlsx")
    xls2 = hk.new_path(out_dir / "差距清单.xlsx")
    xls3 = hk.new_path(out_dir / "结论.xlsx")
    meta = {"file": f.name, "sheet": sheet}
    build_detail(xls1, rows, meta)
    build_gap(xls2, rows, meta)
    build_concl(xls3, rows, meta)

    print(f"读表：{f.name}（工作表「{sheet}」）")
    print("认出 " + str(len(cols)) + " 列：" + "、".join(LABEL[k] for k in ORDER if k in cols))
    print(f"评估 {len(rows)} 行；知识产权口径：I 类 ≥{req_i} 项 或 II 类 ≥{req_ii} 项")
    print()
    for r in rows:
        rec = r["rec"]
        it = {x["k"]: x for x in r["items"]}
        yr = f"{rec['year']} 年" if rec["year"] else "年度缺失"
        print(f"{yr}（第 {rec['row']} 行）：高新 {it['hi']['value']}／研发 {it['rd']['value']}"
              f"（{it['rd'].get('need_plain', it['rd']['need'])}）／科技人员 {it['tech']['value']}／"
              f"知识产权 {it['ip']['value']}／成立 {it['years']['value']} → {r['concl']}")
    if problems:
        bad = sum(1 for p in problems if p["lv"] == "✘")
        print(f"\n数据问题 {len(problems)} 条（✘ {bad} 条）：")
        order = {"✘": 0, "⚠": 1, "·": 2}
        for p in sorted(problems, key=lambda x: (order.get(x["lv"], 9), x["row"]))[:16]:
            yr = f"{p['year']} 年" if p["year"] else "年度缺失"
            print(f"  {p['lv']} 第 {p['row']} 行 {yr} {p['what']}")
        if len(problems) > 16:
            print(f"  …… 还有 {len(problems) - 16} 条，见差距清单.xlsx")
    print("\n已生成：")
    print(f"  {xls1}")
    print("    指标自查（逐项数值、要求、判定）+ 判定说明")
    print(f"  {xls2}")
    print("    差距清单（还差多少、怎么补）+ 统计")
    print(f"  {xls3}")
    print("    结论（每个年度一条总体结论）+ 口径")
    print("\n" + DISCLAIM)
    return 0


def parse_ip_rule(s):
    t = str(s or "").strip().replace("：", ",").replace(":", ",").replace("/", ",").replace("、", ",")
    parts = [p.strip() for p in re.split(r"[,;；]", t) if p.strip()]
    if len(parts) != 2:
        raise hk.UserError(f"--ip-rule 写成「I 类数,II 类数」，比如 1,5（默认）：{s}")
    try:
        i, ii = int(parts[0]), int(parts[1])
    except ValueError:
        raise hk.UserError(f"--ip-rule 两个数都要是整数（比如 1,5）：{s}")
    if i < 0 or ii < 0:
        raise hk.UserError("--ip-rule 不能是负数")
    if i == 0 and ii == 0:
        raise hk.UserError("--ip-rule 不能两个都是 0，至少留一个门槛")
    return i, ii


# ---------- check ----------

def cmd_check(a):
    if getattr(a, "file", None):
        return check_file(a)
    print("内置例子自检（高企认定指标自查）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    D = Decimal

    def R(year, revenue, total, hi, rd, tech, staff, ip1, ip2, years, row=4):
        return {"row": row, "year": year, "raw_year": str(year), "revenue": D(str(revenue)),
                "total": D(str(total)), "hi": D(str(hi)), "rd": D(str(rd)),
                "tech": D(str(tech)), "staff": D(str(staff)), "ip1": D(str(ip1)),
                "ip2": D(str(ip2)), "years": D(str(years))}

    def I(rows_, k, n=0):
        return {x["k"]: x for x in rows_[n]["items"]}[k]

    print("\n例子 1：营收 6000 万、高新 5000/8000、研发 300/6000，全部达标")
    rows, _ = analyze([R(2025, 6000, 8000, 5000, 300, 15, 120, 1, 3, 3)], 1, 5)
    r = rows[0]
    ok(I(rows, "hi")["value"] == "62.50%", f"高新收入占比 = 5000 ÷ 8000 = {I(rows, 'hi')['value']}（应 62.50%）")
    ok(I(rows, "hi")["status"] == "达标", "62.50% ≥ 60% → 达标")
    ok(I(rows, "rd")["value"] == "5.00%", f"研发占比 = 300 ÷ 6000 = {I(rows, 'rd')['value']}（应 5.00%）")
    ok(I(rows, "rd")["need"] == "≥4.00%（5000 万元–2 亿元）",
       f"营收 6000 万落在 5000 万–2 亿档，要求 {I(rows, 'rd')['need']}")
    ok(I(rows, "tech")["value"] == "12.50%", f"科技人员占比 = 15 ÷ 120 = {I(rows, 'tech')['value']}（应 12.50%）")
    ok(I(rows, "ip")["status"] == "达标", "I 类 1 项 → 知识产权达标")
    ok(r["concl"] == "符合基本条件", f"五项全达标 → 结论 {r['concl']}（应 符合基本条件）")
    ok(r["rec"]["row"] == 4, "行号取表里的第 4 行")

    print("\n例子 2：两项差一点（研发 4.75%、科技人员 9%），判临界 → 补强后可报")
    rows, probs = analyze([R(2025, 4000, 5000, 3000, 190, 9, 100, 0, 5, 2)], 1, 5)
    r = rows[0]
    ok(I(rows, "rd")["value"] == "4.75%", f"研发占比 = 190 ÷ 4000 = {I(rows, 'rd')['value']}（应 4.75%）")
    ok(I(rows, "rd")["status"] == "临界", "4.75% 差 5% 的 5%，在 10% 以内 → 临界")
    ok(I(rows, "rd")["gap"] == "还差 10.00 万元研发费用",
       f"研发还差 4000×5% − 190 = 10 万，得到「{I(rows, 'rd')['gap']}」")
    ok(I(rows, "tech")["value"] == "9.00%" and I(rows, "tech")["status"] == "临界",
       "科技人员 9% 差 10% 的 10%，正好在临界线上 → 临界")
    ok(I(rows, "tech")["gap"].startswith("还差 1 名"), f"科技人员还差 1 名，得到「{I(rows, 'tech')['gap']}」")
    ok(I(rows, "hi")["status"] == "达标", "高新 3000/5000 = 60% 正好达标")
    ok(r["concl"] == "补强后可报", f"2 项临界、无硬项不达标 → {r['concl']}（应 补强后可报）")
    ok(sum(1 for x in probs if x["kind"] == "临界") == 2, "问题清单里报 2 条临界")
    ok(any(p["kind"] == "占比不足" for p in probs) is False, "这道题没有占比不足")

    print("\n例子 3：五项都不达标 → 暂不符合")
    rows, probs = analyze([R(2025, 3000, 3000, 1200, 60, 5, 100, 0, 2, 0.5)], 1, 5)
    r = rows[0]
    ok(I(rows, "hi")["status"] == "不达标", "高新 40% → 不达标")
    ok(I(rows, "ip")["status"] == "不达标", "I 类 0、II 类 2 项 → 知识产权不达标")
    ok(I(rows, "years")["status"] == "不达标", "成立 0.5 年 → 年限不达标")
    ok(r["concl"] == "暂不符合", f"有硬项不达标 → {r['concl']}（应 暂不符合）")
    kinds = {p["kind"] for p in probs}
    for k in ("占比不足", "知识产权不足", "年限不足"):
        ok(k in kinds, f"check 报出「{k}」")

    print("\n例子 4：临界线（正好差 10% 算临界，多差一点算不达标）")
    ok(judge(D("54") / D("60"), D("1")) == "临界", "缺口 10.00% → 临界")
    ok(judge(D("53.9") / D("60"), D("1")) == "不达标", "缺口 10.17% → 不达标")
    ok(judge(D("60") / D("60"), D("1")) == "达标", "正好达到 → 达标")

    print("\n例子 5：营业收入档的边界")
    for rev, rate, lab in ((D("5000"), D("0.05"), "≤5000 万元"), (D("5000.01"), D("0.04"), "5000 万元–2 亿元"),
                           (D("20000"), D("0.04"), "5000 万元–2 亿元"), (D("20000.01"), D("0.03"), ">2 亿元")):
        r2, l2 = tier_for(rev)
        ok(r2 == rate and l2 == lab, f"营业收入 {fmt(rev)} 万 → {pct(r2)}（{l2}）")

    print("\n例子 6：知识产权口径（I≥1 或 II≥5），--ip-rule 可改")
    ok(judge_ip(0, 5, 1, 5) == "达标", "I 类 0、II 类 5 → 达标（满足 II 类一条）")
    ok(judge_ip(0, 4, 1, 5) == "不达标", "I 类 0、II 类 4 → 4/5 = 80%，差 20% → 不达标")
    ok(judge_ip(1, 0, 1, 5) == "达标", "I 类 1 项就够")
    ok(judge_ip(1, 7, 2, 8) == "不达标", "自定义 2,8：I 类 1、II 类 7，7/8=87.5% → 不达标")
    ok(judge_ip(1, 8, 2, 8) == "达标", "自定义 2,8：II 类 8 项满足下限 → 达标")
    ok(judge_ip(2, 0, 2, 8) == "达标", "自定义 2,8：I 类 2 → 达标")
    ok(parse_ip_rule("1,5") == (1, 5) and parse_ip_rule("2：8") == (2, 8)
       and parse_ip_rule("3/10") == (3, 10), "--ip-rule 认 1,5 / 2：8 / 3/10")

    print("\n例子 7：数据问题（负数、职工 0、研发费超收入、收入档、年度缺失重复）")
    _, probs = analyze([
        R(2025, 1000, 900, 1200, 1500, -3, 0, -1, 0, 4, row=4),
        R(None, 800, 800, 400, 40, 8, 80, 0, 5, 2, row=5),
        R(2025, 800, 800, 400, 40, 8, 80, 0, 5, 2, row=6),
    ], 1, 5)
    kinds = [p["kind"] for p in probs]
    for k in ("数值为负", "职工总数为 0", "研发费用超营业收入", "收入档不匹配", "年度缺失", "年度重复"):
        ok(k in kinds, f"报出「{k}」")
    ok(kinds.count("数值为负") == 2,
       f"第 4 行科技人员 −3、I 类 −1 → 报 2 条数值为负（实际 {kinds.count('数值为负')}）")

    print("\n例子 8：缺数按 0 算，缺数本身要提示")
    _, probs = analyze([{"row": 4, "year": 2025, "raw_year": "2025", "revenue": D("1000"),
                         "total": D("1000"), "hi": None, "rd": D("50"), "tech": D("10"),
                         "staff": D("100"), "ip1": D("1"), "ip2": D("0"), "years": D("2")}], 1, 5)
    ok(any(p["kind"] == "缺数" for p in probs), "高新收入空着 → 报「缺数」")
    ok(any(p["kind"] == "占比不足" for p in probs), "空值按 0 算，高新占比 0% → 报「占比不足」")

    print()
    if fails:
        print(f"自检没通过：{len(fails)} 项。把上面的 ✘ 修好再用。")
        return 1
    print("自检全部通过：三项占比、收入档边界、知识产权两种口径、年限、达标/临界/不达标的判定、"
          "总体结论、差距金额、数据问题都对。")
    return 0


def check_file(a):
    req_i, req_ii = parse_ip_rule(a.ip_rule)
    f, sheet, recs, cols = load(a)
    rows, probs = analyze(recs, req_i, req_ii)
    print(f"体检：{f.name}（工作表「{sheet}」）{len(recs)} 行指标，认出 {len(cols)} 列")
    if not probs:
        print("没有发现问题：数值都是正的、年度没重复、五项指标全部达标。可以跑 assess 出表。")
        return 0
    lv_name = {"✘": "必须改", "⚠": "留意", "·": "看一眼"}
    print(f"问题 {len(probs)} 条：")
    for lv in ("✘", "⚠", "·"):
        lst = [p for p in probs if p["lv"] == lv]
        if not lst:
            continue
        print(f"\n{lv} {lv_name[lv]}（{len(lst)} 条）")
        for p in lst:
            yr = f"{p['year']} 年" if p["year"] else "年度缺失"
            print(f"  · 第 {p['row']} 行 {yr}：{p['what']}")
            print(f"    怎么改：{p['fix']}")
    print("\n改完跑 assess " + f.name + " 重新出表；临界项不算错，但要补强。")
    return 0


# ---------- sample ----------

SAMPLE_ROWS = [
    # (年度, 营业收入, 总收入, 高新收入, 研发费用, 科技人员, 职工总数, I 类, II 类, 成立年限)
    (2024, 8000, 9000, 5600, 350, 22, 180, 2, 4, 6),
    (2025, 4600, 5000, 3000, 225, 12, 125, 0, 5, 7),
    (2026, 25000, 28000, 15000, 700, 30, 300, 0, 3, 8),
    (2026, 26000, 30000, 17000, 800, 31, 320, 1, 6, 8),
    (2023, 1200, 1000, -50, 1500, 3, 0, 0, 0, 0.5),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter

    out = Path(a.out).expanduser() if a.out else Path.cwd() / "企业指标.xlsx"
    if out.suffix.lower() != ".xlsx":
        out = out / "企业指标.xlsx"
    out = hk.new_path(out)

    wb = Workbook()
    ws = wb.active
    ws.title = "企业指标"
    ws["A1"] = "企业指标表（示例，数字是编的；金额单位万元）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["年度", "营业收入", "总收入", "高新技术产品收入", "研发费用", "科技人员数",
            "职工总数", "I类知识产权数", "II类知识产权数", "成立年限"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = _fill("DCE6F1")
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    for i, r in enumerate(SAMPLE_ROWS, 4):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([8, 12, 10, 16, 11, 12, 10, 14, 14, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A4"

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    lines = [
        "金额单位都是万元，人员按人，知识产权按项。",
        "2024 年：五项全达标 → 符合基本条件。",
        "2025 年：营收 4600 万落在 ≤5000 万档（要求 5%），研发 4.89%、科技人员 9.6% 两项临界 → 补强后可报。",
        "2026 年第 1 行：研发 2.80% 临界，高新收入 53.57%、知识产权 3 项不达标 → 暂不符合。",
        "2026 年第 2 行：同一认定年度重复出现（故意留的），高新 56.67%、科技人员 9.69% 两项临界。",
        "2023 年第 5 行：故意留问题——高新收入是负数、研发费用超营业收入、职工总数为 0、"
        "营业收入大于总收入（收入档不匹配）、成立 0.5 年。",
        "跑 assess 企业指标.xlsx 看三份表；跑 check 企业指标.xlsx 只看问题。",
    ]
    for i, t in enumerate(lines, 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 96

    wb.save(str(out))
    print(f"已存：{out}（企业指标 5 行 + 说明）")
    print("故意留的：年度重复 1 处、负数 1 个、研发费超收入 1 行、职工总数 0 1 行、"
          "营业收入大于总收入 1 行、临界项若干。")
    print("\n接着跑：assess 企业指标.xlsx　（出指标自查表、差距清单、结论）")
    print("　　　　check 企业指标.xlsx　（只体检问题）")
    print("　　　　check　（内置例子自检）")
    return 0


# ---------- doctor ----------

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
    p = argparse.ArgumentParser(prog="gaoqi.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = doctor

    c = s.add_parser("assess", help="出指标自查表、差距清单、结论三份 Excel")
    c.add_argument("file", help="企业指标表（xlsx/csv）")
    c.add_argument("--sheet", help="指标表在 Excel 的第几张表")
    c.add_argument("--ip-rule", default=f"{IP_I_MIN},{IP_II_MIN}",
                   help="知识产权口径「I 类数,II 类数」，默认 1,5（I≥1 或 II≥5）")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件=内置例子自检；带文件=体检指标表")
    c.add_argument("file", nargs="?", help="企业指标表（不给就跑内置自检）")
    c.add_argument("--sheet", help="指标表在 Excel 的第几张表")
    c.add_argument("--ip-rule", default=f"{IP_I_MIN},{IP_II_MIN}",
                   help="知识产权口径「I 类数,II 类数」，默认 1,5")

    c = s.add_parser("sample", help="造示例：企业指标 5 行，含临界、不达标、数据问题")
    c.add_argument("--out", help="存成哪个文件或哪个目录")
    return hk.run(p, {"assess": cmd_assess, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
