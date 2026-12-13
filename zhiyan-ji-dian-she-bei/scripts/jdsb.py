"""机电设备材料选型：读需求清单（设备类别、参数要求、数量、必须满足）和候选设备
（类别、品牌、型号、参数、单价、能耗、年运行小时、电价、质保、交期、安装费），
按 键≥值 / 键≤值 / 键=值 逐项判满足、硬性不满足淘汰，算满足度和全生命周期成本
（采购 + 安装 + 能耗 + 维保），按类别排序给推荐；查参数缺失、单价为负、交期超期、
重复型号、数量为 0；出选型对比表、造价汇总、推荐清单三份 Excel。
全部在本机算，不联网、不调模型、不上传数据。"""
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

DISCLAIM = ("选型只按需求表和候选表上的参数、价格算：全生命周期成本不含残值、大修和停机损失，"
            "参数以厂家样本和检测报告为准。")

Q2 = Decimal("0.01")

# ---------- 表头 ----------

REQ_COLS = {
    "cat": ("设备类别", "类别", "设备类型", "系统", "专业", "分项", "设备名称"),
    "param": ("参数要求", "技术参数", "参数", "技术要求", "规格要求", "性能要求", "要求"),
    "qty": ("数量", "需求数量", "台数", "套数", "需要数量"),
    "hard": ("必须满足", "是否必须", "硬性要求", "强制性", "关键参数", "是否硬性", "必须"),
}
CAND_COLS = {
    "cat": ("设备类别", "类别", "设备类型", "对应类别", "系统"),
    "brand": ("品牌", "厂家", "厂商", "制造商", "生产厂家"),
    "model": ("型号", "规格型号", "产品型号", "设备型号", "型号规格"),
    "param": ("参数", "技术参数", "参数值", "规格参数", "性能参数"),
    "price": ("单价", "价格", "含税单价", "设备单价"),
    "energy": ("能耗", "功率", "额定功率", "功耗", "能耗功率", "功率kw"),
    "hours": ("年运行小时", "年运行时间", "运行小时", "年工时", "年运行小时数", "年使用小时"),
    "elec": ("电价", "电费单价", "电度电价", "电价元"),
    "warranty": ("质保年", "质保", "质保年限", "保修年", "保修年限", "质保期"),
    "lead": ("交期天", "交期", "交货期", "交货天数", "供货周期", "交期（天）"),
    "install": ("安装费", "安装费用", "安装调试费", "安装"),
}
REQ_ORDER = ["cat", "param", "qty", "hard"]
CAND_ORDER = ["cat", "brand", "model", "param", "price", "energy", "hours", "elec",
              "warranty", "lead", "install"]
REQ_CN = {"cat": "设备类别", "param": "参数要求", "qty": "数量", "hard": "必须满足"}
CAND_CN = {"cat": "设备类别", "brand": "品牌", "model": "型号", "param": "参数", "price": "单价",
           "energy": "能耗kW", "hours": "年运行小时", "elec": "电价", "warranty": "质保年",
           "lead": "交期天", "install": "安装费"}

HARD_YES = ("是", "必须", "必须满足", "硬性", "强制", "强制性", "y", "yes", "true", "1", "√", "对")
HARD_NO = ("否", "不必", "不必须", "软性", "参考", "加分", "n", "no", "false", "0", "×", "不")

SEP_RE = re.compile(r"[;；,，、\n\r]+")
PARAM_RE = re.compile(
    r"^\s*(?P<k>[^≥≤＞＜＝=<>!：:]+?)\s*"
    r"(?P<op>≥|≤|≧|≦|>=|<=|＞=|＜=|=>|=<|==|=|＞|＜|>|<|：|:)\s*(?P<v>.+?)\s*$")
VAL_RE = re.compile(r"^\s*(?P<prefix>[A-Za-z一-鿿]*)\s*(?P<num>-?\d+(?:\.\d+)?)\s*(?P<tail>.*?)\s*$")
OP_CN = {">=": "≥", "<=": "≤", "=": "="}


def norm(h):
    s = str(h if h is not None else "").replace("　", " ").strip().lower()
    s = re.sub(r"[\s ]+", "", s)
    s = re.sub(r"[（(][^）)]*[）)]", "", s)
    return s.replace("：", "").replace(":", "").replace("%", "").replace("％", "")


def norm_key(k):
    return re.sub(r"[\s　()（）]", "", str(k or "")).lower()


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


def score_req(cols):
    if "cat" not in cols or "param" not in cols:
        return -1
    return len(cols) + (2 if "qty" in cols else 0) + (2 if "hard" in cols else 0)


def score_cand(cols):
    if not all(k in cols for k in ("brand", "model", "param", "price")):
        return -1
    return len(cols) * 2 + (2 if "cat" in cols else 0)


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


# ---------- 数字、参数 ----------

def parse_num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float, Decimal)):
        return Decimal(str(v))
    s = str(v).strip().replace("，", "").replace(",", "").replace(" ", "")
    if not s:
        return None
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    return Decimal(m.group(0)) if m else None


def q(x):
    return Decimal(x).quantize(Q2, rounding=ROUND_HALF_UP)


def money(x):
    return f"{q(x):,.2f}"


def pct(x):
    return f"{float(x) * 100:.1f}%"


def parse_params(text):
    """「功率≥7.5kW;防护≥IP54」→ [{'key','op','value','raw'}]"""
    out = []
    for tok in SEP_RE.split(str(text or "")):
        tok = tok.strip()
        if not tok:
            continue
        m = PARAM_RE.match(tok)
        if not m:
            out.append({"key": tok, "op": "=", "value": "", "raw": tok})
            continue
        op = m.group("op")
        if op in ("≥", "≧", ">=", "＞=", "=>", "＞", ">"):
            op = ">="
        elif op in ("≤", "≦", "<=", "＜=", "=<", "＜", "<"):
            op = "<="
        else:
            op = "="
        out.append({"key": m.group("k").strip(), "op": op, "value": m.group("v").strip(),
                    "raw": tok})
    return out


def cand_params(text):
    """候选的参数：{归一化键: (原键, 值, 运算符)}"""
    out = {}
    for p in parse_params(text):
        out[norm_key(p["key"])] = (p["key"], p["value"], p["op"])
    return out


def looks_hard(v):
    """必须满足这一列：空着按硬性；写否/参考/加分才算软性"""
    if v is None or str(v).strip() == "":
        return True
    s = norm(v)
    if s in HARD_YES:
        return True
    return s not in HARD_NO


def cmp_vals(op, need, cand):
    a, b = str(need).strip(), str(cand).strip()
    ma, mb = VAL_RE.match(a), VAL_RE.match(b)
    if ma and mb and ma["prefix"].lower() == mb["prefix"].lower():
        x, y = Decimal(ma["num"]), Decimal(mb["num"])
    else:
        x, y = a.lower(), b.lower()
    if op == ">=":
        return y >= x
    if op == "<=":
        return y <= x
    return y == x


# ---------- 解析 ----------

def parse_demands(rows, hrow, cols):
    out = []
    for i, r in enumerate(rows[hrow + 1:], hrow + 2):
        def g(role):
            j = cols.get(role)
            return r[j] if j is not None and j < len(r) else None

        cat = str(g("cat") or "").strip()
        raw = g("param")
        if not cat and raw in (None, ""):
            continue
        out.append({"row": i, "cat": cat, "raw": str(raw or "").strip(),
                    "reqs": parse_params(raw), "qty_raw": g("qty"),
                    "qty": parse_num(g("qty")), "hard_raw": g("hard"),
                    "hard": looks_hard(g("hard"))})
    return out


def parse_cands(rows, hrow, cols):
    out = []
    for i, r in enumerate(rows[hrow + 1:], hrow + 2):
        def g(role):
            j = cols.get(role)
            return r[j] if j is not None and j < len(r) else None

        brand = str(g("brand") or "").strip()
        model = str(g("model") or "").strip()
        raw = g("param")
        if not brand and not model and raw in (None, ""):
            continue
        out.append({
            "row": i, "cat": str(g("cat") or "").strip(), "brand": brand, "model": model,
            "raw": str(raw or "").strip(), "params": cand_params(raw),
            "price": parse_num(g("price")), "energy": parse_num(g("energy")),
            "hours": parse_num(g("hours")), "elec": parse_num(g("elec")),
            "warranty": parse_num(g("warranty")), "lead": parse_num(g("lead")),
            "install": parse_num(g("install")),
        })
    return out


# ---------- 计算 ----------

def evaluate(dem, cand, opt):
    """单个候选对一个需求：逐项判满足，算满足度和全生命周期成本"""
    missing, fail, soft_fail = [], [], []
    ok = 0
    for req in dem["reqs"]:
        hit = cand["params"].get(norm_key(req["key"]))
        if hit is None:
            for ck, cv in cand["params"].items():
                if ck and (ck in norm_key(req["key"]) or norm_key(req["key"]) in ck):
                    hit = cv
                    break
        if hit is None or hit[1] == "":
            missing.append(req)
            continue
        if cmp_vals(req["op"], req["value"], hit[1]):
            ok += 1
        elif dem["hard"]:
            fail.append((req, hit[1]))
        else:
            soft_fail.append((req, hit[1]))
    n = len(dem["reqs"])
    rate = (Decimal(ok) / Decimal(n)) if n else Decimal("0")
    qty = dem["qty"] if dem["qty"] is not None else Decimal("1")
    price = cand["price"] if cand["price"] is not None else Decimal("0")
    purchase = q(price * qty)
    install = q(cand["install"] if cand["install"] is not None else Decimal("0"))
    energy = q((cand["energy"] or Decimal("0")) * (cand["hours"] or Decimal("0"))
               * (cand["elec"] or Decimal("0")) * opt["years"])
    maint = q(opt["maint_rate"] * price * opt["years"])
    total = q(purchase + install + energy + maint)
    return {"ok": ok, "n": n, "rate": rate, "missing": missing, "fail": fail,
            "soft_fail": soft_fail, "qty": qty, "purchase": purchase, "install": install,
            "energy": energy, "maint": maint, "total": total,
            "eliminated": bool(fail or (missing and dem["hard"]))}


def analyze(demands, cands, opt):
    issues = []
    cur = {"src": "需求"}

    def add(lv, row, who, what, fix):
        issues.append({"lv": lv, "row": row, "who": who, "what": what, "fix": fix,
                       "src": cur["src"]})

    # 需求侧检查
    for d in demands:
        who = d["cat"] or "（没写类别）"
        if not d["cat"]:
            add("✘", d["row"], who, "设备类别是空的", "补上类别，候选设备按类别对号入座")
        if not d["reqs"]:
            add("✘", d["row"], who, "参数要求是空的", "写成「功率≥7.5kW;防护≥IP54」")
        if d["qty"] is None:
            add("⚠", d["row"], who, f"数量「{d['qty_raw']}」认不出，按 1 算",
                "数量写数字（台、套）")
        elif d["qty"] == 0:
            add("⚠", d["row"], who, "需求数量是 0", "确认这行还要不要；造价按 0 台算")
        elif d["qty"] < 0:
            add("✘", d["row"], who, f"需求数量是负数（{d['qty']}）", "改成正数")
    # 候选侧检查
    cur["src"] = "候选"
    seen_model = {}
    for c in cands:
        who = f"{c['brand']} {c['model']}".strip() or "（没写品牌型号）"
        if c["price"] is None:
            add("✘", c["row"], who, "单价认不出", "单价写数字")
        elif c["price"] < 0:
            add("✘", c["row"], who, f"单价是负数（{c['price']}）", "核对报价单，单价不能为负")
        if c["lead"] is not None and c["lead"] > opt["max_lead"]:
            add("⚠", c["row"], who, f"交期 {int(c['lead'])} 天，超过 {int(opt['max_lead'])} 天",
                "确认能不能赶工期；赶不上就换型号或加急")
        key = norm(c["model"])
        if key and key in seen_model:
            add("⚠", c["row"], who, f"型号 {c['model']} 和上面重复",
                f"和第 {seen_model[key]} 行同型号：确认是不是同一台设备的两个报价")
        else:
            seen_model.setdefault(key, c["row"])
        if not c["model"]:
            add("✘", c["row"], who, "型号是空的", "补上型号，报价、比价、订货都要用")
        if not c["params"]:
            add("✘", c["row"], who, "参数是空的", "按「功率=11kW;防护=IP55」写全")

    # 归类：候选没写类别时，只有一个需求就跟着走
    for c in cands:
        if not c["cat"] and len(demands) == 1:
            c["cat"] = demands[0]["cat"]
        elif not c["cat"]:
            add("⚠", c["row"], f"{c['brand']} {c['model']}".strip(), "候选设备没写设备类别",
                "补上类别，或者候选表只留一个类别")

    groups = {}
    cur["src"] = "需求"
    for d in demands:
        key = norm(d["cat"])
        groups.setdefault(key, {"cat": d["cat"] or "（没写类别）", "dem": d, "cands": []})
    cur["src"] = "候选"
    for c in cands:
        g = groups.get(norm(c["cat"]))
        if g is None:
            add("·", c["row"], f"{c['brand']} {c['model']}".strip(),
                f"设备类别「{c['cat']}」在需求清单里没有", "核对类别写法，别写成两个名字")
            continue
        e = evaluate(g["dem"], c, opt)
        row = {**c, **e}
        g["cands"].append(row)
        if e["missing"]:
            add("✘", c["row"], f"{c['brand']} {c['model']}".strip(),
                "参数缺失：" + "、".join(f"{m['key']}=?" for m in e["missing"]),
                "候选参数里补上这几项，不然判不了能不能用")
        if e["fail"]:
            add("⚠", c["row"], f"{c['brand']} {c['model']}".strip(),
                "硬性参数不满足，已淘汰：" + "；".join(
                    f"{f['key']} 要求 {OP_CN[f['op']]}{f['value']}，候选是 {v}"
                    for f, v in e["fail"]),
                "换个型号，或者让需求方确认这条能不能放宽")
        if e["soft_fail"]:
            add("·", c["row"], f"{c['brand']} {c['model']}".strip(),
                "参考参数不满足（不淘汰）：" + "；".join(
                    f"{f['key']} 要求 {OP_CN[f['op']]}{f['value']}，候选是 {v}"
                    for f, v in e["soft_fail"]),
                "参考项只扣满足度，不影响能不能用")

    groups_out = []
    for g in groups.values():
        ranked = [c for c in g["cands"]
                  if not c["eliminated"] and c["price"] is not None and c["price"] >= 0]
        ranked.sort(key=lambda c: (-c["rate"], c["total"]))
        for i, c in enumerate(ranked, 1):
            c["rank"] = i
        g["ranked"] = ranked
        g["best"] = ranked[0] if ranked else None
        g["elim"] = sum(1 for c in g["cands"] if c["eliminated"])
        g["n"] = len(g["cands"])
        if not g["cands"]:
            cur["src"] = "需求"
            add("⚠", g["dem"]["row"], g["cat"], "这个类别一个候选设备都没有",
                "补候选表，或者确认这类是不是甲方甲供")
            cur["src"] = "候选"
        groups_out.append(g)
    groups_out.sort(key=lambda g: (-(g["best"]["total"] if g["best"] else Decimal("0")), g["cat"]))

    order = {"需求": 0, "候选": 1}
    lv = {"✘": 0, "⚠": 1, "·": 2}
    issues.sort(key=lambda x: (order.get(x.get("src"), 9), x["row"], lv[x["lv"]]))
    return {"groups": groups_out, "issues": issues, "opt": opt,
            "n_dem": len(demands), "n_cand": len(cands),
            "n_elim": sum(1 for g in groups_out for c in g["cands"] if c["eliminated"])}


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
    print("\n问题：")
    for it in issues:
        print(f"  {it['lv']} {it.get('src', '')}第 {it['row']} 行 {it['who']}：{it['what']}")
        print(f"      → {it['fix']}")


def reason(g):
    best = g["best"]
    if not best:
        return "没有可推荐的：候选要么硬性参数不满足，要么单价有问题"
    rest = [c for c in g["ranked"][1:]]
    txt = f"满足度 {pct(best['rate'])}"
    if rest:
        d = best["total"] - rest[0]["total"]
        if d <= 0:
            txt += f"，全生命周期成本比第二名（{rest[0]['brand']} {rest[0]['model']}）低 {money(-d)} 元"
        else:
            txt += f"，满足度最高（第二名 {rest[0]['brand']} {rest[0]['model']} 成本更低，但满足度只有 {pct(rest[0]['rate'])}）"
    else:
        txt += "，是唯一满足硬性要求的候选"
    return txt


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


def build_compare(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter

    st = styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "对比明细"
    head = ["序号", "类别", "品牌", "型号", "满足度", "满足项", "要求项", "是否淘汰", "淘汰原因",
            "单价（元）", "数量", "采购费", "安装费", "能耗费", "维保费", "全生命周期成本",
            "交期（天）", "质保（年）", "备注"]
    ws.append([f"机电设备选型对比（{res['n_cand']} 个候选，{res['n_dem']} 类需求；"
               f"年数 {int(res['opt']['years'])}，维保 {pct(res['opt']['maint_rate'])}/年）"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _head(ws, 3, head, st)
    r = 4
    n = 0
    for g in res["groups"]:
        for c in g["cands"]:
            n += 1
            why = "；".join(f"{f['key']} 要 {OP_CN[f['op']]}{f['value']}，候选 {v}"
                           for f, v in c["fail"])
            if not why and c["missing"] and g["dem"]["hard"]:
                why = "缺 " + "、".join(m["key"] for m in c["missing"])
            ws.append([n, g["cat"], c["brand"], c["model"], float(c["rate"]), c["ok"], c["n"],
                       "是" if c["eliminated"] else "否", why,
                       float(c["price"]) if c["price"] is not None else "",
                       float(c["qty"]), float(c["purchase"]), float(c["install"]),
                       float(c["energy"]), float(c["maint"]), float(c["total"]),
                       int(c["lead"]) if c["lead"] is not None else "",
                       int(c["warranty"]) if c["warranty"] is not None else "",
                       "；".join(x for x in [
                           f"缺参数 {'、'.join(m['key'] for m in c['missing'])}" if c["missing"] else "",
                           "参数不全" if not c["params"] else "",
                           "单价异常" if (c["price"] is None or c["price"] < 0) else "",
                       ] if x)])
            for j in (5,):
                ws.cell(r, j).number_format = "0.0%"
            for j in (10, 12, 13, 14, 15, 16):
                ws.cell(r, j).number_format = "#,##0.00"
            for j in range(1, len(head) + 1):
                ws.cell(r, j).border = st["box"]
            ws.cell(r, 19).alignment = st["top"]
            fill = st["red"] if c["eliminated"] else (
                st["green"] if (g["best"] is c) else None)
            if fill:
                for j in range(1, len(head) + 1):
                    ws.cell(r, j).fill = fill
            r += 1
    for j, w in enumerate([6, 12, 12, 12, 9, 8, 8, 9, 30, 12, 7, 12, 10, 12, 10, 15, 9, 9, 24], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "D4"

    ws2 = wb.create_sheet("类别排名")
    head2 = ["类别", "排名", "品牌", "型号", "满足度", "全生命周期成本", "比最优多", "结论"]
    ws2.append(head2)
    _head(ws2, 1, head2, st)
    r = 2
    for g in res["groups"]:
        best = g["best"]
        for c in g["ranked"]:
            ws2.cell(r, 1, g["cat"])
            ws2.cell(r, 2, c["rank"])
            ws2.cell(r, 3, c["brand"])
            ws2.cell(r, 4, c["model"])
            ws2.cell(r, 5, float(c["rate"])).number_format = "0.0%"
            ws2.cell(r, 6, float(c["total"])).number_format = "#,##0.00"
            ws2.cell(r, 7, float(c["total"] - best["total"])).number_format = "#,##0.00"
            ws2.cell(r, 8, "推荐" if c is best else "备选")
            for j in range(1, 9):
                ws2.cell(r, j).border = st["box"]
                if c is best:
                    ws2.cell(r, j).fill = st["green"]
            r += 1
        if not g["ranked"]:
            ws2.cell(r, 1, g["cat"])
            ws2.cell(r, 2, "—")
            ws2.cell(r, 8, "没有合格候选")
            for j in range(1, 9):
                ws2.cell(r, j).border = st["box"]
            r += 1
    for j, w in enumerate([14, 7, 14, 14, 9, 16, 13, 14], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("口径说明")
    ws3["A1"] = "这份对比怎么算的"
    ws3["A1"].font = Font(bold=True, size=12)
    opt = res["opt"]
    notes = [
        ("参数要求", "写成「功率≥7.5kW;防护≥IP54;材质=不锈钢」，分号隔开；> 和 < 按 ≥、≤ 判"),
        ("比大小", "带数字的值按数字比（7.5kW、IP54 取 54），纯文字按文字相等比；单位要统一，脚本不换算"),
        ("满足度", "满足项 ÷ 要求项；参考项（必须满足=否）不满足只扣分，不淘汰"),
        ("硬性淘汰", "必须满足=是 的参数不满足，或候选缺这项参数，直接淘汰、不进排名"),
        ("排序", "满足度高的在前，同分比全生命周期成本，低的在前"),
        ("采购费", "单价 × 数量（数量取需求清单）"),
        ("安装费", "候选表里的安装费，整项一次计入，不乘数量"),
        ("能耗费", f"能耗 × 年运行小时 × 电价 × {int(opt['years'])} 年（--years）"),
        ("维保费", f"单价 × {pct(opt['maint_rate'])} × {int(opt['years'])} 年（--maint-rate）"),
        ("全生命周期成本", "采购费 + 安装费 + 能耗费 + 维保费"),
        ("交期", f"超过 {int(opt['max_lead'])} 天（--max-lead）提醒，不一定淘汰"),
        ("口径", DISCLAIM),
    ]
    for i, (k, v) in enumerate(notes, 3):
        ws3.cell(i, 1, k).font = Font(bold=True)
        ws3.cell(i, 2, v)
        ws3.cell(i, 1).border = st["box"]
        ws3.cell(i, 2).border = st["box"]
        ws3.cell(i, 2).alignment = st["top"]
    ws3.column_dimensions["A"].width = 16
    ws3.column_dimensions["B"].width = 88

    wb.save(str(out))


def build_summary(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter

    st = styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "类别汇总"
    head = ["类别", "需求数量", "候选数", "淘汰数", "最高满足度", "最低全生命周期成本",
            "推荐品牌", "推荐型号", "备注"]
    ws.append(["按类别汇总"])
    ws["A1"].font = Font(bold=True, size=12)
    ws.append([meta["note"]])
    ws.append(head)
    _head(ws, 3, head, st)
    r = 4
    for g in res["groups"]:
        best = g["best"]
        ws.cell(r, 1, g["cat"])
        ws.cell(r, 2, float(g["dem"]["qty"]) if g["dem"]["qty"] is not None else "")
        ws.cell(r, 3, g["n"])
        ws.cell(r, 4, g["elim"])
        ws.cell(r, 5, float(best["rate"]) if best else 0).number_format = "0.0%"
        ws.cell(r, 6, float(best["total"]) if best else "").number_format = "#,##0.00"
        ws.cell(r, 7, best["brand"] if best else "—")
        ws.cell(r, 8, best["model"] if best else "—")
        ws.cell(r, 9, "" if best else "没有合格候选")
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = st["box"]
            if best:
                ws.cell(r, j).fill = st["green"]
        r += 1
    for j, w in enumerate([14, 10, 8, 8, 11, 18, 14, 14, 22], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("费用构成")
    head2 = ["类别", "品牌", "型号", "采购费", "安装费", "能耗费", "维保费", "合计", "能耗占比"]
    ws2.append(head2)
    _head(ws2, 1, head2, st)
    r = 2
    for g in res["groups"]:
        for c in g["cands"]:
            if c["eliminated"]:
                continue
            ws2.cell(r, 1, g["cat"])
            ws2.cell(r, 2, c["brand"])
            ws2.cell(r, 3, c["model"])
            for j, v in zip((4, 5, 6, 7, 8),
                            (c["purchase"], c["install"], c["energy"], c["maint"], c["total"])):
                ws2.cell(r, j, float(v)).number_format = "#,##0.00"
            ws2.cell(r, 9, float(c["energy"] / c["total"]) if c["total"] else 0).number_format = "0.0%"
            for j in range(1, len(head2) + 1):
                ws2.cell(r, j).border = st["box"]
            r += 1
    for j, w in enumerate([14, 14, 14, 13, 11, 13, 11, 15, 10], 1):
        ws2.column_dimensions[get_column_letter(j)].width = w

    ws3 = wb.create_sheet("参数")
    head3 = ["参数", "值", "说明"]
    ws3.append(head3)
    _head(ws3, 1, head3, st)
    opt = res["opt"]
    for i, (k, v, d, f) in enumerate([
        ("计算年数", float(opt["years"]), "--years，能耗和维保按几年算", "0"),
        ("维保率", float(opt["maint_rate"]), "--maint-rate，每年按单价的比例", "0.00%"),
        ("交期上限", float(opt["max_lead"]), "--max-lead，超过就提醒（天）", "0"),
    ], 2):
        ws3.cell(i, 1, k)
        ws3.cell(i, 2, v)
        ws3.cell(i, 2).number_format = f
        ws3.cell(i, 3, d)
        for j in range(1, 4):
            ws3.cell(i, j).border = st["box"]
    ws3.column_dimensions["A"].width = 12
    ws3.column_dimensions["B"].width = 12
    ws3.column_dimensions["C"].width = 44

    wb.save(str(out))


def build_recommend(out, res, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter

    st = styles()
    wb = Workbook()
    ws = wb.active
    ws.title = "推荐清单"
    ws["A1"] = "机电设备推荐清单"
    ws["A1"].font = Font(bold=True, size=14)
    ws.merge_cells("A1:K1")
    ws["A1"].alignment = Alignment(horizontal="center")
    ws["A2"] = meta["note"]
    ws.merge_cells("A2:K2")
    ws["A2"].alignment = st["top"]

    head = ["序号", "类别", "推荐品牌", "型号", "满足度", "单价（元）", "数量", "采购费",
            "能耗费（全周期）", "全生命周期成本", "推荐理由"]
    for j, h in enumerate(head, 1):
        c = ws.cell(4, j, h)
        c.font = Font(bold=True)
        c.fill = st["head"]
        c.alignment = st["center"]
        c.border = st["box"]
    r = 5
    for i, g in enumerate(res["groups"], 1):
        best = g["best"]
        ws.cell(r, 1, i)
        ws.cell(r, 2, g["cat"])
        ws.cell(r, 3, best["brand"] if best else "—")
        ws.cell(r, 4, best["model"] if best else "—")
        ws.cell(r, 5, float(best["rate"]) if best else 0).number_format = "0.0%"
        ws.cell(r, 6, float(best["price"]) if best and best["price"] is not None else "").number_format = "#,##0.00"
        ws.cell(r, 7, float(best["qty"]) if best else "")
        ws.cell(r, 8, float(best["purchase"]) if best else "").number_format = "#,##0.00"
        ws.cell(r, 9, float(best["energy"]) if best else "").number_format = "#,##0.00"
        ws.cell(r, 10, float(best["total"]) if best else "").number_format = "#,##0.00"
        ws.cell(r, 11, reason(g))
        ws.cell(r, 11).alignment = st["top"]
        for j in range(1, len(head) + 1):
            ws.cell(r, j).border = st["box"]
            ws.cell(r, j).fill = st["green"] if best else st["red"]
        r += 1

    r += 1
    ws.cell(r, 1, "备选（同一类别里排名靠后的）").font = Font(bold=True, size=12)
    r += 1
    head2 = ["类别", "排名", "品牌", "型号", "满足度", "全生命周期成本", "和推荐差", "备注"]
    for j, h in enumerate(head2, 1):
        c = ws.cell(r, j, h)
        c.font = Font(bold=True)
        c.fill = st["head"]
        c.alignment = st["center"]
        c.border = st["box"]
    r += 1
    for g in res["groups"]:
        best = g["best"]
        for c in g["ranked"][1:4]:
            ws.cell(r, 1, g["cat"])
            ws.cell(r, 2, c["rank"])
            ws.cell(r, 3, c["brand"])
            ws.cell(r, 4, c["model"])
            ws.cell(r, 5, float(c["rate"])).number_format = "0.0%"
            ws.cell(r, 6, float(c["total"])).number_format = "#,##0.00"
            ws.cell(r, 7, float(c["total"] - best["total"])).number_format = "#,##0.00"
            ws.cell(r, 8, "")
            for j in range(1, len(head2) + 1):
                ws.cell(r, j).border = st["box"]
            r += 1

    r += 2
    ws.cell(r, 1, "说明").font = Font(bold=True, size=12)
    r += 1
    for t in [
        "1. 推荐按「满足度优先，同分比全生命周期成本」排，满足度低的即使便宜也不推荐。",
        f"2. 全生命周期成本 = 采购 + 安装 + {int(res['opt']['years'])} 年能耗 + 维保，不含残值和大修。",
        "3. 硬性参数不满足的候选已淘汰，不进推荐；参考参数不满足的只扣满足度。",
        "4. 最终型号要与厂家样本、检测报告核对，参数以厂家盖章资料为准。",
        DISCLAIM,
    ]:
        ws.cell(r, 1, t)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
        r += 1

    r += 2
    for j, t in enumerate(["选型", "审核", "批准", "甲方确认"], 1):
        ws.cell(r, j, t).font = Font(bold=True)
        ws.cell(r + 2, j, "签字：")
        ws.cell(r + 3, j, "日期：")
    for j, w in enumerate([16, 14, 14, 9, 12, 7, 12, 16, 18, 44], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    wb.save(str(out))


# ---------- 命令 ----------

def _dec_opt(name, raw, default, allow_zero=True):
    if raw is None:
        return default
    try:
        d = Decimal(str(raw).strip().replace("%", ""))
        if str(raw).strip().endswith("%"):
            d = d / 100
    except (InvalidOperation, ValueError):
        raise hk.UserError(f"--{name} 要写数字：{raw}")
    if d < 0 or (d == 0 and not allow_zero):
        raise hk.UserError(f"--{name} 要大于 0：{raw}")
    return d


def options(a):
    g = getattr
    return {
        "years": _dec_opt("years", g(a, "years", None), Decimal("5")),
        "maint_rate": _dec_opt("maint-rate", g(a, "maint_rate", None), Decimal("0.03")),
        "max_lead": _dec_opt("max-lead", g(a, "max_lead", None), Decimal("60")),
    }


def load_req(a):
    f = hk.need_file(a.demand, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, a.sheet)
    if a.sheet:
        name, rows = sheets[0]
    else:
        best = (-1, None)
        for nm, rows in sheets:
            _, _, sc = find_header(rows, REQ_COLS, REQ_ORDER, score_req)
            if sc > best[0]:
                best = (sc, (nm, rows))
        if best[0] < 0:
            raise hk.UserError("需求清单里没找到表头：要有「设备类别」「参数要求」两列")
        name, rows = best[1]
    hrow, cols, _ = find_header(rows, REQ_COLS, REQ_ORDER, score_req)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到需求表头：要有「设备类别」「参数要求」，"
                           "表头放在前几行，别合并单元格")
    return f, name, parse_demands(rows, hrow, cols), cols


def load_cand(a):
    f = hk.need_file(a.cand, ".xlsx", ".xlsm", ".csv")
    sheets = open_book(f, a.cand_sheet)
    if a.cand_sheet:
        name, rows = sheets[0]
    else:
        best = (-1, None)
        for nm, rows in sheets:
            _, _, sc = find_header(rows, CAND_COLS, CAND_ORDER, score_cand)
            if sc > best[0]:
                best = (sc, (nm, rows))
        if best[0] < 0:
            raise hk.UserError("候选设备表里没找到表头：要有「品牌」「型号」「参数」「单价」四列")
        name, rows = best[1]
    hrow, cols, _ = find_header(rows, CAND_COLS, CAND_ORDER, score_cand)
    if hrow is None:
        raise hk.UserError(f"「{name}」里没找到候选表头：要有「品牌」「型号」「参数」「单价」，"
                           "表头放在前几行，别合并单元格")
    return f, name, parse_cands(rows, hrow, cols), cols


def cmd_select(a):
    opt = options(a)
    f1, s1, demands, c1 = load_req(a)
    f2, s2, cands, c2 = load_cand(a)
    if not demands:
        raise hk.UserError(f"「{s1}」里只有表头，没有需求行；先跑 sample 看看表该怎么填")
    if not cands:
        raise hk.UserError(f"「{s2}」里只有表头，没有候选设备")
    res = analyze(demands, cands, opt)

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_dir.mkdir(parents=True, exist_ok=True)
    xls1 = hk.new_path(out_dir / "选型对比表.xlsx")
    xls2 = hk.new_path(out_dir / "造价汇总.xlsx")
    xls3 = hk.new_path(out_dir / "推荐清单.xlsx")
    meta = {"note": (f"需求：{f1.name}（工作表「{s1}」）；候选：{f2.name}（工作表「{s2}」）；"
                     f"按 {int(opt['years'])} 年算能耗和维保（维保 {pct(opt['maint_rate'])}/年），"
                     f"交期上限 {int(opt['max_lead'])} 天。{DISCLAIM}")}
    build_compare(xls1, res, meta)
    build_summary(xls2, res, meta)
    build_recommend(xls3, res, meta)

    print(f"读需求：{f1.name}（工作表「{s1}」）{res['n_dem']} 类")
    print("认出 " + str(len(c1)) + " 列：" + "、".join(REQ_CN[r] for r in REQ_ORDER if r in c1))
    print(f"读候选：{f2.name}（工作表「{s2}」）{res['n_cand']} 个")
    print("认出 " + str(len(c2)) + " 列：" + "、".join(CAND_CN[r] for r in CAND_ORDER if r in c2))

    print("\n一、按类别")
    for g in res["groups"]:
        qty = g["dem"]["qty"]
        print(f"\n【{g['cat']}】需求 {qty if qty is not None else '?'} 台/套，"
              f"候选 {g['n']} 个，淘汰 {g['elim']} 个")
        if not g["ranked"]:
            print("  没有合格候选：硬性参数都不满足或单价有问题，见问题清单。")
            continue
        print_table(["排名", "品牌", "型号", "满足度", "采购", "安装", "能耗", "维保", "全生命周期"],
                    [[c["rank"], c["brand"], c["model"], pct(c["rate"]), money(c["purchase"]),
                      money(c["install"]), money(c["energy"]), money(c["maint"]), money(c["total"])]
                     for c in g["ranked"][:4]])
        print(f"  推荐：{g['best']['brand']} {g['best']['model']}　{reason(g)}")

    if res["issues"]:
        print_issues(res["issues"])
    else:
        print("\n问题：没发现参数缺失、单价为负、交期超期、重复型号、数量为 0。")
    nbad = sum(1 for x in res["issues"] if x["lv"] == "✘")
    nwarn = sum(1 for x in res["issues"] if x["lv"] == "⚠")
    nrec = sum(1 for g in res["groups"] if g["best"])
    total = sum((g["best"]["total"] for g in res["groups"] if g["best"]), Decimal("0"))
    print(f"\n汇总：{len(res['groups'])} 类里 {nrec} 类选出推荐，推荐方案全生命周期合计 "
          f"{money(total)} 元；✘ {nbad} 条、⚠ {nwarn} 条")

    print("\n已生成：")
    print(f"  {xls1}")
    print("    对比明细（逐项满足度、淘汰原因、四项费用）+ 类别排名 + 口径说明")
    print(f"  {xls2}")
    print("    类别汇总（候选数、淘汰数、最优）+ 费用构成 + 参数")
    print(f"  {xls3}")
    print("    推荐清单（每类推荐 + 备选 + 签字栏）")
    print("\n改过表之后重新跑，同名文件不覆盖，会自动加 _2。")
    return 0


def cmd_check(a):
    if not a.demand:
        return check_self()
    opt = options(a)
    f1, s1, demands, c1 = load_req(a)
    if a.cand:
        f2, s2, cands, c2 = load_cand(a)
        res = analyze(demands, cands, opt)
        print(f"体检：需求 {f1.name}（工作表「{s1}」）{len(demands)} 类；"
              f"候选 {f2.name}（工作表「{s2}」）{len(cands)} 个")
        print("认出需求列：" + "、".join(REQ_CN[r] for r in REQ_ORDER if r in c1))
        print("认出候选列：" + "、".join(CAND_CN[r] for r in CAND_ORDER if r in c2))
        issues = res["issues"]
    else:
        issues = []
        seen = {}
        for d in demands:
            if not d["cat"]:
                issues.append({"lv": "✘", "row": d["row"], "who": "（没写类别）",
                               "what": "设备类别是空的", "fix": "补上类别"})
            if not d["reqs"]:
                issues.append({"lv": "✘", "row": d["row"], "who": d["cat"] or "（没写类别）",
                               "what": "参数要求是空的", "fix": "写成「功率≥7.5kW;防护≥IP54」"})
            if d["qty"] is None:
                issues.append({"lv": "⚠", "row": d["row"], "who": d["cat"] or "",
                               "what": f"数量「{d['qty_raw']}」认不出", "fix": "数量写数字"})
            elif d["qty"] == 0:
                issues.append({"lv": "⚠", "row": d["row"], "who": d["cat"] or "",
                               "what": "需求数量是 0", "fix": "确认这行还要不要"})
            seen_key = norm(d["cat"])
            if seen_key and seen_key in seen:
                issues.append({"lv": "⚠", "row": d["row"], "who": d["cat"],
                               "what": "同一设备类别在需求里出现了两次",
                               "fix": "合并成一个类别，或者改类别名"})
            seen.setdefault(seen_key, d["row"])
        res = None
        print(f"体检：需求 {f1.name}（工作表「{s1}」）{len(demands)} 类（没给候选表，只查需求侧）")
        print("认出需求列：" + "、".join(REQ_CN[r] for r in REQ_ORDER if r in c1))

    if issues:
        print_issues(issues)
    else:
        print("\n没发现问题。")
    nbad = sum(1 for x in issues if x["lv"] == "✘")
    nwarn = sum(1 for x in issues if x["lv"] == "⚠")
    line = f"\n汇总：✘ {nbad} 条、⚠ {nwarn} 条"
    if res is not None:
        line += f"；候选 {res['n_cand']} 个，淘汰 {res['n_elim']} 个"
    print(line)
    if nbad:
        print("先改 ✘ 的（参数缺失、单价为负、型号空）再看排名，不然推荐是错的。")
    elif res is None:
        print("需求侧没问题；把候选表也带上再跑一次，才查参数缺失、交期、重复型号。")
    elif nwarn:
        print("只有提醒项；下单前把交期超期、重复型号这几条核一遍。")
    print("体检不改文件，也不出 Excel；要出三份表跑 select。")
    return 0


def check_self():
    print("内置例子自检（机电设备选型）")
    fails = []

    def ok(cond, msg):
        print(("  ✔ " if cond else "  ✘ ") + msg)
        if not cond:
            fails.append(msg)

    opt = {"years": Decimal("5"), "maint_rate": Decimal("0.03"), "max_lead": Decimal("60")}

    def D(row, cat, param, qty, hard="是"):
        return {"row": row, "cat": cat, "raw": param, "reqs": parse_params(param),
                "qty_raw": qty, "qty": parse_num(qty), "hard_raw": hard, "hard": looks_hard(hard)}

    def C(row, cat, brand, model, param, price, energy, hours, elec, lead=30, install=800):
        return {"row": row, "cat": cat, "brand": brand, "model": model, "raw": param,
                "params": cand_params(param), "price": parse_num(price),
                "energy": parse_num(energy), "hours": parse_num(hours),
                "elec": parse_num(elec), "warranty": Decimal("2"),
                "lead": parse_num(lead), "install": parse_num(install)}

    print("\n例子 1：参数解析与比大小")
    ps = parse_params("功率≥7.5kW;防护≥IP54;噪音≤75dB;材质=不锈钢")
    ok(len(ps) == 4, f"分号切成 4 条（实际 {len(ps)}）")
    ok(ps[0]["key"] == "功率" and ps[0]["op"] == ">=" and ps[0]["value"] == "7.5kW",
       f"第一条：{ps[0]['key']} {OP_CN[ps[0]['op']]}{ps[0]['value']}")
    ok(ps[2]["op"] == "<=", "「噪音≤75dB」认成 ≤")
    ok(ps[3]["op"] == "=", "「材质=不锈钢」认成 =")
    ok(cmp_vals(">=", "7.5kW", "11kW") is True, "11kW ≥ 7.5kW")
    ok(cmp_vals(">=", "IP54", "IP55") is True, "IP55 ≥ IP54")
    ok(cmp_vals("<=", "75dB", "72dB") is True, "72dB ≤ 75dB")
    ok(cmp_vals(">=", "7.5kW", "5.5kW") is False, "5.5kW 不满足 ≥ 7.5kW")
    ok(cmp_vals("=", "不锈钢", "碳钢") is False, "材质 碳钢 ≠ 不锈钢")

    print("\n例子 2：3 个候选，1 个硬性淘汰，1 个便宜但参数低")
    dem = D(2, "离心泵", "功率≥7.5kW;防护≥IP54", 2, "是")
    c1 = C(3, "离心泵", "甲牌", "A-11", "功率=11kW;防护=IP55", 8000, 11, 4000, "0.6", install=1000)
    c2 = C(4, "离心泵", "乙牌", "B-7.5", "功率=7.5kW;防护=IP54", 7000, 7.5, 4000, "0.6", install=800)
    c3 = C(5, "离心泵", "丙牌", "C-5.5", "功率=5.5kW;防护=IP65", 6000, 5.5, 4000, "0.6", install=500)
    res = analyze([dem], [c1, c2, c3], opt)
    g = res["groups"][0]
    e1, e2, e3 = [x for x in g["cands"] if x["model"] in ("A-11", "B-7.5", "C-5.5")]
    ok(e1["rate"] == Decimal("1"), f"A 满足度 = 2/2 = 100%（实际 {pct(e1['rate'])}）")
    ok(e2["rate"] == Decimal("1"), "B 满足度 = 2/2 = 100%")
    ok(e3["eliminated"] and any("功率" in f["key"] for f, _ in e3["fail"]),
       "C 功率 5.5 < 7.5，硬性淘汰")
    ok(e2["total"] == Decimal("105850.00"),
       "B 全生命周期 = 7000×2 + 800 + 7.5×4000×0.6×5 + 7000×3%×5 = 105,850.00"
       f"（实际 {e2['total']}）")
    ok(e1["total"] == Decimal("150200.00"),
       "A 全生命周期 = 8000×2 + 1000 + 11×4000×0.6×5 + 8000×3%×5 = 150,200.00"
       f"（实际 {e1['total']}）")
    ok(g["best"] is e2, f"推荐满足度一样、成本更低的 B（实际 {g['best']['model']}）")
    ok(len(g["ranked"]) == 2, f"淘汰 1 个，只剩 2 个进排名（实际 {len(g['ranked'])}）")

    print("\n例子 3：参数缺失、参考项不满足、单价为负")
    dem2 = D(2, "控制柜", "防护≥IP54", 1, "否")
    c4 = C(3, "控制柜", "丁牌", "D-1", "防护=IP44", 3600, 0.5, 800, "0.6", install=300)
    c5 = C(4, "控制柜", "戊牌", "E-1", "功率=1kW", 4500, 0.5, 800, "0.6", install=350)
    c6 = C(5, "控制柜", "己牌", "F-1", "防护=IP54", -100, 0.5, 800, "0.6", install=0)
    res2 = analyze([dem2], [c4, c5, c6], opt)
    g2 = res2["groups"][0]
    e4 = [x for x in g2["cands"] if x["model"] == "D-1"][0]
    e5 = [x for x in g2["cands"] if x["model"] == "E-1"][0]
    ok(e4["rate"] == Decimal("0") and not e4["eliminated"],
       "参考项不满足只扣满足度，不淘汰（D 满足度 0，仍在排名里）")
    ok(bool(e5["missing"]), "E 缺「防护」参数，报参数缺失")
    what = "；".join(x["what"] for x in res2["issues"])
    ok("参数缺失" in what, "缺参数进问题清单")
    ok(any("单价是负数" in x["what"] for x in res2["issues"]), "单价为负进问题清单")
    ok(g2["best"] is e4, "F 单价为负被排除后，满足度最高的 D 被推荐")

    print("\n例子 4：数量 0、交期超 60 天、重复型号")
    dem3 = D(2, "风机", "风量≥5000m³/h", 0, "是")
    c7 = C(3, "风机", "庚牌", "G-1", "风量=5200m³/h", 2900, 1.1, 2000, "0.65", lead=75)
    c8 = C(4, "风机", "辛牌", "G-1", "风量=5600m³/h", 3100, 1.1, 2000, "0.65")
    res3 = analyze([dem3], [c7, c8], opt)
    what3 = "；".join(x["what"] for x in res3["issues"])
    ok("需求数量是 0" in what3, "数量 0 进问题清单")
    ok("交期 75 天，超过 60 天" in what3, "交期超 60 天进问题清单")
    ok("和上面重复" in what3, "重复型号（G-1 出现两次）进问题清单")

    print("\n" + ("全部通过：参数解析、比大小、淘汰、满足度、全生命周期都对。" if not fails
                  else f"有 {len(fails)} 项不对，先修。"))
    return 0 if not fails else 2


SAMPLE_REQ = [
    ("离心泵", "功率≥7.5kW;防护≥IP54;流量≥50m³/h", 2, "是"),
    ("风机", "风量≥5000m³/h;噪音≤75dB", 3, "是"),
    ("控制柜", "防护≥IP54", 1, "否"),
    ("阀门", "材质=不锈钢", 0, "是"),
]

SAMPLE_CAND = [
    ("离心泵", "凯泉", "KQ-150", "功率=11kW;防护=IP55;流量=60m³/h", 8600, 11, 4000, 0.65, 2, 30, 1200),
    ("离心泵", "南方泵业", "NF-80", "功率=7.5kW;防护=IP54;流量=52m³/h", 7200, 7.5, 4000, 0.65, 2, 25, 1000),
    ("离心泵", "格兰富", "GF-65", "功率=5.5kW;防护=IP65;流量=48m³/h", 9800, 5.5, 4000, 0.65, 3, 20, 1500),
    ("离心泵", "威乐", "WL-200", "功率=15kW;防护=IP54;流量=80m³/h", 12800, 15, 4000, 0.65, 2, 45, 1800),
    ("离心泵", "上海熊猫", "XM-100", "功率=7.5kW;流量=55m³/h", 9000, 7.5, 4000, 0.65, 2, 75, 1200),
    ("风机", "绿岛风", "LD-500", "风量=6000m³/h;噪音=72dB", 3200, 1.5, 2000, 0.65, 2, 20, 600),
    ("风机", "上风", "SF-400", "风量=4800m³/h;噪音=70dB", 2600, 1.1, 2000, 0.65, 2, 20, 500),
    ("风机", "京风", "JF-450", "风量=5200m³/h;噪音=70dB", 2900, 1.1, 2000, 0.65, 2, 55, 550),
    ("风机", "京风", "SF-400", "风量=5600m³/h;噪音=68dB", 3100, 1.1, 2000, 0.65, 2, 30, 500),
    ("控制柜", "正泰", "ZT-G1", "防护=IP54", 4500, 0.5, 800, 0.65, 2, 25, 350),
    ("控制柜", "德力西", "DLX-G1", "防护=IP44", 3600, 0.5, 800, 0.65, 2, 20, 300),
    ("阀门", "沪工", "HG-100", "材质=不锈钢", -500, 0, 0, 0.65, 2, 15, 0),
    ("阀门", "远大", "YD-100", "材质=碳钢", 800, 0, 0, 0.65, 2, 18, 0),
]


def cmd_sample(a):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    out_dir = Path(a.out_dir).expanduser() if a.out_dir else Path.cwd()
    out_dir.mkdir(parents=True, exist_ok=True)
    f1 = hk.new_path(out_dir / "需求清单.xlsx")
    f2 = hk.new_path(out_dir / "候选设备.xlsx")
    head_fill = PatternFill("solid", fgColor="DCE6F1")

    wb = Workbook()
    ws = wb.active
    ws.title = "需求清单"
    ws["A1"] = "机电设备需求清单（示例，参数是编的，只用来试算）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["设备类别", "参数要求", "数量", "必须满足"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE_REQ, 4):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([14, 42, 8, 10], 1):
        ws.column_dimensions[get_column_letter(j)].width = w

    ws2 = wb.create_sheet("说明")
    ws2["A1"] = "这份示例故意留了这些情况"
    ws2["A1"].font = Font(bold=True, size=12)
    for i, t in enumerate([
        "4 类需求：离心泵 2 台、风机 3 台、控制柜 1 台、阀门 0 台（故意写 0）。",
        "控制柜的「必须满足」写「否」：防护不达标只扣满足度，不淘汰。",
        "参数要求用分号隔开，≥ / ≤ / = 都认；> 和 < 按 ≥、≤ 判。",
        "候选设备表里故意留了：硬性淘汰 3 个、参数缺失 1 个、单价负 1 个、"
        "交期超 60 天 1 个、重复型号 1 组。",
        "跑 select 需求清单.xlsx 候选设备.xlsx 看推荐和问题清单。",
        "手算核对：离心泵推 NF-80（全生命周期 113,980.00），风机推 JF-450（16,835.00），"
        "控制柜推 ZT-G1（满足度 100%）。",
    ], 3):
        ws2.cell(i, 1, t)
    ws2.column_dimensions["A"].width = 88
    wb.save(str(f1))

    wb = Workbook()
    ws = wb.active
    ws.title = "候选设备"
    ws["A1"] = "候选设备参数表（示例，品牌、价格是编的）"
    ws["A1"].font = Font(bold=True, size=12)
    head = ["设备类别", "品牌", "型号", "参数", "单价", "能耗kW", "年运行小时", "电价",
            "质保年", "交期天", "安装费"]
    for j, h in enumerate(head, 1):
        c = ws.cell(3, j, h)
        c.font = Font(bold=True)
        c.fill = head_fill
        c.alignment = Alignment(horizontal="center")
    for i, r in enumerate(SAMPLE_CAND, 4):
        for j, v in enumerate(r, 1):
            ws.cell(i, j, v)
    for j, w in enumerate([12, 12, 12, 34, 9, 9, 11, 8, 8, 8, 9], 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "D4"
    wb.save(str(f2))

    print(f"已存：{f1}（需求清单 4 类 + 说明）")
    print(f"已存：{f2}（候选设备 13 个）")
    print("故意留的：硬性淘汰 3 个、参数缺失 1 个、单价负 1 个、交期 75 天超 60 天 1 个、"
          "重复型号 1 组、需求数量 0 1 行。")
    print("\n接着跑：select 需求清单.xlsx 候选设备.xlsx")
    print("　　　　select 需求清单.xlsx 候选设备.xlsx --years 10　（按 10 年算能耗）")
    print("　　　　check（内置例子自检）　/　check 需求清单.xlsx 候选设备.xlsx（体检）")
    return 0


def cmd_doctor():
    print(f"Python {sys.version.split()[0]}")
    ok = True
    try:
        import openpyxl
        from openpyxl import Workbook
        Workbook()
        print(f"openpyxl {openpyxl.__version__}：能读需求和候选表、能写对比表、造价汇总、推荐清单")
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
    print("金额全部用 Decimal 算，四舍五入到分；参数比大小也走 Decimal，不用浮点数。")
    print("这个技能在本机运行：不联网、不用 Key、不上传数据，也不调模型。")
    print("结论：" + ("可以用。" if ok else "缺依赖，先按上面的命令装。"))
    return 0 if ok else 2


def main(argv=None):
    p = argparse.ArgumentParser(prog="jdsb.py", description=__doc__)
    s = p.add_subparsers(dest="cmd", required=True)
    hk.add_parsers(s)
    hk.cmd_doctor = cmd_doctor

    c = s.add_parser("select", help="逐项判满足、算满足度和全生命周期成本，按类别排序给推荐，出三份 Excel")
    c.add_argument("demand", help="需求清单（xlsx / csv）")
    c.add_argument("cand", help="候选设备（xlsx / csv）")
    c.add_argument("--sheet", help="需求清单在 Excel 里的工作表名")
    c.add_argument("--cand-sheet", help="候选设备在 Excel 里的工作表名")
    c.add_argument("--years", help="能耗和维保按几年算，默认 5")
    c.add_argument("--maint-rate", help="每年维保费率，默认 0.03（单价 × 年数 × 费率）")
    c.add_argument("--max-lead", help="交期上限（天），超过就提醒，默认 60")
    c.add_argument("--out-dir", help="输出到哪个目录（默认当前目录）")

    c = s.add_parser("check", help="不带文件=内置例子自检；带文件=体检（只报问题，不改文件）")
    c.add_argument("demand", nargs="?", help="需求清单")
    c.add_argument("cand", nargs="?", help="候选设备")
    c.add_argument("--sheet")
    c.add_argument("--cand-sheet")
    c.add_argument("--years", help="能耗和维保按几年算，默认 5")
    c.add_argument("--maint-rate", help="每年维保费率，默认 0.03")
    c.add_argument("--max-lead", help="交期上限（天），默认 60")

    c = s.add_parser("sample", help="造示例需求清单和候选设备，故意留 6 类问题")
    c.add_argument("--out-dir", help="存到哪个目录（默认当前目录）")

    return hk.run(p, {"select": cmd_select, "check": cmd_check, "sample": cmd_sample}, argv)


if __name__ == "__main__":
    sys.exit(main())
